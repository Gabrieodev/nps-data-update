import pandas as pd

from src.shared.config_processo import ConfigProcesso
from src.shared.consolidacao import identificar_novos_registros
from src.shared.validacoes import (
    validar_conteudo, validar_estrutura, validar_limites, verificar_arquivos,
)


def cfg(tmp_path, **extra):
    base = dict(chave="t", nome="T", arquivo_log="t.log",
                base_bi=tmp_path / "bi.xlsx", base_fornecedor=tmp_path / "f.xlsx",
                mapeamento_colunas={"JUST": "Justificativa"})
    base.update(extra)
    return ConfigProcesso(**base)


def codigos(problemas, nivel=None):
    return {p.codigo for p in problemas if nivel is None or p.nivel == nivel}


def test_arquivos_inexistentes(tmp_path):
    assert "ARQUIVO_NAO_ENCONTRADO" in codigos(verificar_arquivos(cfg(tmp_path)), "ERRO")


def test_arquivo_vazio_e_extensao(tmp_path):
    (tmp_path / "bi.xlsx").write_bytes(b"")
    (tmp_path / "f.csv").write_text("x")
    c = cfg(tmp_path, base_fornecedor=tmp_path / "f.csv")
    assert codigos(verificar_arquivos(c)) == {"ARQUIVO_VAZIO", "EXTENSAO_INVALIDA"}


def test_estrutura_coluna_mapeada_ausente_e_erro(tmp_path):
    bi = pd.DataFrame({"ID_PESQUISA": [1], "Justificativa": ["a"]})
    forn = pd.DataFrame({"ID_PESQUISA": [2], "OUTRO_NOME": ["b"]})   # fornecedor renomeou
    assert "COLUNA_MAPEADA_AUSENTE" in codigos(validar_estrutura(cfg(tmp_path), bi, forn), "ERRO")


def test_estrutura_ambigua_e_sem_id(tmp_path):
    bi = pd.DataFrame({"ID_PESQUISA": [1], "Justificativa": ["a"]})
    forn = pd.DataFrame({"JUST": ["a"], "Justificativa": ["a"]})
    achados = codigos(validar_estrutura(cfg(tmp_path), bi, forn), "ERRO")
    assert {"MAPEAMENTO_AMBIGUO", "ID_AUSENTE_FORNECEDOR"} <= achados


def test_colunas_ausentes_e_novas_geram_aviso_e_lista_permitida_silencia(tmp_path):
    bi = pd.DataFrame({"ID_PESQUISA": [1], "Justificativa": ["a"], "Manual": [None]})
    forn = pd.DataFrame({"ID_PESQUISA": [2], "JUST": ["b"], "NOVA": [1]})
    c = cfg(tmp_path)
    achados = codigos(validar_estrutura(c, bi, forn), "AVISO")
    assert {"COLUNAS_AUSENTES_NO_FORNECEDOR", "COLUNAS_NOVAS_NO_FORNECEDOR"} <= achados
    c2 = cfg(tmp_path, colunas_fora_do_fornecedor=("Manual",))
    assert "COLUNAS_AUSENTES_NO_FORNECEDOR" not in codigos(validar_estrutura(c2, bi, forn))


def test_bases_vazias(tmp_path):
    vazio = pd.DataFrame({"ID_PESQUISA": [], "Justificativa": []})
    achados = codigos(validar_estrutura(cfg(tmp_path), vazio, vazio.rename(columns={"Justificativa": "JUST"})), "ERRO")
    assert {"BASE_HISTORICA_VAZIA", "BASE_FORNECEDOR_VAZIA"} <= achados


def test_limite_percentual_bloqueia_e_absoluto(tmp_path):
    c = cfg(tmp_path, max_novos_absoluto=10)
    assert "NOVOS_ACIMA_DO_LIMITE" in codigos(validar_limites(c, 100, 50))
    assert "NOVOS_ACIMA_DO_LIMITE_ABSOLUTO" in codigos(validar_limites(c, 10_000, 11))
    assert validar_limites(c, 1000, 8) == []


def _cmp(bi, forn):
    return identificar_novos_registros(bi, forn, "ID_PESQUISA", {})


def test_regras_nao_nulo_e_intervalo(tmp_path):
    bi = pd.DataFrame({"ID_PESQUISA": [1], "NOTA": [9]})
    forn = pd.DataFrame({"ID_PESQUISA": [2, 3, 4], "NOTA": [10, 11, None]})
    c = cfg(tmp_path, colunas_nao_nulas=("NOTA",), regras_intervalo={"NOTA": (0, 10)})
    achados = codigos(validar_conteudo(c, bi, _cmp(bi, forn)), "ERRO")
    assert {"VALOR_OBRIGATORIO_VAZIO", "VALOR_FORA_DO_INTERVALO"} <= achados


def test_coluna_vazia_no_lote_e_tipo_diferente(tmp_path):
    ids = list(range(1, 21))
    bi = pd.DataFrame({"ID_PESQUISA": ids, "NOTA": [9] * 20, "TEXTO": ["a"] * 20,
                       "DATA": pd.date_range("2026-01-01", periods=20)})
    forn = pd.DataFrame({"ID_PESQUISA": range(100, 110),
                         "NOTA": ["alto"] * 10,           # numérica virou texto
                         "TEXTO": [None] * 10,            # veio vazia
                         "DATA": ["ontem"] * 10})         # data virou texto
    achados = codigos(validar_conteudo(cfg(tmp_path), bi, _cmp(bi, forn)), "AVISO")
    assert {"COLUNA_VAZIA_NO_LOTE", "TIPO_DIFERENTE_NUMERICO", "TIPO_DIFERENTE_DATA"} <= achados


def test_ids_so_no_bi_e_info_quando_pouco_e_aviso_quando_muito(tmp_path):
    bi = pd.DataFrame({"ID_PESQUISA": range(1, 101)})
    forn = pd.DataFrame({"ID_PESQUISA": list(range(2, 101)) + [200]})   # 1 sumiu (1%)
    p = validar_conteudo(cfg(tmp_path), bi, _cmp(bi, forn))
    assert [x.nivel for x in p if x.codigo == "IDS_SOMENTE_NA_BASE_BI"] == ["INFO"]
    forn2 = pd.DataFrame({"ID_PESQUISA": list(range(10, 101)) + [200]})  # 9 sumiram (9%)
    p2 = validar_conteudo(cfg(tmp_path), bi, _cmp(bi, forn2))
    assert [x.nivel for x in p2 if x.codigo == "IDS_SOMENTE_NA_BASE_BI"] == ["AVISO"]
