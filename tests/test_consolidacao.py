import pandas as pd

from src.shared.consolidacao import identificar_novos_registros, normalizar_chave

MAPA = {"JUST_COMPLETA": "Justificativa da nota"}


def test_normaliza_id_numero_texto_e_decimal():
    s = pd.Series([123456, "123456", 123456.0, "123456.0", " 123456 ", None, float("nan")])
    assert list(normalizar_chave(s))[:5] == ["123456"] * 5
    assert normalizar_chave(s).iloc[5:].isna().all()


def test_id_numerico_no_bi_e_texto_no_fornecedor_nao_duplica():
    """Regressão do maior risco do projeto original: ID com tipo diferente
    faria TODOS os registros parecerem novos."""
    bi = pd.DataFrame({"ID_PESQUISA": [1, 2, 3], "Justificativa da nota": ["a", "b", "c"]})
    forn = pd.DataFrame({"ID_PESQUISA": ["1", "2", "3", "4"],
                         "JUST_COMPLETA": ["a", "b", "c", "d"]})
    cmp = identificar_novos_registros(bi, forn, "ID_PESQUISA", MAPA)
    assert cmp.qtd_novos == 1 and cmp.chaves_novos == ["4"]


def test_ordem_das_colunas_segue_a_base_do_bi_e_preenche_ausentes():
    bi = pd.DataFrame(columns=["Justificativa da nota", "ID_PESQUISA", "Extra"])
    bi.loc[0] = ["x", 1, None]
    forn = pd.DataFrame({"ID_PESQUISA": [1, 2], "JUST_COMPLETA": ["x", "y"], "OUTRA": [0, 0]})
    cmp = identificar_novos_registros(bi, forn, "ID_PESQUISA", MAPA)
    assert list(cmp.novos_registros.columns) == ["Justificativa da nota", "ID_PESQUISA", "Extra"]
    assert cmp.colunas_ausentes_fornecedor == ["Extra"]


def test_duplicata_exata_e_removida_e_conflito_e_detectado():
    bi = pd.DataFrame({"ID_PESQUISA": [1], "Justificativa da nota": ["a"]})
    forn = pd.DataFrame({"ID_PESQUISA": [2, 2, 3, 3],
                         "JUST_COMPLETA": ["b", "b", "c", "DIFERENTE"]})
    cmp = identificar_novos_registros(bi, forn, "ID_PESQUISA", MAPA)
    assert cmp.qtd_duplicatas_exatas_removidas == 1
    assert cmp.ids_duplicados_conflitantes == ["3"]


def test_linhas_sem_id_nao_viram_novas_e_ids_so_no_bi_sao_contados():
    bi = pd.DataFrame({"ID_PESQUISA": [1, 2], "Justificativa da nota": ["a", "b"]})
    forn = pd.DataFrame({"ID_PESQUISA": [1, None], "JUST_COMPLETA": ["a", "lixo"]})
    cmp = identificar_novos_registros(bi, forn, "ID_PESQUISA", MAPA)
    assert cmp.qtd_novos == 0
    assert cmp.qtd_sem_id_fornecedor == 1
    assert cmp.qtd_ids_somente_bi == 1
