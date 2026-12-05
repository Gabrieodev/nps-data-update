"""Fluxo completo (leitura -> validação -> backup -> gravação -> conferência)
usando o Excel falso, incluindo os cenários de falha."""

import pandas as pd
import pytest

from src.shared import config_global as g
from src.shared.motor import executar_processo
from src.shared.resultado import ATUALIZADO, BLOQUEADO, CANCELADO, FALHA, SEM_NOVOS, SIMULACAO
from tests.fake_excel import FakeExcel

IDS_BI = list(range(1, 101))
IDS_FORN = list(range(1, 111))          # 10 novos (10%)


def ler(caminho):
    return pd.read_excel(caminho)


def rodar(cfg, **kw):
    kw.setdefault("excel_factory", lambda: FakeExcel())
    return executar_processo(cfg, **kw)


def backups(chave="teste"):
    pasta = g.PASTA_BACKUPS / chave
    return sorted(pasta.glob("*.xlsx")) if pasta.exists() else []


def test_insere_somente_os_novos_e_mantem_o_resto(montar):
    cfg, bi = montar(IDS_BI, IDS_FORN)
    antes = ler(bi)
    r = rodar(cfg)
    depois = ler(bi)
    assert r.status == ATUALIZADO and r.qtd_inseridos == 10
    assert len(depois) == 110
    assert list(depois["ID_PESQUISA"][-10:]) == list(range(101, 111))
    pd.testing.assert_frame_equal(depois.iloc[:100], antes)           # histórico intacto
    assert list(depois.columns) == list(antes.columns)
    # colunas mapeadas vieram do fornecedor com o nome do BI
    assert depois["Justificativa da nota"].iloc[-1] == "texto 110"
    assert depois["Obs manual"].iloc[100:].isna().all()
    assert len(backups()) == 1


def test_segunda_execucao_nao_duplica(montar):
    cfg, bi = montar(IDS_BI, IDS_FORN)
    assert rodar(cfg).status == ATUALIZADO
    r2 = rodar(cfg)
    assert r2.status == SEM_NOVOS and len(ler(bi)) == 110


def test_id_com_tipo_diferente_nao_duplica_a_base(montar):
    cfg, bi = montar(IDS_BI, IDS_FORN)
    forn = ler(cfg.base_fornecedor)
    forn["ID_PESQUISA"] = forn["ID_PESQUISA"].astype(str)      # texto no fornecedor
    forn.to_excel(cfg.base_fornecedor, index=False)
    r = rodar(cfg)
    assert r.qtd_novos == 10 and len(ler(bi)) == 110


def test_simulacao_nao_altera_nada(montar):
    cfg, bi = montar(IDS_BI, IDS_FORN)
    hash_antes = bi.read_bytes()
    r = rodar(cfg, simular=True)
    assert r.status == SIMULACAO and r.qtd_novos == 10
    assert bi.read_bytes() == hash_antes and backups() == []


def test_interativo_cancelado_e_confirmado(montar):
    cfg, bi = montar(IDS_BI, IDS_FORN)
    assert rodar(cfg, interativo=True, perguntar=lambda _: "n").status == CANCELADO
    assert len(ler(bi)) == 100
    assert rodar(cfg, interativo=True, perguntar=lambda _: " s ").status == ATUALIZADO
    assert len(ler(bi)) == 110


def test_limite_de_novos_bloqueia_sem_tocar_na_base(montar):
    cfg, bi = montar(IDS_BI, list(range(1, 201)))             # 100 novos = 100%
    antes = bi.read_bytes()
    r = rodar(cfg)
    assert r.status == BLOQUEADO and r.tem_erro
    assert bi.read_bytes() == antes and backups() == []


def test_layout_do_fornecedor_mudou_bloqueia(montar):
    cfg, bi = montar(IDS_BI, IDS_FORN)
    forn = ler(cfg.base_fornecedor).rename(columns={"JUST_COMPLETA": "JUSTIFICATIVA"})
    forn.to_excel(cfg.base_fornecedor, index=False)
    antes = bi.read_bytes()
    r = rodar(cfg)
    assert r.status == BLOQUEADO
    assert "COLUNA_MAPEADA_AUSENTE" in {p.codigo for p in r.problemas}
    assert bi.read_bytes() == antes


def test_arquivo_do_fornecedor_ausente(montar):
    cfg, bi = montar(IDS_BI, IDS_FORN)
    cfg.base_fornecedor.unlink()
    assert rodar(cfg).status == BLOQUEADO


def test_linhas_em_branco_no_fim_impedem_gravacao_errada(montar):
    """Se a última linha com ID não é a esperada, não grava (evita inserir no lugar errado)."""
    cfg, bi = montar(IDS_BI, IDS_FORN)
    import openpyxl
    wb = openpyxl.load_workbook(bi)
    ws = wb.active
    ws.cell(ws.max_row + 5, 3).value = 99         # lixo 5 linhas abaixo, sem ID
    wb.save(bi)
    antes = bi.read_bytes()
    r = rodar(cfg)
    assert r.status == FALHA and "Nada foi gravado" in r.mensagem
    assert bi.read_bytes() == antes


def test_falha_no_meio_da_gravacao_nao_salva_nada(montar):
    cfg, bi = montar(IDS_BI, IDS_FORN)
    antes = bi.read_bytes()
    r = rodar(cfg, excel_factory=lambda: FakeExcel(falhar_apos_escritas=15))
    assert r.status == FALHA and "não foi alterada" in r.mensagem
    assert bi.read_bytes() == antes             # o original salvaria a metade aqui


def test_falha_no_save_restaura_backup(montar):
    cfg, bi = montar(IDS_BI, IDS_FORN)
    antes = bi.read_bytes()
    r = rodar(cfg, excel_factory=lambda: FakeExcel(falhar_save=True))
    assert r.status == FALHA and "restaurada" in r.mensagem
    assert bi.read_bytes() == antes


def test_arquivo_salvo_incompleto_e_detectado_e_restaurado(montar):
    cfg, bi = montar(IDS_BI, IDS_FORN)
    antes = bi.read_bytes()
    r = rodar(cfg, excel_factory=lambda: FakeExcel(corromper_apos_save=True))
    assert r.status == FALHA and "restaurada" in r.mensagem
    assert bi.read_bytes() == antes
    assert len(ler(bi)) == 100


def test_arquivo_aberto_somente_leitura_nao_grava(montar):
    cfg, bi = montar(IDS_BI, IDS_FORN)
    antes = bi.read_bytes()
    r = rodar(cfg, excel_factory=lambda: FakeExcel(somente_leitura=True))
    assert r.status == FALHA and bi.read_bytes() == antes


def test_abertura_tenta_de_novo_quando_arquivo_esta_em_uso(montar):
    cfg, bi = montar(IDS_BI, IDS_FORN)
    excel = FakeExcel(falhas_abertura=2)
    r = rodar(cfg, excel_factory=lambda: excel)
    assert r.status == ATUALIZADO and excel.aberturas == 3


def test_excel_e_encerrado_mesmo_com_falha(montar):
    cfg, bi = montar(IDS_BI, IDS_FORN)
    excel = FakeExcel(falhar_save=True)
    rodar(cfg, excel_factory=lambda: excel)
    assert excel.encerrado


def test_texto_perigoso_e_zero_a_esquerda_sao_preservados(montar):
    cfg, bi = montar(IDS_BI, IDS_FORN)
    forn = ler(cfg.base_fornecedor)
    forn["JUST_COMPLETA"] = forn["JUST_COMPLETA"].astype(object)
    forn.loc[forn.ID_PESQUISA == 101, "JUST_COMPLETA"] = "=1+1"
    forn.loc[forn.ID_PESQUISA == 102, "JUST_COMPLETA"] = "00123"
    forn.to_excel(cfg.base_fornecedor, index=False)
    import openpyxl
    wb = openpyxl.load_workbook(cfg.base_fornecedor)     # "=1+1" como TEXTO no fornecedor
    for linha in wb.active.iter_rows(min_row=2):
        if linha[0].value == 101:
            linha[list(forn.columns).index("JUST_COMPLETA")].data_type = "s"
    wb.save(cfg.base_fornecedor)
    r = rodar(cfg, excel_factory=lambda: FakeExcel(converter_numeros=True))
    depois = ler(bi).set_index("ID_PESQUISA")["Justificativa da nota"]
    assert r.status == ATUALIZADO
    assert depois[101] == "=1+1"
    assert str(depois[102]) == "00123"


def test_aviso_e_registrado_sem_bloquear_e_pode_bloquear_se_configurado(montar, monkeypatch):
    cfg, bi = montar(IDS_BI, IDS_FORN)
    forn = ler(cfg.base_fornecedor)
    forn["COLUNA_NOVA"] = 1                                  # coluna extra -> AVISO
    forn.to_excel(cfg.base_fornecedor, index=False)
    r = rodar(cfg)
    assert r.status == ATUALIZADO and r.tem_aviso
    # modo rígido
    cfg2, bi2 = montar(IDS_BI, IDS_FORN)
    forn = ler(cfg2.base_fornecedor)
    forn["COLUNA_NOVA"] = 1
    forn.to_excel(cfg2.base_fornecedor, index=False)
    monkeypatch.setattr(g, "AUTO_BLOQUEAR_SE_AVISO", True)
    assert rodar(cfg2).status == BLOQUEADO
    assert len(ler(bi2)) == 100


def test_retencao_de_backups(montar, monkeypatch):
    monkeypatch.setattr(g, "BACKUPS_MANTIDOS", 3)
    cfg, bi = montar(IDS_BI, list(range(1, 106)))
    for lote in range(5):
        ids = list(range(1, 106 + 5 * (lote + 1)))
        from tests.conftest import linhas_fornecedor
        linhas_fornecedor(ids).to_excel(cfg.base_fornecedor, index=False)
        assert rodar(cfg).status == ATUALIZADO
    assert len(backups()) == 3
