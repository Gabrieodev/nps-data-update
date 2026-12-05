"""Orquestrador: códigos de saída, trava, histórico e lógica da Análise Crítica."""

import pytest

import pipeline_nps
from src.shared import config_global as g
from src.shared import excel_writer
from src.shared.lock import ExecucaoEmAndamento, TravaExecucao
from tests.fake_excel import FakeExcel


@pytest.fixture
def pipeline(montar, monkeypatch, tmp_path):
    cfg_ads, bi_ads = montar(list(range(1, 101)), list(range(1, 111)), chave="ads",
                             nome="B2C DMA", arquivo_log="ads_update.log")
    monkeypatch.setattr("src.ads_update.atualizar.CONFIG", cfg_ads)
    monkeypatch.setattr(excel_writer, "criar_excel", lambda: FakeExcel())
    return cfg_ads, bi_ads


def test_sucesso_codigo_0_e_historico(pipeline):
    assert pipeline_nps.main(["--auto", "--somente", "ads"]) == 0
    historico = (g.PASTA_LOGS / "historico_execucoes.csv").read_text(encoding="utf-8-sig")
    assert "ATUALIZADO" in historico and "B2C DMA" in historico
    assert not (g.PASTA_ESTADO / "pipeline.lock").exists()      # trava liberada


def test_bloqueio_por_validacao_codigo_1(pipeline):
    cfg, _ = pipeline
    cfg.base_fornecedor.unlink()
    assert pipeline_nps.main(["--auto", "--somente", "ads"]) == 1


def test_aviso_codigo_3(pipeline):
    import pandas as pd
    cfg, _ = pipeline
    forn = pd.read_excel(cfg.base_fornecedor)
    forn["EXTRA"] = 1
    forn.to_excel(cfg.base_fornecedor, index=False)
    assert pipeline_nps.main(["--auto", "--somente", "ads"]) == 3


def test_segunda_execucao_simultanea_codigo_2(pipeline):
    with TravaExecucao():
        assert pipeline_nps.main(["--auto", "--somente", "ads"]) == 2


def test_simular_nao_altera_nem_grava_historico(pipeline):
    cfg, bi = pipeline
    antes = bi.read_bytes()
    assert pipeline_nps.main(["--simular", "--somente", "ads"]) == 0
    assert bi.read_bytes() == antes
    assert not (g.PASTA_LOGS / "historico_execucoes.csv").exists()


def test_analise_critica_pulada_quando_ads_nao_inseriu(pipeline):
    cfg, _ = pipeline
    pipeline_nps.main(["--auto", "--somente", "ads"])             # insere
    resultados = pipeline_nps.executar_pipeline(
        ["ads", "analise"], interativo=False, simular=False,
        log=__import__("logging").getLogger("t"))
    assert resultados["ads"].status == "SEM_NOVOS"
    assert resultados["analise"].status == "PULADO"


def test_trava_antiga_e_ignorada(tmp_path):
    import os, time
    trava = tmp_path / "x.lock"
    trava.write_text("velha")
    velho = time.time() - 5 * 3600
    os.utime(trava, (velho, velho))
    with TravaExecucao(trava, expira_horas=3):
        assert trava.exists()
    assert not trava.exists()


def test_trava_recente_bloqueia(tmp_path):
    trava = tmp_path / "x.lock"
    with TravaExecucao(trava):
        with pytest.raises(ExecucaoEmAndamento):
            TravaExecucao(trava).__enter__()
