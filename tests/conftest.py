import pandas as pd
import pytest

from src.shared import config_global as g
from src.shared import retry
from src.shared.config_processo import ConfigProcesso

COLUNAS_BI = ["ID_PESQUISA", "DATA", "NOTA", "Justificativa da nota",
              "Categoria justificativa", "CLIENTE", "Obs manual"]


@pytest.fixture(autouse=True)
def ambiente(tmp_path, monkeypatch):
    """Isola logs/backups/estado em pastas temporárias e elimina esperas."""
    monkeypatch.setattr(g, "PASTA_LOGS", tmp_path / "logs")
    monkeypatch.setattr(g, "PASTA_BACKUPS", tmp_path / "backups")
    monkeypatch.setattr(g, "PASTA_ESTADO", tmp_path / "estado")
    monkeypatch.setattr(g, "ESPERA_ENTRE_TENTATIVAS_SEG", 0)
    monkeypatch.setattr(retry, "_dormir", lambda _s: None)
    return tmp_path


def linhas_bi(ids, inicio_data="2026-09-01"):
    return pd.DataFrame({
        "ID_PESQUISA": ids,
        "DATA": pd.date_range(inicio_data, periods=len(ids)),
        "NOTA": [9, 10, 7, 8, 10, 6, 9, 10][: len(ids)] + [9] * max(0, len(ids) - 8),
        "Justificativa da nota": [f"texto {i}" for i in ids],
        "Categoria justificativa": ["Produto"] * len(ids),
        "CLIENTE": [f"Cliente {i}" for i in ids],
        "Obs manual": [None] * len(ids),
    })


def linhas_fornecedor(ids, inicio_data="2026-09-01"):
    df = linhas_bi(ids, inicio_data).drop(columns=["Obs manual"])
    return df.rename(columns={"Justificativa da nota": "JUST_COMPLETA",
                              "Categoria justificativa": "Motivo"})


@pytest.fixture
def montar(tmp_path):
    """Cria bases de teste (BI + fornecedor) e devolve (cfg, caminho_bi)."""
    def _montar(ids_bi, ids_forn, **cfg_extra):
        bi, forn = tmp_path / "BASE BI.xlsx", tmp_path / "Fornecedor.xlsx"
        linhas_bi(ids_bi).to_excel(bi, index=False)
        linhas_fornecedor(ids_forn).to_excel(forn, index=False)
        parametros = dict(
            chave="teste", nome="TESTE", arquivo_log="teste.log",
            base_bi=bi, base_fornecedor=forn,
            mapeamento_colunas={"JUST_COMPLETA": "Justificativa da nota",
                                "Motivo": "Categoria justificativa"},
            colunas_fora_do_fornecedor=("Obs manual",),
        )
        parametros.update(cfg_extra)
        return ConfigProcesso(**parametros), bi
    return _montar
