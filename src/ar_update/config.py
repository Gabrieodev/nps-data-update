"""Configuração do processo NPS AR."""

from src.shared.config_global import PASTA_BASE_NPS
from src.shared.config_processo import ConfigProcesso

BASE_BI_AR = PASTA_BASE_NPS / "BASE NPS AR.xlsx"

BASE_FORNECEDOR_AR = PASTA_BASE_NPS / "Jumppi" / "NPS-AR" / "BasePesquisa-AR.xlsx"

COLUNA_ID = "ID_PESQUISA"

# {coluna no arquivo do fornecedor: coluna na base do BI}
MAPEAMENTO_COLUNAS = {
    "ID_referência": "CODIGO SAP",
}

CONFIG = ConfigProcesso(
    chave="ar",
    nome="AR",
    arquivo_log="ar.log",
    base_bi=BASE_BI_AR,
    base_fornecedor=BASE_FORNECEDOR_AR,
    coluna_id=COLUNA_ID,
    mapeamento_colunas=MAPEAMENTO_COLUNAS,

    # ----- Ajuste fino (opcional) -- preencha depois da primeira simulação ----
    colunas_fora_do_fornecedor=(),
    colunas_nao_nulas=(),
    regras_intervalo={},
    max_percentual_novos=0.30,
    max_novos_absoluto=None,
)
