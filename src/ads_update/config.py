"""Configuração do processo B2C DMA (base NPS ADS/DMA que alimenta o Power BI)."""

from src.shared.config_global import PASTA_BASE_NPS
from src.shared.config_processo import ConfigProcesso

BASE_BI_ADS = PASTA_BASE_NPS / "BASE GERAL NPS - ADS_DMA - POWER BI.xlsx"

BASE_FORNECEDOR_ADS = (
    PASTA_BASE_NPS / "Jumppi" / "NPS-B2C-DMA" / "BasePesquisa-B2C-DMA.xlsx"
)

COLUNA_ID = "ID_PESQUISA"

# {coluna no arquivo do fornecedor: coluna na base do BI}
MAPEAMENTO_COLUNAS = {
    "JUST_COMPLETA": "Justificativa da nota",
    "Motivo": "Categoria justificativa",
    "COMPRAR_COMP": "Motivo para comprar mais",
    "COMPRAR_CAT": "Categoria comprar mais",
}

CONFIG = ConfigProcesso(
    chave="ads",
    nome="B2C DMA",
    arquivo_log="ads_update.log",
    base_bi=BASE_BI_ADS,
    base_fornecedor=BASE_FORNECEDOR_ADS,
    coluna_id=COLUNA_ID,
    mapeamento_colunas=MAPEAMENTO_COLUNAS,

    # ----- Ajuste fino (opcional) -- preencha depois da primeira simulação ----
    # Colunas da base do BI que o fornecedor NÃO envia (preenchidas à mão/fórmula):
    colunas_fora_do_fornecedor=(),
    # Colunas que não podem vir vazias nos registros novos, ex.: ("NOTA",)
    colunas_nao_nulas=(),
    # Valores válidos por coluna, ex.: {"NOTA": (0, 10)}
    regras_intervalo={},
    # Limites de segurança
    max_percentual_novos=0.30,
    max_novos_absoluto=None,
)
