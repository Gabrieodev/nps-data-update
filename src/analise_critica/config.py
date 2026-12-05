"""Configuração da atualização da Base de Análise Crítica (ADS/DMA)."""

from src.shared.config_global import PASTA_BASE_NPS

BASE_ANALISE_CRITICA = (
    PASTA_BASE_NPS / "Analise-Critica" / "BASE NPS ANALISE CRITICA - ADS_DMA.xlsx"
)

# Tabela do Excel que o RefreshAll atualiza. Usada para conferir que a
# atualização não esvaziou a tabela (None = não conferir).
NOME_TABELA_ANALISE_CRITICA = "ANALISE_CRITICA"
