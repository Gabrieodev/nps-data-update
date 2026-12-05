"""Estrutura de configuração de um processo de atualização (B2C DMA, AR...)."""

from dataclasses import dataclass, field
from pathlib import Path
from typing import Mapping, Optional, Tuple


@dataclass(frozen=True)
class ConfigProcesso:
    # --- Identificação ------------------------------------------------------
    chave: str                      # nome curto, usado em pastas de backup/logs
    nome: str                       # nome exibido nas mensagens
    arquivo_log: str                # arquivo dentro de logs/

    # --- Arquivos -----------------------------------------------------------
    base_bi: Path                   # base histórica que alimenta o Power BI
    base_fornecedor: Path           # base enviada pela empresa terceira

    # --- Regras de comparação -------------------------------------------------
    coluna_id: str = "ID_PESQUISA"
    # {coluna no fornecedor: coluna na base do BI}
    mapeamento_colunas: Mapping[str, str] = field(default_factory=dict)

    # --- Estrutura das planilhas ---------------------------------------------
    aba_bi: Optional[str] = None            # None = primeira aba
    aba_fornecedor: Optional[str] = None    # None = primeira aba
    linha_cabecalho_bi: int = 1
    linha_cabecalho_fornecedor: int = 1

    # --- Validações opcionais (preencher conforme as colunas reais) ----------
    # Colunas que o fornecedor DEVE enviar (além do ID e das colunas mapeadas).
    colunas_obrigatorias_fornecedor: Tuple[str, ...] = ()
    # Colunas da base do BI que o fornecedor NÃO envia (preenchidas depois,
    # manualmente ou por fórmula). Não geram aviso de "coluna ausente".
    colunas_fora_do_fornecedor: Tuple[str, ...] = ()
    # Colunas que não podem ter vazio nos registros novos (bloqueia).
    colunas_nao_nulas: Tuple[str, ...] = ()
    # {coluna: (mínimo, máximo)} valores numéricos válidos (bloqueia).
    regras_intervalo: Mapping[str, Tuple[float, float]] = field(default_factory=dict)

    # --- Limites de segurança ---------------------------------------------------
    # Se os "novos" passarem desse percentual da base histórica, quase sempre é
    # problema de formato do ID (e não 30% de pesquisas novas de uma vez).
    max_percentual_novos: float = 0.30
    max_novos_absoluto: Optional[int] = None
    # IDs que existem na base do BI mas sumiram do fornecedor: acima disso, avisa.
    max_percentual_ids_somente_bi: float = 0.02
