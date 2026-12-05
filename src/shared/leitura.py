"""Leitura das bases (com tentativas e limpeza de cabeçalho)."""

from zipfile import BadZipFile

import pandas as pd

from .resultado import ErroNPS
from .retry import com_tentativas

# Erros típicos de arquivo travado ou ainda sincronizando (vale tentar de novo).
_ERROS_TRANSITORIOS = (OSError, BadZipFile, EOFError)


def limpar_cabecalho(df: pd.DataFrame) -> pd.DataFrame:
    """Remove espaços nas pontas dos nomes das colunas."""
    df = df.copy()
    df.columns = [str(coluna).strip() for coluna in df.columns]
    return df


def ler_excel(caminho, aba, linha_cabecalho, rotulo, logger) -> pd.DataFrame:
    def _ler():
        return pd.read_excel(
            caminho,
            sheet_name=aba if aba is not None else 0,
            header=linha_cabecalho - 1,
        )

    try:
        df = com_tentativas(
            _ler, f"Leitura de {rotulo}", logger, excecoes=_ERROS_TRANSITORIOS
        )
    except Exception as erro:
        raise ErroNPS(f"Erro ao carregar {rotulo}:\n{caminho}\n\n{erro}") from erro
    return limpar_cabecalho(df)


def carregar_bases(cfg, logger):
    """Retorna (base_bi, base_fornecedor)."""
    base_bi = ler_excel(
        cfg.base_bi, cfg.aba_bi, cfg.linha_cabecalho_bi,
        "a base histórica", logger,
    )
    base_fornecedor = ler_excel(
        cfg.base_fornecedor, cfg.aba_fornecedor, cfg.linha_cabecalho_fornecedor,
        "a base recebida do fornecedor", logger,
    )
    # Linhas totalmente vazias no arquivo do fornecedor não são registros.
    base_fornecedor = base_fornecedor.dropna(how="all").reset_index(drop=True)
    return base_bi, base_fornecedor
