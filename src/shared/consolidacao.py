"""Comparação entre a base histórica (BI) e a base do fornecedor pelo ID."""

import re
from dataclasses import dataclass, field
from typing import List

import numpy as np
import pandas as pd

_RE_DECIMAL_ZERO = re.compile(r"^-?\d+\.0+$")


def _normalizar(valor):
    """Valor -> texto comparável (ou None se vazio).

    Evita o problema mais perigoso da comparação por ID: o mesmo ID lido como
    número num arquivo (123456) e como texto no outro ("123456" ou "123456.0"),
    o que faria TODOS os registros parecerem novos e duplicaria a base.
    """
    if valor is None:
        return None
    if not isinstance(valor, str) and pd.isna(valor):
        return None
    if isinstance(valor, (bool, np.bool_)):
        return str(bool(valor))
    if isinstance(valor, (int, np.integer)):
        return str(int(valor))
    if isinstance(valor, (float, np.floating)):
        return str(int(valor)) if float(valor).is_integer() else str(valor)
    texto = str(valor).replace("\u00a0", " ").strip()
    if _RE_DECIMAL_ZERO.match(texto):
        texto = texto.split(".")[0]
    return texto or None


def normalizar_chave(serie: pd.Series) -> pd.Series:
    return pd.Series([_normalizar(v) for v in serie.tolist()],
                     index=serie.index, dtype=object)


@dataclass
class ResultadoComparacao:
    novos_registros: pd.DataFrame
    chaves_novos: List[str]
    qtd_novos: int
    qtd_sem_id_fornecedor: int = 0
    ids_duplicados_conflitantes: List[str] = field(default_factory=list)
    qtd_duplicatas_exatas_removidas: int = 0
    qtd_ids_duplicados_bi: int = 0
    qtd_ids_somente_bi: int = 0
    colunas_ausentes_fornecedor: List[str] = field(default_factory=list)


def aplicar_mapeamento(base_fornecedor: pd.DataFrame, mapeamento) -> pd.DataFrame:
    return base_fornecedor.rename(columns=dict(mapeamento))


def identificar_novos_registros(base_bi, base_fornecedor, coluna_id, mapeamento):
    """Retorna os registros do fornecedor cujo ID ainda não existe na base do BI,
    já com as colunas na mesma ordem da base do BI."""
    fornecedor = aplicar_mapeamento(base_fornecedor, mapeamento)

    chave_forn = normalizar_chave(fornecedor[coluna_id])
    chave_bi = normalizar_chave(base_bi[coluna_id])

    sem_id = chave_forn.isna()
    ids_bi = set(chave_bi.dropna())
    ids_forn = set(chave_forn.dropna())

    eh_novo = (~sem_id) & (~chave_forn.isin(ids_bi))
    novos = fornecedor[eh_novo.values].copy()
    chaves = chave_forn[eh_novo.values]

    ausentes = [c for c in base_bi.columns if c not in novos.columns]
    for coluna in ausentes:
        novos[coluna] = None
    novos = novos[list(base_bi.columns)]

    # Linhas 100% idênticas repetidas pelo fornecedor: mantém uma só.
    repetida = novos.duplicated(keep="first").values
    qtd_exatas = int(repetida.sum())
    novos, chaves = novos[~repetida], chaves[~repetida]

    # Mesmo ID com conteúdo diferente: ambíguo, precisa de decisão humana.
    conflitos = sorted(set(chaves[chaves.duplicated(keep=False)]))

    novos = novos.reset_index(drop=True)
    return ResultadoComparacao(
        novos_registros=novos,
        chaves_novos=list(chaves),
        qtd_novos=len(novos),
        qtd_sem_id_fornecedor=int(sem_id.sum()),
        ids_duplicados_conflitantes=conflitos,
        qtd_duplicatas_exatas_removidas=qtd_exatas,
        qtd_ids_duplicados_bi=int(chave_bi.dropna().duplicated().sum()),
        qtd_ids_somente_bi=len(ids_bi - ids_forn),
        colunas_ausentes_fornecedor=ausentes,
    )
