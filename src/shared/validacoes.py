"""Validações do processo.

Cada função devolve uma lista de `Problema`:
- ERRO  -> bloqueia a gravação (nada é alterado)
- AVISO -> segue, mas fica no log e na notificação
- INFO  -> só informativo
"""

import re
from datetime import date, datetime
from pathlib import Path
from typing import List

import pandas as pd

from . import config_global as g
from .consolidacao import aplicar_mapeamento
from .resultado import AVISO, ERRO, INFO, ArquivoEmUso, Problema
from .retry import com_tentativas

_EXTENSOES = {".xlsx", ".xlsm"}


# ---------------------------------------------------------------------------
# 1) Arquivos (antes de ler qualquer coisa)
# ---------------------------------------------------------------------------
def verificar_arquivos(cfg) -> List[Problema]:
    problemas = []
    for rotulo, caminho in (
        ("base histórica (BI)", cfg.base_bi),
        ("base do fornecedor", cfg.base_fornecedor),
    ):
        caminho = Path(caminho)
        if not caminho.exists():
            problemas.append(Problema(
                ERRO, "ARQUIVO_NAO_ENCONTRADO",
                f"{rotulo} não encontrada: {caminho}. "
                "Verifique se a pasta do SharePoint está sincronizada e se o arquivo "
                "foi salvo com o nome combinado."))
        elif not caminho.is_file():
            problemas.append(Problema(ERRO, "CAMINHO_NAO_E_ARQUIVO", f"{caminho}"))
        elif caminho.stat().st_size == 0:
            problemas.append(Problema(
                ERRO, "ARQUIVO_VAZIO",
                f"{rotulo} tem 0 bytes (sincronização incompleta?): {caminho}"))
        elif caminho.suffix.lower() not in _EXTENSOES:
            problemas.append(Problema(
                ERRO, "EXTENSAO_INVALIDA",
                f"{rotulo} precisa ser .xlsx/.xlsm: {caminho.name}"))

    if Path(cfg.base_bi) == Path(cfg.base_fornecedor):
        problemas.append(Problema(
            ERRO, "MESMO_ARQUIVO",
            "A base histórica e a do fornecedor apontam para o mesmo arquivo."))
    return problemas


def arquivo_em_uso(caminho) -> bool:
    """True se outro programa (ex.: Excel aberto) está com o arquivo travado."""
    try:
        with open(caminho, "r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return True


def aguardar_arquivo_livre(caminho, logger):
    """Tenta algumas vezes (com espera) até o arquivo estar livre para gravação."""
    caminho = Path(caminho)
    arquivo_bloqueio = caminho.parent / f"~${caminho.name}"
    if arquivo_bloqueio.exists():
        logger.warning(
            "Existe o arquivo de bloqueio do Excel (%s). Se o arquivo estiver aberto "
            "por você ou por outra pessoa, feche-o.", arquivo_bloqueio.name)

    def _checar():
        if arquivo_em_uso(caminho):
            raise ArquivoEmUso(
                f"O arquivo está em uso por outro programa: {caminho}. "
                "Feche o Excel (ou aguarde a sincronização) e execute novamente.")

    com_tentativas(_checar, f"Verificação de uso de {caminho.name}", logger,
                   excecoes=(ArquivoEmUso,))


# ---------------------------------------------------------------------------
# 2) Estrutura (colunas)
# ---------------------------------------------------------------------------
def validar_estrutura(cfg, base_bi, base_fornecedor) -> List[Problema]:
    p: List[Problema] = []

    if len(base_bi) == 0:
        p.append(Problema(
            ERRO, "BASE_HISTORICA_VAZIA",
            "A base histórica não tem registros (aba errada ou arquivo vazio?)."))
    if len(base_fornecedor) == 0:
        p.append(Problema(
            ERRO, "BASE_FORNECEDOR_VAZIA",
            "O arquivo do fornecedor não tem registros (arquivo incompleto?)."))

    if cfg.coluna_id not in base_bi.columns:
        p.append(Problema(
            ERRO, "ID_AUSENTE_BI",
            f"A coluna '{cfg.coluna_id}' não existe na base histórica."))

    colunas_forn = list(base_fornecedor.columns)
    conjunto = set(colunas_forn)

    # Mapeamento de colunas (renomear do fornecedor para o padrão do BI)
    for origem, destino in cfg.mapeamento_colunas.items():
        if origem in conjunto and destino in conjunto:
            p.append(Problema(
                ERRO, "MAPEAMENTO_AMBIGUO",
                f"O fornecedor enviou '{origem}' e '{destino}' ao mesmo tempo."))
        elif origem not in conjunto and destino not in conjunto:
            p.append(Problema(
                ERRO, "COLUNA_MAPEADA_AUSENTE",
                f"A coluna '{origem}' (vira '{destino}') não veio no arquivo do "
                "fornecedor. O layout pode ter mudado."))

    finais = [cfg.mapeamento_colunas.get(c, c) for c in colunas_forn]
    duplicadas = sorted({c for c in finais if finais.count(c) > 1})
    if duplicadas:
        p.append(Problema(
            ERRO, "COLUNAS_DUPLICADAS_FORNECEDOR",
            f"Colunas repetidas no fornecedor: {duplicadas}"))

    finais_set = set(finais)
    if cfg.coluna_id not in finais_set:
        p.append(Problema(
            ERRO, "ID_AUSENTE_FORNECEDOR",
            f"A coluna '{cfg.coluna_id}' não existe no arquivo do fornecedor."))

    for obrigatoria in cfg.colunas_obrigatorias_fornecedor:
        if obrigatoria not in finais_set:
            p.append(Problema(
                ERRO, "COLUNA_OBRIGATORIA_AUSENTE",
                f"Coluna obrigatória ausente no fornecedor: '{obrigatoria}'."))

    # Colunas da base do BI que o fornecedor não envia
    permitidas = set(cfg.colunas_fora_do_fornecedor)
    ausentes = [c for c in base_bi.columns
                if c not in finais_set and c not in permitidas]
    if ausentes:
        p.append(Problema(
            AVISO, "COLUNAS_AUSENTES_NO_FORNECEDOR",
            f"Colunas da base do BI que não vieram no fornecedor e ficarão vazias nos "
            f"registros novos: {ausentes}. Se isso é esperado (preenchidas à mão ou por "
            f"fórmula), inclua em 'colunas_fora_do_fornecedor' no config.py."))

    # Colunas novas no fornecedor (que serão ignoradas)
    bi_set = set(base_bi.columns)
    novas = [c for c in finais
             if c not in bi_set and not str(c).startswith("Unnamed:")]
    if novas:
        p.append(Problema(
            AVISO, "COLUNAS_NOVAS_NO_FORNECEDOR",
            f"O fornecedor enviou colunas que não existem na base do BI e serão "
            f"ignoradas: {novas}"))
    return p


# ---------------------------------------------------------------------------
# 3) Conteúdo dos registros novos e limites de segurança
# ---------------------------------------------------------------------------
def _amostra(lista, n=8):
    texto = ", ".join(str(x) for x in lista[:n])
    return texto + (f" ... (+{len(lista) - n})" if len(lista) > n else "")


def _tem_texto_nao_numerico(serie: pd.Series) -> bool:
    valores = serie.dropna()
    if valores.empty:
        return False
    return bool(pd.to_numeric(valores, errors="coerce").isna().any())


def _tem_valor_nao_data(serie: pd.Series) -> bool:
    valores = serie.dropna()
    if valores.empty:
        return False
    return not valores.map(lambda v: isinstance(v, (datetime, date))).all()


def validar_conteudo(cfg, base_bi, cmp) -> List[Problema]:
    p: List[Problema] = []
    novos = cmp.novos_registros

    if cmp.qtd_sem_id_fornecedor:
        p.append(Problema(
            ERRO, "FORNECEDOR_SEM_ID",
            f"{cmp.qtd_sem_id_fornecedor} linha(s) do fornecedor sem '{cfg.coluna_id}'. "
            "Sem ID não é possível saber se já existem na base."))

    if cmp.ids_duplicados_conflitantes:
        p.append(Problema(
            ERRO, "ID_DUPLICADO_CONFLITANTE",
            f"IDs repetidos no fornecedor com conteúdo diferente: "
            f"{_amostra(cmp.ids_duplicados_conflitantes)}"))

    if cmp.qtd_duplicatas_exatas_removidas:
        p.append(Problema(
            AVISO, "LINHAS_REPETIDAS_NO_FORNECEDOR",
            f"{cmp.qtd_duplicatas_exatas_removidas} linha(s) 100% repetidas no "
            "fornecedor foram inseridas uma única vez."))

    if cmp.qtd_ids_duplicados_bi:
        p.append(Problema(
            AVISO, "ID_DUPLICADO_NA_BASE_BI",
            f"A base histórica já tem {cmp.qtd_ids_duplicados_bi} ID(s) repetido(s). "
            "Não é causado por esta execução, mas pode distorcer o Power BI."))

    if cmp.qtd_ids_somente_bi:
        limite = cfg.max_percentual_ids_somente_bi * len(base_bi)
        nivel = AVISO if cmp.qtd_ids_somente_bi > limite else INFO
        p.append(Problema(
            nivel, "IDS_SOMENTE_NA_BASE_BI",
            f"{cmp.qtd_ids_somente_bi} ID(s) da base histórica não existem mais no "
            "arquivo do fornecedor (removidos/reemitidos pelo fornecedor?). "
            "Eles são mantidos na base."))

    if cmp.qtd_novos == 0:
        return p

    # --- regras definidas no config ---------------------------------------------
    for coluna in cfg.colunas_nao_nulas:
        if coluna not in novos.columns:
            p.append(Problema(ERRO, "REGRA_COLUNA_INEXISTENTE",
                              f"colunas_nao_nulas: '{coluna}' não existe na base."))
        elif novos[coluna].isna().any():
            p.append(Problema(
                ERRO, "VALOR_OBRIGATORIO_VAZIO",
                f"'{coluna}' vazio em {int(novos[coluna].isna().sum())} registro(s) novo(s)."))

    for coluna, (minimo, maximo) in cfg.regras_intervalo.items():
        if coluna not in novos.columns:
            p.append(Problema(ERRO, "REGRA_COLUNA_INEXISTENTE",
                              f"regras_intervalo: '{coluna}' não existe na base."))
            continue
        numerico = pd.to_numeric(novos[coluna], errors="coerce")
        nao_numerico = numerico.isna() & novos[coluna].notna()
        fora = numerico.notna() & ((numerico < minimo) | (numerico > maximo))
        invalidos = int(nao_numerico.sum() + fora.sum())
        if invalidos:
            p.append(Problema(
                ERRO, "VALOR_FORA_DO_INTERVALO",
                f"'{coluna}' com {invalidos} valor(es) fora de [{minimo}, {maximo}] "
                "ou não numéricos."))

    # --- mudança de padrão (genéricas, não dependem do nome das colunas) --------
    ausentes = set(cmp.colunas_ausentes_fornecedor)
    vazias, tipo_num, tipo_data = [], [], []
    for coluna in base_bi.columns:
        if coluna in ausentes or coluna == cfg.coluna_id:
            continue
        historico, lote = base_bi[coluna], novos[coluna]

        if (len(novos) >= g.DRIFT_MIN_REGISTROS
                and historico.isna().mean() <= g.DRIFT_NULOS_HISTORICO_MAX
                and lote.isna().mean() >= g.DRIFT_NULOS_NOVOS_MIN):
            vazias.append(coluna)

        if (pd.api.types.is_numeric_dtype(historico)
                and not pd.api.types.is_bool_dtype(historico)
                and _tem_texto_nao_numerico(lote)):
            tipo_num.append(coluna)
        elif (pd.api.types.is_datetime64_any_dtype(historico)
                and _tem_valor_nao_data(lote)):
            tipo_data.append(coluna)

    if vazias:
        p.append(Problema(
            AVISO, "COLUNA_VAZIA_NO_LOTE",
            f"Colunas normalmente preenchidas que vieram (quase) vazias neste lote: "
            f"{vazias}. O layout do fornecedor pode ter mudado."))
    if tipo_num:
        p.append(Problema(
            AVISO, "TIPO_DIFERENTE_NUMERICO",
            f"Colunas numéricas no histórico com texto no lote novo: {tipo_num}"))
    if tipo_data:
        p.append(Problema(
            AVISO, "TIPO_DIFERENTE_DATA",
            f"Colunas de data no histórico com valores que não são data no lote novo: "
            f"{tipo_data}"))
    return p


def validar_limites(cfg, qtd_historico, qtd_novos) -> List[Problema]:
    p: List[Problema] = []
    if qtd_novos == 0:
        return p

    if qtd_historico > 0:
        percentual = qtd_novos / qtd_historico
        if percentual > cfg.max_percentual_novos:
            p.append(Problema(
                ERRO, "NOVOS_ACIMA_DO_LIMITE",
                f"{qtd_novos:,} registros novos = {percentual:.0%} da base histórica "
                f"({qtd_historico:,}); o limite é {cfg.max_percentual_novos:.0%}. "
                "Costuma indicar ID em formato diferente ou arquivo errado. Se for uma "
                "carga legítima, aumente 'max_percentual_novos' no config.py."))

    if cfg.max_novos_absoluto is not None and qtd_novos > cfg.max_novos_absoluto:
        p.append(Problema(
            ERRO, "NOVOS_ACIMA_DO_LIMITE_ABSOLUTO",
            f"{qtd_novos:,} registros novos; o limite configurado é "
            f"{cfg.max_novos_absoluto:,}."))
    return p
