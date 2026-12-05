"""Logging do projeto.

- Console + logs/pipeline.log (cronológico, com tudo)
- logs/<arquivo do processo>.log (ads_update.log, ar.log, analise_critica_update.log)
Formato de uma linha por evento, fácil de pesquisar:
    06/10/2026 14:50:49 | INFO    | nps.ads | mensagem
Sem emojis: o console do Windows redirecionado para arquivo pode quebrar com eles.
"""

import logging
import sys
from logging.handlers import RotatingFileHandler
from pathlib import Path

from . import config_global as g

RAIZ = "nps"
_FORMATO = "%(asctime)s | %(levelname)-7s | %(name)-12s | %(message)s"
_FORMATO_DATA = "%d/%m/%Y %H:%M:%S"


def _formatador():
    return logging.Formatter(_FORMATO, _FORMATO_DATA)


def _arquivo(pasta: Path, nome: str):
    handler = RotatingFileHandler(
        pasta / nome, maxBytes=2_000_000, backupCount=5, encoding="utf-8"
    )
    handler.setFormatter(_formatador())
    return handler


def _limpar(logger):
    for handler in list(logger.handlers):
        handler.close()
        logger.removeHandler(handler)


def configurar_logging(pasta_logs=None, nivel=logging.INFO):
    """Configura o logger raiz do projeto (idempotente)."""
    pasta = Path(pasta_logs or g.PASTA_LOGS)
    pasta.mkdir(parents=True, exist_ok=True)

    raiz = logging.getLogger(RAIZ)
    raiz.setLevel(nivel)
    raiz.propagate = False
    _limpar(raiz)

    console = logging.StreamHandler(sys.stdout)
    console.setFormatter(_formatador())
    raiz.addHandler(console)
    raiz.addHandler(_arquivo(pasta, "pipeline.log"))
    return raiz


def obter_logger_processo(chave, arquivo_log):
    """Logger de um processo: grava no arquivo próprio e no console/pipeline.log."""
    if not logging.getLogger(RAIZ).handlers:
        configurar_logging()

    pasta = Path(g.PASTA_LOGS)
    pasta.mkdir(parents=True, exist_ok=True)

    logger = logging.getLogger(f"{RAIZ}.{chave}")
    _limpar(logger)
    logger.addHandler(_arquivo(pasta, arquivo_log))
    return logger
