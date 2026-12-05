"""Atualização automática da base NPS B2C DMA.

Execução avulsa (interativa, pergunta S/N antes de inserir):
    python -m src.ads_update.atualizar
"""

from src.ads_update.config import CONFIG
from src.shared.motor import executar_processo


def executar(interativo=False, simular=False, **kwargs):
    return executar_processo(CONFIG, interativo=interativo, simular=simular, **kwargs)


if __name__ == "__main__":
    executar(interativo=True)
