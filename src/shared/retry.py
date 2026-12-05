"""Repetição de operações que falham por arquivo travado/sincronizando."""

import time

from . import config_global as g

# Em variável própria para os testes poderem trocar por uma função instantânea.
_dormir = time.sleep


def com_tentativas(funcao, descricao, logger, *, excecoes=(Exception,),
                   tentativas=None, espera=None):
    """Executa `funcao()`; se lançar uma das `excecoes`, espera e tenta de novo.

    Na última tentativa a exceção original é relançada.
    """
    tentativas = tentativas or g.TENTATIVAS_ACESSO
    espera = g.ESPERA_ENTRE_TENTATIVAS_SEG if espera is None else espera

    ultimo_erro = None
    for numero in range(1, tentativas + 1):
        try:
            return funcao()
        except excecoes as erro:
            ultimo_erro = erro
            if numero < tentativas:
                logger.warning(
                    "%s falhou (tentativa %d/%d): %s | nova tentativa em %ds",
                    descricao, numero, tentativas, erro, espera,
                )
                _dormir(espera)
    raise ultimo_erro
