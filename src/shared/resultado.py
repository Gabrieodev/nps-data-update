"""Tipos de resultado e exceções compartilhados."""

from dataclasses import dataclass, field
from typing import List

ERRO = "ERRO"      # bloqueia a gravação
AVISO = "AVISO"    # não bloqueia (exceto se AUTO_BLOQUEAR_SE_AVISO)
INFO = "INFO"      # apenas informativo

# Status finais de um processo
ATUALIZADO = "ATUALIZADO"
SEM_NOVOS = "SEM_NOVOS"
SIMULACAO = "SIMULACAO"
CANCELADO = "CANCELADO"
BLOQUEADO = "BLOQUEADO"
FALHA = "FALHA"
PULADO = "PULADO"

STATUS_COM_FALHA = (BLOQUEADO, FALHA)


class ErroNPS(Exception):
    """Erro esperado do projeto (mensagem já é amigável)."""


class ArquivoEmUso(ErroNPS):
    """Arquivo travado por outro programa mesmo após as tentativas."""


class ErroGravacao(ErroNPS):
    """Falha ao gravar no Excel.

    arquivo_possivelmente_alterado = False  -> falhou ANTES de salvar
        (o arquivo no disco continua exatamente como estava).
    arquivo_possivelmente_alterado = True   -> o salvamento aconteceu ou
        falhou no meio; o backup deve ser restaurado.
    """

    def __init__(self, mensagem, arquivo_possivelmente_alterado=False):
        super().__init__(mensagem)
        self.arquivo_possivelmente_alterado = arquivo_possivelmente_alterado


@dataclass
class Problema:
    nivel: str
    codigo: str
    mensagem: str

    def __str__(self):
        return f"[{self.nivel}] {self.codigo}: {self.mensagem}"


@dataclass
class ResultadoProcesso:
    processo: str
    status: str = PULADO
    mensagem: str = ""
    qtd_historico: int = 0
    qtd_fornecedor: int = 0
    qtd_novos: int = 0
    qtd_inseridos: int = 0
    duracao_seg: float = 0.0
    problemas: List[Problema] = field(default_factory=list)

    @property
    def tem_erro(self):
        return any(p.nivel == ERRO for p in self.problemas)

    @property
    def tem_aviso(self):
        return any(p.nivel == AVISO for p in self.problemas)

    @property
    def falhou(self):
        return self.status in STATUS_COM_FALHA
