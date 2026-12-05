"""Trava de instância única: impede duas execuções do pipeline ao mesmo tempo
(por exemplo, a tarefa agendada disparando enquanto você roda manualmente).

Obs.: não usamos os.kill(pid, 0) para checar processo vivo: no Windows isso
ENCERRA o processo em vez de apenas testar. A trava "esquecida" por queda é
ignorada depois de LOCK_EXPIRA_HORAS.
"""

import os
import time
from datetime import datetime
from pathlib import Path

from . import config_global as g
from .resultado import ErroNPS


class ExecucaoEmAndamento(ErroNPS):
    pass


class TravaExecucao:
    def __init__(self, caminho=None, expira_horas=None):
        self.caminho = Path(caminho or g.PASTA_ESTADO / "pipeline.lock")
        self.expira_seg = (expira_horas or g.LOCK_EXPIRA_HORAS) * 3600
        self._criada = False

    def _criar(self):
        descritor = os.open(str(self.caminho), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        with os.fdopen(descritor, "w", encoding="utf-8") as arq:
            arq.write(f"pid={os.getpid()}\niniciado={datetime.now():%d/%m/%Y %H:%M:%S}\n")
        self._criada = True

    def __enter__(self):
        self.caminho.parent.mkdir(parents=True, exist_ok=True)
        try:
            self._criar()
        except FileExistsError:
            idade = time.time() - self.caminho.stat().st_mtime
            if idade < self.expira_seg:
                raise ExecucaoEmAndamento(
                    "Já existe uma execução do pipeline em andamento "
                    f"(trava criada há {int(idade // 60)} min: {self.caminho}). "
                    "Se tiver certeza de que não há outra execução, apague esse arquivo."
                )
            self.caminho.unlink()   # trava velha/esquecida
            self._criar()
        return self

    def __exit__(self, *_):
        if self._criada:
            try:
                self.caminho.unlink()
            except FileNotFoundError:
                pass
        return False
