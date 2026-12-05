"""Backup da base antes de qualquer gravação, com retenção e restauração."""

import shutil
import zipfile
from datetime import datetime
from pathlib import Path

from . import config_global as g
from .resultado import ErroNPS
from .retry import com_tentativas


def _testar_zip(caminho: Path):
    """Arquivos .xlsx/.xlsm são ZIPs: se o ZIP está íntegro, o arquivo abre."""
    if caminho.suffix.lower() not in (".xlsx", ".xlsm"):
        return
    with zipfile.ZipFile(caminho) as zf:
        if zf.testzip() is not None:
            raise ErroNPS(f"Arquivo corrompido (ZIP inválido): {caminho}")


def testar_integridade(caminho: Path):
    try:
        _testar_zip(Path(caminho))
    except zipfile.BadZipFile as erro:
        raise ErroNPS(f"Arquivo corrompido (não é um .xlsx válido): {caminho} | {erro}")


def criar_backup(origem, chave, logger) -> Path:
    origem = Path(origem)
    pasta = Path(g.PASTA_BACKUPS) / chave
    pasta.mkdir(parents=True, exist_ok=True)

    tamanho = origem.stat().st_size
    livre = shutil.disk_usage(pasta).free
    if livre < tamanho * 3:
        raise ErroNPS(
            f"Pouco espaço em disco para backup ({livre // 1_048_576} MB livres, "
            f"base com {tamanho // 1_048_576} MB)."
        )

    carimbo = datetime.now().strftime("%Y%m%d_%H%M%S")
    destino = pasta / f"{origem.stem}__{carimbo}{origem.suffix}"
    contador = 1
    while destino.exists():
        destino = pasta / f"{origem.stem}__{carimbo}_{contador}{origem.suffix}"
        contador += 1

    com_tentativas(
        lambda: shutil.copy2(origem, destino),
        "Cópia de backup", logger, excecoes=(OSError,),
    )

    if destino.stat().st_size != tamanho:
        raise ErroNPS(f"Backup incompleto (tamanho diferente do original): {destino}")
    testar_integridade(destino)

    logger.info("Backup criado: %s", destino)
    _podar(pasta, origem, logger)
    return destino


def _podar(pasta: Path, origem: Path, logger):
    backups = sorted(pasta.glob(f"{origem.stem}__*{origem.suffix}"))
    excedentes = backups[: max(0, len(backups) - g.BACKUPS_MANTIDOS)]
    for antigo in excedentes:
        try:
            antigo.unlink()
        except OSError as erro:
            logger.warning("Não foi possível apagar backup antigo %s: %s", antigo, erro)


def restaurar_backup(backup, destino, logger):
    backup, destino = Path(backup), Path(destino)
    com_tentativas(
        lambda: shutil.copy2(backup, destino),
        "Restauração do backup", logger, excecoes=(OSError,),
    )
    logger.error("Base restaurada a partir do backup: %s", backup)
