"""Fluxo comum de atualização de uma base NPS (B2C DMA, AR...).

Ordem (qualquer ERRO interrompe antes de tocar na base):
  1. Verifica arquivos        5. Valida conteúdo e limites
  2. Lê as bases              6. Decide (simular / perguntar / automático)
  3. Valida a estrutura       7. Backup -> grava -> confere -> (restaura se falhar)
  4. Compara pelo ID
"""

import time
from datetime import datetime
from pathlib import Path

from . import config_global as g
from .backup import criar_backup, restaurar_backup, testar_integridade
from .consolidacao import identificar_novos_registros, normalizar_chave
from .excel_writer import inserir_novos_registros
from .leitura import carregar_bases, ler_excel
from .logger import obter_logger_processo
from .resultado import (
    ATUALIZADO, AVISO, BLOQUEADO, CANCELADO, ERRO, FALHA, SEM_NOVOS, SIMULACAO,
    ErroGravacao, ErroNPS, Problema, ResultadoProcesso,
)
from .validacoes import (
    aguardar_arquivo_livre, validar_conteudo, validar_estrutura,
    validar_limites, verificar_arquivos,
)

_NIVEL_LOG = {"ERRO": "error", "AVISO": "warning", "INFO": "info"}


def _registrar(problemas, resultado, log):
    for problema in problemas:
        resultado.problemas.append(problema)
        getattr(log, _NIVEL_LOG[problema.nivel])("%s: %s", problema.codigo, problema.mensagem)


def _bloquear(resultado, log, motivo):
    resultado.status = BLOQUEADO
    resultado.mensagem = motivo
    log.error("PROCESSO BLOQUEADO: %s | Nenhuma alteração foi feita na base.", motivo)


def verificar_arquivo_gravado(cfg, colunas_bi, chaves_antes, chaves_novos, qtd_historico, log):
    """Relê o arquivo que ficou no disco e confere se está íntegro e completo."""
    testar_integridade(cfg.base_bi)
    try:
        depois = ler_excel(cfg.base_bi, cfg.aba_bi, cfg.linha_cabecalho_bi,
                           "a base gravada (conferência)", log)
    except ErroNPS as erro:
        raise ErroGravacao(f"A base gravada não pôde ser relida: {erro}",
                           arquivo_possivelmente_alterado=True)

    esperado = qtd_historico + len(chaves_novos)
    if len(depois) != esperado:
        raise ErroGravacao(
            f"Conferência pós-gravação: a base tem {len(depois):,} registros, esperado "
            f"{esperado:,}.", arquivo_possivelmente_alterado=True)
    if list(depois.columns) != list(colunas_bi):
        raise ErroGravacao("Conferência pós-gravação: as colunas da base mudaram.",
                           arquivo_possivelmente_alterado=True)

    ids_depois = set(normalizar_chave(depois[cfg.coluna_id]).dropna())
    if not chaves_antes <= ids_depois:
        raise ErroGravacao(
            "Conferência pós-gravação: IDs que existiam na base sumiram.",
            arquivo_possivelmente_alterado=True)
    if not set(chaves_novos) <= ids_depois:
        raise ErroGravacao(
            "Conferência pós-gravação: IDs novos não aparecem na base salva.",
            arquivo_possivelmente_alterado=True)


def _resumo(log, nome, qtd_bi, qtd_forn, qtd_novos):
    log.info("-" * 60)
    log.info("RESUMO DA EXECUÇÃO - %s", nome)
    log.info("Registros na base histórica : %s", f"{qtd_bi:,}")
    log.info("Registros na base recebida  : %s", f"{qtd_forn:,}")
    log.info("Novos registros encontrados : %s", f"{qtd_novos:,}")
    log.info("-" * 60)


def _informar_arquivo(log, rotulo, caminho):
    modificado = datetime.fromtimestamp(Path(caminho).stat().st_mtime)
    log.info("%s: %s (modificado em %s)", rotulo, Path(caminho).name,
             f"{modificado:%d/%m/%Y %H:%M}")


def executar_processo(cfg, *, interativo=False, simular=False,
                      excel_factory=None, perguntar=input) -> ResultadoProcesso:
    inicio = time.monotonic()
    log = obter_logger_processo(cfg.chave, cfg.arquivo_log)
    resultado = ResultadoProcesso(processo=cfg.nome)
    modo = "SIMULAÇÃO" if simular else ("INTERATIVO" if interativo else "AUTOMÁTICO")
    log.info("=" * 60)
    log.info("ATUALIZAÇÃO DA BASE NPS %s | modo %s", cfg.nome, modo)
    log.info("=" * 60)

    try:
        _executar(cfg, resultado, log, interativo, simular, excel_factory, perguntar)
    except ErroNPS as erro:
        resultado.status = FALHA
        resultado.mensagem = str(erro)
        log.error("FALHA: %s", erro)
    except Exception as erro:       # nunca deixa um erro inesperado derrubar o pipeline
        resultado.status = FALHA
        resultado.mensagem = f"Erro inesperado: {erro!r}"
        log.exception("ERRO INESPERADO")
    finally:
        resultado.duracao_seg = time.monotonic() - inicio
        log.info("Fim do processo %s: %s (%.1fs)", cfg.nome, resultado.status,
                 resultado.duracao_seg)
    return resultado


def _executar(cfg, resultado, log, interativo, simular, excel_factory, perguntar):
    # 1) Arquivos
    log.info("[1/5] Verificando arquivos...")
    _registrar(verificar_arquivos(cfg), resultado, log)
    if resultado.tem_erro:
        return _bloquear(resultado, log, "arquivos ausentes ou inválidos")
    _informar_arquivo(log, "Base do fornecedor", cfg.base_fornecedor)
    _informar_arquivo(log, "Base histórica   ", cfg.base_bi)

    # 2) Leitura
    log.info("[2/5] Carregando bases...")
    base_bi, base_fornecedor = carregar_bases(cfg, log)
    resultado.qtd_historico = len(base_bi)
    resultado.qtd_fornecedor = len(base_fornecedor)

    # 3) Estrutura
    log.info("[3/5] Validando estrutura das colunas...")
    _registrar(validar_estrutura(cfg, base_bi, base_fornecedor), resultado, log)
    if resultado.tem_erro:
        return _bloquear(resultado, log, "estrutura das bases incompatível")

    # 4) Comparação
    log.info("[4/5] Comparando registros pelo ID '%s'...", cfg.coluna_id)
    comparacao = identificar_novos_registros(
        base_bi, base_fornecedor, cfg.coluna_id, cfg.mapeamento_colunas)
    resultado.qtd_novos = comparacao.qtd_novos

    # 5) Conteúdo e limites
    log.info("[5/5] Validando conteúdo dos registros novos...")
    _registrar(validar_conteudo(cfg, base_bi, comparacao), resultado, log)
    _registrar(validar_limites(cfg, len(base_bi), comparacao.qtd_novos), resultado, log)
    _resumo(log, cfg.nome, len(base_bi), len(base_fornecedor), comparacao.qtd_novos)

    if resultado.tem_erro:
        return _bloquear(resultado, log, "validações de conteúdo falharam")

    if comparacao.qtd_novos == 0:
        resultado.status = SEM_NOVOS
        resultado.mensagem = "Nenhum novo registro encontrado. Base já atualizada."
        log.info(resultado.mensagem)
        return

    if simular:
        resultado.status = SIMULACAO
        resultado.mensagem = (f"Simulação: {comparacao.qtd_novos:,} registros seriam "
                              "inseridos. Nada foi alterado.")
        log.info(resultado.mensagem)
        return

    if interativo:
        resposta = perguntar(
            f"\nDeseja inserir os registros da nova pesquisa NPS {cfg.nome} "
            "na base oficial? (S/N): ").strip().upper()
        if resposta != "S":
            resultado.status = CANCELADO
            resultado.mensagem = (f"Operação cancelada pelo usuário. Novos registros "
                                  f"identificados: {comparacao.qtd_novos}")
            log.info(resultado.mensagem)
            return
    elif g.AUTO_BLOQUEAR_SE_AVISO and resultado.tem_aviso:
        return _bloquear(resultado, log, "há avisos e AUTO_BLOQUEAR_SE_AVISO está ligado")

    # 7) Backup -> gravação -> conferência
    aguardar_arquivo_livre(cfg.base_bi, log)
    backup = criar_backup(cfg.base_bi, cfg.chave, log)

    chaves_antes = set(normalizar_chave(base_bi[cfg.coluna_id]).dropna())
    colunas_bi = list(comparacao.novos_registros.columns)
    try:
        gravacao = inserir_novos_registros(
            cfg, comparacao.novos_registros, comparacao.chaves_novos,
            len(base_bi), log, excel_factory)
        verificar_arquivo_gravado(cfg, colunas_bi, chaves_antes,
                                  comparacao.chaves_novos, len(base_bi), log)
    except Exception as erro:
        alterado = getattr(erro, "arquivo_possivelmente_alterado", True)
        if alterado:
            restaurar_backup(backup, cfg.base_bi, log)
            raise ErroNPS(f"{erro} | A base foi restaurada do backup ({backup.name}); "
                          "nenhum registro foi inserido.") from erro
        raise ErroNPS(f"{erro} | A base não foi alterada.") from erro

    _registrar([Problema(AVISO, "CONFERENCIA_GRAVACAO", aviso)
                for aviso in gravacao.avisos], resultado, log)

    resultado.qtd_inseridos = gravacao.linhas_inseridas
    resultado.status = ATUALIZADO
    resultado.mensagem = f"{gravacao.linhas_inseridas:,} novos registros inseridos."
    log.info("Atualização concluída com sucesso | Base histórica: %d | Base recebida: %d "
             "| Novos registros: %d", len(base_bi), len(base_fornecedor),
             gravacao.linhas_inseridas)
    log.info("[OK] Base histórica atualizada e pronta para o Power BI.")
