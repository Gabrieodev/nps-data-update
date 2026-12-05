"""Pipeline de atualização das bases NPS.

Uso:
    python pipeline_nps.py                 # interativo: pergunta S/N antes de inserir
    python pipeline_nps.py --simular       # só analisa e mostra o que seria inserido
    python pipeline_nps.py --auto          # sem perguntas (Agendador de Tarefas)
    python pipeline_nps.py --auto --somente ads ar

Códigos de saída (aparecem em "Resultado da última execução" no Agendador):
    0 = tudo certo (inclui "nenhum registro novo")
    1 = algum processo falhou ou foi bloqueado por validação
    2 = já existe outra execução em andamento
    3 = concluído, mas com avisos para revisar
"""

import argparse
import csv
import logging
import sys
from datetime import datetime

from src.ads_update.atualizar import executar as executar_ads
from src.analise_critica.atualizar import executar as executar_analise
from src.ar_update.atualizar import executar as executar_ar
from src.shared import config_global as g
from src.shared.lock import ExecucaoEmAndamento, TravaExecucao
from src.shared.logger import configurar_logging
from src.shared.notificacao import enviar_email
from src.shared.resultado import (
    ATUALIZADO, AVISO, PULADO, ResultadoProcesso,
)

ORDEM = ("ads", "ar", "analise")
ROTULOS = {"ads": "B2C DMA", "ar": "NPS AR", "analise": "Análise Crítica"}


def _executar_seguro(chave, funcao, log, **kwargs):
    """Um processo nunca derruba os demais (mesma lógica do pipeline original)."""
    try:
        return funcao(**kwargs)
    except Exception as erro:
        log.exception("Erro não tratado no processo %s", ROTULOS[chave])
        resultado = ResultadoProcesso(processo=ROTULOS[chave])
        resultado.status = "FALHA"
        resultado.mensagem = f"Erro inesperado: {erro!r}"
        return resultado


def executar_pipeline(selecionados, interativo, simular, log):
    resultados = {}
    for chave in ORDEM:
        if chave not in selecionados:
            continue
        log.info("")
        log.info("##### %s #####", ROTULOS[chave])

        if chave == "analise":
            ads = resultados.get("ads")
            if (g.ANALISE_CRITICA_SOMENTE_SE_ADS_ATUALIZOU and "ads" in selecionados
                    and not (ads and ads.status == ATUALIZADO)):
                r = ResultadoProcesso(processo=ROTULOS[chave], status=PULADO,
                                      mensagem="B2C DMA não inseriu registros nesta execução.")
                log.info("Análise Crítica não será atualizada: %s", r.mensagem)
                resultados[chave] = r
                continue
            resultados[chave] = _executar_seguro(chave, executar_analise, log, simular=simular)
        else:
            funcao = executar_ads if chave == "ads" else executar_ar
            resultados[chave] = _executar_seguro(
                chave, funcao, log, interativo=interativo, simular=simular)
    return resultados


def _linhas_resumo(resultados):
    linhas = []
    for r in resultados.values():
        detalhe = (f"hist={r.qtd_historico:,} forn={r.qtd_fornecedor:,} "
                   f"novos={r.qtd_novos:,} inseridos={r.qtd_inseridos:,}"
                   if r.qtd_historico else "")
        linhas.append(f"{r.processo:<16} {r.status:<11} {detalhe}")
        if r.mensagem:
            linhas.append(f"{'':<16} {r.mensagem}")
        for problema in r.problemas:
            if problema.nivel in ("ERRO", "AVISO"):
                linhas.append(f"{'':<16} {problema}")
    return linhas


def _registrar_historico(resultados, modo, log):
    arquivo = g.PASTA_LOGS / "historico_execucoes.csv"
    try:
        novo = not arquivo.exists()
        with open(arquivo, "a", newline="", encoding="utf-8-sig") as f:
            escritor = csv.writer(f, delimiter=";")
            if novo:
                escritor.writerow(["data_hora", "modo", "processo", "status",
                                   "historico", "fornecedor", "novos", "inseridos",
                                   "avisos", "erros", "duracao_s", "mensagem"])
            for r in resultados.values():
                escritor.writerow([
                    f"{datetime.now():%d/%m/%Y %H:%M:%S}", modo, r.processo, r.status,
                    r.qtd_historico, r.qtd_fornecedor, r.qtd_novos, r.qtd_inseridos,
                    sum(p.nivel == AVISO for p in r.problemas),
                    sum(p.nivel == "ERRO" for p in r.problemas),
                    f"{r.duracao_seg:.1f}", r.mensagem])
    except OSError as erro:      # ex.: CSV aberto no Excel
        log.warning("Não foi possível gravar o histórico (%s): %s", arquivo.name, erro)


def _codigo_saida(resultados):
    if any(r.falhou for r in resultados.values()):
        return 1
    if any(r.tem_aviso for r in resultados.values()):
        return 3
    return 0


def _notificar(resultados, codigo, log):
    inseriu = any(r.status == ATUALIZADO for r in resultados.values())
    if codigo == 0 and not (inseriu and g.EMAIL_NOTIFICAR_SUCESSO):
        return
    situacao = {0: "OK", 1: "ERRO", 3: "AVISO"}.get(codigo, "INFO")
    corpo = "\n".join(_linhas_resumo(resultados)) + f"\n\nLogs: {g.PASTA_LOGS}"
    enviar_email(f"[NPS] Atualização das bases: {situacao}", corpo, log)


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Atualização das bases NPS")
    modo = parser.add_mutually_exclusive_group()
    modo.add_argument("--auto", action="store_true",
                      help="não pergunta nada (Agendador de Tarefas)")
    modo.add_argument("--simular", action="store_true",
                      help="só analisa; não altera nenhuma base")
    parser.add_argument("--somente", nargs="+", choices=ORDEM, default=list(ORDEM),
                        help="executa só estes processos")
    args = parser.parse_args(argv)

    for fluxo in (sys.stdout, sys.stderr):
        try:
            fluxo.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    configurar_logging()
    log = logging.getLogger("nps.pipeline")
    interativo = not args.auto and not args.simular
    nome_modo = "SIMULAÇÃO" if args.simular else ("AUTOMÁTICO" if args.auto else "INTERATIVO")

    log.info("=" * 80)
    log.info("PIPELINE DE ATUALIZAÇÃO NPS | modo %s | processos: %s",
             nome_modo, ", ".join(args.somente))
    log.info("=" * 80)

    try:
        with TravaExecucao():
            resultados = executar_pipeline(
                args.somente, interativo=interativo, simular=args.simular, log=log)
    except ExecucaoEmAndamento as erro:
        log.error("%s", erro)
        return 2

    log.info("")
    log.info("=" * 80)
    log.info("PIPELINE FINALIZADO")
    for linha in _linhas_resumo(resultados):
        log.info(linha)
    log.info("=" * 80)

    codigo = _codigo_saida(resultados)
    if not args.simular:
        _registrar_historico(resultados, nome_modo, log)
        _notificar(resultados, codigo, log)
    log.info("Código de saída: %d", codigo)
    return codigo


if __name__ == "__main__":
    sys.exit(main())
