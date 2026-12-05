"""Atualização (RefreshAll) da Base de Análise Crítica.

Mesmo comportamento do projeto original (RefreshAll + aguardar consultas +
salvar), com: backup antes, tentativas quando o arquivo está em uso (o log de
10/11 mostra exatamente essa falha), Excel em instância própria, conferência
da tabela antes de salvar e restauração do backup se o arquivo ficar inválido.

Execução avulsa:
    python -m src.analise_critica.atualizar
"""

import time

from src.analise_critica.config import BASE_ANALISE_CRITICA, NOME_TABELA_ANALISE_CRITICA
from src.shared.backup import criar_backup, restaurar_backup, testar_integridade
from src.shared.excel_writer import abrir_workbook, criar_excel, desativar_autosave, fechar_excel
from src.shared.logger import obter_logger_processo
from src.shared.resultado import (
    ATUALIZADO, AVISO, FALHA, SIMULACAO, ErroGravacao, ErroNPS, Problema,
    ResultadoProcesso,
)
from src.shared.validacoes import aguardar_arquivo_livre

CHAVE = "analise_critica"
NOME = "Análise Crítica"
ARQUIVO_LOG = "analise_critica_update.log"


def _linhas_da_tabela(wb, nome_tabela):
    """Quantidade de linhas da tabela (None se não achar/não conferir)."""
    if not nome_tabela:
        return None
    try:
        for aba in wb.Worksheets:
            for tabela in aba.ListObjects:
                if tabela.Name == nome_tabela:
                    return tabela.ListRows.Count
    except Exception:
        return None
    return None


def atualizar_analise_critica(simular=False, excel_factory=None, caminho=None,
                              nome_tabela=NOME_TABELA_ANALISE_CRITICA):
    inicio = time.monotonic()
    log = obter_logger_processo(CHAVE, ARQUIVO_LOG)
    resultado = ResultadoProcesso(processo=NOME)
    caminho = caminho or BASE_ANALISE_CRITICA
    log.info("=" * 60)
    log.info("ATUALIZAÇÃO DA BASE DE ANÁLISE CRÍTICA")
    log.info("=" * 60)

    excel = wb = None
    backup = None
    salvou = False
    try:
        if not caminho.exists():
            raise ErroNPS(f"Base de Análise Crítica não encontrada: {caminho}")
        if simular:
            resultado.status = SIMULACAO
            resultado.mensagem = "Simulação: a Análise Crítica seria atualizada (RefreshAll)."
            log.info(resultado.mensagem)
            return resultado

        aguardar_arquivo_livre(caminho, log)

        backup = criar_backup(caminho, CHAVE, log)

        try:
            excel = (excel_factory or criar_excel)()
            excel.Visible = False
            excel.DisplayAlerts = False
        except Exception as erro:
            raise ErroNPS(f"Não foi possível iniciar o Excel: {erro}") from erro

        wb = abrir_workbook(excel, caminho, log)
        desativar_autosave(wb, log)

        antes = _linhas_da_tabela(wb, nome_tabela)

        # Equivalente ao botão "Atualizar Tudo" do Excel
        wb.RefreshAll()
        # Aguarda Power Query/conexões terminarem
        excel.CalculateUntilAsyncQueriesDone()

        depois = _linhas_da_tabela(wb, nome_tabela)
        if antes is not None and depois is not None:
            log.info("Linhas da tabela %s: antes=%s depois=%s", nome_tabela, antes, depois)
            if antes > 0 and depois == 0:
                raise ErroGravacao(
                    f"A tabela '{nome_tabela}' ficou vazia após a atualização "
                    "(consulta com erro?). Nada foi salvo.")
            if depois < antes:
                resultado.problemas.append(Problema(
                    AVISO, "TABELA_REDUZIU",
                    f"A tabela '{nome_tabela}' tinha {antes} linhas e ficou com {depois}."))
                log.warning(resultado.problemas[-1].mensagem)
        else:
            log.info("Tabela '%s' não localizada: conferência de linhas ignorada.", nome_tabela)

        salvou = True
        wb.Save()
        fechar_excel(excel, wb, log)
        excel = wb = None

        testar_integridade(caminho)
        resultado.status = ATUALIZADO
        resultado.mensagem = "Base de Análise Crítica atualizada com sucesso."
        log.info(resultado.mensagem)

    except Exception as erro:
        resultado.status = FALHA
        resultado.mensagem = str(erro)
        log.error("FALHA ao atualizar a Análise Crítica: %s", erro)
        if backup is not None and (salvou or getattr(erro, "arquivo_possivelmente_alterado", False)):
            fechar_excel(excel, wb, log)
            excel = wb = None
            try:
                restaurar_backup(backup, caminho, log)
            except Exception as erro_restauro:
                log.error("Também falhou a restauração do backup: %s", erro_restauro)
    finally:
        fechar_excel(excel, wb, log)
        resultado.duracao_seg = time.monotonic() - inicio
        log.info("Fim do processo %s: %s (%.1fs)", NOME, resultado.status, resultado.duracao_seg)
    return resultado


def executar(simular=False, **kwargs):
    return atualizar_analise_critica(simular=simular, **kwargs)


if __name__ == "__main__":
    atualizar_analise_critica()
