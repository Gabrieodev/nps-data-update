"""Gravação dos novos registros na base do BI via Excel (COM).

Continua usando o Excel (como no projeto original) para preservar formatação,
tabelas, consultas do Power Query e conexões da base. O que mudou:

- O Excel é uma instância NOVA e invisível (DispatchEx): nunca fecha o Excel
  que você está usando.
- O arquivo só é SALVO depois de passar nas verificações. Se algo falhar antes,
  fecha SEM salvar e o arquivo no disco continua intacto. (O original fazia
  Close(SaveChanges=True) no `finally`, então uma falha no meio gravava a
  inserção pela metade.)
- Confere o cabeçalho da planilha e a posição da última linha antes de escrever.
- Grava por coluna (em bloco) em vez de célula a célula: bem mais rápido e
  com menos chance de parar no meio.
- Colunas totalmente vazias nos registros novos NÃO são escritas, para não
  apagar fórmulas/preenchimento automático de tabela.
- Textos que o Excel interpretaria como fórmula ("=...") ou perderiam zeros à
  esquerda ("00123") são protegidos.
"""

import math
import re
from dataclasses import dataclass, field
from datetime import date, datetime, time
from typing import List

import numpy as np
import pandas as pd

from . import config_global as g
from .consolidacao import normalizar_chave
from .resultado import ErroGravacao
from .retry import com_tentativas

XL_UP = -4162   # xlUp

_RE_NUMERO_SIMPLES = re.compile(r"^[+-]?\d+([.,]\d+)?$")
_RE_ZERO_ESQUERDA = re.compile(r"^0\d+$")


@dataclass
class ResultadoGravacao:
    linhas_inseridas: int
    ultima_linha_antes: int
    ultima_linha_depois: int
    avisos: List[str] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Conversão de valores pandas/numpy -> tipos que o Excel (COM) aceita
# ---------------------------------------------------------------------------
def _proteger_texto(texto: str) -> str:
    if not texto:
        return texto
    if texto[0] in "=+-@" and not _RE_NUMERO_SIMPLES.match(texto):
        return "'" + texto
    if _RE_ZERO_ESQUERDA.match(texto):
        return "'" + texto
    return texto


def valor_para_excel(valor):
    if valor is None:
        return None
    try:
        if pd.isna(valor):
            return None
    except (TypeError, ValueError):
        pass

    if isinstance(valor, (bool, np.bool_)):
        return bool(valor)
    if isinstance(valor, pd.Timestamp):
        return valor.to_pydatetime().replace(tzinfo=None)
    if isinstance(valor, np.integer):
        valor = int(valor)
    if isinstance(valor, np.floating):
        valor = float(valor)
    if isinstance(valor, int):
        if -2**31 <= valor < 2**31:
            return valor
        return float(valor) if abs(valor) <= 2**53 else str(valor)
    if isinstance(valor, float):
        return valor if math.isfinite(valor) else None
    if isinstance(valor, datetime):
        return valor.replace(tzinfo=None)
    if isinstance(valor, date):
        return datetime(valor.year, valor.month, valor.day)
    if isinstance(valor, time):
        return (valor.hour * 3600 + valor.minute * 60 + valor.second) / 86400
    if isinstance(valor, str):
        return _proteger_texto(valor)
    return str(valor)


def _montar_colunas(novos: pd.DataFrame):
    return [[valor_para_excel(v) for v in novos[c].tolist()] for c in novos.columns]


# ---------------------------------------------------------------------------
# Leitura/escrita de blocos (a API COM devolve escalar quando é 1 célula)
# ---------------------------------------------------------------------------
def _bloco_coluna(ws, coluna, linha_ini, linha_fim):
    return ws.Range(ws.Cells(linha_ini, coluna), ws.Cells(linha_fim, coluna))


def _ler_coluna(ws, coluna, linha_ini, linha_fim):
    valor = _bloco_coluna(ws, coluna, linha_ini, linha_fim).Value
    if linha_ini == linha_fim:
        return [valor]
    return [linha[0] for linha in valor]


def _escrever_coluna(ws, coluna, linha_ini, valores):
    bloco = _bloco_coluna(ws, coluna, linha_ini, linha_ini + len(valores) - 1)
    bloco.Value = valores[0] if len(valores) == 1 else tuple((v,) for v in valores)


def _ultima_linha(ws, coluna):
    return ws.Cells(ws.Rows.Count, coluna).End(XL_UP).Row


# ---------------------------------------------------------------------------
# Conferência célula a célula (só gera AVISO; nunca bloqueia)
# ---------------------------------------------------------------------------
def _iguais(esperado, lido) -> bool:
    if isinstance(esperado, str) and esperado.startswith("'"):
        esperado = esperado[1:]
    if esperado is None:
        return lido is None or lido == ""
    if isinstance(esperado, bool):
        return lido == esperado
    if isinstance(esperado, (int, float)):
        return (isinstance(lido, (int, float)) and not isinstance(lido, bool)
                and abs(float(lido) - float(esperado)) <= 1e-9 * max(1.0, abs(float(esperado))))
    if isinstance(esperado, datetime):
        if not isinstance(lido, datetime):
            return False
        return abs((esperado.replace(tzinfo=None) - lido.replace(tzinfo=None)).total_seconds()) < 1
    if isinstance(esperado, str):
        if isinstance(lido, (int, float)) and not isinstance(lido, bool):
            # Texto numérico que o Excel converte em número: comportamento esperado.
            try:
                return abs(float(esperado.replace(",", ".")) - float(lido)) < 1e-9
            except ValueError:
                return False
        return lido == esperado
    return str(lido) == str(esperado)


def _conferir_celulas(ws, nomes_colunas, colunas_valores, primeira, ultima_nova) -> List[str]:
    avisos = []
    try:
        divergentes = {}
        for indice, valores in enumerate(colunas_valores, start=1):
            if all(v is None for v in valores):
                continue
            lidos = _ler_coluna(ws, indice, primeira, ultima_nova)
            qtd = sum(1 for e, l in zip(valores, lidos) if not _iguais(e, l))
            if qtd:
                divergentes[nomes_colunas[indice - 1]] = qtd
        if divergentes:
            detalhe = ", ".join(f"'{c}' ({q} célula(s))" for c, q in divergentes.items())
            avisos.append(
                "Conferência pós-gravação: valores diferentes do enviado pelo "
                f"fornecedor em: {detalhe}. Verifique texto muito longo, datas ou erros "
                "de fórmula nessas colunas.")
    except Exception as erro:   # a conferência nunca pode derrubar a gravação
        avisos.append(f"Não foi possível conferir célula a célula após gravar: {erro}")
    return avisos


def _avisar_tabelas(ws, ultima_antes, ultima_depois) -> List[str]:
    """Se a aba tem uma Tabela do Excel que terminava na antiga última linha e
    não cobre as novas, o Power BI (que lê a tabela) não veria os registros."""
    avisos = []
    try:
        for tabela in ws.ListObjects:
            intervalo = tabela.Range
            ultima_tabela = intervalo.Row + intervalo.Rows.Count - 1
            if ultima_antes <= ultima_tabela < ultima_depois:
                avisos.append(
                    f"A tabela '{tabela.Name}' termina na linha {ultima_tabela}, mas os "
                    f"registros novos vão até a linha {ultima_depois}. Confira se o "
                    "Power BI lê a tabela (e não a aba) e expanda a tabela se necessário.")
    except Exception:
        pass
    return avisos


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------
def criar_excel():
    """Nova instância invisível do Excel (nunca reaproveita o Excel aberto)."""
    import win32com.client as win32   # import tardio: só existe no Windows
    return win32.DispatchEx("Excel.Application")


def abrir_workbook(excel, caminho, logger):
    def _abrir():
        wb = excel.Workbooks.Open(str(caminho))
        if wb.ReadOnly:
            try:
                wb.Close(SaveChanges=False)
            finally:
                raise OSError(
                    "o arquivo abriu como SOMENTE LEITURA (em uso por outra pessoa "
                    "ou processo)")
        return wb

    try:
        return com_tentativas(_abrir, f"Abertura de {caminho.name} no Excel", logger)
    except Exception as erro:
        raise ErroGravacao(f"Não foi possível abrir o arquivo no Excel: {erro}") from erro


def desativar_autosave(wb, logger):
    """Em arquivos do OneDrive/SharePoint o AutoSave poderia salvar cada alteração
    antes das verificações. Propriedade só existe em versões recentes do Excel."""
    try:
        wb.AutoSaveOn = False
    except Exception:
        logger.debug("AutoSaveOn indisponível nesta versão do Excel.")


def fechar_excel(excel, wb, logger):
    """Fecha sem salvar e encerra a instância; nunca lança exceção."""
    if wb is not None:
        try:
            wb.Close(SaveChanges=False)
        except Exception as erro:
            logger.warning("Falha ao fechar a planilha: %s", erro)
    if excel is not None:
        try:
            excel.Quit()
        except Exception as erro:
            logger.warning("Falha ao encerrar o Excel: %s", erro)


def inserir_novos_registros(cfg, novos_registros, chaves_novos, qtd_historico,
                            logger, excel_factory=None) -> ResultadoGravacao:
    """Insere `novos_registros` ao final da base do BI.

    Levanta ErroGravacao (com a flag `arquivo_possivelmente_alterado`) se algo
    falhar. Se a flag for False, o arquivo no disco não foi tocado.
    """
    caminho = cfg.base_bi
    colunas_bi = [str(c) for c in novos_registros.columns]
    n = len(novos_registros)
    if n == 0:
        return ResultadoGravacao(0, 0, 0)

    excel = wb = None
    salvou = False
    try:
        try:
            excel = (excel_factory or criar_excel)()
            excel.Visible = False
            excel.DisplayAlerts = False
        except Exception as erro:
            raise ErroGravacao(f"Não foi possível iniciar o Excel: {erro}") from erro

        wb = abrir_workbook(excel, caminho, logger)
        desativar_autosave(wb, logger)
        ws = wb.Worksheets(cfg.aba_bi) if cfg.aba_bi else wb.Worksheets(1)
        logger.info("Planilha de destino: '%s'", ws.Name)

        # 1) Cabeçalho da planilha = colunas lidas pelo pandas?
        linha_cab = cfg.linha_cabecalho_bi
        bruto = ws.Range(ws.Cells(linha_cab, 1), ws.Cells(linha_cab, len(colunas_bi))).Value
        linha_valores = bruto[0] if isinstance(bruto[0], tuple) else (bruto,)
        cabecalho = ["" if v is None else str(v).strip() for v in linha_valores]
        esperado = ["" if c.startswith("Unnamed:") else c for c in colunas_bi]
        if cabecalho != esperado:
            diferentes = [(i + 1, a, b) for i, (a, b) in enumerate(zip(cabecalho, esperado)) if a != b]
            raise ErroGravacao(
                "O cabeçalho da planilha não confere com a base lida; nada foi gravado. "
                f"Diferenças (coluna, no Excel, esperado): {diferentes[:5]}")

        # 2) A próxima linha livre é onde esperamos?
        coluna_id = colunas_bi.index(cfg.coluna_id) + 1
        ultima = _ultima_linha(ws, coluna_id)
        esperada = linha_cab + qtd_historico
        if ultima != esperada:
            raise ErroGravacao(
                f"Última linha com ID na planilha = {ultima}, mas eram esperadas "
                f"{esperada} (cabeçalho na linha {linha_cab} + {qtd_historico:,} registros). "
                "Pode haver linhas em branco, filtros ou dados abaixo da base. "
                "Nada foi gravado.")

        # 3) Gravação em bloco, coluna a coluna
        primeira, ultima_nova = ultima + 1, ultima + n
        colunas_valores = _montar_colunas(novos_registros)
        for indice, valores in enumerate(colunas_valores, start=1):
            if all(v is None for v in valores):
                continue
            _escrever_coluna(ws, indice, primeira, valores)

        # 4) Verificações ANTES de salvar
        chaves_lidas = list(normalizar_chave(
            pd.Series(_ler_coluna(ws, coluna_id, primeira, ultima_nova), dtype=object)))
        if chaves_lidas != list(chaves_novos):
            raise ErroGravacao(
                "Verificação falhou: os IDs lidos de volta da planilha não são os "
                "que foram enviados. Nada foi salvo.")
        ultima_depois = _ultima_linha(ws, coluna_id)
        if ultima_depois != ultima_nova:
            raise ErroGravacao(
                f"Verificação falhou: última linha = {ultima_depois}, esperado "
                f"{ultima_nova}. Nada foi salvo.")

        avisos = []
        if g.CONFERIR_CELULAS_APOS_GRAVAR:
            avisos += _conferir_celulas(ws, colunas_bi, colunas_valores, primeira, ultima_nova)
        avisos += _avisar_tabelas(ws, ultima, ultima_nova)

        # 5) Só agora salva
        salvou = True   # a partir daqui o arquivo pode ter sido alterado
        com_tentativas(wb.Save, "Salvamento da base", logger, tentativas=2, espera=10)

        return ResultadoGravacao(n, ultima, ultima_nova, avisos)

    except ErroGravacao as erro:
        erro.arquivo_possivelmente_alterado = erro.arquivo_possivelmente_alterado or salvou
        raise
    except Exception as erro:
        raise ErroGravacao(f"Erro ao inserir registros no Excel: {erro}",
                           arquivo_possivelmente_alterado=salvou) from erro
    finally:
        fechar_excel(excel, wb, logger)
