"""Configurações globais do projeto (valem para todos os processos).

Tudo o que é específico de uma base (caminhos, colunas, regras) fica no
config.py de cada processo. Aqui ficam apenas os parâmetros comuns.
"""

import os
from pathlib import Path

# ---------------------------------------------------------------------------
# Pastas do projeto (sempre absolutas: não dependem de onde o .bat é chamado)
# ---------------------------------------------------------------------------
RAIZ_PROJETO = Path(__file__).resolve().parents[2]
PASTA_LOGS = RAIZ_PROJETO / "logs"
PASTA_BACKUPS = RAIZ_PROJETO / "backups"
PASTA_ESTADO = RAIZ_PROJETO / "estado"

# ---------------------------------------------------------------------------
# Pasta sincronizada do SharePoint
#
# Por padrão usa a pasta do usuário logado (C:\Users\<usuario>\ICL\...), o que
# permite rodar em outra máquina sem editar o código.
# Para testar com uma CÓPIA das bases, defina a variável de ambiente
# NPS_PASTA_BASE apontando para a pasta de teste (mesma estrutura de subpastas).
# ---------------------------------------------------------------------------
PASTA_BASE_NPS = Path(
    os.environ.get("NPS_PASTA_BASE")
    or Path.home() / "ICL" / "Sales ADM and Commercial Operations - Base_NPS"
)

# ---------------------------------------------------------------------------
# Acesso a arquivos (OneDrive/SharePoint sincronizando, Excel aberto etc.)
# O log de 10/11 mostrou arquivo "em uso" por alguns minutos e depois liberado:
# por isso o projeto tenta de novo em vez de falhar na primeira vez.
# ---------------------------------------------------------------------------
TENTATIVAS_ACESSO = 4
ESPERA_ENTRE_TENTATIVAS_SEG = 30

# ---------------------------------------------------------------------------
# Backups e trava de execução
# ---------------------------------------------------------------------------
BACKUPS_MANTIDOS = 12          # por base (guarda os 12 mais recentes)
LOCK_EXPIRA_HORAS = 3          # trava "esquecida" por falha/queda é ignorada após isso

# ---------------------------------------------------------------------------
# Comportamento no modo automático (--auto, usado pelo Agendador de Tarefas)
# ---------------------------------------------------------------------------
# True  = qualquer AVISO também bloqueia a gravação (modo mais rígido).
# False = só ERRO bloqueia; AVISO é gravado no log e vai para a notificação.
AUTO_BLOQUEAR_SE_AVISO = False

# Compara célula a célula o que foi gravado no Excel com o que foi enviado
# (detecta, por exemplo, texto cortado ou valor convertido pelo Excel).
CONFERIR_CELULAS_APOS_GRAVAR = True

# ---------------------------------------------------------------------------
# Detecção de mudança no padrão dos dados do fornecedor
# Uma coluna normalmente preenchida no histórico que chega vazia no lote novo
# costuma indicar mudança de layout do arquivo.
# ---------------------------------------------------------------------------
DRIFT_NULOS_HISTORICO_MAX = 0.20   # coluna com até 20% de vazios no histórico...
DRIFT_NULOS_NOVOS_MIN = 0.90       # ...e com 90% ou mais de vazios no lote novo
DRIFT_MIN_REGISTROS = 5            # só avalia se o lote novo tiver ao menos 5 linhas

# ---------------------------------------------------------------------------
# Notificação por e-mail (Outlook instalado na máquina). Vazio = desligado.
# Exemplo: EMAIL_DESTINO = "gabriel@empresa.com"
# ---------------------------------------------------------------------------
EMAIL_DESTINO = ""
EMAIL_NOTIFICAR_SUCESSO = False    # True = também avisa quando inseriu registros

# ---------------------------------------------------------------------------
# Análise Crítica
# True  = só atualiza a Análise Crítica quando o B2C DMA inseriu registros.
# False = atualiza em toda execução do pipeline.
# ---------------------------------------------------------------------------
ANALISE_CRITICA_SOMENTE_SE_ADS_ATUALIZOU = True
