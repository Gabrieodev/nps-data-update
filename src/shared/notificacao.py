"""Notificação opcional por e-mail (Outlook).

Desligada por padrão (EMAIL_DESTINO vazio em config_global.py). Qualquer falha
aqui é apenas registrada: a notificação nunca pode derrubar o pipeline.

Observação: o Outlook só envia quando a tarefa roda com o usuário conectado
(mesma exigência do Excel).
"""

from . import config_global as g


def enviar_email(assunto, corpo, logger, destino=None):
    destino = destino or g.EMAIL_DESTINO
    if not destino:
        return False
    try:
        import win32com.client as win32
        outlook = win32.Dispatch("Outlook.Application")
        mensagem = outlook.CreateItem(0)
        mensagem.To = destino
        mensagem.Subject = assunto
        mensagem.Body = corpo
        mensagem.Send()
        logger.info("Notificação enviada para %s", destino)
        return True
    except Exception as erro:
        logger.warning("Não foi possível enviar a notificação por e-mail: %s", erro)
        return False
