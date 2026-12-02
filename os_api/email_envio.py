"""Envio direto do pedido de cotacao por SMTP, de uma caixa unica de compras.

Variaveis (todas na Vercel, nunca no codigo): OS_SMTP_HOST, OS_SMTP_PORT (587 = STARTTLS, 465 = SSL),
OS_SMTP_USUARIO, OS_SMTP_SENHA (no Gmail: senha de app), OS_EMAIL_REMETENTE (padrao = usuario),
OS_EMAIL_NOME (nome que aparece para o fornecedor). Sem elas, o Seven OS continua abrindo o programa de e-mail
da pessoa, como antes. A cotadora vai em copia e no Responder, para a resposta do fornecedor chegar a ela."""
import os
import smtplib
import ssl
from email.message import EmailMessage
from email.utils import formataddr, make_msgid
from typing import Optional


class EnvioFalhou(Exception):
    pass


def configurado() -> bool:
    return bool(os.getenv("OS_SMTP_HOST") and os.getenv("OS_SMTP_USUARIO") and os.getenv("OS_SMTP_SENHA"))


def enviar(para: str, assunto: str, texto: str, responder_para: Optional[str] = None,
           copia: Optional[str] = None) -> str:
    """Envia e devolve o Message-ID. Levanta EnvioFalhou com uma mensagem que pode ir para a tela."""
    if not configurado():
        raise EnvioFalhou("O envio direto nao esta configurado neste ambiente.")
    usuario = os.environ["OS_SMTP_USUARIO"]
    remetente = os.getenv("OS_EMAIL_REMETENTE") or usuario
    msg = EmailMessage()
    msg["From"] = formataddr((os.getenv("OS_EMAIL_NOME", "Seven Suprimentos"), remetente))
    msg["To"] = para
    if copia and copia.lower() != para.lower():
        msg["Cc"] = copia
    if responder_para:
        msg["Reply-To"] = responder_para
    msg["Subject"] = assunto
    msg["Message-ID"] = make_msgid(domain=remetente.split("@")[-1])
    msg.set_content(texto)
    host, porta = os.environ["OS_SMTP_HOST"], int(os.getenv("OS_SMTP_PORT", "587"))
    try:
        if porta == 465:
            with smtplib.SMTP_SSL(host, porta, context=ssl.create_default_context(), timeout=20) as s:
                s.login(usuario, os.environ["OS_SMTP_SENHA"])
                s.send_message(msg)
        else:
            with smtplib.SMTP(host, porta, timeout=20) as s:
                s.starttls(context=ssl.create_default_context())
                s.login(usuario, os.environ["OS_SMTP_SENHA"])
                s.send_message(msg)
    except smtplib.SMTPAuthenticationError:
        raise EnvioFalhou("A caixa de envio recusou o login (confira usuario e senha de app).")
    except smtplib.SMTPRecipientsRefused:
        raise EnvioFalhou(f"O endereco {para} foi recusado. Confira o e-mail do fornecedor.")
    except (smtplib.SMTPException, OSError) as e:
        raise EnvioFalhou(f"Nao foi possivel enviar o e-mail agora ({type(e).__name__}). Nada foi registrado.")
    return msg["Message-ID"]
