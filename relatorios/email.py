"""Envio do relatório por e-mail (opcional).

As credenciais vêm de variáveis de ambiente, nunca do código:
    SMTP_HOST, SMTP_PORT (padrão 587), SMTP_USUARIO, SMTP_SENHA, EMAIL_REMETENTE
"""

from __future__ import annotations

import os
import smtplib
from email.message import EmailMessage
from pathlib import Path

from .analise import Resumo, moeda


class ConfiguracaoAusente(RuntimeError):
    pass


def montar_mensagem(resumo: Resumo, anexos: list[Path], para: list[str], remetente: str) -> EmailMessage:
    msg = EmailMessage()
    msg["Subject"] = f"Relatório de vendas {resumo.periodo[0]} a {resumo.periodo[1]}"
    msg["From"] = remetente
    msg["To"] = ", ".join(para)
    msg.set_content(
        "Olá,\n\n"
        "Em anexo, o resumo das vendas em HTML e a planilha para conferência.\n\n"
        f"Faturamento: {moeda(resumo.faturamento)}\n"
        f"Pedidos: {resumo.pedidos}\n"
        f"Ticket médio: {moeda(resumo.ticket_medio)}\n"
        f"Produto com maior faturamento: {resumo.por_produto[0][0]}\n"
    )
    for anexo in anexos:
        tipo = ("text", "html") if anexo.suffix == ".html" else ("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        msg.add_attachment(anexo.read_bytes(), maintype=tipo[0], subtype=tipo[1], filename=anexo.name)
    return msg


def enviar(resumo: Resumo, anexos: list[Path], para: list[str]) -> None:
    faltando = [v for v in ("SMTP_HOST", "SMTP_USUARIO", "SMTP_SENHA") if not os.getenv(v)]
    if faltando:
        raise ConfiguracaoAusente(f"defina as variáveis de ambiente: {', '.join(faltando)}")

    remetente = os.getenv("EMAIL_REMETENTE", os.environ["SMTP_USUARIO"])
    msg = montar_mensagem(resumo, anexos, para, remetente)
    with smtplib.SMTP(os.environ["SMTP_HOST"], int(os.getenv("SMTP_PORT", "587")), timeout=30) as smtp:
        smtp.starttls()
        smtp.login(os.environ["SMTP_USUARIO"], os.environ["SMTP_SENHA"])
        smtp.send_message(msg)
