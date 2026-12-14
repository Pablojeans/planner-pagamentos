"""Lista os avisos de vencimento do dia e, opcionalmente, envia por e-mail.

    python avisos.py                    # mostra no terminal
    python avisos.py --email            # envia por e-mail (configure as variáveis abaixo)
    python avisos.py --hoje 2026-11-20  # simula outra data

Para rodar todo dia, agende no Agendador de Tarefas do Windows ou no cron:
    0 8 * * 1-5  cd /caminho/planner_pagamentos && python avisos.py --email

Variáveis de ambiente para o e-mail:
    SMTP_HOST, SMTP_PORT (587), SMTP_USUARIO, SMTP_SENHA,
    AVISO_DE (remetente), AVISO_PARA (destinatários separados por vírgula)
"""
from __future__ import annotations

import argparse
import os
import smtplib
from datetime import date
from email.message import EmailMessage

from planner import db, regras


def brl(v) -> str:
    if v is None:
        return "valor não informado"
    return "R$ " + f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def montar_texto(itens, hoje: date) -> str:
    if not itens:
        return f"Nenhum pagamento aguardando nota ou vencendo nos próximos 10 dias ({hoje:%d/%m/%Y})."
    linhas = [f"Avisos de vencimento – {hoje:%d/%m/%Y}", ""]
    for chave, titulo in regras.FAIXAS:
        grupo = [(f, s) for f, s in itens if s.faixa == chave]
        if not grupo:
            continue
        total = sum(f["valor"] or 0 for f, _ in grupo)
        linhas.append(f"{titulo.upper()} – {len(grupo)} pagamento(s), {brl(total)}")
        for f, s in grupo:
            linhas.append(f"  {s.vencimento:%d/%m}  {f['fornecedor']} · {f['empresa']} · {f['despesa']}  {brl(f['valor'])}  ({s.texto})")
        linhas.append("")
    return "\n".join(linhas)


def enviar(texto: str, hoje: date, qtd: int) -> None:
    host = os.environ.get("SMTP_HOST")
    para = [p.strip() for p in os.environ.get("AVISO_PARA", "").split(",") if p.strip()]
    if not host or not para:
        raise SystemExit("Configure SMTP_HOST e AVISO_PARA para enviar por e-mail.")
    msg = EmailMessage()
    msg["Subject"] = f"Pagamentos TI: {qtd} aviso(s) de vencimento – {hoje:%d/%m/%Y}"
    msg["From"] = os.environ.get("AVISO_DE") or os.environ.get("SMTP_USUARIO") or "planner@localhost"
    msg["To"] = ", ".join(para)
    msg.set_content(texto)
    with smtplib.SMTP(host, int(os.environ.get("SMTP_PORT", "587"))) as s:
        s.starttls()
        if os.environ.get("SMTP_USUARIO"):
            s.login(os.environ["SMTP_USUARIO"], os.environ.get("SMTP_SENHA", ""))
        s.send_message(msg)


def main():
    ap = argparse.ArgumentParser(description="Avisos de vencimento do planner")
    ap.add_argument("--email", action="store_true", help="envia o resumo por e-mail")
    ap.add_argument("--hoje", help="data de referência AAAA-MM-DD (padrão: hoje)")
    a = ap.parse_args()
    hoje = date.fromisoformat(a.hoje) if a.hoje else date.today()
    with db.conectar() as con:
        itens = regras.avisos(db.carregar_fornecedores(con), hoje)
    texto = montar_texto(itens, hoje)
    print(texto)
    if a.email and itens:
        enviar(texto, hoje, len(itens))
        print("E-mail enviado.")


if __name__ == "__main__":
    main()
