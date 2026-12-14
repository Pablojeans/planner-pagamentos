"""Importa fornecedores e pagamentos para o banco do planner.

Da planilha Excel (aba "PAGAMENTO 2026"):
    python importar_planilha.py planilha_antiga.xlsx
    python importar_planilha.py planilha_antiga.xlsx --aba "PAGAMENTO 2027" --ano 2027

Dos dados iniciais que acompanham o projeto (sem precisar da planilha):
    python importar_planilha.py --json dados/dados_iniciais.json

Use --limpar para apagar o banco antes de importar.

Como a planilha é lida:
- colunas A–F: fornecedor, dia de vencimento, conta gerencial, despesa, empresa, rateio;
- os 12 últimos pares "NOTA MÊS / VALOR MÊS" são os meses do ano informado;
- valor numérico = nota lançada (processo enviado para pagamento); o número vem da coluna NOTA MÊS; "*", "***", "não tem mais", "não teve" = N/A;
  "P" e "falta enviar a nota" = pendente; "fatura contestada" = CONTESTADA;
  textos como "1974,96+940,28" são somados;
- mês vazio antes do primeiro lançamento = "—"; vazio no meio do ano = "s/ registro";
- ativo = teve pagamento entre agosto e outubro (ou pendência marcada a partir de agosto).
"""
from __future__ import annotations

import argparse
import json
import re
import sys

from planner import db

MESES = ["JAN", "FEV", "MAR", "ABR", "MAI", "JUN", "JUL", "AGO", "SET", "OUT", "NOV", "DEZ"]


def interpretar(v):
    """Converte o conteúdo de uma célula de valor em (tipo, valor)."""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return ("num", float(v))
    s = str(v).strip()
    if re.fullmatch(r"\**", s):
        return ("na", None)
    low = s.lower()
    if "não tem" in low or "não teve" in low:
        return ("na", None)
    if "contestada" in low:
        return ("txt", "CONTESTADA")
    if "falta enviar" in low:
        return ("pend", "falta enviar a nota")
    if low == "p":
        return ("pend", "marcado 'P'")
    try:
        total = 0.0
        for parte in s.replace(" ", "").replace("\n", "").split("+"):
            if not parte:
                continue
            if parte.count(",") > 1:
                parte = parte.replace(",", "", parte.count(",") - 1)
            total += float(parte.replace(".", "").replace(",", "."))
        return ("num", round(total, 2))
    except ValueError:
        return ("txt", "PAGO")


def texto_nota(nota) -> str:
    """Número(s) da nota fiscal como texto ("20269250", "753046+579434")."""
    if nota is None:
        return ""
    if isinstance(nota, float) and nota.is_integer():
        nota = int(nota)
    s = re.sub(r"\s+", "", str(nota))
    return "" if re.fullmatch(r"\**", s) or s.lower() in ("p",) else s


def ler_planilha(caminho: str, aba: str) -> list[dict]:
    import openpyxl
    from openpyxl.utils import get_column_letter

    wb = openpyxl.load_workbook(caminho, data_only=True, read_only=False)
    if aba not in wb.sheetnames:
        sys.exit(f'Aba "{aba}" não encontrada. Abas: {", ".join(wb.sheetnames)}')
    ws = wb[aba]

    # o ano começa no último cabeçalho "VALOR MÊS 01" da linha 2; os meses seguintes vêm a cada 2 colunas
    # (novembro e dezembro podem ainda não ter cabeçalho)
    jan = [c.column for c in ws[2] if isinstance(c.value, str) and c.value.strip().upper() == "VALOR MÊS 01"]
    if not jan:
        sys.exit("Não encontrei a coluna 'VALOR MÊS 01' na linha 2 da aba.")
    cols_valor = [jan[-1] + 2 * m for m in range(12)]
    print(f"Meses lidos das colunas {get_column_letter(cols_valor[0])} a {get_column_letter(cols_valor[-1])}")

    grupo = "MINHA EMPRESA"
    linhas = []
    for r in range(3, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if a is None:
            continue
        a = str(a).strip()
        if a == "FORNECEDOR" or "TOTAL" in a.upper():
            continue
        if all(ws.cell(r, k).value is None for k in (2, 3, 4, 5)):
            grupo = re.sub(r"\s+", " ", a)          # linha de título de empresa/CNPJ
            continue
        meses = []
        for c in cols_valor:
            m = interpretar(ws.cell(r, c).value)
            nota = ws.cell(r, c - 1).value
            if m is None and nota not in (None, ""):
                n = interpretar(nota)
                m = ("na", None) if n and n[0] == "na" else ("txt", "PAGO")
            if m and m[0] == "num":
                m = ("num", m[1], texto_nota(nota))
            meses.append(m)
        dia = ws.cell(r, 2).value
        linhas.append(dict(
            grupo=grupo, fornecedor=re.sub(r"\s+", " ", a), dia=dia if isinstance(dia, int) else None,
            conta=str(ws.cell(r, 3).value or "").strip(), despesa=str(ws.cell(r, 4).value or "").strip(),
            empresa=str(ws.cell(r, 5).value or "").strip(), rateio=str(ws.cell(r, 6).value or "").strip(),
            meses=meses,
        ))
    return linhas


def montar(linha: dict, ano: int) -> dict:
    ms = linha["meses"]
    pend = [i for i in range(12) if ms[i] and ms[i][0] == "pend"]
    ativo = any(ms[i] and ms[i][0] == "num" for i in range(7, 10)) or any(p >= 7 for p in pend)
    primeiro = next((i for i in range(12) if ms[i] is not None), None)
    ultimo = max([i for i in range(12) if ms[i] is not None and ms[i][0] != "pend"], default=-1)
    pag, obs = {}, []
    for i, m in enumerate(ms):
        if m is None:
            if ativo and (primeiro is None or i < primeiro):
                pag[f"{ano}-{i+1:02d}"] = "—"
            elif ativo and i < ultimo:
                pag[f"{ano}-{i+1:02d}"] = "s/ registro"
        elif m[0] == "num":
            pag[f"{ano}-{i+1:02d}"] = {"nf": m[2], "v": m[1]} if len(m) > 2 and m[2] else m[1]
        elif m[0] == "na":
            pag[f"{ano}-{i+1:02d}"] = "N/A"
        elif m[0] == "txt":
            pag[f"{ano}-{i+1:02d}"] = m[1]
        elif m[0] == "pend":
            obs.append(f"{MESES[i]}: {m[1]} na planilha original")
    if linha["dia"] is None and ativo:
        obs.insert(0, "Dia de vencimento não informado na planilha original")
    valor = next((ms[i][1] for i in range(11, -1, -1) if ms[i] and ms[i][0] == "num"), None)
    return {
        "g": linha["grupo"], "f": linha["fornecedor"], "e": linha["empresa"], "c": linha["conta"],
        "d": linha["despesa"], "r": linha["rateio"], "dia": linha["dia"], "v": valor, "at": ativo,
        "o": "; ".join(obs), "ini": f"{ano}-01", "pag": pag,
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("planilha", nargs="?", help="arquivo .xlsx/.xlsm")
    ap.add_argument("--aba", default="PAGAMENTO 2026")
    ap.add_argument("--ano", type=int, default=2026)
    ap.add_argument("--json", help="importar de um JSON no formato {'itens': {...}}")
    ap.add_argument("--limpar", action="store_true", help="apaga fornecedores e pagamentos antes")
    a = ap.parse_args()

    if a.json:
        with open(a.json, encoding="utf-8") as fh:
            itens = json.load(fh)["itens"]
    elif a.planilha:
        itens = {f"f{k+1:03d}": dict(montar(l, a.ano), ord=k + 1) for k, l in enumerate(ler_planilha(a.planilha, a.aba))}
    else:
        ap.error("informe a planilha ou --json")

    with db.conectar() as con:
        if a.limpar:
            con.execute("DELETE FROM pagamentos")
            con.execute("DELETE FROM fornecedores")
        for fid, item in itens.items():
            db.salvar_parcial(con, fid, dict(item))
        total = con.execute("SELECT COUNT(*) FROM fornecedores WHERE excluido = 0").fetchone()[0]
        ativos = con.execute("SELECT COUNT(*) FROM fornecedores WHERE excluido = 0 AND ativo = 1").fetchone()[0]
    print(f"Importados {len(itens)} lançamentos. Banco: {db.caminho_db()} ({total} fornecedores, {ativos} ativos).")


if __name__ == "__main__":
    main()
