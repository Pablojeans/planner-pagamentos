"""Regras de vencimento e avisos do planner.

Mesmas regras usadas no painel (templates/index.html):
- o vencimento de cada mês é o "dia" do fornecedor; se o mês for mais curto,
  cai no último dia do mês;
- o próximo vencimento é o primeiro mês, a partir do início da cobrança,
  que ainda não tem nota lançada (lançar número e valor da nota = processo
  enviado para pagamento);
- faixas de aviso: atrasado, 1 dia (hoje/amanhã), 3, 5, 7 e 10 dias.
"""
from __future__ import annotations

import calendar
from dataclasses import dataclass
from datetime import date

INICIO_PADRAO = "2026-01"

FAIXAS = [
    ("atrasado", "Aguardando nota"),
    ("d1", "Vence hoje / 1 dia"),
    ("d3", "Alerta 3 dias"),
    ("d5", "Alerta 5 dias"),
    ("d7", "Alerta 7 dias"),
    ("d10", "Alerta 10 dias"),
]
FAIXAS_ALERTA = {k for k, _ in FAIXAS}


def competencia(ano: int, mes: int) -> str:
    """Chave do mês no formato AAAA-MM (mes de 1 a 12)."""
    return f"{ano}-{mes:02d}"


def data_vencimento(ano: int, mes: int, dia: int) -> date:
    ultimo = calendar.monthrange(ano, mes)[1]
    return date(ano, mes, min(dia, ultimo))


def faixa_por_dias(dias: int) -> str:
    if dias < 0:
        return "atrasado"
    if dias <= 1:
        return "d1"
    if dias <= 3:
        return "d3"
    if dias <= 5:
        return "d5"
    if dias <= 7:
        return "d7"
    if dias <= 10:
        return "d10"
    return "no_prazo"


@dataclass
class Situacao:
    faixa: str                 # atrasado, d1..d10, no_prazo, quitado, definir_dia, inativo
    vencimento: date | None = None
    dias: int | None = None
    competencia: str | None = None

    @property
    def texto(self) -> str:
        f, n = self.faixa, self.dias
        if f == "atrasado":
            return f"Aguardando nota · venceu há {-n} dia{'s' if -n > 1 else ''}"
        if f == "d1":
            return "Vence hoje" if n == 0 else "Vence amanhã"
        if f in ("d3", "d5", "d7", "d10"):
            return f"Alerta {f[1:]} dias · faltam {n}"
        if f == "no_prazo":
            return f"No prazo · faltam {n} dias"
        return {"quitado": "Quitado", "definir_dia": "Definir dia", "inativo": "Inativo"}[f]


def vazio(valor) -> bool:
    """Mês sem lançamento. Nota lançada ({"nf", "v"}), valor ou texto contam como lançado."""
    if isinstance(valor, dict):
        return not valor.get("nf") and valor.get("v") is None
    return valor is None or valor == ""


def proximo_vencimento(fornecedor: dict, hoje: date | None = None) -> Situacao:
    """fornecedor: dict com chaves 'ativo', 'dia', 'inicio' e 'pagamentos' ({AAAA-MM: valor})."""
    hoje = hoje or date.today()
    if not fornecedor.get("ativo"):
        return Situacao("inativo")
    dia = fornecedor.get("dia")
    if not dia:
        return Situacao("definir_dia")
    pag = fornecedor.get("pagamentos") or {}
    ini = fornecedor.get("inicio") or INICIO_PADRAO
    ano, mes = int(ini[:4]), int(ini[5:7])
    fim = (hoje.year + 1, hoje.month)
    while (ano, mes) <= fim:
        chave = competencia(ano, mes)
        if vazio(pag.get(chave)):
            venc = data_vencimento(ano, mes, int(dia))
            dias = (venc - hoje).days
            return Situacao(faixa_por_dias(dias), venc, dias, chave)
        mes += 1
        if mes > 12:
            mes, ano = 1, ano + 1
    return Situacao("quitado")


def avisos(fornecedores: list[dict], hoje: date | None = None) -> list[tuple[dict, Situacao]]:
    """Fornecedores atrasados ou vencendo em até 10 dias, do mais urgente ao menos urgente."""
    hoje = hoje or date.today()
    saida = []
    for f in fornecedores:
        s = proximo_vencimento(f, hoje)
        if s.faixa in FAIXAS_ALERTA:
            saida.append((f, s))
    saida.sort(key=lambda par: (par[1].dias, par[0].get("fornecedor") or ""))
    return saida
