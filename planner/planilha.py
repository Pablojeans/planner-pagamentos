"""Planilha de controle (CONTROLE_PAGAMENTOS_TI.xlsx) <-> planner.

A planilha é onde a equipe preenche; o planner lê e se atualiza.

Abas:
  LANÇAMENTOS AAAA  uma linha por fornecedor (código), NOTA e VALOR de cada mês do ano
  FORNECEDORES      cadastro: código, nome, grupo, empresa, conta, despesa, rateio, dia, valor previsto, ativo...
  LISTAS            opções das listas suspensas do cadastro
  COMO USAR         instruções

Regras da sincronização (planilha -> planner):
  - o código (F001, F002...) liga a linha da planilha ao fornecedor do planner;
  - cadastro: os campos da planilha substituem os do planner; fornecedor novo é criado;
  - mês com NOTA e/ou VALOR numérico = nota lançada; texto no VALOR (N/A, PAGO...) = registro sem nota;
  - lançamento apagado da planilha sai do planner; o que foi lançado pelo painel é mantido
    (aparece no relatório como "só no planner"); muitas remoções de uma vez pedem confirmação;
  - nada é gravado na planilha: ela é só lida.
"""
from __future__ import annotations

import os
from copy import copy
import re
import warnings
from datetime import date, datetime

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

from . import db

# O Excel grava as listas suspensas num formato estendido que a biblioteca de leitura não usa;
# o aviso é irrelevante para a leitura e as listas são recriadas no --adicionar.
warnings.filterwarnings("ignore", message="Data Validation extension is not supported")

NOME_PADRAO = "CONTROLE_PAGAMENTOS_TI.xlsx"
ABA_FORN = "FORNECEDORES"
PREFIXO_LANC = "LANÇAMENTOS "
MESES = ["JAN", "FEV", "MAR", "ABR", "MAI", "JUN", "JUL", "AGO", "SET", "OUT", "NOV", "DEZ"]

# FORNECEDORES: (cabeçalho, chave do painel, largura)
COLS_FORN = [
    ("CÓDIGO", "id", 10), ("FORNECEDOR", "f", 34), ("GRUPO / CNPJ", "g", 26), ("EMPRESA / LOJA", "e", 24),
    ("CONTA GERENCIAL", "c", 24), ("DESPESA", "d", 36), ("RATEIO", "r", 16), ("DIA VENC.", "dia", 9),
    ("VALOR PREVISTO", "v", 15), ("ATIVO", "at", 8), ("INÍCIO COBRANÇA (AAAA-MM)", "ini", 14), ("OBSERVAÇÃO", "o", 40),
    ("ADIANTAMENTO", "ad", 14),
]
COL_ADIANT = len(COLS_FORN)        # M: Sim = fornecedor pago sempre antes da nota (boleto primeiro)
MARCA_ADT = "ADT"                  # na NOTA do mês: "ADT" = adiantamento pago, aguardando a nota; "ADT 12345" = já com a nota
NOME_ESTRUTURA = "PLANNER_ESTRUTURA"
ESTRUTURA = 3                      # 1 = espelho (v10); 2 = + RATEIO e ADIANTAMENTO (v13/v15); 3 = cinza "aguardando nota" (v42)
COR_AGUARDA, COR_AGUARDA_TXT = "E5E9EF", "475569"   # mês sem nota depois do dia de vencimento (antes era vermelho)
LISTAS = [("GRUPO / CNPJ", "g"), ("EMPRESA / LOJA", "e"), ("CONTA GERENCIAL", "c"), ("DESPESA", "d"), ("RATEIO", "r")]

# LANÇAMENTOS: colunas fixas antes dos meses
FIXAS = ["CÓDIGO", "FORNECEDOR", "EMPRESA / LOJA", "DESPESA", "DIA", "ATIVO", "RATEIO"]
COL_MES1 = len(FIXAS) + 1          # H  (planilhas até a versão 12, sem RATEIO: G)
COL_MES1_SEM_RATEIO = 7
LINHA_CAB = 4                      # cabeçalho
LINHA_TOTAL = 5
LINHA_DADOS = 6
LINHAS_LIVRES = 150                # linhas já formatadas para novos fornecedores
LINHAS_FORN_LIVRES = 200
# Layout "espelho": a linha N da aba FORNECEDORES corresponde à linha N + DESLOC das abas LANÇAMENTOS.
# O código, o nome, a empresa, a despesa, o dia e o ativo vêm do cadastro por fórmula; só os meses são digitados.
NOME_LAYOUT = "PLANNER_LAYOUT"
DESLOC = LINHA_DADOS - 2
DESBLOQ = Protection(locked=False)

FONTE = "Arial"
AZUL = "1F3A5F"
f_ = lambda **k: Font(name=FONTE, **{"size": 10, **k})
fill = lambda c: PatternFill("solid", start_color=c, end_color=c)
fina = Side(style="thin", color="D0D5DD")
BORDA = Border(left=fina, right=fina, top=fina, bottom=fina)
MOEDA = 'R$ #,##0.00;-R$ #,##0.00;"-"'
ENTRADA = "FFFBEA"


def codigo(fid: str) -> str:
    return fid.upper()


def caminho_configurado(raiz: str | None = None) -> str | None:
    """Caminho da planilha: variável PLANNER_PLANILHA ou primeira linha de planilha.txt na pasta do planner."""
    if os.environ.get("PLANNER_PLANILHA"):
        v = os.environ["PLANNER_PLANILHA"].strip().strip('"')
        return None if v == "-" else v          # "-" = sem planilha (os testes usam para não ler a de verdade)
    raiz = raiz or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    cfg = os.path.join(raiz, "planilha.txt")
    if os.path.isfile(cfg):
        with open(cfg, encoding="utf-8-sig") as fh:
            for linha in fh:
                linha = linha.strip().strip('"')
                if linha and not linha.startswith("#"):
                    return linha
    return None


# ====================================================================== exportar
def _cab(ws, linha, textos, larguras=None, cor=AZUL):
    for i, t in enumerate(textos, 1):
        c = ws.cell(linha, i, t)
        c.font = f_(bold=True, color="FFFFFF")
        c.fill = fill(cor)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDA
        if larguras:
            ws.column_dimensions[L(i)].width = larguras[i - 1]


def formula_proximo_codigo(fim: int) -> str:
    """Maior código F### do cadastro + 1.

    AGGREGATE(14,6,...) ignora células vazias sem precisar de fórmula matricial, o que o Excel 2010-2019
    exige; o SUMPRODUCT cobre o LibreOffice, que não avalia o AGGREGATE como matriz. Vale o maior dos dois.
    """
    faixa = f"$A$2:$A${fim}"
    # no arquivo, funções criadas depois do Excel 2007 levam o prefixo _xlfn.; sem ele o Excel
    # lê AGGREGATE como função desconhecida (_xludf) e o resultado volta a ser F001
    return (f'="F"&TEXT(MAX(IFERROR(_xlfn.AGGREGATE(14,6,--MID({faixa},2,9),1),0),'
            f'SUMPRODUCT(MAX(IFERROR(--MID({faixa},2,9),0))))+1,"000")')


def exportar(con, caminho: str, ano: int, substituir: bool = False) -> dict:
    """Gera a planilha de controle com o cadastro e os lançamentos do ano a partir do banco."""
    if os.path.exists(caminho) and not substituir:
        raise FileExistsError(
            f"{caminho} já existe. Para criar a aba de outro ano nessa planilha, use --adicionar "
            f"(ex.: python exportar_planilha.py --ano {ano} --adicionar). Para gerar a planilha inteira de novo "
            "a partir do planner, use --substituir (a atual vai para backup_planilha).")
    if os.path.exists(caminho):
        import shutil
        pasta = os.path.join(os.path.dirname(os.path.abspath(caminho)), "backup_planilha")
        os.makedirs(pasta, exist_ok=True)
        base, ext = os.path.splitext(os.path.basename(caminho))
        shutil.copy2(caminho, os.path.join(pasta, f"{base}_{datetime.now():%Y%m%d_%H%M%S}{ext}"))
    fornecedores = db.carregar_fornecedores(con)
    fornecedores.sort(key=lambda f: (not f["ativo"], (f["grupo"] or "").upper(), f["ordem"] or 10**6, f["fornecedor"]))
    wb = Workbook()

    # ---------------------------------------------------------- LANÇAMENTOS
    fim_forn = 1 + len(fornecedores) + LINHAS_FORN_LIVRES
    alinhados = fornecedores + [None] * LINHAS_FORN_LIVRES          # linha 2 do cadastro = 1º item
    wl = wb.active
    wl.title = f"{PREFIXO_LANC}{ano}"
    _aba_lancamentos(wl, alinhados, ano)
    wb.defined_names[NOME_LAYOUT] = DefinedName(NOME_LAYOUT, attr_text='"espelho"')
    wb.defined_names[NOME_ESTRUTURA] = DefinedName(NOME_ESTRUTURA, attr_text=str(ESTRUTURA))

    # ---------------------------------------------------------- FORNECEDORES
    wf = wb.create_sheet(ABA_FORN)
    _cab(wf, 1, [c[0] for c in COLS_FORN], [c[2] for c in COLS_FORN])
    wf.row_dimensions[1].height = 32
    for r, f in enumerate(fornecedores, 2):
        item = db.para_painel(f)
        for c, (_, k, _) in enumerate(COLS_FORN, 1):
            v = codigo(f["id"]) if k == "id" else item.get(k)
            if k == "at":
                v = "Sim" if f["ativo"] else "Não"
            elif k == "ad":
                v = "Sim" if f.get("adiantamento") else "Não"
            wf.cell(r, c, v if v not in ("",) else None)
    ultima_forn = len(fornecedores) + 1
    for r in range(2, fim_forn + 1):
        for c in range(1, len(COLS_FORN) + 1):
            cel = wf.cell(r, c)
            cel.font = f_()
            cel.border = BORDA
            cel.protection = DESBLOQ
        wf.cell(r, 9).number_format = MOEDA
        wf.cell(r, 11).number_format = "@"
        wf.cell(r, 1).number_format = "@"
        for c in (1, 8, 10, 11, COL_ADIANT):
            wf.cell(r, c).alignment = Alignment(horizontal="center")
    for r in range(ultima_forn + 1, ultima_forn + 4):
        for c in range(1, len(COLS_FORN) + 1):
            wf.cell(r, c).fill = fill(ENTRADA)
    wf.freeze_panes = "C2"
    wf.auto_filter.ref = f"A1:{L(len(COLS_FORN))}{fim_forn}"
    wf["N1"] = "Próximo código livre:"
    wf["N1"].font = f_(bold=True)
    wf["O1"] = formula_proximo_codigo(fim_forn)
    wf["O1"].font = f_(bold=True, color="B42318", size=11)
    # na linha 1, porque o filtro do cadastro pode esconder a linha 2
    wf["P1"] = ("Cadastre um fornecedor novo na primeira linha vazia (fundo amarelo) usando esse código. "
                "A linha dele aparece sozinha nas abas LANÇAMENTOS.")
    wf["P1"].font = f_(italic=True, color="667085", size=9)
    wf.column_dimensions["N"].width = 22
    wf.column_dimensions["O"].width = 10
    wf.conditional_formatting.add(f"A2:{L(len(COLS_FORN))}{ultima_forn + LINHAS_FORN_LIVRES}",
                                  FormulaRule(formula=['$J2="Não"'], font=Font(name=FONTE, color="98A2B3")))
    wf.conditional_formatting.add(f"A2:A{ultima_forn + LINHAS_FORN_LIVRES}",
                                  FormulaRule(formula=['AND($A2<>"",COUNTIF($A$2:$A$2000,$A2)>1)'],
                                              fill=fill("F8B4B4"), font=Font(name=FONTE, bold=True, color="8B0000")))

    # ---------------------------------------------------------- LISTAS
    wls = wb.create_sheet("LISTAS")
    _cab(wls, 1, [t for t, _ in LISTAS], [30, 26, 28, 44, 18])
    for c, (_, k) in enumerate(LISTAS, 1):
        vals = sorted({(f.get(db.CAMPOS[k]) or "").strip() for f in fornecedores} - {""}, key=str.upper)
        uniq = {}
        for v in vals:
            uniq.setdefault(v.upper(), v)
        for r, v in enumerate(uniq.values(), 2):
            wls.cell(r, c, v).font = f_()
    wls["G1"] = "Para criar uma opção nova, escreva-a no fim da coluna. As listas do cadastro vão até a linha 400."
    wls["G1"].font = f_(italic=True, color="667085", size=9)

    _validacoes_fornecedores(wf, fim_forn)
    _proteger(wf)

    # ---------------------------------------------------------- COMO USAR
    _aba_como_usar(wb.create_sheet("COMO USAR"), ano)

    wb.save(caminho)
    return {"fornecedores": len(fornecedores), "arquivo": caminho, "ano": ano}


def _proteger(ws):
    """Protege a estrutura (sem senha): não deixa inserir/apagar linhas nem ordenar, o que desalinharia
    o cadastro das abas LANÇAMENTOS. Células desbloqueadas continuam editáveis; filtrar e formatar, liberados."""
    p = ws.protection
    p.sheet = True
    p.formatCells = p.formatColumns = p.formatRows = False
    p.autoFilter = False
    p.selectLockedCells = p.selectUnlockedCells = False
    p.insertRows = p.deleteRows = p.insertColumns = p.deleteColumns = True
    p.sort = True


def _validacoes_fornecedores(wf, fim):
    """Listas suspensas e validações da aba FORNECEDORES (recriadas também no --adicionar,
    porque o Excel grava as listas num formato que a leitura descarta)."""
    wf.data_validations.dataValidation = []
    for col, (_, k) in zip("ABCDE", LISTAS):
        alvo = {"g": "C", "e": "D", "c": "E", "d": "F", "r": "G"}[k]
        dv = DataValidation(type="list", formula1=f"=LISTAS!${col}$2:${col}$400", allow_blank=True,
                            errorStyle="warning", showErrorMessage=True, errorTitle="Valor fora da lista",
                            error="Esse valor não está na aba LISTAS. Clique em Sim para usar assim mesmo.")
        wf.add_data_validation(dv)
        dv.add(f"{alvo}2:{alvo}{fim}")
    dv = DataValidation(type="list", formula1='"Sim,Não"', allow_blank=True)
    wf.add_data_validation(dv)
    dv.add(f"J2:J{fim}")
    dv.add(f"{L(COL_ADIANT)}2:{L(COL_ADIANT)}{fim}")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="31", allow_blank=True,
                        errorTitle="Dia inválido", error="Informe um dia de 1 a 31.")
    wf.add_data_validation(dv)
    dv.add(f"H2:H{fim}")


def _aba_lancamentos(ws, alinhados, ano):
    """alinhados: um item por linha do cadastro, a partir da linha 2 (fornecedor do banco ou None)."""
    ncol = len(FIXAS) + 24 + 1
    ws["A1"] = f"LANÇAMENTOS DE NOTAS {ano} – DESPESAS DE TI"
    ws["A1"].font = f_(size=14, bold=True, color=AZUL)
    ws["A2"] = ("Digite só a NOTA e o VALOR de cada mês: o fornecedor vem da aba FORNECEDORES (mesma linha). "
                "Sem nota no mês: N/A no VALOR. Cores: vermelho = vencido sem nota; amarelo = vence em até 10 dias; verde = lançado.")
    ws["A2"].font = f_(italic=True, size=9, color="555555")

    for m in range(12):
        c = COL_MES1 + 2 * m
        ws.merge_cells(start_row=3, start_column=c, end_row=3, end_column=c + 1)
        cel = ws.cell(3, c, f"{MESES[m]}/{ano}")
        cel.font = f_(bold=True, color="FFFFFF")
        cel.fill = fill("2E5E8C" if m % 2 == 0 else "3F73A6")
        cel.alignment = Alignment(horizontal="center")
    cab = FIXAS + [x for m in range(12) for x in (f"NOTA {MESES[m]}", f"VALOR {MESES[m]}")] + ["TOTAL ANO"]
    larg = [9, 32, 22, 30, 5, 6, 14] + [12, 12.5] * 12 + [14]
    _cab(ws, LINHA_CAB, cab, larg)
    ws.row_dimensions[LINHA_CAB].height = 28

    fim = LINHA_DADOS + len(alinhados) - 1
    ws.cell(LINHA_TOTAL, 1, "TOTAL")
    for c in range(1, ncol + 1):
        cel = ws.cell(LINHA_TOTAL, c)
        cel.font = f_(bold=True)
        cel.fill = fill("EAEEF2")
        cel.border = BORDA
    for m in range(12):
        cv = L(COL_MES1 + 2 * m + 1)
        ws[f"{cv}{LINHA_TOTAL}"] = f"=SUM({cv}{LINHA_DADOS}:{cv}{fim})"
        ws[f"{cv}{LINHA_TOTAL}"].number_format = MOEDA
        cn = L(COL_MES1 + 2 * m)
        ws[f"{cn}{LINHA_TOTAL}"] = f'=COUNTA({cn}{LINHA_DADOS}:{cn}{fim})&" notas"'
        ws[f"{cn}{LINHA_TOTAL}"].alignment = Alignment(horizontal="center")
    ct = L(ncol)
    ws[f"{ct}{LINHA_TOTAL}"] = f"=SUM({ct}{LINHA_DADOS}:{ct}{fim})"
    ws[f"{ct}{LINHA_TOTAL}"].number_format = MOEDA

    forn = f"{ABA_FORN}!"
    for i, f in enumerate(alinhados):
        r, fr = LINHA_DADOS + i, 2 + i
        ws[f"A{r}"] = f'=IF({forn}$A{fr}="","",{forn}$A{fr}&"")'
        ws[f"B{r}"] = f'=IF($A{r}="","",{forn}$B{fr}&"")'
        ws[f"C{r}"] = f'=IF($A{r}="","",{forn}$D{fr}&"")'
        ws[f"D{r}"] = f'=IF($A{r}="","",{forn}$F{fr}&"")'
        ws[f"E{r}"] = f'=IF(OR($A{r}="",{forn}$H{fr}=""),"",{forn}$H{fr}+0)'
        ws[f"F{r}"] = f'=IF($A{r}="","",{forn}$J{fr}&"")'
        ws[f"G{r}"] = f'=IF($A{r}="","",{forn}$G{fr}&"")'
        vals = ",".join(f"{L(COL_MES1 + 2 * m + 1)}{r}" for m in range(12))
        ws[f"{ct}{r}"] = f'=IF($A{r}="","",SUM({vals}))'
        if f is not None:
            for m in range(12):
                v = f["pagamentos"].get(f"{ano}-{m + 1:02d}")
                cn, cv = COL_MES1 + 2 * m, COL_MES1 + 2 * m + 1
                if isinstance(v, dict):
                    ws.cell(r, cn, nota_planilha(v) or None)
                    ws.cell(r, cv, v.get("v"))
                elif isinstance(v, (int, float)):
                    ws.cell(r, cv, v)
                elif v not in (None, ""):
                    ws.cell(r, cv, str(v))
        for c in range(1, ncol + 1):
            cel = ws.cell(r, c)
            cel.font = f_()
            cel.border = BORDA
        for m in range(12):
            cn, cv = ws.cell(r, COL_MES1 + 2 * m), ws.cell(r, COL_MES1 + 2 * m + 1)
            cn.number_format = "@"
            cn.alignment = Alignment(horizontal="center")
            cv.number_format = MOEDA
            cn.protection = cv.protection = DESBLOQ
        ws[f"{ct}{r}"].number_format = MOEDA
        for c in (1, 5, 6):
            ws.cell(r, c).alignment = Alignment(horizontal="center")
        for c in (*range(1, len(FIXAS) + 1), ncol):
            ws.cell(r, c).fill = fill("F2F4F7")

    for m in range(12):
        cn, cv = L(COL_MES1 + 2 * m), L(COL_MES1 + 2 * m + 1)
        rng = f"{cn}{LINHA_DADOS}:{cv}{fim}"
        r0 = LINHA_DADOS
        venc = f"DATE({ano},{m + 1},MIN($E{r0},DAY(DATE({ano},{m + 2},0))))"
        vazio = f"AND(${cn}{r0}=\"\",${cv}{r0}=\"\")"
        base = f'AND($A{r0}<>"",$F{r0}="Sim",ISNUMBER($E{r0}),{vazio}'
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND($A{r0}="",OR(${cn}{r0}<>"",${cv}{r0}<>""))'],
                                                       fill=fill("8B0000"), font=Font(name=FONTE, color="FFFFFF", bold=True),
                                                       stopIfTrue=True))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"{base},{venc}<TODAY())"], fill=fill(COR_AGUARDA),
                                                       font=Font(name=FONTE, color=COR_AGUARDA_TXT, bold=True), stopIfTrue=True))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"{base},{venc}-TODAY()<=10)"], fill=fill("FFE082"),
                                                       stopIfTrue=True))
        adt = (f'AND(ISNUMBER(${cv}{r0}),OR(UPPER(TRIM(${cn}{r0}))="{MARCA_ADT}",'
               f'AND(${cn}{r0}="",{ABA_FORN}!${L(COL_ADIANT)}{r0 - DESLOC}="Sim")))')
        ws.conditional_formatting.add(rng, FormulaRule(formula=[adt], fill=fill("FDE7C8"),
                                                       font=Font(name=FONTE, color="9A3412", bold=True), stopIfTrue=True))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"OR(${cn}{r0}<>\"\",ISNUMBER(${cv}{r0}))"],
                                                       fill=fill("E1F3E8")))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"ISTEXT(${cv}{r0})"],
                                                       font=Font(name=FONTE, color="98A2B3")))
    ws.conditional_formatting.add(f"A{LINHA_DADOS}:{L(len(FIXAS))}{fim}", FormulaRule(formula=[f'$F{LINHA_DADOS}="Não"'],
                                                                         font=Font(name=FONTE, color="98A2B3")))
    ws.freeze_panes = ws.cell(LINHA_DADOS, COL_MES1)
    ws.auto_filter.ref = f"A{LINHA_CAB}:{ct}{fim}"
    _proteger(ws)


def _aba_como_usar(ws, ano):
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["B"].width = 110
    linhas = [
        ("COMO USAR A PLANILHA DE CONTROLE", "t"),
        ("O planner lê esta planilha sempre que ela é salva. Não é preciso abrir o planner para lançar.", None),
        ("", None),
        ("LANÇAR UMA NOTA (aba LANÇAMENTOS)", "h"),
        ("Na linha do fornecedor, preencha a NOTA e o VALOR do mês. É o que envia o processo para pagamento e encerra o aviso.", None),
        ("Mês sem cobrança: escreva N/A na coluna VALOR do mês.", None),
        ("ADIANTAMENTO (boleto pago antes da nota): escreva ADT na NOTA e o valor do boleto no VALOR. Quando a nota chegar, troque para ADT e o número, por exemplo: ADT 12345.", None),
        ("Fornecedor que é sempre adiantamento: marque ADIANTAMENTO = Sim na aba FORNECEDORES. Aí basta o VALOR do boleto no mês; a nota entra depois na NOTA (o ADT é opcional).", None),
        ("Laranja: adiantamento pago e aguardando a nota fiscal. O painel lista esses meses em 'adiantamentos aguardando nota'.", None),
        ("As colunas CÓDIGO, FORNECEDOR, EMPRESA, DESPESA, DIA, ATIVO e RATEIO vêm sozinhas da aba FORNECEDORES e ficam bloqueadas.", None),
        ("Salve (Ctrl+S). Em poucos segundos o painel mostra o lançamento. Apagar uma nota na planilha apaga no planner.", None),
        ("", None),
        ("FORNECEDOR NOVO", "h"),
        ("Na aba FORNECEDORES, use a primeira linha vazia (fundo amarelo) e o código mostrado em 'Próximo código livre'.", None),
        ("Preencha nome, empresa, despesa, dia de vencimento, valor previsto, Ativo = Sim e o mês em que a cobrança começa (ex.: 2026-12).", None),
        ("Pronto: a linha do fornecedor aparece sozinha, na mesma posição, em cada aba LANÇAMENTOS.", None),
        ("Contrato encerrado: mude Ativo para Não. Para tirar o fornecedor do planner, apague o conteúdo da linha dele no cadastro.", None),
        ("", None),
        ("PROTEÇÃO", "h"),
        ("As abas estão protegidas, sem senha, para não inserir, apagar ou ordenar linhas: isso desalinharia o cadastro dos lançamentos.", None),
        ("Filtrar continua liberado (setas do cabeçalho). Não desproteja a planilha para inserir linhas.", None),
        ("", None),
        ("CORES NA ABA LANÇAMENTOS", "h"),
        ("Cinza: aguardando nota (o dia de vencimento passou e a nota ainda não foi lançada).  Amarelo: vence em até 10 dias.  Verde: nota lançada.  Laranja: adiantamento aguardando nota.  Texto cinza-claro: sem cobrança (N/A).", None),
        ("Vermelho escuro: há nota digitada numa linha sem fornecedor no cadastro. Ela não vai para o planner.", None),
        ("", None),
        ("CUIDADOS", "h"),
        ("Não mude os códigos de fornecedores que já existem: é por eles que a planilha se liga ao planner.", None),
        ("Notas lançadas pelo painel e que não estão na planilha aparecem no painel como 'lançado no painel e que falta na planilha'. Copie-as para a planilha.", None),
        (f"Ano novo: em dezembro, com a planilha fechada, rode 'python exportar_planilha.py --ano {ano + 1} --adicionar' na pasta do planner. A aba do ano seguinte é criada nesta mesma planilha.", None),
    ]
    for i, (t, k) in enumerate(linhas, 2):
        c = ws.cell(i, 2, t)
        c.font = f_(size=15, bold=True, color=AZUL) if k == "t" else f_(size=11, bold=True, color=AZUL) if k == "h" else f_(size=10)
        c.alignment = Alignment(wrap_text=True, vertical="top")


# ====================================================================== ler
def _txt(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def _num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return round(float(v), 6)
    if isinstance(v, str):
        s = v.strip().replace("R$", "").replace(" ", "")
        if re.fullmatch(r"-?[\d.]*,\d{1,2}|-?\d+(\.\d{1,2})?", s or "x"):
            return round(float(s.replace(".", "").replace(",", ".") if "," in s else s), 2)
    return None


def _mes(v) -> str | None:
    if isinstance(v, (datetime, date)):
        return f"{v.year}-{v.month:02d}"
    s = _txt(v)
    m = re.fullmatch(r"(\d{4})[-/](\d{1,2})", s) or re.fullmatch(r"(\d{1,2})[-/](\d{4})", s)
    if not m:
        return None
    a, b = m.groups()
    ano, mes = (int(a), int(b)) if len(a) == 4 else (int(b), int(a))
    return f"{ano}-{mes:02d}" if 1 <= mes <= 12 else None


def _col_primeiro_mes(ws) -> int:
    """Coluna da NOTA JAN pelo cabeçalho (a coluna RATEIO entrou na versão 13 e empurrou os meses)."""
    for row in ws.iter_rows(min_row=LINHA_CAB, max_row=LINHA_CAB, values_only=True):
        for i, x in enumerate(row, 1):
            if _txt(x).upper().startswith("NOTA JAN"):
                return i
    return COL_MES1_SEM_RATEIO


def ler(caminho: str) -> dict:
    """Lê cadastro e lançamentos. Retorna {'fornecedores': {id: campos}, 'lancamentos': {id: {AAAA-MM: valor}}, 'erros': [...]}."""
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")          # "Data Validation extension is not supported": irrelevante para a leitura
        wb = load_workbook(caminho, data_only=True, read_only=True)
    erros, forn, lanc, anos, posicoes, col_mes1 = [], {}, {}, set(), {}, {}
    espelho = NOME_LAYOUT in wb.defined_names
    cod_da_linha = {}                     # layout espelho: linha do cadastro -> código
    if ABA_FORN not in wb.sheetnames:
        raise ValueError(f'A planilha não tem a aba "{ABA_FORN}".')
    linhas = list(wb[ABA_FORN].iter_rows(min_row=1, values_only=True))
    cab = [(_txt(x)).upper() for x in linhas[0]]
    idx = {}
    for nome, k, _ in COLS_FORN:
        if nome in cab:
            idx[k] = cab.index(nome)
    if "id" not in idx or "f" not in idx:
        raise ValueError("A aba FORNECEDORES precisa das colunas CÓDIGO e FORNECEDOR.")
    for n, row in enumerate(linhas[1:], 2):
        val = lambda k: row[idx[k]] if k in idx and idx[k] < len(row) else None
        cod = _txt(val("id")).upper()
        nome = _txt(val("f"))
        if not cod and not nome:
            continue
        if not cod:
            erros.append(f"FORNECEDORES linha {n}: '{nome}' está sem código.")
            continue
        if not re.fullmatch(r"[A-Z0-9_-]{1,64}", cod):
            erros.append(f"FORNECEDORES linha {n}: código inválido '{cod}'.")
            continue
        if cod in forn:
            erros.append(f"FORNECEDORES linha {n}: código {cod} repetido; esta linha foi ignorada.")
            continue
        if not nome:
            erros.append(f"FORNECEDORES linha {n}: código {cod} sem nome de fornecedor.")
            continue
        dia = val("dia")
        try:
            dia = int(dia) if dia not in (None, "") else None
            if dia is not None and not 1 <= dia <= 31:
                raise ValueError
        except (TypeError, ValueError):
            erros.append(f"FORNECEDORES linha {n}: dia de vencimento inválido para {cod}; ficou sem dia.")
            dia = None
        ini = _mes(val("ini")) if val("ini") not in (None, "") else None
        if val("ini") not in (None, "") and not ini:
            erros.append(f"FORNECEDORES linha {n}: início da cobrança de {cod} deve ser AAAA-MM.")
        cod_da_linha[n] = cod
        forn[cod] = {
            "f": nome, "g": _txt(val("g")), "e": _txt(val("e")), "c": _txt(val("c")), "d": _txt(val("d")),
            "r": _txt(val("r")), "dia": dia, "v": _num(val("v")),
            "at": _txt(val("at")).lower() not in ("não", "nao", "n", "0", "false"),
            "o": _txt(val("o")), "ini": ini, "_linha": n,
        }
        if "ad" in idx:                   # planilhas sem a coluna ADIANTAMENTO não mexem nessa marcação
            forn[cod]["ad"] = _txt(val("ad")).lower() in ("sim", "s", "x", "1", "true")

    for aba in wb.sheetnames:
        if not aba.upper().startswith(PREFIXO_LANC.upper()):
            continue
        try:
            ano = int(aba.split()[-1])
        except ValueError:
            continue
        anos.add(str(ano))
        ws = wb[aba]
        c1 = _col_primeiro_mes(ws)
        col_mes1[str(ano)] = c1
        for n, row in enumerate(ws.iter_rows(min_row=LINHA_DADOS, values_only=True), LINHA_DADOS):
            if espelho:
                cod = cod_da_linha.get(n - DESLOC, "")
                if not cod:
                    if any(_txt(x) for x in row[c1 - 1:c1 - 1 + 24]):
                        erros.append(f"{aba} linha {n}: tem lançamentos, mas a linha {n - DESLOC} da aba FORNECEDORES "
                                     "está sem fornecedor válido; lançamentos ignorados.")
                    continue
            else:
                cod = _txt(row[0] if row else None).upper()
            if not cod or cod == "TOTAL":
                continue
            posicoes.setdefault(f"{ano}:{cod}", n)
            if cod not in forn:
                if any(_txt(x) for x in row[c1 - 1:c1 - 1 + 24]):
                    erros.append(f"{aba} linha {n}: código {cod} não existe na aba FORNECEDORES; lançamentos ignorados.")
                continue
            meses = lanc.setdefault(cod, {})
            for m in range(12):
                i = c1 - 1 + 2 * m
                nota = _txt(row[i]) if i < len(row) else ""
                bruto = row[i + 1] if i + 1 < len(row) else None
                valor = _num(bruto)
                texto = _txt(bruto) if valor is None else ""
                chave = f"{ano}-{m + 1:02d}"
                adt = re.fullmatch(MARCA_ADT + r"(?:[\s:\-–]+(.*))?", nota, re.I) if nota else None
                if adt:
                    nf = (adt.group(1) or "").strip() or None
                    if valor is None and not nf:
                        erros.append(f"{aba} linha {n} {MESES[m]}: adiantamento (ADT) sem o valor do boleto; ignorado.")
                    else:
                        if texto:
                            erros.append(f"{aba} linha {n} {MESES[m]}: valor '{texto}' não é número.")
                        meses[chave] = {"nf": nf, "v": valor, "ad": True}
                elif nota:
                    if texto:
                        erros.append(f"{aba} linha {n} {MESES[m]}: valor '{texto}' não é número; lançada só a nota {nota}.")
                    meses[chave] = {"nf": nota, "v": valor}
                elif valor is not None:
                    meses[chave] = valor
                elif texto:
                    meses[chave] = texto.upper() if texto.upper() in ("N/A", "PAGO", "CONTESTADA") else texto
    wb.close()
    linhas_forn = {cod: c["_linha"] for cod, c in forn.items()}
    ultima_forn = max(linhas_forn.values(), default=1)
    return {"fornecedores": forn, "lancamentos": lanc, "anos": anos, "erros": erros,
            "posicoes": posicoes, "col_mes1": col_mes1, "linhas_forn": linhas_forn, "ultima_forn": ultima_forn,
            "layout": "espelho" if espelho else "codigo"}


# ====================================================================== sincronizar
def _norm(v):
    """Lançamento em forma comparável: (nota, valor) ou ('texto', status)."""
    if isinstance(v, dict):
        return (v.get("nf") or None, v.get("v"), bool(v.get("ad")))
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return (None, float(v), False)
    return ("texto", v)


def _mesmo_num(a, b) -> bool:
    if a is None or b is None:
        return a is b
    return abs(float(a) - float(b)) < 0.006


def _igual(a, b) -> bool:
    x, y = _norm(a), _norm(b)
    if x[0] == "texto" or y[0] == "texto":
        return x == y
    return x[0] == y[0] and _mesmo_num(x[1], y[1]) and x[2:] == y[2:]


LIMITE_REMOCOES = 15          # acima disso a leitura não remove nada sem confirmação


def _backup_banco(con) -> str | None:
    """Cópia do banco em dados/backup_sync antes de remover algo (mantém as 30 mais recentes)."""
    import sqlite3
    arq = con.execute("PRAGMA database_list").fetchone()[2]
    if not arq:
        return None
    pasta = os.path.join(os.path.dirname(arq), "backup_sync")
    os.makedirs(pasta, exist_ok=True)
    destino = os.path.join(pasta, f"planner_{datetime.now():%Y%m%d_%H%M%S_%f}.db")
    dst = sqlite3.connect(destino)
    try:
        con.backup(dst)
    finally:
        dst.close()
    antigos = sorted(f for f in os.listdir(pasta) if f.endswith(".db"))
    for f in antigos[:-30]:
        try:
            os.remove(os.path.join(pasta, f))
        except OSError:
            pass
    return destino


def sincronizar(con, caminho: str, hoje: date | None = None, permitir_remocoes: bool = False) -> dict:
    """Aplica a planilha no banco.

    - o que está na planilha prevalece;
    - lançamento que veio da planilha (ou de versões anteriores) e foi apagado dela é removido do planner;
    - fornecedor que veio da planilha e foi apagado da aba FORNECEDORES fica inativo/excluído no planner;
    - o que foi lançado pelo painel nunca é removido pela planilha (aparece em "falta na planilha");
    - mais de LIMITE_REMOCOES remoções numa leitura só acontecem com permitir_remocoes=True.
    """
    hoje = hoje or date.today()
    dados = ler(caminho)
    atuais = {f["id"]: f for f in db.carregar_fornecedores(con, incluir_excluidos=True)}
    origem = db.origens(con)
    rel = {"fornecedores_novos": [], "fornecedores_alterados": [], "notas_novas": 0, "notas_alteradas": 0,
           "registros_novos": 0, "so_no_planner": [], "erros": list(dados["erros"]),
           "removidos": [], "remocoes_bloqueadas": [], "backup": None}

    # ---------------------------------------------------------- 1. planejar
    gravar_forn, gravar_pag, marcar_pag, marcar_forn = [], {}, [], []
    for cod, campos in dados["fornecedores"].items():
        fid = cod.lower()
        campos = dict(campos)
        campos.pop("_linha", None)
        atual = atuais.get(fid)
        if atual is None:
            campos["ini"] = campos["ini"] or f"{hoje.year}-{hoje.month:02d}"
            gravar_forn.append((fid, campos))
            rel["fornecedores_novos"].append(f"{cod} {campos['f']}")
            continue
        if origem.get(("*", fid)) != "planilha":
            marcar_forn.append(fid)
        painel = db.para_painel(atual)
        if campos["ini"] is None:
            campos.pop("ini")
        mud = {k: v for k, v in campos.items()
               if not (_mesmo_num(painel.get(k), v) if k == "v" else painel.get(k) == v)}
        if atual["excluido"]:
            mud["x"] = False
        if mud:
            gravar_forn.append((fid, mud))
            rel["fornecedores_alterados"].append(f"{cod} {campos['f']} ({', '.join(sorted(mud))})")

    for cod, meses in dados["lancamentos"].items():
        fid = cod.lower()
        pag_atual = (atuais.get(fid) or {}).get("pagamentos", {})
        for comp, v in meses.items():
            antes = pag_atual.get(comp)
            if antes is None:
                gravar_pag.setdefault(fid, {})[comp] = v
                if isinstance(v, (dict, int, float)):
                    rel["notas_novas"] += 1
                else:
                    rel["registros_novos"] += 1
            elif not _igual(antes, v):
                gravar_pag.setdefault(fid, {})[comp] = v
                rel["notas_alteradas"] += 1
            elif origem.get((fid, comp)) != "planilha":
                marcar_pag.append((fid, comp))          # igual à planilha: passa a ser espelho dela

    remover_pag, remover_forn = [], []
    na_planilha = dados["lancamentos"]
    for fid, f in atuais.items():
        if f["excluido"]:
            continue
        cod = codigo(fid)
        if cod not in dados["fornecedores"]:
            if origem.get(("*", fid)) == "painel":
                ins = instrucao_fornecedor(db.para_painel(f), cod, dados)
                ins["texto"] = f"{cod} {f['fornecedor']}: cadastrado no painel e ainda não está na aba FORNECEDORES"
                rel["so_no_planner"].append(ins)
            else:
                remover_forn.append((fid, f"{cod} {f['fornecedor']}: apagado da aba FORNECEDORES"))
            continue
        for comp, v in sorted(f["pagamentos"].items()):
            if comp[:4] not in dados["anos"] or comp in na_planilha.get(cod, {}):
                continue
            if origem.get((fid, comp)) == "painel":
                ins = instrucao_lancamento(cod, comp, v, dados)
                ins["texto"] = f"{cod} {f['fornecedor']} {comp}: {descrever(v)}"
                rel["so_no_planner"].append(ins)
            elif f"{comp[:4]}:{cod}" in dados["posicoes"]:
                remover_pag.append((fid, comp, f"{cod} {f['fornecedor']} {comp}: {descrever(v)} apagado da planilha"))
            else:
                rel["erros"].append(f"{cod} {f['fornecedor']} não tem linha na aba {PREFIXO_LANC}{comp[:4]}; "
                                    f"o lançamento de {comp} ({descrever(v)}) foi mantido no planner.")

    total_rem = len(remover_pag) + len(remover_forn)
    if total_rem > LIMITE_REMOCOES and not permitir_remocoes:
        rel["remocoes_bloqueadas"] = [t for *_, t in remover_pag] + [t for _, t in remover_forn]
        rel["erros"].insert(0, f"A planilha está sem {total_rem} itens que existem no planner. Por segurança nada foi "
                               f"removido. Se foi intencional, confirme no painel ou rode "
                               f"'python sincronizar_planilha.py --permitir-remocoes'.")
        remover_pag, remover_forn = [], []

    # ---------------------------------------------------------- 2. aplicar
    if remover_pag or remover_forn:
        rel["backup"] = _backup_banco(con)
    for fid, campos in gravar_forn:
        db.salvar_parcial(con, fid, campos, origem="planilha")
    for fid in marcar_forn:
        con.execute("UPDATE fornecedores SET origem = 'planilha' WHERE id = ?", (fid,))
    for fid, pag in gravar_pag.items():
        db.salvar_parcial(con, fid, {"pag": pag}, origem="planilha")
    con.executemany("UPDATE pagamentos SET origem = 'planilha' WHERE fornecedor_id = ? AND competencia = ?", marcar_pag)
    for fid, comp, texto in remover_pag:
        db.salvar_parcial(con, fid, {"pag": {comp: None}})
        rel["removidos"].append(texto)
    for fid, texto in remover_forn:
        db.salvar_parcial(con, fid, {"x": True})
        rel["removidos"].append(texto)

    rel["posicoes"] = dados["posicoes"]
    rel["col_mes1"] = dados["col_mes1"]
    rel["linhas_forn"] = dados["linhas_forn"]
    rel["ultima_forn"] = dados["ultima_forn"]
    rel["anos"] = sorted(dados["anos"])
    return rel


# ====================================================================== painel -> planilha (linhas prontas para colar)
def _br(v) -> str:
    if v is None or v == "":
        return ""
    return f"{float(v):.2f}".replace(".", ",")


def nota_planilha(v: dict) -> str:
    """Texto da célula NOTA: o número da nota, com a marca ADT quando o mês é adiantamento."""
    nf = str(v.get("nf") or "").strip()
    if v.get("ad"):
        return f"{MARCA_ADT} {nf}".strip()
    return nf


def descrever(v) -> str:
    if isinstance(v, dict):
        partes = ["adiantamento"] if v.get("ad") else []
        partes += [f"NF {v['nf']}"] if v.get("nf") else (["aguardando nota"] if v.get("ad") else [])
        if v.get("v") is not None:
            partes.append("R$ " + _br(v["v"]))
        return " · ".join(partes) or "lançado"
    if isinstance(v, (int, float)):
        return "R$ " + _br(v)
    return str(v)


def instrucao_fornecedor(item: dict, cod: str, info: dict | None = None, acao: str = "salvar") -> dict:
    """Linha do cadastro pronta para colar na aba FORNECEDORES (colunas A a M)."""
    info = info or {}
    linha = (info.get("linhas_forn") or {}).get(cod)
    anos = sorted(info.get("anos") or [])
    if acao == "excluir":
        onde = (f"Na aba FORNECEDORES, linha {linha}, mude a coluna ATIVO (J) para Não." if linha else
                "Esse fornecedor não está na aba FORNECEDORES; não há nada a mudar na planilha.")
        return {"cod": cod, "copiar": "", "onde": onde}
    valores = [cod, item.get("f") or "", item.get("g") or "", item.get("e") or "", item.get("c") or "",
               item.get("d") or "", item.get("r") or "", "" if item.get("dia") is None else str(item["dia"]),
               _br(item.get("v")), "Sim" if item.get("at") else "Não", item.get("ini") or "", item.get("o") or "",
               "Sim" if item.get("ad") else "Não"]
    copiar = "\t".join(str(x).replace("\t", " ").replace("\n", " ") for x in valores)
    if linha:
        onde = (f"Na aba FORNECEDORES, clique na célula A{linha} (linha do {cod}) e cole com Ctrl+V, "
                f"por cima da linha atual. Sem isso, a planilha desfaz a alteração na próxima leitura.")
    else:
        prox = (info.get("ultima_forn") or 1) + 1
        onde = f"Na aba FORNECEDORES, clique na célula A{prox} (primeira linha vazia) e cole com Ctrl+V."
        if info.get("layout") == "espelho":
            onde += " A linha dele aparece sozinha nas abas LANÇAMENTOS."
        elif anos:
            onde += (" Depois, na aba " + " e na aba ".join(f"LANÇAMENTOS {a}" for a in anos) +
                     f", digite {cod} na primeira linha vazia da coluna CÓDIGO.")
    return {"cod": cod, "copiar": copiar, "onde": onde}


def instrucao_lancamento(cod: str, comp: str, valor, info: dict | None = None) -> dict:
    """NOTA e VALOR do mês prontos para colar nas duas células do mês na aba LANÇAMENTOS."""
    info = info or {}
    ano, mes = comp[:4], int(comp[5:7])
    if isinstance(valor, dict):
        copiar = f"{nota_planilha(valor)}\t{_br(valor.get('v'))}"
    elif isinstance(valor, (int, float)):
        copiar = f"\t{_br(valor)}"
    else:
        copiar = f"\t{valor or ''}"
    col = L((info.get("col_mes1") or {}).get(str(ano), COL_MES1) + 2 * (mes - 1))
    aba = f"{PREFIXO_LANC}{ano}"
    linha = (info.get("posicoes") or {}).get(f"{ano}:{cod}")
    if str(ano) not in set(info.get("anos") or []):
        onde = f"A planilha ainda não tem a aba {aba}. Crie com: python exportar_planilha.py --ano {ano} --adicionar"
    elif linha:
        onde = f"Na aba {aba}, clique na célula {col}{linha} (linha do {cod}, coluna NOTA {MESES[mes - 1]}) e cole com Ctrl+V."
    else:
        onde = (f"Na aba {aba}, digite {cod} na primeira linha vazia da coluna CÓDIGO e cole na coluna "
                f"{col} (NOTA {MESES[mes - 1]}) dessa linha.")
    return {"cod": cod, "comp": comp, "copiar": copiar, "onde": onde}


def proximo_codigo(con, info: dict | None = None) -> str:
    """Próximo código da sequência F001, F002... considerando o planner e a planilha."""
    usados = {r[0] for r in con.execute("SELECT id FROM fornecedores")}
    ativos = [r[0] for r in con.execute("SELECT id FROM fornecedores WHERE excluido = 0")]
    nums = [int(i[1:]) for i in ativos if re.fullmatch(r"f\d+", i)]
    nums += [int(c[1:]) for c in ((info or {}).get("linhas_forn") or {}) if re.fullmatch(r"F\d+", c)]
    n = max(nums, default=0) + 1
    while f"f{n:03d}" in usados:          # código de fornecedor excluído não é reaproveitado
        n += 1
    return f"F{n:03d}"


# ====================================================================== ano seguinte
def adicionar_ano(con, caminho: str, ano: int) -> dict:
    """Acrescenta a aba LANÇAMENTOS <ano> na planilha existente, espelhando a aba FORNECEDORES. Faz backup antes."""
    import shutil
    import warnings
    titulo = f"{PREFIXO_LANC}{ano}"
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")          # aviso das listas do Excel, recriadas abaixo
        wb = load_workbook(caminho)
    if titulo in wb.sheetnames:
        raise FileExistsError(f'A planilha já tem a aba "{titulo}".')
    if ABA_FORN not in wb.sheetnames:
        raise ValueError(f'A planilha não tem a aba "{ABA_FORN}".')
    if NOME_LAYOUT not in wb.defined_names:
        raise ValueError("Esta planilha é do formato antigo (código digitado na aba LANÇAMENTOS). Gere-a no formato "
                         "novo com 'python exportar_planilha.py --substituir' antes de criar a aba de outro ano.")
    wf = wb[ABA_FORN]
    por_cod = {codigo(f["id"]): f for f in db.carregar_fornecedores(con)}
    alinhados = [por_cod.get(_txt(wf.cell(r, 1).value).upper()) for r in range(2, wf.max_row + 1)]
    fornecedores = [f for f in alinhados if f is not None]
    pasta = os.path.join(os.path.dirname(os.path.abspath(caminho)), "backup_planilha")
    os.makedirs(pasta, exist_ok=True)
    base, ext = os.path.splitext(os.path.basename(caminho))
    backup = os.path.join(pasta, f"{base}_{datetime.now():%Y%m%d_%H%M%S}{ext}")
    shutil.copy2(caminho, backup)
    ws = wb.create_sheet(titulo, 0)
    _aba_lancamentos(ws, alinhados, ano)
    _validacoes_fornecedores(wf, wf.max_row)
    wb.active = 0
    for outra in wb.worksheets[1:]:
        outra.sheet_view.tabSelected = False
    try:
        wb.save(caminho)
    except PermissionError:
        raise PermissionError("Não foi possível salvar: feche a planilha no Excel e rode o comando de novo.") from None
    return {"aba": titulo, "fornecedores": len(fornecedores), "backup": backup}


def _estrutura(wb) -> int:
    d = wb.defined_names.get(NOME_ESTRUTURA)
    try:
        return int(str(d.attr_text).strip('"')) if d is not None else 1
    except ValueError:
        return 1


def _coluna_adiantamento(wf) -> bool:
    """Acrescenta a coluna ADIANTAMENTO (M) no cadastro, se faltar. Retorna True se acrescentou."""
    cab = [_txt(c.value).upper() for c in wf[1]]
    if "ADIANTAMENTO" in cab:
        return False
    col = COL_ADIANT
    if _txt(wf.cell(1, col).value):
        raise ValueError(f"A coluna {L(col)} da aba FORNECEDORES já tem outro conteúdo; mova-o antes de atualizar.")
    modelo = wf.cell(1, col - 1)
    cel = wf.cell(1, col, "ADIANTAMENTO")
    cel.font, cel.fill, cel.alignment, cel.border = (copy(modelo.font), copy(modelo.fill),
                                                     copy(modelo.alignment), copy(modelo.border))
    wf.column_dimensions[L(col)].width = COLS_FORN[col - 1][2]
    for r in range(2, wf.max_row + 1):
        c = wf.cell(r, col)
        ant = wf.cell(r, col - 1)
        c.font, c.border, c.fill = f_(), BORDA, copy(ant.fill)
        c.protection = DESBLOQ
        c.alignment = Alignment(horizontal="center")
    if wf.auto_filter.ref:
        ini, fim = wf.auto_filter.ref.split(":")
        wf.auto_filter.ref = f"{ini}:{L(col)}{re.sub(r'[A-Z]+', '', fim)}"
    return True


def _vermelho_antigo(wb) -> bool:
    """Alguma aba LANÇAMENTOS ainda pinta de vermelho o mês sem nota (antes da v42)?"""
    for ws in wb.worksheets:
        if not ws.title.upper().startswith(PREFIXO_LANC.upper()):
            continue
        for cf in ws.conditional_formatting:
            for regra in cf.rules:
                cor = getattr(getattr(getattr(regra.dxf, "fill", None), "fgColor", None), "rgb", None) if regra.dxf else None
                cor2 = getattr(getattr(getattr(regra.dxf, "fill", None), "bgColor", None), "rgb", None) if regra.dxf else None
                if any(isinstance(c, str) and c.upper().endswith("F8B4B4") for c in (cor, cor2)):
                    return True
    return False


def atualizar_planilha(caminho: str) -> dict:
    """Atualiza a estrutura de uma planilha gerada por versões anteriores, sem mexer nos lançamentos:
    coluna RATEIO e cores (adiantamento; cinza de "aguardando nota") nas abas LANÇAMENTOS, coluna ADIANTAMENTO
    no cadastro e a aba COMO USAR.

    As abas LANÇAMENTOS são refeitas e as notas e valores digitados são copiados como estão, mês a mês.
    Faz backup antes. Planilha já atualizada: não muda nada.
    """
    import shutil
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")          # aviso das listas do Excel, recriadas abaixo
        wb = load_workbook(caminho)
    if NOME_LAYOUT not in wb.defined_names or ABA_FORN not in wb.sheetnames:
        raise ValueError("Esta planilha é do formato antigo. Gere-a de novo com 'python exportar_planilha.py --substituir'.")
    wf = wb[ABA_FORN]
    tem_adiant = "ADIANTAMENTO" in [_txt(c.value).upper() for c in wf[1]]
    abas_velhas = [ws for ws in wb.worksheets if ws.title.upper().startswith(PREFIXO_LANC.upper())
                   and _col_primeiro_mes(ws) != COL_MES1]
    formula_ok = "_xlfn.AGGREGATE" in str(wf["O1"].value or "") or "próximo código" not in _txt(wf["N1"].value).lower()
    if _estrutura(wb) >= ESTRUTURA and tem_adiant and not abas_velhas and formula_ok and not _vermelho_antigo(wb):
        return {"abas": [], "backup": None, "celulas": 0, "coluna_adiantamento": False}
    abas = [ws for ws in wb.worksheets if ws.title.upper().startswith(PREFIXO_LANC.upper())]
    pasta = os.path.join(os.path.dirname(os.path.abspath(caminho)), "backup_planilha")
    os.makedirs(pasta, exist_ok=True)
    base, ext = os.path.splitext(os.path.basename(caminho))
    backup = os.path.join(pasta, f"{base}_antes_atualizar_{datetime.now():%Y%m%d_%H%M%S}{ext}")
    shutil.copy2(caminho, backup)
    ativa = wb.active.title
    if "próximo código" in _txt(wf["N1"].value).lower():          # corrige a fórmula do próximo código (_xlfn)
        m = re.search(r"\$A\$2:\$A\$(\d+)", str(wf["O1"].value or ""))
        wf["O1"].value = formula_proximo_codigo(int(m.group(1)) if m else wf.max_row + LINHAS_FORN_LIVRES)
    coluna_nova = _coluna_adiantamento(wf)
    n_forn = wf.max_row - 1
    celulas, feitas = 0, []
    for velha in abas:
        titulo, pos = velha.title, wb.worksheets.index(velha)
        ano = int(titulo.split()[-1])
        c1 = _col_primeiro_mes(velha)
        digitado = {}
        for r in range(LINHA_DADOS, velha.max_row + 1):
            for c in range(c1, c1 + 24):
                v = velha.cell(r, c).value
                if v not in (None, ""):
                    digitado[(r, c - c1 + COL_MES1)] = v
        linhas = max(n_forn, max((r for r, _ in digitado), default=0) - LINHA_DADOS + 1)
        wb.remove(velha)
        nova = wb.create_sheet(titulo, pos)
        _aba_lancamentos(nova, [None] * linhas, ano)
        for (r, c), v in digitado.items():
            nova.cell(r, c).value = v
        celulas += len(digitado)
        feitas.append(titulo)
    _validacoes_fornecedores(wf, wf.max_row)
    if "COMO USAR" in wb.sheetnames:                 # instruções e legenda de cores atualizadas
        velha = wb["COMO USAR"]
        pos = wb.worksheets.index(velha)
        anos = [int(ws.title.split()[-1]) for ws in wb.worksheets
                if ws.title.upper().startswith(PREFIXO_LANC.upper()) and ws.title.split()[-1].isdigit()]
        wb.remove(velha)
        _aba_como_usar(wb.create_sheet("COMO USAR", pos), max(anos) if anos else datetime.now().year)
    wb.defined_names[NOME_ESTRUTURA] = DefinedName(NOME_ESTRUTURA, attr_text=str(ESTRUTURA))
    wb.active = wb.sheetnames.index(ativa) if ativa in wb.sheetnames else 0
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = False
    wb.active.sheet_view.tabSelected = True
    try:
        wb.save(caminho)
    except PermissionError:
        raise PermissionError("Não foi possível salvar: feche a planilha no Excel e rode o comando de novo.") from None
    return {"abas": feitas, "backup": backup, "celulas": celulas, "coluna_adiantamento": coluna_nova}


def incluir_rateio(caminho: str) -> dict:
    """Mantido para o comando --incluir-rateio (versão 13): hoje faz a atualização completa."""
    return atualizar_planilha(caminho)


def resumo(rel: dict) -> str:
    partes = []
    if rel["notas_novas"]:
        partes.append(f"{rel['notas_novas']} nota(s) nova(s)")
    if rel["notas_alteradas"]:
        partes.append(f"{rel['notas_alteradas']} lançamento(s) alterado(s)")
    if rel["registros_novos"]:
        partes.append(f"{rel['registros_novos']} registro(s) sem nota")
    if rel["fornecedores_novos"]:
        partes.append(f"{len(rel['fornecedores_novos'])} fornecedor(es) novo(s)")
    if rel["fornecedores_alterados"]:
        partes.append(f"{len(rel['fornecedores_alterados'])} cadastro(s) alterado(s)")
    rem = rel.get("removidos") or []
    n_forn = sum(1 for t in rem if "aba FORNECEDORES" in t)
    if len(rem) - n_forn:
        partes.append(f"{len(rem) - n_forn} lançamento(s) removido(s)")
    if n_forn:
        partes.append(f"{n_forn} fornecedor(es) removido(s)")
    if rel.get("remocoes_bloqueadas"):
        partes.append(f"{len(rel['remocoes_bloqueadas'])} remoção(ões) aguardando confirmação")
    return ", ".join(partes) or "nenhuma mudança"
