from isolar import isolar  # noqa: E402  (antes de importar o app)
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from datetime import date

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl  # noqa: E402

from planner import db, planilha  # noqa: E402


class Planilha(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dbp = os.path.join(self.tmp.name, "t.db")
        self.xlsx = os.path.join(self.tmp.name, "controle.xlsx")
        with db.conectar(self.dbp) as con:
            db.salvar_parcial(con, "f001", {"f": "FORNECEDOR ALFA", "e": "LOJA 1", "dia": 5, "v": 100.0, "at": True,
                                            "ini": "2026-01", "pag": {"2026-01": {"nf": "11", "v": 100.0}, "2026-02": "N/A"}})
            db.salvar_parcial(con, "f002", {"f": "FORNECEDOR BETA", "dia": 20, "v": 154.285, "at": True, "ini": "2026-01",
                                            "pag": {"2026-01": 154.285}})
            planilha.exportar(con, self.xlsx, 2026)

    def tearDown(self):
        self.tmp.cleanup()

    def sync(self, hoje=date(2026, 11, 9)):
        with db.conectar(self.dbp) as con:
            return planilha.sincronizar(con, self.xlsx, hoje)

    def editar(self, fn):
        wb = openpyxl.load_workbook(self.xlsx)
        fn(wb["LANÇAMENTOS 2026"], wb["FORNECEDORES"])
        wb.save(self.xlsx)

    def test_proximo_codigo_sem_formula_matricial(self):
        """O Excel 2016/2019 não avalia IFERROR em matriz dentro do SUMPRODUCT (mostrava F001)."""
        wf = openpyxl.load_workbook(self.xlsx)[planilha.ABA_FORN]
        self.assertIn("_xlfn.AGGREGATE(14,6,", wf["O1"].value)
        self.assertIn("Cadastre um fornecedor novo", wf["P1"].value)   # linha 1: o filtro não esconde

    @unittest.skipUnless(shutil.which("soffice"), "LibreOffice não instalado")
    def test_proximo_codigo_calculado(self):
        self.editar(lambda wl, wf: (wf.cell(3, 1, "F203"), wf.cell(4, 1, "F150")))
        out = os.path.join(self.tmp.name, "calc")
        subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", out, self.xlsx],
                       capture_output=True, timeout=120)
        wf = openpyxl.load_workbook(os.path.join(out, "controle.xlsx"), data_only=True)[planilha.ABA_FORN]
        self.assertEqual(wf["O1"].value, "F204")

    def test_rateio_vem_do_cadastro(self):
        wl = openpyxl.load_workbook(self.xlsx)["LANÇAMENTOS 2026"]
        self.assertEqual(wl.cell(planilha.LINHA_CAB, 7).value, "RATEIO")
        self.assertEqual(wl.cell(planilha.LINHA_CAB, 8).value, "NOTA JAN")
        self.assertEqual(wl["G6"].value, '=IF($A6="","",FORNECEDORES!$G2&"")')

    def _planilha_sem_rateio(self):
        """Gera a planilha como até a versão 12 (meses a partir da coluna G)."""
        from unittest import mock
        with mock.patch.object(planilha, "FIXAS", planilha.FIXAS[:-1]), \
                mock.patch.object(planilha, "COL_MES1", planilha.COL_MES1_SEM_RATEIO):
            with db.conectar(self.dbp) as con:
                planilha.exportar(con, self.xlsx, 2026, substituir=True)
        wb = openpyxl.load_workbook(self.xlsx)          # sem a coluna ADIANTAMENTO e sem a marca de estrutura
        del wb.defined_names[planilha.NOME_ESTRUTURA]
        for r in range(1, wb[planilha.ABA_FORN].max_row + 1):
            wb[planilha.ABA_FORN].cell(r, planilha.COL_ADIANT).value = None
        wb.save(self.xlsx)

    def test_le_planilha_antiga_sem_rateio(self):
        self._planilha_sem_rateio()
        d = planilha.ler(self.xlsx)
        self.assertEqual(d["col_mes1"]["2026"], 7)
        self.assertEqual(d["lancamentos"]["F001"]["2026-01"], {"nf": "11", "v": 100.0})
        ins = planilha.instrucao_lancamento("F001", "2026-11", {"nf": "9", "v": 1.0}, d)
        self.assertIn("AA6", ins["onde"])

    def test_incluir_rateio_mantem_lancamentos(self):
        self._planilha_sem_rateio()
        wb = openpyxl.load_workbook(self.xlsx)
        wb["LANÇAMENTOS 2026"]["U7"] = "555"            # NOTA AGO do F002 (coluna antiga)
        wb["LANÇAMENTOS 2026"]["V7"] = 70.5
        wb.save(self.xlsx)
        antes = planilha.ler(self.xlsx)["lancamentos"]
        r = planilha.incluir_rateio(self.xlsx)
        self.assertEqual(r["abas"], ["LANÇAMENTOS 2026"])
        self.assertTrue(os.path.exists(r["backup"]))
        d = planilha.ler(self.xlsx)
        self.assertEqual(d["col_mes1"]["2026"], 8)
        self.assertEqual(d["lancamentos"], antes)
        self.assertEqual(d["lancamentos"]["F002"]["2026-08"], {"nf": "555", "v": 70.5})
        ws = openpyxl.load_workbook(self.xlsx)["LANÇAMENTOS 2026"]
        self.assertEqual(ws.cell(planilha.LINHA_CAB, 7).value, "RATEIO")
        self.assertTrue(ws.protection.sheet)
        self.assertEqual(planilha.incluir_rateio(self.xlsx)["abas"], [])   # segunda vez: nada a fazer
        self.assertEqual(self.sync()["erros"], [])

    def test_adiantamento_na_planilha(self):
        def ed(wl, wf):
            r = self.linha(wl, "F001")
            wl.cell(r, planilha.COL_MES1 + 2 * 10, "ADT")            # NOV: boleto pago, sem nota
            wl.cell(r, planilha.COL_MES1 + 2 * 10 + 1, 500)
            wl.cell(r, planilha.COL_MES1 + 2 * 9, "adt - 777")       # OUT: adiantamento já com a nota
            wl.cell(r, planilha.COL_MES1 + 2 * 9 + 1, 480)
            wl.cell(r, planilha.COL_MES1 + 2 * 8, "ADT")             # SET: ADT sem valor -> aviso
            wf.cell(3, planilha.COL_ADIANT, "Sim")                   # F002 é sempre adiantamento
        self.editar(ed)
        rel = self.sync()
        self.assertTrue(any("ADT" in e and "SET" in e for e in rel["erros"]))
        with db.conectar(self.dbp) as con:
            f = {x["id"]: x for x in db.carregar_fornecedores(con)}
        self.assertEqual(f["f001"]["pagamentos"]["2026-11"], {"nf": None, "v": 500.0, "ad": True})
        self.assertEqual(f["f001"]["pagamentos"]["2026-10"], {"nf": "777", "v": 480.0, "ad": True})
        self.assertNotIn("2026-09", f["f001"]["pagamentos"])
        self.assertFalse(f["f001"]["adiantamento"])
        self.assertTrue(f["f002"]["adiantamento"])
        rel = self.sync()                                            # segunda leitura: nada muda
        self.assertEqual((rel["notas_novas"], rel["notas_alteradas"], rel["fornecedores_alterados"]), (0, 0, []))
        ins = planilha.instrucao_lancamento("F001", "2026-11", {"nf": None, "v": 500.0, "ad": True}, rel)
        self.assertTrue(ins["copiar"].startswith("ADT\t500,00"))
        ins = planilha.instrucao_lancamento("F001", "2026-11", {"nf": "9", "v": 500.0, "ad": True}, rel)
        self.assertTrue(ins["copiar"].startswith("ADT 9\t"))

    def test_adiantamento_exportado(self):
        with db.conectar(self.dbp) as con:
            db.salvar_parcial(con, "f001", {"ad": True, "pag": {"2026-03": {"nf": None, "v": 50, "ad": True}}})
            planilha.exportar(con, self.xlsx, 2026, substituir=True)
        wb = openpyxl.load_workbook(self.xlsx)
        wf, wl = wb[planilha.ABA_FORN], wb["LANÇAMENTOS 2026"]
        self.assertEqual(wf.cell(1, planilha.COL_ADIANT).value, "ADIANTAMENTO")
        self.assertEqual(wf.cell(2, planilha.COL_ADIANT).value, "Sim")
        self.assertEqual(wl.cell(self.linha(wl, "F001"), planilha.COL_MES1 + 4).value, "ADT")
        rel = self.sync()
        self.assertEqual((rel["notas_novas"], rel["notas_alteradas"], rel["fornecedores_alterados"]), (0, 0, []))

    def test_atualizar_cria_coluna_adiantamento(self):
        self._planilha_sem_rateio()
        r = planilha.atualizar_planilha(self.xlsx)
        self.assertTrue(r["coluna_adiantamento"])
        wf = openpyxl.load_workbook(self.xlsx)[planilha.ABA_FORN]
        self.assertEqual(wf.cell(1, planilha.COL_ADIANT).value, "ADIANTAMENTO")
        self.assertFalse(wf.cell(2, planilha.COL_ADIANT).protection.locked)
        self.assertEqual(planilha.ler(self.xlsx)["fornecedores"]["F001"]["ad"], False)
        self.assertIsNone(planilha.atualizar_planilha(self.xlsx)["backup"])

    def test_atualizar_corrige_formula_do_proximo_codigo(self):
        wb = openpyxl.load_workbook(self.xlsx)
        wb[planilha.ABA_FORN]["O1"] = wb[planilha.ABA_FORN]["O1"].value.replace("_xlfn.AGGREGATE", "_xludf.AGGREGATE")
        wb.save(self.xlsx)
        r = planilha.atualizar_planilha(self.xlsx)
        self.assertIsNotNone(r["backup"])
        self.assertIn("_xlfn.AGGREGATE", openpyxl.load_workbook(self.xlsx)[planilha.ABA_FORN]["O1"].value)
        self.assertIsNone(planilha.atualizar_planilha(self.xlsx)["backup"])

    def linha(self, ws, cod):
        """Linha do código numa aba LANÇAMENTOS (espelho da aba FORNECEDORES)."""
        wf = ws.parent[planilha.ABA_FORN]
        return next(r for r in range(2, wf.max_row + 1) if wf.cell(r, 1).value == cod) + planilha.DESLOC

    def vazia_forn(self, wf):
        return next(r for r in range(2, wf.max_row + 1) if not wf.cell(r, 1).value)

    def test_ida_e_volta_sem_mudancas(self):
        rel = self.sync()
        self.assertEqual(planilha.resumo(rel), "nenhuma mudança")
        self.assertEqual(rel["so_no_planner"], [])

    def test_nota_nova_texto_e_fornecedor_novo(self):
        def ed(wl, wf):
            r = self.linha(wl, "F001")
            wl.cell(r, planilha.COL_MES1 + 2 * 10, "20270101")      # NOTA NOV
            wl.cell(r, planilha.COL_MES1 + 2 * 10 + 1, 105.5)       # VALOR NOV
            wl.cell(r, planilha.COL_MES1 + 2 * 11 + 1, "n/a")       # VALOR DEZ
            r = self.vazia_forn(wf)
            for c, v in enumerate(["F003", "NOVO", "", "", "", "", "", 12, 50, "Sim", "", ""], 1):
                if v != "":
                    wf.cell(r, c).value = v
            wl.cell(r + planilha.DESLOC, planilha.COL_MES1 + 2 * 10).value = "77"       # NOTA NOV na linha espelhada
        self.editar(ed)
        rel = self.sync()
        self.assertEqual((rel["notas_novas"], rel["registros_novos"], len(rel["fornecedores_novos"])), (2, 1, 1))
        with db.conectar(self.dbp) as con:
            f = {x["id"]: x for x in db.carregar_fornecedores(con)}
        self.assertEqual(f["f001"]["pagamentos"]["2026-11"], {"nf": "20270101", "v": 105.5})
        self.assertEqual(f["f001"]["pagamentos"]["2026-12"], "N/A")
        self.assertEqual(f["f003"]["inicio"], "2026-11")           # sem início: começa no mês corrente
        self.assertEqual(f["f003"]["pagamentos"]["2026-11"], {"nf": "77", "v": None})
        self.assertEqual(planilha.resumo(self.sync()), "nenhuma mudança")

    def test_lancado_no_painel_nao_e_apagado_e_aparece_como_so_no_planner(self):
        with db.conectar(self.dbp) as con:
            db.salvar_parcial(con, "f002", {"pag": {"2026-11": {"nf": "99", "v": 154.29}}}, origem="painel")
        rel = self.sync()
        self.assertEqual(len(rel["so_no_planner"]), 1)
        item = rel["so_no_planner"][0]
        self.assertIn("NF 99", item["texto"])
        self.assertEqual(item["copiar"], "99\t154,29")
        self.assertIn("AB", item["onde"])                         # coluna NOTA NOV
        with db.conectar(self.dbp) as con:
            f = {x["id"]: x for x in db.carregar_fornecedores(con)}
        self.assertEqual(f["f002"]["pagamentos"]["2026-11"]["nf"], "99")

    def test_alteracao_de_valor_e_codigo_invalido(self):
        def ed(wl, wf):
            r = self.linha(wl, "F001")
            wl.cell(r, planilha.COL_MES1 + 1, 120)                  # VALOR JAN corrigido
            wl.cell(self.vazia_forn(wf) + planilha.DESLOC, planilha.COL_MES1).value = "1"   # nota sem fornecedor
        self.editar(ed)
        rel = self.sync()
        self.assertEqual(rel["notas_alteradas"], 1)
        self.assertTrue(any("sem fornecedor" in e for e in rel["erros"]))

    def test_codigo_repetido_e_dia_invalido(self):
        def ed(wl, wf):
            r = self.vazia_forn(wf)
            for c, v in enumerate(["F001", "DUPLICADO", "", "", "", "", "", 40, 1, "Sim"], 1):
                if v != "":
                    wf.cell(r, c).value = v
        self.editar(ed)
        rel = self.sync()
        self.assertTrue(any("repetido" in e for e in rel["erros"]))

    def test_apagar_na_planilha_remove_do_planner(self):
        self.sync()                                                       # marca tudo como vindo da planilha
        def ed(wl, wf):
            r = self.linha(wl, "F001")
            wl.cell(r, planilha.COL_MES1).value = None                           # apaga NOTA e VALOR de janeiro
            wl.cell(r, planilha.COL_MES1 + 1).value = None
        self.editar(ed)
        rel = self.sync()
        self.assertEqual(len(rel["removidos"]), 1)
        self.assertTrue(rel["backup"] and os.path.isfile(rel["backup"]))
        with db.conectar(self.dbp) as con:
            f = {x["id"]: x for x in db.carregar_fornecedores(con)}
        self.assertNotIn("2026-01", f["f001"]["pagamentos"])
        self.assertIn("removido", planilha.resumo(rel))
        self.assertEqual(planilha.resumo(self.sync()), "nenhuma mudança")

    def test_lancamento_da_planilha_apagado_logo_depois(self):
        def lanca(wl, wf):
            r = self.linha(wl, "F002")
            wl.cell(r, planilha.COL_MES1 + 2 * 10, "123456")
            wl.cell(r, planilha.COL_MES1 + 2 * 10 + 1, 8000)
        self.editar(lanca)
        self.assertEqual(self.sync()["notas_novas"], 1)
        def apaga(wl, wf):
            r = self.linha(wl, "F002")
            wl.cell(r, planilha.COL_MES1 + 2 * 10).value = None
            wl.cell(r, planilha.COL_MES1 + 2 * 10 + 1).value = None
        self.editar(apaga)
        rel = self.sync()
        self.assertEqual(len(rel["removidos"]), 1)
        self.assertEqual(rel["so_no_planner"], [])

    def test_fornecedor_apagado_da_planilha_e_excluido(self):
        def ed(wl, wf):
            r = next(r for r in range(2, wf.max_row + 1) if wf.cell(r, 1).value == "F002")
            for c in range(1, 13):
                wf.cell(r, c).value = None
            for c in range(planilha.COL_MES1, planilha.COL_MES1 + 24):
                wl.cell(r + planilha.DESLOC, c).value = None
        self.editar(ed)
        rel = self.sync()
        self.assertTrue(any("F002" in t for t in rel["removidos"]))
        with db.conectar(self.dbp) as con:
            self.assertNotIn("f002", {x["id"] for x in db.carregar_fornecedores(con)})
            self.assertEqual(planilha.proximo_codigo(con, planilha.ler(self.xlsx)), "F003")   # F002 não é reaproveitado

    def test_muitas_remocoes_pedem_confirmacao(self):
        with db.conectar(self.dbp) as con:
            db.salvar_parcial(con, "f001", {"pag": {f"2026-{m:02d}": float(m) for m in range(3, 13)}})
            db.salvar_parcial(con, "f002", {"pag": {f"2026-{m:02d}": float(m) for m in range(2, 13)}})
        rel = self.sync()                                                # 21 itens fora da planilha
        self.assertEqual(rel["removidos"], [])
        self.assertEqual(len(rel["remocoes_bloqueadas"]), 21)
        with db.conectar(self.dbp) as con:
            rel = planilha.sincronizar(con, self.xlsx, date(2026, 11, 9), permitir_remocoes=True)
        self.assertEqual(len(rel["removidos"]), 21)

    def test_proximo_codigo_ignora_excluidos(self):
        with db.conectar(self.dbp) as con:
            db.salvar_parcial(con, "f2701", {"f": "TESTE", "x": True})
            db.salvar_parcial(con, "f003", {"f": "TESTE 2", "x": True})
            self.assertEqual(planilha.proximo_codigo(con, self.info()), "F004")

    def test_layout_espelho_e_protecao(self):
        wb = openpyxl.load_workbook(self.xlsx)
        wl, wf = wb["LANÇAMENTOS 2026"], wb[planilha.ABA_FORN]
        self.assertIn(planilha.NOME_LAYOUT, wb.defined_names)
        self.assertTrue(wl.protection.sheet and wf.protection.sheet)
        r = planilha.LINHA_DADOS
        self.assertEqual(wl[f"A{r}"].value, '=IF(FORNECEDORES!$A2="","",FORNECEDORES!$A2&"")')
        self.assertTrue(wl[f"A{r}"].protection.locked)                     # fórmula bloqueada
        self.assertFalse(wl.cell(r, planilha.COL_MES1).protection.locked)  # meses liberados
        self.assertFalse(wf["B2"].protection.locked)                       # cadastro liberado
        # a última linha livre do cadastro também tem linha espelhada
        self.assertEqual(wf.max_row + planilha.DESLOC, max(r for r in range(1, wl.max_row + 1) if wl[f"A{r}"].value))

    def test_le_planilha_do_formato_antigo(self):
        wb = openpyxl.load_workbook(self.xlsx)
        del wb.defined_names[planilha.NOME_LAYOUT]
        wl = wb["LANÇAMENTOS 2026"]
        wl[f"A{planilha.LINHA_DADOS}"] = "F002"                             # formato antigo: código digitado
        wl[f"A{planilha.LINHA_DADOS + 1}"] = "F001"
        wb.save(self.xlsx)
        d = planilha.ler(self.xlsx)
        self.assertEqual(d["layout"], "codigo")
        self.assertEqual(d["lancamentos"]["F002"]["2026-01"], {"nf": "11", "v": 100.0})   # dados da 1ª linha

    def info(self):
        return planilha.ler(self.xlsx)

    def test_proximo_codigo(self):
        with db.conectar(self.dbp) as con:
            self.assertEqual(planilha.proximo_codigo(con, self.info()), "F003")

    def test_linha_de_fornecedor_novo_para_colar(self):
        item = {"f": "NOVO", "e": "LOJA", "dia": 12, "v": 990.0, "at": True, "ini": "2026-11"}
        ins = planilha.instrucao_fornecedor(item, "F003", self.info())
        campos = ins["copiar"].split("\t")
        self.assertEqual(len(campos), len(planilha.COLS_FORN))
        self.assertEqual((campos[0], campos[1], campos[7], campos[8], campos[9]), ("F003", "NOVO", "12", "990,00", "Sim"))
        self.assertIn("A4", ins["onde"])                          # 2 fornecedores + cabeçalho -> linha 4 livre
        self.assertIn("aparece sozinha", ins["onde"])
        ins = planilha.instrucao_fornecedor(item, "F001", self.info())
        self.assertIn("A2", ins["onde"])                          # alteração: cola por cima da linha existente
        self.assertIn("ATIVO", planilha.instrucao_fornecedor(item, "F001", self.info(), "excluir")["onde"])

    def test_nota_para_colar_na_celula_certa(self):
        info = self.info()
        linha = info["posicoes"]["2026:F001"]
        ins = planilha.instrucao_lancamento("F001", "2026-11", {"nf": "123", "v": 10.5}, info)
        self.assertEqual(ins["copiar"], "123\t10,50")
        self.assertIn(f"AB{linha}", ins["onde"])
        self.assertIn("--adicionar", planilha.instrucao_lancamento("F001", "2027-01", 5.0, info)["onde"])

    def test_adicionar_aba_do_ano_seguinte(self):
        with db.conectar(self.dbp) as con:
            db.salvar_parcial(con, "f002", {"at": False})
            r = planilha.adicionar_ano(con, self.xlsx, 2027)
            self.assertEqual(r["fornecedores"], 2)                   # espelha o cadastro inteiro
            self.assertTrue(os.path.isfile(r["backup"]))
            with self.assertRaises(FileExistsError):
                planilha.adicionar_ano(con, self.xlsx, 2027)
        wb = openpyxl.load_workbook(self.xlsx)
        self.assertEqual(wb.sheetnames[:2], ["LANÇAMENTOS 2027", "LANÇAMENTOS 2026"])
        ws = wb["LANÇAMENTOS 2026"]
        r26 = self.linha(ws, "F001")
        self.assertEqual(ws.cell(r26, planilha.COL_MES1).value, "11")      # 2026 preservada
        self.editar(lambda wl, wf: None)
        wb = openpyxl.load_workbook(self.xlsx)
        w27 = wb["LANÇAMENTOS 2027"]
        r = self.linha(w27, "F001")
        w27.cell(r, planilha.COL_MES1, "JAN27")
        w27.cell(r, planilha.COL_MES1 + 1, 100)
        wb.save(self.xlsx)
        with db.conectar(self.dbp) as con:
            rel = planilha.sincronizar(con, self.xlsx, date(2026, 12, 28))
            f = {x["id"]: x for x in db.carregar_fornecedores(con)}
        self.assertEqual(rel["notas_novas"], 1)
        self.assertEqual(f["f001"]["pagamentos"]["2027-01"], {"nf": "JAN27", "v": 100.0})
        self.assertEqual(f["f001"]["pagamentos"]["2026-01"], {"nf": "11", "v": 100.0})


class ApiPlanilha(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        os.environ["PLANNER_DB"] = os.path.join(self.tmp.name, "t.db")
        os.environ["PLANNER_PLANILHA"] = os.path.join(self.tmp.name, "c.xlsx")
        with db.conectar() as con:
            db.salvar_parcial(con, "f001", {"f": "A", "dia": 5, "v": 1.0, "at": True, "ini": "2026-01"})
            planilha.exportar(con, os.environ["PLANNER_PLANILHA"], 2026)
        import app as modulo
        modulo._sync.update(mtime=None, relatorio=None)
        self.c = modulo.app.test_client()

    def tearDown(self):
        isolar()
        self.tmp.cleanup()

    def test_proximo_codigo_novo_e_colisao(self):
        st = self.c.get("/api/planilha").get_json()
        self.assertEqual(st["proximo_codigo"], "F002")
        self.assertEqual(self.c.patch("/api/fornecedores/f002", json={"f": "B", "_novo": True}).status_code, 200)
        self.assertEqual(self.c.patch("/api/fornecedores/f002", json={"f": "C", "_novo": True}).status_code, 409)
        j = self.c.post("/api/planilha/copiar", json={"id": "f002"}).get_json()
        self.assertTrue(j["copiar"].startswith("F002\tB"))
        self.c.patch("/api/fornecedores/f001", json={"pag": {"2026-11": {"nf": "9", "v": 2}}})
        st = self.c.post("/api/planilha/sincronizar").get_json()           # lançado no painel: fica e é listado
        self.assertEqual(len(st["so_no_planner"]), 2)                      # f002 (cadastro) + nota do f001
        j = self.c.post("/api/planilha/copiar", json={"id": "f001", "comp": "2026-11"}).get_json()
        self.assertEqual(j["copiar"], "9\t2,00")

if __name__ == "__main__":
    unittest.main()
