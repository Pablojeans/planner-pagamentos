from isolar import isolar  # noqa: E402  (antes de importar o app)
import os
import sys
import tempfile
import unittest
from datetime import date

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from planner import regras  # noqa: E402

HOJE = date(2026, 11, 6)


def forn(dia=10, pag=None, ativo=True, inicio="2026-01"):
    return {"fornecedor": "X", "ativo": ativo, "dia": dia, "inicio": inicio, "pagamentos": pag or {}}


def pago_ate(mes):
    return {f"2026-{m:02d}": 100.0 for m in range(1, mes + 1)}


class Regras(unittest.TestCase):
    def test_faixas(self):
        casos = {-1: "atrasado", 0: "d1", 1: "d1", 2: "d3", 3: "d3", 4: "d5", 5: "d5",
                 6: "d7", 7: "d7", 8: "d10", 10: "d10", 11: "no_prazo"}
        for dias, faixa in casos.items():
            self.assertEqual(regras.faixa_por_dias(dias), faixa, dias)

    def test_dia_31_em_mes_curto(self):
        self.assertEqual(regras.data_vencimento(2026, 2, 31), date(2026, 2, 28))
        self.assertEqual(regras.data_vencimento(2026, 4, 31), date(2026, 4, 30))

    def test_proximo_mes_em_aberto(self):
        s = regras.proximo_vencimento(forn(dia=16, pag=pago_ate(10)), HOJE)
        self.assertEqual((s.competencia, s.vencimento, s.dias, s.faixa), ("2026-11", date(2026, 11, 16), 10, "d10"))

    def test_mes_esquecido_fica_atrasado(self):
        pag = pago_ate(10)
        del pag["2026-09"]
        s = regras.proximo_vencimento(forn(dia=5, pag=pag), HOJE)
        self.assertEqual((s.competencia, s.faixa), ("2026-09", "atrasado"))

    def test_texto_conta_como_lancado(self):
        pag = pago_ate(10)
        pag["2026-11"] = "N/A"
        s = regras.proximo_vencimento(forn(dia=5, pag=pag), HOJE)
        self.assertEqual(s.competencia, "2026-12")

    def test_virada_de_ano(self):
        pag = {f"2026-{m:02d}": 1.0 for m in range(1, 13)}
        s = regras.proximo_vencimento(forn(dia=3, pag=pag), HOJE)
        self.assertEqual(s.competencia, "2027-01")

    def test_inicio_da_cobranca(self):
        s = regras.proximo_vencimento(forn(dia=20, inicio="2026-11"), HOJE)
        self.assertEqual((s.competencia, s.dias), ("2026-11", 14))

    def test_nota_lancada_encerra_o_mes(self):
        pag = pago_ate(10)
        pag["2026-11"] = {"nf": "123", "v": 10.0}
        self.assertEqual(regras.proximo_vencimento(forn(dia=5, pag=pag), HOJE).competencia, "2026-12")
        pag["2026-11"] = {"nf": "", "v": None}
        self.assertEqual(regras.proximo_vencimento(forn(dia=5, pag=pag), HOJE).competencia, "2026-11")

    def test_inativo_e_sem_dia(self):
        self.assertEqual(regras.proximo_vencimento(forn(ativo=False), HOJE).faixa, "inativo")
        self.assertEqual(regras.proximo_vencimento(forn(dia=None), HOJE).faixa, "definir_dia")

    def test_avisos_ordenados(self):
        a = dict(forn(dia=12, pag=pago_ate(10)), fornecedor="B")   # faltam 6
        b = dict(forn(dia=1, pag=pago_ate(10)), fornecedor="A")    # atrasado 5
        c = dict(forn(dia=28, pag=pago_ate(10)), fornecedor="C")   # fora da janela
        self.assertEqual([f["fornecedor"] for f, _ in regras.avisos([a, b, c], HOJE)], ["A", "B"])


class Api(unittest.TestCase):
    def setUp(self):
        isolar()
        self.tmp = tempfile.TemporaryDirectory()
        os.environ["PLANNER_DB"] = os.path.join(self.tmp.name, "t.db")
        import app as modulo
        self.c = modulo.app.test_client()

    def tearDown(self):
        isolar()
        self.tmp.cleanup()

    def test_cadastro_pagamento_e_exclusao(self):
        r = self.c.patch("/api/fornecedores/n1", json={"f": "Fornecedor Teste", "e": "Loja", "dia": 15, "v": 500, "at": True, "ini": "2026-11"})
        self.assertEqual(r.status_code, 200)
        itens = self.c.get("/api/planner").get_json()["itens"]
        self.assertEqual(itens["n1"]["f"], "Fornecedor Teste")
        self.assertEqual(self.c.get("/api/avisos?hoje=2026-11-06").get_json()[0]["dias"], 9)

        self.c.patch("/api/fornecedores/n1", json={"pag": {"2026-11": {"nf": "20269250", "v": 500}}})
        self.assertEqual(self.c.get("/api/planner").get_json()["itens"]["n1"]["pag"], {"2026-11": {"nf": "20269250", "v": 500.0}})
        self.assertEqual(self.c.get("/api/avisos?hoje=2026-11-06").get_json(), [])

        self.c.patch("/api/fornecedores/n1", json={"pag": {"2026-11": None}})
        self.assertEqual(self.c.get("/api/planner").get_json()["itens"]["n1"]["pag"], {})

        self.c.patch("/api/fornecedores/n1", json={"x": True})
        self.assertNotIn("n1", self.c.get("/api/planner").get_json()["itens"])

    def test_validacoes(self):
        self.assertEqual(self.c.patch("/api/fornecedores/n2", json={"e": "sem nome"}).status_code, 400)
        self.assertEqual(self.c.patch("/api/fornecedores/n3", json={"pag": {"2026-11": 1}}).status_code, 404)
        self.assertEqual(self.c.patch("/api/fornecedores/n4", json=[1]).status_code, 400)


if __name__ == "__main__":
    unittest.main()
