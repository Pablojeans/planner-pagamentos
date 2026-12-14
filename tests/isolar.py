"""Isola os testes da instalação: nenhum teste lê a planilha de uso, ou o banco de verdade.

Sem isso, os testes da API rodados numa máquina com planilha.txt configurada importariam
a planilha real para o banco temporário e falhariam.
"""
import os
import tempfile

PASTA = tempfile.mkdtemp(prefix="planner_testes_")


def isolar() -> None:
    os.environ["PLANNER_PLANILHA"] = "-"
    os.environ["PLANNER_DB"] = os.path.join(PASTA, "nao_usar.db")


isolar()
