"""Gera a planilha de controle (CONTROLE_PAGAMENTOS_TI.xlsx) ou acrescenta a aba do ano seguinte.

Ano novo (em dezembro), com a planilha FECHADA no Excel:
    python exportar_planilha.py --ano 2027 --adicionar
    -> lê a planilha atual, cria a aba "LANÇAMENTOS 2027" com os fornecedores ativos e
       guarda uma cópia da planilha anterior em backup_planilha\\

Gerar uma planilha nova do zero a partir do planner:
    python exportar_planilha.py --ano 2026 --saida CONTROLE_PAGAMENTOS_TI.xlsx
    python exportar_planilha.py --substituir            # gera de novo por cima de um arquivo existente

Atualizar uma planilha criada por versões anteriores (planilha FECHADA): coluna RATEIO nos lançamentos,
coluna ADIANTAMENTO no cadastro e cores de adiantamento. Notas e valores digitados são mantidos:
    python exportar_planilha.py --atualizar

Sem --saida, usa a planilha do planilha.txt (ou CONTROLE_PAGAMENTOS_TI.xlsx na pasta atual).
"""
import argparse
from datetime import date

from planner import db, planilha


def main():
    ap = argparse.ArgumentParser(description="Gera a planilha de controle ou acrescenta a aba de um ano")
    ap.add_argument("--ano", type=int, default=date.today().year)
    ap.add_argument("--saida", help="arquivo da planilha (padrão: o do planilha.txt)")
    ap.add_argument("--adicionar", action="store_true", help="acrescenta a aba LANÇAMENTOS <ano> na planilha existente")
    ap.add_argument("--substituir", action="store_true", help="gera a planilha inteira de novo por cima da existente")
    ap.add_argument("--atualizar", "--incluir-rateio", dest="atualizar", action="store_true",
                    help="atualiza a estrutura de uma planilha de versões anteriores, mantendo os lançamentos")
    a = ap.parse_args()
    caminho = a.saida or planilha.caminho_configurado() or planilha.NOME_PADRAO
    if a.atualizar:
        r = planilha.atualizar_planilha(caminho)
        if not r["backup"]:
            print("PLANILHA_JA_ATUALIZADA nada a fazer")
        else:
            print(f"PLANILHA_ATUALIZADA abas={', '.join(r['abas'])} celulas_copiadas={r['celulas']} "
                  f"coluna_adiantamento={'criada' if r['coluna_adiantamento'] else 'ja existia'}")
            print(f"BACKUP_PLANILHA {r['backup']}")
        return
    with db.conectar() as con:
        if a.adicionar:
            rel = planilha.sincronizar(con, caminho)          # garante que o planner está igual à planilha
            print("LEITURA_ANTES: " + planilha.resumo(rel))
            r = planilha.adicionar_ano(con, caminho, a.ano)
            print(f"ABA_CRIADA {r['aba']} fornecedores={r['fornecedores']}")
            print(f"BACKUP_PLANILHA {r['backup']}")
        else:
            r = planilha.exportar(con, caminho, a.ano, substituir=a.substituir)
            print(f"PLANILHA_GERADA {r['arquivo']} ano={r['ano']} fornecedores={r['fornecedores']}")


if __name__ == "__main__":
    try:
        main()
    except (FileExistsError, PermissionError, FileNotFoundError, ValueError) as e:
        raise SystemExit(f"ERRO: {e}")
