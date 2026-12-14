"""Lê a planilha de controle e atualiza o planner (o painel faz isso sozinho quando a planilha é salva).

    python sincronizar_planilha.py                      # usa o caminho de planilha.txt
    python sincronizar_planilha.py C:\\caminho\\CONTROLE_PAGAMENTOS_TI.xlsx
    python sincronizar_planilha.py --conferir           # só mostra o que mudaria, sem gravar
"""
import argparse
import sys

from planner import db, planilha


def main():
    ap = argparse.ArgumentParser(description="Sincroniza a planilha de controle com o planner")
    ap.add_argument("arquivo", nargs="?")
    ap.add_argument("--conferir", action="store_true", help="não grava nada; só mostra o relatório")
    ap.add_argument("--permitir-remocoes", action="store_true",
                    help="confirma a remoção quando muitos itens foram apagados da planilha de uma vez")
    a = ap.parse_args()
    caminho = a.arquivo or planilha.caminho_configurado()
    if not caminho:
        sys.exit("Informe o arquivo da planilha ou configure o planilha.txt.")
    with db.conectar() as con:
        rel = planilha.sincronizar(con, caminho, permitir_remocoes=a.permitir_remocoes)
        if a.conferir:
            con.rollback()
            if rel.get("backup"):
                import os
                os.remove(rel["backup"])          # na conferência nada foi gravado: o backup não é necessário
    print(("CONFERENCIA (nada gravado): " if a.conferir else "SINCRONIZADO: ") + planilha.resumo(rel))
    if rel.get("backup") and not a.conferir:
        print("BACKUP_BANCO " + rel["backup"])
    for titulo, chave in (("Fornecedores novos", "fornecedores_novos"), ("Cadastros alterados", "fornecedores_alterados"),
                          ("Removidos do planner (apagados da planilha)", "removidos"),
                          ("Aguardando confirmação (--permitir-remocoes)", "remocoes_bloqueadas"),
                          ("Lançados só no planner (copie para a planilha)", "so_no_planner"), ("Avisos", "erros")):
        if rel[chave]:
            print(f"\n{titulo} ({len(rel[chave])}):")
            for linha in rel[chave][:200]:
                if isinstance(linha, dict):
                    print("  - " + linha["texto"])
                    print("      " + linha["onde"])
                else:
                    print("  - " + linha)


if __name__ == "__main__":
    try:
        main()
    except (FileNotFoundError, PermissionError, ValueError) as e:
        raise SystemExit(f"ERRO: {e}")
