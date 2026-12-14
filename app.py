"""Planner de pagamentos de TI — servidor Flask.

Rodar:  python app.py            (abre em http://localhost:5000)
Rede:   python app.py --host 0.0.0.0 --port 5000
"""
from __future__ import annotations

import argparse
import os
import secrets
import threading
from datetime import datetime
from datetime import date
from functools import wraps
from pathlib import Path

from flask import Flask, Response, jsonify, render_template, request

from planner import db, planilha, regras

app = Flask(__name__)
app.json.ensure_ascii = False

_VERSAO_ARQ = Path(__file__).resolve().parent / "VERSION"
VERSAO = _VERSAO_ARQ.read_text(encoding="utf-8").strip() if _VERSAO_ARQ.exists() else "?"

SENHA = os.environ.get("PLANNER_SENHA")  # opcional: protege o painel com usuário/senha


def exige_login(fn):
    @wraps(fn)
    def envolto(*a, **kw):
        if SENHA:
            auth = request.authorization
            if not auth or not secrets.compare_digest(auth.password or "", SENHA):
                return Response("Acesso restrito.", 401, {"WWW-Authenticate": 'Basic realm="Planner"'})
        return fn(*a, **kw)
    return envolto


# ---------------------------------------------------------------- planilha de controle
_sync = {"mtime": None, "quando": None, "resumo": None, "relatorio": None, "erro": None}
_sync_lock = threading.Lock()


def checar_planilha(forcar: bool = False, permitir_remocoes: bool = False) -> None:
    """Sincroniza a planilha configurada (planilha.txt) quando ela foi salva desde a última leitura."""
    caminho = planilha.caminho_configurado()
    if not caminho:
        return
    with _sync_lock:
        try:
            mtime = os.stat(caminho).st_mtime
        except OSError:
            _sync.update(erro=f"Planilha não encontrada: {caminho}", quando=datetime.now())
            return
        if not forcar and mtime == _sync["mtime"]:
            return
        try:
            with db.conectar() as con:
                rel = planilha.sincronizar(con, caminho, permitir_remocoes=permitir_remocoes)
        except Exception as e:  # arquivo sendo salvo, aba faltando etc.: tenta de novo na próxima consulta
            _sync.update(erro=f"Não foi possível ler a planilha ({type(e).__name__}: {e}). "
                              "Se ela estiver sendo salva, aguarde alguns segundos.", quando=datetime.now())
            return
        _sync.update(mtime=mtime, quando=datetime.now(), resumo=planilha.resumo(rel), relatorio=rel, erro=None)


@app.get("/api/planilha")
@exige_login
def api_planilha():
    caminho = planilha.caminho_configurado()
    rel = _sync["relatorio"] or {}
    proximo = None
    if caminho:
        with db.conectar() as con:
            proximo = planilha.proximo_codigo(con, rel)
    return jsonify({
        "proximo_codigo": proximo,
        "configurada": bool(caminho),
        "arquivo": os.path.basename(caminho) if caminho else None,
        "quando": _sync["quando"].strftime("%d/%m %H:%M") if _sync["quando"] else None,
        "resumo": _sync["resumo"], "erro": _sync["erro"],
        "so_no_planner": rel.get("so_no_planner", []), "avisos": rel.get("erros", []),
        "removidos": rel.get("removidos", []), "remocoes_bloqueadas": rel.get("remocoes_bloqueadas", []),
    })


@app.post("/api/planilha/copiar")
@exige_login
def api_planilha_copiar():
    """Linha pronta para colar na planilha depois de um cadastro, alteração, exclusão ou nota lançada no painel."""
    if not planilha.caminho_configurado():
        return jsonify({"erro": "Nenhuma planilha configurada."}), 400
    dados = request.get_json(silent=True) or {}
    fid = str(dados.get("id") or "").lower()
    checar_planilha()
    info = _sync["relatorio"] or {}
    with db.conectar() as con:
        f = next((x for x in db.carregar_fornecedores(con, incluir_excluidos=True) if x["id"] == fid), None)
    if f is None:
        return jsonify({"erro": "Fornecedor não encontrado."}), 404
    cod = planilha.codigo(fid)
    comp = dados.get("comp")
    if comp:
        v = f["pagamentos"].get(comp)
        if v is None:
            return jsonify({"cod": cod, "copiar": "", "onde": "Esse mês voltou a ficar pendente no planner. "
                            "Se a nota estiver na planilha, apague-a lá também."})
        return jsonify(planilha.instrucao_lancamento(cod, comp, v, info))
    return jsonify(planilha.instrucao_fornecedor(db.para_painel(f), cod, info, dados.get("acao") or "salvar"))


@app.post("/api/planilha/sincronizar")
@exige_login
def api_planilha_sincronizar():
    if not planilha.caminho_configurado():
        return jsonify({"erro": "Nenhuma planilha configurada no planilha.txt."}), 400
    dados = request.get_json(silent=True) or {}
    checar_planilha(forcar=True, permitir_remocoes=bool(dados.get("permitir_remocoes")))
    return api_planilha()


@app.get("/")
@exige_login
def painel():
    return render_template("index.html", versao=VERSAO)


@app.get("/api/planner")
@exige_login
def api_planner():
    """Todos os fornecedores no formato do painel: {id: {f, e, dia, v, at, pag: {...}}}."""
    checar_planilha()
    with db.conectar() as con:
        lista = db.carregar_fornecedores(con)
    return jsonify({"itens": {f["id"]: db.para_painel(f) for f in lista}})


@app.patch("/api/fornecedores/<fid>")
@exige_login
def api_salvar(fid: str):
    """Cria ou atualiza um fornecedor (campos parciais) e/ou lança pagamentos em 'pag'."""
    dados = request.get_json(silent=True)
    if not isinstance(dados, dict):
        return jsonify({"erro": "Envie um objeto JSON."}), 400
    if not fid.replace("-", "").replace("_", "").isalnum() or len(fid) > 64:
        return jsonify({"erro": "Identificador inválido."}), 400
    novo = bool(dados.pop("_novo", False))
    try:
        with db.conectar() as con:
            if novo and con.execute("SELECT 1 FROM fornecedores WHERE id = ?", (fid,)).fetchone():
                return jsonify({"erro": f"O código {fid.upper()} já está em uso. Abra o cadastro de novo para pegar o próximo código."}), 409
            db.salvar_parcial(con, fid, dict(dados), origem="painel")
    except LookupError as e:
        return jsonify({"erro": str(e)}), 404
    except (ValueError, TypeError) as e:
        return jsonify({"erro": str(e)}), 400
    return jsonify({"ok": True})


@app.get("/api/avisos")
@exige_login
def api_avisos():
    """Pagamentos atrasados ou vencendo em até 10 dias (útil para integrações)."""
    hoje = date.fromisoformat(request.args["hoje"]) if request.args.get("hoje") else date.today()
    with db.conectar() as con:
        lista = db.carregar_fornecedores(con)
    return jsonify([
        {
            "id": f["id"], "fornecedor": f["fornecedor"], "empresa": f["empresa"], "despesa": f["despesa"],
            "valor_previsto": f["valor"], "competencia": s.competencia, "vencimento": s.vencimento.isoformat(),
            "dias": s.dias, "faixa": s.faixa, "aviso": s.texto,
        }
        for f, s in regras.avisos(lista, hoje)
    ])


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Planner de pagamentos de TI")
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--port", type=int, default=5000)
    ap.add_argument("--debug", action="store_true")
    ap.add_argument("--versao", action="store_true", help="mostra a versão instalada e sai")
    a = ap.parse_args()
    if a.versao:
        print(f"Planner de Pagamentos TI versao {VERSAO}")
        raise SystemExit(0)
    app.run(host=a.host, port=a.port, debug=a.debug)
