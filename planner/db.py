"""Acesso ao banco SQLite do planner."""
from __future__ import annotations

import os
import sqlite3
from contextlib import contextmanager
from datetime import datetime

CAMINHO_PADRAO = os.path.join(os.path.dirname(os.path.dirname(__file__)), "dados", "planner.db")

ESQUEMA = """
CREATE TABLE IF NOT EXISTS fornecedores (
    id            TEXT PRIMARY KEY,
    grupo         TEXT DEFAULT '',
    fornecedor    TEXT NOT NULL,
    empresa       TEXT DEFAULT '',
    conta         TEXT DEFAULT '',
    despesa       TEXT DEFAULT '',
    rateio        TEXT DEFAULT '',
    dia           INTEGER CHECK (dia IS NULL OR dia BETWEEN 1 AND 31),
    valor         REAL,
    ativo         INTEGER NOT NULL DEFAULT 1,
    obs           TEXT DEFAULT '',
    inicio        TEXT NOT NULL DEFAULT '2026-01',
    ordem         INTEGER,
    excluido      INTEGER NOT NULL DEFAULT 0,
    atualizado_em TEXT
);
CREATE TABLE IF NOT EXISTS pagamentos (
    fornecedor_id TEXT NOT NULL REFERENCES fornecedores(id),
    competencia   TEXT NOT NULL,          -- AAAA-MM
    nota          TEXT,                   -- número(s) da nota fiscal
    valor         REAL,                   -- valor da nota
    status        TEXT,                   -- texto quando não há valor: PAGO, N/A, s/ registro, CONTESTADA...
    atualizado_em TEXT,
    PRIMARY KEY (fornecedor_id, competencia)
);
"""

# nomes curtos usados pelo painel  <->  colunas do banco
CAMPOS = {
    "g": "grupo", "f": "fornecedor", "e": "empresa", "c": "conta", "d": "despesa",
    "r": "rateio", "dia": "dia", "v": "valor", "at": "ativo", "o": "obs",
    "ini": "inicio", "ord": "ordem", "x": "excluido", "ad": "adiantamento",
}


def migrar(con) -> None:
    """Atualiza bancos criados antes da coluna 'nota'."""
    cols = {r[1] for r in con.execute("PRAGMA table_info(pagamentos)")}
    if "nota" not in cols:
        con.execute("ALTER TABLE pagamentos ADD COLUMN nota TEXT")
    # origem do registro: 'planilha', 'painel' ou NULL (importação / versões anteriores)
    if "origem" not in cols:
        con.execute("ALTER TABLE pagamentos ADD COLUMN origem TEXT")
    cols_f = {r[1] for r in con.execute("PRAGMA table_info(fornecedores)")}
    if "origem" not in cols_f:
        con.execute("ALTER TABLE fornecedores ADD COLUMN origem TEXT")
    # adiantamento: fornecedor pago sempre antes da nota (boleto primeiro) / lançamento do mês pago adiantado
    if "adiantamento" not in cols_f:
        con.execute("ALTER TABLE fornecedores ADD COLUMN adiantamento INTEGER NOT NULL DEFAULT 0")
    if "adiantamento" not in cols:
        con.execute("ALTER TABLE pagamentos ADD COLUMN adiantamento INTEGER NOT NULL DEFAULT 0")


def caminho_db() -> str:
    return os.environ.get("PLANNER_DB", CAMINHO_PADRAO)


@contextmanager
def conectar(caminho: str | None = None):
    caminho = caminho or caminho_db()
    os.makedirs(os.path.dirname(os.path.abspath(caminho)), exist_ok=True)
    con = sqlite3.connect(caminho)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    try:
        con.executescript(ESQUEMA)
        migrar(con)
        yield con
        con.commit()
    except Exception:
        con.rollback()
        raise
    finally:
        con.close()


def agora() -> str:
    return datetime.now().isoformat(timespec="seconds")


def carregar_fornecedores(con, incluir_excluidos: bool = False) -> list[dict]:
    """Fornecedores com seus pagamentos, no formato das regras (pagamentos = {AAAA-MM: valor ou texto})."""
    sql = "SELECT * FROM fornecedores" + ("" if incluir_excluidos else " WHERE excluido = 0") + " ORDER BY ordem, fornecedor"
    lista = [dict(r) for r in con.execute(sql)]
    pags: dict[str, dict] = {}
    for p in con.execute("SELECT fornecedor_id, competencia, nota, valor, status, adiantamento FROM pagamentos"):
        if p["adiantamento"]:
            v = {"nf": p["nota"] or None, "v": p["valor"], "ad": True}
        elif p["nota"]:
            v = {"nf": p["nota"], "v": p["valor"]}
        else:
            v = p["valor"] if p["valor"] is not None else p["status"]
        pags.setdefault(p["fornecedor_id"], {})[p["competencia"]] = v
    for f in lista:
        f["ativo"] = bool(f["ativo"])
        f["adiantamento"] = bool(f.get("adiantamento"))
        f["pagamentos"] = pags.get(f["id"], {})
    return lista


def origens(con) -> dict:
    """{(fornecedor_id, competencia): origem} e {('*', fornecedor_id): origem do cadastro}."""
    o = {(r[0], r[1]): r[2] for r in con.execute("SELECT fornecedor_id, competencia, origem FROM pagamentos")}
    o.update({("*", r[0]): r[1] for r in con.execute("SELECT id, origem FROM fornecedores")})
    return o


def para_painel(f: dict) -> dict:
    """Converte um fornecedor do banco para o formato compacto usado pelo painel."""
    item = {curto: f[col] for curto, col in CAMPOS.items() if col in f}
    item["at"] = bool(f["ativo"])
    item["x"] = bool(f["excluido"])
    item["ad"] = bool(f.get("adiantamento"))
    item["pag"] = f.get("pagamentos", {})
    return item


def salvar_parcial(con, fid: str, dados: dict, origem: str | None = None) -> None:
    """Cria ou atualiza um fornecedor a partir de um objeto parcial do painel.

    Aceita os nomes curtos (f, e, dia, v, at, ad...) e 'pag': {AAAA-MM: {"nf": nota, "v": valor} | valor | texto | null}.
    {"nf": ..., "v": ..., "ad": true} marca o mês como adiantamento (boleto pago antes da nota; a nota pode vir depois).
    Lançar a nota (número + valor) é o que marca o mês como enviado para pagamento.
    null em um mês apaga o lançamento (o mês volta a ficar pendente).
    origem ('planilha' ou 'painel') fica gravada nos lançamentos e no fornecedor criado.
    """
    pag = dados.pop("pag", None) or {}
    cols = {}
    for curto, valor in dados.items():
        col = CAMPOS.get(curto)
        if not col:
            continue
        if col in ("ativo", "excluido", "adiantamento"):
            valor = 1 if valor else 0
        cols[col] = valor

    existe = con.execute("SELECT 1 FROM fornecedores WHERE id = ?", (fid,)).fetchone()
    if cols:
        cols["atualizado_em"] = agora()
        if existe:
            sets = ", ".join(f"{c} = ?" for c in cols)
            con.execute(f"UPDATE fornecedores SET {sets} WHERE id = ?", (*cols.values(), fid))
        else:
            if not (cols.get("fornecedor") or "").strip():
                raise ValueError("Informe o nome do fornecedor.")
            if cols.get("ordem") is None:
                cols["ordem"] = (con.execute("SELECT COALESCE(MAX(ordem), 0) + 1 FROM fornecedores").fetchone()[0])
            if origem:
                cols["origem"] = origem
            nomes = ", ".join(["id", *cols])
            marcas = ", ".join("?" * (len(cols) + 1))
            con.execute(f"INSERT INTO fornecedores ({nomes}) VALUES ({marcas})", (fid, *cols.values()))
    elif not existe:
        raise LookupError("Fornecedor não encontrado.")

    for comp, valor in pag.items():
        if len(comp) != 7 or comp[4] != "-":
            raise ValueError(f"Competência inválida: {comp}")
        if valor is None or valor == "":
            con.execute("DELETE FROM pagamentos WHERE fornecedor_id = ? AND competencia = ?", (fid, comp))
            continue
        nota, adiant = None, 0
        if isinstance(valor, dict):
            adiant = 1 if valor.get("ad") else 0
            nota = str(valor.get("nf") or "").strip() or None
            bruto = valor.get("v")
            num = float(bruto) if isinstance(bruto, (int, float)) and not isinstance(bruto, bool) else None
            if nota is None and num is None:
                raise ValueError("Informe o valor do boleto." if adiant else "Informe o número da nota ou o valor.")
            txt = None
        elif isinstance(valor, (int, float)) and not isinstance(valor, bool):
            num, txt = float(valor), None
        else:
            num, txt = None, str(valor)
        con.execute(
            "INSERT INTO pagamentos (fornecedor_id, competencia, nota, valor, status, atualizado_em, origem, adiantamento) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?) "
            "ON CONFLICT(fornecedor_id, competencia) DO UPDATE SET nota = excluded.nota, valor = excluded.valor, "
            "status = excluded.status, atualizado_em = excluded.atualizado_em, origem = excluded.origem, "
            "adiantamento = excluded.adiantamento",
            (fid, comp, nota, num, txt, agora(), origem, adiant),
        )


if __name__ == "__main__":
    # Checagem usada pelo instalador de atualizações: abre o banco, aplica as
    # migrações pendentes (sem apagar dados) e mostra quantos registros existem.
    with conectar() as _con:
        _forn = _con.execute("SELECT COUNT(*) FROM fornecedores WHERE excluido = 0").fetchone()[0]
        _pag = _con.execute("SELECT COUNT(*) FROM pagamentos").fetchone()[0]
    print(f"BANCO_OK fornecedores={_forn} lancamentos={_pag} arquivo={caminho_db()}")
