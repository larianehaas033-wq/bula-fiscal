"""Histórico por farmácia: cada análise fica guardada com o gabarito de todos os produtos, para comparar meses."""
from __future__ import annotations

import json
import sqlite3
from contextlib import contextmanager

import pandas as pd

from . import config

SCHEMA = """
CREATE TABLE IF NOT EXISTS farmacias (
  pasta TEXT PRIMARY KEY, cnpj TEXT, nome TEXT, regime TEXT,
  contas TEXT DEFAULT '54,55,55', atualizado_em TEXT DEFAULT CURRENT_TIMESTAMP);
CREATE TABLE IF NOT EXISTS analises (
  id INTEGER PRIMARY KEY AUTOINCREMENT, pasta TEXT, cnpj TEXT, competencia TEXT, regime TEXT,
  criado_em TEXT DEFAULT CURRENT_TIMESTAMP, resumo TEXT, planilha TEXT, arquivo_dominio TEXT, versao TEXT);
CREATE TABLE IF NOT EXISTS produtos (
  analise_id INTEGER, cod TEXT, descr TEXT, ean TEXT, ncm TEXT, situacao TEXT,
  pc_atual TEXT, pc_certo TEXT, icms_atual TEXT, icms_certo TEXT, cc_atual TEXT, cc_certo TEXT, ncm_atual TEXT, vendas REAL);
CREATE INDEX IF NOT EXISTS ix_prod ON produtos(analise_id);
"""


@contextmanager
def con():
    c = sqlite3.connect(config.DB_PATH)
    c.row_factory = sqlite3.Row
    c.executescript(SCHEMA)
    try:
        yield c
        c.commit()
    finally:
        c.close()


def farmacia(pasta: str) -> dict | None:
    with con() as c:
        r = c.execute("SELECT * FROM farmacias WHERE pasta=?", (pasta,)).fetchone()
        return dict(r) if r else None


def salvar_farmacia(pasta: str, **campos) -> dict:
    atual = farmacia(pasta) or {"pasta": pasta, "cnpj": "", "nome": "", "regime": "", "contas": "54,55,55"}
    atual.update({k: v for k, v in campos.items() if v is not None and k in ("cnpj", "nome", "regime", "contas")})
    with con() as c:
        c.execute("INSERT INTO farmacias (pasta,cnpj,nome,regime,contas,atualizado_em) VALUES (?,?,?,?,?,CURRENT_TIMESTAMP) "
                  "ON CONFLICT(pasta) DO UPDATE SET cnpj=excluded.cnpj,nome=excluded.nome,regime=excluded.regime,"
                  "contas=excluded.contas,atualizado_em=CURRENT_TIMESTAMP",
                  (pasta, atual["cnpj"], atual["nome"], atual["regime"], atual["contas"]))
    return atual


def anterior(pasta: str, competencia: str) -> int | None:
    with con() as c:
        r = c.execute("SELECT id FROM analises WHERE pasta=? AND competencia<? ORDER BY competencia DESC, id DESC LIMIT 1",
                      (pasta, competencia)).fetchone()
        return r["id"] if r else None


def produtos_da(analise_id: int) -> pd.DataFrame:
    with con() as c:
        return pd.read_sql_query("SELECT * FROM produtos WHERE analise_id=?", c, params=(analise_id,))


def comparar(B: pd.DataFrame, analise_id: int | None) -> pd.DataFrame:
    """O que mudou no cadastro da farmácia em relação à análise anterior."""
    cols = ["cod", "desc", "tipo", "antes", "agora"]
    if not analise_id:
        return pd.DataFrame(columns=cols)
    a = produtos_da(analise_id).set_index("cod")
    out = []
    for x in B.itertuples():
        if x.cod not in a.index:
            out.append((x.cod, x.desc, "Produto novo no mês", "", f"situação: {x.situacao}"))
            continue
        p = a.loc[x.cod]
        if isinstance(p, pd.DataFrame):
            p = p.iloc[0]
        for campo, antes, agora in (("NCM no cadastro", p.ncm_atual, x.ncm_atual), ("PIS/Cofins CST na nota", p.pc_atual, x.pc_atual),
                                    ("ICMS CST na nota", p.icms_atual, x.icms_atual), ("cClassTrib na nota", p.cc_atual, x.cc_atual)):
            if str(antes or "") != str(agora or ""):
                out.append((x.cod, x.desc, campo, antes or "vazio", agora or "vazio"))
        if p.situacao != "OK" and x.situacao == "OK":
            out.append((x.cod, x.desc, "Correção resolvida", p.situacao, "OK"))
        elif p.situacao == "OK" and x.situacao != "OK":
            out.append((x.cod, x.desc, "Passou a ter problema", "OK", x.situacao))
    return pd.DataFrame(out, columns=cols)


def gravar(pasta: str, res: dict, planilha: str, arquivo_dominio: str | None) -> int:
    rs = res["resumo"]
    with con() as c:
        cur = c.execute("INSERT INTO analises (pasta,cnpj,competencia,regime,resumo,planilha,arquivo_dominio,versao) VALUES (?,?,?,?,?,?,?,?)",
                        (pasta, rs["cnpj"], rs["competencia"], rs["regime"], json.dumps(rs, ensure_ascii=False), planilha,
                         arquivo_dominio, config.VERSION))
        aid = cur.lastrowid
        c.executemany("INSERT INTO produtos VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                      [(aid, x.cod, x.desc, x.ean, x.ncm, x.situacao, x.pc_atual, x.pc, x.icms_atual, x.icms_cst, x.cc_atual, x.cc,
                        x.ncm_atual, x.val) for x in res["B"].itertuples()])
    return aid


def listar(pasta: str | None = None) -> list[dict]:
    with con() as c:
        q = "SELECT id,pasta,cnpj,competencia,regime,criado_em,resumo,planilha,arquivo_dominio FROM analises"
        rows = c.execute(q + (" WHERE pasta=?" if pasta else "") + " ORDER BY competencia DESC, id DESC", (pasta,) if pasta else ()).fetchall()
    out = []
    for r in rows:
        d = dict(r)
        d["resumo"] = json.loads(d["resumo"] or "{}")
        out.append(d)
    return out
