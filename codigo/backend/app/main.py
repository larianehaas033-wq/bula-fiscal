"""API local da Bula Fiscal (127.0.0.1) e a interface."""
from __future__ import annotations

import os
import re
import subprocess
import sys
import threading
import traceback
from pathlib import Path

from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel

from . import config, dominio, historico, leitura, motor, relatorio, updater

app = FastAPI(title="Bula Fiscal")
_cache: dict[str, tuple] = {}
_trava = threading.Lock()


def _pasta_base() -> Path:
    return Path(config.configuracoes()["pasta_arquivos"])


def _pasta(nome: str) -> Path:
    p = (_pasta_base() / nome).resolve()
    if p.parent != _pasta_base().resolve() or not p.is_dir():
        raise HTTPException(404, "Pasta da farmácia não encontrada.")
    return p


def _assinatura(p: Path) -> tuple:
    return tuple(sorted((str(f), f.stat().st_mtime, f.stat().st_size) for f in p.rglob("*") if f.is_file()))


def _ler(p: Path):
    ass = _assinatura(p)
    with _trava:
        if p.name in _cache and _cache[p.name][0] == ass:
            return _cache[p.name][1], _cache[p.name][2]
    d, info = leitura.ler_pasta(p)
    with _trava:
        _cache[p.name] = (ass, d, info)
    return d, info


@app.get("/api/status")
def status():
    cfg = config.configuracoes()
    return {"versao_programa": config.VERSION, "pasta_arquivos": cfg["pasta_arquivos"],
            "pasta_existe": Path(cfg["pasta_arquivos"]).is_dir(), "atualizacao": updater.estado()}


@app.post("/api/criar-pasta")
def criar_pasta():
    base = _pasta_base()
    base.mkdir(parents=True, exist_ok=True)
    return {"pasta": str(base), "existe": base.is_dir()}


@app.get("/api/farmacias")
def farmacias():
    base = _pasta_base()
    if not base.is_dir():
        return {"pasta": str(base), "existe": False, "farmacias": []}
    hist = {}
    for a in historico.listar():
        hist.setdefault(a["pasta"], a)
    out = []
    for p in sorted(x for x in base.iterdir() if x.is_dir()):
        arqs = leitura.listar_arquivos(p)
        f = historico.farmacia(p.name) or {}
        ult = hist.get(p.name)
        out.append(dict(pasta=p.name, arquivos=len(arqs), regime=f.get("regime", ""), cnpj=f.get("cnpj", ""),
                        ultima=dict(competencia=ult["competencia"], criado_em=ult["criado_em"]) if ult else None))
    return {"pasta": str(base), "existe": True, "farmacias": out}


@app.get("/api/farmacias/{nome}")
def farmacia(nome: str):
    p = _pasta(nome)
    return dict(pasta=nome, caminho=str(p), arquivos=leitura.listar_arquivos(p), salvo=historico.farmacia(nome),
                historico=historico.listar(nome))


@app.post("/api/farmacias/{nome}/identificar")
def identificar(nome: str):
    p = _pasta(nome)
    d, info = _ler(p)
    ident = leitura.identificar(d)
    salvo = historico.farmacia(nome) or {}
    if ident.get("so_cadastro"):
        return dict(ident, regime=salvo.get("regime") or ("simples" if ident.get("regime_sugerido") == "simples" else ""),
                    contas=salvo.get("contas", "54,55,55"), avisos=info.get("avisos", []), fontes=info.get("fontes", {}),
                    notas_venda=0, notas_compra=0, produtos_cadastro=int(len(d)), sped={})
    proprias = d[d.emit == ident.get("cnpj", "")] if len(d) else d
    compras = d[d.dest == ident.get("cnpj", "")] if len(d) else d
    return dict(ident, regime=salvo.get("regime") or ("simples" if ident.get("regime_sugerido") == "simples" else ""),
                contas=salvo.get("contas", "54,55,55"), avisos=info.get("avisos", []), fontes=info.get("fontes", {}),
                notas_venda=int(proprias.chave.nunique()) if len(proprias) else 0,
                notas_compra=int(compras.chave.nunique()) if len(compras) else 0, sped=info.get("sped", {}))


class Pedido(BaseModel):
    regime: str
    competencia: str | None = None
    nome: str | None = None
    gerar_dominio: bool = True
    contas: str = "54,55,55"
    tipo: str = "analise"   # analise = como está hoje + diagnóstico; atualizacao = como deve ficar (cClassTrib, reforma)


def _nome_arquivo(s: str) -> str:
    return re.sub(r'[\\/:*?"<>|]+', " ", s).strip()


@app.post("/api/farmacias/{nome}/analisar")
def analisar(nome: str, ped: Pedido):
    if ped.regime not in ("simples", "presumido", "real"):
        raise HTTPException(400, "Escolha o regime: Simples Nacional, Lucro Presumido ou Lucro Real.")
    p = _pasta(nome)
    d, info = _ler(p)
    ident = leitura.identificar(d)
    if not ident.get("cnpj"):
        raise HTTPException(400, "Não encontrei notas de venda nem a relação de produtos do sistema nesta pasta.")
    comp = ped.competencia or ident["competencia"]
    dd = d[(d.emit != ident["cnpj"]) | (d.dhEmi.str[:7] == comp)]
    farm = ped.nome or ident.get("nome") or nome
    try:
        res = motor.analisar(dd, ident["cnpj"], ped.regime, farm)
    except ValueError as e:
        raise HTTPException(400, str(e))
    except Exception:
        traceback.print_exc()
        raise HTTPException(500, "Erro ao analisar. Detalhe no registro do programa.")
    historico.salvar_farmacia(nome, cnpj=ident["cnpj"], nome=farm, regime=ped.regime, contas=ped.contas)
    ant = historico.anterior(nome, comp)
    mud = historico.comparar(res["B"], ant)
    ano, mes = comp.split("-")
    rotulo = _nome_arquivo(farm)
    atualizar = ped.tipo == "atualizacao"
    if atualizar:
        planilha = p / f"Cadastro atualizado - {rotulo} - {mes}-{ano}.xlsx"
        muda = relatorio.gerar_atualizacao(res, planilha)
    else:
        planilha = p / f"Analise do cadastro - {rotulo} - {mes}-{ano}.xlsx"
        relatorio.gerar_analise(res, planilha, mud)
        muda = None
        res = relatorio._sem_cclasstrib(res)   # a tela da Análise também não mostra o cClassTrib certo
    res["resumo"]["tipo"] = ped.tipo
    res["resumo"]["produtos_que_mudam"] = muda
    arq_dom, avisos_dom = None, []
    if atualizar and ped.gerar_dominio and ped.regime != "simples" and not ident.get("so_cadastro"):
        contas = tuple((ped.contas or "54,55,55").replace(" ", "").split(",")[:3])
        txt, avisos_dom = dominio.gerar(res["B"], ident["cnpj"], comp, contas if len(contas) == 3 else ("54", "55", "55"))
        pasta_dom = p / f"HGL_PRODUTOS_{mes}-{ano}"
        pasta_dom.mkdir(exist_ok=True)
        for velho in pasta_dom.glob("*.txt"):
            velho.unlink()
        arq_dom = pasta_dom / f"HGL_PRODUTOS_{re.sub(r'[^A-Z0-9]+', '_', rotulo.upper())}_{mes}-{ano}.txt"
        arq_dom.write_bytes(txt.encode("cp1252", errors="replace"))
    aid = historico.gravar(nome, res, str(planilha), str(arq_dom) if arq_dom else None)
    L = res["L"]
    top = (L.sort_values(["prio", "imp", "val"], ascending=[True, False, False]).head(15)
           [["cod", "desc", "campo", "atual", "certo", "efeito", "val"]].to_dict("records") if len(L) else [])
    return dict(id=aid, tipo=ped.tipo, produtos_que_mudam=muda, resumo=res["resumo"], planilha=str(planilha), arquivo_dominio=str(arq_dom) if arq_dom else None,
                avisos_dominio=avisos_dom, mudancas=len(mud), comparado_com=ant, principais=top,
                ncm=res["N"].head(10).to_dict("records"))


@app.get("/api/historico")
def lista_historico(pasta: str | None = None):
    return historico.listar(pasta)


class Abrir(BaseModel):
    caminho: str


@app.post("/api/abrir")
def abrir(a: Abrir):
    alvo = Path(a.caminho)
    base = _pasta_base().resolve()
    if base not in alvo.resolve().parents and alvo.resolve() != base:
        raise HTTPException(400, "Só abro arquivos da pasta da Bula Fiscal.")
    if not alvo.exists():
        raise HTTPException(404, "Arquivo não encontrado.")
    if sys.platform.startswith("win"):
        os.startfile(str(alvo))  # noqa: S606
    else:
        subprocess.Popen(["xdg-open", str(alvo)])
    return {"ok": True}


class Config(BaseModel):
    pasta_arquivos: str | None = None
    atualizacao_automatica: bool | None = None


@app.get("/api/config")
def ler_config():
    return config.configuracoes()


@app.post("/api/config")
def gravar_config(c: Config):
    return config.salvar_configuracoes({k: v for k, v in c.model_dump().items() if v is not None})


@app.post("/api/atualizar")
def atualizar():
    return updater.verificar_versao(baixar=True)


@app.get("/", response_class=HTMLResponse)
def inicio():
    # sem cache: o Edge guardava a tela antiga e a correção de uma versão nova não aparecia
    return FileResponse(config.FRONTEND_DIR / "index.html", headers={"Cache-Control": "no-store, max-age=0"})


@app.get("/icone.png")
def icone():
    return FileResponse(config.FRONTEND_DIR / "icone.png")
