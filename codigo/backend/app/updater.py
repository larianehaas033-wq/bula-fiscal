"""Atualização do programa pelo repositório público larianehaas033-wq/bula-fiscal.

O programa consulta o versao.json ao abrir e a cada 30 minutos. Havendo versão nova, baixa o pacote,
confere o SHA-256 e deixa em 'sistema_nova'; a troca acontece ao abrir o programa de novo (launcher.py),
com a versão anterior guardada em 'sistema_anterior'.
"""
from __future__ import annotations

import hashlib
import io
import json
import shutil
import ssl
import urllib.request
import zipfile

from . import config

UA = {"User-Agent": "BulaFiscal/" + config.VERSION}
ESTADO = config.DATA_DIR / "versao.json"


def _get(url: str, timeout: int = 30, headers: dict | None = None) -> bytes:
    req = urllib.request.Request(url, headers={**UA, **(headers or {})})
    with urllib.request.urlopen(req, timeout=timeout, context=ssl.create_default_context()) as r:
        return r.read()


def estado() -> dict:
    if ESTADO.exists():
        try:
            e = json.loads(ESTADO.read_text(encoding="utf-8"))
            e["atual"] = config.VERSION
            e["nova"] = config.versao_tupla(e.get("disponivel")) > config.versao_tupla(config.VERSION)
            e["baixada"] = (config.ROOT_DIR.parent / "sistema_nova" / "launcher.py").exists()
            return e
        except json.JSONDecodeError:
            pass
    return {"atual": config.VERSION, "nova": False}


def verificar_versao(baixar: bool = False) -> dict:
    try:
        info = json.loads(_get(config.URL_VERSAO_API, 20, {"Accept": "application/vnd.github.raw"}).decode("utf-8"))
    except Exception:
        try:
            info = json.loads(_get(config.URL_VERSAO).decode("utf-8"))
        except Exception as e:
            return {**estado(), "erro": f"Sem acesso ao repositório de atualizações: {e}"}
    nova = config.versao_tupla(info.get("versao")) > config.versao_tupla(config.VERSION)
    e = {"atual": config.VERSION, "disponivel": info.get("versao"), "nova": nova, "notas": info.get("notas", []),
         "pacote": info.get("pacote"), "sha256": info.get("sha256"), "publicado_em": info.get("publicado_em"),
         "pacote_completo": bool(info.get("exige_pacote_completo"))}
    e["baixada"] = (config.ROOT_DIR.parent / "sistema_nova" / "launcher.py").exists()
    ESTADO.write_text(json.dumps(e, ensure_ascii=False), encoding="utf-8")
    if baixar and nova and not e["baixada"]:
        return baixar_versao(e)
    return e


def baixar_versao(e: dict) -> dict:
    if e.get("pacote_completo"):
        return {**e, "mensagem": "Esta versão troca o Python e as bibliotecas: baixe o pacote completo."}
    dados = _get(f"{config.REPO_RAW}/{e['pacote']}", timeout=180)
    if hashlib.sha256(dados).hexdigest() != e["sha256"]:
        raise RuntimeError("O arquivo baixado não confere com a assinatura publicada (SHA-256). Nada foi alterado.")
    raiz = config.ROOT_DIR.parent
    tmp, destino = raiz / "sistema_nova_tmp", raiz / "sistema_nova"
    shutil.rmtree(tmp, ignore_errors=True)
    tmp.mkdir()
    with zipfile.ZipFile(io.BytesIO(dados)) as z:
        for nome in z.namelist():
            if not str((tmp / nome).resolve()).startswith(str(tmp.resolve())):
                raise RuntimeError("Pacote inválido.")
        z.extractall(tmp)
    if not (tmp / "launcher.py").exists() or not (tmp / "app" / "main.py").exists():
        shutil.rmtree(tmp, ignore_errors=True)
        raise RuntimeError("Pacote incompleto. Nada foi alterado.")
    shutil.rmtree(destino, ignore_errors=True)
    tmp.rename(destino)
    e["baixada"] = True
    ESTADO.write_text(json.dumps(e, ensure_ascii=False), encoding="utf-8")
    return {**e, "mensagem": f"Versão {e['disponivel']} baixada. Feche e abra a Bula Fiscal para usar."}
