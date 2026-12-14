"""Caminhos e parâmetros gerais da Bula Fiscal (HGL)."""
from __future__ import annotations

import json
import os
import sys
from pathlib import Path

APP_NAME = "BulaFiscal"
VERSION = "1.1.2"

REPO = "larianehaas033-wq/bula-fiscal"
REPO_RAW = f"https://raw.githubusercontent.com/{REPO}/main"
URL_VERSAO = f"{REPO_RAW}/versao.json"
# API do GitHub: entrega o arquivo na hora (o endereço "raw" fica até 5 minutos em cache)
URL_VERSAO_API = f"https://api.github.com/repos/{REPO}/contents/versao.json"

APP_DIR = Path(__file__).resolve().parent
ROOT_DIR = APP_DIR.parent
FRONTEND_DIR = ROOT_DIR / "frontend" if (ROOT_DIR / "frontend").is_dir() else ROOT_DIR.parent / "frontend"
DADOS_DIR = APP_DIR / "dados"

# Pasta onde ficam os arquivos das farmácias (uma subpasta por farmácia)
PASTA_PADRAO = r"C:\BULA FISCAL-ARQUIVOS" if sys.platform.startswith("win") else str(Path.home() / "BULA FISCAL-ARQUIVOS")


def versao_tupla(v: str) -> tuple:
    return tuple(int(x) for x in (v or "0").split(".") if x.isdigit())


def data_dir() -> Path:
    base = os.environ.get("BULA_DATA")
    if not base:
        if sys.platform.startswith("win"):
            base = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
        else:
            base = str(Path.home() / ".local" / "share")
        base = str(Path(base) / APP_NAME)
    p = Path(base)
    p.mkdir(parents=True, exist_ok=True)
    return p


DATA_DIR = data_dir()
DB_PATH = DATA_DIR / "bula.db"
SETTINGS_PATH = DATA_DIR / "configuracoes.json"


def configuracoes() -> dict:
    padrao = {"pasta_arquivos": os.environ.get("BULA_PASTA", PASTA_PADRAO), "atualizacao_automatica": True}
    if SETTINGS_PATH.exists():
        try:
            padrao.update(json.loads(SETTINGS_PATH.read_text(encoding="utf-8")))
        except json.JSONDecodeError:
            pass
    return padrao


def salvar_configuracoes(dados: dict) -> dict:
    atual = configuracoes()
    atual.update({k: v for k, v in dados.items() if k in ("pasta_arquivos", "atualizacao_automatica")})
    SETTINGS_PATH.write_text(json.dumps(atual, ensure_ascii=False, indent=2), encoding="utf-8")
    return atual
