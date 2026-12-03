#!/usr/bin/env bash
# Publica uma versão no repositório larianehaas033-wq/bula-fiscal:
#   versao.json                     versão atual, notas e assinatura (SHA-256) do pacote
#   atualizacoes/sistema-X.Y.Z.zip  pasta "sistema" (código + interface + dados), baixada pelo próprio programa
# Uso: codigo/build/publicar.sh "nota 1" "nota 2" ...
set -euo pipefail
cd "$(dirname "$0")/../.."
VER=$(python3 -c "import re;print(re.search(r'VERSION = \"([0-9.]+)\"', open('codigo/backend/app/config.py').read()).group(1))")
(cd codigo/backend && python3 -m pytest -q tests >/dev/null)   # não publica com teste falhando
TMP=$(mktemp -d)
cp -r codigo/backend/app codigo/backend/launcher.py codigo/frontend "$TMP/"
find "$TMP" -name "__pycache__" -type d -prune -exec rm -rf {} +
PKG="atualizacoes/sistema-$VER.zip"
mkdir -p atualizacoes && rm -f "$PKG"
(cd "$TMP" && zip -qr -9 -X "$OLDPWD/$PKG" .)
rm -rf "$TMP"
SHA=$(sha256sum "$PKG" | cut -d' ' -f1)
python3 - "$VER" "$PKG" "$SHA" "$@" <<'PY'
import json, sys, datetime
ver, pkg, sha, *notas = sys.argv[1:]
json.dump({"versao": ver, "publicado_em": datetime.date.today().isoformat(), "pacote": pkg, "sha256": sha,
           "exige_pacote_completo": False, "notas": notas}, open("versao.json", "w", encoding="utf-8"), ensure_ascii=False, indent=2)
PY
echo "Publicado $VER ($SHA)"
