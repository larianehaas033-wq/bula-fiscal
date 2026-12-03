#!/usr/bin/env bash
# Monta a versão portátil para Windows: Python 3.12 + bibliotecas + sistema + atalhos.
# cache/pywin.tar.gz: python-build-standalone (cpython-3.12 x86_64-pc-windows-msvc install_only)
# cache/wheels: pip download --only-binary=:all: --platform win_amd64 --python-version 3.12 fastapi uvicorn pandas openpyxl py7zr colorama
set -euo pipefail
cd "$(dirname "$0")"
OUT=dist/BulaFiscal
rm -rf dist && mkdir -p "$OUT"
tar xzf cache/pywin.tar.gz -C "$OUT"
rm -rf "$OUT/python/include" "$OUT/python/libs" "$OUT/python/Scripts" "$OUT/python/Lib/test" "$OUT/python/Lib/idlelib" \
       "$OUT/python/Lib/ensurepip" "$OUT/python/tcl" "$OUT/python/Lib/tkinter" "$OUT/python/Lib/turtledemo"
find "$OUT/python" -name "*.pdb" -delete
for w in cache/wheels/*.whl; do unzip -q -o "$w" -d "$OUT/python/Lib/site-packages"; done
find "$OUT/python" -name "__pycache__" -type d -prune -exec rm -rf {} +
mkdir -p "$OUT/sistema"
cp -r ../backend/app ../backend/launcher.py ../frontend "$OUT/sistema/"
find "$OUT/sistema" -name "__pycache__" -type d -prune -exec rm -rf {} +
cp windows/* "$OUT/"
for f in "$OUT"/*.vbs; do iconv -f UTF-8 -t WINDOWS-1252 "$f" | sed 's/$/\r/' > "$f.tmp" && mv "$f.tmp" "$f"; done
sed -i 's/$/\r/' "$OUT/LEIA-ME.txt"
(cd dist && rm -f BulaFiscal.zip && zip -qr -9 BulaFiscal.zip BulaFiscal)
du -sh "$OUT" dist/BulaFiscal.zip
