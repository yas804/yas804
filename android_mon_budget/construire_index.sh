#!/bin/sh
# Construit la page locale de l'appli Android à partir de app_depenses/depenses.html
set -e
cd "$(dirname "$0")"
OUT=app/src/main/assets/index.html
mkdir -p app/src/main/assets
{
  printf '<!doctype html><html lang="fr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">'
  printf '<style>:root{color-scheme:light}body{margin:0;font:14px system-ui}img{max-width:100%%}[hidden]{display:none!important}</style></head><body>'
  cat ../app_depenses/depenses.html
  printf '</body></html>'
} > "$OUT"
echo "OK $OUT"
