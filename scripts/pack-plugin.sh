#!/usr/bin/env sh
# Empacota o plugin no formato .plugin (zip).
set -eu
cd "$(dirname "$0")/.."
rm -f buffbuff.plugin

if command -v zip >/dev/null 2>&1; then
  (
    cd plugin
    zip -r ../buffbuff.plugin . -x '.*'
  )
elif command -v python3 >/dev/null 2>&1; then
  python3 - <<'PY'
import os
import zipfile

with zipfile.ZipFile('buffbuff.plugin', 'w', zipfile.ZIP_DEFLATED) as archive:
    for root, _dirs, files in os.walk('plugin'):
        for name in files:
            path = os.path.join(root, name)
            archive.write(path, os.path.relpath(path, 'plugin'))
PY
else
  echo "Instale 'zip' ou 'python3' para empacotar o plugin." >&2
  exit 1
fi

echo "buffbuff.plugin criado na raiz do projeto."
