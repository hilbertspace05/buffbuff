#!/usr/bin/env sh
# Instala/atualiza o plugin no ONLYOFFICE Desktop (Linux, instalação nativa).
# Para o Plugin Manager, use `npm run plugin:pack` e instale o .plugin.
set -eu
cd "$(dirname "$0")/.."

GUID='{02237390-6EB3-41F7-835F-2A89DC8928C2}'
DATA="${XDG_DATA_HOME:-$HOME/.local/share}/onlyoffice/desktopeditors/data/sdkjs-plugins"
DEST="$DATA/$GUID"

rm -rf "$DEST"
mkdir -p "$DEST"
cp -R plugin/. "$DEST"/

echo "Plugin instalado em $DEST"
echo "Reinicie o ONLYOFFICE para carregar (ele varre os plugins ao iniciar)."
