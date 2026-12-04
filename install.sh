#!/bin/sh
# Installs the extension into LibreOffice (Flatpak) and connects Claude Code to it.
set -e
cd "$(dirname "$0")"
if pgrep -x soffice.bin >/dev/null; then
    echo "Сохраните документы, закройте LibreOffice и запустите скрипт ещё раз." >&2
    exit 1
fi
./build.sh
flatpak run --command=/app/libreoffice/program/unopkg org.libreoffice.LibreOffice add -f "$PWD/libre-code.oxt"
mkdir -p -m 700 "$HOME/.local/share/libre-code"
cp extension/mcp_server.py "$HOME/.local/share/libre-code/"
claude mcp remove -s user libreoffice >/dev/null 2>&1 || true
claude mcp add -s user libreoffice -- python3 "$HOME/.local/share/libre-code/mcp_server.py"
echo "Готово. Откройте документ в LibreOffice и нажмите кнопку Claude на панели инструментов."
