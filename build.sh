#!/bin/sh
# Packs extension/ into libre-code.oxt
cd "$(dirname "$0")/extension" && rm -f ../libre-code.oxt &&
python3 -m zipfile -c ../libre-code.oxt META-INF description.xml Jobs.xcu Addons.xcu libre_code.py mcp_server.py
