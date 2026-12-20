#!/bin/bash
# Build dist/invoice-pdfs-<version>.oxt
set -euo pipefail
cd "$(dirname "$0")"
v=$(grep -oP '<version value="\K[^"]+' ext/description.xml)
python3 -m py_compile ext/invoice_pdf.py ext/pythonpath/invoice_pdf_core.py
find ext -name __pycache__ -prune -exec rm -r {} +
out="$PWD/dist/invoice-pdfs-$v.oxt"; rm -f "$out"
(cd ext && zip -qrX "$out" .)
echo "$out"
