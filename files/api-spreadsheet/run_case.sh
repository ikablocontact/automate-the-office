#!/bin/sh
# Rebuilds the whole case and recaptures every output. Needs internet (the API is live) and LibreOffice in PATH.
# Running it again fetches NEW rates: the video's figures come from the capture in salidas/.
set -e
rm -rf salidas && mkdir salidas
python build_case.py
python render_sheet.py price_list_before.xlsx before
python refresh_sheet.py > salidas/refresh.txt
python show_response.py > salidas/respuesta.txt
python failure_demo.py > salidas/fallos.txt
python verify.py > salidas/verificacion.txt
python render_sheet.py price_list.xlsx after
python render_sheet.py price_list_stale.xlsx stale
