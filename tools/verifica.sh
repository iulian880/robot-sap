#!/bin/bash
# Verificarea completa dupa orice schimbare VBA (vezi CLAUDE.md, "La o schimbare de cod"):
# backup al iesirii build-ului, lint + build (varianta cu licenta), compilare, toate testele.
# Se opreste la prima eroare. Mac sau Linux; Excel/SAP pe Windows raman verificarea utilizatorului.
set -euo pipefail
cd "$(dirname "$0")/.."
if [ ! -x .venv/bin/python ]; then
  echo "Lipseste mediul Python. Ruleaza: python3 -m venv .venv && .venv/bin/python -m pip install -r tools/requirements.txt"
  exit 1
fi
if [ ! -x "${SOFFICE:-}" ] && ! command -v soffice >/dev/null 2>&1 && [ ! -x /Applications/LibreOffice.app/Contents/MacOS/soffice ]; then
  echo "Lipseste LibreOffice. Pe Mac: brew install --cask libreoffice"
  exit 1
fi
export PATH="$PWD/.venv/bin:$PATH"
IESIRE="livrabile/Robot SAP v3.xlsm"
bash tools/backup_build.sh "$PWD"   # backup al iesirii; pastreaza ultimele 10
echo "== build (lint inclus)"
bash tools/build_all.sh
echo "== compilare"
(cd tools && python unocheck.py "../$IESIRE" "Tema.Sym(65)" Flux.InRulare Fereastra.Redimensionari "PanouAranjare.Treapta(705,693)" Pupitru.MarkerAranjare Fereastra.ConcentrareActiva Browser.Inchide SapRitm.Prudent Energie.Activ Notificari.Clipeste CutieNeagra.Elibereaza SapServer.StopRulare)
for t in test_ruleaza test_backup_build test_licenta test_sablon test_sablon_decalaj test_binder_spares test_binder_logica test_ep1_logica test_ritm_logica test_cutie_neagra test_formular test_istoric test_interpretor test_diferenta test_pasi_livrati test_pt_pozitii test_pas_cu_pas test_browser_logica test_rezultate test_comanda_blocata test_scripturi_js test_panou_aranjare test_panou_static test_rezultate_static test_siguranta_tichete; do
  echo "== $t"
  python "tools/$t.py"
done
echo "VERIFICARE COMPLETA: OK"
