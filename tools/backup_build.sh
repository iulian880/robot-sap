#!/bin/bash
# Backup al iesirii build-ului si rotatie: pastreaza ultimele PASTREAZA copii
# "Robot SAP v3.<YYYYMMDD-HHMMSS>.xlsm" din backups/. Alte fisiere din backups/ nu se ating.
#     tools/backup_build.sh [radacina_proiectului]
set -euo pipefail
RADACINA="${1:-$(cd "$(dirname "$0")/.." && pwd)}"
PASTREAZA="${PASTREAZA:-10}"
IESIRE="$RADACINA/livrabile/Robot SAP v3.xlsm"
DIR="$RADACINA/backups"
[ -f "$IESIRE" ] || exit 0
mkdir -p "$DIR"
cp -p "$IESIRE" "$DIR/Robot SAP v3.$(date +%Y%m%d-%H%M%S).xlsm"
# Numele contin data si ora, deci ordinea alfabetica e cea cronologica; se sterg cele mai vechi peste PASTREAZA.
# (head -n cu numar negativ nu exista pe macOS, deci se numara intai.)
lista() { ls "$DIR" | grep -E '^Robot SAP v3\.[0-9]{8}-[0-9]{6}\.xlsm$' | sort; }
TOTAL=$(lista | wc -l | tr -d ' ')
if [ "$TOTAL" -gt "$PASTREAZA" ]; then
  lista | head -n "$((TOTAL - PASTREAZA))" | while IFS= read -r vechi; do
    rm -f "$DIR/$vechi"
  done
fi
