#!/usr/bin/env bash
# Ambil semua data formasi dari API portal SSCASN, lalu bangun ulang index.html + Excel.
# Pemakaian (dari root repo): bash scraper/fetch.sh
set -euo pipefail
cd "$(dirname "$0")/.."
mkdir -p raw
API=https://api-rekrutmen.bkn.go.id/portal/api
H=(-H "Origin: https://sscasn.bkn.go.id" -H "Referer: https://sscasn.bkn.go.id/" -A "Mozilla/5.0")
for id in $(curl -s "${H[@]}" "$API/event" | python3 -c "import json,sys;print(' '.join(e['event_id'] for e in json.load(sys.stdin)['data']))"); do
  echo "event $id"
  curl -s --compressed -m 300 "${H[@]}" "$API/spf/$id" -o "raw/$id.json"
done
python3 scraper/build.py raw . scraper/template.html
cp formasi_cpns_2026_psikologi_manajemen.html index.html
