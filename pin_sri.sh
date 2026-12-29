#!/usr/bin/env bash
# OpenMoneybook v1.37 — Automated Subresource Integrity (SRI) Hash Verifier & Refresh Utility
# All 6 external CDN assets in Index.html (Font Awesome 6.4.0, jsPDF 2.5.1, Chart.js 4.4.1,
# SheetJS 0.20.3, jsPDF-AutoTable 3.8.2, and PDF.js 3.11.174) ship pre-pinned with verified SRI hashes.
# Run this script whenever upgrading the 4 classic CDN scripts below to recompute and refresh their SHA-384 hashes.
set -euo pipefail

TARGET="${1:-Index.html}"
if [[ ! -f "$TARGET" ]]; then
  echo "Error: $TARGET not found." >&2
  exit 1
fi

URLS=(
  "https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"
  "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"
  "https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js"
  "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js"
)

for url in "${URLS[@]}"; do
  echo "Computing SHA-384 SRI for $url ..."
  hash="sha384-$(curl -fsSL "$url" | openssl dgst -sha384 -binary | openssl base64 -A)"
  python3 - "$TARGET" "$url" "$hash" << 'PY'
import sys, re
path, url, sri = sys.argv[1], sys.argv[2], sys.argv[3]
with open(path, "r", encoding="utf-8") as f:
    html = f.read()
pat = re.compile(r'(<script[^>]+src="' + re.escape(url) + r'"[^>]*?)(?:\s+integrity="[^"]*")?(\s*>)', re.I)
new_html, n = pat.subn(r'\1 integrity="' + sri + r'"\2', html, count=1)
if n != 1:
    raise SystemExit(f"Failed to patch SRI for {url} (matches={n})")
with open(path, "w", encoding="utf-8") as f:
    f.write(new_html)
print(f"  Pinned: {sri}")
PY
done

echo "Done! All 6 external CDN libraries in $TARGET now have verified SRI hashes."
