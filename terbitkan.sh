#!/bin/bash
# Salin aplikasi tiket (repo uji ini) ke situs resmi KFK: komunitasfilmkupang.github.io/<event>/
# Pakai: ./terbitkan.sh bakatumu
# - Situs resmi ada di ../kfk-web.nosync (repo komunitasfilmkupang/komunitasfilmkupang.github.io)
# - config.js versi resmi TIDAK punya TIKET_UJI (data dicatat sesuai MODE di Sheet).
set -euo pipefail
EVENT="${1:?Nama event, mis. bakatumu}"
ASAL="$(cd "$(dirname "$0")" && pwd)"
SITUS="$ASAL/../kfk-web.nosync"
TUJUAN="$SITUS/$EVENT"
[ -d "$SITUS/.git" ] || { echo "Situs resmi belum ada di $SITUS"; exit 1; }
mkdir -p "$TUJUAN"
rsync -a --delete \
  --include='/index.html' --include='/scan.html' --include='/kartu.html' --include='/poster.html' \
  --include='/slip.html' --include='/uji-kamera.html' --include='/panduan.html' \
  --include='/js/***' --include='/css/***' --include='/vendor/***' --include='/img/***' \
  --exclude='*' "$ASAL/" "$TUJUAN/"
API=$(grep -o "https://script.google.com/macros/s/[^']*/exec" "$ASAL/js/config.js")
cat > "$TUJUAN/js/config.js" <<CFG
// URL Web App Apps Script (/exec) untuk event ini. Publik (dipakai browser peserta); bukan ID Sheet, bukan PIN.
// Versi RESMI: tanpa TIKET_UJI → data dicatat sesuai MODE di Sheet (UJI sebelum "Mulai LIVE", LIVE sesudahnya).
window.TIKET_API = '$API';
CFG
echo "Tersalin ke $TUJUAN"
