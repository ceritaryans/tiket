# tiket — prototipe ticketing QR KFK (beta, demo cut)

Halaman statis (GitHub Pages) + backend Google Apps Script + Google Sheet. Gratis, tanpa layanan pihak ketiga.

| Halaman | URL |
|---|---|
| Daftar penonton | https://ceritaryans.github.io/tiket/ |
| Scanner petugas | https://ceritaryans.github.io/tiket/scan.html |
| Uji kamera | https://ceritaryans.github.io/tiket/uji-kamera.html (`?mesin=jsqr` = paksa jalur iPhone) |

## Isi repo
- `index.html` — daftar: nama + WA + persetujuan → QR + token + simpan gambar.
- `scan.html` — scanner: PIN, pilih sesi (saran otomatis dari jam), status 🟢/🟡/🔴, debounce 3 dtk, input token manual.
- `apps-script/Code.gs` — backend (tempel ke Apps Script yang terikat ke Sheet).
- `js/config.js` — URL Web App `/exec` (publik; bukan rahasia).
- `vendor/` — jsQR (Apache-2.0) dan qrcode-generator (MIT), di-vendor, tanpa CDN.

## Rahasia — JANGAN masuk repo
ID Sheet dan PIN petugas tidak pernah ditulis di repo. Script terikat ke Sheet (tidak butuh ID); PIN dibuat acak oleh `setup()` dan hanya ada di tab PENGATURAN (menu **Ticketing → Lihat PIN petugas**).

## Pasang dari nol
1. Buat Google Sheet kosong → Extensions → Apps Script → tempel `apps-script/Code.gs` → Save.
2. Jalankan fungsi `setup` → beri izin. Tab PENGATURAN, SESI, PESERTA, SCAN, ARSIP_UJI terbuat; MODE = UJI.
3. Deploy → New deployment → Web app · Execute as: **Me** · Who has access: **Anyone** → salin URL `/exec` ke `js/config.js`.
4. Update kode script: **Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy** (URL `/exec` tetap sama).

## Sandbox (mode UJI)
Menu di Sheet: **Ticketing → Setup / Isi data contoh / Reset sandbox**.
- *Isi data contoh*: 10 peserta dummy + 10 scan (mode UJI).
- *Reset sandbox*: memindah semua baris UJI dari PESERTA & SCAN ke ARSIP_UJI (tidak menghapus).

## Belum di demo cut
Cari manual, daftar-oleh-petugas, antrean kirim offline, LOG_ERROR, perpindahan ke LIVE, LAPORAN, poster QR, kartu petugas, peringatan tidak cocok jadwal.
