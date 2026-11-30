# tiket — prototipe ticketing QR KFK (beta, demo cut)

Halaman statis (GitHub Pages) + backend Google Apps Script + Google Sheet. Gratis, tanpa layanan pihak ketiga.

| Halaman | URL |
|---|---|
| Daftar penonton | https://ceritaryans.github.io/tiket/ |
| Scanner petugas | https://ceritaryans.github.io/tiket/scan.html |
| Kartu petugas (cetak) | https://ceritaryans.github.io/tiket/kartu.html |
| Poster QR daftar (PNG/SVG/cetak) | https://ceritaryans.github.io/tiket/poster.html |
| Uji kamera | https://ceritaryans.github.io/tiket/uji-kamera.html (`?mesin=jsqr` = paksa jalur iPhone) |

## Isi repo
- `index.html` — daftar: nama + WA + persetujuan → QR + token + simpan gambar.
- `index.html` juga menyimpan tiket di HP peserta (localStorage) dan menampilkan kolom tambahan dari tab FORM.
- `scan.html` — scanner: PIN + nama petugas, pilih sesi (saran otomatis dari jam), status 🟢/🟡/🔵/🔴, debounce 3 dtk, input token manual, cari manual (nama / 4 angka akhir WA), daftar oleh petugas.
- `kartu.html`, `poster.html` — kartu petugas 1 halaman dan poster QR daftar (statis, tanpa layanan luar).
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

## Tab Sheet
RINGKASAN (insight, rumus live) · KEHADIRAN (peserta × sesi) · PER_SESI (daftar hadir per sesi, dropdown) · PESERTA · SCAN · SESI · FORM (kolom tambahan form daftar, aktif = Y) · PENGATURAN · ARSIP_UJI.
Menu **Ticketing**: Setup · Isi data contoh · Reset sandbox · Perbarui laporan · Lihat PIN · Mulai LIVE · Darurat: kembali ke UJI.

## Cache
Setiap mengubah file di `js/`, `css/`, `vendor/`: naikkan `?v=N` di semua tag `<script>`/`<link>` HTML.

## Belum dibuat
Antrean kirim offline, LOG_ERROR, banner peringatan tidak cocok jadwal, tombol catat kendala, kuota.
