# tiket — ticketing QR KFK · BAKATUMU 2026 (beta)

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
RINGKASAN (insight, rumus live) · PERBANDINGAN (GForm vs tiket QR) · KEHADIRAN (peserta × sesi) · PER_SESI (daftar hadir per sesi, dropdown) · PESERTA · SCAN · GFORM (data respons Google Form) · SESI · FORM (kolom tambahan form daftar, aktif = Y) · PENGATURAN · ARSIP_UJI.
Menu **Ticketing**: Setup · Isi data contoh · Reset sandbox · Impor dari GForm · Perbarui laporan · Lihat PIN · Mulai LIVE · Darurat: kembali ke UJI.

## GForm + tiket QR (hybrid)
Pendaftar lewat Google Form yang sudah beredar tetap pakai GForm; tiket QR dipakai on the spot.
- Tab **GFORM**: `=IMPORTRANGE(...)` atau tempel data respons. Menu **Impor dari GForm** → PESERTA dengan `cara_daftar = gform` (boleh diulang, hanya baris baru). Kolom dikenali dari judul; salah tebak → `PENGATURAN` `GFORM_KOLOM_NAMA` / `_WA` / `_WAKTU` / `_EMAIL`. Kolom GForm lain disimpan sebagai `gf_…`.
- Hari H: pendaftar GForm mengisi **slip kertas** (`slip.html`, 8 per A4: nama, email, WA sama dengan GForm; petugas centang sesi + jam). Petugas input (laptop) mengetik di **Cari manual** (satu kotak: email / nama / 4 angka akhir WA; Enter → Enter → Enter).
- Di pintu (lama, masih berlaku untuk kasus khusus): pendaftar GForm dicari lewat **Cari manual** (nama / email / 4 angka akhir WA, bertanda *GForm*) → 🔵. Tidak ketemu → *Daftarkan di sini* + centang → `cara_daftar = petugas-gform`.
- SCAN mencatat `jalur` (kamera/ketik/cari/daftar), `durasi_ms` (ketikan pertama → kirim), `jeda_ms` (selang dari hasil sebelumnya di HP yang sama). PESERTA mencatat `durasi_isi_ms` (lama isi form di HP peserta).
- Tab **PERBANDINGAN**: waktu di meja per jalur, statistik data GForm (dobel, WA kosong/tidak valid, show-up rate), tiket QR, kedatangan per jam per jalur.

## Retensi data
`PENGATURAN → HAPUS_DATA_PADA` (default kosong = nonaktif; data disimpan untuk evaluasi). Kalau diisi tanggal: trigger harian `cekRetensiData` (dipasang otomatis oleh Setup / Mulai LIVE / impor GForm otomatis) menganonimkan nama, WA, email, isian teks bebas, nama di SCAN, nama petugas, mengosongkan ARSIP_UJI & GFORM. Angka laporan tetap. Manual: menu *Hapus data pribadi SEKARANG*. Sheet respons GForm milik pemilik form tidak ikut.

## Branding
`img/bakatumu-header.jpg` = header GForm panitia (1200×300). Teks event dari `PENGATURAN → NAMA_EVENT` / `TAGLINE`. Warna di `css/tiket.css` (`--aksen` pink logo).

## Cache
Setiap mengubah file di `js/`, `css/`, `vendor/`: naikkan `?v=N` di semua tag `<script>`/`<link>` HTML.

## Belum dibuat
Antrean kirim offline, LOG_ERROR, banner peringatan tidak cocok jadwal, tombol catat kendala, kuota.

## Link uji vs link resmi
- **Repo ini = link uji permanen** `ceritaryans.github.io/tiket`: `js/config.js` punya `TIKET_UJI = true` → server selalu mencatat sebagai UJI (walau Sheet LIVE). Banner "LINK UJI" + link ke situs resmi.
- **Link resmi** `komunitasfilmkupang.github.io/<event>/` (repo `komunitasfilmkupang/komunitasfilmkupang.github.io`, lokal di `../kfk-web.nosync`). Terbitkan dari sini: `./terbitkan.sh bakatumu`, lalu commit + push di folder situs.
