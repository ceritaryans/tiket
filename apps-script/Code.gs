/**
 * Ticketing QR KFK — backend Google Apps Script (demo cut, beta).
 *
 * Cara pakai: Sheet kosong → Extensions → Apps Script → tempel file ini → Save
 * → jalankan setup() sekali (atau menu "Ticketing → Setup") → Deploy sebagai Web app.
 *
 * Script ini terikat ke Sheet (container-bound), jadi TIDAK butuh ID Sheet.
 * PIN petugas dibuat acak oleh setup() dan hanya disimpan di tab PENGATURAN — tidak pernah di repo.
 */

var TZ = 'Asia/Makassar';
var TAB = {
  PENGATURAN: 'PENGATURAN', SESI: 'SESI', PESERTA: 'PESERTA', SCAN: 'SCAN', ARSIP: 'ARSIP_UJI',
  FORM: 'FORM', RINGKASAN: 'RINGKASAN', KEHADIRAN: 'KEHADIRAN', PER_SESI: 'PER_SESI',
  PERBANDINGAN: 'PERBANDINGAN', GFORM: 'GFORM'
};
var URUTAN_TAB = ['RINGKASAN', 'PERBANDINGAN', 'KEHADIRAN', 'PER_SESI', 'PESERTA', 'SCAN', 'GFORM', 'SESI', 'FORM', 'PENGATURAN', 'ARSIP_UJI'];
var KOLOM = {
  PENGATURAN: ['kunci', 'nilai', 'keterangan'],
  FORM: ['kunci', 'label', 'tipe', 'wajib', 'pilihan', 'aktif', 'catatan'],
  SESI: ['kode', 'nama', 'tanggal', 'jam_mulai', 'jam_selesai', 'kuota'],
  PESERTA: ['id', 'token', 'nama', 'nama_normal', 'wa_normal', 'wa_masked', 'waktu_daftar', 'cara_daftar', 'persetujuan', 'mode'],
  SCAN: ['waktu', 'scan_id', 'token', 'id_peserta', 'nama', 'sesi_dipilih', 'sesi_menurut_jadwal', 'cocok', 'status', 'perangkat', 'mode', 'jalur', 'durasi_ms', 'jeda_ms'],
  ARSIP: ['waktu_arsip', 'tab_asal', 'kolom_1', 'kolom_2', 'kolom_3', 'kolom_4', 'kolom_5', 'kolom_6', 'kolom_7', 'kolom_8', 'kolom_9', 'kolom_10', 'kolom_11']
};
var ALFABET_TOKEN = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789'; // tanpa 0/O/1/I/L

// Link uji (ceritaryans.github.io/tiket) mengirim uji:true → data SELALU bertanda UJI, walau Sheet sudah LIVE.
// Diset per permintaan di doPost; menu & trigger tidak terpengaruh (null).
var MODE_PAKSA = null;
function modeAktif_(p) { return MODE_PAKSA || (p && p.MODE) || 'UJI'; }

/* ===================== MENU ===================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Ticketing')
    .addItem('Setup (buat/lengkapi tab)', 'setup')
    .addItem('Isi data contoh', 'isiDataContoh')
    .addItem('Reset sandbox (pindah data UJI ke ARSIP_UJI)', 'resetSandbox')
    .addSeparator()
    .addItem('Impor dari GForm (tab GFORM → PESERTA)', 'imporGform')
    .addItem('Impor GForm otomatis: NYALAKAN (tiap 30 menit sampai GForm tutup)', 'nyalakanImporOtomatis')
    .addItem('Impor GForm otomatis: MATIKAN', 'matikanImporOtomatis')
    .addItem('Perbarui laporan (RINGKASAN, PERBANDINGAN, KEHADIRAN, PER_SESI)', 'perbaruiLaporan')
    .addItem('Buat laporan untuk pihak luar (sponsor, tanpa data pribadi)', 'buatLaporanLuar')
    .addItem('Ekspor data mentah peserta (INTERNAL, ada data pribadi)', 'eksporDataMentah')
    .addItem('Lihat PIN petugas', 'lihatPin')
    .addSeparator()
    .addItem('Mulai LIVE (sekali, sebelum link disebar)', 'mulaiLive')
    .addItem('Darurat: kembali ke mode UJI', 'kembaliUji')
    .addSeparator()
    .addItem('Hapus data pribadi SEKARANG (anonimkan, tidak bisa dibatalkan)', 'hapusDataPribadiSekarang')
    .addToUi();
}

/* ===================== SETUP ===================== */

function setup() {
  var ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);

  var pengaturan = siapkanTab_(ss, TAB.PENGATURAN, KOLOM.PENGATURAN);
  pengaturan.getRange('B:B').setNumberFormat('@'); // PIN tetap teks (nol di depan aman)
  var awal = [
    ['NAMA_EVENT', '[NAMA EVENT]', 'Placeholder — ganti setelah nama resmi pasti'],
    ['VENUE', '[VENUE]', 'Placeholder'],
    ['PIN_PETUGAS', pinAcak_(), 'Dibuat acak oleh setup(). Bagikan hanya ke petugas scan.'],
    ['BUKA_PINTU_MENIT', '30', 'Saran sesi berpindah sekian menit sebelum jam mulai'],
    ['KUOTA_TOTAL', '', 'Kosong = tanpa batas (belum dipakai di demo)'],
    ['MODE', 'UJI', 'UJI = sandbox. LIVE belum diaktifkan di demo cut.'],
    ['TEKS_PERSETUJUAN', 'Data dipakai KFK untuk pendataan penonton [NAMA EVENT].', 'Draf'],
    ['KOLOM_TAMBAHAN', '', 'Disiapkan, belum dipakai'],
    ['GFORM_TUTUP', '', 'Jam GForm ditutup (WITA, contoh 2026-12-10 23:59). Diisi lewat menu Impor GForm otomatis.'],
    ['GFORM_OTOMATIS', 'MATI', 'Status impor otomatis (diisi script, jangan diketik)'],
    ['GFORM_IMPOR_TERAKHIR', '', 'Hasil impor otomatis terakhir (diisi script)']
  ].concat(PENGATURAN_BARU);
  var ada = bacaPengaturan_();
  var tambah = awal.filter(function (r) { return !(r[0] in ada); });
  if (tambah.length) {
    pengaturan.getRange(pengaturan.getLastRow() + 1, 1, tambah.length, 3).setValues(tambah);
  }
  pengaturan.autoResizeColumns(1, 3);

  var sesi = siapkanTab_(ss, TAB.SESI, KOLOM.SESI);
  sesi.getRange('A:F').setNumberFormat('@');
  if (sesi.getLastRow() < 2) {
    sesi.getRange(2, 1, 4, 6).setValues([
      ['H1-S1', '[Hari 1 · Sesi 1]', '2026-12-11', '09:00', '11:30', ''],
      ['H1-S2', '[Hari 1 · Sesi 2]', '2026-12-11', '13:00', '15:30', ''],
      ['H2-S1', '[Hari 2 · Sesi 1]', '2026-12-12', '09:00', '11:30', ''],
      ['H2-SD', '[Screening & Diskusi]', '2026-12-12', '15:00', '18:00', '']
    ]);
    sesi.getRange('A1').setNote('Placeholder: jumlah & jam sesi belum ada data. Format tanggal YYYY-MM-DD, jam HH:MM (WITA).');
  }
  sesi.autoResizeColumns(1, 6);

  var peserta = siapkanTab_(ss, TAB.PESERTA, KOLOM.PESERTA);
  peserta.getRange('A:F').setNumberFormat('@');
  peserta.getRange('G:G').setNumberFormat('yyyy-mm-dd hh:mm:ss');

  var scan = siapkanTab_(ss, TAB.SCAN, KOLOM.SCAN);
  scan.getRange('B:L').setNumberFormat('@');
  scan.getRange('M:N').setNumberFormat('0');
  scan.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');

  var arsip = siapkanTab_(ss, TAB.ARSIP, KOLOM.ARSIP);
  arsip.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');

  // Tab FORM: kolom tambahan form daftar (email, komunitas, dll.) — diatur dari Sheet, tanpa ubah kode.
  var form = siapkanTab_(ss, TAB.FORM, KOLOM.FORM);
  form.getRange('A:G').setNumberFormat('@');
  if (form.getLastRow() < 2) {
    form.getRange(2, 1, 5, 7).setValues([
      ['email', 'Email', 'email', 'T', '', 'T', 'Contoh. Ubah aktif → Y untuk menampilkan.'],
      ['komunitas', 'Asal komunitas / instansi', 'teks', 'T', '', 'T', ''],
      ['domisili', 'Domisili', 'pilihan', 'T', 'Kota Kupang, Kabupaten Kupang, Luar Kupang', 'T', ''],
      ['umur', 'Rentang umur', 'pilihan', 'T', '< 18, 18–24, 25–34, 35+', 'T', ''],
      ['tahu_dari', 'Tahu acara ini dari', 'pilihan', 'T', 'Instagram, WhatsApp, Teman, Poster, Lainnya', 'T', '']
    ]);
    form.getRange('A1').setNote(
      'Kolom tambahan form daftar.\n' +
      '• aktif = Y → tampil di halaman daftar (langsung, tanpa deploy).\n' +
      '• wajib = Y → harus diisi.\n' +
      '• tipe: teks / email / angka / pilihan (isi kolom "pilihan", dipisah koma).\n' +
      '• kunci = nama kolom di tab PESERTA. Huruf kecil tanpa spasi; JANGAN diubah setelah ada pendaftar.\n' +
      '• Tambah baris baru untuk kolom baru. Kunci terlarang: nama, wa, dan nama kolom PESERTA bawaan.\n' +
      '• Kunci sebelum link daftar disebar: pendaftar lama tidak punya data kolom baru.');
  }
  var dv = SpreadsheetApp.newDataValidation();
  form.getRange('C2:C100').setDataValidation(dv.requireValueInList(['teks', 'email', 'angka', 'pilihan'], true).build());
  form.getRange('D2:D100').setDataValidation(dv.requireValueInList(['Y', 'T'], true).build());
  form.getRange('F2:F100').setDataValidation(dv.requireValueInList(['Y', 'T'], true).build());
  form.autoResizeColumns(1, 7);

  // Tab GFORM: tempat data respons Google Form (IMPORTRANGE atau tempel). Tidak pernah ditimpa setup.
  if (!ss.getSheetByName(TAB.GFORM)) {
    var gf = ss.insertSheet(TAB.GFORM);
    gf.getRange('A1').setNote(
      'Data respons Google Form untuk diimpor ke PESERTA.\n' +
      'Cara 1 (disarankan, ikut update): ketik di A1 =IMPORTRANGE("link Sheet respons GForm";"Form Responses 1!A:Z") lalu klik Allow access.\n' +
      'Cara 2: buka Sheet respons GForm → pilih semua → copy → tempel di A1 sini.\n' +
      'Baris 1 = judul kolom asli GForm. Lalu menu Ticketing → Impor dari GForm (boleh diulang; hanya baris baru yang ditambah).\n' +
      'Kolom dikenali otomatis dari judulnya. Kalau salah tebak: isi PENGATURAN → GFORM_KOLOM_NAMA / GFORM_KOLOM_WA / GFORM_KOLOM_WAKTU dengan judul kolom yang benar.');
  }

  perbaikiMojibake_();

  // Hapus tab bawaan kosong (Sheet1 / Lembar1)
  var milikKita = Object.keys(TAB).map(function (k) { return TAB[k]; });
  ss.getSheets().forEach(function (sh) {
    if (milikKita.indexOf(sh.getName()) < 0 && sh.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sh);
  });

  perbaruiLaporan_();
  pastikanTriggerRetensi_();
  URUTAN_TAB.forEach(function (n, i) {
    var sh = ss.getSheetByName(n);
    if (sh) { ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1); }
  });
  ss.setActiveSheet(ss.getSheetByName(TAB.RINGKASAN));

  var p = bacaPengaturan_();
  tampilkan_('Setup selesai ✅\n\nTab: ' + URUTAN_TAB.join(', ') + '.\nMODE: ' + p.MODE +
    '\nPIN petugas: ' + p.PIN_PETUGAS + '\n\nKalau Web App sudah pernah di-deploy: Manage deployments → Edit → New version.');
}

/** Perbaiki teks yang rusak karena kode pernah ditempel dengan encoding salah (UTF-8 terbaca MacRoman),
 *  mis. "¬∑" → "·". Hanya menyentuh tab yang diisi setup (SESI, FORM, PENGATURAN). Aman dijalankan berulang. */
function perbaikiMojibake_() {
  var ganti = [
    ['¬∑', '·'],              // ·
    ['‚Äì', '–'],        // –
    ['‚Äî', '—'],        // —
    ['‚Üí', '→'],        // →
    ['‚Ä¢', '•']         // •
  ];
  [TAB.SESI, TAB.FORM, TAB.PENGATURAN].forEach(function (n) {
    var sh = sheet_(n);
    if (!sh || sh.getLastRow() < 1) return;
    var rng = sh.getDataRange(), v = rng.getValues(), ubah = false;
    for (var i = 0; i < v.length; i++) for (var j = 0; j < v[i].length; j++) {
      if (typeof v[i][j] !== 'string') continue;
      var s = v[i][j];
      ganti.forEach(function (g) { s = s.split(g[0]).join(g[1]); });
      if (s !== v[i][j]) { v[i][j] = s; ubah = true; }
    }
    if (ubah) rng.setValues(v);
    var catatan = sh.getRange('A1').getNote();
    if (catatan) { var c = catatan; ganti.forEach(function (g) { c = c.split(g[0]).join(g[1]); }); if (c !== catatan) sh.getRange('A1').setNote(c); }
  });
}

function siapkanTab_(ss, nama, kolom) {
  var sh = ss.getSheetByName(nama) || ss.insertSheet(nama);
  sh.getRange(1, 1, 1, kolom.length).setValues([kolom])
    .setFontWeight('bold').setBackground('#1f2937').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  return sh;
}

function pinAcak_() {
  var s = '';
  for (var i = 0; i < 6; i++) s += Math.floor(Math.random() * 10);
  return s;
}

function lihatPin() {
  tampilkan_('PIN petugas: ' + bacaPengaturan_().PIN_PETUGAS + '\n(ubah di tab PENGATURAN bila perlu)');
}

function tampilkan_(pesan) {
  try { SpreadsheetApp.getUi().alert(pesan); } catch (e) { Logger.log(pesan); }
}

/* ===================== HELPER DATA ===================== */

function sheet_(nama) { return SpreadsheetApp.getActive().getSheetByName(nama); }

function bacaPengaturan_() {
  var sh = sheet_(TAB.PENGATURAN), hasil = {};
  if (!sh || sh.getLastRow() < 2) return hasil;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(function (r) {
    if (r[0]) hasil[String(r[0]).trim()] = String(r[1]).trim();
  });
  return hasil;
}

function bacaSesi_() {
  var sh = sheet_(TAB.SESI);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getDisplayValues()
    .filter(function (r) { return r[0]; })
    .map(function (r) {
      return { kode: r[0].trim(), nama: r[1].trim(), tanggal: r[2].trim(), jam_mulai: r[3].trim(), jam_selesai: r[4].trim() };
    });
}

function waktuSesi_(s) { return new Date(s.tanggal + 'T' + s.jam_mulai + ':00+08:00').getTime(); }

/** Sesi menurut jadwal: berlaku dari (jam_mulai − BUKA_PINTU_MENIT) sampai jendela sesi berikutnya dibuka.
 *  Sebelum sesi pertama → sesi pertama; sesudah sesi terakhir → sesi terakhir. (Sama dengan logika di scan.html.) */
function sesiMenurutJadwal_(daftarSesi, bukaMenit, now) {
  var urut = daftarSesi.filter(function (s) { return !isNaN(waktuSesi_(s)); })
    .sort(function (a, b) { return waktuSesi_(a) - waktuSesi_(b); });
  if (!urut.length) return '';
  // Utamakan sesi HARI INI (mis. hari 2 jam 17.00 → sesi pertama hari 2, bukan sesi terakhir hari 1)
  var hariIni = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
  var hari = urut.filter(function (s) { return s.tanggal === hariIni; });
  if (hari.length) urut = hari;
  var pilih = urut[0].kode, t = now.getTime();
  urut.forEach(function (s) { if (t >= waktuSesi_(s) - bukaMenit * 60000) pilih = s.kode; });
  return pilih;
}

function normalWa_(s) {
  var d = String(s || '').replace(/\D/g, '');
  if (d.indexOf('0') === 0) d = '62' + d.slice(1);
  else if (d.indexOf('8') === 0) d = '62' + d;
  return (d.length >= 10 && d.length <= 15) ? d : '';
}

function maskWa_(wa) {
  if (!wa) return '-'; // daftar oleh petugas tanpa nomor WA
  var lokal = wa.indexOf('62') === 0 ? '0' + wa.slice(2) : wa;
  return lokal.slice(0, 4) + '****' + lokal.slice(-4);
}

function maskEmail_(e) {
  var m = String(e || '').match(/^([^@]{0,2})[^@]*(@.+)$/);
  return m ? m[1] + '***' + m[2] : '';
}

function rapikanNama_(s) {
  var n = String(s || '').replace(/\s+/g, ' ').trim().replace(/^[=+\-@\s]+/, '').slice(0, 80); // buang awalan formula
  return n.toLowerCase().replace(/(^|\s)(\S)/g, function (m, a, b) { return a + b.toUpperCase(); });
}

function namaNormal_(s) {
  return String(s || '').toLowerCase().replace(/[^\p{L}\p{N} ]/gu, '').replace(/\s+/g, ' ').trim();
}

function tokenAcak_() {
  var t = 'KFK-';
  for (var i = 0; i < 6; i++) t += ALFABET_TOKEN.charAt(Math.floor(Math.random() * ALFABET_TOKEN.length));
  return t;
}

function denganKunci_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: false, kode: 'SIBUK', pesan: 'Server sibuk, coba lagi.' };
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ===================== WEB APP ===================== */

function doGet() {
  return json_({ ok: true, layanan: 'tiket KFK', pesan: 'Gunakan POST.' });
}

function doPost(e) {
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    MODE_PAKSA = req.uji === true ? 'UJI' : null;
    var aksi = req.aksi;
    if (aksi === 'info') return json_(info_());
    if (aksi === 'daftar') return json_(daftar_(req));
    if (aksi === 'cekpin') return json_(cekPin_(req.pin));
    if (aksi === 'scan') return json_(scan_(req));
    if (aksi === 'cari') return json_(cari_(req));
    if (aksi === 'daftarpetugas') return json_(daftarPetugas_(req));
    return json_({ ok: false, pesan: 'Aksi tidak dikenal.' });
  } catch (err) {
    Logger.log(err && err.stack);
    return json_({ ok: false, pesan: 'Error server: ' + (err && err.message) });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function info_() {
  var p = bacaPengaturan_();
  return {
    ok: true,
    nama_event: p.NAMA_EVENT || '',
    tagline: p.TAGLINE || '',
    mode: modeAktif_(p),
    teks_persetujuan: p.TEKS_PERSETUJUAN || '',
    buka_pintu_menit: Number(p.BUKA_PINTU_MENIT) || 30,
    sesi: bacaSesi_(),
    form: bacaForm_().map(function (f) {
      return { kunci: f.kunci, label: f.label, tipe: f.tipe, wajib: f.wajib, pilihan: f.pilihan };
    })
  };
}

/* ---------- KOLOM TAMBAHAN (tab FORM) ---------- */

var KOLOM_DURASI_ISI = 'durasi_isi_ms'; // lama isi form daftar (dari isian pertama sampai kirim), diukur di HP peserta
var KUNCI_TERLARANG = ['nama', 'wa', KOLOM_DURASI_ISI].concat(KOLOM.PESERTA);

/** Penghitung kecil di DocumentProperties (mis. percobaan daftar dobel). */
function tambahHitung_(k) {
  try { var pr = PropertiesService.getDocumentProperties(); pr.setProperty(k, String(Number(pr.getProperty(k) || 0) + 1)); } catch (e) {}
}

/** Kolom form yang aktif (aktif = Y) dari tab FORM. */
function bacaForm_() {
  var sh = sheet_(TAB.FORM);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getDisplayValues()
    .map(function (r) {
      return {
        kunci: String(r[0]).trim().toLowerCase().replace(/[^a-z0-9_]/g, '_').slice(0, 30),
        label: String(r[1]).trim() || String(r[0]).trim(),
        tipe: ['teks', 'email', 'angka', 'pilihan'].indexOf(String(r[2]).trim()) >= 0 ? String(r[2]).trim() : 'teks',
        wajib: String(r[3]).trim().toUpperCase() === 'Y',
        pilihan: String(r[4]).split(',').map(function (x) { return x.trim(); }).filter(String),
        aktif: String(r[5]).trim().toUpperCase() === 'Y'
      };
    })
    .filter(function (f) { return f.aktif && f.kunci && KUNCI_TERLARANG.indexOf(f.kunci) < 0; });
}

/** Validasi isian kolom tambahan. Hasil: {ok, nilai:{kunci:isi}} atau {ok:false, pesan}. */
function validasiTambahan_(masukan, form) {
  masukan = (masukan && typeof masukan === 'object') ? masukan : {};
  var nilai = {};
  for (var i = 0; i < form.length; i++) {
    var f = form[i], v = String(masukan[f.kunci] == null ? '' : masukan[f.kunci]).replace(/\s+/g, ' ').trim().slice(0, 100);
    if (!v) { if (f.wajib) return { ok: false, pesan: f.label + ' wajib diisi.' }; nilai[f.kunci] = ''; continue; }
    if (f.tipe === 'email' && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v)) return { ok: false, pesan: f.label + ' tidak valid.' };
    if (f.tipe === 'angka' && !/^\d{1,9}$/.test(v)) return { ok: false, pesan: f.label + ' harus angka.' };
    if (f.tipe === 'pilihan' && f.pilihan.length && f.pilihan.indexOf(v) < 0) return { ok: false, pesan: 'Pilihan ' + f.label + ' tidak dikenal.' };
    nilai[f.kunci] = f.tipe === 'email' ? v.toLowerCase() : v;
  }
  return { ok: true, nilai: nilai };
}

/** Pastikan tab PESERTA punya kolom untuk tiap kunci; kembalikan daftar judul kolom terbaru. */
function pastikanKolomPeserta_(kunciList) {
  var sh = sheet_(TAB.PESERTA);
  var judul = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), KOLOM.PESERTA.length)).getValues()[0].map(String);
  kunciList.forEach(function (k) {
    if (judul.indexOf(k) >= 0) return;
    var c = judul.length + 1;
    if (c > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), c - sh.getMaxColumns());
    sh.getRange(1, c).setValue(k).setFontWeight('bold').setBackground('#374151').setFontColor('#ffffff');
    sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat(k === KOLOM_DURASI_ISI ? '0' : '@');
    judul.push(k);
  });
  return judul;
}

/** Cegah formula injection: teks yang diawali = + - @ disimpan sebagai teks. */
function aman_(v) { v = String(v == null ? '' : v); return /^[=+\-@]/.test(v) ? "'" + v : v; }

function huruf_(n) {
  var s = '';
  while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

/* ---------- PIN ---------- */

function cekPin_(pin) {
  var cache = CacheService.getScriptCache();
  var gagal = Number(cache.get('pin_gagal') || 0);
  if (gagal >= 20) return { ok: false, kode: 'PIN_TERKUNCI', pesan: 'Terlalu banyak PIN salah. Tunggu 10 menit.' };
  var benar = bacaPengaturan_().PIN_PETUGAS;
  if (benar && String(pin || '').trim() === benar) return { ok: true };
  cache.put('pin_gagal', String(gagal + 1), 600);
  return { ok: false, kode: 'PIN_SALAH', pesan: 'PIN salah.' };
}

/* ---------- DAFTAR ---------- */

function daftar_(req) {
  var nama = rapikanNama_(req.nama);
  var wa = normalWa_(req.wa);
  if (!nama) return { ok: false, pesan: 'Nama wajib diisi.' };
  if (!wa) return { ok: false, pesan: 'Nomor WA tidak valid (10–15 digit, contoh 0812xxxxxxx).' };
  if (req.setuju !== true) return { ok: false, pesan: 'Centang persetujuan dulu.' };
  var tambahan = validasiTambahan_(req.tambahan, bacaForm_());
  if (!tambahan.ok) return tambahan;

  // Rate-limit ringan (40 per nomor WA / 10 menit: cukup untuk rombongan sekolah)
  var cache = CacheService.getScriptCache();
  var kWa = 'rl_wa_' + wa, kAll = 'rl_all';
  var nWa = Number(cache.get(kWa) || 0), nAll = Number(cache.get(kAll) || 0);
  if (nWa >= 40 || nAll >= 120) return { ok: false, pesan: 'Terlalu banyak percobaan. Coba lagi beberapa menit lagi.' };
  cache.put(kWa, String(nWa + 1), 600);
  cache.put(kAll, String(nAll + 1), 60);

  var durasi = angkaUkur_(req.durasi_isi_ms, 3600000);
  return denganKunci_(function () { return simpanPeserta_(nama, wa, null, tambahan.nilai, durasi); });
}

/** Angka ukur dari klien (ms): bilangan bulat 0 < x ≤ maks, selain itu ''. */
function angkaUkur_(v, maks) {
  var n = Number(v);
  return (isFinite(n) && n > 0 && n <= maks) ? Math.round(n) : '';
}

function simpanPeserta_(nama, wa, caraPaksa, tambahan, durasiIsi) {
  tambahan = tambahan || {};
  var p = bacaPengaturan_();
  var mode = modeAktif_(p);
  var sh = sheet_(TAB.PESERTA);
  var nn = namaNormal_(nama);
  var data = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, KOLOM.PESERTA.length).getValues() : [];

  for (var i = 0; i < data.length; i++) {
    var r = data[i];
    if (String(r[4]) === wa && String(r[3]) === nn && String(r[9]) === mode) {
      tambahHitung_('dobel_' + mode);
      return { ok: true, baru: false, token: r[1], nama: r[2], nama_event: p.NAMA_EVENT, mode: mode };
    }
  }

  var token, terpakai = {};
  data.forEach(function (r) { terpakai[r[1]] = true; });
  do { token = tokenAcak_(); } while (terpakai[token]);

  var now = new Date();
  var hariIni = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
  var hariEvent = bacaSesi_().map(function (s) { return s.tanggal; });
  var cara = caraPaksa || (hariEvent.indexOf(hariIni) >= 0 ? 'di tempat' : 'pra-acara');
  var id = 'P' + ('0000' + (data.length + 1)).slice(-4);

  var kunciTambahan = Object.keys(tambahan);
  if (durasiIsi !== '' && durasiIsi != null) kunciTambahan.push(KOLOM_DURASI_ISI);
  var judul = kunciTambahan.length ? pastikanKolomPeserta_(kunciTambahan) : KOLOM.PESERTA;
  var baris = [id, token, aman_(nama), nn, wa, maskWa_(wa), now, cara, 'Y', mode];
  kunciTambahan.forEach(function (k) {
    var c = judul.indexOf(k);
    while (baris.length < c) baris.push('');
    baris[c] = k === KOLOM_DURASI_ISI ? durasiIsi : aman_(tambahan[k]);
  });
  sh.appendRow(baris);
  sh.getRange(sh.getLastRow(), 7).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  return { ok: true, baru: true, token: token, nama: nama, nama_event: p.NAMA_EVENT, mode: mode };
}

/* ---------- SCAN ---------- */

function scan_(req) {
  var pin = cekPin_(req.pin);
  if (!pin.ok) return pin;

  var m = String(req.token || '').toUpperCase().match(/KFK-[A-Z0-9]{6}/);
  var token = m ? m[0] : String(req.token || '').toUpperCase().slice(0, 40);
  var scanId = String(req.scan_id || '').slice(0, 64);
  var cache = CacheService.getScriptCache();
  if (scanId) {
    var lama = cache.get('sid_' + scanId);
    if (lama) return JSON.parse(lama); // idempoten: scan_id yang sama → jawaban yang sama
  }

  var hasil = denganKunci_(function () {
    return catatScan_(token, String(req.sesi || ''), scanId, String(req.perangkat || '').slice(0, 40), new Date(), req.manual === true, ukurDari_(req));
  });
  if (hasil.ok && scanId) cache.put('sid_' + scanId, JSON.stringify(hasil), 21600);
  return hasil;
}

/** Data ukur efisiensi dari scanner: jalur check-in, lama layanan (ketik pertama → kirim), jeda dari hasil sebelumnya. */
function ukurDari_(req, jalurPaksa) {
  var jalur = jalurPaksa || String(req.jalur || '');
  if (['kamera', 'ketik', 'cari', 'daftar'].indexOf(jalur) < 0) jalur = req.manual === true ? 'cari' : 'kamera';
  return { jalur: jalur, durasi_ms: angkaUkur_(req.durasi_ms, 600000), jeda_ms: angkaUkur_(req.jeda_ms, 86400000) };
}

/* ---------- CARI MANUAL (petugas) ---------- */

/** Satu kotak cari: angka → digit akhir WA (min 3); teks → nama ATAU email (min 3 huruf, tanpa perlu "@").
 *  Maks 6 hasil, diurutkan: email persis / diawali kata kunci dulu, lalu nama diawali, lalu sisanya. WA & email tersamar. */
function cari_(req) {
  var pin = cekPin_(req.pin);
  if (!pin.ok) return pin;
  var q = String(req.q || '').trim();
  var digit = q.replace(/\D/g, '');
  var pakaiWa = /^[\d\s+\-]+$/.test(q) && digit.length >= 3;
  var qn = namaNormal_(q), qe = q.toLowerCase().replace(/\s+/g, '');
  if (!pakaiWa && qe.length < 3) return { ok: false, pesan: 'Ketik minimal 3 huruf (nama / email) atau 3–4 angka terakhir WA.' };

  var mode = modeAktif_(bacaPengaturan_()), sesi = String(req.sesi || '');
  var shP = sheet_(TAB.PESERTA), cocok = [];
  if (shP.getLastRow() < 2) return { ok: true, hasil: [] };
  var judulP = shP.getRange(1, 1, 1, shP.getLastColumn()).getValues()[0].map(String);
  var kE = judulP.indexOf('email');
  var dp = shP.getRange(2, 1, shP.getLastRow() - 1, Math.max(KOLOM.PESERTA.length, kE + 1)).getValues();
  for (var i = 0; i < dp.length; i++) {
    var r = dp[i];
    if (String(r[9]) !== mode) continue;
    var em = kE >= 0 ? String(r[kE]).toLowerCase().trim() : '', nn = String(r[3]), skor = -1;
    if (pakaiWa) {
      if (String(r[4]).slice(-digit.length) === digit) skor = 0;
    } else {
      if (em && em === qe) skor = 0;
      else if (em && em.indexOf(qe) === 0) skor = 1;
      else if (qn && nn.indexOf(qn) === 0) skor = 2;
      else if (qn && (' ' + nn).indexOf(' ' + qn) >= 0) skor = 3;
      else if (em && em.indexOf(qe) >= 0) skor = 4;
      else if (qn && qn.length >= 3 && nn.indexOf(qn) >= 0) skor = 5;
    }
    if (skor >= 0) cocok.push({ skor: skor, token: r[1], nama: r[2], wa_masked: r[5], email_masked: maskEmail_(em), cara: String(r[7]) });
  }
  cocok.sort(function (a, b) { return a.skor - b.skor; });
  var hasil = cocok.slice(0, 6).map(function (h) { delete h.skor; return h; });
  // Tandai yang sudah masuk di sesi ini
  var shS = sheet_(TAB.SCAN);
  if (hasil.length && shS.getLastRow() > 1) {
    var ds = shS.getRange(2, 1, shS.getLastRow() - 1, KOLOM.SCAN.length).getValues();
    hasil.forEach(function (h) {
      h.sudah = ds.some(function (r) { return r[2] === h.token && r[5] === sesi && statusHadir_(r[8]) && String(r[10]) === mode; });
    });
  }
  return { ok: true, hasil: hasil };
}

/* ---------- DAFTAR OLEH PETUGAS (peserta tanpa HP/kuota) → langsung check-in 🔵 ---------- */

function daftarPetugas_(req) {
  var pin = cekPin_(req.pin);
  if (!pin.ok) return pin;
  var nama = rapikanNama_(req.nama);
  if (!nama) return { ok: false, pesan: 'Nama wajib diisi.' };
  var waMentah = String(req.wa || '').trim(), wa = '';
  if (waMentah) { wa = normalWa_(waMentah); if (!wa) return { ok: false, pesan: 'Nomor WA tidak valid (kosongkan kalau tidak ada).' }; }
  var scanId = String(req.scan_id || '').slice(0, 64);
  var cache = CacheService.getScriptCache();
  if (scanId) { var lama = cache.get('sid_' + scanId); if (lama) return JSON.parse(lama); }

  var hasil = denganKunci_(function () {
    // petugas-gform = mengaku sudah daftar GForm tapi tidak ketemu di Cari (data perbandingan)
    var d = simpanPeserta_(nama, wa, req.gform_tidak_ketemu === true ? 'petugas-gform' : 'petugas', {});
    if (!d.ok) return d;
    var s = catatScan_(d.token, String(req.sesi || ''), scanId, String(req.perangkat || '').slice(0, 40), new Date(), true, ukurDari_(req, 'daftar'));
    s.baru = d.baru;
    return s;
  });
  if (hasil.ok && scanId) cache.put('sid_' + scanId, JSON.stringify(hasil), 21600);
  return hasil;
}

function catatScan_(token, sesiDipilih, scanId, perangkat, now, manual, ukur) {
  ukur = ukur || { jalur: manual ? 'cari' : 'kamera', durasi_ms: '', jeda_ms: '' };
  var p = bacaPengaturan_();
  var mode = modeAktif_(p);
  var daftarSesi = bacaSesi_();
  var sesiValid = daftarSesi.some(function (s) { return s.kode === sesiDipilih; });
  if (!sesiValid) return { ok: false, pesan: 'Sesi "' + sesiDipilih + '" tidak ada di tab SESI.' };
  var sesiJadwal = sesiMenurutJadwal_(daftarSesi, Number(p.BUKA_PINTU_MENIT) || 30, now);

  var shP = sheet_(TAB.PESERTA), peserta = null;
  if (shP.getLastRow() > 1) {
    var dp = shP.getRange(2, 1, shP.getLastRow() - 1, KOLOM.PESERTA.length).getValues();
    for (var i = 0; i < dp.length; i++) {
      if (dp[i][1] === token && String(dp[i][9]) === mode) { peserta = { id: dp[i][0], nama: dp[i][2] }; break; }
    }
  }

  // 1× scan per hari: check-in tercatat di sesi terpilih + semua sesi SESUDAHNYA di hari yang sama.
  // Pada hari itu sendiri, sesi yang sudah selesai saat check-in tidak ikut (datang telat → hanya sesi yang masih diikuti).
  var ikut = sesiIkut_(daftarSesi, sesiDipilih, now);
  var sesiUtama = ikut[0];

  var shS = sheet_(TAB.SCAN), status, pertama = null, sudahAda = {};
  var ds = shS.getLastRow() > 1 ? shS.getRange(2, 1, shS.getLastRow() - 1, KOLOM.SCAN.length).getValues() : [];
  if (!peserta) {
    status = 'TIDAK DIKENAL';
  } else {
    status = manual ? 'MANUAL' : 'MASUK'; // MANUAL = check-in lewat cari nama / daftar petugas (dihitung sebagai kedatangan)
    ds.forEach(function (r) {
      if (r[2] === token && statusHadir_(r[8]) && String(r[10]) === mode) {
        sudahAda[r[5]] = true;
        if (r[5] === sesiUtama && !pertama) pertama = Utilities.formatDate(new Date(r[0]), TZ, 'HH:mm');
      }
    });
    if (sudahAda[sesiUtama]) status = 'SUDAH MASUK';
  }

  var cocok = sesiUtama === sesiJadwal ? 'Y' : 'T';
  var nm = aman_(peserta ? peserta.nama : ''), tok = aman_(token), pr = aman_(perangkat), id = peserta ? peserta.id : '';
  var baris = [[now, scanId, tok, id, nm, sesiUtama, sesiJadwal, cocok, status, pr, mode, ukur.jalur, ukur.durasi_ms, ukur.jeda_ms]];
  var tercatat = [sesiUtama];
  if (status === 'MASUK' || status === 'MANUAL') {
    ikut.slice(1).forEach(function (k) {
      if (sudahAda[k]) return;
      baris.push([now, scanId ? scanId + '+' + k : '', tok, id, nm, k, sesiJadwal, 'Y', 'OTOMATIS', pr, mode, 'otomatis', '', '']);
      tercatat.push(k);
    });
  }
  var awal = shS.getLastRow() + 1;
  shS.getRange(awal, 1, baris.length, baris[0].length).setValues(baris);
  shS.getRange(awal, 1, baris.length, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');

  var namaSesi = {};
  daftarSesi.forEach(function (x) { namaSesi[x.kode] = x.nama; });
  return {
    ok: true, status: status, token: token, nama: peserta ? peserta.nama : '',
    sesi: sesiUtama, sesi_jadwal: sesiJadwal, cocok: cocok, pertama_masuk: pertama, mode: mode,
    sesi_ikut: (status === 'MASUK' || status === 'MANUAL') ? tercatat.map(function (k) { return { kode: k, nama: namaSesi[k] || k }; }) : []
  };
}

/** Status yang dihitung sebagai hadir di sebuah sesi. OTOMATIS = ikut tercatat dari scan di sesi sebelumnya pada hari yang sama. */
function statusHadir_(st) { return st === 'MASUK' || st === 'MANUAL' || st === 'OTOMATIS'; }

function waktuSelesaiSesi_(s) { return new Date(s.tanggal + 'T' + s.jam_selesai + ':00+08:00').getTime(); }

/** Kode sesi yang tercatat untuk satu check-in: sesi terpilih + sesudahnya di hari yang sama;
 *  pada hari itu sendiri, buang sesi yang sudah selesai — kecuali semuanya sudah selesai (input slip belakangan). */
function sesiIkut_(daftarSesi, kodeDipilih, now) {
  var pilih = null;
  daftarSesi.forEach(function (s) { if (s.kode === kodeDipilih) pilih = s; });
  if (!pilih) return [kodeDipilih];
  var hari = daftarSesi.filter(function (s) { return s.tanggal === pilih.tanggal; });
  hari.sort(function (a, b) { return (waktuSesi_(a) || 0) - (waktuSesi_(b) || 0); });
  var mulai = 0;
  for (var i = 0; i < hari.length; i++) if (hari[i].kode === kodeDipilih) mulai = i;
  var ikut = hari.slice(mulai);
  if (Utilities.formatDate(now, TZ, 'yyyy-MM-dd') === pilih.tanggal) {
    var belum = ikut.filter(function (s) { var t = waktuSelesaiSesi_(s); return isNaN(t) || t > now.getTime(); });
    if (belum.length) ikut = belum; // semua sudah selesai (mis. input slip malam hari): pakai sesi terpilih + sesudahnya
  }
  return ikut.map(function (s) { return s.kode; });
}

/* ===================== IMPOR GFORM ===================== */
// Pendaftar lewat Google Form (link yang sudah beredar) diimpor ke PESERTA dengan cara_daftar = "gform".
// Mereka TIDAK dikirimi QR: di pintu dicari lewat "Cari manual" → 🔵. Jadi ada data pembanding GForm vs QR.

var POLA_GFORM = {
  waktu: /timestamp|stempel waktu|cap waktu|tanda waktu|waktu pengisian/,
  email: /e-?mail|surel/,
  nama: /nama/,
  bukanNama: /komunitas|instansi|kampus|sekolah|lembaga|organisasi|universitas|asal|afiliasi|panggilan|ig|instagram/,
  wa: /whats\s*app|\bwa\b|no\.?\s*hp|nomor|telepon|telp|ponsel|handphone|\bhp\b|phone/,
  setuju: /persetujuan|consent|menyetujui/
};
var POLA_FORM_GFORM = {
  afiliasi_jenis: /datang sebagai|kategori|kalangan|jenis peserta/,
  afiliasi: /komunitas|instansi|kampus|sekolah|lembaga|organisasi|universitas|afiliasi|asal/,
  umur: /umur|usia/,
  tahu_dari: /tahu|sumber info|dari mana/,
  domisili: /domisili|tinggal/,
  jenis_kelamin: /kelamin|gender/
};

/** Tebak kolom GForm dari judulnya. Hasil: {waktu, nama, wa, form:[{kunci,label,idx}]} (idx -1 = tidak ketemu). */
function petaGform_(judul) {
  var p = bacaPengaturan_(), pakai = {};
  var low = judul.map(function (h) { return String(h).trim().toLowerCase(); });
  function cari(pola, kecuali) {
    for (var i = 0; i < low.length; i++) {
      if (!pakai[i] && low[i] && pola.test(low[i]) && !(kecuali && kecuali.test(low[i]))) return i;
    }
    return -1;
  }
  function ambil(kunciPengaturan, cariFn) {
    var o = String(p[kunciPengaturan] || '').trim().toLowerCase();
    var i = o ? low.indexOf(o) : cariFn();
    if (i >= 0) pakai[i] = true;
    return i;
  }
  var peta = { judul: judul };
  peta.waktu = ambil('GFORM_KOLOM_WAKTU', function () { return cari(POLA_GFORM.waktu); });
  var email = ambil('GFORM_KOLOM_EMAIL', function () { return cari(POLA_GFORM.email); });
  peta.nama = ambil('GFORM_KOLOM_NAMA', function () { return cari(POLA_GFORM.nama, POLA_GFORM.bukanNama); });
  peta.wa = ambil('GFORM_KOLOM_WA', function () { return cari(POLA_GFORM.wa); });
  peta.setuju = ambil('GFORM_KOLOM_SETUJU', function () { return cari(POLA_GFORM.setuju); });
  peta.form = bacaForm_().map(function (f) {
    if (f.kunci === 'email') return { kunci: f.kunci, label: f.label, idx: email };
    var lab = f.label.toLowerCase();
    var idx = ambil('GFORM_KOLOM_' + f.kunci.toUpperCase(), function () {
      var i = low.indexOf(f.kunci);
      if (i >= 0 && !pakai[i]) return i;
      for (var j = 0; j < low.length; j++) if (!pakai[j] && low[j] && (low[j].indexOf(lab) >= 0 || lab.indexOf(low[j]) >= 0)) return j;
      return POLA_FORM_GFORM[f.kunci] ? cari(POLA_FORM_GFORM[f.kunci]) : -1;
    });
    return { kunci: f.kunci, label: f.label, idx: idx, pilihan: f.pilihan };
  });
  // Kolom GForm lain (mis. lokasi, hari pemutaran, ikut diskusi) tetap disimpan: kolom "gf_<judul>" di PESERTA.
  var dipakai = {};
  peta.ekstra = [];
  // Email selalu disimpan di kolom "email" (dipakai Cari manual), walau kolom email di tab FORM tidak aktif.
  if (email >= 0 && !peta.form.some(function (f) { return f.kunci === 'email'; })) peta.ekstra.push({ kunci: 'email', label: 'email', idx: email, pilihan: [] });
  low.forEach(function (h, i) {
    if (pakai[i] || !h) return;
    var k = ('gf_' + h.replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '')).slice(0, 30).replace(/_+$/, '');
    while (dipakai[k] || KUNCI_TERLARANG.indexOf(k) >= 0) k = k.slice(0, 27) + '_' + i;
    dipakai[k] = true;
    peta.ekstra.push({ kunci: k, label: String(judul[i]).trim(), idx: i, pilihan: [] });
  });
  return peta;
}

/** Samakan jawaban pilihan GForm dengan pilihan di tab FORM (mis. "18-24" → "18–24", "15-17" → "< 18"). */
function samakanPilihan_(v, pilihan) {
  if (!v || !pilihan || !pilihan.length || pilihan.indexOf(v) >= 0) return v;
  var bersih = function (x) { return String(x).toLowerCase().replace(/[–—-]/g, '-').replace(/\s+/g, ''); };
  for (var i = 0; i < pilihan.length; i++) if (bersih(pilihan[i]) === bersih(v)) return pilihan[i];
  var m = String(v).match(/^\s*(\d+)\s*[–—-]\s*(\d+)\s*$/);
  if (m && Number(m[2]) < 18) for (var j = 0; j < pilihan.length; j++) if (/^<\s*18$/.test(pilihan[j].trim())) return pilihan[j];
  return v;
}

function teksPeta_(peta) {
  var j = function (i) { return i >= 0 ? '"' + peta.judul[i] + '"' : '— (tidak ketemu)'; };
  var baris = ['Nama ← ' + j(peta.nama), 'WA ← ' + j(peta.wa), 'Waktu daftar ← ' + j(peta.waktu)];
  peta.form.forEach(function (f) { baris.push(f.label + ' ← ' + j(f.idx)); });
  baris.push('Persetujuan ← ' + j(peta.setuju));
  if (peta.ekstra.length) baris.push('Disimpan apa adanya: ' + peta.ekstra.map(function (e) { return e.kunci; }).join(', '));
  return baris.join('\n');
}

/** Baca tab GFORM + tebak kolom. Hasil {ok, nilai, peta} atau {ok:false, pesan}. */
function siapkanImporGform_() {
  var sh = sheet_(TAB.GFORM);
  if (!sh) return { ok: false, pesan: 'Tab GFORM belum ada. Jalankan Ticketing → Setup dulu.' };
  SpreadsheetApp.flush();
  if (sh.getLastRow() < 2) return { ok: false, pesan: 'Tab GFORM masih kosong.\n\nIsi dulu dengan IMPORTRANGE atau tempel data respons GForm (lihat catatan di sel A1 tab GFORM).' };
  var nilai = sh.getDataRange().getValues();
  var a1 = String(nilai[0][0]);
  if (/^#|^loading/i.test(a1)) return { ok: false, pesan: 'IMPORTRANGE di tab GFORM belum siap (' + a1 + '). Buka tab GFORM, cek sel A1 (klik Allow access).' };
  var peta = petaGform_(nilai[0]);
  if (peta.nama < 0) {
    return { ok: false, pesan: 'Kolom NAMA tidak ketemu.\n\nJudul kolom di GFORM:\n' + nilai[0].join(' | ') +
      '\n\nIsi PENGATURAN → kunci GFORM_KOLOM_NAMA, nilai = judul kolom nama yang benar, lalu ulangi.' };
  }
  return { ok: true, nilai: nilai, peta: peta };
}

function imporGform() {
  var siap = siapkanImporGform_();
  if (!siap.ok) { tampilkan_(siap.pesan); return; }
  var nilai = siap.nilai, peta = siap.peta;
  var mode = bacaPengaturan_().MODE || 'UJI';
  var ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {}
  if (ui) {
    var jawab = ui.alert('Impor dari GForm',
      'Peta kolom (cek dulu):\n\n' + teksPeta_(peta) + '\n\nData masuk sebagai mode ' + mode + '.' +
      (mode === 'UJI' ? ' (Setelah Mulai LIVE, impor ulang — data UJI ikut diarsipkan.)' : '') +
      '\nBaris yang sudah pernah diimpor dilewati. Lanjut?', ui.ButtonSet.YES_NO);
    if (jawab !== ui.Button.YES) return;
  }
  var hasil = denganKunci_(function () { return imporGformTulis_(nilai.slice(1), peta, mode); });
  if (!hasil.ok) { tampilkan_(hasil.pesan); return; }
  perbaruiLaporan_();
  var st = hasil.stat;
  tampilkan_('Impor GForm selesai ✅\n\n' +
    'Respons di tab GFORM: ' + st.total + '\n' +
    'Baru ditambahkan: ' + st.baru + '\n' +
    'Sudah ada (impor sebelumnya): ' + st.sudah + '\n' +
    'Dobel di GForm (orang sama isi >1×): ' + st.dobel + '\n' +
    'Nama kosong (dilewati): ' + st.nama_kosong + '\n' +
    'WA kosong: ' + st.wa_kosong + ' · WA tidak valid: ' + st.wa_invalid + ' (tetap diimpor, dicari lewat nama)');
}

/* ---------- Impor otomatis (trigger waktu, tiap 30 menit sampai GFORM_TUTUP) ---------- */

/** "2026-12-10 23:59" (WITA) → milidetik, atau 0 kalau format salah. */
function waktuTutupGform_(teks) {
  var m = String(teks || '').trim().match(/^(\d{4}-\d{2}-\d{2})[ T](\d{1,2}):(\d{2})$/);
  if (!m) return 0;
  var t = new Date(m[1] + 'T' + ('0' + m[2]).slice(-2) + ':' + m[3] + ':00+08:00').getTime();
  return isNaN(t) ? 0 : t;
}

function hapusTriggerGform_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'imporGformOtomatis') ScriptApp.deleteTrigger(t);
  });
}

function nyalakanImporOtomatis() {
  var ui = SpreadsheetApp.getUi(), p = bacaPengaturan_();
  var siap = siapkanImporGform_();
  if (!siap.ok) { ui.alert('Impor otomatis belum bisa dinyalakan:\n\n' + siap.pesan); return; }
  var lama = p.GFORM_TUTUP ? '\n(Kosongkan untuk memakai yang tersimpan: ' + p.GFORM_TUTUP + ')' : '';
  var r = ui.prompt('Impor GForm otomatis',
    'Kapan GForm ditutup? Format WITA: 2026-12-10 23:59' + lama +
    '\n\nImpor jalan tiap 30 menit sampai jam ini, sekali lagi sesudahnya, lalu berhenti sendiri.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var teks = r.getResponseText().trim() || p.GFORM_TUTUP || '';
  var t = waktuTutupGform_(teks);
  if (!t) { ui.alert('Format waktu salah. Contoh: 2026-12-10 23:59'); return; }
  if (t <= Date.now()) { ui.alert('Waktu tutup ' + teks + ' sudah lewat.'); return; }
  hapusTriggerGform_();
  ScriptApp.newTrigger('imporGformOtomatis').timeBased().everyMinutes(30).create();
  setPengaturan_('GFORM_TUTUP', teks);
  setPengaturan_('GFORM_OTOMATIS', 'AKTIF — tiap 30 menit sampai ' + teks + ' WITA');
  imporGformOtomatis(); // langsung sekali sekarang
  ui.alert('Impor otomatis AKTIF ✅\n\nTiap 30 menit sampai ' + teks + ' WITA, lalu berhenti sendiri.\n\nImpor pertama: ' +
    bacaPengaturan_().GFORM_IMPOR_TERAKHIR + '\n\nStatus selalu terlihat di PENGATURAN → GFORM_OTOMATIS & GFORM_IMPOR_TERAKHIR.');
}

function matikanImporOtomatis() {
  hapusTriggerGform_();
  setPengaturan_('GFORM_OTOMATIS', 'MATI');
  tampilkan_('Impor otomatis dimatikan. Impor manual tetap bisa lewat menu Impor dari GForm.');
}

/** Dipanggil trigger tiap 30 menit (tanpa layar). Mencatat hasil di PENGATURAN → GFORM_IMPOR_TERAKHIR. */
function imporGformOtomatis() {
  var p = bacaPengaturan_(), now = new Date(), catatan;
  var siap = siapkanImporGform_();
  if (!siap.ok) {
    catatan = 'GAGAL: ' + siap.pesan.split('\n')[0];
  } else {
    var h = denganKunci_(function () { return imporGformTulis_(siap.nilai.slice(1), siap.peta, p.MODE || 'UJI'); });
    if (!h.ok) catatan = 'DILEWATI (server sibuk), dicoba lagi 30 menit lagi';
    else {
      catatan = '+' + h.stat.baru + ' baru · ' + h.stat.total + ' respons · mode ' + (p.MODE || 'UJI');
      try { perbandingan_(SpreadsheetApp.getActive(), 'RINGKASAN!$B$2'); } catch (e) {}
    }
  }
  setPengaturan_('GFORM_IMPOR_TERAKHIR', Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm') + ' · ' + catatan);
  pastikanTriggerRetensi_();
  var tutup = waktuTutupGform_(p.GFORM_TUTUP);
  if (tutup && now.getTime() >= tutup) { // impor ini = impor terakhir sesudah GForm tutup
    hapusTriggerGform_();
    setPengaturan_('GFORM_OTOMATIS', 'SELESAI — GForm tutup ' + p.GFORM_TUTUP + ', impor terakhir sudah jalan');
  }
}

/** Timestamp GForm → Date. Biasanya sudah Date; kalau teks ("11/30/2026 17:40:15" atau "30/11/2026 17:40:15") diurai, gagal → sekarang. */
function waktuGform_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return v;
  var m = String(v || '').trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (!m) return new Date();
  var a = Number(m[1]), b = Number(m[2]), bln = a, tgl = b; // default M/D/YYYY
  if (a > 12) { bln = b; tgl = a; }                      // jelas D/M/YYYY
  var z = function (n) { return ('0' + n).slice(-2); };
  var d = new Date(m[3] + '-' + z(bln) + '-' + z(tgl) + 'T' + z(m[4]) + ':' + m[5] + ':' + (m[6] || '00') + '+08:00');
  return isNaN(d.getTime()) ? new Date() : d;
}

function imporGformTulis_(baris, peta, mode) {
  var shP = sheet_(TAB.PESERTA);
  var petaForm = peta.form.filter(function (f) { return f.idx >= 0; }).concat(peta.ekstra);
  var judulP = pastikanKolomPeserta_(petaForm.map(function (f) { return f.kunci; }));
  var lebar = Math.max(judulP.length, KOLOM.PESERTA.length);
  var kE = judulP.indexOf('email');
  var data = shP.getLastRow() > 1 ? shP.getRange(2, 1, shP.getLastRow() - 1, Math.max(KOLOM.PESERTA.length, kE + 1)).getValues() : [];
  // Kunci dobel: WA + nama. Tanpa WA (di GForm WA opsional): email + nama, supaya dua orang senama tanpa WA tidak tergabung.
  var kunciOrang = function (wa, email, nn, m) { return (wa ? wa : 'e:' + String(email || '').toLowerCase()) + '|' + nn + '|' + m; };
  var ada = {}, terpakai = {};
  data.forEach(function (r) { ada[kunciOrang(String(r[4]), kE >= 0 ? r[kE] : '', String(r[3]), String(r[9]))] = true; terpakai[r[1]] = true; });
  var fEmail = petaForm.filter(function (f) { return f.kunci === 'email'; })[0];

  var st = { total: 0, baru: 0, sudah: 0, dobel: 0, nama_kosong: 0, wa_kosong: 0, wa_invalid: 0 };
  var sekali = {}, tulis = [], urut = data.length;
  baris.forEach(function (r) {
    if (!r.some(function (v) { return String(v).trim() !== ''; })) return;
    st.total++;
    var nama = rapikanNama_(r[peta.nama]);
    if (!nama) { st.nama_kosong++; return; }
    var waMentah = peta.wa >= 0 ? String(r[peta.wa]).trim() : '';
    var wa = normalWa_(waMentah);
    if (!waMentah) st.wa_kosong++; else if (!wa) st.wa_invalid++;
    var nn = namaNormal_(nama), kunci = kunciOrang(wa, fEmail ? String(r[fEmail.idx]).trim() : '', nn, mode);
    if (sekali[kunci]) { st.dobel++; return; }
    sekali[kunci] = true;
    if (ada[kunci]) { st.sudah++; return; }
    var token;
    do { token = tokenAcak_(); } while (terpakai[token]);
    terpakai[token] = true;
    urut++;
    var w = peta.waktu >= 0 ? waktuGform_(r[peta.waktu]) : new Date();
    var setuju = peta.setuju >= 0 ? String(r[peta.setuju]).trim() : '';
    setuju = /^(ya|yes|y|setuju)$/i.test(setuju) ? 'Y' : (setuju ? aman_(setuju).slice(0, 40) : 'GFORM');
    var row = ['P' + ('0000' + urut).slice(-4), token, aman_(nama), nn, wa, maskWa_(wa), w, 'gform', setuju, mode];
    while (row.length < lebar) row.push('');
    petaForm.forEach(function (f) {
      var v = String(r[f.idx] == null ? '' : r[f.idx]).replace(/\s+/g, ' ').trim().slice(0, 100);
      v = f.kunci === 'email' ? v.toLowerCase() : samakanPilihan_(v, f.pilihan);
      row[judulP.indexOf(f.kunci)] = aman_(v);
    });
    tulis.push(row);
    st.baru++;
  });
  if (tulis.length) {
    var awal = shP.getLastRow() + 1;
    shP.getRange(awal, 1, tulis.length, lebar).setValues(tulis);
    shP.getRange(awal, 7, tulis.length, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  }
  st.waktu = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  try { PropertiesService.getDocumentProperties().setProperty('gform_stat_' + mode, JSON.stringify(st)); } catch (e) {}
  return { ok: true, stat: st };
}

/* ===================== RETENSI DATA (opsional) ===================== */
// Default NONAKTIF (HAPUS_DATA_PADA kosong): data disimpan untuk evaluasi sistem.
// Kalau PENGATURAN → HAPUS_DATA_PADA diisi tanggal: trigger harian "cekRetensiData" (dipasang otomatis oleh Setup,
// Mulai LIVE, impor GForm otomatis) menganonimkan data pribadi pada tanggal itu; angka laporan tetap ada.

var PENGATURAN_BARU = [
  ['TAGLINE', 'Pemutaran Film & Diskusi · 11–12 Desember 2026', 'Teks kecil di bawah nama event (halaman daftar, tiket, poster)'],
  ['HAPUS_DATA_PADA', '', 'KOSONG = data TIDAK dihapus otomatis (dipakai untuk evaluasi sistem). Isi tanggal YYYY-MM-DD kalau nanti mau dianonimkan otomatis.'],
  ['DATA_DIHAPUS', '', 'Diisi script saat data pribadi sudah dianonimkan']
];

/** Tambah kunci PENGATURAN baru yang belum ada (tanpa perlu menjalankan Setup). */
function lengkapiPengaturan_() {
  var p = bacaPengaturan_(), sh = sheet_(TAB.PENGATURAN);
  PENGATURAN_BARU.forEach(function (r) { if (!(r[0] in p)) sh.appendRow(r); });
}

function pastikanTriggerRetensi_() {
  try {
    lengkapiPengaturan_();
    var ada = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'cekRetensiData'; });
    var p = bacaPengaturan_();
    if (!ada && p.HAPUS_DATA_PADA && !p.DATA_DIHAPUS) ScriptApp.newTrigger('cekRetensiData').timeBased().everyDays(1).atHour(3).create();
  } catch (e) { Logger.log('Trigger retensi gagal dipasang: ' + e); }
}

function cekRetensiData() {
  var p = bacaPengaturan_();
  var m = String(p.HAPUS_DATA_PADA || '').match(/^(\d{4}-\d{2}-\d{2})$/);
  if (p.DATA_DIHAPUS || !m) return;
  if (Date.now() < new Date(m[1] + 'T00:00:00+08:00').getTime()) return;
  var h = denganKunci_(hapusDataPribadi_);
  if (h.ok) {
    ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'cekRetensiData') ScriptApp.deleteTrigger(t); });
  }
}

function hapusDataPribadiSekarang() {
  var ui = SpreadsheetApp.getUi();
  var jawab = ui.alert('Hapus data pribadi SEKARANG',
    'Nama, nomor WA, email, isian teks bebas (mis. nama komunitas), nama di SCAN, nama petugas, seluruh ARSIP_UJI, dan isi tab GFORM akan DIHAPUS.\n' +
    'Angka laporan (jumlah, umur, tahu dari, lokasi, waktu) tetap ada.\n\nTIDAK BISA DIBATALKAN. Lanjut?', ui.ButtonSet.YES_NO);
  if (jawab !== ui.Button.YES) return;
  var h = denganKunci_(hapusDataPribadi_);
  ui.alert(h.ok ? 'Data pribadi sudah dianonimkan ✅\n' + h.pesan : h.pesan);
}

/** Anonimkan: kolom identitas dikosongkan, kolom kategori (pilihan, gf_*, waktu, cara, mode, token) dibiarkan untuk statistik. */
function hapusDataPribadi_() {
  var n = 0;
  hapusTriggerGform_();
  setPengaturan_('GFORM_OTOMATIS', 'MATI (data pribadi sudah dihapus)');

  var shP = sheet_(TAB.PESERTA);
  if (shP && shP.getLastRow() > 1) {
    var judul = shP.getRange(1, 1, 1, shP.getLastColumn()).getValues()[0].map(String);
    var bebas = bacaFormSemua_().filter(function (f) { return f.tipe !== 'pilihan'; }).map(function (f) { return f.kunci; });
    var hapus = ['nama', 'nama_normal', 'wa_normal', 'wa_masked', 'email'].concat(bebas);
    var rng = shP.getRange(2, 1, shP.getLastRow() - 1, judul.length), v = rng.getValues();
    v.forEach(function (r) {
      judul.forEach(function (h, c) { if (hapus.indexOf(h) >= 0) r[c] = h === 'nama' ? '(dihapus)' : ''; });
    });
    rng.setValues(v); n = v.length;
  }
  var shS = sheet_(TAB.SCAN);
  if (shS && shS.getLastRow() > 1) {
    shS.getRange(2, 5, shS.getLastRow() - 1, 1).clearContent();  // nama
    shS.getRange(2, 10, shS.getLastRow() - 1, 1).clearContent(); // perangkat / nama petugas
  }
  var shA = sheet_(TAB.ARSIP);
  if (shA && shA.getLastRow() > 1) shA.getRange(2, 1, shA.getLastRow() - 1, shA.getLastColumn()).clearContent();
  var shG = sheet_(TAB.GFORM);
  if (shG) shG.clearContents(); // memutus IMPORTRANGE
  var waktu = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  setPengaturan_('DATA_DIHAPUS', waktu + ' · ' + n + ' peserta dianonimkan');
  return { ok: true, pesan: n + ' peserta dianonimkan; ARSIP_UJI & GFORM dikosongkan. Sheet respons GForm milik pemilik form TIDAK ikut terhapus.' };
}

/** Semua baris tab FORM (termasuk yang tidak aktif) — untuk retensi. */
function bacaFormSemua_() {
  var sh = sheet_(TAB.FORM);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues().map(function (r) {
    return { kunci: String(r[0]).trim().toLowerCase().replace(/[^a-z0-9_]/g, '_').slice(0, 30), tipe: String(r[2]).trim() };
  }).filter(function (f) { return f.kunci; });
}

/* ===================== LAPORAN UNTUK PIHAK LUAR ===================== */
// Membuat file Google Sheet BARU (snapshot nilai, tanpa rumus) berisi angka ringkasan + profil penonton + data anonim.
// TANPA nama, WA, email, token. Disimpan di folder yang sama dengan Sheet ini. Sheet operasional tidak diubah.

function kelompokCara_(c) {
  c = String(c);
  if (c === 'gform') return 'Google Form';
  if (c === 'di tempat') return 'Daftar sendiri di tempat (QR)';
  if (c === 'pra-acara') return 'Daftar sendiri sebelum hari H (QR)';
  if (c === 'petugas-gform') return 'Didaftarkan petugas (mengaku daftar GForm)';
  if (c.indexOf('petugas') === 0) return 'Didaftarkan petugas';
  return c || '(lainnya)';
}

function median_(a) {
  a = a.filter(function (x) { return typeof x === 'number' && !isNaN(x); }).sort(function (x, y) { return x - y; });
  if (!a.length) return '';
  var m = Math.floor(a.length / 2);
  return a.length % 2 ? a[m] : (a[m - 1] + a[m]) / 2;
}

/** Kumpulkan semua angka laporan dari PESERTA + SCAN untuk satu mode. Murni hitung (bisa dites tanpa Sheet). */
function hitungLaporan_(judulP, barisP, barisS, sesi, form, mode) {
  var idx = function (k) { return judulP.indexOf(k); };
  var peserta = barisP.filter(function (r) { return String(r[9]) === mode; });
  var scan = barisS.filter(function (r) { return String(r[10]) === mode; });
  var hadirStatus = function (r) { return statusHadir_(r[8]); };

  var sesiToken = {}, tanggalSesi = {};
  sesi.forEach(function (s) { tanggalSesi[s.kode] = s.tanggal; });
  scan.forEach(function (r) {
    if (!hadirStatus(r)) return;
    (sesiToken[r[2]] = sesiToken[r[2]] || {})[r[5]] = true;
  });
  var hadir = function (tok) { return !!sesiToken[tok]; };

  var kelompokCara = kelompokCara_;

  var L = { mode: mode, total: peserta.length, hadir: 0, cara: {}, sesi: [], hari: [], profil: [], anonim: [], jalur: [], ditolakPersetujuan: 0 };
  peserta.forEach(function (r) {
    var k = kelompokCara(r[7]), h = hadir(r[1]);
    var c = L.cara[k] = L.cara[k] || { daftar: 0, hadir: 0 };
    c.daftar++; if (h) { c.hadir++; L.hadir++; }
  });

  sesi.forEach(function (s) {
    var n = 0;
    Object.keys(sesiToken).forEach(function (t) { if (sesiToken[t][s.kode]) n++; });
    L.sesi.push([s.kode, s.nama, s.tanggal, s.jam_mulai, n]);
  });
  var tanggal = [];
  sesi.forEach(function (s) { if (tanggal.indexOf(s.tanggal) < 0) tanggal.push(s.tanggal); });
  tanggal.forEach(function (tg) {
    var n = 0;
    Object.keys(sesiToken).forEach(function (t) {
      if (Object.keys(sesiToken[t]).some(function (k) { return tanggalSesi[k] === tg; })) n++;
    });
    L.hari.push([tg, n]);
  });

  // Profil per isian pilihan (lokasi, usia, gender, …). Jawaban di luar daftar pilihan dikumpulkan apa adanya.
  form.filter(function (f) { return f.tipe === 'pilihan' && idx(f.kunci) >= 0; }).forEach(function (f) {
    var c = idx(f.kunci), hit = {}, urut = f.pilihan.slice();
    peserta.forEach(function (r) {
      var v = String(r[c] == null ? '' : r[c]).trim() || '(tidak diisi)';
      if (urut.indexOf(v) < 0) urut.push(v);
      var o = hit[v] = hit[v] || { daftar: 0, hadir: 0 };
      o.daftar++; if (hadir(r[1])) o.hadir++;
    });
    var baris = urut.filter(function (v) { return hit[v]; }).map(function (v) { return [v, hit[v].daftar, hit[v].hadir]; });
    if (baris.length) L.profil.push({ label: f.label, baris: baris });
  });

  // Data anonim: tanpa nama/WA/email/token/isian teks bebas. Peserta yang menolak persetujuan tidak dimasukkan.
  var kolomPilihan = form.filter(function (f) { return f.tipe === 'pilihan' && idx(f.kunci) >= 0; });
  L.anonimJudul = ['no', 'cara_daftar', 'tanggal_daftar', 'hadir', 'jumlah_sesi_hadir'].concat(kolomPilihan.map(function (f) { return f.label; }));
  var no = 0;
  peserta.forEach(function (r) {
    var setuju = String(r[8]).trim();
    if (setuju && setuju !== 'Y' && setuju !== 'GFORM') { L.ditolakPersetujuan++; return; }
    var w = r[6] instanceof Date ? Utilities.formatDate(r[6], TZ, 'yyyy-MM-dd') : String(r[6]).slice(0, 10);
    var ss = sesiToken[r[1]] ? Object.keys(sesiToken[r[1]]).length : 0;
    L.anonim.push([++no, kelompokCara(r[7]), w, ss ? 'Ya' : 'Tidak', ss].concat(kolomPilihan.map(function (f) { return String(r[idx(f.kunci)] || ''); })));
  });

  // Efisiensi check-in per jalur (sama dengan tab PERBANDINGAN)
  var caraTok = {};
  peserta.forEach(function (r) { caraTok[r[1]] = String(r[7]); });
  [['Scan QR (kamera)', function (r) { return r[11] === 'kamera'; }],
   ['Cari nama · pendaftar Google Form', function (r) { return r[11] === 'cari' && caraTok[r[2]] === 'gform'; }],
   ['Cari nama · lainnya', function (r) { return r[11] === 'cari' && caraTok[r[2]] !== 'gform'; }],
   ['Didaftarkan petugas', function (r) { return r[11] === 'daftar'; }]].forEach(function (j) {
    var rs = scan.filter(function (r) { return hadirStatus(r) && j[1](r); });
    var durasi = median_(rs.map(function (r) { return r[12] === '' ? NaN : Number(r[12]); }));
    var jeda = median_(rs.map(function (r) { var x = Number(r[13]); return r[13] !== '' && x > 0 && x <= 120000 ? x : NaN; }));
    L.jalur.push([j[0], rs.length, durasi === '' ? '-' : Math.round(durasi / 100) / 10, jeda === '' ? '-' : Math.round(jeda / 100) / 10]);
  });
  return L;
}

function buatLaporanLuar() {
  var ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActive(), p = bacaPengaturan_(), mode = p.MODE || 'UJI';
  var jawab = ui.alert('Buat laporan untuk pihak luar',
    'Membuat file Google Sheet BARU berisi ringkasan, profil penonton (tabel + grafik), dan data anonim ' +
    '(TANPA nama, WA, email, token) dari data mode ' + mode + '.\n\n' +
    'File disimpan di folder yang sama dengan Sheet ini. Sheet ini tidak berubah.' +
    (mode !== 'LIVE' ? '\n\n⚠️ Mode masih UJI: laporan berisi data percobaan.' : '') + '\n\nLanjut?', ui.ButtonSet.YES_NO);
  if (jawab !== ui.Button.YES) return;

  var shP = sheet_(TAB.PESERTA), shS = sheet_(TAB.SCAN);
  var judulP = shP.getRange(1, 1, 1, shP.getLastColumn()).getValues()[0].map(String);
  var barisP = shP.getLastRow() > 1 ? shP.getRange(2, 1, shP.getLastRow() - 1, judulP.length).getValues() : [];
  var barisS = shS.getLastRow() > 1 ? shS.getRange(2, 1, shS.getLastRow() - 1, KOLOM.SCAN.length).getValues() : [];
  var L = hitungLaporan_(judulP, barisP, barisS, bacaSesi_(), bacaForm_(), mode);

  var acara = p.NAMA_EVENT || 'Event';
  var nama = 'Laporan ' + acara + ' — ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH.mm') + (mode !== 'LIVE' ? ' (DATA UJI)' : '');
  var baru = SpreadsheetApp.create(nama);
  try {
    var induk = DriveApp.getFileById(ss.getId()).getParents();
    if (induk.hasNext()) DriveApp.getFileById(baru.getId()).moveTo(induk.next());
  } catch (e) { Logger.log('Pindah folder gagal: ' + e); }

  var kepala = function (rg) { rg.setFontWeight('bold').setBackground('#1f2937').setFontColor('#ffffff'); return rg; };
  var subjudul = function (sh, r, t) { sh.getRange(r, 1).setValue(t).setFontWeight('bold').setFontSize(12); };

  /* --- Ringkasan --- */
  var R = baru.getSheets()[0]; R.setName('Ringkasan');
  R.getRange('A1').setValue('Laporan ' + acara).setFontSize(18).setFontWeight('bold');
  R.getRange('A2').setValue((p.TAGLINE || '') + ' · Komunitas Film Kupang').setFontColor('#6b7280');
  R.getRange('A3').setValue('Dibuat ' + Utilities.formatDate(new Date(), TZ, 'd MMM yyyy HH:mm') + ' WITA · data mode ' + mode +
    ' · tanpa data pribadi (nama, WA, email).').setFontColor('#6b7280').setFontStyle('italic');
  var r = 5;
  subjudul(R, r++, 'Angka utama');
  var utama = [['Total pendaftar', L.total], ['Hadir (orang unik)', L.hadir], ['% hadir', L.total ? L.hadir / L.total : 0]];
  R.getRange(r, 1, utama.length, 2).setValues(utama); R.getRange(r + 2, 2).setNumberFormat('0%'); r += utama.length + 1;

  subjudul(R, r++, 'Per cara daftar');
  kepala(R.getRange(r, 1, 1, 4).setValues([['Cara daftar', 'Pendaftar', 'Hadir', '% hadir']])); r++;
  var cara = Object.keys(L.cara).map(function (k) { var c = L.cara[k]; return [k, c.daftar, c.hadir, c.daftar ? c.hadir / c.daftar : 0]; });
  if (cara.length) { R.getRange(r, 1, cara.length, 4).setValues(cara); R.getRange(r, 4, cara.length, 1).setNumberFormat('0%'); r += cara.length; }
  r++;

  subjudul(R, r++, 'Kehadiran per sesi');
  kepala(R.getRange(r, 1, 1, 5).setValues([['Kode', 'Sesi', 'Tanggal', 'Jam', 'Hadir']])); r++;
  if (L.sesi.length) { R.getRange(r, 1, L.sesi.length, 5).setValues(L.sesi); R.getRange(r, 1, L.sesi.length, 4).setNumberFormat('@'); r += L.sesi.length; }
  r++;
  subjudul(R, r++, 'Hadir per hari (orang unik)');
  kepala(R.getRange(r, 1, 1, 2).setValues([['Tanggal', 'Hadir']])); r++;
  if (L.hari.length) { R.getRange(r, 1, L.hari.length, 2).setValues(L.hari); R.getRange(r, 1, L.hari.length, 1).setNumberFormat('@'); r += L.hari.length; }
  r++;
  subjudul(R, r++, 'Efisiensi check-in di pintu (median, detik)');
  kepala(R.getRange(r, 1, 1, 4).setValues([['Jalur', 'Check-in', 'Lama dilayani petugas', 'Jeda antar-orang saat antre']])); r++;
  R.getRange(r, 1, L.jalur.length, 4).setValues(L.jalur); r += L.jalur.length;
  R.setColumnWidth(1, 280); R.setColumnWidths(2, 4, 130);

  /* --- Profil penonton (tabel + grafik) --- */
  var P = baru.insertSheet('Profil Penonton');
  P.getRange('A1').setValue('Profil penonton · ' + acara).setFontSize(16).setFontWeight('bold');
  r = 3;
  L.profil.forEach(function (pr) {
    subjudul(P, r++, pr.label);
    kepala(P.getRange(r, 1, 1, 5).setValues([['Jawaban', 'Pendaftar', '% pendaftar', 'Hadir', '% dari yang hadir']]));
    var n = pr.baris.length, totD = 0, totH = 0;
    pr.baris.forEach(function (b) { totD += b[1]; totH += b[2]; });
    P.getRange(r + 1, 1, n, 5).setValues(pr.baris.map(function (b) { return [b[0], b[1], totD ? b[1] / totD : 0, b[2], totH ? b[2] / totH : 0]; }));
    P.getRange(r + 1, 1, n, 1).setNumberFormat('@');
    P.getRange(r + 1, 3, n, 1).setNumberFormat('0%'); P.getRange(r + 1, 5, n, 1).setNumberFormat('0%');
    var grafik = P.newChart().setChartType(Charts.ChartType.BAR)
      .addRange(P.getRange(r, 1, n + 1, 2))
      .setNumHeaders(1)
      .setPosition(r - 1, 7, 0, 0)
      .setOption('title', pr.label).setOption('legend', { position: 'none' })
      .setOption('width', 460).setOption('height', Math.max(160, 40 + n * 28)).build();
    P.insertChart(grafik);
    r += Math.max(n + 3, Math.ceil((40 + n * 28) / 21) + 2);
  });
  P.setColumnWidth(1, 260); P.setColumnWidths(2, 4, 110);

  /* --- Data anonim --- */
  var D = baru.insertSheet('Data Anonim');
  kepala(D.getRange(1, 1, 1, L.anonimJudul.length).setValues([L.anonimJudul]));
  if (L.anonim.length) {
    D.getRange(2, 1, L.anonim.length, L.anonimJudul.length).setNumberFormat('@');
    D.getRange(2, 1, L.anonim.length, L.anonimJudul.length).setValues(L.anonim.map(function (row) { return row.map(function (v) { return typeof v === 'number' ? v : aman_(v); }); }));
  }
  D.setFrozenRows(1);

  /* --- Catatan --- */
  var C = baru.insertSheet('Catatan');
  C.getRange(1, 1, 8, 1).setValues([
    ['Catatan laporan'],
    ['• Snapshot nilai saat laporan dibuat; tidak ikut berubah kalau data bertambah. Buat ulang dari menu Ticketing untuk angka terbaru.'],
    ['• Hadir = tercatat masuk (scan QR atau check-in manual) minimal di satu sesi. Keluar-masuk di sesi yang sama tidak dihitung dobel.'],
    ['• % hadir = hadir ÷ pendaftar. Pendaftar Google Form mendaftar jauh hari, jadi wajar tingkat hadirnya berbeda dari pendaftar di tempat.'],
    ['• Efisiensi: "lama dilayani" = dari petugas mulai mengetik sampai check-in; "jeda antar-orang" = selang antar-check-in di HP yang sama saat antre (≤ 2 menit).'],
    ['• Data Anonim tidak memuat nama, nomor WA, email, token, maupun isian teks bebas. ' + (L.ditolakPersetujuan ? L.ditolakPersetujuan + ' peserta yang tidak menyetujui penggunaan data tidak dimasukkan ke Data Anonim.' : '')],
    ['• Sumber: sistem ticketing QR Komunitas Film Kupang (komunitasfilmkupang.github.io).'],
    ['• Jangan menambahkan data pribadi ke file ini sebelum dibagikan ke pihak luar.']
  ]);
  C.getRange('A1').setFontWeight('bold').setFontSize(14); C.setColumnWidth(1, 900); C.getRange('A2:A8').setWrap(true);
  baru.setActiveSheet(R);

  var url = baru.getUrl();
  var html = HtmlService.createHtmlOutput(
    '<div style="font-family:system-ui,sans-serif;font-size:14px;line-height:1.5">' +
    '<p><b>' + nama.replace(/</g, '&lt;') + '</b> sudah dibuat di folder yang sama dengan Sheet ini.</p>' +
    '<p>' + L.total + ' pendaftar · ' + L.hadir + ' hadir · ' + L.profil.length + ' tabel profil · ' + L.anonim.length + ' baris data anonim.</p>' +
    '<p><a href="' + url + '" target="_blank" style="font-size:16px">➜ Buka laporan</a></p>' +
    '<p style="color:#666">Bagikan file laporan itu (Share → Viewer) atau unduh sebagai Excel/PDF (File → Download). Jangan bagikan Sheet operasional.</p></div>')
    .setWidth(460).setHeight(240);
  ui.showModalDialog(html, 'Laporan dibuat ✅');
}

/* ---------- Ekspor data mentah (INTERNAL, untuk koordinator) ---------- */
// File baru berisi data peserta lengkap (nama, WA, email) + status hadir. JANGAN dibagikan ke pihak luar.

/** Susun baris data mentah. Murni hitung (bisa dites tanpa Sheet). */
function susunDataMentah_(judulP, barisP, barisS, form, mode) {
  var idx = function (k) { return judulP.indexOf(k); };
  var kE = idx('email');
  var isian = form.filter(function (f) { return f.kunci !== 'email' && idx(f.kunci) >= 0; });
  var masuk = {};
  barisS.forEach(function (r) {
    if (String(r[10]) !== mode || !statusHadir_(r[8])) return;
    var m = masuk[r[2]] = masuk[r[2]] || { sesi: [], pertama: null };
    if (m.sesi.indexOf(r[5]) < 0) m.sesi.push(r[5]);
    var w = r[0] instanceof Date ? r[0] : null;
    if (w && (!m.pertama || w < m.pertama)) m.pertama = w;
  });
  var judul = ['No', 'Nama', 'No. WA', 'Email', 'Cara daftar', 'Waktu daftar', 'Persetujuan data']
    .concat(isian.map(function (f) { return f.label; }))
    .concat(['Hadir', 'Sesi dihadiri', 'Check-in pertama', 'Token']);
  var baris = [], no = 0;
  barisP.forEach(function (r) {
    if (String(r[9]) !== mode) return;
    var wa = String(r[4] || ''), m = masuk[r[1]];
    var waLokal = wa ? (wa.indexOf('62') === 0 ? '0' + wa.slice(2) : wa) : '';
    var fmt = function (d) { return d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm') : String(d || ''); };
    baris.push([++no, String(r[2]), waLokal, kE >= 0 ? String(r[kE] || '') : '', kelompokCara_(r[7]), fmt(r[6]), String(r[8])]
      .concat(isian.map(function (f) { return String(r[idx(f.kunci)] == null ? '' : r[idx(f.kunci)]); }))
      .concat([m ? 'Ya' : 'Tidak', m ? m.sesi.join(', ') : '', m ? fmt(m.pertama) : '', String(r[1])]));
  });
  return { judul: judul, baris: baris };
}

function eksporDataMentah() {
  var ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActive(), p = bacaPengaturan_(), mode = p.MODE || 'UJI';
  var jawab = ui.alert('Ekspor data mentah peserta (INTERNAL)',
    'Membuat file Google Sheet BARU berisi data peserta LENGKAP (nama, nomor WA, email, isian, status hadir, sesi, jam check-in) dari data mode ' + mode + '.\n\n' +
    '⚠️ File ini berisi DATA PRIBADI. Hanya untuk tim penyelenggara. JANGAN dibagikan ke sponsor atau pihak luar (pakai "Buat laporan untuk pihak luar").\n\n' +
    'File disimpan di folder yang sama dengan Sheet ini. Lanjut?', ui.ButtonSet.YES_NO);
  if (jawab !== ui.Button.YES) return;

  var shP = sheet_(TAB.PESERTA), shS = sheet_(TAB.SCAN);
  var judulP = shP.getRange(1, 1, 1, shP.getLastColumn()).getValues()[0].map(String);
  var barisP = shP.getLastRow() > 1 ? shP.getRange(2, 1, shP.getLastRow() - 1, judulP.length).getValues() : [];
  var barisS = shS.getLastRow() > 1 ? shS.getRange(2, 1, shS.getLastRow() - 1, KOLOM.SCAN.length).getValues() : [];
  var D = susunDataMentah_(judulP, barisP, barisS, bacaForm_(), mode);

  var nama = 'Data Peserta ' + (p.NAMA_EVENT || 'Event') + ' — ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH.mm') +
    ' (INTERNAL' + (mode !== 'LIVE' ? ', DATA UJI' : '') + ')';
  var baru = SpreadsheetApp.create(nama);
  try {
    var induk = DriveApp.getFileById(ss.getId()).getParents();
    if (induk.hasNext()) DriveApp.getFileById(baru.getId()).moveTo(induk.next());
  } catch (e) { Logger.log('Pindah folder gagal: ' + e); }
  var sh = baru.getSheets()[0]; sh.setName('Peserta');
  sh.getRange(1, 1, 1, D.judul.length).setValues([D.judul]).setFontWeight('bold').setBackground('#1f2937').setFontColor('#ffffff');
  if (D.baris.length) {
    var rg = sh.getRange(2, 1, D.baris.length, D.judul.length);
    rg.setNumberFormat('@'); // nomor WA tetap diawali 0
    rg.setValues(D.baris.map(function (row) { return row.map(function (v) { return typeof v === 'number' ? v : aman_(v); }); }));
    sh.getRange(2, 1, D.baris.length, 1).setNumberFormat('0');
  }
  sh.setFrozenRows(1); sh.setFrozenColumns(2);
  sh.getRange(1, 1, Math.max(2, D.baris.length + 1), D.judul.length).createFilter(); // filter & urutkan di file ini, bukan di Sheet operasional
  sh.autoResizeColumns(1, D.judul.length);
  var url = baru.getUrl();
  ui.showModalDialog(HtmlService.createHtmlOutput(
    '<div style="font-family:system-ui,sans-serif;font-size:14px;line-height:1.5">' +
    '<p><b>' + nama.replace(/</g, '&lt;') + '</b> sudah dibuat (' + D.baris.length + ' peserta).</p>' +
    '<p><a href="' + url + '" target="_blank" style="font-size:16px">➜ Buka data</a></p>' +
    '<p style="color:#b91c1c"><b>Berisi data pribadi.</b> Hanya untuk tim penyelenggara; jangan dibagikan ke pihak luar. Boleh difilter/diurutkan/diunduh (Excel) dengan bebas — Sheet operasional tidak terpengaruh.</p></div>')
    .setWidth(460).setHeight(230), 'Data mentah dibuat');
}

/* ===================== SANDBOX ===================== */

function isiDataContoh() {
  var p = bacaPengaturan_();
  if ((p.MODE || 'UJI') !== 'UJI') { tampilkan_('MODE bukan UJI — data contoh tidak diisi.'); return; }
  var sesi = bacaSesi_();
  if (sesi.length < 2) { tampilkan_('Tab SESI kosong. Jalankan Setup dulu.'); return; }

  var orang = [
    ['Maria Ndun', '081234560001'], ['Yohanes Lado', '081234560002'], ['Kristin Bessie', '081234560003'],
    ['Agus Manafe', '081234560004'], ['Dewi Pellokila', '081234560005'], ['Fransiskus Rihi', '081234560006'],
    ['Sinta Tefa', '081234560007'], ['Rudi Haning', '081234560008'], ['Anastasia Kase', '081234560008'], // satu WA, dua orang
    ['Petrus Benu', '081234560010']
  ];
  var form = bacaForm_();
  var komunitasContoh = ['KFK', 'Undana', 'Komunitas Lensa Timur', 'SMA N 1 Kupang', 'Umum'];
  function isianContoh(i) {
    var t = {};
    form.forEach(function (f) {
      if (f.tipe === 'pilihan' && f.pilihan.length) t[f.kunci] = f.pilihan[(i * 7 + f.kunci.length) % f.pilihan.length];
      else if (f.tipe === 'email') t[f.kunci] = 'contoh' + (i + 1) + '@contoh.id';
      else if (f.tipe === 'angka') t[f.kunci] = String(17 + (i * 3) % 20);
      else t[f.kunci] = komunitasContoh[i % komunitasContoh.length];
    });
    return t;
  }
  var hasil = denganKunci_(function () {
    var token = orang.map(function (o, i) {
      return simpanPeserta_(rapikanNama_('Contoh ' + o[0]), normalWa_(o[1]), 'pra-acara', isianContoh(i)).token;
    });
    var now = new Date(), s1 = sesi[0].kode, s2 = sesi[1].kode;
    for (var i = 0; i < 6; i++) catatScan_(token[i], s1, 'contoh-' + Utilities.getUuid(), 'contoh', now);
    catatScan_(token[0], s1, 'contoh-' + Utilities.getUuid(), 'contoh', now);          // SUDAH MASUK
    catatScan_(token[6], s2, 'contoh-' + Utilities.getUuid(), 'contoh', now);
    catatScan_(token[7], s2, 'contoh-' + Utilities.getUuid(), 'contoh', now);
    catatScan_('KFK-ZZZZZZ', s2, 'contoh-' + Utilities.getUuid(), 'contoh', now);       // TIDAK DIKENAL
    return { ok: true };
  });
  if (hasil.ok) perbaruiLaporan_();
  tampilkan_(hasil.ok ? 'Data contoh terisi: 10 peserta + 10 scan (mode UJI).' : hasil.pesan);
}

function resetSandbox() {
  var ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {}
  if (ui) {
    var jawab = ui.alert('Reset sandbox',
      'Semua baris mode UJI di PESERTA dan SCAN akan DIPINDAH ke ARSIP_UJI (tidak dihapus). Lanjut?',
      ui.ButtonSet.YES_NO);
    if (jawab !== ui.Button.YES) return;
  }
  var hasil = pindahUji_();
  tampilkan_(hasil.ok ? 'Reset selesai: ' + hasil.total + ' baris UJI dipindah ke ARSIP_UJI.' : hasil.pesan);
}

/** Mulai event sungguhan: data UJI → ARSIP_UJI, MODE = LIVE. Banner UJI hilang dari halaman. */
function mulaiLive() {
  var ui = SpreadsheetApp.getUi();
  if ((bacaPengaturan_().MODE || 'UJI') === 'LIVE') { ui.alert('MODE sudah LIVE.'); return; }
  var jawab = ui.alert('Mulai LIVE',
    'Ini dilakukan SEKALI sebelum link daftar disebar ke publik.\n\n' +
    '1. Semua data UJI di PESERTA & SCAN dipindah ke ARSIP_UJI (tidak dihapus).\n' +
    '2. MODE diubah ke LIVE: banner "MODE UJI" hilang, tiket uji lama jadi 🔴 TIDAK DIKENAL.\n' +
    '3. Data contoh tidak bisa diisi lagi.\n\n' +
    'Sudah cek NAMA_EVENT, tab SESI (jadwal asli), dan tab FORM (kolom dikunci)?', ui.ButtonSet.YES_NO);
  if (jawab !== ui.Button.YES) return;
  var hasil = pindahUji_();
  if (!hasil.ok) { ui.alert(hasil.pesan); return; }
  setPengaturan_('MODE', 'LIVE');
  perbaruiLaporan_();
  pastikanTriggerRetensi_();
  ui.alert('MODE = LIVE ✅\n' + hasil.total + ' baris UJI dipindah ke ARSIP_UJI.\nMulai sekarang semua pendaftaran & scan tercatat sebagai data asli.');
}

/** Darurat: kembali ke UJI (data LIVE tetap ada, hanya tidak dihitung selama UJI). */
function kembaliUji() {
  var ui = SpreadsheetApp.getUi();
  var jawab = ui.alert('Kembali ke mode UJI',
    'Data LIVE tidak dihapus, tapi selama mode UJI tidak tampil di laporan dan tiket LIVE jadi 🔴 di scanner. Lanjut?', ui.ButtonSet.YES_NO);
  if (jawab !== ui.Button.YES) return;
  setPengaturan_('MODE', 'UJI');
  ui.alert('MODE = UJI.');
}

function setPengaturan_(kunci, nilai) {
  var sh = sheet_(TAB.PENGATURAN);
  var kol = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 1).getDisplayValues();
  for (var i = 0; i < kol.length; i++) if (String(kol[i][0]).trim() === kunci) { sh.getRange(i + 2, 2).setValue(nilai); return; }
  sh.appendRow([kunci, nilai, '']);
}

function pindahUji_() {
  return denganKunci_(function () {
    var arsip = sheet_(TAB.ARSIP), now = new Date(), total = 0;
    var teks = function (r) { return r.map(function (v) { return typeof v === 'string' ? aman_(v) : v; }); };
    [[TAB.PESERTA, KOLOM.PESERTA.length, 9], [TAB.SCAN, KOLOM.SCAN.length, 10]].forEach(function (cfg) {
      var sh = sheet_(cfg[0]);
      if (sh.getLastRow() < 2) return;
      var lebar = Math.max(cfg[1], sh.getLastColumn()); // ikut kolom tambahan (email, komunitas, …)
      var rng = sh.getRange(2, 1, sh.getLastRow() - 1, lebar);
      var data = rng.getValues();
      var uji = data.filter(function (r) { return String(r[cfg[2]]) === 'UJI'; });
      var sisa = data.filter(function (r) { return String(r[cfg[2]]) !== 'UJI'; });
      if (!uji.length) return;
      var judulAsal = sh.getRange(1, 1, 1, lebar).getValues()[0];
      var w = Math.max(KOLOM.ARSIP.length, lebar + 2);
      if (w > arsip.getMaxColumns()) arsip.insertColumnsAfter(arsip.getMaxColumns(), w - arsip.getMaxColumns());
      var baris = [[now, cfg[0] + ' (judul kolom)'].concat(judulAsal)].concat(uji.map(function (r) { return [now, cfg[0]].concat(teks(r)); }));
      baris = baris.map(function (row) { while (row.length < w) row.push(''); return row; });
      arsip.getRange(arsip.getLastRow() + 1, 1, baris.length, w).setValues(baris);
      rng.clearContent();
      if (sisa.length) sh.getRange(2, 1, sisa.length, lebar).setValues(sisa.map(teks));
      total += uji.length;
    });
    return { ok: true, total: total };
  });
}

/* ===================== LAPORAN ===================== */
// Semua angka di tab laporan = RUMUS (live). Script hanya menulis rumusnya.
// Hitung unik pakai ROWS(UNIQUE(FILTER())) — COUNTUNIQUE(FILTER()) memberi 1 saat FILTER tidak menemukan apa pun.
// Jalankan ulang (menu "Perbarui laporan") kalau tab SESI atau FORM diubah.

function perbaruiLaporan() {
  perbaruiLaporan_();
  tampilkan_('Laporan diperbarui: RINGKASAN, PERBANDINGAN, KEHADIRAN, PER_SESI.');
}

function perbaruiLaporan_() {
  var ss = SpreadsheetApp.getActive();
  var MODE = 'RINGKASAN!$B$2';
  var sesi = bacaSesi_();

  /* ---------- RINGKASAN ---------- */
  var R = ss.getSheetByName(TAB.RINGKASAN) || ss.insertSheet(TAB.RINGKASAN);
  R.clear(); R.clearNotes();
  var tulis = function (a1, v) { var c = R.getRange(a1); if (String(v).charAt(0) === '=') c.setFormula(v); else c.setValue(v); return c; };
  var judul = function (a1, t) { tulis(a1, t).setFontWeight('bold').setFontColor('#ffffff').setBackground('#1f2937'); };

  tulis('A1', '="Ringkasan · "&IFERROR(VLOOKUP("NAMA_EVENT",PENGATURAN!A:B,2,FALSE),"")').setFontSize(16).setFontWeight('bold');
  tulis('A2', 'Mode data yang dihitung');
  tulis('B2', '=IFERROR(VLOOKUP("MODE",PENGATURAN!A:B,2,FALSE),"UJI")').setFontWeight('bold');
  tulis('A3', 'Terisi otomatis dari PESERTA & SCAN. Jangan diketik manual. Kalau SESI/FORM diubah: menu Ticketing → Perbarui laporan.')
    .setFontStyle('italic').setFontColor('#6b7280');

  judul('A5', 'PENDAFTARAN'); judul('B5', '');
  var P = [
    ['Total pendaftar', '=COUNTIFS(PESERTA!J2:J,' + MODE + ')'],
    ['• pra-acara', '=COUNTIFS(PESERTA!J2:J,' + MODE + ',PESERTA!H2:H,"pra-acara")'],
    ['• di tempat', '=COUNTIFS(PESERTA!J2:J,' + MODE + ',PESERTA!H2:H,"di tempat")'],
    ['• lewat petugas', '=COUNTIFS(PESERTA!J2:J,' + MODE + ',PESERTA!H2:H,"petugas*")'],
    ['• impor GForm', '=COUNTIFS(PESERTA!J2:J,' + MODE + ',PESERTA!H2:H,"gform")'],
    ['Nomor WA unik', '=IFERROR(ROWS(UNIQUE(FILTER(PESERTA!E2:E,PESERTA!J2:J=' + MODE + ',PESERTA!E2:E<>""))),0)']
  ];
  R.getRange(6, 1, P.length, 1).setValues(P.map(function (r) { return [r[0]]; }));
  R.getRange(6, 2, P.length, 1).setFormulas(P.map(function (r) { return [r[1]]; }));

  judul('A12', 'KEHADIRAN'); judul('B12', '');
  var K = [
    ['Hadir (orang unik, semua hari)', '=IFERROR(ROWS(UNIQUE(FILTER(SCAN!C2:C,SCAN!K2:K=' + MODE + ',(SCAN!I2:I="MASUK")+(SCAN!I2:I="MANUAL")+(SCAN!I2:I="OTOMATIS")))),0)'],
    ['Belum hadir / no-show', '=MAX(0,B6-B13)'],
    ['% hadir', '=IF(B6=0,"",B13/B6)'],
    ['Total scan (tanpa catatan otomatis)', '=COUNTIFS(SCAN!K2:K,' + MODE + ',SCAN!I2:I,"<>OTOMATIS")'],
    ['🟢 MASUK', '=COUNTIFS(SCAN!K2:K,' + MODE + ',SCAN!I2:I,"MASUK")'],
    ['🟡 SUDAH MASUK', '=COUNTIFS(SCAN!K2:K,' + MODE + ',SCAN!I2:I,"SUDAH MASUK")'],
    ['🔴 TIDAK DIKENAL', '=COUNTIFS(SCAN!K2:K,' + MODE + ',SCAN!I2:I,"TIDAK DIKENAL")'],
    ['🔵 MANUAL (cari nama / daftar petugas)', '=COUNTIFS(SCAN!K2:K,' + MODE + ',SCAN!I2:I,"MANUAL")'],
    ['Sesi pilihan petugas ≠ jadwal', '=COUNTIFS(SCAN!K2:K,' + MODE + ',SCAN!H2:H,"T")']
  ];
  R.getRange(13, 1, K.length, 1).setValues(K.map(function (r) { return [r[0]]; }));
  R.getRange(13, 2, K.length, 1).setFormulas(K.map(function (r) { return [r[1]]; }));
  R.getRange('B15').setNumberFormat('0%');

  // Per sesi (dinamis dari tab SESI, maks 17 sesi)
  judul('A22', 'PER SESI (hadir = scan 🟢 / 🔵 di sesi itu, atau ikut tercatat otomatis dari scan di sesi sebelumnya pada hari yang sama)');
  R.getRange('A23:I23').setValues([['kode', 'nama sesi', 'tanggal', 'jam mulai', '🟢 kedatangan', '🟡 sudah masuk', '≠ jadwal', 'kuota', '% kuota']])
    .setFontWeight('bold').setBackground('#e5e7eb');
  var rg = 'A24:A40';
  tulis('A24', '=IFERROR(FILTER(SESI!A2:D,SESI!A2:A<>""),"")');
  tulis('E24', '=ARRAYFORMULA(IF(' + rg + '="","",COUNTIFS(SCAN!F2:F,' + rg + ',SCAN!I2:I,"MASUK",SCAN!K2:K,' + MODE + ')+COUNTIFS(SCAN!F2:F,' + rg + ',SCAN!I2:I,"MANUAL",SCAN!K2:K,' + MODE + ')+COUNTIFS(SCAN!F2:F,' + rg + ',SCAN!I2:I,"OTOMATIS",SCAN!K2:K,' + MODE + ')))');
  tulis('F24', '=ARRAYFORMULA(IF(' + rg + '="","",COUNTIFS(SCAN!F2:F,' + rg + ',SCAN!I2:I,"SUDAH MASUK",SCAN!K2:K,' + MODE + ')))');
  tulis('G24', '=ARRAYFORMULA(IF(' + rg + '="","",COUNTIFS(SCAN!F2:F,' + rg + ',SCAN!H2:H,"T",SCAN!K2:K,' + MODE + ')))');
  tulis('H24', '=ARRAYFORMULA(IF(' + rg + '="","",IFERROR(VLOOKUP(' + rg + ',SESI!A2:F,6,FALSE),"")))');
  tulis('I24', '=ARRAYFORMULA(IF((' + rg + '="")+(H24:H40=""),"",IFERROR(E24:E40/VALUE(H24:H40),"")))');
  R.getRange('I24:I40').setNumberFormat('0%');

  // Per hari (orang unik), menurut tanggal sesi yang dipilih petugas
  judul('A42', 'HADIR UNIK PER HARI'); judul('B42', '');
  R.getRange('A43:B43').setValues([['tanggal', 'orang unik']]).setFontWeight('bold').setBackground('#e5e7eb');
  tulis('A44', '=IFERROR(UNIQUE(FILTER(SESI!C2:C,SESI!C2:C<>"")),"")');
  for (var d = 44; d <= 50; d++) {
    tulis('B' + d, '=IF(A' + d + '="","",IFERROR(ROWS(UNIQUE(FILTER(SCAN!C$2:C,SCAN!K$2:K=' + MODE +
      ',(SCAN!I$2:I="MASUK")+(SCAN!I$2:I="MANUAL")+(SCAN!I$2:I="OTOMATIS"),IFERROR(VLOOKUP(SCAN!F$2:F,SESI!$A$2:$C,3,FALSE),"")=A' + d + '))),0))');
  }

  judul('D42', 'PENDAFTARAN PER TANGGAL'); judul('E42', '');
  tulis('D43', '=IFERROR(QUERY(PESERTA!A1:J,"select toDate(G), count(A) where J = \'"&' + MODE +
    '&"\' group by toDate(G) order by toDate(G) label toDate(G) \'tanggal daftar\', count(A) \'pendaftar\'",1),"belum ada data")');
  R.getRange('D44:D200').setNumberFormat('yyyy-mm-dd');

  judul('G42', 'KEDATANGAN PER JAM'); judul('H42', ''); judul('I42', '');
  tulis('G43', '=IFERROR(QUERY(SCAN!A1:K,"select toDate(A), hour(A), count(C) where (I = \'MASUK\' or I = \'MANUAL\') and K = \'"&' + MODE +
    '&"\' group by toDate(A), hour(A) order by toDate(A), hour(A) label toDate(A) \'tanggal\', hour(A) \'jam\', count(C) \'masuk\'",1),"belum ada data")');
  R.getRange('G44:G200').setNumberFormat('yyyy-mm-dd');

  // Rincian kolom tambahan (tab FORM yang aktif, selain email)
  var form = bacaForm_().filter(function (f) { return f.tipe !== 'email'; });
  if (form.length) {
    var judulPeserta = pastikanKolomPeserta_(form.map(function (f) { return f.kunci; }));
    var akhir = huruf_(judulPeserta.length);
    form.forEach(function (f, i) {
      var col = 11 + i * 3, h = huruf_(judulPeserta.indexOf(f.kunci) + 1);
      R.getRange(5, col, 1, 2).setValues([['RINCIAN: ' + f.label, '']]).setFontWeight('bold').setFontColor('#ffffff').setBackground('#1f2937');
      R.getRange(6, col).setFormula('=IFERROR(QUERY(PESERTA!A1:' + akhir + ',"select ' + h + ', count(A) where J = \'"&' + MODE +
        '&"\' and ' + h + ' is not null and ' + h + ' <> \'\' group by ' + h + ' order by count(A) desc label count(A) \'jumlah\'",1),"belum ada data")');
    });
  }
  R.setColumnWidth(1, 260); R.setColumnWidth(2, 220);
  R.setFrozenRows(2);

  /* ---------- KEHADIRAN (matriks peserta × sesi) ---------- */
  var H = ss.getSheetByName(TAB.KEHADIRAN) || ss.insertSheet(TAB.KEHADIRAN);
  H.clear();
  H.getRange('A1').setValue('Kehadiran per peserta × sesi (✓ = hadir di sesi itu: scan 🟢/🔵 atau ikut tercatat otomatis dari scan sebelumnya hari itu). Terisi otomatis. Kalau SESI diubah: Ticketing → Perbarui laporan.')
    .setFontStyle('italic').setFontColor('#6b7280');
  var kolomSesi = sesi.map(function (s) { return s.kode; });
  var head = ['id', 'nama', 'wa (tersamar)', 'token'].concat(kolomSesi).concat(['jumlah sesi']);
  if (head.length > H.getMaxColumns()) H.insertColumnsAfter(H.getMaxColumns(), head.length - H.getMaxColumns());
  H.getRange(3, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1f2937').setFontColor('#ffffff');
  if (sesi.length) {
    H.getRange(2, 5, 1, sesi.length).setValues([sesi.map(function (s) { return s.nama; })]).setFontColor('#6b7280').setWrap(true);
  }
  H.getRange('A4').setFormula('=IFERROR(SORT(FILTER({PESERTA!A2:A,PESERTA!C2:C,PESERTA!F2:F,PESERTA!B2:B},PESERTA!J2:J=' + MODE + '),2,TRUE),"")');
  var cek = [];
  kolomSesi.forEach(function (k, i) {
    var c = huruf_(5 + i);
    H.getRange(c + '4').setFormula('=ARRAYFORMULA(IF($D$4:$D="","",IF(COUNTIFS(SCAN!$C$2:$C,$D$4:$D,SCAN!$F$2:$F,"' + k +
      '",SCAN!$I$2:$I,"MASUK",SCAN!$K$2:$K,' + MODE + ')+COUNTIFS(SCAN!$C$2:$C,$D$4:$D,SCAN!$F$2:$F,"' + k +
      '",SCAN!$I$2:$I,"MANUAL",SCAN!$K$2:$K,' + MODE + ')+COUNTIFS(SCAN!$C$2:$C,$D$4:$D,SCAN!$F$2:$F,"' + k +
      '",SCAN!$I$2:$I,"OTOMATIS",SCAN!$K$2:$K,' + MODE + ')>0,"✓","")))');
    cek.push('(' + c + '4:' + c + '="✓")');
  });
  if (cek.length) {
    H.getRange(huruf_(5 + kolomSesi.length) + '4').setFormula('=ARRAYFORMULA(IF($D$4:$D="","",' + cek.join('+') + '))');
    H.getRange(4, 5, H.getMaxRows() - 3, kolomSesi.length).setHorizontalAlignment('center').setFontColor('#15803d').setFontWeight('bold');
  }
  H.setFrozenRows(3); H.setFrozenColumns(2);

  /* ---------- PER_SESI (daftar hadir satu sesi, pilih dari dropdown) ---------- */
  var S = ss.getSheetByName(TAB.PER_SESI) || ss.insertSheet(TAB.PER_SESI);
  var pilihanLama = S.getRange('B1').getDisplayValue();
  S.clear(); S.getRange('B1').clearDataValidations();
  S.getRange('A1').setValue('Pilih sesi ▶').setFontWeight('bold');
  // Dropdown berisi NAMA sesi (mis. "Day 1 - Screening 1"), lebih jelas daripada kode. Kode dicari di C1 untuk rumus.
  var namaSesi = sesi.map(function (x) { return x.nama || x.kode; });
  var lama = namaSesi.indexOf(pilihanLama) >= 0 ? pilihanLama : (kolomSesi.indexOf(pilihanLama) >= 0 ? namaSesi[kolomSesi.indexOf(pilihanLama)] : '');
  var b1 = S.getRange('B1');
  if (namaSesi.length) b1.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(namaSesi, true).setAllowInvalid(false).build());
  b1.setValue(lama || namaSesi[0] || '').setFontWeight('bold').setFontSize(14).setBackground('#fef3c7');
  S.getRange('C1').setFormula('=IFERROR(INDEX(SESI!A2:A,MATCH(B1,SESI!B2:B,0)),"")').setFontColor('#9ca3af');
  S.getRange('D1').setValue('← klik sel kuning, pilih sesi dari daftar').setFontColor('#9ca3af').setFontStyle('italic');
  S.getRange('A2').setValue('Kedatangan (orang unik)');
  S.getRange('B2').setFormula('=IFERROR(ROWS(UNIQUE(FILTER(SCAN!C2:C,SCAN!F2:F=$C$1,(SCAN!I2:I="MASUK")+(SCAN!I2:I="MANUAL")+(SCAN!I2:I="OTOMATIS"),SCAN!K2:K=' + MODE + '))),0)').setFontWeight('bold');
  S.getRange('A4:F4').setValues([['waktu scan', 'nama', 'token', 'status', 'perangkat', 'id peserta']])
    .setFontWeight('bold').setBackground('#1f2937').setFontColor('#ffffff');
  S.getRange('A5').setFormula('=IFERROR(SORT(FILTER({SCAN!A2:A,SCAN!E2:E,SCAN!C2:C,SCAN!I2:I,SCAN!J2:J,SCAN!D2:D},SCAN!F2:F=$C$1,SCAN!K2:K=' + MODE +
    ',SCAN!I2:I<>"TIDAK DIKENAL"),1,TRUE),"Belum ada scan di sesi ini")');
  S.getRange('A5:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  S.setFrozenRows(4);
  S.setColumnWidth(1, 170); S.setColumnWidth(2, 220);

  perbandingan_(ss, MODE);
}

/* ---------- PERBANDINGAN (GForm vs tiket QR) ---------- */
function perbandingan_(ss, MODE) {
  var B = ss.getSheetByName(TAB.PERBANDINGAN) || ss.insertSheet(TAB.PERBANDINGAN);
  B.clear(); B.clearNotes();
  var tulis = function (a1, v) { var c = B.getRange(a1); if (String(v).charAt(0) === '=') c.setFormula(v); else c.setValue(v); return c; };
  var judul = function (r, t, lebar) {
    B.getRange(r, 1, 1, lebar || 6).setBackground('#1f2937').setFontColor('#ffffff').setFontWeight('bold');
    B.getRange(r, 1).setValue(t);
  };
  var hadir = '((SCAN!$I$2:$I="MASUK")+(SCAN!$I$2:$I="MANUAL")+(SCAN!$I$2:$I="OTOMATIS"))';
  var caraScan = 'IFERROR(VLOOKUP(SCAN!$C$2:$C,PESERTA!$B$2:$H,7,FALSE),"")';
  var modeS = 'SCAN!$K$2:$K=' + MODE;

  tulis('A1', '="Perbandingan GForm vs Tiket QR · mode "&' + MODE).setFontSize(16).setFontWeight('bold');
  tulis('A2', 'Terisi otomatis. Durasi layanan = dari petugas mulai mengetik (cari / daftar / token) sampai check-in dikirim. ' +
    'Jeda antre = selang dari hasil scan sebelumnya di HP yang sama (hanya ≤ 2 menit = saat ada antrean). Scan kamera tidak punya durasi ketik, jadi bandingkan lewat jeda antre.')
    .setFontStyle('italic').setFontColor('#6b7280').setWrap(true);
  B.getRange('A2:F2').merge(); B.setRowHeight(2, 48);

  /* 1. Per jalur check-in */
  judul(4, '1. WAKTU DI MEJA PINTU (check-in pertama: 🟢 MASUK + 🔵 MANUAL)');
  B.getRange('A5:F5').setValues([['jalur', 'check-in', 'median durasi layanan (dtk)', 'median jeda antre (dtk)', 'sampel jeda', '≈ orang / menit / meja']])
    .setFontWeight('bold').setBackground('#e5e7eb').setWrap(true);
  var jalur = [
    ['📷 Scan QR (kamera)', 'SCAN!$L$2:$L="kamera"'],
    ['⌨️ Token diketik', 'SCAN!$L$2:$L="ketik"'],
    ['🔎 Cari manual · pendaftar GForm', '(SCAN!$L$2:$L="cari")*(' + caraScan + '="gform")'],
    ['🔎 Cari manual · lainnya (QR hilang dll.)', '(SCAN!$L$2:$L="cari")*(' + caraScan + '<>"gform")'],
    ['📝 Daftar oleh petugas', 'SCAN!$L$2:$L="daftar"']
  ];
  jalur.forEach(function (j, i) {
    var r = 6 + i, sy = modeS + ',' + hadir + ',' + j[1];
    B.getRange(r, 1).setValue(j[0]);
    B.getRange(r, 2).setFormula('=IFERROR(ROWS(FILTER(SCAN!$C$2:$C,' + sy + ')),0)');
    B.getRange(r, 3).setFormula('=IFERROR(MEDIAN(FILTER(SCAN!$M$2:$M,' + sy + ',SCAN!$M$2:$M<>""))/1000,"-")');
    B.getRange(r, 4).setFormula('=IFERROR(MEDIAN(FILTER(SCAN!$N$2:$N,' + sy + ',SCAN!$N$2:$N>0,SCAN!$N$2:$N<=120000))/1000,"-")');
    B.getRange(r, 5).setFormula('=IFERROR(ROWS(FILTER(SCAN!$N$2:$N,' + sy + ',SCAN!$N$2:$N>0,SCAN!$N$2:$N<=120000)),0)');
    B.getRange(r, 6).setFormula('=IF(ISNUMBER(D' + r + '),60/D' + r + ',"-")');
  });
  B.getRange('C6:D10').setNumberFormat('0.0'); B.getRange('F6:F10').setNumberFormat('0.0');
  tulis('A11', 'Scan tanpa data jalur (sebelum pembaruan) tidak dihitung di tabel ini. Angka valid kalau sampel ≥ 20 per jalur — cocokkan dengan stopwatch relawan.')
    .setFontStyle('italic').setFontColor('#6b7280');

  /* 2. GForm */
  var st = {};
  try { st = JSON.parse(PropertiesService.getDocumentProperties().getProperty('gform_stat_' + (bacaPengaturan_().MODE || 'UJI')) || '{}'); } catch (e) {}
  var ada = st && st.waktu;
  judul(13, '2. PENDAFTAR GFORM' + (ada ? ' (statistik data per impor terakhir ' + st.waktu + ')' : ' (belum pernah diimpor)'), 2);
  var G = [
    ['Respons di tab GFORM', ada ? st.total : '-'],
    ['Peserta hasil impor', '=COUNTIFS(PESERTA!J2:J,' + MODE + ',PESERTA!H2:H,"gform")'],
    ['Dobel di GForm (orang sama isi >1×)', ada ? st.dobel : '-'],
    ['Nama kosong (dilewati)', ada ? st.nama_kosong : '-'],
    ['WA kosong', ada ? st.wa_kosong : '-'],
    ['WA tidak valid', ada ? st.wa_invalid : '-'],
    ['Hadir (orang unik)', '=IFERROR(ROWS(UNIQUE(FILTER(SCAN!$C$2:$C,' + modeS + ',' + hadir + ',' + caraScan + '="gform"))),0)'],
    ['% hadir (show-up rate)', '=IF(N(B15)=0,"-",B20/B15)'],
    ['Mengaku daftar GForm tapi tidak ketemu → didaftarkan petugas', '=COUNTIFS(PESERTA!J2:J,' + MODE + ',PESERTA!H2:H,"petugas-gform")']
  ];
  G.forEach(function (g, i) { B.getRange(14 + i, 1).setValue(g[0]); tulis('B' + (14 + i), g[1]); });
  B.getRange('B21').setNumberFormat('0%');

  /* 3. Sistem tiket QR */
  var judulP = pastikanKolomPeserta_([KOLOM_DURASI_ISI]);
  var d = huruf_(judulP.indexOf(KOLOM_DURASI_ISI) + 1);
  var dobel = 0;
  try { dobel = Number(PropertiesService.getDocumentProperties().getProperty('dobel_' + (bacaPengaturan_().MODE || 'UJI')) || 0); } catch (e) {}
  judul(24, '3. TIKET QR (daftar sendiri di HP)', 2);
  var Q = [
    ['Daftar sendiri di tempat', '=COUNTIFS(PESERTA!J2:J,' + MODE + ',PESERTA!H2:H,"di tempat")'],
    ['Daftar sendiri sebelum hari H (link QR tersebar)', '=COUNTIFS(PESERTA!J2:J,' + MODE + ',PESERTA!H2:H,"pra-acara")'],
    ['Median waktu isi form di HP (dtk)', '=IFERROR(MEDIAN(FILTER(PESERTA!' + d + '2:' + d + ',PESERTA!J2:J=' + MODE + ',PESERTA!' + d + '2:' + d + '<>""))/1000,"-")'],
    ['WA tidak valid tersimpan', '0 (ditolak saat mengisi)'],
    ['Percobaan daftar dobel → dikembalikan ke tiket lama (per laporan diperbarui)', dobel]
  ];
  Q.forEach(function (q, i) { B.getRange(25 + i, 1).setValue(q[0]); tulis('B' + (25 + i), q[1]); });
  B.getRange('B27').setNumberFormat('0.0');

  /* 4. Kedatangan per jam per jalur */
  judul(31, '4. KEDATANGAN PER JAM PER JALUR (lihat jam puncak)');
  tulis('A32', '=IFERROR(QUERY(SCAN!A1:N,"select toDate(A), hour(A), count(C) where (I = \'MASUK\' or I = \'MANUAL\') and K = \'"&' + MODE +
    '&"\' and L <> \'\' group by toDate(A), hour(A) pivot L label toDate(A) \'tanggal\', hour(A) \'jam\'",1),"belum ada data")');
  B.getRange('A33:A200').setNumberFormat('yyyy-mm-dd');

  B.setColumnWidth(1, 330); B.setColumnWidth(2, 110); B.setColumnWidth(3, 130); B.setColumnWidth(4, 130); B.setColumnWidth(5, 90); B.setColumnWidth(6, 120);
  B.setFrozenRows(1);
}
