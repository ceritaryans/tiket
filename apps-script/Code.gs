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
  PENGATURAN: 'PENGATURAN', SESI: 'SESI', PESERTA: 'PESERTA', SCAN: 'SCAN', ARSIP: 'ARSIP_UJI'
};
var KOLOM = {
  PENGATURAN: ['kunci', 'nilai', 'keterangan'],
  SESI: ['kode', 'nama', 'tanggal', 'jam_mulai', 'jam_selesai', 'kuota'],
  PESERTA: ['id', 'token', 'nama', 'nama_normal', 'wa_normal', 'wa_masked', 'waktu_daftar', 'cara_daftar', 'persetujuan', 'mode'],
  SCAN: ['waktu', 'scan_id', 'token', 'id_peserta', 'nama', 'sesi_dipilih', 'sesi_menurut_jadwal', 'cocok', 'status', 'perangkat', 'mode'],
  ARSIP: ['waktu_arsip', 'tab_asal', 'kolom_1', 'kolom_2', 'kolom_3', 'kolom_4', 'kolom_5', 'kolom_6', 'kolom_7', 'kolom_8', 'kolom_9', 'kolom_10', 'kolom_11']
};
var ALFABET_TOKEN = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789'; // tanpa 0/O/1/I/L

/* ===================== MENU ===================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Ticketing')
    .addItem('Setup (buat/lengkapi tab)', 'setup')
    .addItem('Isi data contoh', 'isiDataContoh')
    .addItem('Reset sandbox (pindah data UJI ke ARSIP_UJI)', 'resetSandbox')
    .addSeparator()
    .addItem('Lihat PIN petugas', 'lihatPin')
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
    ['KOLOM_TAMBAHAN', '', 'Disiapkan, belum dipakai']
  ];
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
  scan.getRange('B:K').setNumberFormat('@');
  scan.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');

  var arsip = siapkanTab_(ss, TAB.ARSIP, KOLOM.ARSIP);
  arsip.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');

  // Hapus tab bawaan kosong (Sheet1 / Lembar1)
  var milikKita = Object.keys(TAB).map(function (k) { return TAB[k]; });
  ss.getSheets().forEach(function (sh) {
    if (milikKita.indexOf(sh.getName()) < 0 && sh.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sh);
  });
  ss.setActiveSheet(pengaturan);

  var p = bacaPengaturan_();
  tampilkan_('Setup selesai ✅\n\nTab dibuat: PENGATURAN, SESI, PESERTA, SCAN, ARSIP_UJI.\nMODE: ' + p.MODE +
    '\nPIN petugas: ' + p.PIN_PETUGAS + '\n\nLangkah berikut: Deploy → New deployment → Web app.');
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
  var lokal = wa.indexOf('62') === 0 ? '0' + wa.slice(2) : wa;
  return lokal.slice(0, 4) + '****' + lokal.slice(-4);
}

function rapikanNama_(s) {
  var n = String(s || '').replace(/\s+/g, ' ').trim().slice(0, 80);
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
    var aksi = req.aksi;
    if (aksi === 'info') return json_(info_());
    if (aksi === 'daftar') return json_(daftar_(req));
    if (aksi === 'cekpin') return json_(cekPin_(req.pin));
    if (aksi === 'scan') return json_(scan_(req));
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
    mode: p.MODE || 'UJI',
    teks_persetujuan: p.TEKS_PERSETUJUAN || '',
    buka_pintu_menit: Number(p.BUKA_PINTU_MENIT) || 30,
    sesi: bacaSesi_()
  };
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

  // Rate-limit ringan
  var cache = CacheService.getScriptCache();
  var kWa = 'rl_wa_' + wa, kAll = 'rl_all';
  var nWa = Number(cache.get(kWa) || 0), nAll = Number(cache.get(kAll) || 0);
  if (nWa >= 15 || nAll >= 120) return { ok: false, pesan: 'Terlalu banyak percobaan. Coba lagi beberapa menit lagi.' };
  cache.put(kWa, String(nWa + 1), 600);
  cache.put(kAll, String(nAll + 1), 60);

  return denganKunci_(function () { return simpanPeserta_(nama, wa, null); });
}

function simpanPeserta_(nama, wa, caraPaksa) {
  var p = bacaPengaturan_();
  var mode = p.MODE || 'UJI';
  var sh = sheet_(TAB.PESERTA);
  var nn = namaNormal_(nama);
  var data = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, KOLOM.PESERTA.length).getValues() : [];

  for (var i = 0; i < data.length; i++) {
    var r = data[i];
    if (String(r[4]) === wa && String(r[3]) === nn && String(r[9]) === mode) {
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

  sh.appendRow([id, token, nama, nn, wa, maskWa_(wa), now, cara, 'Y', mode]);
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
    return catatScan_(token, String(req.sesi || ''), scanId, String(req.perangkat || '').slice(0, 40), new Date());
  });
  if (hasil.ok && scanId) cache.put('sid_' + scanId, JSON.stringify(hasil), 21600);
  return hasil;
}

function catatScan_(token, sesiDipilih, scanId, perangkat, now) {
  var p = bacaPengaturan_();
  var mode = p.MODE || 'UJI';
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

  var shS = sheet_(TAB.SCAN), status, pertama = null;
  if (!peserta) {
    status = 'TIDAK DIKENAL';
  } else {
    status = 'MASUK';
    if (shS.getLastRow() > 1) {
      var ds = shS.getRange(2, 1, shS.getLastRow() - 1, KOLOM.SCAN.length).getValues();
      for (var j = 0; j < ds.length; j++) {
        var r = ds[j];
        if (r[2] === token && r[5] === sesiDipilih && r[8] === 'MASUK' && String(r[10]) === mode) {
          status = 'SUDAH MASUK';
          pertama = Utilities.formatDate(new Date(r[0]), TZ, 'HH:mm');
          break;
        }
      }
    }
  }

  var cocok = sesiDipilih === sesiJadwal ? 'Y' : 'T';
  shS.appendRow([now, scanId, token, peserta ? peserta.id : '', peserta ? peserta.nama : '',
    sesiDipilih, sesiJadwal, cocok, status, perangkat, mode]);

  return {
    ok: true, status: status, token: token, nama: peserta ? peserta.nama : '',
    sesi: sesiDipilih, sesi_jadwal: sesiJadwal, cocok: cocok, pertama_masuk: pertama, mode: mode
  };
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
  var hasil = denganKunci_(function () {
    var token = orang.map(function (o) { return simpanPeserta_(rapikanNama_('Contoh ' + o[0]), normalWa_(o[1]), 'pra-acara').token; });
    var now = new Date(), s1 = sesi[0].kode, s2 = sesi[1].kode;
    for (var i = 0; i < 6; i++) catatScan_(token[i], s1, 'contoh-' + Utilities.getUuid(), 'contoh', now);
    catatScan_(token[0], s1, 'contoh-' + Utilities.getUuid(), 'contoh', now);          // SUDAH MASUK
    catatScan_(token[6], s2, 'contoh-' + Utilities.getUuid(), 'contoh', now);
    catatScan_(token[7], s2, 'contoh-' + Utilities.getUuid(), 'contoh', now);
    catatScan_('KFK-ZZZZZZ', s2, 'contoh-' + Utilities.getUuid(), 'contoh', now);       // TIDAK DIKENAL
    return { ok: true };
  });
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
  var hasil = denganKunci_(function () {
    var arsip = sheet_(TAB.ARSIP), now = new Date(), total = 0;
    [[TAB.PESERTA, KOLOM.PESERTA.length, 9], [TAB.SCAN, KOLOM.SCAN.length, 10]].forEach(function (cfg) {
      var sh = sheet_(cfg[0]);
      if (sh.getLastRow() < 2) return;
      var rng = sh.getRange(2, 1, sh.getLastRow() - 1, cfg[1]);
      var data = rng.getValues();
      var uji = data.filter(function (r) { return String(r[cfg[2]]) === 'UJI'; });
      var sisa = data.filter(function (r) { return String(r[cfg[2]]) !== 'UJI'; });
      if (!uji.length) return;
      var baris = uji.map(function (r) {
        var row = [now, cfg[0]].concat(r);
        while (row.length < KOLOM.ARSIP.length) row.push('');
        return row;
      });
      arsip.getRange(arsip.getLastRow() + 1, 1, baris.length, KOLOM.ARSIP.length).setValues(baris);
      rng.clearContent();
      if (sisa.length) sh.getRange(2, 1, sisa.length, cfg[1]).setValues(sisa);
      total += uji.length;
    });
    return { ok: true, total: total };
  });
  tampilkan_(hasil.ok ? 'Reset selesai: ' + hasil.total + ' baris UJI dipindah ke ARSIP_UJI.' : hasil.pesan);
}
