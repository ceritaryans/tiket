// Modul kamera + pembaca QR. Pakai BarcodeDetector bila ada (Android Chrome),
// selain itu jsQR (vendor/jsQR.js) — jalan di iPhone Safari juga.
// iPhone/iPad SELALU jsQR: BarcodeDetector di Safari bisa ada tapi tidak pernah menemukan QR (tanpa error) → scanner diam.
// Pengaman: kalau BarcodeDetector diam > 2 detik, jsQR ikut membaca bergantian.
(function () {
  var stream = null, video = null, timer = null, detector = null, canvas, ctx, busy = false;
  var mesin = '', mulaiBaca = 0, terakhirKetemu = 0, giliran = 0;
  var diIOS = /iPhone|iPad|iPod/.test(navigator.userAgent || '') || (/Macintosh/.test(navigator.userAgent || '') && navigator.maxTouchPoints > 1);

  function pilihDetector() {
    // ?mesin=jsqr di URL → paksa jsQR (untuk menguji jalur iPhone di Android).
    if (/[?&]mesin=jsqr/.test(location.search)) return Promise.resolve(null);
    if (diIOS) return Promise.resolve(null);
    if (!('BarcodeDetector' in window)) return Promise.resolve(null);
    try {
      return window.BarcodeDetector.getSupportedFormats()
        .then(function (f) { return f.indexOf('qr_code') >= 0 ? new window.BarcodeDetector({ formats: ['qr_code'] }) : null; })
        .catch(function () { return null; });
    } catch (e) { return Promise.resolve(null); }
  }

  /** jsQR pada satu frame. Bergantian: seluruh gambar (diperkecil) dan bagian tengah (diperbesar, untuk QR kecil/jauh). */
  function bacaJsqr(onCode) {
    var w = video.videoWidth, h = video.videoHeight;
    if (!w || !h || !window.jsQR) return false;
    giliran++;
    var sx = 0, sy = 0, sw = w, sh = h;
    if (giliran % 2 === 0) { var sisi = Math.round(Math.min(w, h) * 0.7); sx = Math.round((w - sisi) / 2); sy = Math.round((h - sisi) / 2); sw = sh = sisi; }
    var s = Math.min(1, 720 / Math.max(sw, sh));
    canvas.width = Math.round(sw * s); canvas.height = Math.round(sh * s);
    ctx.drawImage(video, sx, sy, sw, sh, 0, 0, canvas.width, canvas.height);
    var img = ctx.getImageData(0, 0, canvas.width, canvas.height);
    var code = window.jsQR(img.data, img.width, img.height, { inversionAttempts: 'attemptBoth' });
    if (code && code.data) { terakhirKetemu = Date.now(); onCode(code.data, 'jsqr'); return true; }
    return false;
  }

  function bacaFrame(onCode) {
    if (!video || video.readyState < 2 || busy) return;
    busy = true;
    if (detector) {
      detector.detect(video).then(function (r) {
        if (r && r.length && r[0].rawValue) { terakhirKetemu = Date.now(); busy = false; onCode(r[0].rawValue, 'native'); return; }
        // Pembaca bawaan diam > 2 detik sejak mulai/terakhir ketemu → jsQR ikut membaca (bergantian, hemat baterai)
        if (Date.now() - Math.max(mulaiBaca, terakhirKetemu) > 2000 && giliran++ % 2 === 0) { try { bacaJsqr(onCode); } catch (e) {} }
        busy = false;
      }).catch(function () { busy = false; detector = null; mesin = 'jsqr'; });
      return;
    }
    try { bacaJsqr(onCode); } catch (e) {}
    busy = false;
  }

  window.Kamera = {
    // Wajib dipanggil dari klik tombol (gesture pengguna) — syarat iPhone.
    mulai: function (videoEl, onCode) {
      if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
        return Promise.reject(new Error('Browser ini tidak mendukung kamera. Buka di Chrome (Android) atau Safari (iPhone), lewat https.'));
      }
      video = videoEl;
      video.setAttribute('playsinline', ''); video.setAttribute('muted', ''); video.muted = true;
      canvas = canvas || document.createElement('canvas');
      ctx = ctx || canvas.getContext('2d', { willReadFrequently: true });
      // Batas waktu: kalau kamera tidak merespons (biasanya dipegang tab/aplikasi lain), jangan macet selamanya.
      var habis = false;
      var batas = new Promise(function (_, gagal) {
        setTimeout(function () {
          habis = true;
          gagal(new Error('Kamera tidak merespons dalam 12 detik. Biasanya kamera masih dipakai tab lain (scanner / uji kamera) atau aplikasi lain. ' +
            'Tutup tab & aplikasi itu, lalu reload halaman ini. Cek juga izin kamera: ikon gembok di address bar → Izin → Kamera → Izinkan.'));
        }, 12000);
      });
      var buka = navigator.mediaDevices.getUserMedia({
        audio: false,
        video: { facingMode: { ideal: 'environment' }, width: { ideal: 1280 }, height: { ideal: 720 } }
      }).then(function (s) {
        if (habis) { s.getTracks().forEach(function (t) { t.stop(); }); throw new Error('dibatalkan'); } // datang telat → lepas lagi
        stream = s; video.srcObject = s;
        // play() bisa "interrupted by a new load request" (AbortError) di sebagian HP → coba sekali lagi.
        return video.play().catch(function (e) {
          if (e && e.name === 'AbortError' && stream === s) {
            return new Promise(function (ok) { setTimeout(ok, 300); }).then(function () { return video.play(); });
          }
          throw e;
        });
      });
      return Promise.race([buka, batas]).then(pilihDetector).then(function (d) {
        detector = d; mesin = d ? 'native' : 'jsqr'; mulaiBaca = Date.now(); terakhirKetemu = 0;
        clearInterval(timer);
        timer = setInterval(function () { bacaFrame(onCode); }, 150);
        return mesin;
      });
    },
    berhenti: function () {
      clearInterval(timer); timer = null;
      if (stream) stream.getTracks().forEach(function (t) { t.stop(); });
      stream = null;
      if (video) video.srcObject = null;
    },
    aktif: function () { return !!stream; },
    mesin: function () { return mesin; }
  };
})();
