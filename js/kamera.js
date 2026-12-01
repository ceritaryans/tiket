// Modul kamera + pembaca QR. Pakai BarcodeDetector bila ada (Android Chrome),
// selain itu jsQR (vendor/jsQR.js) — jalan di iPhone Safari juga.
(function () {
  var stream = null, video = null, timer = null, detector = null, canvas, ctx, busy = false;

  function pilihDetector() {
    // ?mesin=jsqr di URL → paksa jsQR (untuk menguji jalur iPhone di Android).
    if (/[?&]mesin=jsqr/.test(location.search)) return Promise.resolve(null);
    if (!('BarcodeDetector' in window)) return Promise.resolve(null);
    try {
      return window.BarcodeDetector.getSupportedFormats()
        .then(function (f) { return f.indexOf('qr_code') >= 0 ? new window.BarcodeDetector({ formats: ['qr_code'] }) : null; })
        .catch(function () { return null; });
    } catch (e) { return Promise.resolve(null); }
  }

  function bacaFrame(onCode) {
    if (!video || video.readyState < 2 || busy) return;
    busy = true;
    if (detector) {
      detector.detect(video).then(function (r) {
        busy = false;
        if (r && r.length && r[0].rawValue) onCode(r[0].rawValue, 'native');
      }).catch(function () { busy = false; detector = null; });
      return;
    }
    var w = video.videoWidth, h = video.videoHeight;
    if (!w || !h) { busy = false; return; }
    var s = Math.min(1, 640 / Math.max(w, h));
    canvas.width = Math.round(w * s); canvas.height = Math.round(h * s);
    ctx.drawImage(video, 0, 0, canvas.width, canvas.height);
    var img = ctx.getImageData(0, 0, canvas.width, canvas.height);
    var code = window.jsQR(img.data, img.width, img.height, { inversionAttempts: 'dontInvert' });
    busy = false;
    if (code && code.data) onCode(code.data, 'jsqr');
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
        detector = d;
        clearInterval(timer);
        timer = setInterval(function () { bacaFrame(onCode); }, 150);
        return d ? 'native' : 'jsqr';
      });
    },
    berhenti: function () {
      clearInterval(timer); timer = null;
      if (stream) stream.getTracks().forEach(function (t) { t.stop(); });
      stream = null;
      if (video) video.srcObject = null;
    },
    aktif: function () { return !!stream; }
  };
})();
