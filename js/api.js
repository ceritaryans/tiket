// Panggilan ke Apps Script: POST text/plain (tanpa preflight CORS), retry sekali bila server sibuk / jaringan gagal.
(function () {
  function kirim(data) {
    return fetch(window.TIKET_API, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(data),
      redirect: 'follow'
    }).then(function (r) {
      if (!r.ok) throw new Error('HTTP ' + r.status);
      return r.json();
    });
  }
  window.api = function (data) {
    if (window.TIKET_UJI) data.uji = true; // link uji: server selalu mencatat sebagai UJI
    if (!window.TIKET_API || window.TIKET_API.indexOf('https://') !== 0) {
      return Promise.reject(new Error('URL server belum diisi (js/config.js).'));
    }
    return kirim(data).then(function (res) {
      if (res && res.kode === 'SIBUK') return kirim(data);
      return res;
    }, function () {
      return new Promise(function (ok) { setTimeout(ok, 800); }).then(function () { return kirim(data); });
    });
  };
  window.simpan = {
    get: function (k) { try { return localStorage.getItem(k); } catch (e) { return null; } },
    set: function (k, v) { try { localStorage.setItem(k, v); } catch (e) {} },
    del: function (k) { try { localStorage.removeItem(k); } catch (e) {} }
  };
  window.inAppBrowser = function () {
    return /FBAN|FBAV|Instagram|WhatsApp|Line\/|; wv\)|MicroMessenger|TikTok/i.test(navigator.userAgent || '');
  };
})();
