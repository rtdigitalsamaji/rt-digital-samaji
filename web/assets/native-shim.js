/*!
 * native-shim.js - Jembatan fitur native untuk APK Android (Capacitor).
 * Di browser biasa file ini tidak melakukan apa-apa. Di APK ia:
 *  - mengganti window.open / cetak PDF / unduh file dengan penyimpanan langsung ke Download/RT Digital
 *  - membuka WhatsApp & tautan eksternal lewat aplikasi bawaan HP
 *  - memberi pilihan Kamera/Galeri saat unggah foto bukti
 *  - menangani tombol Back, splash screen, dan notifikasi push (FCM)
 */
(function (global) {
  'use strict';
  var started = false;

  function isNative() {
    try { return !!(global.Capacitor && global.Capacitor.isNativePlatform && global.Capacitor.isNativePlatform()); }
    catch (e) { return false; }
  }
  function start() { if (started || !isNative()) return; started = true; try { init(); } catch (e) { if (global.console) console.error('[native-shim]', e); } }

  start();
  document.addEventListener('DOMContentLoaded', start);
  global.addEventListener('load', start);
  var tries = 0, iv = setInterval(function () { start(); if (started || ++tries > 50) clearInterval(iv); }, 100);

  function init() {
    var Cap = global.Capacitor;
    var NT = Cap.registerPlugin('NativeTools');
    var noop = function () {};
    var rtBlobs = {};            // registry blob URL -> Blob
    var appVersion = '1.0';
    try { NT.appInfo().then(function (i) { if (i && i.versionName) appVersion = i.versionName; }); } catch (e) {}

    function toast(icon, title) {
      if (global.Swal && Swal.fire) { Swal.fire({ toast: true, position: 'top', icon: icon, title: title, showConfirmButton: false, timer: 3500 }); }
    }

    // ---------------------------------------------------------------- tautan eksternal
    function openExternal(url) {
      var u = String(url || '');
      try { u = new URL(u, global.location.href).href; } catch (e) {}
      return NT.openExternal({ url: u }).catch(function (err) {
        if (global.Swal) Swal.fire('Tidak dapat membuka', (err && err.message) || 'Tidak ada aplikasi untuk membuka tautan ini.', 'warning');
      });
    }

    // WebView Android tidak selalu meneruskan klik <a target="_blank"> ke window.open.
    // Tangkap tautan WhatsApp secara eksplisit agar tombol WA kartu iuran bekerja di APK.
    document.addEventListener('click', function (e) {
      var a = e.target && e.target.closest ? e.target.closest('a[href]') : null;
      if (!a) return;
      var href = a.getAttribute('href') || '';
      if (!/^(https?:\/\/(?:wa\.me|api\.whatsapp\.com|web\.whatsapp\.com)\/|whatsapp:\/\/)/i.test(href)) return;
      e.preventDefault();
      e.stopPropagation();
      if (e.stopImmediatePropagation) e.stopImmediatePropagation();
      openExternal(href);
    }, true);

    // ---------------------------------------------------------------- cetak -> PDF langsung tersimpan (tanpa dialog/jendela)
    // Default: PDF dibuat di halaman (web-pdf.js) lalu disimpan ke Download/RT Digital.
    // Dialog cetak Android hanya dipakai bila RT_CONFIG.NATIVE_PDF_MODE = 'print'.
    var lastPrintAt = 0;
    function titleOf(html) { var m = /<title[^>]*>([\s\S]*?)<\/title>/i.exec(html || ''); return (m && m[1].replace(/<[^>]+>/g, '').trim()) || 'Dokumen RT Digital'; }
    function nativePrint(html, name) {
      var now = Date.now();
      if (now - lastPrintAt < 3000) return;       // cegah dialog ganda
      lastPrintAt = now;
      NT.printHtml({ html: html, name: name || titleOf(html) }).catch(function (err) {
        lastPrintAt = 0;
        if (global.Swal) Swal.fire('Gagal mencetak', (err && err.message) || String(err), 'error');
      });
    }
    global.RTNativePrint = function (html) { nativePrint(html); };
    function outputHtml(html, name) {
      var mode = (global.RT_CONFIG && global.RT_CONFIG.NATIVE_PDF_MODE) || 'download';
      if (mode !== 'print' && global.RTPdf) global.RTPdf.render(html); else nativePrint(html, name);
    }
    function printWindow(w) {
      try { outputHtml('<!DOCTYPE html>' + w.document.documentElement.outerHTML, (w.document.title || '')); }
      catch (e) { if (global.Swal) Swal.fire('Gagal mencetak', e.message, 'error'); }
    }
    global.print = function () { printWindow(global); };

    // iframe (mis. overlay Laporan Bulanan): pasang print() native tiap kali contentWindow diakses
    try {
      var cwDesc = Object.getOwnPropertyDescriptor(HTMLIFrameElement.prototype, 'contentWindow');
      if (cwDesc && cwDesc.get) {
        Object.defineProperty(HTMLIFrameElement.prototype, 'contentWindow', {
          configurable: true,
          get: function () {
            var w = cwDesc.get.call(this);
            try { if (w && !w.__rtPrintPatched) { w.print = function () { printWindow(w); }; w.__rtPrintPatched = true; } } catch (e) {}
            return w;
          }
        });
      }
    } catch (e) {}

    // ---------------------------------------------------------------- window.open
    function makeFakeWindow() {
      var buf = [], timer = null;
      function schedule() {
        clearTimeout(timer);
        timer = setTimeout(function () { var h = buf.join(''); if (h) outputHtml(h); }, 300);
      }
      var doc = {
        open: function () { buf.length = 0; return doc; },
        write: function () { for (var i = 0; i < arguments.length; i++) buf.push(String(arguments[i])); },
        writeln: function () { doc.write.apply(null, arguments); buf.push('\n'); },
        close: function () { schedule(); },
        title: '', body: { appendChild: noop, innerHTML: '' }, head: { appendChild: noop },
        createElement: function (t) { return document.createElement(t); }
      };
      var loc = {};
      Object.defineProperty(loc, 'href', { get: function () { return ''; }, set: function (v) { if (v) openExternal(v); } });
      loc.replace = loc.assign = function (v) { if (v) openExternal(v); };
      var win = { document: doc, closed: false, focus: noop, blur: noop, onload: null, addEventListener: noop, removeEventListener: noop,
                  close: function () { win.closed = true; }, print: function () { schedule(); }, setTimeout: global.setTimeout.bind(global) };
      Object.defineProperty(win, 'location', { get: function () { return loc; }, set: function (v) { if (v) openExternal(v); } });
      return win;
    }
    function stubWindow() { return { closed: false, focus: noop, close: noop, document: { write: noop, close: noop, open: noop } }; }

    global.open = function (url, target) {
      var u = (url == null) ? '' : String(url);
      if (!u || u === 'about:blank') return makeFakeWindow();
      if (/^blob:/i.test(u) || /^data:/i.test(u)) { saveFromHref(u, 'dokumen-rt'); return stubWindow(); }
      var abs = u; try { abs = new URL(u, global.location.href); } catch (e) { abs = null; }
      if (abs && abs.origin === global.location.origin) {
        if (target === '_blank') { global.location.href = abs.href; return stubWindow(); }
        global.location.href = abs.href; return null;
      }
      openExternal(u);
      return stubWindow();
    };

    // ---------------------------------------------------------------- unduhan (blob:/data: -> file Android)
    var origCreate = URL.createObjectURL.bind(URL), origRevoke = URL.revokeObjectURL.bind(URL);
    URL.createObjectURL = function (obj) { var u = origCreate(obj); try { rtBlobs[u] = obj; } catch (e) {} return u; };
    URL.revokeObjectURL = function (u) { setTimeout(function () { delete rtBlobs[u]; try { origRevoke(u); } catch (e) {} }, 60000); };

    function blobToBase64(blob) {
      return new Promise(function (resolve, reject) {
        var r = new FileReader();
        r.onload = function () { var s = String(r.result || ''); resolve(s.substring(s.indexOf(',') + 1)); };
        r.onerror = function () { reject(new Error('Gagal membaca file.')); };
        r.readAsDataURL(blob);
      });
    }
    function guessMime(name) {
      var e = (String(name).split('.').pop() || '').toLowerCase();
      return ({ csv: 'text/csv', pdf: 'application/pdf', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg',
        xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', txt: 'text/plain', json: 'application/json' })[e] || 'application/octet-stream';
    }
    function dataUrlToBase64(href) {
      var i = href.indexOf(','); if (i < 0) return null;
      var head = href.substring(5, i), body = href.substring(i + 1);
      var mime = head.split(';')[0] || 'application/octet-stream';
      if (/;base64/i.test(head)) return { b64: body, mime: mime };
      return { b64: btoa(unescape(encodeURIComponent(decodeURIComponent(body)))), mime: mime };
    }
    function afterSave(res, name, mime) {
      var safe = String(name).replace(/[<>&]/g, '');
      // Penyimpanan selesai otomatis. Jangan membuka PDF atau dialog pratinjau;
      // cukup beri notifikasi ringan dan biarkan file berada di Download/RT Digital.
      if (!global.Swal) { toast('success', safe + ' tersimpan di Download/RT Digital'); return; }
      Swal.fire({ toast: true, position: 'bottom', icon: 'success', title: safe + ' tersimpan di Download/RT Digital',
        showConfirmButton: false, timer: 3500, timerProgressBar: true });
    }
    function saveB64(b64, name, mime) {
      return NT.saveFile({ base64: b64, filename: name, mime: mime }).then(function (res) { afterSave(res, name, mime); })
        .catch(function (err) { if (global.Swal) Swal.fire('Gagal menyimpan', (err && err.message) || String(err), 'error'); throw err; });
    }
    global.RTNativeSave = function (blob, name) { return blobToBase64(blob).then(function (b64) { return saveB64(b64, name, (blob && blob.type) || guessMime(name)); }); };
    // Bagikan Blob melalui Android Sharesheet; simpan dahulu agar mendapat content:// URI yang aman.
    global.RTNativeShare = function (blob, name, mime) {
      return blobToBase64(blob).then(function (b64) {
        return NT.saveFile({ base64: b64, filename: name || 'dokumen-rt', mime: mime || (blob && blob.type) || guessMime(name) });
      }).then(function (res) {
        if (!res || !res.uri) throw new Error('File berhasil dibuat tetapi alamat berbagi tidak tersedia.');
        return NT.shareFile({ uri: res.uri, mime: mime || (blob && blob.type) || guessMime(name) });
      }).catch(function (err) {
        if (global.Swal) Swal.fire('Gagal membagikan', (err && err.message) || String(err), 'error');
        throw err;
      });
    };
    function saveFromHref(href, name) {
      if (/^data:/i.test(href)) { var d = dataUrlToBase64(href); if (d) return saveB64(d.b64, name, d.mime); return; }
      var blob = rtBlobs[href];
      var p = blob ? Promise.resolve(blob) : fetch(href).then(function (r) { return r.blob(); });
      return p.then(function (b) { return blobToBase64(b).then(function (b64) { return saveB64(b64, name, b.type || guessMime(name)); }); })
        .catch(function (err) { if (global.Swal) Swal.fire('Gagal menyimpan', (err && err.message) || String(err), 'error'); });
    }
    function isDownloadAnchor(a) { return a && a.tagName === 'A' && a.hasAttribute('download') && /^(blob:|data:)/i.test(a.href || ''); }
    function anchorSave(a) { saveFromHref(a.href, a.getAttribute('download') || 'dokumen-rt'); }

    var origClick = HTMLAnchorElement.prototype.click;
    HTMLAnchorElement.prototype.click = function () { if (isDownloadAnchor(this)) { anchorSave(this); return; } return origClick.apply(this, arguments); };
    var origDispatch = EventTarget.prototype.dispatchEvent;
    HTMLAnchorElement.prototype.dispatchEvent = function (ev) {
      if (ev && ev.type === 'click' && isDownloadAnchor(this)) { anchorSave(this); return true; }
      return origDispatch.call(this, ev);
    };
    document.addEventListener('click', function (e) {
      var a = e.target && e.target.closest ? e.target.closest('a[download]') : null;
      if (a && isDownloadAnchor(a)) { e.preventDefault(); anchorSave(a); }
    }, true);

    // ---------------------------------------------------------------- unggah foto: pilih Kamera / Galeri
    document.addEventListener('click', function (e) {
      var t = e.target;
      if (!t || t.tagName !== 'INPUT' || t.type !== 'file') return;
      var acc = (t.getAttribute('accept') || '').toLowerCase();
      if (acc.indexOf('image') === -1 || t.dataset.rtPick === '1' || t.hasAttribute('capture') || !global.Swal) return;
      e.preventDefault(); e.stopPropagation();
      Swal.fire({ title: 'Pilih sumber foto', showDenyButton: true, showCancelButton: true,
        confirmButtonText: 'Kamera', denyButtonText: 'Galeri / File', cancelButtonText: 'Batal' }).then(function (r) {
        if (r.isConfirmed) t.setAttribute('capture', 'environment');
        else if (r.isDenied) t.removeAttribute('capture');
        else return;
        t.dataset.rtPick = '1';
        t.click();
        setTimeout(function () { delete t.dataset.rtPick; t.removeAttribute('capture'); }, 1500);
      });
    }, true);

    // ---------------------------------------------------------------- tombol Back & splash
    try {
      var App = Cap.registerPlugin('App');
      App.addListener('backButton', function (ev) {
        try {
          if (global.Swal && Swal.isVisible && Swal.isVisible()) { Swal.close(); return; }
          var m = document.querySelector('.modal.show');
          if (m && global.bootstrap) { var inst = bootstrap.Modal.getInstance(m); if (inst) { inst.hide(); return; } }
          var ov = document.getElementById('laporanOverlay'); if (ov) { ov.remove(); return; }
          var np = document.getElementById('notifPanel'); if (np && !np.classList.contains('d-none')) { np.classList.add('d-none'); return; }
          var sb = document.querySelector('.sidebar.active');
          if (sb && typeof global.toggleMobileSidebar === 'function') { global.toggleMobileSidebar(); return; }
        } catch (e) {}
        if (global.Swal) {
          Swal.fire({ title: 'Keluar dari aplikasi?', icon: 'question', showCancelButton: true, confirmButtonText: 'Keluar', cancelButtonText: 'Batal' })
            .then(function (r) { if (r.isConfirmed) App.exitApp(); });
        } else { App.exitApp(); }
      });
    } catch (e) {}
    try {
      var Splash = Cap.registerPlugin('SplashScreen');
      var hide = function () { try { Splash.hide({ fadeOutDuration: 250 }); } catch (e) {} };
      if (document.readyState === 'complete') hide(); else global.addEventListener('load', hide);
    } catch (e) {}

    // ---------------------------------------------------------------- notifikasi push (FCM)
    var currentToken = null, lastReg = '', pushReady = false, PN = null;

    function getSessionToken() {
      try { return currentToken || sessionStorage.getItem('auth_token') || sessionStorage.getItem('token') || ''; } catch (e) { return currentToken || ''; }
    }
    function registerWithServer() {
      var fcm = ''; try { fcm = localStorage.getItem('rt_fcm') || ''; } catch (e) {}
      var tok = getSessionToken();
      if (!fcm || !tok || !global.RTApi) return;
      var key = tok + '|' + fcm;
      if (key === lastReg) return;
      global.RTApi.call('registerPushToken', [tok, fcm, 'android', appVersion]).then(function (r) { if (r && r.success) lastReg = key; }).catch(noop);
    }

    function runPending() {
      var raw = null; try { raw = localStorage.getItem('rt_pending_link'); } catch (e) {}
      if (!raw) return;
      var p; try { p = JSON.parse(raw); } catch (e) { localStorage.removeItem('rt_pending_link'); return; }
      if (!p || Date.now() - p.ts > 15 * 60 * 1000) { localStorage.removeItem('rt_pending_link'); return; }
      var onDash = /dashboard(\.html)?\/?$/.test(global.location.pathname);
      if (!onDash) { if (getSessionToken()) global.location.href = 'dashboard.html'; return; }
      var n = 0, t = setInterval(function () {
        n++;
        if (global.Auth && Auth.isVerified && Auth.isVerified() && typeof global.showPage === 'function') {
          clearInterval(t); localStorage.removeItem('rt_pending_link');
          if (typeof global.handleNotifClick === 'function') global.handleNotifClick(p.page, p.id); else global.showPage(p.page);
        } else if (n > 40) { clearInterval(t); }
      }, 500);
    }

    function ensurePush() {
      if (pushReady) { registerWithServer(); return; }
      NT.pushAvailable().then(function (r) {
        if (!r || !r.available) return;           // Firebase belum dikonfigurasi pada APK ini
        pushReady = true;
        PN = Cap.registerPlugin('PushNotifications');
        PN.createChannel({ id: 'rt_default', name: 'Notifikasi RT Digital', description: 'Pembayaran, layanan, agenda, pengumuman',
                           importance: 4, visibility: 1, vibration: true }).catch(noop);
        PN.addListener('registration', function (t) { try { localStorage.setItem('rt_fcm', t.value); } catch (e) {} registerWithServer(); });
        PN.addListener('registrationError', function (e) { if (global.console) console.warn('Push registrationError', e); });
        PN.addListener('pushNotificationReceived', function (n) {
          if (typeof global.generateNotifications === 'function') global.generateNotifications();
          toast('info', (n && n.title) || 'Notifikasi baru');
        });
        PN.addListener('pushNotificationActionPerformed', function (a) {
          var d = (a && a.notification && a.notification.data) || {};
          try { localStorage.setItem('rt_pending_link', JSON.stringify({ page: d.link_page || 'dashboard', id: d.id_notif || '', ts: Date.now() })); } catch (e) {}
          runPending();
        });
        return PN.checkPermissions().then(function (p) {
          if (p.receive === 'prompt' || p.receive === 'prompt-with-rationale') return PN.requestPermissions();
          return p;
        }).then(function (p) { if (p && p.receive === 'granted') return PN.register(); });
      }).catch(function (e) { if (global.console) console.warn('Push init gagal', e); });
    }

    global.addEventListener('rt:login', function (e) { currentToken = e.detail && e.detail.token; ensurePush(); registerWithServer(); });
    global.addEventListener('rt:logout', function () {
      var fcm = ''; try { fcm = localStorage.getItem('rt_fcm') || ''; } catch (e) {}
      if (fcm && global.RTApi) global.RTApi.call('unregisterPushToken', [fcm]).catch(noop);
      currentToken = null; lastReg = '';
    });

    if (getSessionToken()) ensurePush();         // halaman dimuat ulang saat sudah login
    runPending();
  }
})(window);
