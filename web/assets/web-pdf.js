/*!
 * web-pdf.js - Cetak PDF tanpa pop-up: HTML laporan -> file PDF yang langsung terunduh.
 *
 * Semua menu cetak di aplikasi memakai pola  window.open('', '_blank') + document.write(html).
 * File ini mengganti pola itu dengan pembuatan PDF di halaman sendiri (html2canvas + jsPDF):
 *   - Web  : file PDF langsung diunduh (pdf.save). Pop-up tidak pernah dibuka.
 *   - APK  : file PDF langsung disimpan ke Download/RT Digital lewat RTNativeSave (native-shim.js).
 *            Tidak ada dialog cetak, tidak ada jendela pratinjau.
 *
 * Pustaka html2canvas & jsPDF dimuat otomatis bila belum ada di halaman (mis. index.html).
 * Dialog cetak Android hanya dipakai bila RT_CONFIG.NATIVE_PDF_MODE = 'print' (opsional),
 * atau sebagai pilihan cadangan bila pembuatan PDF gagal.
 */
(function (g) {
  'use strict';
  var origOpen = g.open ? g.open.bind(g) : null;
  var lastHtml = '', lastAt = 0;

  var LIBS = {
    html2canvas: 'https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js',
    jspdf: 'https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js'
  };

  function isNative() { try { return !!(g.Capacitor && g.Capacitor.isNativePlatform && g.Capacitor.isNativePlatform()); } catch (e) { return false; } }
  function libsReady() { return !!(g.html2canvas && g.jspdf && g.jspdf.jsPDF); }

  function loadScript(src) {
    return new Promise(function (res, rej) {
      var s = document.createElement('script');
      s.src = src; s.async = true;
      s.onload = function () { res(); };
      s.onerror = function () { rej(new Error('Gagal memuat pustaka PDF. Periksa koneksi internet lalu coba lagi.')); };
      document.head.appendChild(s);
    });
  }
  function ensureLibs() {
    if (libsReady()) return Promise.resolve();
    var jobs = [];
    if (!g.html2canvas) jobs.push(loadScript(LIBS.html2canvas));
    if (!(g.jspdf && g.jspdf.jsPDF)) jobs.push(loadScript(LIBS.jspdf));
    return Promise.all(jobs).then(function () {
      if (!libsReady()) throw new Error('Pustaka PDF belum termuat. Periksa koneksi internet lalu coba lagi.');
    });
  }

  function titleOf(html) { var m = /<title[^>]*>([\s\S]*?)<\/title>/i.exec(html || ''); return (m && m[1].replace(/<[^>]+>/g, '').trim()) || 'Dokumen'; }
  function fileName(html) {
    var t = titleOf(html).replace(/[^\w\-\s.]+/g, '').trim().replace(/\s+/g, '_') || 'Dokumen';
    var d = new Date(), p = function (n) { return (n < 10 ? '0' : '') + n; };
    return t + '_' + d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + '_' + p(d.getHours()) + p(d.getMinutes()) + '.pdf';
  }
  // skrip bawaan dokumen (mis. window.print() otomatis) tidak boleh jalan di iframe tersembunyi
  function stripScripts(html) { return String(html || '').replace(/<script[\s\S]*?<\/script\s*>/gi, ''); }

  var VERSION = 'v3';
  function isWebView() { return /;\s*wv\)/i.test(navigator.userAgent || ''); }
  // penanda diagnosis kecil di dialog: mode apa yang terdeteksi
  function diag() {
    var m = isNative() ? 'APK' : (isWebView() ? 'WebView tanpa native' : 'Web');
    return 'PDF ' + VERSION + ' · ' + m + (isNative() ? (typeof g.RTNativeSave === 'function' ? ' · simpan native OK' : ' · simpan native BELUM siap') : '');
  }
  function busy(msg) { if (g.Swal && Swal.fire) Swal.fire({ title: msg, footer: diag(), allowOutsideClick: false, showConfirmButton: false, didOpen: function () { Swal.showLoading(); } }); }
  // tunggu native-shim siap (maks 3 dtk) agar tidak jatuh ke unduhan biasa di APK
  function waitNative() {
    return new Promise(function (res) {
      var n = 0;
      (function chk() { if (!isNative() || typeof g.RTNativeSave === 'function' || ++n > 30) res(); else setTimeout(chk, 100); })();
    });
  }
  function closeBusy() { try { if (g.Swal && Swal.isVisible && Swal.isVisible()) Swal.close(); } catch (e) {} }
  function toastOk(msg) { if (g.Swal && Swal.fire) Swal.fire({ toast: true, position: 'top', icon: 'success', title: msg, showConfirmButton: false, timer: 3000 }); }
  function fail(msg, html) {
    if (!g.Swal) { alert('Gagal membuat PDF: ' + msg); return; }
    var canPrint = isNative() && typeof g.RTNativePrint === 'function';
    Swal.fire({ icon: 'error', title: 'Gagal membuat PDF', text: msg, footer: diag(), showDenyButton: canPrint,
      confirmButtonText: 'Tutup', denyButtonText: 'Pakai dialog cetak' })
      .then(function (r) { if (r.isDenied && canPrint) g.RTNativePrint(html); });
  }

  function waitReady(d) {
    return new Promise(function (res) {
      var t0 = Date.now();
      (function chk() {
        var pending = [].slice.call(d.images || []).some(function (i) { return !i.complete; });
        if ((!pending && d.readyState !== 'loading') || Date.now() - t0 > 8000) setTimeout(res, 150); else setTimeout(chk, 100);
      })();
    });
  }

  function render(rawHtml) {
    var now = Date.now();
    if (rawHtml === lastHtml && now - lastAt < 3000) return Promise.resolve();   // cegah unduhan ganda
    lastHtml = rawHtml; lastAt = now;

    var html = stripScripts(rawHtml);
    var landscape = /size\s*:[^;}]*landscape/i.test(html);
    var pageWpx = landscape ? 1123 : 794, pageWmm = landscape ? 297 : 210, pageHmm = landscape ? 210 : 297, margin = 10;
    var iframe = null;
    var cleanup = function () { try { if (iframe && iframe.parentNode) iframe.parentNode.removeChild(iframe); } catch (e) {} };
    busy('Menyiapkan PDF...');

    return waitNative().then(function () {
      // APK/WebView: jangan pernah jatuh ke unduhan biasa (memicu pilihan browser & about:blank#blocked)
      if (isNative() && typeof g.RTNativeSave !== 'function') throw new Error('Penyimpanan native APK belum siap. Tutup aplikasi sepenuhnya lalu buka lagi.');
      if (!isNative() && isWebView()) throw new Error('Fungsi native APK tidak terdeteksi (Capacitor tidak aktif di halaman ini).');
    }).then(ensureLibs).then(function () {
      iframe = document.createElement('iframe');
      iframe.setAttribute('aria-hidden', 'true');
      iframe.style.cssText = 'position:fixed;left:-20000px;top:0;border:0;width:' + pageWpx + 'px;height:1000px;';
      document.body.appendChild(iframe);
      var d = iframe.contentDocument; d.open(); d.write(html); d.close();
      return waitReady(d).then(function () { return d; });
    }).then(function (d) {
      var body = d.body, cssH = Math.max(body.scrollHeight, d.documentElement.scrollHeight);
      iframe.style.height = cssH + 'px';
      var scale = cssH > 7000 ? 1 : 2;
      // posisi aman untuk memotong halaman (bawah baris tabel / judul / paragraf)
      var safe = [];
      [].slice.call(d.querySelectorAll('tr,h1,h2,h3,h4,p,li,hr,body>*')).forEach(function (el) {
        var b = el.getBoundingClientRect().bottom; if (b > 0) safe.push(Math.round(b * scale));
      });
      safe.sort(function (a, b) { return a - b; });
      return g.html2canvas(body, { scale: scale, useCORS: true, backgroundColor: '#ffffff', width: pageWpx, windowWidth: pageWpx, logging: false }).then(function (canvas) {
        var pdf = new g.jspdf.jsPDF({ orientation: landscape ? 'l' : 'p', unit: 'mm', format: 'a4' });
        var cw = pageWmm - margin * 2, ch = pageHmm - margin * 2;
        var pxPerMm = canvas.width / cw, sliceMax = Math.floor(ch * pxPerMm);
        var y = 0, first = true;
        while (y < canvas.height - 2) {
          var end = Math.min(y + sliceMax, canvas.height);
          if (end < canvas.height) {                       // cari titik potong aman agar baris tidak terbelah
            var best = -1;
            for (var i = 0; i < safe.length; i++) { if (safe[i] <= end && safe[i] > y + sliceMax * 0.5) best = safe[i]; }
            if (best > 0) end = best;
          }
          var h = end - y;
          var part = document.createElement('canvas'); part.width = canvas.width; part.height = h;
          var ctx = part.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, part.width, part.height);
          ctx.drawImage(canvas, 0, y, canvas.width, h, 0, 0, canvas.width, h);
          if (!first) pdf.addPage();
          pdf.addImage(part.toDataURL('image/jpeg', 0.88), 'JPEG', margin, margin, cw, h / pxPerMm);
          first = false; y = end;
        }
        var name = fileName(html);
        cleanup();
        if (isNative() && typeof g.RTNativeSave === 'function') {
          // APK: simpan langsung ke Download/RT Digital (native-shim menampilkan notifikasi "tersimpan")
          closeBusy();
          return g.RTNativeSave(pdf.output('blob'), name);
        }
        pdf.save(name);                                     // web: unduh langsung
        closeBusy();
        toastOk('PDF berhasil dibuat');
      });
    }).catch(function (err) {
      cleanup(); closeBusy();
      fail((err && err.message) || String(err), rawHtml);
    });
  }

  function makeFakeWindow() {
    var buf = [], timer = null, noop = function () {};
    function schedule() { clearTimeout(timer); timer = setTimeout(function () { var h = buf.join(''); if (h) render(h); }, 300); }
    var doc = {
      open: function () { buf.length = 0; return doc; },
      write: function () { for (var i = 0; i < arguments.length; i++) buf.push(String(arguments[i])); },
      writeln: function () { doc.write.apply(null, arguments); buf.push('\n'); },
      close: function () { schedule(); },
      title: '', body: { appendChild: noop, innerHTML: '' }, head: { appendChild: noop },
      createElement: function (t) { return document.createElement(t); }
    };
    var win = { document: doc, closed: false, focus: noop, blur: noop, onload: null, addEventListener: noop, removeEventListener: noop,
      close: function () { win.closed = true; }, print: function () { schedule(); }, location: { href: '' }, setTimeout: g.setTimeout.bind(g) };
    return win;
  }

  // available() selalu true: pustaka dimuat otomatis saat dibutuhkan
  g.RTPdf = { render: render, available: function () { return true; }, libsReady: libsReady };

  g.open = function (url, target, feat) {
    var u = (url == null) ? '' : String(url);
    if (isNative() || (u && u !== 'about:blank')) return origOpen ? origOpen(url, target, feat) : null;
    return makeFakeWindow();
  };
})(window);
