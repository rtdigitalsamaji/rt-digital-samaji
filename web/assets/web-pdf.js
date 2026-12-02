/*!
 * web-pdf.js - Cetak PDF tanpa pop-up: HTML laporan -> file PDF yang langsung terunduh.
 *
 * Semua menu cetak di aplikasi memakai pola  window.open('', '_blank') + document.write(html).
 * File ini mengganti pola itu dengan pembuatan PDF di halaman sendiri (html2canvas + jsPDF):
 *   - Web  : file PDF langsung diunduh (pdf.save). Pop-up tidak pernah dibuka.
 *   - APK  : PDF disimpan ke Download/RT Digital lewat RTNative.deliver (native-core.js), lalu muncul
 *            pilihan [Simpan Sebagai...] [Bagikan] [Buka]. Tidak ada pop-up/jendela browser.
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

  var VERSION = 'v5-light';
  function isWebView() { return /;\s*wv\)/i.test(navigator.userAgent || ''); }
  // penanda diagnosis kecil di dialog: mode apa yang terdeteksi
  function diag() {
    var m = isNative() ? 'APK' : (isWebView() ? 'WebView tanpa native' : 'Web');
    return 'PDF ' + VERSION + ' · ' + m + (isNative() ? (g.RTNative ? ' · ' + String(g.RTNative.diag()).replace(/^RT-Native · /, '') : ' · native-core.js TIDAK termuat') : '');
  }
  function busy(msg) { if (g.Swal && Swal.fire) Swal.fire({ title: msg, footer: diag(), allowOutsideClick: false, showConfirmButton: false, didOpen: function () { Swal.showLoading(); } }); }
  // tunggu jembatan native (native-core.js) siap (maks 3 dtk) agar tidak jatuh ke unduhan biasa di APK
  function waitNative() {
    return new Promise(function (res) {
      var n = 0;
      (function chk() { if (!isNative() || g.RTNative || ++n > 30) res(); else setTimeout(chk, 100); })();
    });
  }
  function closeBusy() { try { if (g.Swal && Swal.isVisible && Swal.isVisible()) Swal.close(); } catch (e) {} }
  function toastOk(msg) { if (g.Swal && Swal.fire) Swal.fire({ toast: true, position: 'top', icon: 'success', title: msg, showConfirmButton: false, timer: 3000 }); }
  function fail(msg, html) {
    if (!g.Swal) { alert('Gagal membuat PDF: ' + msg); return; }
    var canPrint = isNative() && !!g.RTNative;
    Swal.fire({ icon: 'error', title: 'Gagal membuat PDF', text: msg, footer: diag(), showDenyButton: canPrint,
      confirmButtonText: 'Tutup', denyButtonText: 'Pakai dialog cetak Android' })
      .then(function (r) {
        if (r.isDenied && canPrint) {
          g.RTNative.call('printHtml', { html: html, name: titleOf(html) }).catch(function (e) { Swal.fire('Gagal mencetak', g.RTNative.errMsg(e), 'error'); });
        }
      });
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
    if (rawHtml === lastHtml && now - lastAt < 3000) return Promise.resolve();
    lastHtml = rawHtml; lastAt = now;

    var html = stripScripts(rawHtml);
    // Semua dokumen distandarkan ke A4 portrait. CSS landscape dari template lama
    // tidak boleh mengubah orientasi hasil unduhan.
    var pageWpx = 794, pageWmm = 210, pageHmm = 297, margin = 10;
    var iframe = null, maxPages = 0;
    var cleanup = function () { try { if (iframe && iframe.parentNode) iframe.parentNode.removeChild(iframe); } catch (e) {} };
    busy('Menyiapkan PDF...');

    function explicitBreak(el, prop) {
      if (!el || el.nodeType !== 1) return false;
      var inline = (el.getAttribute('style') || '').toLowerCase();
      var isAfter = String(prop || '').toLowerCase().indexOf('after') >= 0;
      var legacyBreak = isAfter ? /page-break-after\s*:\s*(always|left|right)/ : /page-break-before\s*:\s*(always|left|right)/;
      var modernBreak = isAfter ? /break-after\s*:\s*(page|always)/ : /break-before\s*:\s*(page|always)/;
      if (legacyBreak.test(inline) || modernBreak.test(inline)) return true;
      try {
        var cs = el.ownerDocument.defaultView.getComputedStyle(el);
        var v = String(cs[prop] || '').toLowerCase();
        return v === 'page' || v === 'always' || v === 'left' || v === 'right';
      } catch (e) { return false; }
    }
    function makeGroups(body) {
      var nodes = [].slice.call(body.childNodes).filter(function (n) {
        return n.nodeType === 1 || (n.nodeType === 3 && String(n.nodeValue || '').trim());
      });
      var groups = [], current = [];
      nodes.forEach(function (node) {
        if (current.length && (explicitBreak(node, 'breakBefore') || explicitBreak(node, 'pageBreakBefore'))) {
          groups.push(current); current = [];
        }
        current.push(node);
        if (explicitBreak(node, 'breakAfter') || explicitBreak(node, 'pageBreakAfter')) {
          groups.push(current); current = [];
        }
      });
      if (current.length) groups.push(current);
      return groups.length ? groups : [nodes];
    }
    function appendCanvasPages(pdf, canvas, firstPage) {
      if (!canvas || !canvas.width || !canvas.height) return firstPage;
      var cw = pageWmm - margin * 2, ch = pageHmm - margin * 2;
      var pxPerMm = canvas.width / cw, sliceMax = Math.max(1, Math.floor(ch * pxPerMm));
      var safe = [];
      // Titik potong dipilih di bawah baris tabel / blok teks, bukan di tengah elemen.
      var candidates = [].slice.call(iframe.contentDocument.querySelectorAll('tr,h1,h2,h3,h4,p,li,hr')).filter(function(el){ return !(el.tagName === 'TR' && el.closest && el.closest('thead')); });
      candidates.forEach(function (el) {
        var b = el.getBoundingClientRect().bottom;
        if (b > 0) safe.push(Math.round(b * (canvas.width / pageWpx)));
      });
      safe.sort(function (a, b) { return a - b; });
      var y = 0, first = firstPage;
      while (y < canvas.height - 2) {
        var end = Math.min(y + sliceMax, canvas.height);
        if (end < canvas.height && !maxPages) {
          var best = -1;
          for (var i = 0; i < safe.length; i++) {
            if (safe[i] <= end && safe[i] > y + sliceMax * 0.15) best = safe[i];
          }
          if (best > 0) end = best;
        }
        var h = Math.max(1, end - y);
        var part = document.createElement('canvas'); part.width = canvas.width; part.height = h;
        var ctx = part.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, part.width, part.height);
        ctx.drawImage(canvas, 0, y, canvas.width, h, 0, 0, canvas.width, h);
        if (!first) pdf.addPage();
        pdf.addImage(part.toDataURL('image/jpeg', 0.82), 'JPEG', margin, margin, cw, Math.min(ch, h / pxPerMm));
        first = false; y = end;
      }
      return first;
    }

    return waitNative().then(function () {
      if (isNative() && !g.RTNative) throw new Error('Modul native-core.js belum termuat. Pastikan file assets/native-core.js ikut ter-deploy, lalu buka ulang aplikasi.');
      if (!isNative() && isWebView()) throw new Error('Fungsi native APK tidak terdeteksi (Capacitor tidak aktif di halaman ini).');
    }).then(ensureLibs).then(function () {
      iframe = document.createElement('iframe');
      iframe.setAttribute('aria-hidden', 'true');
      iframe.style.cssText = 'position:fixed;left:-20000px;top:0;border:0;width:' + pageWpx + 'px;height:1px;';
      document.body.appendChild(iframe);
      var d = iframe.contentDocument; d.open();
      d.write('<!doctype html><html><head><meta charset="utf-8"><style>@page{size:A4 portrait;margin:10mm}html,body{width:794px;margin:0;padding:0;background:#fff;overflow:visible}*,*:before,*:after{box-sizing:border-box}tr,td,th{break-inside:avoid;page-break-inside:avoid}img{max-width:100%}</style></head><body></body></html>');
      d.close();
      var parser = new DOMParser();
      var parsed = parser.parseFromString(html, 'text/html');
      [].slice.call(parsed.head.querySelectorAll('style,link[rel="stylesheet"]')).forEach(function (n) { d.head.appendChild(d.importNode(n, true)); });
      var parsedBody = parsed.body;
      var maxPagesMeta = parsed.querySelector('meta[name="rt-pdf-max-pages"]');
      maxPages = maxPagesMeta ? Math.max(0, Number(maxPagesMeta.getAttribute('content')) || 0) : 0;
      d.body.style.cssText = parsedBody.getAttribute('style') || 'font-family:Arial,sans-serif;margin:0;padding:0;width:794px;background:#fff;';
      [].slice.call(parsedBody.childNodes).forEach(function (n) { d.body.appendChild(d.importNode(n, true)); });
      return waitReady(d).then(function () {
        if (maxPages > 0) {
          var maxContentPx = maxPages * (pageHmm - margin * 2) * 96 / 25.4;
          var contentPx = Math.max(d.body.scrollHeight, d.body.offsetHeight, d.body.getBoundingClientRect().height, 1);
          if (contentPx > maxContentPx) d.body.style.zoom = String(maxContentPx / contentPx);
        }
        return d;
      });
    }).then(function (d) {
      var groups = makeGroups(d.body);
      var pdf = new g.jspdf.jsPDF({ orientation: 'p', unit: 'mm', format: 'a4' });
      var firstPage = true, chain = Promise.resolve();
      groups.forEach(function (group) {
        chain = chain.then(function () {
          // Setiap section yang meminta page-break-before dirender terpisah,
          // sehingga header halaman 2/3 tidak pernah mengalir ke halaman ringkasan.
          d.body.innerHTML = '';
          group.forEach(function (node) { d.body.appendChild(node); });
          var h = Math.max(d.body.scrollHeight, d.body.offsetHeight, d.body.getBoundingClientRect().height, 1);
          iframe.style.height = (h + 40) + 'px';
          return g.html2canvas(d.body, { scale: h > 7000 ? 1 : 1.25, useCORS: true, backgroundColor: '#ffffff', width: pageWpx, windowWidth: pageWpx, logging: false })
            .then(function (canvas) { firstPage = appendCanvasPages(pdf, canvas, firstPage); });
        });
      });
      return chain.then(function () {
        var name = fileName(html);
        cleanup();
        if (isNative() && g.RTNative) {
          closeBusy();
          return g.RTNative.deliver(pdf.output('blob'), name, 'application/pdf');
        }
        pdf.save(name);
        closeBusy(); toastOk('PDF berhasil diunduh');
      });
    }).catch(function (err) {
      cleanup(); closeBusy();
      fail((err && err.message) || String(err), rawHtml);
    });
  }

  function saveBlob(blob, name) {
    return waitNative().then(function () {
      if (isNative()) {
        if (!g.RTNative) throw new Error('Modul native-core.js belum termuat. Buka ulang aplikasi lalu coba lagi.');
        return g.RTNative.deliver(blob, name || 'dokumen-rt.pdf', (blob && blob.type) || 'application/pdf');
      }
      var url = URL.createObjectURL(blob), a = document.createElement('a');
      a.href = url; a.download = name || 'dokumen-rt.pdf';
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(function () { URL.revokeObjectURL(url); }, 30000);
      toastOk('PDF berhasil diunduh');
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
  g.RTPdf = { render: render, saveBlob: saveBlob, makeFakeWindow: makeFakeWindow, available: function () { return true; }, libsReady: libsReady };

  // window.open('') / ('about:blank') = pola cetak aplikasi -> SELALU jadi pembuatan PDF (web maupun APK),
  // tidak pernah diteruskan ke browser. Alamat lain diteruskan seperti biasa.
  g.open = function (url, target, feat) {
    var u = (url == null) ? '' : String(url);
    if (!u || u === 'about:blank') return makeFakeWindow();
    return origOpen ? origOpen(url, target, feat) : null;
  };
})(window);
