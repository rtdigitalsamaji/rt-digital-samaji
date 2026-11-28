/*!
 * web-pdf.js - Cetak PDF tanpa pop-up: HTML laporan -> file PDF yang langsung terunduh.
 * Mengganti window.open('', '_blank') + document.write (diblokir pemblokir pop-up) dengan
 * pembuatan PDF di halaman itu sendiri memakai html2canvas + jsPDF (sudah dimuat dashboard).
 * Di APK, perilaku diatur RT_CONFIG.NATIVE_PDF_MODE ('print' = dialog cetak Android, 'download' = unduh langsung).
 */
(function (g) {
  'use strict';
  var origOpen = g.open ? g.open.bind(g) : null;
  var lastAt = 0;

  function isNative() { try { return !!(g.Capacitor && g.Capacitor.isNativePlatform && g.Capacitor.isNativePlatform()); } catch (e) { return false; } }
  function available() { return !!(g.html2canvas && g.jspdf && g.jspdf.jsPDF); }
  function titleOf(html) { var m = /<title[^>]*>([\s\S]*?)<\/title>/i.exec(html || ''); return (m && m[1].replace(/<[^>]+>/g, '').trim()) || 'Dokumen'; }
  function fileName(html) {
    var t = titleOf(html).replace(/[^\w\-\s.]+/g, '').trim().replace(/\s+/g, '_') || 'Dokumen';
    var d = new Date(), p = function (n) { return (n < 10 ? '0' : '') + n; };
    return t + '_' + d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + '.pdf';
  }
  function busy(msg) { if (g.Swal && Swal.fire) Swal.fire({ title: msg, allowOutsideClick: false, showConfirmButton: false, didOpen: function () { Swal.showLoading(); } }); }
  function done(ok, msg) {
    if (!g.Swal) return;
    if (ok) Swal.fire({ toast: true, position: 'top', icon: 'success', title: msg, showConfirmButton: false, timer: 3000 });
    else Swal.fire('Gagal membuat PDF', msg, 'error');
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

  function render(html) {
    var now = Date.now(); if (now - lastAt < 3000) return Promise.resolve(); lastAt = now;
    var landscape = /size\s*:[^;}]*landscape/i.test(html);
    var pageWpx = landscape ? 1123 : 794, pageWmm = landscape ? 297 : 210, pageHmm = landscape ? 210 : 297, margin = 10;
    var iframe = document.createElement('iframe');
    iframe.setAttribute('aria-hidden', 'true');
    iframe.style.cssText = 'position:fixed;left:-20000px;top:0;border:0;width:' + pageWpx + 'px;height:1000px;';
    document.body.appendChild(iframe);
    var d = iframe.contentDocument; d.open(); d.write(html); d.close();
    busy('Menyiapkan PDF...');
    var cleanup = function () { try { document.body.removeChild(iframe); } catch (e) {} };

    return waitReady(d).then(function () {
      var body = d.body, cssH = Math.max(body.scrollHeight, d.documentElement.scrollHeight);
      iframe.style.height = cssH + 'px';
      var scale = cssH > 7000 ? 1 : 2;
      // posisi aman untuk memotong halaman (bawah baris tabel / judul / paragraf)
      var safe = [];
      [].slice.call(d.querySelectorAll('tr,h1,h2,h3,h4,p,li,hr,body>*')).forEach(function (el) {
        var b = el.getBoundingClientRect().bottom; if (b > 0) safe.push(Math.round(b * scale));
      });
      safe.sort(function (a, b) { return a - b; });
      return g.html2canvas(body, { scale: scale, useCORS: true, backgroundColor: '#ffffff', width: pageWpx, windowWidth: pageWpx }).then(function (canvas) {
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
          pdf.addImage(part.toDataURL('image/jpeg', 0.92), 'JPEG', margin, margin, cw, h / pxPerMm);
          first = false; y = end;
        }
        if (isNative() && g.RTNativeSave) g.RTNativeSave(pdf.output('blob'), fileName(html)); else pdf.save(fileName(html));
        cleanup();
        if (g.Swal && Swal.isVisible && Swal.isVisible()) Swal.close();
        done(true, 'PDF berhasil dibuat');
      });
    }).catch(function (err) {
      cleanup();
      if (g.Swal && Swal.isVisible && Swal.isVisible()) Swal.close();
      done(false, (err && err.message) || String(err));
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

  g.RTPdf = { render: render, available: available };

  g.open = function (url, target, feat) {
    var u = (url == null) ? '' : String(url);
    if (isNative() || (u && u !== 'about:blank') || !available()) return origOpen ? origOpen(url, target, feat) : null;
    return makeFakeWindow();
  };
})(window);
