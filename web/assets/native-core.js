/*!
 * native-core.js - Jembatan native paling dasar untuk APK Android (Capacitor).
 *
 * Dimuat PALING AWAL (sebelum web-pdf.js & native-shim.js). Di browser biasa file ini tidak
 * melakukan apa-apa. Di APK ia menyediakan window.RTNative:
 *   RTNative.isNative()                         -> true bila berjalan di dalam APK
 *   RTNative.call(method, opts)                 -> panggil plugin native "NativeTools" (Promise)
 *   RTNative.deliver(blob, nama, mime)          -> simpan ke Download/RT Digital + tampilkan pilihan
 *                                                  [Simpan Sebagai...] [Bagikan] [Buka]
 *   RTNative.save / shareBlob / saveAs / open   -> aksi tunggal
 *   RTNative.diag()                             -> teks diagnosis singkat (untuk laporan kendala)
 *
 * KUNCI KEANDALAN: pemanggilan plugin memakai Capacitor.nativePromise (ada di jembatan bawaan
 * Capacitor walau halaman dimuat dari alamat web/remote), dengan cadangan Capacitor.Plugins dan
 * registerPlugin. Jadi fitur simpan/bagikan tidak lagi bergantung pada urutan muat native-shim.js.
 */
(function (g) {
  'use strict';
  if (g.RTNative) return;

  var PLUGIN = 'NativeTools';

  function cap() { return g.Capacitor || null; }
  function isNative() {
    try {
      var C = cap();
      if (!C) return false;
      if (typeof C.isNativePlatform === 'function') return !!C.isNativePlatform();
      if (typeof C.getPlatform === 'function') return C.getPlatform() !== 'web';
      return false;
    } catch (e) { return false; }
  }
  function errMsg(e) { return (e && (e.message || e.errorMessage)) ? String(e.message || e.errorMessage) : String(e || 'Terjadi kesalahan.'); }

  function call(method, opts) {
    return new Promise(function (resolve, reject) {
      var C = cap();
      if (!C) { reject(new Error('Capacitor tidak aktif di halaman ini.')); return; }
      var o = opts || {};
      try {
        if (typeof C.nativePromise === 'function') { C.nativePromise(PLUGIN, method, o).then(resolve, reject); return; }
        if (C.Plugins && C.Plugins[PLUGIN] && typeof C.Plugins[PLUGIN][method] === 'function') { C.Plugins[PLUGIN][method](o).then(resolve, reject); return; }
        if (typeof C.registerPlugin === 'function') { var p = C.registerPlugin(PLUGIN); p[method](o).then(resolve, reject); return; }
      } catch (e) { reject(e); return; }
      reject(new Error('Plugin native "' + PLUGIN + '" tidak ditemukan. Pasang APK versi terbaru.'));
    }).catch(function (e) { throw new Error(errMsg(e)); });
  }

  function blobToBase64(blob) {
    return new Promise(function (resolve, reject) {
      var r = new FileReader();
      r.onload = function () { var s = String(r.result || ''); resolve(s.substring(s.indexOf(',') + 1)); };
      r.onerror = function () { reject(new Error('Gagal membaca file.')); };
      r.readAsDataURL(blob);
    });
  }
  function cleanName(n, fallback) {
    var s = String(n || fallback || 'dokumen-rt').replace(/[\\\/:*?"<>|]+/g, '_').trim();
    return s || fallback || 'dokumen-rt';
  }
  function esc(t) { return String(t == null ? '' : t).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function toast(icon, title) {
    if (g.Swal && g.Swal.fire) g.Swal.fire({ toast: true, position: 'top', icon: icon, title: title, showConfirmButton: false, timer: 3500, timerProgressBar: true });
  }
  function bigError(title, text) {
    if (g.Swal && g.Swal.fire) g.Swal.fire({ icon: 'error', title: title, text: text, footer: diag() });
    else if (g.alert) g.alert(title + ': ' + text);
  }

  // ----------------------------------------------------------------- aksi tunggal
  function save(blob, filename, mime) {
    var name = cleanName(filename);
    return blobToBase64(blob).then(function (b64) {
      return call('saveFile', { base64: b64, filename: name, mime: mime || blob.type || 'application/octet-stream' })
        .then(function (res) { res = res || {}; res.name = res.name || name; res.mime = mime || blob.type; res.b64 = b64; return res; });
    });
  }
  // Metode belum ada di APK lama? (APK dipasang sebelum plugin diperbarui)
  function isMissing(e) { return /no method|not implemented|unimplemented|not found|unable to access|does not have an implementation/i.test(errMsg(e)); }
  function shareB64(b64, name, mime, title) {
    return call('shareData', { base64: b64, filename: name, mime: mime, title: title }).catch(function (e) {
      if (!isMissing(e)) throw e;
      // APK lama: simpan dulu ke Download lalu bagikan lewat metode lama
      return call('saveFile', { base64: b64, filename: name, mime: mime }).then(function (r) { return call('shareFile', { uri: r.uri, mime: mime, title: title }); });
    });
  }
  function shareBlob(blob, filename, mime, title) {
    return blobToBase64(blob).then(function (b64) {
      return shareB64(b64, cleanName(filename), mime || blob.type || 'application/octet-stream', title || 'Bagikan file');
    });
  }
  function saveAs(info) {
    // info: { uri?, b64?, name, mime }
    var p = { filename: cleanName(info.name), mime: info.mime || 'application/octet-stream' };
    if (info.uri) p.uri = info.uri; else p.base64 = info.b64;
    return call('saveAs', p);
  }
  function openUri(uri, mime) { return call('openFile', { uri: uri, mime: mime || '*/*' }); }

  // ----------------------------------------------------------------- simpan + pilihan tindak lanjut
  function deliver(blob, filename, mime) {
    var name = cleanName(filename);
    var type = mime || blob.type || 'application/octet-stream';
    var isPdf = /pdf/i.test(type);
    return blobToBase64(blob).then(function (b64) {
      var info = { name: name, mime: type, b64: b64, uri: '', location: '' };
      return call('saveFile', { base64: b64, filename: name, mime: type })
        .then(function (res) { res = res || {}; info.uri = res.uri || ''; info.location = res.location || 'Download/RT Digital'; if (res.name) info.name = res.name; })
        .catch(function (e) { info.saveError = errMsg(e); })
        .then(function () { return sheet(info, isPdf); });
    }).catch(function (e) { bigError('Gagal menyimpan', errMsg(e)); });
  }

  function sheet(info, isPdf) {
    if (!g.Swal || !g.Swal.fire) { toast('success', info.name + ' tersimpan di ' + (info.location || 'Download/RT Digital')); return; }
    var status = info.uri
      ? '<div class="small text-success mt-1"><i class="fa-solid fa-circle-check me-1"></i>Tersimpan di ' + esc(info.location) + '</div>'
      : '<div class="small text-danger mt-1">Belum tersimpan otomatis' + (info.saveError ? ' (' + esc(info.saveError) + ')' : '') + '. Gunakan &ldquo;Simpan Sebagai&hellip;&rdquo; atau &ldquo;Bagikan&rdquo;.</div>';
    return g.Swal.fire({
      icon: info.uri ? 'success' : 'warning',
      title: isPdf ? 'PDF siap' : 'File siap',
      html: '<div style="word-break:break-all;font-weight:600;font-size:.95rem">' + esc(info.name) + '</div>' + status,
      showCloseButton: true,
      showConfirmButton: true, confirmButtonText: '<i class="fa-solid fa-folder-open me-1"></i> Simpan Sebagai…',
      showDenyButton: true, denyButtonText: '<i class="fa-solid fa-share-nodes me-1"></i> Bagikan',
      showCancelButton: true, cancelButtonText: '<i class="fa-solid fa-eye me-1"></i> Buka',
      confirmButtonColor: '#0d6efd', denyButtonColor: '#198754', cancelButtonColor: '#6c757d',
      didOpen: function () { var c = g.Swal.getContainer && g.Swal.getContainer(); if (c) c.style.zIndex = '40000'; }
    }).then(function (r) {
      if (r.isConfirmed) {
        return saveAs(info).then(function (res) { if (res && res.saved) toast('success', 'File disimpan.'); })
          .catch(function (e) {
            if (isMissing(e)) bigError('Perlu perbarui APK', 'Fitur "Simpan Sebagai" memerlukan APK versi terbaru. File sudah tersimpan di ' + (info.location || 'Download/RT Digital') + '.');
            else bigError('Gagal menyimpan', errMsg(e));
          });
      }
      if (r.isDenied) {
        return shareB64(info.b64, info.name, info.mime, 'Bagikan ' + info.name)
          .catch(function (e) { bigError('Gagal membagikan', errMsg(e)); });
      }
      if (r.dismiss === g.Swal.DismissReason.cancel) {
        if (!info.uri) { toast('warning', 'File belum tersimpan. Gunakan Simpan Sebagai atau Bagikan.'); return; }
        return openUri(info.uri, info.mime).catch(function (e) { bigError('Tidak bisa membuka', errMsg(e)); });
      }
    });
  }

  function diag() {
    var C = cap();
    if (!C) return 'RT-Native · tidak ada Capacitor';
    var how = typeof C.nativePromise === 'function' ? 'nativePromise' : (C.Plugins && C.Plugins[PLUGIN] ? 'Plugins' : (typeof C.registerPlugin === 'function' ? 'registerPlugin' : 'TIDAK ADA'));
    return 'RT-Native · ' + (isNative() ? 'APK' : 'web') + ' · jembatan: ' + how;
  }

  g.RTNative = { isNative: isNative, call: call, save: save, shareBlob: shareBlob, saveAs: saveAs, open: openUri, deliver: deliver, blobToBase64: blobToBase64, diag: diag, errMsg: errMsg };
})(window);
