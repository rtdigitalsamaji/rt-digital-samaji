/*!
 * gas-bridge.js  -  Emulasi google.script.run untuk situs statis (GitHub/Cloudflare) & APK.
 * Seluruh kode index.html/dashboard.html tetap memanggil google.script.run.xxx(...) seperti
 * di Apps Script; bridge ini meneruskannya ke Web App Apps Script lewat HTTP (POST JSON).
 */
(function (global) {
  'use strict';
  var CFG = global.RT_CONFIG || {};
  var API_URL = CFG.API_URL || '/api';
  var TIMEOUT_MS = 150000;
  var READ_ONLY_RE = /^(get|check|preview|ambil|arusKasGet)/;
  // Cache memori singkat untuk daftar referensi yang sering dibuka ulang saat pindah menu.
  // Data transaksi/keuangan, verifikasi, sesi, dan status iuran sengaja tidak di-cache.
  var CACHEABLE_READS = /^(getWargaData|getAsetData|getUmkmData|getAgendaAttendance|getKontakPengurus|getBroadcastTemplates|getMappingKodeData|getProjectCategories|getProjectCategoryOptions|getSecurityJadwal|getSecurityPetugas|getSecurityAbsensi|getWaMacros|getSettingsData|getPengaturanLaporan|getDashboardData|getPublicFinancialAndAssetData|getCeklistIuranData|getPendingPayments|getRekapProject)$/;
  var READ_CACHE_TTL = 8000;
  var READ_CACHE = Object.create(null);
  var BRAND_KEY = 'rt_brand_v1';
  // Permintaan baca yang sedang berjalan dibagi ke semua pemanggil (mencegah panggilan ganda ke server saat
  // beberapa bagian halaman meminta data yang sama bersamaan).
  var INFLIGHT = Object.create(null);

  // ---------- Cache persisten "tampilkan dulu, segarkan kemudian" (stale-while-revalidate) ----------
  // Data publik (halaman depan)  -> localStorage  (tidak sensitif, tetap ada saat aplikasi dibuka lagi)
  // Data berizin (dashboard)     -> sessionStorage (hilang saat tab/aplikasi ditutup, sama seperti token login)
  // Selalu diikuti pengambilan data terbaru dari server; cache dibuang otomatis saat ada penulisan/logout.
  var PERSIST_PUBLIC = /^(getPublicIndexData|getPublicFinancialAndAssetData)$/;
  var PERSIST_AUTH = /^(getDashboardData)$/;
  var PERSIST_PREFIX = 'rt_swr_v1|';
  var PERSIST_MAX_AGE = 7 * 24 * 3600 * 1000;
  var NON_DATA_WRITES = /^(loginUser|destroySession|registerPushToken|unregisterPushToken|markNotificationsRead|acceptTerms)$/;
  function hashStr(s) { var h = 5381; for (var i = 0; i < s.length; i++) { h = ((h << 5) + h + s.charCodeAt(i)) | 0; } return (h >>> 0).toString(36); }
  function persistStore(fn) { try { return PERSIST_PUBLIC.test(fn) ? global.localStorage : global.sessionStorage; } catch (e) { return null; } }
  function persistKey(fn, args) {
    var a = args || [];
    if (PERSIST_PUBLIC.test(fn)) return PERSIST_PREFIX + fn + '|' + JSON.stringify(a);
    return PERSIST_PREFIX + fn + '|' + hashStr(String(a[0] || '')) + '|' + JSON.stringify(a.slice(1));
  }
  function persistRead(fn, args) {
    if (!PERSIST_PUBLIC.test(fn) && !PERSIST_AUTH.test(fn)) return undefined;
    try {
      var st = persistStore(fn); if (!st) return undefined;
      var raw = st.getItem(persistKey(fn, args)); if (!raw) return undefined;
      var o = JSON.parse(raw);
      if (!o || !o.t || (Date.now() - o.t) > PERSIST_MAX_AGE) return undefined;
      return o.d;
    } catch (e) { return undefined; }
  }
  function persistWrite(fn, args, result) {
    if (!PERSIST_PUBLIC.test(fn) && !PERSIST_AUTH.test(fn)) return;
    try { var st = persistStore(fn); if (st) st.setItem(persistKey(fn, args), JSON.stringify({ t: Date.now(), d: result })); } catch (e) {}
  }
  function persistClear(st) {
    try {
      if (!st) return;
      var del = [];
      for (var i = 0; i < st.length; i++) { var k = st.key(i); if (k && k.indexOf(PERSIST_PREFIX) === 0) del.push(k); }
      del.forEach(function (k) { st.removeItem(k); });
    } catch (e) {}
  }
  function persistClearAfterWrite(fn) {
    try { persistClear(global.sessionStorage); } catch (e) {}
    if (!NON_DATA_WRITES.test(fn)) { try { persistClear(global.localStorage); } catch (e2) {} }
  }

  // ---------- Brand cache (pengganti injeksi template server) ----------
  try {
    var cached = JSON.parse(localStorage.getItem(BRAND_KEY) || 'null');
    global.__RT_BRAND__ = (cached && typeof cached === 'object') ? cached : {};
  } catch (e) { global.__RT_BRAND__ = {}; }

  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  function rawCall(fn, args) {
    var ctrl = (typeof AbortController !== 'undefined') ? new AbortController() : null;
    var timer = ctrl ? setTimeout(function () { ctrl.abort(); }, TIMEOUT_MS) : null;
    return fetch(API_URL, {
      method: 'POST',
      // text/plain = "simple request" -> tanpa preflight CORS (penting bila API_URL langsung ke Apps Script)
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ fn: fn, args: args }),
      signal: ctrl ? ctrl.signal : undefined,
      redirect: 'follow'
    }).then(function (res) {
      if (timer) clearTimeout(timer);
      return res.text().then(function (txt) {
        var j;
        try { j = JSON.parse(txt); }
        catch (e) {
          // Tampilkan petikan isi balasan (biasanya halaman error Google: timeout, kuota, error skrip) agar penyebab jelas.
          var snip = String(txt || '').replace(/<(script|style)[\s\S]*?<\/\1>/gi, ' ').replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 180);
          var err = new Error('Server tidak mengembalikan data yang valid (HTTP ' + res.status + ')' + (snip ? ': \u201c' + snip + '\u201d' : '') + '. ' +
            'Coba lagi sebentar; bila berulang, periksa log Executions di Apps Script dan pastikan Web App di-deploy dengan akses "Anyone".');
          err.invalidResponse = true;
          throw err;
        }
        if (!j || j.ok !== true) throw new Error((j && j.error) || 'Permintaan gagal.');
        return j.result;
      });
    }, function (err) {
      if (timer) clearTimeout(timer);
      if (err && err.name === 'AbortError') throw new Error('Waktu tunggu server habis. Coba lagi.');
      throw new Error('Tidak dapat terhubung ke server. Periksa koneksi internet Anda.');
    });
  }

  function call(fn, args) {
    if (typeof navigator !== 'undefined' && navigator.onLine === false) {
      return Promise.reject(new Error('Tidak ada koneksi internet.'));
    }
    var cacheable = CACHEABLE_READS.test(fn);
    var cacheKey = cacheable ? fn + '|' + JSON.stringify(args || []) : '';
    if (cacheable) {
      var hit = READ_CACHE[cacheKey];
      if (hit && hit.expires > Date.now()) {
        try { return Promise.resolve(JSON.parse(hit.value)); }
        catch (eCacheClone) { delete READ_CACHE[cacheKey]; }
      }
      if (hit) delete READ_CACHE[cacheKey];
    }
    // Pemanggilan identik yang masih berjalan dipakai bersama (hanya untuk baca yang aman di-cache).
    if (cacheable && INFLIGHT[cacheKey]) {
      return INFLIGHT[cacheKey].then(function (r) { try { return JSON.parse(JSON.stringify(r)); } catch (e) { return r; } });
    }
    var p = rawCall(fn, args);
    if (READ_ONLY_RE.test(fn)) {           // retry hanya untuk pemanggilan baca (aman, tidak menggandakan data): maks 2x, jeda bertahap
      var retriable = function (err) { return (err && err.invalidResponse) || /terhubung|Waktu tunggu/.test(String(err && err.message)); };
      p = p.catch(function (err) {
        if (!retriable(err)) throw err;
        return sleep(900).then(function () { return rawCall(fn, args); }).catch(function (err2) {
          if (!retriable(err2)) throw err2;
          return sleep(2500).then(function () { return rawCall(fn, args); });
        });
      });
    }
    var done = p.then(function (result) {
      afterCall(fn, args, result);
      if (cacheable && result && result.success !== false) {
        try {
          var cachedJson = JSON.stringify(result);
          if (cachedJson) READ_CACHE[cacheKey] = { value: cachedJson, expires: Date.now() + READ_CACHE_TTL };
        } catch (eCacheStore) {}
      }
      return result;
    });
    if (cacheable) {
      INFLIGHT[cacheKey] = done;
      var clear = function () { if (INFLIGHT[cacheKey] === done) delete INFLIGHT[cacheKey]; };
      done.then(clear, clear);
    }
    return done;
  }

  function afterCall(fn, args, result) {
    if (!READ_ONLY_RE.test(fn)) { READ_CACHE = Object.create(null); INFLIGHT = Object.create(null); persistClearAfterWrite(fn); }
    try {
      if (fn === 'getPublicSettings' && result && typeof result === 'object') {
        localStorage.setItem(BRAND_KEY, JSON.stringify(result));
      }
      if (fn === 'loginUser' && result && result.success && result.token) {
        global.dispatchEvent(new CustomEvent('rt:login', { detail: { token: result.token, user: result.user } }));
      }
    } catch (e) {}
  }

  // ---------- google.script.run ----------
  function makeRunner(ok, fail, userObj) {
    var target = {};
    return new Proxy(target, {
      get: function (_, name) {
        if (typeof name !== 'string' || name === 'then') return undefined;
        if (name === 'withSuccessHandler') return function (f) { return makeRunner(f, fail, userObj); };
        if (name === 'withFailureHandler') return function (f) { return makeRunner(ok, f, userObj); };
        if (name === 'withUserObject') return function (o) { return makeRunner(ok, fail, o); };
        return function () {
          var args = Array.prototype.slice.call(arguments);
          if (name === 'destroySession') {
            try { persistClear(global.sessionStorage); } catch (ePc) {}
            try { global.dispatchEvent(new CustomEvent('rt:logout', { detail: { token: args[0] } })); } catch (e) {}
          }
          call(name, args).then(function (r) {
            if (typeof ok === 'function') ok(r, userObj);
          }, function (err) {
            if (typeof fail === 'function') fail(err, userObj);
            else if (global.console) console.error('[gas-bridge] ' + name + ':', err);
          });
        };
      }
    });
  }

  global.google = global.google || {};
  global.google.script = global.google.script || {};
  global.google.script.run = makeRunner(null, null, undefined);
  global.google.script.host = { close: function () {}, setHeight: function () {}, setWidth: function () {}, editor: { focus: function () {} } };

  // API ringkas untuk kode baru (native-shim)
  // swr(fn, args, onData, onError): onData(result, {stale:true|false}) dipanggil SEGERA dengan data tersimpan
  // (bila ada) lalu sekali lagi dengan data terbaru dari server. Renderer harus idempotent.
  function swr(fn, args, onData, onError) {
    args = args || [];
    var painted = false, stale = persistRead(fn, args);
    if (stale !== undefined) {
      try { onData(stale, { stale: true }); painted = true; } catch (e) { if (global.console) console.error('[gas-bridge] swr stale ' + fn + ':', e); }
    }
    return call(fn, args).then(function (r) {
      if (r && r.success !== false && !r.sessionExpired) persistWrite(fn, args, r);
      try { onData(r, { stale: false }); } catch (e) { if (global.console) console.error('[gas-bridge] swr fresh ' + fn + ':', e); }
      return r;
    }, function (err) {
      if (typeof onError === 'function') { try { onError(err, painted); } catch (e) {} }
      else if (global.console) console.error('[gas-bridge] ' + fn + ':', err);
    });
  }
  global.RTApi = { call: call, swr: swr };

  // Segarkan cache brand di latar belakang (tampil pada pembukaan berikutnya)
  global.addEventListener('load', function () {
    setTimeout(function () { call('getPublicSettings', []).catch(function () {}); }, 1500);
  });
})(window);
