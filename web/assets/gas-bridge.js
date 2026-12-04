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
  var CACHEABLE_READS = /^(getWargaData|getAsetData|getUmkmData|getAgendaAttendance|getKontakPengurus|getBroadcastTemplates|getMappingKodeData|getProjectCategories|getProjectCategoryOptions|getSecurityJadwal|getSecurityPetugas|getSecurityAbsensi|getWaMacros|getSettingsData|getPengaturanLaporan|getDashboardData|getDashboardStats|getPublicFinancialAndAssetData|getCeklistIuranData|getPendingPayments|getRekapProject|arusKasGetData)$/;
  var READ_CACHE_TTL = 15000;
  var READ_CACHE = Object.create(null);
  var BRAND_KEY = 'rt_brand_v1';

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
          throw new Error('Server tidak mengembalikan data yang valid (HTTP ' + res.status + '). ' +
            'Pastikan Web App Apps Script di-deploy dengan akses "Anyone" dan URL di Cloudflare benar.');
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
    var p = rawCall(fn, args);
    if (READ_ONLY_RE.test(fn)) {           // retry 1x hanya untuk pemanggilan baca (aman, tidak menggandakan data)
      p = p.catch(function (err) {
        if (/terhubung|Waktu tunggu/.test(String(err && err.message))) { return sleep(900).then(function () { return rawCall(fn, args); }); }
        throw err;
      });
    }
    return p.then(function (result) {
      afterCall(fn, args, result);
      if (cacheable && result && result.success !== false) {
        try {
          var cachedJson = JSON.stringify(result);
          if (cachedJson) READ_CACHE[cacheKey] = { value: cachedJson, expires: Date.now() + READ_CACHE_TTL };
        } catch (eCacheStore) {}
      }
      return result;
    });
  }

  function afterCall(fn, args, result) {
    if (!READ_ONLY_RE.test(fn)) READ_CACHE = Object.create(null);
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
  global.RTApi = { call: call };

  // Segarkan cache brand di latar belakang (tampil pada pembukaan berikutnya)
  global.addEventListener('load', function () {
    setTimeout(function () { call('getPublicSettings', []).catch(function () {}); }, 1500);
  });
})(window);
