// ============================================================================
// Push.gs  -  Notifikasi push Android (Firebase Cloud Messaging HTTP v1) via Apps Script
// ----------------------------------------------------------------------------
// Alur: APK mendaftarkan token FCM-nya setelah login (registerPushToken) -> disimpan di sheet
// PUSH_TOKENS. Setiap kali notifCreate_() (Code.gs) membuat notifikasi, pushDispatchNotif_()
// mengirim push ke perangkat target dengan aturan target yang SAMA seperti getNotifications.
//
// Konfigurasi (sekali saja): Project Settings > Script Properties >
//     FCM_SERVICE_ACCOUNT = isi lengkap file JSON "service account" dari Firebase
// Bila properti ini kosong, seluruh fitur push otomatis nonaktif (aplikasi tetap normal).
// ============================================================================

var PUSH_SHEET_NAME_ = 'PUSH_TOKENS';
var PUSH_HEADERS_ = ['FCM_TOKEN', 'USERNAME', 'ROLE', 'ID_WARGA', 'PLATFORM', 'APP_VERSION', 'UPDATED_AT'];
var PUSH_MAX_TOKENS_PER_SEND_ = 300;

function pushSheet_(create) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(PUSH_SHEET_NAME_);
  if (!sh && create) {
    sh = ss.insertSheet(PUSH_SHEET_NAME_);
    sh.getRange(1, 1, 1, PUSH_HEADERS_.length).setValues([PUSH_HEADERS_]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function pushServiceAccount_() {
  var raw = PropertiesService.getScriptProperties().getProperty('FCM_SERVICE_ACCOUNT');
  if (!raw) return null;
  try {
    var sa = JSON.parse(raw);
    if (sa && sa.client_email && sa.private_key && sa.project_id) return sa;
  } catch (e) {}
  return null;
}

// ---------------------------------------------------------------- pendaftaran token (dipanggil APK)
function registerPushToken(token, fcmToken, platform, appVersion) {
  var session = validateSession_(token);
  if (!session || !session.valid) return { success: false, message: (session && session.message) || 'Sesi tidak valid.', sessionExpired: true };
  fcmToken = String(fcmToken || '').trim();
  if (fcmToken.length < 20 || fcmToken.length > 4096 || !/^[A-Za-z0-9_:\-\.]+$/.test(fcmToken)) return { success: false, message: 'Token perangkat tidak valid.' };

  var info = authUserInfo_(session.username) || {};
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var sh = pushSheet_(true);
    var last = sh.getLastRow();
    var row = [fcmToken, String(session.username).toLowerCase(), String(info.role || ''), String(info.id_warga || ''),
               String(platform || 'android'), String(appVersion || ''), new Date()];
    var found = 0;
    if (last > 1) {
      var tokens = sh.getRange(2, 1, last - 1, 1).getValues();
      for (var i = 0; i < tokens.length; i++) { if (String(tokens[i][0]) === fcmToken) { found = i + 2; break; } }
    }
    if (found) sh.getRange(found, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    return { success: true };
  } catch (e) {
    return { success: false, message: 'Gagal mendaftarkan perangkat: ' + (e && e.message ? e.message : e) };
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function unregisterPushToken(fcmToken) {
  fcmToken = String(fcmToken || '').trim();
  if (!fcmToken) return { success: true };
  pushRemoveTokens_([fcmToken]);
  return { success: true };
}

function pushRemoveTokens_(list) {
  if (!list || !list.length) return;
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var sh = pushSheet_(false);
    if (!sh || sh.getLastRow() < 2) return;
    var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
    var set = {}; list.forEach(function (t) { set[String(t)] = true; });
    for (var i = vals.length - 1; i >= 0; i--) { if (set[String(vals[i][0])]) sh.deleteRow(i + 2); }
  } catch (e) {
    Logger.log('pushRemoveTokens_: ' + e);
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

// ---------------------------------------------------------------- OAuth2 service account -> access token FCM
function pushB64Url_(input) {
  return Utilities.base64EncodeWebSafe(input).replace(/=+$/, '');
}

function pushAccessToken_(sa) {
  var cache = CacheService.getScriptCache();
  var cached = cache.get('fcm_access_token');
  if (cached) return cached;
  var now = Math.floor(Date.now() / 1000);
  var header = pushB64Url_(JSON.stringify({ alg: 'RS256', typ: 'JWT' }));
  var claim = pushB64Url_(JSON.stringify({
    iss: sa.client_email,
    scope: 'https://www.googleapis.com/auth/firebase.messaging',
    aud: 'https://oauth2.googleapis.com/token',
    iat: now, exp: now + 3600
  }));
  var unsigned = header + '.' + claim;
  var sig = pushB64Url_(Utilities.computeRsaSha256Signature(unsigned, sa.private_key));
  var res = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', {
    method: 'post',
    payload: { grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer', assertion: unsigned + '.' + sig },
    muteHttpExceptions: true
  });
  var body = {};
  try { body = JSON.parse(res.getContentText()); } catch (e) {}
  if (!body.access_token) throw new Error('Gagal mendapat token FCM: ' + res.getContentText().substring(0, 200));
  cache.put('fcm_access_token', body.access_token, 3300);
  return body.access_token;
}

// ---------------------------------------------------------------- kirim push
function pushSendToTokens_(tokens, title, body, data) {
  var sa = pushServiceAccount_();
  if (!sa || !tokens || !tokens.length) return { sent: 0, failed: 0 };
  var accessToken = pushAccessToken_(sa);
  var url = 'https://fcm.googleapis.com/v1/projects/' + encodeURIComponent(sa.project_id) + '/messages:send';
  var dataStr = {};
  Object.keys(data || {}).forEach(function (k) { dataStr[k] = String(data[k] == null ? '' : data[k]); });

  var requests = tokens.map(function (t) {
    return {
      url: url, method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + accessToken },
      payload: JSON.stringify({
        message: {
          token: t,
          notification: { title: String(title || 'RT Digital').substring(0, 120), body: String(body || '').substring(0, 300) },
          data: dataStr,
          android: { priority: 'HIGH', notification: { channel_id: 'rt_default_sound', icon: 'ic_stat_rt', color: '#0D6EFD' } },
          webpush: {
            headers: { Urgency: 'high' },
            notification: { icon: 'https://rt-digital-samaji.dev/assets/icons/icon-192.png' },
            fcmOptions: { link: 'https://rt-digital-samaji.dev/' }
          }
        }
      })
    };
  });

  var responses = UrlFetchApp.fetchAll(requests);
  var sent = 0, failed = 0, dead = [];
  responses.forEach(function (r, i) {
    var code = r.getResponseCode();
    if (code >= 200 && code < 300) { sent++; return; }
    failed++;
    var txt = r.getContentText() || '';
    if (code === 404 || /UNREGISTERED|NOT_FOUND|INVALID_ARGUMENT/.test(txt)) dead.push(tokens[i]);
  });
  if (dead.length) pushRemoveTokens_(dead);
  return { sent: sent, failed: failed, removed: dead.length };
}

// Dipanggil dari notifCreate_() setiap ada notifikasi baru. Tidak pernah melempar error ke pemanggil.
function pushDispatchNotif_(opts, notifId) {
  try {
    if (!pushServiceAccount_()) return;                 // push belum dikonfigurasi -> lewati
    var sh = pushSheet_(false);
    if (!sh || sh.getLastRow() < 2) return;
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, PUSH_HEADERS_.length).getValues();

    var tRole = String(opts.targetRole || '').toUpperCase();
    var tUser = String(opts.targetUsername || '').toLowerCase();
    var tWarga = String(opts.targetIdWarga || '');
    var seen = {}, tokens = [];
    rows.forEach(function (r) {
      var tok = String(r[0] || ''), uname = String(r[1] || '').toLowerCase(), role = String(r[2] || '').toUpperCase(), warga = String(r[3] || '');
      if (!tok || seen[tok]) return;
      var hit = false;
      if (tUser && tUser === uname) hit = true;
      else if (tWarga && warga && tWarga === warga) hit = true;
      else if (tRole && (tRole === 'ALL' || tRole === role)) hit = true;
      if (hit) { seen[tok] = true; tokens.push(tok); }
    });
    if (!tokens.length) return;
    if (tokens.length > PUSH_MAX_TOKENS_PER_SEND_) tokens = tokens.slice(0, PUSH_MAX_TOKENS_PER_SEND_);

    pushSendToTokens_(tokens, opts.judul || 'RT Digital', opts.pesan || '',
      { link_page: opts.linkPage || 'dashboard', id_notif: notifId || '', ref_type: opts.refType || '', ref_id: opts.refId || '' });
  } catch (e) {
    Logger.log('pushDispatchNotif_ error: ' + (e && e.message ? e.message : e));
  }
}

// ---------------------------------------------------------------- alat bantu (jalankan manual dari editor Apps Script)
function jalankanCekPush() {
  var sa = pushServiceAccount_();
  var sh = pushSheet_(false);
  var n = (sh && sh.getLastRow() > 1) ? sh.getLastRow() - 1 : 0;
  var msg = 'Service account FCM: ' + (sa ? 'TERPASANG (project ' + sa.project_id + ')' : 'BELUM diisi/format salah') +
            '\nPerangkat terdaftar: ' + n;
  if (sa) { try { pushAccessToken_(sa); msg += '\nToken OAuth FCM: BERHASIL'; } catch (e) { msg += '\nToken OAuth FCM: GAGAL - ' + e.message; } }
  Logger.log(msg);
  return msg;
}

function jalankanTesPush() {
  var sh = pushSheet_(false);
  if (!sh || sh.getLastRow() < 2) { Logger.log('Belum ada perangkat terdaftar. Login dulu di APK.'); return; }
  var tokens = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); }).filter(String);
  var res = pushSendToTokens_(tokens, 'Tes Notifikasi RT Digital', 'Jika Anda membaca ini, push notification berfungsi.', { link_page: 'dashboard' });
  Logger.log('Hasil tes push: ' + JSON.stringify(res));
  return res;
}
