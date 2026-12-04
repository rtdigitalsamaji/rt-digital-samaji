/* RT Digital PWA install + Firebase Cloud Messaging web registration. */
(function () {
  'use strict';
  var FIREBASE_CONFIG = {
    apiKey: 'AIzaSyD5D6524iVtm3jSLaZR7GdZgeL0boQvx08',
    authDomain: 'rt-digital-6c3d9.firebaseapp.com',
    projectId: 'rt-digital-6c3d9',
    storageBucket: 'rt-digital-6c3d9.firebasestorage.app',
    messagingSenderId: '1000818330693',
    appId: '1:1000818330693:web:d47eec966d0c33c90ee72c'
  };
  var VAPID_PUBLIC_KEY = 'BAdO0u7nFtPgv-GOnt7CzXQfW5Tmdw0LJx3UiYFRfq4SsLKOIEwxLOBINR864KCCbIAxuywWpKDqzjyzTikJu_U';
  var TOKEN_KEY = 'rt_digital_web_fcm_token';
  var SOUND_ENABLED_KEY = 'rt_digital_notification_sound_enabled';
  var NATIVE_PUSH_READY_KEY = 'rt_digital_native_push_ready';
  var deferredInstallPrompt = null;
  var firebaseLoadPromise = null;

  function byId(id) { return document.getElementById(id); }
  function status(message, isError) {
    var el = byId('rtPwaStatus');
    if (el) {
      el.textContent = message || '';
      el.classList.toggle('text-danger', !!isError);
      el.classList.toggle('text-success', !isError);
    }
  }
  function isStandalone() {
    return (window.matchMedia && window.matchMedia('(display-mode: standalone)').matches) ||
      window.navigator.standalone === true;
  }
  function installedFlag() { try { return localStorage.getItem('rt_pwa_installed') === '1'; } catch (e) { return false; } }
  function isInstalled() { return isStandalone() || installedFlag(); }
  function notifyActive() { return ('Notification' in window) && Notification.permission === 'granted'; }
  function soundEnabled() { try { return localStorage.getItem(SOUND_ENABLED_KEY) === '1'; } catch (e) { return false; } }
  function nativePushReady() { try { return localStorage.getItem(NATIVE_PUSH_READY_KEY) === '1'; } catch (e) { return false; } }
  function setHidden(el, hide) {
    if (!el) return;
    el.classList.toggle('d-none', !!hide);
    if (hide) el.style.setProperty('display', 'none', 'important'); else el.style.removeProperty('display');
  }
  // Tombol aktivasi tetap tersedia sampai izin push dan aktivasi audio selesai.
  // Pada APK, status push dikonfirmasi oleh native-shim setelah FCM siap.
  function refreshActionButtons() {
    var native = nativeApp();
    setHidden(byId('rtPwaInstallBtn'), native || isInstalled());
    setHidden(byId('rtPwaNotifyBtn'), native ? nativePushReady() : (notifyActive() && soundEnabled()));
  }
  function loadScript(src) {
    return new Promise(function (resolve, reject) {
      var existing = document.querySelector('script[data-rt-firebase="' + src + '"]');
      if (existing) {
        if (existing.dataset.loaded === '1') return resolve();
        existing.addEventListener('load', resolve, { once: true });
        existing.addEventListener('error', reject, { once: true });
        return;
      }
      var script = document.createElement('script');
      script.src = src;
      script.async = true;
      script.dataset.rtFirebase = src;
      script.onload = function () { script.dataset.loaded = '1'; resolve(); };
      script.onerror = function () { reject(new Error('SDK not dapat dimuat. Periksa koneksi internet.')); };
      document.head.appendChild(script);
    });
  }
  function loadFirebase() {
    if (firebaseLoadPromise) return firebaseLoadPromise;
    firebaseLoadPromise = loadScript('https://www.gstatic.com/firebasejs/10.12.2/firebase-app-compat.js')
      .then(function () { return loadScript('https://www.gstatic.com/firebasejs/10.12.2/firebase-messaging-compat.js'); })
      .then(function () {
        if (!window.firebase) throw new Error('Firebase SDK tidak tersedia.');
        if (!firebase.apps.length) firebase.initializeApp(FIREBASE_CONFIG);
        return firebase;
      });
    return firebaseLoadPromise;
  }
  function getMessagingRegistration() {
    if (!('serviceWorker' in navigator)) return Promise.reject(new Error('Browser ini belum mendukung service worker.'));
    return loadFirebase().then(function () {
      // Compat SDK dapat mengembalikan boolean langsung atau Promise<boolean>.
      // Promise.resolve menangani kedua bentuk tersebut agar tidak terjadi
      // error ".then is not a function" pada browser tertentu.
      return Promise.resolve(firebase.messaging.isSupported()).then(function (supported) {
        if (!supported) throw new Error('Notifikasi web belum didukung browser ini. Coba Chrome atau Edge terbaru.');
        return navigator.serviceWorker.register('/firebase-messaging-sw.js', { scope: '/' });
      });
    }).then(function (registration) {
      return { registration: registration, messaging: firebase.messaging() };
    });
  }
  // Custom audio for notifications received while this web page is open.
  // Browsers require a prior user gesture before audio can autoplay.
  var notificationAudio = null, audioUnlocked = false, soundListenerReady = false;
  function unlockNotificationAudio() {
    if (audioUnlocked && soundEnabled()) return;
    audioUnlocked = true;
    try {
      if (!notificationAudio) notificationAudio = new Audio('/assets/notification-sound.mp3');
      notificationAudio.volume = 0.85;
      notificationAudio.muted = true;
      var p = notificationAudio.play();
      if (p && p.then) p.then(function(){
        notificationAudio.pause(); notificationAudio.currentTime = 0; notificationAudio.muted = false;
        try { localStorage.setItem(SOUND_ENABLED_KEY, '1'); } catch (e) {}
        refreshActionButtons();
      }).catch(function(){ notificationAudio.muted = false; });
      else {
        notificationAudio.muted = false;
        try { localStorage.setItem(SOUND_ENABLED_KEY, '1'); } catch (e) {}
        refreshActionButtons();
      }
    } catch (e) {}
  }
  function playNotificationSound() {
    try {
      if (!notificationAudio) notificationAudio = new Audio('/assets/notification-sound.mp3');
      notificationAudio.volume = 0.85;
      notificationAudio.currentTime = 0;
      var p = notificationAudio.play();
      if (p && p.catch) p.catch(function(){ /* blocked until the user interacts with the page */ });
    } catch (e) {}
  }
  function setupWebNotificationSound() {
    if (nativeApp() || soundListenerReady) return; // APK memakai channel audio native
    var savedPushToken = '';
    try { savedPushToken = localStorage.getItem(TOKEN_KEY) || ''; } catch (e) {}
    if (!notifyActive() && !savedPushToken) return;
    soundListenerReady = true;
    loadFirebase().then(function(){
      if (!firebase.messaging || !firebase.messaging.isSupported) return;
      return Promise.resolve(firebase.messaging.isSupported()).then(function(ok){
        if (!ok) return;
        var messaging = firebase.messaging();
        messaging.onMessage(function(){ playNotificationSound(); });
      });
    }).catch(function(err){ console.warn('Audio notifikasi web:', err); });
    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.addEventListener('message', function(event){
        if (event.data && event.data.type === 'RT_NOTIFICATION_SOUND') playNotificationSound();
      });
    }
  }

  function getAuthToken() {
    try { return window.Auth && typeof window.Auth.getToken === 'function' ? window.Auth.getToken() : ''; }
    catch (e) { return ''; }
  }
  function registerTokenWithServer(token) {
    var authToken = getAuthToken();
    if (!authToken || typeof window.gasRun !== 'function') return Promise.resolve(false);
    return window.gasRun('registerPushToken', authToken, token, 'web', 'web-pwa')
      .then(function (result) {
        if (!result || !result.success) throw new Error((result && result.message) || 'Token notifikasi gagal didaftarkan.');
        return true;
      });
  }
  function requestWebPush() {
    if (!('Notification' in window)) return Promise.reject(new Error('Browser ini belum mendukung notifikasi.'));
    var permission = Notification.permission === 'default' ? Notification.requestPermission() : Promise.resolve(Notification.permission);
    return Promise.resolve(permission).then(function (result) {
      if (result !== 'granted') throw new Error('Izin notifikasi belum diberikan. Aktifkan melalui pengaturan situs di browser.');
      return getMessagingRegistration();
    }).then(function (ctx) {
      return ctx.messaging.getToken({ vapidKey: VAPID_PUBLIC_KEY, serviceWorkerRegistration: ctx.registration });
    }).then(function (token) {
      if (!token) throw new Error('Browser tidak memberikan token notifikasi. Coba ulangi.');
      try { localStorage.setItem(TOKEN_KEY, token); } catch (e) {}
      setupWebNotificationSound();
      return registerTokenWithServer(token).then(function (registered) {
        status(registered ? 'Notifikasi berhasil diaktifkan di perangkat ini.' : 'Izin aktif. Token akan didaftarkan setelah Anda login.');
        var btn = byId('rtPwaNotifyBtn');
        if (btn) btn.innerHTML = '<i class="fa-solid fa-bell me-2"></i>Notifikasi Aktif';
        refreshActionButtons();
        return true;
      });
    });
  }
  function registerSavedToken() {
    var token = '';
    try { token = localStorage.getItem(TOKEN_KEY) || ''; } catch (e) {}
    if (!token || !getAuthToken()) return;
    registerTokenWithServer(token).catch(function (err) { console.warn('Pendaftaran push web:', err); });
  }

  window.addEventListener('beforeinstallprompt', function (event) {
    event.preventDefault();
    deferredInstallPrompt = event;
    // Browser menawarkan instalasi = aplikasi belum terpasang (mis. sudah dihapus) -> reset penanda & tampilkan tombol
    if (!isStandalone()) { try { localStorage.removeItem('rt_pwa_installed'); } catch (e) {} }
    refreshActionButtons();
  });
  window.addEventListener('appinstalled', function () {
    deferredInstallPrompt = null;
    try { localStorage.setItem('rt_pwa_installed','1'); } catch(e) {}
    refreshActionButtons();
    status('RT Digital berhasil dipasang di perangkat.');
  });

  function nativeApp(){try{return !!(window.RTNative&&typeof window.RTNative.isNative==='function'&&window.RTNative.isNative())||!!(window.Capacitor&&window.Capacitor.isNativePlatform&&window.Capacitor.isNativePlatform());}catch(e){return false;}}

  document.addEventListener('DOMContentLoaded', function () {
    refreshActionButtons();
    document.addEventListener('pointerdown', unlockNotificationAudio, { once: true, passive: true });
    document.addEventListener('keydown', unlockNotificationAudio, { once: true });
    setupWebNotificationSound();
    var installBtn = byId('rtPwaInstallBtn');
    var notifyBtn = byId('rtPwaNotifyBtn');
    if (installBtn) {
      installBtn.addEventListener('click', function () {
        if (!deferredInstallPrompt) {
          status('Jika tombol instal belum tersedia, buka menu browser lalu pilih Tambahkan ke layar utama / Install aplikasi.', true);
          return;
        }
        deferredInstallPrompt.prompt();
        deferredInstallPrompt.userChoice.then(function (choice) {
          if (choice && choice.outcome === 'accepted') { try { localStorage.setItem('rt_pwa_installed', '1'); } catch (e) {} refreshActionButtons(); status('Permintaan instalasi diterima. Ikuti petunjuk browser.'); }
          deferredInstallPrompt = null;
        }).catch(function (err) { status(err.message || 'Instalasi belum dapat dimulai.', true); });
      });
    }
    if (notifyBtn) notifyBtn.addEventListener('click', function () {
      notifyBtn.disabled = true;
      if (nativeApp()) {
        status('Mengaktifkan izin notifikasi dan suara Android...');
        try {
          window.dispatchEvent(new CustomEvent('rt:enable-push'));
          status('Permintaan aktivasi dikirim. Izinkan notifikasi pada dialog Android jika muncul.');
        } catch (err) {
          status('Aktivasi notifikasi Android gagal dimulai.', true);
        }
        window.setTimeout(function () { notifyBtn.disabled = false; refreshActionButtons(); }, 1200);
        return;
      }
      // Harus dipanggil langsung dari klik pengguna agar kebijakan autoplay browser mengizinkan audio.
      unlockNotificationAudio();
      setupWebNotificationSound();
      status('Mengaktifkan izin notifikasi dan suara...');
      requestWebPush().catch(function (err) { status(err.message || 'Notifikasi gagal diaktifkan.', true); })
        .finally(function () { notifyBtn.disabled = false; refreshActionButtons(); });
    });
    if ('serviceWorker' in navigator && location.protocol === 'https:') {
      navigator.serviceWorker.register('/firebase-messaging-sw.js', { scope: '/' })
        .catch(function (err) { console.warn('Service worker RT Digital:', err); });
    }
    // Setelah login/halaman dashboard terbuka, daftarkan token yang sebelumnya disimpan.
    registerSavedToken();
  });
})();
