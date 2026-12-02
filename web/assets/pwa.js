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
  var deferredInstallPrompt = null;
  var firebaseLoadPromise = null;
  window.RT_PWA_SPLASH_MANAGED = true;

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
  function setHidden(el, hide) {
    if (!el) return;
    el.classList.toggle('d-none', !!hide);
    if (hide) el.style.setProperty('display', 'none', 'important'); else el.style.removeProperty('display');
  }
  // Tombol di hero (sebelah "Masuk Sekarang"): Install hilang bila sudah terpasang,
  // Aktifkan Notifikasi hilang bila izin sudah aktif. Di APK keduanya disembunyikan (ditangani native).
  function refreshActionButtons() {
    var native = nativeApp();
    setHidden(byId('rtPwaInstallBtn'), native || isInstalled());
    setHidden(byId('rtPwaNotifyBtn'), native || notifyActive());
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
    var splashBtn=byId('rtSplashInstallBtn');if(splashBtn)splashBtn.textContent='INSTALL APLIKASI';
  });
  window.addEventListener('appinstalled', function () {
    deferredInstallPrompt = null;
    try { localStorage.setItem('rt_pwa_installed','1'); } catch(e) {}
    setSplashInstalled();
    refreshActionButtons();
    status('RT Digital berhasil dipasang di perangkat.');
  });

  function nativeApp(){try{return !!(window.RTNative&&typeof window.RTNative.isNative==='function'&&window.RTNative.isNative())||!!(window.Capacitor&&window.Capacitor.isNativePlatform&&window.Capacitor.isNativePlatform());}catch(e){return false;}}
  function splashInstalled(){try{return isStandalone()||localStorage.getItem('rt_pwa_installed')==='1';}catch(e){return isStandalone();}}
  function setSplashInstalled(){var a=byId('rtSplashInstallBtn'),b=byId('rtSplashContinueBtn'),h=byId('rtSplashHelp');if(a){a.classList.add('d-none');}if(b){b.classList.remove('d-none');}if(h)h.textContent='Aplikasi sudah terpasang. Tekan Lanjutkan untuk membuka portal warga.';}
  function hideSplash(){var s=byId('rtInstallSplash');if(s){s.style.transition='opacity .28s ease,transform .28s ease';s.style.opacity='0';s.style.transform='translateY(-10px)';setTimeout(function(){s.style.display='none';document.body.style.overflow='';},300);}}
  function initInstallSplash(){var s=byId('rtInstallSplash');if(!s)return;if(nativeApp()){s.style.display='none';document.body.style.overflow='';return;}s.style.display='flex';document.body.style.overflow='hidden';var a=byId('rtSplashInstallBtn'),b=byId('rtSplashContinueBtn'),h=byId('rtSplashHelp');if(splashInstalled()){setSplashInstalled();}if(b)b.addEventListener('click',function(){if(splashInstalled())hideSplash();else if(h)h.textContent='Buka aplikasi dari ikon RT Digital di layar utama setelah proses pemasangan selesai.';});if(a)a.addEventListener('click',function(){if(splashInstalled()){setSplashInstalled();return;}if(deferredInstallPrompt){deferredInstallPrompt.prompt();deferredInstallPrompt.userChoice.then(function(choice){if(choice&&choice.outcome==='accepted'){try{localStorage.setItem('rt_pwa_installed','1');}catch(e){}setSplashInstalled();}else if(h)h.textContent='Instalasi belum diselesaikan. Pilih Install agar dapat melanjutkan.';deferredInstallPrompt=null;}).catch(function(){if(h)h.textContent='Instalasi belum dapat dimulai. Gunakan menu browser lalu pilih Install aplikasi.';});}else if(h){h.textContent=/iphone|ipad|ipod/i.test(navigator.userAgent)?'Di Safari: tekan tombol Bagikan, pilih Tambahkan ke Layar Utama, lalu buka RT Digital dari ikon baru.':'Buka menu browser (⋮), pilih Install aplikasi atau Tambahkan ke layar utama. Setelah terpasang, buka dari ikon RT Digital.';}});}

  document.addEventListener('DOMContentLoaded', function () {
    initInstallSplash();
    refreshActionButtons();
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
      status('Menyiapkan notifikasi...');
      requestWebPush().catch(function (err) { status(err.message || 'Notifikasi gagal diaktifkan.', true); })
        .finally(function () { notifyBtn.disabled = false; });
    });
    if ('serviceWorker' in navigator && location.protocol === 'https:') {
      navigator.serviceWorker.register('/firebase-messaging-sw.js', { scope: '/' })
        .catch(function (err) { console.warn('Service worker RT Digital:', err); });
    }
    // Setelah login/halaman dashboard terbuka, daftarkan token yang sebelumnya disimpan.
    registerSavedToken();
  });
})();
