/*!
 * web-splash.js - Splash screen Graha Samaji untuk akses web / PWA.
 * Tampil sekali setiap sesi browser (sessionStorage), minimal 1,6 detik, hilang saat halaman selesai dimuat
 * (paling lama 6 detik). Tidak tampil di dalam APK (APK punya splash native) dan bisa dilewati dengan ?nosplash.
 */
(function (global) {
  'use strict';
  var doc = global.document;
  if (!doc || !doc.documentElement) return;
  try {
    if (global.Capacitor) return;   // objek Capacitor hanya ada di dalam APK -> APK memakai splash native
    if (/[?&]nosplash\b/.test(global.location.search)) return;
    if (global.sessionStorage.getItem('rt_splash_seen') === '1') return;
    global.sessionStorage.setItem('rt_splash_seen', '1');
  } catch (e) { /* sessionStorage tidak tersedia: tetap tampilkan */ }

  var MIN_MS = 1600, MAX_MS = 6000, FADE_MS = 450;
  var IMG = 'assets/img/splash.jpg';
  var started = Date.now(), removed = false;

  var style = doc.createElement('style');
  style.id = 'rtWebSplashStyle';
  style.textContent =
    '#rtWebSplash{position:fixed;inset:0;z-index:2147483000;background:#E9F6E3;overflow:hidden;opacity:1;transition:opacity ' + FADE_MS + 'ms ease;-webkit-user-select:none;user-select:none}' +
    '#rtWebSplash.rt-out{opacity:0;pointer-events:none}' +
    '#rtWebSplash .rt-sp-bg,#rtWebSplash .rt-sp-img{position:absolute;inset:0;background:url("' + IMG + '") center/cover no-repeat}' +
    '#rtWebSplash .rt-sp-bg{filter:blur(28px);transform:scale(1.15);opacity:.9}' +
    '#rtWebSplash .rt-sp-img{background-size:cover}' +
    /* layar lebar (desktop/tablet landscape): gambar potret ditampilkan utuh di tengah, latar = versi blur-nya */
    '@media (min-aspect-ratio:1/1){#rtWebSplash .rt-sp-img{background-size:contain}}' +
    '@media (prefers-reduced-motion:reduce){#rtWebSplash{transition:none}}';
  (doc.head || doc.documentElement).appendChild(style);

  var box = doc.createElement('div');
  box.id = 'rtWebSplash';
  box.setAttribute('role', 'img');
  box.setAttribute('aria-label', 'Graha Samaji - RT Digital');
  box.innerHTML = '<div class="rt-sp-bg"></div><div class="rt-sp-img"></div>';
  doc.documentElement.appendChild(box);

  // Mulai muat gambar lebih awal agar tidak berkedip.
  try { var pre = new Image(); pre.src = IMG; } catch (e) {}

  function remove() {
    if (removed) return; removed = true;
    box.classList.add('rt-out');
    setTimeout(function () {
      try { box.parentNode && box.parentNode.removeChild(box); } catch (e) {}
      try { style.parentNode && style.parentNode.removeChild(style); } catch (e) {}
    }, FADE_MS + 60);
  }
  function scheduleHide() {
    var wait = MIN_MS - (Date.now() - started);
    setTimeout(remove, wait > 0 ? wait : 0);
  }
  if (doc.readyState === 'complete') scheduleHide(); else global.addEventListener('load', scheduleHide);
  setTimeout(remove, MAX_MS);
})(window);
