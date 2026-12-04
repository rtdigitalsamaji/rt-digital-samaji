/* RT Digital: tampilkan splash satu kali saat website pertama dibuka dalam satu sesi tab. */
(function(){
  'use strict';
  var el = document.getElementById('rtSplashScreen');
  if (!el) return;
  var alreadyShown = false;
  try {
    alreadyShown = sessionStorage.getItem('rtIndexSplashShown') === '1';
    if (!alreadyShown) sessionStorage.setItem('rtIndexSplashShown', '1');
  } catch (e) {}
  function removeSplash() {
    if (!el || !el.parentNode) return;
    el.classList.add('rt-splash-hidden');
    window.setTimeout(function(){
      if (el && el.parentNode) el.parentNode.removeChild(el);
    }, 400);
  }
  if (alreadyShown) {
    el.parentNode && el.parentNode.removeChild(el);
    return;
  }
  if (document.readyState === 'complete') {
    window.setTimeout(removeSplash, 180);
  } else {
    window.addEventListener('load', function(){ window.setTimeout(removeSplash, 180); }, { once:true });
  }
  window.setTimeout(removeSplash, 6500);
})();
