/* Hide the artwork splash once the page is ready; timeout prevents a stuck overlay. */
(function(){
  'use strict';
  function hide(){
    var el=document.getElementById('rtSplashScreen');
    if(!el||el.classList.contains('rt-splash-hidden'))return;
    el.classList.add('rt-splash-hidden');
    window.setTimeout(function(){if(el.parentNode)el.parentNode.removeChild(el);},400);
  }
  if(document.readyState==='complete')window.setTimeout(hide,180);
  else window.addEventListener('load',function(){window.setTimeout(hide,180);},{once:true});
  window.setTimeout(hide,6500);
})();
