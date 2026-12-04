/* Firebase Cloud Messaging service worker for RT Digital PWA. */
importScripts('https://www.gstatic.com/firebasejs/10.12.2/firebase-app-compat.js');
importScripts('https://www.gstatic.com/firebasejs/10.12.2/firebase-messaging-compat.js');

firebase.initializeApp({
  apiKey: 'AIzaSyD5D6524iVtm3jSLaZR7GdZgeL0boQvx08',
  authDomain: 'rt-digital-6c3d9.firebaseapp.com',
  projectId: 'rt-digital-6c3d9',
  storageBucket: 'rt-digital-6c3d9.firebasestorage.app',
  messagingSenderId: '1000818330693',
  appId: '1:1000818330693:web:d47eec966d0c33c90ee72c'
});
var messaging = firebase.messaging();
messaging.onBackgroundMessage(function(payload) {
  // The browser/OS displays the FCM notification; open tabs can also play our
  // supplied audio file when their autoplay policy has been unlocked.
  return self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(function(clients) {
    clients.forEach(function(client) {
      try { client.postMessage({ type: 'RT_NOTIFICATION_SOUND', data: payload && payload.data || {} }); } catch (e) {}
    });
  });
});

// Fetch handler minimal: network pass-through untuk memenuhi lifecycle PWA; tidak mengubah cache/API.
self.addEventListener('fetch', function(event) {
  if (event.request.method !== 'GET' || new URL(event.request.url).origin !== self.location.origin) return;
  event.respondWith(fetch(event.request));
});
