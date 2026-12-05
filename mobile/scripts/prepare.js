// Menyiapkan capacitor.config.json + halaman lokal (www/) dari variabel WEB_URL.
// Dijalankan oleh GitHub Actions sebelum `npx cap add android`.
const fs = require('fs');
const path = require('path');

let url = (process.env.WEB_URL || '').trim().replace(/\/+$/, '');
if (!/^https:\/\/[a-z0-9.-]+(:\d+)?$/i.test(url)) {
  console.error('WEB_URL tidak valid: "' + url + '". Contoh benar: https://rt-digital.pages.dev (tanpa garis miring di akhir).');
  process.exit(1);
}
const host = url.replace(/^https:\/\//, '').replace(/:\d+$/, '');

const config = {
  appId: 'id.grahasamaji.rtdigital',
  appName: 'RT Digital',
  webDir: 'www',
  server: {
    url: url,
    cleartext: false,
    allowNavigation: [host],
    errorPath: 'offline.html'
  },
  android: { allowMixedContent: false, webContentsDebuggingEnabled: false },
  plugins: {
    SplashScreen: {
      launchShowDuration: 0,      // durasi & tampilan splash diatur MainActivity (overlay gambar layar penuh)
      launchAutoHide: true,
      backgroundColor: '#E9F6E3',
      androidScaleType: 'CENTER_INSIDE',
      showSpinner: false
    },
    PushNotifications: { presentationOptions: ['badge', 'sound', 'alert'] }
  }
};
fs.writeFileSync('capacitor.config.json', JSON.stringify(config, null, 2));

fs.mkdirSync('www', { recursive: true });
const offline = fs.readFileSync(path.join('scripts', 'offline.template.html'), 'utf8').split('__WEB_URL__').join(url);
fs.writeFileSync(path.join('www', 'offline.html'), offline);
fs.writeFileSync(path.join('www', 'index.html'),
  '<!doctype html><html><head><meta charset="utf-8"><meta http-equiv="refresh" content="0;url=' + url + '"></head><body></body></html>');
console.log('Konfigurasi siap. Server:', url);
