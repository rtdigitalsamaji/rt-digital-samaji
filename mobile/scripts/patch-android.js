// Menyesuaikan proyek Android hasil `npx cap add android`:
//  - menyalin plugin native (NativeToolsPlugin) + MainActivity
//  - FileProvider paths, ikon notifikasi
//  - izin & metadata manifest (kamera, notifikasi, FCM)
//  - google-services.json (bila ada), versi, dan penandatanganan rilis
const fs = require('fs');
const path = require('path');

const APP_ID = 'id.grahasamaji.rtdigital';
const androidDir = path.join('android');
const appDir = path.join(androidDir, 'app');
const mainDir = path.join(appDir, 'src', 'main');

function must(cond, msg) { if (!cond) { console.error('GAGAL patch Android: ' + msg); process.exit(1); } }
function copyDir(src, dst) {
  fs.mkdirSync(dst, { recursive: true });
  for (const e of fs.readdirSync(src, { withFileTypes: true })) {
    const s = path.join(src, e.name), d = path.join(dst, e.name);
    if (e.isDirectory()) copyDir(s, d); else fs.copyFileSync(s, d);
  }
}

must(fs.existsSync(mainDir), 'folder android/app/src/main tidak ditemukan (cap add android gagal?)');

// 1) Java
const javaDst = path.join(mainDir, 'java', ...APP_ID.split('.'));
fs.mkdirSync(javaDst, { recursive: true });
for (const f of ['NativeToolsPlugin.java', 'MainActivity.java']) fs.copyFileSync(path.join('native', 'java', f), path.join(javaDst, f));
console.log('Java disalin ke', javaDst);

// 2) Resource (file_paths.xml + ikon notifikasi)
copyDir(path.join('native', 'res'), path.join(mainDir, 'res'));

// 3) Manifest
const manPath = path.join(mainDir, 'AndroidManifest.xml');
let man = fs.readFileSync(manPath, 'utf8');
const perms = [
  '<uses-permission android:name="android.permission.CAMERA" />',
  '<uses-permission android:name="android.permission.POST_NOTIFICATIONS" />',
  '<uses-permission android:name="android.permission.VIBRATE" />',
  '<uses-feature android:name="android.hardware.camera" android:required="false" />',
  '<uses-feature android:name="android.hardware.camera.autofocus" android:required="false" />'
];
let add = '';
for (const p of perms) { const key = p.match(/android:name="([^"]+)"/)[1]; if (man.indexOf(key) === -1) add += '    ' + p + '\n'; }
must(man.indexOf('</manifest>') > -1, 'tag </manifest> tidak ada');
man = man.replace('</manifest>', add + '</manifest>');

// Jika metadata channel sudah ada dari plugin Android, arahkan ke channel bersuara baru.
man = man.replace(/(<meta-data\s+android:name=\"com\.google\.firebase\.messaging\.default_notification_channel_id\"\s+android:value=\")[^\"]*(\"\s*\/>)/,
  '$1rt_default_sound$2');
if (man.indexOf('default_notification_channel_id') === -1) {
  const meta =
    '        <meta-data android:name="com.google.firebase.messaging.default_notification_channel_id" android:value="rt_default_sound" />\n' +
    '        <meta-data android:name="com.google.firebase.messaging.default_notification_icon" android:resource="@drawable/ic_stat_rt" />\n' +
    '        <meta-data android:name="com.google.firebase.messaging.default_notification_color" android:resource="@color/rt_notification" />\n';
  must(man.indexOf('</application>') > -1, 'tag </application> tidak ada');
  man = man.replace('</application>', meta + '    </application>');
}
if (man.indexOf('FileProvider') === -1) {
  const prov =
    '        <provider android:name="androidx.core.content.FileProvider" android:authorities="${applicationId}.fileprovider" android:exported="false" android:grantUriPermissions="true">\n' +
    '            <meta-data android:name="android.support.FILE_PROVIDER_PATHS" android:resource="@xml/file_paths" />\n' +
    '        </provider>\n';
  man = man.replace('</application>', prov + '    </application>');
}
fs.writeFileSync(manPath, man);
must(/rt_default/.test(man) && /CAMERA/.test(man), 'manifest gagal dipatch');

// warna notifikasi
const valuesDir = path.join(mainDir, 'res', 'values'); fs.mkdirSync(valuesDir, { recursive: true });
fs.writeFileSync(path.join(valuesDir, 'rt_colors.xml'),
  '<?xml version="1.0" encoding="utf-8"?>\n<resources>\n    <color name="rt_notification">#0D6EFD</color>\n</resources>\n');

// splash screen Android 12+: pakai ikon BULAT (rt_splash_icon.png) di tema peluncuran
(function () {
  const stylesPath = path.join(valuesDir, 'styles.xml');
  if (!fs.existsSync(stylesPath)) { console.log('PERINGATAN: styles.xml tidak ditemukan, ikon splash bulat dilewati.'); return; }
  let st = fs.readFileSync(stylesPath, 'utf8');
  if (st.indexOf('rt_splash_icon') !== -1) return;
  const re = /(<style\s+name="AppTheme\.NoActionBarLaunch"[^>]*parent="[^"]*SplashScreen[^"]*"[^>]*>)([\s\S]*?)(<\/style>)/;
  if (!re.test(st)) { console.log('PERINGATAN: tema peluncuran bukan Theme.SplashScreen, ikon splash bulat dilewati.'); return; }
  st = st.replace(re, (m, a, b, c) => a + b +
    '    <item name="windowSplashScreenBackground">#EFF9EC</item>\n' +
    '        <item name="windowSplashScreenAnimatedIcon">@drawable/rt_splash_icon</item>\n    ' + c);
  fs.writeFileSync(stylesPath, st);
  console.log('Ikon splash bulat terpasang pada tema peluncuran.');
})();

// 4) google-services.json (opsional, untuk push)
const gs = process.env.GOOGLE_SERVICES_JSON || '';
if (gs.trim()) {
  try { JSON.parse(gs); } catch (e) { must(false, 'GOOGLE_SERVICES_JSON bukan JSON yang valid.'); }
  fs.writeFileSync(path.join(appDir, 'google-services.json'), gs);
  console.log('google-services.json terpasang -> push notification AKTIF');
} else {
  console.log('PERINGATAN: GOOGLE_SERVICES_JSON kosong -> APK dibuat TANPA push notification.');
}

// 5) versi + signing rilis
const gradlePath = path.join(appDir, 'build.gradle');
let g = fs.readFileSync(gradlePath, 'utf8');
if (g.indexOf('RT Digital: versi') === -1) {
  g += `

// ---- RT Digital: versi & penandatanganan rilis (ditambahkan otomatis oleh CI) ----
android {
    defaultConfig {
        versionCode Integer.parseInt(System.getenv("RT_VERSION_CODE") ?: "1")
        versionName System.getenv("RT_VERSION_NAME") ?: "1.0"
    }
    signingConfigs {
        rtrelease {
            storeFile file(System.getenv("RT_KEYSTORE") ?: "rt-release.jks")
            storePassword System.getenv("RT_KEYSTORE_PASSWORD")
            keyAlias System.getenv("RT_KEY_ALIAS")
            keyPassword System.getenv("RT_KEY_PASSWORD")
        }
    }
    buildTypes {
        release {
            signingConfig signingConfigs.rtrelease
        }
    }
    lint {
        checkReleaseBuilds false
        abortOnError false
    }
}
`;
  fs.writeFileSync(gradlePath, g);
}
console.log('Patch Android selesai.');
