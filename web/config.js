/* Konfigurasi situs RT Digital (versi GitHub/Cloudflare + APK).
   Hanya ubah GITHUB_REPO (dipakai halaman unduh APK). */
window.RT_CONFIG = {
  // Alamat API. "/api" = Cloudflare Pages Function (functions/api.js) yang meneruskan ke Apps Script.
  // Jangan diubah kecuali Anda paham (mis. isi URL /exec Apps Script untuk mode langsung tanpa proxy).
  API_URL: "/api",

  // Isi dengan "usernameGitHubAnda/namaRepoAnda", contoh: "budi123/rt-digital"
  GITHUB_REPO: "rtdigitalsamaji/rt-digital-samaji",

  APP_NAME: "RT Digital"
};
