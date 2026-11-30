# RT Digital — Catatan Hotfix Final

## Perubahan utama
- Menghilangkan seluruh menu/halaman Arus Kas Musola dari dashboard, termasuk pintasan, pengaturan kategori, dan akses API web khusus modul tersebut. Data/sheet historis Musola tidak dihapus.
- Menambahkan `STATUS_TINGGAL` ke transaksi pembayaran IPL satu bulan dan multi-bulan; tanggal pembayaran tetap ditulis ke `TANGGAL`.
- Memastikan kolom bulanan pada `Rekap_Iuran` tersedia sebelum status/nominal/tanggal/bukti/ID transaksi disimpan.
- Mempercepat verifikasi dengan membaca transaksi langsung dari sheet fisik dan membangun ulang saldo hanya pada buku kas yang berubah.
- Mempercepat daftar verifikasi dengan pembacaan kolom yang diperlukan saja dan mengurutkan pembayaran terbaru di urutan teratas.
- Mempercepat pemeriksaan nominal iuran dan menyediakan dropdown bulan pada pembayaran satu bulan.
- Mengurangi ukuran foto bukti ke resolusi maksimal 2 MP dan kualitas JPEG 68%; folder Drive yang sering dipakai disimpan di cache.
- Menambahkan cache memori 8 detik untuk beberapa hasil baca yang sering dipanggil ulang. Cache dibersihkan setelah aksi tulis.
- Menyamakan saldo akhir kedua PDF dengan saldo Cash + Bank dari metode `cashRunningBalance_` yang juga dipakai card Saldo Terkini. Ringkasan akhir PDF Arus Kas menampilkan Saldo Awal, Total Pemasukan, Total Pengeluaran, dan Saldo Akhir.
- Memperbarui ringkasan PDF Laporan Bulanan halaman 1 menjadi Hasil Akhir dan Sisa Dana Kas Tersedia sesuai daftar fixing.
- Mengubah tampilan layanan warga, kegiatan, aset, agenda, dan pengumuman menjadi kartu artikel.
- Memperbarui header Menu Utama, pintasan ikon empat kolom (tiga baris untuk 12 pintasan), border ikon, serta warna header/status bar.
- Menambahkan PWA install prompt dan pendaftaran Firebase Web Push pada halaman index.

## File sumber dan hasil build
- Apps Script backend: `appscript/Code.gs`, `appscript/api.gs`, `appscript/push.gs`
- HTML Apps Script: `appscript/index.html`, `appscript/dashboard.html`
- Sumber konversi web: `github_repo/rt-digital-samaji/gas-source/`
- Hasil web statis: `github_repo/rt-digital-samaji/web/`
- PWA: `web/assets/pwa.js` dan `web/firebase-messaging-sw.js`

`gas-source/` dan `web/` sudah disinkronkan. `tools/convert.py` sudah dijalankan untuk menghasilkan ulang `web/index.html` dan `web/dashboard.html`.

## Langkah penerapan
1. Perbarui file backend Apps Script (`Code.gs`, `api.gs`, `push.gs`) dan file HTML (`index.html`, `dashboard.html`) dari folder `appscript/`.
2. Deploy ulang Apps Script sebagai versi baru agar endpoint API dan backend terbaru aktif.
3. Commit/push isi folder `github_repo/rt-digital-samaji` ke GitHub agar Cloudflare Pages membangun ulang web statis.
4. Pastikan `firebase-messaging-sw.js` tetap berada di root website dan `assets/pwa.js` ikut ter-deploy.
5. Uji instalasi dan notifikasi melalui Chrome/Edge pada HTTPS. Izinkan notifikasi, lalu login ke RT Digital. Jika izin diberikan sebelum login, token akan disimpan sementara dan didaftarkan setelah halaman dashboard dibuka.

## Catatan Firebase
Web Push memakai Firebase Web App config dan VAPID public key yang disertakan dalam project. Pengiriman push dari server memakai Script Property Apps Script bernama `FCM_SERVICE_ACCOUNT` (JSON service account Firebase). Jika push APK saat ini sudah berfungsi, property yang sama dapat dipakai untuk Web Push; jangan memasukkan private service-account JSON ke repository.

PWA install didukung pada browser yang memenuhi syarat instalasi. Untuk pengalaman paling konsisten, gunakan Chrome/Edge Android. Pada iPhone, instalasi dilakukan melalui menu Share > Add to Home Screen; dukungan push mengikuti kemampuan browser/iOS.

## Pemeriksaan yang dilakukan
- Konversi web berhasil.
- Pemeriksaan sintaks JavaScript/GAS backend dan seluruh inline script HTML berhasil dengan Node.js.
- Pengecekan keberadaan komponen PWA, endpoint, kartu artikel, penghapusan menu Musola, dan field transaksi berhasil.
- Uji langsung ke spreadsheet/akun produksi dan deploy Cloudflare belum dilakukan dari sesi ini; lakukan pengujian penerimaan setelah penerapan.
