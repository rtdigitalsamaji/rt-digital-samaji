// ============================================================================
// Code.gs — RT DIGITAL (FINAL RELEASE)
// Part 1/4: Header, Helper, Setup DB, Auth 5 Role, Session, Mapping Kode
// ==================== SETUP DATABASE RT DIGITAL FINAL FIXED CLEAN ====================

function jalankanSetupDatabase() { setupDatabase_(); }

// ==================== REKONSILIASI DUA JENIS BUKU KAS ====================
var RECON_BOOKS_ = {
 KAS_BULANAN:{label:'Kas Bulanan',inSheet:'KAS_ALL',outSheet:'KAS_ALL',inId:'ID_TRX_MASUK',outId:'ID_TRX_KELUAR',inDate:'TANGGAL',outDate:'TANGGAL',inAmount:'KREDIT',outAmount:'DEBIT',inMethod:'METODE_PEMBAYARAN',outMethod:'METODE_PEMBAYARAN',inStatus:'STATUS_PEMBAYARAN'},
 KAS_PROJECT:{label:'Kas Project/Sosial',inSheet:'KAS_ALL_PROJECT',outSheet:'KAS_ALL_PROJECT',inId:'ID_TRX_PRJ_MASUK',outId:'ID_TRX_PRJ_KELUAR',inDate:'TANGGAL_PEMBAYARAN',outDate:'TANGGAL',inAmount:'CREDIT',outAmount:'DEBIT',inMethod:'METODE',outMethod:'METODE_PEMBAYARAN',inStatus:'VERIFIKASI_ADMIN'},
};
function reconDate_(v){ if(v instanceof Date && !isNaN(v)) return v; var d=new Date(v); return isNaN(d.getTime())?null:d; }
function reconMethod_(v){var x=String(v||'').trim().toUpperCase(); if(x.indexOf('TUNAI')>=0||x.indexOf('CASH')>=0) return 'TUNAI'; if(x.indexOf('TRANSFER')>=0||x.indexOf('BANK')>=0||x.indexOf('QRIS')>=0) return 'TRANSFER'; return x;}
function reconEnsureLogSheets_(){var ss=SpreadsheetApp.getActiveSpreadsheet();ensureFinanceSheet_('LOG_REKONSILIASI',['ID_REKONSILIASI','TANGGAL_MULAI','CUT_OFF','BULAN','TAHUN','METODE_FILTER','NAMA_BUKU_KAS','SALDO_AWAL','TOTAL_MASUK','TOTAL_KELUAR','SALDO_SISTEM','SALDO_AKTUAL','SELISIH','STATUS','CATATAN_ADMIN','USERNAME_ADMIN','TANGGAL_SELESAI','ID_TRANSAKSI_ADJ']);ensureFinanceSheet_('LOG_PENYESUAIAN_KAS',['ID_ADJUSTMENT','ID_REKONSILIASI','NAMA_BUKU_KAS','JENIS_ADJUSTMENT','NOMINAL','METODE_PEMBAYARAN','TANGGAL_TRANSAKSI','ALASAN','USERNAME_ADMIN','ID_TRANSAKSI_ADJ','STATUS','CREATED_AT']);}
function mulaiRekonsiliasiKas(token, request){
 var auth=requireRole_(token,'Bendahara'); if(!auth.authorized) return {success:false,message:auth.message};
 var lock=LockService.getScriptLock(); if(!lock.tryLock(20000)) return {success:false,message:'Sistem sedang memproses transaksi lain. Coba kembali.'};
 try{
  request=request||{}; var month=Number(request.bulan), year=Number(request.tahun), method=String(request.metode||'SEMUA').toUpperCase(), books=request.bukuKas||[];
  if(month<1||month>12||year<2000||year>2100) throw new Error('Bulan atau tahun tidak valid.');
  var today=new Date();if(new Date(year,month-1,1)>new Date(today.getFullYear(),today.getMonth(),1))throw new Error('Periode rekonsiliasi tidak boleh berada di masa depan.');
  if(['SEMUA','TUNAI','TRANSFER'].indexOf(method)<0) throw new Error('Metode pembayaran tidak valid.');
  if(!Array.isArray(books)||!books.length) throw new Error('Pilih minimal satu buku kas.');
  books=books.filter(function(b,i){return RECON_BOOKS_[b]&&books.indexOf(b)===i;}); if(!books.length) throw new Error('Pilihan buku kas tidak valid.');
  reconEnsureLogSheets_(); var ss=SpreadsheetApp.getActiveSpreadsheet(), sh=ss.getSheetByName('LOG_REKONSILIASI');
  var now=new Date(), monthEnd=new Date(year,month,0,23,59,59,999), cutOff=now<monthEnd?now:monthEnd, id='REC-'+Utilities.formatDate(now,Session.getScriptTimeZone(),'yyyyMMdd-HHmmss')+'-'+Math.floor(Math.random()*900+100);
  var results=[];
  books.forEach(function(book){var r=reconGetRows_(book,month,year,method,cutOff);r.id=id;r.status=r.anomalies.length?'ANOMALI':'MENUNGGU SALDO AKTUAL';results.push(r);});
  results.forEach(function(r){sh.appendRow([id,now,cutOff,month,year,method,r.book,r.opening,r.masuk,r.keluar,r.system,'','',r.status,r.anomalies.length?'ANOMALI: '+r.anomalies.join(' | '):'',auth.username,'','']);});
  logAction_(auth.username,'START_RECONCILIATION',id+' | '+month+'/'+year+' | '+method+' | '+books.join(','));
  return {success:true,id:id,cutOff:cutOff.toISOString(),bulan:month,tahun:year,metode:method,results:results};
 }catch(e){return {success:false,message:e.message||String(e)};}finally{lock.releaseLock();}
}
function simpanSaldoAktualRekonsiliasi(token, request){
 var auth=requireRole_(token,'Bendahara'); if(!auth.authorized)return {success:false,message:auth.message};
 var lock=LockService.getScriptLock(); if(!lock.tryLock(20000))return {success:false,message:'Sistem sedang sibuk.'};
 try{
  request=request||{};var id=String(request.id||''),book=String(request.bukuKas||''),actual=Number(request.saldoAktual),note=String(request.catatan||'').trim();
  if(!id||!RECON_BOOKS_[book]||!isFinite(actual)||actual<0)throw new Error('Data saldo aktual tidak valid.');
  var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LOG_REKONSILIASI'),d=sh.getDataRange().getValues(),m=getColumnMap_(sh),found=0;
  for(var i=1;i<d.length;i++)if(String(d[i][m.id_rekonsiliasi])===id&&String(d[i][m.nama_buku_kas])===book){if(String(d[i][m.status])==='SELESAI')throw new Error('Rekonsiliasi ini sudah selesai.');var sys=Number(d[i][m.saldo_sistem])||0,diff=actual-sys,oldNote=String(d[i][m.catatan_admin]||''),hasAnomaly=oldNote.indexOf('ANOMALI:')===0,savedNote=(hasAnomaly?oldNote+' | ':'')+note,status=hasAnomaly?'ANOMALI':(Math.abs(diff)<0.000001?'SESUAI':'SELISIH');sh.getRange(i+1,m.saldo_aktual+1,1,5).setValues([[actual,diff,status,savedNote,auth.username]]);if(status==='SESUAI')sh.getRange(i+1,m.tanggal_selesai+1).setValue(new Date());found++;break;}
  if(!found)throw new Error('Sesi rekonsiliasi tidak ditemukan.');
  return {success:true,selisih:diff,status:status};
 }catch(e){return {success:false,message:e.message||String(e)};}finally{lock.releaseLock();}
}
function ambilRiwayatRekonsiliasi(token,limit){var auth=requireRole_(token,'Bendahara');if(!auth.authorized)return {success:false,message:auth.message};reconEnsureLogSheets_();var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('LOG_REKONSILIASI'),d=sh.getDataRange().getValues(),rows=d.slice(Math.max(1,d.length-(Number(limit)||50))).reverse().map(function(r){return r.map(function(v){return v instanceof Date?v.toISOString():v;});});return {success:true,rows:rows};}

function setupDatabase_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Tidak ada spreadsheet aktif.');

  var schemas = {
    'DATA_USER': ['USERNAME', 'PASSWORD', 'FULLNAME', 'ROLE', 'ACC_TERMS', 'NO_HP', 'EMAIL', 'ID_WARGA', 'ID_SECURITY'],
    'DATA_WARGA': ['ID_WARGA', 'BLOK_RUMAH', 'NO_RUMAH', 'NAMA', 'JENIS_KELAMIN', 'AGAMA', 'STATUS_PERNIKAHAN', 'STATUS_TINGGAL', 'STATUS_WARGA', 'POSISI_KELUARGA', 'TEMPAT_LAHIR', 'TANGGAL_LAHIR', 'NO_HP', 'CREATED_AT'],
    'KAS_ALL_TUNAI': ['ID_TRX','JENIS_TRANSAKSI','USERNAME','ID_WARGA','NAMA_WARGA','STATUS_TINGGAL','BLOK_RUMAH','NO_RUMAH','TANGGAL','KATEGORI','BULAN_IURAN','TAHUN_IURAN','KETERANGAN','METODE_PEMBAYARAN','KREDIT','DEBIT','SALDO','CODE','BUKTI_PEMBAYARAN','BUKTI_KEGIATAN','STATUS_PEMBAYARAN'],
    'KAS_ALL_TRANSFER': ['ID_TRX','JENIS_TRANSAKSI','USERNAME','ID_WARGA','NAMA_WARGA','STATUS_TINGGAL','BLOK_RUMAH','NO_RUMAH','TANGGAL','KATEGORI','BULAN_IURAN','TAHUN_IURAN','KETERANGAN','METODE_PEMBAYARAN','KREDIT','DEBIT','SALDO','CODE','BUKTI_PEMBAYARAN','BUKTI_KEGIATAN','STATUS_PEMBAYARAN'],
    'KAS_ALL_PROJECT_TRANSFER': ['ID_TRX','JENIS_TRANSAKSI','USERNAME','ID_WARGA','NAMA_WARGA','STATUS_TINGGAL','BLOK_RUMAH','NO_RUMAH','TAHUN','BULAN','TANGGAL','KATEGORI','KETERANGAN','QTY','METODE_PEMBAYARAN','KREDIT','DEBIT','SALDO','CODE','BUKTI_PEMBAYARAN','BUKTI_KEGIATAN','STATUS_PEMBAYARAN'],
    'KAS_ALL_PROJECT_TUNAI': ['ID_TRX','JENIS_TRANSAKSI','USERNAME','ID_WARGA','NAMA_WARGA','STATUS_TINGGAL','BLOK_RUMAH','NO_RUMAH','TAHUN','BULAN','TANGGAL','KATEGORI','KETERANGAN','METODE_PEMBAYARAN','KREDIT','DEBIT','SALDO','CODE','BUKTI_PEMBAYARAN','BUKTI_KEGIATAN','STATUS_PEMBAYARAN'],
    'REKAP_IURAN_PROJECT': ['ID_CEKLIST_PRJ','ID_WARGA','NAMA_WARGA','STATUS_TINGGAL','BLOK_RUMAH','NO_RUMAH','TAHUN','BULAN','NOMINAL','TANGGAL_PEMBAYARAN','ID_TRX','BUKTI_PEMBAYARAN','KATEGORI','STATUS'],
    
    // REKAP_IURAN — struktur baku tanpa ID_CEKLIST; ID transaksi bulanan memakai *_ID_TRX.
    'REKAP_IURAN': ['ID_WARGA', 'NAMA_WARGA', 'STATUS_TINGGAL', 'BLOK_RUMAH', 'NO_RUMAH', 'TAHUN',
      'JAN', 'JAN_NOMINAL', 'JAN_TANGGAL_PEMBAYARAN', 'JAN_BUKTI_PEMBAYARAN', 'JAN_ID_TRX',
      'FEB', 'FEB_NOMINAL', 'FEB_TANGGAL_PEMBAYARAN', 'FEB_BUKTI_PEMBAYARAN', 'FEB_ID_TRX',
      'MAR', 'MAR_NOMINAL', 'MAR_TANGGAL_PEMBAYARAN', 'MAR_BUKTI_PEMBAYARAN', 'MAR_ID_TRX',
      'APR', 'APR_NOMINAL', 'APR_TANGGAL_PEMBAYARAN', 'APR_BUKTI_PEMBAYARAN', 'APR_ID_TRX',
      'MEI', 'MEI_NOMINAL', 'MEI_TANGGAL_PEMBAYARAN', 'MEI_BUKTI_PEMBAYARAN', 'MEI_ID_TRX',
      'JUN', 'JUN_NOMINAL', 'JUN_TANGGAL_PEMBAYARAN', 'JUN_BUKTI_PEMBAYARAN', 'JUN_ID_TRX',
      'JUL', 'JUL_NOMINAL', 'JUL_TANGGAL_PEMBAYARAN', 'JUL_BUKTI_PEMBAYARAN', 'JUL_ID_TRX',
      'AGT', 'AGT_NOMINAL', 'AGT_TANGGAL_PEMBAYARAN', 'AGT_BUKTI_PEMBAYARAN', 'AGT_ID_TRX',
      'SEP', 'SEP_NOMINAL', 'SEP_TANGGAL_PEMBAYARAN', 'SEP_BUKTI_PEMBAYARAN', 'SEP_ID_TRX',
      'OKT', 'OKT_NOMINAL', 'OKT_TANGGAL_PEMBAYARAN', 'OKT_BUKTI_PEMBAYARAN', 'OKT_ID_TRX',
      'NOV', 'NOV_NOMINAL', 'NOV_TANGGAL_PEMBAYARAN', 'NOV_BUKTI_PEMBAYARAN', 'NOV_ID_TRX',
      'DES', 'DES_NOMINAL', 'DES_TANGGAL_PEMBAYARAN', 'DES_BUKTI_PEMBAYARAN', 'DES_ID_TRX'],
      
    'LOG_REKONSILIASI': ['ID_REKONSILIASI','TANGGAL_MULAI','CUT_OFF','BULAN','TAHUN','METODE_FILTER','NAMA_BUKU_KAS','SALDO_AWAL','TOTAL_MASUK','TOTAL_KELUAR','SALDO_SISTEM','SALDO_AKTUAL','SELISIH','STATUS','CATATAN_ADMIN','USERNAME_ADMIN','TANGGAL_SELESAI','ID_TRANSAKSI_ADJ'],
    'LOG_PENYESUAIAN_KAS': ['ID_ADJUSTMENT','ID_REKONSILIASI','NAMA_BUKU_KAS','JENIS_ADJUSTMENT','NOMINAL','METODE_PEMBAYARAN','TANGGAL_TRANSAKSI','ALASAN','USERNAME_ADMIN','ID_TRANSAKSI_ADJ','STATUS','CREATED_AT'],
    'PENGATURAN_WEB': ['KEY', 'VALUE'],
    'PENGATURAN_BROADCAST': ['ID_TEMPLATE','NAMA_KATEGORI','MACRO','STATUS','URUTAN'],
    'PENGATURAN_LAPORAN': ['KEY', 'VALUE'],
    'AUDIT_LOG': ['TIMESTAMP', 'USERNAME', 'ACTION', 'DETAIL'],
    'ASET': ['ID_ASET', 'NAMA_BARANG', 'KATEGORI', 'JUMLAH_TOTAL', 'JUMLAH_TERSEDIA', 'KONDISI_FISIK', 'KETERANGAN_LOKASI', 'FOTO', 'PETUGAS', 'CREATED_AT'],
    'PERMOHONAN_LAYANAN': ['ID_TIKET', 'TANGGAL', 'JENIS_LAYANAN', 'NAMA_PEMOHON', 'TELP', 'NIK_NO_RUMAH', 'DETAIL_PERMINTAAN', 'NO_SURAT', 'STATUS', 'ID_WARGA', 'BUKTI_PENYELESAIAN', 'KETERANGAN', 'ESTIMASI_PENGERJAAN', 'TANGGAL_PENYELESAIAN'],
    'PENGADUAN_SARAN': ['ID_TIKET', 'TANGGAL', 'JENIS_LAYANAN', 'NAMA_PENGADUAN', 'NO_WA', 'LOKASI_KEJADIAN', 'DETAIL_PENGADUAN', 'BUKTI_FOTO', 'STATUS', 'ID_WARGA', 'BUKTI_PENYELESAIAN', 'KETERANGAN', 'ESTIMASI_PENGERJAAN', 'TANGGAL_PENYELESAIAN'],
    'AGENDA': ['ID_AGENDA', 'JUDUL_KEGIATAN', 'KATEGORI', 'TANGGAL_JAM', 'LOKASI', 'STATUS', 'PETUGAS', 'CREATED_AT', 'URL_LAPORAN', 'URL_NOTULEN', 'NO_SURAT', 'LAMPIRAN', 'FOTO_URL', 'BODY'],
    'DOKUMENTASI_KEGIATAN': ['ID_KEGIATAN', 'TANGGAL', 'JENIS_KEGIATAN', 'KETERANGAN', 'FOTO_URL', 'DICATAT_OLEH', 'CREATED_AT', 'UPDATED_AT'],
    
    // AGENDA_KEHADIRAN — fitur konfirmasi hadir (1 tombol "Siap Hadir")
    'AGENDA_KEHADIRAN': ['ID_KEHADIRAN', 'ID_AGENDA', 'ID_WARGA', 'NAMA', 'STATUS', 'TANGGAL_KONFIRMASI'],
    
    'PENGUMUMAN': ['ID_PENGUMUMAN', 'TANGGAL', 'TIPE', 'JUDUL', 'ISI_PENGUMUMAN', 'PETUGAS', 'CREATED_AT', 'NO_SURAT', 'LAMPIRAN', 'FOTO_URL'],
    'UMKM': ['ID_UMKM', 'ID_WARGA', 'NAMA_PEMILIK', 'NAMA_USAHA', 'KATEGORI_USAHA', 'DESKRIPSI', 'TELP', 'ALAMAT_LOKASI', 'FOTO_PRODUK', 'STATUS', 'CREATED_AT'],
    'SECURITY_PETUGAS': ['ID_SECURITY', 'NAMA', 'NO_HP', 'FOTO', 'STATUS', 'CREATED_AT'],
    'SECURITY_JADWAL': ['ID_JADWAL', 'ID_SECURITY', 'NAMA', 'TANGGAL', 'SHIFT_CODE', 'JAM_MULAI', 'JAM_SELESAI', 'KETERANGAN'],
    'SECURITY_ABSENSI': ['ID_ABSENSI', 'ID_JADWAL', 'ID_SECURITY', 'NAMA', 'TANGGAL', 'JAM_CHECKIN', 'FOTO_CHECKIN', 'JAM_CHECKOUT', 'FOTO_CHECKOUT', 'STATUS'],
    'MAPPING_KODE_TRANSAKSI': ['KODE', 'NAMA_KATEGORI', 'TIPE', 'KETERANGAN'],
    'NOTIFIKASI': ['ID_NOTIF', 'TIMESTAMP', 'TARGET_ROLE', 'TARGET_USERNAME', 'TARGET_ID_WARGA', 'JUDUL', 'PESAN', 'LINK_PAGE', 'READ_BY'],
    'KONTAK_PENGURUS': ['ID_PENGURUS', 'NAMA', 'JABATAN', 'DESKRIPSI', 'NO_HP']
  };

  Object.keys(schemas).forEach(function(name) {
    var sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    var required = schemas[name];
    var lastCol = sh.getLastColumn();
    var headers = lastCol ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function(v) { return String(v || '').trim(); }) : [];
    
    if (!headers.some(function(v) { return v; })) {
      sh.getRange(1, 1, 1, required.length).setValues([required]);
    } else {
    // Migrasi khusus REKAP_IURAN: rename header berulang jadi prefix per bulan
      if (name === 'REKAP_IURAN') {
        var MONTH_KEYS_LOCAL = ['JAN','FEB','MAR','APR','MEI','JUN','JUL','AGT','SEP','OKT','NOV','DES'];
        var monthCursor = -1; // index bulan terakhir yang ditemukan
        for (var c = 0; c < headers.length; c++) {
          var hUpper = String(headers[c] || '').toUpperCase().trim();
          if (hUpper === 'BUKTI_TRANSFER') {
            sh.getRange(1, c + 1).setValue('TANGGAL_PEMBAYARAN');
            headers[c] = 'TANGGAL_PEMBAYARAN';
            hUpper = 'TANGGAL_PEMBAYARAN';
          }
          // Deteksi kolom bulan
          if (MONTH_KEYS_LOCAL.indexOf(hUpper) >= 0) {
            monthCursor = MONTH_KEYS_LOCAL.indexOf(hUpper);
            continue;
          }
          // Rename header berulang tanpa prefix → prefix bulan
          if (monthCursor >= 0 && (hUpper === 'TANGGAL_PEMBAYARAN' || hUpper === 'BUKTI_PEMBAYARAN' || hUpper === 'ID_TRX_MASUK')) {
            var newName = MONTH_KEYS_LOCAL[monthCursor] + '_' + hUpper;
            sh.getRange(1, c + 1).setValue(newName);
            headers[c] = newName;
          }
        }
      }
      // Sinkronisasi kolom baru
      var normalized = headers.map(function(v) { return v.toUpperCase(); });
      required.forEach(function(h) {
        if (normalized.indexOf(h.toUpperCase()) === -1) {
          sh.getRange(1, sh.getLastColumn() + 1).setValue(h);
          normalized.push(h.toUpperCase());
        }
      });
    }
    sh.setFrozenRows(1);
  });

  // Database keuangan menggunakan empat sheet kas gabungan aktif; tidak membuat sheet kas lama.
  // Setup hanya menyiapkan struktur dan konfigurasi. Jangan hitung ulang saldo di sini
  // karena empat sheet kas aktif dapat berisi ribuan transaksi dan formula saldo yang sudah tersedia.
  // Perhitungan ulang saldo tetap dijalankan oleh alur transaksi yang memerlukannya.

  // Hapus sheet PEMINJAMAN_ASET kalau ada
  var peminjamanSheet = ss.getSheetByName('PEMINJAMAN_ASET');
  if (peminjamanSheet) {
    try { ss.deleteSheet(peminjamanSheet); } catch (e) { Logger.log('Gagal hapus PEMINJAMAN_ASET: ' + e.message); }
  }

  setupDefaultUsers_();
  setupDefaultMapping_();
  ensureBroadcastTemplateSheet_();
  setupProjectMapping_();
  // Sinkronisasi seluruh rekap Project dipisahkan dari setup database.
  // Proses ini membaca transaksi dan memperbarui rekap satu per satu sehingga
  // tidak boleh dijalankan otomatis setiap kali setup struktur database dipanggil.
  setupDefaultRekening_();
  setupDefaultPengaturanLaporan_();

  SpreadsheetApp.flush();
  return 'Database RT DIGITAL berhasil diselaraskan. Struktur dan konfigurasi diperbarui tanpa menghitung ulang saldo seluruh sheet kas.';
}

function setupDefaultUsers_() {
  var sheet = getAppSheet_('Users');
  if (!sheet) return;
  var data = sheet.getDataRange().getValues();
  if (data.length > 1) return;

  var defaults = [
    ['admin', 'admin123', 'Administrator', 'Admin'],
    ['bendahara', 'admin123', 'Bendahara RT', 'Bendahara'],
    ['staff', 'admin123', 'Staff Operasional', 'Staff'],
    ['warga', 'admin123', 'Warga Contoh', 'Warga'],
    ['security', 'admin123', 'Security RT', 'Security']
  ];
  var map = getColumnMap_(sheet);
  defaults.forEach(function(u) {
    var row = new Array(sheet.getLastColumn()).fill('');
    row[map['username']] = u[0];
    row[map['password']] = hashPassword_(u[1]);
    row[map['fullname']] = u[2];
    row[map['role']] = u[3];
    sheet.appendRow(row);
  });
  logAction_('SISTEM', 'SETUP_USERS', 'Membuat 5 akun default.');
}

function setupDefaultMapping_() {
  var sheet = getAppSheet_('MappingKode');
  if (!sheet) return;
  var defaults = [
    [1, 'IPL', 'Pemasukan', 'Iuran Pemeliharaan Lingkungan'],
    [2, 'AIR', 'Pemasukan', 'Iuran Air Bersih'],
    [3, 'DONASI', 'Pemasukan', 'Donasi/Sumbangan'],
    [4, 'THR', 'Pemasukan', 'Tunjangan Hari Raya'],
    [5, 'EVENT AGUSTUS', 'Pemasukan', 'Event Kemerdekaan'],
    [6, 'EVENT MAULID', 'Pemasukan', 'Event Maulid Nabi'],
    [10, 'TOKEN AIR', 'Pengeluaran', 'Pembelian Token Air'],
    [11, 'PEMELIHARAAN INSTALASI AIR', 'Pengeluaran', 'Perbaikan Instalasi Air'],
    [20, 'RETRIBUSI SAMPAH', 'Pengeluaran', 'Retribusi Sampah'],
    [21, 'KEBERSIHAN DAN TUKANG KEBUN', 'Pengeluaran', 'Gaji Kebersihan'],
    [30, 'KEAMANAN DAN CCTV', 'Pengeluaran', 'Gaji Security'],
    [31, 'PEMELIHARAAN LINGKUNGAN', 'Pengeluaran', 'Pemeliharaan Lingkungan'],
    [32, 'PEMBANGUNAN LINGKUNGAN', 'Pengeluaran', 'Pembangunan'],
    [33, 'MUTASI PINDAH DANA', 'Pemasukan', 'Mutasi antar rekening - pemasukan'],
    [33, 'MUTASI PINDAH DANA', 'Pengeluaran', 'Mutasi antar rekening - pengeluaran'],
    [35, 'BIAYA ADMIN BANK', 'Pengeluaran', 'Biaya administrasi bank'],
    [40, 'KONSUMSI RAPAT/KERJABAKTI', 'Pengeluaran', 'Konsumsi Rapat'],
    [50, 'DONASI MASJID', 'Pengeluaran', 'Donasi Masjid'],
    [60, 'KEMATIAN', 'Pengeluaran', 'Biaya Kematian']
  ];
  var data = sheet.getDataRange().getValues(), map = getColumnMap_(sheet), seen = {};
  for (var i = 1; i < data.length; i++) {
    var key = String(v2Cell_(data[i], map, 'KODE', '')).trim() + '|' + String(v2Cell_(data[i], map, 'TIPE', '')).trim().toLowerCase() + '|' + String(v2Cell_(data[i], map, 'NAMA_KATEGORI', '')).trim().toUpperCase();
    seen[key] = true;
  }
  defaults.forEach(function(d) {
    var key = String(d[0]).trim() + '|' + String(d[2]).trim().toLowerCase() + '|' + String(d[1]).trim().toUpperCase();
    if (!seen[key]) { sheet.appendRow(d); seen[key] = true; }
  });
}

function setupDefaultRekening_() {
  var sheet = getAppSheet_('Settings');
  if (!sheet) return;
  var data = sheet.getDataRange().getValues();
  var map = getColumnMap_(sheet);
  var existing = {};
  for (var i = 1; i < data.length; i++) {
    var k = String(data[i][map['key']] || '').trim().toUpperCase();
    if (k) existing[k] = true;
  }
  var defaults = [
    ['REKENING_BANK', 'BCA'],
    ['REKENING_NO', '6822090890'],
    ['REKENING_ATAS_NAMA', 'Joni Evendi'],
    ['REKENING_WARNING', 'Tidak menerima pembayaran selain ke rekening bendahara. Pembayaran ke rekening lain akan mengakibatkan status iuran Anda DITOLAK oleh sistem.'],
    ['REKENING_PROJECT_BANK', ''],
    ['REKENING_PROJECT_NO', ''],
    ['REKENING_PROJECT_ATAS_NAMA', ''],
    ['REKENING_PROJECT_WARNING', 'Gunakan rekening khusus pembayaran iuran Project/Sosial.']
  ];
  defaults.forEach(function(d) {
    if (!existing[d[0]]) sheet.appendRow(d);
  });
}

function setupDefaultPengaturanLaporan_() {
  var sh = getAppSheet_('PengaturanLaporan');
  if (!sh) return;
  var data = sh.getDataRange().getValues();
  if (data.length > 1) return; // sudah ada isi
  var defaults = [
    ['SALDO_AWAL', '0'],
    ['DANA_DITAHAN', '0'],
    ['BIAYA_FIX', '{}'] // JSON: { "RETRIBUSI TAGIHAN SAMPAH": 1000000, "KEAMANAN DAN GAJI SECURITY": 4500000, ... }
  ];
  defaults.forEach(function(d) { sh.appendRow(d); });
}

/**
 * Entry point Web App.
 */
function doGet(e) {
  var page = e && e.parameter ? String(e.parameter.page || '').toLowerCase() : '';
  var fileName = page === 'dashboard' ? 'dashboard' : 'index';
  
  var settings = {};
  try {
    settings = getPublicSettings() || {};
  } catch(err) {
    Logger.log('Gagal load settings di doGet: ' + err.message);
  }

  var template = HtmlService.createTemplateFromFile(fileName);
  template.BrandSettings = settings;
  
  var output = template.evaluate()
    .setTitle(page === 'dashboard' ? 'Dashboard Administrasi RT/RW' : 'Portal RT/RW Digital')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);

  // Icon tab browser: ikon tab khusus (Pengaturan) -> logo menu -> logo perumahan (Logo Universal)
  try {
    var favUrl = driveToLh3Url_(settings.favicon_url || settings.menu_logo_url || settings.logo_url || settings.LOGO_URL || '');
    if (favUrl) output.setFaviconUrl(favUrl);
  } catch (favErr) {
    Logger.log('Gagal set favicon di doGet: ' + favErr.message);
  }
  return output;
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getScriptUrl() {
  try {
    var url = ScriptApp.getService().getUrl();
    if (url && url.indexOf('/exec') !== -1) return url;
  } catch (e) {}
  try {
    var id = ScriptApp.getScriptId();
    return 'https://script.google.com/macros/s/' + id + '/exec';
  } catch (e) {
    return '';
  }
}

// ==================== HELPER UMUM ====================

/**
 * Ambil sheet berdasarkan nama logis. PEMINJAMAN_ASET sudah dihapus.
 */
function getAppSheetLegacyImpl_(logicalName) {
  var map = {
    'Users': ['DATA_USER', 'DATA_USERS', 'USERS'],
    'Warga': ['DATA_WARGA', 'WARGA'],
    'Iuran': ['KAS_MASUK', 'IURAN'],
    'Kas_Keluar': ['KAS_KELUAR'],
    'KasMasukProject': ['KAS_MASUK_PROJECT'],
    'KasKeluarProject': ['KAS_KELUAR_PROJECT'],
    'Ceklist_Iuran': ['REKAP_IURAN', 'CEKLIST_IURAN'],
    'Rekap_Iuran': ['REKAP_IURAN', 'CEKLIST_IURAN'],
    'Settings': ['PENGATURAN_WEB', 'SETTINGS'],
    'PengaturanLaporan': ['PENGATURAN_LAPORAN'],
    'AuditLog': ['AUDIT_LOG'],
    'Aset': ['ASET'],
    'Permohonan_Surat': ['PERMOHONAN_LAYANAN'],
    'Pengaduan_Saran': ['PENGADUAN_SARAN'],
    'Agenda': ['AGENDA'],
    'AgendaKehadiran': ['AGENDA_KEHADIRAN'],
    'Pengumuman': ['PENGUMUMAN'],
    'UMKM': ['UMKM'],
    'SecurityPetugas': ['SECURITY_PETUGAS'],
    'SecurityJadwal': ['SECURITY_JADWAL'],
    'SecurityAbsensi': ['SECURITY_ABSENSI'],
    'MappingKode': ['MAPPING_KODE_TRANSAKSI'],
    'Notifikasi': ['NOTIFIKASI'],
    'Pengurus': ['KONTAK_PENGURUS']
  };
  var names = map[logicalName] || [logicalName];
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  for (var i = 0; i < names.length; i++) {
    var sh = ss.getSheetByName(names[i]);
    if (sh) return sh;
  }
  return null;
}

function getColumnMapLegacyImpl_(sheetOrData) {
  var headers;
  if (Array.isArray(sheetOrData)) {
    headers = sheetOrData.length ? sheetOrData[0] : [];
  } else if (sheetOrData && typeof sheetOrData.getLastColumn === 'function') {
    var lastCol = sheetOrData.getLastColumn();
    headers = lastCol ? sheetOrData.getRange(1, 1, 1, lastCol).getValues()[0] : [];
  } else {
    return {};
  }
  var map = {};
  headers.forEach(function(h, i) {
    var raw = String(h == null ? '' : h).trim().toLowerCase();
    if (!raw) return;
    var key = raw.replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '');
    map[raw] = i;
    map[key] = i;
    map[key.toUpperCase()] = i;
  });
  var aliases = {
    no_hp: ['telp', 'no_wa', 'nomor_hp', 'nomor_telepon'],
    telp: ['no_hp', 'no_wa', 'nomor_hp', 'nomor_telepon'],
    petugas: ['fullname', 'nama_petugas'],
    fullname: ['petugas', 'nama_lengkap'],
    bukti: ['bukti_pembayaran', 'url_bukti'],
    bukti_pembayaran: ['bukti', 'url_bukti'],
    jumlah: ['debit', 'kredit', 'nominal'],
    debit: ['jumlah', 'nominal'],
    kredit: ['jumlah', 'nominal'],
    tanggal_keluar: ['tanggal'],
    id_iuran: ['id_trx_masuk'],
    id_keluar: ['id_trx_keluar'],
    id_ceklis: ['id_ceklist', 'id_checklist'],
    jan: ['januari'], feb: ['februari'], mar: ['maret'], apr: ['april'],
    mei: ['mei'], jun: ['juni'], jul: ['juli'], agt: ['agustus', 'agu'],
    sep: ['september'], okt: ['oktober'], nov: ['november'], des: ['desember'],
    nama_kk: ['nama_kepala_keluarga', 'nama'],
    status: ['status_usaha', 'status_petugas', 'status_hadir'],
    nama: ['nama_petugas', 'nama_security', 'nama_lengkap'],
    id_security: ['security_id', 'id_petugas'],
    shift_code: ['shift', 'kode_shift'],
    tanggal: ['tanggal_jadwal', 'tanggal_tugas'],
    jam_mulai: ['mulai'],
    jam_selesai: ['selesai'],
    foto: ['foto_profil', 'photo']
  };
  Object.keys(aliases).forEach(function(k) {
    if (map[k] === undefined && map[k.toUpperCase()] === undefined) {
      for (var a = 0; a < aliases[k].length; a++) {
        var alias = aliases[k][a];
        if (map[alias] !== undefined) { map[k] = map[k.toUpperCase()] = map[alias]; break; }
        if (map[alias.toUpperCase()] !== undefined) { map[k] = map[k.toUpperCase()] = map[alias.toUpperCase()]; break; }
      }
    }
  });
  return map;
}

/**
 * Normalisasi ringan kunci rumah untuk pencocokan keluarga.
 * Hanya memangkas spasi di awal/akhir dan menyeragamkan kapitalisasi.
 * Tanda baca dan angka nol dipertahankan agar alamat berbeda tidak tergabung.
 */
function normHouseKey_(v) {
  return String(v == null ? '' : v).trim().toUpperCase();
}

/**
 * [FIX] google.script.run mengembalikan null jika ada objek Date di dalam hasil.
 * Fungsi ini mengubah semua Date menjadi teks sebelum dikirim ke browser.
 */
function sanitizeForClient_(v) {
  if (v === null || v === undefined) return v;
  if (v instanceof Date) {
    if (isNaN(v.getTime())) return '';
    var hasTime = v.getHours() !== 0 || v.getMinutes() !== 0;
    return Utilities.formatDate(v, Session.getScriptTimeZone(), hasTime ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
  }
  if (Array.isArray(v)) return v.map(sanitizeForClient_);
  if (typeof v === 'object') {
    var out = {};
    Object.keys(v).forEach(function(k) { out[k] = sanitizeForClient_(v[k]); });
    return out;
  }
  return v;
}

function safeDateFormat_(value) {
  if (!value) return '';
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(value);
}

function auditDateKey_(value) {
  if (!value) return '';
  if (value instanceof Date) return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var s = String(value).trim();
  var iso = s.match(/^(\d{4}-\d{2}-\d{2})/);
  if (iso) return iso[1];
  var dmy = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);
  if (dmy) return dmy[3] + '-' + ('0' + dmy[2]).slice(-2) + '-' + ('0' + dmy[1]).slice(-2);
  return s;
}

function auditTimeText_(value) {
  if (value === undefined || value === null || value === '') return '';
  if (value instanceof Date) {
    try { return Utilities.formatDate(value, Session.getScriptTimeZone(), 'HH:mm'); } catch (e) {}
  }
  var s = String(value).trim();
  var m = s.match(/(\d{1,2}):(\d{2})/);
  if (m) return ('0' + m[1]).slice(-2) + ':' + m[2];
  return s;
}

function sanitizeInput_(value, maxLength) {
  if (value === null || value === undefined || value === '') return '';
  maxLength = maxLength || 500;
  var cleaned = String(value).replace(/<[^>]*>/g, '').trim().substring(0, maxLength);
  // Mencegah teks masukan diperlakukan sebagai formula ketika disimpan ke Sheets.
  // Angka/formula bisnis harus diproses melalui field numerik khusus, bukan helper teks ini.
  if (/^[=+\-@]/.test(cleaned)) cleaned = "'" + cleaned;
  return cleaned;
}

function sanitizePhone_(hp) {
  if (hp === undefined || hp === null) return '';
  var str = String(hp).trim().replace(/[^0-9]/g, '');
  if (!str) return '';
  if (str.startsWith('8')) str = '0' + str;
  else if (str.startsWith('628')) str = '08' + str.substring(3);
  return str;
}

function normalizeStay_(v) {
  var s = String(v || '').trim().toUpperCase();
  if (!s) return '';
  if (s.indexOf('KONTRAK') >= 0) return 'KONTRAK';
  if (s.indexOf('TIDAK MENETAP') >= 0 || s.indexOf('TIDAK TETAP') >= 0) return 'TIDAK MENETAP';
  if (s.indexOf('MENETAP') >= 0 || s.indexOf('TETAP') >= 0) return 'MENETAP';
  return s;
}

function hashPassword_(password) {
  var rawHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password);
  var txtHash = '';
  for (var i = 0; i < rawHash.length; i++) {
    var hashVal = rawHash[i];
    if (hashVal < 0) hashVal += 256;
    if (hashVal.toString(16).length === 1) txtHash += '0';
    txtHash += hashVal.toString(16);
  }
  return txtHash;
}

function publicCacheModulesForAction_(act) {
  act = String(act || '').toUpperCase();
  var names = [];
  if (!/PROJECT/.test(act) && /WARGA|KAS_|ARUS_KAS|APPROVE_PAYMENT|ASET|REKONSILIASI|RECONCILIATION|IMPORT_KAS|IMPORT_ARSIP|CASH_ADJUSTMENT/.test(act)) names.push('fin', 'dashboard_stats');
  if (/AGENDA|PENGUMUMAN/.test(act)) names.push('agenda');
  if (/UMKM/.test(act)) names.push('umkm');
  if (/DOKUMENTASI/.test(act)) names.push('dokumentasi_pemeliharaan', 'dokumentasi_pembangunan');
  if (/SETTINGS|LOGO|IKON/.test(act)) names.push('settings');
  if (/KONTAK_PENGURUS/.test(act)) names.push('ketua_contact');
  return names.filter(function(v, i, a) { return a.indexOf(v) === i; });
}
// PERFORMA SIMPAN/UPLOAD: false = setelah simpan, cache publik hanya DIBATALKAN (tidak dibangun ulang saat itu juga).
// Dibangun lagi oleh trigger 5 menit atau oleh pembaca pertama. Ubah ke true untuk kembali ke perilaku lama
// (cache langsung hangat, tetapi setiap simpan menunggu pembangunan ulang data keuangan/statistik publik).
var WARM_SYNC_AFTER_WRITE_ = false; // nilai BAWAAN. Bisa ditimpa tanpa edit kode lewat Script Properties (lihat fungsi di bawah).
var WARM_SYNC_MEMO_ = null;
/**
 * Saklar efektif: Script Property 'WARM_SYNC_AFTER_WRITE' ('true'/'false') menang; jika belum diset, pakai konstanta di atas.
 * HANYA memengaruhi logAction_ (pemanasan cache sesaat setelah simpan). TIDAK menyentuh trigger 5 menit
 * (installPublicWarmCacheTrigger / warmPublicCachesScheduled_), yang tetap berjalan apa pun nilai saklar ini.
 */
function isWarmSyncAfterWrite_() {
  if (WARM_SYNC_MEMO_ !== null) return WARM_SYNC_MEMO_;
  var on = !!WARM_SYNC_AFTER_WRITE_;
  try {
    var p = PropertiesService.getScriptProperties().getProperty('WARM_SYNC_AFTER_WRITE');
    if (p !== null && p !== '') on = /^(true|1|ya|on)$/i.test(String(p).trim());
  } catch (e) {}
  WARM_SYNC_MEMO_ = on;
  return on;
}
/** Jalankan manual dari editor Apps Script: simpan jadi LAMBAT tapi cache langsung hangat (perilaku lama). */
function aktifkanWarmSyncSetelahSimpan() { PropertiesService.getScriptProperties().setProperty('WARM_SYNC_AFTER_WRITE', 'true'); WARM_SYNC_MEMO_ = null; return cekWarmSyncSetelahSimpan(); }
/** Jalankan manual: simpan CEPAT; cache dibangun trigger 5 menit / pengunjung pertama. */
function matikanWarmSyncSetelahSimpan() { PropertiesService.getScriptProperties().setProperty('WARM_SYNC_AFTER_WRITE', 'false'); WARM_SYNC_MEMO_ = null; return cekWarmSyncSetelahSimpan(); }
/** Lihat status saklar + apakah trigger 5 menit terpasang. */
function cekWarmSyncSetelahSimpan() {
  WARM_SYNC_MEMO_ = null;
  var trig = ScriptApp.getProjectTriggers().filter(function(t) { return t.getHandlerFunction() === 'warmPublicCachesScheduled_'; }).length;
  var r = { warmSyncSetelahSimpan: isWarmSyncAfterWrite_(), triggerLimaMenitTerpasang: trig > 0, jumlahTrigger: trig,
    catatan: trig > 0 ? 'OK: trigger 5 menit aktif, tidak terpengaruh saklar.' : 'PERINGATAN: trigger 5 menit belum terpasang. Jalankan installPublicWarmCacheTrigger().' };
  Logger.log(JSON.stringify(r)); return r;
}
function logAction_(username, action, detail) {
  var act = String(action || '').toUpperCase();
  if (!/^(LOGIN|ACCEPT_TERMS|SECURITY_CHECKIN|SECURITY_CHECKOUT)/.test(act)) dataVerBump_();
  var modules = publicCacheModulesForAction_(act);
  var authChanged = /USER|PROFILE|TERMS|LOGIN|IMPORT|SETUP/.test(act);
  try { if (modules.length) publicCacheClear_(false, modules); if (authChanged) publicCacheClear_(true); VERIF_MEMO_ = null; } catch (eC) {}
  try {
    var sheet = getAppSheet_('AuditLog');
    if (sheet) sheet.appendRow([new Date(), username || 'SISTEM', action, String(detail || '').substring(0, 500)]);
  } catch (e) { Logger.log('Gagal audit log: ' + e.toString()); }
  // Refresh hanya modul terdampak setelah transaksi selesai; modul lain tetap warm.
  // PERFORMA: ACC/tolak pembayaran TIDAK memanaskan cache secara sinkron (membangun ulang data keuangan publik
  // + statistik dashboard = beberapa detik). Cache sudah dibatalkan di atas, jadi pembacaan berikutnya / trigger
  // 5-menit membangunnya kembali; data tetap benar.
  var skipWarm = !isWarmSyncAfterWrite_() || /^(APPROVE|REJECT)_PAYMENT/.test(act);
  if (modules.length && !skipWarm) { try { warmPublicCaches_('mutation:' + act, modules); } catch (eWarm) { Logger.log('Warm cache pascatransaksi gagal: ' + eWarm); } }
}

// ==================== HEADER / KOLOM DINAMIS ====================

function auditEnsureHeaders_(sheet, headers) {
  var map = getColumnMap_(sheet);
  (headers || []).forEach(function(header) {
    var key = String(header).toLowerCase();
    if (map[key] === undefined) {
      var nextCol = sheet.getLastColumn() + 1;
      sheet.getRange(1, nextCol).setValue(header);
      map = getColumnMap_(sheet);
    }
  });
  return map;
}

function auditEnsureColumn_(sheet, header) {
  var m = getColumnMap_(sheet);
  if (m[String(header).toLowerCase()] !== undefined) return m;
  var col = sheet.getLastColumn() + 1;
  sheet.getRange(1, col).setValue(header);
  return getColumnMap_(sheet);
}

function auditDriveImageUrl_(value) {
  var s = String(value || '').trim();
  if (!s) return '';
  if (/^data:image\//i.test(s) || /googleusercontent\.com/i.test(s)) return s;
  var m = s.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?id=)([A-Za-z0-9_-]+)/i) || s.match(/[?&]id=([A-Za-z0-9_-]+)/);
  return m ? 'https://drive.google.com/uc?export=view&id=' + m[1] : s;
}

/**
 * [FIX LOGO/FOTO PDF] Ubah URL Drive apa pun (file/d/ID/view, open?id=, uc?id=)
 * menjadi URL gambar langsung (lh3.googleusercontent.com/d/ID) yang bisa tampil di <img>.
 */
function driveToLh3Url_(value) {
  var u = auditDriveImageUrl_(value);
  return u ? u.replace('drive.google.com/uc?export=view&id=', 'lh3.googleusercontent.com/d/') : '';
}

// ==================== TANDA TANGAN DOKUMEN (diatur di Pengaturan) ====================
// Settings key TTD_DOKUMEN = JSON { kunci_dokumen: ['Jabatan1','Jabatan2',...] } (maks. 4, urut kiri ke kanan).
// Kunci tidak ada -> pakai bawaan di bawah. Array kosong -> dokumen dicetak tanpa blok tanda tangan.
var SIGN_DEFAULTS_ = {"laporan_ringkasan": ["Ketua RT", "Admin", "Bendahara"], "laporan_pemeliharaan": ["Wakil RT", "Sekretaris"], "laporan_dokumentasi": ["Wakil RT", "Sekretaris"], "laporan_arus_kas": ["Ketua RT", "Admin", "Bendahara"], "arus_kas": ["Ketua RT", "Admin", "Bendahara"], "arus_kas_project": ["Ketua RT", "Admin", "Bendahara"], "kegiatan_pemeliharaan": ["Wakil RT", "Sekretaris"], "kegiatan_pembangunan": ["Wakil RT", "Sekretaris"], "rekap_iuran": ["Admin", "Bendahara"], "rekap_project": ["Admin", "Bendahara"], "kartu_iuran": ["Ketua RT", "Admin", "Bendahara"], "kartu_project": ["Ketua RT", "Admin", "Bendahara"], "pengumuman": ["Ketua RT", "Sekretaris"], "agenda": ["Ketua RT", "Sekretaris"]};
var SIGN_CFG_MEMO_ = null;
function getSignConfig_() {
  if (SIGN_CFG_MEMO_ !== null) return SIGN_CFG_MEMO_;
  var cfg = {};
  try {
    var sh = getAppSheet_('Settings');
    if (sh && sh.getLastRow() > 1) {
      var m = getColumnMap_(sh), d = sh.getDataRange().getValues();
      for (var i = 1; i < d.length; i++) {
        if (String(d[i][m['key']] || '').trim().toUpperCase() === 'TTD_DOKUMEN') { cfg = JSON.parse(String(d[i][m['value']] || '{}')) || {}; break; }
      }
    }
  } catch (e) { cfg = {}; }
  SIGN_CFG_MEMO_ = cfg;
  return cfg;
}
function getSignRoles_(key) {
  var v = getSignConfig_()[key];
  if (Array.isArray(v)) return v.map(function(x) { return String(x || '').trim(); }).filter(Boolean).slice(0, 4);
  return (SIGN_DEFAULTS_[key] || []).slice();
}

/** Render blok tanda tangan dari KONTAK_PENGURUS tanpa mengubah data transaksi. */
function buildPdfSignaturesHtml_(roles) {
  roles = roles || [];
  if (!roles.length) return '';
  var sheet = getPengurusSheet_();
  var values = sheet.getDataRange().getValues();
  var map = getColumnMap_(sheet);
  function norm(v) { return String(v || '').toLowerCase().replace(/\s+/g, ' ').trim(); }
  function esc(v) { return String(v == null ? '' : v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;'); }
  var people = [];
  for (var i=1;i<values.length;i++) {
    if (!values[i][map['id_pengurus']]) continue;
    people.push({nama:values[i][map['nama']], jabatan:values[i][map['jabatan']], url:map['signature_url'] !== undefined ? values[i][map['signature_url']] : ''});
  }
  var blocks = roles.map(function(role) {
    var wanted = norm(role);
    var p = null;
    for (var j=0;j<people.length;j++) {
      var got = norm(people[j].jabatan);
      if (got === wanted || (wanted === 'wakil rt' && /wakil\s*rt|koordinator/.test(got)) || (wanted === 'seksi lingkungan' && /seksi\s*lingkungan/.test(got))) { p=people[j]; break; }
    }
    if (!p) { for (var j2=0;j2<people.length;j2++) { var got2 = norm(people[j2].jabatan); if (wanted && got2.indexOf(wanted) >= 0 && !(wanted === 'ketua rt' && /wakil/.test(got2))) { p=people[j2]; break; } } }
    var img = p && p.url ? '<img src="'+esc(driveToLh3Url_(p.url))+'" referrerpolicy="no-referrer" style="display:block;width:auto;height:auto;max-width:100%;max-height:62px;object-fit:contain;margin:6px auto;">' : '<div style="height:74px"></div>';
    return '<td style="width:'+ (100/roles.length) +'%;max-width:'+ (100/roles.length) +'%;box-sizing:border-box;text-align:center;vertical-align:bottom;padding:8px 5px 0;font-size:11px;overflow-wrap:anywhere;word-break:normal;"><div style="font-weight:700;">'+esc(role)+'</div>'+img+'<div style="font-weight:700;overflow-wrap:anywhere;"><u>'+(p?esc(p.nama):'................................')+'</u></div></td>';
  }).join('');
  return '<table class="rt-pdf-signatures" style="width:100%;table-layout:fixed;border-collapse:collapse;margin-top:24px;break-inside:avoid;page-break-inside:avoid;"><tbody><tr>'+blocks+'</tr></tbody></table>';
}

// ==================== MAPPING KODE TRANSAKSI ====================

/**
 * Mapping nama kategori -> kode.
 * @param {string=} tipe 'Pemasukan' | 'Pengeluaran' (opsional). Nama kategori yang sama boleh ada
 *   di dua tipe (mis. PEMBANGUNAN LINGKUNGAN), jadi pemanggil sebaiknya menyebut tipe.
 *   Tanpa tipe: perilaku lama (baris pertama yang ditemukan dipakai).
 */
function getMappingKodeTransaksi_(tipe) {
  var sheet = getAppSheet_('MappingKode');
  var list = {};
  var wantTipe = tipe ? String(tipe).trim().toLowerCase() : '';
  if (sheet && sheet.getLastRow() > 1) {
    var data = sheet.getDataRange().getValues();
    var map = getColumnMap_(sheet);
    for (var i = 1; i < data.length; i++) {
      var kode = String(data[i][map['kode']] || '').trim();
      var nama = String(data[i][map['nama_kategori']] || '').trim();
      if (wantTipe) {
        var t = String(data[i][map['tipe']] || '').trim().toLowerCase();
        if (t && t !== wantTipe) continue;
      }
      if (kode && list[nama.toUpperCase()] === undefined) list[nama.toUpperCase()] = kode;
    }
  }
  if (Object.keys(list).length === 0) {
    list = {
      'IPL': 1, 'AIR': 2, 'DONASI': 3, 'THR': 4, 'EVENT AGUSTUS': 5, 'EVENT MAULID': 6,
      'TOKEN AIR': 10, 'PEMELIHARAAN INSTALASI AIR': 11, 'RETRIBUSI TAGIHAN SAMPAH': 20,
      'KEBERSIHAN DAN GAJI TUKANG KEBUN': 21, 'KEAMANAN DAN GAJI SECURITY': 30,
      'PEMELIHARAAN LINGKUNGAN': 31, 'PEMBANGUNAN LINGKUNGAN': 32,
      'KONSUMSI RAPAT/KERJABAKTI': 40, 'DONASI MASJID': 50, 'KEMATIAN': 60
    };
  }
  return list;
}

/** Peta kebalikan: kode -> nama kategori (semua tipe), dipakai Laporan Bulanan. */
function getMappingKodeReverse_() {
  var rev = {};
  var sheet = getAppSheet_('MappingKode');
  if (sheet && sheet.getLastRow() > 1) {
    var data = sheet.getDataRange().getValues();
    var map = getColumnMap_(sheet);
    for (var i = 1; i < data.length; i++) {
      var kode = String(data[i][map['kode']] || '').trim();
      var nama = String(data[i][map['nama_kategori']] || '').trim().toUpperCase();
      if (kode && nama && rev[kode] === undefined) rev[kode] = nama;
    }
  }
  if (Object.keys(rev).length === 0) {
    var def = getMappingKodeTransaksi_();
    Object.keys(def).forEach(function(k) { rev[String(def[k])] = k; });
  }
  return rev;
}

function getMappingKodeData(token) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var sheet = getAppSheet_('MappingKode');
  if (!sheet) return { success: true, data: [] };
  var data = sheet.getDataRange().getValues();
  var map = getColumnMap_(sheet);
  var result = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][map['kode']]) continue;
    result.push({
      kode: data[i][map['kode']],
      nama_kategori: data[i][map['nama_kategori']],
      tipe: data[i][map['tipe']],
      keterangan: data[i][map['keterangan']]
    });
  }
  return { success: true, data: result };
}

function saveMappingKode(token, form) {
  var auth = requireRole_(token, 'Admin');
  if (!auth.authorized) return auth;
  form.kode = sanitizeInput_(form.kode, 10);
  form.nama_kategori = sanitizeInput_(form.nama_kategori, 100).toUpperCase();
  form.tipe = sanitizeInput_(form.tipe, 20);
  form.keterangan = sanitizeInput_(form.keterangan, 200);
  if (!form.kode || !form.nama_kategori || !form.tipe) {
    return { success: false, message: 'Kode, Nama Kategori, dan Tipe wajib diisi.' };
  }
  var sheet = getAppSheet_('MappingKode');
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var data = sheet.getDataRange().getValues();
    var map = getColumnMap_(sheet);
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][map['nama_kategori']]).toUpperCase() === form.nama_kategori &&
          String(data[i][map['tipe']] || '').trim().toLowerCase() === String(form.tipe).trim().toLowerCase() &&
          String(data[i][map['kode']]) !== form.kode &&
          String(data[i][map['kode']]) !== String(form.old_kode || '')) {
        return { success: false, message: 'Nama kategori sudah ada untuk tipe ' + form.tipe + '.' };
      }
    }
    if (form.isEdit && form.old_kode) {
      for (var j = 1; j < data.length; j++) {
        if (String(data[j][map['kode']]) === String(form.old_kode) && (!form.old_tipe || String(data[j][map['tipe']] || '').trim().toLowerCase() === String(form.old_tipe).trim().toLowerCase())) {
          sheet.getRange(j + 1, map['kode'] + 1).setValue(form.kode);
          sheet.getRange(j + 1, map['nama_kategori'] + 1).setValue(form.nama_kategori);
          sheet.getRange(j + 1, map['tipe'] + 1).setValue(form.tipe);
          sheet.getRange(j + 1, map['keterangan'] + 1).setValue(form.keterangan);
          return { success: true };
        }
      }
      return { success: false, message: 'Mapping tidak ditemukan.' };
    } else {
      for (var k = 1; k < data.length; k++) {
        if (String(data[k][map['kode']]) === form.kode && String(data[k][map['tipe']] || '').trim().toLowerCase() === String(form.tipe).trim().toLowerCase()) return { success: false, message: 'Kode sudah digunakan untuk tipe transaksi ini.' };
      }
      sheet.appendRow([form.kode, form.nama_kategori, form.tipe, form.keterangan]);
      return { success: true };
    }
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function deleteMappingKode(token, kode, tipe) {
  var auth = requireRole_(token, 'Admin');
  if (!auth.authorized) return auth;
  var sheet = getAppSheet_('MappingKode');
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var data = sheet.getDataRange().getValues();
    var map = getColumnMap_(sheet);
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][map['kode']]) === String(kode) && (!tipe || String(data[i][map['tipe']] || '').trim().toLowerCase() === String(tipe).trim().toLowerCase())) {
        sheet.deleteRow(i + 1);
        return { success: true };
      }
    }
    return { success: false, message: 'Mapping tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

// ==================== KONTAK PENGURUS ====================

/** Pastikan sheet KONTAK_PENGURUS ada (dibuat otomatis jika belum ada, tanpa perlu setup ulang). */
function getPengurusSheet_() {
  var sh = getAppSheet_('Pengurus');
  if (sh) { auditEnsureHeaders_(sh, ['id_pengurus','nama','jabatan','deskripsi','no_hp','signature_url']); return sh; }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  sh = ss.insertSheet('KONTAK_PENGURUS');
  sh.getRange(1, 1, 1, 6).setValues([['ID_PENGURUS', 'NAMA', 'JABATAN', 'DESKRIPSI', 'NO_HP', 'SIGNATURE_URL']]);
  sh.setFrozenRows(1);
  return sh;
}

/** Daftar kontak pengurus: bisa dilihat semua role yang sudah login. */
function getKontakPengurus(token) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  var sheet = getPengurusSheet_();
  var data = sheet.getDataRange().getValues();
  var map = getColumnMap_(sheet);
  var result = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][map['id_pengurus']]) continue;
    result.push({
      id_pengurus: String(data[i][map['id_pengurus']]),
      nama: String(data[i][map['nama']] || ''),
      jabatan: String(data[i][map['jabatan']] || ''),
      deskripsi: String(data[i][map['deskripsi']] || ''),
      no_hp: sanitizePhone_(data[i][map['no_hp']]),
      signature_url: map['signature_url'] !== undefined ? String(data[i][map['signature_url']] || '') : ''
    });
  }
  return { success: true, data: result };
}

function saveKontakPengurus(token, form) {
  var auth = requireRole_(token, 'Admin');
  if (!auth.authorized) return auth;
  form = form || {};
  var nama = sanitizeInput_(form.nama, 100);
  var jabatan = sanitizeInput_(form.jabatan, 100);
  var deskripsi = sanitizeInput_(form.deskripsi, 300);
  var noHp = sanitizePhone_(form.no_hp);
  var signatureUrl = sanitizeInput_(form.signature_url, 1000);
  if (!nama || !jabatan || !noHp) {
    return { success: false, message: 'Nama, Jabatan, dan Nomor HP wajib diisi.' };
  }
  var sheet = getPengurusSheet_();
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var data = sheet.getDataRange().getValues();
    var map = getColumnMap_(sheet);
    if (form.isEdit && form.id_pengurus) {
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][map['id_pengurus']]) === String(form.id_pengurus)) {
          sheet.getRange(i + 1, map['nama'] + 1).setValue(nama);
          sheet.getRange(i + 1, map['jabatan'] + 1).setValue(jabatan);
          sheet.getRange(i + 1, map['deskripsi'] + 1).setValue(deskripsi);
          sheet.getRange(i + 1, map['no_hp'] + 1).setNumberFormat('@').setValue(noHp);
          if (signatureUrl && map['signature_url'] !== undefined) sheet.getRange(i + 1, map['signature_url'] + 1).setValue(signatureUrl);
          logAction_(auth.username, 'UPDATE_KONTAK_PENGURUS', 'Memperbarui kontak pengurus: ' + nama);
          return { success: true };
        }
      }
      return { success: false, message: 'Data pengurus tidak ditemukan.' };
    }
    var id = 'PGR-' + Utilities.getUuid().replace(/-/g, '').substring(0, 8).toUpperCase();
    var row = new Array(sheet.getLastColumn()).fill('');
    row[map['id_pengurus']] = id;
    row[map['nama']] = nama;
    row[map['jabatan']] = jabatan;
    row[map['deskripsi']] = deskripsi;
    row[map['no_hp']] = noHp;
    if (map['signature_url'] !== undefined) row[map['signature_url']] = signatureUrl;
    sheet.appendRow(row);
    sheet.getRange(sheet.getLastRow(), map['no_hp'] + 1).setNumberFormat('@').setValue(noHp);
    logAction_(auth.username, 'ADD_KONTAK_PENGURUS', 'Menambah kontak pengurus: ' + nama);
    return { success: true };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function deleteKontakPengurus(token, idPengurus) {
  var auth = requireRole_(token, 'Admin');
  if (!auth.authorized) return auth;
  var sheet = getPengurusSheet_();
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var data = sheet.getDataRange().getValues();
    var map = getColumnMap_(sheet);
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][map['id_pengurus']]) === String(idPengurus)) {
        sheet.deleteRow(i + 1);
        logAction_(auth.username, 'DELETE_KONTAK_PENGURUS', 'Menghapus kontak pengurus: ' + data[i][map['nama']]);
        return { success: true };
      }
    }
    return { success: false, message: 'Data pengurus tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

// ==================== SESSION & AUTH ====================

function getSecretKey_() {
  var props = PropertiesService.getScriptProperties();
  var secret = props.getProperty('APP_SECRET_KEY');
  if (!secret) {
    secret = Utilities.getUuid() + '-' + Date.now();
    props.setProperty('APP_SECRET_KEY', secret);
  }
  return secret;
}

function generateSessionToken_(username) {
  var secret = getSecretKey_();
  var timestamp = Date.now();
  var uuid = Utilities.getUuid();
  var rawPayload = username + ':' + timestamp + ':' + uuid;
  var signatureBytes = Utilities.computeHmacSha256Signature(rawPayload, secret);
  var signatureHex = signatureBytes.map(function(b) { return ('0' + (b & 0xFF).toString(16)).slice(-2); }).join('');
  var token = Utilities.base64EncodeWebSafe(rawPayload) + '.' + signatureHex;
  var cache = CacheService.getScriptCache();
  cache.put('session_' + token, JSON.stringify({ username: username, created: new Date(timestamp).toISOString() }), 21600);
  cache.put('user_session_' + username, token, 21600);
  return token;
}

function validateSession_(token) {
  if (!token) return { valid: false, message: 'Autentikasi token tidak dilampirkan.' };
  var cache = CacheService.getScriptCache();
  // Token selalu diverifikasi secara kriptografis dan umur token diperiksa, termasuk saat cache masih ada.
  var props = PropertiesService.getScriptProperties();
  var revokeKey = 'revoked_token_' + Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(token)).map(function(b){return ('0'+(b&255).toString(16)).slice(-2);}).join('');
  var revokedUntil = Number(props.getProperty(revokeKey) || 0);
  if (revokedUntil > Date.now() || cache.get('revoked_' + token)) return { valid: false, message: 'Sesi login telah ditutup (Logout).' };
  try {
    var parts = String(token).split('.');
    if (parts.length !== 2) throw new Error('Format token tidak valid.');
    var rawPayload = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString();
    var payloadParts = rawPayload.split(':');
    if (payloadParts.length !== 3) throw new Error('Payload token tidak valid.');
    var username = payloadParts[0];
    var timestamp = parseInt(payloadParts[1], 10);
    var checkBytes = Utilities.computeHmacSha256Signature(rawPayload, getSecretKey_());
    var checkHex = checkBytes.map(function(b) { return ('0' + (b & 0xFF).toString(16)).slice(-2); }).join('');
    if (checkHex !== parts[1]) throw new Error('Signature token tidak valid.');
    var ageMs = Date.now() - timestamp;
    if (!isFinite(timestamp) || ageMs < 0 || ageMs >= 7 * 24 * 60 * 60 * 1000) {
      return { valid: false, message: 'Sesi login telah kadaluarsa.' };
    }
    var cacheData = JSON.stringify({ username: username, created: new Date(timestamp).toISOString() });
    cache.put('session_' + token, cacheData, Math.min(21600, Math.ceil((7 * 24 * 60 * 60 * 1000 - ageMs) / 1000)));
    cache.put('user_session_' + username, token, Math.min(21600, Math.ceil((7 * 24 * 60 * 60 * 1000 - ageMs) / 1000)));
    return { valid: true, username: username };
  } catch (e) {
    return { valid: false, message: 'Sesi login tidak valid atau telah kadaluarsa.' };
  }
}

function destroySession(token) {
  var cache = CacheService.getScriptCache();
  var session = validateSessionForLogout_(token);
  if (session && session.username) {
    var current = cache.get('user_session_' + session.username);
    if (current === token) cache.remove('user_session_' + session.username);
  }
  cache.remove('session_' + token);
  // Simpan penanda logout persisten sampai token mencapai umur maksimum (CacheService dibatasi 6 jam).
  var revokeKey = 'revoked_token_' + Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(token)).map(function(b){return ('0'+(b&255).toString(16)).slice(-2);}).join('');
  var raw = ''; try { raw = Utilities.newBlob(Utilities.base64DecodeWebSafe(String(token).split('.')[0])).getDataAsString(); } catch (e) {}
  var fields = raw.split(':'); var issued = fields.length === 3 ? Number(fields[1]) : Date.now();
  PropertiesService.getScriptProperties().setProperty(revokeKey, String(issued + 7 * 24 * 60 * 60 * 1000));
  cache.put('revoked_' + token, '1', 21600);
  return { success: true };
}

function validateSessionForLogout_(token) {
  try {
    var parts = String(token || '').split('.');
    if (parts.length !== 2) return null;
    var raw = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString();
    var fields = raw.split(':');
    if (fields.length !== 3) return null;
    var sig = Utilities.computeHmacSha256Signature(raw, getSecretKey_()).map(function(b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
    return sig === parts[1] ? { username: fields[0] } : null;
  } catch (e) { return null; }
}

function checkLoginRateLimit_(username) {
  var cache = CacheService.getScriptCache();
  var failCount = parseInt(cache.get('login_fail_' + username) || '0');
  if (failCount >= 5) return { allowed: false, message: 'Akun terblokir sementara. Coba lagi 15 menit.' };
  return { allowed: true };
}
function recordLoginFailure_(username) {
  var cache = CacheService.getScriptCache();
  var failCount = parseInt(cache.get('login_fail_' + username) || '0') + 1;
  cache.put('login_fail_' + username, String(failCount), 900);
}
function clearLoginFailures_(username) {
  CacheService.getScriptCache().remove('login_fail_' + username);
}

function ensureUserColumns_(sheet) {
  if (!sheet) return;
  var lastCol = Math.max(1, sheet.getLastColumn());
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) { return String(h).toUpperCase(); });
  ['NO_HP', 'EMAIL', 'ID_WARGA', 'ID_SECURITY'].forEach(function(col) {
    if (headers.indexOf(col) === -1) {
      sheet.getRange(1, sheet.getLastColumn() + 1).setValue(col);
      headers.push(col);
    }
  });
}

function _autoLinkByName_(sheetLogical, idKey, nama) {
  var sh = getAppSheet_(sheetLogical);
  if (!sh) return { id: '', allIds: [] };
  var m = getColumnMap_(sh);
  var d = sh.getDataRange().getValues();
  var target = String(nama || '').trim().toLowerCase();
  if (!target) return { id: '', allIds: [] };
  var matches = [];
  for (var i = 1; i < d.length; i++) {
    var n = String(v2Cell_(d[i], m, 'NAMA', '') || '').trim().toLowerCase();
    var id = String(v2Cell_(d[i], m, idKey, '') || '').trim();
    if (n === target && id) matches.push(id);
  }
  return { id: matches[0] || '', allIds: matches };
}

function previewAutoLinkWarga(token, nama) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var m = _autoLinkByName_('Warga', 'ID_WARGA', nama);
  return { success: true, id: m.id, all_ids: m.allIds };
}
function previewAutoLinkSecurity(token, nama) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var m = _autoLinkByName_('SecurityPetugas', 'ID_SECURITY', nama);
  return { success: true, id: m.id, all_ids: m.allIds };
}

function loginUser(username, password) {
  var rateCheck = checkLoginRateLimit_(username);
  if (!rateCheck.allowed) return { success: false, message: rateCheck.message };
  username = String(username).trim().toLowerCase();
  password = String(password).trim();
  if (!username || !password) return { success: false, message: 'Form login tidak boleh kosong.' };

  var sheet = getAppSheet_('Users');
  if (!sheet) return { success: false, message: 'Spreadsheet Users belum diinisialisasi.' };
  ensureUserColumns_(sheet);
  var data = sheet.getDataRange().getValues();
  var map = getColumnMap_(sheet);
  var hashedInput = hashPassword_(password);

  for (var i = 1; i < data.length; i++) {
    var dbUser = String(data[i][map['username']]).trim().toLowerCase();
    var dbPass = String(data[i][map['password']]).trim();
    if (dbUser === username && dbPass === hashedInput) {
      clearLoginFailures_(username);
      var token = generateSessionToken_(username);
      logAction_(username, 'LOGIN', 'Berhasil masuk.');
      return {
        success: true, token: token,
        user: {
          username: data[i][map['username']],
          fullname: data[i][map['fullname']],
          role: data[i][map['role']],
          acc_terms: map['acc_terms'] !== undefined ? safeDateFormat_(data[i][map['acc_terms']]) : '',
          no_hp: map['no_hp'] !== undefined ? sanitizePhone_(data[i][map['no_hp']]) : '',
          email: map['email'] !== undefined ? (data[i][map['email']] || '') : '',
          id_warga: map['id_warga'] !== undefined ? (data[i][map['id_warga']] || '') : '',
          id_security: map['id_security'] !== undefined ? (data[i][map['id_security']] || '') : ''
        }
      };
    }
  }
  recordLoginFailure_(username);
  return { success: false, message: 'Username atau Password salah!' };
}

function acceptTerms(token) {
  var session = validateSession_(token);
  if (!session.valid) return { success: false, message: session.message, sessionExpired: true };
  var sheet = getAppSheet_('Users');
  if (!sheet) return { success: false, message: 'Database Users tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var data = sheet.getDataRange().getValues();
    var map = getColumnMap_(sheet);
    if (map['acc_terms'] === undefined) return { success: false, message: 'Kolom acc_terms belum ada.' };
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][map['username']]).trim().toLowerCase() === session.username.toLowerCase()) {
        var timestamp = new Date();
        sheet.getRange(i + 1, map['acc_terms'] + 1).setValue(timestamp);
        logAction_(session.username, 'ACCEPT_TERMS', 'Menyetujui S&K.');
        return { success: true, acc_terms: timestamp.toISOString() };
      }
    }
    return { success: false, message: 'User tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

// PERFORMA: data role/id_warga/id_security user disimpan di cache (5 menit) dan di memori eksekusi,
// sehingga setiap request tidak lagi membaca seluruh sheet DATA_USER. Cache dibuat basi oleh logAction_
// setiap ada aksi akun (buat/ubah/hapus user, profil, login, impor).
var AUTH_MEMO_ = {};
function authUserInfo_(username) {
  var uname = String(username || '').toLowerCase().trim();
  if (AUTH_MEMO_[uname]) return AUTH_MEMO_[uname];
  var cache = CacheService.getScriptCache(), ver = '0';
  try { ver = cache.get('auth_ver') || '0'; } catch (e0) {}
  var key = 'uinfo_' + ver + '_' + uname;
  try {
    var hit = cache.get(key);
    if (hit) { var cached = JSON.parse(hit); AUTH_MEMO_[uname] = cached; return cached; }
  } catch (e1) {}
  var info = { role: '', id_warga: '', id_security: '' };
  var sheet = getAppSheet_('Users');
  if (!sheet) return null;
  ensureUserColumns_(sheet);
  var map = getColumnMap_(sheet);
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][map['username']]).toLowerCase().trim() === uname) {
      info.role = String(data[i][map['role']]).trim();
      info.id_warga = map['id_warga'] !== undefined ? String(data[i][map['id_warga']] || '').trim() : '';
      info.id_security = map['id_security'] !== undefined ? String(data[i][map['id_security']] || '').trim() : '';
      break;
    }
  }
  if (info.role) { try { cache.put(key, JSON.stringify(info), 300); } catch (e2) {} }
  AUTH_MEMO_[uname] = info;
  return info;
}

function requireRole_(token, requiredRole) {
  var session = validateSession_(token);
  if (!session.valid) return { authorized: false, message: session.message, sessionExpired: true };
  var info = authUserInfo_(session.username);
  if (!info) return { authorized: false, message: 'Database Users tidak ditemukan.' };
  var userRole = info.role, userIdWarga = info.id_warga, userIdSecurity = info.id_security;
  if (!userRole) return { authorized: false, message: 'Data role tidak ditemukan.' };
  var roleHierarchy = { 'Admin': 5, 'Bendahara': 4, 'Staff': 3, 'Warga': 2, 'Security': 2 };
  // Warga tidak boleh memanggil endpoint khusus Security; Security tetap dapat memakai endpoint baca Warga yang memang dibagikan secara read-only.
  if (userRole === 'Warga' && requiredRole === 'Security') {
    return { authorized: false, message: 'Otoritas ditolak. Role Warga tidak memiliki akses ke fungsi khusus Security.' };
  }
  var requiredLevel = roleHierarchy[requiredRole] || 5;
  var userLevel = roleHierarchy[userRole] || 0;
  if (userLevel >= requiredLevel || userRole === requiredRole) {
    return { authorized: true, username: session.username, role: userRole, id_warga: userIdWarga, id_security: userIdSecurity };
  }
  return { authorized: false, message: 'Otoritas ditolak. Peran Anda (' + userRole + ') tidak memiliki hak akses.' };
}

// ---------- Cache publik + hybrid warm cache ----------
var PUB_CACHE_TTL_ = 360; // 6 menit; trigger warm berjalan tiap 5 menit
var PUBLIC_WARM_RUNNING_ = false;
var PUBLIC_CACHE_MODULES_ = ['fin','dashboard_stats','agenda','umkm','dokumentasi_pemeliharaan','dokumentasi_pembangunan','settings','ketua_contact'];
function publicCacheClear_(alsoAuth, moduleNames) {
  var c = CacheService.getScriptCache(), t = String(Date.now());
  if (alsoAuth) { try { c.put('auth_ver', t, 21600); } catch (eAuth) {} return; }
  var names = Array.isArray(moduleNames) && moduleNames.length ? moduleNames : PUBLIC_CACHE_MODULES_;
  names.forEach(function(name) { try { c.put('pub_ver_' + String(name), t, 21600); } catch (e) {} });
}
function publicCacheKey_(name) {
  var c = CacheService.getScriptCache();
  return 'pub_' + String(name) + '_' + (c.get('pub_ver_' + String(name)) || '0');
}
// Cache item Apps Script dibatasi 100 KB. Sisakan margin agar item besar tidak gagal tersimpan.
function publicCachePutSafe_(cache, key, value, ttl) {
  try {
    var json = JSON.stringify(value);
    var bytes = Utilities.newBlob(json, 'application/json').getBytes().length;
    if (bytes > 95000) { Logger.log('Cache dilewati (' + key + '): payload ' + bytes + ' byte.'); return false; }
    cache.put(key, json, Math.max(30, Math.min(21600, Number(ttl) || PUB_CACHE_TTL_)));
    return true;
  } catch (e) { Logger.log('Gagal menyimpan cache ' + key + ': ' + e); return false; }
}
// Cache miss memakai lock singkat untuk mencegah banyak request membaca sheet yang sama bersamaan.
function publicCached_(name, ttl, fn) {
  var c = CacheService.getScriptCache(), key = null, lock = null, locked = false;
  try { key = publicCacheKey_(name); var hit = c.get(key); if (hit) return JSON.parse(hit); } catch (e) { key = null; }
  if (!PUBLIC_WARM_RUNNING_) {
    try {
      lock = LockService.getScriptLock(); locked = lock.tryLock(1200);
      if (locked && key) { var secondHit = c.get(key); if (secondHit) { try { lock.releaseLock(); } catch (eReleaseHit) {} locked = false; return JSON.parse(secondHit); } }
    } catch (eLock) { if (locked && lock) { try { lock.releaseLock(); } catch (eReleaseLock) {} } locked = false; }
  }
  try {
    var res = fn();
    if (key && res && res.success !== false) publicCachePutSafe_(c, key, res, ttl || PUB_CACHE_TTL_);
    return res;
  } finally { if (locked && lock) { try { lock.releaseLock(); } catch (eRelease) {} } }
}
// ---------- Cache data (per versi data) untuk hasil baca sheet yang berat ----------
// Dipakai oleh Rekap Iuran, Arus Kas, dan Agenda/Pengumuman. Hasil di-gzip lalu dipecah (~90 KB/potong)
// karena CacheService membatasi 100 KB per item. 'data_ver' dinaikkan oleh setiap logAction_ (kecuali login)
// dan cashInvalidate_, jadi cache otomatis basi begitu ada data yang ditulis.
var DATA_CACHE_TTL_ = 420; // 7 menit; trigger warm berjalan tiap 5 menit sehingga cache hampir selalu hangat
function dataVerGet_() { try { return CacheService.getScriptCache().get('data_ver') || '0'; } catch (e) { return '0'; } }
function dataVerBump_() { try { CacheService.getScriptCache().put('data_ver', String(Date.now()) + String(Math.floor(Math.random() * 1000)), 21600); } catch (e) {} }
function dataCachePut_(key, value, ttl) {
  try {
    var json = JSON.stringify(value);
    var b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(json, 'application/json', 'd.json')).getBytes());
    var size = 90000, n = Math.ceil(b64.length / size);
    if (n < 1 || n > 40) return false;
    var pack = {};
    pack[key] = JSON.stringify({ n: n });
    for (var i = 0; i < n; i++) pack[key + '_' + i] = b64.substr(i * size, size);
    CacheService.getScriptCache().putAll(pack, Math.max(30, Math.min(21600, Number(ttl) || DATA_CACHE_TTL_)));
    return true;
  } catch (e) { Logger.log('dataCachePut_ gagal (' + key + '): ' + e); return false; }
}
function dataCacheGet_(key) {
  try {
    var c = CacheService.getScriptCache(), meta = c.get(key);
    if (!meta) return null;
    var n = JSON.parse(meta).n, keys = [];
    for (var i = 0; i < n; i++) keys.push(key + '_' + i);
    var got = c.getAll(keys), b64 = '';
    for (var j = 0; j < n; j++) { var part = got[key + '_' + j]; if (part === null || part === undefined) return null; b64 += part; }
    var blob = Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip', 'd.gz');
    return JSON.parse(Utilities.ungzip(blob).getDataAsString());
  } catch (e) { return null; }
}
function dataCached_(name, ttl, fn) {
  var key = 'dc_' + String(name) + '_' + dataVerGet_();
  var hit = dataCacheGet_(key);
  if (hit !== null) return hit;
  var res = fn();
  if (res && res.success !== false) dataCachePut_(key, res, ttl || DATA_CACHE_TTL_);
  return res;
}
/** Menghangatkan cache data berat. Hanya membangun bila cache belum ada. Tidak butuh token. */
function warmDataCaches_() {
  var yr = String(new Date().getFullYear());
  var jobs = [
    ['aruskas_BULANAN', function() { return arusKasBuildRaw_('BULANAN'); }],
    ['aruskas_PROJECT', function() { return arusKasBuildRaw_('PROJECT'); }],
    ['ceklist_' + yr, function() { return buildCeklistIuranAll_(yr); }]
  ];
  var out = [];
  jobs.forEach(function(j) { try { dataCached_(j[0], DATA_CACHE_TTL_, j[1]); out.push(j[0] + ':ok'); } catch (e) { out.push(j[0] + ':' + e); Logger.log('warmDataCaches_ ' + j[0] + ': ' + e); } });
  return out;
}

function publicWarmBuilders_() {
  return [
    {name:'fin', build:getPublicFinancialAndAssetData},
    {name:'agenda', build:getPublicAgendaPengumuman},
    {name:'umkm', build:getPublicUMKM},
    {name:'dokumentasi_pemeliharaan', build:getPublicPemeliharaan},
    {name:'dokumentasi_pembangunan', build:getPublicPembangunan},
    {name:'dashboard_stats', build:buildDashboardStatsCache_},
    {name:'settings', build:getPublicSettings},
    {name:'ketua_contact', build:getPublicKetuaRTContact}
  ];
}
/** Pemanasan cache aman-publik. Tidak memuat data pribadi atau status autentikasi. */
function warmPublicCaches_(reason, onlyNames) {
  // UserLock terpisah dari ScriptLock transaksi; warm pascatransaksi tetap bisa berjalan
  // meskipun pemanggil sedang memegang ScriptLock untuk penulisan sheet.
  var lock = LockService.getUserLock();
  if (!lock.tryLock(1000)) return {success:false, skipped:true, message:'Warm cache lain sedang berjalan.'};
  var started = Date.now(), results = [];
  PUBLIC_WARM_RUNNING_ = true;
  try {
    var builders = publicWarmBuilders_();
    if (Array.isArray(onlyNames) && onlyNames.length) builders = builders.filter(function(b) { return onlyNames.indexOf(b.name) >= 0; });
    var cache = CacheService.getScriptCache();
    builders.forEach(function(item) {
      try {
        var versionAtStart = cache.get('pub_ver_' + item.name) || '0';
        var value = item.build();
        var versionNow = cache.get('pub_ver_' + item.name) || '0';
        var json = JSON.stringify(value);
        var bytes = Utilities.newBlob(json, 'application/json').getBytes().length;
        var sameVersion = versionNow === versionAtStart;
        var key = 'pub_' + item.name + '_' + versionAtStart;
        var cached = sameVersion && value && value.success !== false ? publicCachePutSafe_(cache, key, value, PUB_CACHE_TTL_) : false;
        results.push({name:item.name, success:!!(value && value.success !== false), cached:cached, bytes:bytes, skippedChangedDuringBuild:!sameVersion});
      } catch (e) { results.push({name:item.name, success:false, cached:false, error:String(e && e.message || e)}); }
    });
    var report = {success:results.every(function(x){return x.success && !x.skippedChangedDuringBuild;}), reason:String(reason || 'scheduled'), durationMs:Date.now()-started, results:results, warmedAt:new Date().toISOString()};
    try { cache.put('pub_warm_status', JSON.stringify(report), 600); } catch (eStatus) {}
    return report;
  } finally { PUBLIC_WARM_RUNNING_ = false; try { lock.releaseLock(); } catch (eRelease) {} }
}
/** Jalankan sekali secara manual setelah deployment untuk memasang trigger 5 menit dan warm awal. */
function installPublicWarmCacheTrigger() {
  var handler = 'warmPublicCachesScheduled_';
  ScriptApp.getProjectTriggers().forEach(function(t) { if (t.getHandlerFunction && t.getHandlerFunction() === handler) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger(handler).timeBased().everyMinutes(5).create();
  var result = warmPublicCaches_('initial-install');
  return {success:true, trigger:'every 5 minutes', warmResult:result};
}
function warmPublicCachesScheduled_() { var r = warmPublicCaches_('scheduled-5m'); try { warmDataCaches_(); } catch (eWd) { Logger.log('warmDataCaches_: ' + eWd); } return r; }
function getPublicWarmCacheStatus() {
  try { var raw = CacheService.getScriptCache().get('pub_warm_status'); return raw ? JSON.parse(raw) : {success:false, message:'Belum ada riwayat warm cache.'}; }
  catch (e) { return {success:false, message:String(e)}; }
}

// ==================== UTILITAS SHEET KEUANGAN BERSAMA ====================
function ensureFinanceSheet_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  var current = sh.getLastColumn() ? sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(function(v){return String(v||'').trim().toUpperCase();}) : [];
  if (!current.some(function(v){return !!v;})) sh.getRange(1,1,1,headers.length).setValues([headers]);
  else headers.forEach(function(h){ if (current.indexOf(h) < 0) { sh.getRange(1,sh.getLastColumn()+1).setValue(h); current.push(h); } });
  sh.setFrozenRows(1);
  return sh;
}
function financeId_(prefix) { return prefix + '-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMddHHmmss') + '-' + Math.floor(Math.random()*9000+1000); }
function ensureBroadcastTemplateSheet_() {
  var sh = ensureFinanceSheet_('PENGATURAN_BROADCAST', ['ID_TEMPLATE','NAMA_KATEGORI','MACRO','STATUS','URUTAN']);
  if (sh.getLastRow() <= 1) {
    var defaults = [
      ['BC-REMINDER','Reminder pembayaran iuran (semua warga)','Dear Bapak/Ibu [NAMA] blok [BLOK] no [NOMOR].\n\nMohon izin mengingatkan pembayaran iuran warga untuk mendukung kelancaran operasional lingkungan dan fasilitas warga.\n\nPembayaran dan partisipasi Bapak/Ibu sangat berarti bagi lingkungan kita. Terima kasih.\nDari warga untuk warga.\nSalam,\nBendahara','AKTIF',1],
      ['BC-TUNGGAKAN','Reminder tunggakan (lebih dari 3 bulan)','Dear Bapak/Ibu [NAMA] blok [BLOK] no [NOMOR].\n\nMohon izin kami dari kepengurusan RT, mengingatkan pembayaran iuran Bapak/Ibu saat ini memiliki tunggakan lebih dari 3 bulan (total [TUNGGAKAN] bulan belum dibayar pada tahun [TAHUN]).\n\nPembayaran dan partisipasi Bapak/Ibu sangat berarti bagi lingkungan kita. Terima kasih.\nDari warga untuk warga.\nSalam,\nBendahara','AKTIF',2],
      ['BC-INFO','Info umum (semua warga)','Dear Bapak/Ibu [NAMA] blok [BLOK] no [NOMOR].\n\nInformasi umum dari kepengurusan RT: [PESAN].\n\nTerima kasih.\nDari warga untuk warga.\nSalam,\nPengurus RT','AKTIF',3]
    ];
    sh.getRange(2,1,defaults.length,defaults[0].length).setValues(defaults);
  }
  return sh;
}
function getBroadcastTemplates(token) {
  var auth = requireRole_(token, 'Staff'); if (!auth.authorized) return auth;
  try {
    var sh = ensureBroadcastTemplateSheet_(), d = sh.getDataRange().getValues(), m = getColumnMap_(sh), out = [];
    for (var i=1;i<d.length;i++) {
      var status = String(v2Cell_(d[i],m,'STATUS','AKTIF')||'AKTIF').toUpperCase();
      if (status === 'NONAKTIF') continue;
      if (String(v2Cell_(d[i],m,'ID_TEMPLATE','')).toUpperCase().indexOf('MK-') === 0) continue; // makro sistem
      out.push({id:String(v2Cell_(d[i],m,'ID_TEMPLATE','')),nama:String(v2Cell_(d[i],m,'NAMA_KATEGORI','')),macro:String(v2Cell_(d[i],m,'MACRO','')),urutan:Number(v2Cell_(d[i],m,'URUTAN',i))||i});
    }
    out.sort(function(a,b){return a.urutan-b.urutan;});
    return {success:true,data:out};
  } catch(e) { return {success:false,message:e.message}; }
}
function saveBroadcastTemplate(token, form) {
  var auth = requireRole_(token, 'Staff'); if (!auth.authorized) return auth;
  form=form||{}; var name=sanitizeInput_(form.nama,100), macro=String(form.macro||'').trim(), id=String(form.id||'').trim();
  if(!name||!macro) return {success:false,message:'Nama kategori dan macro wajib diisi.'};
  var sh=ensureBroadcastTemplateSheet_(), d=sh.getDataRange().getValues(), m=getColumnMap_(sh);
  for(var i=1;i<d.length;i++) {
    var rowId=String(v2Cell_(d[i],m,'ID_TEMPLATE',''));
    if(String(v2Cell_(d[i],m,'NAMA_KATEGORI','')).toLowerCase()===name.toLowerCase() && rowId!==id && String(v2Cell_(d[i],m,'STATUS','AKTIF')).toUpperCase()!=='NONAKTIF') return {success:false,message:'Nama kategori broadcast sudah digunakan.'};
  }
  if(id) {
    for(var j=1;j<d.length;j++) if(String(v2Cell_(d[j],m,'ID_TEMPLATE',''))===id) { sh.getRange(j+1,m['nama_kategori']+1).setValue(name); sh.getRange(j+1,m['macro']+1).setValue(macro); sh.getRange(j+1,m['status']+1).setValue('AKTIF'); return {success:true,id:id}; }
    return {success:false,message:'Template tidak ditemukan.'};
  }
  var newId=financeId_('BC'), next=sh.getLastRow(); sh.appendRow([newId,name,macro,'AKTIF',next]); return {success:true,id:newId};
}
function deleteBroadcastTemplate(token, id) {
  var auth=requireRole_(token,'Staff'); if(!auth.authorized)return auth;
  if(String(id||'').toUpperCase().indexOf('MK-')===0) return {success:false,message:'Makro sistem tidak dapat dinonaktifkan.'};
  var sh=ensureBroadcastTemplateSheet_(), d=sh.getDataRange().getValues(), m=getColumnMap_(sh);
  for(var i=1;i<d.length;i++) if(String(v2Cell_(d[i],m,'ID_TEMPLATE',''))===String(id)) { sh.getRange(i+1,m['status']+1).setValue('NONAKTIF'); return {success:true}; }
  return {success:false,message:'Template tidak ditemukan.'};
}

// ==================== MAKRO WHATSAPP DINAMIS (Pengaturan) ====================
// Dua makro tetap yang dapat diubah dari Pengaturan (satu kartu dengan Template Broadcast WhatsApp, disimpan di PENGATURAN_BROADCAST):
//   HUBUNGI_WARGA : tombol "Hubungi" di bawah nama warga (menu Rekap Iuran)
//   KIRIM_BUKTI   : tombol "Kirim Bukti (WA)" pada Cetak Bukti Kartu / Verifikasi Pembayaran
// Placeholder: [NAMA] [BLOK] [NOMOR] [TAHUN] [BULAN] [KATEGORI] [TUNGGAKAN] [LEBIH_DARI]
var WA_MACRO_DEFAULTS_ = {
  HUBUNGI_WARGA: {
    nama: 'Hubungi Warga (Rekap Iuran)',
    deskripsi: 'Dipakai tombol Hubungi di bawah nama warga pada menu Rekap Iuran.',
    macro: 'Dear Bapak/Ibu [NAMA] blok [BLOK] no [NOMOR]\n\nMohon izin kami dari kepengurusan RT, mengingatkan Pembayaran Iuran Bapak/Ibu saat ini sudah menunggak lebih dari [LEBIH_DARI] bulan (total [TUNGGAKAN] bulan belum dibayar tahun [TAHUN]).\nMohon lakukan pembayaran demi menjaga kelancaran Operasional Lingkungan dan Fasilitas Warga.\nBerikut kami lampirkan riwayat pembayaran iuran terakhir (data terlampir).\nKami terbuka untuk berdiskusi terkait tunggakan iuran.\nPembayaran anda sangat berarti untuk menjaga kelancaran Operasional Lingkungan dan Fasilitas Warga.\nTerima kasih atas kontribusinya melalui partisipasi pembayaran iuran.\nDari warga untuk warga.\nSalam\nBendahara'
  },
  KIRIM_BUKTI: {
    nama: 'Kirim Bukti Pembayaran (WhatsApp)',
    deskripsi: 'Dipakai tombol Kirim Bukti (WA) pada Cetak Bukti Kartu dan Verifikasi Pembayaran.',
    macro: 'Dear Bapak/Ibu [NAMA] blok [BLOK] no [NOMOR]\nPembayaran Iuran Anda untuk bulan [BULAN] saat ini sudah di setujui dan status pembayaran terupdate menjadi LUNAS.\nSilakan login dan cek di menu rekap iuran.\nBerikut adalah bukti update kartu iuran yang sudah di perbaharui, pembayaran sah dan tersimpan di dalam database.\nPembayaran anda sangat berarti untuk menjaga kelancaran Operasional Lingkungan dan Fasilitas Warga.\nTerima kasih atas kontribusinya melalui partisipasi pembayaran iuran.\nDari warga untuk warga.\n\nSalam\n\nBendahara'
  }
};
function ensureWaMacroSheet_() {
  // Makro disimpan di sheet PENGATURAN_BROADCAST yang sudah ada (ID_TEMPLATE berawalan "MK-"),
  // tidak membuat sheet baru. Baris "MK-" tidak muncul di daftar template broadcast.
  var sh = ensureBroadcastTemplateSheet_(), d = sh.getDataRange().getValues(), m = getColumnMap_(sh), have = {};
  for (var i = 1; i < d.length; i++) have[String(v2Cell_(d[i], m, 'ID_TEMPLATE', '')).trim().toUpperCase()] = true;
  var order = 900;
  Object.keys(WA_MACRO_DEFAULTS_).forEach(function(k) {
    order++;
    if (!have['MK-' + k]) sh.appendRow(['MK-' + k, WA_MACRO_DEFAULTS_[k].nama, WA_MACRO_DEFAULTS_[k].macro, 'AKTIF', order]);
  });
  return sh;
}
function getWaMacros(token) {
  var auth = requireRole_(token, 'Staff'); if (!auth.authorized) return auth;
  try {
    var sh = ensureWaMacroSheet_(), d = sh.getDataRange().getValues(), m = getColumnMap_(sh), out = {};
    Object.keys(WA_MACRO_DEFAULTS_).forEach(function(k) {
      out[k] = { key: k, nama: WA_MACRO_DEFAULTS_[k].nama, deskripsi: WA_MACRO_DEFAULTS_[k].deskripsi, macro: WA_MACRO_DEFAULTS_[k].macro, defaultMacro: WA_MACRO_DEFAULTS_[k].macro };
    });
    for (var i = 1; i < d.length; i++) {
      var id = String(v2Cell_(d[i], m, 'ID_TEMPLATE', '')).trim().toUpperCase();
      if (id.indexOf('MK-') !== 0) continue;
      var key = id.substring(3), txt = String(v2Cell_(d[i], m, 'MACRO', '') || '');
      if (out[key] && txt.trim()) out[key].macro = txt;
    }
    return { success: true, data: out };
  } catch (e) { return { success: false, message: e.message || String(e) }; }
}
function saveWaMacro(token, form) {
  var auth = requireRole_(token, 'Staff'); if (!auth.authorized) return auth;
  form = form || {};
  var key = String(form.key || '').trim().toUpperCase();
  if (!WA_MACRO_DEFAULTS_[key]) return { success: false, message: 'Makro tidak dikenali.' };
  var macro = (form.reset === true || form.reset === 'true') ? WA_MACRO_DEFAULTS_[key].macro : String(form.macro || '').trim();
  if (!macro) return { success: false, message: 'Isi makro wajib diisi.' };
  if (macro.length > 3000) return { success: false, message: 'Isi makro terlalu panjang (maks 3000 karakter).' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var sh = ensureWaMacroSheet_(), d = sh.getDataRange().getValues(), m = getColumnMap_(sh);
    for (var i = 1; i < d.length; i++) {
      if (String(v2Cell_(d[i], m, 'ID_TEMPLATE', '')).trim().toUpperCase() !== 'MK-' + key) continue;
      sh.getRange(i + 1, m['macro'] + 1).setValue(macro);
      logAction_(auth.username, 'SAVE_MAKRO_WA', (form.reset ? 'Reset ' : 'Ubah ') + key);
      return { success: true, key: key, macro: macro };
    }
    return { success: false, message: 'Baris makro tidak ditemukan.' };
  } catch (e) { return { success: false, message: e.message || String(e) }; }
  finally { try { lock.releaseLock(); } catch (x) {} }
}

function checkSessionStatus(token) {
  var session=validateSession_(token);
  return {success:!!session.valid,sessionExpired:!session.valid,message:session.message||''};
}
// ==================== IMPOR CSV ====================

function importUsersCSV(token, csvData, defaultRole) {
  var auth = requireRole_(token, 'Admin');
  if (!auth.authorized) return auth;
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    var sheet = getAppSheet_('Users');
    if (!sheet) return { success: false, message: 'Sheet Users tidak ditemukan.' };
    ensureUserColumns_(sheet);

    var rows = Utilities.parseCsv(csvData);
    if (rows.length < 2) return { success: false, message: 'CSV kosong atau tidak valid.' };
    var headers = rows[0].map(function(h) { return String(h).trim().toUpperCase(); });
    var idxUser = headers.indexOf('USERNAME');
    var idxPass = headers.indexOf('PASSWORD');
    var idxName = headers.indexOf('FULLNAME');
    var idxRole = headers.indexOf('ROLE');
    var idxNoHp = headers.indexOf('NO_HP');
    
    if (idxUser === -1 || idxPass === -1 || idxName === -1) {
      return { success: false, message: 'Header CSV wajib: USERNAME, PASSWORD, FULLNAME. (ROLE opsional).' };
    }

    var existingData = sheet.getDataRange().getValues();
    var map = getColumnMap_(sheet);
    var existingUsernames = {};
    for (var i = 1; i < existingData.length; i++) {
      existingUsernames[String(existingData[i][map['username']]).toLowerCase().trim()] = true;
    }

    var successCount = 0, failCount = 0, report = [];
    for (var r = 1; r < rows.length; r++) {
      var row = rows[r];
      var uName = String(row[idxUser] || '').trim().toLowerCase();
      var uPass = String(row[idxPass] || '').trim();
      var uFull = String(row[idxName] || '').trim();
      var uRole = normalizeRole_(idxRole !== -1 && row[idxRole] ? String(row[idxRole]).trim() : defaultRole);
      
      if (!uName || !uPass || !uFull) {
        report.push({ row: r + 1, status: 'GAGAL', reason: 'Data tidak lengkap (USERNAME, PASSWORD, FULLNAME wajib).' });
        failCount++;
        continue;
      }
      if (existingUsernames[uName]) {
        report.push({ row: r + 1, status: 'GAGAL', reason: 'Username sudah ada.' });
        failCount++;
        continue;
      }

      var idWarga = '';
      var idSecurity = '';
      var note = '';

      if (uRole === 'Warga') {
        var m1 = _autoLinkByName_('Warga', 'ID_WARGA', uFull);
        idWarga = m1.id;
        if (m1.allIds.length > 1) {
          note = 'WARNING: nama cocok di ' + m1.allIds.length + ' data warga. Dipakai ID pertama: ' + idWarga;
        } else if (!idWarga) {
          note = 'WARNING: nama tidak ditemukan di DATA_WARGA. ID Warga kosong.';
        } else {
          note = 'ID Warga: ' + idWarga;
        }
      } else if (uRole === 'Security') {
        var m2 = _autoLinkByName_('SecurityPetugas', 'ID_SECURITY', uFull);
        idSecurity = m2.id;
        if (m2.allIds.length > 1) {
          note = 'WARNING: nama cocok di ' + m2.allIds.length + ' data security. Dipakai ID pertama: ' + idSecurity;
        } else if (!idSecurity) {
          note = 'WARNING: nama tidak ditemukan di SECURITY_PETUGAS. ID Security kosong.';
        } else {
          note = 'ID Security: ' + idSecurity;
        }
      }

      var newRow = new Array(sheet.getLastColumn()).fill('');
      newRow[map['username']] = uName;
      newRow[map['password']] = hashPassword_(uPass);
      newRow[map['fullname']] = uFull;
      newRow[map['role']] = uRole;
      
      if (map['id_warga'] !== undefined) newRow[map['id_warga']] = idWarga;
      if (map['id_security'] !== undefined) newRow[map['id_security']] = idSecurity;
      if (map['no_hp'] !== undefined && idxNoHp !== -1) newRow[map['no_hp']] = sanitizePhone_(row[idxNoHp] || '');
      
      sheet.appendRow(newRow);
      existingUsernames[uName] = true;

      report.push({ row: r + 1, status: 'BERHASIL', reason: 'User ' + uName + ' ditambahkan. ' + note });
      successCount++;
    }
    logAction_(auth.username, 'IMPORT_CSV_USERS', 'Impor ' + successCount + ' user.');
    return { success: true, message: successCount + ' berhasil, ' + failCount + ' gagal.', report: report };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function importWargaCSV(token, csvData) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    var sheet = getAppSheet_('Warga');
    if (!sheet) return { success: false, message: 'Sheet Data Warga tidak ditemukan.' };

    var rows = Utilities.parseCsv(csvData);
    if (rows.length < 2) return { success: false, message: 'CSV kosong atau tidak valid.' };
    var headers = rows[0].map(function(h) { return String(h).trim().toUpperCase(); });
    var idxBlok = headers.indexOf('BLOK_RUMAH');
    var idxNo = headers.indexOf('NO_RUMAH');
    var idxNama = headers.indexOf('NAMA');
    var idxStatus = headers.indexOf('STATUS_TINGGAL');
    var idxNoHp = headers.indexOf('NO_HP');
    if (idxNama === -1) {
      return { success: false, message: 'Header CSV wajib: NAMA. (BLOK_RUMAH, NO_RUMAH, STATUS_TINGGAL opsional).' };
    }

    var existingData = sheet.getDataRange().getValues();
    var map = getColumnMap_(sheet);
    var existingKeys = {};
    for (var i = 1; i < existingData.length; i++) {
      var k = (String(v2Cell_(existingData[i], map, 'BLOK_RUMAH', '')).trim() + '|' +
               String(v2Cell_(existingData[i], map, 'NO_RUMAH', '')).trim() + '|' +
               String(v2Cell_(existingData[i], map, 'NAMA', '')).trim()).toLowerCase();
      if (k !== '||') existingKeys[k] = true;
    }

    var successCount = 0, failCount = 0, report = [];
    for (var r = 1; r < rows.length; r++) {
      var row = rows[r];
      var blok = idxBlok !== -1 ? String(row[idxBlok] || '').trim() : '';
      var no = idxNo !== -1 ? String(row[idxNo] || '').trim() : '';
      var nama = String(row[idxNama] || '').trim();
      var stay = idxStatus !== -1 ? String(row[idxStatus] || '').trim().toUpperCase() : 'MENETAP';
      if (stay === 'TETAP') stay = 'MENETAP';
      if (stay === 'TIDAK TETAP') stay = 'TIDAK MENETAP';
      if (!stay) stay = 'MENETAP';
      if (!nama) {
        report.push({ row: r + 1, status: 'GAGAL', reason: 'Nama kosong.' });
        failCount++; continue;
      }
      var key = (blok + '|' + no + '|' + nama).toLowerCase();
      if (existingKeys[key]) {
        report.push({ row: r + 1, status: 'GAGAL', reason: 'Duplikat: ' + nama + ' (' + blok + '/' + no + ')' });
        failCount++; continue;
      }
      var newId = 'W-' + Utilities.getUuid().slice(0, 8).toUpperCase();
      var newRow = new Array(sheet.getLastColumn()).fill('');
      v2Set_(newRow, map, 'ID_WARGA', newId);
      v2Set_(newRow, map, 'BLOK_RUMAH', blok);
      v2Set_(newRow, map, 'NO_RUMAH', no);
      v2Set_(newRow, map, 'NAMA', nama);
      v2Set_(newRow, map, 'STATUS_TINGGAL', stay);
      v2Set_(newRow, map, 'STATUS_WARGA', 'Aktif');
      v2Set_(newRow, map, 'JENIS_KELAMIN', '');
      v2Set_(newRow, map, 'AGAMA', '');
      v2Set_(newRow, map, 'STATUS_PERNIKAHAN', '');
      v2Set_(newRow, map, 'POSISI_KELUARGA', 'Kepala Keluarga');
      v2Set_(newRow, map, 'TEMPAT_LAHIR', '');
      v2Set_(newRow, map, 'TANGGAL_LAHIR', '');
      v2Set_(newRow, map, 'NO_HP', idxNoHp !== -1 ? sanitizePhone_(row[idxNoHp] || '') : '');
      v2Set_(newRow, map, 'CREATED_AT', new Date());
      sheet.appendRow(newRow);
      existingKeys[key] = true;
      report.push({ row: r + 1, status: 'BERHASIL', reason: 'Warga ' + nama + ' ditambahkan (ID: ' + newId + ').' });
      successCount++;
    }
    logAction_(auth.username, 'IMPORT_WARGA_CSV', 'Impor ' + successCount + ' warga.');
    return { success: true, message: successCount + ' berhasil, ' + failCount + ' gagal.', report: report };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function normalizeRole_(v) {
  var s = String(v || '').trim();
  if (!s) return 'Staff';
  var lower = s.toLowerCase();
  if (lower === 'admin' || lower === 'administrator') return 'Admin';
  if (lower === 'bendahara') return 'Bendahara';
  if (lower === 'staff') return 'Staff';
  if (lower === 'warga') return 'Warga';
  if (lower === 'security') return 'Security';
  return s.charAt(0).toUpperCase() + s.slice(1).toLowerCase();
}

/**
 * [BARU v2.7] Buat 1 baris notifikasi.
 * @param {Object} opts - { targetRole, targetUsername, targetIdWarga, judul, pesan, linkPage }
 */
function notifCreate_(opts) {
  try {
    var sheet = getAppSheet_('Notifikasi');
    if (!sheet) return;
    // FIX Notifikasi: kolom REF_TYPE & REF_ID dipakai agar notifikasi "perlu tindakan" tetap muncul sampai tindakan selesai
    var m = auditEnsureHeaders_(sheet, ['REF_TYPE', 'REF_ID']);
    var row = new Array(sheet.getLastColumn()).fill('');
    var id = 'NTF-' + Utilities.getUuid().slice(0, 10).toUpperCase();
    v2Set_(row, m, 'ID_NOTIF', id);
    v2Set_(row, m, 'TIMESTAMP', new Date());
    v2Set_(row, m, 'TARGET_ROLE', String(opts.targetRole || '').toUpperCase());
    v2Set_(row, m, 'TARGET_USERNAME', String(opts.targetUsername || '').toLowerCase());
    v2Set_(row, m, 'TARGET_ID_WARGA', String(opts.targetIdWarga || ''));
    v2Set_(row, m, 'JUDUL', sanitizeInput_(opts.judul || '', 150));
    v2Set_(row, m, 'PESAN', sanitizeInput_(opts.pesan || '', 500));
    v2Set_(row, m, 'LINK_PAGE', sanitizeInput_(opts.linkPage || '', 50));
    v2Set_(row, m, 'REF_TYPE', String(opts.refType || ''));
    v2Set_(row, m, 'REF_ID', String(opts.refId || ''));
    v2Set_(row, m, 'READ_BY', '[]');
    sheet.appendRow(row);
    // [PUSH] kirim push notification Android (Push.gs). Aman: tidak pernah menggagalkan proses utama.
    try { if (typeof pushDispatchNotif_ === 'function') pushDispatchNotif_(opts, id); } catch (pushErr) { Logger.log('push error: ' + pushErr); }
  } catch (e) {
    Logger.log('notifCreate_ error: ' + (e && e.message ? e.message : e));
  }
}

/**
 * [BARU v2.7] Ambil notifikasi untuk user (unread only).
 */
function getNotifications(token) {
  try {
    var session = validateSession_(token);
    if (!session || !session.valid) return { success: false, message: (session && session.message) || 'Sesi tidak valid.', sessionExpired: true };

    var userSheet = getAppSheet_('Users');
    if (!userSheet) return { success: true, data: [], unread: 0 };
    var um = getColumnMap_(userSheet);
    var ud = userSheet.getDataRange().getValues();
    var myRole = '', myUsername = session.username.toLowerCase(), myIdWarga = '';
    for (var i = 1; i < ud.length; i++) {
      if (String(v2Cell_(ud[i], um, 'USERNAME', '')).toLowerCase() === myUsername) {
        myRole = String(v2Cell_(ud[i], um, 'ROLE', '')).trim();
        myIdWarga = String(v2Cell_(ud[i], um, 'ID_WARGA', '') || '');
        break;
      }
    }
    if (!myRole) return { success: true, data: [], unread: 0 };

    var sheet = getAppSheet_('Notifikasi');
    if (!sheet || sheet.getLastRow() <= 1) return { success: true, data: [], unread: 0 };

    var m = getColumnMap_(sheet);
    var d = sheet.getDataRange().getValues();
    var items = [];
    var roleUpper = myRole.toUpperCase();
    // FIX Notifikasi: cache status transaksi untuk cek apakah notifikasi "perlu tindakan" sudah selesai
    var pendingCache = {};

    for (var j = 1; j < d.length; j++) {
      if (!v2Cell_(d[j], m, 'ID_NOTIF', '')) continue;

      // Cek apakah user ini adalah target
      var targetRole = String(v2Cell_(d[j], m, 'TARGET_ROLE', '') || '').toUpperCase();
      var targetUser = String(v2Cell_(d[j], m, 'TARGET_USERNAME', '') || '').toLowerCase();
      var targetWarga = String(v2Cell_(d[j], m, 'TARGET_ID_WARGA', '') || '');

      var isTarget = false;
      if (targetUser && targetUser === myUsername) isTarget = true;
      else if (targetWarga && myIdWarga && targetWarga === myIdWarga) isTarget = true;
      else if (targetRole && (targetRole === 'ALL' || targetRole === roleUpper)) isTarget = true;
      if (!isTarget) continue;

      // Cek apakah sudah dibaca
      var readBy = [];
      try { readBy = JSON.parse(v2Cell_(d[j], m, 'READ_BY', '[]') || '[]'); } catch (e) { readBy = []; }
      var isRead = readBy.indexOf(myUsername) !== -1;

      // FIX Notifikasi: notifikasi perlu-tindakan (pembayaran, surat, pengaduan) tetap muncul walau sudah dibaca
      // selama tindakan belum dilakukan; hilang otomatis setelah tindakan selesai.
      var refType = String(v2Cell_(d[j], m, 'REF_TYPE', '') || '');
      var refId = String(v2Cell_(d[j], m, 'REF_ID', '') || '');
      var persistent = false;
      if (refType && refId) {
        if (!notifActionStillPending_(refType, refId, pendingCache)) continue;
        persistent = true;
      } else if (isRead) {
        continue;
      }

      items.push({
        id_notif: v2Cell_(d[j], m, 'ID_NOTIF', ''),
        timestamp: safeDateFormat_(v2Cell_(d[j], m, 'TIMESTAMP', '')),
        judul: v2Cell_(d[j], m, 'JUDUL', ''),
        pesan: v2Cell_(d[j], m, 'PESAN', ''),
        link_page: v2Cell_(d[j], m, 'LINK_PAGE', ''),
        persistent: persistent,
        read: isRead
      });
    }

    // Sort terbaru di atas, max 50
    items.sort(function(a, b) { return String(b.timestamp).localeCompare(String(a.timestamp)); });
    items = items.slice(0, 50);

    return { success: true, data: items, unread: items.length };
  } catch (e) {
    Logger.log('getNotifications error: ' + (e && e.message ? e.message : e));
    return { success: false, message: 'Backend error: ' + (e && e.message ? e.message : String(e)), data: [], unread: 0 };
  }
}

/**
 * FIX Notifikasi: cek apakah tindakan untuk sebuah notifikasi masih menunggu.
 * - PEMBAYARAN: KAS_MASUK.STATUS_PEMBAYARAN masih "MENUNGGU VERIFIKASI"
 * - SURAT / ADUAN: STATUS masih "Pending"
 * Data tidak ditemukan (mis. sudah dihapus) dianggap sudah selesai.
 */
function notifActionStillPending_(refType, refId, cache) {
  try {
    var cfg = {
      'PEMBAYARAN': { sheet: 'Iuran', idCol: 'id_trx_masuk', stCol: 'status_pembayaran', pending: ['MENUNGGU VERIFIKASI'] },
      'PEMBAYARAN_PROJECT': { sheet: 'KasMasukProject', idCol: 'id_trx_prj_masuk', stCol: 'verifikasi_admin', pending: ['MENUNGGU VERIFIKASI'] },
      'SURAT': { sheet: 'Permohonan_Surat', idCol: 'id_tiket', stCol: 'status', pending: ['PENDING'] },
      'ADUAN': { sheet: 'Pengaduan_Saran', idCol: 'id_tiket', stCol: 'status', pending: ['PENDING'] },
      'UMKM': { sheet: 'UMKM', idCol: 'id_umkm', stCol: 'status', pending: ['MENUNGGU VERIFIKASI'] }
    }[refType];
    if (!cfg) return false;
    if (!cache[refType]) {
      var lookup = {};
      var sh = getAppSheet_(cfg.sheet);
      if (sh && sh.getLastRow() > 1) {
        var mm = getColumnMap_(sh);
        var dd = sh.getDataRange().getValues();
        if (mm[cfg.idCol] !== undefined && mm[cfg.stCol] !== undefined) {
          for (var i = 1; i < dd.length; i++) {
            var rid = String(dd[i][mm[cfg.idCol]] || '');
            if (rid) lookup[rid] = String(dd[i][mm[cfg.stCol]] || '').trim().toUpperCase();
          }
        }
      }
      cache[refType] = lookup;
    }
    var st = cache[refType][String(refId)];
    if (st === undefined) return false;
    return cfg.pending.indexOf(st) !== -1;
  } catch (e) {
    Logger.log('notifActionStillPending_ error: ' + (e && e.message ? e.message : e));
    return false;
  }
}

/**
 * [BARU v2.7] Tandai notifikasi sudah dibaca oleh current user.
 */
function markNotificationsRead(token, ids) {
  try {
    var session = validateSession_(token);
    if (!session || !session.valid) return { success: false, message: 'Sesi tidak valid.', sessionExpired: true };
    var myUsername = session.username.toLowerCase();
    var idsArr = Array.isArray(ids) ? ids : [];
    if (!idsArr.length) return { success: true };

    var sheet = getAppSheet_('Notifikasi');
    if (!sheet) return { success: true };
    var m = getColumnMap_(sheet);
    var d = sheet.getDataRange().getValues();
    var idsSet = {};
    idsArr.forEach(function(id) { idsSet[String(id)] = true; });

    var lock = LockService.getScriptLock();
    var locked = false;
    try {
      locked = lock.tryLock(10000);
      if (!locked) return { success: false, message: 'Sistem sibuk.' };
      for (var i = 1; i < d.length; i++) {
        var idn = String(v2Cell_(d[i], m, 'ID_NOTIF', ''));
        if (!idn || !idsSet[idn]) continue;
        var readBy = [];
        try { readBy = JSON.parse(v2Cell_(d[i], m, 'READ_BY', '[]') || '[]'); } catch (e) { readBy = []; }
        if (readBy.indexOf(myUsername) === -1) {
          readBy.push(myUsername);
          sheet.getRange(i + 1, m['read_by'] + 1).setValue(JSON.stringify(readBy));
        }
      }
      return { success: true };
    } finally {
      if (locked) lock.releaseLock();
    }
  } catch (e) {
    return { success: false, message: 'Backend error: ' + (e && e.message ? e.message : String(e)) };
  }
}

/**
 * [BARU v2.7] Ambil statistik global (kas + warga) untuk card dashboard.
 * Aman dipanggil semua role — hanya agregat, tidak detail transaksi.
 */
function cashDateMatchesPeriod_(value, month, year) {
  if (!value) return false;
  var d = value instanceof Date ? value : new Date(value);
  if (isNaN(d.getTime())) return false;
  return d.getFullYear() === Number(year) && (d.getMonth()+1) === Number(month);
}

// ===== PART 1 SELESAI =====

// ============================================================================
// Code.gs — MANAJEMEN RT V2.6 (FINAL FIX)
// Part 2/4: Dashboard, Warga, Kas Masuk/Keluar, Verifikasi, Rekap Iuran
// ============================================================================
// Perubahan dari V2.5:
// - Fix bug `wn` → `wp` di auditTicketBelongsTo_
// - v2MarkRekapPending_, v2UpdateRekapAfterApprove_, v2UpdateRekapAfterApproveMulti_
//   → tulis TANGGAL_PEMBAYARAN dari KAS_MASUK
// - v2SaveKasMasuk & v2SaveKasKeluar → wajib bukti
// - submitIuranPayment & submitMultiMonthPayment → wajib bukti
// - getDashboardData → Portal Info Warga semua role (kas agregat, aset/agenda/pengumuman/UMKM/security semua role)
// - getPublicFinancialAndAssetData → mapping by BLOK+NO_RUMAH (fix "Sudah Bayar 0 KK")
// - Hapus fungsi PEMINJAMAN_ASET
// ============================================================================

// ==================== HELPER V2 ====================

function v2Cell_(row, map, key, def) {
  var k = String(key).toLowerCase();
  var i = map[k] !== undefined ? map[k] : map[k.toUpperCase()];
  return i === undefined ? def : row[i];
}

function v2Set_(row, map, key, val) {
  var k = String(key).toLowerCase();
  var i = map[k] !== undefined ? map[k] : map[k.toUpperCase()];
  if (i !== undefined) row[i] = val;
}

function v2Fullname_(username) {
  var sh = getAppSheet_('Users');
  if (!sh) return username;
  var m = getColumnMap_(sh), d = sh.getDataRange().getValues();
  for (var i = 1; i < d.length; i++) {
    if (String(v2Cell_(d[i], m, 'USERNAME', '')).toLowerCase() === String(username).toLowerCase()) {
      return String(v2Cell_(d[i], m, 'FULLNAME', username) || username);
    }
  }
  return username;
}

/**
 * Ambil pemilik rumah (Kepala Keluarga) berdasarkan ID_WARGA user.
 * Mengembalikan { ids: {...}, row, map } untuk filter tiket keluarga.
 */
function auditGetOwnerWarga_(auth) {
  var sh = getAppSheet_('Warga');
  if (!sh) return null;
  var d = sh.getDataRange().getValues(), m = getColumnMap_(sh), own = null, ids = {};
  
  for (var i = 1; i < d.length; i++) {
    if (String(v2Cell_(d[i], m, 'ID_WARGA', '')) === String(auth.id_warga || '')) { 
      own = d[i]; 
      break; 
    }
  }
  if (!own) return { ids: ids, row: null, map: m };
  
  ids[String(v2Cell_(own, m, 'ID_WARGA', ''))] = true;
  
  var bl = normHouseKey_(v2Cell_(own, m, 'BLOK_RUMAH', ''));
  var nr = normHouseKey_(v2Cell_(own, m, 'NO_RUMAH', ''));
  
  for (var j = 1; j < d.length; j++) {
    var sameHouse = bl && nr && 
                    normHouseKey_(v2Cell_(d[j], m, 'BLOK_RUMAH', '')) === bl && 
                    normHouseKey_(v2Cell_(d[j], m, 'NO_RUMAH', '')) === nr;
    if (sameHouse) {
      ids[String(v2Cell_(d[j], m, 'ID_WARGA', ''))] = true;
    }
  }
  return { ids: ids, row: own, map: m };
}

/**
 * Cek apakah tiket milik keluarga user.
 * FIX: Variabel `wn` diganti `wp` (no HP warga).
 */
function auditTicketBelongsTo_(row, map, owner, phoneKey, fallbackKey) {
  if (!owner || !owner.ids) return false;
  var id = String(v2Cell_(row, map, 'ID_WARGA', '') || '');
  if (id) return !!owner.ids[id];
  var phone = String(v2Cell_(row, map, phoneKey, '') || '').replace(/\D/g, '');
  var nikOrHouse = String(v2Cell_(row, map, fallbackKey, '') || '').replace(/\D/g, '');
  var sh = getAppSheet_('Warga');
  if (!sh) return false;
  var d = sh.getDataRange().getValues(), m = getColumnMap_(sh);
  for (var i = 1; i < d.length; i++) {
    var wid = String(v2Cell_(d[i], m, 'ID_WARGA', '') || '');
    if (!owner.ids[wid]) continue;
    var wp = String(v2Cell_(d[i], m, 'NO_HP', '') || '').replace(/\D/g, '');
    var wh = String(v2Cell_(d[i], m, 'NO_RUMAH', '') || '').replace(/\D/g, '');
    // FIX: `wn` → `wp`
    if ((phone && wp && phone === wp) || (nikOrHouse && ((wp && nikOrHouse === wp) || (wh && nikOrHouse === wh)))) return true;
  }
  return false;
}

// ==================== MODUL DASHBOARD ====================

/**
 * Data utama dashboard.
 * FIX: Warga & Security bisa lihat kas agregat, aset, agenda, pengumuman, UMKM, security (semua role).
 * Surat & aduan tetap filter per-keluarga untuk Warga.
 */

function getMonthlyOpeningRows_(kind) {
  var out = [];
  cashViewSourceSheets_({ kind: kind || 'BULANAN' }).forEach(function(sh) {
    if (sh.getLastRow() < 2) return;
    var src = cashSheetData_(sh), d = src.values, m = src.map;
    for (var i = 1; i < d.length; i++) {
      if (String(d[i][m.JENIS_TRANSAKSI] || '').toUpperCase() !== 'SALDO AWAL') continue;
      var dt = d[i][m.TANGGAL], dateKey = auditDateKey_(dt);
      if (!dateKey) continue;
      out.push({
        id: String(d[i][m.ID_TRX] || ''), tanggal: dateKey,
        metode: String(d[i][m.METODE_PEMBAYARAN] || sh.getName().slice(-5)).toUpperCase(),
        saldo: Number(d[i][m.SALDO]) || 0
      });
    }
  });
  return out;
}

// Saldo kumulatif per metode (sama dengan saldo terakhir di sheet), dihitung dari seluruh riwayat.
function cashRunningBalance_(kind) {
  // Gunakan saldo berjalan terakhir yang tersimpan pada masing-masing buku.
  // Kolom SALDO sudah memperhitungkan SALDO AWAL dan seluruh transaksi sesuai urutan buku.
  var out = { cash: 0, bank: 0 };
  cashViewSourceSheets_({ kind: kind }).forEach(function(sh) {
    if (!sh || sh.getLastRow() < 2) return;
    var src = cashSheetData_(sh), d = src.values, m = src.map, lastSaldo = null;
    for (var r = 1; r < d.length; r++) {
      if (!String(d[r][m.ID_TRX] || '').trim()) continue;
      if (m.SALDO !== undefined && d[r][m.SALDO] !== '' && d[r][m.SALDO] !== null) {
        var value = Number(d[r][m.SALDO]);
        if (isFinite(value)) lastSaldo = value;
      }
    }
    // Fallback untuk buku lama yang belum mempunyai kolom saldo berjalan.
    if (lastSaldo === null) {
      var sum = 0;
      for (var j = 1; j < d.length; j++) {
        if (!String(d[j][m.ID_TRX] || '').trim()) continue;
        var typ = String(d[j][m.JENIS_TRANSAKSI] || '').toUpperCase();
        if (typ === 'SALDO AWAL') {
          sum += Number(d[j][m.SALDO]) || 0;
          continue;
        }
        var st = m.STATUS_PEMBAYARAN !== undefined ? String(d[j][m.STATUS_PEMBAYARAN] || '').toUpperCase() : '';
        var kredit = Number(d[j][m.KREDIT]) || 0;
        if (typ === 'MASUK' && (st === 'MENUNGGU VERIFIKASI' || st === 'DITOLAK' || st === 'BELUM LUNAS')) kredit = 0;
        sum += kredit - (Number(d[j][m.DEBIT]) || 0);
      }
      lastSaldo = sum;
    }
    if (String(sh.getName()).slice(-5) === 'TUNAI') out.cash += lastSaldo;
    else out.bank += lastSaldo;
  });
  return out;
}

// Saldo buku kas per akun (Cash/Bank) pada titik waktu tertentu, memakai kolom SALDO berjalan di sheet
// (cara yang sama dengan cashRunningBalance_ / card Saldo Terkini di halaman depan).
//  opts.throughDay = yyyymmdd -> saldo setelah transaksi terakhir pada/sebelum hari itu
//  opts.beforeDay  = yyyymmdd -> saldo awal bulan (sebelum hari itu; baris SALDO AWAL pada hari itu ikut dihitung)
//  tanpa opts      -> saldo terakhir buku
function cashBookBalanceAt_(kind, opts) {
  opts = opts || {};
  var tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  var out = { cash: 0, bank: 0 };
  cashViewSourceSheets_({ kind: kind }).forEach(function(sh) {
    if (!sh || sh.getLastRow() < 2) return;
    var src = cashSheetData_(sh), d = src.values, m = src.map, last = null, sum = 0;
    for (var r = 1; r < d.length; r++) {
      if (!String(d[r][m.ID_TRX] || '').trim()) continue;
      var typ = String(d[r][m.JENIS_TRANSAKSI] || '').toUpperCase();
      var dv = d[r][m.TANGGAL];
      var dateKey = auditDateKey_(dv);
      var dn = dateKey ? Number(dateKey.replace(/-/g, '')) : null;
      var ok = true;
      if (opts.beforeDay) ok = dn !== null && (dn < opts.beforeDay || (typ === 'SALDO AWAL' && dn === opts.beforeDay));
      else if (opts.throughDay) ok = dn !== null && dn <= opts.throughDay;
      if (!ok) continue;
      if (m.SALDO !== undefined && d[r][m.SALDO] !== '' && d[r][m.SALDO] !== null) {
        var v = Number(d[r][m.SALDO]);
        if (isFinite(v)) last = v;
      }
      if (typ === 'SALDO AWAL') { sum += Number(d[r][m.SALDO]) || 0; continue; }
      var st = m.STATUS_PEMBAYARAN !== undefined ? String(d[r][m.STATUS_PEMBAYARAN] || '').toUpperCase() : '';
      var kr = Number(d[r][m.KREDIT]) || 0;
      if (typ === 'MASUK' && (st === 'MENUNGGU VERIFIKASI' || st === 'DITOLAK' || st === 'BELUM LUNAS')) kr = 0;
      sum += kr - (Number(d[r][m.DEBIT]) || 0);
    }
    var val = (last === null) ? sum : last;
    if (String(sh.getName()).slice(-5) === 'TUNAI') out.cash += val; else out.bank += val;
  });
  return out;
}

function getDashboardData(token, opts) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  // Riwayat iuran/kas TIDAK dikirim dari sini (dimuat oleh arusKasGetData). Statistik kas, status iuran
  // berjalan & security on duty hanya dihitung bila diminta (opts.stats) oleh halaman Portal Informasi.
  var withStats = !!(opts && opts.stats);
  // PERFORMA: opts.only (daftar bagian) membuat halaman tertentu hanya membaca sheet yang ia pakai.
  // Bagian: warga, aset, settings, layanan, agenda, pengumuman, umkm. Tanpa 'only' = semua (perilaku lama).
  var only = (opts && Array.isArray(opts.only)) ? opts.only : null;
  var want = function(k) { return !only || only.indexOf(k) >= 0; };
  var skipKehadiran = !!(opts && opts.skipKehadiran);

  var isWarga = auth.role === 'Warga' || auth.role === 'Security';
  var idWarga = String(auth.id_warga || '');
  var householdOwner = (auth.role === 'Warga' && (want('warga') || want('layanan'))) ? auditGetOwnerWarga_(auth) : null;

  // 1. Data Warga (Untuk Dashboard, warga hanya lihat keluarganya; staff lihat semua)
  var wargaSheet = getAppSheet_('Warga');
  var rawWarga = (wargaSheet && (want('warga') || withStats)) ? wargaSheet.getDataRange().getValues() : [];
  var mapW = getColumnMap_(rawWarga);
  var wargaList = [];
  for (var i = 1; i < rawWarga.length; i++) {
    var wid = rawWarga[i][mapW['id_warga']] || '';
    if (isWarga && auth.role !== 'Warga' && String(wid) !== idWarga) continue;
    if (auth.role === 'Warga' && (!householdOwner || !householdOwner.ids[String(wid)])) continue;
    wargaList.push({
      id_warga: wid,
      nama: rawWarga[i][mapW['nama']] || '',
      no_rumah: rawWarga[i][mapW['no_rumah']] || '',
      blok_rumah: mapW['blok_rumah'] !== undefined ? rawWarga[i][mapW['blok_rumah']] || '' : '',
      jenis_kelamin: rawWarga[i][mapW['jenis_kelamin']] || '',
      agama: mapW['agama'] !== undefined ? (rawWarga[i][mapW['agama']] || '') : '',
      tempat_lahir: rawWarga[i][mapW['tempat_lahir']] || '',
      tanggal_lahir: safeDateFormat_(rawWarga[i][mapW['tanggal_lahir']]),
      status_tinggal: normalizeStay_(rawWarga[i][mapW['status_tinggal']]),
      status_pernikahan: rawWarga[i][mapW['status_pernikahan']] || '',
      posisi_keluarga: rawWarga[i][mapW['posisi_keluarga']] || '',
      no_hp: mapW['no_hp'] !== undefined ? sanitizePhone_(rawWarga[i][mapW['no_hp']]) : '',
      status_warga: rawWarga[i][mapW['status_warga']] || '',
      created_at: safeDateFormat_(rawWarga[i][mapW['created_at']])
    });
  }

  // Statistik global (tanpa filter role)
  var wargaStatsGlobal = { totalWarga: 0, menetap: 0, tidakMenetap: 0, kontrak: 0 };
  var wargaDemografiGlobal = []; // anonim: tanpa nama / data pribadi
  if (wargaSheet) {
    for (var gi = 1; gi < rawWarga.length; gi++) {
      var gStatus = String(rawWarga[gi][mapW['status_warga']] || '').trim().toUpperCase();
      if (gStatus !== 'AKTIF') continue;
      wargaStatsGlobal.totalWarga++;
      wargaDemografiGlobal.push({
        jenis_kelamin: rawWarga[gi][mapW['jenis_kelamin']] || '',
        agama: mapW['agama'] !== undefined ? (rawWarga[gi][mapW['agama']] || '') : '',
        tanggal_lahir: safeDateFormat_(rawWarga[gi][mapW['tanggal_lahir']]),
        status_pernikahan: rawWarga[gi][mapW['status_pernikahan']] || '',
        status_warga: 'Aktif'
      });
      var gStay = normalizeStay_(rawWarga[gi][mapW['status_tinggal']]);
      if (gStay === 'MENETAP') wargaStatsGlobal.menetap++;
      else if (gStay === 'TIDAK MENETAP') wargaStatsGlobal.tidakMenetap++;
      else if (gStay === 'KONTRAK') wargaStatsGlobal.kontrak++;
    }
  }

  // 4. Data Aset (semua role bisa lihat)
  var asetSheet = getAppSheet_('Aset');
  var rawAset = (asetSheet && want('aset')) ? asetSheet.getDataRange().getValues() : [];
  var mapAs = getColumnMap_(rawAset);
  var asetList = [];
  for (var i4 = 1; i4 < rawAset.length; i4++) {
    if (!rawAset[i4][mapAs['id_aset']]) continue;
    asetList.push({
      id_aset: rawAset[i4][mapAs['id_aset']],
      nama_barang: rawAset[i4][mapAs['nama_barang']],
      kategori: rawAset[i4][mapAs['kategori']],
      jumlah_total: parseInt(rawAset[i4][mapAs['jumlah_total']] || 0, 10),
      jumlah_tersedia: parseInt(rawAset[i4][mapAs['jumlah_tersedia']] || 0, 10),
      kondisi_fisik: rawAset[i4][mapAs['kondisi_fisik']] || 'Baik',
      keterangan_lokasi: rawAset[i4][mapAs['keterangan_lokasi']] || '',
      foto: rawAset[i4][mapAs['foto']] || '',
      petugas: rawAset[i4][mapAs['petugas']] || '',
      created_at: safeDateFormat_(rawAset[i4][mapAs['created_at']])
    });
  }

  // 5. Settings
  var settings = { nominal_iuran_menetap: 115000, nominal_iuran_tidak_menetap: 85000, nominal_project: getProjectTargets_() };
  var settingsSheet = getAppSheet_('Settings');
  if (settingsSheet && want('settings')) {
    var rawSettings = settingsSheet.getDataRange().getValues();
    var mapS = getColumnMap_(settingsSheet);
    for (var k = 1; k < rawSettings.length; k++) {
      var key = String(rawSettings[k][mapS['key']] || '').trim();
      var val = rawSettings[k][mapS['value']];
      if (!key) continue;
      var lowerKey = key.toLowerCase();
      var parsed = val;
      if (lowerKey.indexOf('kategori_') === 0) {
        parsed = parseKategoriValue_(val);
        if (parsed === null) continue; // sel kosong: pakai default
      } else if (typeof val === 'string' && lowerKey === 'nominal_project') {
        try { parsed = JSON.parse(val); } catch (e2) { parsed = {}; }
      } else if (typeof val === 'string' && lowerKey === 'tarif_iuran_bulanan') {
        try { parsed = JSON.parse(val); } catch (e3) { parsed = {}; }
      }
      settings[lowerKey] = parsed;
    }
  }
  applyKategoriDefaults_(settings);
  applyKategoriMapping_(settings);
  // Saklar Project/Sosial selalu ikut (walau 'only' tidak memuat settings) agar klien tidak jatuh ke default.
  settings.tampilkan_rekap_project = projectFeatureVisible_() ? 'YA' : 'TIDAK';

  // 6. Layanan Warga (Surat, Aduan) — filter per-keluarga untuk Warga
  var suratSheet = getAppSheet_('Permohonan_Surat');
  var rawSurat = (suratSheet && want('layanan')) ? suratSheet.getDataRange().getValues() : [];
  var mapSurat = getColumnMap_(rawSurat);
  var permohonanSuratList = [];
  for (var i5 = 1; i5 < rawSurat.length; i5++) {
    if (isWarga && !auditTicketBelongsTo_(rawSurat[i5], mapSurat, householdOwner, 'TELP', 'NIK_NO_RUMAH')) continue;
    permohonanSuratList.push({
      id_tiket: rawSurat[i5][mapSurat['id_tiket']] || '',
      tanggal: safeDateFormat_(rawSurat[i5][mapSurat['tanggal']]),
      jenis_layanan: rawSurat[i5][mapSurat['jenis_layanan']] || '',
      nama_pemohon: rawSurat[i5][mapSurat['nama_pemohon']] || '',
      no_wa: rawSurat[i5][mapSurat['telp']] || '',
      nik_no_rumah: rawSurat[i5][mapSurat['nik_no_rumah']] || '',
      detail_permintaan: rawSurat[i5][mapSurat['detail_permintaan']] || '',
      no_surat: rawSurat[i5][mapSurat['no_surat']] || '',
      status: rawSurat[i5][mapSurat['status']] || 'Pending',
      bukti_penyelesaian: mapSurat['bukti_penyelesaian'] !== undefined ? (rawSurat[i5][mapSurat['bukti_penyelesaian']] || '') : '',
      keterangan: mapSurat['keterangan'] !== undefined ? (rawSurat[i5][mapSurat['keterangan']] || '') : '',
      estimasi: mapSurat['estimasi_pengerjaan'] !== undefined ? (rawSurat[i5][mapSurat['estimasi_pengerjaan']] || '') : '',
      tgl_selesai: mapSurat['tanggal_penyelesaian'] !== undefined ? safeDateFormat_(rawSurat[i5][mapSurat['tanggal_penyelesaian']]) : ''
    });
  }

  var pengaduanSheet = getAppSheet_('Pengaduan_Saran');
  var rawPengaduan = (pengaduanSheet && want('layanan')) ? pengaduanSheet.getDataRange().getValues() : [];
  var mapPengaduan = getColumnMap_(rawPengaduan);
  var pengaduanSaranList = [];
  for (var i7 = 1; i7 < rawPengaduan.length; i7++) {
    if (isWarga && !auditTicketBelongsTo_(rawPengaduan[i7], mapPengaduan, householdOwner, 'NO_WA', 'LOKASI_KEJADIAN')) continue;
    pengaduanSaranList.push({
      id_tiket: rawPengaduan[i7][mapPengaduan['id_tiket']] || '',
      tanggal: safeDateFormat_(rawPengaduan[i7][mapPengaduan['tanggal']]),
      jenis_layanan: rawPengaduan[i7][mapPengaduan['jenis_layanan']] || '',
      nama_pengadu: rawPengaduan[i7][mapPengaduan['nama_pengaduan']] || '',
      no_wa: rawPengaduan[i7][mapPengaduan['no_wa']] || '',
      lokasi_kejadian: rawPengaduan[i7][mapPengaduan['lokasi_kejadian']] || '',
      detail_pengaduan: rawPengaduan[i7][mapPengaduan['detail_pengaduan']] || '',
      bukti_foto: rawPengaduan[i7][mapPengaduan['bukti_foto']] || '',
      status: rawPengaduan[i7][mapPengaduan['status']] || 'Pending',
      bukti_penyelesaian: mapPengaduan['bukti_penyelesaian'] !== undefined ? (rawPengaduan[i7][mapPengaduan['bukti_penyelesaian']] || '') : '',
      keterangan: mapPengaduan['keterangan'] !== undefined ? (rawPengaduan[i7][mapPengaduan['keterangan']] || '') : '',
      estimasi: mapPengaduan['estimasi_pengerjaan'] !== undefined ? (rawPengaduan[i7][mapPengaduan['estimasi_pengerjaan']] || '') : '',
      tgl_selesai: mapPengaduan['tanggal_penyelesaian'] !== undefined ? safeDateFormat_(rawPengaduan[i7][mapPengaduan['tanggal_penyelesaian']]) : ''
    });
  }

  // 7. Agenda (semua role) + Kehadiran User
  var agendaSheet = getAppSheet_('Agenda');
  var rawAgenda = (agendaSheet && want('agenda')) ? agendaSheet.getDataRange().getValues() : [];
  var mapAgenda = getColumnMap_(rawAgenda);
  var agendaList = [];
  for (var i8 = 1; i8 < rawAgenda.length; i8++) {
    agendaList.push({
      id_agenda: rawAgenda[i8][mapAgenda['id_agenda']] || '',
      judul_kegiatan: rawAgenda[i8][mapAgenda['judul_kegiatan']] || '',
      kategori: rawAgenda[i8][mapAgenda['kategori']] || '',
      tanggal_jam: rawAgenda[i8][mapAgenda['tanggal_jam']] || '',
      lokasi: rawAgenda[i8][mapAgenda['lokasi']] || '',
      status: rawAgenda[i8][mapAgenda['status']] || 'TERJADWAL',
      url_laporan: mapAgenda['url_laporan'] !== undefined ? (rawAgenda[i8][mapAgenda['url_laporan']] || '') : '',
      url_notulen: mapAgenda['url_notulen'] !== undefined ? (rawAgenda[i8][mapAgenda['url_notulen']] || '') : '',
      no_surat: v2Cell_(rawAgenda[i8], mapAgenda, 'NO_SURAT', ''), lampiran: v2Cell_(rawAgenda[i8], mapAgenda, 'LAMPIRAN', ''), foto_url: v2Cell_(rawAgenda[i8], mapAgenda, 'FOTO_URL', ''), body: v2Cell_(rawAgenda[i8], mapAgenda, 'BODY', '')
    });
  }

  // Kehadiran User di Agenda (fitur baru)
  var kehadiranSheet = getAppSheet_('AgendaKehadiran');
  var rawKehadiran = (kehadiranSheet && want('agenda') && !skipKehadiran) ? kehadiranSheet.getDataRange().getValues() : [];
  var mapKehadiran = getColumnMap_(rawKehadiran);
  var kehadiranUser = [];
  for (var h = 1; h < rawKehadiran.length; h++) {
    if (String(v2Cell_(rawKehadiran[h], mapKehadiran, 'ID_WARGA', '')).toLowerCase() === String(auth.username).toLowerCase()) {
      kehadiranUser.push({
        id_agenda: v2Cell_(rawKehadiran[h], mapKehadiran, 'ID_AGENDA', ''),
        status: v2Cell_(rawKehadiran[h], mapKehadiran, 'STATUS', '')
      });
    }
  }

  // 8. Pengumuman (semua role)
  var pengumumanSheet = getAppSheet_('Pengumuman');
  var rawPengumuman = (pengumumanSheet && want('pengumuman')) ? pengumumanSheet.getDataRange().getValues() : [];
  var mapPengumuman = getColumnMap_(rawPengumuman);
  var pengumumanList = [];
  for (var i9 = 1; i9 < rawPengumuman.length; i9++) {
    pengumumanList.push({
      id_pengumuman: rawPengumuman[i9][mapPengumuman['id_pengumuman']] || '',
      tanggal: safeDateFormat_(rawPengumuman[i9][mapPengumuman['tanggal']]),
      tipe: rawPengumuman[i9][mapPengumuman['tipe']] || '',
      judul: rawPengumuman[i9][mapPengumuman['judul']] || '',
      isi_pengumuman: rawPengumuman[i9][mapPengumuman['isi_pengumuman']] || '',
      petugas: rawPengumuman[i9][mapPengumuman['petugas']] || '',
      no_surat: v2Cell_(rawPengumuman[i9], mapPengumuman, 'NO_SURAT', ''), lampiran: v2Cell_(rawPengumuman[i9], mapPengumuman, 'LAMPIRAN', ''), foto_url: v2Cell_(rawPengumuman[i9], mapPengumuman, 'FOTO_URL', '')
    });
  }

  // 9. UMKM (semua role)
  var umkmSheet = getAppSheet_('UMKM');
  var rawUmkm = (umkmSheet && want('umkm')) ? umkmSheet.getDataRange().getValues() : [];
  var mapUmkm = getColumnMap_(rawUmkm);
  var umkmList = [];
  for (var i10 = 1; i10 < rawUmkm.length; i10++) {
    var uid = rawUmkm[i10][mapUmkm['id_umkm']] || '';
    if (!uid) continue;
    var idWumkm = mapUmkm['id_warga'] !== undefined ? String(rawUmkm[i10][mapUmkm['id_warga']] || '') : '';
    umkmList.push({
      id_umkm: uid,
      id_warga: idWumkm,
      nama_pemilik: rawUmkm[i10][mapUmkm['nama_pemilik']] || '',
      nama_usaha: rawUmkm[i10][mapUmkm['nama_usaha']] || '',
      kategori_usaha: rawUmkm[i10][mapUmkm['kategori_usaha']] || '',
      deskripsi: rawUmkm[i10][mapUmkm['deskripsi']] || '',
      no_hp: mapUmkm['telp'] !== undefined ? rawUmkm[i10][mapUmkm['telp']] : '',
      alamat_lokasi: rawUmkm[i10][mapUmkm['alamat_lokasi']] || '',
      foto_produk: auditDriveImageUrl_(rawUmkm[i10][mapUmkm['foto_produk']] || ''),
      is_mine: String(idWumkm) === String(idWarga || ''),
      status: rawUmkm[i10][mapUmkm['status']] || 'Aktif'
    });
  }

  // 10. Statistik Portal Informasi (hanya bila diminta): kas bulan berjalan, status iuran berjalan, security on duty.
  var kasStatsGlobal = null, iuranStatusGlobal = null, securityOnDuty = null;
  if (withStats) {
    var snap = cashBulananSnapshot_();
    var dashTz = Session.getScriptTimeZone();
    var dashPeriodKey = Utilities.formatDate(new Date(), dashTz, 'yyyy-MM');
    var dashPeriodLabel = CASH_MONTHS_ID_[Number(dashPeriodKey.substring(5, 7)) - 1] + ' ' + dashPeriodKey.substring(0, 4);
    // Saldo Terkini = saldo buku kas bulanan riil saat ini (Cash + Bank), sama dengan card di menu Arus Kas.
    var dashSaldoTerkini = 0, dashSaldoCash = 0, dashSaldoBank = 0;
    try {
      var rb = cashRunningBalance_('BULANAN');
      dashSaldoCash = Number(rb.cash) || 0; dashSaldoBank = Number(rb.bank) || 0;
      dashSaldoTerkini = dashSaldoCash + dashSaldoBank;
    } catch (eSal) { dashSaldoTerkini = snap.pemasukan - snap.pengeluaran; }
    kasStatsGlobal = { totalPemasukan: snap.pemasukan, totalPengeluaran: snap.pengeluaran, saldo: dashSaldoTerkini, saldoCash: dashSaldoCash, saldoBank: dashSaldoBank, periode: dashPeriodLabel };
    var dashWargaAgg = publicWargaAggregate_(rawWarga, mapW);
    iuranStatusGlobal = publicIuranStatus_(snap, dashWargaAgg.activeKK, dashWargaAgg.activeHeads);
    securityOnDuty = getPublicSecurityOnDuty();
  }

  return sanitizeForClient_({
    success: true,
    light: true,
    warga: wargaList,
    aset: asetList,
    settings: settings,
    permohonanSurat: permohonanSuratList,
    pengaduanSaran: pengaduanSaranList,
    agenda: agendaList,
    kehadiranUser: kehadiranUser,
    pengumuman: pengumumanList,
    umkm: umkmList,
    wargaStatsGlobal: wargaStatsGlobal,
    wargaDemografiGlobal: wargaDemografiGlobal,
    kasStatsGlobal: kasStatsGlobal,
    iuranStatusGlobal: iuranStatusGlobal,
    securityOnDuty: securityOnDuty
  });
}

/**
 * Halaman Agenda & Pengumuman: hanya membaca Agenda, Pengumuman, Pengaturan (+ Kehadiran milik user).
 * Bagian yang sama untuk semua peran di-cache; kehadiran dihitung per-user di luar cache.
 */
function getAgendaPengumumanData(token) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  var base = dataCached_('agp', DATA_CACHE_TTL_, function() {
    return getDashboardData(token, { only: ['agenda', 'pengumuman', 'settings'], skipKehadiran: true });
  });
  if (!base || base.success === false) return base || { success: false, message: 'Gagal memuat agenda & pengumuman.' };
  var kehadiranUser = [];
  var ks = getAppSheet_('AgendaKehadiran');
  if (ks && ks.getLastRow() > 1) {
    var rk = ks.getDataRange().getValues(), mk = getColumnMap_(rk), me = String(auth.username).toLowerCase();
    for (var h = 1; h < rk.length; h++) {
      if (String(v2Cell_(rk[h], mk, 'ID_WARGA', '')).toLowerCase() === me) {
        kehadiranUser.push({ id_agenda: v2Cell_(rk[h], mk, 'ID_AGENDA', ''), status: v2Cell_(rk[h], mk, 'STATUS', '') });
      }
    }
  }
  base.kehadiranUser = kehadiranUser;
  return base;
}

// ==================== MODUL WARGA ====================

/**
 * Statistik Portal Informasi dipisahkan dari payload data dashboard agar daftar
 * warga/layanan dapat dirender lebih dahulu. Hasilnya bersifat agregat dan aman
 * di-cache singkat; data personal tetap hanya dikirim oleh getDashboardData.
 */
function buildDashboardStatsCache_() {
  // Reuse snapshot publik yang sama dengan index agar dashboard tidak membaca ulang sheet kas/warga.
  var pub = getPublicFinancialAndAssetData();
  if (!pub || pub.success === false || !pub.financials) throw new Error('Snapshot keuangan publik belum tersedia.');
  var f = pub.financials;
  var dashPeriodKey = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM');
  var dashPeriodLabel = CASH_MONTHS_ID_[Number(dashPeriodKey.substring(5, 7)) - 1] + ' ' + dashPeriodKey.substring(0, 4);
  return sanitizeForClient_({
    success:true,
    kasStatsGlobal:{totalPemasukan:f.totalPemasukan, totalPengeluaran:f.totalPengeluaran, saldo:f.totalSaldo, saldoCash:f.saldoCash, saldoBank:f.saldoBank, periode:dashPeriodLabel},
    iuranStatusGlobal:f.iuranStatus
  });
}
function getDashboardStats(token) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  try {
    // Statistik agregat dapat di-warm; Security On Duty sengaja dihitung langsung karena bergantung waktu.
    var out = publicCached_('dashboard_stats', PUB_CACHE_TTL_, buildDashboardStatsCache_);
    out.securityOnDuty = getPublicSecurityOnDuty();
    return out;
  } catch (e) { return {success:false, message:e.message || String(e)}; }
}

function getWargaData(token) { return v2GetWarga(token); }

function v2GetWarga(token) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (auth.role === 'Security') return { success: false, message: 'Role Security tidak memiliki akses ke data warga.' };
  var sh = getAppSheet_('Warga');
  if (!sh) return { success: true, data: [] };
  var d = sh.getDataRange().getValues(), m = getColumnMap_(sh), a = [];
  var own = null, familyIds = {};
  if (auth.role === 'Warga') {
    for (var oi = 1; oi < d.length; oi++) {
      if (String(v2Cell_(d[oi], m, 'ID_WARGA', '')) === String(auth.id_warga || '')) { own = d[oi]; break; }
    }
    if (own) {
      familyIds[String(v2Cell_(own, m, 'ID_WARGA', ''))] = true;
      var block = normHouseKey_(v2Cell_(own, m, 'BLOK_RUMAH', ''));
      var house = normHouseKey_(v2Cell_(own, m, 'NO_RUMAH', ''));
      for (var fi = 1; fi < d.length; fi++) {
        var sameHouse = block && house && normHouseKey_(v2Cell_(d[fi], m, 'BLOK_RUMAH', '')) === block && normHouseKey_(v2Cell_(d[fi], m, 'NO_RUMAH', '')) === house;
        if (sameHouse) familyIds[String(v2Cell_(d[fi], m, 'ID_WARGA', ''))] = true;
      }
    }
  }
  for (var i = 1; i < d.length; i++) {
    if (!v2Cell_(d[i], m, 'ID_WARGA', '')) continue;
    if (auth.role === 'Warga' && !familyIds[String(v2Cell_(d[i], m, 'ID_WARGA', ''))]) continue;
    a.push({
      id_warga: d[i][m['id_warga']],
      blok_rumah: d[i][m['blok_rumah']] || '',
      no_rumah: d[i][m['no_rumah']],
      nama: d[i][m['nama']],
      jenis_kelamin: d[i][m['jenis_kelamin']],
      agama: d[i][m['agama']] || '',
      status_pernikahan: d[i][m['status_pernikahan']],
      status_tinggal: normalizeStay_(d[i][m['status_tinggal']]),
      status_warga: d[i][m['status_warga']],
      posisi_keluarga: d[i][m['posisi_keluarga']],
      tempat_lahir: d[i][m['tempat_lahir']],
      tanggal_lahir: safeDateFormat_(d[i][m['tanggal_lahir']]),
      telp: d[i][m['no_hp']] || '',
      no_hp: d[i][m['no_hp']] || '',
      created_at: safeDateFormat_(d[i][m['created_at']])
    });
  }
  return { success: true, data: a };
}

function saveWarga(token, form) { return v2SaveWarga(token, form || {}); }

function v2SaveWarga(token, f) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (auth.role === 'Security') return { success: false, message: 'Role Security tidak dapat mengubah data warga.' };

  try {
    f = f || {};
    var sh = getAppSheet_('Warga');
    if (!sh) return { success: false, message: 'Sheet DATA_WARGA tidak ditemukan.' };
    var m = getColumnMap_(sh);
    var d = sh.getDataRange().getValues();
    var id = String(f.id_warga || '').trim();

    if (!f.nama) throw new Error('Nama warga wajib diisi.');

    // Validasi NO HP: wajib untuk Kepala Keluarga (semua role), opsional untuk anggota (role Warga)
    var posisi = String(f.posisi_keluarga || '').trim();
    var isKK = posisi.toLowerCase().indexOf('kepala') >= 0;
    var hpInput = String(f.telp || f.no_hp || '').trim();
    if (isKK && !hpInput) {
      throw new Error('Nomor HP wajib diisi untuk Kepala Keluarga.');
    }

    var householdRow = null;
    if (auth.role === 'Warga') {
      for (var hi = 1; hi < d.length; hi++) if (String(v2Cell_(d[hi], m, 'ID_WARGA', '')) === String(auth.id_warga || '')) { householdRow = d[hi]; break; }
      if (!householdRow) throw new Error('Data kepala keluarga tidak ditemukan.');
      if (id) {
        var targetRow = null;
        for (var ti = 1; ti < d.length; ti++) if (String(v2Cell_(d[ti], m, 'ID_WARGA', '')) === id) { targetRow = d[ti]; break; }
        if (!targetRow || String(v2Cell_(targetRow, m, 'BLOK_RUMAH', '')) !== String(v2Cell_(householdRow, m, 'BLOK_RUMAH', '')) || String(v2Cell_(targetRow, m, 'NO_RUMAH', '')) !== String(v2Cell_(householdRow, m, 'NO_RUMAH', ''))) throw new Error('Warga hanya dapat mengedit anggota keluarganya sendiri.');
        if (id === String(auth.id_warga || '')) throw new Error('Perubahan profil kepala keluarga dilakukan melalui menu profil.');
      } else id = 'W-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    } else if (!id) {
      id = 'W-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    }

    var row = new Array(sh.getLastColumn()).fill(''), at = -1;
    for (var i = 1; i < d.length; i++) {
      if (String(v2Cell_(d[i], m, 'ID_WARGA', '')) === id) {
        at = i + 1;
        row = d[i].slice();
        break;
      }
    }

    var stay = normalizeStay_(f.status_tinggal || 'MENETAP') || 'MENETAP';
    if (stay === 'TETAP') stay = 'MENETAP';
    if (stay === 'TIDAK TETAP') stay = 'TIDAK MENETAP';

    var vals = {
      ID_WARGA: id,
      NO_RUMAH: f.no_rumah || '',
      NAMA: f.nama,
      JENIS_KELAMIN: f.jenis_kelamin || '',
      AGAMA: f.agama || '',
      STATUS_PERNIKAHAN: f.status_pernikahan || '',
      STATUS_TINGGAL: stay,
      STATUS_WARGA: f.status_warga || 'Aktif',
      POSISI_KELUARGA: f.posisi_keluarga || '',
      TEMPAT_LAHIR: f.tempat_lahir || '',
      TANGGAL_LAHIR: f.tanggal_lahir ? new Date(f.tanggal_lahir) : '',
      NO_HP: hpInput
    };

    if (auth.role !== 'Warga' && Object.prototype.hasOwnProperty.call(f, 'blok_rumah')) {
      vals.BLOK_RUMAH = f.blok_rumah || '';
    }

    if (auth.role === 'Warga') {
      vals.ID_WARGA = id;
      vals.STATUS_TINGGAL = stay;
      vals.STATUS_WARGA = f.status_warga || 'Aktif';
      vals.POSISI_KELUARGA = f.posisi_keluarga || 'Anggota Keluarga';
      vals.BLOK_RUMAH = v2Cell_(householdRow, m, 'BLOK_RUMAH', '');
      vals.NO_RUMAH = v2Cell_(householdRow, m, 'NO_RUMAH', '');
    }

    if (at < 0) vals.CREATED_AT = new Date();

    Object.keys(vals).forEach(function(k) { v2Set_(row, m, k, vals[k]); });

    if (at > 0) sh.getRange(at, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);

    logAction_(auth.username, at > 0 ? 'UPDATE_WARGA' : 'CREATE_WARGA', (at > 0 ? 'Mengubah' : 'Menambah') + ' warga ' + f.nama);
    return { success: true, id_warga: id };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function deleteWarga(token, id_warga) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (['Admin','Staff','Warga'].indexOf(auth.role) < 0) return { success:false, message:'Otoritas ditolak.' };
  if (auth.role === 'Warga') {
    if (String(id_warga) === String(auth.id_warga || '')) return { success: false, message: 'Kepala keluarga tidak dapat menghapus datanya sendiri.' };
    var ws = getAppSheet_('Warga'), wm = getColumnMap_(ws), wd = ws.getDataRange().getValues(), home = null, target = null;
    for (var wi = 1; wi < wd.length; wi++) { var wid = String(v2Cell_(wd[wi], wm, 'ID_WARGA', '')); if (wid === String(auth.id_warga || '')) home = wd[wi]; if (wid === String(id_warga)) target = wd[wi]; }
    if (!home || !target || String(v2Cell_(home, wm, 'BLOK_RUMAH', '')) !== String(v2Cell_(target, wm, 'BLOK_RUMAH', '')) || String(v2Cell_(home, wm, 'NO_RUMAH', '')) !== String(v2Cell_(target, wm, 'NO_RUMAH', ''))) return { success: false, message: 'Anda hanya dapat menghapus anggota keluarga sendiri.' };
  }
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var sh = getAppSheet_('Warga');
    var data = sh.getDataRange().getValues();
    var map = getColumnMap_(sh);
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][map['id_warga']]) === id_warga) {
        var nama = data[i][map['nama']];
        sh.deleteRow(i + 1);
        logAction_(auth.username, 'DELETE_WARGA', 'Hapus warga ' + nama + ' (' + id_warga + ')');
        return { success: true };
      }
    }
    return { success: false, message: 'ID Warga tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

// ==================== MODUL KAS MASUK / IURAN ====================

/**
 * FIX: Wajib bukti pembayaran.
 */
function v2SaveKasKeluar(token, f) {
  var auth = requireRole_(token, 'Bendahara');
  if (!auth.authorized) return auth;
  var lock = LockService.getScriptLock(), locked = false;
  try {
    lock.waitLock(15000); locked = true;
    var sh = getAppSheet_('Kas_Keluar'), m = getColumnMap_(sh);
    var row = new Array(sh.getLastColumn()).fill('');
    var id = 'KK-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    var codeMap = getMappingKodeTransaksi_('Pengeluaran');
    
    // FIX: Wajib upload bukti
    if (!f.bukti_pembayaran && !f.bukti) throw new Error('Bukti pembayaran pengeluaran wajib diunggah.');

    var vals = {
      ID_TRX_KELUAR: id,
      USERNAME: auth.username,
      FULLNAME: v2Fullname_(auth.username),
      TANGGAL: f.tanggal ? cashStampTanggal_(f.tanggal) : new Date(),
      KATEGORI: f.kategori || '',
      KETERANGAN: f.keterangan || '',
      METODE_PEMBAYARAN: f.metode_pembayaran || '',
      DEBIT: Number(f.debit || 0),
      CODE: codeMap[String(f.kategori || '').toUpperCase()] || '',
      BUKTI_PEMBAYARAN: f.bukti_pembayaran || f.bukti || '',
      BUKTI_KEGIATAN: f.bukti_kegiatan || ''
    };
    if (!vals.KATEGORI || vals.DEBIT <= 0) throw new Error('Kategori dan nominal pengeluaran wajib diisi.');
    var isMutasi = cashIsMutasiPindahDana_(vals.KATEGORI, vals.CODE);
    if (isMutasi && !cashMutasiMetode_(vals.METODE_PEMBAYARAN)) throw new Error('Metode pembayaran mutasi pindah dana harus Tunai atau Transfer.');
    Object.keys(vals).forEach(function(k) { v2Set_(row, m, k, vals[k]); });
    sh.appendRow(row);
    // Mutasi pindah dana: otomatis catat pemasukan pasangan di buku metode sebaliknya.
    if (isMutasi) {
      try {
        cashMutasiTulisPasangan_('BULANAN', 'KELUAR', { id: id, tanggal: vals.TANGGAL, kategori: vals.KATEGORI, keterangan: vals.KETERANGAN, metode: vals.METODE_PEMBAYARAN, nominal: vals.DEBIT, username: auth.username, bukti: vals.BUKTI_PEMBAYARAN });
      } catch (eP) {
        cashMutasiHapusById_('BULANAN', id, false);
        throw new Error('Pasangan pemasukan mutasi gagal dicatat, transaksi dibatalkan: ' + (eP.message || eP));
      }
    }
    rebuildAllCashBalances_();
    logAction_(auth.username, 'CREATE_KAS_KELUAR', 'Mencatat pengeluaran ' + id + (isMutasi ? ' (+ pasangan ' + cashMutasiPairId_(id) + ')' : ''));
    return { success: true, id_trx_keluar: id };
  } catch (e) {
    return { success: false, message: e.message };
  } finally {
    if (locked) lock.releaseLock();
  }
}

// Bersihkan jejak transaksi bulanan pada REKAP_IURAN (status bulan yang dibayar oleh transaksi ini).
function arusKasClearRekapBulanan_(idWarga, tahun, idTrx) {
  var sh = getAppSheet_('Rekap_Iuran'); if (!sh || !idWarga || !tahun) return;
  var m = getColumnMap_(sh), d = sh.getDataRange().getValues();
  for (var i = 1; i < d.length; i++) {
    if (String(v2Cell_(d[i], m, 'ID_WARGA', '')) !== String(idWarga) || String(v2Cell_(d[i], m, 'TAHUN', '')) !== String(tahun)) continue;
    Object.keys(m).forEach(function(key) {
      if (key !== key.toLowerCase() || !/_id_trx(?:_masuk)?$/.test(key) || String(d[i][m[key]] || '') !== String(idTrx)) return;
      var base = key.replace(/_id_trx(?:_masuk)?$/, '');
      ['', '_id_trx', '_id_trx_masuk', '_bukti_pembayaran', '_tanggal_pembayaran', '_nominal'].forEach(function(suf) {
        if (m[base + suf] !== undefined) sh.getRange(i + 1, m[base + suf] + 1).setValue('');
      });
    });
  }
}

/** Hapus satu transaksi dari buku kas (BULANAN | PROJECT). Hanya Admin/Bendahara. */
function hapusTransaksiArusKas(token, buku, idTrx) {
  var auth = requireRole_(token, 'Bendahara');
  if (!auth.authorized) return auth;
  buku = String(buku || '').toUpperCase(); idTrx = String(idTrx || '').trim();
  if (['BULANAN', 'PROJECT'].indexOf(buku) < 0 || !idTrx) return { success: false, message: 'Data penghapusan tidak valid.' };
  var lock = LockService.getScriptLock(), locked = false;
  try {
    lock.waitLock(15000); locked = true;
    cashInvalidate_();
    var found = null;
    cashViewSourceSheets_({ kind: buku }).forEach(function(sh) {
      if (found || sh.getLastRow() < 2) return;
      var d = sh.getDataRange().getValues(), m = cashPhysicalColumnMap_(sh);
      for (var r = 1; r < d.length; r++) {
        if (String(d[r][m.ID_TRX] || '').trim() !== idTrx) continue;
        var typ = String(d[r][m.JENIS_TRANSAKSI] || '').toUpperCase();
        if (typ === 'SALDO AWAL') throw new Error('Baris saldo awal dikelola otomatis dan tidak dapat dihapus.');
        found = { sh: sh, row: r + 1, typ: typ, rec: {
          id_warga: String(d[r][m.ID_WARGA] === undefined ? '' : d[r][m.ID_WARGA] || ''),
          nama: String(d[r][m.NAMA_WARGA] === undefined ? '' : d[r][m.NAMA_WARGA] || ''),
          kategori: String(d[r][m.KATEGORI] === undefined ? '' : d[r][m.KATEGORI] || ''),
          tahun: String(d[r][m.TAHUN_IURAN !== undefined ? m.TAHUN_IURAN : m.TAHUN] === undefined ? '' : d[r][m.TAHUN_IURAN !== undefined ? m.TAHUN_IURAN : m.TAHUN] || '')
        } };
        return;
      }
    });
    if (!found) throw new Error('Transaksi tidak ditemukan.');
    found.sh.deleteRow(found.row);
    cashInvalidate_();
    rebuildAllCashBalances_([found.sh.getName()]);
    // Mutasi pindah dana: hapus juga baris pasangannya di buku metode sebaliknya (ID sumber / ID sumber + '-MT').
    if (cashIsMutasiPindahDana_(found.rec.kategori, '')) {
      try { cashMutasiHapusById_(buku, /-MT$/.test(idTrx) ? idTrx.replace(/-MT$/, '') : cashMutasiPairId_(idTrx), true); }
      catch (eMt) { Logger.log('Hapus pasangan mutasi: ' + eMt.message); }
    }
    if (found.typ === 'MASUK') {
      try {
        if (buku === 'BULANAN') arusKasClearRekapBulanan_(found.rec.id_warga, found.rec.tahun, idTrx);
        else if (buku === 'PROJECT') {
          PropertiesService.getScriptProperties().deleteProperty('PROJECT_REKAP_ID_' + idTrx);
          if (found.rec.id_warga && found.rec.kategori && found.rec.kategori !== 'DONASI') projectSyncStatus_(found.rec.id_warga, found.rec.nama, found.rec.kategori, found.rec.tahun);
        }
      } catch (eR) { Logger.log('Sinkron rekap setelah hapus: ' + eR.message); }
    }
    logAction_(auth.username, 'DELETE_ARUS_KAS_' + buku, 'Hapus transaksi ' + idTrx + ' (' + found.typ + ')');
    return { success: true, id: idTrx };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  } finally {
    if (locked) lock.releaseLock();
  }
}

// ==================== MODUL VERIFIKASI & ALOKASI ====================

function v2NormalizePaymentDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return value;
  var raw = String(value || '').trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(raw)) return cashStampTanggal_(raw); // tanggal pilihan + jam saat input

  if (raw) {
    var parsed = new Date(raw);
    if (!isNaN(parsed.getTime())) return parsed;
  }
  return new Date();
}
function v2HasValidPaymentDate_(value) {
  if (!value) return false;
  var date = value instanceof Date ? value : new Date(value);
  return !isNaN(date.getTime());
}

function approvePayment(token, id, deferNotif) { return v2ApprovePayment(token, id, deferNotif); }
function v2ApprovePayment(token, id, deferNotif) {
  var auth = requireRole_(token, 'Bendahara');
  if (!auth.authorized) return auth;
  if (/^(KMP-|SM-)/.test(String(id))) return projectApprove_(auth, id, deferNotif); // KMP baru; SM legacy

  var lock = LockService.getScriptLock();
  var locked = false, result = null, notifOpts = null;
  try {
    lock.waitLock(20000); locked = true;

    // PERFORMA: cari langsung SATU baris di KAS_ALL_TUNAI/TRANSFER (tanpa membangun ulang seluruh buku kas).
    var cfg = CASH_VIEWS_.Iuran;
    var m = cashViewColumnMap_(cfg);
    var target = cashFindRefById_(cfg, id);
    if (!target) throw new Error('Transaksi tidak ditemukan.');
    var status = String(target.STATUS_PEMBAYARAN || '').trim().toUpperCase();
    var r = cfg.headers.map(function(h) { return target[h] === undefined ? '' : target[h]; });
    if (status === 'SUDAH TERVERIFIKASI') {
      // Idempoten: bila ACC sebelumnya sudah tersimpan tetapi respons terputus (timeout), pengulangan tetap dianggap berhasil.
      return {
        success: true, already: true, id_trx_masuk: id, status_pembayaran: 'SUDAH TERVERIFIKASI',
        id_warga: v2Cell_(r, m, 'ID_WARGA', ''), bulan_iuran: v2Cell_(r, m, 'BULAN_IURAN', ''),
        tahun_iuran: v2Cell_(r, m, 'TAHUN_IURAN', ''), kredit: v2Cell_(r, m, 'KREDIT', 0),
        bukti_pembayaran: v2Cell_(r, m, 'BUKTI_PEMBAYARAN', '')
      };
    }
    if (status !== 'MENUNGGU VERIFIKASI') throw new Error('Transaksi bukan pembayaran yang menunggu verifikasi.');

    var physicalMap = target._map || {};
    if (physicalMap.STATUS_PEMBAYARAN === undefined) throw new Error('Kolom STATUS_PEMBAYARAN tidak ditemukan.');
    var cells = [{ c: physicalMap.STATUS_PEMBAYARAN, v: 'SUDAH TERVERIFIKASI' }];
    var dateFilled = false;
    // Isi tanggal verifikasi jika transaksi lama belum memiliki tanggal; tanggal yang sudah ada tidak diubah.
    if (physicalMap.TANGGAL !== undefined && !v2HasValidPaymentDate_(target.TANGGAL)) {
      target.TANGGAL = new Date();
      cells.push({ c: physicalMap.TANGGAL, v: target.TANGGAL });
      dateFilled = true;
    }
    if (physicalMap.VERIFIKASI_ADMIN !== undefined) {
      var verifierName = v2FullnameFast_(auth.username);
      cells.push({ c: physicalMap.VERIFIKASI_ADMIN, v: verifierName });
      target.VERIFIKASI_ADMIN = verifierName;
    }
    sheetWriteRowCells_(target._sheet, target._row, cells);   // 1-2 panggilan tulis, bukan 3 terpisah
    target.STATUS_PEMBAYARAN = 'SUDAH TERVERIFIKASI';
    r = cfg.headers.map(function(h) { return target[h] === undefined ? '' : target[h]; });
    cashInvalidate_();
    // Kolom SALDO adalah rumus yang membaca STATUS_PEMBAYARAN, jadi saldo terhitung ulang otomatis oleh Sheets.
    // Rebuild penuh hanya perlu bila TANGGAL baru diisi (urutan baris bisa berubah).
    if (dateFilled) rebuildAllCashBalances_([target._sheet.getName()]);

    if (String(v2Cell_(r, m, 'KATEGORI', '')).toUpperCase() === 'IPL') {
      var bulanVal = String(v2Cell_(r, m, 'BULAN_IURAN', ''));
      if (bulanVal.indexOf(',') !== -1) {
        v2UpdateRekapAfterApproveMulti_(r, m);
      } else {
        v2UpdateRekapAfterApprove_(r, m);
      }
    }

    var bulanNotif = String(v2Cell_(r, m, 'BULAN_IURAN', '') || '');
    var tahunNotif = String(v2Cell_(r, m, 'TAHUN_IURAN', '') || '');
    var nominalNotif = Number(v2Cell_(r, m, 'KREDIT', 0) || 0);
    notifOpts = {
      targetIdWarga: String(v2Cell_(r, m, 'ID_WARGA', '')),
      judul: 'Pembayaran Iuran Diverifikasi',
      pesan: 'Pembayaran ' + bulanNotif + ' ' + tahunNotif + ' sebesar Rp ' + nominalNotif.toLocaleString('id-ID') + ' telah diverifikasi.',
      linkPage: 'ceklist-iuran'
    };
    result = {
      success: true,
      id_trx_masuk: id,
      status_pembayaran: 'SUDAH TERVERIFIKASI',
      id_warga: v2Cell_(r, m, 'ID_WARGA', ''),
      bulan_iuran: v2Cell_(r, m, 'BULAN_IURAN', ''),
      tahun_iuran: v2Cell_(r, m, 'TAHUN_IURAN', ''),
      kredit: v2Cell_(r, m, 'KREDIT', 0),
      bukti_pembayaran: v2Cell_(r, m, 'BUKTI_PEMBAYARAN', '')
    };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  } finally {
    if (locked) lock.releaseLock();
  }

  // Di luar kunci: tidak menahan antrean ACC lain.
  try { logAction_(auth.username, 'APPROVE_PAYMENT', 'Menyetujui pembayaran ' + id); } catch (eLog) { Logger.log('Log approve: ' + eLog.message); }
  // [v2.7] Notif ke warga: pembayaran diverifikasi (ditunda bila aplikasi meminta deferNotif)
  try {
    if (!(deferNotif && approvalNotifDefer_(id, notifOpts))) notifCreate_(notifOpts);
    else result.notif_deferred = true;
  } catch (eNotif) { Logger.log('Notif approve error: ' + eNotif.message); }
  return result;
}

/**
 * FIX Verifikasi: Tolak pembayaran.
 * - STATUS_PEMBAYARAN -> DITOLAK (alasan dicatat di KETERANGAN)
 * - Bulan terkait di REKAP_IURAN dikosongkan lagi (kembali "Bayar")
 * - Notifikasi ke warga berisi alasan
 */
function rejectPayment(token, id, alasan) { return v2RejectPayment(token, id, alasan); }
function v2RejectPayment(token, id, alasan) {
  var auth = requireRole_(token, 'Bendahara');
  if (!auth.authorized) return auth;
  alasan = sanitizeInput_(String(alasan || '').trim(), 200);
  if (!alasan) return { success: false, message: 'Alasan penolakan wajib diisi.' };
  if (/^(KMP-|SM-)/.test(String(id))) return projectReject_(auth, id, alasan); // KMP baru; SM legacy
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var sh = getAppSheet_('Iuran');
    if (!sh) throw new Error('Sheet KAS_MASUK tidak ditemukan.');
    var m = getColumnMap_(sh), d = sh.getDataRange().getValues(), row = -1;
    for (var i = 1; i < d.length; i++) {
      if (String(v2Cell_(d[i], m, 'ID_TRX_MASUK', '')) === String(id)) { row = i + 1; break; }
    }
    if (row < 0) throw new Error('Transaksi tidak ditemukan.');
    var r = d[row - 1];
    var status = String(v2Cell_(r, m, 'STATUS_PEMBAYARAN', '') || '').toUpperCase();
    if (status !== 'MENUNGGU VERIFIKASI') throw new Error('Transaksi bukan pembayaran yang menunggu verifikasi.');
    if (m['status_pembayaran'] === undefined) throw new Error('Kolom STATUS_PEMBAYARAN tidak ditemukan.');

    sh.getRange(row, m['status_pembayaran'] + 1).setValue('DITOLAK');
    rebuildAllCashBalances_();
    if (m['verifikasi_admin'] !== undefined) sh.getRange(row, m['verifikasi_admin'] + 1).setValue(v2Fullname_(auth.username));
    if (m['keterangan'] !== undefined) {
      var ketLama = String(v2Cell_(r, m, 'KETERANGAN', '') || '');
      sh.getRange(row, m['keterangan'] + 1).setValue((ketLama ? ketLama + ' ' : '') + '[DITOLAK: ' + alasan + ']');
    }

    // Kembalikan bulan di REKAP_IURAN ke "belum bayar"
    if (String(v2Cell_(r, m, 'KATEGORI', '')).toUpperCase() === 'IPL') {
      try { v2ResetRekapAfterReject_(r, m); } catch (eRekap) { Logger.log('Reset rekap reject error: ' + eRekap.message); }
    }
    logAction_(auth.username, 'REJECT_PAYMENT', 'Menolak pembayaran ' + id + ' | alasan: ' + alasan);

    try {
      var bulanNotif = String(v2Cell_(r, m, 'BULAN_IURAN', '') || '');
      var tahunNotif = String(v2Cell_(r, m, 'TAHUN_IURAN', '') || '');
      notifCreate_({
        targetIdWarga: String(v2Cell_(r, m, 'ID_WARGA', '')),
        judul: 'Pembayaran Iuran Ditolak',
        pesan: 'Pembayaran ' + bulanNotif + ' ' + tahunNotif + ' ditolak. Alasan: ' + alasan + '. Silakan bayar ulang di menu Rekap Iuran.',
        linkPage: 'ceklist-iuran'
      });
    } catch (eNotif) { Logger.log('Notif reject error: ' + eNotif.message); }

    return {
      success: true,
      id_trx_masuk: id,
      status_pembayaran: 'DITOLAK',
      id_warga: v2Cell_(r, m, 'ID_WARGA', ''),
      bulan_iuran: String(v2Cell_(r, m, 'BULAN_IURAN', '') || ''),
      tahun_iuran: String(v2Cell_(r, m, 'TAHUN_IURAN', '') || '')
    };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  } finally {
    lock.releaseLock();
  }
}

/**
 * FIX Verifikasi: kosongkan sel bulan di REKAP_IURAN yang statusnya MENUNGGU & id_trx-nya sama
 * dengan transaksi yang ditolak (mendukung multi-bulan "Januari, Februari").
 */
function v2ResetRekapAfterReject_(trxRow, trxMap) {
  var sh = getAppSheet_('Rekap_Iuran');
  if (!sh) return;
  var wid = String(trxRow[trxMap['id_warga']] || '');
  var yr = String(trxRow[trxMap['tahun_iuran']] || '');
  var idTrx = String(trxRow[trxMap['id_trx_masuk']] || '');
  var bulanList = String(trxRow[trxMap['bulan_iuran']] || '').split(',').map(function(s) { return String(s).trim(); }).filter(Boolean);
  if (!wid || !yr || !bulanList.length) return;
  var m = getColumnMap_(sh);
  var d = sh.getDataRange().getValues();
  var rowNo = -1;
  for (var i = 1; i < d.length; i++) {
    if (String(v2Cell_(d[i], m, 'ID_WARGA', '')) === wid && String(v2Cell_(d[i], m, 'TAHUN', '')) === yr) { rowNo = i + 1; break; }
  }
  if (rowNo < 0) return;
  var rowVals = d[rowNo - 1];
  bulanList.forEach(function(bulanSatu) {
    var mon = MONTH_ALIAS_[String(bulanSatu).toUpperCase()] || String(bulanSatu).toUpperCase().substring(0, 3);
    var monKey = mon.toLowerCase();
    var colStatus = m[monKey];
    if (colStatus === undefined) return;
    var curStatus = String(rowVals[colStatus] || '').toUpperCase();
    var colId = m[monKey + '_id_trx_masuk'];
    var curId = colId !== undefined ? String(rowVals[colId] || '') : '';
    // Jangan sentuh bulan yang sudah LUNAS / milik transaksi lain
    if (curStatus !== 'MENUNGGU') return;
    if (curId && idTrx && curId !== idTrx) return;
    sh.getRange(rowNo, colStatus + 1).setValue('');
    if (colId !== undefined) sh.getRange(rowNo, colId + 1).setValue('');
    var colBukti = m[monKey + '_bukti_pembayaran'];
    if (colBukti !== undefined) sh.getRange(rowNo, colBukti + 1).setValue('');
    var colTgl = m[monKey + '_tanggal_pembayaran'];
    if (colTgl !== undefined) sh.getRange(rowNo, colTgl + 1).setValue('');
    var colNom = m[monKey + '_nominal'];
    if (colNom !== undefined) sh.getRange(rowNo, colNom + 1).setValue('');
  });
}

function pendingReadSheet_(sheet, requiredColumns) {
  if (!sheet) return { values: [], map: {} };
  var lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn();
  if (!lastRow || !lastCol) return { values: [], map: {} };
  var map = cashPhysicalColumnMap_(sheet), maxCol = 1;
  (requiredColumns || []).forEach(function(key) {
    if (map[key] !== undefined) maxCol = Math.max(maxCol, map[key] + 1);
  });
  // Ambil hanya sampai kolom terakhir yang dibutuhkan, bukan seluruh lebar sheet.
  var values = sheet.getRange(1, 1, lastRow, maxCol).getValues();
  cashResolveBuktiColumns_(sheet, values, map);
  return { values: values, map: map };
}

// ==================== SAKLAR TAMPILAN PROJECT / SOSIAL ====================
// Kunci Settings: TAMPILKAN_REKAP_PROJECT = YA | TIDAK (kosong = YA). Diatur Admin di menu Pengaturan.
// Bila TIDAK: Rekap Iuran Project/Sosial & Arus Kas Project/Sosial disembunyikan dari semua role dan
// endpoint backend-nya menolak/mengosongkan data. Data di sheet TIDAK diubah atau dihapus.
var PROJECT_VIS_MEMO_ = null;
function projectFeatureVisible_() {
  if (PROJECT_VIS_MEMO_ !== null) return PROJECT_VIS_MEMO_;
  var vis = true;
  try {
    var sh = getAppSheet_('Settings');
    if (sh && sh.getLastRow() > 1) {
      var m = getColumnMap_(sh), d = sh.getDataRange().getValues();
      for (var i = 1; i < d.length; i++) {
        if (String(d[i][m['key']] || '').trim().toUpperCase() === 'TAMPILKAN_REKAP_PROJECT') {
          vis = !/^(TIDAK|NO|FALSE|0|SEMBUNYI|OFF)$/i.test(String(d[i][m['value']] || '').trim());
          break;
        }
      }
    }
  } catch (e) { vis = true; }
  PROJECT_VIS_MEMO_ = vis;
  return vis;
}
function projectHiddenResponse_() {
  return { success: false, hidden: true, message: 'Fitur Iuran/Arus Kas Project & Sosial sedang dinonaktifkan sementara oleh Admin.' };
}

function getPendingPayments(token) {
  var auth = requireRole_(token, 'Bendahara');
  if (!auth.authorized) return auth;
  try {
    // Warga dibaca SEKALI (nama, alamat, no HP). Transaksi dibaca langsung dari sheet fisik KAS_ALL_* dan
    // difilter status MENUNGGU VERIFIKASI saja; tidak membangun view virtual, tidak membaca AUDIT_LOG.
    var wsh = getAppSheet_('Warga');
    var wargaRead = pendingReadSheet_(wsh, ['ID_WARGA','NAMA','BLOK_RUMAH','NO_RUMAH','STATUS_TINGGAL','NO_HP','TELP']);
    var wd = wargaRead.values, wm = getColumnMap_(wd), warga = {};
    for (var wi = 1; wi < wd.length; wi++) {
      var wid = String(v2Cell_(wd[wi], wm, 'ID_WARGA', '')).trim();
      if (!wid) continue;
      warga[wid] = {
        nama: v2Cell_(wd[wi], wm, 'NAMA', ''), blok: v2Cell_(wd[wi], wm, 'BLOK_RUMAH', ''), no: v2Cell_(wd[wi], wm, 'NO_RUMAH', ''),
        status_tinggal: v2Cell_(wd[wi], wm, 'STATUS_TINGGAL', ''), no_hp: v2Cell_(wd[wi], wm, 'NO_HP', v2Cell_(wd[wi], wm, 'TELP', ''))
      };
    }
    var groups = { BULANAN: [], PROJECT: [] };
    ['BULANAN', 'PROJECT'].forEach(function(kind) {
      var isProject = kind === 'PROJECT';
      if (isProject && !projectFeatureVisible_()) return;
      cashViewSourceSheets_({ kind: kind }).forEach(function(sh) {
        if (sh.getLastRow() < 2) return;
        var src = pendingReadSheet_(sh, ['ID_TRX','JENIS_TRANSAKSI','STATUS_PEMBAYARAN','TANGGAL','ID_WARGA','NAMA_WARGA','BLOK_RUMAH','NO_RUMAH','STATUS_TINGGAL','KATEGORI','BULAN_IURAN','TAHUN_IURAN','BULAN','TAHUN','KETERANGAN','METODE_PEMBAYARAN','METODE','KREDIT','CREDIT','SALDO','BUKTI_PEMBAYARAN']);
        var d = src.values, m = src.map;
        if (m.STATUS_PEMBAYARAN === undefined) return;
        var g = function(r, key) { return m[key] === undefined ? '' : d[r][m[key]]; };
        for (var r = 1; r < d.length; r++) {
          var id = String(g(r, 'ID_TRX') || '').trim();
          if (!id) continue;
          var typ = String(g(r, 'JENIS_TRANSAKSI') || '').toUpperCase();
          if (typ !== 'MASUK' && typ !== 'PENYESUAIAN') continue;
          var st = String(g(r, 'STATUS_PEMBAYARAN') || '').trim().toUpperCase();
          if (st !== 'MENUNGGU VERIFIKASI') continue;
          var rawDate = g(r, 'TANGGAL'), idW = String(g(r, 'ID_WARGA') || '');
          var w = warga[idW.trim()] || {};
          var item;
          if (isProject) {
            item = {
              id_trx_masuk: id, sumber: 'PROJECT', id_warga: g(r, 'ID_WARGA'), nama_warga: g(r, 'NAMA_WARGA'),
              blok_rumah: g(r, 'BLOK_RUMAH'), no_rumah: g(r, 'NO_RUMAH'), status_tinggal: g(r, 'STATUS_TINGGAL'),
              tanggal: safeDateFormat_(rawDate), kategori: g(r, 'KATEGORI'), bulan_iuran: g(r, 'BULAN'), tahun_iuran: g(r, 'TAHUN'),
              keterangan: '', metode_pembayaran: g(r, 'METODE_PEMBAYARAN'), kredit: Number(g(r, 'KREDIT')) || 0,
              bukti_pembayaran: g(r, 'BUKTI_PEMBAYARAN'), status_pembayaran: st, verifikasi_admin: '', no_hp: w.no_hp || ''
            };
          } else {
            item = {
              id_trx_masuk: id, id_warga: idW, nama_warga: w.nama || '', blok_rumah: w.blok || '', no_rumah: w.no || '',
              status_tinggal: w.status_tinggal || '', tanggal: safeDateFormat_(rawDate), kategori: String(g(r, 'KATEGORI') || ''),
              bulan_iuran: String(g(r, 'BULAN_IURAN') || ''), tahun_iuran: String(g(r, 'TAHUN_IURAN') || ''),
              keterangan: String(g(r, 'KETERANGAN') || ''), metode_pembayaran: String(g(r, 'METODE_PEMBAYARAN') || ''),
              kredit: Number(g(r, 'KREDIT') || 0), saldo: Number(g(r, 'SALDO') || 0), bukti_pembayaran: String(g(r, 'BUKTI_PEMBAYARAN') || ''),
              status_pembayaran: st, verifikasi_admin: '', no_hp: w.no_hp || '', sumber: 'IPL'
            };
          }
          item._t = (rawDate instanceof Date ? rawDate.getTime() : new Date(rawDate).getTime()) || 0;
          item._r = r;
          groups[kind].push(item);
        }
      });
    });
    // Pembayaran terbaru ditampilkan paling atas, gabungan IPL + Project diurutkan bersama.
    var byDate = function(a, b) { return (b._t - a._t) || (b._r - a._r); };
    var data = groups.BULANAN.concat(groups.PROJECT).sort(byDate);
    data.forEach(function(x) { delete x._t; delete x._r; });
    return { success: true, data: data };
  } catch (e) {
    return { success: false, message: 'Gagal memuat verifikasi pembayaran: ' + (e && e.message ? e.message : String(e)) };
  }
}

// ==================== MODUL REKAP IURAN ====================

var MONTH_KEYS_ = ['JAN', 'FEB', 'MAR', 'APR', 'MEI', 'JUN', 'JUL', 'AGT', 'SEP', 'OKT', 'NOV', 'DES'];
var MONTH_LABELS_ = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
var MONTH_ALIAS_ = {
  'JANUARI': 'JAN', 'FEBRUARI': 'FEB', 'MARET': 'MAR', 'APRIL': 'APR', 'MEI': 'MEI', 'JUNI': 'JUN',
  'JULI': 'JUL', 'AGUSTUS': 'AGT', 'SEPTEMBER': 'SEP', 'OKTOBER': 'OKT', 'NOVEMBER': 'NOV', 'DESEMBER': 'DES'
};

function v2GetRekapIuran(token, tahun) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (auth.role === 'Security') return { success: false, message: 'Role Security tidak memiliki akses Rekap Iuran.' };
  return v2GetRekapIuranCore_(tahun, auth.role === 'Warga' ? String(auth.id_warga || '') : '');
}
// onlyId kosong = semua KK. Tanpa cek otorisasi: hanya dipanggil setelah requireRole_ lolos.
function v2GetRekapIuranCore_(tahun, onlyId) {
  var sh = getAppSheet_('Rekap_Iuran'), ws = getAppSheet_('Warga'), ts = getAppSheet_('Iuran');
  if (!sh || !ws || !ts) return { success: false, message: 'Sheet database tidak lengkap.' };

  var d = sh.getDataRange().getValues(), m = getColumnMap_(sh);
  var wd = ws.getDataRange().getValues(), wm = getColumnMap_(ws);
  var td = ts.getDataRange().getValues(), tm = getColumnMap_(ts);

  var existing = {};
  for (var i = 1; i < d.length; i++) {
    if (String(d[i][m['tahun']] || '') === String(tahun)) {
      var idR = String(d[i][m['id_warga']] || '');
      if (idR) existing[idR] = d[i];
    }
  }

  var pending = {}, verified = {};
  for (var j = 1; j < td.length; j++) {
    var trxStatus = String(td[j][tm['status_pembayaran']] || '').trim().toUpperCase();
    if (trxStatus && trxStatus !== 'MENUNGGU VERIFIKASI' && trxStatus !== 'SUDAH TERVERIFIKASI' && trxStatus !== 'SUDAH VERIFIKASI') continue;
    var wid = String(td[j][tm['id_warga']] || '');
    var yrTrx = String(td[j][tm['tahun_iuran']] || '');
    var mon = String(td[j][tm['bulan_iuran']] || '').toUpperCase();
    mon = MONTH_ALIAS_[mon] || mon;
    if (yrTrx !== String(tahun) || !wid) continue;
    var mi = MONTH_KEYS_.indexOf(mon);
    if (mi < 0) continue;
    var rec = {
      id: td[j][tm['id_trx_masuk']],
      bukti: td[j][tm['bukti_pembayaran']],
      kredit: Number(td[j][tm['kredit']] || 0),
      tanggal: safeDateFormat_(td[j][tm['tanggal']])
    };
    if (trxStatus === 'MENUNGGU VERIFIKASI') pending[wid + '|' + mi] = rec;
    else verified[wid + '|' + mi] = rec;
  }

  var rows = [];
  for (var r = 1; r < wd.length; r++) {
    var idWarga = String(wd[r][wm['id_warga']] || '');
    if (!idWarga) continue;
    if (onlyId && idWarga !== onlyId) continue;
    var sw = String(wd[r][wm['status_warga']] || 'Aktif').toUpperCase();
    if (sw !== 'AKTIF') continue;
    var pos = String(wd[r][wm['posisi_keluarga']] || '').toLowerCase();
    if (pos.indexOf('kepala') === -1 && pos.indexOf('kk') === -1) continue;

    var old = existing[idWarga] || [];
    var item = {
      id_ceklist: old[m['id_ceklist']] || '',
      id_warga: idWarga,
      nama: safeDateFormat_(wd[r][wm['nama']]),
      blok_rumah: safeDateFormat_(wd[r][wm['blok_rumah']]),
      no_rumah: safeDateFormat_(wd[r][wm['no_rumah']]),
      tahun: String(tahun)
    };
    
    for (var mi2 = 0; mi2 < MONTH_KEYS_.length; mi2++) {
      var monK = MONTH_KEYS_[mi2];
      var monL = monK.toLowerCase();
      var val = old[m[monL]] || '';
      var vUp = String(val).toUpperCase();
      var vRec = verified[idWarga + '|' + mi2];
      var pRec = pending[idWarga + '|' + mi2];
      var idTrx = (vRec && vRec.id) || (old[m[monL + '_id_trx_masuk']] || '');

     // FIX v2.7: Baca TANGGAL_PEMBAYARAN, BUKTI_PEMBAYARAN, NOMINAL dari kolom prefix
      // FIX Rekap Iuran: kolom tanggal di sheet bertipe Date. Objek Date TIDAK bisa dikirim
      // ke browser lewat google.script.run (hasilnya jadi null -> error "reading 'success'"),
      // jadi wajib diubah ke teks yyyy-MM-dd dulu.
      var tglBayar = (vRec && vRec.tanggal) || safeDateFormat_(old[m[monL + '_tanggal_pembayaran']] || '');
      var bukti = (vRec && vRec.bukti) || (old[m[monL + '_bukti_pembayaran']] || '');
      // FIX: Baca nominal dari kolom {MON}_NOMINAL
      var nominalRekap = old[m[monL + '_nominal']] || 0;

      var paid = vUp === 'LUNAS' || val === true || !!vRec;
      var isPending = !paid && (vUp === 'MENUNGGU' || !!pRec);

      if (isPending) {
        idTrx = pRec ? pRec.id : idTrx;
        bukti = pRec ? pRec.bukti : bukti;
        tglBayar = pRec ? pRec.tanggal : tglBayar;
      }

      // Prioritas: nominal dari REKAP_IURAN, fallback ke vRec/pRec
      var nominalFinal = Number(nominalRekap) > 0 ? Number(nominalRekap) : ((vRec && vRec.kredit) || (pRec && pRec.kredit) || 0);

      item[monL] = {
        paid: paid,
        pending: isPending,
        status: paid ? 'LUNAS' : (isPending ? 'MENUNGGU' : 'BELUM BAYAR'),
        tanggal_pembayaran: tglBayar || '',
        bukti_pembayaran: bukti || '',
        id_trx_masuk: idTrx || '',
        kredit: nominalFinal
      };
    }
    rows.push(item);
  }
  return { success: true, data: rows, months: MONTH_KEYS_, monthLabels: MONTH_LABELS_ };
}

function getIuranTariffSettings_() {
  var sh = getAppSheet_('Settings'), sm = sh ? getColumnMap_(sh) : {}, sd = sh ? sh.getDataRange().getValues() : [];
  var settings = { tarif_iuran_bulanan: {}, nominal_iuran_menetap: 115000, nominal_iuran_tidak_menetap: 85000 };
  for (var j = 1; j < sd.length; j++) {
    var key = String(sd[j][sm['key']] || '').trim().toLowerCase();
    if (key === 'tarif_iuran_bulanan') { try { settings.tarif_iuran_bulanan = JSON.parse(sd[j][sm['value']]) || {}; } catch(e) {} }
    else if (key === 'nominal_iuran_menetap' || key === 'nominal_iuran_tidak_menetap') settings[key] = Number(sd[j][sm['value']]) || settings[key];
  }
  return settings;
}
function getIuranRatesForStatus_(status, tahun, settings) {
  settings = settings || getIuranTariffSettings_();
  var tipe = String(status || '').toUpperCase().indexOf('TIDAK') >= 0 ? 'tidak_menetap' : 'menetap';
  var fallback = tipe === 'tidak_menetap' ? settings.nominal_iuran_tidak_menetap : settings.nominal_iuran_menetap;
  var yr = settings.tarif_iuran_bulanan && settings.tarif_iuran_bulanan[String(tahun)] || {};
  var map = yr[tipe] && typeof yr[tipe] === 'object' ? yr[tipe] : (tipe === 'menetap' ? yr : {});
  var keys = ['jan','feb','mar','apr','mei','jun','jul','agt','sep','okt','nov','des'], out = {};
  keys.forEach(function(k) { out[k] = Number(map[k]) > 0 ? Number(map[k]) : fallback; });
  return out;
}
function getCeklistIuranData(token, tahun) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (auth.role === 'Security') return { success: false, message: 'Role Security tidak memiliki akses Rekap Iuran.' };
  // PERFORMA: seluruh KK dibangun sekali lalu di-cache; Warga hanya menerima barisnya sendiri.
  var all = dataCached_('ceklist_' + String(tahun), DATA_CACHE_TTL_, function() { return buildCeklistIuranAll_(tahun); });
  if (!all || !all.success) return all || { success: false, message: 'Gagal memuat rekap.' };
  if (auth.role === 'Warga') {
    var me = String(auth.id_warga || '');
    all.data = (all.data || []).filter(function(x) { return String(x.id_warga) === me; });
  }
  return all;
}
function buildCeklistIuranAll_(tahun) {
  var r = v2GetRekapIuranCore_(tahun, '');
  if (!r || !r.success) return r || { success: false, message: 'Gagal memuat rekap.' };
  var wsh = getAppSheet_('Warga'), wm = wsh ? getColumnMap_(wsh) : {}, wd = wsh ? wsh.getDataRange().getValues() : [];
  var hpById = {}, stayById = {};
  for (var wi = 1; wi < wd.length; wi++) {
    var wid = String(v2Cell_(wd[wi], wm, 'ID_WARGA', ''));
    if (wid) { hpById[wid] = sanitizePhone_(v2Cell_(wd[wi], wm, 'NO_HP', v2Cell_(wd[wi], wm, 'TELP', ''))); stayById[wid] = String(v2Cell_(wd[wi], wm, 'STATUS_TINGGAL', '') || ''); }
  }
  // Tarif dibaca sekali per respons, bukan satu kali per warga/per bulan.
  var tariffSettings = getIuranTariffSettings_(), keys = ['jan','feb','mar','apr','mei','jun','jul','agt','sep','okt','nov','des'];
  var data = (r.data || []).map(function(w) {
    var wid = String(w.id_warga), stay = stayById[wid] || w.status_tinggal || '';
    var o = { id_warga:w.id_warga, nama:w.nama, no_hp:hpById[wid]||'', no_rumah:w.no_rumah, blok_rumah:w.blok_rumah, tahun:String(tahun), id_ceklist:w.id_ceklist||'', status_tinggal:stay, tarif_bulanan:getIuranRatesForStatus_(stay,tahun,tariffSettings) };
    keys.forEach(function(k) { var cell=w[k]||{}; o[k]=!!cell.paid; o[k+'_pending']=!!cell.pending; o[k+'_status']=cell.status||'BELUM BAYAR'; o[k+'_id_trx_masuk']=cell.id_trx_masuk||''; o[k+'_tanggal_pembayaran']=cell.tanggal_pembayaran||''; o[k+'_bukti_pembayaran']=cell.bukti_pembayaran||''; o[k+'_nominal']=Number(cell.kredit||0); });
    return o;
  });
  return { success:true, data:data };
}

/**
 * Tulis status pending dan alokasi nominal per bulan mengikuti tarif secara berurutan.
 */
function ensureRekapMonthColumns_(sheet, map, monthKey) {
  var mon = String(monthKey || '').toUpperCase();
  ['', '_NOMINAL', '_TANGGAL_PEMBAYARAN', '_BUKTI_PEMBAYARAN', '_ID_TRX'].forEach(function(suffix) {
    var header = mon + suffix, key = header.toLowerCase();
    if (map[key] !== undefined) return;
    var col = sheet.getLastColumn() + 1;
    sheet.getRange(1, col).setValue(header);
    map[key] = col - 1;
    map[header.toUpperCase()] = col - 1;
  });
  return map;
}

function v2MarkRekapPending_(idWarga, bulan, tahun, idTrx, bukti, tglBayar, nominalTotal) {
  var bulanList = String(bulan || '').split(',').map(function(s) { return String(s).trim(); }).filter(Boolean);
  if (!bulanList.length) return;
  var sh = getAppSheet_('Rekap_Iuran');
  if (!sh) return;
  var m = getColumnMap_(sh);
  bulanList.forEach(function(b) {
    var mon = MONTH_ALIAS_[String(b).toUpperCase()] || String(b).toUpperCase().substring(0, 3);
    m = ensureRekapMonthColumns_(sh, m, mon);
  });

  var d = sh.getDataRange().getValues();
  var rowNo = -1;
  for (var i = 1; i < d.length; i++) {
    if (String(v2Cell_(d[i], m, 'ID_WARGA', '')) === String(idWarga) && String(v2Cell_(d[i], m, 'TAHUN', '')) === String(tahun)) { rowNo = i + 1; break; }
  }
  if (rowNo < 0) {
    var w = getAppSheet_('Warga'), wm = getColumnMap_(w), wd = w.getDataRange().getValues(), found = null;
    for (var j = 1; j < wd.length; j++) {
      if (String(v2Cell_(wd[j], wm, 'ID_WARGA', '')) === String(idWarga)) { found = wd[j]; break; }
    }
    if (!found) return;
    var newRow = new Array(sh.getLastColumn()).fill('');
    v2Set_(newRow, m, 'ID_WARGA', idWarga);
    v2Set_(newRow, m, 'NAMA_WARGA', v2Cell_(found, wm, 'NAMA', ''));
    v2Set_(newRow, m, 'BLOK_RUMAH', v2Cell_(found, wm, 'BLOK_RUMAH', ''));
    v2Set_(newRow, m, 'NO_RUMAH', v2Cell_(found, wm, 'NO_RUMAH', ''));
    v2Set_(newRow, m, 'TAHUN', tahun);
    sh.appendRow(newRow);
    rowNo = sh.getLastRow();
  }

  var tglValue = tglBayar ? new Date(tglBayar) : new Date();
  // Alokasi berurutan mengikuti tarif masing-masing bulan/status tinggal.
  var nominalPerBulan = allocateIuranNominal_(idWarga, tahun, bulanList, nominalTotal);

  bulanList.forEach(function(bulanSatu) {
    var mon = MONTH_ALIAS_[String(bulanSatu).toUpperCase()] || String(bulanSatu).toUpperCase().substring(0, 3);
    var monKey = mon.toLowerCase();
    var colStatus = m[monKey];
    if (colStatus === undefined) return;
    sh.getRange(rowNo, colStatus + 1).setValue('MENUNGGU');
    var colId = m[monKey + '_id_trx_masuk'];
    if (colId !== undefined && idTrx) sh.getRange(rowNo, colId + 1).setValue(idTrx);
    var colBukti = m[monKey + '_bukti_pembayaran'];
    if (colBukti !== undefined && bukti) sh.getRange(rowNo, colBukti + 1).setValue(bukti);
    var colTgl = m[monKey + '_tanggal_pembayaran'];
    if (colTgl !== undefined) sh.getRange(rowNo, colTgl + 1).setValue(tglValue);
    var colNominal = m[monKey + '_nominal'];
    if (colNominal !== undefined && nominalPerBulan[bulanSatu]) {
      sh.getRange(rowNo, colNominal + 1).setValue(nominalPerBulan[bulanSatu]);
    }
  });
}

/**
 * FIX v2.7: Tulis prefix per bulan + nominal.
 */
// Cari baris Rekap_Iuran (id_warga + tahun) dengan membaca hanya kolom yang diperlukan.
function rekapFindRow_(sh, m, wid, yr) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var ci = m['id_warga'], ct = m['tahun'];
  if (ci === undefined || ct === undefined) return -1;
  var lo = Math.min(ci, ct), hi = Math.max(ci, ct);
  var vals = sh.getRange(2, lo + 1, last - 1, hi - lo + 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][ci - lo]) === wid && String(vals[i][ct - lo]) === yr) return i + 2;
  }
  return -1;
}

function v2UpdateRekapAfterApprove_(trxRow, trxMap) {
  var sh = getAppSheet_('Rekap_Iuran');
  if (!sh) return;
  var wid = String(trxRow[trxMap['id_warga']] || '');
  var yr = String(trxRow[trxMap['tahun_iuran']] || '');
  var mon = String(trxRow[trxMap['bulan_iuran']] || '').toUpperCase();
  if (!wid || !yr || !mon) return;
  mon = MONTH_ALIAS_[mon] || mon.substring(0, 3);
  var m = ensureRekapMonthColumns_(sh, getColumnMap_(sh), mon);
  var monthIndex = m[mon.toLowerCase()];
  if (monthIndex === undefined) return;

  var rowNo = rekapFindRow_(sh, m, wid, yr);
  if (rowNo < 0) {
    var w = getAppSheet_('Warga'), wm = getColumnMap_(w), wd = w.getDataRange().getValues(), found = null;
    for (var j = 1; j < wd.length; j++) {
      if (String(wd[j][wm['id_warga']]) === wid) { found = wd[j]; break; }
    }
    if (!found) return;
    var newRow = new Array(sh.getLastColumn()).fill('');
    v2Set_(newRow, m, 'ID_WARGA', wid);
    v2Set_(newRow, m, 'NAMA_WARGA', found[wm['nama']]);
    v2Set_(newRow, m, 'BLOK_RUMAH', found[wm['blok_rumah']]);
    v2Set_(newRow, m, 'NO_RUMAH', found[wm['no_rumah']]);
    v2Set_(newRow, m, 'TAHUN', yr);
    sh.appendRow(newRow);
    rowNo = sh.getLastRow();
  }
  var cells = [{ c: monthIndex, v: 'LUNAS' }];
  var colId = m[mon.toLowerCase() + '_id_trx_masuk'];
  if (colId !== undefined) cells.push({ c: colId, v: String(trxRow[trxMap['id_trx_masuk']] || '') });
  var colBukti = m[mon.toLowerCase() + '_bukti_pembayaran'];
  if (colBukti !== undefined) cells.push({ c: colBukti, v: String(trxRow[trxMap['bukti_pembayaran']] || '') });
  var colTgl = m[mon.toLowerCase() + '_tanggal_pembayaran'];
  if (colTgl !== undefined) cells.push({ c: colTgl, v: trxRow[trxMap['tanggal']] ? new Date(trxRow[trxMap['tanggal']]) : new Date() });
  // FIX: Tulis nominal
  var colNominal = m[mon.toLowerCase() + '_nominal'];
  if (colNominal !== undefined) cells.push({ c: colNominal, v: Number(trxRow[trxMap['kredit']] || 0) });
  sheetWriteRowCells_(sh, rowNo, cells);
}

function submitIuranPayment(token, form) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (auth.role === 'Security') return { success: false, message: 'Role Security tidak memiliki akses pembayaran iuran.' };
  try {
    form = form || {};
    var idWarga = auth.role === 'Warga' ? String(auth.id_warga || '') : String(form.id_warga || '');
    if (!idWarga) throw new Error('Akun belum terhubung ke ID warga.');
    var nominal = Number(String(form.kredit || form.nominal || '').replace(/[^0-9]/g, ''));
    var bulan = String(form.bulan_iuran || '').trim();
    var tahun = String(form.tahun_iuran || '').trim();
    if (!bulan || !tahun || nominal <= 0) throw new Error('Bulan, tahun, dan nominal pembayaran wajib diisi.');
    if (!/^\d{4}$/.test(tahun) || Number(tahun) < 2000 || Number(tahun) > 2100) throw new Error('Tahun iuran tidak valid.');
    
    // FIX: Wajib bukti
    if (!form.bukti_pembayaran) throw new Error('Bukti pembayaran wajib diunggah.');

    var sh = getAppSheet_('Iuran'), wsh = getAppSheet_('Warga');
    if (!sh || !wsh) throw new Error('Sheet KAS_MASUK atau DATA_WARGA tidak ditemukan.');
    var m = getColumnMap_(sh), wm = getColumnMap_(wsh), wd = wsh.getDataRange().getValues();
    var warga = null;
    for (var i = 1; i < wd.length; i++) {
      if (String(v2Cell_(wd[i], wm, 'ID_WARGA', '')) === idWarga) { warga = wd[i]; break; }
    }
    if (!warga) throw new Error('Data warga tidak ditemukan.');
    var data = sh.getDataRange().getValues();
    for (var j = 1; j < data.length; j++) {
      if (String(v2Cell_(data[j], m, 'ID_WARGA', '')) !== idWarga) continue;
      if (String(v2Cell_(data[j], m, 'TAHUN_IURAN', '')) !== tahun) continue;
      var existingMonths = String(v2Cell_(data[j], m, 'BULAN_IURAN', '') || '').split(',').map(function(x){return String(x).trim().toUpperCase();});
      var selectedMonthKey = MONTH_ALIAS_[bulan.toUpperCase()] || bulan.toUpperCase().substring(0,3);
      var hasSelectedMonth = existingMonths.some(function(x){return (MONTH_ALIAS_[x] || x.substring(0,3)) === selectedMonthKey;});
      if (!hasSelectedMonth) continue;
      var st = String(v2Cell_(data[j], m, 'STATUS_PEMBAYARAN', '') || '').toUpperCase();
      if (st !== 'DITOLAK' && st !== 'REJECTED') throw new Error('Pembayaran bulan tersebut sudah tercatat atau menunggu verifikasi.');
    }
    var row = new Array(sh.getLastColumn()).fill('');
    var id = 'KM-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    var tglBayar = v2NormalizePaymentDate_(form.tanggal);
    var vals = {
      ID_TRX_MASUK: id,
      USERNAME: auth.username,
      ID_WARGA: idWarga,
      NAMA_WARGA: v2Cell_(warga, wm, 'NAMA', ''),
      STATUS_TINGGAL: v2Cell_(warga, wm, 'STATUS_TINGGAL', ''),
      TANGGAL: tglBayar,
      KATEGORI: 'IPL',
      BLOK_RUMAH: v2Cell_(warga, wm, 'BLOK_RUMAH', ''),
      NO_RUMAH: v2Cell_(warga, wm, 'NO_RUMAH', ''),
      BULAN_IURAN: bulan,
      TAHUN_IURAN: tahun,
      KETERANGAN: form.keterangan || ('Pembayaran iuran ' + bulan + ' ' + tahun),
      METODE_PEMBAYARAN: form.metode_pembayaran || 'Transfer',
      KREDIT: nominal,
      CODE: (getMappingKodeTransaksi_('Pemasukan') || {}).IPL || '',
      BUKTI_PEMBAYARAN: form.bukti_pembayaran,
      STATUS_PEMBAYARAN: 'MENUNGGU VERIFIKASI',
      VERIFIKASI_ADMIN: ''
    };
    Object.keys(vals).forEach(function(k) { v2Set_(row, m, k, vals[k]); });
    sh.appendRow(row);
    rebuildAllCashBalances_(cashPhysicalNames_('BULANAN', vals.METODE_PEMBAYARAN));
    
    // FIX: Kirim tglBayar ke v2MarkRekapPending_
    try { v2MarkRekapPending_(idWarga, bulan, tahun, id, vals.BUKTI_PEMBAYARAN, tglBayar, nominal); } catch (eRekap) { Logger.log('Rekap pending error: ' + eRekap.message); }
    
    logAction_(auth.username, 'SUBMIT_IURAN_PAYMENT', 'Pembayaran ' + bulan + ' ' + tahun + ' menunggu verifikasi');

    // [v2.7] Notif ke Bendahara/Admin: ada pembayaran menunggu verifikasi
    try {
      notifCreate_({ targetRole: 'Bendahara', judul: 'Pembayaran Menunggu Verifikasi', pesan: 'Warga ' + v2Cell_(warga, wm, 'NAMA', '') + ' bayar ' + bulan + ' ' + tahun + ' sebesar Rp ' + nominal.toLocaleString('id-ID') + '.', linkPage: 'verifikasi-pembayaran', refType: 'PEMBAYARAN', refId: id });
      notifCreate_({ targetRole: 'Admin', judul: 'Pembayaran Menunggu Verifikasi', pesan: 'Warga ' + v2Cell_(warga, wm, 'NAMA', '') + ' bayar ' + bulan + ' ' + tahun + ' sebesar Rp ' + nominal.toLocaleString('id-ID') + '.', linkPage: 'verifikasi-pembayaran', refType: 'PEMBAYARAN', refId: id });
    } catch (eNotif) { Logger.log('Notif iuran error: ' + eNotif.message); }

    return { success: true, id_trx_masuk: id, status_pembayaran: 'MENUNGGU VERIFIKASI' };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  }
}

/** Tarif iuran sesuai tahun, bulan, dan status tinggal warga. */
function getIuranTariffMap_(idWarga, tahun) {
  var wsh = getAppSheet_('Warga'), wm = wsh ? getColumnMap_(wsh) : {}, wd = wsh ? wsh.getDataRange().getValues() : [], status = '', found = false;
  for (var i = 1; i < wd.length; i++) if (String(v2Cell_(wd[i], wm, 'ID_WARGA', '')) === String(idWarga)) { status = String(v2Cell_(wd[i], wm, 'STATUS_TINGGAL', '') || ''); found = true; break; }
  if (!found) throw new Error('Data warga tidak ditemukan.');
  var tipe = status.toUpperCase().indexOf('TIDAK') >= 0 ? 'tidak_menetap' : 'menetap';
  return { rates:getIuranRatesForStatus_(status,tahun,getIuranTariffSettings_()), status_tinggal:status, tipe:tipe };
}

function allocateIuranNominal_(idWarga, tahun, bulanList, nominalTotal) {
  var cfg = getIuranTariffMap_(idWarga, tahun), aliases = {JANUARI:'jan',FEBRUARI:'feb',MARET:'mar',APRIL:'apr',MEI:'mei',JUNI:'jun',JULI:'jul',AGUSTUS:'agt',SEPTEMBER:'sep',OKTOBER:'okt',NOVEMBER:'nov',DESEMBER:'des'};
  var left = Math.max(0, Number(nominalTotal) || 0), out = {};
  (bulanList || []).forEach(function(b, idx) {
    var raw = String(b || '').toUpperCase(), key = MONTH_ALIAS_[raw] ? MONTH_ALIAS_[raw].toLowerCase() : (aliases[raw] || raw.substring(0,3).toLowerCase());
    var tarif = Number(cfg.rates[key] || 0), alloc = Math.min(left, tarif);
    if (idx === bulanList.length - 1 && left > tarif) alloc = left;
    out[b] = alloc; left -= alloc;
  });
  if (left > 0 && bulanList.length) out[bulanList[bulanList.length - 1]] += left;
  return out;
}

function getIuranPaymentQuote(token, idWarga, tahun) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  try {
    var target = auth.role === 'Warga' ? String(auth.id_warga || '') : String(idWarga || '');
    if (!target) throw new Error('ID warga belum terhubung.');
    var cfg = getIuranTariffMap_(target, tahun || new Date().getFullYear());
    var availability = getMultiMonthAvailability(token, target, tahun || new Date().getFullYear());
    if (!availability || !availability.success) throw new Error(availability && availability.message || 'Gagal memeriksa status bulan.');
    var months = {};
    Object.keys(cfg.rates).forEach(function(k) { months[k] = { tarif: cfg.rates[k], available: availability.months[k].available, status: availability.months[k].status }; });
    return { success: true, id_warga: target, tahun: String(tahun), status_tinggal: cfg.status_tinggal, months: months };
  } catch(e) { return { success: false, message: e.message || String(e) }; }
}

function getMultiMonthAvailability(token, idWarga, tahun) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  var targetId = auth.role === 'Warga' ? String(auth.id_warga || '') : String(idWarga || '');
  if (!targetId) return { success: false, message: 'ID warga belum dipilih.' };
  tahun = String(tahun || new Date().getFullYear());
  var keys = ['jan', 'feb', 'mar', 'apr', 'mei', 'jun', 'jul', 'agt', 'sep', 'okt', 'nov', 'des'];
  var result = {};
  keys.forEach(function(k) { result[k] = { available: true, status: 'BELUM BAYAR' }; });
  try {
    // v2GetRekapIuran sudah membaca REKAP_IURAN + Warga + Iuran satu kali dan
    // menyilangkan transaksi pending/terverifikasi yang belum tersinkron ke rekap.
    // Tidak perlu memanggil getCeklistIuranData (yang membaca Warga ulang) lalu
    // membaca sheet Iuran untuk cross-check kedua kalinya.
    var rekap = v2GetRekapIuran(token, tahun);
    if (!rekap || !rekap.success) throw new Error((rekap && rekap.message) || 'Gagal membaca status iuran.');
    var wargaRow = (rekap.data || []).filter(function(x) { return String(x.id_warga) === targetId; })[0];
    if (wargaRow) {
      keys.forEach(function(k) {
        var month = wargaRow[k] || {};
        if (month.paid || String(month.status || '').toUpperCase() === 'LUNAS') {
          result[k] = { available: false, status: 'LUNAS' };
        } else if (month.pending || String(month.status || '').toUpperCase() === 'MENUNGGU') {
          result[k] = { available: false, status: 'MENUNGGU VERIFIKASI' };
        }
      });
    } else {
      // Admin/Staff dapat memilih warga yang bukan kepala keluarga; untuk ID yang
      // tidak muncul pada rekap kepala keluarga, periksa transaksi langsung.
      var sh = getAppSheet_('Iuran'), m = getColumnMap_(sh), rows = sh.getDataRange().getValues();
      for (var i = 1; i < rows.length; i++) {
        if (String(v2Cell_(rows[i], m, 'ID_WARGA', '')) !== targetId ||
            String(v2Cell_(rows[i], m, 'TAHUN_IURAN', '')) !== tahun) continue;
        var status = String(v2Cell_(rows[i], m, 'STATUS_PEMBAYARAN', '') || '').toUpperCase();
        if (status === 'DITOLAK' || status === 'REJECTED') continue;
        String(v2Cell_(rows[i], m, 'BULAN_IURAN', '') || '').split(',').forEach(function(part) {
          var raw = String(part || '').trim().toUpperCase();
          var key = MONTH_ALIAS_[raw] ? MONTH_ALIAS_[raw].toLowerCase() : raw.substring(0, 3).toLowerCase();
          if (result[key]) result[key] = { available: false, status: status.indexOf('MENUNGGU') >= 0 ? 'MENUNGGU VERIFIKASI' : 'LUNAS' };
        });
      }
    }
    return { success: true, months: result };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  }
}

function submitMultiMonthPayment(token, form) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (auth.role === 'Security') return { success: false, message: 'Role Security tidak memiliki akses pembayaran iuran.' };
  form = form || {};
  try {
    var idWarga = (auth.role === 'Warga') ? String(auth.id_warga || '') : String(form.id_warga || '');
    if (!idWarga) throw new Error('Akun belum terhubung ke ID warga / ID warga tidak diisi.');
    var nominalTotal = Number(String(form.kredit || form.nominal || '').replace(/[^0-9]/g, ''));
    if (!(nominalTotal > 0)) throw new Error('Nominal total wajib diisi (>0).');
    var tahun = String(form.tahun_iuran || '').trim();
    if (!tahun) throw new Error('Tahun wajib diisi.');
    if (!/^\d{4}$/.test(tahun) || Number(tahun) < 2000 || Number(tahun) > 2100) throw new Error('Tahun iuran tidak valid.');
    var bulanList = form.bulan_list || [];
    if (typeof bulanList === 'string') {
      try { bulanList = JSON.parse(bulanList); } catch (e) { bulanList = String(bulanList).split(','); }
    }
    if (!Array.isArray(bulanList) || !bulanList.length) throw new Error('Pilih minimal 1 bulan.');
    bulanList = bulanList.map(function(x){return String(x||'').trim();}).filter(function(x,i,a){return x && a.indexOf(x)===i;});
    var availability = getMultiMonthAvailability(token, idWarga, tahun);
    if (!availability || !availability.success) throw new Error((availability && availability.message) || 'Gagal memeriksa status pembayaran bulan.');
    bulanList.forEach(function(bln){var key=(MONTH_ALIAS_[bln.toUpperCase()]||bln.toUpperCase().substring(0,3)).toLowerCase();var state=availability.months && availability.months[key];if(state && !state.available)throw new Error('Bulan '+bln+' tidak dapat dipilih karena statusnya '+state.status+'.');});
    
    // FIX: Wajib bukti
    if (!form.bukti_pembayaran) throw new Error('Bukti pembayaran wajib diunggah.');

    var wsh = getAppSheet_('Warga');
    var wm = getColumnMap_(wsh), wd = wsh.getDataRange().getValues();
    var warga = null;
    for (var i = 1; i < wd.length; i++) {
      if (String(v2Cell_(wd[i], wm, 'ID_WARGA', '')) === idWarga) { warga = wd[i]; break; }
    }
    if (!warga) throw new Error('Data warga tidak ditemukan.');

    var sh = getAppSheet_('Iuran'), m = getColumnMap_(sh);
    var allTrx = sh.getDataRange().getValues();
    for (var k = 0; k < bulanList.length; k++) {
      var bln = String(bulanList[k]).trim();
      for (var j = 1; j < allTrx.length; j++) {
        if (String(v2Cell_(allTrx[j], m, 'ID_WARGA', '')) !== idWarga) continue;
        if (String(v2Cell_(allTrx[j], m, 'TAHUN_IURAN', '')) !== tahun) continue;
        var existingMonths = String(v2Cell_(allTrx[j], m, 'BULAN_IURAN', '') || '').split(',').map(function(x){return String(x).trim().toUpperCase();});
        var selectedKey = (MONTH_ALIAS_[bln.toUpperCase()] || bln.toUpperCase().substring(0,3));
        var hasMonth = existingMonths.some(function(x){return (MONTH_ALIAS_[x] || x.substring(0,3)) === selectedKey;});
        if (!hasMonth) continue;
        var st = String(v2Cell_(allTrx[j], m, 'STATUS_PEMBAYARAN', '') || '').toUpperCase();
        if (st !== 'DITOLAK' && st !== 'REJECTED') throw new Error('Bulan ' + bln + ' sudah tercatat / menunggu verifikasi.');
      }
    }

    var lock = LockService.getScriptLock();
    try {
      lock.waitLock(15000);
      var newRow = new Array(sh.getLastColumn()).fill('');
      var trxId = 'KM-' + Utilities.getUuid().slice(0, 8).toUpperCase();
      var codeMap = getMappingKodeTransaksi_('Pemasukan');
      var tglBayar = v2NormalizePaymentDate_(form.tanggal);
      var vals = {
        ID_TRX_MASUK: trxId,
        USERNAME: auth.username,
        ID_WARGA: idWarga,
        NAMA_WARGA: v2Cell_(warga, wm, 'NAMA', ''),
        STATUS_TINGGAL: v2Cell_(warga, wm, 'STATUS_TINGGAL', ''),
        TANGGAL: tglBayar,
        KATEGORI: 'IPL',
        BLOK_RUMAH: v2Cell_(warga, wm, 'BLOK_RUMAH', ''),
        NO_RUMAH: v2Cell_(warga, wm, 'NO_RUMAH', ''),
        BULAN_IURAN: bulanList.join(', '),
        TAHUN_IURAN: tahun,
        KETERANGAN: (form.keterangan || '') + ' [Bayar Sekaligus: ' + bulanList.join(', ') + ']',
        METODE_PEMBAYARAN: form.metode_pembayaran || 'Transfer',
        KREDIT: nominalTotal,
        CODE: (codeMap.IPL || ''),
        BUKTI_PEMBAYARAN: form.bukti_pembayaran,
        STATUS_PEMBAYARAN: 'MENUNGGU VERIFIKASI',
        VERIFIKASI_ADMIN: ''
      };
      Object.keys(vals).forEach(function(kk) { v2Set_(newRow, m, kk, vals[kk]); });
      sh.appendRow(newRow);
      rebuildAllCashBalances_(cashPhysicalNames_('BULANAN', vals.METODE_PEMBAYARAN));

      try {
        v2MarkRekapPending_(idWarga, bulanList.join(', '), tahun, trxId, vals.BUKTI_PEMBAYARAN, tglBayar, nominalTotal);
      } catch (eRekap) {
        Logger.log('Rekap pending multi error: ' + eRekap.message);
      }

      logAction_(auth.username, 'SUBMIT_MULTI_PAYMENT', trxId + ' | bulan: ' + bulanList.join(', ') + ' | total: ' + nominalTotal);

      // [v2.7] Notif ke Bendahara/Admin
      try {
        var namaWMulti = v2Cell_(warga, wm, 'NAMA', '');
        notifCreate_({ targetRole: 'Bendahara', judul: 'Pembayaran Multi-Bulan Menunggu Verifikasi', pesan: namaWMulti + ' bayar ' + bulanList.length + ' bulan (' + bulanList.join(', ') + ') total Rp ' + nominalTotal.toLocaleString('id-ID') + '.', linkPage: 'verifikasi-pembayaran', refType: 'PEMBAYARAN', refId: trxId });
        notifCreate_({ targetRole: 'Admin', judul: 'Pembayaran Multi-Bulan Menunggu Verifikasi', pesan: namaWMulti + ' bayar ' + bulanList.length + ' bulan (' + bulanList.join(', ') + ') total Rp ' + nominalTotal.toLocaleString('id-ID') + '.', linkPage: 'verifikasi-pembayaran', refType: 'PEMBAYARAN', refId: trxId });
      } catch (eNotif) { Logger.log('Notif multi error: ' + eNotif.message); }

      return { success: true, id_trx_masuk: trxId, status_pembayaran: 'MENUNGGU VERIFIKASI', nominal_total: nominalTotal, bulan_list: bulanList };

    } finally {
      lock.releaseLock();
    }
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  }
}

/**
 * Alokasi nominal multi-bulan mengikuti tarif per bulan secara berurutan.
 */
function v2UpdateRekapAfterApproveMulti_(trxRow, trxMap) {
  var wid = String(trxRow[trxMap['id_warga']] || '');
  var yr = String(trxRow[trxMap['tahun_iuran']] || '');
  var bulanRaw = String(trxRow[trxMap['bulan_iuran']] || '');
  var totalNominal = Number(trxRow[trxMap['kredit']] || 0);
  var idTrx = String(trxRow[trxMap['id_trx_masuk']] || '');
  var bukti = String(trxRow[trxMap['bukti_pembayaran']] || '');
  var tglBayar = trxRow[trxMap['tanggal']] ? new Date(trxRow[trxMap['tanggal']]) : new Date();

  if (!wid || !yr || !bulanRaw) return;

  var bulanList = bulanRaw.split(',').map(function(s) { return String(s).trim(); }).filter(Boolean);
  if (!bulanList.length) return;

  var sh = getAppSheet_('Rekap_Iuran');
  if (!sh) return;
  var m = getColumnMap_(sh);
  bulanList.forEach(function(b) {
    var mon = MONTH_ALIAS_[String(b).toUpperCase()] || String(b).toUpperCase().substring(0, 3);
    m = ensureRekapMonthColumns_(sh, m, mon);
  });
  var rowNo = rekapFindRow_(sh, m, wid, yr);
  if (rowNo < 0) {
    var w = getAppSheet_('Warga'), wm = getColumnMap_(w), wd = w.getDataRange().getValues(), found = null;
    for (var j = 1; j < wd.length; j++) {
      if (String(v2Cell_(wd[j], wm, 'ID_WARGA', '')) === wid) { found = wd[j]; break; }
    }
    if (!found) return;
    var newRow = new Array(sh.getLastColumn()).fill('');
    v2Set_(newRow, m, 'ID_WARGA', wid);
    v2Set_(newRow, m, 'NAMA_WARGA', v2Cell_(found, wm, 'NAMA', ''));
    v2Set_(newRow, m, 'BLOK_RUMAH', v2Cell_(found, wm, 'BLOK_RUMAH', ''));
    v2Set_(newRow, m, 'NO_RUMAH', v2Cell_(found, wm, 'NO_RUMAH', ''));
    v2Set_(newRow, m, 'TAHUN', yr);
    sh.appendRow(newRow);
    rowNo = sh.getLastRow();
  }

  // Alokasi nominal persis mengikuti tarif per bulan secara berurutan.
  var nominalPerBulan = allocateIuranNominal_(wid, yr, bulanList, totalNominal);

  var cellsMulti = [];
  bulanList.forEach(function(bulanSatu, idx) {
    var mon = MONTH_ALIAS_[String(bulanSatu).toUpperCase()] || String(bulanSatu).toUpperCase().substring(0, 3);
    var monKey = mon.toLowerCase();
    var colStatus = m[monKey];
    if (colStatus === undefined) return;
    cellsMulti.push({ c: colStatus, v: 'LUNAS' });
    var colId = m[monKey + '_id_trx_masuk'];
    if (colId !== undefined && idTrx) cellsMulti.push({ c: colId, v: idTrx });
    var colBukti = m[monKey + '_bukti_pembayaran'];
    if (colBukti !== undefined && bukti) cellsMulti.push({ c: colBukti, v: bukti });
    var colTgl = m[monKey + '_tanggal_pembayaran'];
    if (colTgl !== undefined) cellsMulti.push({ c: colTgl, v: tglBayar });
    // FIX: Tulis nominal
    var colNominal = m[monKey + '_nominal'];
    if (colNominal !== undefined) cellsMulti.push({ c: colNominal, v: nominalPerBulan[bulanSatu] || 0 });
  });
  sheetWriteRowCells_(sh, rowNo, cellsMulti);
}

// ===== PART 2 SELESAI =====

// ============================================================================
// Code.gs — MANAJEMEN RT V2.6 (FINAL FIX)
// Part 3/4: Aset, Users, Layanan Warga, Pemeliharaan, Agenda, Pengumuman
// ============================================================================
// Perubahan dari V2.5:
// - Hapus referensi PEMINJAMAN_ASET di recalculateAsetStock_ (aset selalu tersedia)
// - updateSuratStatus: tambah KETERANGAN, ESTIMASI_PENGERJAAN, TANGGAL_PENYELESAIAN
// - updatePengaduanLayananStatus: tambah KETERANGAN, ESTIMASI_PENGERJAAN, TANGGAL_PENYELESAIAN
// - Tambah confirmAgendaAttendance & getAgendaAttendance (fitur konfirmasi hadir)
// ============================================================================

// ==================== MODUL ASET ====================

function getAsetData(token) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  var sh = getAppSheet_('Aset');
  if (!sh) return { success: true, data: [] };
  var d = sh.getDataRange().getValues(), m = getColumnMap_(sh), out = [];
  for (var i = 1; i < d.length; i++) {
    if (!v2Cell_(d[i], m, 'ID_ASET', '')) continue;
    out.push({
      id_aset: v2Cell_(d[i], m, 'ID_ASET', ''),
      nama_barang: v2Cell_(d[i], m, 'NAMA_BARANG', ''),
      kategori: v2Cell_(d[i], m, 'KATEGORI', ''),
      jumlah_total: Number(v2Cell_(d[i], m, 'JUMLAH_TOTAL', 0) || 0),
      jumlah_tersedia: Number(v2Cell_(d[i], m, 'JUMLAH_TERSEDIA', 0) || 0),
      kondisi_fisik: v2Cell_(d[i], m, 'KONDISI_FISIK', 'Baik'),
      keterangan_lokasi: v2Cell_(d[i], m, 'KETERANGAN_LOKASI', ''),
      foto: v2Cell_(d[i], m, 'FOTO', ''),
      petugas: v2Cell_(d[i], m, 'PETUGAS', ''),
      created_at: safeDateFormat_(v2Cell_(d[i], m, 'CREATED_AT', ''))
    });
  }
  return { success: true, data: out };
}

function saveAset(token, form) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;

  form.nama_barang = sanitizeInput_(form.nama_barang, 100);
  form.kategori = sanitizeInput_(form.kategori, 50);
  form.jumlah_total = parseInt(form.jumlah_total || 0, 10);
  form.jumlah_tersedia = parseInt(form.jumlah_tersedia || 0, 10);
  form.kondisi_fisik = sanitizeInput_(form.kondisi_fisik, 30);
  form.keterangan_lokasi = sanitizeInput_(form.keterangan_lokasi, 500);
  form.foto = sanitizeInput_(form.foto, 1000);

  if (!form.nama_barang) return { success: false, message: 'Nama Barang wajib diisi.' };
  if (form.jumlah_tersedia > form.jumlah_total) return { success: false, message: 'Jumlah tersedia tidak boleh melebihi total.' };

  var sheet = getAppSheet_('Aset');
  if (!sheet) return { success: false, message: 'Database Aset tidak ditemukan.' };

  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var map = auditEnsureHeaders_(sheet, ['id_aset', 'nama_barang', 'kategori', 'jumlah_total', 'jumlah_tersedia', 'kondisi_fisik']);
    var required = ['id_aset', 'nama_barang', 'kategori', 'jumlah_total', 'jumlah_tersedia', 'kondisi_fisik'];
    var missing = required.filter(function(k) { return map[k] === undefined; });
    if (missing.length) return { success: false, message: 'Kolom sheet ASET belum lengkap: ' + missing.join(', ') };

    if (form.isEdit === true || form.isEdit === 'true') {
      var data = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][map['id_aset']]) === form.id_aset) {
          var rowNum = i + 1;
          sheet.getRange(rowNum, map['nama_barang'] + 1).setValue(form.nama_barang);
          sheet.getRange(rowNum, map['kategori'] + 1).setValue(form.kategori);
          sheet.getRange(rowNum, map['jumlah_total'] + 1).setValue(form.jumlah_total);
          sheet.getRange(rowNum, map['kondisi_fisik'] + 1).setValue(form.kondisi_fisik);
          sheet.getRange(rowNum, map['keterangan_lokasi'] + 1).setValue(form.keterangan_lokasi);
          if (form.foto) sheet.getRange(rowNum, map['foto'] + 1).setValue(form.foto);
          sheet.getRange(rowNum, map['petugas'] + 1).setValue(auth.username);
          logAction_(auth.username, 'UPDATE_ASET', 'Mengubah aset (' + form.id_aset + '): ' + form.nama_barang);
          return { success: true };
        }
      }
      return { success: false, message: 'Data aset tidak ditemukan.' };
    } else {
      var lastRow = sheet.getLastRow();
      var idNum = lastRow > 1 ? parseInt(String(sheet.getRange(lastRow, map['id_aset'] + 1).getValue()).replace('AST-', '')) + 1 : 1;
      if (isNaN(idNum)) idNum = lastRow;
      var newId = 'AST-' + ('000' + idNum).slice(-3);
      // Karena PEMINJAMAN_ASET dihapus, jumlah_tersedia = jumlah_total
      sheet.appendRow([newId, form.nama_barang, form.kategori, form.jumlah_total, form.jumlah_total, form.kondisi_fisik || 'Baik', form.keterangan_lokasi, form.foto || '', auth.username, new Date()]);
      logAction_(auth.username, 'CREATE_ASET', 'Mendaftarkan aset (' + newId + '): ' + form.nama_barang);
      return { success: true };
    }
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function deleteAset(token, id_aset) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var sheet = getAppSheet_('Aset');
  if (!sheet) return { success: false, message: 'Database Aset tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var data = sheet.getDataRange().getValues();
    var map = getColumnMap_(sheet);
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][map['id_aset']]) === id_aset) {
        var namaBarang = data[i][map['nama_barang']];
        sheet.deleteRow(i + 1);
        logAction_(auth.username, 'DELETE_ASET', 'Menghapus aset (' + id_aset + '): ' + namaBarang);
        return { success: true };
      }
    }
    return { success: false, message: 'Data aset tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

// ==================== MODUL USERS ====================

function getUsersData(token) { return v2GetUsers(token); }

function v2GetUsers(token) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  if (['Admin','Staff'].indexOf(auth.role) < 0) return { authorized:false, message:'Otoritas ditolak.' };
  var userSheet = getAppSheet_('Users');
  if (!userSheet) return { success: true, users: [], auditLogs: [] };
  ensureUserColumns_(userSheet);

  var rawUsers = userSheet.getDataRange().getValues();
  var mapU = getColumnMap_(userSheet);
  var userList = [];
  for (var i = 1; i < rawUsers.length; i++) {
    var uName = String(rawUsers[i][mapU['username']] || '').trim();
    if (!uName) continue;
    userList.push({
      username: uName,
      fullname: rawUsers[i][mapU['fullname']] || '',
      role: String(rawUsers[i][mapU['role']] || '').trim(),
      no_hp: mapU['no_hp'] !== undefined ? sanitizePhone_(rawUsers[i][mapU['no_hp']]) : '',
      email: mapU['email'] !== undefined ? (rawUsers[i][mapU['email']] || '') : '',
      id_warga: mapU['id_warga'] !== undefined ? (rawUsers[i][mapU['id_warga']] || '') : ''
    });
  }

  var auditLogs = [];
  var logSheet = getAppSheet_('AuditLog');
  var rawLogs = logSheet ? logSheet.getDataRange().getValues() : [];
  var mapL = logSheet ? getColumnMap_(logSheet) : {};
  var startIdx = Math.max(1, rawLogs.length - 100);
  for (var j = rawLogs.length - 1; j >= startIdx; j--) {
    auditLogs.push({
      timestamp: safeDateFormat_(rawLogs[j][mapL['timestamp']]),
      username: rawLogs[j][mapL['username']],
      action: rawLogs[j][mapL['action']],
      detail: rawLogs[j][mapL['detail']]
    });
  }
  return { success: true, users: userList, auditLogs: auditLogs };
}

function saveUser(token, form) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  if (['Admin','Staff'].indexOf(auth.role) < 0) return { success:false, message:'Hanya Admin dan Staff yang dapat membuat akun.' };
  if (auth.role === 'Staff' && ['Warga','Security'].indexOf(String((form || {}).role || '').trim()) < 0) return { success: false, message: 'Staff hanya boleh membuat akun Warga dan Security.' };
  form.fullname = sanitizeInput_(form.fullname, 100);
  form.username = sanitizeInput_(form.username, 50).toLowerCase();
  form.role = sanitizeInput_(form.role, 20);
  form.no_hp = sanitizePhone_(form.no_hp);
  form.email = sanitizeInput_(form.email || '', 100);
  form.id_warga = sanitizeInput_(form.id_warga || '', 50);
  form.id_security = sanitizeInput_(form.id_security || '', 50);

  if (!form.username || !form.password || !form.fullname) return { success: false, message: 'Data wajib lengkap.' };

  var autoInfo = { id_warga: '', id_security: '', warnings: [] };
  if (!form.id_warga && form.role === 'Warga') {
    var wm = _autoLinkByName_('Warga', 'ID_WARGA', form.fullname);
    form.id_warga = wm.id;
    if (wm.allIds.length > 1) autoInfo.warnings.push('Nama "' + form.fullname + '" cocok di ' + wm.allIds.length + ' data warga. Dipakai ID pertama: ' + wm.id + '. Semua ID: ' + wm.allIds.join(', '));
    else if (!wm.id) autoInfo.warnings.push('Nama "' + form.fullname + '" tidak ditemukan di DATA_WARGA. ID Warga kosong.');
  }
  if (!form.id_security && form.role === 'Security') {
    var sm = _autoLinkByName_('SecurityPetugas', 'ID_SECURITY', form.fullname);
    form.id_security = sm.id;
    if (sm.allIds.length > 1) autoInfo.warnings.push('Nama "' + form.fullname + '" cocok di ' + sm.allIds.length + ' data security. Dipakai ID pertama: ' + sm.id + '. Semua ID: ' + sm.allIds.join(', '));
    else if (!sm.id) autoInfo.warnings.push('Nama "' + form.fullname + '" tidak ditemukan di SECURITY_PETUGAS. ID Security kosong.');
  }

  var sheet = getAppSheet_('Users');
  if (!sheet) return { success: false, message: 'Sheet Users tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    ensureUserColumns_(sheet);
    var map = getColumnMap_(sheet);
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][map['username']]).toLowerCase().trim() === form.username) return { success: false, message: 'Username sudah digunakan.' };
    }
    var newRow = new Array(sheet.getLastColumn()).fill('');
    newRow[map['username']] = form.username;
    newRow[map['password']] = hashPassword_(form.password);
    newRow[map['fullname']] = form.fullname;
    newRow[map['role']] = form.role;
    if (map['no_hp'] !== undefined) newRow[map['no_hp']] = "'" + form.no_hp;
    if (map['email'] !== undefined) newRow[map['email']] = form.email;
    if (map['id_warga'] !== undefined) newRow[map['id_warga']] = form.id_warga;
    if (map['id_security'] !== undefined) newRow[map['id_security']] = form.id_security;
    sheet.appendRow(newRow);
    logAction_(auth.username, 'CREATE_USER', 'Mendaftarkan petugas: @' + form.username + ' (' + form.fullname + ')' + (autoInfo.warnings.length ? ' | WARNING: ' + autoInfo.warnings.join(' ; ') : ''));
    return { success: true, auto_info: autoInfo };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function deleteUser(token, targetUsername) {
  var auth = requireRole_(token, 'Admin');
  if (!auth.authorized) return auth;
  if (targetUsername === 'admin') return { success: false, message: 'Akun Super Admin terlindungi.' };
  var sheet = getAppSheet_('Users');
  if (!sheet) return { success: false, message: 'Sheet Users tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var data = sheet.getDataRange().getValues();
    var map = getColumnMap_(sheet);
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][map['username']]).toLowerCase().trim() === targetUsername.toLowerCase().trim()) {
        sheet.deleteRow(i + 1);
        logAction_(auth.username, 'DELETE_USER', 'Menghapus petugas: @' + targetUsername);
        return { success: true };
      }
    }
    return { success: false, message: 'Petugas tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function getMyAccount(token) {
  var session = validateSession_(token);
  if (!session.valid) return { success: false, sessionExpired: true, message: session.message };
  var sh = getAppSheet_('Users');
  if (!sh) return { success: false, message: 'Sheet DATA_USER tidak ditemukan.' };
  var m = getColumnMap_(sh), d = sh.getDataRange().getValues();
  for (var i = 1; i < d.length; i++) {
    if (String(v2Cell_(d[i], m, 'USERNAME', '')).toLowerCase() === String(session.username).toLowerCase()) {
      var acc = {
        username: v2Cell_(d[i], m, 'USERNAME', ''),
        fullname: v2Cell_(d[i], m, 'FULLNAME', ''),
        role: v2Cell_(d[i], m, 'ROLE', ''),
        email: v2Cell_(d[i], m, 'EMAIL', ''),
        no_hp: v2Cell_(d[i], m, 'NO_HP', v2Cell_(d[i], m, 'TELP', '')),
        id_warga: v2Cell_(d[i], m, 'ID_WARGA', ''),
        blok_rumah: '', no_rumah: '', nama_warga: '', no_hp_warga: ''
      };
      // Pengayaan dari DATA_WARGA (untuk autofill form surat/pengaduan)
      try {
        if (acc.id_warga) {
          var wsh = getAppSheet_('Warga');
          if (wsh) {
            var wd = wsh.getDataRange().getValues(), wm = getColumnMap_(wsh);
            for (var w = 1; w < wd.length; w++) {
              if (String(v2Cell_(wd[w], wm, 'ID_WARGA', '')) === String(acc.id_warga)) {
                acc.blok_rumah = String(v2Cell_(wd[w], wm, 'BLOK_RUMAH', '') || '');
                acc.no_rumah = String(v2Cell_(wd[w], wm, 'NO_RUMAH', '') || '');
                acc.nama_warga = String(v2Cell_(wd[w], wm, 'NAMA', '') || '');
                acc.no_hp_warga = sanitizePhone_(v2Cell_(wd[w], wm, 'NO_HP', v2Cell_(wd[w], wm, 'TELP', '')));
                break;
              }
            }
          }
        }
      } catch (eW) {}
      return { success: true, data: acc };
    }
  }
  return { success: false, message: 'Akun tidak ditemukan.' };
}

function updateMyAccount(token, form) {
  var session = validateSession_(token);
  if (!session.valid) return { success: false, sessionExpired: true, message: session.message };
  form = form || {};
  var sh = getAppSheet_('Users');
  if (!sh) return { success: false, message: 'Sheet DATA_USER tidak ditemukan.' };
  var m = getColumnMap_(sh), d = sh.getDataRange().getValues();
  for (var i = 1; i < d.length; i++) {
    if (String(v2Cell_(d[i], m, 'USERNAME', '')).toLowerCase() === String(session.username).toLowerCase()) {
      var row = i + 1;
      if (form.password) {
        var _stored = String(d[i][m['password']] || '').trim();
        if (m['password'] === undefined || !form.old_password || hashPassword_(String(form.old_password).trim()) !== _stored) {
          return { success: false, wrongOldPassword: true, message: 'Password lama salah.' };
        }
      }
      if (form.password && String(form.password).length < 6) return { success: false, message: 'Password minimal 6 karakter.' };
      var fullname = sanitizeInput_(form.fullname || v2Cell_(d[i], m, 'FULLNAME', ''), 100);
      if (!fullname) return { success: false, message: 'Nama wajib diisi.' };
      var role = String(v2Cell_(d[i], m, 'ROLE', '') || '');
      if (m['fullname'] === undefined) return { success: false, message: 'Kolom nama pada DATA_USER tidak ditemukan.' };
      var idWarga = String(v2Cell_(d[i], m, 'ID_WARGA', '') || '').trim();
      var wargaSheet = null, wargaRow = -1, wargaMap = {};
      if (role.toLowerCase() === 'warga') {
        wargaSheet = getAppSheet_('Warga');
        if (!idWarga || !wargaSheet) return { success: false, message: 'Akun Warga belum terhubung dengan Data Warga. Hubungi Admin.' };
        wargaMap = getColumnMap_(wargaSheet);
        var wargaData = wargaSheet.getDataRange().getValues();
        for (var wi = 1; wi < wargaData.length; wi++) {
          if (String(v2Cell_(wargaData[wi], wargaMap, 'ID_WARGA', '')).trim() === idWarga) { wargaRow = wi + 1; break; }
        }
        if (wargaRow < 0) return { success: false, message: 'Data warga yang terhubung dengan akun ini tidak ditemukan.' };
        if (wargaMap['nama'] === undefined) return { success: false, message: 'Kolom nama pada Data Warga tidak ditemukan.' };
      }
      if (m['fullname'] !== undefined) sh.getRange(row, m['fullname'] + 1).setValue(fullname);
      if (role.toLowerCase() === 'warga') wargaSheet.getRange(wargaRow, wargaMap['nama'] + 1).setValue(fullname);
      var email = sanitizeInput_(form.email || '', 100);
      var phone = sanitizePhone_(form.no_hp || '');
      if (m['email'] !== undefined) sh.getRange(row, m['email'] + 1).setValue(email);
      var hp = m['no_hp'] !== undefined ? m['no_hp'] : m['telp'];
      if (hp !== undefined) sh.getRange(row, hp + 1).setNumberFormat('@').setValue(phone);
      // Untuk akun Warga, nomor HP pada profil akun dan Data Warga harus selalu sinkron.
      if (role.toLowerCase() === 'warga') {
        var wargaHpCol = wargaMap['no_hp'] !== undefined ? wargaMap['no_hp'] : wargaMap['telp'];
        if (wargaHpCol !== undefined) wargaSheet.getRange(wargaRow, wargaHpCol + 1).setNumberFormat('@').setValue(phone);
      }
      if (form.password) {
        if (String(form.password).length < 6) return { success: false, message: 'Password minimal 6 karakter.' };
        if (m['password'] === undefined) return { success: false, message: 'Kolom password tidak ditemukan.' };
        var storedHash = String(d[i][m['password']] || '').trim();
        if (!form.old_password || hashPassword_(String(form.old_password).trim()) !== storedHash) {
          return { success: false, wrongOldPassword: true, message: 'Password lama salah.' };
        }
        sh.getRange(row, m['password'] + 1).setValue(hashPassword_(String(form.password)));
      }
      logAction_(session.username, 'UPDATE_PROFILE', 'Memperbarui pengaturan akun');
      return { success: true, data: { username: session.username, fullname: fullname, email: email, no_hp: phone } };
    }
  }
  return { success: false, message: 'Akun tidak ditemukan.' };
}

// ==================== MODUL LAYANAN WARGA ====================

function submitPublicSurat(form) {
  form.nik_no_rumah = sanitizeInput_(form.nik_no_rumah, 100);
  form.nama_pemohon = sanitizeInput_(form.nama_pemohon, 100);
  form.no_wa = sanitizeInput_(form.no_wa, 20);
  form.jenis_layanan = sanitizeInput_(form.jenis_layanan, 50);
  form.detail_permintaan = sanitizeInput_(form.detail_permintaan, 500);
  if (!form.nik_no_rumah || !form.nama_pemohon || !form.no_wa || !form.jenis_layanan || !form.detail_permintaan) {
    return { success: false, message: 'Semua field wajib diisi.' };
  }
  var sheet = getAppSheet_('Permohonan_Surat');
  if (!sheet) return { success: false, message: 'Database tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var map = getColumnMap_(sheet);
    var lastRow = sheet.getLastRow();
    var idNum = lastRow > 1 ? parseInt(String(sheet.getRange(lastRow, map['id_tiket'] + 1).getValue()).replace('SRT-', '')) + 1 : 1;
    if (isNaN(idNum)) idNum = lastRow;
    var newId = 'SRT-' + ('000' + idNum).slice(-3);
    var row = new Array(sheet.getLastColumn()).fill('');
    var vals = {
      ID_TIKET: newId, TANGGAL: new Date(), JENIS_LAYANAN: form.jenis_layanan,
      NAMA_PEMOHON: form.nama_pemohon, TELP: form.no_wa, NIK_NO_RUMAH: form.nik_no_rumah,
      DETAIL_PERMINTAAN: form.detail_permintaan, NO_SURAT: '', STATUS: 'Pending'
    };
    Object.keys(vals).forEach(function(k) { v2Set_(row, map, k, vals[k]); });
    sheet.appendRow(row);
    logAction_('Warga (Public)', 'CREATE', 'Mengajukan permohonan surat (' + newId + ')');
    return { success: true, id_tiket: newId };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function submitPublicPengaduan(form) {
  form.nama_pengadu = sanitizeInput_(form.nama_pengadu, 100);
  form.no_wa = sanitizeInput_(form.no_wa, 20);
  form.jenis_layanan = sanitizeInput_(form.jenis_layanan, 50);
  form.lokasi_kejadian = sanitizeInput_(form.lokasi_kejadian, 100);
  form.detail_pengaduan = sanitizeInput_(form.detail_pengaduan, 500);
  form.bukti_foto = sanitizeInput_(form.bukti_foto, 1000);
  if (!form.nama_pengadu || !form.no_wa || !form.jenis_layanan || !form.lokasi_kejadian || !form.detail_pengaduan) {
    return { success: false, message: 'Semua field wajib diisi.' };
  }
  var sheet = getAppSheet_('Pengaduan_Saran');
  if (!sheet) return { success: false, message: 'Database tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    auditEnsureHeaders_(sheet, ['ID_WARGA', 'BUKTI_PENYELESAIAN', 'KETERANGAN', 'ESTIMASI_PENGERJAAN', 'TANGGAL_PENYELESAIAN']);
    var map = getColumnMap_(sheet);
    var lastRow = sheet.getLastRow();
    var idNum = lastRow > 1 ? parseInt(String(sheet.getRange(lastRow, map['id_tiket'] + 1).getValue()).replace('ADN-', '')) + 1 : 1;
    if (isNaN(idNum)) idNum = lastRow;
    var newId = 'ADN-' + ('000' + idNum).slice(-3);
    var row = new Array(sheet.getLastColumn()).fill('');
    var vals = {
      ID_TIKET: newId, TANGGAL: new Date(), JENIS_LAYANAN: form.jenis_layanan,
      NAMA_PENGADUAN: form.nama_pengadu, NO_WA: form.no_wa, LOKASI_KEJADIAN: form.lokasi_kejadian,
      DETAIL_PENGADUAN: form.detail_pengaduan, BUKTI_FOTO: form.bukti_foto || '', STATUS: 'Pending'
    };
    Object.keys(vals).forEach(function(k) { v2Set_(row, map, k, vals[k]); });
    sheet.appendRow(row);
    logAction_('Warga (Public)', 'CREATE', 'Mengirim pengaduan (' + newId + ')');
    return { success: true, id_tiket: newId };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function submitDashboardPermohonan(token, form) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (auth.role !== 'Warga') return { success: false, message: 'Fitur ini hanya untuk akun Warga.' };
  form = form || {};
  var owner = auditGetOwnerWarga_(auth);
  if (!owner || !owner.row) return { success: false, message: 'Data warga akun tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var sh = getAppSheet_('Permohonan_Surat');
    if (!sh) return { success: false, message: 'Sheet PERMOHONAN_LAYANAN tidak ditemukan.' };
    auditEnsureColumn_(sh, 'ID_WARGA');
    auditEnsureHeaders_(sh, ['BUKTI_PENYELESAIAN', 'KETERANGAN', 'ESTIMASI_PENGERJAAN', 'TANGGAL_PENYELESAIAN']);
    var m = getColumnMap_(sh);
    var row = new Array(Math.max(sh.getLastColumn(), 1)).fill('');
    var id = 'SR-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    var vals = {
      ID_TIKET: id, TANGGAL: new Date(),
      JENIS_LAYANAN: sanitizeInput_(form.jenis_layanan, 60),
      NAMA_PEMOHON: sanitizeInput_(form.nama_pemohon || v2Cell_(owner.row, owner.map, 'NAMA', ''), 100),
      TELP: sanitizePhone_(form.no_wa || v2Cell_(owner.row, owner.map, 'NO_HP', '')),
      NIK_NO_RUMAH: sanitizeInput_(form.nik_no_rumah, 100),
      DETAIL_PERMINTAAN: sanitizeInput_(form.detail_permintaan, 1000),
      NO_SURAT: '', STATUS: 'Pending', ID_WARGA: auth.id_warga
    };
    if (!vals.JENIS_LAYANAN || !vals.DETAIL_PERMINTAAN) return { success: false, message: 'Jenis layanan dan detail permintaan wajib diisi.' };
    Object.keys(vals).forEach(function(k) { v2Set_(row, m, k, vals[k]); });
    sh.appendRow(row);
    logAction_(auth.username, 'SUBMIT_PERMOHONAN', id);
    // [v2.7] Notif ke Staff/Admin/Bendahara: ada permohonan baru
    try {
      notifCreate_({ targetRole: 'Staff', judul: 'Permohonan Surat Baru', pesan: 'Tiket ' + id + ' (' + vals.JENIS_LAYANAN + ') dari ' + vals.NAMA_PEMOHON + '.', linkPage: 'layanan-warga', refType: 'SURAT', refId: id });
      notifCreate_({ targetRole: 'Bendahara', judul: 'Permohonan Surat Baru', pesan: 'Tiket ' + id + ' (' + vals.JENIS_LAYANAN + ') dari ' + vals.NAMA_PEMOHON + '.', linkPage: 'layanan-warga', refType: 'SURAT', refId: id });
      notifCreate_({ targetRole: 'Admin', judul: 'Permohonan Surat Baru', pesan: 'Tiket ' + id + ' (' + vals.JENIS_LAYANAN + ') dari ' + vals.NAMA_PEMOHON + '.', linkPage: 'layanan-warga', refType: 'SURAT', refId: id });
    } catch (eNotif) { Logger.log('Notif permohonan error: ' + eNotif.message); }

    return { success: true, id_tiket: id };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  } finally {
    lock.releaseLock();
  }
}

function submitDashboardPengaduan(token, form) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (auth.role !== 'Warga') return { success: false, message: 'Fitur ini hanya untuk akun Warga.' };
  form = form || {};
  var owner = auditGetOwnerWarga_(auth);
  if (!owner || !owner.row) return { success: false, message: 'Data warga akun tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var sh = getAppSheet_('Pengaduan_Saran');
    if (!sh) return { success: false, message: 'Sheet PENGADUAN_SARAN tidak ditemukan.' };
    auditEnsureColumn_(sh, 'ID_WARGA');
    auditEnsureHeaders_(sh, ['BUKTI_PENYELESAIAN', 'KETERANGAN', 'ESTIMASI_PENGERJAAN', 'TANGGAL_PENYELESAIAN']);
    var m = getColumnMap_(sh);
    var row = new Array(Math.max(sh.getLastColumn(), 1)).fill('');
    var id = 'AD-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    var vals = {
      ID_TIKET: id, TANGGAL: new Date(),
      JENIS_LAYANAN: sanitizeInput_(form.jenis_layanan, 60),
      NAMA_PENGADUAN: sanitizeInput_(form.nama_pengadu || v2Cell_(owner.row, owner.map, 'NAMA', ''), 100),
      NO_WA: sanitizePhone_(form.no_wa || v2Cell_(owner.row, owner.map, 'NO_HP', '')),
      LOKASI_KEJADIAN: sanitizeInput_(form.lokasi_kejadian, 200),
      DETAIL_PENGADUAN: sanitizeInput_(form.detail_pengaduan, 1000),
      BUKTI_FOTO: sanitizeInput_(form.bukti_foto, 1000),
      STATUS: 'Pending', ID_WARGA: auth.id_warga
    };
    if (!vals.JENIS_LAYANAN || !vals.LOKASI_KEJADIAN || !vals.DETAIL_PENGADUAN) return { success: false, message: 'Jenis aduan, lokasi, dan detail wajib diisi.' };
    Object.keys(vals).forEach(function(k) { v2Set_(row, m, k, vals[k]); });
    sh.appendRow(row);
    logAction_(auth.username, 'SUBMIT_PENGADUAN', id);

    // [v2.7] Notif ke Staff/Admin/Bendahara
    try {
      notifCreate_({ targetRole: 'Staff', judul: 'Pengaduan Baru', pesan: 'Tiket ' + id + ' (' + vals.JENIS_LAYANAN + ') dari ' + vals.NAMA_PENGADUAN + '.', linkPage: 'layanan-warga', refType: 'ADUAN', refId: id });
      notifCreate_({ targetRole: 'Bendahara', judul: 'Pengaduan Baru', pesan: 'Tiket ' + id + ' (' + vals.JENIS_LAYANAN + ') dari ' + vals.NAMA_PENGADUAN + '.', linkPage: 'layanan-warga', refType: 'ADUAN', refId: id });
      notifCreate_({ targetRole: 'Admin', judul: 'Pengaduan Baru', pesan: 'Tiket ' + id + ' (' + vals.JENIS_LAYANAN + ') dari ' + vals.NAMA_PENGADUAN + '.', linkPage: 'layanan-warga', refType: 'ADUAN', refId: id });
    } catch (eNotif) { Logger.log('Notif pengaduan error: ' + eNotif.message); }

    return { success: true, id_tiket: id };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  } finally {
    lock.releaseLock();
  }
}

/**
 * FIX: Tambah KETERANGAN, ESTIMASI_PENGERJAAN, TANGGAL_PENYELESAIAN.
 */
function updateSuratStatus(token, id_tiket, status, no_surat, bukti_penyelesaian, keterangan, estimasi) {
  try {
    var auth = requireRole_(token, 'Staff');
    if (!auth || !auth.authorized) {
      return { success: false, message: (auth && auth.message) || 'Otoritas ditolak.', sessionExpired: !!(auth && auth.sessionExpired) };
    }
    id_tiket = String(id_tiket || '').trim();
    status = sanitizeInput_(status, 20);
    no_surat = sanitizeInput_(no_surat, 100);
    bukti_penyelesaian = sanitizeInput_(bukti_penyelesaian || '', 1000);
    keterangan = sanitizeInput_(keterangan || '', 500);
    estimasi = sanitizeInput_(estimasi || '', 30);

    if (!id_tiket) return { success: false, message: 'ID tiket kosong.' };
    if (!status) return { success: false, message: 'Status wajib diisi.' };
    if (String(status).toUpperCase() === 'SELESAI' && !bukti_penyelesaian) {
      return { success: false, message: 'Bukti penyelesaian wajib diunggah saat status Selesai.' };
    }

    var sheet = getAppSheet_('Permohonan_Surat');
    if (!sheet) return { success: false, message: 'Sheet PERMOHONAN_LAYANAN tidak ditemukan.' };

    var lock = LockService.getScriptLock();
    var locked = false;
    try {
      locked = lock.tryLock(10000);
      if (!locked) return { success: false, message: 'Sistem sibuk. Coba lagi.' };

      auditEnsureHeaders_(sheet, ['ID_TIKET', 'STATUS', 'NO_SURAT', 'BUKTI_PENYELESAIAN', 'KETERANGAN', 'ESTIMASI_PENGERJAAN', 'TANGGAL_PENYELESAIAN']);
      var map = getColumnMap_(sheet);
      if (map['id_tiket'] === undefined || map['status'] === undefined || map['no_surat'] === undefined) {
        return { success: false, message: 'Kolom sheet PERMOHONAN_LAYANAN tidak lengkap (ID_TIKET/STATUS/NO_SURAT).' };
      }

      var data = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][map['id_tiket']]) === id_tiket) {
          sheet.getRange(i + 1, map['status'] + 1).setValue(status);
          sheet.getRange(i + 1, map['no_surat'] + 1).setValue(no_surat);
          if (map['bukti_penyelesaian'] !== undefined) sheet.getRange(i + 1, map['bukti_penyelesaian'] + 1).setValue(bukti_penyelesaian);
          if (map['keterangan'] !== undefined) sheet.getRange(i + 1, map['keterangan'] + 1).setValue(keterangan);
          if (map['estimasi_pengerjaan'] !== undefined) sheet.getRange(i + 1, map['estimasi_pengerjaan'] + 1).setNumberFormat('@').setValue(estimasi);
          if (map['tanggal_penyelesaian'] !== undefined && String(status).toUpperCase() === 'SELESAI') {
            sheet.getRange(i + 1, map['tanggal_penyelesaian'] + 1).setValue(new Date());
          }
          logAction_(auth.username, 'UPDATE_SURAT', 'Status ' + id_tiket + ' -> ' + status);

          // [v2.7] Notif ke warga pemilik tiket
          try {
            var idWNotifSurat = String(v2Cell_(data[i], map, 'ID_WARGA', ''));
            if (idWNotifSurat) {
              notifCreate_({
                targetIdWarga: idWNotifSurat,
                judul: 'Status Permohonan Surat Diperbarui',
                pesan: 'Permohonan ' + id_tiket + ' (' + (data[i][map['jenis_layanan']] || 'Surat') + ') kini berstatus: ' + status + '.',
                linkPage: 'layanan-warga'
              });
            }
          } catch (eNotif) { Logger.log('Notif surat error: ' + eNotif.message); }

          return { success: true, id_tiket: id_tiket, status: status };
        }
      }
      return { success: false, message: 'Tiket ' + id_tiket + ' tidak ditemukan.' };
    } finally {
      if (locked) lock.releaseLock();
    }
  } catch (e) {
    Logger.log('updateSuratStatus error: ' + (e && e.stack ? e.stack : e));
    return { success: false, message: 'Backend error: ' + (e && e.message ? e.message : String(e)) };
  }
}

function deleteSurat(token, id_tiket) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var sheet = getAppSheet_('Permohonan_Surat');
  if (!sheet) return { success: false, message: 'Database tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var map = getColumnMap_(sheet);
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][map['id_tiket']]) === id_tiket) {
        sheet.deleteRow(i + 1);
        logAction_(auth.username, 'DELETE_SURAT', id_tiket);
        return { success: true };
      }
    }
    return { success: false, message: 'Tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * FIX: Tambah KETERANGAN, ESTIMASI_PENGERJAAN, TANGGAL_PENYELESAIAN.
 */
/**
 * FIX v2.7: Guard defensif — selalu return object.
 */
function updatePengaduanLayananStatus(token, id_tiket, status, bukti_penyelesaian, keterangan, estimasi) {
  try {
    var auth = requireRole_(token, 'Staff');
    if (!auth || !auth.authorized) {
      return { success: false, message: (auth && auth.message) || 'Otoritas ditolak.', sessionExpired: !!(auth && auth.sessionExpired) };
    }
    id_tiket = String(id_tiket || '').trim();
    status = sanitizeInput_(status, 20);
    bukti_penyelesaian = sanitizeInput_(bukti_penyelesaian || '', 1000);
    keterangan = sanitizeInput_(keterangan || '', 500);
    estimasi = sanitizeInput_(estimasi || '', 30);

    if (!id_tiket) return { success: false, message: 'ID tiket kosong.' };
    if (!status) return { success: false, message: 'Status wajib diisi.' };
    if (String(status).toUpperCase() === 'SELESAI' && !bukti_penyelesaian) {
      return { success: false, message: 'Bukti penyelesaian wajib diunggah saat status Selesai.' };
    }

    var sheet = getAppSheet_('Pengaduan_Saran');
    if (!sheet) return { success: false, message: 'Sheet PENGADUAN_SARAN tidak ditemukan.' };

    var lock = LockService.getScriptLock();
    var locked = false;
    try {
      locked = lock.tryLock(10000);
      if (!locked) return { success: false, message: 'Sistem sibuk. Coba lagi.' };

      auditEnsureHeaders_(sheet, ['ID_TIKET', 'STATUS', 'BUKTI_PENYELESAIAN', 'KETERANGAN', 'ESTIMASI_PENGERJAAN', 'TANGGAL_PENYELESAIAN']);
      var map = getColumnMap_(sheet);
      if (map['id_tiket'] === undefined || map['status'] === undefined) {
        return { success: false, message: 'Kolom sheet PENGADUAN_SARAN tidak lengkap (ID_TIKET/STATUS).' };
      }

      var data = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][map['id_tiket']]) === id_tiket) {
          sheet.getRange(i + 1, map['status'] + 1).setValue(status);
          if (map['bukti_penyelesaian'] !== undefined) sheet.getRange(i + 1, map['bukti_penyelesaian'] + 1).setValue(bukti_penyelesaian);
          if (map['keterangan'] !== undefined) sheet.getRange(i + 1, map['keterangan'] + 1).setValue(keterangan);
          if (map['estimasi_pengerjaan'] !== undefined) sheet.getRange(i + 1, map['estimasi_pengerjaan'] + 1).setNumberFormat('@').setValue(estimasi);
          if (map['tanggal_penyelesaian'] !== undefined && String(status).toUpperCase() === 'SELESAI') {
            sheet.getRange(i + 1, map['tanggal_penyelesaian'] + 1).setValue(new Date());
          }
          logAction_(auth.username, 'UPDATE_PENGADUAN', id_tiket + ' -> ' + status);

          // [v2.7] Notif ke warga pemilik aduan
          try {
            var idWNotifAd = String(v2Cell_(data[i], map, 'ID_WARGA', ''));
            if (idWNotifAd) {
              notifCreate_({
                targetIdWarga: idWNotifAd,
                judul: 'Status Pengaduan Diperbarui',
                pesan: 'Pengaduan ' + id_tiket + ' kini berstatus: ' + status + '.',
                linkPage: 'layanan-warga'
              });
            }
          } catch (eNotif) { Logger.log('Notif aduan error: ' + eNotif.message); }

          return { success: true, id_tiket: id_tiket, status: status };
        }
      }
      return { success: false, message: 'Tiket ' + id_tiket + ' tidak ditemukan.' };
    } finally {
      if (locked) lock.releaseLock();
    }
  } catch (e) {
    Logger.log('updatePengaduanLayananStatus error: ' + (e && e.stack ? e.stack : e));
    return { success: false, message: 'Backend error: ' + (e && e.message ? e.message : String(e)) };
  }
}

function deletePengaduanLayanan(token, id_tiket) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var sheet = getAppSheet_('Pengaduan_Saran');
  if (!sheet) return { success: false, message: 'Database tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var map = getColumnMap_(sheet);
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][map['id_tiket']]) === id_tiket) {
        sheet.deleteRow(i + 1);
        logAction_(auth.username, 'DELETE_PENGADUAN', id_tiket);
        return { success: true };
      }
    }
    return { success: false, message: 'Tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

// ==================== MODUL PEMELIHARAAN LINGKUNGAN ====================

/** Nomor surat otomatis bersama untuk Agenda + Pengumuman, reset tiap bulan.
 * Nomor manual tetap dihormati. Pemanggilan dilakukan di dalam ScriptLock.
 */
function generateSharedMonthlyLetterNumber_() {
  var now = new Date();
  var tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  var month = parseInt(Utilities.formatDate(now, tz, 'M'), 10);
  var year = Utilities.formatDate(now, tz, 'yyyy');
  var roman = ['', 'I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'][month];
  var maxSeq = 0;
  ['Agenda', 'Pengumuman'].forEach(function(sheetName) {
    var sh = getAppSheet_(sheetName);
    if (!sh || sh.getLastRow() < 2) return;
    var map = getColumnMap_(sh);
    if (map['no_surat'] === undefined) return;
    var vals = sh.getRange(2, map['no_surat'] + 1, sh.getLastRow() - 1, 1).getValues();
    vals.forEach(function(row) {
      var value = String(row[0] || '').trim();
      var match = value.match(/^(\d+)\/SPb\/Samaji46\/([IVX]+)\/(\d{4})$/i);
      if (match && match[2].toUpperCase() === roman && match[3] === year) {
        maxSeq = Math.max(maxSeq, parseInt(match[1], 10) || 0);
      }
    });
  });
  return ('000' + (maxSeq + 1)).slice(-3) + '/SPb/Samaji46/' + roman + '/' + year;
}

// ==================== MODUL AGENDA & KEHADIRAN ====================

function saveAgenda(token, form) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  form.judul_kegiatan = sanitizeInput_(form.judul_kegiatan, 100);
  form.kategori = sanitizeInput_(form.kategori, 50);
  form.tanggal_jam = sanitizeInput_(form.tanggal_jam, 100);
  form.lokasi = sanitizeInput_(form.lokasi, 200);
  form.status = sanitizeInput_(form.status, 50);
  form.url_laporan = sanitizeInput_(form.url_laporan, 1000);
  form.url_notulen = sanitizeInput_(form.url_notulen, 1000);
  if (!form.judul_kegiatan || !form.tanggal_jam || !form.lokasi) return { success: false, message: 'Judul, Tanggal/Jam, dan Lokasi wajib diisi.' };
  var sheet = getAppSheet_('Agenda');
  if (!sheet) return { success: false, message: 'Database tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var map = auditEnsureHeaders_(sheet, ['id_agenda', 'judul_kegiatan', 'kategori', 'tanggal_jam', 'lokasi', 'status', 'no_surat', 'lampiran', 'foto_url', 'body']);
    var required = ['id_agenda', 'judul_kegiatan', 'kategori', 'tanggal_jam', 'lokasi', 'status'];
    var missing = required.filter(function(k) { return map[k] === undefined; });
    if (missing.length) return { success: false, message: 'Kolom sheet AGENDA belum lengkap: ' + missing.join(', ') };
    if (form.isEdit === true || form.isEdit === 'true') {
      var data = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][map['id_agenda']]) === form.id_agenda) {
          sheet.getRange(i + 1, map['judul_kegiatan'] + 1).setValue(form.judul_kegiatan);
          sheet.getRange(i + 1, map['kategori'] + 1).setValue(form.kategori);
          sheet.getRange(i + 1, map['tanggal_jam'] + 1).setValue(form.tanggal_jam);
          sheet.getRange(i + 1, map['lokasi'] + 1).setValue(form.lokasi);
          sheet.getRange(i + 1, map['status'] + 1).setValue(form.status);
          if (map['no_surat'] !== undefined) sheet.getRange(i + 1, map['no_surat'] + 1).setValue(sanitizeInput_(form.no_surat, 100));
          if (map['lampiran'] !== undefined) sheet.getRange(i + 1, map['lampiran'] + 1).setValue(sanitizeInput_(form.lampiran, 200));
          if (form.foto_url && map['foto_url'] !== undefined) sheet.getRange(i + 1, map['foto_url'] + 1).setValue(sanitizeInput_(form.foto_url, 1000));
          if (map['body'] !== undefined) sheet.getRange(i + 1, map['body'] + 1).setValue(sanitizeInput_(form.body, 5000));
          if (form.url_laporan && map['url_laporan'] !== undefined) sheet.getRange(i + 1, map['url_laporan'] + 1).setValue(form.url_laporan);
          if (form.url_notulen && map['url_notulen'] !== undefined) sheet.getRange(i + 1, map['url_notulen'] + 1).setValue(form.url_notulen);
          if (form.foto_url && map['foto_url'] !== undefined) sheet.getRange(i + 1, map['foto_url'] + 1).setValue(sanitizeInput_(form.foto_url, 1000));
          logAction_(auth.username, 'UPDATE_AGENDA', form.judul_kegiatan);
          return { success: true };
        }
      }
      return { success: false, message: 'Agenda tidak ditemukan.' };
    } else {
      var lastRow = sheet.getLastRow();
      var idNum = lastRow > 1 ? parseInt(String(sheet.getRange(lastRow, map['id_agenda'] + 1).getValue()).replace('AGD-', '')) + 1 : 1;
      if (isNaN(idNum)) idNum = lastRow;
      var newId = 'AGD-' + ('000' + idNum).slice(-3);
      var newRow = new Array(sheet.getLastColumn()).fill('');
      var assignedLetterNo = sanitizeInput_(form.no_surat, 100) || generateSharedMonthlyLetterNumber_();
      var values = {
        id_agenda: newId, judul_kegiatan: form.judul_kegiatan, kategori: form.kategori,
        tanggal_jam: form.tanggal_jam, lokasi: form.lokasi, status: form.status || 'TERJADWAL', no_surat: assignedLetterNo, lampiran: sanitizeInput_(form.lampiran, 200), foto_url: sanitizeInput_(form.foto_url, 1000), body: sanitizeInput_(form.body, 5000),
        petugas: auth.username, created_at: new Date(),
        url_laporan: form.url_laporan || '', url_notulen: form.url_notulen || ''
      };
      Object.keys(values).forEach(function(k) { if (map[k] !== undefined) newRow[map[k]] = values[k]; });
      sheet.appendRow(newRow);
      logAction_(auth.username, 'CREATE_AGENDA', form.judul_kegiatan);

      // [v2.7] Broadcast ke semua role
      try {
        notifCreate_({ targetRole: 'ALL', judul: 'Agenda Baru: ' + form.judul_kegiatan, pesan: (form.tanggal_jam || '') + ' di ' + (form.lokasi || '') + '.', linkPage: 'agenda-pengumuman' });
      } catch (eNotif) { Logger.log('Notif agenda error: ' + eNotif.message); }

      return { success: true, no_surat: assignedLetterNo };
    }
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function deleteAgenda(token, id_agenda) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var sheet = getAppSheet_('Agenda');
  if (!sheet) return { success: false, message: 'Database tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var map = getColumnMap_(sheet);
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][map['id_agenda']]) === id_agenda) {
        sheet.deleteRow(i + 1);
        logAction_(auth.username, 'DELETE_AGENDA', id_agenda);
        return { success: true };
      }
    }
    return { success: false, message: 'Tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * [BARU] Konfirmasi kehadiran agenda (1 tombol "Siap Hadir").
 * Bisa dipanggil semua role (Warga/Security/Staff/Bendahara/Admin).
 */
function confirmAgendaAttendance(token, id_agenda) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var sheet = getAppSheet_('AgendaKehadiran');
    if (!sheet) return { success: false, message: 'Sheet AGENDA_KEHADIRAN tidak ditemukan.' };
    
    var m = getColumnMap_(sheet);
    var d = sheet.getDataRange().getValues();
    
    // Cek apakah user sudah konfirmasi
    for (var i = 1; i < d.length; i++) {
      if (String(v2Cell_(d[i], m, 'ID_AGENDA', '')) === String(id_agenda) && 
          String(v2Cell_(d[i], m, 'ID_WARGA', '')).toLowerCase() === String(auth.username).toLowerCase()) {
        return { success: true, message: 'Anda sudah tercatat siap hadir untuk agenda ini.' };
      }
    }
    
    var fullname = v2Fullname_(auth.username);
    var newId = 'AK-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    var row = new Array(sheet.getLastColumn()).fill('');
    v2Set_(row, m, 'ID_KEHADIRAN', newId);
    v2Set_(row, m, 'ID_AGENDA', id_agenda);
    v2Set_(row, m, 'ID_WARGA', auth.username);
    v2Set_(row, m, 'NAMA', fullname);
    v2Set_(row, m, 'STATUS', 'HADIR');
    v2Set_(row, m, 'TANGGAL_KONFIRMASI', new Date());
    
    sheet.appendRow(row);
    logAction_(auth.username, 'CONFIRM_AGENDA', 'Konfirmasi hadir agenda ' + id_agenda);

    // [v2.7] Notif ke Staff/Admin: ada warga konfirmasi hadir
    try {
      ['Staff','Bendahara','Admin'].forEach(function(role) {
        notifCreate_({ targetRole: role, judul: 'Konfirmasi Hadir Agenda', pesan: fullname + ' menyatakan siap hadir di agenda ' + id_agenda + '.', linkPage: 'agenda-pengumuman' });
      });
    } catch (eNotif) { Logger.log('Notif attendance error: ' + eNotif.message); }

    return { success: true, message: 'Terima kasih! Kehadiran Anda telah tercatat.' };
  } catch (e) {
    return { success: false, message: e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * [BARU] Ambil daftar hadir untuk suatu agenda (Pengurus/Admin).
 */
function getAgendaAttendance(token, id_agenda) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  
  var sheet = getAppSheet_('AgendaKehadiran');
  if (!sheet) return { success: true, data: [] };
  
  var m = getColumnMap_(sheet), d = sheet.getDataRange().getValues(), out = [];
  for (var i = 1; i < d.length; i++) {
    if (String(v2Cell_(d[i], m, 'ID_AGENDA', '')) === String(id_agenda)) {
      out.push({
        nama: v2Cell_(d[i], m, 'NAMA', ''),
        status: v2Cell_(d[i], m, 'STATUS', ''),
        tanggal: safeDateFormat_(v2Cell_(d[i], m, 'TANGGAL_KONFIRMASI', ''))
      });
    }
  }
  return { success: true, data: out };
}

// ==================== MODUL PENGUMUMAN ====================

function savePengumuman(token, form) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  form.tanggal = sanitizeInput_(form.tanggal, 30);
  form.tipe = sanitizeInput_(form.tipe, 30);
  form.judul = sanitizeInput_(form.judul, 150);
  form.isi_pengumuman = sanitizeInput_(form.isi_pengumuman, 20000);
  if (!form.tanggal || !form.tipe || !form.judul || !form.isi_pengumuman) return { success: false, message: 'Semua field wajib diisi.' };
  var sheet = getAppSheet_('Pengumuman');
  if (!sheet) return { success: false, message: 'Database tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var map = auditEnsureHeaders_(sheet, ['id_pengumuman', 'tanggal', 'tipe', 'judul', 'isi_pengumuman', 'no_surat', 'lampiran', 'foto_url']);
    var required = ['id_pengumuman', 'tanggal', 'tipe', 'judul', 'isi_pengumuman'];
    var missing = required.filter(function(k) { return map[k] === undefined; });
    if (missing.length) return { success: false, message: 'Kolom sheet PENGUMUMAN belum lengkap: ' + missing.join(', ') };
    if (form.isEdit === true || form.isEdit === 'true') {
      var data = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][map['id_pengumuman']]) === form.id_pengumuman) {
          sheet.getRange(i + 1, map['tanggal'] + 1).setValue(new Date(form.tanggal));
          sheet.getRange(i + 1, map['tipe'] + 1).setValue(form.tipe);
          sheet.getRange(i + 1, map['judul'] + 1).setValue(form.judul);
          sheet.getRange(i + 1, map['isi_pengumuman'] + 1).setValue(form.isi_pengumuman);
          if (map['no_surat'] !== undefined) sheet.getRange(i + 1, map['no_surat'] + 1).setValue(sanitizeInput_(form.no_surat, 100));
          if (map['lampiran'] !== undefined) sheet.getRange(i + 1, map['lampiran'] + 1).setValue(sanitizeInput_(form.lampiran, 200));
          if (form.foto_url && map['foto_url'] !== undefined) sheet.getRange(i + 1, map['foto_url'] + 1).setValue(sanitizeInput_(form.foto_url, 1000));
          logAction_(auth.username, 'UPDATE_PENGUMUMAN', form.judul);
          return { success: true };
        }
      }
      return { success: false, message: 'Pengumuman tidak ditemukan.' };
    } else {
      var lastRow = sheet.getLastRow();
      var idNum = lastRow > 1 ? parseInt(String(sheet.getRange(lastRow, map['id_pengumuman'] + 1).getValue()).replace('PGM-', '')) + 1 : 1;
      if (isNaN(idNum)) idNum = lastRow;
      var newId = 'PGM-' + ('000' + idNum).slice(-3);
      var newRow = new Array(sheet.getLastColumn()).fill('');
      var assignedLetterNo = sanitizeInput_(form.no_surat, 100) || generateSharedMonthlyLetterNumber_();
      var values = {
        id_pengumuman: newId, tanggal: new Date(form.tanggal), tipe: form.tipe,
        judul: form.judul, isi_pengumuman: form.isi_pengumuman, no_surat: assignedLetterNo, lampiran: sanitizeInput_(form.lampiran, 200), foto_url: sanitizeInput_(form.foto_url, 1000),
        petugas: auth.username, created_at: new Date()
      };
      Object.keys(values).forEach(function(k) { if (map[k] !== undefined) newRow[map[k]] = values[k]; });
      sheet.appendRow(newRow);
      logAction_(auth.username, 'CREATE_PENGUMUMAN', form.judul);

      // [v2.7] Broadcast ke semua role
      try {
        notifCreate_({ targetRole: 'ALL', judul: 'Pengumuman: ' + form.judul, pesan: String(form.isi_pengumuman || '').substring(0, 200), linkPage: 'agenda-pengumuman' });
      } catch (eNotif) { Logger.log('Notif pengumuman error: ' + eNotif.message); }

      return { success: true, no_surat: assignedLetterNo };
    }
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function deletePengumuman(token, id_pengumuman) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var sheet = getAppSheet_('Pengumuman');
  if (!sheet) return { success: false, message: 'Database tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var map = getColumnMap_(sheet);
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][map['id_pengumuman']]) === id_pengumuman) {
        sheet.deleteRow(i + 1);
        logAction_(auth.username, 'DELETE_PENGUMUMAN', id_pengumuman);
        return { success: true };
      }
    }
    return { success: false, message: 'Tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function safeDateTimeText_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  return String(value == null ? '' : value);
}

function getPublicAgendaPengumuman() {
  var agendaSheet = getAppSheet_('Agenda');
  var rawAgenda = agendaSheet ? agendaSheet.getDataRange().getValues() : [];
  var mapAgenda = agendaSheet ? getColumnMap_(agendaSheet) : {};
  var agendaList = [];
  for (var i = 1; i < rawAgenda.length; i++) {
    agendaList.push({
      id_agenda: rawAgenda[i][mapAgenda['id_agenda']] || '',
      judul_kegiatan: rawAgenda[i][mapAgenda['judul_kegiatan']] || '',
      kategori: rawAgenda[i][mapAgenda['kategori']] || '',
      tanggal_jam: safeDateTimeText_(rawAgenda[i][mapAgenda['tanggal_jam']]),
      lokasi: rawAgenda[i][mapAgenda['lokasi']] || '',
      status: rawAgenda[i][mapAgenda['status']] || 'TERJADWAL'
    });
  }
  var pengumumanSheet = getAppSheet_('Pengumuman');
  var rawPengumuman = pengumumanSheet ? pengumumanSheet.getDataRange().getValues() : [];
  var mapPengumuman = pengumumanSheet ? getColumnMap_(pengumumanSheet) : {};
  var pengumumanList = [];
  for (var j = 1; j < rawPengumuman.length; j++) {
    pengumumanList.push({
      id_pengumuman: rawPengumuman[j][mapPengumuman['id_pengumuman']] || '',
      tanggal: safeDateFormat_(rawPengumuman[j][mapPengumuman['tanggal']]),
      tipe: rawPengumuman[j][mapPengumuman['tipe']] || '',
      judul: rawPengumuman[j][mapPengumuman['judul']] || '',
      isi_pengumuman: rawPengumuman[j][mapPengumuman['isi_pengumuman']] || ''
    });
  }
  return { success: true, agenda: agendaList, pengumuman: pengumumanList };
}

// ===== PART 3 SELESAI =====

// ============================================================================
// Code.gs — MANAJEMEN RT V2.6 (FINAL FIX)
// Part 4/4: UMKM, Settings, Security, Upload, Laporan Bulanan
// ============================================================================
// Perubahan dari V2.5:
// - Tambah getLaporanBulananData, getPengaturanLaporan, savePengaturanLaporan
// - getPublicFinancialAndAssetData: mapping by BLOK+NO_RUMAH (fix "Sudah Bayar 0 KK")
// - getPublicAgeStats: hapus default Islam
// - getArusKasPdfHtml: font periode disamakan, baris total putih
// - Hapus referensi PEMINJAMAN_ASET
// - securityAbsen: hapus referensi PEMINJAMAN_ASET (tidak ada)
// ============================================================================

// ==================== MODUL UMKM ====================

function getUmkmData(token) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (auth.role === 'Security') return { success: true, data: [] };
  var sh = getAppSheet_('UMKM');
  if (!sh) return { success: true, data: [] };
  var d = sh.getDataRange().getValues(), m = getColumnMap_(sh), out = [];
  for (var i = 1; i < d.length; i++) {
    var idW = String(v2Cell_(d[i], m, 'ID_WARGA', '') || '');
    if (!v2Cell_(d[i], m, 'ID_UMKM', '')) continue;
    out.push({
      id_umkm: v2Cell_(d[i], m, 'ID_UMKM', ''),
      id_warga: idW,
      nama_pemilik: v2Cell_(d[i], m, 'NAMA_PEMILIK', ''),
      nama_usaha: v2Cell_(d[i], m, 'NAMA_USAHA', ''),
      kategori_usaha: v2Cell_(d[i], m, 'KATEGORI_USAHA', ''),
      deskripsi: v2Cell_(d[i], m, 'DESKRIPSI', ''),
      no_hp: v2Cell_(d[i], m, 'TELP', v2Cell_(d[i], m, 'NO_HP', '')),
      alamat_lokasi: v2Cell_(d[i], m, 'ALAMAT_LOKASI', ''),
      foto_produk: auditDriveImageUrl_(v2Cell_(d[i], m, 'FOTO_PRODUK', '')),
      status: v2Cell_(d[i], m, 'STATUS', 'Menunggu Verifikasi') || 'Menunggu Verifikasi',
      is_mine: String(idW) === String(auth.id_warga || ''),
      created_at: safeDateFormat_(v2Cell_(d[i], m, 'CREATED_AT', ''))
    });
  }
  return { success: true, data: out };
}

function saveUmkm(token, form) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (auth.role === 'Security') return { success: false, message: 'Role Security tidak memiliki akses pengelolaan UMKM.' };

  if (auth.role === 'Warga') {
    if (!auth.id_warga) return { success: false, message: 'Akun Warga belum terhubung ke ID_WARGA.' };
    form.id_warga = auth.id_warga;
    form.status = 'Menunggu Verifikasi';
    var wsh = getAppSheet_('Warga'), wm = getColumnMap_(wsh), wd = wsh.getDataRange().getValues();
    var namaWarga = '';
    for (var wi = 1; wi < wd.length; wi++) {
      if (String(v2Cell_(wd[wi], wm, 'ID_WARGA', '')) === String(auth.id_warga)) {
        namaWarga = v2Cell_(wd[wi], wm, 'NAMA', '');
        break;
      }
    }
    form.nama_pemilik = namaWarga || form.nama_pemilik || auth.username;
  }

  form.nama_pemilik = sanitizeInput_(form.nama_pemilik, 100);
  form.nama_usaha = sanitizeInput_(form.nama_usaha, 120);
  form.kategori_usaha = sanitizeInput_(form.kategori_usaha, 50);
  form.deskripsi = sanitizeInput_(form.deskripsi, 500);
  form.no_hp = sanitizePhone_(form.no_hp);
  form.alamat_lokasi = sanitizeInput_(form.alamat_lokasi, 200);
  form.foto_produk = sanitizeInput_(form.foto_produk, 1000);
  form.status = auth.role === 'Warga' ? 'Menunggu Verifikasi' : (sanitizeInput_(form.status, 40) || 'Menunggu Verifikasi');

  if (!form.nama_usaha) return { success: false, message: 'Nama usaha wajib diisi.' };

  var sheet = getAppSheet_('UMKM');
  if (!sheet) return { success: false, message: 'Database UMKM tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var map = auditEnsureHeaders_(sheet, ['ID_UMKM', 'ID_WARGA', 'NAMA_PEMILIK', 'NAMA_USAHA', 'KATEGORI_USAHA', 'DESKRIPSI', 'TELP', 'ALAMAT_LOKASI', 'FOTO_PRODUK', 'STATUS', 'CREATED_AT']);

    if (form.isEdit === true || form.isEdit === 'true') {
      var data = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][map['id_umkm']]) === form.id_umkm) {
          if (auth.role === 'Warga' && String(data[i][map['id_warga']]) !== String(auth.id_warga || '')) return { success: false, message: 'Bukan UMKM Anda.' };
          if (map['id_warga'] !== undefined) sheet.getRange(i + 1, map['id_warga'] + 1).setValue(form.id_warga || '');
          if (map['nama_pemilik'] !== undefined) sheet.getRange(i + 1, map['nama_pemilik'] + 1).setValue(form.nama_pemilik);
          sheet.getRange(i + 1, map['nama_usaha'] + 1).setValue(form.nama_usaha);
          if (map['kategori_usaha'] !== undefined) sheet.getRange(i + 1, map['kategori_usaha'] + 1).setValue(form.kategori_usaha);
          if (map['deskripsi'] !== undefined) sheet.getRange(i + 1, map['deskripsi'] + 1).setValue(form.deskripsi);
          if (map['telp'] !== undefined) sheet.getRange(i + 1, map['telp'] + 1).setNumberFormat('@').setValue("'" + form.no_hp);
          if (map['alamat_lokasi'] !== undefined) sheet.getRange(i + 1, map['alamat_lokasi'] + 1).setValue(form.alamat_lokasi);
          if (map['foto_produk'] !== undefined) sheet.getRange(i + 1, map['foto_produk'] + 1).setValue(form.foto_produk);
          if (map['status'] !== undefined) sheet.getRange(i + 1, map['status'] + 1).setValue(form.status);
          logAction_(auth.username, 'UPDATE_UMKM', form.nama_usaha);
          return { success: true };
        }
      }
      return { success: false, message: 'ID UMKM tidak ditemukan.' };
    } else {
      var lastRow = sheet.getLastRow();
      var idNum = lastRow > 1 ? parseInt(String(sheet.getRange(lastRow, map['id_umkm'] + 1).getValue()).replace('UMKM-', '')) + 1 : 1;
      if (isNaN(idNum)) idNum = lastRow;
      var newId = 'UMKM-' + ('000' + idNum).slice(-3);
      var newRow = new Array(sheet.getLastColumn()).fill('');
      newRow[map['id_umkm']] = newId;
      if (map['id_warga'] !== undefined) newRow[map['id_warga']] = form.id_warga || '';
      if (map['nama_pemilik'] !== undefined) newRow[map['nama_pemilik']] = form.nama_pemilik;
      newRow[map['nama_usaha']] = form.nama_usaha;
      if (map['kategori_usaha'] !== undefined) newRow[map['kategori_usaha']] = form.kategori_usaha;
      if (map['deskripsi'] !== undefined) newRow[map['deskripsi']] = form.deskripsi;
      if (map['telp'] !== undefined) newRow[map['telp']] = "'" + form.no_hp;
      if (map['alamat_lokasi'] !== undefined) newRow[map['alamat_lokasi']] = form.alamat_lokasi;
      if (map['foto_produk'] !== undefined) newRow[map['foto_produk']] = form.foto_produk;
      if (map['status'] !== undefined) newRow[map['status']] = form.status;
      if (map['created_at'] !== undefined) newRow[map['created_at']] = new Date();
      sheet.appendRow(newRow);
      logAction_(auth.username, 'CREATE_UMKM', form.nama_usaha);

      // FIX Notifikasi: UMKM baru yang menunggu verifikasi -> notif persisten ke Staff/Bendahara/Admin
      // (tetap muncul sampai status UMKM diubah dari "Menunggu Verifikasi")
      try {
        if (String(form.status || '').toUpperCase() === 'MENUNGGU VERIFIKASI') {
          ['Staff', 'Bendahara', 'Admin'].forEach(function(roleTujuan) {
            notifCreate_({
              targetRole: roleTujuan,
              judul: 'UMKM Baru Menunggu Verifikasi',
              pesan: 'UMKM "' + form.nama_usaha + '" dari ' + (form.nama_pemilik || '-') + ' menunggu verifikasi.',
              linkPage: 'umkm',
              refType: 'UMKM',
              refId: newId
            });
          });
        }
      } catch (eNotifUmkm) { Logger.log('Notif UMKM baru error: ' + eNotifUmkm.message); }

      return { success: true };
    }
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function deleteUmkm(token, id_umkm) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (auth.role === 'Security') return { success: false, message: 'Role Security tidak dapat menghapus UMKM.' };
  var sheet = getAppSheet_('UMKM');
  if (!sheet) return { success: false, message: 'Database UMKM tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var data = sheet.getDataRange().getValues();
    var map = getColumnMap_(sheet);
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][map['id_umkm']]) === id_umkm) {
        if (auth.role === 'Warga' && String(data[i][map['id_warga']]) !== auth.id_warga) return { success: false, message: 'Bukan UMKM Anda.' };
        var nama = data[i][map['nama_usaha']];
        sheet.deleteRow(i + 1);
        logAction_(auth.username, 'DELETE_UMKM', nama + ' (' + id_umkm + ')');
        return { success: true };
      }
    }
    return { success: false, message: 'ID UMKM tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.toString() };
  } finally {
    lock.releaseLock();
  }
}

function updateUmkmStatus(token, id, status) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var allowed = ['AKTIF', 'MENUNGGU VERIFIKASI', 'DITOLAK'];
  status = String(status || '').trim().toUpperCase();
  if (allowed.indexOf(status) === -1) return { success: false, message: 'Status UMKM tidak valid.' };
  var sh = getAppSheet_('UMKM');
  if (!sh) return { success: false, message: 'Sheet UMKM tidak ditemukan.' };
  var m = getColumnMap_(sh), d = sh.getDataRange().getValues();
  for (var i = 1; i < d.length; i++) {
    if (String(v2Cell_(d[i], m, 'ID_UMKM', '')) === String(id)) {
      if (m['status'] === undefined) return { success: false, message: 'Kolom status tidak ditemukan.' };
      var label = status === 'AKTIF' ? 'Aktif' : (status === 'DITOLAK' ? 'Ditolak' : 'Menunggu Verifikasi');
    sh.getRange(i + 1, m['status'] + 1).setValue(label);
      logAction_(auth.username, 'VERIFY_UMKM', String(id) + ' ' + status);

      // [v2.7] Notif ke warga pemilik UMKM
      try {
        var idWNotifUmkm = String(v2Cell_(d[i], m, 'ID_WARGA', ''));
        if (idWNotifUmkm) {
          notifCreate_({
            targetIdWarga: idWNotifUmkm,
            judul: 'Status UMKM Diperbarui',
            pesan: 'UMKM "' + v2Cell_(d[i], m, 'NAMA_USAHA', '') + '" kini berstatus: ' + label + '.',
            linkPage: 'umkm'
          });
        }
      } catch (eNotif) { Logger.log('Notif umkm error: ' + eNotif.message); }

      return { success: true };
    }
  }
  return { success: false, message: 'Data UMKM tidak ditemukan.' };
}

function getPublicUmkmData() {
  var sheet = getAppSheet_('UMKM');
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  var map = getColumnMap_(data);
  var result = [];
  for (var i = 1; i < data.length; i++) {
    var status = map['status'] !== undefined ? String(data[i][map['status']]) : 'Aktif';
    if (String(status).trim().toUpperCase() === 'AKTIF') {
      result.push({
        id_umkm: data[i][map['id_umkm']] || '',
        nama_pemilik: map['nama_pemilik'] !== undefined ? (data[i][map['nama_pemilik']] || '') : '',
        nama_usaha: data[i][map['nama_usaha']] || '',
        kategori_usaha: map['kategori_usaha'] !== undefined ? (data[i][map['kategori_usaha']] || '') : '',
        deskripsi: map['deskripsi'] !== undefined ? (data[i][map['deskripsi']] || '') : '',
        no_hp: map['telp'] !== undefined ? sanitizePhone_(data[i][map['telp']]) : '',
        alamat_lokasi: map['alamat_lokasi'] !== undefined ? (data[i][map['alamat_lokasi']] || '') : '',
        foto_produk: map['foto_produk'] !== undefined ? auditDriveImageUrl_(data[i][map['foto_produk']] || '') : ''
      });
    }
  }
  return result;
}

function getPublicUMKM() {
  try {
    return { success: true, data: getPublicUmkmData() };
  } catch (err) {
    return { success: false, message: err.message || String(err), data: [] };
  }
}

// ==================== MODUL SETTINGS ====================

// ==================== DEFAULT & MAPPING KATEGORI (PENGATURAN) ====================
// Kategori Pemasukan/Pengeluaran diambil dari MAPPING_KODE_TRANSAKSI (+ kategori tambahan di Pengaturan).
// Kategori UMKM / Surat / Aset: bila belum pernah disimpan di sheet SETTINGS, memakai nilai default berikut.
var KATEGORI_DEFAULT_ = {
  kategori_umkm: ['Kuliner', 'Fashion', 'Jasa', 'Kerajinan', 'Perdagangan', 'Pertanian', 'Lainnya'],
  kategori_surat: ['Surat Pengantar RT/RW', 'Surat Keterangan Domisili', 'Surat Keterangan Usaha', 'Surat Keterangan Tidak Mampu', 'Surat Pengantar SKCK', 'Surat Keterangan Kelahiran', 'Surat Keterangan Kematian', 'Surat Keterangan Pindah'],
  kategori_aset: ['Kebersihan', 'Keamanan']
};

/** Parse nilai kategori_* dari sheet. Mengembalikan null bila sel kosong (belum pernah diisi). */
function parseKategoriValue_(val) {
  if (Array.isArray(val)) return val;
  var raw = String(val === undefined || val === null ? '' : val).trim();
  if (!raw) return null;
  try {
    var j = JSON.parse(raw);
    if (Array.isArray(j)) return j.map(function(x) { return String(x || '').trim(); }).filter(Boolean);
  } catch (e) { /* bukan JSON: pakai pemisah koma */ }
  return raw.split(',').map(function(x) { return x.trim(); }).filter(Boolean);
}

function applyKategoriDefaults_(obj) {
  Object.keys(KATEGORI_DEFAULT_).forEach(function(k) {
    if (!Array.isArray(obj[k])) obj[k] = KATEGORI_DEFAULT_[k].slice();
  });
  return obj;
}

/** Nama kategori dari mapping kode per tipe (kategori khusus Project/Sosial tidak dimasukkan). */
function getKategoriMapping_() {
  var res = { pemasukan: [], pengeluaran: [] };
  var sheet = getAppSheet_('MappingKode');
  if (!sheet || sheet.getLastRow() < 2) return res;
  var data = sheet.getDataRange().getValues();
  var map = getColumnMap_(sheet);
  var rows = [];
  for (var i = 1; i < data.length; i++) {
    var nama = String(data[i][map['nama_kategori']] || '').trim();
    if (!nama) continue;
    var ket = String(data[i][map['keterangan']] || '');
    if (ket.indexOf('Project/Sosial') !== -1) continue;
    rows.push({ kode: Number(data[i][map['kode']]), nama: nama, tipe: String(data[i][map['tipe']] || '').trim().toLowerCase() });
  }
  rows.sort(function(a, b) { return (a.kode || 0) - (b.kode || 0); });
  var seen = { pemasukan: {}, pengeluaran: {} };
  rows.forEach(function(r) {
    if (r.tipe !== 'pemasukan' && r.tipe !== 'pengeluaran') return;
    var key = r.nama.toUpperCase();
    if (seen[r.tipe][key]) return;
    seen[r.tipe][key] = true;
    res[r.tipe].push(r.nama);
  });
  return res;
}

/** Gabungkan kategori mapping + kategori tambahan di Pengaturan. Daftar asal mapping dikirim di *_mapping (read-only). */
function applyKategoriMapping_(obj) {
  var km = getKategoriMapping_();
  [['kategori_pemasukan', km.pemasukan], ['kategori_pengeluaran', km.pengeluaran]].forEach(function(pair) {
    var custom = Array.isArray(obj[pair[0]]) ? obj[pair[0]] : [];
    var seen = {}, out = [];
    pair[1].forEach(function(n) { seen[n.toUpperCase()] = true; out.push(n); });
    custom.forEach(function(n) {
      var t = String(n || '').trim();
      if (t && !seen[t.toUpperCase()]) { seen[t.toUpperCase()] = true; out.push(t); }
    });
    obj[pair[0]] = out;
    obj[pair[0] + '_mapping'] = pair[1].slice();
  });
  return obj;
}

function getSettingsData(token) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var sh = getAppSheet_('Settings');
  if (!sh) return { success: false, message: 'Sheet tidak ditemukan.' };
  var m = getColumnMap_(sh);
  var d = sh.getDataRange().getValues();
  var out = {
    nominal_iuran_menetap: 115000,
    nominal_iuran_tidak_menetap: 85000,
    nominal_project: getProjectTargets_(),
    tarif_iuran_bulanan: {},
    kategori_pemasukan: [],
    kategori_pengeluaran: []
  };
  for (var i = 1; i < d.length; i++) {
    var k = String(d[i][m['key']] || '').trim().toLowerCase();
    if (!k) continue;
    var v = d[i][m['value']];
    if (k.indexOf('kategori_') === 0) {
      var arr = parseKategoriValue_(v);
      if (arr !== null) out[k] = arr;
    } else if (k === 'tarif_iuran_bulanan' || k === 'nominal_project') {
      try { out[k] = JSON.parse(v); } catch (e) { out[k] = String(v || '').split(',').map(function(s) { return s.trim(); }).filter(Boolean); }
    } else {
      out[k] = v;
    }
  }
  applyKategoriDefaults_(out);
  applyKategoriMapping_(out);
  out.tampilkan_rekap_project = projectFeatureVisible_() ? 'YA' : 'TIDAK';
  return { success: true, settings: out };
}

function saveSettingsData(token, obj) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var sh = getAppSheet_('Settings');
  if (!sh) return { success: false, message: 'Sheet tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var m = getColumnMap_(sh);
    var d = sh.getDataRange().getValues();
    var kmSave = getKategoriMapping_();
    if (Object.prototype.hasOwnProperty.call(obj || {}, 'TAMPILKAN_REKAP_PROJECT')) {
      if (auth.role !== 'Admin') return { success: false, message: 'Hanya Admin yang dapat mengubah tampilan Project/Sosial.' };
      obj.TAMPILKAN_REKAP_PROJECT = /^(TIDAK|NO|FALSE|0)$/i.test(String(obj.TAMPILKAN_REKAP_PROJECT).trim()) ? 'TIDAK' : 'YA';
      PROJECT_VIS_MEMO_ = null;
    }
    Object.keys(obj || {}).forEach(function(k) {
      if (String(k).toUpperCase() !== 'TTD_DOKUMEN') return;
      if (auth.role !== 'Admin') { delete obj[k]; return; } // bukan Admin: abaikan (mis. simpan rekening mengirim ulang seluruh settings)
      var raw = obj[k];
      if (typeof raw === 'string') { try { raw = JSON.parse(raw); } catch (eJ) { raw = {}; } }
      var clean = {};
      Object.keys(SIGN_DEFAULTS_).forEach(function(dk) {
        if (raw && Array.isArray(raw[dk])) clean[dk] = raw[dk].map(function(x) { return String(x || '').replace(/[<>"'&]/g, '').trim().slice(0, 40); }).filter(Boolean).slice(0, 4);
      });
      obj[k] = clean; SIGN_CFG_MEMO_ = null;
    });
    Object.keys(obj || {}).forEach(function(k) {
      if (/_mapping$/i.test(k)) return; // daftar bawaan mapping bersifat read-only
      if ((k === 'kategori_pemasukan' || k === 'kategori_pengeluaran') && Array.isArray(obj[k])) {
        var fromMap = {};
        (k === 'kategori_pemasukan' ? kmSave.pemasukan : kmSave.pengeluaran).forEach(function(n) { fromMap[n.toUpperCase()] = true; });
        obj[k] = obj[k].filter(function(n) { return !fromMap[String(n || '').trim().toUpperCase()]; });
      }
      var v = typeof obj[k] === 'object' ? JSON.stringify(obj[k]) : String(obj[k]);
      var keyUpper = k.toUpperCase();
      var found = false;
      for (var i = 1; i < d.length; i++) {
        if (String(d[i][m['key']]).toUpperCase() === keyUpper) {
          sh.getRange(i + 1, m['value'] + 1).setValue(v);
          found = true;
          break;
        }
      }
      if (!found) sh.appendRow([keyUpper, v]);
    });
    logAction_(auth.username, 'UPDATE_SETTINGS', 'Memperbarui pengaturan.');
    return { success: true };
  } catch (e) {
    return { success: false, message: e.message };
  } finally {
    lock.releaseLock();
  }
}

function getPublicSettings() {
  return publicCached_('settings', PUB_CACHE_TTL_, function() {
    var sheet = getAppSheet_('Settings');
    if (!sheet) return {};
    var data = sheet.getDataRange().getValues();
    var map = getColumnMap_(sheet);
    var settings = {};
    // Allowlist: hanya branding, identitas publik untuk header laporan, dan kategori surat.
    // Jangan pernah mengirim semua isi sheet Settings ke browser publik.
    var publicKeys = {
      brand_index_title: true, hero_title: true, hero_subtitle: true, logo_url: true,
      menu_logo_url: true, favicon_url: true,
      perumahan: true, rt_name: true, rw_name: true, kelurahan: true,
      kecamatan: true, nama_ketua: true, nama_bendahara: true,
      kategori_surat: true, tampilkan_rekap_project: true
    };
    for (var i = 1; i < data.length; i++) {
      var key = String(data[i][map['key']] || '').trim().toLowerCase();
      if (!publicKeys[key]) continue;
      var val = String(data[i][map['value']] || '');
      if (key === 'kategori_surat') {
        var arr = parseKategoriValue_(val);
        if (arr !== null) settings[key] = arr;
      } else settings[key] = val;
    }
    return settings;
  });
}

/** Nomor kontak publik Ketua RT untuk footer halaman depan. Hanya satu kontak jabatan Ketua RT yang diekspos. */
function getPublicKetuaRTContact() {
  return publicCached_('ketua_contact', PUB_CACHE_TTL_, function() {
  var sheet = getPengurusSheet_();
  if (!sheet || sheet.getLastRow() < 2) return { success: true, nama: '', no_hp: '' };
  var data = sheet.getDataRange().getValues();
  var map = getColumnMap_(sheet);
  for (var i = 1; i < data.length; i++) {
    var jabatan = String(data[i][map['jabatan']] || '').trim().toLowerCase().replace(/\s+/g, ' ');
    if (/^ketua\s+rt(?:\b|$)/.test(jabatan)) {
      return {
        success: true,
        nama: String(data[i][map['nama']] || ''),
        no_hp: sanitizePhone_(data[i][map['no_hp']] || '')
      };
    }
  }
  return { success: true, nama: '', no_hp: '' };

  });
}

// ==================== MODUL PENGATURAN LAPORAN ====================

/** Dana ditahan operasional 1 bulan = total Biaya Operasional Fix Perbulan (otomatis, tidak bisa diedit). */
function hitungTotalBiayaFix_(biayaFix) {
  var total = 0;
  Object.keys(biayaFix || {}).forEach(function(k) { total += Number(biayaFix[k]) || 0; });
  return total;
}

function getPengaturanLaporan(token) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var sh = getAppSheet_('PengaturanLaporan');
  if (!sh) return { success: false, message: 'Sheet PENGATURAN_LAPORAN tidak ditemukan.' };
  var m = getColumnMap_(sh);
  var d = sh.getDataRange().getValues();
  var out = { saldo_awal: 0, dana_ditahan: 0, biaya_fix: {} };
  for (var i = 1; i < d.length; i++) {
    var k = String(d[i][m['key']] || '').trim().toUpperCase();
    var v = d[i][m['value']];
    if (k === 'SALDO_AWAL') out.saldo_awal = Number(v) || 0;
    else if (k === 'DANA_DITAHAN') out.dana_ditahan = Number(v) || 0;
    else if (k === 'BIAYA_FIX') { try { out.biaya_fix = JSON.parse(v || '{}'); } catch (e) { out.biaya_fix = {}; } }
  }
  out.dana_ditahan = hitungTotalBiayaFix_(out.biaya_fix);
  return { success: true, data: out };
}

function savePengaturanLaporan(token, payload) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var sh = getAppSheet_('PengaturanLaporan');
  if (!sh) return { success: false, message: 'Sheet PENGATURAN_LAPORAN tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var m = getColumnMap_(sh);
    var d = sh.getDataRange().getValues();
    var mapKeys = {
      'SALDO_AWAL': payload.saldo_awal !== undefined ? String(payload.saldo_awal) : null,
      'DANA_DITAHAN': payload.biaya_fix !== undefined ? String(hitungTotalBiayaFix_(payload.biaya_fix)) : null,
      'BIAYA_FIX': payload.biaya_fix !== undefined ? JSON.stringify(payload.biaya_fix) : null
    };
    Object.keys(mapKeys).forEach(function(k) {
      if (mapKeys[k] === null) return;
      var found = false;
      for (var i = 1; i < d.length; i++) {
        if (String(d[i][m['key']]).toUpperCase() === k) {
          sh.getRange(i + 1, m['value'] + 1).setValue(mapKeys[k]);
          found = true;
          break;
        }
      }
      if (!found) sh.appendRow([k, mapKeys[k]]);
    });
    logAction_(auth.username, 'UPDATE_PENGATURAN_LAPORAN', 'Memperbarui pengaturan laporan bulanan.');
    return { success: true };
  } catch (e) {
    return { success: false, message: e.message };
  } finally {
    lock.releaseLock();
  }
}

// ==================== MODUL SECURITY ====================

function getSecurityPetugas(token) {
  // Daftar nama petugas dibutuhkan oleh seluruh petugas Security untuk membaca kalender bersama.
  // Endpoint ini hanya membaca data; perubahan tetap dibatasi ke Staff/Admin.
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return { success: false, data: [], message: auth.message };
  if (auth.role === 'Warga') return { success: false, data: [], message: 'Kalender Security hanya dapat dilihat pengurus dan petugas Security.' };
  var sh = getAppSheet_('SecurityPetugas');
  if (!sh) return { success: true, data: [] };
  var d = sh.getDataRange().getValues();
  var m = getColumnMap_(sh);
  var a = [];
  for (var i = 1; i < d.length; i++) {
    if (!d[i][m['id_security']]) continue;
    a.push({
      id_security: d[i][m['id_security']],
      nama: d[i][m['nama']],
      no_hp: d[i][m['no_hp']],
      foto: d[i][m['foto']],
      status: d[i][m['status']] || 'Aktif',
      created_at: safeDateFormat_(d[i][m['created_at']])
    });
  }
  return { success: true, data: a };
}

function saveSecurityPetugas(token, form) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var sh = getAppSheet_('SecurityPetugas');
  if (!sh) return { success: false, message: 'Sheet Security Petugas tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var m = getColumnMap_(sh);
    form.nama = sanitizeInput_(form.nama, 100);
    form.no_hp = sanitizePhone_(form.no_hp);
    form.foto = sanitizeInput_(form.foto || '', 1000);
    form.status = sanitizeInput_(form.status || 'Aktif', 20);
    if (!form.nama) return { success: false, message: 'Nama petugas wajib diisi.' };

    if (form.isEdit === true || form.isEdit === 'true') {
      var d = sh.getDataRange().getValues();
      for (var i = 1; i < d.length; i++) {
        if (String(d[i][m['id_security']]) === String(form.id_security)) {
          sh.getRange(i + 1, m['nama'] + 1).setValue(form.nama);
          sh.getRange(i + 1, m['no_hp'] + 1).setNumberFormat('@').setValue("'" + form.no_hp);
          if (form.foto) sh.getRange(i + 1, m['foto'] + 1).setValue(form.foto);
          sh.getRange(i + 1, m['status'] + 1).setValue(form.status);
          logAction_(auth.username, 'UPDATE_SECURITY', 'Mengubah petugas ' + form.nama);
          return { success: true };
        }
      }
      return { success: false, message: 'Petugas tidak ditemukan.' };
    } else {
      var lastRow = sh.getLastRow();
      var idNum = lastRow > 1 ? parseInt(String(sh.getRange(lastRow, m['id_security'] + 1).getValue()).replace('SEC-', '')) + 1 : 1;
      if (isNaN(idNum)) idNum = lastRow;
      var newId = 'SEC-' + ('000' + idNum).slice(-3);
      var row = new Array(sh.getLastColumn()).fill('');
      row[m['id_security']] = newId;
      row[m['nama']] = form.nama;
      row[m['no_hp']] = "'" + form.no_hp;
      row[m['foto']] = form.foto || '';
      row[m['status']] = form.status;
      row[m['created_at']] = new Date();
      sh.appendRow(row);
      logAction_(auth.username, 'CREATE_SECURITY', 'Menambah petugas ' + form.nama);
      return { success: true, id: newId };
    }
  } catch (e) {
    return { success: false, message: e.message };
  } finally {
    lock.releaseLock();
  }
}

function deleteSecurityPetugas(token, id) {
  var auth = requireRole_(token, 'Admin');
  if (!auth.authorized) return auth;
  var sh = getAppSheet_('SecurityPetugas');
  if (!sh) return { success: false, message: 'Sheet tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var m = getColumnMap_(sh);
    var d = sh.getDataRange().getValues();
    for (var i = 1; i < d.length; i++) {
      if (String(d[i][m['id_security']]) === String(id)) {
        sh.deleteRow(i + 1);
        logAction_(auth.username, 'DELETE_SECURITY', 'Hapus petugas ' + id);
        return { success: true };
      }
    }
    return { success: false, message: 'Tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * FIX tanggal jadwal Security (mis. 30 Nov tercatat 29 Nov di sheet).
 * Penyebab: zona waktu script (Apps Script) berbeda dengan zona waktu spreadsheet, sehingga
 * Date "tengah hari" versi script bisa tampil sebagai hari sebelumnya di sheet.
 * Solusi: simpan satu waktu yang jatuh pada tanggal kalender YANG SAMA di kedua zona waktu.
 */
function securityDateValue_(dateKey) {
  var mt = String(dateKey || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!mt) return new Date(dateKey);
  var key = mt[1] + '-' + mt[2] + '-' + mt[3];
  var scriptTz = Session.getScriptTimeZone();
  var sheetTz = scriptTz;
  try { sheetTz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || scriptTz; } catch (e) {}
  var startA = Utilities.parseDate(key, scriptTz, 'yyyy-MM-dd').getTime();
  var startB = Utilities.parseDate(key, sheetTz, 'yyyy-MM-dd').getTime();
  var DAY = 86400000, lo = Math.max(startA, startB), hi = Math.min(startA, startB) + DAY;
  if (hi <= lo) return new Date(startA + 12 * 3600 * 1000);
  return new Date(Math.floor((lo + hi) / 2));
}
function securitySheetDateKey_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    var tz = Session.getScriptTimeZone();
    try { tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || tz; } catch (e) {}
    return Utilities.formatDate(value, tz, 'yyyy-MM-dd');
  }
  return auditDateKey_(value);
}
/** Opsional: jalankan sekali dari editor Apps Script untuk memperbaiki tanggal jadwal lama yang bergeser 1 hari di sheet. */
function perbaikiTanggalJadwalSecurity() {
  var sh = getAppSheet_('SecurityJadwal');
  if (!sh || sh.getLastRow() < 2) return 'Tidak ada data jadwal.';
  var m = getColumnMap_(sh), col = m['tanggal'];
  if (col === undefined) return 'Kolom TANGGAL tidak ditemukan.';
  var rng = sh.getRange(2, col + 1, sh.getLastRow() - 1, 1), vals = rng.getValues(), fixed = 0;
  for (var i = 0; i < vals.length; i++) {
    var v = vals[i][0];
    if (!(v instanceof Date) || isNaN(v.getTime())) continue;
    var appKey = auditDateKey_(v);              // tanggal yang tampil di aplikasi (benar)
    if (securitySheetDateKey_(v) !== appKey) { vals[i][0] = securityDateValue_(appKey); fixed++; }
  }
  if (fixed) rng.setValues(vals);
  return 'Tanggal jadwal diperbaiki: ' + fixed + ' baris.';
}

function getSecurityJadwal(token, filter) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return { success: false, data: [], message: auth.message };
  if (auth.role === 'Warga') return { success: false, data: [], message: 'Kalender Security hanya dapat dilihat pengurus dan petugas Security.' };
  var sh = getAppSheet_('SecurityJadwal');
  if (!sh) return { success: true, data: [] };
  var d = sh.getDataRange().getValues(), m = getColumnMap_(sh), a = [];
  var psh = getAppSheet_('SecurityPetugas'), pd = psh ? psh.getDataRange().getValues() : [], pm = psh ? getColumnMap_(psh) : {};
  var petugasById = {};
  for (var p = 1; p < pd.length; p++) {
    var pid = String(v2Cell_(pd[p], pm, 'ID_SECURITY', '') || '');
    if (pid) {
      petugasById[pid] = {
        nama: v2Cell_(pd[p], pm, 'NAMA', ''),
        no_hp: v2Cell_(pd[p], pm, 'NO_HP', v2Cell_(pd[p], pm, 'TELP', '')),
        foto: v2Cell_(pd[p], pm, 'FOTO', '')
      };
    }
  }
  for (var i = 1; i < d.length; i++) {
    var id = String(v2Cell_(d[i], m, 'ID_JADWAL', '') || '');
    if (!id || id.indexOf('__SHIFT_CONFIG__') === 0) continue;
    var tgl = auditDateKey_(v2Cell_(d[i], m, 'TANGGAL', ''));
    if (filter && filter.tahun && String(tgl).substring(0, 4) !== String(filter.tahun)) continue;
    if (filter && filter.bulan && String(tgl).substring(5, 7) !== String(filter.bulan)) continue;
    var securityId = String(v2Cell_(d[i], m, 'ID_SECURITY', '') || '');
    // Semua akun Security dapat melihat jadwal seluruh rekan kerja (read-only).
    var petugas = petugasById[securityId] || {};
    a.push({
      id_jadwal: id,
      id_security: securityId,
      tanggal: tgl,
      shift_code: v2Cell_(d[i], m, 'SHIFT_CODE', v2Cell_(d[i], m, 'SHIFT', '')),
      jam_mulai: securityShiftTime_(v2Cell_(d[i], m, 'SHIFT_CODE', v2Cell_(d[i], m, 'SHIFT', '')), 'start', v2Cell_(d[i], m, 'JAM_MULAI', '')),
      jam_selesai: securityShiftTime_(v2Cell_(d[i], m, 'SHIFT_CODE', v2Cell_(d[i], m, 'SHIFT', '')), 'end', v2Cell_(d[i], m, 'JAM_SELESAI', '')),
      keterangan: v2Cell_(d[i], m, 'KETERANGAN', ''),
      nama_security: petugas.nama || '',
      no_hp_security: petugas.no_hp || '',
      foto_security: petugas.foto || ''
    });
  }
  return { success: true, data: a };
}

function saveSecurityJadwal(token, form) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var sh = getAppSheet_('SecurityJadwal');
  if (!sh) return { success: false, message: 'Sheet Security Jadwal tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var m = getColumnMap_(sh);
    var shiftCode = String(form.shift_code || '').toUpperCase();
    var shiftCfg = getSecurityShiftConfig_()[shiftCode];
    if (!form.id_security || !form.tanggal || !shiftCfg) return { success: false, message: 'Petugas, tanggal, dan kode shift yang terdaftar wajib diisi.' };
    var shiftStart = shiftCfg.jam_mulai, shiftEnd = shiftCfg.jam_selesai;
    
    var namaPetugas = form.nama || '';
    if (!namaPetugas) {
      var psh = getAppSheet_('SecurityPetugas');
      if (psh) {
        var pd = psh.getDataRange().getValues(), pm = getColumnMap_(psh);
        for (var p = 1; p < pd.length; p++) {
          if (String(pd[p][pm['id_security']]) === String(form.id_security)) {
            namaPetugas = pd[p][pm['nama']];
            break;
          }
        }
      }
    }

    if (form.isEdit === true || form.isEdit === 'true') {
      var d = sh.getDataRange().getValues();
      for (var i = 1; i < d.length; i++) {
        if (String(d[i][m['id_jadwal']]) === String(form.id_jadwal)) {
          sh.getRange(i + 1, m['id_security'] + 1).setValue(form.id_security);
          if (m['nama'] !== undefined) sh.getRange(i + 1, m['nama'] + 1).setValue(namaPetugas);
          sh.getRange(i + 1, m['tanggal'] + 1).setValue(securityDateValue_(form.tanggal));
          sh.getRange(i + 1, m['shift_code'] + 1).setValue(shiftCode);
          sh.getRange(i + 1, m['jam_mulai'] + 1).setValue(shiftStart);
          sh.getRange(i + 1, m['jam_selesai'] + 1).setValue(shiftEnd);
          sh.getRange(i + 1, m['keterangan'] + 1).setValue(form.keterangan || '');
          logAction_(auth.username, 'UPDATE_JADWAL', 'Mengubah jadwal ' + form.id_jadwal);
          return { success: true };
        }
      }
      return { success: false, message: 'Jadwal tidak ditemukan.' };
    } else {
      var newId = 'JDW-' + Utilities.getUuid().slice(0, 8).toUpperCase();
      var row = new Array(sh.getLastColumn()).fill('');
      row[m['id_jadwal']] = newId;
      row[m['id_security']] = form.id_security;
      if (m['nama'] !== undefined) row[m['nama']] = namaPetugas;
      row[m['tanggal']] = securityDateValue_(form.tanggal);
      row[m['shift_code']] = shiftCode;
      row[m['jam_mulai']] = shiftStart;
      row[m['jam_selesai']] = shiftEnd;
      row[m['keterangan']] = form.keterangan || '';
      sh.appendRow(row);
      logAction_(auth.username, 'CREATE_JADWAL', 'Membuat jadwal ' + newId + ' untuk ' + namaPetugas);
      return { success: true, id: newId };
    }
  } catch (e) {
    return { success: false, message: e.message };
  } finally {
    lock.releaseLock();
  }
}

/** Simpan satu matriks jadwal bulanan. Sel kosong tidak dibuat sebagai record; O disimpan sebagai hari libur. */
function saveSecurityJadwalBulanan(token, payload) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    var year = Number(payload && payload.tahun), month = Number(payload && payload.bulan);
    if (!year || month < 1 || month > 12 || !Array.isArray(payload.jadwal)) return { success:false, message:'Periode atau data jadwal tidak valid.' };
    var days = new Date(year, month, 0).getDate();
    var staffSheet = getAppSheet_('SecurityPetugas'), scheduleSheet = getAppSheet_('SecurityJadwal'), attendanceSheet = getAppSheet_('SecurityAbsensi');
    if (!staffSheet || !scheduleSheet) return { success:false, message:'Sheet petugas atau jadwal tidak ditemukan.' };
    auditEnsureHeaders_(scheduleSheet, ['NAMA']);
    var sm = getColumnMap_(staffSheet), sd = staffSheet.getDataRange().getValues(), staff = {};
    for (var i=1;i<sd.length;i++) {
      var sid=String(v2Cell_(sd[i],sm,'ID_SECURITY','')||'');
      if (sid) staff[sid]={nama:String(v2Cell_(sd[i],sm,'NAMA','')||''), status:String(v2Cell_(sd[i],sm,'STATUS','Aktif')||'Aktif')};
    }
    var desired={}, desiredRows=[];
    payload.jadwal.forEach(function(item) {
      var sid=String(item.id_security||'').trim(), day=Number(item.tanggal), shift=String(item.shift_code||'').trim().toUpperCase();
      if (!sid || !shift) return;
      if (!staff[sid]) throw new Error('ID security tidak terdaftar: '+sid);
      if (day<1 || day>days || Math.floor(day)!==day) throw new Error('Tanggal tidak valid untuk '+sid+': '+day);
      if (!getSecurityShiftConfig_()[shift]) throw new Error('Kode shift tidak terdaftar: '+shift+'. Kelola kode shift terlebih dahulu.');
      var key=sid+'|'+day;
      if (desired[key]) throw new Error('Jadwal ganda untuk '+sid+' tanggal '+day+'.');
      var dateKey=year+'-'+('0'+month).slice(-2)+'-'+('0'+day).slice(-2);
      desired[key]={id_security:sid, day:day, shift:shift, dateKey:dateKey, nama:staff[sid].nama};
      desiredRows.push(desired[key]);
    });
    var map=getColumnMap_(scheduleSheet), data=scheduleSheet.getDataRange().getValues(), existing={}, attendanceIds={};
    if (attendanceSheet) {
      var am=getColumnMap_(attendanceSheet), ad=attendanceSheet.getDataRange().getValues();
      for (var a=1;a<ad.length;a++) { var aid=String(v2Cell_(ad[a],am,'ID_JADWAL','')||''); if(aid) attendanceIds[aid]=true; }
    }
    var monthPrefix=year+'-'+('0'+month).slice(-2), toDelete=[], dateFixes=[];
    for (var r=1;r<data.length;r++) {
      var oldDate=auditDateKey_(v2Cell_(data[r],map,'TANGGAL',''));
      if (String(oldDate).substring(0,7)!==monthPrefix) continue;
      var oldId=String(v2Cell_(data[r],map,'ID_JADWAL','')||''), oldSid=String(v2Cell_(data[r],map,'ID_SECURITY','')||''), oldShift=String(v2Cell_(data[r],map,'SHIFT_CODE','')||'').toUpperCase();
      var oldDay=Number(String(oldDate).substring(8,10)), keyOld=oldSid+'|'+oldDay, next=desired[keyOld];
      if (next && next.shift===oldShift) { if(next.saved) throw new Error('Terdapat jadwal duplikat untuk '+oldSid+' tanggal '+oldDay+'. Periksa SECURITY_JADWAL terlebih dahulu.'); next.keepId=oldId; next.existingRow=r+1; next.saved=true; if(securitySheetDateKey_(v2Cell_(data[r],map,'TANGGAL',''))!==next.dateKey) dateFixes.push({row:r+1,value:securityDateValue_(next.dateKey)}); }
      else if (attendanceIds[oldId]) throw new Error('Tidak dapat mengganti/menghapus jadwal '+oldSid+' tanggal '+oldDay+' karena sudah terhubung dengan absensi. Pertahankan shift tersebut atau selesaikan pemeriksaan absensinya terlebih dahulu.');
      else toDelete.push(r+1);
    }
    // Perbaiki tanggal baris yang dipertahankan bila di sheet tampil bergeser (nomor baris masih valid di titik ini).
    if (map['tanggal'] !== undefined) dateFixes.forEach(function(f){ scheduleSheet.getRange(f.row, map['tanggal']+1).setValue(f.value); });
    // Replace hanya data bulan terpilih. Baris dihapus dari bawah agar nomor baris stabil.
    toDelete.sort(function(a,b){return b-a;}).forEach(function(rowNum){scheduleSheet.deleteRow(rowNum);});
    var append=[];
    desiredRows.forEach(function(item){
      if(item.saved) return;
      var row=new Array(scheduleSheet.getLastColumn()).fill('');
      v2Set_(row,map,'ID_JADWAL','JDW-'+Utilities.getUuid().slice(0,8).toUpperCase());
      v2Set_(row,map,'ID_SECURITY',item.id_security); v2Set_(row,map,'NAMA',item.nama);
      v2Set_(row,map,'TANGGAL',securityDateValue_(item.dateKey));
      v2Set_(row,map,'SHIFT_CODE',item.shift);
      var shiftCfg=getSecurityShiftConfig_()[item.shift]||{};
      v2Set_(row,map,'JAM_MULAI',shiftCfg.jam_mulai||'');
      v2Set_(row,map,'JAM_SELESAI',shiftCfg.jam_selesai||'');
      v2Set_(row,map,'KETERANGAN','Jadwal bulanan'); append.push(row);
    });
    if(append.length) scheduleSheet.getRange(scheduleSheet.getLastRow()+1,1,append.length,append[0].length).setValues(append);
    logAction_(auth.username,'SAVE_JADWAL_BULANAN','Replace jadwal '+monthPrefix+' ('+desiredRows.length+' sel terisi).');
    return {success:true,message:'Jadwal '+monthPrefix+' berhasil disimpan. '+desiredRows.length+' sel terisi.',jumlah:desiredRows.length};
  } catch(e) { return {success:false,message:e.message||String(e)}; }
  finally { lock.releaseLock(); }
}

function deleteSecurityJadwal(token, id) {
  var auth = requireRole_(token, 'Admin');
  if (!auth.authorized) return auth;
  var sh = getAppSheet_('SecurityJadwal');
  if (!sh) return { success: false, message: 'Sheet tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var m = getColumnMap_(sh);
    var d = sh.getDataRange().getValues();
    for (var i = 1; i < d.length; i++) {
      if (String(d[i][m['id_jadwal']]) === String(id)) {
        sh.deleteRow(i + 1);
        logAction_(auth.username, 'DELETE_JADWAL', 'Hapus jadwal ' + id);
        return { success: true };
      }
    }
    return { success: false, message: 'Tidak ditemukan.' };
  } catch (e) {
    return { success: false, message: e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Shift Security yang relevan untuk absen pada waktu `now`:
 * semua shift bertanggal hari ini + shift lintas tengah malam bertanggal kemarin (mis. M 21:00-06:00).
 * Dengan begitu check-out setelah lewat tengah malam tetap tercatat pada tanggal shift dimulai.
 * Mengembalikan null bila sheet jadwal tidak ada.
 */
function securityShiftsForAbsen_(idSecurity, now) {
  var tz = Session.getScriptTimeZone();
  var todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  var yesterdayStr = Utilities.formatDate(new Date(now.getTime() - 24 * 60 * 60 * 1000), tz, 'yyyy-MM-dd');
  var nowMin = parseInt(Utilities.formatDate(now, tz, 'HH'), 10) * 60 + parseInt(Utilities.formatDate(now, tz, 'mm'), 10);
  var sh = getAppSheet_('SecurityJadwal');
  if (!sh) return null;
  var jm = getColumnMap_(sh), jd = sh.getDataRange().getValues(), out = [];
  function toMin(t) { var mt = String(t || '').match(/(\d{1,2}):(\d{2})/); return mt ? parseInt(mt[1], 10) * 60 + parseInt(mt[2], 10) : null; }
  for (var j = 1; j < jd.length; j++) {
    var id = String(v2Cell_(jd[j], jm, 'ID_JADWAL', '') || '');
    if (!id || id.indexOf('__SHIFT_CONFIG__') === 0) continue;
    if (String(v2Cell_(jd[j], jm, 'ID_SECURITY', '') || '').trim().toUpperCase() !== String(idSecurity || '').trim().toUpperCase()) continue;
    var tgl = auditDateKey_(v2Cell_(jd[j], jm, 'TANGGAL', ''));
    var isToday = tgl === todayStr, isYesterday = tgl === yesterdayStr;
    if (!isToday && !isYesterday) continue;
    var code = String(v2Cell_(jd[j], jm, 'SHIFT_CODE', v2Cell_(jd[j], jm, 'SHIFT', '')) || '').toUpperCase();
    var start = securityShiftTime_(code, 'start', v2Cell_(jd[j], jm, 'JAM_MULAI', ''));
    var end = securityShiftTime_(code, 'end', v2Cell_(jd[j], jm, 'JAM_SELESAI', ''));
    if (!start || !end) continue; // kode libur (O) tidak punya jam
    var sMin = toMin(start), eMin = toMin(end);
    var lintasHari = sMin !== null && eMin !== null && eMin <= sMin;
    if (isYesterday && !lintasHari) continue; // shift kemarin hanya relevan bila melewati tengah malam
    out.push({
      id_jadwal: id, tanggal: tgl, shift: code, jam_mulai: start, jam_selesai: end,
      isYesterday: isYesterday,
      stillInWindow: isYesterday ? (eMin !== null && nowMin <= eMin) : true
    });
  }
  out.sort(function (a, b) { return a.isYesterday === b.isYesterday ? 0 : (a.isYesterday ? -1 : 1); });
  return out;
}

/**
 * Menentukan ID_SECURITY milik akun Security yang sedang login.
 * 1) ID di DATA_USER dipakai bila ada di SECURITY_PETUGAS (huruf besar/kecil & spasi diabaikan).
 * 2) Bila kosong / tidak cocok: dicocokkan lewat nama lengkap atau username dengan kolom NAMA di
 *    SECURITY_PETUGAS, lalu tautan diperbaiki otomatis di DATA_USER (sekali saja).
 * Mengembalikan { id, nama, repaired, linked }.
 */
function securityResolveId_(auth) {
  var current = String(auth.id_security || '').trim();
  var psh = getAppSheet_('SecurityPetugas');
  if (!psh || psh.getLastRow() < 2) return { id: current, nama: '', repaired: false, linked: !!current };
  var pm = getColumnMap_(psh), pd = psh.getDataRange().getValues();
  function norm(x) { return String(x || '').toLowerCase().replace(/\s+/g, ' ').trim(); }
  var wanted = current.toUpperCase();
  var full = norm(v2Fullname_(auth.username)), uname = norm(auth.username);
  var exact = null, loose = [];
  for (var p = 1; p < pd.length; p++) {
    var id = String(v2Cell_(pd[p], pm, 'ID_SECURITY', '') || '').trim();
    if (!id) continue;
    var nama = String(v2Cell_(pd[p], pm, 'NAMA', '') || '');
    if (wanted && id.toUpperCase() === wanted) return { id: id, nama: nama, repaired: false, linked: true };
    var nn = norm(nama);
    if (!nn) continue;
    if (nn === full || nn === uname) { if (!exact) exact = { id: id, nama: nama }; }
    else if ((full.length >= 3 && (nn.indexOf(full) === 0 || full.indexOf(nn) === 0)) ||
             (uname.length >= 3 && (nn.indexOf(uname) === 0 || uname.indexOf(nn) === 0))) loose.push({ id: id, nama: nama });
  }
  var hit = exact || (loose.length === 1 ? loose[0] : null);
  if (!hit) return { id: current, nama: '', repaired: false, linked: false };
  try {
    var ush = getAppSheet_('Users');
    if (ush) {
      ensureUserColumns_(ush);
      var um = getColumnMap_(ush), ud = ush.getDataRange().getValues();
      for (var u = 1; u < ud.length; u++) {
        if (String(ud[u][um['username']]).toLowerCase().trim() === String(auth.username).toLowerCase().trim()) {
          ush.getRange(u + 1, um['id_security'] + 1).setValue(hit.id);
          break;
        }
      }
      publicCacheClear_(true);
      AUTH_MEMO_ = {};
      var al = getAppSheet_('AuditLog');
      if (al) al.appendRow([new Date(), auth.username, 'AUTO_LINK_SECURITY', ('Akun ditautkan otomatis ke ' + hit.id + ' (' + hit.nama + ')').substring(0, 500)]);
    }
  } catch (eLink) { Logger.log('Auto-link ID_SECURITY gagal: ' + eLink); }
  return { id: hit.id, nama: hit.nama, repaired: true, linked: true };
}

/**
 * Absensi mandiri Security.
 * idJadwal (opsional): shift yang dipilih petugas; bila kosong dipilih otomatis.
 */
function securityAbsenSelf(token, tipe, foto, idJadwal) {
  var auth = requireRole_(token, 'Security');
  if (!auth.authorized) return auth;
  var secLink = securityResolveId_(auth);
  if (!secLink.linked || !secLink.id) return { success: false, message: 'Akun Security belum terhubung ke data petugas (ID_SECURITY). Hubungi Admin.' };
  auth.id_security = secLink.id;
  if (!foto) return { success: false, message: 'Bukti foto wajib diunggah.' };
  tipe = String(tipe || '').toLowerCase();
  if (tipe !== 'checkin' && tipe !== 'checkout') return { success: false, message: 'Tipe absen tidak valid.' };

  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var now = new Date();
    var todayStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd');

    // Shift hari ini + shift lintas tengah malam dari kemarin (agar check-out dini hari tetap bisa).
    var jadwalHariIni = securityShiftsForAbsen_(auth.id_security, now);
    if (jadwalHariIni === null) return { success: false, message: 'Sheet SecurityJadwal tidak ditemukan.' };
    if (idJadwal) jadwalHariIni = jadwalHariIni.filter(function (x) { return String(x.id_jadwal) === String(idJadwal); });
    if (!jadwalHariIni.length) return { success: false, message: 'Anda tidak punya jadwal hari ini.' };

    var absenSheet = getAppSheet_('SecurityAbsensi');
    if (!absenSheet) return { success: false, message: 'Sheet SecurityAbsensi tidak ditemukan.' };
    var am = getColumnMap_(absenSheet);
    var ad = absenSheet.getDataRange().getValues();

    var absenByIdJadwal = {};
    for (var i = 1; i < ad.length; i++) {
      var idj = String(ad[i][am['id_jadwal']] || '');
      if (!idj) continue;
      absenByIdJadwal[idj] = { row: i + 1, data: ad[i] };
    }

    if (tipe === 'checkin') {
      var target = null;
      for (var k = 0; k < jadwalHariIni.length; k++) {
        var jj = jadwalHariIni[k];
        if (jj.isYesterday && !jj.stillInWindow) continue; // shift kemarin sudah lewat jamnya
        var ab = absenByIdJadwal[jj.id_jadwal];
        if (!ab || !ab.data[am['jam_checkin']]) { target = jj; break; }
      }
      if (!target) return { success: false, message: 'Semua shift hari ini sudah check-in.' };

      var existing = absenByIdJadwal[target.id_jadwal];
      if (existing) {
        absenSheet.getRange(existing.row, am['jam_checkin'] + 1).setValue(now);
        absenSheet.getRange(existing.row, am['foto_checkin'] + 1).setValue(foto);
      } else {
        var newId = 'ABS-' + Utilities.getUuid().slice(0, 8).toUpperCase();
        var row = new Array(absenSheet.getLastColumn()).fill('');
        row[am['id_absensi']] = newId;
        row[am['id_jadwal']] = target.id_jadwal;
        row[am['id_security']] = auth.id_security;
        row[am['tanggal']] = securityDateValue_(target.tanggal);
        row[am['jam_checkin']] = now;
        row[am['foto_checkin']] = foto;
        row[am['status']] = 'CHECKIN';
        absenSheet.appendRow(row);
      }
      logAction_(auth.username, 'SECURITY_CHECKIN', 'Self check-in shift ' + target.shift);

      // [v2.7] Notif ke Staff/Admin
      try {
        var namaSec = v2Fullname_(auth.username);
        ['Staff','Bendahara','Admin'].forEach(function(role) {
          notifCreate_({ targetRole: role, judul: 'Security Check-In', pesan: namaSec + ' check-in shift ' + target.shift + ' pukul ' + auditTimeText_(now) + '.', linkPage: 'security' });
        });
      } catch (eNotif) { Logger.log('Notif checkin error: ' + eNotif.message); }

      return { success: true, tipe: 'checkin', id_jadwal: target.id_jadwal, shift: target.shift, jam: auditTimeText_(now) };
    } else {
      var targetOut = null, existingOut = null;
      for (var k2 = 0; k2 < jadwalHariIni.length; k2++) {
        var jj2 = jadwalHariIni[k2];
        var ab2 = absenByIdJadwal[jj2.id_jadwal];
        if (ab2 && ab2.data[am['jam_checkin']] && !ab2.data[am['jam_checkout']]) { targetOut = jj2; existingOut = ab2; break; }
      }
      if (!targetOut) return { success: false, message: 'Tidak ada shift yang menunggu check-out.' };
      absenSheet.getRange(existingOut.row, am['jam_checkout'] + 1).setValue(now);
      absenSheet.getRange(existingOut.row, am['foto_checkout'] + 1).setValue(foto);
      absenSheet.getRange(existingOut.row, am['status'] + 1).setValue('SELESAI');
      logAction_(auth.username, 'SECURITY_CHECKOUT', 'Self check-out shift ' + targetOut.shift);

      // [v2.7] Notif ke Staff/Admin
      try {
        var namaSecOut = v2Fullname_(auth.username);
        ['Staff','Bendahara','Admin'].forEach(function(role) {
          notifCreate_({ targetRole: role, judul: 'Security Check-Out', pesan: namaSecOut + ' check-out shift ' + targetOut.shift + ' pukul ' + auditTimeText_(now) + '.', linkPage: 'security' });
        });
      } catch (eNotif) { Logger.log('Notif checkout error: ' + eNotif.message); }

      return { success: true, tipe: 'checkout', id_jadwal: targetOut.id_jadwal, shift: targetOut.shift, jam: auditTimeText_(now) };
    }
  } catch (e) {
    return { success: false, message: e.message };
  } finally {
    lock.releaseLock();
  }
}

function getSecuritySelfStatus(token) {
  var auth = requireRole_(token, 'Security');
  if (!auth.authorized) return auth;
  var secLink = securityResolveId_(auth);
  if (!secLink.linked || !secLink.id) return { success: true, data: [], linked: false, message: 'Akun Anda belum terhubung ke data petugas Security (ID_SECURITY). Hubungi Admin untuk menautkan akun ini.' };
  auth.id_security = secLink.id;

  var now = new Date();
  var todayStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd');

  var absenSheet = getAppSheet_('SecurityAbsensi');
  var shifts = securityShiftsForAbsen_(auth.id_security, now);
  if (shifts === null) return { success: true, data: [] };

  var namaPetugas = secLink.nama || '';

  var absenMap = {};
  if (absenSheet && absenSheet.getLastRow() > 1) {
    var am = getColumnMap_(absenSheet), ad = absenSheet.getDataRange().getValues();
    for (var i = 1; i < ad.length; i++) {
      var idj = String(v2Cell_(ad[i], am, 'ID_JADWAL', '') || '');
      if (!idj) continue;
      absenMap[idj] = {
        jam_checkin: v2Cell_(ad[i], am, 'JAM_CHECKIN', ''),
        jam_checkout: v2Cell_(ad[i], am, 'JAM_CHECKOUT', ''),
        foto_checkin: v2Cell_(ad[i], am, 'FOTO_CHECKIN', ''),
        foto_checkout: v2Cell_(ad[i], am, 'FOTO_CHECKOUT', '')
      };
    }
  }

  var result = [];
  shifts.forEach(function (sf) {
    var absen = absenMap[sf.id_jadwal] || {};
    // Shift kemarin (lintas tengah malam) hanya ditampilkan bila masih berjalan atau belum check-out.
    if (sf.isYesterday && !sf.stillInWindow && !(absen.jam_checkin && !absen.jam_checkout)) return;
    result.push({
      id_jadwal: sf.id_jadwal,
      tanggal: sf.tanggal,
      shift_code: sf.shift,
      jam_mulai: sf.jam_mulai,
      jam_selesai: sf.jam_selesai,
      nama_petugas: namaPetugas,
      jam_checkin: absen.jam_checkin ? auditTimeText_(absen.jam_checkin) : '',
      jam_checkout: absen.jam_checkout ? auditTimeText_(absen.jam_checkout) : '',
      foto_checkin: absen.foto_checkin || '',
      foto_checkout: absen.foto_checkout || '',
      sudah_checkin: !!absen.jam_checkin,
      sudah_checkout: !!absen.jam_checkout
    });
  });
  return { success: true, data: result, nama_petugas: namaPetugas, today: todayStr, linked: true };
}

function getSecurityAbsensi(token, filter) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return { success: false, data: [], message: auth.message };
  var sh = getAppSheet_('SecurityAbsensi');
  var jsh = getAppSheet_('SecurityJadwal');
  var psh = getAppSheet_('SecurityPetugas');
  if (!sh) return { success: true, data: [] };

  var d = sh.getDataRange().getValues(), m = getColumnMap_(sh);
  var jd = jsh ? jsh.getDataRange().getValues() : [], jm = jsh ? getColumnMap_(jsh) : {};
  var pd = psh ? psh.getDataRange().getValues() : [], pm = psh ? getColumnMap_(psh) : {};
  function cell(row, map, key) { var ix = map[String(key).toLowerCase()]; return ix === undefined ? '' : row[ix]; }
  function isoDateTime(value) {
    if (!value) return '';
    var dt = value instanceof Date ? value : new Date(value);
    return isNaN(dt.getTime()) ? String(value) : dt.toISOString();
  }
  var jadwalMap = {}, petugasMap = {};
  for (var j = 1; j < jd.length; j++) {
    var scheduleId = String(cell(jd[j], jm, 'id_jadwal') || '');
    if (scheduleId && scheduleId.indexOf('__SHIFT_CONFIG__') !== 0) jadwalMap[scheduleId] = jd[j];
  }
  for (var p = 1; p < pd.length; p++) {
    var securityId = String(cell(pd[p], pm, 'id_security') || '');
    if (securityId) petugasMap[securityId] = pd[p];
  }
  var a = [];
  for (var i = 1; i < d.length; i++) {
    var idAbsensi = cell(d[i], m, 'id_absensi');
    if (!idAbsensi) continue;
    var idJadwal = String(cell(d[i], m, 'id_jadwal') || '');
    var idSecurity = String(cell(d[i], m, 'id_security') || '');
    var jadwal = jadwalMap[idJadwal] || [], petugas = petugasMap[idSecurity] || [];
    var tgl = auditDateKey_(cell(d[i], m, 'tanggal'));
    if (filter && filter.tahun && String(tgl).substring(0, 4) !== String(filter.tahun)) continue;
    if (filter && filter.bulan && String(tgl).substring(5, 7) !== String(filter.bulan)) continue;
    var shiftCode = cell(jadwal, jm, 'shift_code') || cell(jadwal, jm, 'shift');
    var mulai = securityShiftTime_(shiftCode, 'start', cell(jadwal, jm, 'jam_mulai'));
    var selesai = securityShiftTime_(shiftCode, 'end', cell(jadwal, jm, 'jam_selesai'));
    a.push({
      id_absensi: idAbsensi, id_jadwal: idJadwal, id_security: idSecurity,
      nama_security: cell(petugas, pm, 'nama') || cell(d[i], m, 'nama') || 'Unknown',
      tanggal: tgl, shift_code: shiftCode || '',
      jam_shift: (mulai || '-') + ' - ' + (selesai || '-'),
      jam_checkin: isoDateTime(cell(d[i], m, 'jam_checkin')),
      foto_checkin: cell(d[i], m, 'foto_checkin') || '',
      jam_checkout: isoDateTime(cell(d[i], m, 'jam_checkout')),
      foto_checkout: cell(d[i], m, 'foto_checkout') || '',
      status: cell(d[i], m, 'status') || ''
    });
  }
  return { success: true, data: a };
}

/**
 * FIX: typo `getAppSheet` → `getAppSheet_` di getSecurityAbsensi.
 */
function getPublicSecurityOnDuty() {
  try {
    var psh = getAppSheet_('SecurityPetugas'), jsh = getAppSheet_('SecurityJadwal'), ash = getAppSheet_('SecurityAbsensi');
    if (!psh || !jsh) return { success: true, petugas: [], jadwal: [] };
    var pd = psh.getDataRange().getValues(), pm = getColumnMap_(psh), petugas = [];
    var petugasById = {};
    for (var i = 1; i < pd.length; i++) {
      var id = v2Cell_(pd[i], pm, 'ID_SECURITY', '');
      if (!id) continue;
      if (String(v2Cell_(pd[i], pm, 'STATUS', 'Aktif')).toUpperCase() !== 'AKTIF') continue;
      var obj = { id_security: id, nama: v2Cell_(pd[i], pm, 'NAMA', ''), no_hp: v2Cell_(pd[i], pm, 'NO_HP', v2Cell_(pd[i], pm, 'TELP', '')), foto: v2Cell_(pd[i], pm, 'FOTO', '') };
      petugas.push(obj); petugasById[String(id)] = obj;
    }
    var jd = jsh.getDataRange().getValues(), jm = getColumnMap_(jsh);
    var now = new Date(), nowMinutes = now.getHours() * 60 + now.getMinutes();
    var todayStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var yesterday = new Date(now.getTime() - 24 * 60 * 60 * 1000);
    var yesterdayStr = Utilities.formatDate(yesterday, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var absensiByJadwal = {};
    if (ash && ash.getLastRow() > 1) {
      var ad = ash.getDataRange().getValues(), am = getColumnMap_(ash);
      for (var a = 1; a < ad.length; a++) {
        var scheduleId = String(v2Cell_(ad[a], am, 'ID_JADWAL', '') || '');
        if (!scheduleId) continue;
        absensiByJadwal[scheduleId] = {
          checkin: auditTimeText_(v2Cell_(ad[a], am, 'JAM_CHECKIN', '')),
          checkout: auditTimeText_(v2Cell_(ad[a], am, 'JAM_CHECKOUT', ''))
        };
      }
    }
    function parseHHMM(str) {
      var m = String(str || '').match(/(\d{1,2}):(\d{2})/);
      if (!m) return null;
      return parseInt(m[1], 10) * 60 + parseInt(m[2], 10);
    }
    var jadwal = [];
    for (var j = 1; j < jd.length; j++) {
      var jid = String(v2Cell_(jd[j], jm, 'ID_JADWAL', '') || '');
      if (!jid) continue;
      var sidJ = String(v2Cell_(jd[j], jm, 'ID_SECURITY', '') || '');
      if (!petugasById[sidJ]) continue;
      var shiftCode = String(v2Cell_(jd[j], jm, 'SHIFT_CODE', v2Cell_(jd[j], jm, 'SHIFT', '')) || '').toUpperCase();
      if (shiftCode === 'O') continue;
      // Samakan jam shift publik dengan jadwal pada Menu Utama/getSecurityJadwal.
      var mulaiText = securityShiftTime_(shiftCode, 'start', v2Cell_(jd[j], jm, 'JAM_MULAI', ''));
      var selesaiText = securityShiftTime_(shiftCode, 'end', v2Cell_(jd[j], jm, 'JAM_SELESAI', ''));
      var dateText = auditDateKey_(v2Cell_(jd[j], jm, 'TANGGAL', ''));
      var mulai = parseHHMM(mulaiText), selesai = parseHHMM(selesaiText);
      if (mulai === null || selesai === null || !dateText) continue;
      var lintasHari = selesai <= mulai, sedangBertugas = false;
      if (!lintasHari) {
        if (dateText === todayStr && nowMinutes >= mulai && nowMinutes <= selesai) sedangBertugas = true;
      } else {
        if (dateText === todayStr && nowMinutes >= mulai) sedangBertugas = true;
        if (dateText === yesterdayStr && nowMinutes <= selesai) sedangBertugas = true;
      }
      if (!sedangBertugas) continue;
      var ab = absensiByJadwal[jid] || {};
      var sudahCheckin = !!ab.checkin, sudahCheckout = !!ab.checkout;
      jadwal.push({
        id_jadwal: jid, id_security: sidJ,
        nama_security: petugasById[sidJ].nama,
        no_hp_security: petugasById[sidJ].no_hp,
        foto_security: petugasById[sidJ].foto,
        tanggal: dateText, shift_code: shiftCode,
        jam_mulai: mulaiText, jam_selesai: selesaiText,
        sudah_checkin: sudahCheckin, sudah_checkout: sudahCheckout,
        sudah_absen: sudahCheckin, status_absensi: sudahCheckout ? 'SELESAI' : sudahCheckin ? 'SUDAH CHECK-IN' : 'BELUM CHECK-IN'
      });
    }
    var petugasAktif = [], seen = {};
    jadwal.forEach(function(jj) {
      if (!seen[jj.id_security]) {
        seen[jj.id_security] = true;
        var p = petugasById[jj.id_security];
        p.sudah_absen = !!jj.sudah_checkin;
        p.sudah_checkin = !!jj.sudah_checkin;
        p.sudah_checkout = !!jj.sudah_checkout;
        petugasAktif.push(p);
      }
    });
    return { success: true, petugas: petugasAktif, jadwal: jadwal, today: todayStr };
  } catch (e) {
    return { success: false, petugas: [], jadwal: [], message: e.message };
  }
}

// ==================== UPLOAD FILE ====================

function isAllowedUploadContent_(bytes, ext) {
  if (!bytes || !bytes.length) return false;
  function u(i) { return (bytes[i] + 256) % 256; }
  if (ext === 'jpg' || ext === 'jpeg') return bytes.length >= 3 && u(0) === 0xFF && u(1) === 0xD8 && u(2) === 0xFF;
  if (ext === 'png') return bytes.length >= 8 && [0x89,0x50,0x4E,0x47,0x0D,0x0A,0x1A,0x0A].every(function(v, i) { return u(i) === v; });
  if (ext === 'gif') return bytes.length >= 6 && String.fromCharCode(u(0),u(1),u(2),u(3),u(4),u(5)).match(/^GIF8[79]a$/) !== null;
  if (ext === 'webp') return bytes.length >= 12 && String.fromCharCode(u(0),u(1),u(2),u(3)) === 'RIFF' && String.fromCharCode(u(8),u(9),u(10),u(11)) === 'WEBP';
  if (ext === 'pdf') return bytes.length >= 5 && String.fromCharCode(u(0),u(1),u(2),u(3),u(4)) === '%PDF-';
  return false;
}

function getOrCreateFolder_(parent, name) {
  // Pencarian folder Drive berulang menambah waktu unggah; cache ID folder selama 6 jam.
  var cache = CacheService.getScriptCache();
  var key = 'UPLOAD_FOLDER_' + Utilities.base64EncodeWebSafe(String(parent.getId()) + '|' + String(name)).replace(/=+$/, '').substring(0, 180);
  var cachedId = cache.get(key);
  if (cachedId) {
    try { return DriveApp.getFolderById(cachedId); }
    catch (eCached) { cache.remove(key); }
  }
  var folders = parent.getFoldersByName(name);
  var folder = folders.hasNext() ? folders.next() : parent.createFolder(name);
  try { cache.put(key, folder.getId(), 21600); } catch (eCache) {}
  return folder;
}

function uploadFileToDrive(token, base64Data, fileName, mimeType, type) {
  if (!base64Data || typeof base64Data !== 'string') return { success: false, message: 'Data berkas kosong.' };
  // Upload tanpa sesi hanya dibuka untuk lampiran pengaduan publik.
  if (type !== 'Pengaduan') {
    var session = validateSession_(token);
    if (!session.valid) return { success: false, message: 'Autentikasi gagal.' };
  }
  var allowedTypes = ['Pemasukan', 'Pengeluaran', 'Aset', 'Pengaduan', 'Logo', 'Agenda', 'UMKM', 'UMKM_Foto', 'Tanda Tangan Pengurus', 'Kegiatan Lingkungan', 'Absensi Security'];
  if (allowedTypes.indexOf(type) === -1) return { success: false, message: 'Tipe folder tidak valid: ' + String(type || '-') };

  var safeName = String(fileName || '').replace(/[\\/\r\n\0]/g, '_').replace(/[^A-Za-z0-9._ -]/g, '_').substring(0, 100);
  var ext = safeName.indexOf('.') >= 0 ? safeName.split('.').pop().toLowerCase() : '';
  var mimeLower = String(mimeType || '').toLowerCase().split(';')[0].trim();
  var mimeByExt = {
    jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png',
    gif: 'image/gif', webp: 'image/webp', pdf: 'application/pdf'
  };
  if (!mimeByExt[ext] || mimeByExt[ext] !== mimeLower) {
    return { success: false, message: 'Kombinasi tipe file dan ekstensi tidak diizinkan.' };
  }
  try {
    var base64Part = base64Data.indexOf(',') !== -1 ? base64Data.split(',').pop() : base64Data;
    if (!/^[A-Za-z0-9+/=]+$/.test(base64Part)) return { success: false, message: 'Format data berkas tidak valid.' };
    var decoded = Utilities.base64Decode(base64Part);
    if (!decoded || decoded.length === 0) return { success: false, message: 'Berkas kosong atau tidak valid.' };
    if (decoded.length > 10 * 1024 * 1024) return { success: false, message: 'Ukuran file melebihi 10MB.' };
    if (!isAllowedUploadContent_(decoded, ext)) return { success: false, message: 'Isi file tidak sesuai dengan tipe file yang dikirim.' };

    var blob = Utilities.newBlob(decoded, mimeLower, safeName);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var rootFolder = DriveApp.getRootFolder();
    var appFolder = getOrCreateFolder_(rootFolder, ss.getName());
    var targetFolderName = (type === 'UMKM_Foto' || type === 'UMKM') ? 'UMKM' : (type === 'Tanda Tangan Pengurus' ? 'Tanda Tangan Pengurus' : type);
    var subFolder = getOrCreateFolder_(appFolder, targetFolderName);
    var file = subFolder.createFile(blob);
    // Tautan publik dipertahankan karena URL lampiran dipakai pada halaman layanan.
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
    catch (shareErr) { Logger.log('Gagal sharing: ' + shareErr.toString()); }
    return { success: true, url: file.getUrl() };
  } catch (e) {
    Logger.log('Upload gagal: ' + e.toString());
    return { success: false, message: 'Gagal memproses unggahan. Periksa format dan ukuran file.' };
  }
}

function uploadLogo(token, base64Data, fileName, mimeType) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  if (!base64Data) return { success: false, message: 'File logo kosong.' };
  var res = uploadFileToDrive(token, base64Data, fileName, mimeType, 'Logo');
  if (!res.success) return res;
  var saveRes = saveSettingsData(token, { LOGO_URL: res.url });
  if (!saveRes.success) return { success: false, message: 'Logo terunggah tapi gagal disimpan ke pengaturan: ' + saveRes.message };
  logAction_(auth.username, 'UPDATE_LOGO', 'Memperbarui logo universal.');
  return { success: true, url: res.url };
}

/** Upload logo menu (sidebar) / ikon tab browser — terpisah dari Logo Universal. kind: 'menu' | 'tab'. */
function brandIconKey_(kind) {
  return kind === 'tab' ? 'FAVICON_URL' : (kind === 'menu' ? 'MENU_LOGO_URL' : '');
}

function uploadBrandIcon(token, base64Data, fileName, mimeType, kind) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var key = brandIconKey_(kind);
  if (!key) return { success: false, message: 'Jenis ikon tidak dikenal.' };
  if (!base64Data) return { success: false, message: 'File gambar kosong.' };
  var res = uploadFileToDrive(token, base64Data, fileName || (kind === 'tab' ? 'ikon-tab.png' : 'logo-menu.png'), mimeType || 'image/png', 'Logo');
  if (!res.success) return res;
  var payload = {}; payload[key] = res.url;
  var saveRes = saveSettingsData(token, payload);
  if (!saveRes.success) return { success: false, message: 'Gambar terunggah tapi gagal disimpan ke pengaturan: ' + saveRes.message };
  logAction_(auth.username, kind === 'tab' ? 'UPDATE_IKON_TAB' : 'UPDATE_LOGO_MENU', kind === 'tab' ? 'Memperbarui ikon tab browser.' : 'Memperbarui logo menu sidebar.');
  return { success: true, url: res.url, kind: kind };
}

function resetBrandIcon(token, kind) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var key = brandIconKey_(kind);
  if (!key) return { success: false, message: 'Jenis ikon tidak dikenal.' };
  var payload = {}; payload[key] = '';
  var saveRes = saveSettingsData(token, payload);
  if (!saveRes.success) return saveRes;
  logAction_(auth.username, kind === 'tab' ? 'RESET_IKON_TAB' : 'RESET_LOGO_MENU', kind === 'tab' ? 'Menghapus ikon tab khusus.' : 'Menghapus logo menu khusus.');
  return { success: true, kind: kind };
}

// ==================== FUNGSI PUBLIK (INDEX.HTML) ====================

// ==================== DATA PUBLIK & RINGKASAN (VERSI RINGAN) ====================
// Semua statistik halaman depan & Portal Informasi dihitung dari SATU kali baca per sheet
// (sheet fisik KAS_ALL_* dan DATA_WARGA), tanpa membangun objek "view virtual" dan tanpa
// memanggil fungsi publik yang sama berulang kali.

/** Ringkasan buku kas BULANAN pada bulan berjalan: total masuk/keluar (cash/bank), rumah yang sudah bayar IPL, 5 pengeluaran terbaru. */
function cashBulananSnapshot_() {
  var now = new Date(), mo = now.getMonth() + 1, yr = now.getFullYear();
  var monthUpper = CASH_MONTHS_ID_[now.getMonth()].toUpperCase(), monthKey = MONTH_KEYS_[now.getMonth()], yearStr = String(yr);
  var snap = { pemasukan: 0, pemasukanCash: 0, pemasukanBank: 0, pengeluaran: 0, pengeluaranCash: 0, pengeluaranBank: 0, paid: {}, recent: [] };
  var recent = [];
  cashViewSourceSheets_({ kind: 'BULANAN' }).forEach(function(sh) {
    if (sh.getLastRow() < 2) return;
    var src = cashSheetData_(sh), d = src.values, m = src.map;
    var g = function(r, key) { return m[key] === undefined ? '' : d[r][m[key]]; };
    for (var r = 1; r < d.length; r++) {
      if (!String(g(r, 'ID_TRX') || '').trim()) continue;
      var typ = String(g(r, 'JENIS_TRANSAKSI') || '').toUpperCase();
      if (typ === 'MASUK' || typ === 'PENYESUAIAN') {
        var st = String(g(r, 'STATUS_PEMBAYARAN') || '').trim().toUpperCase();
        if (!(st === '' || st === 'SUDAH TERVERIFIKASI' || st === 'SUDAH VERIFIKASI')) continue;
        if (cashDateMatchesPeriod_(g(r, 'TANGGAL'), mo, yr) && !cashIsMutasiPindahDana_(g(r, 'KATEGORI'), g(r, 'CODE'))) {
          var amt = Number(g(r, 'KREDIT') || 0);
          snap.pemasukan += amt;
          if (String(g(r, 'METODE_PEMBAYARAN') || '').toLowerCase() === 'tunai') snap.pemasukanCash += amt; else snap.pemasukanBank += amt;
        }
        var blok = normHouseKey_(g(r, 'BLOK_RUMAH')), no = normHouseKey_(g(r, 'NO_RUMAH'));
        var mn = String(g(r, 'BULAN_IURAN') || '').trim().toUpperCase(), yy = String(g(r, 'TAHUN_IURAN') || '').trim();
        if (yy === yearStr && (mn === monthUpper || mn === monthKey)) {
          if (blok && no) snap.paid[blok + '|' + no] = true;
        }
      } else if (typ === 'KELUAR') {
        var amount = Number(g(r, 'DEBIT') || 0), rawDate = g(r, 'TANGGAL');
        if (cashDateMatchesPeriod_(rawDate, mo, yr) && !cashIsMutasiPindahDana_(g(r, 'KATEGORI'), g(r, 'CODE'))) {
          snap.pengeluaran += amount;
          if (String(g(r, 'METODE_PEMBAYARAN') || '').toLowerCase() === 'tunai') snap.pengeluaranCash += amount; else snap.pengeluaranBank += amount;
        }
        var purpose = String(g(r, 'KETERANGAN') || '');
        if ((purpose || amount) && !cashIsMutasiPindahDana_(g(r, 'KATEGORI'), g(r, 'CODE'))) {
          recent.push({
            _t: (rawDate instanceof Date ? rawDate.getTime() : new Date(rawDate).getTime()) || 0, _r: r,
            keperluan: purpose, jumlah: amount, tanggal: rawDate ? safeDateFormat_(rawDate) : '',
            kategori: g(r, 'KATEGORI') || '', bukti: g(r, 'BUKTI_PEMBAYARAN') || ''
          });
        }
      }
    }
  });
  recent.sort(function(a, b) { return (a._t - b._t) || (a._r - b._r); });
  recent.reverse();
  snap.recent = recent.slice(0, 5).map(function(x) { delete x._t; delete x._r; return x; });
  return snap;
}

/** Statistik warga (jumlah, gender, status tinggal, rentang usia) + daftar KK aktif — satu kali loop. */
function publicWargaAggregate_(rawWarga, mapW) {
  if (!rawWarga) {
    var wsh = getAppSheet_('Warga');
    rawWarga = wsh ? wsh.getDataRange().getValues() : [];
    mapW = getColumnMap_(rawWarga);
  }
  var ws = { totalWarga: 0, totalLakiLaki: 0, totalPerempuan: 0, totalKK: 0, totalMenetap: 0, totalTidakMenetap: 0, totalKontrak: 0 };
  var age = { balita: 0, anak: 0, remaja: 0, dewasa: 0, lansia: 0 };
  var activeKK = {}, activeHeads = {}, today = new Date();
  var col = function(k) { return mapW[k]; };
  for (var w = 1; w < rawWarga.length; w++) {
    var row = rawWarga[w];
    var statusRaw = col('status_warga') !== undefined ? String(row[col('status_warga')] || '').trim().toUpperCase() : 'AKTIF';
    if (!statusRaw || statusRaw === 'AKTIF') {
      ws.totalWarga++;
      var gender = col('jenis_kelamin') !== undefined ? String(row[col('jenis_kelamin')] || '').trim().toLowerCase() : '';
      if (gender === 'laki-laki' || gender === 'laki laki') ws.totalLakiLaki++;
      if (gender === 'perempuan') ws.totalPerempuan++;
      var position = col('posisi_keluarga') !== undefined ? String(row[col('posisi_keluarga')] || '').trim().toLowerCase() : '';
      if (position.indexOf('kepala') !== -1 || position.indexOf('kk') !== -1) {
        var headId = col('id_warga') !== undefined ? String(row[col('id_warga')] || '').trim() : '';
        if (headId) activeHeads[headId] = true;
        var blokKK = col('blok_rumah') !== undefined ? String(row[col('blok_rumah')] || '').trim() : '';
        var noKK = col('no_rumah') !== undefined ? String(row[col('no_rumah')] || '').trim() : '';
        if (blokKK && noKK) activeKK[normHouseKey_(blokKK) + '|' + normHouseKey_(noKK)] = true;
        else activeKK['__UNMATCHED_HEAD__' + w] = true; // KK tanpa alamat lengkap tetap dihitung, tidak dicocokkan ke pembayaran
      }
      var stay = normalizeStay_(row[col('status_tinggal')]);
      if (stay === 'MENETAP') ws.totalMenetap++;
      else if (stay === 'TIDAK MENETAP') ws.totalTidakMenetap++;
      else if (stay === 'KONTRAK') ws.totalKontrak++;
    }
    // rentang usia: status kosong dianggap Aktif
    var stAge = String(row[col('status_warga')] || 'Aktif').toUpperCase();
    if (stAge === 'AKTIF') {
      var tgl = row[col('tanggal_lahir')];
      if (tgl) {
        var birth = new Date(tgl);
        if (!isNaN(birth.getTime())) {
          var umur = today.getFullYear() - birth.getFullYear();
          var dm = today.getMonth() - birth.getMonth();
          if (dm < 0 || (dm === 0 && today.getDate() < birth.getDate())) umur--;
          if (umur >= 0 && umur <= 5) age.balita++;
          else if (umur >= 6 && umur <= 12) age.anak++;
          else if (umur >= 13 && umur <= 17) age.remaja++;
          else if (umur >= 18 && umur <= 59) age.dewasa++;
          else if (umur >= 60) age.lansia++;
        }
      }
    }
  }
  ws.totalKK = Object.keys(activeKK).length;
  return { wargaStats: ws, ageStats: age, activeKK: activeKK, activeHeads: activeHeads };
}

/** Status iuran bulan berjalan per KK (cocokkan BLOK+NO_RUMAH). */
function publicIuranStatus_(snap, activeKK, activeHeads) {
  var now = new Date(), year = String(now.getFullYear()), mon = MONTH_KEYS_[now.getMonth()], monLower = mon.toLowerCase();
  var heads = activeHeads || {}, keys = Object.keys(heads), paidByWarga = {};
  // Samakan sumber dan aturan status dengan Rekap Iuran: nilai LUNAS di REKAP_IURAN
  // atau transaksi terverifikasi pada sheet Iuran untuk ID_WARGA dan bulan yang sama.
  try {
    var rekapSheet = getAppSheet_('Rekap_Iuran');
    if (rekapSheet && rekapSheet.getLastRow() > 1) {
      var rekapData = rekapSheet.getDataRange().getValues(), rekapMap = getColumnMap_(rekapSheet), rekapRowsById = {};
      for (var r = 1; r < rekapData.length; r++) {
        if (String(rekapData[r][rekapMap['tahun']] || '') !== year) continue;
        var rekapId = String(rekapData[r][rekapMap['id_warga']] || '').trim();
        if (rekapId) rekapRowsById[rekapId] = rekapData[r]; // mengikuti baris terakhir per ID_WARGA seperti v2GetRekapIuran
      }
      Object.keys(rekapRowsById).forEach(function(rekapId) {
        var rekapStatus = rekapMap[monLower] !== undefined ? rekapRowsById[rekapId][rekapMap[monLower]] : '';
        if (rekapStatus === true || String(rekapStatus || '').trim().toUpperCase() === 'LUNAS') paidByWarga[rekapId] = true;
      });
    }
  } catch (eRekapStatus) { Logger.log('Status iuran dari REKAP_IURAN: ' + eRekapStatus.message); }
  try {
    var iuranSheet = getAppSheet_('Iuran');
    if (iuranSheet && iuranSheet.getLastRow() > 1) {
      var iuranData = iuranSheet.getDataRange().getValues(), iuranMap = getColumnMap_(iuranSheet);
      for (var i = 1; i < iuranData.length; i++) {
        var trxStatus = String(iuranData[i][iuranMap['status_pembayaran']] || '').trim().toUpperCase();
        if (trxStatus && trxStatus !== 'MENUNGGU VERIFIKASI' && trxStatus !== 'SUDAH TERVERIFIKASI' && trxStatus !== 'SUDAH VERIFIKASI') continue;
        if (trxStatus === 'MENUNGGU VERIFIKASI') continue;
        var idWarga = String(iuranData[i][iuranMap['id_warga']] || '').trim();
        var trxYear = String(iuranData[i][iuranMap['tahun_iuran']] || '');
        var trxMonth = String(iuranData[i][iuranMap['bulan_iuran']] || '').trim().toUpperCase();
        trxMonth = MONTH_ALIAS_[trxMonth] || trxMonth;
        if (idWarga && trxYear === year && trxMonth === mon) paidByWarga[idWarga] = true;
      }
    }
  } catch (eIuranStatus) { Logger.log('Status iuran dari sheet Iuran: ' + eIuranStatus.message); }
  var sudah = 0;
  if (keys.length) keys.forEach(function(id) { if (paidByWarga[id]) sudah++; });
  else {
    // Fallback kompatibilitas bila agregat kepala keluarga tidak tersedia.
    keys = Object.keys(activeKK || {});
    keys.forEach(function(k) { if (snap && snap.paid && snap.paid[k]) sudah++; });
  }
  var total = keys.length;
  return { bulan: CASH_MONTHS_ID_[now.getMonth()] + ' ' + year, totalKK: total,
    sudahBayar: sudah, belumBayar: Math.max(0, total - sudah), persen: total ? Math.round(sudah / total * 100) : 0 };
}

/** Data publik halaman depan (keuangan, penduduk, usia, aset). Di-cache singkat; cache dibuang otomatis saat ada perubahan data. */
function getPublicFinancialAndAssetData() {
  return publicCached_('fin', PUB_CACHE_TTL_, function() {
    var snap = cashBulananSnapshot_();
    var agg = publicWargaAggregate_();

    var asetSheet = getAppSheet_('Aset');
    var rawAset = asetSheet ? asetSheet.getDataRange().getValues() : [];
    var mapAs = getColumnMap_(rawAset);
    var assets = [];
    for (var x = 1; x < rawAset.length; x++) {
      var total = Number(mapAs['jumlah_total'] !== undefined ? rawAset[x][mapAs['jumlah_total']] : 0);
      var available = Number(mapAs['jumlah_tersedia'] !== undefined ? rawAset[x][mapAs['jumlah_tersedia']] : total);
      assets.push({
        nama_barang: mapAs['nama_barang'] !== undefined ? rawAset[x][mapAs['nama_barang']] : '',
        kategori: mapAs['kategori'] !== undefined ? rawAset[x][mapAs['kategori']] : '',
        total: total, jumlah: total, tersedia: available,
        kondisi: mapAs['kondisi_fisik'] !== undefined ? rawAset[x][mapAs['kondisi_fisik']] : (mapAs['kondisi'] !== undefined ? rawAset[x][mapAs['kondisi']] : '')
      });
    }

    var runBal = cashRunningBalance_('BULANAN');
    return {
      success: true,
      financials: {
        totalSaldo: runBal.cash + runBal.bank,
        totalPemasukan: snap.pemasukan,
        totalPengeluaran: snap.pengeluaran,
        saldoCash: runBal.cash,
        saldoBank: runBal.bank,
        recentPengeluaran: snap.recent,
        iuranStatus: publicIuranStatus_(snap, agg.activeKK, agg.activeHeads)
      },
      wargaStats: agg.wargaStats,
      ageStats: agg.ageStats,
      assets: assets
    };
  });
}

// ==================== MUTASI PINDAH DANA ====================
// Pindah dana antar akun (Cash <-> Bank) tercatat sebagai 1 pemasukan + 1 pengeluaran berkategori
// "MUTASI PINDAH DANA" (kode 33). Itu bukan pemasukan/pengeluaran riil, jadi disembunyikan dari
// Laporan Bulanan (ringkasan & rincian). Data di sheet dibiarkan apa adanya.
// Cetak PDF Arus Kas juga menyembunyikannya (sama seperti Laporan Bulanan).
var PDF_ARUS_KAS_SEMBUNYIKAN_MUTASI_ = true;
function cashIsMutasiPindahDana_(kategori, code) {
  var k = String(kategori || '').toUpperCase().replace(/\s+/g, ' ').trim();
  if (k.indexOf('MUTASI') >= 0 && k.indexOf('PINDAH') >= 0) return true;
  return String(code === undefined || code === null ? '' : code).trim() === '33' && k.indexOf('MUTASI') >= 0;
}

// ---------------------------------------------------------------------------
// PASANGAN OTOMATIS MUTASI PINDAH DANA
// Setiap transaksi kategori MUTASI PINDAH DANA (Tunai <-> Transfer) kini selalu tercatat
// BERPASANGAN: baris sumber di buku metode yang dipilih + baris lawan di buku metode sebaliknya
// (pengeluaran Tunai => pemasukan Transfer, dst). Berlaku untuk Arus Kas Bulanan & Project.
// Baris lawan memakai ID = ID sumber + '-MT' sehingga penghapusan salah satu ikut menghapus pasangannya.
// ---------------------------------------------------------------------------
/**
 * Stempel waktu transaksi. Input tanggal dari form hanya "yyyy-MM-dd" (tanpa jam), sehingga transaksi pada hari yang sama
 * tidak bisa diurutkan. Fungsi ini menggabungkan tanggal pilihan dengan JAM SAAT INPUT (zona waktu spreadsheet),
 * sehingga urutan di sheet, tabel aplikasi, dan PDF mengikuti waktu pencatatan. Nilai yang sudah memuat jam dibiarkan.
 */
function cashStampTanggal_(value) {
  var tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), now = new Date();
  var hms = Utilities.formatDate(now, tz, 'HH:mm:ss');
  var raw = value instanceof Date ? '' : String(value || '').trim();
  if (value instanceof Date && !isNaN(value.getTime())) {
    // Date murni tengah malam (zona spreadsheet) atau 00:00 UTC (hasil new Date('yyyy-MM-dd')) dianggap tanpa jam.
    var hm = Utilities.formatDate(value, tz, 'HH:mm:ss');
    var utc = Utilities.formatDate(value, 'UTC', 'HH:mm:ss');
    if (hm !== '00:00:00' && utc !== '00:00:00') return value;
    return Utilities.parseDate(Utilities.formatDate(value, hm === '00:00:00' ? tz : 'UTC', 'yyyy-MM-dd') + ' ' + hms, tz, 'yyyy-MM-dd HH:mm:ss');
  }
  if (/^\d{4}-\d{2}-\d{2}$/.test(raw)) return Utilities.parseDate(raw + ' ' + hms, tz, 'yyyy-MM-dd HH:mm:ss');
  if (raw) { var p = new Date(raw); if (!isNaN(p.getTime())) return cashStampTanggal_(p); }
  return now;
}
function cashMutasiMetode_(v) {
  var s = String(v || '').trim().toUpperCase();
  if (s === 'TUNAI' || s === 'CASH') return 'TUNAI';
  if (s === 'TRANSFER' || s === 'BANK') return 'TRANSFER';
  return '';
}
function cashMutasiLabel_(m) { return m === 'TUNAI' ? 'Tunai' : 'Transfer'; }
function cashMutasiPairId_(id) { return String(id) + '-MT'; }

/** Tulis baris lawan. arah = arah baris SUMBER ('KELUAR' | 'MASUK'). d = {id, tanggal(Date), kategori, keterangan, metode, nominal, username, fullname, bukti, bukti_kegiatan}. */
function cashMutasiTulisPasangan_(kind, arah, d) {
  var asal = cashMutasiMetode_(d.metode);
  if (!asal) throw new Error('Metode pembayaran mutasi pindah dana harus Tunai atau Transfer.');
  var lawan = asal === 'TUNAI' ? 'TRANSFER' : 'TUNAI';
  var pid = cashMutasiPairId_(d.id);
  var tgl = d.tanggal instanceof Date && !isNaN(d.tanggal.getTime()) ? d.tanggal : new Date();
  var ket = 'Mutasi pindah dana dari ' + (arah === 'KELUAR' ? cashMutasiLabel_(asal) + ' ke ' + cashMutasiLabel_(lawan) : cashMutasiLabel_(lawan) + ' ke ' + cashMutasiLabel_(asal));
  if (d.keterangan) ket += ' - ' + d.keterangan;
  var metodeLawan = cashMutasiLabel_(lawan);
  var kat = d.kategori || 'MUTASI PINDAH DANA';
  var bulan = CASH_MONTHS_ID_[tgl.getMonth()], tahun = String(tgl.getFullYear());
  var cfg, vals;
  if (arah === 'KELUAR') {            // sumber = pengeluaran -> pasangan = pemasukan di metode lawan
    var codeIn = kind === 'PROJECT' ? getProjectCode_(kat, 'Pemasukan') : (getMappingKodeTransaksi_('Pemasukan')[String(kat).toUpperCase()] || '');
    if (kind === 'BULANAN') {
      cfg = CASH_VIEWS_.Iuran;
      vals = { ID_TRX_MASUK: pid, USERNAME: d.username, ID_WARGA: '', NAMA_WARGA: 'MUTASI PINDAH DANA', STATUS_TINGGAL: '-', BLOK_RUMAH: '-', NO_RUMAH: '-',
        TANGGAL: tgl, KATEGORI: kat, BULAN_IURAN: bulan, TAHUN_IURAN: tahun, KETERANGAN: ket, METODE_PEMBAYARAN: metodeLawan,
        KREDIT: d.nominal, CODE: codeIn || 33, BUKTI_PEMBAYARAN: d.bukti || '', STATUS_PEMBAYARAN: 'SUDAH TERVERIFIKASI' };
    } else {
      cfg = CASH_VIEWS_.KasMasukProject;
      vals = { ID_TRX_PRJ_MASUK: pid, USERNAME: d.username, ID_WARGA: '', NAMA_WARGA: 'MUTASI PINDAH DANA', STATUS_TINGGAL: '-', BLOK_RUMAH: '-', NO_RUMAH: '-',
        TAHUN: tahun, BULAN: bulan, TANGGAL_PEMBAYARAN: tgl, KATEGORI: kat, KETERANGAN: ket, CREDIT: d.nominal, METODE: metodeLawan,
        CODE: codeIn || 33, BUKTI: d.bukti || '', VERIFIKASI_ADMIN: PROJECT_ST_OK_, STATUS_PEMBAYARAN: PROJECT_ST_OK_ };
    }
  } else {                            // sumber = pemasukan -> pasangan = pengeluaran di metode lawan
    var codeOut = kind === 'PROJECT' ? getProjectCode_(kat, 'Pengeluaran') : (getMappingKodeTransaksi_('Pengeluaran')[String(kat).toUpperCase()] || '');
    if (kind === 'BULANAN') {
      cfg = CASH_VIEWS_.Kas_Keluar;
      vals = { ID_TRX_KELUAR: pid, USERNAME: d.username, TANGGAL: tgl, KATEGORI: kat, KETERANGAN: ket, METODE_PEMBAYARAN: metodeLawan,
        DEBIT: d.nominal, CODE: codeOut || 33, BUKTI_PEMBAYARAN: d.bukti || '', BUKTI_KEGIATAN: d.bukti_kegiatan || '', STATUS_PEMBAYARAN: 'SUDAH TERVERIFIKASI' };
    } else {
      cfg = CASH_VIEWS_.KasKeluarProject;
      vals = { ID_TRX_PRJ_KELUAR: pid, USERNAME: d.username, TANGGAL: tgl, KATEGORI: kat, KETERANGAN: ket, QTY: 1, METODE_PEMBAYARAN: metodeLawan,
        DEBIT: d.nominal, CODE: codeOut || 33, BUKTI_PEMBAYARAN: d.bukti || '', BUKTI_KEGIATAN: d.bukti_kegiatan || '' };
    }
  }
  cashWriteVirtualRow_(cfg, vals);
  return pid;
}

/** Hapus baris (berdasarkan ID_TRX) dari buku Tunai/Transfer. onlyMutasi=true: hanya bila kategorinya mutasi pindah dana. */
function cashMutasiHapusById_(kind, id, onlyMutasi) {
  id = String(id || '').trim(); if (!id) return 0;
  var touched = [], n = 0;
  cashViewSourceSheets_({ kind: kind }).forEach(function(sh) {
    if (sh.getLastRow() < 2) return;
    var d = sh.getDataRange().getValues(), m = cashPhysicalColumnMap_(sh), hit = false;
    for (var r = d.length - 1; r >= 1; r--) {
      if (String(d[r][m.ID_TRX] || '').trim() !== id) continue;
      if (onlyMutasi && !cashIsMutasiPindahDana_(m.KATEGORI === undefined ? '' : d[r][m.KATEGORI], m.CODE === undefined ? '' : d[r][m.CODE])) continue;
      sh.deleteRow(r + 1); hit = true; n++;
    }
    if (hit) touched.push(sh.getName());
  });
  if (n) { cashInvalidate_(); rebuildAllCashBalances_(touched); }
  return n;
}

/**
 * UTILITAS EDITOR (jalankan manual dari editor Apps Script, bukan dari aplikasi).
 * Mencari transaksi MUTASI PINDAH DANA lama yang belum punya pasangan di metode sebaliknya
 * (sama tanggal & nominal, jenis berlawanan). cekPasanganMutasiLama() hanya MELAPORKAN (lihat Execution log);
 * lengkapiPasanganMutasiLama() membuat baris pasangan yang kurang. Transaksi yang sudah berpasangan tidak disentuh.
 */
function cekPasanganMutasiLama() { return mutasiLamaProses_(false); }
function lengkapiPasanganMutasiLama() { return mutasiLamaProses_(true); }
function mutasiLamaProses_(apply) {
  var tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), report = [], dibuat = 0;
  ['BULANAN', 'PROJECT'].forEach(function(kind) {
    var rows = [], ids = {};
    cashViewSourceSheets_({ kind: kind }).forEach(function(sh) {
      if (sh.getLastRow() < 2) return;
      var d = sh.getDataRange().getValues(), m = cashPhysicalColumnMap_(sh);
      for (var r = 1; r < d.length; r++) {
        var id = String(d[r][m.ID_TRX] || '').trim(); if (!id) continue;
        ids[id] = true;
        var typ = String(d[r][m.JENIS_TRANSAKSI] || '').toUpperCase();
        if (typ !== 'MASUK' && typ !== 'KELUAR') continue;
        if (!cashIsMutasiPindahDana_(m.KATEGORI === undefined ? '' : d[r][m.KATEGORI], m.CODE === undefined ? '' : d[r][m.CODE])) continue;
        var met = cashMutasiMetode_(d[r][m.METODE_PEMBAYARAN]), tg = new Date(d[r][m.TANGGAL]);
        if (!met || isNaN(tg.getTime())) { report.push(kind + ' ' + id + ': metode/tanggal tidak valid, dilewati'); continue; }
        rows.push({ id: id, typ: typ, met: met, tgl: tg, key: Utilities.formatDate(tg, tz, 'yyyy-MM-dd'), nom: Number(typ === 'MASUK' ? d[r][m.KREDIT] : d[r][m.DEBIT]) || 0,
          kat: String(d[r][m.KATEGORI] || 'MUTASI PINDAH DANA'), ket: m.KETERANGAN === undefined ? '' : String(d[r][m.KETERANGAN] || ''),
          bukti: m.BUKTI_PEMBAYARAN === undefined ? '' : String(d[r][m.BUKTI_PEMBAYARAN] || ''), user: m.USERNAME === undefined ? '' : String(d[r][m.USERNAME] || ''), used: false });
      }
    });
    var byId = {}; rows.forEach(function(x) { byId[x.id] = x; });
    rows.forEach(function(x) {   // pasangan hasil fitur baru (ID-MT) sudah lengkap
      if (/-MT$/.test(x.id) && byId[x.id.replace(/-MT$/, '')]) { x.used = true; byId[x.id.replace(/-MT$/, '')].used = true; }
      if (ids[x.id + '-MT']) x.used = true;
    });
    rows.forEach(function(x) {   // pasangan manual: lawan jenis, lawan metode, tanggal & nominal sama
      if (x.used) return;
      for (var i = 0; i < rows.length; i++) {
        var y = rows[i];
        if (y.used || y === x || y.typ === x.typ || y.met === x.met || y.key !== x.key || y.nom !== x.nom) continue;
        x.used = true; y.used = true; return;
      }
    });
    rows.forEach(function(x) {
      if (x.used || x.nom <= 0) return;
      report.push(kind + ' ' + x.typ + ' ' + x.id + ' ' + x.key + ' ' + cashMutasiLabel_(x.met) + ' Rp' + x.nom + ' : pasangan ' + (apply ? 'DIBUAT' : 'BELUM ADA'));
      if (apply) {
        cashMutasiTulisPasangan_(kind, x.typ, { id: x.id, tanggal: x.tgl, kategori: x.kat, keterangan: x.ket, metode: x.met, nominal: x.nom, username: x.user || 'SISTEM', bukti: x.bukti });
        dibuat++;
      }
    });
  });
  if (apply && dibuat) rebuildAllCashBalances_();
  Logger.log((apply ? 'Pasangan dibuat: ' + dibuat : 'Hanya cek (tidak ada perubahan)') + '\n' + (report.join('\n') || 'Semua mutasi sudah berpasangan.'));
  return { success: true, dibuat: dibuat, laporan: report };
}

/** Pemasukan manual BULANAN berkategori MUTASI PINDAH DANA (+ pasangan pengeluaran di metode lawan). Dipanggil dari saveKasMasukProject (f.sumber === 'bulanan'). */
/**
 * Daftar kategori pemasukan "lainnya" yang boleh dicatat lewat tombol Catat Pemasukan (buku Bulanan):
 * semua kategori pemasukan dari Mapping Kode + kategori tambahan di Pengaturan,
 * KECUALI yang dicatat lewat alur lain (IPL, AIR, DONASI, mutasi pindah dana, kategori Project).
 */
function cashKategoriPemasukanLainnya_() {
  var obj = { kategori_pemasukan: [] };
  try {
    var sh = getAppSheet_('Settings');
    if (sh && sh.getLastRow() > 1) {
      var m = getColumnMap_(sh), d = sh.getDataRange().getValues();
      for (var i = 1; i < d.length; i++) {
        if (String(d[i][m['key']] || '').trim().toLowerCase() === 'kategori_pemasukan') {
          var arr = parseKategoriValue_(d[i][m['value']]);
          if (arr !== null) obj.kategori_pemasukan = arr;
        }
      }
    }
  } catch (e) { /* lanjut dengan mapping saja */ }
  applyKategoriMapping_(obj);
  var skip = { 'IPL': 1, 'AIR': 1, 'DONASI': 1, 'THR': 1, 'EVENT AGUSTUS': 1, 'EVENT MAULID': 1, 'AGUSTUS': 1, 'MAULID': 1,
    'MAULID NABI': 1, '17 AGUSTUS': 1, 'PEMBANGUNAN': 1, 'PEMBANGUNAN LINGKUNGAN': 1 };
  PROJECT_KATEGORI_.forEach(function(n) { skip[String(n).toUpperCase()] = 1; });
  try { getProjectCategories_().forEach(function(x) { skip[String(x.nama || '').toUpperCase()] = 1; }); } catch (e2) {}
  var seen = {}, out = [];
  obj.kategori_pemasukan.forEach(function(n) {
    var t = String(n || '').trim(), k = t.toUpperCase();
    if (!t || skip[k] || seen[k] || cashIsMutasiPindahDana_(t, '')) return;
    seen[k] = true; out.push(t);
  });
  return out;
}

/** Catat pemasukan kategori mapping/pengaturan (mis. BUNGA BANK) ke buku Bulanan. Dipanggil dari saveKasMasukProject (lock sudah dipegang). */
function cashSimpanMasukBulananKategori_(auth, f) {
  var req = String(f.kategori || '').trim(), kat = '';
  cashKategoriPemasukanLainnya_().forEach(function(n) { if (!kat && n.toUpperCase() === req.toUpperCase()) kat = n; });
  if (!kat) throw new Error('Kategori pemasukan "' + req + '" tidak terdaftar di Pengaturan, atau dicatat lewat menu lain (IPL/Air lewat tombol Bayar di Rekap Iuran).');
  var nominal = Number(String(f.kredit || f.nominal || '').replace(/[^0-9]/g, ''));
  if (!(nominal > 0)) throw new Error('Nominal pemasukan wajib diisi.');
  var bukti = f.bukti_pembayaran || f.bukti || '';
  if (!bukti) throw new Error('Bukti pembayaran wajib diunggah.');
  var metode = cashMutasiMetode_(f.metode_pembayaran);
  if (!metode) throw new Error('Metode pembayaran harus Tunai atau Transfer.');
  var tgl = f.tanggal ? cashStampTanggal_(f.tanggal) : new Date(); if (isNaN(tgl.getTime())) tgl = new Date();
  var id = 'KM-' + Utilities.getUuid().slice(0, 8).toUpperCase();
  var sumberDana = sanitizeInput_(f.nama_pembayar || '', 120) || kat;
  var vals = { ID_TRX_MASUK: id, USERNAME: auth.username, ID_WARGA: '', NAMA_WARGA: sumberDana, STATUS_TINGGAL: '-', BLOK_RUMAH: '-', NO_RUMAH: '-',
    TANGGAL: tgl, KATEGORI: kat,
    BULAN_IURAN: String(f.bulan_iuran || f.bulan || '').trim() || CASH_MONTHS_ID_[tgl.getMonth()],
    TAHUN_IURAN: String(f.tahun_iuran || f.tahun || '').trim() || String(tgl.getFullYear()),
    KETERANGAN: sanitizeInput_(f.keterangan || '', 500),
    METODE_PEMBAYARAN: cashMutasiLabel_(metode), KREDIT: nominal,
    CODE: getMappingKodeTransaksi_('Pemasukan')[kat.toUpperCase()] || '',
    BUKTI_PEMBAYARAN: bukti, STATUS_PEMBAYARAN: 'SUDAH TERVERIFIKASI' };
  cashWriteVirtualRow_(CASH_VIEWS_.Iuran, vals);
  rebuildAllCashBalances_();
  logAction_(auth.username, 'CREATE_KAS_MASUK_BULANAN', 'Mencatat pemasukan ' + kat + ' ' + id);
  return { success: true, id_trx_masuk: id, id_trx_prj_masuk: id };
}

function cashMutasiSimpanMasukBulanan_(auth, f) {
  var nominal = Number(String(f.kredit || f.nominal || '').replace(/[^0-9]/g, ''));
  if (!(nominal > 0)) throw new Error('Nominal mutasi pindah dana wajib diisi.');
  if (!f.bukti_pembayaran && !f.bukti) throw new Error('Bukti pembayaran wajib diunggah.');
  var metode = cashMutasiMetode_(f.metode_pembayaran);
  if (!metode) throw new Error('Metode pembayaran mutasi pindah dana harus Tunai atau Transfer.');
  var tgl = f.tanggal ? cashStampTanggal_(f.tanggal) : new Date(); if (isNaN(tgl.getTime())) tgl = new Date();
  var kat = 'MUTASI PINDAH DANA', bukti = f.bukti_pembayaran || f.bukti || '';
  var id = 'KM-' + Utilities.getUuid().slice(0, 8).toUpperCase();
  var ketUser = sanitizeInput_(f.keterangan || '', 500);
  var lawan = metode === 'TUNAI' ? 'TRANSFER' : 'TUNAI';
  var vals = { ID_TRX_MASUK: id, USERNAME: auth.username, ID_WARGA: '', NAMA_WARGA: 'MUTASI PINDAH DANA', STATUS_TINGGAL: '-', BLOK_RUMAH: '-', NO_RUMAH: '-',
    TANGGAL: tgl, KATEGORI: kat, BULAN_IURAN: CASH_MONTHS_ID_[tgl.getMonth()], TAHUN_IURAN: String(tgl.getFullYear()),
    KETERANGAN: 'Mutasi pindah dana dari ' + cashMutasiLabel_(lawan) + ' ke ' + cashMutasiLabel_(metode) + (ketUser ? ' - ' + ketUser : ''),
    METODE_PEMBAYARAN: cashMutasiLabel_(metode), KREDIT: nominal, CODE: getMappingKodeTransaksi_('Pemasukan')[kat] || 33,
    BUKTI_PEMBAYARAN: bukti, STATUS_PEMBAYARAN: 'SUDAH TERVERIFIKASI' };
  cashWriteVirtualRow_(CASH_VIEWS_.Iuran, vals);
  try {
    cashMutasiTulisPasangan_('BULANAN', 'MASUK', { id: id, tanggal: tgl, kategori: kat, keterangan: ketUser, metode: metode, nominal: nominal, username: auth.username, bukti: bukti });
  } catch (eP) {
    cashMutasiHapusById_('BULANAN', id, false);
    throw new Error('Pasangan pengeluaran mutasi gagal dicatat, transaksi dibatalkan: ' + (eP.message || eP));
  }
  rebuildAllCashBalances_();
  logAction_(auth.username, 'CREATE_MUTASI_MASUK_BULANAN', 'Mutasi pindah dana ' + id + ' (+ pasangan ' + cashMutasiPairId_(id) + ')');
  return { success: true, id_trx_masuk: id, id_pasangan: cashMutasiPairId_(id) };
}

// ==================== LAPORAN BULANAN ====================

/**
 * Data untuk Laporan Bulanan (3 halaman):
 * - Halaman 1: Ringkasan Pemasukan & Pengeluaran (format Excel)
 * - Halaman 2: Kegiatan Pemeliharaan (filter by mapping kode PEMELIHARAAN/PEMBANGUNAN/INSTALASI AIR)
 * - Halaman 3: Dokumentasi Kegiatan (sheet DOKUMENTASI_KEGIATAN)
 * - Halaman 4: Rincian Arus Kas
 */
function getLaporanBulananData(token, bulan, tahun) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  
  var iuranSheet = getAppSheet_('Iuran');
  var kasSheet = getAppSheet_('Kas_Keluar');
  if (!iuranSheet || !kasSheet) return { success: false, message: 'Sheet database tidak lengkap.' };
  
  var rawIuran = iuranSheet.getDataRange().getValues();
  var mapI = getColumnMap_(iuranSheet);
  var rawKas = kasSheet.getDataRange().getValues();
  var mapK = getColumnMap_(kasSheet);
  
  var monthNames = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
  var mIdx = monthNames.indexOf(bulan);
  if (mIdx < 0) return { success: false, message: 'Nama bulan tidak valid.' };
  
  // Mapping kode
  var revMapping = getMappingKodeReverse_(); // { "1": "IPL", "10": "TOKEN AIR", ... } (semua tipe)
  
  // Kategori pemeliharaan (kode: 11, 31, 32)
  var KODE_PEMELIHARAAN = ['11', '31', '32'];
  
  // 1. Hitung Pemasukan & Pengeluaran berdasarkan Mapping Kode
  var pemasukanMap = {}; // { "IPL": 5000000, "DONASI": 200000 }
  var pengeluaranMap = {}; // { "TOKEN AIR": 500000, ... }
  var kegiatanPemeliharaan = []; // Halaman 2
  
  // Loop Kas Masuk (Verifikasi only)
  for (var i = 1; i < rawIuran.length; i++) {
    var st = String(rawIuran[i][mapI['status_pembayaran']] || 'SUDAH TERVERIFIKASI').toUpperCase();
    if (st !== 'SUDAH TERVERIFIKASI' && st !== 'SUDAH VERIFIKASI') continue;
    
    var tgl = new Date(rawIuran[i][mapI['tanggal']]);
    if (tgl.getMonth() !== mIdx || String(tgl.getFullYear()) !== String(tahun)) continue;
    
    var kat = String(rawIuran[i][mapI['kategori']] || '').toUpperCase();
    var code = String(rawIuran[i][mapI['code']] || '').trim();
    if (cashIsMutasiPindahDana_(kat, code)) continue; // mutasi pindah dana bukan pemasukan riil
    var amt = Number(rawIuran[i][mapI['kredit']] || 0);
    // Gunakan mapping kode sebagai key kalau ada
    var key = code && revMapping[code] ? revMapping[code] : kat;
    pemasukanMap[key] = (pemasukanMap[key] || 0) + amt;
  }
  
  // Loop Kas Keluar
  for (var j = 1; j < rawKas.length; j++) {
    var tglK = new Date(rawKas[j][mapK['tanggal']]);
    if (tglK.getMonth() !== mIdx || String(tglK.getFullYear()) !== String(tahun)) continue;
    
    var katK = String(rawKas[j][mapK['kategori']] || '').toUpperCase();
    var codeK = String(rawKas[j][mapK['code']] || '').trim();
    if (cashIsMutasiPindahDana_(katK, codeK)) continue; // mutasi pindah dana bukan pengeluaran riil
    var amtK = Number(rawKas[j][mapK['debit']] || 0);
    var keyK = codeK && revMapping[codeK] ? revMapping[codeK] : katK;
    pengeluaranMap[keyK] = (pengeluaranMap[keyK] || 0) + amtK;
    
    // Halaman 2: filter kategori pemeliharaan
    if (KODE_PEMELIHARAAN.indexOf(codeK) !== -1) {
      kegiatanPemeliharaan.push({
        id_tiket: rawKas[j][mapK['id_trx_keluar']] || '',
        tanggal: safeDateFormat_(rawKas[j][mapK['tanggal']]),
        kategori: katK,
        keterangan: rawKas[j][mapK['keterangan']] || '',
        debit: amtK
      });
    }
  }
  
  // Hitung total
  var totalPemasukan = 0, totalPengeluaran = 0;
  Object.keys(pemasukanMap).forEach(function(k) { totalPemasukan += pemasukanMap[k]; });
  Object.keys(pengeluaranMap).forEach(function(k) { totalPengeluaran += pengeluaranMap[k]; });
  var totalPemeliharaan = 0;
  kegiatanPemeliharaan.forEach(function(x) { totalPemeliharaan += x.debit; });
  
  // Halaman 3: Dokumentasi Kegiatan bulan terpilih dari sheet DOKUMENTASI_KEGIATAN (urut tanggal naik)
  var dokumentasiKegiatan = [];
  try {
    var dokRes = dokumentasiKegiatanRows_(null, ('0' + (mIdx + 1)).slice(-2), String(tahun));
    dokumentasiKegiatan = (dokRes.data || []).map(function(x) {
      return { tanggal: x.tanggal, jenis_kegiatan: x.jenis_kegiatan, keterangan: x.keterangan, foto_url: driveToLh3Url_(x.foto_url || '') };
    }).sort(function(a, b) { return String(a.tanggal).localeCompare(String(b.tanggal)); });
  } catch (eDok) { Logger.log('Dokumentasi laporan bulanan: ' + eDok.message); }

  // Pengaturan Laporan
  var pengaturanLaporan = { saldo_awal: 0, dana_ditahan: 0, biaya_fix: {} };
  var psh = getAppSheet_('PengaturanLaporan');
  if (psh) {
    var psm = getColumnMap_(psh);
    var psd = psh.getDataRange().getValues();
    for (var pi = 1; pi < psd.length; pi++) {
      var pk = String(psd[pi][psm['key']] || '').toUpperCase();
      var pv = psd[pi][psm['value']];
      if (pk === 'SALDO_AWAL') pengaturanLaporan.saldo_awal = Number(pv) || 0;
      else if (pk === 'DANA_DITAHAN') pengaturanLaporan.dana_ditahan = Number(pv) || 0;
      else if (pk === 'BIAYA_FIX') { try { pengaturanLaporan.biaya_fix = JSON.parse(pv || '{}'); } catch (e) {} }
    }
  }
  pengaturanLaporan.dana_ditahan = hitungTotalBiayaFix_(pengaturanLaporan.biaya_fix);
  // Saldo awal laporan selalu dibawa dari saldo riil akhir bulan sebelumnya (Cash + Bank).
  // Nilai statis PengaturanLaporan tidak boleh menggantikan saldo buku kas aktual per periode.
  pengaturanLaporan.saldo_awal_otomatis = true;
  try {
    var bkAwal = cashBookBalanceAt_('BULANAN', { beforeDay: Number(tahun) * 10000 + (mIdx + 1) * 100 + 1 });
    pengaturanLaporan.saldo_awal_cash = Number(bkAwal.cash) || 0;
    pengaturanLaporan.saldo_awal_bank = Number(bkAwal.bank) || 0;
    pengaturanLaporan.saldo_awal = pengaturanLaporan.saldo_awal_cash + pengaturanLaporan.saldo_awal_bank;
  } catch (eAwal) { Logger.log('Saldo awal aktual gagal: ' + eAwal.message); }
  
  // Saldo penutup memakai saldo buku aktual Cash + Bank, sama dengan card Saldo Terkini.
  // Ini penting karena mutasi antar rekening tidak selalu muncul sebagai pemasukan/pengeluaran riil.
  var saldoAkhirCash = 0, saldoAkhirBank = 0;
  try {
    // Ikuti cashRunningBalance_ yang dipakai card Saldo Terkini (saldo terakhir Cash + Bank).
    // FIX: saldo penutup = saldo buku kas pada AKHIR bulan laporan (bukan saldo terkini hari ini),
    // sehingga mencetak laporan bulan lalu tetap sesuai dengan tampilan aplikasi saat filter bulan tersebut.
    var saldoAkhirBooks = cashBookBalanceAt_('BULANAN', { throughDay: Number(tahun) * 10000 + (mIdx + 1) * 100 + 31 });
    saldoAkhirCash = Number(saldoAkhirBooks.cash) || 0;
    saldoAkhirBank = Number(saldoAkhirBooks.bank) || 0;
  } catch (eSaldoAkhir) {
    Logger.log('Saldo akhir laporan bulanan: ' + eSaldoAkhir.message);
  }
  var saldoAkhirKas = saldoAkhirCash + saldoAkhirBank;

  return {
    success: true,
    bulan: bulan,
    tahun: String(tahun),
    pemasukanMap: pemasukanMap,
    pengeluaranMap: pengeluaranMap,
    totalPemasukan: totalPemasukan,
    totalPengeluaran: totalPengeluaran,
    sisaSaldo: totalPemasukan - totalPengeluaran,
    saldo_akhir: saldoAkhirKas,
    saldo_cash: saldoAkhirCash,
    saldo_bank: saldoAkhirBank,
    kegiatanPemeliharaan: kegiatanPemeliharaan.sort(function(a, b) { return String(a.tanggal).localeCompare(String(b.tanggal)); }),
    totalPemeliharaan: totalPemeliharaan,
    dokumentasiKegiatan: dokumentasiKegiatan,
    pengaturan_laporan: pengaturanLaporan,
    // [FIX] Logo header laporan (URL gambar langsung) + identitas dari Pengaturan
    brand: (function() { var b = getPdfHeaderHtml(); b.logo_url = driveToLh3Url_(b.logo_url); return b; })(),
    // [FIX] Halaman 4: isi persis sama dengan Cetak PDF Arus Kas (bulan & tahun terpilih)
    arusKas: buildArusKasPdfParts_({ bulan: bulan, tahun: String(tahun), excludeMutasi: true }, true),
    // [FIX TTD] Tanda tangan per halaman Laporan Bulanan, diambil dari KONTAK_PENGURUS:
    // Ringkasan & Arus Kas = Ketua RT, Admin, Bendahara; Kegiatan Pemeliharaan/Pembangunan = Wakil RT, Seksi Lingkungan.
    signatures: (function() {
      var kegiatan = buildPdfSignaturesHtml_(getSignRoles_('laporan_pemeliharaan'));
      return {
        ringkasan: buildPdfSignaturesHtml_(getSignRoles_('laporan_ringkasan')),
        pemeliharaan: kegiatan,
        dokumentasi: buildPdfSignaturesHtml_(getSignRoles_('laporan_dokumentasi')),
        arus_kas: buildPdfSignaturesHtml_(getSignRoles_('laporan_arus_kas')),
        kegiatan: kegiatan
      };
    })()
  };
}

// ==================== CETAK PDF ====================

function getPdfHeaderHtml() {
  var s = {};
  try { s = getPublicSettings() || {}; } catch (e) { s = {}; }
  var logoUrl = s.LOGO_URL || s.logo_url || '';
  return {
    success: true,
    logo_url: auditDriveImageUrl_(logoUrl),
    perumahan: s.PERUMAHAN || s.perumahan || 'PERUMAHAN GRAHA SAMAJI TAMANSARI',
    rt_name: s.RT_NAME || s.rt_name || 'RT 04',
    rw_name: s.RW_NAME || s.rw_name || 'RW 06K',
    kelurahan: s.KELURAHAN || s.kelurahan || 'KEL. SUKALUYU',
    kecamatan: s.KECAMATAN || s.kecamatan || 'KEC. TAMANSARI',
    nama_ketua: s.NAMA_KETUA || s.nama_ketua || '',
    nama_bendahara: s.NAMA_BENDAHARA || s.nama_bendahara || ''
  };
}

// Kop standar seluruh PDF mengikuti format kop pada Cetak PDF Pengumuman.
function buildPdfLetterheadHtml_(brand, documentTitle, extraLine) {
  brand = brand || getPdfHeaderHtml();
  function esc(v) {
    return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  var logo = driveToLh3Url_(brand.logo_url || '');
  var logoHtml = logo ? '<img src="' + esc(logo) + '" referrerpolicy="no-referrer" style="width:72px;height:72px;object-fit:contain;margin:0 14px 0 0;">' : '';
  var org = brand.perumahan || 'PENGURUS RT';
  var wilayah = 'Kelurahan Sukaluyu Kecamatan Tamansari - Kabupaten Bogor';
  var rtRw = 'BLOK C-D RT 04 RW 06';
  return '<div class="rt-pdf-letterhead" style="display:flex;align-items:center;justify-content:flex-start;text-align:left;border-bottom:3px double #111;padding-bottom:10px;margin-bottom:16px;break-inside:avoid;page-break-inside:avoid;">' +
    logoHtml + '<div style="text-align:left;"><h2 style="font-size:15pt;margin:0;">' + esc(org) + '</h2>' +
    '<div style="font-size:10pt;">' + esc(rtRw) + '</div><div style="font-size:9.5pt;">' + esc(wilayah) + '</div>' +
    (extraLine ? '<div style="font-size:9.5pt;">' + esc(extraLine) + '</div>' : '') + '</div></div>' +
    (documentTitle ? '<h3 style="text-align:center;font-size:13pt;margin:12px 0 16px;text-decoration:underline;">' + esc(documentTitle) + '</h3>' : '');
}

/**
 * FIX: Font "Periode" disamakan dengan "Saldo Awal/Akhir", baris total putih.
 */
function getArusKasPdfHtml(token, filterData) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;

  filterData = filterData || {};
  if (String(filterData.sumber || '').toUpperCase() === 'PROJECT' && !projectFeatureVisible_()) return projectHiddenResponse_();
  if (PDF_ARUS_KAS_SEMBUNYIKAN_MUTASI_ && filterData.excludeMutasi === undefined) filterData.excludeMutasi = true;
  var p = buildArusKasPdfParts_(filterData, true);
  var signRoles = getSignRoles_(String(filterData.sumber || '').toUpperCase() === 'PROJECT' ? 'arus_kas_project' : 'arus_kas');
  var signHtml = buildPdfSignaturesHtml_(signRoles);
  var fullHtml = '<html><head><title>Laporan Arus Kas</title><style>@page{size:A4 portrait;margin:10mm}@media print{table{width:100%;border-collapse:collapse}thead{display:table-header-group}tfoot{display:table-footer-group}tr,td,th{break-inside:avoid;page-break-inside:avoid}img{max-width:100%;break-inside:avoid;page-break-inside:avoid}}body{font-family:Arial,sans-serif;max-width:100%;overflow-wrap:anywhere}.rt-aruskas-pdf-table{width:100%;table-layout:fixed;border-collapse:collapse}.rt-aruskas-pdf-table td,.rt-aruskas-pdf-table th{min-width:0}.rt-aruskas-pdf-table td.rt-pdf-number{white-space:nowrap!important;word-break:normal!important;overflow-wrap:normal!important;font-variant-numeric:tabular-nums}</style></head><body style="font-family:Arial,sans-serif;">' + p.headerHtml + p.summaryHtml + p.cardsHtml + p.tableHtml + signHtml + '<script>window.onload=function(){setTimeout(function(){window.print()},500)}<\/script></body></html>';
  return { success: true, html: fullHtml };
}

/**
 * Pembangun bagian-bagian PDF Arus Kas (dipakai Cetak PDF Arus Kas dan Halaman 3 Laporan Bulanan).
 * compact = true -> font/padding tabel diperkecil agar muat di halaman portrait.
 */
function buildArusKasPdfParts_(filterData, compact) {
  var excludeMutasi = !!(filterData && filterData.excludeMutasi);
  var isProject = !!(filterData && filterData.sumber === 'project');
  var iuranSheet = getAppSheet_('Iuran');
  var kasSheet = getAppSheet_('Kas_Keluar');
  var wargaSheet = getAppSheet_('Warga');
  var mapI = getColumnMap_(iuranSheet);
  var mapK = getColumnMap_(kasSheet);
  var mapW = getColumnMap_(wargaSheet);
  var rawIuran = iuranSheet.getDataRange().getValues();
  var rawKas = kasSheet.getDataRange().getValues();
  var rawWarga = wargaSheet ? wargaSheet.getDataRange().getValues() : [];

  var wargaNames = {};
  for (var w = 1; w < rawWarga.length; w++) {
    var wid = String(rawWarga[w][mapW['id_warga']] || '');
    if (wid) wargaNames[wid] = rawWarga[w][mapW['nama']];
  }

  var allCombined = [];
  if (isProject) {
    // Arus Kas Project/Sosial: sumber KAS_MASUK_PROJECT & KAS_KELUAR_PROJECT
    projectReadMasuk_().forEach(function(r) {
      if (r.verifikasi !== PROJECT_ST_OK_) return;
      allCombined.push({
        mutasi: excludeMutasi && cashIsMutasiPindahDana_(r.kategori, ''),
        id: r.id, tanggal: r.tanggal, ts: r.ts || 0, kategori: r.kategori || 'Project',
        keterangan: (r.nama || 'N/A') + ' (' + r.kategori + ')', deskripsi: '-', tipe: 'Pemasukan',
        kredit: r.nominal, debit: 0, metode: r.metode || '-', bukti: r.bukti || ''
      });
    });
    var pk = projectArusKasData_({ role: 'Admin' }).keluar;
    pk.forEach(function(k) {
      allCombined.push({
        mutasi: excludeMutasi && cashIsMutasiPindahDana_(k.kategori, ''),
        id: k.id_keluar, tanggal: k.tanggal_keluar, ts: k.ts || 0, kategori: k.kategori || 'Lain-lain', keterangan: k.keperluan || '',
        deskripsi: k.keperluan || '-', tipe: 'Pengeluaran', kredit: 0, debit: k.jumlah,
        metode: k.metode || '-', bukti: k.bukti || ''
      });
    });
  }
  for (var i = 1; !isProject && i < rawIuran.length; i++) {
    var st = String(rawIuran[i][mapI['status_pembayaran']] || 'SUDAH TERVERIFIKASI').toUpperCase();
    if (st !== 'SUDAH TERVERIFIKASI' && st !== 'SUDAH VERIFIKASI') continue;
    var amount = Number(rawIuran[i][mapI['kredit']] || 0);
    var idW = String(v2Cell_(rawIuran[i], mapI, 'ID_WARGA', ''));
    var namaW = wargaNames[idW] || idW || 'N/A';
    var ket = (rawIuran[i][mapI['kategori']] === 'IPL')
      ? (namaW + ' (IPL ' + rawIuran[i][mapI['bulan_iuran']] + ' ' + rawIuran[i][mapI['tahun_iuran']] + ')')
      : (rawIuran[i][mapI['keterangan']] || '');
    allCombined.push({
      mutasi: excludeMutasi && cashIsMutasiPindahDana_(rawIuran[i][mapI['kategori']], rawIuran[i][mapI['code']]),
      id: rawIuran[i][mapI['id_trx_masuk']], tanggal: rawIuran[i][mapI['tanggal']],
      kategori: rawIuran[i][mapI['kategori']] || 'Iuran', keterangan: ket,
      deskripsi: rawIuran[i][mapI['keterangan']] || '-', tipe: 'Pemasukan',
      kredit: amount, debit: 0, metode: rawIuran[i][mapI['metode_pembayaran']] || '-',
      bukti: rawIuran[i][mapI['bukti_pembayaran']] || ''
    });
  }
  for (var j = 1; !isProject && j < rawKas.length; j++) {
    allCombined.push({
      mutasi: excludeMutasi && cashIsMutasiPindahDana_(rawKas[j][mapK['kategori']], rawKas[j][mapK['code']]),
      id: rawKas[j][mapK['id_trx_keluar']], tanggal: rawKas[j][mapK['tanggal']],
      kategori: rawKas[j][mapK['kategori']] || 'Lain-lain', keterangan: rawKas[j][mapK['keterangan']] || '',
      deskripsi: rawKas[j][mapK['keterangan']] || '-', tipe: 'Pengeluaran',
      kredit: 0, debit: Number(rawKas[j][mapK['debit']] || 0),
      metode: rawKas[j][mapK['metode_pembayaran']] || '-', bukti: rawKas[j][mapK['bukti_pembayaran']] || ''
    });
  }
  allCombined.sort(function(a, b) { return (new Date(a.tanggal).getTime() - new Date(b.tanggal).getTime()) || ((a.ts || 0) - (b.ts || 0)); });

  var now = new Date();
  var filterBulan = (filterData && filterData.bulan) || '';
  var filterTahun = (filterData && filterData.tahun) || '';
  var monthNames = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
  if (/^\d{1,2}$/.test(String(filterBulan))) filterBulan = monthNames[parseInt(filterBulan,10)-1] || '';
  var periodeText;
  (function() {
    var minY = null, maxY = null;
    allCombined.forEach(function(x) {
      if (!x.tanggal) return;
      var yy = new Date(x.tanggal).getFullYear();
      if (isNaN(yy)) return;
      if (minY === null || yy < minY) minY = yy;
      if (maxY === null || yy > maxY) maxY = yy;
    });
    var rentang = (minY === null) ? String(now.getFullYear()) : (minY === maxY ? String(minY) : (minY + '-' + maxY));
    if (filterBulan) periodeText = filterBulan + ' ' + (filterTahun || rentang);
    else if (filterTahun) periodeText = 'Semua Bulan ' + filterTahun;
    else periodeText = rentang;
    periodeText = periodeText.toUpperCase();
  })();
  var tanggalCetakText = Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd/MM/yyyy');

  // Klasifikasi metode: Tunai = Cash, selain itu (Transfer/QRIS/Bank) = Bank (sama dengan filter di halaman Arus Kas)
  var isCashMetode_ = function(m) { return String(m || '').trim().toLowerCase() === 'tunai'; };
  var saldoAwal = 0, awalCash = 0, awalBank = 0;
  var addAwal_ = function(x) {
    var net = x.kredit - x.debit;
    // Baris mutasi pindah dana (bila disembunyikan) tidak mengubah total saldo, tetapi tetap menggeser komposisi Cash/Bank.
    if (!x.mutasi) saldoAwal += net;
    if (isCashMetode_(x.metode)) awalCash += net; else awalBank += net;
  };
  if (filterBulan && filterTahun) {
    var mIdx = monthNames.indexOf(filterBulan);
    if (mIdx >= 0) {
      var cutoff = new Date(parseInt(filterTahun, 10), mIdx, 1);
      allCombined.forEach(function(x) {
        var d = new Date(x.tanggal);
        if (d.getTime() < cutoff.getTime()) addAwal_(x);
      });
    }
  } else if (filterTahun) {
    var cutoff2 = new Date(parseInt(filterTahun, 10), 0, 1);
    allCombined.forEach(function(x) {
      var d = new Date(x.tanggal);
      if (d.getTime() < cutoff2.getTime()) addAwal_(x);
    });
  }

  // Saldo awal periode = saldo buku kas (kolom SALDO sheet) tepat sebelum periode dimulai.
  // Menjumlahkan transaksi saja tidak akurat: mutasi antar buku bisa tidak seimbang dan baris SALDO AWAL
  // bisa membawa penyesuaian, sehingga hasilnya berbeda dari saldo di sheet.
  if (filterTahun) {
    try {
      var mIdxAw = filterBulan ? monthNames.indexOf(filterBulan) : -1;
      var startDayAw = parseInt(filterTahun, 10) * 10000 + (mIdxAw >= 0 ? (mIdxAw + 1) * 100 : 100) + 1;
      var bkAw = cashBookBalanceAt_(isProject ? 'PROJECT' : 'BULANAN', { beforeDay: startDayAw });
      saldoAwal = bkAw.cash + bkAw.bank; awalCash = bkAw.cash; awalBank = bkAw.bank;
    } catch (eAw) { Logger.log('Saldo awal PDF: ' + eAw.message); }
  }

  var combined = allCombined.filter(function(x) {
    if (!x.tanggal) return false;
    var d = new Date(x.tanggal);
    var mo = monthNames[d.getMonth()];
    var yr = String(d.getFullYear());
    return (!filterBulan || mo === filterBulan) && (!filterTahun || yr === filterTahun);
  });

  var totalKredit = 0, totalDebit = 0, runningSaldo = saldoAwal;
  var saldoCash = awalCash, saldoBank = awalBank;
  combined.forEach(function(x) {
    if (!x.mutasi) {
      totalKredit += x.kredit;
      totalDebit += x.debit;
      runningSaldo += (x.kredit - x.debit);
    }
    x.saldo = runningSaldo;
    if (isCashMetode_(x.metode)) saldoCash += (x.kredit - x.debit); else saldoBank += (x.kredit - x.debit);
  });
  var saldoAkhir = saldoAwal + totalKredit - totalDebit;
  // Card Saldo Terkini (Arus Kas Bulanan dan Project): Cash & Bank mengikuti saldo berjalan buku kas.
  var saldoTerkiniCard = saldoAkhir;
  {
    var bkKind = isProject ? 'PROJECT' : 'BULANAN';
    try {
      // Sama persis dengan card Saldo Terkini: saldo terakhir buku Cash + Bank.
      // FIX: bila filter bulan+tahun aktif, saldo terkini = saldo buku kas pada akhir bulan tersebut
      // (sama dengan card Saldo Terkini di aplikasi saat filter bulan). Tanpa filter bulan = saldo terakhir.
      var bkT;
      if (filterBulan && filterTahun && monthNames.indexOf(filterBulan) >= 0) {
        bkT = cashBookBalanceAt_(bkKind, { throughDay: parseInt(filterTahun, 10) * 10000 + (monthNames.indexOf(filterBulan) + 1) * 100 + 31 });
      } else {
        bkT = cashRunningBalance_(bkKind);
      }
      saldoCash = bkT.cash; saldoBank = bkT.bank; saldoTerkiniCard = bkT.cash + bkT.bank;
    } catch (eT) { Logger.log('Saldo terkini PDF: ' + eT.message); }
  }
  // Nilai penutup PDF wajib sama dengan saldo aktual buku Cash + Bank, bukan sekadar
  // saldo awal + arus transaksi yang terlihat (mutasi antar rekening tidak dianggap arus riil).
  saldoAkhir = saldoTerkiniCard;
  // Baris mutasi pindah dana (jika disembunyikan) tidak ditampilkan di tabel PDF.
  combined = combined.filter(function(x) { return !x.mutasi; });
  var fmtNum = function(num) { return String(num).replace(/\B(?=(\d{3})+(?!\d))/g, "."); };

  var brand = getPdfHeaderHtml();
  var logoUrl = driveToLh3Url_(brand.logo_url);
  var logoHtml = logoUrl ? '<img src="' + logoUrl + '" referrerpolicy="no-referrer" style="width:80px;height:80px;object-fit:contain;margin-right:15px;">' : '';
  var headerHtml = buildPdfLetterheadHtml_(brand, isProject ? 'LAPORAN ARUS KAS PROJECT/SOSIAL' : 'LAPORAN ARUS KAS BULANAN');

  // Layout ringkasan: kiri (Periode, Tanggal Cetak, Saldo Awal) | kanan (Kas Masuk, Kas Keluar, Saldo Akhir)
  // Grid 3 kolom yang SAMA dengan baris card, sehingga blok kanan tepat di atas card Kas Keluar.
  var summaryHtml = '<div style="display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin-bottom:16px;font-size:' + (compact ? '12' : '13') + 'px;font-weight:bold;">' +
    '<div style="grid-column:span 2;line-height:1.6;">PERIODE : ' + periodeText + '<br>TANGGAL CETAK : ' + tanggalCetakText + '<br>SALDO AWAL : Rp ' + fmtNum(saldoAwal) + '</div>' +
    '<div style="line-height:1.6;">Kas Masuk : Rp ' + fmtNum(totalKredit) + '<br>Kas Keluar : Rp ' + fmtNum(totalDebit) + '<br>Saldo Akhir : Rp ' + fmtNum(saldoAkhir) + '</div>' +
  '</div>';

  var cardsHtml = '<div style="display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin-bottom:16px;">' +
    '<div style="background:#0d6efd;color:#fff;padding:12px;border-radius:8px;-webkit-print-color-adjust:exact;print-color-adjust:exact;"><span style="font-size:11px;opacity:0.9;">Saldo Terkini</span><br><strong style="font-size:18px;">' + fmtNum(saldoTerkiniCard) + '</strong>' +
      '<div style="margin-top:6px;font-size:11px;line-height:1.5;">Cash Rp ' + fmtNum(saldoCash) + '<br>Bank Rp ' + fmtNum(saldoBank) + '</div></div>' +
    '<div style="background:#10b981;color:#fff;padding:12px;border-radius:8px;-webkit-print-color-adjust:exact;print-color-adjust:exact;"><span style="font-size:11px;opacity:0.9;">Kas Masuk</span><br><strong style="font-size:18px;">' + fmtNum(totalKredit) + '</strong>' +
      '<div style="margin-top:6px;font-size:11px;line-height:1.5;visibility:hidden;">&nbsp;<br>&nbsp;</div></div>' +
    '<div style="background:#ef4444;color:#fff;padding:12px;border-radius:8px;-webkit-print-color-adjust:exact;print-color-adjust:exact;"><span style="font-size:11px;opacity:0.9;">Kas Keluar</span><br><strong style="font-size:18px;">' + fmtNum(totalDebit) + '</strong>' +
      '<div style="margin-top:6px;font-size:11px;line-height:1.5;visibility:hidden;">&nbsp;<br>&nbsp;</div></div>' +
  '</div>';

  var tFs = compact ? '9px' : '11px';
  var tPd = compact ? '3px 3px' : '6px 4px';
  // Lebar kolom dikunci agar nominal/saldo tidak terbungkus per digit pada PDF A4.
  var tableHtml = '<table class="rt-aruskas-pdf-table" style="width:100%;table-layout:fixed;border-collapse:collapse;font-size:' + tFs + ';"><colgroup>' +
    '<col style="width:4%"><col style="width:9%"><col style="width:9%"><col style="width:12%"><col style="width:19%"><col style="width:10%"><col style="width:9%"><col style="width:9%"><col style="width:11%"><col style="width:8%"></colgroup><thead><tr style="background:#fbbf24;-webkit-print-color-adjust:exact;">' +
    '<th style="border:1px solid #000;padding:' + tPd + ';text-align:left;">NO</th><th style="border:1px solid #000;padding:' + tPd + ';text-align:left;">ID TRANSAKSI</th><th style="border:1px solid #000;padding:' + tPd + ';text-align:left;">TANGGAL</th><th style="border:1px solid #000;padding:' + tPd + ';text-align:left;">KATEGORI</th><th style="border:1px solid #000;padding:' + tPd + ';text-align:left;">KETERANGAN</th><th style="border:1px solid #000;padding:' + tPd + ';text-align:left;">JENIS</th><th style="border:1px solid #000;padding:' + tPd + ';text-align:right;">NOMINAL</th><th style="border:1px solid #000;padding:' + tPd + ';text-align:left;">METODE</th><th style="border:1px solid #000;padding:' + tPd + ';text-align:right;">SALDO</th><th style="border:1px solid #000;padding:' + tPd + ';text-align:center;white-space:nowrap;">BUKTI</th>' +
    '</tr></thead><tbody>';

  // Saldo awal ditampilkan satu kali sebagai gabungan buku Tunai + Bank.
  var openingDateLabel = filterBulan && filterTahun ? '01/' + ('0' + (monthNames.indexOf(filterBulan) + 1)).slice(-2) + '/' + filterTahun : (filterTahun ? '01/01/' + filterTahun : 'Awal Periode');
  tableHtml += '<tr style="background:#eef4ff;-webkit-print-color-adjust:exact;font-weight:bold;"><td style="border:1px solid #000;padding:' + tPd + ';">-</td><td style="border:1px solid #000;padding:' + tPd + ';">-</td><td style="border:1px solid #000;padding:' + tPd + ';">' + openingDateLabel + '</td><td style="border:1px solid #000;padding:' + tPd + ';">Saldo Awal</td><td style="border:1px solid #000;padding:' + tPd + ';">Saldo awal periode</td><td style="border:1px solid #000;padding:' + tPd + ';">Saldo Awal</td><td style="border:1px solid #000;padding:' + tPd + ';"></td><td style="border:1px solid #000;padding:' + tPd + ';">Bank + Tunai</td><td class="rt-pdf-number" style="border:1px solid #000;padding:' + tPd + ';text-align:right;white-space:nowrap;">' + fmtNum(saldoAwal) + '</td><td style="border:1px solid #000;padding:' + tPd + ';"></td></tr>';

  combined.forEach(function(x, idx) {
    var tglStr = x.tanggal ? Utilities.formatDate(new Date(x.tanggal), Session.getScriptTimeZone(), 'dd/MM/yyyy') : '-';
    var buktiStr = x.bukti ? '<a href="' + x.bukti + '" target="_blank">Lihat</a>' : '-';
    tableHtml += '<tr style="page-break-inside:avoid;"><td style="border:1px solid #000;padding:' + tPd + ';">' + (idx + 1) + '</td><td style="border:1px solid #000;padding:' + tPd + ';">' + x.id + '</td><td style="border:1px solid #000;padding:' + tPd + ';">' + tglStr + '</td><td style="border:1px solid #000;padding:' + tPd + ';">' + x.kategori + '</td><td style="border:1px solid #000;padding:' + tPd + ';">' + x.keterangan + '</td><td style="border:1px solid #000;padding:' + tPd + ';">' + x.tipe + '</td><td class="rt-pdf-number" style="border:1px solid #000;padding:' + tPd + ';text-align:right;white-space:nowrap;word-break:normal;overflow-wrap:normal;color:' + (x.kredit > 0 ? 'green' : 'red') + ';">' + (x.kredit > 0 ? fmtNum(x.kredit) : (x.debit > 0 ? fmtNum(x.debit) : '')) + '</td><td style="border:1px solid #000;padding:' + tPd + ';overflow-wrap:anywhere;">' + x.metode + '</td><td class="rt-pdf-number" style="border:1px solid #000;padding:' + tPd + ';text-align:right;font-weight:bold;white-space:nowrap;word-break:normal;overflow-wrap:normal;">' + fmtNum(x.saldo) + '</td><td style="border:1px solid #000;padding:' + tPd + ';text-align:center;white-space:nowrap;">' + buktiStr + '</td></tr>';
  });

  // Baris total penutup hanya menampilkan saldo akhir aktual.
  tableHtml += '<tr style="background:#eef4ff;-webkit-print-color-adjust:exact;font-weight:bold;"><td colspan="6" style="border:1px solid #000;padding:' + tPd + ';text-align:right;">Saldo Akhir</td><td style="border:1px solid #000;padding:' + tPd + ';"></td><td style="border:1px solid #000;padding:' + tPd + ';">Bank + Tunai</td><td class="rt-pdf-number" style="border:1px solid #000;padding:' + tPd + ';text-align:right;white-space:nowrap;">' + fmtNum(saldoAkhir) + '</td><td style="border:1px solid #000;padding:' + tPd + ';"></td></tr>';
  tableHtml += '</tbody></table>';

  return { headerHtml: headerHtml, summaryHtml: summaryHtml, cardsHtml: cardsHtml, tableHtml: tableHtml };
}

function getUmkmPdfHtml(token) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  var sheet = getAppSheet_('UMKM');
  if (!sheet) return { success: false, message: 'Data UMKM kosong.' };
  var data = sheet.getDataRange().getValues(), map = getColumnMap_(data);
  var brand = getPdfHeaderHtml();
  var headerHtml = buildPdfLetterheadHtml_(brand, 'DAFTAR UMKM WARGA');
  var tableHtml = '<table style="width:100%;border-collapse:collapse;font-size:12px;"><thead><tr style="background:#e2e8f0;-webkit-print-color-adjust:exact;"><th style="border:1px solid #000;padding:8px;text-align:center;">No</th><th style="border:1px solid #000;padding:8px;text-align:left;">Nama Usaha</th><th style="border:1px solid #000;padding:8px;text-align:left;">Kategori</th><th style="border:1px solid #000;padding:8px;text-align:left;">Pemilik</th><th style="border:1px solid #000;padding:8px;text-align:left;">WhatsApp</th><th style="border:1px solid #000;padding:8px;text-align:center;">Gambar</th></tr></thead><tbody>';
  var no = 1;
  for (var i = 1; i < data.length; i++) {
    if (!v2Cell_(data[i], map, 'ID_UMKM', '')) continue;
    if (String(v2Cell_(data[i], map, 'STATUS', '')).toUpperCase() !== 'AKTIF') continue;
    var fotoUrl = auditDriveImageUrl_(v2Cell_(data[i], map, 'FOTO_PRODUK', ''));
    var fotoDirect = fotoUrl ? fotoUrl.replace('drive.google.com/uc?export=view&id=', 'lh3.googleusercontent.com/d/') : '';
    var fotoHtml = fotoDirect ? '<img src="' + fotoDirect + '" style="width:60px;height:60px;object-fit:contain;border-radius:4px;">' : '-';
    tableHtml += '<tr><td style="border:1px solid #000;padding:8px;text-align:center;">' + (no++) + '</td><td style="border:1px solid #000;padding:8px;">' + v2Cell_(data[i], map, 'NAMA_USAHA', '-') + '</td><td style="border:1px solid #000;padding:8px;">' + v2Cell_(data[i], map, 'KATEGORI_USAHA', '-') + '</td><td style="border:1px solid #000;padding:8px;">' + v2Cell_(data[i], map, 'NAMA_PEMILIK', '-') + '</td><td style="border:1px solid #000;padding:8px;">' + sanitizePhone_(v2Cell_(data[i], map, 'TELP', '-')) + '</td><td style="border:1px solid #000;padding:8px;text-align:center;">' + fotoHtml + '</td></tr>';
  }
  tableHtml += '</tbody></table>';
  var fullHtml = '<html><head><title>Daftar UMKM</title><style>@media print{@page{size:A4 portrait;margin:10mm}table{width:100%;border-collapse:collapse}thead{display:table-header-group}tfoot{display:table-footer-group}tr,td,th{break-inside:avoid;page-break-inside:avoid}img{max-width:100%;break-inside:avoid;page-break-inside:avoid}}</style></head><body style="font-family:Arial,sans-serif;">' + headerHtml + tableHtml + '<script>window.onload=function(){setTimeout(function(){window.print()},500)}<\/script></body></html>';
  return { success: true, html: fullHtml };
}

/**
 * [BARU] Cetak PDF Daftar Aset (format seperti arus kas: logo + nama perumahan + tabel).
 */
function getAsetPdfHtml(token) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;

  var sheet = getAppSheet_('Aset');
  if (!sheet) return { success: false, message: 'Data Aset kosong.' };

  var data = sheet.getDataRange().getValues();
  var map = getColumnMap_(sheet);
  var brand = getPdfHeaderHtml();
  var headerHtml = buildPdfLetterheadHtml_(brand, 'DAFTAR INVENTARIS & ASET RT/RW');

  var tableHtml = '<table style="width:100%;border-collapse:collapse;font-size:11px;">' +
    '<thead><tr style="background:#fbbf24;-webkit-print-color-adjust:exact;">' +
    '<th style="border:1px solid #000;padding:6px;text-align:center;">NO</th>' +
    '<th style="border:1px solid #000;padding:6px;text-align:left;">NAMA BARANG</th>' +
    '<th style="border:1px solid #000;padding:6px;text-align:left;">KATEGORI</th>' +
    '<th style="border:1px solid #000;padding:6px;text-align:center;">TOTAL</th>' +
    '<th style="border:1px solid #000;padding:6px;text-align:center;">TERSEDIA</th>' +
    '<th style="border:1px solid #000;padding:6px;text-align:left;">KONDISI</th>' +
    '<th style="border:1px solid #000;padding:6px;text-align:left;">LOKASI</th>' +
    '<th style="border:1px solid #000;padding:6px;text-align:center;">FOTO</th>' +
    '</tr></thead><tbody>';

  var no = 1, totalAll = 0, totalAvail = 0;
  for (var i = 1; i < data.length; i++) {
    if (!v2Cell_(data[i], map, 'ID_ASET', '')) continue;
    var total = Number(v2Cell_(data[i], map, 'JUMLAH_TOTAL', 0) || 0);
    var avail = Number(v2Cell_(data[i], map, 'JUMLAH_TERSEDIA', 0) || 0);
    totalAll += total; totalAvail += avail;
    var foto = v2Cell_(data[i], map, 'FOTO', '');
    var fotoHtml = foto ? '<a href="' + foto + '" target="_blank">Lihat</a>' : '-';
    tableHtml += '<tr>' +
      '<td style="border:1px solid #000;padding:6px;text-align:center;">' + (no++) + '</td>' +
      '<td style="border:1px solid #000;padding:6px;">' + v2Cell_(data[i], map, 'NAMA_BARANG', '-') + '</td>' +
      '<td style="border:1px solid #000;padding:6px;">' + v2Cell_(data[i], map, 'KATEGORI', '-') + '</td>' +
      '<td style="border:1px solid #000;padding:6px;text-align:center;">' + total + '</td>' +
      '<td style="border:1px solid #000;padding:6px;text-align:center;">' + avail + '</td>' +
      '<td style="border:1px solid #000;padding:6px;">' + v2Cell_(data[i], map, 'KONDISI_FISIK', '-') + '</td>' +
      '<td style="border:1px solid #000;padding:6px;">' + v2Cell_(data[i], map, 'KETERANGAN_LOKASI', '-') + '</td>' +
      '<td style="border:1px solid #000;padding:6px;text-align:center;">' + fotoHtml + '</td>' +
    '</tr>';
  }
  tableHtml += '<tr style="background:#ffffff;-webkit-print-color-adjust:exact;font-weight:bold;">' +
    '<td colspan="3" style="border:1px solid #000;padding:6px;text-align:right;">TOTAL</td>' +
    '<td style="border:1px solid #000;padding:6px;text-align:center;">' + totalAll + '</td>' +
    '<td style="border:1px solid #000;padding:6px;text-align:center;">' + totalAvail + '</td>' +
    '<td colspan="3" style="border:1px solid #000;padding:6px;"></td>' +
  '</tr></tbody></table>';

  var fullHtml = '<html><head><title>Daftar Aset</title><style>@media print{@page{size:A4 portrait;margin:10mm}table{width:100%;border-collapse:collapse}thead{display:table-header-group}tfoot{display:table-footer-group}tr,td,th{break-inside:avoid;page-break-inside:avoid}img{max-width:100%;break-inside:avoid;page-break-inside:avoid}}</style></head><body style="font-family:Arial,sans-serif;">' + headerHtml + tableHtml + '<script>window.onload=function(){setTimeout(function(){window.print()},500)}<\/script></body></html>';
  return { success: true, html: fullHtml };
}

function getRekapIuranPdfHtml(token, tahun, bulanFilter) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  var rekapRes = v2GetRekapIuran(token, tahun);
  if (!rekapRes.success) return rekapRes;
  var brand = getPdfHeaderHtml();
  var headerHtml = buildPdfLetterheadHtml_(brand, 'REKAP IURAN WARGA TAHUN ' + tahun);
  var monthKeys = ['jan','feb','mar','apr','mei','jun','jul','agt','sep','okt','nov','des'];
  var monthNames = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
  var displayMonths = [];
  if (bulanFilter) {
    var idx = monthNames.indexOf(bulanFilter);
    if (idx !== -1) displayMonths = [ { key: monthKeys[idx], name: monthNames[idx] } ];
  } else {
    displayMonths = monthKeys.map(function(k, i) { return { key: k, name: monthNames[i] }; });
  }
  var tableHtml = '<table style="width:100%;border-collapse:collapse;font-size:11px;"><thead><tr style="background:#fbbf24;-webkit-print-color-adjust:exact;"><th style="border:1px solid #000;padding:6px;text-align:center;">No</th><th style="border:1px solid #000;padding:6px;text-align:left;">Nama Warga</th><th style="border:1px solid #000;padding:6px;text-align:left;">Blok/No</th>';
  displayMonths.forEach(function(m) { tableHtml += '<th style="border:1px solid #000;padding:6px;text-align:center;">' + m.name + '</th>'; });
  tableHtml += '</tr></thead><tbody>';
  var rows = rekapRes.data || [];
  rows.forEach(function(w, idx) {
    tableHtml += '<tr><td style="border:1px solid #000;padding:6px;text-align:center;">' + (idx + 1) + '</td><td style="border:1px solid #000;padding:6px;">' + w.nama + '</td><td style="border:1px solid #000;padding:6px;">' + (w.blok_rumah||'-') + ' / ' + (w.no_rumah||'-') + '</td>';
    displayMonths.forEach(function(m) {
      var cell = w[m.key] || {};
      var status = cell.paid ? 'LUNAS' : (cell.pending ? 'MENUNGGU' : '-');
      var bgColor = cell.paid ? '#10b981' : (cell.pending ? '#f59e0b' : 'transparent');
      var color = cell.paid || cell.pending ? '#fff' : '#000';
      tableHtml += '<td style="border:1px solid #000;padding:6px;text-align:center;background:' + bgColor + ';color:' + color + ';-webkit-print-color-adjust:exact;font-weight:bold;">' + status + '</td>';
    });
    tableHtml += '</tr>';
  });
  tableHtml += '</tbody></table>';
  var signHtml = buildPdfSignaturesHtml_(getSignRoles_('rekap_iuran'));
  var fullHtml = '<html><head><title>Rekap Iuran</title><style>@media print{@page{size:A4 portrait;margin:10mm}table{width:100%;border-collapse:collapse}thead{display:table-header-group}tfoot{display:table-footer-group}tr,td,th{break-inside:avoid;page-break-inside:avoid}img{max-width:100%;break-inside:avoid;page-break-inside:avoid}}</style></head><body style="font-family:Arial,sans-serif;">' + headerHtml + tableHtml + signHtml + '<script>window.onload=function(){setTimeout(function(){window.print()},500)}<\/script></body></html>';
  return { success: true, html: fullHtml };
}

/** Impor matriks CSV: baris pertama TAHUN,yyyy; baris kedua BULAN,mm; baris ketiga header ID_SECURITY,NAMA,1..31. */
function importSecurityJadwalMatrixCSV(token, csvData) {
  var auth=requireRole_(token,'Staff'); if(!auth.authorized) return auth;
  try {
    var rows=Utilities.parseCsv(String(csvData||'').replace(/^\uFEFF/,''));
    if(rows.length<4) return {success:false,message:'CSV tidak lengkap. Gunakan template Jadwal Security.'};
    var year=0,month=0,headerRow=-1;
    for(var i=0;i<Math.min(4,rows.length);i++){
      var first=String(rows[i][0]||'').trim().toUpperCase(), second=String(rows[i][1]||'').trim();
      if(first==='TAHUN') year=Number(second); if(first==='BULAN') month=Number(second);
      if(first==='ID_SECURITY') headerRow=i;
    }
    if(!year||month<1||month>12||headerRow<0) return {success:false,message:'Metadata TAHUN/BULAN atau header ID_SECURITY tidak ditemukan.'};
    var headers=rows[headerRow].map(function(v){return String(v||'').trim().toUpperCase();});
    var idxId=headers.indexOf('ID_SECURITY'), idxNama=headers.indexOf('NAMA'), days=new Date(year,month,0).getDate(), jadwal=[];
    if(idxId<0) return {success:false,message:'Kolom ID_SECURITY wajib tersedia.'};
    for(var r=headerRow+1;r<rows.length;r++){
      var sid=String(rows[r][idxId]||'').trim(); if(!sid) continue;
      for(var d=1;d<=days;d++){
        var col=headers.indexOf(String(d)); if(col<0) continue;
        var shift=String(rows[r][col]||'').trim().toUpperCase();
        if(!shift) continue;
        if(!getSecurityShiftConfig_()[shift]) return {success:false,message:'Kode shift tidak terdaftar pada '+sid+' tanggal '+d+': '+shift+'. Kelola kode shift terlebih dahulu.'};
        jadwal.push({id_security:sid,tanggal:d,shift_code:shift});
      }
    }
    var result=saveSecurityJadwalBulanan(token,{tahun:year,bulan:month,jadwal:jadwal});
    if(result.success) result.message='Impor CSV berhasil. '+result.message;
    return result;
  }catch(e){return {success:false,message:e.message||String(e)};}
}

// ==================== MODUL IURAN PROJECT / SOSIAL (BARU) ====================
// Sheet baru: KAS_MASUK_PROJECT & KAS_KELUAR_PROJECT
// Kategori  : THR, DONASI, PEMBANGUNAN LINGKUNGAN, MAULID NABI, 17 AGUSTUS
// Status    : STATUS_PEMBAYARAN = LUNAS / BELUM LUNAS (akumulasi cicilan per warga+kategori+tahun)
//             VERIFIKASI_ADMIN  = MENUNGGU VERIFIKASI / SUDAH TERVERIFIKASI / DITOLAK
// ============================================================================

var PROJECT_KATEGORI_ = ['THR', 'DONASI', 'MAULID NABI', '17 AGUSTUS'];
var PROJECT_DEFAULT_CATEGORIES_ = ['THR', 'DONASI', 'MAULID NABI', '17 AGUSTUS'];
var PROJECT_DEFAULT_TARGET_ = { 'THR': 50000, 'DONASI': 0, 'MAULID NABI': 0, '17 AGUSTUS': 0 };
// Nama kategori project -> nama kategori pada MAPPING_KODE_TRANSAKSI (kode lama dipakai ulang)
var PROJECT_ALIAS_MAPPING_ = { 'MAULID NABI': 'EVENT MAULID', '17 AGUSTUS': 'EVENT AGUSTUS' };
var PROJECT_MASUK_HEADERS_ = ['ID_TRX_PRJ_MASUK', 'ID_WARGA', 'NAMA_WARGA', 'STATUS_TINGGAL', 'BLOK_RUMAH', 'NO_RUMAH', 'TAHUN', 'BULAN', 'TANGGAL_PEMBAYARAN', 'KATEGORI', 'CREDIT', 'METODE', 'SALDO', 'CODE', 'BUKTI', 'STATUS_PEMBAYARAN', 'VERIFIKASI_ADMIN'];
var PROJECT_KELUAR_HEADERS_ = ['ID_TRX_PRJ_KELUAR', 'USERNAME', 'FULLNAME', 'TANGGAL', 'KATEGORI', 'KETERANGAN', 'QTY', 'METODE_PEMBAYARAN', 'DEBIT', 'SALDO', 'CODE', 'BUKTI_PEMBAYARAN', 'BUKTI_KEGIATAN'];
var PROJECT_ST_MENUNGGU_ = 'MENUNGGU VERIFIKASI';
var PROJECT_ST_OK_ = 'SUDAH TERVERIFIKASI';
var PROJECT_ST_TOLAK_ = 'DITOLAK';
var PROJECT_SHEETS_READY_ = {};
var PROJECT_MAPPING_READY_ = false;

/** Pastikan mapping kode untuk kategori project tersedia (tidak menimpa data lama). */
function setupProjectMapping_() {
  var sheet = getAppSheet_('MappingKode');
  if (!sheet) return;
  var map = getColumnMap_(sheet);
  var defaults = [
    { nama: 'THR', kode: 80, ket: 'THR (Project/Sosial)' },
    { nama: 'DONASI', kode: 81, ket: 'Donasi (Project/Sosial)' },
    { nama: 'EVENT MAULID', kode: 82, ket: 'Maulid Nabi (Project/Sosial)' },
    { nama: 'EVENT AGUSTUS', kode: 83, ket: '17 Agustus (Project/Sosial)' }
  ];
  defaults.forEach(function(item) {
    var data = sheet.getDataRange().getValues();
    var rows = {};
    var used = {};
    for (var i = 1; i < data.length; i++) {
      var nama = String(data[i][map['nama_kategori']] || '').trim().toUpperCase();
      var tipe = String(data[i][map['tipe']] || '').trim().toLowerCase();
      var kode = String(data[i][map['kode']] || '').trim();
      if (kode) used[kode] = true;
      if (nama === item.nama && (tipe === 'pemasukan' || tipe === 'pengeluaran')) rows[tipe] = i + 1;
    }
    var chosen = rows['pemasukan'] ? sheet.getRange(rows['pemasukan'], map['kode'] + 1).getValue() :
      (rows['pengeluaran'] ? sheet.getRange(rows['pengeluaran'], map['kode'] + 1).getValue() : item.kode);
    if (!rows['pemasukan'] && !rows['pengeluaran'] && used[String(chosen)]) {
      chosen = 1;
      Object.keys(used).forEach(function(k) { chosen = Math.max(chosen, (Number(k) || 0) + 1); });
    }
    ['pemasukan', 'pengeluaran'].forEach(function(tipe) {
      var label = tipe === 'pemasukan' ? 'Pemasukan' : 'Pengeluaran';
      var desc = label + ' ' + item.ket;
      if (rows[tipe]) {
        // Samakan kode kedua arah untuk kategori project tanpa mengganti nama/keterangan lama.
        sheet.getRange(rows[tipe], map['kode'] + 1).setValue(chosen);
      } else {
        sheet.appendRow([chosen, item.nama, label, desc]);
      }
    });
  });
}

/** Pastikan rekap ceklist project tersinkron satu baris untuk setiap pembayaran masuk. */
var PROJECT_REKAP_HEADERS_ = ['ID_CEKLIST_PRJ','ID_WARGA','NAMA_WARGA','STATUS_TINGGAL','BLOK_RUMAH','NO_RUMAH','TAHUN','BULAN','NOMINAL','TANGGAL_PEMBAYARAN','ID_TRX','BUKTI_PEMBAYARAN','KATEGORI','STATUS'];
function getProjectRekapSheet_() {
  var ss=SpreadsheetApp.getActiveSpreadsheet(), sh=ss.getSheetByName('REKAP_IURAN_PROJECT');
  if(!sh) sh=ss.insertSheet('REKAP_IURAN_PROJECT');
  var lastRow=sh.getLastRow(), lastCol=sh.getLastColumn();
  var old=lastRow&&lastCol?sh.getRange(1,1,lastRow,lastCol).getValues():[];
  var oldHead=(old[0]||[]).map(function(x){return String(x||'').trim().toUpperCase();});
  var isExact=oldHead.length===PROJECT_REKAP_HEADERS_.length && PROJECT_REKAP_HEADERS_.every(function(h,i){return oldHead[i]===h;});
  if(isExact){sh.setFrozenRows(1);return sh;}
  var index={}; oldHead.forEach(function(h,i){if(h)index[h]=i;});
  var rows=[];
  for(var r=1;r<old.length;r++){
    var obj={}; PROJECT_REKAP_HEADERS_.forEach(function(h){obj[h]=index[h]===undefined?'':old[r][index[h]];});
    // Migrasi nilai dari struktur lama tanpa menghilangkan isi status/verifikasi.
    if(!obj.VERIFIKASI_ADMIN && index.STATUS!==undefined){
      var legacy=String(old[r][index.STATUS]||'').trim().toUpperCase();
      if(legacy.indexOf('VERIFIKASI')>=0 || legacy==='DITOLAK') obj.VERIFIKASI_ADMIN=old[r][index.STATUS];
    }
    if(!obj.STATUS && obj.VERIFIKASI_ADMIN){
      var v=String(obj.VERIFIKASI_ADMIN).toUpperCase();
      obj.STATUS=v==='SUDAH TERVERIFIKASI'?'LUNAS':(v==='DITOLAK'?'BELUM LUNAS':(v.indexOf('MENUNGGU')>=0?'MENUNGGU':''));
    }
    rows.push(PROJECT_REKAP_HEADERS_.map(function(h){return obj[h]===undefined?'':obj[h];}));
  }
  // Pastikan struktur dan urutan kolom persis sesuai spesifikasi; pemetaan berdasarkan nama header menjaga data lama.
  sh.clearContents();
  sh.getRange(1,1,1,PROJECT_REKAP_HEADERS_.length).setValues([PROJECT_REKAP_HEADERS_]);
  if(rows.length) sh.getRange(2,1,rows.length,PROJECT_REKAP_HEADERS_.length).setValues(rows);
  sh.setFrozenRows(1); return sh;
}
function projectSyncRekapRowBase_(record) {
  if(!record || !record.ID_TRX_PRJ_MASUK) return '';
  var categoryKey = String(record.KATEGORI || '').trim().toUpperCase();
  var configuredTargets = getProjectTargets_();
  if (categoryKey === 'DONASI' || !(Number(configuredTargets[categoryKey]) > 0)) return ''; // Hanya kategori dengan target nominal yang masuk REKAP_IURAN_PROJECT.
  var sh=getProjectRekapSheet_(), data=sh.getDataRange().getValues(), headers=data[0].map(function(x){return String(x||'').trim().toUpperCase();}), ix={};
  headers.forEach(function(h,i){ix[h]=i;});
  var props=PropertiesService.getScriptProperties(), trxId=String(record.ID_TRX_PRJ_MASUK||''), propKey=trxId?'PROJECT_REKAP_ID_'+trxId:'';
  var id=propKey?String(props.getProperty(propKey)||''):'';
  if(!id) id='CKP-'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  if(propKey) props.setProperty(propKey,id);
  var ver=String(record.VERIFIKASI_ADMIN||'').trim();
  var payStatus=String(record.STATUS_PEMBAYARAN||'').trim().toUpperCase();
  var verUpper=ver.toUpperCase();
  var status=String(record.STATUS||'').trim().toUpperCase();
  if(String(record.KATEGORI||'').trim().toUpperCase()==='DONASI'){status='-';}
  else if(!status || status==='SUDAH TERVERIFIKASI' || status==='MENUNGGU VERIFIKASI'){
    status=verUpper==='SUDAH TERVERIFIKASI'?'BELUM LUNAS':(verUpper==='DITOLAK'?'BELUM LUNAS':(verUpper.indexOf('MENUNGGU')>=0?'MENUNGGU':(payStatus==='-'?'-':'BELUM LUNAS')));
  }
  var vals={ID_CEKLIST_PRJ:id,ID_WARGA:record.ID_WARGA||'',NAMA_WARGA:record.NAMA_WARGA||'',STATUS_TINGGAL:record.STATUS_TINGGAL||'',BLOK_RUMAH:record.BLOK_RUMAH||'',NO_RUMAH:record.NO_RUMAH||'',TAHUN:record.TAHUN||'',BULAN:record.BULAN||'',NOMINAL:Number(record.CREDIT!==undefined?record.CREDIT:(record.NOMINAL||0))||0,TANGGAL_PEMBAYARAN:record.TANGGAL_PEMBAYARAN||'',ID_TRX:record.ID_TRX_PRJ_MASUK||'',BUKTI_PEMBAYARAN:record.BUKTI_PEMBAYARAN||record.BUKTI||'',KATEGORI:record.KATEGORI||'',STATUS:status};
  var row=PROJECT_REKAP_HEADERS_.map(function(h){return vals[h]===undefined?'':vals[h];});
  if(data.length>1){for(var j=1;j<data.length;j++){var sameChecklist=id&&String(data[j][ix.ID_CEKLIST_PRJ]||'')===id;var sameTrx=ix.ID_TRX!==undefined&&String(data[j][ix.ID_TRX]||'')===trxId;if(sameChecklist||sameTrx){if(ix.ID_CEKLIST_PRJ!==undefined)row[ix.ID_CEKLIST_PRJ]=data[j][ix.ID_CEKLIST_PRJ]||id;sh.getRange(j+1,1,1,row.length).setValues([row]);projectWriteKasReference_(record.ID_TRX_PRJ_MASUK,row[ix.ID_CEKLIST_PRJ]);return row[ix.ID_CEKLIST_PRJ];}}}
  sh.appendRow(row); projectWriteKasReference_(record.ID_TRX_PRJ_MASUK,id); return id;
}
function projectWriteKasReference_(trxId, ceklistId) {
  if(!trxId) return;
  return;
}
/** Normalisasi nama kategori project. Mengembalikan '' bila bukan kategori project. */
function projectNormKategori_(v) {
  var k = String(v || '').trim().toUpperCase();
  if (k === 'PEMBANGUNAN') k = 'PEMBANGUNAN LINGKUNGAN';
  if (k === 'EVENT AGUSTUS' || k === 'AGUSTUS') k = '17 AGUSTUS';
  if (k === 'EVENT MAULID' || k === 'MAULID') k = 'MAULID NABI';
  if (cashIsMutasiPindahDana_(k, '')) return 'MUTASI PINDAH DANA'; // mutasi antar metode: selalu valid di Project
  var cats = PROJECT_KATEGORI_.slice();
  try { cats = cats.concat(getProjectCategories_().map(function(x) { return x.nama; })); } catch (e) {}
  if (k === 'PEMBANGUNAN LINGKUNGAN') return k; // kompatibilitas transaksi historis
  return cats.indexOf(k) >= 0 ? k : '';
}

function getProjectCode_(kategori, tipe) {
  var nama = String(kategori || '').trim().toUpperCase();
  var list = getMappingKodeTransaksi_(tipe);
  if (list[nama] !== undefined && list[nama] !== '') return list[nama];
  var alias = PROJECT_ALIAS_MAPPING_[nama];
  if (alias && list[alias] !== undefined) return list[alias];
  return '';
}

/** Daftar kategori project bawaan dan kategori yang dibuat pengurus. */
function getProjectCategories_() {
  if (!PROJECT_MAPPING_READY_) { try { setupProjectMapping_(); PROJECT_MAPPING_READY_ = true; } catch (eMap) { Logger.log('setupProjectMapping_: ' + eMap.message); } }
  var out = PROJECT_DEFAULT_CATEGORIES_.map(function(n) { return { nama: n, nominal: n === 'THR' ? 50000 : 0, bawaan: true }; });
  try {
    var sh = getAppSheet_('Settings');
    if (sh && sh.getLastRow() > 1) {
      var m = getColumnMap_(sh), d = sh.getDataRange().getValues();
      for (var i = 1; i < d.length; i++) {
        if (String(d[i][m['key']] || '').trim().toLowerCase() === 'project_categories') {
          var saved = JSON.parse(d[i][m['value']] || '[]');
          (Array.isArray(saved) ? saved : []).forEach(function(x) {
            var nama = String(x.nama || '').trim().toUpperCase();
            if (nama && !out.some(function(y) { return y.nama === nama; })) out.push({ nama: nama, nominal: Number(x.nominal) || 0, bawaan: false, aktif: x.aktif !== false });
          });
        }
      }
    }
  } catch (e) { Logger.log('getProjectCategories_: ' + e.message); }
  // Jaga kategori lama tetap dapat dibaca untuk transaksi historis.
  if (!out.some(function(x) { return x.nama === 'PEMBANGUNAN LINGKUNGAN'; })) out.push({ nama: 'PEMBANGUNAN LINGKUNGAN', nominal: 250000, bawaan: true, historis: true });
  return out;
}

function getProjectCategories(token) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (!projectFeatureVisible_()) return projectHiddenResponse_();
  return { success: true, data: getProjectCategories_() };
}

/**
 * Opsi kategori project yang memang aktif dan memiliki target iuran.
 * Endpoint khusus dropdown Rekap Iuran terpadu; tidak perlu memuat seluruh rekap transaksi.
 */
function getProjectCategoryOptions(token) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (!projectFeatureVisible_()) return projectHiddenResponse_();
  if (auth.role === 'Security') return { success: false, message: 'Role Security tidak memiliki akses kategori iuran project.' };
  try {
    var targets = getProjectTargets_();
    var categories = getProjectCategories_()
      .filter(function(x) {
        var nama = String(x.nama || '').trim().toUpperCase();
        return nama && nama !== 'DONASI' && !x.historis && x.aktif !== false && Number(targets[nama]) > 0;
      })
      .map(function(x) { return String(x.nama || '').trim().toUpperCase(); });
    return { success: true, data: categories };
  } catch (e) {
    return { success: false, message: e.message || String(e), data: [] };
  }
}

/**
 * Membaca rekening khusus Project/Sosial langsung dari Settings.
 * Data rekening hanya diberikan kepada sesi yang sudah terautentikasi.
 */
function getProjectPaymentInfo(token) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (!projectFeatureVisible_()) return projectHiddenResponse_();
  if (auth.role === 'Security') return { success: false, message: 'Role Security tidak memiliki akses pembayaran iuran.' };
  var out = { bank: '', no: '', atas_nama: '', warning: 'Gunakan rekening khusus pembayaran iuran Project/Sosial.' };
  var sh = getAppSheet_('Settings');
  if (!sh || sh.getLastRow() < 2) return { success: true, data: out, configured: false };
  var map = getColumnMap_(sh), data = sh.getDataRange().getValues();
  var keys = {
    rekening_project_bank: 'bank',
    rekening_project_no: 'no',
    rekening_project_atas_nama: 'atas_nama',
    rekening_project_warning: 'warning'
  };
  for (var i = 1; i < data.length; i++) {
    var key = String(v2Cell_(data[i], map, 'KEY', '') || '').trim().toLowerCase();
    if (!keys[key]) continue;
    out[keys[key]] = String(v2Cell_(data[i], map, 'VALUE', '') || '').trim();
  }
  if (!out.warning) out.warning = 'Gunakan rekening khusus pembayaran iuran Project/Sosial.';
  var configured = !!(out.bank && out.no && out.atas_nama);
  return { success: true, data: out, configured: configured };
}

/** Buat kategori project baru dengan satu kode mapping yang sama untuk dua arah. */
function createProjectCategory(token, nama, nominal) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    nama = String(nama || '').trim().replace(/\s+/g, ' ').toUpperCase();
    if (!nama || nama.length > 60) throw new Error('Nama project wajib diisi (maksimal 60 karakter).');
    if (PROJECT_DEFAULT_CATEGORIES_.indexOf(nama) >= 0 || nama === 'PEMBANGUNAN LINGKUNGAN') throw new Error('Kategori tersebut sudah tersedia.');
    var categories = getProjectCategories_();
    if (categories.some(function(x) { return x.nama === nama; })) throw new Error('Kategori project sudah ada.');
    var target = Math.max(0, Number(String(nominal || 0).replace(/[^0-9]/g, '')) || 0);
    var sheet = getAppSheet_('MappingKode');
    if (!sheet) throw new Error('Sheet MappingKode tidak ditemukan.');
    var m = getColumnMap_(sheet), data = sheet.getDataRange().getValues(), code = 1;
    data.slice(1).forEach(function(r) { code = Math.max(code, (Number(r[m['kode']]) || 0) + 1); });
    ['Pemasukan', 'Pengeluaran'].forEach(function(tipe) {
      sheet.appendRow([code, nama, tipe, (tipe === 'Pemasukan' ? 'Pemasukan project ' : 'Pengeluaran project ') + nama]);
    });
    categories.push({ nama: nama, nominal: target, bawaan: false });
    var settings = getAppSheet_('Settings'), sm = getColumnMap_(settings), sd = settings.getDataRange().getValues(), saved = false;
    for (var i = 1; i < sd.length; i++) {
      if (String(sd[i][sm['key']] || '').toLowerCase() === 'project_categories') {
        settings.getRange(i + 1, sm['value'] + 1).setValue(JSON.stringify(categories.filter(function(x) { return !x.historis && !x.bawaan; })));
        saved = true; break;
      }
    }
    if (!saved) settings.appendRow(['PROJECT_CATEGORIES', JSON.stringify(categories.filter(function(x) { return !x.historis && !x.bawaan; }))]);
    var targets = getProjectTargets_(); targets[nama] = target;
    var targetRow = -1;
    for (var j = 1; j < sd.length; j++) if (String(sd[j][sm['key']] || '').toLowerCase() === 'nominal_project') targetRow = j + 1;
    if (targetRow > 0) settings.getRange(targetRow, sm['value'] + 1).setValue(JSON.stringify(targets));
    else settings.appendRow(['NOMINAL_PROJECT', JSON.stringify(targets)]);
    logAction_(auth.username, 'CREATE_PROJECT_CATEGORY', 'Membuat kategori project ' + nama + ' dengan mapping ' + code);
    return { success: true, kategori: nama, code: code, data: getProjectCategories_() };
  } catch (e) { return { success: false, message: e.message || String(e) }; }
  finally { try { lock.releaseLock(); } catch (e2) {} }
}

/** Kelola kategori project custom: edit/hapus hanya bila belum dipakai; kategori terpakai dapat dinonaktifkan. */
function manageProjectCategory(token, oldName, action, newName, nominal) {
  var auth=requireRole_(token,'Staff'); if(!auth.authorized)return auth;
  var lock=LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    oldName=String(oldName||'').trim().toUpperCase(); action=String(action||'').toLowerCase();
    if(!oldName)throw new Error('Kategori tidak valid.');
    var cats=getProjectCategories_(), item=cats.filter(function(x){return x.nama===oldName;})[0];
    if(!item||item.bawaan||item.historis)throw new Error('Kategori bawaan/historis tidak dapat diubah.');
    var settings=getAppSheet_('Settings'), sm=getColumnMap_(settings), sd=settings.getDataRange().getValues(), saved=[];
    for(var i=1;i<sd.length;i++)if(String(sd[i][sm['key']]||'').toLowerCase()==='project_categories'){try{saved=JSON.parse(sd[i][sm['value']]||'[]')}catch(e){};break;}
    var entry=saved.filter(function(x){return String(x.nama||'').toUpperCase()===oldName;})[0]; if(!entry)throw new Error('Kategori tidak ditemukan di pengaturan.');
    var ss=SpreadsheetApp.getActiveSpreadsheet(), sheets=['KAS_ALL_PROJECT_TRANSFER','KAS_ALL_PROJECT_TUNAI'];
    function used(name){return sheets.some(function(sn){var sh=ss.getSheetByName(sn);if(!sh||sh.getLastRow()<2)return false;var h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(function(v){return String(v).toUpperCase();});var ix=h.indexOf('KATEGORI');if(ix<0)return false;return sh.getRange(2,ix+1,sh.getLastRow()-1,1).getDisplayValues().some(function(r){return String(r[0]).trim().toUpperCase()===name;});});}
    if(action==='deactivate'){entry.aktif=false;}
    else if(action==='delete'){
      if(used(oldName))throw new Error('Kategori sudah memiliki transaksi. Gunakan Nonaktifkan agar data lama tetap tersimpan.');
      saved=saved.filter(function(x){return String(x.nama||'').toUpperCase()!==oldName;});
      var targets=getProjectTargets_();delete targets[oldName];
      var trow=-1;for(var z=1;z<sd.length;z++)if(String(sd[z][sm['key']]||'').toLowerCase()==='nominal_project')trow=z+1;
      if(trow>0)settings.getRange(trow,sm['value']+1).setValue(JSON.stringify(targets));
    } else if(action==='edit'){
      if(used(oldName))throw new Error('Kategori sudah memiliki transaksi sehingga namanya tidak dapat diubah. Nonaktifkan kategori ini dan buat kategori baru.');
      var nn=String(newName||'').trim().replace(/\s+/g,' ').toUpperCase();if(!nn||nn.length>60)throw new Error('Nama kategori baru wajib diisi (maksimal 60 karakter).');
      if(cats.some(function(x){return x.nama===nn&&nn!==oldName;}))throw new Error('Nama kategori sudah digunakan.');
      entry.nama=nn;entry.nominal=Math.max(0,Number(String(nominal||0).replace(/[^0-9]/g,''))||0);entry.aktif=true;
      var targets=getProjectTargets_();targets[nn]=entry.nominal;delete targets[oldName];
      var trow2=-1;for(var q=1;q<sd.length;q++)if(String(sd[q][sm['key']]||'').toLowerCase()==='nominal_project')trow2=q+1;
      if(trow2>0)settings.getRange(trow2,sm['value']+1).setValue(JSON.stringify(targets));
      var map=getAppSheet_('MappingKode');if(map&&map.getLastRow()>1){var mm=getColumnMap_(map),md=map.getDataRange().getValues();for(var k=1;k<md.length;k++)if(String(md[k][mm['kategori']]||'').toUpperCase()===oldName)map.getRange(k+1,mm['kategori']+1).setValue(nn);}
    } else throw new Error('Aksi tidak dikenal.');
    if(action!=='delete'&&saved.indexOf(entry)<0){/* entry object is already in saved */}
    var row=-1;for(var j=1;j<sd.length;j++)if(String(sd[j][sm['key']]||'').toLowerCase()==='project_categories')row=j+1;
    if(row>0)settings.getRange(row,sm['value']+1).setValue(JSON.stringify(saved));
    logAction_(auth.username,'MANAGE_PROJECT_CATEGORY',action+' kategori '+oldName);
    return {success:true,data:getProjectCategories_()};
  }catch(e){return {success:false,message:e.message||String(e)};}finally{try{lock.releaseLock();}catch(e2){}}
}

/** Nominal target iuran project per kategori (dari Pengaturan; tidak dibedakan menetap/tidak menetap). */
function getProjectTargets_() {
  var out = {};
  Object.keys(PROJECT_DEFAULT_TARGET_).forEach(function(k) { out[k] = PROJECT_DEFAULT_TARGET_[k]; });
  try { getProjectCategories_().forEach(function(x) { if (!x.historis && out[x.nama] === undefined) out[x.nama] = Number(x.nominal) || 0; }); } catch (e0) {}
  try {
    var sh = getAppSheet_('Settings');
    if (sh && sh.getLastRow() > 1) {
      var m = getColumnMap_(sh), d = sh.getDataRange().getValues();
      for (var i = 1; i < d.length; i++) {
        if (String(d[i][m['key']] || '').trim().toLowerCase() === 'nominal_project') {
          var o = {};
          try { o = JSON.parse(d[i][m['value']]); } catch (e) { o = {}; }
          Object.keys(o || {}).forEach(function(k) {
            var kk = projectNormKategori_(k);
            if (kk) out[kk] = Number(o[k]) || 0;
          });
          break;
        }
      }
    }
  } catch (e2) { Logger.log('getProjectTargets_: ' + e2.message); }
  out['DONASI'] = 0; // donasi sukarela: tidak ada target
  return out;
}

function projectDateParts_(d) {
  var dt = d ? new Date(d) : new Date();
  if (isNaN(dt.getTime())) dt = new Date();
  var tz = Session.getScriptTimeZone();
  return {
    date: dt,
    tahun: String(Utilities.formatDate(dt, tz, 'yyyy')),
    bulan: MONTH_LABELS_[Number(Utilities.formatDate(dt, tz, 'M')) - 1]
  };
}

function projectFmtRp_(n) {
  return 'Rp ' + String(Math.round(Number(n) || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

/**
 * Hitung akumulasi (TOTAL) & status LUNAS per grup warga + kategori + tahun.
 * - Hanya pembayaran SUDAH TERVERIFIKASI yang dihitung.
 * - LUNAS jika akumulasi >= target. Bila target belum diatur (0) maka LUNAS setelah ada 1 pembayaran terverifikasi.
 * - Semua baris dalam grup yang sama ikut berubah menjadi LUNAS bersamaan (sesuai ketentuan).
 * - DONASI tidak punya status lunas ('-').
 * Mengisi properti: total, group_total, target, status (tampilan), status_sheet_new (disimpan ke sheet).
 */
function projectComputeGroups_(rows, targets) {
  var groups = {};
  rows.forEach(function(r) {
    if (r.verifikasi === PROJECT_ST_TOLAK_) {
      r.total = 0; r.group_total = 0; r.target = targets[r.kategori] || 0;
      r.status = 'DITOLAK'; r.status_sheet_new = 'DITOLAK';
      return;
    }
    var who = r.id_warga || ('X:' + r.nama.toUpperCase());
    var key = who + '|' + r.kategori + '|' + r.tahun;
    (groups[key] = groups[key] || []).push(r);
  });
  Object.keys(groups).forEach(function(key) {
    var list = groups[key].slice().sort(function(a, b) { return (a.ts - b.ts) || (a.row - b.row); });
    var kat = list[0].kategori;
    var target = targets[kat] || 0;
    var verifiedTotal = 0;
    list.forEach(function(r) { if (r.verifikasi === PROJECT_ST_OK_) verifiedTotal += r.nominal; });
    var lunas = (kat !== 'DONASI') && verifiedTotal > 0 && (target > 0 ? verifiedTotal >= target : true);
    var run = 0;
    list.forEach(function(r) {
      if (r.verifikasi === PROJECT_ST_OK_) run += r.nominal;
      r.total = run;
      r.group_total = verifiedTotal;
      r.target = target;
      r.lunas = lunas;
      if (kat === 'DONASI') { r.status = '-'; r.status_sheet_new = '-'; }
      else if (r.verifikasi !== PROJECT_ST_OK_) { r.status = 'MENUNGGU'; r.status_sheet_new = 'BELUM LUNAS'; }
      else if (lunas) { r.status = 'LUNAS'; r.status_sheet_new = 'LUNAS'; }
      else { r.status = 'BELUM LUNAS'; r.status_sheet_new = 'BELUM LUNAS'; }
    });
  });
  return rows;
}

function projectFindWarga_(idWarga) {
  var wsh = getAppSheet_('Warga');
  if (!wsh) return null;
  var wm = getColumnMap_(wsh), wd = wsh.getDataRange().getValues();
  for (var i = 1; i < wd.length; i++) {
    if (String(v2Cell_(wd[i], wm, 'ID_WARGA', '')) === String(idWarga)) {
      return {
        id_warga: String(idWarga),
        nama: String(v2Cell_(wd[i], wm, 'NAMA', '') || ''),
        blok: String(v2Cell_(wd[i], wm, 'BLOK_RUMAH', '') || ''),
        no: String(v2Cell_(wd[i], wm, 'NO_RUMAH', '') || ''),
        status_tinggal: normalizeStay_(v2Cell_(wd[i], wm, 'STATUS_TINGGAL', '')),
        no_hp: sanitizePhone_(v2Cell_(wd[i], wm, 'NO_HP', v2Cell_(wd[i], wm, 'TELP', '')))
      };
    }
  }
  return null;
}

/**
 * Warga / petugas membayar iuran project (cicilan diperbolehkan).
 * Bulan & tahun diambil otomatis dari tanggal hari ini (realtime). Status awal: MENUNGGU VERIFIKASI.
 */
function submitProjectPayment(token, form) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (!projectFeatureVisible_()) return projectHiddenResponse_();
  if (auth.role === 'Security') return { success: false, message: 'Role Security tidak memiliki akses pembayaran iuran.' };
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    form = form || {};
    lock.waitLock(15000); locked = true;
    var idWarga = auth.role === 'Warga' ? String(auth.id_warga || '') : String(form.id_warga || '').trim();
    if (!idWarga) throw new Error(auth.role === 'Warga' ? 'Akun belum terhubung ke ID warga.' : 'Pilih warga terlebih dahulu.');
    var kategori = projectNormKategori_(form.kategori);
    if (!kategori) throw new Error('Kategori iuran project tidak valid.');
    var nominal = Number(String(form.nominal || form.kredit || '').replace(/[^0-9]/g, ''));
    if (!(nominal > 0)) throw new Error('Nominal pembayaran wajib diisi.');
    if (!form.bukti_pembayaran) throw new Error('Bukti pembayaran wajib diunggah.');
    var warga = projectFindWarga_(idWarga);
    if (!warga) throw new Error('Data warga tidak ditemukan.');

    var parts = projectDateParts_(new Date());
    var targets = getProjectTargets_();
    if (kategori !== 'DONASI') {
      var verified = 0, pending = 0;
      projectReadMasuk_().forEach(function(r) {
        if (r.id_warga !== idWarga || r.kategori !== kategori || String(r.tahun) !== parts.tahun) return;
        if (r.verifikasi === PROJECT_ST_OK_) verified += r.nominal;
        else if (r.verifikasi === PROJECT_ST_MENUNGGU_) pending += r.nominal;
      });
      var target = targets[kategori] || 0;
      if (target > 0) {
        if (verified >= target) throw new Error('Iuran ' + kategori + ' tahun ' + parts.tahun + ' sudah LUNAS.');
        var sisa = target - verified - pending;
        if (sisa <= 0) throw new Error('Pembayaran ' + kategori + ' yang menunggu verifikasi sudah mencukupi tagihan.');
        if (nominal > sisa) throw new Error('Nominal melebihi sisa tagihan ' + kategori + ' (sisa ' + projectFmtRp_(sisa) + ').');
      } else if (verified > 0 || pending > 0) {
        throw new Error('Iuran ' + kategori + ' tahun ' + parts.tahun + ' sudah tercatat' + (pending > 0 ? ' / menunggu verifikasi.' : '.'));
      }
    }

    var id = 'KMP-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    var vals = {
      ID_TRX_PRJ_MASUK: id,
      USERNAME: auth.username,
      ID_WARGA: idWarga,
      NAMA_WARGA: warga.nama,
      STATUS_TINGGAL: warga.status_tinggal,
      BLOK_RUMAH: warga.blok,
      NO_RUMAH: warga.no,
      TAHUN: parts.tahun,
      BULAN: parts.bulan,
      TANGGAL_PEMBAYARAN: parts.date,
      KATEGORI: kategori,
      CREDIT: nominal,
      KREDIT: nominal,
      BUKTI: form.bukti_pembayaran,
      STATUS_PEMBAYARAN: kategori === 'DONASI' ? '-' : 'BELUM LUNAS',
      VERIFIKASI_ADMIN: PROJECT_ST_MENUNGGU_,
      METODE: form.metode_pembayaran || 'Transfer',
      CODE: getProjectCode_(kategori, 'Pemasukan')
    };
    cashWriteVirtualRow_(CASH_VIEWS_.KasMasukProject, vals);
    rebuildAllCashBalances_(cashPhysicalNames_('PROJECT', vals.METODE));
    if (kategori !== 'DONASI') projectSyncRekapRow_(vals);
    logAction_(auth.username, 'SUBMIT_IURAN_PROJECT', 'Pembayaran ' + kategori + ' ' + projectFmtRp_(nominal) + ' menunggu verifikasi (' + id + ')');

    try {
      var pesan = 'Warga ' + warga.nama + ' bayar iuran ' + kategori + ' sebesar ' + projectFmtRp_(nominal) + '.';
      notifCreate_({ targetRole: 'Bendahara', judul: 'Pembayaran Project/Sosial Menunggu Verifikasi', pesan: pesan, linkPage: 'verifikasi-pembayaran', refType: 'PEMBAYARAN_PROJECT', refId: id });
      notifCreate_({ targetRole: 'Admin', judul: 'Pembayaran Project/Sosial Menunggu Verifikasi', pesan: pesan, linkPage: 'verifikasi-pembayaran', refType: 'PEMBAYARAN_PROJECT', refId: id });
    } catch (eN) { Logger.log('Notif project error: ' + eN.message); }

    return { success: true, id_trx_prj_masuk: id, status_pembayaran: PROJECT_ST_MENUNGGU_ };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  } finally {
    if (locked) lock.releaseLock();
  }
}

/**
 * Catat pemasukan project oleh Admin/Bendahara (default: pihak luar + DONASI), langsung terverifikasi.
 * Donasi / pemasukan project TIDAK ditulis ke KAS_MASUK.
 */
function saveKasMasukProject(token, f) {
  var auth = requireRole_(token, 'Staff');
  if (!auth.authorized) return auth;
  if (!projectFeatureVisible_()) return projectHiddenResponse_();
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    f = f || {};
    lock.waitLock(15000); locked = true;
    // Kategori pemasukan tambahan dari Mapping Kode / Pengaturan (mis. BUNGA BANK) dicatat ke buku Bulanan.
    var reqKat = String(f.kategori || '').trim();
    if (String(f.sumber || '').toLowerCase() === 'bulanan' && reqKat && reqKat.toUpperCase() !== 'DONASI' && !cashIsMutasiPindahDana_(reqKat, '')) {
      var authKat = requireRole_(token, 'Bendahara');
      if (!authKat.authorized) throw new Error('Hanya Bendahara/Admin yang dapat mencatat pemasukan kategori ini.');
      return cashSimpanMasukBulananKategori_(authKat, f);
    }
    var kategori = projectNormKategori_(f.kategori) || 'DONASI';
    var isMutasi = cashIsMutasiPindahDana_(kategori, '');
    if (isMutasi) {
      // Mutasi pindah dana hanya boleh dicatat Bendahara/Admin (langsung terverifikasi, berpasangan otomatis).
      var authMt = requireRole_(token, 'Bendahara');
      if (!authMt.authorized) throw new Error('Hanya Bendahara/Admin yang dapat mencatat mutasi pindah dana.');
      if (String(f.sumber || '').toLowerCase() === 'bulanan') {
        var resB = cashMutasiSimpanMasukBulanan_(auth, f);
        resB.id_trx_prj_masuk = resB.id_trx_masuk;
        return resB;
      }
    }
    var nominal = Number(String(f.kredit || f.nominal || '').replace(/[^0-9]/g, ''));
    if (!(nominal > 0)) throw new Error('Kategori dan nominal wajib diisi.');
    if (!f.bukti_pembayaran && !f.bukti) throw new Error('Bukti pembayaran wajib diunggah.');
    if (isMutasi && !cashMutasiMetode_(f.metode_pembayaran)) throw new Error('Metode pembayaran mutasi pindah dana harus Tunai atau Transfer.');

    var warga = null;
    if (!isMutasi && f.id_warga && String(f.id_warga) !== 'EXTERNAL') {
      warga = projectFindWarga_(f.id_warga);
      if (!warga) throw new Error('Data warga tidak ditemukan.');
    }
    var namaPembayar = isMutasi ? 'MUTASI PINDAH DANA' : (warga ? warga.nama : sanitizeInput_(f.nama_pembayar || '', 120));
    if (!namaPembayar) throw new Error('Nama pembayar wajib diisi.');

    var tgl = f.tanggal ? cashStampTanggal_(f.tanggal) : new Date();
    if (isNaN(tgl.getTime())) tgl = new Date();
    var parts = projectDateParts_(tgl);
    var bulan = String(f.bulan_iuran || f.bulan || '').trim() || parts.bulan;
    var tahun = String(f.tahun_iuran || f.tahun || '').trim() || parts.tahun;

    var id = 'KMP-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    var vals = {
      ID_TRX_PRJ_MASUK: id,
      USERNAME: auth.username,
      ID_WARGA: warga ? warga.id_warga : '',
      NAMA_WARGA: namaPembayar,
      STATUS_TINGGAL: warga ? warga.status_tinggal : '-',
      BLOK_RUMAH: warga ? warga.blok : '-',
      NO_RUMAH: warga ? warga.no : '-',
      TAHUN: tahun,
      BULAN: bulan,
      TANGGAL_PEMBAYARAN: tgl,
      KATEGORI: kategori,
      CREDIT: nominal,
      KREDIT: nominal,
      BUKTI: f.bukti_pembayaran || f.bukti || '',
      STATUS_PEMBAYARAN: kategori === 'DONASI' ? '-' : 'BELUM LUNAS',
      VERIFIKASI_ADMIN: ((auth.role === 'Staff' && !isMutasi) ? 'MENUNGGU VERIFIKASI' : PROJECT_ST_OK_),
      METODE: f.metode_pembayaran || '',
      CODE: getProjectCode_(kategori, 'Pemasukan')
    };
    if (isMutasi) {
      var ketMt = sanitizeInput_(f.keterangan || '', 500), mtAsal = cashMutasiMetode_(f.metode_pembayaran), mtLawan = mtAsal === 'TUNAI' ? 'TRANSFER' : 'TUNAI';
      vals.KETERANGAN = 'Mutasi pindah dana dari ' + cashMutasiLabel_(mtLawan) + ' ke ' + cashMutasiLabel_(mtAsal) + (ketMt ? ' - ' + ketMt : '');
      vals.STATUS_PEMBAYARAN = PROJECT_ST_OK_;
      vals.CODE = vals.CODE || 33;
    }
    // Tulis langsung ke view fisik gabungan agar CREDIT selalu dipetakan ke kolom KREDIT.
    cashWriteVirtualRow_(CASH_VIEWS_.KasMasukProject, vals);
    if (isMutasi) {
      try {
        cashMutasiTulisPasangan_('PROJECT', 'MASUK', { id: id, tanggal: tgl, kategori: kategori, keterangan: sanitizeInput_(f.keterangan || '', 500), metode: f.metode_pembayaran, nominal: nominal, username: auth.username, bukti: f.bukti_pembayaran || f.bukti || '' });
      } catch (eP) {
        cashMutasiHapusById_('PROJECT', id, false);
        throw new Error('Pasangan pengeluaran mutasi gagal dicatat, transaksi dibatalkan: ' + (eP.message || eP));
      }
    }
    rebuildAllCashBalances_();
    if (kategori !== 'DONASI' && !isMutasi) {
      projectSyncRekapRow_(vals);
      if (warga) projectSyncStatus_(warga.id_warga, namaPembayar, kategori, tahun);
    }
    logAction_(auth.username, 'CREATE_KAS_MASUK_PROJECT', 'Mencatat pemasukan project ' + id + ' (' + kategori + ')');
    return { success: true, id_trx_prj_masuk: id, id_trx_masuk: id };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  } finally {
    if (locked) lock.releaseLock();
  }
}

/** Catat pengeluaran project (Admin/Bendahara). Otomatis masuk Arus Kas Project/Sosial. */
function saveKasKeluarProject(token, f) {
  var auth = requireRole_(token, 'Bendahara');
  if (!auth.authorized) return auth;
  if (!projectFeatureVisible_()) return projectHiddenResponse_();
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    f = f || {};
    lock.waitLock(15000); locked = true;
    var kategori = projectNormKategori_(f.kategori);
    if (!kategori) throw new Error('Kategori pengeluaran project tidak valid.');
    var debit = Number(String(f.debit || f.jumlah || '').replace(/[^0-9]/g, ''));
    if (!(debit > 0)) throw new Error('Kategori dan nominal pengeluaran wajib diisi.');
    if (!f.bukti_pembayaran && !f.bukti) throw new Error('Bukti pembayaran pengeluaran wajib diunggah.');
    var qty = Number(f.qty);
    if (!(qty > 0)) qty = 1;

    var sh = getProjectSheet_('keluar'), m = getColumnMap_(sh);
    var row = new Array(sh.getLastColumn()).fill('');
    var id = 'KKP-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    var tgl = f.tanggal ? cashStampTanggal_(f.tanggal) : new Date();
    if (isNaN(tgl.getTime())) tgl = new Date();
    var vals = {
      ID_TRX_PRJ_KELUAR: id,
      USERNAME: auth.username,
      FULLNAME: v2Fullname_(auth.username),
      TANGGAL: tgl,
      KATEGORI: kategori,
      KETERANGAN: sanitizeInput_(f.keterangan || '', 500),
      QTY: qty,
      METODE_PEMBAYARAN: f.metode_pembayaran || '',
      DEBIT: debit,
      CODE: getProjectCode_(kategori, 'Pengeluaran'),
      BUKTI_PEMBAYARAN: f.bukti_pembayaran || f.bukti || '',
      BUKTI_KEGIATAN: f.bukti_kegiatan || ''
    };
    if (!vals.KETERANGAN) throw new Error('Keterangan wajib diisi.');
    var isMutasiP = cashIsMutasiPindahDana_(kategori, vals.CODE);
    if (isMutasiP && !cashMutasiMetode_(vals.METODE_PEMBAYARAN)) throw new Error('Metode pembayaran mutasi pindah dana harus Tunai atau Transfer.');
    Object.keys(vals).forEach(function(k) { v2Set_(row, m, k, vals[k]); });
    sh.appendRow(row);
    // Mutasi pindah dana: otomatis catat pemasukan pasangan di buku Project metode sebaliknya.
    if (isMutasiP) {
      try {
        cashMutasiTulisPasangan_('PROJECT', 'KELUAR', { id: id, tanggal: tgl, kategori: kategori, keterangan: vals.KETERANGAN, metode: vals.METODE_PEMBAYARAN, nominal: debit, username: auth.username, bukti: vals.BUKTI_PEMBAYARAN });
      } catch (eP) {
        cashMutasiHapusById_('PROJECT', id, false);
        throw new Error('Pasangan pemasukan mutasi gagal dicatat, transaksi dibatalkan: ' + (eP.message || eP));
      }
    }
    rebuildAllCashBalances_();
    logAction_(auth.username, 'CREATE_KAS_KELUAR_PROJECT', 'Mencatat pengeluaran project ' + id + ' (' + kategori + ')' + (isMutasiP ? ' + pasangan ' + cashMutasiPairId_(id) : ''));
    return { success: true, id_trx_prj_keluar: id, id_trx_keluar: id };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  } finally {
    if (locked) lock.releaseLock();
  }
}

/** Data Arus Kas Project/Sosial. Seluruh pembacaan memakai satu adapter fisik
 * yang sama dengan transaksi Project, sehingga kolom virtual tidak dibaca ulang
 * melalui wrapper sheet kedua yang rawan berbeda mapping. */
function projectArusKasData_(auth) {
  var out = { masuk: [], keluar: [] };
  if (!auth || auth.role === 'Security') return out;
  try {
    projectReadMasuk_().forEach(function(r) {
      var own = auth.role !== 'Warga' || (r.id_warga && String(r.id_warga) === String(auth.id_warga || ''));
      if (!own && r.verifikasi !== PROJECT_ST_OK_) return;
      out.masuk.push({
        id_iuran: r.id, id_warga: r.id_warga, nama_warga: r.nama, bulan: r.bulan, tahun: r.tahun,
        jumlah: Number(r.nominal) || 0, saldo: Number(r.saldo) || 0, tanggal_bayar: r.tanggal, ts: r.ts || 0,
        petugas_penerima: r.verifier_name || '', kategori: r.kategori, metode: r.metode,
        bukti: own ? r.bukti : '', status_pembayaran: r.verifikasi, keterangan: ''
      });
    });
    projectReadKeluar_().forEach(function(r) {
      out.keluar.push({
        id_keluar: r.id_keluar,
        keperluan: String(r.keterangan || ''),
        jumlah: Number(r.jumlah) || 0,
        saldo: Number(r.saldo) || 0,
        tanggal_keluar: safeDateFormat_(r.tanggal),
        ts: (r.tanggal instanceof Date ? r.tanggal.getTime() : new Date(r.tanggal).getTime()) || 0,
        petugas: String(r.fullname || r.username || ''),
        kategori: projectNormKategori_(r.kategori) || String(r.kategori || ''),
        metode: String(r.metode || ''),
        bukti: String(r.bukti || ''),
        bukti_kegiatan: String(r.bukti_kegiatan || ''),
        qty: Number(r.qty) || 1
      });
    });
  } catch (e) {
    Logger.log('projectArusKasData_ error: ' + (e && e.stack ? e.stack : e));
  }
  return out;
}

/** Rekap Iuran Project/Sosial (daftar pembayaran per tahun). Warga hanya melihat miliknya sendiri. */
function getRekapProject(token, tahun) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (!projectFeatureVisible_()) return projectHiddenResponse_();
  if (auth.role === 'Security') return { success: false, message: 'Role Security tidak memiliki akses Rekap Iuran Project/Sosial.' };
  try {
    // Endpoint rekap bersifat read-only. Sinkronisasi REKAP_IURAN_PROJECT
    // dilakukan saat transaksi dibuat/diverifikasi, bukan setiap halaman dibuka.
    tahun = String(tahun || new Date().getFullYear());
    var targets = getProjectTargets_();
    var categories = getProjectCategories_().filter(function(x) { return !x.historis && x.aktif !== false && Number(targets[String(x.nama||'').toUpperCase()]) > 0; }).map(function(x) { return x.nama; });
    var rows = projectReadMasuk_();
    projectComputeGroups_(rows, targets);
    var wsh = getAppSheet_('Warga');
    var wm = wsh ? getColumnMap_(wsh) : {}, wd = wsh ? wsh.getDataRange().getValues() : [];
    var residents = [], phones = {};
    for (var i = 1; i < wd.length; i++) {
      var id = String(v2Cell_(wd[i], wm, 'ID_WARGA', '') || '').trim();
      if (!id) continue;
      var resident = {
        id_warga: id,
        nama: String(v2Cell_(wd[i], wm, 'NAMA', '') || ''),
        blok_rumah: String(v2Cell_(wd[i], wm, 'BLOK_RUMAH', '') || ''),
        no_rumah: String(v2Cell_(wd[i], wm, 'NO_RUMAH', '') || ''),
        status_tinggal: normalizeStay_(v2Cell_(wd[i], wm, 'STATUS_TINGGAL', '')),
        status_warga: String(v2Cell_(wd[i], wm, 'STATUS_WARGA', 'Aktif') || 'Aktif')
      };
      phones[id] = sanitizePhone_(v2Cell_(wd[i], wm, 'NO_HP', v2Cell_(wd[i], wm, 'TELP', '')));
      residents.push(resident);
    }
    if (auth.role === 'Warga') residents = residents.filter(function(w) { return w.id_warga === String(auth.id_warga || ''); });
    var byKey = {};
    rows.forEach(function(r) {
      if (String(r.tahun) !== tahun || r.verifikasi === PROJECT_ST_TOLAK_) return;
      var key = r.id_warga + '|' + r.kategori;
      (byKey[key] = byKey[key] || []).push(r);
    });
    var out = [];
    residents.forEach(function(w) {
      categories.forEach(function(kat) {
        var list = byKey[w.id_warga + '|' + kat] || [];
        // Donasi sukarela hanya menampilkan warga yang benar-benar menyumbang.
        if (kat === 'DONASI' && !list.length) return;
        var verified = 0, pending = 0, latest = null, lastVerified = null;
        list.forEach(function(r) {
          if (r.verifikasi === PROJECT_ST_OK_) { verified += Number(r.nominal) || 0; lastVerified = r; }
          else if (r.verifikasi === PROJECT_ST_MENUNGGU_) pending += Number(r.nominal) || 0;
          if (!latest || r.ts > latest.ts) latest = r;
        });
        var target = Number(targets[kat]) || 0;
        var status = kat === 'DONASI' ? '-' :
          ((target > 0 && verified >= target) || (target === 0 && verified > 0) ? 'LUNAS' :
          (pending > 0 ? 'MENUNGGU' : 'BELUM LUNAS'));
        var progress = kat === 'DONASI' ? 0 : (target > 0 ? Math.min(100, Math.round(verified / target * 100)) : (verified > 0 ? 100 : 0));
        out.push({
          id_trx: latest ? latest.id : '', id_warga: w.id_warga, nama: w.nama,
          blok_rumah: w.blok_rumah, no_rumah: w.no_rumah,
          status_tinggal: w.status_tinggal, status_warga: w.status_warga,
          kategori: kat, bulan: latest ? latest.bulan : '', tahun: tahun,
          tanggal: latest ? latest.tanggal : '', nominal: verified,
          total: verified, group_total: verified, pending: pending,
          target: target, progress: progress, status: status,
          verifikasi: verified > 0 ? PROJECT_ST_OK_ : (pending > 0 ? PROJECT_ST_MENUNGGU_ : ''),
          bukti: latest ? latest.bukti : '', metode: latest ? latest.metode : '',
          no_hp: phones[w.id_warga] || '', ts: latest ? latest.ts : 0,
          jumlah_cicilan: list.length
        });
      });
    });
    out.sort(function(a, b) { return String(a.nama).localeCompare(String(b.nama)) || String(a.kategori).localeCompare(String(b.kategori)); });
    return { success: true, data: out, targets: targets, categories: categories, tahun: tahun };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  }
}

/** Data untuk Cetak Bukti (Kartu Iuran Project/Sosial): semua pembayaran terverifikasi 1 warga di 1 tahun. */
function getKartuProjectData(token, idWarga, tahun) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  if (!projectFeatureVisible_()) return projectHiddenResponse_();
  if (auth.role === 'Security') return { success: false, message: 'Role Security tidak memiliki akses.' };
  try {
    idWarga = auth.role === 'Warga' ? String(auth.id_warga || '') : String(idWarga || '').trim();
    if (!idWarga) throw new Error('Cetak bukti hanya tersedia untuk pembayaran warga terdaftar.');
    tahun = String(tahun || new Date().getFullYear());
    var targets = getProjectTargets_();
    var rows = projectReadMasuk_();
    projectComputeGroups_(rows, targets);
    var items = rows.filter(function(r) {
      return r.id_warga === idWarga && String(r.tahun) === tahun && r.verifikasi === PROJECT_ST_OK_;
    }).sort(function(a, b) { return (a.ts - b.ts) || (a.row - b.row); }).map(function(r) {
      return { id_trx: r.id, bulan: r.bulan, nominal: r.nominal, tanggal: r.tanggal, total: r.total, kategori: r.kategori, status: r.status, target: r.target };
    });
    var w = projectFindWarga_(idWarga) || { nama: '', blok: '', no: '', no_hp: '' };
    return { success: true, warga: w, tahun: tahun, items: items, targets: targets };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  }
}

/** Daftar pembayaran project yang menunggu verifikasi (digabung ke getPendingPayments). */
/** Setujui pembayaran project. Dipanggil dari v2ApprovePayment untuk ID KMP- (serta SM- legacy). */
function projectApprove_(auth, id, deferNotif) {
  var lock = LockService.getScriptLock();
  var locked = false, result = null, notifOpts = null, logDetail = '';
  try {
    lock.waitLock(20000); locked = true;
    var ref = cashFindRefById_(CASH_VIEWS_.KasMasukProject, id);
    if (!ref) throw new Error('Transaksi tidak ditemukan.');
    var statusNow = String(ref.STATUS_PEMBAYARAN || '').trim().toUpperCase() || PROJECT_ST_OK_;
    var pm = ref._map || {};
    if (statusNow === PROJECT_ST_OK_ && pm.VERIFIKASI_ADMIN !== undefined) {
      // Idempoten (lihat v2ApprovePayment): ACC ulang setelah timeout tidak dianggap gagal.
      return { success: true, already: true, sumber: 'PROJECT', id_trx_masuk: id, status_pembayaran: PROJECT_ST_OK_,
        id_warga: String(ref.ID_WARGA || ''), bulan_iuran: String(ref.BULAN || ''), tahun_iuran: String(ref.TAHUN || ''),
        kategori: String(ref.KATEGORI || ''), kredit: Number(ref.CREDIT || ref.KREDIT) || 0,
        bukti_pembayaran: String(ref.BUKTI || ref.BUKTI_PEMBAYARAN || '') };
    }
    if (statusNow !== PROJECT_ST_MENUNGGU_) throw new Error('Transaksi bukan pembayaran yang menunggu verifikasi.');
    if (pm.VERIFIKASI_ADMIN === undefined) throw new Error('Kolom VERIFIKASI_ADMIN tidak ditemukan.');
    ref._sheet.getRange(ref._row, pm.VERIFIKASI_ADMIN + 1).setValue(PROJECT_ST_OK_);
    ref.STATUS_PEMBAYARAN = PROJECT_ST_OK_;
    cashInvalidate_();
    // Saldo = rumus yang membaca kolom status; terhitung ulang otomatis. Rebuild penuh tidak diperlukan (tanggal tidak berubah).
    var target = {
      id: String(ref.ID_TRX_PRJ_MASUK || id), id_warga: String(ref.ID_WARGA || ''),
      nama: String(ref.NAMA_WARGA || ''), kategori: String(ref.KATEGORI || ''),
      tahun: String(ref.TAHUN || ''), bulan: String(ref.BULAN || ''),
      nominal: Number(ref.CREDIT || ref.KREDIT) || 0,
      bukti: String(ref.BUKTI || ref.BUKTI_PEMBAYARAN || '')
    };
    var after = projectSyncStatus_(target.id_warga, target.nama, target.kategori, target.tahun) || target;
    var lunas = (after.status === 'LUNAS');
    logDetail = 'Menyetujui pembayaran project ' + id + ' (' + target.kategori + ') oleh ' + v2FullnameFast_(auth.username);
    try {
      var tg = getProjectTargets_()[target.kategori] || 0;
      var info = target.kategori === 'DONASI' ? 'Terima kasih atas donasi Anda.'
        : (lunas ? 'Status: LUNAS.' : 'Total terbayar ' + projectFmtRp_(after.group_total || target.nominal) + (tg > 0 ? ' dari ' + projectFmtRp_(tg) + '.' : '.'));
      notifOpts = { targetIdWarga: target.id_warga, judul: 'Pembayaran Iuran Project/Sosial Diverifikasi',
        pesan: 'Pembayaran ' + target.kategori + ' sebesar ' + projectFmtRp_(target.nominal) + ' telah diverifikasi. ' + info, linkPage: 'rekap-project' };
    } catch (eN) { Logger.log('Notif approve project: ' + eN.message); }
    result = { success: true, sumber: 'PROJECT', id_trx_masuk: id, status_pembayaran: PROJECT_ST_OK_,
      id_warga: target.id_warga, bulan_iuran: target.bulan, tahun_iuran: target.tahun,
      kategori: target.kategori, kredit: target.nominal, bukti_pembayaran: target.bukti, lunas: lunas };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  } finally {
    if (locked) lock.releaseLock();
  }
  try { logAction_(auth.username, 'APPROVE_PAYMENT_PROJECT', logDetail); } catch (eLog) { Logger.log('Log approve project: ' + eLog.message); }
  if (notifOpts) {
    try {
      if (!(deferNotif && approvalNotifDefer_(id, notifOpts))) notifCreate_(notifOpts);
      else result.notif_deferred = true;
    } catch (eN2) { Logger.log('Notif approve project: ' + eN2.message); }
  }
  return result;
}

/** Tolak pembayaran project. Dipanggil dari v2RejectPayment untuk ID KMP- (serta SM- legacy). */
function projectReject_(auth, id, alasan) {
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    lock.waitLock(15000); locked = true;
    var refs = cashVirtualRows_(CASH_VIEWS_.KasMasukProject), ref = null;
    for (var i = 0; i < refs.length; i++) {
      if (String(refs[i].ID_TRX_PRJ_MASUK || '') === String(id)) { ref = refs[i]; break; }
    }
    if (!ref) throw new Error('Transaksi tidak ditemukan.');
    var statusNow = String(ref.STATUS_PEMBAYARAN || '').trim().toUpperCase() || PROJECT_ST_OK_;
    if (statusNow !== PROJECT_ST_MENUNGGU_) throw new Error('Transaksi bukan pembayaran yang menunggu verifikasi.');
    var pm = ref._map || {};
    if (pm.VERIFIKASI_ADMIN === undefined) throw new Error('Kolom VERIFIKASI_ADMIN tidak ditemukan.');
    ref._sheet.getRange(ref._row, pm.VERIFIKASI_ADMIN + 1).setValue(PROJECT_ST_TOLAK_);
    if (pm.STATUS_PEMBAYARAN !== undefined) ref._sheet.getRange(ref._row, pm.STATUS_PEMBAYARAN + 1).setValue('DITOLAK');
    cashInvalidate_();
    rebuildAllCashBalances_([ref._sheet.getName()]);
    var target = { id_warga: String(ref.ID_WARGA || ''), kategori: String(ref.KATEGORI || ''),
      nominal: Number(ref.CREDIT || ref.KREDIT) || 0, bulan: String(ref.BULAN || ''), tahun: String(ref.TAHUN || '') };
    logAction_(auth.username, 'REJECT_PAYMENT_PROJECT', 'Menolak pembayaran project ' + id + ' | alasan: ' + alasan);
    try {
      notifCreate_({ targetIdWarga: target.id_warga, judul: 'Pembayaran Iuran Project/Sosial Ditolak',
        pesan: 'Pembayaran ' + target.kategori + ' sebesar ' + projectFmtRp_(target.nominal) + ' ditolak. Alasan: ' + alasan + '. Silakan bayar ulang di menu Rekap Iuran Project/Sosial.',
        linkPage: 'rekap-project' });
    } catch (eN) { Logger.log('Notif reject project: ' + eN.message); }
    return { success: true, sumber: 'PROJECT', id_trx_masuk: id, status_pembayaran: PROJECT_ST_TOLAK_,
      id_warga: target.id_warga, bulan_iuran: target.bulan, tahun_iuran: target.tahun };
  } catch (e) {
    return { success: false, message: e.message || String(e) };
  } finally {
    if (locked) lock.releaseLock();
  }
}

/** PDF Rekap Iuran Project/Sosial (mengikuti filter di halaman). */
function getRekapProjectPdfHtml(token, tahun, bulanFilter, kategoriFilter, statusFilter) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) return auth;
  var res = getRekapProject(token, tahun);
  if (!res.success) return res;
  var brand = getPdfHeaderHtml();
  var sub = [];
  if (kategoriFilter) sub.push('Kategori: ' + kategoriFilter);
  if (bulanFilter) sub.push('Bulan: ' + bulanFilter);
  var headerHtml = buildPdfLetterheadHtml_(brand, 'REKAP IURAN PROJECT/SOSIAL TAHUN ' + tahun, sub.join(' | '));
  var th = 'border:1px solid #000;padding:6px;';
  var html = '<table style="width:100%;border-collapse:collapse;font-size:11px;"><thead><tr style="background:#fbbf24;-webkit-print-color-adjust:exact;">' +
    '<th style="' + th + 'text-align:center;">No</th><th style="' + th + 'text-align:left;">Nama Warga</th><th style="' + th + 'text-align:left;">Blok/No</th><th style="' + th + 'text-align:left;">Kategori</th><th style="' + th + 'text-align:left;">Bulan</th><th style="' + th + 'text-align:right;">Nominal</th><th style="' + th + 'text-align:left;">Tanggal Pembayaran</th><th style="' + th + 'text-align:right;">Total</th><th style="' + th + 'text-align:center;">Status</th></tr></thead><tbody>';
  var n = 0, totalTerkumpul = 0;
  (res.data || []).forEach(function(r) {
    if (kategoriFilter && r.kategori !== kategoriFilter) return;
    if (bulanFilter && r.bulan !== bulanFilter) return;
    if (statusFilter) {
      var sf = String(statusFilter).toUpperCase();
      if (sf === 'LUNAS' && r.status !== 'LUNAS') return;
      if (sf === 'BELUM LUNAS' && r.status !== 'BELUM LUNAS') return;
      if (sf === 'MENUNGGU' && r.status !== 'MENUNGGU') return;
    }
    n++;
    if (r.verifikasi === PROJECT_ST_OK_) totalTerkumpul += r.nominal;
    var bg = r.status === 'LUNAS' ? '#10b981' : (r.status === 'MENUNGGU' ? '#f59e0b' : 'transparent');
    var col = (r.status === 'LUNAS' || r.status === 'MENUNGGU') ? '#fff' : '#000';
    html += '<tr><td style="' + th + 'text-align:center;">' + n + '</td><td style="' + th + '">' + r.nama + '</td><td style="' + th + '">' + (r.blok_rumah || '-') + ' / ' + (r.no_rumah || '-') + '</td><td style="' + th + '">' + r.kategori + '</td><td style="' + th + '">' + r.bulan + '</td><td style="' + th + 'text-align:right;">' + projectFmtRp_(r.nominal) + '</td><td style="' + th + '">' + r.tanggal + '</td><td style="' + th + 'text-align:right;">' + (r.verifikasi === PROJECT_ST_OK_ ? projectFmtRp_(r.total) : '-') + '</td><td style="' + th + 'text-align:center;background:' + bg + ';color:' + col + ';-webkit-print-color-adjust:exact;font-weight:bold;">' + r.status + '</td></tr>';
  });
  html += '<tr style="font-weight:bold;"><td colspan="5" style="' + th + 'text-align:right;">TOTAL TERKUMPUL (TERVERIFIKASI)</td><td style="' + th + 'text-align:right;">' + projectFmtRp_(totalTerkumpul) + '</td><td colspan="3" style="' + th + '"></td></tr>';
  html += '</tbody></table>';
  var signHtml = buildPdfSignaturesHtml_(getSignRoles_('rekap_project'));
  var full = '<html><head><title>Rekap Iuran Project/Sosial</title><style>@media print{@page{size:A4 portrait;margin:10mm}table{width:100%;border-collapse:collapse}thead{display:table-header-group}tfoot{display:table-footer-group}tr,td,th{break-inside:avoid;page-break-inside:avoid}img{max-width:100%;break-inside:avoid;page-break-inside:avoid}}</style></head><body style="font-family:Arial,sans-serif;">' + headerHtml + html + signHtml + '<script>window.onload=function(){setTimeout(function(){window.print()},500)}<\/script></body></html>';
  return { success: true, html: full };
}

// ==================== DAFTAR FUNGSI PUBLIK ====================

/** Konversi tanggal arsip CSV ke Date dengan asumsi format lokal Indonesia (DD/MM/YYYY). */
function importParseDate_(value) {
  if (value === null || value === undefined || String(value).trim() === '') return '';
  if (Object.prototype.toString.call(value) === '[object Date]') {
    if (isNaN(value.getTime())) throw new Error('Tanggal tidak valid.');
    return value;
  }
  var raw = String(value).trim();
  // Serial date Excel/Sheets yang kadang muncul pada CSV hasil ekspor.
  if (/^\d{5}(?:\.\d+)?$/.test(raw)) {
    var serial = Number(raw);
    if (serial >= 20000 && serial <= 80000) return new Date(Date.UTC(1899, 11, 30) + Math.floor(serial) * 86400000);
  }
  var m = raw.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);
  if (m) {
    var day = Number(m[1]), month = Number(m[2]), year = Number(m[3]);
    var d = new Date(year, month - 1, day);
    if (d.getFullYear() !== year || d.getMonth() !== month - 1 || d.getDate() !== day) throw new Error('Tanggal tidak valid: ' + raw + '. Gunakan DD/MM/YYYY.');
    return d;
  }
  // ISO YYYY-MM-DD (opsional dengan komponen waktu).
  m = raw.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ]\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})?)?$/i);
  if (m) {
    var yy = Number(m[1]), mm = Number(m[2]), dd = Number(m[3]);
    var isoDate = new Date(yy, mm - 1, dd);
    if (isoDate.getFullYear() !== yy || isoDate.getMonth() !== mm - 1 || isoDate.getDate() !== dd) throw new Error('Tanggal tidak valid: ' + raw + '.');
    return isoDate;
  }
  // Format teks lain yang dikenali JavaScript (mis. Nov 20 2026).
  var parsed = new Date(raw);
  if (!isNaN(parsed.getTime())) return parsed;
  throw new Error('Format tanggal tidak dikenali: ' + raw + '. Gunakan DD/MM/YYYY atau YYYY-MM-DD.');
}

/** Konversi nominal teks Indonesia/umum menjadi Number tanpa mengubah nilai kosong. */
function importParseNumber_(value, header) {
  if (value === null || value === undefined || String(value).trim() === '') return '';
  if (typeof value === 'number') {
    if (!isFinite(value)) throw new Error('Angka tidak valid pada kolom ' + header + '.');
    return value;
  }
  var raw = String(value).trim().replace(/\s/g, '').replace(/^Rp\.?/i, '').replace(/rp/ig, '').replace(/[^0-9,.-]/g, '');
  if (!raw || raw === '-' || raw === '.' || raw === ',') throw new Error('Nominal tidak valid pada kolom ' + header + ': ' + value);
  var dot = raw.lastIndexOf('.'), comma = raw.lastIndexOf(',');
  if (dot >= 0 && comma >= 0) {
    // Pemisah yang paling kanan dianggap desimal hanya bila diikuti 1-2 digit.
    if (comma > dot) raw = raw.replace(/\./g, '').replace(',', '.');
    else raw = raw.replace(/,/g, '');
  } else if (dot >= 0) {
    var afterDot = raw.length - dot - 1;
    if (afterDot === 3 && /^-?\d{1,3}(?:\.\d{3})+$/.test(raw)) raw = raw.replace(/\./g, '');
  } else if (comma >= 0) {
    var afterComma = raw.length - comma - 1;
    if (afterComma === 3 && /^-?\d{1,3}(?:,\d{3})+$/.test(raw)) raw = raw.replace(/,/g, '');
    else raw = raw.replace(',', '.');
  }
  var number = Number(raw);
  if (!isFinite(number)) throw new Error('Nominal tidak valid pada kolom ' + header + ': ' + value);
  return number;
}

function importIsDateHeader_(header) {
  return header === 'TANGGAL' || header === 'TANGGAL_PEMBAYARAN' || /_TANGGAL_PEMBAYARAN$/.test(header);
}
function importIsNumericHeader_(header) {
  return header === 'KREDIT' || header === 'CREDIT' || header === 'DEBIT' || header === 'NOMINAL' || header === 'QTY' || /_NOMINAL$/.test(header);
}

// ==================== IMPOR ARSIP TRANSAKSI LAMA ====================
/**
 * Impor satu CSV arsip ke salah satu dari lima sheet transaksi.
 * ID transaksi sumber sengaja diabaikan dan digenerate ulang agar mengikuti skema RT Digital.
 * Untuk REKAP_IURAN, ID_TRX per bulan ditautkan ke transaksi KAS_MASUK yang sudah diimpor.
 */
function importKasGabunganCSV(token, buku, csvData) {
  var auth = requireRole_(token, 'Bendahara');
  if (!auth.authorized) return auth;
  buku = String(buku || '').trim().toUpperCase();
  var kindMap = {KAS_BULANAN:'BULANAN',KAS_PROJECT:'PROJECT'};
  var kind = kindMap[buku];
  if (!kind) return {success:false,message:'Pilih buku Kas Bulanan atau Kas Project/Sosial.'};
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    var rows = Utilities.parseCsv(String(csvData || ''));
    if (!rows || rows.length < 2) throw new Error('CSV kosong atau tidak memiliki baris data.');
    var headers = rows[0].map(function(h){return String(h||'').replace(/^\uFEFF/,'').trim().toUpperCase().replace(/[ .-]+/g,'_');});
    var idx = {}; headers.forEach(function(h,i){if(h)idx[h]=i;});
    ['JENIS_TRANSAKSI','TANGGAL','KATEGORI','METODE_PEMBAYARAN'].forEach(function(h){if(idx[h]===undefined)throw new Error('Kolom wajib tidak ditemukan: '+h);});
    var parsed = [], errors = [], monthNames=['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
    function cell(row, names){for(var i=0;i<names.length;i++)if(idx[names[i]]!==undefined)return row[idx[names[i]]];return '';}
    function parseAmount(v, header){return importParseNumber_(v,header);}
    for(var r=1;r<rows.length;r++){
      var src=rows[r]; if(!src||src.every(function(v){return String(v||'').trim()==='';}))continue;
      var type=String(cell(src,['JENIS_TRANSAKSI','JENIS','TYPE'])||'').trim().toUpperCase();
      if(type==='PEMASUKAN'||type==='INCOME')type='MASUK'; if(type==='PENGELUARAN'||type==='EXPENSE')type='KELUAR';
      if(type!=='MASUK'&&type!=='KELUAR'){errors.push('Baris '+(r+1)+': JENIS_TRANSAKSI harus MASUK atau KELUAR.');continue;}
      var method=String(cell(src,['METODE_PEMBAYARAN','METODE','AKUN'])||'').trim().toUpperCase();
      if(method==='CASH')method='TUNAI'; if(method==='BANK'||method==='QRIS')method='TRANSFER';
      if(method!=='TUNAI'&&method!=='TRANSFER'){errors.push('Baris '+(r+1)+': METODE_PEMBAYARAN harus TUNAI atau TRANSFER.');continue;}
      var dateRaw=cell(src,['TANGGAL','TANGGAL_PEMBAYARAN']);
      var date=importParseDate_(dateRaw);
      if(!(date instanceof Date)||isNaN(date.getTime())){errors.push('Baris '+(r+1)+': TANGGAL tidak valid.');continue;}
      var category=String(cell(src,['KATEGORI'])||'').trim();
      if(!category){errors.push('Baris '+(r+1)+': KATEGORI wajib diisi.');continue;}
      var amountRaw=type==='MASUK'?cell(src,['KREDIT','CREDIT','NOMINAL','JUMLAH','AMOUNT']):cell(src,['DEBIT','NOMINAL','JUMLAH','AMOUNT']);
      var amount=parseAmount(amountRaw,type==='MASUK'?'KREDIT':'DEBIT');
      if(!(amount>0)){errors.push('Baris '+(r+1)+': nominal '+(type==='MASUK'?'KREDIT':'DEBIT')+' harus lebih dari nol.');continue;}
      var idPrefix=kind==='BULANAN'?(type==='MASUK'?'KM-':'KK-'):(type==='MASUK'?'KMP-':'KKP-');
      var id=idPrefix+Utilities.getUuid().replace(/-/g,'').substring(0,10).toUpperCase();
      var monthIndex=date.getMonth(), month=monthNames[monthIndex], year=date.getFullYear();
      var status=String(cell(src,['STATUS_PEMBAYARAN'])||'').trim();
      if(kind==='BULANAN'){
        var vals={ID_TRX_MASUK:id,ID_TRX_KELUAR:id,USERNAME:String(cell(src,['USERNAME'])||auth.username),ID_WARGA:String(cell(src,['ID_WARGA'])||''),NAMA_WARGA:String(cell(src,['NAMA_WARGA','FULLNAME'])||''),STATUS_TINGGAL:String(cell(src,['STATUS_TINGGAL'])||''),BLOK_RUMAH:String(cell(src,['BLOK_RUMAH'])||''),NO_RUMAH:String(cell(src,['NO_RUMAH'])||''),TANGGAL:date,KATEGORI:category,BULAN_IURAN:String(cell(src,['BULAN_IURAN','BULAN'])||month),TAHUN_IURAN:String(cell(src,['TAHUN_IURAN','TAHUN'])||year),KETERANGAN:String(cell(src,['KETERANGAN','CATATAN'])||''),METODE_PEMBAYARAN:method,KREDIT:type==='MASUK'?amount:0,DEBIT:type==='KELUAR'?amount:0,CODE:String(cell(src,['CODE'])||''),BUKTI_PEMBAYARAN:String(cell(src,['BUKTI_PEMBAYARAN','BUKTI'])||''),BUKTI_KEGIATAN:String(cell(src,['BUKTI_KEGIATAN'])||''),STATUS_PEMBAYARAN:status||(type==='MASUK'?'SUDAH TERVERIFIKASI':'')};
        parsed.push({cfg:type==='MASUK'?CASH_VIEWS_.Iuran:CASH_VIEWS_.Kas_Keluar,values:vals});
      } else if(kind==='PROJECT'){
        var pvals={ID_TRX_PRJ_MASUK:id,ID_TRX_PRJ_KELUAR:id,USERNAME:String(cell(src,['USERNAME'])||auth.username),ID_WARGA:String(cell(src,['ID_WARGA'])||''),NAMA_WARGA:String(cell(src,['NAMA_WARGA','FULLNAME'])||''),STATUS_TINGGAL:String(cell(src,['STATUS_TINGGAL'])||''),BLOK_RUMAH:String(cell(src,['BLOK_RUMAH'])||''),NO_RUMAH:String(cell(src,['NO_RUMAH'])||''),TAHUN:String(cell(src,['TAHUN'])||year),BULAN:String(cell(src,['BULAN'])||month),TANGGAL_PEMBAYARAN:date,TANGGAL:date,KATEGORI:category,KETERANGAN:String(cell(src,['KETERANGAN','CATATAN'])||''),QTY:Number(cell(src,['QTY'])||1),METODE:method,METODE_PEMBAYARAN:method,CREDIT:type==='MASUK'?amount:0,KREDIT:type==='MASUK'?amount:0,DEBIT:type==='KELUAR'?amount:0,BUKTI:String(cell(src,['BUKTI','BUKTI_PEMBAYARAN'])||''),BUKTI_PEMBAYARAN:String(cell(src,['BUKTI_PEMBAYARAN','BUKTI'])||''),STATUS_PEMBAYARAN:status||(type==='MASUK'?'SUDAH TERVERIFIKASI':'') ,VERIFIKASI_ADMIN:String(cell(src,['VERIFIKASI_ADMIN'])||status||(type==='MASUK'?'SUDAH TERVERIFIKASI':'')),CODE:String(cell(src,['CODE'])||'')};
        parsed.push({cfg:type==='MASUK'?CASH_VIEWS_.KasMasukProject:CASH_VIEWS_.KasKeluarProject,values:pvals});
      }
    }
    if(errors.length)throw new Error('Impor dibatalkan. '+errors.slice(0,10).join(' ')+(errors.length>10?' Dan '+(errors.length-10)+' kesalahan lainnya.':''));
    if(!parsed.length)throw new Error('Tidak ada baris transaksi valid untuk diimpor.');
    parsed.forEach(function(x){cashWriteVirtualRow_(x.cfg,x.values);});
    rebuildAllCashBalances_();
    if(kind==='PROJECT'){
      parsed.forEach(function(x){if(x.cfg.type==='MASUK'&&String(x.values.KATEGORI||'').toUpperCase()!=='DONASI')projectSyncRekapRow_(x.values);});
    }
    logAction_(auth.username,'IMPORT_KAS_GABUNGAN_'+kind,'Impor '+parsed.length+' transaksi melalui format database gabungan.');
    return {success:true,count:parsed.length,message:parsed.length+' transaksi berhasil diimpor ke buku '+buku+'. Metode pembayaran menentukan sheet Tunai/Transfer.'};
  }catch(e){return {success:false,message:e.message||String(e)};}finally{try{lock.releaseLock();}catch(ignore){}}
}

function importArsipTransaksiCSV(token, sheetName, csvData) {
  var auth = requireRole_(token, 'Bendahara');
  if (!auth.authorized) return auth;
  var allowed = {
    'KAS_MASUK': { id: 'ID_TRX_MASUK', prefix: 'KM-', required: ['ID_WARGA','TANGGAL','KATEGORI','KREDIT'] },
    'KAS_KELUAR': { id: 'ID_TRX_KELUAR', prefix: 'KK-', required: ['TANGGAL','KATEGORI','DEBIT'] },
    'KAS_MASUK_PROJECT': { id: 'ID_TRX_PRJ_MASUK', prefix: 'KMP-', required: ['TANGGAL_PEMBAYARAN','KATEGORI','CREDIT'] },
    'KAS_KELUAR_PROJECT': { id: 'ID_TRX_PRJ_KELUAR', prefix: 'KKP-', required: ['TANGGAL','KATEGORI','DEBIT'] },
    'REKAP_IURAN': { id: null, prefix: null, required: ['ID_WARGA','TAHUN'] }
  };
  sheetName = String(sheetName || '').toUpperCase().trim();
  var cfg = allowed[sheetName];
  if (!cfg) return { success:false, message:'Sheet tujuan tidak diizinkan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    var rows = Utilities.parseCsv(String(csvData || ''));
    if (!rows || rows.length < 2) throw new Error('CSV kosong atau tidak memiliki baris data.');
    var headers = rows[0].map(function(h){ return String(h || '').replace(/^\uFEFF/, '').trim().toUpperCase(); });
    var idx = {};
    headers.forEach(function(h,i){ if (h) idx[h] = i; });
    if (sheetName === 'KAS_MASUK_PROJECT') { if (idx.CREDIT === undefined && idx.NOMINAL !== undefined) idx.CREDIT = idx.NOMINAL; if (idx.BUKTI === undefined && idx.BUKTI_PEMBAYARAN !== undefined) idx.BUKTI = idx.BUKTI_PEMBAYARAN; }
    if (sheetName === 'KAS_MASUK') {
      if (idx.BULAN_IURAN === undefined && idx.BULAN !== undefined) idx.BULAN_IURAN = idx.BULAN;
      if (idx.TAHUN_IURAN === undefined && idx.TAHUN !== undefined) idx.TAHUN_IURAN = idx.TAHUN;
    }
    cfg.required.forEach(function(h){ if (idx[h] === undefined) throw new Error('Kolom wajib tidak ditemukan: ' + h); });

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = sheetName==='KAS_MASUK'?getAppSheet_('Iuran'):sheetName==='KAS_KELUAR'?getAppSheet_('Kas_Keluar'):sheetName==='KAS_MASUK_PROJECT'?getProjectSheet_('masuk'):sheetName==='KAS_KELUAR_PROJECT'?getProjectSheet_('keluar'):ss.getSheetByName(sheetName);
    if (!sh) throw new Error('Sheet tujuan ' + sheetName + ' tidak ditemukan. Jalankan setup database terlebih dahulu.');
    var map = getColumnMap_(sh);
    var sheetHeaders = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(function(h){return String(h||'').trim().toUpperCase();});
    var wargaMap = null, wargaIds = {};
    if (sheetName === 'KAS_MASUK' || sheetName === 'REKAP_IURAN' || sheetName === 'KAS_MASUK_PROJECT') {
      var ws = getAppSheet_('Warga');
      if (!ws) throw new Error('Sheet DATA_WARGA tidak ditemukan.');
      var wd = ws.getDataRange().getValues(); wargaMap = getColumnMap_(ws);
      for (var wi=1; wi<wd.length; wi++) wargaIds[String(v2Cell_(wd[wi],wargaMap,'ID_WARGA','')||'').trim()] = wd[wi];
    }

    // Untuk REKAP, pastikan transaksi sumber telah diimpor terlebih dahulu agar relasi ID per bulan tidak putus.
    var importedKasMap = {};
    if (sheetName === 'REKAP_IURAN') {
      var ks = getAppSheet_('Iuran');
      if (!ks || ks.getLastRow() < 2) throw new Error('Impor KAS_MASUK terlebih dahulu sebelum REKAP_IURAN agar ID transaksi tiap bulan dapat ditautkan.');
      var kd = ks.getDataRange().getValues(), km = getColumnMap_(ks);
      for (var ki=1; ki<kd.length; ki++) {
        var kw = String(v2Cell_(kd[ki],km,'ID_WARGA','')||'').trim();
        var kid = String(v2Cell_(kd[ki],km,'ID_TRX_MASUK','')||'').trim();
        var rawDate = v2Cell_(kd[ki],km,'TANGGAL','');
        var ky = String(v2Cell_(kd[ki],km,'TAHUN_IURAN','') || v2Cell_(kd[ki],km,'TAHUN','') || '').trim();
        var kb = String(v2Cell_(kd[ki],km,'BULAN_IURAN','') || v2Cell_(kd[ki],km,'BULAN','') || '').toUpperCase();
        // Jika bulan/tahun iuran tidak tersedia di CSV kas masuk, turunkan dari tanggal transaksi.
        if ((!ky || !kb) && rawDate) {
          var dAuto = rawDate instanceof Date ? rawDate : new Date(rawDate);
          if (!isNaN(dAuto.getTime())) {
            if (!ky) ky = Utilities.formatDate(dAuto, Session.getScriptTimeZone(), 'yyyy');
            if (!kb) { var monthCodes=['JAN','FEB','MAR','APR','MEI','JUN','JUL','AGT','SEP','OKT','NOV','DES']; kb=monthCodes[dAuto.getMonth()]; }
          }
        }
        if (!kw || !ky || !kb || !kid) continue;
        kb.split(',').forEach(function(b){
          var tokenMonth=String(b).trim().toUpperCase();
          var monthCodes=['JAN','FEB','MAR','APR','MEI','JUN','JUL','AGT','SEP','OKT','NOV','DES'];
          var mon=MONTH_ALIAS_[tokenMonth] || (/^0?([1-9]|1[0-2])$/.test(tokenMonth)?monthCodes[Number(tokenMonth)-1]:tokenMonth.substring(0,3));
          var linkKey=kw+'|'+ky+'|'+mon;
          if(importedKasMap[linkKey] && importedKasMap[linkKey]!==kid) importedKasMap[linkKey]='__MULTIPLE__';
          else importedKasMap[linkKey]=kid;
        });
      }
    }

    var output = [], generated = 0, skipped = 0, errors = [], monthNames = ['JAN','FEB','MAR','APR','MEI','JUN','JUL','AGT','SEP','OKT','NOV','DES'];
    for (var r=1; r<rows.length; r++) {
      var src = rows[r];
      if (!src || src.every(function(v){return String(v||'').trim()==='';})) continue;
      var wid = idx.ID_WARGA !== undefined ? String(src[idx.ID_WARGA]||'').trim() : '';
      if (wargaMap && wid && !wargaIds[wid]) { errors.push('Baris '+(r+1)+': ID_WARGA '+wid+' tidak ditemukan.'); continue; }
      if ((sheetName==='KAS_MASUK' || sheetName==='REKAP_IURAN') && !wid) { errors.push('Baris '+(r+1)+': ID_WARGA wajib diisi.'); continue; }
      var row = new Array(sh.getLastColumn()).fill('');
      // Salin hanya kolom yang memang ada pada sheet tujuan. ID lama tidak pernah disalin.
      for (var c=0; c<sheetHeaders.length; c++) {
        var h = sheetHeaders[c];
        if (!h || h===cfg.id || h==='ID_TRX_MASUK' || h==='ID_TRX_KELUAR' || h==='ID_TRX_PRJ_MASUK' || h==='ID_TRX_PRJ_KELUAR' || h==='ID_CEKLIST') continue;
        if (idx[h] !== undefined) {
          var cellValue = src[idx[h]];
          try {
            if (importIsDateHeader_(h)) cellValue = importParseDate_(cellValue);
            else if (importIsNumericHeader_(h)) cellValue = importParseNumber_(cellValue, h);
          } catch (parseError) {
            errors.push('Baris ' + (r + 1) + ', kolom ' + h + ': ' + parseError.message);
            row = null;
            break;
          }
          row[c] = cellValue;
        }
      }
      if (!row) continue;
      var newId = cfg.prefix + Utilities.getUuid().replace(/-/g,'').substring(0,10).toUpperCase();
      if (cfg.id) v2Set_(row,map,cfg.id,newId);
      if (sheetName==='KAS_MASUK') {
        var st = String(v2Cell_(row,map,'STATUS_PEMBAYARAN','')||'').trim();
        if (!st) v2Set_(row,map,'STATUS_PEMBAYARAN','SUDAH TERVERIFIKASI');
        var catIn = String(v2Cell_(row,map,'KATEGORI','')||'').toUpperCase();
        if (!v2Cell_(row,map,'CODE','')) v2Set_(row,map,'CODE',(getMappingKodeTransaksi_('Pemasukan')||{})[catIn] || '');
      } else if (sheetName==='KAS_KELUAR') {
        var catOut = String(v2Cell_(row,map,'KATEGORI','')||'').toUpperCase();
        if (!v2Cell_(row,map,'CODE','')) v2Set_(row,map,'CODE',(getMappingKodeTransaksi_('Pengeluaran')||{})[catOut] || '');
      } else if (sheetName==='KAS_MASUK_PROJECT') {
        if (!v2Cell_(row,map,'STATUS_PEMBAYARAN','')) v2Set_(row,map,'STATUS_PEMBAYARAN','SUDAH TERVERIFIKASI');
        if (!v2Cell_(row,map,'VERIFIKASI_ADMIN','')) v2Set_(row,map,'VERIFIKASI_ADMIN','SUDAH TERVERIFIKASI');
        var catPrjIn = String(v2Cell_(row,map,'KATEGORI','')||'');
        if (!v2Cell_(row,map,'CODE','')) v2Set_(row,map,'CODE',getProjectCode_(catPrjIn,'Pemasukan') || '');
      } else if (sheetName==='KAS_KELUAR_PROJECT') {
        var catPrjOut = String(v2Cell_(row,map,'KATEGORI','')||'');
        if (!v2Cell_(row,map,'CODE','')) v2Set_(row,map,'CODE',getProjectCode_(catPrjOut,'Pengeluaran') || '');
      } else if (sheetName==='REKAP_IURAN') {
        for (var mi=0; mi<monthNames.length; mi++) {
          var mon=monthNames[mi], status=String(v2Cell_(row,map,mon,'')||'').trim().toUpperCase();
          if (status==='LUNAS' || status==='MENUNGGU') {
            var linked=importedKasMap[wid+'|'+String(v2Cell_(row,map,'TAHUN','')).trim()+'|'+mon];
            if (linked==='__MULTIPLE__') { errors.push('Baris '+(r+1)+': ditemukan lebih dari satu transaksi KAS_MASUK untuk warga/tahun/bulan '+mon+'. Relasi tidak bisa dipilih otomatis; periksa duplikasi atau pecah datanya terlebih dahulu.'); row=null; break; }
            if (!linked && status==='LUNAS') { errors.push('Baris '+(r+1)+': transaksi KAS_MASUK untuk '+mon+' tidak ditemukan. Impor KAS_MASUK lebih dahulu atau periksa ID_WARGA/tahun/bulan.'); row=null; break; }
            if (linked) v2Set_(row,map,mon+'_ID_TRX',linked);
          }
        }
        if (!row) continue;
      }
      output.push(row); generated++;
    }
    if (errors.length) throw new Error('Impor dibatalkan agar tidak ada data setengah masuk. '+errors.slice(0,8).join(' ') + (errors.length>8?' Dan '+(errors.length-8)+' kesalahan lainnya.':''));
    if (!output.length) throw new Error('Tidak ada baris valid untuk diimpor.');
    var start = sh.getLastRow()+1;
    if(sh._cashView){output.forEach(function(row){sh.appendRow(row);});}
    else sh.getRange(start,1,output.length,sh.getLastColumn()).setValues(output);
    rebuildAllCashBalances_();
    if (sheetName === 'KAS_MASUK_PROJECT') projectSyncAllRekap_();
    // Pastikan tipe tampilan tanggal dan angka konsisten pada baris yang baru diimpor.
    for (var fc = 0; fc < sheetHeaders.length; fc++) {
      if (importIsDateHeader_(sheetHeaders[fc])) sh.getRange(start, fc + 1, output.length, 1).setNumberFormat('dd/MM/yyyy');
      else if (importIsNumericHeader_(sheetHeaders[fc])) sh.getRange(start, fc + 1, output.length, 1).setNumberFormat('#,##0.##');
    }
    logAction_(auth.username,'IMPORT_ARSIP_'+sheetName,'Impor '+generated+' baris arsip; ID transaksi digenerate otomatis.');
    return {success:true, count:generated, message:generated+' baris berhasil diimpor ke '+sheetName+'. ID transaksi baru telah dibuat.'};
  } catch(e) {
    return {success:false,message:e.message || String(e)};
  } finally { try { lock.releaseLock(); } catch(ignore) {} }
}

// ============================================================================
// MIGRASI DATABASE TERPADU — COMPATIBILITY LAYER
// Semua transaksi diarahkan ke empat sheet KAS_ALL_*; endpoint lama tetap dipakai
// agar kontrak frontend tidak perlu diubah.
// ============================================================================
var CASH_VIEWS_ = {
  Iuran: {kind:'BULANAN',type:'MASUK',headers:['ID_TRX_MASUK','JENIS_TRANSAKSI','USERNAME','ID_WARGA','NAMA_WARGA','STATUS_TINGGAL','BLOK_RUMAH','NO_RUMAH','TANGGAL','KATEGORI','BULAN_IURAN','TAHUN_IURAN','KETERANGAN','METODE_PEMBAYARAN','KREDIT','DEBIT','SALDO','CODE','BUKTI_PEMBAYARAN','BUKTI_KEGIATAN','STATUS_PEMBAYARAN','VERIFIKASI_ADMIN']},
  Kas_Keluar: {kind:'BULANAN',type:'KELUAR',headers:['ID_TRX_KELUAR','JENIS_TRANSAKSI','USERNAME','FULLNAME','ID_WARGA','NAMA_WARGA','STATUS_TINGGAL','BLOK_RUMAH','NO_RUMAH','TANGGAL','KATEGORI','KETERANGAN','METODE_PEMBAYARAN','KREDIT','DEBIT','SALDO','CODE','BUKTI_PEMBAYARAN','BUKTI_KEGIATAN','STATUS_PEMBAYARAN']},
  KasMasukProject: {kind:'PROJECT',type:'MASUK',headers:['ID_TRX_PRJ_MASUK','JENIS_TRANSAKSI','USERNAME','ID_WARGA','NAMA_WARGA','STATUS_TINGGAL','BLOK_RUMAH','NO_RUMAH','TAHUN','BULAN','TANGGAL_PEMBAYARAN','KATEGORI','KETERANGAN','QTY','METODE','CREDIT','DEBIT','SALDO','CODE','BUKTI','STATUS_PEMBAYARAN','VERIFIKASI_ADMIN']},
  KasKeluarProject: {kind:'PROJECT',type:'KELUAR',headers:['ID_TRX_PRJ_KELUAR','JENIS_TRANSAKSI','USERNAME','FULLNAME','TANGGAL','KATEGORI','KETERANGAN','QTY','METODE_PEMBAYARAN','DEBIT','SALDO','CODE','BUKTI_PEMBAYARAN','BUKTI_KEGIATAN']},
};
function cashPhysicalNames_(kind, method) {
  method = String(method || 'TRANSFER').toUpperCase();
  var suffix = method === 'TUNAI' ? 'TUNAI' : 'TRANSFER';
  if (kind === 'BULANAN') return ['KAS_ALL_' + suffix];
  if (kind === 'PROJECT') return ['KAS_ALL_PROJECT_' + suffix];
  throw new Error('Jenis buku kas tidak dikenal: ' + kind);
}
function cashCanonicalBase_(key, kind) {
  var k=String(key||'').toUpperCase();
  var aliases={ID_TRX_MASUK:'ID_TRX',ID_TRX_KELUAR:'ID_TRX',ID_TRX_PRJ_MASUK:'ID_TRX',ID_TRX_PRJ_KELUAR:'ID_TRX',
    TANGGAL_PEMBAYARAN:'TANGGAL',CREDIT:'KREDIT',METODE:'METODE_PEMBAYARAN',BUKTI:'BUKTI_PEMBAYARAN',FULLNAME:'USERNAME'};
  return aliases[k]||k;
}
function cashViewSourceSheets_(cfg) {
  var ss=SpreadsheetApp.getActiveSpreadsheet(), names=[];
  if(cfg.kind==='BULANAN') names=['KAS_ALL_TUNAI','KAS_ALL_TRANSFER'];
  else if(cfg.kind==='PROJECT') names=['KAS_ALL_PROJECT_TUNAI','KAS_ALL_PROJECT_TRANSFER'];
  else throw new Error('Jenis buku kas tidak dikenal: ' + cfg.kind);
  return names.map(function(n){return ss.getSheetByName(n);}).filter(Boolean);
}
function cashPhysicalColumnMap_(sh){var h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0],m={};h.forEach(function(x,i){var k=String(x||'').trim().toUpperCase();if(k)m[k]=i;});return m;}
// ---------------------------------------------------------------------------
// Cache pembacaan sheet kas selama satu eksekusi. Dibatalkan (invalidate) pada
// setiap penulisan lewat engine ini, sehingga data selalu konsisten.
// ---------------------------------------------------------------------------
var CASH_STAMP_ = 0;
var CASH_CACHE_ = {};
function cashInvalidate_() { CASH_STAMP_++; CASH_CACHE_ = {}; CASH_ROWS_MEMO_ = {}; dataVerBump_(); publicCacheClear_(false, ['fin','dashboard_stats']); }
/**
 * FIX link bukti tidak valid (data hasil migrasi manual ke sheet).
 * Sel bukti yang ditulis manual biasanya berupa teks label (mis. "Lihat bukti") dengan hyperlink di baliknya,
 * atau rumus =HYPERLINK(). getValues() hanya mengembalikan teks label itu, bukan URL-nya.
 * Fungsi ini mengambil URL asli dari rich-text link / rumus HYPERLINK, dan merapikan URL tanpa "https://".
 */
function cashNormalizeBuktiUrl_(v) {
  v = String(v == null ? '' : v).trim();
  if (!v) return '';
  if (/^https?:\/\//i.test(v)) return v;
  if (/^(www\.|drive\.google\.com|docs\.google\.com|lh3\.googleusercontent\.com|photos\.app\.goo\.gl|goo\.gl\/)/i.test(v)) return 'https://' + v;
  if (/^[A-Za-z0-9_-]{25,}$/.test(v)) return 'https://drive.google.com/file/d/' + v + '/view';
  return '';
}
function cashExtractCellUrl_(rich, formula, current) {
  var cur = String(current == null ? '' : current).trim();
  if (cashIsUrl_(cur)) return '';
  var url = '';
  try {
    if (rich) {
      url = (rich.getLinkUrl && rich.getLinkUrl()) || '';
      if (!url && rich.getRuns) {
        var runs = rich.getRuns();
        for (var i = 0; i < runs.length; i++) { var u = runs[i].getLinkUrl && runs[i].getLinkUrl(); if (u) { url = u; break; } }
      }
    }
  } catch (e) {}
  if (!url && formula) {
    var fm = String(formula).match(/HYPERLINK\(\s*"([^"]+)"/i);
    if (fm) url = fm[1];
  }
  if (!url) url = cashNormalizeBuktiUrl_(cur);
  return url ? String(url).trim() : '';
}
function cashResolveBuktiColumns_(sh, values, map) {
  var lastRow = values.length;
  if (lastRow < 2) return;
  ['BUKTI_PEMBAYARAN', 'BUKTI_KEGIATAN'].forEach(function(col) {
    var ci = map[col];
    if (ci === undefined) return;
    // PERFORMA: rich-text & rumus hanya dibaca bila ada sel berisi teks non-URL (mis. label
    // "Lihat bukti" hasil migrasi manual). Sel kosong / sudah berupa URL tidak perlu dibaca ulang,
    // sehingga 2 pemanggilan API sheet per kolom per eksekusi dihilangkan pada kondisi normal.
    var first = -1, last = -1;
    for (var r = 1; r < lastRow; r++) {
      var cur = values[r][ci];
      if (cur === '' || cur === null || cur === undefined || cur === '-') continue;
      if (cashIsUrl_(cur)) continue;
      if (first < 0) first = r;
      last = r;
    }
    if (first < 0) return;
    try {
      var rng = sh.getRange(first + 1, ci + 1, last - first + 1, 1), rich = rng.getRichTextValues(), forms = rng.getFormulas();
      for (var k = 0; k < rich.length; k++) {
        var url = cashExtractCellUrl_(rich[k][0], forms[k][0], values[first + k][ci]);
        if (url) values[first + k][ci] = url;
      }
    } catch (e) { /* gagal membaca link: pakai nilai teks apa adanya */ }
  });
}
function cashSheetData_(sh) {
  var key = sh.getName();
  if (!CASH_CACHE_[key]) {
    var values = sh.getDataRange().getValues(), map = cashPhysicalColumnMap_(sh);
    cashResolveBuktiColumns_(sh, values, map);
    CASH_CACHE_[key] = { values: values, map: map };
  }
  return CASH_CACHE_[key];
}
function cashSameValue_(a, b) {
  if (a instanceof Date || b instanceof Date) {
    var ta = a instanceof Date ? a.getTime() : new Date(a).getTime();
    var tb = b instanceof Date ? b.getTime() : new Date(b).getTime();
    return ta === tb;
  }
  var sa = String(a === null || a === undefined ? '' : a).trim(), sb = String(b === null || b === undefined ? '' : b).trim();
  if (sa === sb) return true;
  if (sa !== '' && sb !== '' && !isNaN(Number(sa)) && !isNaN(Number(sb))) return Number(sa) === Number(sb);
  return false;
}
function cashIsUrl_(v) { return /^https?:\/\//i.test(String(v || '').trim()); }
function cashSetCellKeepLink_(sheet, row, col, value) {
  if (cashIsUrl_(value)) {
    var url = String(value).trim();
    sheet.getRange(row, col).setRichTextValue(SpreadsheetApp.newRichTextValue().setText(url).setLinkUrl(url).build());
  } else {
    sheet.getRange(row, col).setValue(value);
  }
}

var CASH_ROWS_MEMO_ = {};
function cashVirtualRows_(cfg) {
  // PERFORMA: hasil dibagikan antar pemanggil dalam satu eksekusi; otomatis basi saat ada penulisan (CASH_STAMP_ berubah).
  var memoKey = cfg.kind + '|' + cfg.type + '|' + CASH_STAMP_;
  if (CASH_ROWS_MEMO_[memoKey]) return CASH_ROWS_MEMO_[memoKey];
  var rows = cashVirtualRowsBuild_(cfg);
  CASH_ROWS_MEMO_[memoKey] = rows;
  return rows;
}
function cashVirtualRowsBuild_(cfg) {
  var out = [], fullnameMap = {};
  if (cfg.headers.indexOf('FULLNAME') >= 0) {
    var userSheet = getAppSheet_('Users');
    if (userSheet && userSheet.getLastRow() > 1) {
      var ud = userSheet.getDataRange().getValues(), um = getColumnMap_(ud);
      for (var ui = 1; ui < ud.length; ui++) {
        var un = String(v2Cell_(ud[ui], um, 'USERNAME', '') || '').toLowerCase();
        if (un) fullnameMap[un] = String(v2Cell_(ud[ui], um, 'FULLNAME', '') || '');
      }
    }
  }
  var isProject = cfg.kind === 'PROJECT';
  cashViewSourceSheets_(cfg).forEach(function(sh) {
    if (sh.getLastRow() < 2) return;
    var src = cashSheetData_(sh), d = src.values, m = src.map;
    for (var r = 1; r < d.length; r++) {
      var id = String(d[r][m.ID_TRX] || '').trim(); if (!id) continue;
      var typ = String(d[r][m.JENIS_TRANSAKSI] || '').toUpperCase();
      if (cfg.type === 'MASUK' && typ !== 'MASUK' && typ !== 'PENYESUAIAN') continue;
      if (cfg.type === 'KELUAR' && typ !== 'KELUAR') continue;
      var obj = { _sheet: sh, _row: r + 1, _map: m, ID_TRX: id };
      cfg.headers.forEach(function(h) { var ix = m[cashCanonical_(h, cfg.kind)]; obj[h] = ix === undefined ? '' : d[r][ix]; });
      if (cfg.headers.indexOf('FULLNAME') >= 0 && m.USERNAME !== undefined) {
        var username = String(d[r][m.USERNAME] || '');
        obj.FULLNAME = fullnameMap[username.toLowerCase()] || username;
      }
      if (obj.ID_TRX_MASUK !== undefined) obj.ID_TRX_MASUK = id;
      if (obj.ID_TRX_KELUAR !== undefined) obj.ID_TRX_KELUAR = id;
      if (obj.ID_TRX_PRJ_MASUK !== undefined) obj.ID_TRX_PRJ_MASUK = id;
      if (obj.ID_TRX_PRJ_KELUAR !== undefined) obj.ID_TRX_PRJ_KELUAR = id;
      if (isProject) {
        if (obj.TANGGAL_PEMBAYARAN === undefined) obj.TANGGAL_PEMBAYARAN = d[r][m.TANGGAL];
        if (obj.METODE === undefined) obj.METODE = d[r][m.METODE_PEMBAYARAN];
        if (obj.BUKTI === undefined) obj.BUKTI = d[r][m.BUKTI_PEMBAYARAN];
        if (cfg.type === 'MASUK' && !String(obj.STATUS_PEMBAYARAN || '').trim()) obj.STATUS_PEMBAYARAN = PROJECT_ST_OK_;
      }
      out.push(obj);
    }
  });
  out.sort(function(a, b) {
    var da = new Date(a.TANGGAL || a.TANGGAL_PEMBAYARAN || 0).getTime(), db = new Date(b.TANGGAL || b.TANGGAL_PEMBAYARAN || 0).getTime();
    return da - db || a._row - b._row;
  });
  out.forEach(function(o, i) { o._virtualRow = i + 2; });
  return out;
}

function cashWriteVirtualRowBase_(cfg, values) {
  var method = values[cfg.kind === 'PROJECT' ? 'METODE' : 'METODE_PEMBAYARAN'] || values.METODE_PEMBAYARAN || values.METODE || 'TRANSFER';
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(cashPhysicalNames_(cfg.kind, method)[0]);
  if (!sh) throw new Error('Sheet database baru tidak ditemukan untuk metode ' + method + '.');
  var m = cashPhysicalColumnMap_(sh), row = new Array(sh.getLastColumn()).fill('');
  var id = values[cfg.headers[0]] || values.ID_TRX || '', type = cfg.type;
  Object.keys(values).forEach(function(k) {
    if (k === 'FULLNAME' || k === 'VERIFIKASI_ADMIN') return;
    var c = cashCanonical_(k, cfg.kind); if (m[c] !== undefined) row[m[c]] = values[k];
  });
  if (m.ID_TRX !== undefined) row[m.ID_TRX] = id;
  if (m.JENIS_TRANSAKSI !== undefined) row[m.JENIS_TRANSAKSI] = type;
  if (m.METODE_PEMBAYARAN !== undefined) row[m.METODE_PEMBAYARAN] = method;
  if (type === 'MASUK' && m.TANGGAL !== undefined && !row[m.TANGGAL]) row[m.TANGGAL] = new Date();
  if (m.KREDIT !== undefined && type === 'KELUAR') row[m.KREDIT] = 0;
  if (m.DEBIT !== undefined && type === 'MASUK') row[m.DEBIT] = 0;
  if (m.STATUS_PEMBAYARAN !== undefined && type === 'MASUK' && !row[m.STATUS_PEMBAYARAN]) row[m.STATUS_PEMBAYARAN] = 'SUDAH TERVERIFIKASI';
  // Baris baru selalu ditulis di baris kosong pertama setelah data terakhir (kolom ID),
  // bukan lewat appendRow, supaya baris penampung/format kosong di bawah tidak menggeser data.
  var newRow = sh.getLastRow() + 1;
  sh.getRange(newRow, 1, 1, row.length).setValues([row]);
  ['BUKTI_PEMBAYARAN', 'BUKTI_KEGIATAN'].forEach(function(k) {
    var ci = m[k], url = values[k];
    if (ci !== undefined && cashIsUrl_(url)) cashSetCellKeepLink_(sh, newRow, ci + 1, url);
  });
  cashInvalidate_();
  return newRow;
}

// ---------------------------------------------------------------------------
// PERFORMA verifikasi pembayaran: cari SATU transaksi berdasarkan ID tanpa membangun ulang seluruh buku kas.
// Hanya membaca kolom ID + baris target (bukan seluruh sheet, tabel Users, dan seluruh kolom bukti).
// ---------------------------------------------------------------------------
function cashViewColumnMap_(cfg) {
  return getColumnMap_({
    _cashView: cfg,
    getLastColumn: function() { return cfg.headers.length; },
    getRange: function() { return { getValues: function() { return [cfg.headers.slice()]; } }; }
  });
}
function cashFindRefById_(cfg, id) {
  var want = String(id == null ? '' : id).trim();
  if (!want) return null;
  var isProject = cfg.kind === 'PROJECT', sheets = cashViewSourceSheets_(cfg);
  for (var s = 0; s < sheets.length; s++) {
    var sh = sheets[s], lastRow = sh.getLastRow();
    if (lastRow < 2) continue;
    var m = cashPhysicalColumnMap_(sh);
    if (m.ID_TRX === undefined || m.JENIS_TRANSAKSI === undefined) continue;
    var ids = sh.getRange(2, m.ID_TRX + 1, lastRow - 1, 1).getValues();
    for (var i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0] == null ? '' : ids[i][0]).trim() !== want) continue;
      var rowNo = i + 2;
      var d = sh.getRange(rowNo, 1, 1, sh.getLastColumn()).getValues()[0];
      var typ = String(d[m.JENIS_TRANSAKSI] || '').toUpperCase();
      if (cfg.type === 'MASUK' && typ !== 'MASUK' && typ !== 'PENYESUAIAN') continue;
      if (cfg.type === 'KELUAR' && typ !== 'KELUAR') continue;
      // Link bukti yang tersimpan sebagai teks label + hyperlink: baca URL aslinya hanya untuk baris ini.
      ['BUKTI_PEMBAYARAN', 'BUKTI_KEGIATAN'].forEach(function(col) {
        var ci = m[col];
        if (ci === undefined) return;
        var cur = d[ci];
        if (cur === '' || cur === null || cur === undefined || cur === '-' || cashIsUrl_(cur)) return;
        try {
          var rng = sh.getRange(rowNo, ci + 1);
          var url = cashExtractCellUrl_(rng.getRichTextValue(), rng.getFormula(), cur);
          if (url) d[ci] = url;
        } catch (eUrl) {}
      });
      var obj = { _sheet: sh, _row: rowNo, _map: m, ID_TRX: want };
      cfg.headers.forEach(function(h) { var ix = m[cashCanonical_(h, cfg.kind)]; obj[h] = ix === undefined ? '' : d[ix]; });
      if (obj.ID_TRX_MASUK !== undefined) obj.ID_TRX_MASUK = want;
      if (obj.ID_TRX_KELUAR !== undefined) obj.ID_TRX_KELUAR = want;
      if (obj.ID_TRX_PRJ_MASUK !== undefined) obj.ID_TRX_PRJ_MASUK = want;
      if (obj.ID_TRX_PRJ_KELUAR !== undefined) obj.ID_TRX_PRJ_KELUAR = want;
      if (isProject) {
        if (obj.TANGGAL_PEMBAYARAN === undefined) obj.TANGGAL_PEMBAYARAN = d[m.TANGGAL];
        if (obj.METODE === undefined) obj.METODE = d[m.METODE_PEMBAYARAN];
        if (obj.BUKTI === undefined) obj.BUKTI = d[m.BUKTI_PEMBAYARAN];
        if (cfg.type === 'MASUK' && !String(obj.STATUS_PEMBAYARAN || '').trim()) obj.STATUS_PEMBAYARAN = PROJECT_ST_OK_;
      }
      return obj;
    }
  }
  return null;
}
// Tulis beberapa sel pada satu baris. Kolom yang berdampingan digabung menjadi satu panggilan setValues
// (jauh lebih cepat daripada setValue per sel). cells = [{c: indeksKolom0, v: nilai}, ...]
function sheetWriteRowCells_(sh, rowNo, cells) {
  var list = (cells || []).filter(function(x) { return x && x.c !== undefined && x.c !== null; }).sort(function(a, b) { return a.c - b.c; });
  var i = 0;
  while (i < list.length) {
    var j = i;
    while (j + 1 < list.length && list[j + 1].c === list[j].c + 1) j++;
    sh.getRange(rowNo, list[i].c + 1, 1, j - i + 1).setValues([list.slice(i, j + 1).map(function(x) { return x.v; })]);
    i = j + 1;
  }
}
// Nama lengkap user dengan cache pendek (menghindari membaca seluruh sheet Users tiap transaksi).
function v2FullnameFast_(username) {
  var key = 'fullname_' + String(username || '').toLowerCase();
  try { var hit = CacheService.getScriptCache().get(key); if (hit) return hit; } catch (e0) {}
  var name = v2Fullname_(username);
  try { CacheService.getScriptCache().put(key, String(name || username), 600); } catch (e1) {}
  return name;
}
// Notifikasi "pembayaran diverifikasi" yang ditunda: ACC langsung selesai, aplikasi lalu memanggil
// notifyPaymentApproved() di latar belakang (kirim notifikasi + push FCM tidak lagi menahan proses ACC).
function approvalNotifDefer_(id, opts) {
  try { CacheService.getScriptCache().put('nvp_' + String(id), JSON.stringify(opts), 21600); return true; } catch (e) { return false; }
}
function notifyPaymentApproved(token, id) {
  var auth = requireRole_(token, 'Bendahara');
  if (!auth.authorized) return auth;
  try {
    var cache = CacheService.getScriptCache(), key = 'nvp_' + String(id), raw = cache.get(key);
    if (!raw) return { success: true, skipped: true };
    cache.remove(key);   // satu kali kirim
    notifCreate_(JSON.parse(raw));
    return { success: true };
  } catch (e) { return { success: false, message: e.message || String(e) }; }
}

function cashVirtualSheet_(cfg) {
  var headers = cfg.headers, memo = null, memoStamp = -1;
  function rowRefs() {
    if (!memo || memoStamp !== CASH_STAMP_) { memo = cashVirtualRows_(cfg); memoStamp = CASH_STAMP_; }
    return memo;
  }
  var wrapper = {
    _cashView: cfg,
    getName: function() { if (cfg.kind === 'BULANAN') return 'KAS_ALL'; if (cfg.kind === 'PROJECT') return 'KAS_ALL_PROJECT'; throw new Error('Jenis buku kas tidak dikenal: ' + cfg.kind); },
    getLastColumn: function() { return headers.length; },
    getLastRow: function() { return rowRefs().length + 1; },
    getDataRange: function() {
      return { getValues: function() {
        var a = [headers.slice()];
        rowRefs().forEach(function(o) { a.push(headers.map(function(h) { return o[h] === undefined ? '' : o[h]; })); });
        return a;
      } };
    },
    getRange: function(r, c, nr, nc) {
      var refs = rowRefs(), start = Number(r), count = nr || 1, width = nc || 1;
      function read() {
        var a = [];
        for (var x = 0; x < count; x++) {
          var rr = start + x;
          if (rr === 1) a.push(headers.slice(c - 1, c - 1 + width));
          else {
            var o = refs[rr - 2];
            a.push(o ? headers.slice(c - 1, c - 1 + width).map(function(h) { return o[h] === undefined ? '' : o[h]; }) : new Array(width).fill(''));
          }
        }
        return a;
      }
      // Hanya sel yang BERUBAH yang ditulis. Kolom SALDO (formula), USERNAME (formula) dan
      // kolom bukti bertautan tidak ikut tertimpa teks biasa.
      function write(vals) {
        var touched = false;
        for (var x = 0; x < vals.length; x++) {
          var rr = start + x, ref = refs[rr - 2];
          if (rr === 1) throw new Error('Header buku kas tidak dapat diubah melalui endpoint transaksi.');
          if (!ref) continue;
          for (var y = 0; y < vals[x].length; y++) {
            var h = headers[c - 1 + y], canonical = cashCanonical_(h, cfg.kind), ix = ref._map[canonical];
            if (ix === undefined || canonical === 'SALDO') continue;
            if (cashSameValue_(ref[h], vals[x][y])) continue;
            if (canonical === 'BUKTI_PEMBAYARAN' || canonical === 'BUKTI_KEGIATAN') cashSetCellKeepLink_(ref._sheet, ref._row, ix + 1, vals[x][y]);
            else ref._sheet.getRange(ref._row, ix + 1).setValue(vals[x][y]);
            touched = true;
          }
        }
        if (touched) cashInvalidate_();
      }
      return { getValues: read, setValues: write, setValue: function(v) { write([[v]]); }, setNumberFormat: function() {}, clearContent: function() { write([new Array(width).fill('')]); } };
    },
    appendRow: function(row) {
      var o = {}; headers.forEach(function(h, i) { o[h] = row[i] === undefined ? '' : row[i]; });
      cashWriteVirtualRow_(cfg, o); return wrapper;
    },
    deleteRow: function(r) {
      var ref = rowRefs()[r - 2];
      if (!ref) throw new Error('Baris transaksi tidak ditemukan.');
      ref._sheet.deleteRow(ref._row);
      cashInvalidate_();
      rebuildAllCashBalances_();
    },
    setFrozenRows: function() {},
    getSheetId: function() { return 0; }
  };
  return wrapper;
}

// ---------------------------------------------------------------------------
// REBUILD SALDO (versi ringan)
// Aturan:
//  - Saldo awal dibuat HANYA saat pergantian bulan (bulan baru yang sudah punya transaksi
//    dan ada transaksi di bulan sebelumnya). Kategori baru di bulan berjalan TIDAK membuat
//    saldo awal; nominalnya langsung dicatat sebagai transaksi biasa.
//  - Saldo awal dikenali lewat ID 'SYS-OPEN-YYYYMM' ATAU jenis 'SALDO AWAL' pada bulan itu,
//    sehingga tidak pernah dobel walau tanggalnya bergeser zona waktu.
//  - Isi sel TIDAK pernah dihapus/ditulis ulang; hanya urutan baris (jika perlu) dan
//    rumus kolom SALDO. Hyperlink, rich text dan formula kolom lain tetap utuh.
//  - Rumus SALDO memakai N() sehingga teks seperti "-" tidak lagi memicu #VALUE!.
// ---------------------------------------------------------------------------
var CASH_MONTHS_ID_ = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
function cashColLetter_(c) { var s = ''; while (c) { var t = (c - 1) % 26; s = String.fromCharCode(65 + t) + s; c = Math.floor((c - 1) / 26); } return s; }

function cashRebuildOneSheet_(sh, kind) {
  if (!sh || sh.getLastRow() < 1) return;
  var ss = SpreadsheetApp.getActiveSpreadsheet(), tz = ss.getSpreadsheetTimeZone();
  var lastCol = sh.getLastColumn(), lastRow = sh.getLastRow();
  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function(x) { return String(x || '').trim().toUpperCase(); });
  var ix = {}; headers.forEach(function(h, i) { if (h && ix[h] === undefined) ix[h] = i; });
  var iId = ix.ID_TRX, iDate = ix.TANGGAL, iSaldo = ix.SALDO, iKredit = ix.KREDIT, iDebit = ix.DEBIT, iType = ix.JENIS_TRANSAKSI;
  var iMonth = ix.BULAN !== undefined ? ix.BULAN : ix.BULAN_IURAN, iYear = ix.TAHUN !== undefined ? ix.TAHUN : ix.TAHUN_IURAN, iStatus = ix.STATUS_PEMBAYARAN;
  if ([iId, iDate, iSaldo, iKredit, iDebit, iType].some(function(x) { return x === undefined; })) return;

  var data = lastRow > 1 ? sh.getRange(2, 1, lastRow - 1, lastCol).getValues() : [];
  function dayNum(v) { return (v instanceof Date && !isNaN(v.getTime())) ? Number(Utilities.formatDate(v, tz, 'yyyyMMdd')) : null; }
  function typeOf(row) { return String(row[iType] || '').trim().toUpperCase(); }
  function midnight(y, mo, d) { return Utilities.parseDate(y + '-' + ('0' + (mo + 1)).slice(-2) + '-' + ('0' + d).slice(-2), tz, 'yyyy-MM-dd'); }

  var needSort = false, blankInside = false, lastIdx = -1, i;
  for (i = 0; i < data.length; i++) if (String(data[i][iId] || '').trim()) lastIdx = i;
  var prevKey = 0, prevPri = 0, monthsSeen = {}, openingFor = {}, firstReal = null, dateFixes = [];
  for (i = 0; i <= lastIdx; i++) {
    var row = data[i], id = String(row[iId] || '').trim();
    if (!id) { blankInside = true; continue; }
    var typ = typeOf(row), isOpen = typ === 'SALDO AWAL', dk = dayNum(row[iDate]);
    if (isOpen) {
      var mm = id.match(/^SYS-OPEN-(\d{4})(\d{2})$/);
      if (mm) {
        var wantY = Number(mm[1]), wantM = Number(mm[2]) - 1, wantKey = wantY * 10000 + (wantM + 1) * 100 + 1;
        if (dk === null || Math.floor(dk / 100) !== Math.floor(wantKey / 100) || dk % 100 !== 1) {
          row[iDate] = midnight(wantY, wantM, 1); dk = wantKey; dateFixes.push(i);
        }
      }
      if (dk !== null) openingFor[Math.floor(dk / 100)] = true;
    } else if (dk !== null) {
      var ym = Math.floor(dk / 100);
      monthsSeen[ym] = true;
      if (firstReal === null || ym < firstReal) firstReal = ym;
    }
    var curKey = dk === null ? prevKey : dk, pri = isOpen ? 0 : 1;
    if (curKey < prevKey || (curKey === prevKey && pri < prevPri)) needSort = true;
    prevKey = curKey; prevPri = pri;
  }
  // Pastikan saldo awal bulan berjalan selalu tersedia, termasuk buku yang belum pernah bertransaksi.
  var nowKey = Number(Utilities.formatDate(new Date(), tz, 'yyyyMM'));
  monthsSeen[nowKey] = true;
  var needOpen = Object.keys(monthsSeen).map(Number).sort(function(a, b) { return a - b; }).filter(function(ym) {
    if (openingFor[ym]) return false;
    if (firstReal === null) return ym === nowKey;
    return ym >= firstReal || ym === nowKey;
  });

  if (dateFixes.length) {
    dateFixes.forEach(function(di) { sh.getRange(di + 2, iDate + 1).setValue(data[di][iDate]); });
  }
  var methodName = String(sh.getName()).slice(-5) === 'TUNAI' ? 'TUNAI' : 'TRANSFER';
  if (needOpen.length) {
    var newRows = needOpen.map(function(ym) {
      var y = Math.floor(ym / 100), mo = (ym % 100) - 1, open = new Array(lastCol).fill('');
      open[iId] = 'SYS-OPEN-' + y + ('0' + (mo + 1)).slice(-2);
      open[iType] = 'SALDO AWAL'; open[iDate] = midnight(y, mo, 1);
      if (iMonth !== undefined) open[iMonth] = CASH_MONTHS_ID_[mo];
      if (iYear !== undefined) open[iYear] = y;
      if (ix.METODE_PEMBAYARAN !== undefined) open[ix.METODE_PEMBAYARAN] = methodName;
      if (ix.KETERANGAN !== undefined) open[ix.KETERANGAN] = 'SALDO AWAL BULAN';
      open[iKredit] = 0; open[iDebit] = 0;
      if (iStatus !== undefined) open[iStatus] = 'SUDAH TERVERIFIKASI';
      return open;
    });
    sh.getRange(lastRow + 1, 1, newRows.length, lastCol).setValues(newRows);
    lastRow += newRows.length; needSort = true;
  }
  if (needSort || blankInside) {
    // Urut tanggal naik; pada tanggal sama 'SALDO AWAL' > 'PENYESUAIAN' > 'MASUK' > 'KELUAR' (Z-A),
    // sehingga saldo awal selalu tampil paling atas pada hari pertama bulan.
    sh.getRange(2, 1, lastRow - 1, lastCol).sort([{ column: iDate + 1, ascending: true }, { column: iType + 1, ascending: false }]);
  }

  // Rumus SALDO: hanya ditulis jika berbeda dari yang sudah ada (tulis satu kolom, batch).
  var n = lastRow - 1;
  var kl = cashColLetter_(iKredit + 1), dl = cashColLetter_(iDebit + 1), sl = cashColLetter_(iSaldo + 1), ty = cashColLetter_(iType + 1);
  var st = iStatus !== undefined ? cashColLetter_(iStatus + 1) : '';
  var want = [];
  for (var j = 0; j < n; j++) {
    var rn = j + 2, credit = 'N(' + kl + rn + ')';
    if (st) credit = 'IF(AND(' + ty + rn + '="MASUK",OR(UPPER(' + st + rn + ')="MENUNGGU VERIFIKASI",UPPER(' + st + rn + ')="DITOLAK",UPPER(' + st + rn + ')="BELUM LUNAS")),0,' + credit + ')';
    want.push(['=' + (j ? 'N(' + sl + (rn - 1) + ')' : '0') + '+IF(' + ty + rn + '="SALDO AWAL",0,' + credit + '-N(' + dl + rn + '))']);
  }
  var have = sh.getRange(2, iSaldo + 1, n, 1).getFormulas(), same = true;
  for (var k = 0; k < n; k++) if (have[k][0] !== want[k][0]) { same = false; break; }
  if (!same) sh.getRange(2, iSaldo + 1, n, 1).setFormulas(want);
  cashInvalidate_();
}

function rebuildAllCashBalances_(onlyNames) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var names = onlyNames && onlyNames.length ? onlyNames : ['KAS_ALL_TUNAI', 'KAS_ALL_TRANSFER', 'KAS_ALL_PROJECT_TUNAI', 'KAS_ALL_PROJECT_TRANSFER'];
  names.forEach(function(n) {
    var sh = ss.getSheetByName(n);
    if (sh) cashRebuildOneSheet_(sh, n.indexOf('PROJECT') >= 0 ? 'PROJECT' : 'BULANAN');
  });
  cashInvalidate_();
}

// Jalankan sekali setelah deploy untuk memastikan SALDO AWAL bulan berjalan tersedia pada empat buku kas.
function buatSaldoAwalBulanBerjalan() {
  rebuildAllCashBalances_();
  return 'Pemeriksaan dan pembentukan saldo awal bulan berjalan selesai.';
}

// Jalankan manual dari editor Apps Script untuk memulihkan hyperlink bukti yang sempat
// menjadi teks biasa (kolom BUKTI_PEMBAYARAN / BUKTI_KEGIATAN pada seluruh sheet kas).
function perbaikiHyperlinkBukti() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), fixed = 0;
  ['KAS_ALL_TUNAI', 'KAS_ALL_TRANSFER', 'KAS_ALL_PROJECT_TUNAI', 'KAS_ALL_PROJECT_TRANSFER'].forEach(function(name) {
    var sh = ss.getSheetByName(name); if (!sh || sh.getLastRow() < 2) return;
    var map = cashPhysicalColumnMap_(sh), n = sh.getLastRow() - 1;
    ['BUKTI_PEMBAYARAN', 'BUKTI_KEGIATAN'].forEach(function(col) {
      var ci = map[col]; if (ci === undefined) return;
      var rng = sh.getRange(2, ci + 1, n, 1), rich = rng.getRichTextValues(), forms = rng.getFormulas(), bad = [];
      for (var r = 0; r < n; r++) {
        var rt = rich[r][0], txt = rt ? String(rt.getText() || '').trim() : '';
        if (forms[r][0] || !cashIsUrl_(txt) || (rt.getLinkUrl && rt.getLinkUrl())) continue;
        var hasRunLink = rt.getRuns && rt.getRuns().some(function(x) { return x.getLinkUrl && x.getLinkUrl(); });
        if (!hasRunLink) bad.push(r);
      }
      // tulis per rentang berurutan agar sel formula/sel lain di sekitarnya tidak tersentuh
      var b = 0;
      while (b < bad.length) {
        var e = b; while (e + 1 < bad.length && bad[e + 1] === bad[e] + 1) e++;
        var vals = [];
        for (var q = b; q <= e; q++) { var t = String(rich[bad[q]][0].getText()).trim(); vals.push([SpreadsheetApp.newRichTextValue().setText(t).setLinkUrl(t).build()]); }
        sh.getRange(bad[b] + 2, ci + 1, vals.length, 1).setRichTextValues(vals);
        fixed += vals.length; b = e + 1;
      }
    });
  });
  return 'Hyperlink bukti dipulihkan: ' + fixed + ' sel.';
}

function getAppSheet_(logicalName) {
  if(CASH_VIEWS_[logicalName]) return cashVirtualSheet_(CASH_VIEWS_[logicalName]);
  var sh = getAppSheetLegacyImpl_(logicalName);
  try { dmyEnsureFormatOnce_(sh); } catch (eFmt) {}
  return sh;
}
function getColumnMap_(sheetOrData) {
  var map=getColumnMapLegacyImpl_(sheetOrData);
  if(sheetOrData && sheetOrData._cashView){
    var h=sheetOrData._cashView.headers;
    h.forEach(function(x,i){var k=String(x).toLowerCase().replace(/[^a-z0-9]+/g,'_');map[k]=i;map[k.toUpperCase()]=i;});
    var aliases={id_trx_masuk:'id_trx',id_trx_keluar:'id_trx',id_trx_prj_masuk:'id_trx',id_trx_prj_keluar:'id_trx',credit:'kredit',metode:'metode_pembayaran',bukti:'bukti_pembayaran',tanggal_pembayaran:'tanggal'};
    Object.keys(aliases).forEach(function(k){var target=aliases[k];if(map[target]!==undefined){map[k]=map[target];map[k.toUpperCase()]=map[target];}});
  }
  // REKAP_IURAN: nama baku *_ID_TRX; dukung alias lama *_ID_TRX_MASUK tanpa menggandakan kolom.
  ['jan','feb','mar','apr','mei','jun','jul','agt','sep','okt','nov','des'].forEach(function(mon){
    var canonical=mon+'_id_trx', legacy=mon+'_id_trx_masuk';
    if(map[canonical]===undefined && map[legacy]!==undefined) map[canonical]=map[legacy];
    if(map[legacy]===undefined && map[canonical]!==undefined) map[legacy]=map[canonical];
  });
  return map;
}

// Saldo berjalan disimpan sebagai formula spreadsheet. Saldo awal bulanan
// adalah baris sistem tanpa kredit/debit dan tidak dihitung sebagai transaksi riil.

// Project helpers kini membaca/menulis melalui view gabungan, bukan sheet kas lama.
function getProjectSheet_(kind){return cashVirtualSheet_(kind==='masuk'?CASH_VIEWS_.KasMasukProject:CASH_VIEWS_.KasKeluarProject);}
function projectReadMasuk_(){var cfg=CASH_VIEWS_.KasMasukProject,verifiers=cashVerifierNameMap_();return cashVirtualRows_(cfg).map(function(o){var ver=String(o.STATUS_PEMBAYARAN||'').trim().toUpperCase()||PROJECT_ST_OK_;return {row:o._virtualRow,id:o.ID_TRX_PRJ_MASUK,id_warga:o.ID_WARGA,nama:o.NAMA_WARGA,status_tinggal:o.STATUS_TINGGAL,blok:o.BLOK_RUMAH,no:o.NO_RUMAH,tahun:o.TAHUN,bulan:o.BULAN,tanggal:safeDateFormat_(o.TANGGAL_PEMBAYARAN),ts:(new Date(o.TANGGAL_PEMBAYARAN)).getTime()||0,kategori:o.KATEGORI,nominal:Number(o.CREDIT)||0,metode:o.METODE,bukti:o.BUKTI,status_sheet:'',verifikasi:ver,verifier_name:verifiers[String(o.ID_TRX_PRJ_MASUK)]||'',saldo:Number(o.SALDO)||0};});}
function projectReadKeluar_(){return cashVirtualRows_(CASH_VIEWS_.KasKeluarProject).map(function(o){return {id_keluar:o.ID_TRX_PRJ_KELUAR,username:o.USERNAME,fullname:o.FULLNAME,tanggal:o.TANGGAL,kategori:o.KATEGORI,keterangan:o.KETERANGAN,qty:o.QTY,metode:o.METODE_PEMBAYARAN,jumlah:Number(o.DEBIT)||0,saldo:Number(o.SALDO)||0,bukti:o.BUKTI_PEMBAYARAN,bukti_kegiatan:o.BUKTI_KEGIATAN};});}

// Diagnostik baca database kas gabungan (hanya metadata/jumlah baris; tanpa data pribadi).
// Jalankan manual dari editor Apps Script saat investigasi data belum tampil.
function jalankanDiagnostikKas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var names = ['KAS_ALL_TUNAI','KAS_ALL_TRANSFER','KAS_ALL_PROJECT_TUNAI','KAS_ALL_PROJECT_TRANSFER'];
  var report = {spreadsheet: ss ? ss.getName() : '', books: []};
  names.forEach(function(name) {
    var sh = ss.getSheetByName(name);
    if (!sh) { report.books.push({sheet:name, exists:false}); return; }
    var data = sh.getDataRange().getValues();
    var map = cashPhysicalColumnMap_(sh);
    var counts = {MASUK:0,KELUAR:0,'PENYESUAIAN':0,'SALDO AWAL':0,LAINNYA:0};
    var ids = 0, kredit = 0, debit = 0;
    for (var i = 1; i < data.length; i++) {
      var id = map.ID_TRX === undefined ? '' : String(data[i][map.ID_TRX] || '').trim();
      if (!id) continue;
      ids++;
      var type = map.JENIS_TRANSAKSI === undefined ? '' : String(data[i][map.JENIS_TRANSAKSI] || '').trim().toUpperCase();
      if (counts[type] !== undefined) counts[type]++; else counts.LAINNYA++;
      if (map.KREDIT !== undefined) kredit += Number(data[i][map.KREDIT]) || 0;
      if (map.DEBIT !== undefined) debit += Number(data[i][map.DEBIT]) || 0;
    }
    report.books.push({sheet:name,exists:true,lastRow:sh.getLastRow(),lastColumn:sh.getLastColumn(),ids:ids,types:counts,totalKredit:kredit,totalDebit:debit,headers:Object.keys(map)});
  });
  Logger.log(JSON.stringify(report));
  return report;
}

// Satu kolom STATUS_PEMBAYARAN pada skema baru menyimpan status verifikasi Project.
// Status LUNAS/BELUM LUNAS diturunkan dan disimpan pada REKAP_IURAN_PROJECT.
function cashCanonical_(key,kind){var k=String(key||'').toUpperCase();if(kind==='PROJECT'&&k==='VERIFIKASI_ADMIN')return 'STATUS_PEMBAYARAN';return cashCanonicalBase_(key,kind);}
function cashWriteVirtualRow_(cfg,values){
  if(cfg.kind==='PROJECT'&&cfg.type==='MASUK'){
    values=Object.assign({},values);
    values.STATUS_PEMBAYARAN=values.VERIFIKASI_ADMIN||((String(values.STATUS_PEMBAYARAN||'').toUpperCase()==='DITOLAK')?'DITOLAK':'SUDAH TERVERIFIKASI');
  }
  return cashWriteVirtualRowBase_(cfg,values);
}

// Rekonsiliasi membaca transaksi dari buku gabungan berdasarkan jenis dan metode.
function reconGetRows_(book,month,year,method,cutOff){
  var cfg=RECON_BOOKS_[book];if(!cfg)throw new Error('Buku kas tidak valid: '+book);
  var kind=book==='KAS_BULANAN'?'BULANAN':'PROJECT';
  var sheets=cashViewSourceSheets_({kind:kind}),start=new Date(year,month-1,1),end=new Date(year,month,1),opening=0,masuk=0,keluar=0,anomalies=[],seen={};
  sheets.forEach(function(sh){var d=sh.getDataRange().getValues(),m=cashPhysicalColumnMap_(sh);for(var i=1;i<d.length;i++){
    var id=String(d[i][m.ID_TRX]||'').trim(),type=String(d[i][m.JENIS_TRANSAKSI]||'').toUpperCase();if(!id||['MASUK','KELUAR','PENYESUAIAN','SALDO AWAL'].indexOf(type)<0)continue;
    var unique=sh.getName()+'|'+id;if(seen[unique]){anomalies.push('ID transaksi duplikat: '+id);continue;}seen[unique]=true;
    var date=reconDate_(d[i][m.TANGGAL]),met=reconMethod_(d[i][m.METODE_PEMBAYARAN]),isIn=type==='MASUK'||type==='PENYESUAIAN';
    var amount=Number(d[i][isIn?m.KREDIT:m.DEBIT]);if(type==='SALDO AWAL')amount=0;
    if(!date){anomalies.push('Tanggal tidak valid: '+id);continue;}if(!isFinite(amount)||amount<0){anomalies.push('Nominal tidak valid: '+id);continue;}
    if(method!=='SEMUA'&&met!==method)continue;if(cutOff&&date>=cutOff)continue;
    if(isIn&&m.STATUS_PEMBAYARAN!==undefined){var st=String(d[i][m.STATUS_PEMBAYARAN]||'SUDAH TERVERIFIKASI').toUpperCase();if(st.indexOf('MENUNGGU')>=0||st==='DITOLAK'||st==='BELUM LUNAS')continue;}
    var signed=isIn?amount:-amount;if(date<start)opening+=signed;else if(date<end){if(isIn)masuk+=amount;else if(type==='KELUAR')keluar+=amount;}
  }});
  return {book:book,label:cfg.label,opening:opening,masuk:masuk,keluar:keluar,system:opening+masuk-keluar,anomalies:anomalies};
}
function setujuiPenyesuaianRekonsiliasi(token,request){
  var auth=requireRole_(token,'Admin');if(!auth.authorized)return {success:false,message:auth.message};
  var lock=LockService.getScriptLock();if(!lock.tryLock(20000))return {success:false,message:'Sistem sedang sibuk, ulangi beberapa saat lagi.'};
  try{
    request=request||{};var id=String(request.id||''),book=String(request.bukuKas||''),reason=String(request.alasan||'').trim(),cfg=RECON_BOOKS_[book];if(!cfg||!id||reason.length<8)throw new Error('ID, buku kas, dan alasan minimal 8 karakter wajib diisi.');
    reconEnsureLogSheets_();var ss=SpreadsheetApp.getActiveSpreadsheet(),log=ss.getSheetByName('LOG_REKONSILIASI'),adj=ss.getSheetByName('LOG_PENYESUAIAN_KAS'),ld=log.getDataRange().getValues(),lm=getColumnMap_(log),lr=-1,rec;
    for(var i=1;i<ld.length;i++)if(String(ld[i][lm.id_rekonsiliasi])===id&&String(ld[i][lm.nama_buku_kas])===book){lr=i+1;rec=ld[i];break;}if(lr<0)throw new Error('Sesi rekonsiliasi tidak ditemukan.');
    var diff=Number(rec[lm.saldo_aktual])-Number(rec[lm.saldo_sistem]);if(!isFinite(diff))throw new Error('Saldo aktual belum disimpan.');if(Math.abs(diff)<0.0001){log.getRange(lr,lm.status+1).setValue('SESUAI');return {success:true,message:'Saldo sudah sesuai, tidak diperlukan transaksi ADJ.',amount:0};}
    var method=String(rec[lm.metode_filter]||'SEMUA'),adjMethod=method==='SEMUA'?String(request.metodePenyesuaian||'').toUpperCase():method;if(['TUNAI','TRANSFER'].indexOf(adjMethod)<0)throw new Error('Pilih metode transaksi ADJ.');
    var isIn=diff>0,kind=book==='KAS_BULANAN'?'BULANAN':'PROJECT',view=kind==='BULANAN'?(isIn?CASH_VIEWS_.Iuran:CASH_VIEWS_.Kas_Keluar):(isIn?CASH_VIEWS_.KasMasukProject:CASH_VIEWS_.KasKeluarProject),txid='ADJ-'+book+'-'+id;
    cashViewSourceSheets_({kind:kind}).forEach(function(sh){var d=sh.getDataRange().getValues(),m=cashPhysicalColumnMap_(sh);for(var j=1;j<d.length;j++)if(String(d[j][m.ID_TRX]||'')===txid)throw new Error('ID transaksi ADJ sudah ada.');});
    var date=new Date(rec[lm.cut_off]),month=['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'][date.getMonth()],obj={ID_TRX:txid,ID_TRX_MASUK:txid,ID_TRX_KELUAR:txid,ID_TRX_PRJ_MASUK:txid,ID_TRX_PRJ_KELUAR:txid,USERNAME:auth.username,TANGGAL:date,TANGGAL_PEMBAYARAN:date,BULAN:month,TAHUN:date.getFullYear(),TAHUN_IURAN:date.getFullYear(),KATEGORI:'PENYESUAIAN REKONSILIASI',KETERANGAN:'ADJ '+id+' — '+reason,METODE_PEMBAYARAN:adjMethod,METODE:adjMethod,KREDIT:isIn?Math.abs(diff):0,CREDIT:isIn?Math.abs(diff):0,DEBIT:isIn?0:Math.abs(diff),STATUS_PEMBAYARAN:'SUDAH TERVERIFIKASI',VERIFIKASI_ADMIN:'SUDAH TERVERIFIKASI'};
    cashWriteVirtualRow_(view,obj);rebuildAllCashBalances_();var am=getColumnMap_(adj),adrow=['ADJLOG-'+Utilities.getUuid(),id,book,isIn?'PEMASUKAN':'PENGELUARAN',Math.abs(diff),adjMethod,date,reason,auth.username,txid,'BERHASIL',new Date()];adj.appendRow(adrow);log.getRange(lr,lm.status+1).setValue('SELESAI');if(lm.tanggal_selesai!==undefined)log.getRange(lr,lm.tanggal_selesai+1).setValue(new Date());if(lm.id_transaksi_adj!==undefined)log.getRange(lr,lm.id_transaksi_adj+1).setValue(txid);logAction_(auth.username,'APPROVE_CASH_ADJUSTMENT',txid);return {success:true,message:'Penyesuaian berhasil dicatat.',transactionId:txid,amount:Math.abs(diff)};
  }catch(e){return {success:false,message:e.message||String(e)};}finally{lock.releaseLock();}
}

// Sinkronisasi seluruh rekap Project dilakukan berdasarkan ID_TRX yang ada di
// workbook baru; tidak menggandakan checklist yang sudah tersedia.
function projectSyncRekapRow_(record){var result=projectSyncRekapRowBase_(record);if(record&&record.ID_TRX_PRJ_MASUK&&result)PropertiesService.getScriptProperties().setProperty('PROJECT_REKAP_ID_'+record.ID_TRX_PRJ_MASUK,String(result));return result;}
// Nama pemeriksa diambil dari AUDIT_LOG karena skema KAS_ALL_* tidak memiliki
// kolom VERIFIKASI_ADMIN terpisah. Status verifikasi tetap berada di STATUS_PEMBAYARAN.
function cashVerifierNameMap_(){
  if(VERIF_MEMO_)return VERIF_MEMO_;
  var out0=cashVerifierNameMapBuild_();VERIF_MEMO_=out0;return out0;
}
var VERIF_MEMO_=null;
function cashVerifierNameMapBuild_(){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),log=ss.getSheetByName('AUDIT_LOG'),users=ss.getSheetByName('DATA_USER'),names={},out={};
  if(users&&users.getLastRow()>1){var ud=users.getDataRange().getValues(),um=getColumnMap_(ud);for(var u=1;u<ud.length;u++){var un=String(v2Cell_(ud[u],um,'USERNAME','')||'').toLowerCase();if(un)names[un]=String(v2Cell_(ud[u],um,'FULLNAME','')||'');}}
  if(!log||log.getLastRow()<2)return out;
  var d=log.getDataRange().getValues(),m=getColumnMap_(d);
  for(var i=d.length-1;i>=1;i--){var action=String(v2Cell_(d[i],m,'ACTION','')).toUpperCase();if(action.indexOf('APPROVE_PAYMENT')!==0&&action.indexOf('REJECT_PAYMENT')!==0)continue;var detail=String(v2Cell_(d[i],m,'DETAIL',''));var match=detail.match(/(?:KM|KMP|SM)-[A-Z0-9-]+/i);if(!match)continue;var id=match[0],username=String(v2Cell_(d[i],m,'USERNAME','')||'');if(!out[id])out[id]=names[username.toLowerCase()]||username;}
  return out;
}

function projectSyncAllRekap_(){
  var rows=projectReadMasuk_(),targets=getProjectTargets_();
  rows.forEach(function(r){var cat=String(r.kategori||'').toUpperCase();if(!(Number(targets[cat])>0))return;projectSyncRekapRow_({ID_TRX_PRJ_MASUK:r.id,ID_WARGA:r.id_warga,NAMA_WARGA:r.nama,STATUS_TINGGAL:r.status_tinggal,BLOK_RUMAH:r.blok,NO_RUMAH:r.no,TAHUN:r.tahun,BULAN:r.bulan,TANGGAL_PEMBAYARAN:r.tanggal,KATEGORI:r.kategori,CREDIT:r.nominal,BUKTI:r.bukti,STATUS_PEMBAYARAN:r.status_sheet,VERIFIKASI_ADMIN:r.verifikasi});});
  projectComputeGroups_(rows,targets);
  var sh=getProjectRekapSheet_(),d=sh.getDataRange().getValues(),m=getColumnMap_(sh),byId={};rows.forEach(function(r){if(Number(targets[String(r.kategori||'').toUpperCase()])>0)byId[String(r.id)]=r.status_sheet_new;});
  for(var i=1;i<d.length;i++){var id=String(d[i][m.id_trx]||'');if(id&&byId[id]!==undefined&&m.status!==undefined)sh.getRange(i+1,m.status+1).setValue(byId[id]);}
}

// FIX MIGRASI: STATUS_PEMBAYARAN pada KAS_ALL_PROJECT_* hanya menyimpan
// status verifikasi (MENUNGGU VERIFIKASI / SUDAH TERVERIFIKASI / DITOLAK).
// Status LUNAS/BELUM LUNAS hanya disimpan pada REKAP_IURAN_PROJECT.STATUS.
// Jangan pernah menimpa status verifikasi di buku kas dengan status pelunasan.
function projectSyncStatus_(idWarga, namaFallback, kategori, tahun) {
  var rows = projectReadMasuk_();
  projectComputeGroups_(rows, getProjectTargets_());
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('REKAP_IURAN_PROJECT');
  if (!sh || sh.getLastRow() < 2) return null;
  var data = sh.getDataRange().getValues();
  var map = getColumnMap_(sh);
  if (map.id_trx === undefined || map.status === undefined) return null;
  var result = null;
  rows.forEach(function (r) {
    var sameWho = idWarga
      ? String(r.id_warga || '') === String(idWarga)
      : (!r.id_warga && String(r.nama || '').toUpperCase() === String(namaFallback || '').toUpperCase());
    if (!sameWho || String(r.kategori || '') !== String(kategori || '') || String(r.tahun || '') !== String(tahun || '')) return;
    // Sinkronkan hanya kolom status rekap berdasarkan ID transaksi yang stabil.
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][map.id_trx] || '') === String(r.id || '')) {
        sh.getRange(i + 1, map.status + 1).setValue(r.status_sheet_new || r.status || 'BELUM LUNAS');
      }
    }
    result = r;
  });
  return result;
}

// ==================== ARUS KAS BULANAN & PROJECT — ENDPOINT RINGAN ====================
// Endpoint ringan: satu panggilan, baca langsung buku kas fisik
// (KAS_ALL_*), tanpa membaca sheet lain (warga/aset/surat/audit log) dan tanpa
// setupProjectMapping_ pada setiap panggilan. Bentuk data (iuran/keluar) sama
// dengan yang dihasilkan getDashboardData sehingga logika frontend tidak berubah.
function arusKasProjectCategoriesLight_() {
  var out = PROJECT_DEFAULT_CATEGORIES_.map(function(n) { return { nama: n, aktif: true }; });
  try {
    var sh = getAppSheet_('Settings');
    if (sh && sh.getLastRow() > 1) {
      var m = getColumnMap_(sh), d = sh.getDataRange().getValues();
      for (var i = 1; i < d.length; i++) {
        if (String(d[i][m['key']] || '').trim().toLowerCase() !== 'project_categories') continue;
        var saved = JSON.parse(d[i][m['value']] || '[]');
        (Array.isArray(saved) ? saved : []).forEach(function(x) {
          var nama = String(x.nama || '').trim().toUpperCase();
          if (nama && !out.some(function(y) { return y.nama === nama; })) out.push({ nama: nama, aktif: x.aktif !== false });
        });
      }
    }
  } catch (e) { Logger.log('arusKasProjectCategoriesLight_: ' + e.message); }
  if (!out.some(function(x) { return x.nama === 'PEMBANGUNAN LINGKUNGAN'; })) out.push({ nama: 'PEMBANGUNAN LINGKUNGAN', aktif: true, historis: true });
  return out;
}

function arusKasNormProjectKategori_(v, names) {
  var k = String(v || '').trim().toUpperCase();
  if (k === 'PEMBANGUNAN') k = 'PEMBANGUNAN LINGKUNGAN';
  if (k === 'EVENT AGUSTUS' || k === 'AGUSTUS') k = '17 AGUSTUS';
  if (k === 'EVENT MAULID' || k === 'MAULID') k = 'MAULID NABI';
  if (k === 'PEMBANGUNAN LINGKUNGAN') return k;
  return names.indexOf(k) >= 0 ? k : '';
}

function arusKasGetData(token, sumber) {
  var auth = requireRole_(token, 'Warga');
  if (!auth.authorized) auth = requireRole_(token, 'Security');
  if (!auth.authorized) return auth;
  try {
    var kind = String(sumber || '').toUpperCase() === 'PROJECT' ? 'PROJECT' : 'BULANAN';
    var isProject = kind === 'PROJECT';
    if (isProject && !projectFeatureVisible_()) return { success: true, hidden: true, sumber: 'PROJECT', iuran: [], keluar: [], opening: 0, kategori: [] };
    var isSecurity = auth.role === 'Security';
    var isWargaRole = auth.role === 'Warga';
    var myId = String(auth.id_warga || '');
    // PERFORMA: data lengkap dibangun sekali lalu di-cache; filter per-peran diterapkan di sini (murah).
    var raw = dataCached_('aruskas_' + kind, DATA_CACHE_TTL_, function() { return arusKasBuildRaw_(kind); });
    if (!raw || raw.success === false) return raw || { success: false, message: 'Gagal membaca data Arus Kas.' };
    var hideAll = isProject && isSecurity;
    var iuranOut = [];
    if (!hideAll) {
      (raw.iuran || []).forEach(function(x) {
        var idW = String(x.id_warga || '');
        if (!isProject && isSecurity && idW !== myId) return;
        var own = !isWargaRole || idW === myId;
        if (isProject && !own && String(x.status_pembayaran || '') !== PROJECT_ST_OK_) return;
        if (!own) x.bukti = '';
        iuranOut.push(x);
      });
    }
    return { success: true, sumber: raw.sumber, iuran: iuranOut, keluar: hideAll ? [] : (raw.keluar || []), opening: raw.opening, kategori: raw.kategori };
  } catch (e) {
    return { success: false, message: 'Gagal membaca data Arus Kas: ' + (e && e.message ? e.message : String(e)) };
  }
}

/** Pembangun data Arus Kas lengkap (tanpa filter peran). Hasilnya di-cache oleh arusKasGetData. */
function arusKasBuildRaw_(kind) {
  try {
    var isProject = kind === 'PROJECT';
    var isSecurity = false, isWargaRole = false, myId = '';
    var iuran = [], keluar = [], needNames = false;
    var categories = isProject ? arusKasProjectCategoriesLight_() : [];
    var catNames = PROJECT_KATEGORI_.slice().concat(categories.map(function(x) { return x.nama; }));

    if (!(isProject && isSecurity)) {
      cashViewSourceSheets_({ kind: kind }).forEach(function(sh) {
        if (!sh || sh.getLastRow() < 2) return;
        var src = cashSheetData_(sh), d = src.values, m = src.map;
        var g = function(r, key) { return m[key] === undefined ? '' : d[r][m[key]]; };
        for (var r = 1; r < d.length; r++) {
          var id = String(g(r, 'ID_TRX') || '').trim();
          if (!id) continue;
          var typ = String(g(r, 'JENIS_TRANSAKSI') || '').trim().toUpperCase();
          var rawDate = g(r, 'TANGGAL');
          var ts = (rawDate instanceof Date ? rawDate.getTime() : new Date(rawDate).getTime()) || 0;
          if (typ === 'MASUK' || typ === 'PENYESUAIAN') {
            var idW = String(g(r, 'ID_WARGA') || '');
            if (!isProject && isSecurity && idW !== myId) continue;
            var own = !isWargaRole || idW === myId;
            var status = String(g(r, 'STATUS_PEMBAYARAN') || '').trim();
            if (isProject) {
              status = status.toUpperCase() || PROJECT_ST_OK_;
              if (!own && status !== PROJECT_ST_OK_) continue;
            } else if (m.STATUS_PEMBAYARAN === undefined) {
              status = 'SUDAH TERVERIFIKASI';
            }
            var nama = String(g(r, 'NAMA_WARGA') || '');
            if (!nama && idW) needNames = true;
            iuran.push({
              _t: ts, _r: r,
              id_iuran: id, id_warga: idW, nama_warga: nama,
              seq: r, book: String(sh.getName()).slice(-5) === 'TUNAI' ? 'TUNAI' : 'BANK',
              bulan: g(r, isProject ? 'BULAN' : 'BULAN_IURAN'),
              tahun: g(r, isProject ? 'TAHUN' : 'TAHUN_IURAN'),
              jumlah: isProject ? (Number(g(r, 'KREDIT')) || 0) : (parseInt(g(r, 'KREDIT') || 0, 10) || 0),
              saldo: (m.SALDO !== undefined) ? (Number(g(r, 'SALDO')) || 0) : (isProject ? 0 : null),
              tanggal_bayar: safeDateFormat_(rawDate),
              petugas_penerima: '',
              kategori: isProject ? String(g(r, 'KATEGORI') || '') : (g(r, 'KATEGORI') || 'Iuran Bulanan'),
              metode: String(g(r, 'METODE_PEMBAYARAN') || ''),
              bukti: own ? String(g(r, 'BUKTI_PEMBAYARAN') || '') : '',
              status_pembayaran: status,
              keterangan: isProject ? '' : String(g(r, 'KETERANGAN') || '')
            });
          } else if (typ === 'KELUAR') {
            var kat = isProject
              ? (arusKasNormProjectKategori_(g(r, 'KATEGORI'), catNames) || String(g(r, 'KATEGORI') || ''))
              : (g(r, 'KATEGORI') || 'Lain-lain');
            var qty = Number(g(r, 'QTY'));
            keluar.push({
              _t: ts, _r: r,
              id_keluar: id,
              seq: r, book: String(sh.getName()).slice(-5) === 'TUNAI' ? 'TUNAI' : 'BANK',
              keperluan: String(g(r, 'KETERANGAN') || ''),
              jumlah: parseInt(g(r, 'DEBIT') || 0, 10) || 0,
              saldo: (m.SALDO !== undefined) ? (Number(g(r, 'SALDO')) || 0) : (isProject ? 0 : null),
              tanggal_keluar: safeDateFormat_(rawDate),
              petugas: String(g(r, 'USERNAME') || ''),
              kategori: kat,
              metode: String(g(r, 'METODE_PEMBAYARAN') || ''),
              bukti: String(g(r, 'BUKTI_PEMBAYARAN') || ''),
              bukti_kegiatan: String(g(r, 'BUKTI_KEGIATAN') || ''),
              qty: isFinite(qty) && qty > 0 ? qty : 1
            });
          }
        }
      });
    }

    // Urutan sama dengan view gabungan lama: tanggal naik, lalu urutan baris.
    var byDate = function(a, b) { return (a._t - b._t) || (a._r - b._r); };
    iuran.sort(byDate); keluar.sort(byDate);
    // ts = waktu transaksi lengkap (ms) agar tabel aplikasi bisa mengurutkan transaksi pada hari yang sama.
    iuran.forEach(function(x) { x.ts = x._t; delete x._t; delete x._r; });
    keluar.forEach(function(x) { x.ts = x._t; delete x._t; delete x._r; });

    // Nama warga hanya dibaca bila ada baris tanpa NAMA_WARGA.
    if (needNames) {
      var ws = getAppSheet_('Warga');
      if (ws && ws.getLastRow() > 1) {
        var wd = ws.getDataRange().getValues(), wm = getColumnMap_(wd), names = {};
        for (var w = 1; w < wd.length; w++) {
          var wid = String(wd[w][wm['id_warga']] || '');
          if (wid) names[wid] = wd[w][wm['nama']] || '';
        }
        iuran.forEach(function(x) { if (!x.nama_warga && names[String(x.id_warga)]) x.nama_warga = names[String(x.id_warga)]; });
      }
    }

    return {
      success: true,
      sumber: isProject ? 'project' : 'bulanan',
      iuran: iuran,
      keluar: keluar,
      opening: getMonthlyOpeningRows_(kind),
      kategori: categories
    };
  } catch (e) {
    return { success: false, message: 'Gagal membaca data Arus Kas: ' + (e && e.message ? e.message : String(e)) };
  }
}

// ============================================================================
// FINAL FIXING RELEASE: konfigurasi shift dinamis, dokumentasi kegiatan,
// dan notifikasi pergantian shift.
// ============================================================================
function securityShiftConfigRowId_(code) { return '__SHIFT_CONFIG__' + String(code || '').toUpperCase(); }
function isSecurityShiftConfigRow_(row, map) {
  var id = String(v2Cell_(row, map, 'ID_JADWAL', '') || '');
  return id.indexOf('__SHIFT_CONFIG__') === 0;
}
/** Konfigurasi shift disimpan di SECURITY_JADWAL; tidak membuat sheet baru. */
function getSecurityShiftConfig_() {
  var cache = CacheService.getScriptCache(), cached = cache.get('security_shift_cfg_v2');
  if (cached) { try { return JSON.parse(cached); } catch (e) {} }
  var sh = getAppSheet_('SecurityJadwal'), out = {}, metadata = {};
  if (!sh || sh.getLastRow() < 2) return out;
  var d = sh.getDataRange().getValues(), m = getColumnMap_(sh);
  for (var i = 1; i < d.length; i++) {
    var code = String(v2Cell_(d[i], m, 'SHIFT_CODE', v2Cell_(d[i], m, 'SHIFT', '')) || '').trim().toUpperCase();
    if (!code) continue;
    var item = { kode_shift: code,
      jam_mulai: auditTimeText_(v2Cell_(d[i], m, 'JAM_MULAI', '') || ''),
      jam_selesai: auditTimeText_(v2Cell_(d[i], m, 'JAM_SELESAI', '') || ''),
      keterangan: code === 'O' ? 'Libur' : (code === 'S' ? 'Shift Siang' : (code === 'M' ? 'Shift Malam' : 'Shift ' + code)) };
    if (isSecurityShiftConfigRow_(d[i], m)) {
      item.keterangan = String(v2Cell_(d[i], m, 'KETERANGAN', '') || item.keterangan);
      metadata[code] = item;
    } else out[code] = item;
  }
  Object.keys(metadata).forEach(function (code) { out[code] = metadata[code]; });
  try { cache.put('security_shift_cfg_v2', JSON.stringify(out), 300); } catch (e) {}
  return out;
}
function getSecurityShiftOptions(token) {
  var auth = requireRole_(token, 'Warga'); if (!auth.authorized) return auth;
  var cfg = getSecurityShiftConfig_();
  return { success: true, data: Object.keys(cfg).sort().map(function (k) { return cfg[k]; }) };
}
function saveSecurityShift(token, form) {
  var auth = requireRole_(token, 'Staff'); if (!auth.authorized) return auth;
  form = form || {};
  var code = String(form.kode_shift || '').trim().toUpperCase();
  var start = String(form.jam_mulai || '').trim(), end = String(form.jam_selesai || '').trim();
  if (!/^[A-Z0-9_-]{1,6}$/.test(code)) return { success: false, message: 'Kode shift wajib 1–6 karakter (huruf/angka).' };
  function validTime(v) { return !v || /^([01]\d|2[0-3]):[0-5]\d$/.test(v); }
  if (!validTime(start) || !validTime(end)) return { success: false, message: 'Format jam harus HH:MM.' };
  if (code !== 'O' && (!start || !end)) return { success: false, message: 'Jam mulai dan selesai wajib diisi untuk shift aktif.' };
  var sh = getAppSheet_('SecurityJadwal');
  if (!sh) return { success: false, message: 'Sheet SECURITY_JADWAL tidak ditemukan.' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var m = getColumnMap_(sh), d = sh.getDataRange().getValues(), configRow = 0, updated = 0;
    // Perubahan jam berlaku global ke semua jadwal lama untuk kode shift yang sama.
    for (var i = 1; i < d.length; i++) {
      var existingCode = String(v2Cell_(d[i], m, 'SHIFT_CODE', v2Cell_(d[i], m, 'SHIFT', '')) || '').trim().toUpperCase();
      if (existingCode !== code) continue;
      if (isSecurityShiftConfigRow_(d[i], m)) { configRow = i + 1; continue; }
      if (m['jam_mulai'] !== undefined) sh.getRange(i + 1, m['jam_mulai'] + 1).setValue(start);
      if (m['jam_selesai'] !== undefined) sh.getRange(i + 1, m['jam_selesai'] + 1).setValue(end);
      updated++;
    }
    var note = String(form.keterangan || '').trim().substring(0, 80);
    if (!note) note = code === 'O' ? 'Libur' : (code === 'S' ? 'Shift Siang' : (code === 'M' ? 'Shift Malam' : 'Shift ' + code));
    if (configRow) {
      if (m['jam_mulai'] !== undefined) sh.getRange(configRow, m['jam_mulai'] + 1).setValue(start);
      if (m['jam_selesai'] !== undefined) sh.getRange(configRow, m['jam_selesai'] + 1).setValue(end);
      if (m['keterangan'] !== undefined) sh.getRange(configRow, m['keterangan'] + 1).setValue(note);
    } else {
      // Baris metadata di SECURITY_JADWAL: tanpa petugas/tanggal, bukan penugasan.
      var row = new Array(sh.getLastColumn()).fill('');
      if (m['id_jadwal'] !== undefined) row[m['id_jadwal']] = securityShiftConfigRowId_(code);
      if (m['shift_code'] !== undefined) row[m['shift_code']] = code;
      if (m['jam_mulai'] !== undefined) row[m['jam_mulai']] = start;
      if (m['jam_selesai'] !== undefined) row[m['jam_selesai']] = end;
      if (m['keterangan'] !== undefined) row[m['keterangan']] = note;
      sh.appendRow(row);
    }
    try { CacheService.getScriptCache().remove('security_shift_cfg_v1'); CacheService.getScriptCache().remove('security_shift_cfg_v2'); } catch (e) {}
    logAction_(auth.username, 'SAVE_SECURITY_SHIFT', 'Mengatur shift ' + code + ' ' + start + '-' + end + '; jadwal diperbarui ' + updated);
    return { success: true, updated: updated, message: 'Shift ' + code + ' disimpan. ' + updated + ' jadwal lama ikut diperbarui.' };
  } catch (e) { return { success: false, message: e.message || String(e) }; }
  finally { try { lock.releaseLock(); } catch (e2) {} }
}
function securityShiftTime_(shiftCode, field, existingValue) {
  var cfg = getSecurityShiftConfig_()[String(shiftCode || '').toUpperCase()];
  if (cfg) return field === 'start' ? cfg.jam_mulai : cfg.jam_selesai;
  return String(auditTimeText_(existingValue || '') || '');
}

function ensureDokumentasiKegiatanSheet_(){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName('DOKUMENTASI_KEGIATAN');
  var headers=['ID_KEGIATAN','TANGGAL','JENIS_KEGIATAN','KETERANGAN','FOTO_URL','DICATAT_OLEH','CREATED_AT','UPDATED_AT'];
  if(!sh){sh=ss.insertSheet('DOKUMENTASI_KEGIATAN');sh.getRange(1,1,1,headers.length).setValues([headers]);sh.setFrozenRows(1);}
  else auditEnsureHeaders_(sh,headers);
  return sh;
}
function dokumentasiKegiatanRows_(jenis,bulan,tahun,limit){
  var sh=ensureDokumentasiKegiatanSheet_(),d=sh.getDataRange().getValues(),m=getColumnMap_(sh),out=[];
  var now=new Date(),fb=bulan?String(bulan):('0'+(now.getMonth()+1)).slice(-2),fy=tahun?String(tahun):String(now.getFullYear());
  for(var i=1;i<d.length;i++){
    var id=String(v2Cell_(d[i],m,'ID_KEGIATAN','')||'');if(!id)continue;
    var tgl=auditDateKey_(v2Cell_(d[i],m,'TANGGAL',''));if(!tgl)continue;
    var typ=String(v2Cell_(d[i],m,'JENIS_KEGIATAN','')||'').toLowerCase();
    if(jenis&&typ!==String(jenis).toLowerCase())continue;
    if(fy&&tgl.slice(0,4)!==fy)continue;if(fb&&tgl.slice(5,7)!==fb)continue;
    var foto=String(v2Cell_(d[i],m,'FOTO_URL','')||'');
    out.push({id_tiket:id,id_kegiatan:id,tanggal:tgl,kategori:typ==='pemeliharaan'?'Pemeliharaan Lingkungan':'Pembangunan Lingkungan',jenis_kegiatan:typ,keterangan:String(v2Cell_(d[i],m,'KETERANGAN','')||''),bukti_kegiatan:foto,foto_url:foto,dicatat_oleh:String(v2Cell_(d[i],m,'DICATAT_OLEH','')||''),debit:0});
  }
  out.sort(function(a,b){return String(b.tanggal).localeCompare(String(a.tanggal));});
  if(limit&&out.length>limit)out=out.slice(0,limit);
  return {success:true,data:out,bulan:fb,tahun:fy};
}
function saveDokumentasiKegiatan(token,form){
  var auth=requireRole_(token,'Staff');if(!auth.authorized)return auth;form=form||{};
  var jenis=String(form.jenis_kegiatan||'').toLowerCase(),tgl=String(form.tanggal||'').trim(),ket=sanitizeInput_(form.keterangan||'',1000),foto=String(form.foto_url||'').trim(),id=String(form.id_kegiatan||'').trim();
  if(['pemeliharaan','pembangunan'].indexOf(jenis)<0)return {success:false,message:'Jenis kegiatan tidak valid.'};
  if(!/^\d{4}-\d{2}-\d{2}$/.test(tgl))return {success:false,message:'Tanggal kegiatan wajib diisi.'};
  if(!ket)return {success:false,message:'Keterangan kegiatan wajib diisi.'};
  if(!/^https?:\/\//i.test(foto))return {success:false,message:'Foto dokumentasi wajib diunggah.'};
  var sh=ensureDokumentasiKegiatanSheet_(),m=getColumnMap_(sh),d=sh.getDataRange().getValues(),rowNum=0;
  if(id){for(var i=1;i<d.length;i++)if(String(v2Cell_(d[i],m,'ID_KEGIATAN',''))===id){rowNum=i+1;break;}if(!rowNum)return {success:false,message:'Dokumentasi tidak ditemukan.'};}
  var values={ID_KEGIATAN:id||'KGT-'+Utilities.getUuid().slice(0,10).toUpperCase(),TANGGAL:securityDateValue_(tgl),JENIS_KEGIATAN:jenis,KETERANGAN:ket,FOTO_URL:foto,DICATAT_OLEH:auth.username,UPDATED_AT:new Date()};
  if(!rowNum)values.CREATED_AT=new Date();
  var width=sh.getLastColumn(),row=rowNum?sh.getRange(rowNum,1,1,width).getValues()[0]:new Array(width).fill('');
  Object.keys(values).forEach(function(k){var ix=m[String(k).toLowerCase()];if(ix!==undefined)row[ix]=values[k];});
  if(rowNum)sh.getRange(rowNum,1,1,width).setValues([row]);else sh.appendRow(row);
  publicCacheClear_(false,['dokumentasi_pemeliharaan','dokumentasi_pembangunan']);logAction_(auth.username,id?'UPDATE_DOKUMENTASI_KEGIATAN':'CREATE_DOKUMENTASI_KEGIATAN',values.ID_KEGIATAN);
  return {success:true,id_kegiatan:values.ID_KEGIATAN};
}
function deleteDokumentasiKegiatan(token,id){var auth=requireRole_(token,'Staff');if(!auth.authorized)return auth;var sh=ensureDokumentasiKegiatanSheet_(),m=getColumnMap_(sh),d=sh.getDataRange().getValues();for(var i=1;i<d.length;i++)if(String(v2Cell_(d[i],m,'ID_KEGIATAN',''))===String(id)){sh.deleteRow(i+1);publicCacheClear_(false,['dokumentasi_pemeliharaan','dokumentasi_pembangunan']);logAction_(auth.username,'DELETE_DOKUMENTASI_KEGIATAN',String(id));return {success:true};}return {success:false,message:'Dokumentasi tidak ditemukan.'};}
function getPemeliharaanLingkungan(token,bulan,tahun){var auth=requireRole_(token,'Warga');if(!auth.authorized)return auth;return dokumentasiKegiatanRows_('pemeliharaan',bulan,tahun);}
function getPembangunanLingkungan(token,bulan,tahun){var auth=requireRole_(token,'Warga');if(!auth.authorized)return auth;return dokumentasiKegiatanRows_('pembangunan',bulan,tahun);}
function getPublicPemeliharaan(){try{return publicCached_('dokumentasi_pemeliharaan',PUB_CACHE_TTL_,function(){return dokumentasiKegiatanRows_('pemeliharaan',null,null,5);});}catch(e){return {success:false,data:[],message:e.message};}}
function getPublicPembangunan(){try{return publicCached_('dokumentasi_pembangunan',PUB_CACHE_TTL_,function(){return dokumentasiKegiatanRows_('pembangunan',null,null,5);});}catch(e){return {success:false,data:[],message:e.message};}}

function kirimNotifikasiPergantianSecurity(){
  var now=new Date(),hh=Utilities.formatDate(now,Session.getScriptTimeZone(),'HH');
  if(hh!=='09'&&hh!=='21')return {success:false,message:'Fungsi ini hanya dijalankan sekitar pukul 09.00 atau 21.00.'};
  var onDuty=getPublicSecurityOnDuty(),today=Utilities.formatDate(now,Session.getScriptTimeZone(),'yyyy-MM-dd');
  var active=(onDuty&&onDuty.jadwal||[]).filter(function(x){return String(x.tanggal||'')===today;});
  if(!active.length){
    var expected=hh==='09'?'09:00':'21:00',jsh=getAppSheet_('SecurityJadwal'),psh=getAppSheet_('SecurityPetugas');
    if(jsh&&psh){var jd=jsh.getDataRange().getValues(),jm=getColumnMap_(jsh),pd=psh.getDataRange().getValues(),pm=getColumnMap_(psh),staff={};for(var p=1;p<pd.length;p++){var sid=String(v2Cell_(pd[p],pm,'ID_SECURITY','')||'');if(sid&&String(v2Cell_(pd[p],pm,'STATUS','Aktif')).toUpperCase()==='AKTIF')staff[sid]=String(v2Cell_(pd[p],pm,'NAMA','')||'');}for(var j=1;j<jd.length;j++){var dt=auditDateKey_(v2Cell_(jd[j],jm,'TANGGAL','')),sid2=String(v2Cell_(jd[j],jm,'ID_SECURITY','')||''),sc=String(v2Cell_(jd[j],jm,'SHIFT_CODE','')||'').toUpperCase(),st=securityShiftTime_(sc,'start',v2Cell_(jd[j],jm,'JAM_MULAI','')),en=securityShiftTime_(sc,'end',v2Cell_(jd[j],jm,'JAM_SELESAI',''));if(dt===today&&st===expected&&staff[sid2])active.push({nama_security:staff[sid2],jam_mulai:st,jam_selesai:en,tanggal:dt});}}
  }
  var detail=active.length?active.map(function(x){return 'Bapak '+x.nama_security+', '+x.jam_mulai+' s.d. '+x.jam_selesai;}).join('; '):'petugas security sesuai jadwal';
  var msg='Security yang bertugas hari ini: '+detail+'. Semoga semua aman terkendali.';
  var ush=getAppSheet_('Users');if(!ush||ush.getLastRow()<2)return {success:true,sent:0,message:'Tidak ada pengguna.'};
  var ud=ush.getDataRange().getValues(),um=getColumnMap_(ush),sent=0,seen={};
  for(var u=1;u<ud.length;u++){
    var username=String(v2Cell_(ud[u],um,'USERNAME','')||'').trim().toLowerCase();if(!username||seen[username])continue;seen[username]=true;
    var status=String(v2Cell_(ud[u],um,'STATUS','Aktif')||'Aktif').toUpperCase();if(['NONAKTIF','DISABLED','INACTIVE'].indexOf(status)>=0)continue;
    var nama=String(v2Cell_(ud[u],um,'NAMA_LENGKAP',v2Cell_(ud[u],um,'FULLNAME',v2Cell_(ud[u],um,'NAMA',username)))||username);
    notifCreate_({targetUsername:username,judul:'Pergantian Security',pesan:'Halo '+nama+', '+msg,linkPage:'dashboard'});sent++;
  }
  return {success:true,sent:sent,pesan:msg};
}
function setupNotifikasiShiftSecurity(){
  var triggers=ScriptApp.getProjectTriggers();triggers.forEach(function(t){if(t.getHandlerFunction()==='kirimNotifikasiPergantianSecurity')ScriptApp.deleteTrigger(t);});
  ScriptApp.newTrigger('kirimNotifikasiPergantianSecurity').timeBased().everyDays(1).atHour(9).nearMinute(0).create();
  ScriptApp.newTrigger('kirimNotifikasiPergantianSecurity').timeBased().everyDays(1).atHour(21).nearMinute(0).create();
  return 'Trigger notifikasi security dibuat untuk setiap hari pukul 09.00 dan 21.00 (zona waktu project Apps Script).';
}

// ============================================================================
// FORMAT TANGGAL SERAGAM dd-MM-yyyy (tampilan di Google Sheets)
// ----------------------------------------------------------------------------
// Nilai di sheet tetap berupa tanggal ASLI (bukan teks) supaya semua perhitungan
// tetap benar; yang diseragamkan adalah format tampilannya: dd-MM-yyyy
// (kolom tanggal+jam: dd-MM-yyyy HH:mm:ss).
//
// Cara pakai (jalankan manual dari editor Apps Script):
//   1) cekFormatTanggalDatabase()      -> PRATINJAU saja, tidak mengubah data.
//   2) rapikanFormatTanggalDatabase()  -> menerapkan ke seluruh sheet.
// Disarankan File > Make a copy pada spreadsheet sebelum menjalankan nomor 2.
// Hasil/ringkasan ada di menu View > Logs (Execution log).
//
// Data baru: format kolom tanggal dipasang otomatis (sekali tiap 6 jam per sheet)
// saat sheet diakses, sehingga tanggal baru langsung tampil dd-MM-yyyy.
// ============================================================================
var DMY_DATE_FORMAT_ = 'dd-MM-yyyy';
var DMY_DATETIME_FORMAT_ = 'dd-MM-yyyy HH:mm:ss';
var DMY_SEEN_ = {};

/** Jenis kolom berdasarkan judul header: 'date' | 'datetime' | '' (bukan kolom tanggal). */
function dmyHeaderKind_(header) {
  var h = String(header || '').trim().toUpperCase().replace(/[^A-Z0-9]+/g, '_');
  if (!h) return '';
  if (h === 'TANGGAL_JAM') return '';            // teks gabungan tanggal+jam (agenda): tidak diubah
  if (/^JAM_|_JAM$/.test(h)) return '';
  if (/(^|_)TANGGAL($|_)/.test(h) || /^TGL($|_)/.test(h) || /_TGL($|_)/.test(h)) return 'date';
  if (h === 'TIMESTAMP' || h === 'CUT_OFF' || /_AT$/.test(h) || /^WAKTU($|_)/.test(h)) return 'datetime';
  return '';
}

function dmyTimeZone_() {
  try { return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || Session.getScriptTimeZone(); }
  catch (e) { return Session.getScriptTimeZone(); }
}

/** Ubah teks tanggal (yyyy-MM-dd, dd-MM-yyyy, dd/MM/yyyy, ISO) menjadi Date. null bila tidak dikenali. */
function dmyParseText_(value, tz) {
  var s = String(value === null || value === undefined ? '' : value).trim();
  if (!s) return null;
  if (/^\d{4}-\d{2}-\d{2}T[\d:.]+(Z|[+-]\d{2}:?\d{2})$/.test(s)) {
    var iso = new Date(s);
    return isNaN(iso.getTime()) ? null : iso;
  }
  var y, mo, d, hh = 0, mi = 0, ss = 0, m;
  var tm = s.match(/[ T](\d{1,2}):(\d{2})(?::(\d{2}))?/);
  if (tm) { hh = Number(tm[1]); mi = Number(tm[2]); ss = Number(tm[3] || 0); }
  if ((m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})(?!\d)/))) { y = Number(m[1]); mo = Number(m[2]); d = Number(m[3]); }
  else if ((m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})(?!\d)/))) { d = Number(m[1]); mo = Number(m[2]); y = Number(m[3]); }
  else return null;
  if (mo < 1 || mo > 12 || d < 1 || hh > 23 || mi > 59 || ss > 59) return null;
  if (d > new Date(Date.UTC(y, mo, 0)).getUTCDate()) return null;
  try {
    return Utilities.parseDate(Utilities.formatString('%04d-%02d-%02d %02d:%02d:%02d', y, mo, d, hh, mi, ss), tz, 'yyyy-MM-dd HH:mm:ss');
  } catch (e) { return null; }
}

/** Pasang format tampilan saja (tanpa mengubah nilai) pada semua kolom tanggal sebuah sheet. */
function dmyApplyFormatOnly_(sh) {
  var lastCol = sh.getLastColumn();
  if (lastCol < 1) return 0;
  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var rows = Math.max(1, sh.getMaxRows() - 1), n = 0;
  for (var c = 0; c < lastCol; c++) {
    var kind = dmyHeaderKind_(headers[c]);
    if (!kind) continue;
    sh.getRange(2, c + 1, rows, 1).setNumberFormat(kind === 'date' ? DMY_DATE_FORMAT_ : DMY_DATETIME_FORMAT_);
    n++;
  }
  return n;
}

/** Dipanggil getAppSheet_: pasang format tanggal sekali per sheet (cache 6 jam) agar data baru seragam. */
function dmyEnsureFormatOnce_(sh) {
  if (!sh || typeof sh.getLastColumn !== 'function' || sh._cashView) return;
  var name = sh.getName();
  if (DMY_SEEN_[name]) return;
  DMY_SEEN_[name] = true;
  var cache = CacheService.getScriptCache(), key = 'dmyfmt_v1_' + String(name).replace(/[^A-Za-z0-9_]/g, '_');
  if (cache.get(key)) return;
  dmyApplyFormatOnly_(sh);
  cache.put(key, '1', 21600);
}

/** Proses satu sheet: ubah teks tanggal -> tanggal asli + pasang format. Mengembalikan baris laporan. */
function dmyProcessSheet_(sh, apply) {
  var out = [], lastCol = sh.getLastColumn(), lastRow = sh.getLastRow();
  if (lastCol < 1) return out;
  var tz = dmyTimeZone_();
  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  for (var c = 0; c < lastCol; c++) {
    var kind = dmyHeaderKind_(headers[c]);
    if (!kind) continue;
    var st = { converted: 0, already: 0, empty: 0, formula: 0, skip: [] };
    if (lastRow >= 2) {
      var rng = sh.getRange(2, c + 1, lastRow - 1, 1);
      var vals = rng.getValues(), forms = rng.getFormulas(), changed = false;
      for (var r = 0; r < vals.length; r++) {
        if (forms[r][0]) { vals[r][0] = forms[r][0]; st.formula++; continue; }   // rumus dipertahankan
        var v = vals[r][0];
        if (v === '' || v === null || v === undefined) { st.empty++; continue; }
        if (v instanceof Date) { st.already++; continue; }
        var dt = (typeof v === 'string') ? dmyParseText_(v, tz) : null;
        if (!dt) { if (st.skip.length < 3) st.skip.push('baris ' + (r + 2) + ': "' + String(v).substring(0, 30) + '"'); else st.skip.push(null); continue; }
        vals[r][0] = dt; st.converted++; changed = true;
      }
      if (apply && changed) rng.setValues(vals);
    }
    if (apply) sh.getRange(2, c + 1, Math.max(1, sh.getMaxRows() - 1), 1)
      .setNumberFormat(kind === 'date' ? DMY_DATE_FORMAT_ : DMY_DATETIME_FORMAT_);
    var skipped = st.skip.length, samples = st.skip.filter(function (x) { return x; }).join('; ');
    out.push('  - ' + headers[c] + ': ' + (apply ? 'diubah ' : 'akan diubah ') + st.converted + ', sudah tanggal ' + st.already +
      ', kosong ' + st.empty + (st.formula ? ', rumus ' + st.formula : '') +
      (skipped ? ', TIDAK DIKENALI ' + skipped + ' (' + samples + ')' : ''));
  }
  return out;
}

function dmyRun_(apply) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Proses lain sedang berjalan. Coba lagi sebentar.');
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), lines = [];
    ss.getSheets().forEach(function (sh) {
      var rows = dmyProcessSheet_(sh, apply);
      if (rows.length) { lines.push('[' + sh.getName() + ']'); rows.forEach(function (x) { lines.push(x); }); }
      if (apply) SpreadsheetApp.flush();
    });
    if (apply) {
      try { CacheService.getScriptCache().removeAll([]); } catch (e1) {}
      DMY_SEEN_ = {};
    }
    var head = apply ? 'FORMAT TANGGAL dd-MM-yyyy SELESAI DITERAPKAN.' : 'PRATINJAU (belum ada data yang diubah). Jalankan rapikanFormatTanggalDatabase() untuk menerapkan.';
    var report = head + '\n' + (lines.length ? lines.join('\n') : 'Tidak ada kolom tanggal ditemukan.');
    Logger.log(report);
    try { ss.toast(head, 'Format Tanggal', 8); } catch (e2) {}
    return report;
  } finally { try { lock.releaseLock(); } catch (e3) {} }
}

/** PRATINJAU: menampilkan kolom tanggal yang akan dirapikan. Tidak mengubah apa pun. */
function cekFormatTanggalDatabase() { return dmyRun_(false); }

/** TERAPKAN: ubah teks tanggal lama menjadi tanggal asli + format dd-MM-yyyy di semua sheet. */
function rapikanFormatTanggalDatabase() { return dmyRun_(true); }
