package id.grahasamaji.rtdigital;

import android.app.Activity;
import android.content.ActivityNotFoundException;
import android.content.ClipData;
import android.content.ContentResolver;
import android.content.ContentValues;
import android.content.Context;
import android.content.Intent;
import android.content.pm.PackageInfo;
import android.net.Uri;
import android.os.Build;
import android.os.Environment;
import android.print.PrintAttributes;
import android.print.PrintDocumentAdapter;
import android.print.PrintManager;
import android.provider.MediaStore;
import android.util.Base64;
import android.webkit.WebView;
import android.webkit.WebViewClient;

import androidx.activity.result.ActivityResult;
import androidx.core.content.FileProvider;

import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.ActivityCallback;
import com.getcapacitor.annotation.CapacitorPlugin;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;

/**
 * Plugin native RT Digital: cetak/simpan PDF, simpan & buka file, buka tautan eksternal
 * (WhatsApp, Drive, dll), info aplikasi, dan cek ketersediaan Firebase (push).
 */
@CapacitorPlugin(name = "NativeTools")
public class NativeToolsPlugin extends Plugin {

    private WebView printView; // referensi dijaga agar tidak di-garbage-collect saat dialog cetak terbuka

    // ------------------------------------------------------------------ splash screen
    @PluginMethod
    public void hideSplash(PluginCall call) {
        try {
            Activity a = getActivity();
            if (a instanceof MainActivity) ((MainActivity) a).hideSplashOverlay();
        } catch (Throwable ignored) {}
        call.resolve();
    }

    // ------------------------------------------------------------------ tautan eksternal
    @PluginMethod
    public void openExternal(PluginCall call) {
        String url = call.getString("url");
        if (url == null || url.trim().isEmpty()) {
            call.reject("Alamat tautan kosong.");
            return;
        }
        try {
            Intent i = new Intent(Intent.ACTION_VIEW, Uri.parse(url.trim()));
            i.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
            getContext().startActivity(i);
            call.resolve();
        } catch (ActivityNotFoundException e) {
            call.reject("Tidak ada aplikasi untuk membuka tautan ini.");
        } catch (Exception e) {
            call.reject("Gagal membuka tautan: " + e.getMessage());
        }
    }

    // ------------------------------------------------------------------ cetak HTML -> dialog cetak / Simpan sebagai PDF
    @PluginMethod
    public void printHtml(final PluginCall call) {
        final String html = call.getString("html");
        String nm = call.getString("name", "Dokumen RT Digital");
        if (html == null || html.isEmpty()) {
            call.reject("Isi dokumen kosong.");
            return;
        }
        final String jobName = (nm == null || nm.trim().isEmpty()) ? "Dokumen RT Digital" : nm.trim();
        getActivity().runOnUiThread(new Runnable() {
            @Override
            public void run() {
                try {
                    final WebView wv = new WebView(getActivity());
                    printView = wv;
                    wv.getSettings().setJavaScriptEnabled(false); // dokumen cetak tidak perlu JS
                    final boolean[] started = new boolean[] { false };
                    wv.setWebViewClient(new WebViewClient() {
                        @Override
                        public void onPageFinished(WebView view, String url) {
                            if (started[0]) return;
                            started[0] = true;
                            try {
                                PrintManager pm = (PrintManager) getActivity().getSystemService(Context.PRINT_SERVICE);
                                PrintDocumentAdapter adapter = view.createPrintDocumentAdapter(jobName);
                                PrintAttributes attrs = new PrintAttributes.Builder()
                                        .setMediaSize(PrintAttributes.MediaSize.ISO_A4)
                                        .build();
                                pm.print(jobName, adapter, attrs);
                                call.resolve();
                            } catch (Exception e) {
                                call.reject("Gagal membuka dialog cetak: " + e.getMessage());
                            }
                        }
                    });
                    wv.loadDataWithBaseURL("https://localhost/", html, "text/html", "UTF-8", null);
                } catch (Exception e) {
                    call.reject("Gagal menyiapkan dokumen: " + e.getMessage());
                }
            }
        });
    }

    // ------------------------------------------------------------------ simpan file ke Download/RT Digital
    @PluginMethod
    public void saveFile(PluginCall call) {
        String b64 = call.getString("base64");
        String filename = call.getString("filename", "dokumen-rt");
        String mime = call.getString("mime", "application/octet-stream");
        if (b64 == null || b64.isEmpty()) {
            call.reject("Data file kosong.");
            return;
        }
        filename = sanitizeName(filename);
        try {
            byte[] data = Base64.decode(b64, Base64.DEFAULT);
            Uri uri;
            String where;
            Context ctx = getContext();
            if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
                ContentResolver resolver = ctx.getContentResolver();
                ContentValues values = new ContentValues();
                values.put(MediaStore.MediaColumns.DISPLAY_NAME, filename);
                values.put(MediaStore.MediaColumns.MIME_TYPE, mime);
                values.put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS + "/RT Digital");
                uri = resolver.insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, values);
                if (uri == null) throw new Exception("Penyimpanan tidak tersedia.");
                OutputStream os = resolver.openOutputStream(uri);
                if (os == null) throw new Exception("Tidak dapat menulis file.");
                try { os.write(data); os.flush(); } finally { os.close(); }
                where = "Download/RT Digital";
            } else {
                File dir = ctx.getExternalFilesDir(Environment.DIRECTORY_DOWNLOADS);
                if (dir == null) dir = ctx.getFilesDir();
                File f = new File(dir, filename);
                FileOutputStream fos = new FileOutputStream(f);
                try { fos.write(data); fos.flush(); } finally { fos.close(); }
                uri = FileProvider.getUriForFile(ctx, ctx.getPackageName() + ".fileprovider", f);
                where = f.getAbsolutePath();
            }
            JSObject ret = new JSObject();
            ret.put("uri", uri.toString());
            ret.put("name", filename);
            ret.put("mime", mime);
            ret.put("location", where);
            call.resolve(ret);
        } catch (Exception e) {
            call.reject("Gagal menyimpan file: " + e.getMessage());
        }
    }

    // ------------------------------------------------------------------ buka file (PDF/gambar) dengan aplikasi pilihan
    @PluginMethod
    public void openFile(PluginCall call) {
        String uri = call.getString("uri");
        String mime = call.getString("mime", "*/*");
        if (uri == null || uri.isEmpty()) { call.reject("Alamat file kosong."); return; }
        try {
            Intent view = new Intent(Intent.ACTION_VIEW);
            view.setDataAndType(Uri.parse(uri), mime);
            view.setClipData(ClipData.newRawUri("file", Uri.parse(uri)));
            view.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_ACTIVITY_NEW_TASK);
            getContext().startActivity(view);
            call.resolve();
        } catch (ActivityNotFoundException e) {
            call.reject("Tidak ada aplikasi untuk membuka file ini. File sudah tersimpan di folder Download/RT Digital.");
        } catch (Exception e) {
            call.reject(e.getMessage());
        }
    }

    // ------------------------------------------------------------------ bagikan file yang sudah tersimpan (content:// uri)
    @PluginMethod
    public void shareFile(PluginCall call) {
        String uri = call.getString("uri");
        String mime = call.getString("mime", "*/*");
        if (uri == null || uri.isEmpty()) { call.reject("Alamat file kosong."); return; }
        try {
            startShare(Uri.parse(uri), mime, call.getString("title", "Bagikan file"));
            call.resolve();
        } catch (Exception e) {
            call.reject("Gagal membagikan file: " + e.getMessage());
        }
    }

    // ------------------------------------------------------------------ bagikan langsung dari data (tanpa harus tersimpan di Download)
    // Dipakai tombol "Bagikan" pada Kartu Iuran & hasil PDF. File sementara ditaruh di cache aplikasi.
    @PluginMethod
    public void shareData(PluginCall call) {
        String b64 = call.getString("base64");
        String filename = sanitizeName(call.getString("filename", "dokumen-rt"));
        String mime = call.getString("mime", "application/octet-stream");
        if (b64 == null || b64.isEmpty()) { call.reject("Data file kosong."); return; }
        try {
            File f = writeCache("share", filename, Base64.decode(b64, Base64.DEFAULT));
            Context ctx = getContext();
            Uri uri = FileProvider.getUriForFile(ctx, ctx.getPackageName() + ".fileprovider", f);
            startShare(uri, mime, call.getString("title", "Bagikan file"));
            call.resolve();
        } catch (ActivityNotFoundException e) {
            call.reject("Tidak ada aplikasi untuk membagikan file ini.");
        } catch (Exception e) {
            call.reject("Gagal membagikan file: " + e.getMessage());
        }
    }

    private void startShare(Uri uri, String mime, String title) {
        Intent send = new Intent(Intent.ACTION_SEND);
        send.setType(mime);
        send.putExtra(Intent.EXTRA_STREAM, uri);
        send.setClipData(ClipData.newRawUri("file", uri));
        send.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
        Intent chooser = Intent.createChooser(send, title);
        chooser.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
        Activity act = getActivity();
        if (act != null) {
            act.startActivity(chooser);
        } else {
            chooser.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
            getContext().startActivity(chooser);
        }
    }

    // ------------------------------------------------------------------ "Simpan sebagai..." (pemilih lokasi/nama file bawaan Android)
    // Param: uri (file yang sudah tersimpan) ATAU base64, plus filename & mime.
    @PluginMethod
    public void saveAs(PluginCall call) {
        String srcUri = call.getString("uri");
        String b64 = call.getString("base64");
        String filename = sanitizeName(call.getString("filename", "dokumen-rt"));
        String mime = call.getString("mime", "application/octet-stream");
        try {
            String source;
            if (srcUri != null && !srcUri.isEmpty()) {
                source = srcUri;
            } else if (b64 != null && !b64.isEmpty()) {
                File f = writeCache("saveas", filename, Base64.decode(b64, Base64.DEFAULT));
                source = Uri.fromFile(f).toString();
            } else {
                call.reject("Data file kosong.");
                return;
            }
            call.getData().put("_src", source);
            Intent intent = new Intent(Intent.ACTION_CREATE_DOCUMENT);
            intent.addCategory(Intent.CATEGORY_OPENABLE);
            intent.setType(mime);
            intent.putExtra(Intent.EXTRA_TITLE, filename);
            startActivityForResult(call, intent, "saveAsResult");
        } catch (Exception e) {
            call.reject("Gagal membuka pemilih lokasi: " + e.getMessage());
        }
    }

    @ActivityCallback
    private void saveAsResult(PluginCall call, ActivityResult result) {
        if (call == null) return;
        JSObject ret = new JSObject();
        if (result == null || result.getResultCode() != Activity.RESULT_OK
                || result.getData() == null || result.getData().getData() == null) {
            ret.put("saved", false);      // pengguna membatalkan
            call.resolve(ret);
            return;
        }
        Uri dest = result.getData().getData();
        InputStream in = null;
        OutputStream out = null;
        try {
            Uri src = Uri.parse(call.getString("_src", ""));
            ContentResolver cr = getContext().getContentResolver();
            if ("file".equals(src.getScheme())) in = new FileInputStream(new File(src.getPath()));
            else in = cr.openInputStream(src);
            out = cr.openOutputStream(dest, "w");
            if (in == null || out == null) throw new Exception("Tidak dapat membaca/menulis file.");
            byte[] buf = new byte[16384];
            int n;
            while ((n = in.read(buf)) > 0) out.write(buf, 0, n);
            out.flush();
            ret.put("saved", true);
            ret.put("uri", dest.toString());
            call.resolve(ret);
        } catch (Exception e) {
            call.reject("Gagal menyimpan file: " + e.getMessage());
        } finally {
            try { if (in != null) in.close(); } catch (Exception ignore) {}
            try { if (out != null) out.close(); } catch (Exception ignore) {}
        }
    }

    // ------------------------------------------------------------------ util: tulis file sementara di cache aplikasi
    private File writeCache(String sub, String filename, byte[] data) throws Exception {
        File dir = new File(getContext().getCacheDir(), sub);
        if (!dir.exists() && !dir.mkdirs()) throw new Exception("Folder sementara tidak dapat dibuat.");
        File[] old = dir.listFiles();
        if (old != null) {
            long limit = System.currentTimeMillis() - 24L * 3600L * 1000L;
            for (File o : old) { if (o.lastModified() < limit) o.delete(); }
        }
        File f = new File(dir, filename);
        FileOutputStream fos = new FileOutputStream(f);
        try { fos.write(data); fos.flush(); } finally { fos.close(); }
        return f;
    }

    // ------------------------------------------------------------------ info aplikasi
    @PluginMethod
    public void appInfo(PluginCall call) {
        try {
            Context ctx = getContext();
            PackageInfo pi = ctx.getPackageManager().getPackageInfo(ctx.getPackageName(), 0);
            JSObject ret = new JSObject();
            ret.put("versionName", pi.versionName == null ? "" : pi.versionName);
            ret.put("packageName", ctx.getPackageName());
            ret.put("sdk", Build.VERSION.SDK_INT);
            call.resolve(ret);
        } catch (Exception e) {
            call.reject(e.getMessage());
        }
    }

    // ------------------------------------------------------------------ apakah Firebase terkonfigurasi (google-services.json ikut dibuild)?
    @PluginMethod
    public void pushAvailable(PluginCall call) {
        boolean available = false;
        try {
            Class<?> c = Class.forName("com.google.firebase.FirebaseApp");
            Object list = c.getMethod("getApps", Context.class).invoke(null, getContext());
            available = (list instanceof java.util.List) && !((java.util.List<?>) list).isEmpty();
        } catch (Throwable t) {
            available = false;
        }
        JSObject ret = new JSObject();
        ret.put("available", available);
        call.resolve(ret);
    }

    private static String sanitizeName(String n) {
        if (n == null || n.trim().isEmpty()) return "dokumen-rt";
        String s = n.replaceAll("[\\\\/:*?\"<>|]", "_").trim();
        return s.isEmpty() ? "dokumen-rt" : s;
    }
}
