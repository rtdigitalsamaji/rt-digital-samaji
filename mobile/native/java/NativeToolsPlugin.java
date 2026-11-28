package id.grahasamaji.rtdigital;

import android.content.ActivityNotFoundException;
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

import androidx.core.content.FileProvider;

import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;

import java.io.File;
import java.io.FileOutputStream;
import java.io.OutputStream;

/**
 * Plugin native RT Digital: cetak/simpan PDF, simpan & buka file, buka tautan eksternal
 * (WhatsApp, Drive, dll), info aplikasi, dan cek ketersediaan Firebase (push).
 */
@CapacitorPlugin(name = "NativeTools")
public class NativeToolsPlugin extends Plugin {

    private WebView printView; // referensi dijaga agar tidak di-garbage-collect saat dialog cetak terbuka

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
            ret.put("location", where);
            call.resolve(ret);
        } catch (Exception e) {
            call.reject("Gagal menyimpan file: " + e.getMessage());
        }
    }

    @PluginMethod
    public void openFile(PluginCall call) {
        String uri = call.getString("uri");
        String mime = call.getString("mime", "*/*");
        if (uri == null) { call.reject("Alamat file kosong."); return; }
        try {
            Intent view = new Intent(Intent.ACTION_VIEW);
            view.setDataAndType(Uri.parse(uri), mime);
            view.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_ACTIVITY_NEW_TASK);
            getContext().startActivity(view);
            call.resolve();
        } catch (ActivityNotFoundException e) {
            call.reject("Tidak ada aplikasi untuk membuka file ini. File sudah tersimpan di folder Download/RT Digital.");
        } catch (Exception e) {
            call.reject(e.getMessage());
        }
    }

    @PluginMethod
    public void shareFile(PluginCall call) {
        String uri = call.getString("uri");
        String mime = call.getString("mime", "*/*");
        if (uri == null) { call.reject("Alamat file kosong."); return; }
        try {
            Intent send = new Intent(Intent.ACTION_SEND);
            send.setType(mime);
            send.putExtra(Intent.EXTRA_STREAM, Uri.parse(uri));
            send.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
            Intent chooser = Intent.createChooser(send, "Bagikan file");
            chooser.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
            getContext().startActivity(chooser);
            call.resolve();
        } catch (Exception e) {
            call.reject("Gagal membagikan file: " + e.getMessage());
        }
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
