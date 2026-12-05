package id.grahasamaji.rtdigital;

import android.graphics.Color;
import android.os.Bundle;
import android.os.Handler;
import android.os.Looper;
import android.view.ViewGroup;
import android.view.Window;
import android.widget.FrameLayout;
import android.widget.ImageView;

import androidx.core.view.WindowInsetsControllerCompat;

import com.getcapacitor.BridgeActivity;

public class MainActivity extends BridgeActivity {
    // Splash layar penuh (gambar Graha Samaji). Tampil minimal SPLASH_MIN_MS, hilang saat halaman web siap
    // (dipanggil dari JS lewat NativeTools.hideSplash) atau paling lama SPLASH_MAX_MS.
    private static final long SPLASH_MIN_MS = 1800;
    private static final long SPLASH_MAX_MS = 7000;

    private final Handler handler = new Handler(Looper.getMainLooper());
    private ImageView splashOverlay;
    private long splashShownAt = 0;
    private boolean splashHiding = false;

    @Override
    public void onCreate(Bundle savedInstanceState) {
        registerPlugin(NativeToolsPlugin.class);
        super.onCreate(savedInstanceState);

        Window w = getWindow();
        applySystemBars(w, true);
        showSplashOverlay();
    }

    // Selama splash: status bar & navigation bar hijau gelap (menyatu dengan gambar). Setelah itu: status bar biru, navigasi putih.
    private void applySystemBars(Window w, boolean splash) {
        if (splash) {
            w.setStatusBarColor(Color.parseColor("#026E31"));
            w.setNavigationBarColor(Color.parseColor("#016A12"));
        } else {
            // Status bar biru mengikuti header aplikasi; ikon status putih. Navigation bar tetap putih.
            w.setStatusBarColor(Color.parseColor("#0d6efd"));
            w.setNavigationBarColor(Color.WHITE);
        }
        WindowInsetsControllerCompat c = new WindowInsetsControllerCompat(w, w.getDecorView());
        c.setAppearanceLightStatusBars(false);
        c.setAppearanceLightNavigationBars(!splash);
    }

    private void showSplashOverlay() {
        try {
            ViewGroup content = findViewById(android.R.id.content);
            if (content == null) return;
            ImageView iv = new ImageView(this);
            iv.setImageResource(getResources().getIdentifier("rt_splash_full", "drawable", getPackageName()));
            iv.setScaleType(ImageView.ScaleType.CENTER_CROP);
            iv.setBackgroundColor(Color.parseColor("#E9F6E3"));
            iv.setClickable(true); // cegah sentuhan menembus ke WebView selama splash
            content.addView(iv, new FrameLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.MATCH_PARENT));
            splashOverlay = iv;
            splashShownAt = System.currentTimeMillis();
            handler.postDelayed(new Runnable() { @Override public void run() { removeSplashOverlay(); } }, SPLASH_MAX_MS);
        } catch (Throwable t) {
            splashOverlay = null; // jika gagal, aplikasi tetap berjalan tanpa overlay
            applySystemBars(getWindow(), false);
        }
    }

    /** Dipanggil dari NativeToolsPlugin.hideSplash (JS) ketika halaman sudah termuat. */
    public void hideSplashOverlay() {
        handler.post(new Runnable() {
            @Override public void run() {
                if (splashOverlay == null || splashHiding) return;
                long wait = SPLASH_MIN_MS - (System.currentTimeMillis() - splashShownAt);
                if (wait <= 0) removeSplashOverlay();
                else handler.postDelayed(new Runnable() { @Override public void run() { removeSplashOverlay(); } }, wait);
            }
        });
    }

    private void removeSplashOverlay() {
        final ImageView iv = splashOverlay;
        if (iv == null || splashHiding) return;
        splashHiding = true;
        applySystemBars(getWindow(), false);
        iv.animate().alpha(0f).setDuration(350).withEndAction(new Runnable() {
            @Override public void run() {
                try { ViewGroup p = (ViewGroup) iv.getParent(); if (p != null) p.removeView(iv); } catch (Throwable ignored) {}
                splashOverlay = null;
            }
        }).start();
    }
}
