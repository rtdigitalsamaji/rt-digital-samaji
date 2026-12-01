package id.grahasamaji.rtdigital;

import android.graphics.Color;
import android.os.Bundle;
import android.view.Window;

import androidx.core.view.WindowInsetsControllerCompat;

import com.getcapacitor.BridgeActivity;

public class MainActivity extends BridgeActivity {
    @Override
    public void onCreate(Bundle savedInstanceState) {
        registerPlugin(NativeToolsPlugin.class);
        super.onCreate(savedInstanceState);

        // Status bar biru mengikuti header aplikasi; ikon status putih. Navigation bar tetap putih.
        Window w = getWindow();
        w.setStatusBarColor(Color.parseColor("#0d6efd"));
        w.setNavigationBarColor(Color.WHITE);
        WindowInsetsControllerCompat c = new WindowInsetsControllerCompat(w, w.getDecorView());
        c.setAppearanceLightStatusBars(false);
        c.setAppearanceLightNavigationBars(true);
    }
}
