package uz.docmaster.app;

import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.ColorFilter;
import android.graphics.Paint;
import android.graphics.PixelFormat;
import android.graphics.Rect;
import android.graphics.drawable.Drawable;
import android.os.Build;
import android.view.View;
import android.view.ViewParent;
import android.view.Window;

import androidx.core.view.WindowCompat;
import androidx.core.view.WindowInsetsControllerCompat;

import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;

/**
 * Цвет верхней (статус) и нижней (навигация) системных полос — под тему программы.
 * На Android 15+ полосы прозрачные, поэтому красим фон окна под ними:
 * верхнюю половину — цветом шапки, нижнюю — цветом нижней панели.
 */
@CapacitorPlugin(name = "SystemBars")
public class SystemBarsPlugin extends Plugin {

    private static class TwoColor extends Drawable {
        final Paint top = new Paint(), bottom = new Paint();
        TwoColor(int t, int b) { top.setColor(t); bottom.setColor(b); }
        @Override public void draw(Canvas c) {
            Rect r = getBounds(); int mid = r.top + r.height() / 2;
            c.drawRect(r.left, r.top, r.right, mid, top);
            c.drawRect(r.left, mid, r.right, r.bottom, bottom);
        }
        @Override public void setAlpha(int a) { }
        @Override public void setColorFilter(ColorFilter f) { }
        @Override public int getOpacity() { return PixelFormat.OPAQUE; }
    }

    @SuppressWarnings("deprecation")
    @PluginMethod
    public void set(PluginCall call) {
        final int t, b;
        try {
            t = Color.parseColor(call.getString("top", "#1f4fd1"));
            b = Color.parseColor(call.getString("bottom", "#ffffff"));
        } catch (Exception e) { call.reject("bad color"); return; }
        final boolean lightTop = call.getBoolean("lightTop", false);
        final boolean lightBottom = call.getBoolean("lightBottom", true);
        getActivity().runOnUiThread(() -> {
            try {
                Window w = getActivity().getWindow();
                View decor = w.getDecorView();
                decor.setBackground(new TwoColor(t, b));
                View web = getBridge() != null ? getBridge().getWebView() : null;
                if (web != null) {
                    ViewParent p = web.getParent();
                    if (p instanceof View) ((View) p).setBackground(new TwoColor(t, b));
                }
                if (Build.VERSION.SDK_INT < 35) {
                    w.setStatusBarColor(t);
                    w.setNavigationBarColor(b);
                }
                WindowInsetsControllerCompat ic = WindowCompat.getInsetsController(w, decor);
                ic.setAppearanceLightStatusBars(lightTop);
                ic.setAppearanceLightNavigationBars(lightBottom);
                call.resolve();
            } catch (Exception e) {
                call.reject(String.valueOf(e.getMessage()));
            }
        });
    }
}
