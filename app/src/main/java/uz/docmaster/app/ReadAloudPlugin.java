package uz.docmaster.app;

import android.Manifest;
import android.content.Intent;
import android.content.pm.PackageManager;
import android.os.Build;
import android.os.Handler;
import android.os.Looper;

import androidx.core.app.ActivityCompat;
import androidx.core.content.ContextCompat;

import com.getcapacitor.JSArray;
import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;

import org.json.JSONObject;

import java.util.ArrayList;
import java.util.List;

/** Мост между интерфейсом и фоновым чтением вслух (ReadAloudService). */
@CapacitorPlugin(name = "ReadAloud")
public class ReadAloudPlugin extends Plugin {

    private static ReadAloudPlugin instance;
    private final Handler h = new Handler(Looper.getMainLooper());

    @Override public void load() { instance = this; }

    static void emit(String event, String value) {
        ReadAloudPlugin p = instance; if (p == null) return;
        JSObject o = new JSObject(); o.put("value", value);
        p.notifyListeners(event, o);
    }

    private static List<ReadAloudService.Item> parse(JSArray arr) {
        List<ReadAloudService.Item> out = new ArrayList<>();
        if (arr == null) return out;
        for (int i = 0; i < arr.length(); i++) {
            JSONObject o = arr.optJSONObject(i); if (o == null) continue;
            ReadAloudService.Item it = new ReadAloudService.Item();
            it.t = o.optString("t", ""); it.lang = o.optString("lang", ""); it.voice = o.optString("voice", "");
            it.rate = (float) o.optDouble("rate", 1); it.pitch = (float) o.optDouble("pitch", 1);
            it.p = o.optInt("p", 0); it.pause = o.optLong("pause", 0); it.chars = o.optInt("c", it.t.length()); it.sub = o.optString("sub", "");
            out.add(it);
        }
        return out;
    }

    private void withService(Runnable r) {
        if (ReadAloudService.inst != null) { r.run(); return; }
        Intent i = new Intent(getContext(), ReadAloudService.class);
        ContextCompat.startForegroundService(getContext(), i);
        waitFor(r, 0);
    }

    private void waitFor(Runnable r, int n) {
        if (ReadAloudService.inst != null) { r.run(); return; }
        if (n > 60) return;
        h.postDelayed(() -> waitFor(r, n + 1), 50);
    }

    /** Начать чтение: список фраз с паузами и голосами. */
    @PluginMethod
    public void start(PluginCall call) {
        if (Build.VERSION.SDK_INT >= 33 && getActivity() != null
            && ContextCompat.checkSelfPermission(getContext(), Manifest.permission.POST_NOTIFICATIONS) != PackageManager.PERMISSION_GRANTED) {
            ActivityCompat.requestPermissions(getActivity(), new String[]{Manifest.permission.POST_NOTIFICATIONS}, 7301);
        }
        final List<ReadAloudService.Item> list = parse(call.getArray("items"));
        final String eng = call.getString("engine", "");
        final String title = call.getString("title", "");
        final String author = call.getString("author", "");
        final String artKey = call.getString("artKey", "");
        final String art = call.getString("art", "");
        final long base = call.getLong("base", 0L), total = call.getLong("total", 0L);
        final boolean mix = Boolean.TRUE.equals(call.getBoolean("mix", false));
        final int sleep = call.getInt("sleep", 0);
        h.post(() -> withService(() -> {
            ReadAloudService.setArt(artKey, art);
            Double cv = call.getDouble("cps", 14.5); ReadAloudService.cps = cv == null ? 14.5f : cv.floatValue();
            ReadAloudService.inst.setQueue(eng, title, author, list, base, total, mix);
            ReadAloudService.inst.setSleep(sleep);
            call.resolve();
        }));
    }

    @PluginMethod
    public void append(PluginCall call) {
        final List<ReadAloudService.Item> list = parse(call.getArray("items"));
        h.post(() -> { if (ReadAloudService.inst != null) ReadAloudService.inst.add(list); call.resolve(); });
    }

    @PluginMethod public void pause(PluginCall call) { h.post(() -> { if (ReadAloudService.inst != null) ReadAloudService.inst.pause(); call.resolve(); }); }
    @PluginMethod public void resume(PluginCall call) { h.post(() -> { if (ReadAloudService.inst != null) ReadAloudService.inst.resume(); call.resolve(); }); }
    @PluginMethod public void stop(PluginCall call) { h.post(() -> { if (ReadAloudService.inst != null) ReadAloudService.inst.stopAll(); call.resolve(); }); }
    @PluginMethod public void setSleep(PluginCall call) { final int m = call.getInt("min", 0); h.post(() -> { if (ReadAloudService.inst != null) ReadAloudService.inst.setSleep(m); call.resolve(); }); }

    /** Где сейчас чтение (после возврата в приложение). */
    @PluginMethod
    public void status(PluginCall call) {
        JSObject r = new JSObject();
        ReadAloudService s = ReadAloudService.inst;
        r.put("active", s != null); r.put("playing", s != null && s.isPlaying()); r.put("k", s != null ? s.index() : 0); r.put("n", s != null ? s.count() : 0);
        call.resolve(r);
    }
}
