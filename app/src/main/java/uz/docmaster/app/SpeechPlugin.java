package uz.docmaster.app;

import android.content.Intent;
import android.os.Bundle;
import android.speech.tts.TextToSpeech;
import android.speech.tts.UtteranceProgressListener;
import android.speech.tts.Voice;
import com.getcapacitor.JSArray;
import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;

/**
 * Чтение вслух через любой синтезатор речи, установленный на телефоне
 * (Google TTS, Samsung TTS, RHVoice, Acapela и др.): выбор синтезатора, языка и голоса.
 */
@CapacitorPlugin(name = "Speech")
public class SpeechPlugin extends Plugin {

    private TextToSpeech tts;
    private String engine = null;
    private boolean ready = false;
    private boolean initializing = false;
    private final List<PluginCall> waiting = new ArrayList<>();
    private final Map<String, PluginCall> calls = new HashMap<>();
    private static final Locale RU = new Locale("ru");

    private void start(String eng) {
        if (tts != null) {
            try { tts.stop(); tts.shutdown(); } catch (Exception ignored) {}
        }
        finishAll(true);
        ready = false;
        initializing = true;
        engine = (eng == null || eng.isEmpty()) ? null : eng;
        tts = new TextToSpeech(getContext(), status -> {
            initializing = false;
            ready = status == TextToSpeech.SUCCESS;
            List<PluginCall> list = new ArrayList<>(waiting);
            waiting.clear();
            for (PluginCall c : list) {
                if (ready) c.resolve(info()); else c.reject("Синтезатор речи не запустился");
            }
        }, engine);
        tts.setOnUtteranceProgressListener(new UtteranceProgressListener() {
            @Override public void onStart(String id) {}
            @Override public void onDone(String id) { done(id, false, null); }
            @Override public void onError(String id) { done(id, false, "Ошибка синтезатора речи"); }
            @Override public void onError(String id, int code) { done(id, false, "Ошибка синтезатора речи (" + code + ")"); }
            @Override public void onStop(String id, boolean interrupted) { done(id, true, null); }
            @Override public void onRangeStart(String id, int start, int end, int frame) {
                JSObject r = new JSObject();
                r.put("id", id); r.put("start", start); r.put("end", end);
                notifyListeners("range", r);
            }
        });
    }

    private void done(String id, boolean stopped, String err) {
        PluginCall c;
        synchronized (calls) { c = calls.remove(id); }
        if (c == null) return;
        if (err != null) { c.reject(err); return; }
        JSObject r = new JSObject(); r.put("stopped", stopped); c.resolve(r);
    }

    private void finishAll(boolean stopped) {
        List<PluginCall> list;
        synchronized (calls) { list = new ArrayList<>(calls.values()); calls.clear(); }
        for (PluginCall c : list) { JSObject r = new JSObject(); r.put("stopped", stopped); c.resolve(r); }
    }

    private JSObject info() {
        JSObject r = new JSObject();
        String cur = engine;
        try { if (cur == null) cur = tts.getDefaultEngine(); } catch (Exception ignored) {}
        r.put("engine", cur);
        JSArray arr = new JSArray();
        try {
            for (TextToSpeech.EngineInfo e : tts.getEngines()) {
                JSObject o = new JSObject(); o.put("name", e.name); o.put("label", e.label); arr.put(o);
            }
        } catch (Exception ignored) {}
        r.put("engines", arr);
        return r;
    }

    private void whenReady(PluginCall call, Runnable r) {
        if (tts == null) start(null);
        if (ready) { r.run(); return; }
        if (!initializing) { call.reject("Синтезатор речи недоступен"); return; }
        PluginCall holder = call;
        // ждём инициализации, затем выполняем
        new Thread(() -> {
            for (int i = 0; i < 100 && initializing; i++) { try { Thread.sleep(100); } catch (InterruptedException ignored) {} }
            getActivity().runOnUiThread(() -> { if (ready) r.run(); else holder.reject("Синтезатор речи недоступен"); });
        }).start();
    }

    /** Запуск (или смена) синтезатора: {engine?} → {engine, engines[]} */
    @PluginMethod
    public void init(PluginCall call) {
        String eng = call.getString("engine", "");
        boolean change = tts == null || !(eng.isEmpty() ? engine == null : eng.equals(engine));
        if (change) { waiting.add(call); start(eng); return; }
        if (ready) call.resolve(info()); else waiting.add(call);
    }

    /** Список голосов текущего синтезатора */
    @PluginMethod
    public void getVoices(PluginCall call) {
        whenReady(call, () -> {
            JSArray arr = new JSArray();
            try {
                for (Voice v : tts.getVoices()) {
                    Locale l = v.getLocale();
                    JSObject o = new JSObject();
                    o.put("name", v.getName());
                    o.put("lang", l.toLanguageTag());
                    o.put("language", l.getLanguage());
                    o.put("label", l.getDisplayName(RU));
                    o.put("network", v.isNetworkConnectionRequired());
                    o.put("quality", v.getQuality());
                    o.put("notInstalled", v.getFeatures() != null && v.getFeatures().contains(TextToSpeech.Engine.KEY_FEATURE_NOT_INSTALLED));
                    arr.put(o);
                }
            } catch (Exception ignored) {}
            JSObject r = new JSObject(); r.put("voices", arr);
            String def = null;
            try { Voice dv = tts.getDefaultVoice(); if (dv != null) def = dv.getName(); } catch (Exception ignored) {}
            r.put("defaultVoice", def);
            call.resolve(r);
        });
    }

    /** Произнести текст; ответ приходит, когда фраза дочитана (или {stopped:true}) */
    @PluginMethod
    public void speak(PluginCall call) {
        whenReady(call, () -> {
            String text = call.getString("text", "");
            String lang = call.getString("lang", "");
            String voice = call.getString("voice", "");
            float rate = call.getFloat("rate", 1f);
            float pitch = call.getFloat("pitch", 1f);
            String id = call.getString("id", String.valueOf(System.nanoTime()));
            boolean voiceSet = false;
            if (!voice.isEmpty()) {
                try {
                    for (Voice v : tts.getVoices()) {
                        if (v.getName().equals(voice)) { voiceSet = tts.setVoice(v) == TextToSpeech.SUCCESS; break; }
                    }
                } catch (Exception ignored) {}
            }
            if (!voiceSet && !lang.isEmpty()) {
                int res = tts.setLanguage(Locale.forLanguageTag(lang));
                if (res == TextToSpeech.LANG_MISSING_DATA || res == TextToSpeech.LANG_NOT_SUPPORTED) {
                    call.reject("NO_LANG:" + lang);
                    return;
                }
            }
            tts.setSpeechRate(rate);
            tts.setPitch(pitch);
            Bundle p = new Bundle();
            p.putString(TextToSpeech.Engine.KEY_PARAM_UTTERANCE_ID, id);
            synchronized (calls) { calls.put(id, call); }
            int r = tts.speak(text, TextToSpeech.QUEUE_FLUSH, p, id);
            if (r != TextToSpeech.SUCCESS) { synchronized (calls) { calls.remove(id); } call.reject("Не удалось начать чтение"); }
        });
    }

    @PluginMethod
    public void stop(PluginCall call) {
        try { if (tts != null) tts.stop(); } catch (Exception ignored) {}
        finishAll(true);
        call.resolve();
    }

    /** «Добавить язык/голос» — окно установки голосов выбранного синтезатора */
    @PluginMethod
    public void openInstall(PluginCall call) {
        try {
            Intent i = new Intent(TextToSpeech.Engine.ACTION_INSTALL_TTS_DATA);
            String eng = engine;
            if (eng == null && tts != null) eng = tts.getDefaultEngine();
            if (eng != null) i.setPackage(eng);
            i.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
            getContext().startActivity(i);
            call.resolve();
        } catch (Exception e) {
            openSystem(call);
        }
    }

    /** Системные настройки синтеза речи Android */
    @PluginMethod
    public void openSettings(PluginCall call) { openSystem(call); }

    private void openSystem(PluginCall call) {
        try {
            Intent i = new Intent("com.android.settings.TTS_SETTINGS");
            i.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
            getContext().startActivity(i);
            call.resolve();
        } catch (Exception e) {
            try {
                Intent i = new Intent(android.provider.Settings.ACTION_SETTINGS);
                i.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
                getContext().startActivity(i);
                call.resolve();
            } catch (Exception e2) { call.reject("Не удалось открыть настройки"); }
        }
    }

    @Override
    protected void handleOnDestroy() {
        if (tts != null) { try { tts.stop(); tts.shutdown(); } catch (Exception ignored) {} }
    }
}
