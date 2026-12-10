package uz.docmaster.app;

import android.app.Notification;
import android.app.NotificationChannel;
import android.app.NotificationManager;
import android.app.PendingIntent;
import android.app.Service;
import android.content.Context;
import android.content.Intent;
import android.content.pm.ServiceInfo;
import android.content.BroadcastReceiver;
import android.content.IntentFilter;
import android.media.AudioAttributes;
import android.media.AudioFormat;
import android.media.AudioTrack;
import android.view.KeyEvent;
import androidx.core.content.ContextCompat;
import android.media.AudioFocusRequest;
import android.media.AudioManager;
import android.media.MediaMetadata;
import android.media.session.MediaSession;
import android.media.session.PlaybackState;
import android.os.Build;
import android.os.Bundle;
import android.os.Handler;
import android.os.IBinder;
import android.os.Looper;
import android.os.PowerManager;
import android.speech.tts.TextToSpeech;
import android.speech.tts.UtteranceProgressListener;
import android.speech.tts.Voice;

import java.util.ArrayList;
import java.util.List;
import java.util.Locale;

/**
 * Чтение вслух в фоне: работает при выключенном экране и в других приложениях.
 * Уведомление с кнопками (как у плеера), управление с наушников и экрана блокировки,
 * паузы между предложениями/абзацами, пауза при звонках.
 */
public class ReadAloudService extends Service {

    static final String CH = "read_aloud";
    static final int NID = 4101;
    static ReadAloudService inst;

    static class Item {
        String t, lang, voice, sub; float rate = 1f, pitch = 1f; int p; long pause; int chars;
    }

    private TextToSpeech tts;
    private boolean ready = false;
    private String engine = null;
    private final List<Item> items = new ArrayList<>();
    private final List<Long> cum = new ArrayList<>(); // знаков до элемента (для полосы прогресса)
    private int k = 0, gen = 0;
    private boolean playing = false, pausedByFocus = false, mix = false, moreAsked = false, finished = false;
    private String title = "", subtitle = "", author = "";
    // обложка книги для уведомления и экрана блокировки
    private static android.graphics.Bitmap art; private static String artKey = "";
    static void setArt(String key, String b64) {
        if (key == null) key = "";
        if (b64 != null && !b64.isEmpty()) {
            try { byte[] d = android.util.Base64.decode(b64, android.util.Base64.DEFAULT); art = android.graphics.BitmapFactory.decodeByteArray(d, 0, d.length); artKey = key; }
            catch (Exception e) { art = null; artKey = ""; }
        } else if (!key.equals(artKey)) { art = null; artKey = key; } // другая книга без обложки
    }
    private long baseChars = 0, totalChars = 0;
    private final Handler h = new Handler(Looper.getMainLooper());
    private MediaSession session;
    private AudioManager am;
    private AudioFocusRequest afr;
    private PowerManager.WakeLock wl;
    private Runnable sleepTask;
    private final Handler sleepH = new Handler(Looper.getMainLooper());
    private String curVoice = null, curLang = null; private float curRate = -1, curPitch = -1;

    // ---------- жизненный цикл ----------
    @Override public IBinder onBind(Intent i) { return null; }

    @Override
    public void onCreate() {
        super.onCreate();
        inst = this;
        am = (AudioManager) getSystemService(Context.AUDIO_SERVICE);
        PowerManager pm = (PowerManager) getSystemService(Context.POWER_SERVICE);
        wl = pm.newWakeLock(PowerManager.PARTIAL_WAKE_LOCK, "LoPro:read");
        wl.setReferenceCounted(false);
        if (Build.VERSION.SDK_INT >= 26) {
            NotificationChannel c = new NotificationChannel(CH, "Чтение вслух", NotificationManager.IMPORTANCE_LOW);
            c.setShowBadge(false);
            ((NotificationManager) getSystemService(NOTIFICATION_SERVICE)).createNotificationChannel(c);
        }
        session = new MediaSession(this, "LoProRead");
        session.setCallback(new MediaSession.Callback() {
            @Override public void onPlay() { resume(); }
            @Override public void onPause() { pause(); }
            @Override public void onSkipToNext() { nextPara(); }
            @Override public void onSkipToPrevious() { prevPara(); }
            @Override public void onStop() { stopAll(); }
            // кнопки гарнитуры и Bluetooth-наушников: один клик — пауза/продолжить, ⏭ ⏮ — абзац вперёд/назад
            @SuppressWarnings("deprecation")
            @Override public boolean onMediaButtonEvent(Intent i) {
                KeyEvent e = i == null ? null : i.getParcelableExtra(Intent.EXTRA_KEY_EVENT);
                if (e == null) return super.onMediaButtonEvent(i);
                if (e.getAction() != KeyEvent.ACTION_DOWN) return true;
                if (e.getRepeatCount() > 0) return true;
                switch (e.getKeyCode()) {
                    case KeyEvent.KEYCODE_HEADSETHOOK: case KeyEvent.KEYCODE_MEDIA_PLAY_PAUSE: if (playing) pause(); else resume(); return true;
                    case KeyEvent.KEYCODE_MEDIA_PLAY: resume(); return true;
                    case KeyEvent.KEYCODE_MEDIA_PAUSE: case KeyEvent.KEYCODE_MEDIA_STOP: pause(); return true;
                    case KeyEvent.KEYCODE_MEDIA_NEXT: case KeyEvent.KEYCODE_MEDIA_FAST_FORWARD: nextPara(); return true;
                    case KeyEvent.KEYCODE_MEDIA_PREVIOUS: case KeyEvent.KEYCODE_MEDIA_REWIND: prevPara(); return true;
                }
                return super.onMediaButtonEvent(i);
            }
        });
        session.setActive(true);
        // выдернули наушники / отключилась гарнитура — ставим на паузу
        ContextCompat.registerReceiver(this, noisy, new IntentFilter(AudioManager.ACTION_AUDIO_BECOMING_NOISY), ContextCompat.RECEIVER_NOT_EXPORTED);
    }

    @Override
    public int onStartCommand(Intent intent, int flags, int startId) {
        startFg();
        String a = intent != null ? intent.getAction() : null;
        if ("TOGGLE".equals(a)) { if (playing) pause(); else resume(); }
        else if ("NEXT".equals(a)) nextPara();
        else if ("PREV".equals(a)) prevPara();
        else if ("STOP".equals(a)) stopAll();
        return START_NOT_STICKY;
    }

    @Override
    public void onDestroy() {
        h.removeCallbacksAndMessages(null); sleepH.removeCallbacksAndMessages(null);
        if (tts != null) { try { tts.stop(); tts.shutdown(); } catch (Exception ignored) {} }
        abandonFocus();
        if (wl.isHeld()) wl.release();
        try { unregisterReceiver(noisy); } catch (Exception ignored) {}
        if (silent != null) { try { silent.stop(); } catch (Exception ignored) {} silent.release(); silent = null; }
        session.release();
        inst = null;
        super.onDestroy();
    }

    private void startFg() {
        Notification n = buildNotification();
        if (Build.VERSION.SDK_INT >= 29) startForeground(NID, n, ServiceInfo.FOREGROUND_SERVICE_TYPE_MEDIA_PLAYBACK);
        else startForeground(NID, n);
    }

    // ---------- команды из приложения ----------
    void setQueue(String eng, String ttl, String auth, List<Item> list, long base, long total, boolean mixAudio) {
        gen++; h.removeCallbacksAndMessages(null);
        title = ttl == null ? "" : ttl; author = auth == null ? "" : auth; baseChars = base; totalChars = total; mix = mixAudio;
        items.clear(); cum.clear(); k = 0; moreAsked = false; finished = false;
        add(list);
        String e = eng == null || eng.isEmpty() ? null : eng;
        if (tts == null || !(e == null ? engine == null : e.equals(engine))) initTts(e);
        playing = true; pausedByFocus = false;
        requestFocus();
        if (ready) speakCurrent();
        updateUi();
    }

    void add(List<Item> list) {
        long c = cum.isEmpty() ? 0 : cum.get(cum.size() - 1) + items.get(items.size() - 1).chars;
        for (Item it : list) { cum.add(c); items.add(it); c += it.chars; }
        moreAsked = false;
        if (playing && finished) { finished = false; speakCurrent(); }
    }

    void pause() {
        if (!playing) return;
        playing = false; gen++; h.removeCallbacksAndMessages(null);
        try { tts.stop(); } catch (Exception ignored) {}
        if (wl.isHeld()) wl.release();
        updateUi(); emitState();
    }

    void resume() {
        if (playing || items.isEmpty()) return;
        playing = true; pausedByFocus = false;
        requestFocus(); if (ready) speakCurrent();
        updateUi(); emitState();
    }

    void nextPara() {
        if (items.isEmpty()) return;
        int p = items.get(Math.min(k, items.size() - 1)).p; int j = k;
        while (j < items.size() && items.get(j).p == p) j++;
        if (j >= items.size()) { ReadAloudPlugin.emit("command", "next"); return; }
        jump(j);
    }

    void prevPara() {
        if (items.isEmpty()) return;
        int cur = Math.min(k, items.size() - 1); int p = items.get(cur).p; int j = cur;
        while (j > 0 && items.get(j - 1).p == p) j--;
        if (j == cur && j > 0) { int pp = items.get(j - 1).p; while (j > 0 && items.get(j - 1).p == pp) j--; }
        else if (j == cur) { ReadAloudPlugin.emit("command", "prev"); return; }
        jump(j);
    }

    void jump(int j) {
        gen++; h.removeCallbacksAndMessages(null); k = j; finished = false;
        try { tts.stop(); } catch (Exception ignored) {}
        if (!playing) { playing = true; requestFocus(); }
        if (ready) speakCurrent();
        updateUi(); emitState();
    }

    void stopAll() {
        playing = false; gen++;
        try { if (tts != null) tts.stop(); } catch (Exception ignored) {}
        abandonFocus();
        ReadAloudPlugin.emit("state", "stopped");
        stopForeground(true);
        stopSelf();
    }

    void setSleep(int minutes) {
        if (sleepTask != null) sleepH.removeCallbacks(sleepTask);
        sleepTask = null;
        if (minutes > 0) {
            sleepTask = () -> { pause(); ReadAloudPlugin.emit("command", "sleep"); };
            sleepH.postDelayed(sleepTask, minutes * 60000L);
        }
    }

    int index() { return k; }

    int count() { return items.size(); }
    boolean isPlaying() { return playing; }

    // ---------- синтез ----------
    private void initTts(String eng) {
        if (tts != null) { try { tts.stop(); tts.shutdown(); } catch (Exception ignored) {} }
        ready = false; engine = eng; curVoice = null; curLang = null; curRate = -1; curPitch = -1;
        tts = new TextToSpeech(getApplicationContext(), status -> h.post(() -> {
            ready = status == TextToSpeech.SUCCESS;
            if (!ready) { ReadAloudPlugin.emit("error", "Синтезатор речи не запустился"); return; }
            tts.setAudioAttributes(new AudioAttributes.Builder().setUsage(AudioAttributes.USAGE_MEDIA).setContentType(AudioAttributes.CONTENT_TYPE_SPEECH).build());
            if (playing) speakCurrent();
        }), eng);
        tts.setOnUtteranceProgressListener(new UtteranceProgressListener() {
            @Override public void onStart(String id) {}
            @Override public void onDone(String id) { h.post(() -> done(id)); }
            @Override public void onError(String id) { h.post(() -> done(id)); }
            @Override public void onError(String id, int code) { h.post(() -> done(id)); }
        });
    }

    private void done(String id) {
        int g, idx;
        try { String[] p = id.split("_"); g = Integer.parseInt(p[0]); idx = Integer.parseInt(p[1]); } catch (Exception e) { return; }
        if (g != gen || !playing || idx != k) return;
        long pause = items.get(k).pause;
        final int myGen = gen;
        h.postDelayed(() -> { if (myGen == gen && playing) { k++; speakCurrent(); } }, Math.max(0, pause));
    }

    private void speakCurrent() {
        if (!playing || !ready) return;
        if (!wl.isHeld()) wl.acquire(4 * 60 * 60 * 1000L);
        if (k >= items.size()) {
            finished = true;
            if (!moreAsked) { moreAsked = true; ReadAloudPlugin.emit("needMore", ""); }
            ReadAloudPlugin.emit("ended", "");
            return;
        }
        if (!moreAsked && items.size() - k < 120) { moreAsked = true; ReadAloudPlugin.emit("needMore", ""); }
        Item it = items.get(k);
        boolean voiceSet = false;
        if (it.voice != null && !it.voice.isEmpty()) {
            if (it.voice.equals(curVoice)) voiceSet = true;
            else try { for (Voice v : tts.getVoices()) if (v.getName().equals(it.voice)) { voiceSet = tts.setVoice(v) == TextToSpeech.SUCCESS; break; } } catch (Exception ignored) {}
            if (voiceSet) { curVoice = it.voice; curLang = null; }
        }
        if (!voiceSet && it.lang != null && !it.lang.equals(curLang)) { tts.setLanguage(Locale.forLanguageTag(it.lang)); curLang = it.lang; curVoice = null; }
        if (it.rate != curRate) { tts.setSpeechRate(it.rate); curRate = it.rate; }
        if (it.pitch != curPitch) { tts.setPitch(it.pitch); curPitch = it.pitch; }
        Bundle b = new Bundle();
        String uid = gen + "_" + k;
        b.putString(TextToSpeech.Engine.KEY_PARAM_UTTERANCE_ID, uid);
        tts.speak(it.t, TextToSpeech.QUEUE_FLUSH, b, uid);
        subtitle = it.sub != null && !it.sub.isEmpty() ? it.sub : (it.t.length() > 120 ? it.t.substring(0, 120) + "…" : it.t); // глава, а не читаемая строка
        ReadAloudPlugin.emit("progress", String.valueOf(k));
        updateUi();
    }

    // ---------- звук: пауза при звонке и других приложениях ----------
    private final AudioManager.OnAudioFocusChangeListener focusL = (f) -> h.post(() -> {
        if (f == AudioManager.AUDIOFOCUS_LOSS) { pausedByFocus = false; pause(); }
        else if (f == AudioManager.AUDIOFOCUS_LOSS_TRANSIENT) { if (playing) { pause(); pausedByFocus = true; } }
        else if (f == AudioManager.AUDIOFOCUS_GAIN) { if (pausedByFocus) { pausedByFocus = false; resume(); } }
    });

    private void requestFocus() {
        if (mix) return;
        if (Build.VERSION.SDK_INT >= 26) {
            afr = new AudioFocusRequest.Builder(AudioManager.AUDIOFOCUS_GAIN)
                .setAudioAttributes(new AudioAttributes.Builder().setUsage(AudioAttributes.USAGE_MEDIA).setContentType(AudioAttributes.CONTENT_TYPE_SPEECH).build())
                .setOnAudioFocusChangeListener(focusL, h).setWillPauseWhenDucked(false).build();
            am.requestAudioFocus(afr);
        } else am.requestAudioFocus(focusL, AudioManager.STREAM_MUSIC, AudioManager.AUDIOFOCUS_GAIN);
    }

    private void abandonFocus() {
        if (Build.VERSION.SDK_INT >= 26) { if (afr != null) am.abandonAudioFocusRequest(afr); }
        else am.abandonAudioFocus(focusL);
    }

    private final BroadcastReceiver noisy = new BroadcastReceiver() {
        @Override public void onReceive(Context c, Intent i) { if (playing) h.post(() -> pause()); }
    };

    // Голос TTS играет системный движок (другое приложение), поэтому Android не считает нас «играющим»
    // и не отдаёт нам кнопки гарнитуры. Тихая дорожка из нулей во время чтения решает это.
    private AudioTrack silent;
    private void silentSync() {
        try {
            if (playing) {
                if (silent == null) {
                    int sr = 8000, n = sr / 2;
                    silent = new AudioTrack.Builder()
                        .setAudioAttributes(new AudioAttributes.Builder().setUsage(AudioAttributes.USAGE_MEDIA).setContentType(AudioAttributes.CONTENT_TYPE_SPEECH).build())
                        .setAudioFormat(new AudioFormat.Builder().setEncoding(AudioFormat.ENCODING_PCM_16BIT).setSampleRate(sr).setChannelMask(AudioFormat.CHANNEL_OUT_MONO).build())
                        .setTransferMode(AudioTrack.MODE_STATIC).setBufferSizeInBytes(n * 2).build();
                    silent.write(new short[n], 0, n);
                    silent.setLoopPoints(0, n, -1);
                }
                if (silent.getPlayState() != AudioTrack.PLAYSTATE_PLAYING) silent.play();
            } else if (silent != null && silent.getPlayState() == AudioTrack.PLAYSTATE_PLAYING) silent.pause();
        } catch (Exception e) { silent = null; }
    }

    // ---------- уведомление и экран блокировки ----------
    static float cps = 14.5f; // символов в секунду при скорости 1.0 — замеряет приложение
    private long msPerChar() { float r = items.isEmpty() ? 1f : Math.max(0.3f, items.get(Math.min(k, items.size() - 1)).rate); return (long) (1000f / (Math.max(4f, cps) * r)); }

    private void updateUi() {
        silentSync();
        long pos = (baseChars + (k < cum.size() ? cum.get(k) : (cum.isEmpty() ? 0 : cum.get(cum.size() - 1)))) * msPerChar();
        long dur = Math.max(pos, totalChars * msPerChar());
        MediaMetadata.Builder mb = new MediaMetadata.Builder()
            .putString(MediaMetadata.METADATA_KEY_TITLE, title)
            .putString(MediaMetadata.METADATA_KEY_ARTIST, author.isEmpty() ? subtitle : author)
            .putString(MediaMetadata.METADATA_KEY_ALBUM, author.isEmpty() ? "Lo Pro Документ" : subtitle)
            .putLong(MediaMetadata.METADATA_KEY_DURATION, dur);
        if (art != null) mb.putBitmap(MediaMetadata.METADATA_KEY_ALBUM_ART, art).putBitmap(MediaMetadata.METADATA_KEY_ART, art).putBitmap(MediaMetadata.METADATA_KEY_DISPLAY_ICON, art);
        session.setMetadata(mb.build());
        session.setPlaybackState(new PlaybackState.Builder()
            .setActions(PlaybackState.ACTION_PLAY | PlaybackState.ACTION_PAUSE | PlaybackState.ACTION_PLAY_PAUSE | PlaybackState.ACTION_SKIP_TO_NEXT | PlaybackState.ACTION_SKIP_TO_PREVIOUS | PlaybackState.ACTION_STOP)
            .setState(playing ? PlaybackState.STATE_PLAYING : PlaybackState.STATE_PAUSED, pos, playing ? 1f : 0f).build());
        ((NotificationManager) getSystemService(NOTIFICATION_SERVICE)).notify(NID, buildNotification());
    }

    private PendingIntent act(String a, int code) {
        Intent i = new Intent(this, ReadAloudService.class).setAction(a);
        return PendingIntent.getService(this, code, i, PendingIntent.FLAG_UPDATE_CURRENT | PendingIntent.FLAG_IMMUTABLE);
    }

    @SuppressWarnings("deprecation")
    private Notification buildNotification() {
        Intent open = new Intent(this, MainActivity.class).addFlags(Intent.FLAG_ACTIVITY_SINGLE_TOP);
        PendingIntent pi = PendingIntent.getActivity(this, 0, open, PendingIntent.FLAG_UPDATE_CURRENT | PendingIntent.FLAG_IMMUTABLE);
        Notification.Builder b = Build.VERSION.SDK_INT >= 26 ? new Notification.Builder(this, CH) : new Notification.Builder(this);
        b.setSmallIcon(R.drawable.ic_stat_read)
            .setContentTitle(title.isEmpty() ? "Чтение вслух" : title)
            .setContentText(author.isEmpty() ? subtitle : author)
            .setSubText(author.isEmpty() ? null : subtitle)
            .setContentIntent(pi)
            .setOngoing(playing)
            .setShowWhen(false)
            .setVisibility(Notification.VISIBILITY_PUBLIC)
            .setDeleteIntent(act("STOP", 9))
            .addAction(new Notification.Action.Builder(android.R.drawable.ic_menu_close_clear_cancel, "Закрыть", act("STOP", 1)).build())
            .addAction(new Notification.Action.Builder(android.R.drawable.ic_media_previous, "Назад", act("PREV", 2)).build())
            .addAction(new Notification.Action.Builder(playing ? android.R.drawable.ic_media_pause : android.R.drawable.ic_media_play, playing ? "Пауза" : "Читать", act("TOGGLE", 3)).build())
            .addAction(new Notification.Action.Builder(android.R.drawable.ic_media_next, "Вперёд", act("NEXT", 4)).build())
            .setLargeIcon(art)
            .setStyle(new Notification.MediaStyle().setMediaSession(session.getSessionToken()).setShowActionsInCompactView(1, 2, 3));
        return b.build();
    }

    private void emitState() { ReadAloudPlugin.emit("state", playing ? "playing" : "paused"); }
}
