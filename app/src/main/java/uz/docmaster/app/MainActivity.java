package uz.docmaster.app;

import android.content.Intent;
import android.database.Cursor;
import android.net.Uri;
import android.os.Bundle;
import android.provider.OpenableColumns;
import android.webkit.MimeTypeMap;

import com.getcapacitor.BridgeActivity;
import com.getcapacitor.JSObject;

import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;

/**
 * Принимает файлы из других приложений («Открыть с помощью», «Поделиться»),
 * копирует их во временную папку и передаёт в интерфейс через IncomingFilePlugin.
 */
public class MainActivity extends BridgeActivity {

    @Override
    public void onCreate(Bundle savedInstanceState) {
        registerPlugin(IncomingFilePlugin.class);
        registerPlugin(FileSaverPlugin.class);
        registerPlugin(SpeechPlugin.class);
        registerPlugin(ReadAloudPlugin.class);
        registerPlugin(FileBrowserPlugin.class);
        registerPlugin(SystemBarsPlugin.class);
        super.onCreate(savedInstanceState);
        handleIncoming(getIntent()); // открыли программу сразу с файлом
    }

    @Override
    protected void onNewIntent(Intent intent) {
        super.onNewIntent(intent);
        handleIncoming(intent);
    }

    @SuppressWarnings("deprecation")
    private void handleIncoming(Intent intent) {
        if (intent == null) return;
        String action = intent.getAction();
        Uri uri = null;
        if (Intent.ACTION_VIEW.equals(action)) {
            uri = intent.getData();
        } else if (Intent.ACTION_SEND.equals(action)) {
            Object extra = intent.getParcelableExtra(Intent.EXTRA_STREAM);
            if (extra instanceof Uri) uri = (Uri) extra;
        }
        if (uri == null) return;

        // чтобы при повороте экрана файл не открывался повторно
        intent.setAction(Intent.ACTION_MAIN);
        intent.setData(null);

        final Uri src = uri;
        String type = intent.getType();
        if (type == null) {
            try { type = getContentResolver().getType(src); } catch (Exception ignored) { }
        }
        final String mime = type;

        new Thread(() -> {
            JSObject result = new JSObject();
            try {
                String name = displayName(src, mime);
                File dir = new File(getCacheDir(), "incoming");
                if (dir.exists()) {
                    File[] old = dir.listFiles();
                    if (old != null) for (File f : old) f.delete();
                } else {
                    dir.mkdirs();
                }
                File out = new File(dir, name);
                try (InputStream in = getContentResolver().openInputStream(src);
                     OutputStream os = new FileOutputStream(out)) {
                    if (in == null) throw new Exception("Не удалось прочитать файл");
                    byte[] buf = new byte[65536];
                    int n;
                    while ((n = in.read(buf)) > 0) os.write(buf, 0, n);
                }
                result.put("path", out.getAbsolutePath());
                result.put("name", name);
                result.put("uri", src.toString());
            } catch (Exception e) {
                result.put("error", String.valueOf(e.getMessage()));
            }
            IncomingFilePlugin.deliver(result);
        }).start();
    }

    private String displayName(Uri uri, String mime) {
        String name = null;
        if ("content".equals(uri.getScheme())) {
            try (Cursor c = getContentResolver().query(uri, new String[]{OpenableColumns.DISPLAY_NAME}, null, null, null)) {
                if (c != null && c.moveToFirst()) {
                    int i = c.getColumnIndex(OpenableColumns.DISPLAY_NAME);
                    if (i >= 0) name = c.getString(i);
                }
            } catch (Exception ignored) { }
        }
        if (name == null || name.isEmpty()) name = uri.getLastPathSegment();
        if (name == null || name.isEmpty()) name = "Документ";
        name = name.replaceAll("[\\\\/:*?\"<>|]", "_");
        if (!name.contains(".") && mime != null) {
            String ext = MimeTypeMap.getSingleton().getExtensionFromMimeType(mime);
            if (ext == null) {
                if (mime.contains("fictionbook")) ext = "fb2";
                else if (mime.contains("epub")) ext = "epub";
                else if (mime.contains("rar")) ext = "rar";
                else if (mime.contains("zip")) ext = "zip";
            }
            if (ext != null) name = name + "." + ext;
        }
        return name;
    }
}
