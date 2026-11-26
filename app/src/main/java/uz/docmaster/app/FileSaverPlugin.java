package uz.docmaster.app;

import android.app.Activity;
import android.content.ContentResolver;
import android.content.Intent;
import android.net.Uri;
import android.provider.DocumentsContract;

import androidx.activity.result.ActivityResult;

import com.getcapacitor.JSArray;
import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.ActivityCallback;
import com.getcapacitor.annotation.CapacitorPlugin;

import org.json.JSONObject;

import java.io.File;
import java.io.FileInputStream;
import java.io.InputStream;
import java.io.OutputStream;

/** «Сохранить в…»: пользователь сам выбирает место через системный диалог Android. */
@CapacitorPlugin(name = "FileSaver")
public class FileSaverPlugin extends Plugin {

    /** Один файл: системный диалог «Сохранить как». */
    @PluginMethod
    public void saveAs(PluginCall call) {
        String name = call.getString("name", "Документ");
        String mime = call.getString("mime", "application/octet-stream");
        Intent i = new Intent(Intent.ACTION_CREATE_DOCUMENT);
        i.addCategory(Intent.CATEGORY_OPENABLE);
        i.setType(mime);
        i.putExtra(Intent.EXTRA_TITLE, name);
        startActivityForResult(call, i, "onSaveAs");
    }

    @ActivityCallback
    private void onSaveAs(PluginCall call, ActivityResult result) {
        if (call == null) return;
        if (result.getResultCode() != Activity.RESULT_OK || result.getData() == null || result.getData().getData() == null) {
            JSObject r = new JSObject();
            r.put("cancelled", true);
            call.resolve(r);
            return;
        }
        final Uri target = result.getData().getData();
        final String path = call.getString("path");
        new Thread(() -> {
            try {
                copy(new File(path), target);
                JSObject r = new JSObject();
                r.put("saved", 1);
                call.resolve(r);
            } catch (Exception e) {
                call.reject("Не удалось сохранить: " + e.getMessage());
            }
        }).start();
    }

    /** Несколько файлов: пользователь выбирает папку, все файлы сохраняются в неё. */
    @PluginMethod
    public void saveToFolder(PluginCall call) {
        Intent i = new Intent(Intent.ACTION_OPEN_DOCUMENT_TREE);
        startActivityForResult(call, i, "onFolder");
    }

    @ActivityCallback
    private void onFolder(PluginCall call, ActivityResult result) {
        if (call == null) return;
        if (result.getResultCode() != Activity.RESULT_OK || result.getData() == null || result.getData().getData() == null) {
            JSObject r = new JSObject();
            r.put("cancelled", true);
            call.resolve(r);
            return;
        }
        final Uri tree = result.getData().getData();
        final JSArray files = call.getArray("files", new JSArray());
        new Thread(() -> {
            try {
                ContentResolver cr = getContext().getContentResolver();
                Uri dir = DocumentsContract.buildDocumentUriUsingTree(tree, DocumentsContract.getTreeDocumentId(tree));
                int saved = 0;
                for (int k = 0; k < files.length(); k++) {
                    JSONObject f = files.getJSONObject(k);
                    Uri out = DocumentsContract.createDocument(cr, dir, f.optString("mime", "application/octet-stream"), f.optString("name", "file"));
                    if (out == null) continue;
                    copy(new File(f.getString("path")), out);
                    saved++;
                }
                JSObject r = new JSObject();
                r.put("saved", saved);
                call.resolve(r);
            } catch (Exception e) {
                call.reject("Не удалось сохранить: " + e.getMessage());
            }
        }).start();
    }

    private void copy(File src, Uri target) throws Exception {
        try (InputStream in = new FileInputStream(src);
             OutputStream os = getContext().getContentResolver().openOutputStream(target, "w")) {
            if (os == null) throw new Exception("нет доступа к выбранному месту");
            byte[] buf = new byte[65536];
            int n;
            while ((n = in.read(buf)) > 0) os.write(buf, 0, n);
        }
    }
}
