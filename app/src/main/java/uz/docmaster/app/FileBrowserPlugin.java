package uz.docmaster.app;

import android.Manifest;
import android.content.Intent;
import android.content.pm.PackageManager;
import android.database.Cursor;
import android.net.Uri;
import android.os.Build;
import android.os.Environment;
import android.provider.DocumentsContract;
import android.provider.MediaStore;
import android.provider.Settings;

import androidx.activity.result.ActivityResult;
import androidx.core.app.ActivityCompat;
import androidx.core.content.ContextCompat;

import com.getcapacitor.JSArray;
import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.ActivityCallback;
import com.getcapacitor.annotation.CapacitorPlugin;

import java.io.File;

/**
 * Встроенный проводник (как в @Voice): показывает папки телефона и открывает файлы прямо из них,
 * чтобы «📂» сразу открывал папку текущего файла. Нужен доступ «ко всем файлам».
 */
@CapacitorPlugin(name = "FileBrowser")
public class FileBrowserPlugin extends Plugin {

    private boolean granted() {
        if (Build.VERSION.SDK_INT >= 30) return Environment.isExternalStorageManager();
        return ContextCompat.checkSelfPermission(getContext(), Manifest.permission.READ_EXTERNAL_STORAGE) == PackageManager.PERMISSION_GRANTED;
    }

    @PluginMethod
    public void hasAccess(PluginCall call) {
        JSObject r = new JSObject();
        r.put("granted", granted());
        r.put("root", Environment.getExternalStorageDirectory().getAbsolutePath());
        call.resolve(r);
    }

    /** Открывает системный экран «Доступ ко всем файлам» для приложения. */
    @PluginMethod
    public void requestAccess(PluginCall call) {
        if (granted()) { JSObject r = new JSObject(); r.put("granted", true); call.resolve(r); return; }
        if (Build.VERSION.SDK_INT >= 30) {
            Intent i;
            try {
                i = new Intent(Settings.ACTION_MANAGE_APP_ALL_FILES_ACCESS_PERMISSION, Uri.parse("package:" + getContext().getPackageName()));
                startActivityForResult(call, i, "onAccess");
            } catch (Exception e) {
                i = new Intent(Settings.ACTION_MANAGE_ALL_FILES_ACCESS_PERMISSION);
                startActivityForResult(call, i, "onAccess");
            }
        } else {
            ActivityCompat.requestPermissions(getActivity(), new String[]{Manifest.permission.READ_EXTERNAL_STORAGE, Manifest.permission.WRITE_EXTERNAL_STORAGE}, 7310);
            JSObject r = new JSObject(); r.put("granted", false); r.put("pending", true); call.resolve(r);
        }
    }

    @ActivityCallback
    private void onAccess(PluginCall call, ActivityResult result) {
        if (call == null) return;
        JSObject r = new JSObject(); r.put("granted", granted()); call.resolve(r);
    }

    /** Содержимое папки: папки и файлы. */
    @PluginMethod
    public void list(PluginCall call) {
        String path = call.getString("path", Environment.getExternalStorageDirectory().getAbsolutePath());
        File dir = new File(path);
        File[] files = dir.listFiles();
        if (files == null) { call.reject(granted() ? "Папка недоступна" : "NO_ACCESS"); return; }
        JSArray arr = new JSArray();
        for (File f : files) {
            if (f.getName().startsWith(".")) continue;
            JSObject o = new JSObject();
            o.put("name", f.getName()); o.put("dir", f.isDirectory());
            o.put("size", f.isDirectory() ? 0 : f.length()); o.put("time", f.lastModified());
            arr.put(o);
        }
        JSObject r = new JSObject();
        r.put("path", dir.getAbsolutePath()); r.put("parent", dir.getParent()); r.put("items", arr);
        call.resolve(r);
    }

    /** Путь к файлу на телефоне по адресу из системного выбора или «Открыть с помощью». */
    @PluginMethod
    public void pathFromUri(PluginCall call) {
        String p = null;
        try { p = resolvePath(Uri.parse(call.getString("uri", ""))); } catch (Exception ignored) {}
        JSObject r = new JSObject(); r.put("path", p); call.resolve(r);
    }

    private String resolvePath(Uri u) {
        if (u == null) return null;
        if ("file".equals(u.getScheme())) return u.getPath();
        String root = Environment.getExternalStorageDirectory().getAbsolutePath();
        String s = Uri.decode(u.toString());
        String auth = u.getAuthority() == null ? "" : u.getAuthority();
        try {
            if (DocumentsContract.isDocumentUri(getContext(), u)) {
                String id = DocumentsContract.getDocumentId(u);
                if (auth.equals("com.android.externalstorage.documents")) {
                    int c = id.indexOf(':'); String vol = id.substring(0, c), rel = id.substring(c + 1);
                    return ("primary".equalsIgnoreCase(vol) ? root : "/storage/" + vol) + "/" + rel;
                }
                if (auth.equals("com.android.providers.downloads.documents")) {
                    if (id.startsWith("raw:")) return id.substring(4);
                    String name = queryName(u);
                    if (name != null) { File f = new File(Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS), name); if (f.exists()) return f.getAbsolutePath(); }
                }
                if (auth.equals("com.android.providers.media.documents")) {
                    String[] sp = id.split(":");
                    Uri base = MediaStore.Files.getContentUri("external");
                    String d = queryData(base, "_id=?", new String[]{sp[1]}); if (d != null) return d;
                }
            }
            String d = queryData(u, null, null); if (d != null && new File(d).exists()) return d;
        } catch (Exception ignored) {}
        int i = s.indexOf("/storage/emulated/0/");
        if (i >= 0) return s.substring(i);
        for (String r : new String[]{"/external_files/", "/root/storage/emulated/0/", "/external/", "/primary/", "/sdcard/"}) {
            int j = s.indexOf(r); if (j >= 0) { String p = root + "/" + s.substring(j + r.length()); if (new File(p).exists()) return p; }
        }
        String name = queryName(u);
        if (name != null) { File f = new File(Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS), name); if (f.exists()) return f.getAbsolutePath(); }
        return null;
    }

    private String queryName(Uri u) {
        try (Cursor c = getContext().getContentResolver().query(u, new String[]{android.provider.OpenableColumns.DISPLAY_NAME}, null, null, null)) {
            if (c != null && c.moveToFirst()) return c.getString(0);
        } catch (Exception ignored) {}
        return null;
    }

    private String queryData(Uri u, String sel, String[] args) {
        try (Cursor c = getContext().getContentResolver().query(u, new String[]{"_data"}, sel, args, null)) {
            if (c != null && c.moveToFirst()) { int i = c.getColumnIndex("_data"); if (i >= 0) return c.getString(i); }
        } catch (Exception ignored) {}
        return null;
    }
}
