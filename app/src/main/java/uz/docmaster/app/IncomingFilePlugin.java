package uz.docmaster.app;

import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;

/** Передаёт в интерфейс файлы, открытые из других приложений. */
@CapacitorPlugin(name = "IncomingFile")
public class IncomingFilePlugin extends Plugin {

    private static IncomingFilePlugin instance;
    private static JSObject pending;

    @Override
    public void load() {
        synchronized (IncomingFilePlugin.class) {
            instance = this;
        }
    }

    /** Интерфейс забирает файл, если тот пришёл до регистрации слушателя. */
    @PluginMethod
    public void takePending(PluginCall call) {
        JSObject r;
        synchronized (IncomingFilePlugin.class) {
            r = pending != null ? pending : new JSObject();
            pending = null;
        }
        call.resolve(r);
    }

    static void deliver(JSObject file) {
        IncomingFilePlugin p;
        synchronized (IncomingFilePlugin.class) {
            p = instance;
            if (p == null || !p.hasListeners("fileOpened")) {
                pending = file;
                return;
            }
        }
        p.notifyListeners("fileOpened", file);
    }
}
