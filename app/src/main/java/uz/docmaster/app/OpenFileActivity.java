package uz.docmaster.app;

import android.app.Activity;
import android.content.Intent;
import android.os.Bundle;

/**
 * Невидимая «прослойка» для «Открыть с помощью» / «Поделиться».
 * Telegram, Plus и другие открывают приложение внутри своей задачи — из-за этого
 * в списке недавних появлялась вторая копия. Здесь мы сразу передаём файл
 * в основное окно программы (одна задача) и закрываемся.
 */
public class OpenFileActivity extends Activity {
    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        Intent src = getIntent();
        try {
            Intent i = new Intent(this, MainActivity.class);
            if (src != null) {
                i.setAction(src.getAction());
                if (src.getData() != null || src.getType() != null) i.setDataAndType(src.getData(), src.getType());
                if (src.getExtras() != null) i.putExtras(src.getExtras());
                if (src.getClipData() != null) i.setClipData(src.getClipData());
            }
            i.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK | Intent.FLAG_ACTIVITY_CLEAR_TOP | Intent.FLAG_GRANT_READ_URI_PERMISSION);
            startActivity(i);
        } catch (Exception ignored) { }
        finish();
        overridePendingTransition(0, 0);
    }
}
