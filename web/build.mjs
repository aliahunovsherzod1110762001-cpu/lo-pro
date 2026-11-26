import zlib from 'zlib';
import * as esbuild from 'esbuild';
import fs from 'fs';
fs.rmSync('www', { recursive: true, force: true });
fs.mkdirSync('www', { recursive: true });
await esbuild.build({
  entryPoints: ['src/app.js'], bundle: true, format: 'esm', splitting: true, outdir: 'www',
  minify: true, target: ['chrome90'], platform: 'browser', logLevel: 'warning',
  define: { 'process.env.NODE_ENV': '"production"', global: 'globalThis' },
  alias: { fs: './stubs/empty.js', path: './stubs/empty.js', crypto: './stubs/empty.js', stream: './stubs/empty.js', zlib: './stubs/empty.js', canvas: './stubs/empty.js', module: './stubs/empty.js', url: './stubs/empty.js', worker_threads: './stubs/empty.js', child_process: './stubs/empty.js' },
});
for (const f of ['index.html', 'style.css']) fs.copyFileSync('src/' + f, 'www/' + f);
fs.copyFileSync('node_modules/pdfjs-dist/build/pdf.worker.min.mjs', 'www/pdf.worker.min.mjs');
fs.copyFileSync('node_modules/node-unrar-js/esm/js/unrar.wasm', 'www/unrar.wasm');
// распознавание текста без интернета: движок Tesseract и языки (русский, английский) внутри приложения
fs.mkdirSync('www/fonts', { recursive: true });
for (const f of fs.readdirSync('third_party/fonts')) if (f.endsWith('.ttf')) fs.copyFileSync('third_party/fonts/' + f, 'www/fonts/' + f);
fs.mkdirSync('www/tess', { recursive: true });
fs.copyFileSync('node_modules/tesseract.js/dist/worker.min.js', 'www/tess/worker.min.js');
for (const f of ['tesseract-core-simd-lstm.wasm.js', 'tesseract-core-lstm.wasm.js']) fs.copyFileSync('node_modules/tesseract.js-core/' + f, 'www/tess/' + f);
// без .gz: Android при сборке APK сам распаковывает файлы *.gz и убирает расширение
fs.mkdirSync('www/tessdata', { recursive: true });
for (const f of fs.readdirSync('third_party/tessdata')) fs.writeFileSync('www/tessdata/' + f.replace(/\.gz$/, ''), zlib.gunzipSync(fs.readFileSync('third_party/tessdata/' + f)));
console.log('built', fs.readdirSync('www').length, 'files');
const { writeLicenses } = await import('./licenses.mjs');
console.log('licenses', writeLicenses('www/licenses.json'));
