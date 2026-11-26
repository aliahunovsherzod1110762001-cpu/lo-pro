// Собирает www/licenses.json — список всех сторонних компонентов с текстами лицензий
import fs from 'fs';
import path from 'path';

const NM = 'node_modules';
// JS-библиотеки, которые попадают в приложение (включая встроенные в готовые сборки mammoth/html2canvas/docx)
const JS = [
  ['@capacitor/core', 'Основа приложения'], ['@capacitor/app', 'Кнопка «Назад»'], ['@capacitor/filesystem', 'Работа с файлами'],
  ['@capacitor/share', 'Поделиться'], ['@capacitor/synapse', 'Связь с Android'],
  ['pdfjs-dist', 'Просмотр PDF (Mozilla PDF.js)'], ['xlsx-js-style', 'Excel с оформлением (SheetJS)'],
  ['mammoth', 'Чтение Word'], ['jszip', 'ZIP внутри Word'], ['@xmldom/xmldom', 'XML'], ['lop', 'Разбор документов'], ['option', 'Разбор документов'],
  ['underscore', 'Утилиты'], ['xmlbuilder', 'XML'], ['dingbat-to-unicode', 'Символы Word'], ['base64-js', 'Base64'],
  ['lie', 'Promise'], ['immediate', 'Утилиты'], ['setimmediate', 'Утилиты'], ['readable-stream', 'Потоки'], ['pako', 'Сжатие'],
  ['docx', 'Создание Word'], ['nanoid', 'Идентификаторы'],
  ['jspdf', 'Создание PDF'], ['fast-png', 'PNG'], ['iobuffer', 'Буферы'], ['@babel/runtime', 'Служебный код'], ['canvg', 'SVG'],
  ['core-js', 'Совместимость'], ['regenerator-runtime', 'Совместимость'], ['raf', 'Анимация'], ['performance-now', 'Время'],
  ['rgbcolor', 'Цвета'], ['stackblur-canvas', 'Графика'], ['svg-pathdata', 'SVG'], ['dompurify', 'Безопасность HTML'],
  ['html2canvas', 'Документ → картинка'], ['css-line-break', 'Перенос строк'], ['text-segmentation', 'Текст'], ['utrie', 'Unicode'], ['base64-arraybuffer', 'Base64'],
  ['tesseract.js', 'Распознавание текста (OCR)'], ['tesseract.js-core', 'Движок Tesseract OCR'], ['wasm-feature-detect', 'WebAssembly'], ['idb-keyval', 'Кэш'],
  ['bmp-js', 'BMP'], ['is-url', 'Утилиты'], ['zlibjs', 'Сжатие'],
  ['fflate', 'ZIP, EPUB'], ['node-unrar-js', 'Распаковка RAR'],
  ['docx-preview', 'Отображение Word как в Word'], ['pdf-lib', 'Объединение PDF'], ['@pdf-lib/standard-fonts', 'Шрифты PDF'], ['@pdf-lib/upng', 'PNG в PDF'], ['tslib', 'Служебный код'],
];

const readLicense = (dir) => {
  const f = fs.readdirSync(dir).find((x) => /^(licen[sc]e|copying)/i.test(x) && !/mpl/i.test(x));
  return f ? fs.readFileSync(path.join(dir, f), 'utf8').trim() : null;
};
const repoUrl = (j) => {
  let u = j.homepage || (typeof j.repository === 'string' ? j.repository : j.repository?.url) || '';
  u = u.replace(/^git\+/, '').replace(/\.git$/, '').replace(/^git:\/\//, 'https://').replace(/^github:/, 'https://github.com/');
  if (/^[\w-]+\/[\w.-]+$/.test(u)) u = 'https://github.com/' + u;
  return u;
};
const APACHE = fs.readFileSync(path.join(NM, 'pdfjs-dist/LICENSE'), 'utf8').trim();
const mit = (c) => `MIT License\n\nCopyright (c) ${c}\n\nPermission is hereby granted, free of charge, to any person obtaining a copy of this software and associated documentation files (the "Software"), to deal in the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software, and to permit persons to whom the Software is furnished to do so, subject to the following conditions:\n\nThe above copyright notice and this permission notice shall be included in all copies or substantial portions of the Software.\n\nTHE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.`;

const texts = {}; let tn = 0;
const textId = (t) => { for (const [k, v] of Object.entries(texts)) if (v === t) return k; const k = 't' + tn++; texts[k] = t; return k; };
const items = [];
for (const [name, what] of JS) {
  const dir = path.join(NM, name);
  if (!fs.existsSync(dir)) throw new Error('нет пакета ' + name);
  const j = JSON.parse(fs.readFileSync(path.join(dir, 'package.json'), 'utf8'));
  let lic = typeof j.license === 'string' ? j.license : (j.licenses || []).map((l) => l.type).join(' OR ');
  if (name === 'jszip') lic = 'MIT (выбрана из MIT OR GPL-3.0)';
  if (name === 'dompurify') lic = 'Apache-2.0 (выбрана из MPL-2.0 OR Apache-2.0)';
  let text = readLicense(dir);
  if (!text && /apache/i.test(lic)) text = APACHE;
  if (!text) throw new Error('нет текста лицензии: ' + name);
  items.push({ group: 'js', name, version: j.version, what, license: lic, url: repoUrl(j), text: textId(text) });
}
// RAR: движок UnRAR внутри node-unrar-js
items.push({ group: 'js', name: 'UnRAR (Alexander L. Roshal)', version: '6.1.7', what: 'Распаковка RAR (только чтение)', license: 'UnRAR License', url: 'https://www.rarlab.com/rar_add.htm',
  text: textId(fs.readFileSync('third_party/UNRAR-LICENSE.txt', 'utf8').trim()) });
items.push({ group: 'js', name: 'Tesseract OCR — языковые данные (rus, eng)', version: '', what: 'Встроены в приложение (tessdata_best_int, через @tesseract.js-data)', license: 'Apache-2.0', url: 'https://github.com/tesseract-ocr/tessdata', text: textId(APACHE) });

items.push({ group: 'js', name: 'Liberation Serif (шрифт)', version: '2.1.5', what: 'Шрифт для PDF с русскими буквами', license: 'SIL OFL 1.1', url: 'https://github.com/liberationfonts/liberation-fonts',
  text: textId(fs.readFileSync('third_party/fonts/OFL.txt', 'utf8').trim()) });

// Нативные компоненты Android
const capMit = textId(readLicense(path.join(NM, '@capacitor/android')));
const android = [
  ['Capacitor Android', 'com.capacitorjs', 'MIT', 'https://github.com/ionic-team/capacitor', capMit],
  ['Capacitor App / Filesystem / Share (Android)', 'com.capacitorjs', 'MIT', 'https://github.com/ionic-team/capacitor-plugins', capMit],
  ['Ionic Filesystem Android', 'io.ionic.libs:ionfilesystem-android', 'MIT', 'https://github.com/ionic-team/ion-android-filesystem', textId(mit('2025 Ionic'))],
  ['AndroidX (AppCompat, Core, Activity, Fragment, WebKit, SplashScreen, CoordinatorLayout)', 'androidx.*', 'Apache-2.0', 'https://developer.android.com/jetpack/androidx', textId(APACHE)],
  ['Kotlin Standard Library, kotlinx.coroutines', 'org.jetbrains.kotlin*', 'Apache-2.0', 'https://github.com/JetBrains/kotlin', textId(APACHE)],
  ['Apache Cordova Android', 'org.apache.cordova:framework', 'Apache-2.0', 'https://github.com/apache/cordova-android', textId(APACHE)],
];
for (const [name, what, license, url, text] of android) items.push({ group: 'android', name, version: '', what, license, url, text });

export function writeLicenses(file) {
  fs.writeFileSync(file, JSON.stringify({ items, texts }));
  return items.length;
}
