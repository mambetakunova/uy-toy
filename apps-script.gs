// Google Apps Script для таблицы ответов гостей.
// Первая установка:
//   1. Таблица → Расширения → Apps Script, вставьте этот код.
//   2. Развернуть → Новое развертывание → Веб-приложение.
//   3. «Выполнять как: Я», «Доступ: Все» → Развернуть.
//   4. Скопируйте URL в CONFIG.sheetUrl в index.html.
// Обновление кода (URL не меняется):
//   1. Вставьте новый код в Apps Script и сохраните (Ctrl+S).
//   2. Развернуть → Управление развертываниями.
//   3. Нажмите ✏️ (карандаш) у текущего развертывания.
//   4. Версия: «Новая версия» → Развернуть.

const HEADERS = ['Убакыт', 'Аты', 'Жооп', 'Каалоо'];

function sheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  return sh;
}

// Отдельный лист для опроса «Ак пил» (Белый слон) — создаётся сам при первом ответе
function elephantSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Ак пил') || ss.insertSheet('Ак пил', ss.getNumSheets());
  if (sh.getLastRow() === 0) sh.appendRow(['Убакыт', 'Аты', 'Ойнойт бу?']);
  return sh;
}

// Приём ответа с формы «Келесизби?»
function doPost(e) {
  const p = e.parameter || {};
  const clean = (v, n) => String(v || '').replace(/^[=+\-@]/, "'$&").slice(0, n);
  if (p.kind === 'elephant') {
    elephantSheet_().appendRow([new Date(), clean(p.name, 80), clean(p.answer, 20)]);
  } else {
    sheet_().appendRow([new Date(), clean(p.name, 80), clean(p.answer, 60), clean(p.wish, 600)]);
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

// Список пожеланий для блока «Коноктордун каалоолору» (последние 50)
function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1);
  const wishes = rows
    .filter(r => String(r[3]).trim())
    .map(r => ({ name: String(r[1]), wish: String(r[3]).replace(/^'/, '') }))
    .reverse()
    .slice(0, 50);
  return ContentService.createTextOutput(JSON.stringify(wishes))
    .setMimeType(ContentService.MimeType.JSON);
}
