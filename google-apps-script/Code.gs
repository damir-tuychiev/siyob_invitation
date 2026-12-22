/**
 * Приём ответов с сайта-приглашения Siyob Party в Google Таблицу.
 * Вставьте этот код в Расширения → Apps Script внутри нужной таблицы.
 */
const SHEET_NAME = 'Ответы';
const HEADERS = ['Дата и время', 'Имя и фамилия', 'Телефон', 'Присутствие', 'Примечание'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) sh = ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
    const p = (e && e.parameter) || {};
    if (!clean_(p.name)) return json_({ ok: false, error: 'empty name' });

    sh.appendRow([
      new Date(),
      clean_(p.name),
      clean_(p.phone),
      clean_(p.attend),
      clean_(p.updated)
    ]);
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

// Проверка в браузере: откройте URL веб-приложения — должно быть {"ok":true,"status":"running"}
function doGet() {
  return json_({ ok: true, status: 'running' });
}

// Обрезаем длину и защищаемся от формул (=, +, -, @ в начале строки)
function clean_(v) {
  v = String(v == null ? '' : v).trim().slice(0, 200);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
