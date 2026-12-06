/**
 * Приём ответов первой ступени эксперимента в Google Таблицу.
 * Скрипт привязан к таблице: откройте таблицу, затем Расширения → Apps Script.
 *
 * 1) Один раз запустите функцию setup (создаст лист "stage1" и заголовки).
 * 2) Развёртывание → Новое развёртывание → Веб-приложение:
 *      Выполнять от имени: Я
 *      У кого есть доступ: Все
 *    Скопируйте адрес, оканчивающийся на /exec, и вставьте в CONFIG.ENDPOINT в index.html.
 * 3) После любых правок этого кода нужно сделать НОВУЮ версию развёртывания.
 *
 * Результаты: лист "stage1" этой таблицы, одна строка на одного участника.
 */

var SHEET_NAME = 'stage1';
var N_ITEMS = 45;

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    var head = ['serverTime', 'submissionId', 'code', 'group', 'journalNo',
                'startedAt', 'finishedAt', 'durationSec', 'age', 'gender',
                'selfGeometry', 'selfAlgebra', 'selfAnalysis'];
    for (var i = 1; i <= N_ITEMS; i++) head.push('q' + i);
    head.push('pageTimes', 'version');
    sh.appendRow(head);
    sh.setFrozenRows(1);
  }
}

function doPost(e) {
  var out = { ok: false };
  try {
    var d = JSON.parse(e.postData.contents);
    if (!d || !d.submissionId || !d.code || !Array.isArray(d.answers) || d.answers.length !== N_ITEMS) {
      throw new Error('bad payload');
    }
    var a = d.anketa || {};
    var row = [new Date(), d.submissionId, d.code, d.group, d.journalNo,
               d.startedAt, d.finishedAt, d.durationSec, a.age, a.gender,
               a.selfGeometry, a.selfAlgebra, a.selfAnalysis];
    for (var i = 0; i < N_ITEMS; i++) row.push(d.answers[i]);
    row.push(JSON.stringify(d.pageTimes || []), d.version);
    // appendRow сам добавляет строку в конец. Блокировку не используем намеренно:
    // ожидающие запросы занимали бы слоты одновременных запусков.
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME).appendRow(row);
    out = { ok: true };
  } catch (err) {
    out = { ok: false, error: String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput('ok');
}

/**
 * Запускайте вручную после сбора данных: удаляет повторные строки с одинаковым
 * submissionId (они появляются, если телефон повторял отправку). Оставляет первую.
 * Повторяющиеся коды у РАЗНЫХ отправок функция не трогает: смотрите их глазами.
 */
function removeDuplicates() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  var last = sh.getLastRow();
  if (last < 3) return;
  var ids = sh.getRange(2, 2, last - 1, 1).getValues();
  var seen = {}, del = [];
  for (var i = 0; i < ids.length; i++) {
    var id = ids[i][0];
    if (seen[id]) del.push(i + 2); else seen[id] = true;
  }
  for (var j = del.length - 1; j >= 0; j--) sh.deleteRow(del[j]);
}
