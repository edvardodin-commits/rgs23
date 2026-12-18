/**
 * РГС-23 · керування ліцензіями через Google-таблицю.
 * Вставте цей код у Розширення → Apps Script, збережіть, перезавантажте таблицю.
 * Аркуш "Ліцензії": Імʼя | Ключ | Активний | Діє до | Пристрій | Остання перевірка
 */
const SHEET = 'Ліцензії';
const HEAD = ['Імʼя', 'Ключ', 'Активний', 'Діє до', 'Пристрій', 'Остання перевірка'];

function sh_() {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Ліцензії')
    .addItem('1. Підготувати таблицю', 'setup')
    .addItem('2. Створити ключ у вибраному рядку', 'makeKey')
    .addItem('3. Звільнити пристрій у вибраному рядку', 'freeDevice')
    .addToUi();
}

function setup() {
  const s = sh_();
  s.getRange(1, 1, 1, 6).setValues([HEAD]).setFontWeight('bold');
  s.setFrozenRows(1);
  s.getRange(2, 3, 500, 1).insertCheckboxes();
  s.getRange(2, 4, 500, 1).setNumberFormat('yyyy-mm-dd');
  s.getRange(2, 6, 500, 1).setNumberFormat('yyyy-mm-dd hh:mm');
  s.setColumnWidths(1, 6, 150);
  s.setColumnWidth(2, 180);
  SpreadsheetApp.getActive().toast('Готово. Впишіть імʼя в колонку A і виберіть пункт 2 в меню.');
}

function makeKey() {
  const ui = SpreadsheetApp.getUi();
  const s = SpreadsheetApp.getActiveSheet();
  if (s.getName() !== SHEET) { ui.alert('Відкрийте аркуш «' + SHEET + '».'); return; }
  const r = s.getActiveRange().getRow();
  if (r < 2) { ui.alert('Виберіть клітинку в рядку людини (нижче заголовка).'); return; }
  if (s.getRange(r, 2).getValue()) { ui.alert('У цьому рядку вже є ключ.'); return; }
  const A = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
  const hex = Utilities.getUuid().replace(/-/g, '').slice(0, 12) + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  let k = '';
  for (let i = 0; i < 12; i++) {
    k += A[parseInt(hex.substr(i * 2, 2), 16) % A.length];
    if (i % 4 === 3 && i < 11) k += '-';
  }
  s.getRange(r, 2).setValue(k);
  s.getRange(r, 3).insertCheckboxes().setValue(true);
  SpreadsheetApp.getActive().toast('Ключ створено: ' + k);
}

function freeDevice() {
  const s = SpreadsheetApp.getActiveSheet();
  const r = s.getActiveRange().getRow();
  if (s.getName() === SHEET && r >= 2) {
    s.getRange(r, 5).clearContent();
    SpreadsheetApp.getActive().toast('Пристрій звільнено: ключ можна ввести на новому телефоні.');
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** Перевірка ключа. Параметри: k — ключ, d — номер пристрою. ?ping=1 — перевірка звʼязку. */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.ping) return out_({ s: 'pong' });
  const key = String(p.k || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  const dev = String(p.d || '').slice(0, 80);
  if (key.length < 8 || dev.length < 8) return out_({ s: 'no' });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const s = sh_();
    const n = s.getLastRow();
    if (n < 2) return out_({ s: 'no' });
    const v = s.getRange(2, 1, n - 1, 6).getValues();
    for (let i = 0; i < v.length; i++) {
      const k = String(v[i][1]).toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (!k || k !== key) continue;
      const row = i + 2;
      if (v[i][2] !== true) return out_({ s: 'blocked' });
      let until = v[i][3];
      if (typeof until === 'string' && until) until = new Date(until);
      if (until instanceof Date && !isNaN(until) &&
          new Date() > new Date(until.getFullYear(), until.getMonth(), until.getDate(), 23, 59, 59)) {
        return out_({ s: 'expired' });
      }
      const bound = String(v[i][4] || '');
      if (!bound) s.getRange(row, 5).setValue(dev);
      else if (bound !== dev) return out_({ s: 'device' });
      s.getRange(row, 6).setValue(new Date());
      return out_({ s: 'ok' });
    }
    return out_({ s: 'no' });
  } finally {
    lock.releaseLock();
  }
}
