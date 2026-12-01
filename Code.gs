/**
 * Розподільчий капелюх — бекенд на Google Apps Script.
 * Результати пишуться в аркуш «Розподіл» цієї Google-таблиці.
 * Пароль для сторінки оргів задається у Script Properties під ключем ADMIN_PASSWORD
 * (Project Settings → Script properties). У коді його немає.
 */

const SHEET_NAME = 'Розподіл';
const DEADLINE = new Date('2026-12-02T23:59:59+03:00'); // бали за розподіл — до цього моменту
const BALANCE = 1; // максимальна різниця в розмірі факультетів
const HK = ['gr', 'sl', 'rv', 'hf'];
const HN = { gr: 'Ґрифіндор', sl: 'Слизерин', rv: 'Рейвенклов', hf: 'Гафелпаф' };
const METH = { quiz: 'Квіз', choice: 'Обрав(ла) з двох', random: 'Випадково' };
const HEAD = ['Час', "Ім'я", 'Прізвище', 'Факультет', 'Спосіб', 'Вчасно', 'Ґ', 'С', 'Р', 'Г'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold');
  }
  return sh;
}

function codeOf_(name) {
  const n = String(name || '').trim();
  return HK.find(k => HN[k] === n) || '';
}

function rows_(sh) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEAD.length).getValues()
    .filter(r => r[1] || r[2])
    .map(r => ({
      at: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
      first: String(r[1]), last: String(r[2]),
      house: codeOf_(r[3]), method: String(r[4]),
      onTime: r[5] === true || String(r[5]).toLowerCase() === 'так',
      scores: { gr: +r[6] || 0, sl: +r[7] || 0, rv: +r[8] || 0, hf: +r[9] || 0 }
    }));
}

function counts_(rows) {
  const c = { gr: 0, sl: 0, rv: 0, hf: 0 };
  rows.forEach(r => { if (c[r.house] !== undefined) c[r.house]++; });
  return c;
}

function allowed_(c) {
  const m = Math.min.apply(null, HK.map(k => c[k]));
  return HK.filter(k => c[k] - m < BALANCE);
}

function key_(first, last) {
  return (String(first).trim() + ' ' + String(last).trim()).toLowerCase().replace(/\s+/g, ' ');
}

function clean_(v) {
  let s = String(v || '').replace(/\s+/g, ' ').trim().slice(0, 60);
  if (/^[=+\-@]/.test(s)) s = "'" + s; // захист від формул у таблиці
  return s;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const rows = rows_(sheet_());
  return json_({ ok: true, counts: counts_(rows), deadline: DEADLINE.toISOString() });
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) { return json_({ ok: false, error: 'bad_request' }); }

  if (body.action === 'check') {
    const rows = rows_(sheet_());
    const k = key_(body.first, body.last);
    const found = rows.find(r => key_(r.first, r.last) === k);
    return json_({ ok: true, found: !!found, result: found ? pub_(found) : null, counts: counts_(rows) });
  }

  if (body.action === 'submit') {
    const first = clean_(body.first), last = clean_(body.last);
    if (!first || !last) return json_({ ok: false, error: 'name_required' });
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const sh = sheet_();
      const rows = rows_(sh);
      const k = key_(first, last);
      const existing = rows.find(r => key_(r.first, r.last) === k);
      if (existing) return json_({ ok: true, existing: true, result: pub_(existing) });

      const al = allowed_(counts_(rows));
      const sc = {};
      HK.forEach(h => { sc[h] = Math.max(0, Math.min(99, +((body.scores || {})[h]) || 0)); });
      let method = METH[body.method] ? body.method : 'quiz';
      let house;
      if (method === 'choice' && al.indexOf(body.choice) >= 0) house = body.choice;
      else if (method === 'random') house = al[Math.floor(Math.random() * al.length)];
      else {
        if (method === 'choice') method = 'quiz'; // обраний факультет щойно заповнився
        const best = Math.max.apply(null, al.map(h => sc[h]));
        const top = al.filter(h => sc[h] === best);
        house = top[Math.floor(Math.random() * top.length)];
      }
      const onTime = new Date() <= DEADLINE;
      sh.appendRow([new Date(), first, last, HN[house], METH[method], onTime ? 'так' : 'ні', sc.gr, sc.sl, sc.rv, sc.hf]);
      return json_({ ok: true, result: { house: house, method: method, onTime: onTime }, changed: body.method === 'choice' && house !== body.choice });
    } finally {
      lock.releaseLock();
    }
  }

  if (body.action === 'admin') {
    const pw = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
    if (!pw || String(body.pw || '') !== pw) {
      Utilities.sleep(800); // гальмуємо підбір пароля
      return json_({ ok: false, error: 'wrong_password' });
    }
    const rows = rows_(sheet_());
    return json_({ ok: true, rows: rows, counts: counts_(rows), sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl() });
  }

  return json_({ ok: false, error: 'unknown_action' });
}

function pub_(r) {
  const m = Object.keys(METH).find(k => METH[k] === r.method) || 'quiz';
  return { house: r.house, method: m, onTime: r.onTime };
}
