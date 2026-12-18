/** @OnlyCurrentDoc */
// DER DIE DAS — общий словарь группы.
// Вставь этот код в Google Таблицу: Расширения → Apps Script, затем
// Развертывание → Новое развертывание → Веб-приложение,
// «Запуск от имени»: Я, «Доступ»: Все. Скопируй URL (…/exec).

const SHEET_NAME = 'words';
const BASE_SHEET_NAME = 'base';
const ARTS = ['der', 'die', 'das', 'phrase'];
const CATS = ['klassenzimmer', 'gemuese', 'obst', 'lebensmittel', 'wohnung', 'tag', 'fragen', 'alltag'];
const LANGS = ['ru', 'uk', 'en', 'fr', 'ar', 'tn', 'ps', 'es'];
const MAX_WORDS = 2000;

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['time', 'de', 'art', 'cat', 'tr', 'lang']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Text cleanup: no HTML, no spreadsheet formulas, max 60 chars
function clean_(s) {
  return String(s == null ? '' : s)
    .replace(/[<>]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^[=+\-@]+/, '')
    .slice(0, 60);
}

function readWords_() {
  const values = getSheet_().getDataRange().getValues().slice(1);
  return values
    .map(r => ({ de: String(r[1]).trim(), art: String(r[2]).trim(), cat: String(r[3]).trim(), tr: String(r[4]).trim(), lang: String(r[5]).trim() }))
    .filter(w => w.de && w.tr && ARTS.indexOf(w.art) !== -1);
}

// Main word list: sheet "base" (columns: id, de, art, cat, cognate, rule, ru, uk, en, fr, ar, tn, ps, es, lek)
function readBase_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BASE_SHEET_NAME);
  if (!sh) return [];
  const values = sh.getDataRange().getDisplayValues();
  if (values.length < 2) return [];
  const head = values[0].map(h => String(h).trim().toLowerCase());
  return values.slice(1)
    .map(r => {
      const o = {};
      head.forEach((h, i) => { if (h) o[h] = String(r[i]).trim(); });
      return o;
    })
    .filter(o => o.de && ARTS.indexOf((o.art = o.art.toLowerCase())) !== -1);
}

function doGet() {
  return json_({ ok: true, words: readWords_(), base: readBase_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const de = clean_(d.de);
    const tr = clean_(d.tr);
    const art = ARTS.indexOf(d.art) !== -1 ? d.art : '';
    const cat = CATS.indexOf(d.cat) !== -1 ? d.cat : 'alltag';
    const lang = LANGS.indexOf(d.lang) !== -1 ? d.lang : 'ru';
    if (!de || !tr || !art) return json_({ ok: false, error: 'invalid' });

    const words = readWords_();
    if (words.length >= MAX_WORDS) return json_({ ok: false, error: 'full' });
    const dup = words.some(w => w.de.toLowerCase() === de.toLowerCase() && w.art === art);
    if (dup) return json_({ ok: false, error: 'duplicate' });

    getSheet_().appendRow([new Date(), de, art, cat, tr, lang]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}
