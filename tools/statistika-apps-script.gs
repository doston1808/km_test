/**
 * km_test — test urinishlari statistikasi (Google Apps Script)
 *
 * O'rnatish:
 *   1. Jadvalni oching → Kengaytmalar (Extensions) → Apps Script.
 *   2. Ushbu kodni to'liq nusxalab qo'ying va saqlang.
 *   3. "Deploy" → "New deployment" → turi: "Web app".
 *        Execute as: Me (o'zim)
 *        Who has access: Anyone (har kim)
 *   4. Ruxsat so'ralsa, Google hisobingiz bilan tasdiqlang.
 *   5. Berilgan "Web app URL" manzilini (…/exec bilan tugaydi) saytga qo'shish uchun yuboring.
 *
 * 6. Muharrirda "ornatish" funksiyasini tanlab "Run" bosing (bir marta) —
 *    "Hisobot" varag'i quriladi va har 5 daqiqada avtomatik yangilanib turadi.
 */

const SHEET_ATTEMPTS = 'Urinishlar';
const SHEET_REPORT = 'Hisobot';
const TZ = 'Asia/Tashkent';

const HEADERS = [
  'Boshlangan vaqt',   // A
  'Holat',             // B
  "O'quv yili",        // C
  "Ta'lim darajasi",   // D
  "Ta'lim shakli",     // E
  'Kurs',              // F
  "Yo'nalish",         // G
  'Semestr',           // H
  'Fan',               // I
  'Rejim',             // J
  'Savollar soni',     // K
  "To'g'ri",           // L
  "Noto'g'ri",         // M
  'Javobsiz',          // N
  'Natija (%)',        // O
  'Sarflangan vaqt',   // P
  'Yakunlangan vaqt',  // Q
  'Qurilma ID',        // R
  'Urinish ID'         // S
];
const COL_ID = 19; // S

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const id = clean_(d.attemptId, 64);
    if (!id || (d.event !== 'start' && d.event !== 'finish')) return out_({ ok: false, error: 'bad request' });

    const sheet = ensureSheets_();
    const found = sheet.getRange(2, COL_ID, Math.max(sheet.getLastRow() - 1, 1), 1)
      .createTextFinder(id).matchEntireCell(true).findNext();

    if (d.event === 'start') {
      if (!found) sheet.appendRow(baseRow_(d, id, 'Boshlangan'));
    } else {
      let row;
      if (found) {
        row = found.getRow();
      } else {
        sheet.appendRow(baseRow_(d, id, 'Yakunlangan'));
        row = sheet.getLastRow();
      }
      const secs = Math.max(0, Number(d.durationSec) || 0);
      sheet.getRange(row, 2).setValue('Yakunlangan');
      sheet.getRange(row, 11, 1, 7).setValues([[
        num_(d.total), num_(d.correct), num_(d.wrong), num_(d.unanswered), num_(d.percent),
        secs / 86400, new Date()
      ]]);
    }
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function doGet() {
  return out_({ ok: true, service: 'km_test statistika' });
}

function baseRow_(d, id, status) {
  return [
    new Date(), status,
    clean_(d.year), clean_(d.degree), clean_(d.form), clean_(d.course),
    clean_(d.direction), clean_(d.semester), clean_(d.subject), clean_(d.mode),
    num_(d.total), '', '', '', '', '', '',
    clean_(d.deviceId, 64), id
  ];
}

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);
  let sh = ss.getSheetByName(SHEET_ATTEMPTS);
  if (!sh) {
    sh = ss.getSheets().length === 1 && ss.getSheets()[0].getLastRow() === 0
      ? ss.getSheets()[0].setName(SHEET_ATTEMPTS)
      : ss.insertSheet(SHEET_ATTEMPTS);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
      .setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('dd.mm.yyyy hh:mm');
    sh.getRange('Q:Q').setNumberFormat('dd.mm.yyyy hh:mm');
    sh.getRange('P:P').setNumberFormat('[m]:ss');
    sh.setColumnWidths(1, HEADERS.length, 120);
    sh.setColumnWidth(9, 260);
  }
  return sh;
}

/**
 * HISOBOT — formulalarsiz: skript ma'lumotlarni o'zi hisoblab, "Hisobot" varag'iga yozadi.
 * Har 5 daqiqada avtomatik yangilanadi (ornatish() bir marta ishga tushirilgach).
 */

/** BIR MARTA ishga tushiring: hisobotni quradi va har 5 daqiqalik avtomatik yangilashni yoqadi. */
function ornatish() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'hisobotniYangilash')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('hisobotniYangilash').timeBased().everyMinutes(5).create();
  hisobotniYangilash();
}

/** Hisobotni hozirning o'zida yangilash (qo'lda ham ishga tushirish mumkin). */
function hisobotniYangilash() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheets_();
  const data = ss.getSheetByName(SHEET_ATTEMPTS).getDataRange().getValues().slice(1)
    .filter(r => r[COL_ID - 1]);

  const now = new Date();
  const todayKey = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
  const weekAgo = new Date(now.getTime() - 6 * 86400000);
  const weekKey = Utilities.formatDate(weekAgo, TZ, 'yyyy-MM-dd');
  const dayKey = d => d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : '';

  let finished = 0, sumPct = 0, todayCnt = 0, weekCnt = 0;
  const devices = new Set(), todayDevices = new Set();
  const byDay = {}, bySubject = {}, byDir = {};

  data.forEach(r => {
    const dk = dayKey(r[0]);
    const done = r[1] === 'Yakunlangan';
    const pct = Number(r[14]);
    devices.add(r[17]);
    if (dk === todayKey) { todayCnt++; todayDevices.add(r[17]); }
    if (dk >= weekKey) weekCnt++;
    if (done && r[14] !== '') { finished++; sumPct += pct; }
    else if (done) finished++;

    const day = byDay[dk] = byDay[dk] || { n: 0, done: 0, dev: new Set(), sum: 0, cnt: 0 };
    day.n++; day.dev.add(r[17]); if (done) day.done++;
    if (done && r[14] !== '') { day.sum += pct; day.cnt++; }

    const sk = [r[2], r[4], r[5], r[6], r[7], r[8]].join('\u0001');
    const sub = bySubject[sk] = bySubject[sk] || { key: [r[2], r[4], r[5], r[6], r[7], r[8]], n: 0, done: 0, sum: 0, cnt: 0 };
    sub.n++; if (done) sub.done++;
    if (done && r[14] !== '') { sub.sum += pct; sub.cnt++; }

    const dirk = [r[2], r[4], r[5], r[6], r[7]].join('\u0001');
    const dir = byDir[dirk] = byDir[dirk] || { key: [r[2], r[4], r[5], r[6], r[7]], n: 0, dev: new Set() };
    dir.n++; dir.dev.add(r[17]);
  });
  const avg = (s, c) => c ? Math.round(s / c * 10) / 10 : '';
  const finishedWithPct = data.filter(r => r[1] === 'Yakunlangan' && r[14] !== '').length;

  let r = ss.getSheetByName(SHEET_REPORT);
  if (!r) r = ss.insertSheet(SHEET_REPORT, 0);
  r.clear();

  r.getRange('A1').setValue("Test urinishlari — umumiy hisobot").setFontSize(14).setFontWeight('bold');
  r.getRange('A2').setValue('Yangilangan: ' + Utilities.formatDate(now, TZ, 'dd.MM.yyyy HH:mm') + '  (har 5 daqiqada avtomatik yangilanadi)')
    .setFontColor('#64748b');

  const kpis = [
    ['Jami urinishlar', data.length],
    ['Yakunlangan', finished],
    ['Yakunlanmagan (tashlab ketilgan)', data.length - finished],
    ['Noyob qurilmalar (taxminiy odamlar soni)', devices.size],
    ['Bugungi urinishlar', todayCnt],
    ['Bugungi noyob qurilmalar', todayDevices.size],
    ['Oxirgi 7 kun urinishlari', weekCnt],
    ["O'rtacha natija (%)", avg(sumPct, finishedWithPct)]
  ];
  r.getRange(4, 1, kpis.length, 2).setValues(kpis);
  r.getRange(4, 1, kpis.length, 1).setFontWeight('bold');

  let row = 4 + kpis.length + 2;
  row = table_(r, row, "Kunlar bo'yicha",
    ['Sana', 'Urinishlar', 'Yakunlangan', 'Noyob qurilmalar', "O'rtacha natija (%)"],
    Object.keys(byDay).filter(k => k).sort().reverse()
      .map(k => { const d = byDay[k]; return [k.split('-').reverse().join('.'), d.n, d.done, d.dev.size, avg(d.sum, d.cnt)]; }));

  row = table_(r, row, "Yo'nalishlar bo'yicha",
    ["O'quv yili", "Ta'lim shakli", 'Kurs', "Yo'nalish", 'Semestr', 'Urinishlar', 'Noyob qurilmalar'],
    Object.values(byDir).sort((a, b) => b.n - a.n).map(d => d.key.concat([d.n, d.dev.size])));

  table_(r, row, "Fanlar bo'yicha",
    ["O'quv yili", "Ta'lim shakli", 'Kurs', "Yo'nalish", 'Semestr', 'Fan', 'Urinishlar', 'Yakunlangan', "O'rtacha natija (%)"],
    Object.values(bySubject).sort((a, b) => b.n - a.n).map(d => d.key.concat([d.n, d.done, avg(d.sum, d.cnt)])));

  r.setColumnWidth(1, 300);
  r.setColumnWidths(2, 5, 120);
  r.setColumnWidth(6, 280);
}

function table_(sheet, row, title, headers, rows) {
  sheet.getRange(row, 1).setValue(title).setFontWeight('bold').setFontSize(12);
  sheet.getRange(row + 1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#ffffff');
  if (rows.length) {
    sheet.getRange(row + 2, 1, rows.length, headers.length).setValues(rows);
    return row + 2 + rows.length + 2;
  }
  sheet.getRange(row + 2, 1).setValue("Hozircha ma'lumot yo'q").setFontColor('#64748b');
  return row + 5;
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, max || 200);
}
function num_(v) {
  const n = Number(v);
  return isFinite(n) ? n : '';
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** Qo'lda sinash uchun: muharrirda shu funksiyani tanlab "Run" bosing. */
function testYozuv() {
  const id = 'test-' + Date.now();
  doPost({ postData: { contents: JSON.stringify({ event: 'start', attemptId: id, deviceId: 'sinov', year: '2026-2027', degree: 'Bakalavriat', form: 'KM', course: '1-kurs', direction: 'KM-TEST', subject: 'Sinov fani', mode: 'Imtihon', total: 35 }) } });
  doPost({ postData: { contents: JSON.stringify({ event: 'finish', attemptId: id, total: 35, correct: 30, wrong: 4, unanswered: 1, percent: 86, durationSec: 754 }) } });
}
