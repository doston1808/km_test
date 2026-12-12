/**
 * km_test — test urinishlari statistikasi (Google Apps Script) — 4-versiya
 *
 * O'rnatish / yangilash:
 *   1. Jadvalni oching → Kengaytmalar (Extensions) → Apps Script.
 *   2. Ushbu kodni to'liq nusxalab qo'ying va saqlang.
 *   3. Deploy → Manage deployments → qalam belgisi → Version: New version → Deploy.
 *      (Birinchi marta: Deploy → New deployment → Web app; Execute as: Me; Who has access: Anyone.)
 *   4. Funksiyalar ro'yxatidan "ornatish" ni tanlab, "Run" bosing (bir marta) —
 *      "Hisobot" varag'i quriladi va har 5 daqiqada avtomatik yangilanib turadi.
 */

const SHEET_ATTEMPTS = 'Urinishlar';
const SHEET_REPORT = 'Hisobot';
const TZ = 'Asia/Tashkent';

// Ustunlar tartibi ("Urinishlar" varag'i)
const COL = {
  time: 1, status: 2, name: 3, group: 4, year: 5, degree: 6, form: 7, course: 8,
  dir: 9, sem: 10, subject: 11, mode: 12, total: 13, correct: 14, wrong: 15,
  unanswered: 16, pct: 17, duration: 18, finishedAt: 19, device: 20, id: 21
};
const HEADERS = [
  'Boshlangan vaqt', 'Holat', 'Familiya Ism', 'Guruh', "O'quv yili", "Ta'lim darajasi",
  "Ta'lim shakli", 'Kurs', "Yo'nalish", 'Semestr', 'Fan', 'Rejim', 'Savollar soni',
  "To'g'ri", "Noto'g'ri", 'Javobsiz', 'Natija (%)', 'Sarflangan vaqt', 'Yakunlangan vaqt',
  'Qurilma ID', 'Urinish ID'
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const id = clean_(d.attemptId, 64);
    if (!id || (d.event !== 'start' && d.event !== 'finish')) return out_({ ok: false, error: 'bad request' });

    const sheet = ensureSheets_();
    const found = sheet.getRange(2, COL.id, Math.max(sheet.getLastRow() - 1, 1), 1)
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
      sheet.getRange(row, COL.status).setValue('Yakunlangan');
      sheet.getRange(row, COL.total, 1, 7).setValues([[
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
  const row = new Array(HEADERS.length).fill('');
  row[COL.time - 1] = new Date();
  row[COL.status - 1] = status;
  row[COL.name - 1] = clean_(d.studentName, 90);
  row[COL.group - 1] = clean_(d.studentGroup, 30);
  row[COL.year - 1] = clean_(d.year);
  row[COL.degree - 1] = clean_(d.degree);
  row[COL.form - 1] = clean_(d.form);
  row[COL.course - 1] = clean_(d.course);
  row[COL.dir - 1] = clean_(d.direction);
  row[COL.sem - 1] = clean_(d.semester);
  row[COL.subject - 1] = clean_(d.subject);
  row[COL.mode - 1] = clean_(d.mode);
  row[COL.total - 1] = num_(d.total);
  row[COL.device - 1] = clean_(d.deviceId, 64);
  row[COL.id - 1] = id;
  return row;
}

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);
  let sh = ss.getSheetByName(SHEET_ATTEMPTS);
  if (!sh) {
    sh = ss.getSheets().length === 1 && ss.getSheets()[0].getLastRow() === 0
      ? ss.getSheets()[0].setName(SHEET_ATTEMPTS)
      : ss.insertSheet(SHEET_ATTEMPTS);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    formatAttempts_(sh);
  } else if (sh.getRange(1, COL.name).getValue() !== 'Familiya Ism') {
    // Eski varaqni yangilash: "Holat"dan keyin 2 ta ustun qo'shiladi, eski ma'lumotlar o'ngga siljiydi
    sh.insertColumnsAfter(COL.status, 2);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    formatAttempts_(sh);
  }
  return sh;
}

function formatAttempts_(sh) {
  const n = sh.getMaxRows() - 1;
  sh.getRange(1, 1, 1, HEADERS.length)
    .setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.getRange(2, COL.time, n, 1).setNumberFormat('dd.mm.yyyy hh:mm');
  sh.getRange(2, COL.finishedAt, n, 1).setNumberFormat('dd.mm.yyyy hh:mm');
  sh.getRange(2, COL.duration, n, 1).setNumberFormat('[m]:ss');
  sh.setColumnWidths(1, HEADERS.length, 120);
  sh.setColumnWidth(COL.name, 200);
  sh.setColumnWidth(COL.subject, 260);
}

/**
 * HISOBOT — formulalarsiz: skript ma'lumotlarni o'zi hisoblab, "Hisobot" varag'iga yozadi.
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
    .filter(r => r[COL.id - 1]);
  const v = (r, k) => r[COL[k] - 1];

  const now = new Date();
  const todayKey = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
  const weekKey = Utilities.formatDate(new Date(now.getTime() - 6 * 86400000), TZ, 'yyyy-MM-dd');
  const dayKey = d => d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : '';
  const isDone = r => v(r, 'status') === 'Yakunlangan';
  const hasPct = r => isDone(r) && v(r, 'pct') !== '';
  const studentKey = r => v(r, 'name') ? v(r, 'name') + '|' + v(r, 'group') : '';

  let finished = 0, sumPct = 0, pctCnt = 0, todayCnt = 0, weekCnt = 0;
  const devices = new Set(), todayDevices = new Set(), students = new Set();
  const byDay = {}, bySubject = {}, byDir = {}, byStudent = {}, byGroup = {};
  const bump = (map, key, label, r) => {
    const o = map[key] = map[key] || { key: label, n: 0, done: 0, sum: 0, cnt: 0, dev: new Set(), st: new Set(), subj: new Set(), last: null };
    o.n++;
    o.dev.add(v(r, 'device'));
    if (studentKey(r)) o.st.add(studentKey(r));
    o.subj.add(v(r, 'subject'));
    if (isDone(r)) o.done++;
    if (hasPct(r)) { o.sum += Number(v(r, 'pct')); o.cnt++; }
    const t = v(r, 'time');
    if (t instanceof Date && (!o.last || t > o.last)) o.last = t;
    return o;
  };

  data.forEach(r => {
    const dk = dayKey(v(r, 'time'));
    devices.add(v(r, 'device'));
    if (studentKey(r)) students.add(studentKey(r));
    if (dk === todayKey) { todayCnt++; todayDevices.add(v(r, 'device')); }
    if (dk >= weekKey) weekCnt++;
    if (isDone(r)) finished++;
    if (hasPct(r)) { sumPct += Number(v(r, 'pct')); pctCnt++; }

    bump(byDay, dk, dk, r);
    const dirKey = ['year', 'form', 'course', 'dir', 'sem'].map(k => v(r, k));
    bump(byDir, dirKey.join('\u0001'), dirKey, r);
    const subKey = dirKey.concat([v(r, 'subject')]);
    bump(bySubject, subKey.join('\u0001'), subKey, r);
    if (v(r, 'name')) bump(byStudent, studentKey(r), [v(r, 'name'), v(r, 'group')], r);
    if (v(r, 'group')) bump(byGroup, v(r, 'group'), [v(r, 'group')], r);
  });
  const avg = (s, c) => c ? Math.round(s / c * 10) / 10 : '';
  const fmt = d => d ? Utilities.formatDate(d, TZ, 'dd.MM.yyyy HH:mm') : '';

  let sh = ss.getSheetByName(SHEET_REPORT);
  if (!sh) sh = ss.insertSheet(SHEET_REPORT, 0);
  sh.clear();
  sh.getRange('A1').setValue('Test urinishlari — umumiy hisobot').setFontSize(14).setFontWeight('bold');
  sh.getRange('A2').setValue('Yangilangan: ' + fmt(now) + '  (har 5 daqiqada avtomatik yangilanadi)')
    .setFontColor('#64748b');

  const kpis = [
    ['Jami urinishlar', data.length],
    ['Yakunlangan', finished],
    ['Yakunlanmagan (tashlab ketilgan yoki davom etayotgan)', data.length - finished],
    ["Talabalar (ism-familiya va guruh bo'yicha)", students.size],
    ['Noyob qurilmalar', devices.size],
    ['Bugungi urinishlar', todayCnt],
    ['Bugungi noyob qurilmalar', todayDevices.size],
    ['Oxirgi 7 kun urinishlari', weekCnt],
    ["O'rtacha natija (%)", avg(sumPct, pctCnt)]
  ];
  sh.getRange(4, 1, kpis.length, 2).setValues(kpis);
  sh.getRange(4, 1, kpis.length, 1).setFontWeight('bold');

  let row = 4 + kpis.length + 2;
  row = table_(sh, row, "Kunlar bo'yicha",
    ['Sana', 'Urinishlar', 'Yakunlangan', 'Talabalar', 'Noyob qurilmalar', "O'rtacha natija (%)"],
    Object.values(byDay).filter(d => d.key).sort((a, b) => a.key < b.key ? 1 : -1)
      .map(d => [d.key.split('-').reverse().join('.'), d.n, d.done, d.st.size, d.dev.size, avg(d.sum, d.cnt)]));

  row = table_(sh, row, "Talabalar bo'yicha",
    ['Familiya Ism', 'Guruh', 'Urinishlar', 'Yakunlangan', 'Fanlar soni', "O'rtacha natija (%)", 'Oxirgi faollik'],
    Object.values(byStudent).sort((a, b) => b.n - a.n)
      .map(d => d.key.concat([d.n, d.done, d.subj.size, avg(d.sum, d.cnt), fmt(d.last)])));

  row = table_(sh, row, "Guruhlar bo'yicha",
    ['Guruh', 'Talabalar', 'Urinishlar', 'Yakunlangan', "O'rtacha natija (%)"],
    Object.values(byGroup).sort((a, b) => b.n - a.n)
      .map(d => d.key.concat([d.st.size, d.n, d.done, avg(d.sum, d.cnt)])));

  row = table_(sh, row, "Yo'nalishlar bo'yicha",
    ["O'quv yili", "Ta'lim shakli", 'Kurs', "Yo'nalish", 'Semestr', 'Urinishlar', 'Talabalar', 'Noyob qurilmalar'],
    Object.values(byDir).sort((a, b) => b.n - a.n).map(d => d.key.concat([d.n, d.st.size, d.dev.size])));

  table_(sh, row, "Fanlar bo'yicha",
    ["O'quv yili", "Ta'lim shakli", 'Kurs', "Yo'nalish", 'Semestr', 'Fan', 'Urinishlar', 'Yakunlangan', "O'rtacha natija (%)"],
    Object.values(bySubject).sort((a, b) => b.n - a.n).map(d => d.key.concat([d.n, d.done, avg(d.sum, d.cnt)])));

  sh.setColumnWidth(1, 330);
  sh.setColumnWidths(2, 5, 120);
  sh.setColumnWidth(6, 280);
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
  doPost({ postData: { contents: JSON.stringify({ event: 'start', attemptId: id, deviceId: 'sinov', studentName: 'Sinov Talaba', studentGroup: 'TEST-1', year: '2026-2027', degree: 'Bakalavriat', form: 'KM', course: '1-kurs', direction: 'KM-TEST', subject: 'Sinov fani', mode: 'Imtihon', total: 35 }) } });
  doPost({ postData: { contents: JSON.stringify({ event: 'finish', attemptId: id, total: 35, correct: 30, wrong: 4, unanswered: 1, percent: 86, durationSec: 754 }) } });
}
