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
 * "Urinishlar" va "Hisobot" varaqlari birinchi ma'lumot kelganda avtomatik yaratiladi.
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
  if (!ss.getSheetByName(SHEET_REPORT)) buildReport_(ss);
  return sh;
}

/**
 * Jadval tili (masalan, rus yoki o'zbek) formulalarda vergul o'rniga nuqtali vergul talab qilishi mumkin.
 * Shu sababli ajratuvchi belgi avval sinab aniqlanadi.
 */
function argSep_(ss) {
  const sh = ss.insertSheet('__sinov__');
  try {
    const c = sh.getRange('A1');
    c.setFormula('=SUM(1,2)');
    SpreadsheetApp.flush();
    return c.getValue() === 3 ? ',' : ';';
  } catch (e) {
    return ';';
  } finally {
    ss.deleteSheet(sh);
  }
}

/** Formuladagi vergullarni (qo'shtirnoq ichidagilaridan tashqari) kerakli ajratuvchiga almashtiradi. */
function fx_(f, sep) {
  if (sep === ',') return f;
  let out = '', inStr = false;
  for (const ch of f) {
    if (ch === '"') inStr = !inStr;
    out += (!inStr && ch === ',') ? sep : ch;
  }
  return out;
}

/** "Hisobot" varag'ini o'chirib, qaytadan quradi. Muharrirda tanlab "Run" bosing. */
function hisobotniQaytaQurish() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const old = ss.getSheetByName(SHEET_REPORT);
  if (old) ss.deleteSheet(old);
  buildReport_(ss);
}

function buildReport_(ss) {
  const sep = argSep_(ss);
  const r = ss.insertSheet(SHEET_REPORT, 0);
  const U = SHEET_ATTEMPTS;
  r.getRange('A1').setValue("Test urinishlari — umumiy hisobot").setFontSize(14).setFontWeight('bold');
  const kpis = [
    ['Jami urinishlar', `=COUNTA(${U}!S2:S)`],
    ['Yakunlangan', `=COUNTIF(${U}!B2:B,"Yakunlangan")`],
    ['Yakunlanmagan (tashlab ketilgan)', `=COUNTIF(${U}!B2:B,"Boshlangan")`],
    ['Noyob qurilmalar (taxminiy odamlar soni)', `=COUNTUNIQUE(${U}!R2:R)`],
    ['Bugungi urinishlar', `=COUNTIFS(${U}!A2:A,">="&TODAY())`],
    ['Bugungi noyob qurilmalar', `=IFERROR(COUNTUNIQUE(FILTER(${U}!R2:R,${U}!A2:A>=TODAY())),0)`],
    ['Oxirgi 7 kun urinishlari', `=COUNTIFS(${U}!A2:A,">="&(TODAY()-6))`],
    ["O'rtacha natija (%)", `=IFERROR(ROUND(AVERAGEIF(${U}!B2:B,"Yakunlangan",${U}!O2:O),1),0)`]
  ];
  kpis.forEach((row, i) => {
    r.getRange(3 + i, 1).setValue(row[0]);
    r.getRange(3 + i, 2).setFormula(fx_(row[1], sep));
  });
  r.getRange(3, 1, kpis.length, 1).setFontWeight('bold');

  r.getRange('D2').setValue("Kunlar bo'yicha").setFontWeight('bold');
  r.getRange('D3').setFormula(fx_(`=IFERROR(QUERY(${U}!A2:S,"select toDate(A), count(S), avg(O) where S is not null group by toDate(A) order by toDate(A) desc label toDate(A) 'Sana', count(S) 'Urinishlar', avg(O) 'O''rtacha %'",0),"Hozircha ma'lumot yo'q")`, sep));

  r.getRange('H2').setValue("Fanlar bo'yicha").setFontWeight('bold');
  r.getRange('H3').setFormula(fx_(`=IFERROR(QUERY(${U}!A2:S,"select G, I, count(S), avg(O) where S is not null group by G, I order by count(S) desc label G 'Yo''nalish', I 'Fan', count(S) 'Urinishlar', avg(O) 'O''rtacha %'",0),"Hozircha ma'lumot yo'q")`, sep));

  r.getRange('M2').setValue("Yo'nalishlar bo'yicha").setFontWeight('bold');
  r.getRange('M3').setFormula(fx_(`=IFERROR(QUERY(${U}!A2:S,"select C, E, F, G, count(S) where S is not null group by C, E, F, G order by count(S) desc label C 'O''quv yili', E 'Shakl', F 'Kurs', G 'Yo''nalish', count(S) 'Urinishlar'",0),"Hozircha ma'lumot yo'q")`, sep));

  r.setColumnWidth(1, 300);
  r.setColumnWidth(9, 260);
  r.setFrozenRows(2);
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
