/**
 * دریافت خودکار نتیجه‌ی مسابقه‌ی اعشار در Google Sheet
 *
 * راه‌اندازی (یک بار):
 *  1) یک Google Sheet خالی بسازید. از منوی Extensions گزینه‌ی Apps Script را بزنید.
 *  2) همه‌ی کد پیش‌فرض را پاک کنید و این فایل را کامل بچسبانید.
 *  3) پایین، به‌جای CHANGE-ME-1234 یک رمز برای خودتان بنویسید (بهتر است انگلیسی و عدد باشد).
 *  4) Deploy ← New deployment ← نوع Web app را انتخاب کنید.
 *       Execute as: Me
 *       Who has access: Anyone
 *     بعد Deploy بزنید و اجازه‌ها را تأیید کنید. آدرسی که به /exec ختم می‌شود را کپی کنید.
 *  5) آن آدرس را در بالای index.html به‌جای window.SUBMIT_URL='' بگذارید.
 *
 * اگر بعداً این کد را عوض کردید: Deploy ← Manage deployments ← مداد ← Version: New version ← Deploy.
 */

const TEACHER_KEY = 'CHANGE-ME-1234';   // رمز معلم؛ فقط با این رمز می‌شود نتیجه‌ها را از آدرس خواند
const SHEET_NAME = 'نتایج';

/* ---- از اینجا به بعد دست نزنید ---- */
const COLS = ["نام", "نام خانوادگی", "کلاس", "زمان ورود", "زمان پایان مسابقه", "زمان ثبت پاسخ", "شناسه سؤال", "ماجرا", "شماره سؤال", "نوع سؤال", "متن سؤال", "جواب درست", "پاسخ نهایی", "همه‌ی پاسخ‌ها", "درست؟", "درست در بار اول؟", "تعداد تلاش", "کارت کمک", "دیدن حل", "ثانیه تا اولین پاسخ", "ثانیه فعال تا پایان", "امتیاز پایه", "امتیاز سرعت", "امتیاز سؤال", "کد بررسی"];
const NUM_COLS = [7, 8, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23];   // ستون‌های عددی (۰ پایه)
const TEXT_RANGES = [[1, 7], [10, 5], [25, 1]];                     // ستون‌های متنی (شروع از ۱، تعداد)
const MAX_BODY = 300000, MAX_ROWS = 200, MAX_CELL = 600;

function doPost(e) {
  try {
    const body = (e && e.postData && e.postData.contents) || '';
    if (!body || body.length > MAX_BODY) return json_({ ok: false, error: 'size' });
    const parsed = parse_(body);
    if (parsed.error) return json_({ ok: false, error: parsed.error });
    if (!parsed.rows.length) return json_({ ok: false, error: 'empty' });
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) return json_({ ok: false, busy: true });
    try {
      const r = upsert_(parsed.rows);
      return json_({ ok: true, added: r.added, updated: r.updated });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doGet(e) {
  const key = e && e.parameter && e.parameter.key;
  if (!key) return text_('اسکریپت آماده است و منتظر نتیجه‌ی بچه‌ها است.');
  if (TEACHER_KEY === 'CHANGE-ME-1234') return text_('forbidden: first change TEACHER_KEY in the script');
  if (key !== TEACHER_KEY) return text_('forbidden');
  return text_(exportCsv_());
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function text_(s) {
  return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.TEXT);
}

function unwrap_(s) {
  const m = /^="([\s\S]*)"$/.exec(s);
  return m ? m[1].replace(/""/g, '"') : s;
}

function parse_(body) {
  let t = String(body).replace(/^﻿/, '');
  t = t.replace(/^sep=[^\r\n]*\r?\n/i, '');
  const grid = Utilities.parseCsv(t);
  if (!grid.length) return { error: 'empty' };
  const hdr = grid[0].map(function (h) { return String(h).trim(); });
  if (hdr.length !== COLS.length || COLS.some(function (c, i) { return c !== hdr[i]; })) return { error: 'format' };
  const rows = [];
  for (const r of grid.slice(1)) {
    if (rows.length >= MAX_ROWS) break;
    if (r.length !== COLS.length) continue;
    const cells = [];
    let bad = false;
    for (let i = 0; i < COLS.length; i++) {
      let v = unwrap_(String(r[i]));
      if (NUM_COLS.indexOf(i) >= 0) {
        const n = Number(v);
        if (v === '' || !isFinite(n)) { bad = true; break; }
        cells.push(n);
      } else {
        v = v.replace(/[\u0000-\u001f\u007f]+/g, ' ').trim();
        cells.push(v.length > MAX_CELL ? v.slice(0, MAX_CELL) : v);
      }
    }
    if (bad || !cells[0] || !cells[1] || !/^M\d{1,2}-\d{1,3}$/.test(cells[6])) continue;
    rows.push(cells);
  }
  return { rows: rows };
}

function key_(r) {
  return [r[0], r[1], r[2], r[6]].map(function (x) { return String(x).toLowerCase(); }).join('|');
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() < 1) {
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold').setBackground('#14213d').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
  }
  return sh;
}

function setTextFormat_(sh, row, n) {
  TEXT_RANGES.forEach(function (g) { sh.getRange(row, g[0], n, g[1]).setNumberFormat('@'); });
}

function upsert_(rows) {
  const sh = sheet_();
  const last = sh.getLastRow();
  const existing = last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : [];
  const at = new Map();
  existing.forEach(function (r, i) { at.set(key_(r), i); });
  const add = [];
  let updated = 0;
  for (const row of rows) {
    const k = key_(row);
    if (at.has(k)) {
      const i = at.get(k);
      if (i >= 0 && String(existing[i][COLS.length - 1]) !== String(row[COLS.length - 1])) {
        sh.getRange(i + 2, 1, 1, COLS.length).setValues([row]);
        updated++;
      }
    } else {
      at.set(k, -1);
      add.push(row);
    }
  }
  if (add.length) {
    const start = Math.max(sh.getLastRow(), 1) + 1;
    const need = start + add.length - 1 - sh.getMaxRows();
    if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need + 200);
    setTextFormat_(sh, start, add.length);
    sh.getRange(start, 1, add.length, COLS.length).setValues(add);
  }
  return { added: add.length, updated: updated };
}

function csvField_(v) {
  const s = String(v == null ? '' : v);
  return /[",\n\r;]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}

function exportCsv_() {
  const sh = sheet_();
  const last = sh.getLastRow();
  const tz = Session.getScriptTimeZone();
  const out = [COLS.map(csvField_).join(',')];
  if (last > 1) {
    sh.getRange(2, 1, last - 1, COLS.length).getValues().forEach(function (r) {
      out.push(r.map(function (v) {
        if (v instanceof Date) v = Utilities.formatDate(v, tz, 'yyyy-MM-dd HH:mm:ss');
        return csvField_(v);
      }).join(','));
    });
  }
  return out.join('\r\n') + '\r\n';
}
