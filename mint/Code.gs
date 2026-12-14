/**
 * Mint Job Entry — Google Apps Script backend
 * --------------------------------------------------------------
 * วางไฟล์นี้ใน Apps Script ของ Google Sheet (ส่วนขยาย > Apps Script)
 * แล้ว Deploy เป็น Web app (Execute as: Me, Who has access: Anyone)
 *
 * คอลัมน์ใน TARGET_SHEET ต้องเรียงตาม COLUMNS ด้านล่าง (เหมือน Template Mint) ห้ามสลับ
 */

// ====== ตั้งค่า ======
// แท็บรวมที่ทุกคนบันทึกลงที่เดียวกัน (คัดลอกหัวคอลัมน์ / สี / dropdown มาจาก Template Mint)
const TARGET_SHEET = 'บันทึกรวม';
// แท็บที่ใช้ตรวจข้อมูลซ้ำ (ข้อมูลเก่าจาก Template Mint คัดลอกมาไว้ในบันทึกรวมแล้ว)
const DUP_CHECK_SHEETS = ['บันทึกรวม'];
// รายชื่อคนทำงาน (ใส่ลงคอลัมน์ Owner)
const OWNERS = ['Mint', 'Dream', 'Noey', 'Luksorn', 'jbnavi ซ้ำ'];
// เป้าต่อคน (แสดงเป็นแถบความคืบหน้า)
const TARGET_PER_OWNER = 100;
// โฟลเดอร์ Google Drive เก็บโลโก้ (ใส่ ID ของโฟลเดอร์ ถ้าว่างจะสร้าง "Job Logos" ให้อัตโนมัติ)
const LOGO_FOLDER_ID = '';
// แท็บแยกเก็บลิงก์โลโก้ (ไม่แตะลำดับคอลัมน์ของ Template Mint)
const LOGO_LOG_SHEET = 'Logo Links';
const CODE_SHEET = 'Code งาน';
// แท็บรายชื่อบริษัทที่มีใน jbnavi แล้ว: A company, B DBD ID, C ชื่ออื่น, D ลิงก์ jbnavi
const JBNAVI_SHEET = 'jbnavi';
// แท็บบันทึกประวัติ: ทุกครั้งที่บันทึกใหม่หรือแก้ไขจากหน้าเว็บ
const LOG_SHEET = 'Log';
const LOG_HEADERS = ['เวลา', 'การทำงาน', 'ผู้ทำ', 'company_id', 'แถว', 'title', 'company', 'DBD ID', 'Link', 'ช่องที่แก้'];

// ลำดับคอลัมน์ A..AD ตาม Template Mint / บันทึกรวม — ห้ามสลับ
const COLUMNS = [
  'company_id', 'title', 'job_type', 'category', 'work_style', 'province', 'salary_type',
  'salary_min', 'salary_max', 'hiring_count', 'work_detail', 'job_pr', 'work_time', 'holiday',
  'treatment', 'required_license', 'benefits', 'application_deadline', 'notice_email',
  'title_th', 'title_en', 'title_ja', 'requirement', 'company', 'link', 'dbd_id', 'phone',
  'owner', 'company_origin', 'entry_date'
];
// คอลัมน์ R-V (สีเทา) เว้นว่างเสมอ
const ALWAYS_BLANK = ['application_deadline', 'notice_email', 'title_th', 'title_en', 'title_ja'];
// รูปแบบวันที่ในคอลัมน์ วันที่ใส่ข้อมูล: วัน/เดือน/ปี (บันทึกเป็นวันที่จริง ไม่ใช่ข้อความ)
const DATE_FORMAT = 'd/m/yyyy';

// ====== Router ======
function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    switch (p.action) {
      case 'init':  return json_({ ok: true, codes: getCodes_(), owners: OWNERS, target: TARGET_PER_OWNER, stats: getStats_() });
      case 'stats': return json_({ ok: true, stats: getStats_() });
      case 'check': return json_({ ok: true, result: checkDuplicate_(p.dbd, p.link, p.exclude) });
      case 'get':   return json_(getEntry_(p.id));
      case 'jbnavi': return json_({ ok: true, result: checkJbnavi_(p.company, p.dbd) });
      case 'log':   return json_({ ok: true, log: readLog_(p.limit) });
      case 'fetch': return json_({ ok: true, data: fetchJob_(p.url) });
      default:      return json_({ ok: true, msg: 'Mint Job Entry API' });
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (body.action === 'submit') return json_(submit_(body));
    if (body.action === 'update') return json_(update_(body));
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ====== Code lists (จากแท็บ Code งาน) ======
function getCodes_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CODE_SHEET);
  const rows = sh.getDataRange().getValues().slice(1);
  const out = {};
  rows.forEach(function (r) {
    const col = String(r[0] || '').trim();
    const code = String(r[1] || '').trim();
    if (!col || !code) return;
    (out[col] = out[col] || []).push({ code: code, en: String(r[2] || ''), th: String(r[3] || ''), ja: String(r[4] || '') });
  });
  return out;
}

// ====== Normalizers ======
function normDbd_(v) { return String(v || '').replace(/\D/g, ''); }
function normLink_(v) {
  let s = String(v || '').trim().toLowerCase();
  if (!s) return '';
  s = s.replace(/^https?:\/\//, '').replace(/^www\./, '');
  s = s.split('#')[0].split('?')[0].replace(/\/+$/, '');
  s = s.replace(/\/(th|en)\/job\//, '/job/'); // jobthai th/en ให้ถือเป็นลิงก์เดียวกัน
  return s;
}
function validDbd_(d) {
  if (!/^\d{13}$/.test(d)) return false;
  let t = 0;
  for (let i = 0; i < 12; i++) t += Number(d[i]) * (13 - i);
  return (11 - (t % 11)) % 10 === Number(d[12]);
}

// ====== Duplicate check ======
function checkDuplicate_(dbd, link, excludeRow) {
  const d = normDbd_(dbd), l = normLink_(link);
  const res = { dbd: [], link: [] };
  if (!d && !l) return res;
  const ss = SpreadsheetApp.getActive();
  const iTitle = COLUMNS.indexOf('title'), iCompany = COLUMNS.indexOf('company'), iLink = COLUMNS.indexOf('link'),
        iDbd = COLUMNS.indexOf('dbd_id'), iOwner = COLUMNS.indexOf('owner'), iDate = COLUMNS.indexOf('entry_date');
  DUP_CHECK_SHEETS.forEach(function (name) {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, COLUMNS.length).getDisplayValues();
    vals.forEach(function (r, i) {
      if (!String(r[iTitle]).trim() && !String(r[iOwner]).trim()) return; // แถวที่ยังไม่ได้บันทึกจริง
      if (excludeRow && name === TARGET_SHEET && i + 2 === Number(excludeRow)) return; // แถวที่กำลังแก้ไขเอง
      const hit = { sheet: name, row: i + 2, title: r[iTitle], company: r[iCompany], owner: r[iOwner], date: r[iDate] };
      if (d && normDbd_(r[iDbd]) === d) res.dbd.push(hit);
      if (l && normLink_(r[iLink]) === l) res.link.push(hit);
    });
  });
  return res;
}

// ====== เช็กกับรายชื่อใน jbnavi ======
// ตัดคำทั่วไปออกก่อนเทียบชื่อ (Co., Ltd. / จำกัด / (Thailand) / ตัวพิมพ์ / เว้นวรรค / เครื่องหมาย)
function normName_(v) {
  let s = String(v || '').toLowerCase();
  s = s.replace(/บริษัท|บจก\.?|บมจ\.?|ห้างหุ้นส่วนจำกัด|หจก\.?|จำกัด|\(?มหาชน\)?|\(?ประเทศไทย\)?/g, ' ');
  s = s.replace(/\b(co|company|ltd|limited|corporation|corp|inc|public|pcl|plc|thailand|the)\b\.?/g, ' ');
  return s.replace(/[^0-9a-z\u0E00-\u0E7F\u3040-\u30FF\u4E00-\u9FFF]+/g, '');
}
// คืนรายการที่ตรง: match = 'dbd' (เลข DBD ตรง) | 'name' (ชื่อตรงกัน) | 'similar' (ชื่อหนึ่งอยู่ในอีกชื่อ)
function checkJbnavi_(company, dbd) {
  const sh = SpreadsheetApp.getActive().getSheetByName(JBNAVI_SHEET);
  const out = { hits: [], total: 0 };
  if (!sh || sh.getLastRow() < 2) return out;
  const d = normDbd_(dbd), n = normName_(company);
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues();
  vals.forEach(function (r, i) {
    if (!String(r[0]).trim() && !String(r[1]).trim()) return;
    out.total++;
    const hit = { row: i + 2, company: r[0], dbd: normDbd_(r[1]), alias: r[2], link: r[3] };
    if (d.length === 13 && hit.dbd === d) { hit.match = 'dbd'; out.hits.push(hit); return; }
    if (n.length < 2) return;
    const names = [normName_(r[0]), normName_(r[2])].filter(function (x) { return x.length >= 2; });
    if (names.some(function (x) { return x === n; })) { hit.match = 'name'; out.hits.push(hit); return; }
    if (names.some(function (x) { const a = x.length < n.length ? x : n, b = x.length < n.length ? n : x; return a.length >= 6 && b.indexOf(a) >= 0; })) {
      hit.match = 'similar'; out.hits.push(hit);
    }
  });
  const rank = { dbd: 0, name: 1, similar: 2 };
  out.hits.sort(function (a, b) { return rank[a.match] - rank[b.match]; });
  out.hits = out.hits.slice(0, 10);
  return out;
}

// ====== Stats (นับจำนวน) ======
function getStats_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TARGET_SHEET);
  const tz = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'd/M/yyyy');
  const stats = { today: today, total: 0, todayTotal: 0, byOwner: {} };
  OWNERS.forEach(function (o) { stats.byOwner[o] = { total: 0, today: 0 }; });
  if (!sh || sh.getLastRow() < 2) return stats;
  const iOwner = COLUMNS.indexOf('owner') + 1, iDate = COLUMNS.indexOf('entry_date') + 1;
  const n = sh.getLastRow() - 1;
  const owners = sh.getRange(2, iOwner, n, 1).getDisplayValues();
  const dates = sh.getRange(2, iDate, n, 1).getValues();
  const titles = sh.getRange(2, COLUMNS.indexOf('title') + 1, n, 1).getDisplayValues();
  for (let i = 0; i < n; i++) {
    if (!titles[i][0] && !owners[i][0]) continue;
    const o = String(owners[i][0] || '').trim() || '(ไม่ระบุ)';
    const dv = dates[i][0];
    const ds = dv instanceof Date ? Utilities.formatDate(dv, tz, 'd/M/yyyy') : String(dv || '').trim();
    const isToday = ds === today;
    if (!stats.byOwner[o]) stats.byOwner[o] = { total: 0, today: 0 };
    stats.byOwner[o].total++; stats.total++;
    if (isToday) { stats.byOwner[o].today++; stats.todayTotal++; }
  }
  stats.nextId = findNextRow_(sh).id;
  return stats;
}

// ====== แถวถัดไป (ไล่ company_id ต่อกันทั้งทีม) ======
// แถวที่มี title หรือ Owner = บันทึกแล้ว
// บันทึกใหม่ลงแถวถัดจากบันทึกล่าสุด ข้ามแถวที่มีข้อมูลค้างอยู่ (เช่น มีแค่ DBD) เพื่อไม่เขียนทับ
function findNextRow_(sh) {
  const last = sh.getLastRow();
  const n = Math.max(last - 1, 0);
  let lastUsed = 1, rows = [];
  if (n > 0) {
    rows = sh.getRange(2, 1, n, COLUMNS.length).getDisplayValues();
    const iTitle = COLUMNS.indexOf('title'), iOwner = COLUMNS.indexOf('owner');
    rows.forEach(function (r, i) { if (String(r[iTitle]).trim() || String(r[iOwner]).trim()) lastUsed = i + 2; });
  }
  for (let row = lastUsed + 1; ; row++) {
    const r = rows[row - 2];
    if (r && r.slice(1).join('').trim()) continue; // มีข้อมูลบางช่องอยู่แล้ว ข้าม
    // company_id = เลขที่มีอยู่ในคอลัมน์ A ของแถวนั้น ถ้าไม่มีใช้ เลขแถว - 1
    const id = r && String(r[0]).trim() ? String(r[0]).trim() : String(row - 1);
    return { row: row, id: id };
  }
}

// ====== Submit ======
function submit_(body) {
  const f = body.data || {};
  const owner = String(f.owner || '').trim();
  if (!owner) return { ok: false, error: 'กรุณาเลือกชื่อผู้กรอก (Owner)' };
  if (!String(f.title || '').trim()) return { ok: false, error: 'กรุณากรอก title' };
  if (!String(f.company || '').trim()) return { ok: false, error: 'กรุณากรอกชื่อบริษัท' };
  const dbd = normDbd_(f.dbd_id);
  if (dbd && !validDbd_(dbd)) return { ok: false, error: 'เลข DBD ไม่ถูกต้อง (ต้องเป็น 13 หลักและผ่าน checksum)' };

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    // ตรวจซ้ำอีกครั้งตอนบันทึก (กันคนกดพร้อมกัน)
    const dup = checkDuplicate_(dbd, f.link);
    if (dup.link.length) return { ok: false, duplicate: dup, error: 'ลิงก์นี้มีในชีตแล้ว' };
    if (dup.dbd.length && !body.allowDbdDuplicate) return { ok: false, duplicate: dup, error: 'เลข DBD นี้มีในชีตแล้ว' };

    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(TARGET_SHEET);
    const tz = Session.getScriptTimeZone();

    // แถวถัดไปต่อจากบันทึกล่าสุด
    const slot = findNextRow_(sh);

    const rec = {};
    COLUMNS.forEach(function (c) { rec[c] = f[c] == null ? '' : String(f[c]); });
    ALWAYS_BLANK.forEach(function (c) { rec[c] = ''; });
    rec.company_id = String(slot.id);
    rec.dbd_id = dbd;
    rec.owner = owner;
    rec.entry_date = Utilities.formatDate(new Date(), tz, 'd/M/yyyy');

    const r = slot.row;
    writeRow_(sh, r, rec, todayDate_());
    log_('บันทึกใหม่', owner, rec, r, '');

    // โลโก้
    let logo = null;
    try {
      if (body.logo && body.logo.data) logo = saveLogoBase64_(body.logo, rec);
      else if (body.logoUrl) logo = saveLogoFromUrl_(body.logoUrl, rec);
      if (logo) logLogo_(rec, logo);
    } catch (le) {
      logo = { error: String(le && le.message || le) };
    }

    return { ok: true, row: r, company_id: rec.company_id, logo: logo, stats: getStats_() };
  } finally {
    lock.releaseLock();
  }
}

// เขียนทั้งแถวเป็น text (กันเลข DBD / 0 นำหน้าหาย) ยกเว้นวันที่ เขียนเป็นวันที่จริง รูปแบบ DATE_FORMAT
function writeRow_(sh, r, rec, dateValue) {
  const iDate = COLUMNS.indexOf('entry_date');
  const row = COLUMNS.map(function (c) { return rec[c]; });
  const range = sh.getRange(r, 1, 1, COLUMNS.length);
  range.setNumberFormat('@');
  range.setValues([row]);
  const dc = sh.getRange(r, iDate + 1);
  dc.setNumberFormat(DATE_FORMAT);
  dc.setValue(dateValue);
}
// วันนี้ (เวลา 00:00 ตามเขตเวลาของสคริปต์)
function todayDate_() {
  const tz = Session.getScriptTimeZone();
  const p = Utilities.formatDate(new Date(), tz, 'yyyy-M-d').split('-');
  return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
}

// ====== แก้ไขรายการเดิม ======
// หาแถวจาก company_id (คอลัมน์ A)
function findRowById_(sh, id) {
  id = String(id || '').trim();
  if (!id || sh.getLastRow() < 2) return 0;
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]).trim() === id) return i + 2;
  return 0;
}
function getEntry_(id) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TARGET_SHEET);
  const r = findRowById_(sh, id);
  if (!r) return { ok: false, error: 'ไม่พบ company_id ' + id };
  const vals = sh.getRange(r, 1, 1, COLUMNS.length).getDisplayValues()[0];
  const data = {};
  COLUMNS.forEach(function (c, i) { data[c] = vals[i]; });
  if (!String(data.title).trim() && !String(data.owner).trim()) return { ok: false, error: 'company_id ' + id + ' ยังไม่มีข้อมูล' };
  return { ok: true, row: r, data: data };
}
function update_(body) {
  const f = body.data || {};
  const id = String(body.id || '').trim();
  if (!String(f.title || '').trim()) return { ok: false, error: 'กรุณากรอก title' };
  if (!String(f.company || '').trim()) return { ok: false, error: 'กรุณากรอกชื่อบริษัท' };
  const dbd = normDbd_(f.dbd_id);
  if (dbd && !validDbd_(dbd)) return { ok: false, error: 'เลข DBD ไม่ถูกต้อง (ต้องเป็น 13 หลักและผ่าน checksum)' };

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(TARGET_SHEET);
    const r = findRowById_(sh, id);
    if (!r) return { ok: false, error: 'ไม่พบ company_id ' + id + ' ในชีต' };

    const dup = checkDuplicate_(dbd, f.link, r);
    if (dup.link.length) return { ok: false, duplicate: dup, error: 'ลิงก์นี้มีในแถวอื่นแล้ว' };
    if (dup.dbd.length && !body.allowDbdDuplicate) return { ok: false, duplicate: dup, error: 'เลข DBD นี้มีในแถวอื่นแล้ว' };

    // คงค่าเดิม: company_id, Owner, วันที่ใส่ข้อมูล
    const old = sh.getRange(r, 1, 1, COLUMNS.length).getValues()[0];
    const oldDisp = sh.getRange(r, 1, 1, COLUMNS.length).getDisplayValues()[0];
    const rec = {};
    COLUMNS.forEach(function (c) { rec[c] = f[c] == null ? '' : String(f[c]); });
    ALWAYS_BLANK.forEach(function (c) { rec[c] = oldDisp[COLUMNS.indexOf(c)]; });
    rec.company_id = oldDisp[0];
    rec.owner = oldDisp[COLUMNS.indexOf('owner')] || String(f.owner || '');
    rec.dbd_id = dbd;
    const oldDate = old[COLUMNS.indexOf('entry_date')];
    rec.entry_date = oldDisp[COLUMNS.indexOf('entry_date')];
    writeRow_(sh, r, rec, oldDate instanceof Date ? oldDate : (parseDmy_(oldDate) || oldDate));
    const changed = COLUMNS.filter(function (c, i) {
      if (c === 'entry_date' || c === 'company_id') return false;
      const norm = function (v) { return String(v == null ? '' : v).replace(/\r/g, '').trim(); };
      return norm(oldDisp[i]) !== norm(rec[c]);
    });
    log_('แก้ไข', String(f.owner || '').trim() || rec.owner, rec, r, changed.length ? changed.join(', ') : '(ไม่มีช่องที่เปลี่ยน)');

    let logo = null;
    try {
      if (body.logo && body.logo.data) { logo = saveLogoBase64_(body.logo, rec); logLogo_(rec, logo); }
    } catch (le) { logo = { error: String(le && le.message || le) }; }

    return { ok: true, row: r, company_id: rec.company_id, logo: logo, stats: getStats_() };
  } finally {
    lock.releaseLock();
  }
}
// "11/12/2026" (วัน/เดือน/ปี) → Date
function parseDmy_(s) {
  const m = String(s || '').trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1])) : null;
}

// ====== Log ======
function logSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(LOG_SHEET);
    sh.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
// บันทึก 1 แถวลง Log (ถ้าบันทึก log ไม่สำเร็จ จะไม่ทำให้การบันทึกข้อมูลหลักล้ม)
function log_(action, who, rec, row, changed) {
  try {
    const sh = logSheet_();
    const r = sh.getLastRow() + 1;
    const range = sh.getRange(r, 1, 1, LOG_HEADERS.length);
    range.setNumberFormat('@');
    range.setValues([[
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'd/M/yyyy HH:mm:ss'),
      action, who || '', rec.company_id || '', String(row || ''), rec.title || '', rec.company || '',
      rec.dbd_id || '', rec.link || '', changed || ''
    ]]);
  } catch (e) {}
}
// อ่าน Log ล่าสุด (ใหม่สุดก่อน)
function readLog_(limit) {
  const sh = SpreadsheetApp.getActive().getSheetByName(LOG_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const n = Math.min(Math.max(Number(limit) || 300, 1), 2000);
  const last = sh.getLastRow();
  const start = Math.max(2, last - n + 1);
  const vals = sh.getRange(start, 1, last - start + 1, LOG_HEADERS.length).getDisplayValues();
  return vals.reverse().map(function (r) {
    return { time: r[0], action: r[1], who: r[2], id: r[3], row: r[4], title: r[5], company: r[6], dbd: r[7], link: r[8], changed: r[9] };
  });
}

// ====== Logo → Google Drive ======
function logoFolder_() {
  if (LOGO_FOLDER_ID) return DriveApp.getFolderById(LOGO_FOLDER_ID);
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('LOGO_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const folder = DriveApp.createFolder('Job Logos');
  props.setProperty('LOGO_FOLDER_ID', folder.getId());
  return folder;
}
function logoName_(rec, ext) {
  const safe = String(rec.company || 'company').replace(/[\\\/:*?"<>|\n\r]+/g, ' ').trim().slice(0, 80);
  return (rec.dbd_id ? rec.dbd_id + '_' : '') + safe + (ext ? '.' + ext : '');
}
function saveLogoBase64_(logo, rec) {
  const mime = logo.mime || 'image/png';
  const ext = (mime.split('/')[1] || 'png').replace('jpeg', 'jpg').replace('svg+xml', 'svg');
  const blob = Utilities.newBlob(Utilities.base64Decode(logo.data), mime, logoName_(rec, ext));
  const file = logoFolder_().createFile(blob);
  return { id: file.getId(), url: file.getUrl(), name: file.getName() };
}
function saveLogoFromUrl_(url, rec) {
  const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
  if (resp.getResponseCode() >= 400) throw new Error('โหลดโลโก้จากลิงก์ไม่ได้ (' + resp.getResponseCode() + ')');
  const blob = resp.getBlob();
  const mime = blob.getContentType() || 'image/png';
  if (!/^image\//.test(mime)) throw new Error('ลิงก์โลโก้ไม่ใช่ไฟล์รูป');
  const ext = (mime.split('/')[1] || 'png').replace('jpeg', 'jpg').replace('svg+xml', 'svg');
  blob.setName(logoName_(rec, ext));
  const file = logoFolder_().createFile(blob);
  return { id: file.getId(), url: file.getUrl(), name: file.getName() };
}
function logLogo_(rec, logo) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(LOGO_LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(LOGO_LOG_SHEET);
    sh.appendRow(['DBD ID', 'company', 'Owner', 'company_id', 'วันที่', 'ไฟล์', 'ลิงก์โลโก้']);
    sh.setFrozenRows(1);
  }
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, 7).setNumberFormat('@')
    .setValues([[rec.dbd_id, rec.company, rec.owner, rec.company_id, rec.entry_date, logo.name, logo.url]]);
}

// ====== Auto-fill จากลิงก์ ======
function fetchJob_(url) {
  if (!/^https?:\/\//i.test(url || '')) throw new Error('ลิงก์ไม่ถูกต้อง');
  const resp = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true, followRedirects: true,
    headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36', 'Accept-Language': 'th,en;q=0.8' }
  });
  if (resp.getResponseCode() >= 400) throw new Error('เปิดลิงก์ไม่ได้ (HTTP ' + resp.getResponseCode() + ')');
  const html = resp.getContentText('UTF-8');
  const out = {};

  // 1) JSON-LD JobPosting (เว็บหางานส่วนใหญ่มี เช่น JobThai, JobsDB, LinkedIn)
  const job = findJobPosting_(html);
  if (job) {
    out.title = clean_(job.title);
    const org = job.hiringOrganization || {};
    out.company = clean_(typeof org === 'string' ? org : org.name);
    if (org.logo) out.logoUrl = typeof org.logo === 'string' ? org.logo : (org.logo.url || '');
    out.work_detail = htmlToText_(job.description || job.responsibilities || '');
    out.requirement = htmlToText_(job.qualifications || job.skills || job.experienceRequirements || job.educationRequirements || '');
    out.treatment = htmlToText_(job.jobBenefits || '');
    out.work_time = clean_(job.workHours || '');
    out.hiring_count = clean_(job.totalJobOpenings || job.numberOfOpenings || '');
    const sal = job.baseSalary || job.estimatedSalary;
    if (sal) {
      const v = sal.value || sal;
      const min = v.minValue != null ? v.minValue : v.value;
      const max = v.maxValue;
      if (min != null && min !== '') out.salary_min = fmtNum_(min);
      if (max != null && max !== '' && String(max) !== String(min)) out.salary_max = fmtNum_(max);
      const unit = String(v.unitText || sal.unitText || '').toUpperCase();
      out.salary_type = { MONTH: 'monthly', YEAR: 'annual', DAY: 'daily', HOUR: 'daily' }[unit] || '';
    }
    const emp = [].concat(job.employmentType || []).join(' ').toUpperCase();
    if (/PART/.test(emp)) { out.work_style = 'IF04'; out.job_type = 'part_time'; }
    else if (/INTERN/.test(emp)) { out.job_type = 'internship'; }
    else if (/CONTRACT|TEMPORARY/.test(emp)) out.work_style = 'IF02';
    else if (/FULL/.test(emp)) out.work_style = 'IF01';
    if (/TELECOMMUTE/i.test(String(job.jobLocationType || ''))) out.work_style = 'IF07';
    const locs = [].concat(job.jobLocation || []);
    const addr = locs.map(function (l) { const a = (l && l.address) || {}; return [a.addressRegion, a.addressLocality, a.streetAddress].join(' '); }).join(' ');
    out.province = matchProvince_(addr);
    if (org.telephone) out.phone = clean_(org.telephone);
  }

  // 2) Fallback: meta tags
  if (!out.title) out.title = clean_(meta_(html, 'og:title') || (html.match(/<title[^>]*>([\s\S]*?)<\/title>/i) || [])[1]);
  if (!out.logoUrl) out.logoUrl = meta_(html, 'og:image') || '';
  if (!out.work_detail) out.work_detail = clean_(meta_(html, 'og:description') || meta_(html, 'description'));

  // 3) หาเบอร์โทร / จังหวัด จากข้อความหน้าเว็บ
  const text = htmlToText_(html.replace(/<script[\s\S]*?<\/script>|<style[\s\S]*?<\/style>/gi, ' '));
  if (!out.phone) {
    const ph = text.match(/(?<![\d-])(?:\+66[\s-]?|0)\d{1,2}[\s-]?\d{3}[\s-]?\d{3,4}(?![\d])(?:\s*(?:ต่อ|ext\.?)\s*\d+(?:\s*,\s*\d{2,4})*)?/g);
    if (ph) out.phone = uniq_(ph.map(function (s) { return s.trim(); })).slice(0, 3).join(', ');
  }
  if (!out.province) out.province = matchProvince_(text.slice(0, 20000), true);
  const dbd = text.match(/\b0\d{12}\b/);
  if (dbd && validDbd_(dbd[0])) out.dbd_id = dbd[0];

  if (/[ぁ-んァ-ン]|ญี่ปุ่น|japan|nippon/i.test(out.company || '')) out.japanese_hint = true;
  Object.keys(out).forEach(function (k) { if (out[k] === '' || out[k] == null) delete out[k]; });
  return out;
}

function findJobPosting_(html) {
  const re = /<script[^>]*type=["']application\/ld\+json["'][^>]*>([\s\S]*?)<\/script>/gi;
  let m;
  while ((m = re.exec(html))) {
    try {
      const found = walkFind_(JSON.parse(m[1].trim()));
      if (found) return found;
    } catch (e) {}
  }
  return null;
}
function walkFind_(o) {
  if (!o || typeof o !== 'object') return null;
  if (Array.isArray(o)) { for (let i = 0; i < o.length; i++) { const f = walkFind_(o[i]); if (f) return f; } return null; }
  const t = [].concat(o['@type'] || []).join(',');
  if (/JobPosting/i.test(t)) return o;
  if (o['@graph']) return walkFind_(o['@graph']);
  return null;
}
function meta_(html, name) {
  const re1 = new RegExp('<meta[^>]+(?:property|name)=["\']' + name + '["\'][^>]*content=["\']([^"\']*)["\']', 'i');
  const re2 = new RegExp('<meta[^>]+content=["\']([^"\']*)["\'][^>]*(?:property|name)=["\']' + name + '["\']', 'i');
  const m = html.match(re1) || html.match(re2);
  return m ? decode_(m[1]) : '';
}
function decode_(s) {
  return String(s || '').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
    .replace(/&#39;|&apos;/g, "'").replace(/&nbsp;/g, ' ')
    .replace(/&#(\d+);/g, function (_, n) { return String.fromCharCode(Number(n)); })
    .replace(/&#x([0-9a-f]+);/gi, function (_, n) { return String.fromCharCode(parseInt(n, 16)); });
}
function htmlToText_(h) {
  if (Array.isArray(h)) h = h.join('\n');
  if (typeof h === 'object' && h) h = h.description || h.name || '';
  let s = String(h || '');
  s = s.replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|li|h\d|tr)>/gi, '\n').replace(/<li[^>]*>/gi, '- ');
  s = decode_(s.replace(/<[^>]+>/g, ''));
  return s.split('\n').map(function (l) { return l.replace(/\s+/g, ' ').trim(); }).filter(String).join('\n');
}
function clean_(s) { return decode_(String(s == null ? '' : s)).replace(/\s+/g, ' ').trim(); }
function fmtNum_(n) { const x = Number(String(n).replace(/,/g, '')); return isNaN(x) ? String(n) : x.toLocaleString('en-US'); }
function uniq_(a) { return a.filter(function (x, i) { return a.indexOf(x) === i; }); }
function matchProvince_(text, strict) {
  if (!text) return '';
  const list = (getCodes_().province || []);
  const t = String(text);
  const tl = t.toLowerCase();
  const esc = function (x) { return x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); };
  // ชื่อยาวก่อน (กัน "นครปฐม" ชนกับชื่อที่สั้นกว่า)
  const sorted = list.slice().sort(function (a, b) { return b.th.length - a.th.length; });
  // 1) รูปแบบ "จังหวัดxxx" / "จ.xxx" แม่นที่สุด
  for (let i = 0; i < sorted.length; i++) {
    if (sorted[i].th && new RegExp('(จังหวัด|จ\\.)\\s*' + esc(sorted[i].th)).test(t)) return sorted[i].code;
  }
  if (/กรุงเทพ|bangkok|กทม/i.test(t)) return 'bangkok';
  // 2) ชื่อจังหวัดเฉยๆ (ข้ามชื่อที่เป็นคำทั่วไป เมื่อ strict)
  const risky = ['เลย', 'ตาก', 'น่าน', 'ตรัง', 'ตราด', 'แพร่', 'สตูล', 'ยะลา'];
  for (let i = 0; i < sorted.length; i++) {
    const p = sorted[i];
    if (p.th && t.indexOf(p.th) >= 0 && !(strict && risky.indexOf(p.th) >= 0)) return p.code;
    if (p.en && new RegExp('\\b' + esc(p.en.toLowerCase()) + '\\b').test(tl) && !(strict && p.en.length <= 5)) return p.code;
  }
  return '';
}

// ใช้ทดสอบใน editor: เลือกฟังก์ชันนี้แล้วกด Run เพื่อขอสิทธิ์ครั้งแรก
function testSetup() {
  Logger.log(JSON.stringify(getStats_()));
  Logger.log(logoFolder_().getUrl());
  Logger.log(UrlFetchApp.fetch('https://www.google.com').getResponseCode());
}
