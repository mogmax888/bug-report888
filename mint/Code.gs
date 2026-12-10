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
// ช่วง company_id ของแต่ละคน: บันทึกใหม่จะลงแถวว่างแถวแรกในช่วงของคนนั้น
// (แถวที่ = company_id + 1 เพราะแถว 1 เป็นหัวคอลัมน์)
const OWNER_BLOCKS = {
  'Dream':   [1, 100],
  'Noey':    [101, 200],
  'Luksorn': [201, 300],
  'Mint':    [301, 400],
  'frey':    [401, 500]
};
// รายชื่อคนทำงาน (ใส่ลงคอลัมน์ Owner)
const OWNERS = ['Mint', 'Dream', 'Noey', 'Luksorn', 'frey'];
// เป้าต่อคน = ขนาดช่วงของแต่ละคน
const TARGET_PER_OWNER = 100;
// โฟลเดอร์ Google Drive เก็บโลโก้ (ใส่ ID ของโฟลเดอร์ ถ้าว่างจะสร้าง "Job Logos" ให้อัตโนมัติ)
const LOGO_FOLDER_ID = '';
// แท็บแยกเก็บลิงก์โลโก้ (ไม่แตะลำดับคอลัมน์ของ Template Mint)
const LOGO_LOG_SHEET = 'Logo Links';
const CODE_SHEET = 'Code งาน';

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

// ====== Router ======
function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    switch (p.action) {
      case 'init':  return json_({ ok: true, codes: getCodes_(), owners: OWNERS, target: TARGET_PER_OWNER, stats: getStats_() });
      case 'stats': return json_({ ok: true, stats: getStats_() });
      case 'check': return json_({ ok: true, result: checkDuplicate_(p.dbd, p.link) });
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
function checkDuplicate_(dbd, link) {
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
      const hit = { sheet: name, row: i + 2, title: r[iTitle], company: r[iCompany], owner: r[iOwner], date: r[iDate] };
      if (d && normDbd_(r[iDbd]) === d) res.dbd.push(hit);
      if (l && normLink_(r[iLink]) === l) res.link.push(hit);
    });
  });
  return res;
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
  const slots = readSlots_(sh);
  Object.keys(stats.byOwner).forEach(function (o) {
    if (!OWNER_BLOCKS[o]) return;
    const f = findSlot_(sh, o, slots);
    stats.byOwner[o].nextId = f.error ? null : f.id;
    stats.byOwner[o].range = OWNER_BLOCKS[o];
  });
  return stats;
}

// ====== ช่องว่างของแต่ละคน ======
// อ่านคอลัมน์ A (company_id), B (title), AB (Owner) แล้วหา company_id แรกในช่วงที่ยังว่าง
function readSlots_(sh) {
  const last = Math.max(sh.getLastRow(), 1);
  const n = Math.max(last - 1, 0);
  const map = {}; // company_id -> { row, used }
  if (n > 0) {
    const ids = sh.getRange(2, 1, n, 2).getDisplayValues();
    const owners = sh.getRange(2, COLUMNS.indexOf('owner') + 1, n, 1).getDisplayValues();
    for (let i = 0; i < n; i++) {
      const id = parseInt(String(ids[i][0]).trim(), 10);
      if (!id || map[id]) continue;
      map[id] = { row: i + 2, used: !!(String(ids[i][1]).trim() || String(owners[i][0]).trim()) };
    }
  }
  return { map: map, last: last };
}
function findSlot_(sh, owner, slots) {
  const b = OWNER_BLOCKS[owner];
  if (!b) return { error: 'ไม่พบช่วง company_id ของ ' + owner + ' (ตั้งใน OWNER_BLOCKS)' };
  slots = slots || readSlots_(sh);
  for (let id = b[0]; id <= b[1]; id++) {
    const m = slots.map[id];
    if (m) { if (!m.used) return { id: id, row: m.row }; continue; }
    // ยังไม่มีแถวของเลขนี้ → ใช้แถว id+1 ถ้าว่างจริง
    const row = id + 1;
    if (row > slots.last || !String(sh.getRange(row, 1, 1, 2).getDisplayValues()[0].join('')).trim()) return { id: id, row: row };
  }
  return { error: 'ช่วงของ ' + owner + ' (' + b[0] + '-' + b[1] + ') เต็มแล้ว ขยายช่วงได้ที่ OWNER_BLOCKS ใน Code.gs' };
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

    // หาแถวว่างแถวแรกในช่วงของ Owner คนนี้
    const slot = findSlot_(sh, owner);
    if (slot.error) return { ok: false, error: slot.error };

    const rec = {};
    COLUMNS.forEach(function (c) { rec[c] = f[c] == null ? '' : String(f[c]); });
    ALWAYS_BLANK.forEach(function (c) { rec[c] = ''; });
    rec.company_id = String(slot.id);
    rec.dbd_id = dbd;
    rec.owner = owner;
    rec.entry_date = Utilities.formatDate(new Date(), tz, 'd/M/yyyy');

    const row = COLUMNS.map(function (c) { return rec[c]; });
    // เขียนแบบ text ทั้งแถว (กันเลข DBD / 0 นำหน้าหาย)
    const r = slot.row;
    const range = sh.getRange(r, 1, 1, COLUMNS.length);
    range.setNumberFormat('@');
    range.setValues([row]);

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
