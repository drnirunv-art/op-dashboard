/**
 * PM Checklist 12 โรง — หลังบ้าน (Google Sheets + Drive) สำหรับหน้า pm-checklist/index.html
 * ช่างเปิดลิงก์ ...pm-checklist/#t=<token ของโรง> ได้โดยไม่ต้องมีบัญชีใด ๆ
 *
 * Deploy แล้ว: scriptId 1c1hpnhbESJag3X52hdtjlZkzXZOdze2loRs8BB7h-q8jM9aeH6hrvRLS (clasp ที่ PM_ALL\PM_Checklist_12โรง\AppsScript_pm-checklist)
 * ติดตั้ง: วางไฟล์นี้ใน Apps Script ใหม่ > รัน setup() 1 ครั้ง (อนุญาตสิทธิ์) > Deploy เป็น Web app
 *   (Execute as: Me, Who has access: Anyone) > ส่ง URL ที่ลงท้าย /exec ให้ Claude ใส่ในหน้าเว็บ
 * setup() สร้าง Google Sheet ฐานข้อมูล, โฟลเดอร์รูป, token รายโรง, trigger ส่งอีเมลทุกวัน 16:35 แล้วพิมพ์ลิงก์รายโรงใน Log
 */
const HOSP = ['PT1','PT2','PT3','PTN','PTP','PTS','PTW','PLC','PLD','PLK','PLR','PLS'];
const OWNER_CC = Session.getEffectiveUser().getEmail();  // เจ้าของสคริปต์ รับสำเนาทุกอีเมล
const PAGE_URL = 'https://drnirunv-art.github.io/op-dashboard/pm-checklist/';
const TZ = 'Asia/Bangkok';
const P = PropertiesService.getScriptProperties();

// ---------- setup ----------
function setup() {
  if (!P.getProperty('SS_ID')) {
    const ss = SpreadsheetApp.create('PM Checklist 12 โรง - ฐานข้อมูล');
    P.setProperty('SS_ID', ss.getId());
  }
  if (!P.getProperty('FOLDER_ID')) {
    const f = DriveApp.createFolder('PM Checklist 12 โรง - รูปถ่าย');
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);  // ให้หน้าเว็บแสดงรูปได้
    P.setProperty('FOLDER_ID', f.getId());
  }
  const tok = JSON.parse(P.getProperty('TOKENS') || '{}');
  ['ADMIN'].concat(HOSP).forEach(h => { if (!tok[h]) tok[h] = Utilities.getUuid().replace(/-/g, '').slice(0, 20); });
  P.setProperty('TOKENS', JSON.stringify(tok));
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'dailyRun').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyRun').timeBased().atHour(16).nearMinute(35).everyDays(1).inTimezone(TZ).create();
  if (!P.getProperty('IMPORTED')) {   // ย้าย Memo จากเวอร์ชัน claude.ai: ไฟล์ pm12_import_*.jsonl ใน Drive ของเจ้าของ
    const it = DriveApp.searchFiles("title contains 'pm12_import_' and trashed = false");
    if (it.hasNext()) { try { importJson(it.next().getId()); P.setProperty('IMPORTED', '1'); } catch (x) { Logger.log('นำเข้าไม่สำเร็จ: ' + x); } }
  }
  sendLinks();
  Logger.log('ฐานข้อมูล: https://docs.google.com/spreadsheets/d/' + P.getProperty('SS_ID'));
  Object.keys(tok).forEach(h => Logger.log(h + '\t' + PAGE_URL + '#t=' + tok[h]));
}

/** ส่งลิงก์รายโรงเข้าอีเมลเจ้าของ (รันเองเมื่อต้องการ) */
function sendLinks() {
  const tok = JSON.parse(P.getProperty('TOKENS') || '{}');
  const rows = Object.keys(tok).map(h => `<tr><td>${h === 'ADMIN' ? 'ผู้บริหาร (ทุกโรง)' : h}</td><td><a href="${PAGE_URL}#t=${tok[h]}">${PAGE_URL}#t=${tok[h]}</a></td></tr>`).join('');
  MailApp.sendEmail({ to: OWNER_CC, subject: 'ลิงก์ Check list PM ออนไลน์ 12 โรง (รายโรง)', htmlBody: `<p>ลิงก์สำหรับแจกช่างแต่ละโรง (บันทึกได้เฉพาะโรงของตัวเอง) ลิงก์ ADMIN ใช้ได้ทุกโรง ห้ามแจกต่อ</p><table border="1" cellpadding="4" style="border-collapse:collapse">${rows}</table>` });
}

// ---------- web app ----------
function doGet(e) { return out_(handle_(e.parameter || {})); }
function doPost(e) {
  let b = {};
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, err: 'bad json' }); }
  return out_(handle_(b));
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function role_(t) {
  const tok = JSON.parse(P.getProperty('TOKENS') || '{}');
  for (const h in tok) if (t && tok[h] === t) return h;   // 'ADMIN' หรือรหัสโรง
  return null;
}

function handle_(b) {
  try {
    const r = role_(b.t);
    if (!r) return { ok: false, err: 'ลิงก์ไม่ถูกต้อง (ไม่มี token)' };
    switch (b.api) {
      case 'who': return { ok: true, role: r };
      case 'get': return { ok: true, doc: getDoc_(b.path) };
      case 'query': return { ok: true, docs: query_(b.coll, b.where || []) };
      case 'set':
        if (!canWrite_(r, b.path, b.data)) return { ok: false, err: 'ลิงก์นี้บันทึกได้เฉพาะโรง ' + r };
        setDoc_(b.path, b.data); return { ok: true };
      case 'upload': return upload_(r, b);
      case 'eq': return { ok: true, data: eq_(r) };
    }
    return { ok: false, err: 'unknown api' };
  } catch (x) { return { ok: false, err: String(x && x.message || x) }; }
}

function canWrite_(r, path, data) {
  if (r === 'ADMIN') return true;
  const [coll, id] = String(path).split('/');
  if (!/^(pm12|pm12cfg|pm12fix|pm12log)$/.test(coll) || !id) return false;
  if (coll === 'pm12log') return false;
  const h = coll === 'pm12cfg' ? id : (data && data.hosp);
  return h === r && (coll === 'pm12cfg' || id.indexOf(r + '__') === 0);
}

// ---------- storage: 1 sheet ต่อ collection (pm12 และ pm12fix แยกรายโรง) ----------
const HEAD = ['id', 'hosp', 'month', 'date', 'json', 'updatedAt'];
function ss_() { return SpreadsheetApp.openById(P.getProperty('SS_ID')); }
function sheetName_(coll, hosp) { return /^(pm12|pm12fix)$/.test(coll) ? coll + '_' + hosp : coll; }
function sheet_(name, create) {
  const ss = ss_(); let sh = ss.getSheetByName(name);
  if (!sh && create) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]); sh.setFrozenRows(1); }
  return sh;
}
function hospOf_(coll, id, data) { return (data && data.hosp) || (coll === 'pm12cfg' ? id : String(id).split('__')[0]); }

function setDoc_(path, data) {
  const [coll, id] = String(path).split('/');
  const h = hospOf_(coll, id, data);
  if (/^(pm12|pm12fix)$/.test(coll) && HOSP.indexOf(h) < 0) throw new Error('bad hosp');
  const json = JSON.stringify(data || {});
  if (json.length > 49000) throw new Error('ข้อมูลยาวเกินไป');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheet_(sheetName_(coll, h), true);
    const row = [id, h, data.month || '', data.date || '', json, new Date().toISOString()];
    const f = sh.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext();
    if (f) sh.getRange(f.getRow(), 1, 1, HEAD.length).setValues([row]);
    else sh.appendRow(row);
  } finally { lock.releaseLock(); }
}

function getDoc_(path) {
  const [coll, id] = String(path).split('/');
  const sh = sheet_(sheetName_(coll, hospOf_(coll, id)), false);
  if (!sh) return null;
  const f = sh.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext();
  if (!f) return null;
  return { id: id, data: JSON.parse(sh.getRange(f.getRow(), 5).getValue() || '{}') };
}

function query_(coll, where) {
  const w = {}; where.forEach(x => w[x[0]] = x[1]);
  const names = /^(pm12|pm12fix)$/.test(coll) ? (w.hosp ? [coll + '_' + w.hosp] : HOSP.map(h => coll + '_' + h)) : [coll];
  const res = [];
  names.forEach(n => {
    const sh = sheet_(n, false); if (!sh || sh.getLastRow() < 2) return;
    sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().forEach(r => {
      if (w.month && r[2] !== w.month) return;          // คัดเดือนก่อน parse เพื่อให้เร็ว
      if (w.date && r[3] !== w.date) return;
      const d = JSON.parse(r[4] || '{}');
      for (const k in w) if (d[k] !== w[k]) return;
      res.push({ id: r[0], data: d });
    });
  });
  return res;
}

// รายการเครื่องจักร 12 โรง อยู่ในไฟล์ pm12_equipment_*.json ใน Drive ของเจ้าของ (ไม่เปิดสาธารณะ)
function eq_(r) {
  let id = P.getProperty('EQ_ID');
  if (!id) {
    const it = DriveApp.searchFiles("title contains 'pm12_equipment_' and trashed = false");
    if (!it.hasNext()) throw new Error('ไม่พบไฟล์รายการเครื่อง pm12_equipment_*.json');
    id = it.next().getId(); P.setProperty('EQ_ID', id);
  }
  const all = JSON.parse(DriveApp.getFileById(id).getBlob().getDataAsString('UTF-8'));
  if (r === 'ADMIN') return all;
  const o = {}; Object.keys(all).forEach(k => { if (k === r || k.indexOf('dec_' + r + '_') === 0) o[k] = all[k]; });
  return o;
}

function upload_(r, b) {
  if (!b.b64) return { ok: false, err: 'no file' };
  const bytes = Utilities.base64Decode(b.b64);
  if (bytes.length > 8 * 1024 * 1024) return { ok: false, err: 'รูปใหญ่เกิน 8 MB' };
  const mime = /^image\/(jpeg|png|webp)$/.test(b.mime) ? b.mime : 'image/jpeg';
  const name = (r + '_' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd_HHmmss') + '_' + String(b.name || 'photo').replace(/[^\w.-]/g, '_')).slice(0, 120);
  const f = DriveApp.getFolderById(P.getProperty('FOLDER_ID')).createFile(Utilities.newBlob(bytes, mime, name));
  return { ok: true, id: f.getId(), url: 'https://lh3.googleusercontent.com/d/' + f.getId() + '=w1600' };
}

// ---------- อีเมลอัตโนมัติทุกวัน 16:35 ----------
const esc_ = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const TH = 'style="border:1px solid #999;padding:4px;background:#eee"', TD = 'style="border:1px solid #999;padding:4px"';

function dailyRun(dateOpt) {
  const d = typeof dateOpt === 'string' ? dateOpt : Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), ym = d.slice(0, 7);
  HOSP.forEach(h => {
    try {
      const recs = query_('pm12', [['hosp', h], ['month', ym]]).map(x => x.data);
      const today = recs.filter(x => x.date === d);
      const cfg = (getDoc_('pm12cfg/' + h) || {}).data || {};
      if (cfg.on === false) return;
      const to = (cfg.to || []).filter(Boolean), cc = (cfg.cc || []).filter(Boolean), rpt = (cfg.rpt || []).filter(Boolean);
      const ab = today.filter(x => x.result === 'AB');
      if (ab.length && !getDoc_('pm12log/' + d + '__' + h + '__memo')) {
        sendMemo_(h, d, ab, to.length ? to : [OWNER_CC], cc);
        setDoc_('pm12log/' + d + '__' + h + '__memo', { hosp: h, date: d, n: ab.length, at: new Date().toISOString() });
      }
      if ((today.length || rpt.length) && !getDoc_('pm12log/' + d + '__' + h + '__rpt')) {
        sendReport_(h, d, today, recs, rpt.length ? rpt : [OWNER_CC]);
        setDoc_('pm12log/' + d + '__' + h + '__rpt', { hosp: h, date: d, n: today.length, at: new Date().toISOString() });
      }
    } catch (x) { Logger.log(h + ' ' + x); }
  });
}

function mail_(to, cc, subject, html) {
  const all = cc.concat([OWNER_CC]).filter((x, i, a) => a.indexOf(x) === i && to.indexOf(x) < 0);
  MailApp.sendEmail({ to: to.join(','), cc: all.join(','), subject: subject, htmlBody: '<div style="font-family:Tahoma,sans-serif;font-size:14px">' + html + '</div>' });
}

function sendMemo_(h, d, ab, to, cc) {
  const g = {}; ab.forEach(x => (g[x.group || x.form || 'อื่น ๆ'] = g[x.group || x.form || 'อื่น ๆ'] || []).push(x));
  const keys = Object.keys(g).sort((a, b) => a.localeCompare(b, 'th'));
  const ymd = d.replace(/-/g, '');
  let html = `<p>เรียน ผู้เกี่ยวข้อง ${esc_(h)}</p><p>ผล PM วันที่ ${esc_(d)} พบผิดปกติ <b>${ab.length} รายการ</b> ออก Memo <b>${keys.length} ฉบับ</b></p>`;
  keys.forEach((k, i) => {
    const no = `PM-${h}-${ymd}-${('0' + (i + 1)).slice(-2)}`;
    html += `<h3 style="margin:16px 0 4px">Memo ${no} · ${esc_(k)} (${g[k].length} รายการ)</h3><table style="border-collapse:collapse;font-size:12px"><tr>` +
      ['#', 'รหัส', 'สถานที่', 'อาการ / หมายเหตุ', 'อะไหล่', 'ผู้แก้ไข', 'รูป'].map(x => `<th ${TH}>${x}</th>`).join('') + '</tr>';
    g[k].forEach((x, j) => {
      const ph = (x.photos || []).slice(0, 3).filter(p => /^https:\/\//.test(p.url || '')).map((p, n) => `<a href="${esc_(p.url)}">รูป${n + 1}</a>`).join(' ');
      html += `<tr><td ${TD}>${j + 1}</td><td ${TD}>${esc_(x.kind === 'wq' ? x.ptName : x.tag)}</td><td ${TD}>${esc_(x.loc || '')}</td><td ${TD}>${esc_(x.note || (x.fails || []).join(', '))}</td><td ${TD}>${esc_(x.parts || '')}</td><td ${TD}>${x.con === 'Y' ? 'จ้าง ผรม.' : esc_(x.fix || 'TW')}</td><td ${TD}>${ph}</td></tr>`;
    });
    html += '</table>';
  });
  html += `<p>อัปเดตสถานะการแก้ไขในแท็บ "ติดตาม Memo" ของหน้า Check list PM ออนไลน์</p>`;
  mail_(to, cc, `[Memo แจ้งซ่อม] ${h} ${d}: ผิดปกติ ${ab.length} รายการ (${keys.length} ฉบับ)`, html);
}

function sendReport_(h, d, today, recs, to) {
  const g = {};
  today.forEach(x => { const k = x.group || x.form || 'อื่น ๆ'; g[k] = g[k] || { N: 0, AB: 0, ND: 0 }; g[k][x.result === 'AB' ? 'AB' : x.result === 'ND' ? 'ND' : 'N']++; });
  const who = {}; today.forEach(x => who[x.by || '-'] = (who[x.by || '-'] || 0) + 1);
  let html = `<p>รายงานประจำวัน ${esc_(h)} วันที่ ${esc_(d)}</p><p>วันนี้บันทึก <b>${today.length}</b> รายการ · สะสมทั้งเดือน <b>${recs.length}</b> รายการ</p>`;
  if (today.length) {
    html += `<table style="border-collapse:collapse;font-size:13px"><tr>${['ระบบ', 'ปกติ', 'ผิดปกติ', 'ไม่ได้ทำ'].map(x => `<th ${TH}>${x}</th>`).join('')}</tr>` +
      Object.keys(g).sort((a, b) => a.localeCompare(b, 'th')).map(k => `<tr><td ${TD}>${esc_(k)}</td><td ${TD} align="right">${g[k].N}</td><td ${TD} align="right">${g[k].AB}</td><td ${TD} align="right">${g[k].ND}</td></tr>`).join('') + '</table>';
    html += `<p>ผู้บันทึก: ${Object.keys(who).map(k => esc_(k) + ' (' + who[k] + ')').join(', ')}</p>`;
  } else html += '<p>วันนี้ยังไม่มีผลบันทึก</p>';
  mail_(to, [], `[รายงานประจำวัน PM] ${h} ${d}: บันทึก ${today.length} รายการ`, html);
}

/** นำเข้าข้อมูลเดิมจากไฟล์ JSON ใน Drive (1 บรรทัด = {path,data}) รันครั้งเดียว */
function importJson(fileId) {
  const lines = DriveApp.getFileById(fileId).getBlob().getDataAsString('UTF-8').split('\n').filter(Boolean);
  lines.forEach(l => { const o = JSON.parse(l); setDoc_(o.path, o.data); });
  Logger.log('นำเข้า ' + lines.length + ' รายการ');
}
