/**
 * รับข้อมูลเช็คอินจากแอปเซลฟี่ → เขียนลง Google Sheet + เก็บรูปใน Google Drive
 * ติดตั้ง: ดู README.md ในโฟลเดอร์นี้ แล้วกด Run ฟังก์ชัน setup() หนึ่งครั้งเพื่อสร้างชีตทั้งหมด
 */
const SHEET_ID    = '';   // เว้นว่างได้ถ้าเปิด Apps Script จากเมนู ส่วนขยาย ของ Sheet นั้นเอง
const TOKEN       = '';   // ตั้งรหัสลับได้ ต้องกรอกให้ตรงกันในหน้าตั้งค่าของแอป
const FOLDER_NAME = 'รูปเช็คอินเซลฟี่';

const LOG = 'เช็คอิน', LEGACY_LOG = 'ลงเวลา', DAILY = 'สรุปรายวัน', MONTHLY = 'สรุปรายเดือน', SITES = 'จุดทำงาน',
  LEAVE = 'การลา', LEAVE_SUM = 'สรุปการลา';

const HEADERS = ['ID', 'วันที่', 'เวลา', 'ประเภท', 'ชื่อ', 'รหัสพนักงาน', 'สถานที่', 'ระยะจากจุดใกล้สุด (ม.)', 'อยู่ในจุดที่บันทึก',
  'ละติจูด', 'ลองจิจูด', 'ความแม่นยำ (ม.)', 'หมายเหตุ', 'รูป', 'ทดสอบ', 'บันทึกเมื่อ', 'แก้ไขเมื่อ', 'เวลาเดิมก่อนแก้',
  'ภาค', 'ลิงก์รูป', 'ลิงก์'];
const COL_CREATED = 16, COL_REGION = 19, COL_PHOTO_URL = 20;

// แต่ละภาคมีแท็บของตัวเอง ระบบจัดรายการเข้าภาคตามจุดทำงาน (หรือชื่อจังหวัดในชื่อจุด ถ้าเพิ่มจุดใหม่ในแอป)
const REGIONS = [
  { name: 'ส่วนกลาง', provinces: ['กรุงเทพ', 'Bangkok', 'นนทบุรี', 'ปทุมธานี', 'สมุทรปราการ'] },
  { name: 'ภาคเหนือ', provinces: ['เชียงใหม่', 'เชียงราย', 'ลำพูน', 'ลำปาง', 'แม่ฮ่องสอน', 'พะเยา', 'แพร่', 'น่าน', 'อุตรดิตถ์', 'พิษณุโลก', 'สุโขทัย', 'ตาก', 'มช'] },
  { name: 'ภาคตะวันออกเฉียงเหนือ', provinces: ['ขอนแก่น', 'อุดรธานี', 'นครราชสีมา', 'อุบลราชธานี', 'มหาสารคาม', 'ร้อยเอ็ด', 'กาฬสินธุ์', 'สกลนคร', 'นครพนม', 'หนองคาย', 'เลย', 'ชัยภูมิ', 'บุรีรัมย์', 'สุรินทร์', 'ศรีสะเกษ', 'มข'] },
  { name: 'ภาคใต้', provinces: ['สงขลา', 'หาดใหญ่', 'ปัตตานี', 'ภูเก็ต', 'สุราษฎร์ธานี', 'นครศรีธรรมราช', 'ตรัง', 'พัทลุง', 'สตูล', 'ยะลา', 'นราธิวาส', 'กระบี่', 'ชุมพร', 'ม.อ.'] },
  { name: 'ภาคตะวันออก', provinces: ['ระยอง', 'ชลบุรี', 'จันทบุรี', 'ตราด', 'ฉะเชิงเทรา', 'ปราจีนบุรี', 'สระแก้ว'] }
];
const OTHER_REGION = 'อื่นๆ';

const SITE_LIST = [
  ['อุทยานวิทยาศาสตร์และเทคโนโลยี ม.เชียงใหม่', 'เชียงใหม่', 'ภาคเหนือ', 18.76467, 98.93700, 300],
  ['อุทยานวิทยาศาสตร์ ม.ขอนแก่น', 'ขอนแก่น', 'ภาคตะวันออกเฉียงเหนือ', 16.45588, 102.81942, 300],
  ['อุทยานวิทยาศาสตร์ ม.สงขลานครินทร์', 'สงขลา', 'ภาคใต้', 7.02194, 100.55542, 300],
  ['ปส. ภาคตะวันออก (ศาลากลาง จ.ระยอง)', 'ระยอง', 'ภาคตะวันออก', 12.70726, 101.18380, 300],
  ['สำนักงานปรมาณูเพื่อสันติ (ส่วนกลาง กรุงเทพฯ)', 'กรุงเทพฯ', 'ส่วนกลาง', 13.85435, 100.56617, 300]
];

function regionOf(site) {
  site = String(site || '');
  const known = SITE_LIST.find(s => s[0] === site);
  if (known) return known[2];
  const hit = REGIONS.find(r => r.provinces.some(p => site.indexOf(p) >= 0));
  return hit ? hit.name : OTHER_REGION;
}

const C = { head: '#0e5a52', headFg: '#ffffff', band: '#f3f6f4', warn: '#fbecd3', edit: '#e3edfb', muted: '#8a9a96', title: '#14211e' };

/* ===================== Web app ===================== */

function doGet() {
  return ContentService.createTextOutput('Selfie check-in: พร้อมใช้งาน');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let changed = false;
  try {
    const req = JSON.parse(e.postData.contents);
    if (TOKEN && req.token !== TOKEN) return out({ ok: false, error: 'รหัสลับไม่ตรงกัน' });
    const sh = logSheet();
    changed = ['add', 'update', 'delete', 'leave_add', 'leave_delete', 'leave_update', 'leave_edit'].indexOf(req.action) >= 0;

    if (req.action === 'ping') return out({ ok: true, sheet: sh.getParent().getName() + ' / ' + sh.getName() });
    if (req.action === 'leave_add') { const res = addLeave(req.leave); tidyLeaveSheet(leaveSheet()); return out(res); }
    if (req.action === 'leave_delete') { const res = deleteLeave(req.id); tidyLeaveSheet(leaveSheet()); return out(res); }
    if (req.action === 'leave_update') return out(updateLeaveApproval(req.id, req.approved));
    if (req.action === 'leave_edit') { deleteLeave(req.leave.id); const res = addLeave(req.leave); tidyLeaveSheet(leaveSheet()); return out(res); }
    if (req.action === 'dashboard') return out(dashboardData(req));

    if (req.action === 'add') {
      const r = req.record;
      if (findRow(sh, r.id)) return out({ ok: true, duplicate: true });
      let photoUrl = '';
      if (req.photo) {
        const name = r.date + '_' + r.time.replace(/:/g, '') + '_' + (r.type === 'เข้างาน' ? 'in' : 'out') + '.jpg';
        const blob = Utilities.newBlob(Utilities.base64Decode(req.photo.split(',')[1]), 'image/jpeg', name);
        photoUrl = getFolder().createFile(blob).getUrl();
      }
      addMonthDivider(sh, r.date);
      sh.appendRow(toRow(r, photoUrl, new Date()));
      return out({ ok: true, photoUrl: photoUrl });
    }

    if (req.action === 'update') {
      const r = req.record, row = findRow(sh, r.id);
      if (!row) return out({ ok: true, missing: true });   // ถูกลบออกจาก Sheet ไปแล้ว: ไม่ต้องทำอะไร
      // แอปแก้ได้แค่เวลาเช็คเอาท์: เขียนเฉพาะวันที่/เวลา ช่องอื่นที่หัวหน้าแก้ใน Sheet ไม่ถูกทับ
      if (r.type !== 'เช็คเอาท์' && r.type !== 'ออกงาน') return out({ ok: true, skipped: true });
      sh.getRange(row, 2, 1, 2).setValues([[dateSerial(r.date), timeSerial(r.time)]]);
      return out({ ok: true });
    }

    if (req.action === 'delete') {
      const row = findRow(sh, req.id);
      if (row) {
        // ย้ายรูปของรายการนี้ไปถังขยะใน Drive (กู้คืนได้ 30 วัน)
        const url = String(sh.getRange(row, COL_PHOTO_URL).getValue() || '');
        const fid = (url.match(/\/d\/([^/]+)/) || [])[1];
        if (fid) { try { DriveApp.getFileById(fid).setTrashed(true); } catch (e) { /* ไฟล์ถูกลบไปแล้ว */ } }
        sh.deleteRow(row);
      }
      return out({ ok: true });
    }

    return out({ ok: false, error: 'ไม่รู้จักคำสั่ง ' + req.action });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    if (changed) scheduleSignRefresh();
    lock.releaseLock();
  }
}

// ใบลงชื่ออัปเดตตามข้อมูลที่แอปส่งมา: นัดสร้างใหม่ในอีก 1 นาที (รายการที่ส่งมาติดกันรวมเป็นรอบเดียว)
function scheduleSignRefresh() {
  if (!SIGN_SHEET_ID) return;
  try {
    if (ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'refreshSignSheetsSoon')) return;
    ScriptApp.newTrigger('refreshSignSheetsSoon').timeBased().after(60 * 1000).create();
  } catch (e) { /* นัดไม่สำเร็จ: ใบลงชื่อยังอัปเดตตามรอบทุกชั่วโมง */ }
}

function refreshSignSheetsSoon() {
  // ลบนัดก่อน ข้อมูลที่ส่งมาระหว่างกำลังสร้างจะได้นัดรอบใหม่
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'refreshSignSheetsSoon')
    .forEach(t => ScriptApp.deleteTrigger(t));
  makeSignSheets();
}

// วันที่ "2026-10-01" และเวลา "08:30:00" แปลงเป็นตัวเลขวันที่/เวลาของ Sheet เอง ไม่พึ่งการแปลงอัตโนมัติ
function dateSerial(s) {
  const m = String(s).match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  return m ? (Date.UTC(+m[1], +m[2] - 1, +m[3]) - Date.UTC(1899, 11, 30)) / 86400000 : s;
}
function timeSerial(s) {
  const m = String(s).match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  return m ? (+m[1] * 3600 + +m[2] * 60 + +(m[3] || 0)) / 86400 : s;
}

function toRow(r, photoUrl, created) {
  const photo = photoUrl ? '=HYPERLINK("' + photoUrl + '","ดูรูป")' : '';
  return [r.id, dateSerial(r.date), timeSerial(r.time), r.type, r.name, '', r.site, r.dist, r.inRange,
    r.lat, r.lng, '', r.note, photo, r.mock, created, "", "",   // ไม่บันทึกประวัติการแก้ไขลง Sheet
    regionOf(r.site), photoUrl || '', r.link || 'A'];
}

/* ---------- แถวคั่นเดือนในแท็บเช็คอิน ("เดือนพฤศจิกายน 2569") ID ขึ้นต้นด้วย month- ---------- */
const MONTH_DIVIDER = 'month-';
const isMonthDivider = id => String(id || '').indexOf(MONTH_DIVIDER) === 0;

function monthDividerRow(ym, width) {
  const row = new Array(width || HEADERS.length).fill('');
  row[0] = MONTH_DIVIDER + ym;
  row[1] = 'เดือน' + TH_MONTHS[+ym.slice(5, 7) - 1] + ' ' + (+ym.slice(0, 4) + 543);
  return row;
}

// เช็คอินแรกของเดือนใหม่: ต่อแถวคั่นเดือนก่อน (รายการย้อนหลังของเดือนก่อนไม่ต้องคั่น)
function addMonthDivider(sh, date) {
  const ym = String(date || '').slice(0, 7), last = sh.getLastRow();
  if (!/^\d{4}-\d{2}$/.test(ym) || last < 2) return;
  const prev = sh.getRange(last, 1, 1, 2).getValues()[0];
  if (isMonthDivider(prev[0]) || !(prev[1] instanceof Date)) return;
  const prevYm = Utilities.formatDate(prev[1], 'Asia/Bangkok', 'yyyy-MM');
  if (ym > prevYm) sh.appendRow(monthDividerRow(ym));
}

// ใส่แถวคั่นให้ข้อมูลเดิม: ก่อนแถวแรกของแต่ละเดือน (ไล่จากล่างขึ้นบน แถวจะได้ไม่เลื่อน)
function insertMonthDividers(sh) {
  const last = sh.getLastRow();
  if (last < 2) return;
  const vals = sh.getRange(2, 1, last - 1, 2).getValues();
  const ymOf = v => v[1] instanceof Date ? Utilities.formatDate(v[1], 'Asia/Bangkok', 'yyyy-MM') : '';
  for (let i = vals.length - 1; i >= 0; i--) {
    const ym = ymOf(vals[i]);
    if (!ym || isMonthDivider(vals[i][0])) continue;
    let j = i - 1;   // แถวข้อมูลก่อนหน้า (ข้ามแถวว่าง)
    while (j >= 0 && !ymOf(vals[j]) && !isMonthDivider(vals[j][0])) j--;
    if (j >= 0 && isMonthDivider(vals[j][0])) continue;   // มีแถวคั่นอยู่แล้ว
    if (j >= 0 && ymOf(vals[j]) >= ym) continue;          // เดือนเดิม หรือรายการย้อนหลัง
    sh.insertRowBefore(i + 2);
    sh.getRange(i + 2, 1, 1, HEADERS.length).setValues([monthDividerRow(ym)]);
  }
}

function findRow(sh, id) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  const ids = sh.getRange(2, 1, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function book() {
  return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function logSheet() {
  return book().getSheetByName(LOG) || buildLog(book());
}

function getFolder() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

/* ===================== เมนูลบข้อมูลใน Sheet ===================== */

/** เมนู "ระบบเช็คอิน" ขึ้นเองทุกครั้งที่เปิด Sheet */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('ระบบเช็คอิน')
    .addItem('ลบแถวที่เลือก (แท็บเช็คอิน / การลา)', 'deleteSelectedRows')
    .addItem('ลบข้อมูลทั้งเดือน…', 'deleteMonth')
    .addSeparator()
    .addItem('เก็บกวาดแถวที่ลบไม่หมด', 'cleanupBlankRows')
    .addSeparator()
    .addItem('ลิงก์แดชบอร์ด…', 'showDashboardLink')
    .addToUi();
}

// สคริปต์ที่ไม่ได้สร้างจากเมนู ส่วนขยาย ของ Sheet: onOpen ปกติไม่ทำงาน ต้องติดตั้ง trigger เปิดไฟล์ให้แทน
function installMenuTrigger(ss) {
  if (SpreadsheetApp.getActiveSpreadsheet()) return;   // สคริปต์ผูกกับ Sheet อยู่แล้ว เมนูขึ้นเอง
  const handlers = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  if (handlers.indexOf('onOpen') < 0) ScriptApp.newTrigger('onOpen').forSpreadsheet(ss).onOpen().create();
  if (handlers.indexOf('onSheetEdit') < 0) ScriptApp.newTrigger('onSheetEdit').forSpreadsheet(ss).onEdit().create();
}

// หัวหน้าแก้หรือเพิ่มแถวเองในแท็บเช็คอิน/การลา: เติม ID ภาค ประเภท และแปลงวันที่/เวลาที่พิมพ์ให้เป็นค่าวันที่จริง
function onSheetEdit(e) {
  const sh = e && e.range && e.range.getSheet();
  if (!sh || [LOG, LEAVE].indexOf(sh.getName()) < 0) return;
  const first = Math.max(2, e.range.getRow()), last = e.range.getLastRow();
  if (last < first) return;
  const n = last - first + 1, width = sh.getName() === LOG ? HEADERS.length : LEAVE_HEADERS.length;
  const vals = sh.getRange(first, 1, n, width).getValues();
  vals.forEach((v, i) => {
    if (v[1] === '' || v[1] === null || isMonthDivider(v[0])) return;   // แถวว่าง หรือแถวคั่นเดือน
    const row = first + i;
    if (!v[0]) sh.getRange(row, 1).setValue('manual-' + Date.now().toString(36) + i);
    if (typeof v[1] === 'string') sh.getRange(row, 2).setValue(dateSerial(v[1].trim()));
    if (sh.getName() === LOG) {
      if (typeof v[2] === 'string' && v[2]) sh.getRange(row, 3).setValue(timeSerial(v[2].trim()));
      if (!v[3]) sh.getRange(row, 4).setValue('เช็คอิน');
      if (!v[COL_REGION - 1] || (e.range.getColumn() <= 7 && e.range.getLastColumn() >= 7)) {
        sh.getRange(row, COL_REGION).setValue(regionOf(v[6]));
      }
    } else {
      if (typeof v[7] === 'string' && v[7]) sh.getRange(row, 8).setValue(dateSerial(v[7].trim()));   // แจ้งหัวหน้าเมื่อ
      if (typeof v[8] === 'string' && v[8]) sh.getRange(row, 9).setValue(dateSerial(v[8].trim()));   // อนุมัติเมื่อ
    }
  });
}

// แท็บที่เป็นสูตร: ขึ้นคำเตือนเมื่อมีคนพิมพ์ทับ (ให้ไปแก้ที่แท็บเช็คอิน/การลาแทน)
function protectFormulaTabs(ss, names) {
  names.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh) return;
    sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => p.remove());
    sh.protect().setDescription('แท็บนี้คำนวณอัตโนมัติ แก้ข้อมูลที่แท็บ "' + LOG + '" หรือ "' + LEAVE + '" แทน')
      .setWarningOnly(true);
  });
}

// ลบทั้งแถว (รวมคอลัมน์ที่ซ่อนอยู่) ของแถวที่เลือกในแท็บเช็คอินหรือการลา
function deleteSelectedRows() {
  const ui = SpreadsheetApp.getUi(), sh = SpreadsheetApp.getActiveSheet();
  if ([LOG, LEAVE].indexOf(sh.getName()) < 0) {
    ui.alert('เปิดแท็บ "' + LOG + '" หรือ "' + LEAVE + '" แล้วเลือกแถวที่ต้องการลบก่อน');
    return;
  }
  const rows = {};
  sh.getActiveRangeList().getRanges().forEach(r => {
    for (let i = r.getRow(); i < r.getRow() + r.getNumRows(); i++) if (i > 1 && i <= sh.getLastRow()) rows[i] = true;
  });
  const list = Object.keys(rows).map(Number).sort((a, b) => b - a);
  if (!list.length) { ui.alert('ยังไม่ได้เลือกแถวข้อมูล'); return; }
  if (ui.alert('ลบ ' + list.length + ' แถวจากแท็บ "' + sh.getName() + '"?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  list.forEach(i => sh.deleteRow(i));
  ui.alert('ลบแล้ว ' + list.length + ' แถว');
}

// ลบเช็คอินและการลาทั้งเดือน รูปของเดือนนั้นย้ายไปถังขยะใน Drive (กู้คืนได้ 30 วัน)
function deleteMonth() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('ลบข้อมูลทั้งเดือน', 'พิมพ์เดือน/ปี เช่น 10/2569 หรือ 10/2026', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const m = res.getResponseText().trim().match(/^(\d{1,2})\s*\/\s*(\d{4})$/);
  if (!m || +m[1] < 1 || +m[1] > 12) { ui.alert('รูปแบบไม่ถูกต้อง พิมพ์เป็น เดือน/ปี เช่น 10/2569'); return; }
  const month = +m[1], year = +m[2] > 2400 ? +m[2] - 543 : +m[2];
  const inMonth = v => v instanceof Date && v.getFullYear() === year && v.getMonth() + 1 === month;

  const ss = book(), log = ss.getSheetByName(LOG), lv = ss.getSheetByName(LEAVE);
  const pick = (sh) => {
    if (!sh || sh.getLastRow() < 2) return [];
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
    const divider = MONTH_DIVIDER + year + '-' + ('0' + month).slice(-2);   // แถวคั่นของเดือนนั้นลบไปด้วย
    return vals.map((v, i) => ({ row: i + 2, v })).filter(x => inMonth(x.v[1]) || String(x.v[0]) === divider);
  };
  const a = pick(log), b = pick(lv);
  if (!a.length && !b.length) { ui.alert('ไม่มีข้อมูลของเดือน ' + month + '/' + (year + 543)); return; }
  const msg = 'เดือน ' + month + '/' + (year + 543) + ': เช็คอิน ' + a.length + ' รายการ, วันลา ' + b.length + ' วัน\n' +
    'รูปของเดือนนี้จะถูกย้ายไปถังขยะใน Google Drive (กู้คืนได้ภายใน 30 วัน)\n' +
    'ใบลงชื่อของเดือนนี้จะว่างหลังลบ ควรส่งออก Excel เก็บไว้ก่อน\nลบเลยไหม?';
  if (ui.alert('ยืนยันการลบ', msg, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

  a.forEach(x => {   // ย้ายรูปไปถังขยะ
    const url = String(x.v[COL_PHOTO_URL - 1] || ''), id = (url.match(/\/d\/([^/]+)/) || [])[1];
    if (id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { /* ไฟล์ถูกลบไปแล้ว */ } }
  });
  a.map(x => x.row).sort((p, q) => q - p).forEach(r => log.deleteRow(r));
  b.map(x => x.row).sort((p, q) => q - p).forEach(r => lv.deleteRow(r));
  ui.alert('ลบข้อมูลเดือน ' + month + '/' + (year + 543) + ' แล้ว');
}

// แถวที่ถูกลบด้วยปุ่ม Delete (ช่องวันที่ว่าง แต่คอลัมน์ที่ซ่อนยังมีค่า) ลบทั้งแถวทิ้ง
function cleanupBlankRows(silent) {
  const ss = book();
  let n = 0;
  [LOG, LEAVE].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    const dates = sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues();
    for (let i = dates.length - 1; i >= 0; i--) if (dates[i][0] === '' || dates[i][0] === null) { sh.deleteRow(i + 2); n++; }
  });
  if (silent !== true) SpreadsheetApp.getUi().alert(n ? 'ลบแถวที่ค้างอยู่ ' + n + ' แถว' : 'ไม่มีแถวค้าง');
  return n;
}

/* ===================== ออกแบบชีต ===================== */

/** กด Run ฟังก์ชันนี้หนึ่งครั้ง: สร้าง/จัดรูปแบบทุกชีต (รันซ้ำได้ ข้อมูลเดิมไม่หาย) */
function setup() {
  const ss = book();
  cleanupBlankRows(true);
  installMenuTrigger(ss);
  ss.setSpreadsheetLocale('th_TH');
  ss.setSpreadsheetTimeZone('Asia/Bangkok');
  buildLog(ss);
  buildDaily(ss);
  buildMonthly(ss);
  buildSites(ss);
  buildLeave(ss);
  buildLeaveSummary(ss);
  const regionNames = REGIONS.map(r => r.name).concat([OTHER_REGION]);
  regionNames.forEach(name => buildRegion(ss, name));
  getFolder();

  // เรียงแท็บ: สรุปรายเดือน → สรุปรายวัน → สรุปการลา → แต่ละภาค → เช็คอิน → การลา → จุดทำงาน
  const order = [MONTHLY, DAILY, LEAVE_SUM].concat(regionNames, [LOG, LEAVE, SITES]);
  order.forEach((name, i) => { ss.setActiveSheet(ss.getSheetByName(name)); ss.moveActiveSheet(i + 1); });
  // ลบชีตว่างเริ่มต้น (Sheet1 / แผ่น1)
  ss.getSheets().forEach(s => {
    if (order.indexOf(s.getName()) < 0 && s.getLastRow() === 0 && s.getLastColumn() === 0) ss.deleteSheet(s);
  });
  protectFormulaTabs(ss, [MONTHLY, DAILY, LEAVE_SUM].concat(regionNames, [SITES]));
  ss.setActiveSheet(ss.getSheetByName(MONTHLY));
}

function sheet(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function styleHeader(sh, row, n) {
  sh.getRange(row, 1, 1, n).setBackground(C.head).setFontColor(C.headFg).setFontWeight('bold')
    .setVerticalAlignment('middle').setHorizontalAlignment('center').setWrap(true);
  sh.setRowHeight(row, 36);
  sh.setFrozenRows(row);
}

function trimColumns(sh, n) {
  const extra = sh.getMaxColumns() - n;
  if (extra > 0) sh.deleteColumns(n + 1, extra);
  if (extra < 0) sh.insertColumnsAfter(sh.getMaxColumns(), -extra);
}

function band(sh, range) {
  sh.getBandings().forEach(b => b.remove());
  range.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, false, false)
    .setFirstRowColor('#ffffff').setSecondRowColor(C.band);
}

/* ---------- เช็คอิน (ข้อมูลดิบจากแอป) ---------- */
function buildLog(ss) {
  const legacy = ss.getSheetByName(LEGACY_LOG);   // แท็บชื่อเดิม: เปลี่ยนชื่อ ข้อมูลอยู่ครบ
  if (legacy && !ss.getSheetByName(LOG)) legacy.setName(LOG);
  const sh = sheet(ss, LOG), n = HEADERS.length;
  trimColumns(sh, n);
  sh.getRange(1, 1, 1, n).setValues([HEADERS]);
  styleHeader(sh, 1, n);
  sh.setFrozenColumns(3);

  const widths = [70, 95, 75, 75, 140, 95, 260, 70, 70, 90, 90, 90, 220, 70, 60, 140, 140, 140, 170, 120, 70];
  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.hideColumns(1);               // ID ใช้อ้างอิงตอนแก้ไขจากแอป ไม่ต้องเห็น
  sh.hideColumns(COL_PHOTO_URL);   // URL รูปแบบเต็ม ใช้ทำลิงก์ในแท็บภาค
  sh.hideColumns(17, 2);           // คอลัมน์ประวัติการแก้ไข (ไม่ใช้แล้ว)
  sh.hideColumns(6);               // รหัสพนักงาน (ไม่ใช้)
  if (sh.getLastRow() > 1) sh.getRange(2, 6, sh.getLastRow() - 1, 1).clearContent();
  sh.hideColumns(12);              // ความแม่นยำ GPS (ไม่ใช้)
  if (sh.getLastRow() > 1) sh.getRange(2, 12, sh.getLastRow() - 1, 1).clearContent();
  if (sh.getLastRow() > 1) sh.getRange(2, 17, sh.getLastRow() - 1, 2).clearContent();

  // แถวคั่นเดือนให้ข้อมูลเดิม
  insertMonthDividers(sh);

  // เติมภาคให้แถวเก่าที่ยังไม่มี (แถวคั่นเดือนไม่มีภาค)
  const last = sh.getLastRow();
  if (last > 1) {
    const ids = sh.getRange(2, 1, last - 1, 1).getValues();
    const sitesCol = sh.getRange(2, 7, last - 1, 1).getValues();
    const regionCol = sh.getRange(2, COL_REGION, last - 1, 1).getValues();
    sh.getRange(2, COL_REGION, last - 1, 1).setValues(regionCol.map((v, i) => [isMonthDivider(ids[i][0]) ? ''
      : (v[0] && v[0] !== OTHER_REGION) ? v[0] : regionOf(sitesCol[i][0])]));
    // แถวที่บันทึกก่อนมีคอลัมน์ลิงก์รูป: ดึง URL จากสูตร HYPERLINK ในคอลัมน์รูป
    const photoF = sh.getRange(2, 14, last - 1, 1).getFormulas();
    const urlCol = sh.getRange(2, COL_PHOTO_URL, last - 1, 1).getValues();
    sh.getRange(2, COL_PHOTO_URL, last - 1, 1).setValues(urlCol.map((v, i) => {
      const m = String(photoF[i][0]).match(/HYPERLINK\("([^"]+)"/i);
      return [v[0] || (m ? m[1] : '')];
    }));
    // วันที่/เวลาที่ค้างเป็นข้อความ: แปลงเป็นตัวเลข
    const dt = sh.getRange(2, 2, last - 1, 2).getValues();
    dt.forEach((v, i) => {
      if (isMonthDivider(ids[i][0])) return;
      if (typeof v[0] === 'string' && v[0]) sh.getRange(i + 2, 2).setValue(dateSerial(v[0].trim()));
      if (typeof v[1] === 'string' && v[1]) sh.getRange(i + 2, 3).setValue(timeSerial(v[1].trim()));
    });
  }

  const rows = sh.getMaxRows() - 1;
  sh.getRange(2, 2, rows, 1).setNumberFormat('ddd d mmm yyyy');
  sh.getRange(2, 3, rows, 1).setNumberFormat('HH:mm:ss');
  sh.getRange(2, 10, rows, 2).setNumberFormat('0.000000');
  sh.getRange(2, 16, rows, 1).setNumberFormat('d/m/yyyy HH:mm');
  sh.getRange(2, 2, rows, 4).setHorizontalAlignment('center');
  sh.getRange(2, 8, rows, 2).setHorizontalAlignment('center');
  sh.getRange(2, 14, rows, 2).setHorizontalAlignment('center');
  sh.getRange(2, 13, rows, 1).setWrap(true);
  band(sh, sh.getRange(2, 1, rows, n));

  const all = sh.getRange(2, 1, rows, n);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=LEFT($A2,' + MONTH_DIVIDER.length + ')="' + MONTH_DIVIDER + '"')
      .setBackground('#cfe3dd').setFontColor(C.title).setBold(true).setRanges([all]).build(),   // แถวคั่นเดือน
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$O2="ใช่"')
      .setFontColor(C.muted).setItalic(true).setRanges([all]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('เช็คเอาท์')
      .setFontColor('#a15c00').setBold(true).setRanges([sh.getRange(2, 4, rows, 1)]).build()
  ]);
  return sh;
}

/* ---------- สรุปรายวัน (สูตรคำนวณเอง ไม่ต้องแก้) ---------- */
function buildDaily(ss) {
  const sh = sheet(ss, DAILY);
  sh.clear();
  const L = "'" + LOG + "'!";
  const head = ['วันที่', 'สถานที่', 'เช็คอิน', 'เช็คเอาท์', 'จำนวนครั้ง', 'หมายเหตุ'];
  trimColumns(sh, head.length);
  sh.getRange(1, 1, 1, head.length).setValues([head]);
  styleHeader(sh, 1, head.length);

  const real = L + 'O2:O,"<>ใช่"';   // ไม่นับรายการโหมดทดสอบ
  sh.getRange('A2').setFormula('=IFERROR(SORT(UNIQUE(FILTER(' + L + 'B2:B,ISNUMBER(' + L + 'B2:B),' + L + 'O2:O<>"ใช่")),1,FALSE),)');   // ข้ามแถวคั่นเดือน
  sh.getRange('B2').setFormula('=MAP(A2:A,LAMBDA(d,IF(d="",,IFERROR(TEXTJOIN(", ",TRUE,UNIQUE(FILTER(' + L + 'G2:G,' + L + 'B2:B=d,' + L + 'O2:O<>"ใช่"))),))))');
  sh.getRange('C2').setFormula('=MAP(A2:A,LAMBDA(d,IF(d="",,LET(v,MINIFS(' + L + 'C2:C,' + L + 'B2:B,d,' + L + 'D2:D,"<>เช็คเอาท์",' + L + 'D2:D,"<>ออกงาน",' + real + '),IF(v=0,,v)))))');
  sh.getRange('D2').setFormula('=MAP(A2:A,LAMBDA(d,IF(d="",,LET(v,MAX(MAXIFS(' + L + 'C2:C,' + L + 'B2:B,d,' + L + 'D2:D,"เช็คเอาท์",' + real + '),MAXIFS(' + L + 'C2:C,' + L + 'B2:B,d,' + L + 'D2:D,"ออกงาน",' + real + ')),IF(v=0,,v)))))');
  sh.getRange('E2').setFormula('=MAP(A2:A,LAMBDA(d,IF(d="",,COUNTIFS(' + L + 'B2:B,d,' + real + '))))');
  sh.getRange('F2').setFormula('=MAP(A2:A,LAMBDA(d,IF(d="",,IFERROR(TEXTJOIN(" / ",TRUE,FILTER(' + L + 'M2:M,' + L + 'B2:B=d,' + L + 'M2:M<>"",' + L + 'O2:O<>"ใช่")),))))');

  const rows = sh.getMaxRows() - 1;
  sh.getRange(2, 1, rows, 1).setNumberFormat('ddd d mmm yyyy').setHorizontalAlignment('left');
  sh.getRange(2, 3, rows, 2).setNumberFormat('HH:mm');
  sh.getRange(2, 5, rows, 1).setNumberFormat('0 "ครั้ง"');
  sh.getRange(2, 3, rows, 3).setHorizontalAlignment('center');
  sh.getRange(2, 2, rows, 1).setWrap(true);
  sh.getRange(2, 6, rows, 1).setWrap(true);
  [130, 320, 110, 80, 90, 280].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  band(sh, sh.getRange(2, 1, rows, head.length));
  sh.setConditionalFormatRules([]);
  return sh;
}

/* ---------- สรุปรายเดือน ---------- */
function buildMonthly(ss) {
  const sh = sheet(ss, MONTHLY);
  sh.clear();
  const D = "'" + DAILY + "'!";
  sh.getRange('A1').setValue('สรุปการเช็คอิน').setFontSize(16).setFontWeight('bold').setFontColor(C.title);
  sh.getRange('A2').setFormula('="ผู้เช็คอิน: "&IFERROR(INDEX(FILTER(\'' + LOG + '\'!E2:E,\'' + LOG + '\'!E2:E<>""),1),"–")&"   ·   อัปเดตอัตโนมัติจากแอป"')
    .setFontColor(C.muted);
  sh.setRowHeight(1, 34);

  const head = ['เดือน', 'วันที่เช็คอิน', 'จำนวนครั้ง', 'เช็คอินเฉลี่ย', 'สถานที่'];
  trimColumns(sh, head.length);
  sh.getRange(4, 1, 1, head.length).setValues([head]);
  styleHeader(sh, 4, head.length);

  const range = (m) => D + 'A2:A,">="&' + m + ',' + D + 'A2:A,"<="&EOMONTH(' + m + ',0)';
  sh.getRange('A5').setFormula('=IFERROR(SORT(UNIQUE(FILTER(ARRAYFORMULA(EOMONTH(' + D + 'A2:A,-1)+1),' + D + 'A2:A<>"")),1,FALSE),)');
  sh.getRange('B5').setFormula('=MAP(A5:A,LAMBDA(m,IF(m="",,COUNTIFS(' + range('m') + '))))');
  sh.getRange('C5').setFormula('=MAP(A5:A,LAMBDA(m,IF(m="",,SUMIFS(' + D + 'E2:E,' + range('m') + '))))');
  sh.getRange('D5').setFormula('=MAP(A5:A,LAMBDA(m,IF(m="",,IFERROR(AVERAGEIFS(' + D + 'C2:C,' + range('m') + ',' + D + 'C2:C,"<>"),))))');
  sh.getRange('E5').setFormula('=MAP(A5:A,LAMBDA(m,IF(m="",,IFERROR(TEXTJOIN(", ",TRUE,UNIQUE(FILTER(' + D + 'B2:B,' + D + 'A2:A>=m,' + D + 'A2:A<=EOMONTH(m,0)))),))))');

  const rows = sh.getMaxRows() - 4;
  sh.getRange(5, 1, rows, 1).setNumberFormat('mmmm yyyy').setHorizontalAlignment('left');
  sh.getRange(5, 2, rows, 1).setNumberFormat('0 "วัน"');
  sh.getRange(5, 3, rows, 1).setNumberFormat('0 "ครั้ง"');
  sh.getRange(5, 4, rows, 1).setNumberFormat('HH:mm');
  sh.getRange(5, 2, rows, 3).setHorizontalAlignment('center');
  sh.getRange(5, 5, rows, 1).setWrap(true);
  [140, 110, 110, 110, 420].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  band(sh, sh.getRange(5, 1, rows, head.length));
  return sh;
}

/* ---------- แท็บแยกภาค (ดึงจากแท็บเช็คอินอัตโนมัติ) ---------- */
const REGION_TAB_COLORS = { 'ส่วนกลาง': '#0e5a52', 'ภาคเหนือ': '#2e7d5b', 'ภาคตะวันออกเฉียงเหนือ': '#b8862b', 'ภาคใต้': '#2a6cb0', 'ภาคตะวันออก': '#8a4fb0' };

function buildRegion(ss, name) {
  const sh = sheet(ss, name);
  sh.clear();
  sh.getBandings().forEach(b => b.remove());
  const L = "'" + LOG + "'!", R = '$A$1';
  const real = L + 'S2:S=' + R + ',' + L + 'O2:O<>"ใช่",ISNUMBER(' + L + 'B2:B)';   // รายการของภาคนี้ ไม่รวมโหมดทดสอบและแถวคั่นเดือน
  const head = ['วันที่', 'เวลา', 'ประเภท', 'สถานที่', 'หมายเหตุ', 'รูป'];
  trimColumns(sh, Math.max(head.length, 6));
  sh.setTabColor(REGION_TAB_COLORS[name] || C.muted);

  // หัวแท็บ: ชื่อภาค (สูตรอ้างอิงเซลล์ A1) + จุดที่บันทึกไว้ในภาค
  sh.getRange('A1').setValue(name).setFontSize(16).setFontWeight('bold').setFontColor(C.title);
  sh.setRowHeight(1, 34);
  const siteNames = SITE_LIST.filter(s => s[2] === name).map(s => s[0]);
  sh.getRange('A2').setValue(siteNames.length ? 'จุดที่บันทึกไว้: ' + siteNames.join(', ') : 'สถานที่ที่จัดเข้าภาคใดไม่ได้')
    .setFontColor(C.muted);

  // ตัวเลขสรุปของภาค
  sh.getRange('A3:F3').setValues([['วันที่เช็คอิน', '', 'จำนวนครั้ง', '', 'ล่าสุด', '']]);
  sh.getRange('B3').setFormula('=IFERROR(ROWS(UNIQUE(FILTER(' + L + 'B2:B,' + real + '))),0)').setNumberFormat('0 "วัน"');
  sh.getRange('D3').setFormula('=COUNTIFS(' + L + 'S2:S,' + R + ',' + L + 'O2:O,"<>ใช่",' + L + 'B2:B,"<>")').setNumberFormat('0 "ครั้ง"');
  sh.getRange('F3').setFormula('=IFERROR(MAX(FILTER(' + L + 'B2:B,' + real + ')),"–")').setNumberFormat('d mmm yyyy');
  sh.getRange('A3:F3').setFontColor(C.muted);
  ['B3', 'D3', 'F3'].forEach(a => sh.getRange(a).setFontWeight('bold').setFontColor(C.title).setHorizontalAlignment('left'));

  // ตารางรายการ: เรียงใหม่สุดก่อน
  sh.getRange(5, 1, 1, head.length).setValues([head]);
  styleHeader(sh, 5, head.length);
  const cols = ['B', 'C', 'D', 'G', 'M', 'T'].map(c => L + c + '2:' + c).join(',');
  sh.getRange('A6').setFormula('=IFERROR(LET(f,FILTER({' + cols + '},' + real + '),s,SORT(f,1,FALSE,2,FALSE),' +
    'HSTACK(CHOOSECOLS(s,1,2,3,4,5),' +
    'MAP(CHOOSECOLS(s,6),LAMBDA(u,IF(u="","",HYPERLINK(u,"ดูรูป")))))),"ยังไม่มีรายการ")');

  const rows = sh.getMaxRows() - 5;
  sh.getRange(6, 1, rows, 1).setNumberFormat('ddd d mmm yyyy').setHorizontalAlignment('left');
  sh.getRange(6, 2, rows, 1).setNumberFormat('HH:mm').setHorizontalAlignment('center');
  sh.getRange(6, 3, rows, 1).setHorizontalAlignment('center');
  sh.getRange(6, 6, rows, 1).setHorizontalAlignment('center');
  sh.getRange(6, 4, rows, 2).setWrap(true);
  [130, 70, 90, 300, 240, 70].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  band(sh, sh.getRange(6, 1, rows, head.length));
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('เช็คเอาท์')
      .setFontColor('#a15c00').setBold(true).setRanges([sh.getRange(6, 3, rows, 1)]).build()
  ]);
  return sh;
}

/* ---------- การลา: หนึ่งแถวต่อหนึ่งวันลา (ID เดียวกันสำหรับการลาครั้งเดียวกัน) ---------- */
const OFFSITE = 'ทำงานนอกสถานที่';   // แจ้งในแท็บลาของแอป แต่ไม่นับเป็นวันลา
const LEAVE_HEADERS =['ID', 'วันที่ลา', 'ประเภท', 'ชื่อ', 'รหัสพนักงาน', 'หมายเหตุ', 'ลงระบบเมื่อ', 'แจ้งหัวหน้าเมื่อ', 'อนุมัติเมื่อ', 'ช่วง'];

function leaveSheet() {
  return book().getSheetByName(LEAVE) || buildLeave(book());
}

function addLeave(l) {
  const sh = leaveSheet();
  if (findRow(sh, l.id)) return { ok: true, duplicate: true };
  const name = String(l.name || '').trim() || 'ไม่ระบุชื่อ';
  const told = l.told ? dateSerial(l.told) : '';   // วันที่แจ้งหัวหน้า (ลงระบบย้อนหลังได้)
  const approved = l.approved ? dateSerial(l.approved) : '';   // วันที่หัวหน้าอนุมัติ (กรอกทีหลังได้)
  const period = ['เช้า', 'บ่าย'].indexOf(l.period) >= 0 ? l.period : 'ทั้งวัน';   // ลาเช้า/ลาบ่าย = ครึ่งวัน
  const rows = l.days.map(d => [l.id, dateSerial(d), l.type, name, '', l.note, l.created, told, approved, period]);
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, LEAVE_HEADERS.length).setValues(rows);
  return { ok: true };
}

// ใส่หรือแก้วันที่อนุมัติของการลาครั้งนั้น (ทุกแถวที่ ID เดียวกัน) ช่องอื่นไม่ถูกแตะ
function updateLeaveApproval(id, approved) {
  const sh = leaveSheet(), n = sh.getLastRow() - 1;
  if (n < 1) return { ok: true, missing: true };
  const ids = sh.getRange(2, 1, n, 1).getValues(), value = approved ? dateSerial(approved) : '';
  let hit = 0;
  ids.forEach((v, i) => { if (String(v[0]) === String(id)) { sh.getRange(i + 2, 9).setValue(value); hit++; } });
  return hit ? { ok: true } : { ok: true, missing: true };
}

function deleteLeave(id) {
  const sh = leaveSheet(), n = sh.getLastRow() - 1;
  if (n < 1) return { ok: true };
  const ids = sh.getRange(2, 1, n, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === String(id)) sh.deleteRow(i + 2);
  return { ok: true };
}

function buildLeave(ss) {
  const sh = sheet(ss, LEAVE), n = LEAVE_HEADERS.length;
  trimColumns(sh, n);
  sh.getRange(1, 1, 1, n).setValues([LEAVE_HEADERS]);
  styleHeader(sh, 1, n);
  sh.hideColumns(1);
  sh.hideColumns(5);   // รหัสพนักงาน (ไม่ใช้)
  if (sh.getLastRow() > 1) sh.getRange(2, 5, sh.getLastRow() - 1, 1).clearContent();
  const rows = sh.getMaxRows() - 1;
  sh.getRange(2, 2, rows, 1).setNumberFormat('ddd d mmm yyyy').setHorizontalAlignment('left');
  sh.getRange(2, 3, rows, 1).setHorizontalAlignment('center');
  sh.getRange(2, 6, rows, 1).setWrap(true);
  sh.getRange(2, 7, rows, 1).setNumberFormat('yyyy-mm-dd H:mm:ss');   // ลงระบบเมื่อ (แถวที่ถูกเรียงใหม่จะเป็นค่าวันที่)
  sh.getRange(2, 8, rows, 2).setNumberFormat('ddd d mmm yyyy').setHorizontalAlignment('left');
  sh.getRange(2, 10, rows, 1).setHorizontalAlignment('center');
  [70, 140, 100, 160, 110, 260, 150, 140, 140, 90].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  band(sh, sh.getRange(2, 1, rows, n));
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=LEFT($A2,' + MONTH_DIVIDER.length + ')="' + MONTH_DIVIDER + '"')
      .setBackground('#cfe3dd').setFontColor(C.title).setBold(true).setRanges([sh.getRange(2, 1, rows, n)]).build(),   // แถวคั่นเดือน
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('ลาป่วย')
      .setFontColor('#b4282f').setBold(true).setRanges([sh.getRange(2, 3, rows, 1)]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('ลาพักผ่อน')
      .setFontColor('#0e5a52').setBold(true).setRanges([sh.getRange(2, 3, rows, 1)]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(OFFSITE)
      .setFontColor('#6b4fb0').setBold(true).setRanges([sh.getRange(2, 3, rows, 1)]).build()
  ]);
  tidyLeaveSheet(sh);
  return sh;
}

// แท็บการลา: เรียงตามวันที่ลา (แล้วตามชื่อ) และมีแถวคั่นก่อนแต่ละเดือน
// เขียนตารางใหม่ทั้งหมด แท็บนี้ไม่มีสูตร แถวที่หัวหน้าเพิ่มเองก็ถูกจัดเรียงด้วย
function tidyLeaveSheet(sh) {
  const n = sh.getLastRow() - 1, w = LEAVE_HEADERS.length;
  if (n < 1) return;
  const ymOf = d => Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy-MM');
  const rows = sh.getRange(2, 1, n, w).getValues().filter(r => !isMonthDivider(r[0]) && r[1] !== '' && r[1] !== null);
  const dated = rows.filter(r => r[1] instanceof Date), other = rows.filter(r => !(r[1] instanceof Date));
  dated.sort((a, b) => a[1] - b[1] || String(a[3]).localeCompare(String(b[3]), 'th') || String(a[0]).localeCompare(String(b[0])));
  const out = [];
  let ym = '';
  dated.forEach(r => {
    const m = ymOf(r[1]);
    if (m !== ym) { out.push(monthDividerRow(m, w)); ym = m; }
    out.push(r);
  });
  other.forEach(r => out.push(r));   // วันที่พิมพ์ผิดรูปแบบ: ไว้ท้ายตาราง
  sh.getRange(2, 1, n, w).clearContent();
  if (!out.length) return;
  if (out.length + 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), out.length + 1 - sh.getMaxRows());
  sh.getRange(2, 1, out.length, w).setValues(out);
}

/* ---------- สรุปการลารายเดือน (แยกตามผู้ลา) ---------- */
function buildLeaveSummary(ss) {
  const sh = sheet(ss, LEAVE_SUM);
  sh.clear();
  sh.getBandings().forEach(b => b.remove());
  const V = "'" + LEAVE + "'!";
  const head = ['เดือน', 'ผู้ลา', 'ลาป่วย', 'ลาพักผ่อน', 'รวม', 'วันที่ลา'];
  trimColumns(sh, head.length);
  sh.setTabColor('#b4282f');

  sh.getRange('A1').setValue('สรุปการลารายเดือน').setFontSize(16).setFontWeight('bold').setFontColor(C.title);
  sh.setRowHeight(1, 34);
  // ลาบ่ายนับครึ่งวัน: นับทุกแถว แล้วหักครึ่งหนึ่งของแถวที่ช่วง = บ่าย
  const half = (c) => '(COUNTIFS(' + c + ')-0.5*COUNTIFS(' + c + ',' + V + 'J2:J,"บ่าย")-0.5*COUNTIFS(' + c + ',' + V + 'J2:J,"เช้า"))';
  const yr = (type) => half(V + 'B2:B,">="&DATE(YEAR(TODAY()),1,1),' + V + 'B2:B,"<="&DATE(YEAR(TODAY()),12,31),' + V + 'C2:C,"' + type + '"');
  sh.getRange('A2').setFormula('="ปีนี้ทุกคน · ลาป่วย "&' + yr('ลาป่วย') + '&" วัน · ลาพักผ่อน "&' + yr('ลาพักผ่อน') + '&" วัน"')
    .setFontColor(C.muted);

  sh.getRange(4, 1, 1, head.length).setValues([head]);
  styleHeader(sh, 4, head.length);

  // แถวละหนึ่งคนต่อหนึ่งเดือน เรียงเดือนล่าสุดก่อน แล้วเรียงตามชื่อ
  sh.getRange('A5').setFormula('=IFERROR(SORT(UNIQUE(FILTER({ARRAYFORMULA(EOMONTH(' + V + 'B2:B,-1)+1),' + V + 'D2:D},ISNUMBER(' + V + 'B2:B),' + V + 'C2:C<>"' + OFFSITE + '")),1,FALSE,2,TRUE),)');   // งานนอกสถานที่ไม่นับเป็นการลา
  const cnt = (type) => half(V + 'B2:B,">="&m,' + V + 'B2:B,"<="&EOMONTH(m,0),' + V + 'D2:D,n,' + V + 'C2:C,"' + type + '"');
  // วันที่ลาเรียงตามวัน วันที่ลาบ่ายมีคำว่า "บ่าย" ต่อท้าย
  const days = (type) => 'IFERROR("' + type.replace('ลา', '') + ' "&TEXTJOIN(", ",TRUE,INDEX(SORT(FILTER({' + V + 'B2:B,ARRAYFORMULA(TEXT(' +
    V + 'B2:B,"d")&IF(' + V + 'J2:J="บ่าย"," บ่าย",IF(' + V + 'J2:J="เช้า"," เช้า","")))},' + V + 'B2:B>=m,' + V + 'B2:B<=EOMONTH(m,0),' + V + 'D2:D=n,' + V + 'C2:C="' + type + '"),1,TRUE),0,2)),"")';
  sh.getRange('C5').setFormula('=MAP(A5:A,B5:B,LAMBDA(m,n,IF(m="",,' + cnt('ลาป่วย') + ')))');
  sh.getRange('D5').setFormula('=MAP(A5:A,B5:B,LAMBDA(m,n,IF(m="",,' + cnt('ลาพักผ่อน') + ')))');
  sh.getRange('E5').setFormula('=MAP(C5:C,D5:D,LAMBDA(s,v,IF(AND(s="",v=""),,s+v)))');
  sh.getRange('F5').setFormula('=MAP(A5:A,B5:B,LAMBDA(m,n,IF(m="",,TRIM(' + days('ลาป่วย') + '&"   "&' + days('ลาพักผ่อน') + '))))');

  const rows = sh.getMaxRows() - 4;
  sh.getRange(5, 1, rows, 1).setNumberFormat('mmmm yyyy').setHorizontalAlignment('left');
  sh.getRange(5, 2, rows, 1).setFontWeight('bold');
  sh.getRange(5, 3, rows, 3).setNumberFormat('0.0 "วัน"').setHorizontalAlignment('center');
  sh.getRange(5, 6, rows, 1).setWrap(true);
  [130, 200, 90, 100, 80, 340].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  band(sh, sh.getRange(5, 1, rows, head.length));
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0)
      .setFontColor('#b4282f').setBold(true).setRanges([sh.getRange(5, 3, rows, 1)]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0)
      .setFontColor('#0e5a52').setBold(true).setRanges([sh.getRange(5, 4, rows, 1)]).build()
  ]);
  return sh;
}

/* ---------- จุดทำงาน (อ้างอิง) ---------- */
function buildSites(ss) {
  const sh = sheet(ss, SITES);
  sh.clear();
  const head = ['จุดทำงาน', 'จังหวัด', 'ภาค', 'ละติจูด', 'ลองจิจูด', 'รัศมี (ม.)', 'แผนที่'];
  trimColumns(sh, head.length);
  sh.getRange(1, 1, 1, head.length).setValues([head]);
  styleHeader(sh, 1, head.length);
  const rows = SITE_LIST.map(s => s.concat(['=HYPERLINK("https://www.google.com/maps?q=' + s[3] + ',' + s[4] + '","เปิดแผนที่")']));
  sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  sh.getRange(2, 4, rows.length, 2).setNumberFormat('0.00000');
  sh.getRange(2, 2, rows.length, 6).setHorizontalAlignment('center');
  [300, 100, 170, 100, 100, 90, 100].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.getRange(rows.length + 3, 1).setValue('รายการนี้ใช้อ้างอิงเท่านั้น การเพิ่มหรือแก้จุดทำงานให้ทำในแท็บ "จุดทำงาน" ของแอป')
    .setFontColor(C.muted).setFontStyle('italic');
  band(sh, sh.getRange(2, 1, rows.length, head.length));
  return sh;
}

/* ===================== แดชบอร์ด (หน้าเว็บแยก dashboard.html) =====================
 * หน้าแดชบอร์ดขอข้อมูลรายเดือนผ่าน doPost action "dashboard" ต้องส่งรหัสผ่านที่ตรงกับ DASH_PASSWORD
 * ดูลิงก์ได้จากเมนู ระบบเช็คอิน → ลิงก์แดชบอร์ด
 */
const DASH_PAGE = 'https://iamsigarrrsky.github.io/selfie-checkin/dashboard.html';
const DASH_PASSWORD = '';   // รหัสผ่านแดชบอร์ด ใส่ตอนวางโค้ดใน Apps Script (ไม่เก็บใน GitHub) เว้นว่าง = ไม่ต้องใช้รหัส

// ข้อมูลเช็คอินและการลาของเดือนที่ขอ (ไม่รวมรายการทดสอบ) หน้าเว็บคำนวณสรุปเอง
function dashboardData(req) {
  if (DASH_PASSWORD && String(req.password || '') !== DASH_PASSWORD) return { ok: false, badPassword: true, error: 'รหัสผ่านไม่ถูกต้อง' };
  const tz = 'Asia/Bangkok', fmt = d => Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  const ym = /^\d{4}-\d{2}$/.test(String(req.month || '')) ? req.month : Utilities.formatDate(new Date(), tz, 'yyyy-MM');
  const ss = book(), records = [], leaves = [];
  const log = ss.getSheetByName(LOG), lv = ss.getSheetByName(LEAVE);
  const nLog = log ? log.getLastRow() - 1 : 0, nLv = lv ? lv.getLastRow() - 1 : 0;
  const vals = nLog > 0 ? log.getRange(2, 1, nLog, HEADERS.length).getValues() : [];
  const times = nLog > 0 ? log.getRange(2, 3, nLog, 1).getDisplayValues() : [];
  const lvVals = nLv > 0 ? lv.getRange(2, 1, nLv, LEAVE_HEADERS.length).getValues() : [];
  // ชื่อเดียวกันที่พิมพ์ต่างกันรวมเป็นคนเดียว (กติกาเดียวกับใบลงชื่อ)
  const canon = nameMerger(vals.map(v => v[4]).concat(lvVals.map(v => v[3])), signAliases());
  vals.forEach((v, i) => {
    if (!(v[1] instanceof Date) || v[14] === 'ใช่' || !normName(v[4])) return;
    const d = fmt(v[1]), t = String(times[i][0]).match(/^(\d{1,2}):(\d{2})/);
    if (d.slice(0, 7) !== ym || !t) return;
    records.push({
      d: d, t: ('0' + t[1]).slice(-2) + ':' + t[2], out: v[3] === 'เช็คเอาท์' || v[3] === 'ออกงาน',
      name: canon(v[4]), site: String(v[6] || ''), region: v[COL_REGION - 1] || regionOf(v[6]),
      lat: typeof v[9] === 'number' ? v[9] : null, lng: typeof v[10] === 'number' ? v[10] : null,
      photo: String(v[COL_PHOTO_URL - 1] || '')
    });
  });
  lvVals.forEach(v => {
    if (!(v[1] instanceof Date) || !normName(v[3])) return;
    const d = fmt(v[1]);
    if (d.slice(0, 7) === ym) leaves.push({ d: d, type: String(v[2]), name: canon(v[3]), note: String(v[5] || ''), told: v[7] instanceof Date ? fmt(v[7]) : '', approved: v[8] instanceof Date ? fmt(v[8]) : '', period: String(v[9] || '') });
  });
  return {
    ok: true, month: ym, today: fmt(new Date()), records: records, leaves: leaves,
    regions: REGIONS.map(r => r.name).concat([OTHER_REGION]),
    sites: SITE_LIST.map(s => ({ name: s[0], region: s[2], lat: s[3], lng: s[4], radius: s[5] }))
  };
}

function showDashboardLink() {
  const url = DASH_PAGE;
  const html = '<div style="font:14px sans-serif;line-height:1.7">' +
    '<a href="' + url + '" target="_blank">เปิดแดชบอร์ด</a><br>' +
    '<input value="' + url + '" style="width:100%;font:12px monospace" onclick="this.select()" readonly><br>' +
    '<span style="color:#888">เปิดลิงก์แล้วใส่รหัสผ่านแดชบอร์ด</span></div>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(520).setHeight(150), 'ลิงก์แดชบอร์ด');
}


/* ===================== ใบลงชื่อปฏิบัติงาน (ไฟล์แยก หนึ่งแท็บต่อหนึ่งคน ดาวน์โหลดเป็น Excel) ===================== */
const SIGN_SHEET_ID = '';   // ID ของไฟล์ใบลงชื่อ (ไฟล์ Google Sheet อีกไฟล์)
const SIGN_CFG = 'ตั้งค่า', SIGN_NAMES = 'รายชื่อ', SIGN_HOLIDAYS = 'วันหยุด', SIGN_TAG = 'ci.signsheet';
// Google Sheet ไม่มีฟอนต์ TH Sarabun New: บนจอใช้ Sarabun แล้วเปลี่ยนเป็น TH Sarabun New ขนาด 16 ตอนส่งออกเป็น Excel
const SIGN_FONT = 'Sarabun', SIGN_SIZE = 13, EXCEL_FONT = 'TH Sarabun New', EXCEL_SIZE = 16;
const EXCEL_FOLDER = 'ใบลงชื่อ (Excel)';
const TH_MONTHS = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม',
  'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'];
const TH_DAYS = ['วันอาทิตย์', 'วันจันทร์', 'วันอังคาร', 'วันพุธ', 'วันพฤหัสบดี', 'วันศุกร์', 'วันเสาร์'];
// หัวกระดาษบรรทัดที่ 2 ของแต่ละภาค (แก้ได้ในแท็บตั้งค่าของไฟล์ใบลงชื่อ)
const SIGN_CENTERS = [
  ['ส่วนกลาง', 'สำนักงานปรมาณูเพื่อสันติ กรุงเทพมหานคร'],
  ['ภาคเหนือ', 'ศูนย์ปรมาณูเพื่อสันติภูมิภาค ภาคเหนือ จังหวัดเชียงใหม่'],
  ['ภาคตะวันออกเฉียงเหนือ', 'ศูนย์ปรมาณูเพื่อสันติภูมิภาค ภาคตะวันออกเฉียงเหนือ จังหวัดขอนแก่น'],
  ['ภาคใต้', 'ศูนย์ปรมาณูเพื่อสันติภูมิภาค ภาคใต้ จังหวัดสงขลา'],
  ['ภาคตะวันออก', 'ศูนย์ปรมาณูเพื่อสันติภูมิภาค ภาคตะวันออก จังหวัดระยอง'],
  [OTHER_REGION, 'สำนักงานปรมาณูเพื่อสันติ']
];
const SIGN_SIGNER = ['ลงชื่อ.................................................', '(นางสาวธนวรรณ  แจ่มสุวรรณ)',
  'ผชช.เฉพาะด้านพัฒนาระบบบริหารจัดการด้านพลังงานปรมาณู', 'ปฏิบัติหน้าที่ หปสภ.', '......./......../............'];
// วันหยุดราชการที่วันที่ตายตัว วันหยุดทางพุทธศาสนาและวันหยุดชดเชยต้องเพิ่มเองในแท็บวันหยุด
const SIGN_FIXED_HOLIDAYS = [['01-01', 'วันขึ้นปีใหม่'], ['04-06', 'วันจักรี'], ['04-13', 'วันสงกรานต์'], ['04-14', 'วันสงกรานต์'],
  ['04-15', 'วันสงกรานต์'], ['05-04', 'วันฉัตรมงคล'], ['06-03', 'วันเฉลิมพระชนมพรรษาสมเด็จพระราชินี'],
  ['07-28', 'วันเฉลิมพระชนมพรรษาพระบาทสมเด็จพระเจ้าอยู่หัว'], ['08-12', 'วันแม่แห่งชาติ'], ['10-13', 'วันนวมินทรมหาราช'],
  ['10-23', 'วันปิยมหาราช'], ['12-05', 'วันพ่อแห่งชาติ'], ['12-10', 'วันรัฐธรรมนูญ'], ['12-31', 'วันสิ้นปี']];

function signBook() {
  if (!SIGN_SHEET_ID) throw new Error('ยังไม่ได้ใส่ SIGN_SHEET_ID');
  return SpreadsheetApp.openById(SIGN_SHEET_ID);
}

function onSignOpen() {
  SpreadsheetApp.getUi().createMenu('ใบลงชื่อ')
    .addItem('สร้าง/อัปเดตใบลงชื่อ (เดือนในแท็บตั้งค่า)', 'makeSignSheets')
    .addSeparator()
    .addItem('ส่งออกเป็น Excel', 'exportSignExcel')
    .addSeparator()
    .addItem('ลบข้อมูลทั้งเดือน (หลังตรวจหลักฐานเสร็จ)…', 'deleteMonth')
    .addToUi();
}

/** ส่งออกแท็บใบลงชื่อทั้งหมดเป็นไฟล์ .xlsx ใน Drive (ฟอนต์ TH Sarabun New พอดีกระดาษ A4 หนึ่งหน้า) */
function exportSignExcel() {
  const ss = signBook(), ui = SpreadsheetApp.getUi();
  const tabs = ss.getSheets().filter(isSignTab);
  if (!tabs.length) { ui.alert('ยังไม่มีใบลงชื่อ: กดเมนู ใบลงชื่อ → สร้าง/อัปเดตใบลงชื่อ ก่อน'); return; }
  const month = (String(tabs[0].getRange('A2').getValue()).match(/ประจำเดือน\s+(.+)$/) || [])[1] || '';
  const name = 'ใบลงชื่อ ' + month + '.xlsx';
  const file = buildSignExcel(ss, name);
  const html = '<div style="font:14px sans-serif;line-height:1.7">' + name + '<br>' +
    '<a href="https://drive.google.com/uc?export=download&id=' + file.getId() + '" target="_blank">ดาวน์โหลดไฟล์ Excel</a>' +
    ' · <a href="' + file.getUrl() + '" target="_blank">เปิดใน Drive</a><br>' +
    '<span style="color:#888">เก็บไว้ในโฟลเดอร์ "' + EXCEL_FOLDER + '" ใน Google Drive</span></div>';
  ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(420).setHeight(130), 'ส่งออกเป็น Excel แล้ว');
}

function buildSignExcel(ss, name) {
  SpreadsheetApp.flush();
  // แถวที่ QR เริ่ม (ใต้ป้าย "ระบบเช็คอิน") ทุกแท็บในเดือนเดียวกันอยู่แถวเดียวกัน
  const first = ss.getSheets().filter(isSignTab)[0];
  const label = first && first.createTextFinder(SIGN_QR_LABELS[0]).matchEntireCell(true).findNext();
  const qrRow = label ? label.getRow() + 1 : 0;
  // คัดลอกไฟล์ชั่วคราว ตัดแท็บตั้งค่าออก แล้วให้ Google แปลงเป็น .xlsx
  const tmp = ss.copy('ส่งออกชั่วคราว ' + name);
  const tmpFile = DriveApp.getFileById(tmp.getId());
  try {
    [SIGN_CFG, SIGN_NAMES, SIGN_HOLIDAYS].forEach(n => { const s = tmp.getSheetByName(n); if (s) tmp.deleteSheet(s); });
    SpreadsheetApp.flush();
    const xlsx = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx',
      { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob().setContentType('application/zip');
    const parts = addQrToXlsx(Utilities.unzip(xlsx).map(fixExcelPart), qrRow);
    const out = Utilities.zip(parts, name).setContentType(MimeType.MICROSOFT_EXCEL);
    const it = DriveApp.getFoldersByName(EXCEL_FOLDER);
    const folder = it.hasNext() ? it.next() : DriveApp.createFolder(EXCEL_FOLDER);
    const old = folder.getFilesByName(name);   // ส่งออกเดือนเดิมซ้ำ: แทนไฟล์เก่า
    while (old.hasNext()) old.next().setTrashed(true);
    return folder.createFile(out);
  } finally {
    tmpFile.setTrashed(true);
  }
}

// ฝังรูป QR ลงไฟล์ Excel เอง (Google ไม่ยอมใส่รูปลงไฟล์ใบลงชื่อ) ทุกแท็บที่ส่งออกเป็นใบลงชื่อ
// ใบแรกกลางคอลัมน์ A–B ใบที่สองกลางคอลัมน์ C–D เริ่มที่แถว qrRow
function addQrToXlsx(parts, qrRow) {
  if (!qrRow) return parts;
  const imgs = SIGN_QR_URLS.map(u => { try { return UrlFetchApp.fetch(u).getBlob().getBytes(); } catch (e) { return null; } });
  if (imgs.some(b => !b)) { console.warn('โหลดรูป QR ไม่ได้ ไฟล์ Excel จะไม่มี QR'); return parts; }
  const byName = {};
  parts.forEach(p => { byName[p.getName()] = p; });
  const out = parts.slice(), px = 9525, size = 140 * px;
  const offset = col => Math.round((SIGN_COL_WIDTHS[col] + SIGN_COL_WIDTHS[col + 1] - 140) / 2) * px;
  const pic = (i, col) => '<xdr:oneCellAnchor><xdr:from><xdr:col>' + col + '</xdr:col><xdr:colOff>' + offset(col) +
    '</xdr:colOff><xdr:row>' + (qrRow - 1) + '</xdr:row><xdr:rowOff>38100</xdr:rowOff></xdr:from>' +
    '<xdr:ext cx="' + size + '" cy="' + size + '"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + (i + 2) + '" name="QR ' + (i + 1) + '"/>' +
    '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rIdQr' + (i + 1) +
    '"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + size + '" cy="' + size +
    '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>';
  const drawingXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr ' +
    'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' + pic(0, 0) + pic(1, 2) + '</xdr:wsDr>';
  const drawingRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    imgs.map((b, i) => '<Relationship Id="rIdQr' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" ' +
      'Target="../media/qr-' + (i + 1) + '.png"/>').join('') + '</Relationships>';

  // แต่ละแท็บมีไฟล์ drawing ว่างอยู่แล้ว (ดูจาก rels ของแท็บ) แทนด้วย drawing ที่มีรูป QR
  let added = 0;
  Object.keys(byName).filter(n => /^xl\/worksheets\/_rels\/sheet\d+\.xml\.rels$/.test(n)).forEach(n => {
    const m = byName[n].getDataAsString('UTF-8').match(/Target="\.\.\/drawings\/(drawing\d+\.xml)"/);
    if (!m) return;
    const path = 'xl/drawings/' + m[1], relsPath = 'xl/drawings/_rels/' + m[1] + '.rels';
    const idx = out.findIndex(p => p.getName() === path);
    const blob = Utilities.newBlob(drawingXml, 'application/xml', path);
    if (idx >= 0) out[idx] = blob; else out.push(blob);
    const ridx = out.findIndex(p => p.getName() === relsPath);
    const rblob = Utilities.newBlob(drawingRels, 'application/xml', relsPath);
    if (ridx >= 0) out[ridx] = rblob; else out.push(rblob);
    added++;
  });
  if (!added) return parts;
  imgs.forEach((b, i) => out.push(Utilities.newBlob(b, 'image/png', 'xl/media/qr-' + (i + 1) + '.png')));
  const ct = out.findIndex(p => p.getName() === '[Content_Types].xml');
  let ctXml = out[ct].getDataAsString('UTF-8');
  if (!/Extension="png"/i.test(ctXml)) ctXml = ctXml.replace(/(<Types[^>]*>)/, '$1<Default Extension="png" ContentType="image/png"/>');
  if (ctXml.indexOf('/xl/drawings/') < 0 && !/Extension="xml"[^>]*drawing/.test(ctXml)) {
    // ไฟล์ drawing ที่ Google ส่งออกมีชนิดลงทะเบียนอยู่แล้ว กรณีไม่มีก็เพิ่มให้
    Object.keys(byName).filter(n => /^xl\/drawings\/drawing\d+\.xml$/.test(n)).forEach(n => {
      ctXml = ctXml.replace('</Types>', '<Override PartName="/' + n + '" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>');
    });
  }
  out[ct] = Utilities.newBlob(ctXml, 'application/xml', '[Content_Types].xml');
  return out;
}

// แก้ไฟล์ภายใน .xlsx: ฟอนต์ Sarabun → TH Sarabun New (ขยายขนาดตามสัดส่วน) และตั้งหน้ากระดาษ A4 แนวตั้ง พอดีหนึ่งหน้า
function fixExcelPart(blob) {
  const path = blob.getName();
  const isSheet = /^xl\/worksheets\/sheet\d+\.xml$/.test(path);
  if (path !== 'xl/styles.xml' && !isSheet) return blob;
  let xml = blob.getDataAsString('UTF-8');
  if (path === 'xl/styles.xml') {
    xml = xml.replace(/<font>([\s\S]*?)<\/font>/g, (all, inner) => {
      if (inner.indexOf('"' + SIGN_FONT + '"') < 0) return all;
      return '<font>' + inner.replace('"' + SIGN_FONT + '"', '"' + EXCEL_FONT + '"')
        .replace(/<sz val="([\d.]+)"\s*\/>/, (m, s) => '<sz val="' + Math.round(+s * EXCEL_SIZE / SIGN_SIZE) + '"/>') + '</font>';
    });
  } else {
    // ลำดับแท็กใน worksheet ต้องถูกตามมาตรฐาน ไม่งั้น Excel จะขึ้นว่าไฟล์เสีย
    const setup = '<pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="1"/>';
    // ช่องสูตร IMAGE() (QR บนจอ Google Sheet) ใน Excel รุ่นเก่าจะขึ้น #NAME? ทำเป็นช่องว่าง รูป QR ใส่แยกเป็น drawing แทน
    xml = xml.replace(/<c ([^>]*?)>\s*<f>IMAGE\([\s\S]*?<\/f>[\s\S]*?<\/c>/g, (m, attrs) => '<c ' + attrs.replace(/\s*t="[^"]*"/, '') + '/>');
    // ไม่ให้ Excel แสดงหรือพิมพ์เส้นตารางของเซลล์ว่าง (เส้นที่ต้องการมีเฉพาะกรอบตารางที่ใส่ไว้เอง)
    xml = xml.replace(/<printOptions[^>]*\/>/g, '');
    xml = xml.replace(/<sheetView\b([^>]*?)(\/?)>/g, (m, attrs, close) =>
      '<sheetView' + attrs.replace(/\s*showGridLines="[^"]*"/, '') + ' showGridLines="0"' + close + '>');
    xml = xml.replace(/<pageSetup[^>]*\/>/g, '');
    if (/<pageMargins[^>]*\/>/.test(xml)) xml = xml.replace(/(<pageMargins[^>]*\/>)/, '$1' + setup);
    else {
      const at = ['<headerFooter', '<rowBreaks', '<colBreaks', '<drawing', '<legacyDrawing', '<tableParts', '<extLst', '</worksheet>']
        .map(t => xml.indexOf(t)).filter(i => i >= 0).sort((a, b) => a - b)[0];
      xml = xml.slice(0, at) + '<pageMargins left="0.6" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>' + setup + xml.slice(at);
    }
    xml = xml.replace(/<pageSetUpPr[^>]*\/>/g, '');
    xml = /<sheetPr[^>]*\/>/.test(xml) ? xml.replace(/<sheetPr([^>]*)\/>/, '<sheetPr$1><pageSetUpPr fitToPage="1"/></sheetPr>')
      : xml.indexOf('</sheetPr>') >= 0 ? xml.replace('</sheetPr>', '<pageSetUpPr fitToPage="1"/></sheetPr>')
      : xml.replace(/(<worksheet[^>]*>)/, '$1<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>');
  }
  return Utilities.newBlob(xml, 'application/xml', path);
}

// ใช้ตรวจโครงสร้างไฟล์ที่ Google แปลงออกมา (ดูผลใน Execution log)
function debugSignExcel() {
  const ss = signBook();
  const xlsx = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx',
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob().setContentType('application/zip');
  Utilities.unzip(xlsx).forEach(b => {
    const s = b.getDataAsString('UTF-8');
    Logger.log(b.getName() + ' (' + s.length + ')');
    if (b.getName() === 'xl/styles.xml') Logger.log((s.match(/<fonts[\s\S]*?<\/fonts>/) || [''])[0].slice(0, 1500));
    if (b.getName() === 'xl/worksheets/sheet1.xml') Logger.log(s.slice(0, 600) + ' … ' + s.slice(-900));
  });
}

/** กด Run หนึ่งครั้ง: สร้างแท็บตั้งค่า/รายชื่อ/วันหยุด ในไฟล์ใบลงชื่อ และติดตั้งเมนู (รันซ้ำได้ ค่าที่แก้ไว้ไม่หาย) */
function setupSignSheet() {
  const ss = signBook();
  ss.setSpreadsheetLocale('th_TH');
  ss.setSpreadsheetTimeZone('Asia/Bangkok');
  if (ScriptApp.getProjectTriggers().every(t => t.getHandlerFunction() !== 'onSignOpen')) {
    ScriptApp.newTrigger('onSignOpen').forSpreadsheet(ss).onOpen().create();
  }
  // อัปเดตใบลงชื่อเองทุกชั่วโมง (เดือนที่เลือกในแท็บตั้งค่า) ไม่ต้องกดเมนู
  if (ScriptApp.getProjectTriggers().every(t => t.getHandlerFunction() !== 'makeSignSheets')) {
    ScriptApp.newTrigger('makeSignSheets').timeBased().everyHours(1).create();
  }

  // ตั้งค่า: เดือน ปี หัวกระดาษแต่ละภาค ผู้ลงนาม
  const cfg = sheet(ss, SIGN_CFG);
  trimColumns(cfg, 3);
  cfg.getRange('A1').setValue('ตั้งค่าใบลงชื่อ').setFontSize(16).setFontWeight('bold').setFontColor(C.title);
  cfg.getRange('A3:A4').setValues([['เดือน'], ['ปี (พ.ศ.)']]).setFontWeight('bold');
  const now = new Date();
  if (!cfg.getRange('B3').getValue()) cfg.getRange('B3').setValue(TH_MONTHS[now.getMonth()]);
  if (!cfg.getRange('B4').getValue()) cfg.getRange('B4').setValue(now.getFullYear() + 543);
  cfg.getRange('B3').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(TH_MONTHS, true).build());
  cfg.getRange('B4').setNumberFormat('0');
  cfg.getRange('B3:B4').setBackground(C.warn).setFontWeight('bold').setHorizontalAlignment('left');
  cfg.getRange('C3').setValue('← เลือกเดือนและปี แล้วกดเมนู ใบลงชื่อ → สร้าง/อัปเดตใบลงชื่อ').setFontColor(C.muted);

  cfg.getRange('A6:B6').setValues([['ภาค', 'หัวกระดาษบรรทัดที่ 2 (ต่อท้ายด้วย "ประจำเดือน …" ให้อัตโนมัติ)']]);
  styleHeader(cfg, 6, 2);
  cfg.setFrozenRows(0);
  const have = cfg.getRange(7, 1, SIGN_CENTERS.length, 2).getValues();
  cfg.getRange(7, 1, SIGN_CENTERS.length, 2).setValues(SIGN_CENTERS.map((c, i) => [c[0], have[i][1] || c[1]]));

  const sRow = 8 + SIGN_CENTERS.length;
  cfg.getRange(sRow, 1, 1, 2).setValues([['บรรทัด', 'ผู้ลงนามรับรอง (ท้ายใบลงชื่อทุกคน)']]);
  styleHeader(cfg, sRow, 2);
  cfg.setFrozenRows(0);
  const haveS = cfg.getRange(sRow + 1, 2, SIGN_SIGNER.length, 1).getValues();
  cfg.getRange(sRow + 1, 1, SIGN_SIGNER.length, 2).setValues(SIGN_SIGNER.map((s, i) => [i + 1, haveS[i][0] || s]));
  cfg.getRange(sRow + 1, 1, SIGN_SIGNER.length, 1).setHorizontalAlignment('center');
  [150, 520, 420].forEach((w, i) => cfg.setColumnWidth(i + 1, w));
  cfg.setTabColor(C.head);

  // รายชื่อ: เพิ่มชื่อใหม่ให้อัตโนมัติ เอาเครื่องหมายออกถ้าไม่ต้องทำใบลงชื่อให้คนนั้น
  const nm = sheet(ss, SIGN_NAMES);
  trimColumns(nm, 5);
  nm.getRange(1, 1, 1, 5).setValues([['ชื่อ-สกุล', 'ภาค (ว่าง = ตามจุดที่เช็คอิน)', 'ทำใบลงชื่อ', 'รวมกับชื่อ (ถ้าเป็นคนเดียวกัน)', 'ตำแหน่ง (ว่าง = ' + SIGN_DEFAULT_POSITION + ')']]);
  styleHeader(nm, 1, 5);
  nm.getRange(2, 2, nm.getMaxRows() - 1, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(SIGN_CENTERS.map(c => c[0]), true).setAllowInvalid(false).build());
  nm.getRange(2, 3, nm.getMaxRows() - 1, 1).setHorizontalAlignment('center');
  [280, 220, 110, 280, 300].forEach((w, i) => nm.setColumnWidth(i + 1, w));
  nm.getRange(2, 5, nm.getMaxRows() - 1, 1).clearDataValidations();   // คอลัมน์ตำแหน่งเป็นข้อความ ไม่ใช่ช่องติ๊ก
  nm.setTabColor(C.head);

  // วันหยุดราชการ: ใส่วันที่ตายตัวของปีที่ตั้งไว้ให้ก่อน
  const hd = sheet(ss, SIGN_HOLIDAYS);
  trimColumns(hd, 4);
  hd.getRange(1, 1, 1, 2).setValues([['วันที่', 'ชื่อวันหยุด']]);
  styleHeader(hd, 1, 2);
  if (hd.getLastRow() < 2) {
    const y = Number(cfg.getRange('B4').getValue()) - 543;
    hd.getRange(2, 1, SIGN_FIXED_HOLIDAYS.length, 2)
      .setValues(SIGN_FIXED_HOLIDAYS.map(h => [dateSerial(y + '-' + h[0]), h[1]]));
  }
  hd.getRange(2, 1, hd.getMaxRows() - 1, 1).setNumberFormat('ddd d mmm yyyy').setHorizontalAlignment('left');
  [160, 360, 20, 340].forEach((w, i) => hd.setColumnWidth(i + 1, w));
  hd.getRange('D1').setValue('เพิ่มวันหยุดทางพุทธศาสนา วันหยุดชดเชย และวันหยุดพิเศษตามประกาศ ครม. เอง ' +
    '(พิมพ์วันที่แบบ 2026-03-03) ปีใหม่ให้เพิ่มแถวของปีนั้นต่อท้าย').setFontColor(C.muted).setWrap(true);
  hd.setTabColor(C.head);

  ss.getSheets().forEach(s => {   // ลบชีตว่างเริ่มต้น (Sheet1 / แผ่น1)
    if ([SIGN_CFG, SIGN_NAMES, SIGN_HOLIDAYS].indexOf(s.getName()) < 0 && s.getLastRow() === 0 && !isSignTab(s)) ss.deleteSheet(s);
  });
  orderSignTabs(ss);
}

function isSignTab(s) {
  return s.getDeveloperMetadata().some(m => m.getKey() === SIGN_TAG);
}

// แท็บใบลงชื่อเรียงตามชื่อ แท็บตั้งค่าไว้ท้ายสุด
function orderSignTabs(ss) {
  const people = ss.getSheets().filter(isSignTab).map(s => s.getName()).sort((a, b) => a.localeCompare(b, 'th'));
  people.concat([SIGN_CFG, SIGN_NAMES, SIGN_HOLIDAYS]).forEach((name, i) => {
    const s = ss.getSheetByName(name);
    if (s) { ss.setActiveSheet(s); ss.moveActiveSheet(i + 1); }
  });
  ss.setActiveSheet(ss.getSheets()[0]);
}

function normName(s) {
  return String(s || '').replace(/\s+/g, ' ').trim();
}

// ชื่อที่ตัดคำนำหน้าออก ใช้เทียบว่าเป็นคนเดียวกัน
const NAME_PREFIX = /^(นางสาว|นาง|นาย|น\.ส\.|นส\.|ดร\.|ว่าที่\s*ร\.ต\.)\s*/;
function nameKey(s) {
  return normName(s).replace(NAME_PREFIX, '').trim();
}

// คืนฟังก์ชันแปลงชื่อที่พิมพ์ → ชื่อหลัก: ตัดคำนำหน้า, พิมพ์แค่ชื่อต้นรวมกับชื่อเต็มที่ขึ้นต้นตรงกัน (ถ้ามีคนเดียว),
// และตามที่กรอกไว้ในคอลัมน์ "รวมกับชื่อ" ของแท็บรายชื่อ (aliases: ชื่อ → ชื่อหลัก)
function nameMerger(names, aliases) {
  aliases = aliases || {};
  const seen = {};
  names.forEach(n => { const k = nameKey(n); if (k) seen[k] = true; });
  Object.keys(aliases).forEach(a => { seen[nameKey(aliases[a])] = true; });
  const all = Object.keys(seen), firstOnly = {};
  all.forEach(k => {
    if (k.indexOf(' ') >= 0) return;
    const full = all.filter(f => f.indexOf(k + ' ') === 0);
    if (full.length === 1) firstOnly[k] = full[0];
  });
  return n => {
    let k = nameKey(n);
    if (aliases[k]) k = nameKey(aliases[k]);
    return firstOnly[k] || k;
  };
}

// คอลัมน์ "รวมกับชื่อ" ในแท็บรายชื่อของไฟล์ใบลงชื่อ (ใช้กับแดชบอร์ดด้วย)
function signAliases() {
  const a = {};
  try {
    const nm = SIGN_SHEET_ID ? signBook().getSheetByName(SIGN_NAMES) : null;
    if (nm && nm.getLastRow() > 1 && nm.getMaxColumns() >= 4) {
      nm.getRange(2, 1, nm.getLastRow() - 1, 4).getValues().forEach(r => {
        if (normName(r[0]) && normName(r[3])) a[nameKey(r[0])] = normName(r[3]);
      });
    }
  } catch (e) { /* ไม่มีไฟล์ใบลงชื่อ */ }
  return a;
}

/** สร้างใบลงชื่อของเดือนที่ตั้งไว้ คนละแท็บ (ดึงจากแท็บเช็คอินและการลาของไฟล์หลัก) */
function makeSignSheets() {
  const ss = signBook(), tz = 'Asia/Bangkok';
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) { /* รันจากหน้าแก้สคริปต์ */ }
  const say = msg => ui ? ui.alert(msg) : Logger.log(msg);
  const cfg = ss.getSheetByName(SIGN_CFG);
  if (!cfg) { say('ยังไม่ได้ตั้งค่า: รัน setupSignSheet ก่อน'); return; }
  const month = TH_MONTHS.indexOf(String(cfg.getRange('B3').getValue()).trim()) + 1;
  let yearBE = Number(cfg.getRange('B4').getValue());
  if (yearBE && yearBE < 2400) yearBE += 543;
  if (!month || !yearBE) { say('เลือกเดือนและปี (พ.ศ.) ในแท็บ "' + SIGN_CFG + '" ก่อน'); return; }
  const year = yearBE - 543, days = new Date(year, month, 0).getDate();
  const ym = year + '-' + ('0' + month).slice(-2);
  const keyOf = d => Utilities.formatDate(d, tz, 'yyyy-MM-dd');

  const centers = {};
  cfg.getRange(7, 1, SIGN_CENTERS.length, 2).getValues().forEach(r => { if (r[0]) centers[r[0]] = r[1]; });
  const signer = cfg.getRange(9 + SIGN_CENTERS.length, 2, SIGN_SIGNER.length, 1).getValues().map(r => r[0]);

  // อ่านข้อมูลทั้งหมดก่อน เพื่อรวมชื่อเดียวกันที่พิมพ์ต่างกันเป็นคนเดียว
  const log = book().getSheetByName(LOG), lv = book().getSheetByName(LEAVE);
  const nLog = log ? log.getLastRow() - 1 : 0, nLv = lv ? lv.getLastRow() - 1 : 0;
  const logVals = nLog > 0 ? log.getRange(2, 1, nLog, HEADERS.length).getValues() : [];
  const times = nLog > 0 ? log.getRange(2, 3, nLog, 1).getDisplayValues() : [];
  const lvVals = nLv > 0 ? lv.getRange(2, 1, nLv, LEAVE_HEADERS.length).getValues() : [];
  const nm = ss.getSheetByName(SIGN_NAMES);
  const nmRows = nm.getLastRow() > 1 ? nm.getRange(2, 1, nm.getLastRow() - 1, Math.min(5, nm.getMaxColumns())).getValues() : [];
  const aliases = {};
  nmRows.forEach(r => { if (normName(r[0]) && normName(r[3])) aliases[nameKey(r[0])] = normName(r[3]); });
  const canon = nameMerger(logVals.map(v => v[4]).concat(lvVals.map(v => v[3]), nmRows.map(r => r[0])), aliases);

  // เช็คอิน: เวลาเข้า = เช็คอินแรกของวัน, เวลาออก = เช็คเอาท์สุดท้ายของวัน (ไม่นับรายการทดสอบ)
  const people = {};
  const person = n => people[n] || (people[n] = { regions: {}, monthRegions: {}, days: {}, leaves: {} });
  logVals.forEach((v, i) => {
    const name = canon(v[4]);
    if (!name || !(v[1] instanceof Date) || v[14] === 'ใช่') return;
    const p = person(name), key = keyOf(v[1]), region = v[COL_REGION - 1] || regionOf(v[6]);
    p.regions[region] = (p.regions[region] || 0) + 1;
    if (key.slice(0, 7) !== ym) return;
    const m = String(times[i][0]).match(/^(\d{1,2}):(\d{2})/);
    if (!m) return;
    p.monthRegions[region] = (p.monthRegions[region] || 0) + 1;
    const t = ('0' + m[1]).slice(-2) + ':' + m[2], url = String(v[COL_PHOTO_URL - 1] || '');
    const d = p.days[key] || (p.days[key] = {});
    if (v[3] === 'เช็คเอาท์' || v[3] === 'ออกงาน') {
      if (!d.out || t > d.out.t) d.out = { t: t, url: url };
    } else if (!d.in || t < d.in.t) d.in = { t: t, url: url };
  });
  lvVals.forEach(v => {
    const name = canon(v[3]);
    if (!name || !(v[1] instanceof Date)) return;
    const key = keyOf(v[1]);
    // หมายเหตุในใบลงชื่อ: ลาบ่ายเขียนว่า "ลาบ่าย" (ตามด้วยประเภทการลา)
    if (key.slice(0, 7) !== ym) return;
    // หมายเหตุในใบลงชื่อ: "ลาเช้า (ลาป่วย)", "ทำงานนอกสถานที่: ไปที่ไหน"
    const half = v[9] === 'เช้า' || v[9] === 'บ่าย' ? v[9] : '';
    const text = v[2] === OFFSITE ? OFFSITE + (half ? ' (' + half + ')' : '') + (v[5] ? ': ' + v[5] : '')
      : half ? 'ลา' + half + ' (' + v[2] + ')' : v[2];
    const lv = person(name).leaves;
    lv[key] = lv[key] ? lv[key] + ' / ' + text : text;   // เช้ากับบ่ายคนละรายการในวันเดียวกัน
  });
  const holidays = {};
  const hd = ss.getSheetByName(SIGN_HOLIDAYS);
  if (hd && hd.getLastRow() > 1) {
    hd.getRange(2, 1, hd.getLastRow() - 1, 2).getValues().forEach(v => {
      if (v[0] instanceof Date) holidays[keyOf(v[0])] = String(v[1] || 'วันหยุดราชการ');
    });
  }

  // รายชื่อ: หนึ่งแถวต่อหนึ่งคน (ชื่อแบบเดียวกันรวมเป็นแถวเดียว) แถวที่กรอก "รวมกับชื่อ" ไว้คงไว้ตามเดิม
  const listed = {}, rows = [];
  const posOf = r => typeof r[4] === 'string' ? r[4].trim() : '';   // ตำแหน่ง (ค่าที่ไม่ใช่ข้อความ เช่น ช่องติ๊ก ถือว่าว่าง)
  nmRows.forEach(r => {
    if (!normName(r[0])) return;
    if (normName(r[3])) { rows.push([r[0], r[1], r[2], r[3], posOf(r)]); return; }
    const c = canon(r[0]);
    if (listed[c]) return;
    listed[c] = [c, r[1], r[2], '', posOf(r)];
    rows.push(listed[c]);
  });
  const fresh = Object.keys(people).filter(n => !listed[n] &&
    (Object.keys(people[n].days).length || Object.keys(people[n].leaves).length)).sort((a, b) => a.localeCompare(b, 'th'));
  fresh.forEach(n => { listed[n] = [n, '', true, '', '']; rows.push(listed[n]); });
  if (nm.getMaxColumns() < 5) nm.insertColumnsAfter(nm.getMaxColumns(), 5 - nm.getMaxColumns());
  nm.getRange(2, 5, nm.getMaxRows() - 1, 1).clearDataValidations();   // คอลัมน์ตำแหน่งเป็นข้อความ ไม่ใช่ช่องติ๊ก
  if (nm.getLastRow() > 1) nm.getRange(2, 1, nm.getLastRow() - 1, 5).clearContent();
  if (rows.length) {
    nm.getRange(2, 1, rows.length, 5).setValues(rows);
    nm.getRange(2, 3, rows.length, 1).insertCheckboxes();
  }

  const names = Object.keys(listed).filter(n => listed[n][2] === true).sort((a, b) => a.localeCompare(b, 'th'));
  const top = o => Object.keys(o).sort((a, b) => o[b] - o[a])[0];
  const made = {}, qr = SIGN_QR_URLS.map(u => ({ url: u }));   // QR ที่ใช้ร่วมกันทุกแท็บ
  names.forEach(name => {
    const p = people[name] || { regions: {}, monthRegions: {}, days: {}, leaves: {} };
    const region = listed[name][1] || top(p.monthRegions) || top(p.regions) || OTHER_REGION;
    const head = (centers[region] || centers[OTHER_REGION] || '') + ' ประจำเดือน ' + TH_MONTHS[month - 1] + ' ' + yearBE;
    made[writeSignTab(ss, name, head, year, month, days, p, holidays, signer, qr, listed[name][4] || SIGN_DEFAULT_POSITION).getName()] = true;
  });

  // ลบแท็บใบลงชื่อของคนที่เอาออกจากรายชื่อแล้ว
  ss.getSheets().forEach(s => { if (!made[s.getName()] && isSignTab(s)) ss.deleteSheet(s); });
  orderSignTabs(ss);
  say('สร้างใบลงชื่อเดือน ' + TH_MONTHS[month - 1] + ' ' + yearBE + ' แล้ว ' + names.length + ' คน' +
    (fresh.length ? '\nเพิ่มชื่อใหม่ในแท็บรายชื่อ: ' + fresh.join(', ') : '') +
    '\n(ระบบอัปเดตเองทุกชั่วโมงด้วย)\n\nได้ไฟล์ Excel: เมนู ใบลงชื่อ → ส่งออกเป็น Excel');
}

// QR ที่มุมล่างซ้ายของใบลงชื่อทุกคน (รูปอยู่ในโฟลเดอร์ qr/ ของเว็บแอป) โหลดครั้งเดียวต่อรอบ
const SIGN_QR_URLS = [
  'https://iamsigarrrsky.github.io/selfie-checkin/qr/qr-1.png',
  'https://iamsigarrrsky.github.io/selfie-checkin/qr/qr-2.png'
];
const SIGN_COL_WIDTHS = [116, 68, 116, 130, 108, 130, 112, 150];   // ความกว้างคอลัมน์ A–H ของใบลงชื่อ (พิกเซล)
const SIGN_QR_LABELS = ['ระบบเช็คอิน', 'ข้อมูลเช็คอิน'];   // ข้อความเหนือ QR แต่ละอัน
// ตำแหน่งในช่องลงชื่อผู้ปฏิบัติงาน เมื่อคอลัมน์ "ตำแหน่ง" ในแท็บรายชื่อว่าง
const SIGN_DEFAULT_POSITION = 'เจ้าหน้าที่วิเคราะห์นโยบายและแผน';

// หนึ่งแท็บต่อหนึ่งคน หน้าตาเหมือนใบลงชื่อเดิม (ฟอนต์ TH Sarabun New ตอนเปิดใน Excel)
function writeSignTab(ss, name, head, year, month, days, p, holidays, signer, qr, position) {
  const tab = name.replace(/[\[\]*?\/\\:]/g, ' ').slice(0, 99);
  let sh = ss.getSheetByName(tab);
  if (!sh) {
    sh = ss.insertSheet(tab);
    sh.addDeveloperMetadata(SIGN_TAG);
  }
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.clear();
  trimColumns(sh, 8);
  const self = ['ลงชื่อ.................................................', '(' + name + ')', position, '......./......../............'];
  const need = 4 + days + 1 + self.length + 1 + signer.length;
  if (sh.getMaxRows() > need) sh.deleteRows(need + 1, sh.getMaxRows() - need);
  if (sh.getMaxRows() < need) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows());
  sh.setHiddenGridlines(true);

  sh.getRange(1, 1, need, 8).setFontFamily(SIGN_FONT).setFontSize(SIGN_SIZE).setVerticalAlignment('middle');
  sh.setRowHeights(1, need, 31);
  SIGN_COL_WIDTHS.forEach((w, i) => sh.setColumnWidth(i + 1, w));

  sh.getRange('A1:H1').merge().setValue('ใบลงชื่อปฏิบัติงาน').setHorizontalAlignment('center').setFontWeight('bold');
  sh.getRange('A2:H2').merge().setValue(head).setHorizontalAlignment('center').setFontWeight('bold');
  sh.getRange('A4:H4').setValues([['วันที่', 'ชื่อ-สกุล', '', 'ลงชื่อเข้างาน', 'เวลาเข้างาน', 'ลงชื่อออกงาน', 'เวลาออกงาน', 'หมายเหตุ']])
    .setHorizontalAlignment('center').setFontWeight('bold');

  const mm = ('0' + month).slice(-2), rows = [], gray = [];
  const link = (x, text) => x.url ? '=HYPERLINK("' + x.url + '","' + text + '")' : text;
  for (let d = 1; d <= days; d++) {
    const key = year + '-' + mm + '-' + ('0' + d).slice(-2);
    const dow = new Date(year, month - 1, d).getDay(), day = p.days[key] || {};
    const off = holidays[key] || (dow === 0 || dow === 6 ? TH_DAYS[dow] : '');
    if (off) gray.push(d);
    rows.push([d + '/' + mm + '/' + (year + 543), name, '',
      day.in ? link(day.in, 'เช็คอินผ่านระบบ') : '', day.in ? timeSerial(day.in.t) : '',
      day.out ? link(day.out, 'เช็คเอาท์ผ่านระบบ') : '', day.out ? timeSerial(day.out.t) : '',
      p.leaves[key] || off]);
  }
  sh.getRange(5, 1, days, 1).setNumberFormat('@');   // วันที่แบบ พ.ศ. เป็นข้อความ แสดงเหมือนกันทั้ง Sheet และ Excel
  sh.getRange(5, 1, days, 8).setValues(rows);
  sh.getRange(5, 5, days, 1).setNumberFormat('HH:mm');
  sh.getRange(5, 7, days, 1).setNumberFormat('HH:mm');
  sh.getRange(4, 2, days + 1, 2).mergeAcross();
  sh.getRange(5, 1, days, 7).setHorizontalAlignment('center');
  sh.getRange(5, 8, days, 1).setHorizontalAlignment('left');
  sh.getRange(4, 1, days + 1, 8).setBorder(true, true, true, true, true, true);
  gray.forEach(d => sh.getRange(4 + d, 1, 1, 8).setBackground('#e8e8e8'));

  // ลงชื่อผู้ปฏิบัติงาน (เจ้าของใบ) ก่อน เว้นหนึ่งแถว แล้วจึงเป็นผู้ลงนามรับรอง
  const selfRow = 6 + days, signerRow = selfRow + self.length + 1;
  self.forEach((line, i) => sh.getRange(selfRow + i, 5, 1, 4).merge().setValue(line).setHorizontalAlignment('center'));
  signer.forEach((line, i) => sh.getRange(signerRow + i, 5, 1, 4).merge().setValue(line).setHorizontalAlignment('center'));
  // QR มุมล่างซ้าย ข้างช่องผู้ลงนาม: ใบแรกในคอลัมน์ A–B ใบที่สองในคอลัมน์ C–D ป้ายชื่ออยู่แถวว่างเหนือรูป
  // Google ไม่ยอมใส่รูปลงไฟล์นี้ (ทั้งรูปลอยและรูปในเซลล์) บนจอจึงใช้สูตร IMAGE() ดึงรูปจากลิงก์
  // ส่วนไฟล์ Excel ที่ส่งออก ระบบฝังรูปให้เองตอนส่งออก (addQrToXlsx)
  sh.getImages().forEach(img => img.remove());   // รูปลอยแบบเดิม (ถ้ามีค้าง)
  (qr || []).slice(0, 2).forEach((q, i) => {
    const col = i ? 3 : 1;
    sh.getRange(signerRow - 1, col, 1, 2).merge().setValue(SIGN_QR_LABELS[i] || '')
      .setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('bottom');
    sh.getRange(signerRow, col, signer.length, 2).merge()
      .setHorizontalAlignment('center').setVerticalAlignment('middle').setFormula('=IMAGE("' + q.url + '")');
  });
  return sh;
}
