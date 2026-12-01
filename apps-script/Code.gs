/**
 * Label Print — หลังบ้านสำหรับ เพิ่ม / แก้ไข / ลบ ข้อมูลในชีตจากหน้าเว็บ
 *
 * วิธีติดตั้ง (ทำครั้งเดียว):
 * 1. เปิดชีต → Extensions (ส่วนขยาย) → Apps Script
 * 2. ลบโค้ดเดิมใน Code.gs แล้ววางไฟล์นี้ทั้งหมด → กด Save
 * 3. แก้ค่า PIN ด้านล่างเป็นรหัสที่ต้องการ (ใช้ตอนกดบันทึกในเว็บ)
 * 4. Deploy → New deployment → เลือกชนิด Web app
 *      Execute as: Me
 *      Who has access: Anyone
 *    → Deploy → อนุญาตสิทธิ์ → คัดลอก Web app URL (ลงท้ายด้วย /exec)
 * 5. เอา URL ไปวางในหน้าเว็บ (ปุ่ม "จัดการข้อมูล" → ช่อง Apps Script URL)
 *
 * ถ้าแก้โค้ดนี้ภายหลัง: Deploy → Manage deployments → ✏️ → Version: New version → Deploy
 * (URL เดิมใช้ต่อได้)
 */

const PIN = 'Flash123';          // ← เปลี่ยนรหัสตรงนี้
const SHEET_GID = 1419151150; // แท็บที่หน้าเว็บใช้
const HEADERS = ['Label', 'Qty', 'Unit', 'Logo', 'From'];

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheets().find(s => s.getSheetId() === SHEET_GID);
  if (!sh) throw new Error('ไม่พบแท็บ gid ' + SHEET_GID);
  return sh;
}

function colMap_(sh) {
  const head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), HEADERS.length)).getValues()[0]
    .map(h => String(h).trim().toLowerCase());
  const map = {};
  HEADERS.forEach((h, i) => {
    const j = head.indexOf(h.toLowerCase());
    map[h] = j >= 0 ? j : i;
  });
  return map;
}

function readRows_(sh) {
  const map = colMap_(sh);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const width = Math.max(sh.getLastColumn(), HEADERS.length);
  return sh.getRange(2, 1, last - 1, width).getDisplayValues()
    .map((r, i) => ({
      _r: i + 2, // เลขแถวในชีต
      label: String(r[map.Label] || '').trim(),
      qty: String(r[map.Qty] || '').trim(),
      unit: String(r[map.Unit] || '').trim(),
      logo: String(r[map.Logo] || '').trim(),
      from: String(r[map.From] || '').trim()
    }))
    .filter(r => r.label);
}

function findRow_(sh, label) {
  const map = colMap_(sh);
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const vals = sh.getRange(2, map.Label + 1, last - 1, 1).getDisplayValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === label) return i + 2;
  }
  return -1;
}

// ใช้เลขแถวที่หน้าเว็บส่งมา ถ้า Label ในแถวนั้นยังตรงกับของเดิม (กันกรณีชีตถูกแก้ไปแล้ว)
// ไม่งั้นค่อยหาจาก Label
function resolveRow_(sh, rowNo, label) {
  const n = Number(rowNo);
  if (n >= 2 && n <= sh.getLastRow()) {
    const map = colMap_(sh);
    if (String(sh.getRange(n, map.Label + 1).getDisplayValue()).trim() === label) return n;
  }
  return findRow_(sh, label);
}

function writeRow_(sh, rowNo, rec) {
  const map = colMap_(sh);
  const fields = { Label: rec.label, Qty: rec.qty, Unit: rec.unit, Logo: rec.logo, From: rec.from };
  Object.keys(fields).forEach(k => {
    // '@' = เก็บเป็นข้อความ เพื่อไม่ให้ 02 กลายเป็น 2
    sh.getRange(rowNo, map[k] + 1).setNumberFormat('@').setValue(String(fields[k] || '').trim());
  });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  try {
    return json_({ ok: true, rows: readRows_(getSheet_()) });
  } catch (e) {
    return json_({ ok: false, error: e.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (String(req.pin || '') !== String(PIN)) return json_({ ok: false, error: 'รหัส PIN ไม่ถูกต้อง' });

    const sh = getSheet_();
    const rec = req.row || {};
    const label = String(rec.label || '').trim();

    if (req.action === 'add') {
      if (!label) return json_({ ok: false, error: 'ต้องใส่ Label' });
      const rowNo = sh.getLastRow() + 1;
      writeRow_(sh, rowNo, rec);
    } else if (req.action === 'update') {
      const orig = String(req.original || '').trim();
      const rowNo = resolveRow_(sh, req.rowNo, orig);
      if (rowNo < 0) return json_({ ok: false, error: 'ไม่พบ Label "' + orig + '" ในชีต (อาจถูกแก้/ลบไปแล้ว)' });
      if (!label) return json_({ ok: false, error: 'ต้องใส่ Label' });
      writeRow_(sh, rowNo, rec);
    } else if (req.action === 'delete') {
      const rowNo = resolveRow_(sh, req.rowNo, label);
      if (rowNo < 0) return json_({ ok: false, error: 'ไม่พบ Label "' + label + '" ในชีต' });
      sh.deleteRow(rowNo);
    } else if (req.action !== 'check') {
      return json_({ ok: false, error: 'คำสั่งไม่ถูกต้อง' });
    }

    SpreadsheetApp.flush();
    return json_({ ok: true, rows: readRows_(sh) });
  } catch (err) {
    return json_({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}
