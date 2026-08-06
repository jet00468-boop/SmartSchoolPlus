// ==============================================================
// ==== ระบบถังขยะ / กู้คืนข้อมูลที่ลบไปแล้ว (Trash & Restore) ====
// ==============================================================
// แนวคิด: ก่อนลบแถวข้อมูลจริงในชีตใดๆ (นักเรียน/น้ำหนัก-ส่วนสูง/ไฟล์/สื่อ/ผลงานครู ฯลฯ) ให้บันทึกสำเนาแถวนั้น
// ไว้ในชีต "Trash" ของฐานข้อมูลเดียวกันก่อนเสมอ แล้วค่อยลบแถวจริง เพื่อให้ "ลบผิด" แล้วกู้คืนกลับมาได้ภายหลัง
// เก็บไว้เป็นเวลา TRASH_RETENTION_DAYS วัน หลังจากนั้นจะถูกล้างทิ้งอัตโนมัติ (กันชีต Trash บวมไม่มีที่สิ้นสุด)
//
// หมายเหตุ: กรณีลบไฟล์แนบใน Google Drive (เช่น รูปนักเรียน/ไฟล์คลังเอกสาร) ระบบเดิมใช้ setTrashed(true) อยู่แล้ว
// ซึ่งย้ายไฟล์เข้าถังขยะ Google Drive (กู้คืนเองได้จาก Drive โดยตรงภายใน 30 วัน) ระบบนี้เพิ่มการกู้คืน "แถวข้อมูลในชีต"
// ให้ครบวงจรคู่กันไป ไม่ได้ไปยุ่งกับไฟล์จริงใน Drive

var TRASH_RETENTION_DAYS = 30;

function ensureTrashSheet_(ss) {
  var sh = ss.getSheetByName('Trash');
  if (!sh) {
    sh = ss.insertSheet('Trash');
    sh.appendRow(['วันเวลาที่ลบ', 'รหัสรายการ', 'ชีตต้นทาง', 'ป้ายกำกับ', 'ข้อมูลแถว (JSON)', 'ลบโดย']);
  }
  return sh;
}

// เรียกจากฟังก์ชันลบต่างๆ ก่อนลบแถวจริงเสมอ - บันทึกสำเนาทั้งแถวไว้ในชีต Trash
// rowValues = array ค่าทั้งแถว (ตรงๆ จาก getValues() ของแถวนั้น), label = ข้อความสั้นอธิบายรายการ (เช่น ชื่อนักเรียน/ชื่อไฟล์)
// คืนค่ารหัสรายการในถังขยะ (trashId) ถ้าบันทึกสำเร็จ หรือค่าว่างถ้าบันทึกไม่สำเร็จ (จะไม่บล็อกการลบจริงที่ตามมา)
function moveRowToTrash_(ss, sheetName, rowValues, label, deletedByName) {
  try {
    var trashSheet = ensureTrashSheet_(ss);
    var trashId = Utilities.getUuid();
    trashSheet.appendRow([new Date(), trashId, sheetName, (label || '').toString(), JSON.stringify(rowValues), (deletedByName || 'ไม่ทราบผู้ลบ').toString()]);
    return trashId;
  } catch (e) {
    return '';
  }
}

// ดึงรายการทั้งหมดในถังขยะ เรียงจากรายการที่ลบล่าสุดขึ้นก่อน (พร้อมล้างรายการที่เก่าเกิน TRASH_RETENTION_DAYS วันทิ้งไปในตัว)
function getTrashList(spreadsheetId) {
  try {
    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    purgeOldTrash_(ss);
    var sh = ss.getSheetByName('Trash');
    if (!sh || sh.getLastRow() <= 1) return [];

    var data = sh.getDataRange().getValues();
    var list = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][1]) continue;
      list.push({
        id: data[i][1].toString(),
        sourceSheet: (data[i][2] || '').toString(),
        label: (data[i][3] || 'รายการไม่มีชื่อ').toString(),
        deletedBy: (data[i][5] || 'ไม่ทราบผู้ลบ').toString(),
        timestamp: data[i][0] instanceof Date ? Utilities.formatDate(data[i][0], 'Asia/Bangkok', 'dd/MM/yyyy HH:mm') : (data[i][0] || '').toString()
      });
    }
    list.reverse();
    return list;
  } catch (e) {
    return [];
  }
}

// กู้คืนรายการ 1 รายการจากถังขยะ กลับเข้าชีตต้นทางเดิม (ต่อท้ายแถวสุดท้าย) แล้วลบออกจากถังขยะ
function restoreTrashItem(spreadsheetId, trashId) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    trashId = (trashId || '').toString().trim();
    if (!trashId) return { success: false, msg: "ไม่พบรหัสรายการที่จะกู้คืน" };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var trashSheet = ss.getSheetByName('Trash');
    if (!trashSheet || trashSheet.getLastRow() <= 1) return { success: false, msg: "ไม่พบรายการนี้ในถังขยะ" };

    var data = trashSheet.getDataRange().getValues();
    var rowIdx = -1, sourceSheetName = '', label = '', rowValues = null;
    for (var i = 1; i < data.length; i++) {
      if ((data[i][1] || '').toString() === trashId) {
        rowIdx = i + 1;
        sourceSheetName = (data[i][2] || '').toString();
        label = (data[i][3] || '').toString();
        try { rowValues = JSON.parse(data[i][4]); } catch (eParse) { rowValues = null; }
        break;
      }
    }
    if (rowIdx === -1) return { success: false, msg: "ไม่พบรายการนี้ในถังขยะ" };
    if (!rowValues) return { success: false, msg: "ข้อมูลของรายการนี้เสียหาย ไม่สามารถกู้คืนได้ กรุณาลบออกจากถังขยะแทน" };

    var targetSheet = ss.getSheetByName(sourceSheetName);
    if (!targetSheet) return { success: false, msg: "ไม่พบชีตต้นทาง \"" + sourceSheetName + "\" ในระบบแล้ว (อาจถูกลบทั้งชีตไปก่อนหน้านี้) จึงกู้คืนไม่ได้" };

    // ค่าที่เดิมเป็น Date object จะถูกแปลงเป็น ISO string ตอน JSON.stringify ไว้ ต้องแปลงกลับเป็น Date ก่อนใส่คืนชีต
    var restoredRow = rowValues.map(function (v) {
      if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}/.test(v)) {
        var d = new Date(v);
        if (!isNaN(d.getTime())) return d;
      }
      return v;
    });

    targetSheet.appendRow(restoredRow);
    trashSheet.deleteRow(rowIdx);
    try { clearStudentsCache(spreadsheetId); } catch (eCache) { /* เผื่อกู้คืนนักเรียน จะได้ล้าง cache ด้วย ไม่กระทบถ้าไม่ใช่ */ }

    return { success: true, msg: "กู้คืนรายการ \"" + label + "\" กลับเข้าชีต " + sourceSheetName + " สำเร็จแล้ว" };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะกู้คืนข้อมูล: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ลบรายการออกจากถังขยะแบบถาวร (กู้คืนไม่ได้อีกต่อไป) ใช้กรณีมั่นใจแล้วว่าไม่ต้องการจริงๆ
function permanentlyDeleteTrashItem(spreadsheetId, trashId) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    trashId = (trashId || '').toString().trim();
    if (!trashId) return { success: false, msg: "ไม่พบรหัสรายการที่จะลบ" };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var trashSheet = ss.getSheetByName('Trash');
    if (!trashSheet || trashSheet.getLastRow() <= 1) return { success: false, msg: "ไม่พบรายการนี้ในถังขยะ" };

    var data = trashSheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if ((data[i][1] || '').toString() === trashId) {
        trashSheet.deleteRow(i + 1);
        return { success: true, msg: "ลบรายการออกจากถังขยะถาวรแล้ว" };
      }
    }
    return { success: false, msg: "ไม่พบรายการนี้ในถังขยะ" };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาด: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ล้างรายการในถังขยะที่เก่ากว่า TRASH_RETENTION_DAYS วันทิ้งอัตโนมัติ (เรียกทุกครั้งที่มีการเปิดดูถังขยะ)
function purgeOldTrash_(ss) {
  try {
    var sh = ss.getSheetByName('Trash');
    if (!sh || sh.getLastRow() <= 1) return;
    var cutoff = new Date(Date.now() - TRASH_RETENTION_DAYS * 24 * 60 * 60 * 1000);
    var data = sh.getDataRange().getValues();
    for (var i = data.length - 1; i >= 1; i--) {
      var ts = data[i][0];
      if (ts instanceof Date && ts < cutoff) sh.deleteRow(i + 1);
    }
  } catch (e) {
    // ล้างไม่สำเร็จ ไม่กระทบการใช้งานอื่น รอบถัดไปค่อยลองใหม่
  }
}
