// ==== คลังเอกสาร/ไฟล์ของห้องเรียน (Class Files Library) ====
// ==============================================================
// แนวคิด: พื้นที่เก็บไฟล์ทั่วไปของห้องเรียน (ไม่ผูกกับนักเรียนคนใดคนหนึ่งโดยเฉพาะ) เช่น ใบงาน
// สื่อการสอน แบบฟอร์มต่างๆ ฯลฯ อัปโหลดได้ทุกประเภทไฟล์ เก็บรายการไว้ในชีต "Files" ของฐานข้อมูล
// (แยกตามบัญชี/โรงเรียนเหมือนชีตอื่นๆ) ส่วนไฟล์จริงจะถูกอัปโหลดขึ้น Google Drive ในโฟลเดอร์
// "Smart_Class_Files" (แยกโฟลเดอร์ตามบัญชีเช่นเดียวกับเอกสารนักเรียน/โลโก้โรงเรียน)

var MAX_CLASS_FILE_BASE64_LENGTH = 25000000; // จำกัดไว้ที่ราว 18MB ต่อไฟล์จริง กันไฟล์ใหญ่เกินไปจนอัปโหลดช้า/หลุด Timeout

// หา/สร้างชีต "Files" ของฐานข้อมูลที่ระบุ พร้อมหัวตาราง ถ้ายังไม่เคยมี (เผื่อบัญชีเก่าที่สร้างก่อนมีฟีเจอร์นี้)
function ensureFilesSheet_(ss) {
  var sh = ss.getSheetByName('Files');
  if (!sh) {
    sh = ss.insertSheet('Files');
    sh.appendRow(['วันเวลาอัปโหลด', 'ชื่อไฟล์', 'คำอธิบาย', 'ผู้อัปโหลด', 'ลิงก์ไฟล์', 'รหัสไฟล์ Drive', 'ประเภทไฟล์', 'ขนาด (bytes)']);
  }
  return sh;
}

// ดึงรายการไฟล์ทั้งหมดในคลังเอกสารของห้องเรียน เรียงจากไฟล์ที่อัปโหลดล่าสุดขึ้นก่อน
function getClassFiles(spreadsheetId) {
  try {
    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ensureFilesSheet_(ss);
    if (sh.getLastRow() <= 1) return [];

    var data = sh.getDataRange().getValues();
    var list = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][4] || !data[i][5]) continue; // แถวที่ข้อมูลไม่ครบ (ไม่มีลิงก์/รหัสไฟล์) ข้ามไป กันหน้าเว็บพัง
      list.push({
        id: data[i][5].toString(),
        name: (data[i][1] || 'ไฟล์ไม่มีชื่อ').toString(),
        description: (data[i][2] || '').toString(),
        uploadedBy: (data[i][3] || 'ไม่ทราบผู้อัปโหลด').toString(),
        url: data[i][4].toString(),
        mimeType: (data[i][6] || '').toString(),
        sizeBytes: Number(data[i][7]) || 0,
        timestamp: data[i][0] instanceof Date ? Utilities.formatDate(data[i][0], 'Asia/Bangkok', 'dd/MM/yyyy HH:mm') : (data[i][0] || '').toString()
      });
    }
    list.reverse(); // ให้ไฟล์ที่อัปโหลดล่าสุดแสดงขึ้นก่อนเสมอ
    return list;
  } catch (e) {
    return [];
  }
}

// อัปโหลดไฟล์ใหม่ 1 ไฟล์เข้าคลังเอกสารของห้องเรียน (รองรับไฟล์ทุกประเภท ไม่จำกัดเฉพาะรูปภาพ)
// ขึ้น Google Drive แล้วบันทึกข้อมูล (ชื่อไฟล์/คำอธิบาย/ผู้อัปโหลด/ลิงก์) ลงชีต "Files"
function uploadClassFile(spreadsheetId, fileName, description, base64, mimeType, uploadedByName) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    fileName = (fileName || '').toString().trim();
    description = (description || '').toString().trim();
    uploadedByName = (uploadedByName || 'คุณครู').toString().trim();
    if (!fileName) return { success: false, msg: "ไม่พบชื่อไฟล์ที่จะอัปโหลด" };
    if (!base64 || !mimeType) return { success: false, msg: "ไม่พบข้อมูลไฟล์ที่จะอัปโหลด กรุณาเลือกไฟล์อีกครั้งครับ" };
    if (base64.length > MAX_CLASS_FILE_BASE64_LENGTH) {
      return { success: false, msg: "ไฟล์มีขนาดใหญ่เกินไป กรุณาอัปโหลดไฟล์ที่มีขนาดไม่เกิน 15 MB ครับ" };
    }

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ensureFilesSheet_(ss);

    var folder = getOrCreateFolder(folderNameForTenant_("Smart_Class_Files", spreadsheetId));
    var decodedBytes = Utilities.base64Decode(base64);
    var blob = Utilities.newBlob(decodedBytes, mimeType, fileName);
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE, DriveApp.Permission.VIEW); // เปิดสิทธิ์ให้ดู/ดาวน์โหลดได้จากลิงก์ (ไม่ต้องล็อกอิน Google)
    var fileUrl = file.getUrl();
    var sizeBytes = decodedBytes.length;
    var uploadTime = new Date();

    sh.appendRow([uploadTime, fileName, description, uploadedByName, fileUrl, file.getId(), mimeType, sizeBytes]);

    return {
      success: true,
      msg: "อัปโหลดไฟล์ \"" + fileName + "\" เข้าคลังเอกสารสำเร็จแล้ว",
      file: {
        id: file.getId(),
        name: fileName,
        description: description,
        uploadedBy: uploadedByName,
        url: fileUrl,
        mimeType: mimeType,
        sizeBytes: sizeBytes,
        timestamp: Utilities.formatDate(uploadTime, 'Asia/Bangkok', 'dd/MM/yyyy HH:mm')
      }
    };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะอัปโหลดไฟล์: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ลบไฟล์ออกจากคลังเอกสารของห้องเรียน (ลบแถวข้อมูลในชีต Files และย้ายไฟล์จริงใน Drive ไปถังขยะ)
// 🗑️ บันทึกสำเนาแถวข้อมูลไว้ในถังขยะของระบบก่อนลบจริงเสมอ (แยกจากถังขยะ Google Drive ที่เก็บตัวไฟล์จริง)
function deleteClassFile(spreadsheetId, fileId, deletedByName) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    fileId = (fileId || '').toString().trim();
    if (!fileId) return { success: false, msg: "ไม่พบรหัสไฟล์ที่จะลบ" };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ss.getSheetByName('Files');
    if (!sh || sh.getLastRow() <= 1) return { success: false, msg: "ไม่พบไฟล์นี้ในระบบ" };

    var data = sh.getDataRange().getValues();
    var rowToDelete = -1;
    for (var i = 1; i < data.length; i++) {
      if ((data[i][5] || '').toString() === fileId) { rowToDelete = i + 1; break; }
    }
    if (rowToDelete === -1) return { success: false, msg: "ไม่พบไฟล์นี้ในระบบ" };

    try { DriveApp.getFileById(fileId).setTrashed(true); } catch (eTrash) {
      // ไฟล์จริงใน Drive อาจถูกลบไปก่อนแล้ว/ไม่มีสิทธิ์เข้าถึง - ไม่เป็นไร ยังลบข้อมูลออกจากชีตต่อได้ตามปกติ
    }

    var label = (data[rowToDelete - 1][1] || 'ไฟล์ไม่มีชื่อ').toString();
    moveRowToTrash_(ss, 'Files', data[rowToDelete - 1], label, deletedByName);
    sh.deleteRow(rowToDelete);
    return { success: true, msg: "ลบไฟล์ออกจากคลังเอกสารสำเร็จแล้ว (กู้คืนรายการในชีตได้ที่หน้าถังขยะภายใน " + TRASH_RETENTION_DAYS + " วัน)" };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะลบไฟล์: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ==============================================================
