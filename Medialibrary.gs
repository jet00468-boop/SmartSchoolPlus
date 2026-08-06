// ==== คลังสื่อครู (Media Library) ====
// ==============================================================
// แนวคิด: เก็บสื่อการสอนเป็น "ลิงก์" (Google Drive / Canva / YouTube ฯลฯ) หรือ "แนบไฟล์รูปภาพ" จากเครื่องได้โดยตรง
// (ระบบอัปโหลดขึ้น Google Drive ให้อัตโนมัติ เหมือนคลังผลงานครู) เลือกได้อย่างใดอย่างหนึ่งตอนเพิ่มสื่อใหม่

// หา/สร้างชีต "MediaLibrary" ของฐานข้อมูลที่ระบุ พร้อมหัวตาราง ถ้ายังไม่เคยมี
function ensureMediaLibrarySheet_(ss) {
  var sh = ss.getSheetByName('MediaLibrary');
  if (!sh) {
    sh = ss.insertSheet('MediaLibrary');
    sh.appendRow(['วันเวลาที่บันทึก', 'รหัสรายการ', 'ชื่อสื่อการเรียนรู้', 'กลุ่มสาระวิชา', 'ระดับชั้น', 'ประเภทสื่อ', 'ลิงก์สื่อการสอน', 'รายละเอียดเพิ่มเติม', 'ผู้บันทึก', 'ไฟล์แนบ (Drive ID)']);
  }
  return sh;
}

// จำกัดขนาดไฟล์รูปภาพที่อัปโหลดเข้าคลังสื่อครู (กันไฟล์ใหญ่เกินจนอัปโหลดช้า/หลุด Timeout เหมือนคลังผลงานครู)
var MAX_MEDIA_LIBRARY_BASE64_LENGTH = 25000000;

// ดึงรายการสื่อทั้งหมดจากชีต "MediaLibrary" ส่งกลับไปแสดงผลที่ Frontend (รายการล่าสุดขึ้นก่อนเสมอ)
function getMediaLibrary(spreadsheetId) {
  try {
    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ensureMediaLibrarySheet_(ss);
    if (sh.getLastRow() <= 1) return [];

    var data = sh.getDataRange().getValues();
    var list = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][1] || !data[i][2]) continue; // แถวที่ข้อมูลไม่ครบ (ไม่มีรหัสรายการ/ชื่อสื่อ) ข้ามไป กันหน้าเว็บพัง
      list.push({
        id: data[i][1].toString(),
        title: (data[i][2] || '').toString(),
        subjectGroup: (data[i][3] || '').toString(),
        gradeLevel: (data[i][4] || '').toString(),
        mediaType: (data[i][5] || '').toString(),
        url: (data[i][6] || '').toString(),
        description: (data[i][7] || '').toString(),
        addedBy: (data[i][8] || 'คุณครู').toString(),
        driveFileId: (data[i][9] || '').toString(),
        timestamp: data[i][0] instanceof Date ? Utilities.formatDate(data[i][0], 'Asia/Bangkok', 'dd/MM/yyyy HH:mm') : (data[i][0] || '').toString()
      });
    }
    list.reverse(); // ให้รายการที่เพิ่มล่าสุดแสดงขึ้นก่อนเสมอ
    return list;
  } catch (e) {
    return [];
  }
}

// เพิ่มสื่อการเรียนรู้รายการใหม่ 1 รายการเข้าคลังสื่อครู
// รองรับ 2 แบบ: (1) ระบุลิงก์สื่อการสอน (url) ตรงๆ เหมือนเดิม หรือ (2) แนบไฟล์รูปภาพ (base64 + mimeType)
// ระบบจะอัปโหลดรูปขึ้น Google Drive ให้อัตโนมัติแล้วใช้เป็นลิงก์สื่อแทน - ระบุมาอย่างใดอย่างหนึ่งก็พอ
function addMediaLibraryItem(spreadsheetId, title, subjectGroup, gradeLevel, mediaType, url, description, addedByName, base64, mimeType) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    title = (title || '').toString().trim();
    subjectGroup = (subjectGroup || '').toString().trim();
    gradeLevel = (gradeLevel || '').toString().trim();
    mediaType = (mediaType || '').toString().trim();
    url = (url || '').toString().trim();
    description = (description || '').toString().trim();
    addedByName = (addedByName || 'คุณครู').toString().trim();

    if (!title) return { success: false, msg: "กรุณาระบุชื่อสื่อการเรียนรู้" };

    var driveFileId = '';

    if (base64 && mimeType) {
      if (base64.length > MAX_MEDIA_LIBRARY_BASE64_LENGTH) {
        return { success: false, msg: "ไฟล์รูปภาพมีขนาดใหญ่เกินไป กรุณาเลือกไฟล์ที่มีขนาดไม่เกิน 15 MB ครับ" };
      }
      var folder = getOrCreateFolder(folderNameForTenant_("Smart_MediaLibrary", spreadsheetId));
      var blob = Utilities.newBlob(Utilities.base64Decode(base64), mimeType, "MediaLibrary_" + new Date().getTime() + ".jpg");
      var file = folder.createFile(blob);
      driveFileId = file.getId();
      url = convertToDirectLink(driveFileId);
    } else {
      if (!url) return { success: false, msg: "กรุณาระบุลิงก์สื่อการสอน (URL) หรือแนบไฟล์รูปภาพอย่างใดอย่างหนึ่ง" };
      if (!/^https?:\/\//i.test(url)) return { success: false, msg: "ลิงก์สื่อการสอนต้องขึ้นต้นด้วย http:// หรือ https://ครับ" };
    }

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ensureMediaLibrarySheet_(ss);
    var id = Utilities.getUuid();
    var addTime = new Date();
    sh.appendRow([addTime, id, title, subjectGroup, gradeLevel, mediaType, url, description, addedByName, driveFileId]);

    return {
      success: true,
      msg: "เพิ่มสื่อ \"" + title + "\" เข้าคลังสื่อครูสำเร็จแล้ว",
      item: {
        id: id,
        title: title,
        subjectGroup: subjectGroup,
        gradeLevel: gradeLevel,
        mediaType: mediaType,
        url: url,
        description: description,
        addedBy: addedByName,
        driveFileId: driveFileId,
        timestamp: Utilities.formatDate(addTime, 'Asia/Bangkok', 'dd/MM/yyyy HH:mm')
      }
    };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะเพิ่มสื่อ: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ลบสื่อ 1 รายการออกจากคลังสื่อครู (ใช้กรณีบันทึกผิดแล้วต้องการลบทิ้ง)
// 🗑️ บันทึกสำเนาแถวข้อมูลไว้ในถังขยะของระบบก่อนลบจริงเสมอ
function deleteMediaLibraryItem(spreadsheetId, id, deletedByName) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    id = (id || '').toString().trim();
    if (!id) return { success: false, msg: "ไม่พบรหัสรายการที่จะลบ" };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ss.getSheetByName('MediaLibrary');
    if (!sh || sh.getLastRow() <= 1) return { success: false, msg: "ไม่พบสื่อนี้ในระบบ" };

    var data = sh.getDataRange().getValues();
    var rowToDelete = -1;
    var driveFileId = '';
    for (var i = 1; i < data.length; i++) {
      if ((data[i][1] || '').toString() === id) { rowToDelete = i + 1; driveFileId = (data[i][9] || '').toString(); break; }
    }
    if (rowToDelete === -1) return { success: false, msg: "ไม่พบสื่อนี้ในระบบ" };

    var label = (data[rowToDelete - 1][2] || 'สื่อไม่มีชื่อ').toString();
    moveRowToTrash_(ss, 'MediaLibrary', data[rowToDelete - 1], label, deletedByName);
    sh.deleteRow(rowToDelete);

    if (driveFileId) {
      try { DriveApp.getFileById(driveFileId).setTrashed(true); } catch (eTrash) {
        // ลบไฟล์ใน Drive ไม่สำเร็จ (อาจถูกลบไปแล้ว/ไม่มีสิทธิ์) ไม่เป็นไร ข้อมูลในชีตลบสำเร็จแล้วก็พอ
      }
    }

    return { success: true, msg: "ลบสื่อออกจากคลังสื่อครูสำเร็จแล้ว (กู้คืนรายการในชีตได้ที่หน้าถังขยะภายใน " + TRASH_RETENTION_DAYS + " วัน)" };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะลบสื่อ: " + e.message };
  } finally {
    lock.releaseLock();
  }
}
