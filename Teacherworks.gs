// ==== คลังผลงานครู (แท็บ "คลังผลงานครู") ====
// ==============================================================
// แนวคิด: พื้นที่โชว์ผลงาน/ผลการสอนของคุณครูเอง แยกจากคลังใบงานของนักเรียน มี 2 ประเภท
// (1) รูปภาพ - อัปโหลดไฟล์ขึ้น Google Drive โฟลเดอร์ "Smart_Teacher_Works" เหมือนคลังเอกสาร
// (2) คลิปวิดีโอ - ไม่ได้อัปโหลดไฟล์จริง แต่เก็บ "ลิงก์ YouTube" แล้วฝัง (embed) วิดีโอแสดงผลแทน
// เก็บรายการไว้ในชีต "TeacherWorks" ของฐานข้อมูล (แยกตามบัญชี/โรงเรียนเหมือนชีตอื่นๆ)

var MAX_TEACHER_WORK_BASE64_LENGTH = 25000000; // จำกัดขนาดไฟล์รูปภาพที่อัปโหลด (เหมือนคลังเอกสาร กันไฟล์ใหญ่เกินจนอัปโหลดช้า/หลุด Timeout)

// หา/สร้างชีต "TeacherWorks" ของฐานข้อมูลที่ระบุ พร้อมหัวตาราง ถ้ายังไม่เคยมี
function ensureTeacherWorksSheet_(ss) {
  var sh = ss.getSheetByName('TeacherWorks');
  if (!sh) {
    sh = ss.insertSheet('TeacherWorks');
    sh.appendRow(['วันเวลาที่เพิ่ม', 'รหัสรายการ', 'ประเภท', 'หัวข้อผลงาน', 'คำอธิบาย', 'ลิงก์/URL', 'รหัสไฟล์ Drive', 'ผู้เพิ่มรายการ']);
  }
  return sh;
}

// แกะรหัสวิดีโอ (Video ID) ออกจากลิงก์ YouTube ได้หลายรูปแบบ (youtu.be, watch?v=, /embed/, /shorts/)
// คืนค่าว่างถ้าไม่ใช่ลิงก์ YouTube ที่ถูกต้อง
function extractYouTubeId_(url) {
  url = (url || '').toString().trim();
  if (!url) return '';
  var patterns = [
    /(?:youtu\.be\/)([A-Za-z0-9_-]{11})/,
    /(?:youtube\.com\/watch\?[^#]*v=)([A-Za-z0-9_-]{11})/,
    /(?:youtube\.com\/embed\/)([A-Za-z0-9_-]{11})/,
    /(?:youtube\.com\/shorts\/)([A-Za-z0-9_-]{11})/
  ];
  for (var i = 0; i < patterns.length; i++) {
    var m = url.match(patterns[i]);
    if (m && m[1]) return m[1];
  }
  return '';
}

// ดึงรายการผลงานครูทั้งหมด (ทั้งรูปภาพและคลิปวิดีโอ) เรียงจากรายการล่าสุดขึ้นก่อน
function getTeacherWorks(spreadsheetId) {
  try {
    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ensureTeacherWorksSheet_(ss);
    if (sh.getLastRow() <= 1) return [];

    var data = sh.getDataRange().getValues();
    var list = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][1] || !data[i][5]) continue; // แถวที่ข้อมูลไม่ครบ (ไม่มีรหัสรายการ/ลิงก์) ข้ามไป กันหน้าเว็บพัง
      var type = (data[i][2] || 'image').toString();
      var url = data[i][5].toString();
      list.push({
        id: data[i][1].toString(),
        type: type,
        title: (data[i][3] || 'ผลงานไม่มีชื่อ').toString(),
        description: (data[i][4] || '').toString(),
        url: url,
        youtubeId: type === 'video' ? extractYouTubeId_(url) : '',
        driveFileId: (data[i][6] || '').toString(),
        addedBy: (data[i][7] || 'คุณครู').toString(),
        timestamp: data[i][0] instanceof Date ? Utilities.formatDate(data[i][0], 'Asia/Bangkok', 'dd/MM/yyyy HH:mm') : (data[i][0] || '').toString()
      });
    }
    list.reverse(); // ให้รายการที่เพิ่มล่าสุดแสดงขึ้นก่อนเสมอ
    return list;
  } catch (e) {
    return [];
  }
}

// เพิ่มผลงานครูรายการใหม่ 1 รายการ (รูปภาพ หรือ คลิปวิดีโอ YouTube)
function addTeacherWork(spreadsheetId, type, title, description, urlInput, base64, mimeType, addedByName) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    type = (type === 'video') ? 'video' : 'image';
    title = (title || '').toString().trim();
    description = (description || '').toString().trim();
    urlInput = (urlInput || '').toString().trim();
    addedByName = (addedByName || 'คุณครู').toString().trim();

    if (!title) return { success: false, msg: "กรุณาระบุหัวข้อผลงาน" };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ensureTeacherWorksSheet_(ss);
    var finalUrl = '';
    var driveFileId = '';

    if (type === 'image') {
      if (base64 && mimeType) {
        if (base64.length > MAX_TEACHER_WORK_BASE64_LENGTH) {
          return { success: false, msg: "ไฟล์รูปภาพมีขนาดใหญ่เกินไป กรุณาเลือกไฟล์ที่มีขนาดไม่เกิน 15 MB ครับ" };
        }
        var folder = getOrCreateFolder(folderNameForTenant_("Smart_Teacher_Works", spreadsheetId));
        var blob = Utilities.newBlob(Utilities.base64Decode(base64), mimeType, "TeacherWork_" + new Date().getTime() + ".jpg");
        var file = folder.createFile(blob);
        driveFileId = file.getId();
        finalUrl = convertToDirectLink(driveFileId);
      } else if (urlInput) {
        finalUrl = urlInput; // รองรับกรณีวางลิงก์รูปภาพตรงๆ แทนการอัปโหลดไฟล์
      } else {
        return { success: false, msg: "กรุณาแนบไฟล์รูปภาพ หรือระบุลิงก์รูปภาพ" };
      }
    } else { // video
      if (!urlInput) return { success: false, msg: "กรุณาระบุลิงก์คลิป YouTube" };
      var videoId = extractYouTubeId_(urlInput);
      if (!videoId) return { success: false, msg: "ลิงก์ YouTube ไม่ถูกต้อง กรุณาตรวจสอบอีกครั้งครับ" };
      finalUrl = 'https://www.youtube.com/watch?v=' + videoId;
    }

    var id = Utilities.getUuid();
    var addTime = new Date();
    sh.appendRow([addTime, id, type, title, description, finalUrl, driveFileId, addedByName]);

    return {
      success: true,
      msg: "เพิ่มผลงาน \"" + title + "\" เข้าคลังผลงานครูสำเร็จแล้ว",
      item: {
        id: id,
        type: type,
        title: title,
        description: description,
        url: finalUrl,
        youtubeId: type === 'video' ? extractYouTubeId_(finalUrl) : '',
        driveFileId: driveFileId,
        addedBy: addedByName,
        timestamp: Utilities.formatDate(addTime, 'Asia/Bangkok', 'dd/MM/yyyy HH:mm')
      }
    };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะเพิ่มผลงาน: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ลบผลงานครูออกจากคลัง (ถ้าเป็นรูปภาพที่อัปโหลดไฟล์ไว้ จะย้ายไฟล์จริงใน Drive ไปถังขยะด้วย)
// 🗑️ บันทึกสำเนาแถวข้อมูลไว้ในถังขยะของระบบก่อนลบจริงเสมอ
function deleteTeacherWork(spreadsheetId, id, deletedByName) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    id = (id || '').toString().trim();
    if (!id) return { success: false, msg: "ไม่พบรหัสรายการที่จะลบ" };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ss.getSheetByName('TeacherWorks');
    if (!sh || sh.getLastRow() <= 1) return { success: false, msg: "ไม่พบผลงานนี้ในระบบ" };

    var data = sh.getDataRange().getValues();
    var rowToDelete = -1;
    var driveFileId = '';
    for (var i = 1; i < data.length; i++) {
      if ((data[i][1] || '').toString() === id) { rowToDelete = i + 1; driveFileId = (data[i][6] || '').toString(); break; }
    }
    if (rowToDelete === -1) return { success: false, msg: "ไม่พบผลงานนี้ในระบบ" };

    var label = (data[rowToDelete - 1][3] || 'ผลงานไม่มีชื่อ').toString();
    moveRowToTrash_(ss, 'TeacherWorks', data[rowToDelete - 1], label, deletedByName);

    if (driveFileId) {
      try { DriveApp.getFileById(driveFileId).setTrashed(true); } catch (eTrash) {
        // ไฟล์จริงใน Drive อาจถูกลบไปก่อนแล้ว/ไม่มีสิทธิ์เข้าถึง - ไม่เป็นไร ยังลบข้อมูลออกจากชีตต่อได้ตามปกติ
      }
    }

    sh.deleteRow(rowToDelete);
    return { success: true, msg: "ลบผลงานออกจากคลังผลงานครูสำเร็จแล้ว (กู้คืนรายการในชีตได้ที่หน้าถังขยะภายใน " + TRASH_RETENTION_DAYS + " วัน)" };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะลบผลงาน: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ==============================================================
