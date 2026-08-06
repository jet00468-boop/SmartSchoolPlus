// ==============================================================
// ==== เอกสารประจำตัวนักเรียน (บัตรประชาชน/ทะเบียนบ้าน/สูติบัตร) ====
// ==============================================================
var DOCUMENT_TYPE_LABELS = {
  id_student: 'บัตรประชาชนนักเรียน',
  id_parent: 'บัตรประชาชนผู้ปกครอง',
  house_student: 'สำเนาทะเบียนบ้านนักเรียน',
  house_parent: 'สำเนาทะเบียนบ้านผู้ปกครอง',
  birth_cert: 'สำเนาสูติบัตร (ใบเกิด)'
};

// จำกัดขนาดไฟล์เอกสาร (base64) ไว้ที่ราว 20MB ต่อไฟล์จริง กันไฟล์ใหญ่เกินไปจนอัปโหลด/บันทึกช้าหรือหลุด Timeout
// (ไฟล์ PDF สแกนเอกสารมักมีขนาดใหญ่กว่ารูปถ่ายทั่วไป จึงตั้งเผื่อไว้มากกว่า MAX_CLASS_FILE_BASE64_LENGTH เล็กน้อย)
var MAX_STUDENT_DOC_BASE64_LENGTH = 28000000;

// แปลง MIME Type ของไฟล์ที่รองรับ (รูปภาพ/PDF) ให้เป็นนามสกุลไฟล์ที่ถูกต้อง แทนการเดาแบบเดิมที่รองรับแค่ png/jpg
function getFileExtensionFromMime_(mimeType) {
  var map = {
    'image/png': 'png',
    'image/jpeg': 'jpg',
    'image/jpg': 'jpg',
    'image/webp': 'webp',
    'image/gif': 'gif',
    'application/pdf': 'pdf'
  };
  return map[(mimeType || '').toLowerCase()] || 'jpg';
}

// ลิงก์สำหรับไฟล์ที่ไม่ใช่รูปภาพ (เช่น PDF) - ใช้ลิงก์ดู/ดาวน์โหลดปกติของ Drive แทนลิงก์รูปภาพ (lh3) ที่ใช้ได้เฉพาะไฟล์ภาพเท่านั้น
function getDriveViewLink_(fileId) {
  if (!fileId) return "";
  try {
    var file = DriveApp.getFileById(fileId);
    file.setSharing(DriveApp.Access.ANYONE, DriveApp.Permission.VIEW);
  } catch (e) {
    // ถ้าตั้งสิทธิ์แชร์ไม่สำเร็จ ก็ยังคืนลิงก์ไปให้ก่อน (อาจต้องขอสิทธิ์เพิ่มเติมภายหลัง)
  }
  return "https://drive.google.com/file/d/" + fileId + "/view";
}

// บันทึกเอกสาร 1 รายการของนักเรียน 1 คน ขึ้น Google Drive แล้วบันทึกลิงก์ลงชีต "Documents"
// รองรับทั้งไฟล์รูปภาพ (jpg/png/webp) และไฟล์ PDF (เช่น สแกนเอกสารราชการ)
// เก็บไฟล์แยกเป็นโฟลเดอร์รายบุคคล (รหัส_ชื่อ) ภายใต้โฟลเดอร์แม่ "Smart_Student_Documents" (แยกตามบัญชี/ฐานข้อมูล)
function saveStudentDocument(spreadsheetId, studentName, docType, base64, mimeType) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) {
    return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  }
  try {
    if (!studentName) return { success: false, msg: "ไม่พบชื่อนักเรียนที่ระบุ" };
    if (!DOCUMENT_TYPE_LABELS[docType]) return { success: false, msg: "ประเภทเอกสารไม่ถูกต้อง" };
    if (!base64 || !mimeType) return { success: false, msg: "ไม่พบไฟล์เอกสารที่จะบันทึก" };
    if (base64.length > MAX_STUDENT_DOC_BASE64_LENGTH) {
      return { success: false, msg: "ไฟล์เอกสารมีขนาดใหญ่เกินไป กรุณาเลือกไฟล์ที่มีขนาดเล็กลง (ไม่เกินประมาณ 20MB) ครับ" };
    }

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var studentSheet = ss.getSheetByName('Students');
    var docSheet = ss.getSheetByName('Documents') || ss.insertSheet('Documents');
    if (docSheet.getLastRow() === 0) {
      docSheet.appendRow(['วันเวลาบันทึก', 'ชื่อนักเรียน', 'รหัสนักเรียน', 'ประเภทเอกสาร', 'ลิงก์ไฟล์', 'ประเภทไฟล์']);
    } else {
      // เพิ่มหัวคอลัมน์ "ประเภทไฟล์" ให้ชีตเดิมที่เคยสร้างไว้ก่อนหน้านี้ (รองรับย้อนหลัง) ถ้ายังไม่มีคอลัมน์นี้
      var headerCell = docSheet.getRange(1, 6);
      if (!headerCell.getValue()) headerCell.setValue('ประเภทไฟล์');
    }

    var studentId = "-";
    if (studentSheet) {
      var sData = studentSheet.getDataRange().getValues();
      for (var i = 1; i < sData.length; i++) {
        if (sData[i][1] === studentName) { studentId = sData[i][0]; break; }
      }
    }

    var rootFolder = getOrCreateFolder(folderNameForTenant_("Smart_Student_Documents", spreadsheetId));
    var studentFolder = getOrCreateSubFolder(rootFolder, studentId + "_" + studentName);
    var ext = getFileExtensionFromMime_(mimeType);
    var blob = Utilities.newBlob(Utilities.base64Decode(base64), mimeType, docType + "_" + new Date().getTime() + "." + ext);
    var file = studentFolder.createFile(blob);
    var isPdf = (mimeType || '').toLowerCase() === 'application/pdf';
    // ไฟล์ภาพ: ใช้ลิงก์รูปภาพโดยตรง (แสดงตัวอย่างในหน้าเว็บได้ทันที) / ไฟล์ PDF: ใช้ลิงก์ Drive ปกติ (เปิดดู/พิมพ์/ดาวน์โหลดได้)
    var fileUrl = isPdf ? getDriveViewLink_(file.getId()) : convertToDirectLink(file.getId());

    docSheet.appendRow([new Date(), studentName, studentId, docType, fileUrl, mimeType]);

    return { success: true, msg: (DOCUMENT_TYPE_LABELS[docType] || "เอกสาร") + " ถูกบันทึกเรียบร้อยแล้ว", url: fileUrl, mimeType: mimeType };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะบันทึกเอกสาร: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ดึงลิงก์เอกสารล่าสุดของนักเรียน 1 คน แยกตามประเภทเอกสาร เช่น { id_student: {url, mimeType}, birth_cert: {url, mimeType} }
// ถ้ามีการอัปโหลดซ้ำประเภทเดียวกันหลายครั้ง จะคืนค่าเฉพาะไฟล์ล่าสุด (แถวหลังสุดในชีตจะทับแถวก่อนหน้าเสมอ)
// mimeType ใช้บอกฝั่งหน้าเว็บว่าเป็นไฟล์รูปภาพ (แสดงตัวอย่างได้) หรือ PDF (ต้องเปิดในแท็บใหม่)
function getStudentDocuments(spreadsheetId, studentName) {
  var result = {};
  if (!studentName) return result;
  var ss = resolveTenantSpreadsheet_(spreadsheetId);
  var docSheet = ss.getSheetByName('Documents');
  if (!docSheet || docSheet.getLastRow() <= 1) return result;

  var data = docSheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var name = data[i][1];
    var docType = data[i][3];
    var url = data[i][4];
    var mimeType = (data[i][5] || '').toString().trim();
    if (name === studentName && docType && url) {
      result[docType] = { url: url, mimeType: mimeType };
    }
  }
  return result;
}

// สรุปสถานะเอกสารของนักเรียน "ทุกคน" ในคราวเดียว (ใครส่งครบ/ยังขาดประเภทไหนบ้าง)
// ใช้แสดงเป็นตารางภาพรวมในหน้า "เอกสารนักเรียน" แทนการต้องเลือกทีละคนไปดู
function getAllStudentsDocumentsStatus(spreadsheetId) {
  var ss = resolveTenantSpreadsheet_(spreadsheetId);
  var studentSheet = ss.getSheetByName('Students');
  var docSheet = ss.getSheetByName('Documents');
  if (!studentSheet) return [];

  var docsByStudent = {};
  if (docSheet && docSheet.getLastRow() > 1) {
    var dData = docSheet.getDataRange().getValues();
    for (var i = 1; i < dData.length; i++) {
      var name = dData[i][1];
      var docType = dData[i][3];
      var url = dData[i][4];
      if (!name || !docType || !url) continue;
      if (!docsByStudent[name]) docsByStudent[name] = {};
      docsByStudent[name][docType] = true;
    }
  }

  var sData = studentSheet.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < sData.length; i++) {
    var name = sData[i][1];
    if (!name) continue;
    var have = docsByStudent[name] || {};
    list.push({
      id: sData[i][0],
      name: name,
      classNumber: (sData[i][4] || '').toString().trim(), // เลขที่ (ลำดับในห้องเรียน) - ใช้เรียงลำดับรายการด้านล่าง
      docs: {
        id_student: !!have['id_student'],
        id_parent: !!have['id_parent'],
        house_student: !!have['house_student'],
        house_parent: !!have['house_parent'],
        birth_cert: !!have['birth_cert']
      }
    });
  }
  // 🔢 เรียงตามเลขที่ (ลำดับในห้องเรียน) เหมือนกับ getStudentsData เพื่อให้หน้าเอกสารนักเรียนเรียงตรงกับหน้าอื่นๆ
  list.sort(sortStudentListByClassNumber_);
  return list;
}

// ==============================================================
