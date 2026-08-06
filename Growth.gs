// ==============================================================
// ==== บันทึกน้ำหนัก-ส่วนสูงรายเดือน (GrowthRecords) ====
// ==============================================================
// แนวคิด: เก็บ 1 แถวต่อ "นักเรียน 1 คน x 1 เดือน/ปี" ในชีต "GrowthRecords" ของฐานข้อมูล (สเปรดชีต) ของแต่ละบัญชี
// ถ้าบันทึกซ้ำเดือน/ปีเดิมของนักเรียนคนเดิม ระบบจะ "อัปเดตทับ" แถวเดิมแทนการเพิ่มแถวใหม่ กันข้อมูลซ้ำซ้อนกันหลายแถว
// หา/สร้างชีต "GrowthRecords" พร้อมหัวตาราง ถ้ายังไม่เคยมี (สร้างอัตโนมัติตอนใช้งานครั้งแรก เหมือนชีต TeacherWorks)
function ensureGrowthSheet_(ss) {
  var sh = ss.getSheetByName('GrowthRecords');
  if (!sh) {
    sh = ss.insertSheet('GrowthRecords');
    sh.appendRow(['วันเวลาที่บันทึก', 'รหัสรายการ', 'ชื่อนักเรียน', 'เดือน', 'ปี (พ.ศ.)', 'น้ำหนัก (กก.)', 'ส่วนสูง (ซม.)', 'บันทึกโดย']);
  }
  return sh;
}

// ดึงประวัติการบันทึกน้ำหนัก-ส่วนสูง เรียงจากล่าสุด (ปี/เดือนล่าสุด) ขึ้นก่อน
// ถ้าระบุ studentName จะกรองเฉพาะของนักเรียนคนนั้น ถ้าไม่ระบุ (ค่าว่าง) จะคืนของนักเรียนทุกคนในระบบ
function getGrowthRecords(spreadsheetId, studentName) {
  try {
    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ensureGrowthSheet_(ss);
    if (sh.getLastRow() <= 1) return [];

    var data = sh.getDataRange().getValues();
    studentName = (studentName || '').toString().trim();
    var list = [];
    for (var i = 1; i < data.length; i++) {
      var name = (data[i][2] || '').toString().trim();
      if (!name) continue;
      if (studentName && name !== studentName) continue;
      list.push({
        id: (data[i][1] || '').toString(),
        studentName: name,
        month: Number(data[i][3]) || 0,
        year: Number(data[i][4]) || 0,
        weight: Number(data[i][5]) || 0,
        height: Number(data[i][6]) || 0,
        recordedBy: (data[i][7] || '').toString(),
        timestamp: data[i][0] instanceof Date ? Utilities.formatDate(data[i][0], 'Asia/Bangkok', 'dd/MM/yyyy HH:mm') : (data[i][0] || '').toString()
      });
    }
    list.sort(function (a, b) {
      if (a.year !== b.year) return b.year - a.year;
      return b.month - a.month;
    });
    return list;
  } catch (e) {
    return [];
  }
}

// บันทึก/อัปเดตข้อมูลน้ำหนัก-ส่วนสูงของนักเรียน 1 คน สำหรับเดือน/ปีที่ระบุ
// month = 1-12, year = ปี พ.ศ. (เช่น 2568), weight = กก., height = ซม.
function saveGrowthRecord(spreadsheetId, studentName, month, year, weight, height, recordedByName) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    studentName = (studentName || '').toString().trim();
    recordedByName = (recordedByName || 'คุณครู').toString().trim();
    month = Number(month);
    year = Number(year);
    weight = Number(weight);
    height = Number(height);

    if (!studentName) return { success: false, msg: "กรุณาเลือกนักเรียน" };
    if (!month || month < 1 || month > 12) return { success: false, msg: "กรุณาเลือกเดือนให้ถูกต้อง" };
    if (!year || year < 2500) return { success: false, msg: "กรุณาเลือกปี (พ.ศ.) ให้ถูกต้อง" };
    if (!weight || weight <= 0 || weight > 300) return { success: false, msg: "กรุณากรอกน้ำหนักให้ถูกต้อง (กก.)" };
    if (!height || height <= 0 || height > 250) return { success: false, msg: "กรุณากรอกส่วนสูงให้ถูกต้อง (ซม.)" };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);

    // กันบันทึกชื่อนักเรียนที่ไม่มีอยู่จริงในระบบ (กันข้อมูลเพี้ยน)
    var studentSheet = ss.getSheetByName('Students');
    if (studentSheet) {
      var sData = studentSheet.getDataRange().getValues();
      var found = false;
      for (var i = 1; i < sData.length; i++) {
        if ((sData[i][1] || '').toString().trim() === studentName) { found = true; break; }
      }
      if (!found) return { success: false, msg: "ไม่พบชื่อนักเรียนนี้ในระบบ" };
    }

    var sh = ensureGrowthSheet_(ss);
    var data = sh.getDataRange().getValues();
    var foundRow = -1;
    for (var r = 1; r < data.length; r++) {
      var rName = (data[r][2] || '').toString().trim();
      var rMonth = Number(data[r][3]);
      var rYear = Number(data[r][4]);
      if (rName === studentName && rMonth === month && rYear === year) { foundRow = r + 1; break; }
    }

    var recordTime = new Date();
    var id;
    if (foundRow !== -1) {
      // มีข้อมูลเดือน/ปีนี้ของนักเรียนคนนี้อยู่แล้ว -> อัปเดตทับแถวเดิม แทนการเพิ่มแถวใหม่ซ้ำซ้อน
      id = (data[foundRow - 1][1] || Utilities.getUuid()).toString();
      sh.getRange(foundRow, 1, 1, 8).setValues([[recordTime, id, studentName, month, year, weight, height, recordedByName]]);
    } else {
      id = Utilities.getUuid();
      sh.appendRow([recordTime, id, studentName, month, year, weight, height, recordedByName]);
    }

    return {
      success: true,
      msg: "บันทึกข้อมูลน้ำหนัก-ส่วนสูงของ " + studentName + " สำเร็จ",
      record: {
        id: id,
        studentName: studentName,
        month: month,
        year: year,
        weight: weight,
        height: height,
        recordedBy: recordedByName,
        timestamp: Utilities.formatDate(recordTime, 'Asia/Bangkok', 'dd/MM/yyyy HH:mm')
      }
    };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะบันทึกข้อมูล: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// บันทึก/อัปเดตข้อมูลน้ำหนัก-ส่วนสูงของนักเรียน "หลายคนพร้อมกัน" สำหรับเดือน/ปีเดียวกัน
// entries = [{ studentName, weight, height }, ...] (แถวที่ไม่ครบทั้งน้ำหนักและส่วนสูงควรถูกกรองออกจากฝั่งหน้าเว็บก่อนส่งมาแล้ว)
// ใช้หลักการเดียวกับ saveGrowthRecord (ถ้ามีข้อมูลเดือน/ปีเดิมของนักเรียนคนนั้นอยู่แล้วจะอัปเดตทับแทนการเพิ่มแถวใหม่)
function saveGrowthRecordsBatch(spreadsheetId, month, year, entries, recordedByName) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(8000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    recordedByName = (recordedByName || 'คุณครู').toString().trim();
    month = Number(month);
    year = Number(year);

    if (!month || month < 1 || month > 12) return { success: false, msg: "กรุณาเลือกเดือนให้ถูกต้อง" };
    if (!year || year < 2500) return { success: false, msg: "กรุณาเลือกปี (พ.ศ.) ให้ถูกต้อง" };
    if (!entries || !entries.length) return { success: false, msg: "ไม่มีข้อมูลนักเรียนที่จะบันทึก" };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);

    // สร้างรายชื่อนักเรียนที่มีอยู่จริงในระบบ กันบันทึกชื่อเพี้ยน/ไม่มีอยู่จริง
    var validNames = {};
    var studentSheet = ss.getSheetByName('Students');
    if (studentSheet) {
      var sData = studentSheet.getDataRange().getValues();
      for (var i = 1; i < sData.length; i++) {
        var nm = (sData[i][1] || '').toString().trim();
        if (nm) validNames[nm] = true;
      }
    }

    var sh = ensureGrowthSheet_(ss);
    var data = sh.getDataRange().getValues();
    // สร้างดัชนีแถวเดิม (ถ้ามี) ของนักเรียนแต่ละคนในเดือน/ปีนี้ เพื่อจะได้อัปเดตทับแทนเพิ่มแถวใหม่ซ้ำซ้อน
    var rowIndexByName = {};
    for (var r = 1; r < data.length; r++) {
      var rName = (data[r][2] || '').toString().trim();
      var rMonth = Number(data[r][3]);
      var rYear = Number(data[r][4]);
      if (rName && rMonth === month && rYear === year) rowIndexByName[rName] = r + 1;
    }

    var recordTime = new Date();
    var savedList = [];
    var errors = [];
    var appendRows = [];

    entries.forEach(function (entry) {
      var studentName = (entry && entry.studentName || '').toString().trim();
      var weight = Number(entry && entry.weight);
      var height = Number(entry && entry.height);

      if (!studentName) return;
      if (!validNames[studentName] && studentSheet) { errors.push(studentName + " (ไม่พบชื่อในระบบ)"); return; }
      if (!weight || weight <= 0 || weight > 300) { errors.push(studentName + " (น้ำหนักไม่ถูกต้อง)"); return; }
      if (!height || height <= 0 || height > 250) { errors.push(studentName + " (ส่วนสูงไม่ถูกต้อง)"); return; }

      var existingRow = rowIndexByName[studentName];
      var id;
      if (existingRow) {
        id = (data[existingRow - 1][1] || Utilities.getUuid()).toString();
        sh.getRange(existingRow, 1, 1, 8).setValues([[recordTime, id, studentName, month, year, weight, height, recordedByName]]);
      } else {
        id = Utilities.getUuid();
        appendRows.push([recordTime, id, studentName, month, year, weight, height, recordedByName]);
      }
      savedList.push(studentName);
    });

    if (appendRows.length > 0) {
      sh.getRange(sh.getLastRow() + 1, 1, appendRows.length, 8).setValues(appendRows);
    }

    if (savedList.length === 0) {
      return { success: false, msg: "ไม่สามารถบันทึกข้อมูลได้เลย กรุณาตรวจสอบข้อมูลที่กรอกอีกครั้ง", errors: errors };
    }

    return {
      success: true,
      msg: "บันทึกข้อมูลน้ำหนัก-ส่วนสูงสำเร็จ " + savedList.length + " คน" + (errors.length > 0 ? (" (ข้ามไป " + errors.length + " คนเนื่องจากข้อมูลไม่ถูกต้อง)") : ""),
      savedCount: savedList.length,
      savedList: savedList,
      errors: errors
    };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะบันทึกข้อมูล: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ลบข้อมูลน้ำหนัก-ส่วนสูง 1 รายการ (ใช้กรณีบันทึกผิดแล้วต้องการลบทิ้ง)
// 🗑️ บันทึกสำเนาไว้ในถังขยะก่อนลบจริงเสมอ กู้คืนได้ที่หน้าถังขยะภายใน TRASH_RETENTION_DAYS วัน
function deleteGrowthRecord(spreadsheetId, id, deletedByName) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    id = (id || '').toString().trim();
    if (!id) return { success: false, msg: "ไม่พบรหัสรายการที่จะลบ" };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ss.getSheetByName('GrowthRecords');
    if (!sh || sh.getLastRow() <= 1) return { success: false, msg: "ไม่พบข้อมูลนี้ในระบบ" };

    var data = sh.getDataRange().getValues();
    var rowToDelete = -1;
    for (var i = 1; i < data.length; i++) {
      if ((data[i][1] || '').toString() === id) { rowToDelete = i + 1; break; }
    }
    if (rowToDelete === -1) return { success: false, msg: "ไม่พบข้อมูลนี้ในระบบ" };

    var label = (data[rowToDelete - 1][2] || 'ข้อมูลการเจริญเติบโต').toString();
    moveRowToTrash_(ss, 'GrowthRecords', data[rowToDelete - 1], label, deletedByName);
    sh.deleteRow(rowToDelete);
    return { success: true, msg: "ลบข้อมูลสำเร็จ (กู้คืนได้ที่หน้าถังขยะภายใน " + TRASH_RETENTION_DAYS + " วัน)" };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะลบข้อมูล: " + e.message };
  } finally {
    lock.releaseLock();
  }
}
