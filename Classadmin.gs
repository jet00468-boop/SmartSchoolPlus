// ==============================================================
// ==== หน้าธุรการชั้นเรียนประจำวัน (การมาเรียน/แปรงฟัน/ดื่มนม/ตรวจสุขภาพ) ====
// ⚠️ ตัวเลือกสถานะชุดนี้ต้องตรงกับ CLASS_ADMIN_TYPES ฝั่ง Index.html เสมอ (แก้ต้องแก้คู่กันทั้ง 2 จุด)
// ==============================================================
var CLASS_ADMIN_TYPES_ = {
  attendance: { label: 'การมาเรียน', options: ['มาเรียน', 'ขาดเรียน', 'ลา', 'มาสาย'] },
  toothbrush: { label: 'การแปรงฟัน', options: ['แปรงฟัน', 'ไม่แปรงฟัน'] },
  milk: { label: 'การดื่มนม', options: ['ดื่มนม', 'ไม่ดื่มนม'] },
  health: { label: 'ตรวจสุขภาพ', options: ['ปกติ', 'ผิดปกติ'] }
};

function ensureClassAdminSheet_(ss) {
  var sh = ss.getSheetByName('ClassAdminRecords');
  if (!sh) {
    sh = ss.insertSheet('ClassAdminRecords');
    sh.appendRow(['วันเวลาที่บันทึก', 'รหัสรายการ', 'ประเภท', 'วันที่ของรายการ', 'ชื่อนักเรียน', 'สถานะ', 'หมายเหตุ', 'บันทึกโดย']);
  }
  return sh;
}

// แปลงค่าวันที่ในชีต (อาจเป็น Date object หรือ string เดิม) ให้เป็นรูปแบบ yyyy-MM-dd เดียวกับที่ <input type="date"> ฝั่งหน้าเว็บส่งมา เพื่อเทียบกันได้ตรงๆ
function classAdminDateToStr_(val) {
  if (val instanceof Date) return Utilities.formatDate(val, 'Asia/Bangkok', 'yyyy-MM-dd');
  return (val || '').toString().trim();
}

// ดึงรายการที่เคยบันทึกไว้ของ "ประเภท" + "วันที่" ที่ระบุ คืนเป็น array ตรงๆ (ไม่ห่อ success/data)
// เพื่อให้หน้าเว็บเอาไป map ชื่อนักเรียน -> สถานะที่เคยเลือกไว้ ได้ทันทีเวลาสลับวัน/สลับประเภท
function getClassAdminRecordsByDate(spreadsheetId, type, dateStr) {
  try {
    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ensureClassAdminSheet_(ss);
    if (sh.getLastRow() <= 1) return [];

    type = (type || '').toString().trim();
    dateStr = (dateStr || '').toString().trim();

    var data = sh.getDataRange().getValues();
    var list = [];
    for (var i = 1; i < data.length; i++) {
      var rType = (data[i][2] || '').toString().trim();
      var rDate = classAdminDateToStr_(data[i][3]);
      if (rType !== type || rDate !== dateStr) continue;
      list.push({
        id: (data[i][1] || '').toString(),
        studentName: (data[i][4] || '').toString().trim(),
        status: (data[i][5] || '').toString(),
        note: (data[i][6] || '').toString(),
        recordedBy: (data[i][7] || '').toString()
      });
    }
    return list;
  } catch (e) {
    return [];
  }
}

// สรุปยอดรวมแยกตามสถานะของ "ประเภท" + "วันที่" ที่ระบุ ใช้แสดงการ์ดสรุปยอด + วงแหวนความคืบหน้าของวันนั้น
function getClassAdminSummaryByDate(spreadsheetId, type, dateStr) {
  try {
    var records = getClassAdminRecordsByDate(spreadsheetId, type, dateStr);
    var counts = {};
    records.forEach(function (r) {
      if (!r.status) return;
      counts[r.status] = (counts[r.status] || 0) + 1;
    });
    return { success: true, counts: counts };
  } catch (e) {
    return { success: false, msg: 'เกิดข้อผิดพลาดขณะโหลดข้อมูลสรุป: ' + e.message };
  }
}

// บันทึกเช็คลิสต์ทั้งห้องของ "ประเภท" + "วันที่" ที่ระบุ (กดครั้งเดียว บันทึก/อัปเดตทุกคนที่เลือกสถานะไว้)
// entries = [{ studentName, status, note }, ...]
// ใช้หลักการเดียวกับ saveGrowthRecordsBatch: ถ้าเคยมีข้อมูลของนักเรียนคนนั้น ประเภทนั้น วันที่นั้นอยู่แล้ว จะอัปเดตทับแทนการเพิ่มแถวใหม่ซ้ำซ้อน
function saveClassAdminBatch(spreadsheetId, type, dateStr, entries, recordedByName) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(8000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    type = (type || '').toString().trim();
    dateStr = (dateStr || '').toString().trim();
    recordedByName = (recordedByName || 'คุณครู').toString().trim();

    var typeCfg = CLASS_ADMIN_TYPES_[type];
    if (!typeCfg) return { success: false, msg: "ประเภทรายการไม่ถูกต้อง" };
    if (!dateStr) return { success: false, msg: "กรุณาเลือกวันที่ก่อนบันทึก" };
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

    var sh = ensureClassAdminSheet_(ss);
    var data = sh.getDataRange().getValues();
    // สร้างดัชนีแถวเดิม (ถ้ามี) ของนักเรียนแต่ละคน สำหรับประเภท+วันที่นี้ เพื่อจะได้อัปเดตทับแทนเพิ่มแถวใหม่ซ้ำซ้อน
    var rowIndexByName = {};
    for (var r = 1; r < data.length; r++) {
      var rType = (data[r][2] || '').toString().trim();
      var rDate = classAdminDateToStr_(data[r][3]);
      var rName = (data[r][4] || '').toString().trim();
      if (rType === type && rDate === dateStr && rName) rowIndexByName[rName] = r + 1;
    }

    var recordTime = new Date();
    var savedList = [];
    var errors = [];
    var appendRows = [];

    entries.forEach(function (entry) {
      var studentName = (entry && entry.studentName || '').toString().trim();
      var status = (entry && entry.status || '').toString().trim();
      var note = (entry && entry.note || '').toString().trim();

      if (!studentName) return;
      if (!validNames[studentName] && studentSheet) { errors.push(studentName + " (ไม่พบชื่อในระบบ)"); return; }
      if (typeCfg.options.indexOf(status) === -1) { errors.push(studentName + " (สถานะไม่ถูกต้อง)"); return; }

      var existingRow = rowIndexByName[studentName];
      var id;
      if (existingRow) {
        id = (data[existingRow - 1][1] || Utilities.getUuid()).toString();
        sh.getRange(existingRow, 1, 1, 8).setValues([[recordTime, id, type, dateStr, studentName, status, note, recordedByName]]);
      } else {
        id = Utilities.getUuid();
        appendRows.push([recordTime, id, type, dateStr, studentName, status, note, recordedByName]);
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
      msg: "บันทึก" + typeCfg.label + "สำเร็จ " + savedList.length + " คน" + (errors.length > 0 ? (" (ข้ามไป " + errors.length + " คนเนื่องจากข้อมูลไม่ถูกต้อง)") : ""),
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

// ==============================================================
// ==== รายงานสรุปสถิติการมาเรียนประจำเดือน (สำหรับพิมพ์เอกสาร) ====
// นับจำนวนวันของแต่ละสถานะ (มาเรียน/ขาดเรียน/ลา/มาสาย) ของนักเรียนแต่ละคน จากชีต ClassAdminRecords
// เฉพาะประเภท "attendance" ที่อยู่ในเดือน/ปี (ค.ศ.) ที่ระบุ
// ==============================================================
function getMonthlyAttendanceSummary(spreadsheetId, month, year) {
  try {
    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ss.getSheetByName('ClassAdminRecords');

    // เรียงรายชื่อนักเรียนตามลำดับในชีต Students (เลขที่) เพื่อให้รายงานเรียงลำดับตรงกับตารางเช็คลิสต์ปกติ
    var studentOrder = [];
    var studentIndex = {};
    var studentSheet = ss.getSheetByName('Students');
    if (studentSheet) {
      var sData = studentSheet.getDataRange().getValues();
      for (var i = 1; i < sData.length; i++) {
        var nm = (sData[i][1] || '').toString().trim();
        if (!nm) continue;
        studentIndex[nm] = studentOrder.length;
        // "เลขที่" ใช้เลขที่ในห้องเรียน (คอลัมน์ E) ถ้าคุณครูตั้งค่าไว้ ถ้ายังไม่ตั้งค่าจะ fallback ไปใช้รหัส/ลำดับเดิม (คอลัมน์ A) แทน
        var classNo = (sData[i][4] || '').toString().trim();
        studentOrder.push({ id: classNo || sData[i][0], name: nm });
      }
    }

    month = Number(month) || (new Date().getMonth() + 1);
    year = Number(year) || new Date().getFullYear();
    var prefix = year + '-' + ('0' + month).slice(-2) + '-'; // yyyy-MM- เทียบแบบ prefix ตรงๆ กับ dateStr ที่เก็บไว้ (yyyy-MM-dd)

    var statusList = CLASS_ADMIN_TYPES_.attendance.options; // ['มาเรียน','ขาดเรียน','ลา','มาสาย']
    var statsMap = {};       // ชื่อนักเรียน -> { 'มาเรียน':n, 'ขาดเรียน':n, 'ลา':n, 'มาสาย':n }
    var recordedDates = {};  // วันที่ทั้งหมดในเดือนนี้ที่มีการบันทึกอย่างน้อย 1 คน ใช้นับ "จำนวนวันเรียนทั้งหมดของเดือน"

    if (sh && sh.getLastRow() > 1) {
      var data = sh.getDataRange().getValues();
      for (var r = 1; r < data.length; r++) {
        var rType = (data[r][2] || '').toString().trim();
        if (rType !== 'attendance') continue;
        var rDate = classAdminDateToStr_(data[r][3]);
        if (rDate.indexOf(prefix) !== 0) continue;
        var rName = (data[r][4] || '').toString().trim();
        var rStatus = (data[r][5] || '').toString().trim();
        if (!rName || !rStatus) continue;

        if (!statsMap[rName]) {
          statsMap[rName] = {};
          statusList.forEach(function (opt) { statsMap[rName][opt] = 0; });
        }
        if (statsMap[rName][rStatus] === undefined) statsMap[rName][rStatus] = 0;
        statsMap[rName][rStatus]++;
        recordedDates[rDate] = true;
      }
    }

    var totalDays = Object.keys(recordedDates).length;

    function buildRow_(name, id) {
      var st = statsMap[name] || {};
      var counts = {};
      var recorded = 0;
      statusList.forEach(function (opt) {
        var c = st[opt] || 0;
        counts[opt] = c;
        recorded += c;
      });
      var presentCount = counts['มาเรียน'] || 0;
      var pct = totalDays > 0 ? Math.round((presentCount / totalDays) * 1000) / 10 : 0;
      return { id: id, name: name, counts: counts, recordedDays: recorded, attendancePct: pct };
    }

    // นักเรียนที่มีชื่ออยู่ในชีต Students ทุกคน (แม้บางเดือนจะยังไม่เคยถูกบันทึกเลยก็ยังแสดงเป็น 0 ทุกช่อง)
    var list = studentOrder.map(function (s) { return buildRow_(s.name, s.id); });
    // เผื่อกรณีมีชื่อที่เคยถูกบันทึกไว้แต่ปัจจุบันไม่พบในชีต Students แล้ว (เช่น ลบ/เปลี่ยนชื่อภายหลัง) ให้ต่อท้ายรายการไว้ ไม่ทำให้ข้อมูลหาย
    Object.keys(statsMap).forEach(function (nm) {
      if (studentIndex[nm] !== undefined) return;
      list.push(buildRow_(nm, '-'));
    });

    return { success: true, month: month, year: year, totalDays: totalDays, statusList: statusList, data: list };
  } catch (e) {
    return { success: false, msg: 'เกิดข้อผิดพลาดขณะโหลดสรุปสถิติการมาเรียนประจำเดือน: ' + e.message };
  }
}
