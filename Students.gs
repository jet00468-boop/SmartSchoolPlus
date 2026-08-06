function getStudentsData(spreadsheetId) {
 try {
  // ⚡ ใช้ Cache เก็บผลลัพธ์ไว้ 10 วินาที เพื่อลดการอ่านชีตซ้ำๆ เวลาสลับหน้า/โหลดข้อมูลบ่อยๆ
  // (แยก key ตาม spreadsheetId เพื่อไม่ให้ข้อมูลของบัญชีหนึ่งไปปนกับอีกบัญชีหนึ่งใน Cache)
  var cache = CacheService.getScriptCache();
  var cacheKey = 'studentsDataCache_' + (spreadsheetId || 'default');
  var cached = cache.get(cacheKey);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) { /* cache เสีย ก็อ่านใหม่ */ }
  }

  var ss = resolveTenantSpreadsheet_(spreadsheetId);
  var studentSheet = ss.getSheetByName('Students');
  var logSheet = ss.getSheetByName('Logs');
  var workSheet = ss.getSheetByName('Works');
  if (!studentSheet) return [];
  var sData = studentSheet.getDataRange().getValues();
  
  var savingsMap = {};
  if (logSheet) {
    var logData = logSheet.getDataRange().getValues();
    for (var l = 1; l < logData.length; l++) {
      var sName = logData[l][1];
      var actionDetail = logData[l][2] ? logData[l][2].toString() : "";
      var amount = Number(logData[l][3]) || 0;
      
      if (sName && (actionDetail.includes("ออมเงิน") || actionDetail.includes("เงินออม") || actionDetail.includes("ฝากเงิน") || actionDetail.includes("ถอนเงิน"))) {
        if (!savingsMap[sName]) savingsMap[sName] = 0;
        savingsMap[sName] += amount;
      }
    }
  }
  
  var workSummary = {};
  if (workSheet) {
    var wData = workSheet.getDataRange().getValues();
    for (var w = 1; w < wData.length; w++) {
      var wName = wData[w][1];
      if (!wName) continue;
      var score = Number(wData[w][3]) || 0;
      if (!workSummary[wName]) {
        workSummary[wName] = { count: 0, totalScore: 0, highestScore: 0 };
      }
      workSummary[wName].count += 1;
      workSummary[wName].totalScore += score;
      if (score > workSummary[wName].highestScore) {
        workSummary[wName].highestScore = score;
      }
    }
  }
  
  var photos = {
    1: "https://i.postimg.cc/85S7rP7c/79881-0.jpg", 2: "https://i.postimg.cc/rmkDtFDD/79885-0.jpg",
    3: "https://i.postimg.cc/FRThs9cq/79874-0.jpg", 4: "https://i.postimg.cc/j5bDJdDW/79883-0.jpg",
    5: "https://i.postimg.cc/tTjsVCsZ/79889-0.jpg", 6: "https://i.postimg.cc/zBryRXyH/79887-0.jpg",
    7: "https://i.postimg.cc/XJbry7r7/79879-0.jpg", 8: "https://i.postimg.cc/0QszJ2zQ/79877-0.jpg",
    9: "https://i.postimg.cc/85S7rP7k/79872-0.jpg"
  };
  var list = [];
  for (var i = 1; i < sData.length; i++) {
    var idVal = sData[i][0];
    var nameVal = sData[i][1];
    if (!nameVal) continue;
    
    var starsVal = Number(sData[i][2]) || 0;
    var calculatedMoney = savingsMap[nameVal] || 0;
    // 🖼️ ลำดับความสำคัญของรูปนักเรียน: (1) รูปที่คุณครูอัปโหลด/ตั้งค่าไว้ในคอลัมน์ D ของชีต Students เอง
    // (2) รูปตัวอย่างเดิมของระบบ (เผื่อฐานข้อมูลเก่าที่ยังไม่เคยแก้ไขรูป) (3) ไอคอนเริ่มต้นของระบบ
    var savedPhoto = (sData[i][3] || '').toString().trim();
    // 🪪 ข้อมูลเพิ่มเติม (คอลัมน์ E/F/G) - เพิ่มใหม่ในรอบนี้ ทุกฟิลด์ไม่บังคับกรอก จึงอาจว่างได้ (ฐานข้อมูลเก่าที่ยังไม่มีคอลัมน์นี้จะได้ค่าว่างไปเอง ไม่พัง)
    var classNumberVal = (sData[i][4] || '').toString().trim(); // เลขที่ (ลำดับในห้องเรียน) - แยกจาก "ลำดับ/รหัส" (id) ของระบบ
    var studentCodeVal = (sData[i][5] || '').toString().trim(); // รหัสประจำตัวนักเรียน (รหัสที่โรงเรียน/เขตพื้นที่ออกให้)
    var nationalIdVal = (sData[i][6] || '').toString().trim(); // เลขบัตรประชาชน 13 หลัก (ใส่หรือไม่ใส่ก็ได้)
    list.push({ 
      id: idVal, 
      name: nameVal, 
      classNumber: classNumberVal,
      studentCode: studentCodeVal,
      nationalId: nationalIdVal,
      stars: starsVal, 
      money: calculatedMoney, 
      workCount: workSummary[nameVal] ? workSummary[nameVal].count : 0,
      workTotalScore: workSummary[nameVal] ? workSummary[nameVal].totalScore : 0,
      workHighest: workSummary[nameVal] ? workSummary[nameVal].highestScore : 0,
      photo: savedPhoto || photos[idVal] || "https://cdn-icons-png.flaticon.com/512/3135/3135755.png" 
    });
    // 🚫 เดิมมีการเรียก updateSavingsSheetSummary() วนลูปเขียนชีตทีละแถวตรงนี้ทุกครั้งที่โหลดข้อมูล
    // ทำให้หน้าเว็บช้ามาก (ยิ่งนักเรียนเยอะยิ่งช้า) ทั้งที่หน้าเว็บไม่ได้ใช้ชีต Savings แสดงผลเลย
    // ย้ายการอัปเดตชีต Savings ไปทำเฉพาะตอนมีการฝาก/ถอนเงินจริงใน saveActionWithAI() แทน
  }

  // 🔢 เรียงลำดับรายชื่อตาม "เลขที่" (ลำดับในห้องเรียน) แทนลำดับที่เพิ่มเข้าระบบ (คอลัมน์ A)
  // เพื่อให้ทุกหน้าที่ใช้ข้อมูลชุดนี้ (globalStudents) เรียงเหมือนกันหมด เช่น ตารางจัดการรายชื่อ, ฟอร์มบันทึกดาว/เงินออม/น้ำหนัก-ส่วนสูง, เช็คลิสต์ประจำวัน ฯลฯ
  // (หน้าอันดับความดี/อันดับออมเงินไม่กระทบ เพราะฝั่งหน้าเว็บ sort ตามดาว/เงินออมทับอีกชั้นอยู่แล้ว)
  // คนที่ยังไม่ได้กรอกเลขที่ไว้จะถูกจัดไปต่อท้ายสุด เรียงตามลำดับเดิม (id) ระหว่างกันเอง
  list.sort(sortStudentListByClassNumber_);

  // ⚡ เก็บผลลัพธ์ไว้ใน Cache 10 วินาที (ลดโหลดชีตซ้ำเวลาเปลี่ยนหน้า/บันทึกข้อมูลติดๆ กัน)
  try { cache.put(cacheKey, JSON.stringify(list), 10); } catch (e) { /* ข้อมูลใหญ่เกิน cache ก็ข้ามไป ไม่กระทบการทำงาน */ }

  return list;
 } catch (e) {
  console.error('getStudentsData error: ' + e.message);
  throw new Error('อ่านข้อมูลนักเรียนจากชีตไม่สำเร็จ: ' + e.message);
 }
}

// 🔢 ตัวเปรียบเทียบ (comparator) สำหรับเรียงรายชื่อนักเรียนตาม "เลขที่" (classNumber) จากน้อยไปมาก
// ใช้ร่วมกันทุกจุดที่ต้องแสดงรายชื่อนักเรียนเป็นรายการ (ไม่ใช่หน้าจัดอันดับ) เพื่อให้เรียงเหมือนกันทั้งระบบ
// - ถ้ามีเลขที่ทั้งคู่ -> เรียงจากเลขน้อยไปมาก
// - ถ้ามีเลขที่ฝ่ายเดียว -> คนที่มีเลขที่ขึ้นก่อนคนที่ไม่มี
// - ถ้าไม่มีเลขที่ทั้งคู่ -> คงลำดับเดิมไว้ (stable sort ของ Apps Script V8 runtime)
function sortStudentListByClassNumber_(a, b) {
  var numA = parseInt(a.classNumber, 10);
  var numB = parseInt(b.classNumber, 10);
  var hasA = a.classNumber !== '' && a.classNumber !== undefined && a.classNumber !== null && !isNaN(numA);
  var hasB = b.classNumber !== '' && b.classNumber !== undefined && b.classNumber !== null && !isNaN(numB);
  if (hasA && hasB) return numA - numB;
  if (hasA) return -1;
  if (hasB) return 1;
  return 0;
}

// เรียกใช้ทุกครั้งที่มีการบันทึกข้อมูล (ดาว/งาน/เงินออม/ถอนเงิน/จัดการรายชื่อ) เพื่อล้าง Cache ให้ข้อมูลอัปเดตทันที
function clearStudentsCache(spreadsheetId) {
  try {
    var key = spreadsheetId || 'default';
    CacheService.getScriptCache().remove('studentsDataCache_' + key);
    CacheService.getScriptCache().remove('worksDataCache_' + key);
  } catch (e) {}
}

function getStudentUploadedWorks(spreadsheetId) {
 try {
  // ⚡ Cache ผลลัพธ์ไว้ 10 วินาทีเช่นเดียวกับ getStudentsData เพื่อลดการอ่านชีต Works ซ้ำๆ
  var cache = CacheService.getScriptCache();
  var cacheKey = 'worksDataCache_' + (spreadsheetId || 'default');
  var cached = cache.get(cacheKey);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) { /* cache เสีย ก็อ่านใหม่ */ }
  }

  var ss = resolveTenantSpreadsheet_(spreadsheetId);
  var workSheet = ss.getSheetByName('Works');
  if (!workSheet || workSheet.getLastRow() <= 1) return [];
  
  var data = workSheet.getDataRange().getValues();
  var worksList = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][1]) continue;
    var rawImgUrl = data[i][4] || ""; 
    var finalImgUrl = "https://cdn-icons-png.flaticon.com/512/3342/3342137.png";
    if (rawImgUrl.includes("drive.google.com") || rawImgUrl.includes("googleusercontent.com")) {
      var fileIdMatch = rawImgUrl.match(/\/d\/([^/]+)/) || rawImgUrl.match(/id=([^&]+)/) || rawImgUrl.match(/picture\/0([^=]+)/);
      if (fileIdMatch && fileIdMatch[1]) {
        finalImgUrl = "https://lh3.googleusercontent.com/d/" + fileIdMatch[1];
      } else {
        finalImgUrl = rawImgUrl;
      }
    } else if (rawImgUrl !== "") {
      finalImgUrl = rawImgUrl;
    }
    worksList.push({ studentName: data[i][1], weekTitle: data[i][2], score: Number(data[i][3]) ? Number(data[i][3]).toFixed(1) : "0.0", imgUrl: finalImgUrl });
  }

  // ⚡ เก็บผลลัพธ์ไว้ใน Cache 10 วินาที
  try { cache.put(cacheKey, JSON.stringify(worksList), 10); } catch (e) { /* ข้อมูลใหญ่เกิน cache ก็ข้ามไป ไม่กระทบการทำงาน */ }

  return worksList;
 } catch (e) {
  console.error('getStudentUploadedWorks error: ' + e.message);
  throw new Error('อ่านข้อมูลคลังใบงานไม่สำเร็จ: ' + e.message);
 }
}


// ==============================================================
// ==== จัดการรายชื่อนักเรียน (เพิ่ม / แก้ไข / ลบ) ====
// ==============================================================

// เติมหัวตารางคอลัมน์ข้อมูลเพิ่มเติมของนักเรียน (E=เลขที่, F=รหัสประจำตัว, G=เลขบัตรประชาชน) ให้ชีต Students
// ถ้ายังไม่เคยมี (เผื่อฐานข้อมูลเก่าที่สร้างไว้ก่อนมีฟีเจอร์นี้) เรียกก่อนเขียนค่าลงคอลัมน์เหล่านี้เสมอ
function ensureStudentExtraColumns_(sh) {
  var headers = ['เลขที่', 'รหัสประจำตัว', 'เลขบัตรประชาชน'];
  for (var i = 0; i < headers.length; i++) {
    var col = 5 + i; // E=5, F=6, G=7
    if (!sh.getRange(1, col).getValue()) sh.getRange(1, col).setValue(headers[i]);
  }
}

// ตรวจรูปแบบเลขบัตรประชาชน - ต้องเป็นตัวเลขล้วน 13 หลักเท่านั้นถ้ามีการกรอกมา (เว้นว่างไว้ได้ ไม่บังคับ)
function isValidNationalId_(val) {
  return /^\d{13}$/.test(val);
}

// เพิ่มนักเรียนใหม่เข้าชีต Students (ของฐานข้อมูลที่ระบุ) โดยรันเลขรหัสถัดไปให้อัตโนมัติ (รหัสสูงสุดในชีต +1)
// classNumber/studentCode/nationalId เป็นข้อมูลเสริม ไม่บังคับกรอกตอนเพิ่มนักเรียน (เว้นว่างไว้แล้วมาแก้ไขทีหลังได้)
function addStudent(spreadsheetId, name, classNumber, studentCode, nationalId) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) {
    return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  }
  try {
    name = (name || "").toString().trim();
    classNumber = (classNumber || "").toString().trim();
    studentCode = (studentCode || "").toString().trim();
    nationalId = (nationalId || "").toString().trim();
    if (!name) return { success: false, msg: "กรุณาระบุชื่อ-นามสกุลนักเรียน" };
    if (nationalId && !isValidNationalId_(nationalId)) {
      return { success: false, msg: "เลขบัตรประชาชนต้องเป็นตัวเลข 13 หลักเท่านั้น (จะเว้นว่างไว้ก็ได้ครับ)" };
    }

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var studentSheet = ss.getSheetByName('Students');
    if (!studentSheet) return { success: false, msg: "ไม่พบชีต Students ในระบบ" };

    var data = studentSheet.getDataRange().getValues();
    var maxId = 0;
    for (var i = 1; i < data.length; i++) {
      if (data[i][1] && data[i][1].toString().trim() === name) {
        return { success: false, msg: "มีชื่อนักเรียนนี้อยู่ในระบบแล้วครับ" };
      }
      var idNum = Number(data[i][0]);
      if (!isNaN(idNum) && idNum > maxId) maxId = idNum;
    }

    ensureStudentExtraColumns_(studentSheet);
    var newId = maxId + 1;
    studentSheet.appendRow([newId, name, 0, '', classNumber, studentCode, '']);
    // เลขบัตรประชาชนเป็นตัวเลขล้วนที่อาจขึ้นต้นด้วย 0 - ต้องบังคับรูปแบบเซลล์เป็นข้อความก่อนใส่ค่า
    // กันชีตตีความเป็นตัวเลขแล้วเลข 0 นำหน้าหาย หรือแสดงเป็นเลขทางวิทยาศาสตร์
    if (nationalId) {
      var newRow = studentSheet.getLastRow();
      studentSheet.getRange(newRow, 7).setNumberFormat('@').setValue(nationalId);
    }
    clearStudentsCache(spreadsheetId);
    return { success: true, msg: "เพิ่มนักเรียน " + name + " (รหัส " + newId + ") สำเร็จ", id: newId };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะเพิ่มนักเรียน: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// แก้ไขข้อมูลนักเรียน (ชื่อ / เลขที่ / รหัสประจำตัว / เลขบัตรประชาชน) พร้อมกันในครั้งเดียว - ใช้แทนที่ editStudentName เดิม
// สำหรับหน้า "จัดการรายชื่อนักเรียน" ที่ต้องแก้ได้ครบทุกฟิลด์ในกล่องเดียว
// ถ้าชื่อเปลี่ยน จะอัปเดตชื่อเดิมในชีต Logs/Works/Savings/Documents ให้ตรงกับชื่อใหม่ด้วย เหมือน editStudentName เดิมทุกประการ
function updateStudentInfo(spreadsheetId, oldName, newName, classNumber, studentCode, nationalId) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) {
    return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  }
  try {
    oldName = (oldName || "").toString().trim();
    newName = (newName || "").toString().trim();
    classNumber = (classNumber || "").toString().trim();
    studentCode = (studentCode || "").toString().trim();
    nationalId = (nationalId || "").toString().trim();

    if (!oldName) return { success: false, msg: "ไม่พบชื่อนักเรียนเดิมที่จะแก้ไข" };
    if (!newName) return { success: false, msg: "กรุณากรอกชื่อ-นามสกุลนักเรียน" };
    if (nationalId && !isValidNationalId_(nationalId)) {
      return { success: false, msg: "เลขบัตรประชาชนต้องเป็นตัวเลข 13 หลักเท่านั้น (จะเว้นว่างไว้ก็ได้ครับ)" };
    }

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var studentSheet = ss.getSheetByName('Students');
    if (!studentSheet) return { success: false, msg: "ไม่พบชีต Students ในระบบ" };
    ensureStudentExtraColumns_(studentSheet);

    var sData = studentSheet.getDataRange().getValues();
    var nameChanged = newName !== oldName;

    if (nameChanged) {
      for (var i = 1; i < sData.length; i++) {
        if (sData[i][1] && sData[i][1].toString().trim() === newName) {
          return { success: false, msg: "มีชื่อนักเรียนนี้อยู่ในระบบแล้ว ไม่สามารถใช้ชื่อซ้ำได้" };
        }
      }
    }

    var foundRow = -1;
    for (var i = 1; i < sData.length; i++) {
      if (sData[i][1] && sData[i][1].toString().trim() === oldName) { foundRow = i + 1; break; }
    }
    if (foundRow === -1) return { success: false, msg: "ไม่พบชื่อนักเรียนนี้ในระบบ" };

    if (nameChanged) {
      studentSheet.getRange(foundRow, 2).setValue(newName);
      // อัปเดตชื่อในชีตอื่นๆ ที่อ้างอิงชื่อนักเรียนไว้ (คอลัมน์ที่ 2 ของทุกชีตในระบบนี้คือชื่อนักเรียน) เหมือน editStudentName เดิม
      ['Logs', 'Works', 'Savings', 'Documents'].forEach(function (sheetName) {
        var sh = ss.getSheetByName(sheetName);
        if (!sh || sh.getLastRow() <= 1) return;
        var range = sh.getRange(2, 2, sh.getLastRow() - 1, 1);
        var values = range.getValues();
        var changed = false;
        for (var r = 0; r < values.length; r++) {
          if (values[r][0] && values[r][0].toString().trim() === oldName) {
            values[r][0] = newName;
            changed = true;
          }
        }
        if (changed) range.setValues(values);
      });
    }

    studentSheet.getRange(foundRow, 5).setValue(classNumber);
    studentSheet.getRange(foundRow, 6).setValue(studentCode);
    // บังคับรูปแบบเซลล์เป็นข้อความก่อนใส่เลขบัตรประชาชนเสมอ กันเลข 0 นำหน้าหาย/แปลงเป็นเลขทางวิทยาศาสตร์
    studentSheet.getRange(foundRow, 7).setNumberFormat('@').setValue(nationalId);

    clearStudentsCache(spreadsheetId);
    return { success: true, msg: "บันทึกข้อมูลนักเรียน " + newName + " สำเร็จ" };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะบันทึกข้อมูล: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// แก้ไขชื่อนักเรียนในชีต Students พร้อมอัปเดตชื่อเดิมในชีต Logs / Works / Savings / Documents ของฐานข้อมูลเดียวกัน
// ให้ตรงกับชื่อใหม่ด้วย เพื่อไม่ให้ประวัติ (ดาว/เงินออม/ใบงาน/เอกสาร) เดิมของนักเรียนคนนั้นหลุดออกจากกัน
function editStudentName(spreadsheetId, oldName, newName) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) {
    return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  }
  try {
    oldName = (oldName || "").toString().trim();
    newName = (newName || "").toString().trim();
    if (!oldName || !newName) return { success: false, msg: "ข้อมูลชื่อนักเรียนไม่ถูกต้อง" };
    if (oldName === newName) return { success: true, msg: "ไม่มีการเปลี่ยนแปลงชื่อ" };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var studentSheet = ss.getSheetByName('Students');
    if (!studentSheet) return { success: false, msg: "ไม่พบชีต Students ในระบบ" };

    var sData = studentSheet.getDataRange().getValues();

    // กันตั้งชื่อใหม่ซ้ำกับนักเรียนคนอื่นที่มีอยู่แล้ว
    for (var i = 1; i < sData.length; i++) {
      if (sData[i][1] && sData[i][1].toString().trim() === newName) {
        return { success: false, msg: "มีชื่อนักเรียนนี้อยู่ในระบบแล้ว ไม่สามารถใช้ชื่อซ้ำได้" };
      }
    }

    var foundRow = -1;
    for (var i = 1; i < sData.length; i++) {
      if (sData[i][1] && sData[i][1].toString().trim() === oldName) {
        foundRow = i + 1;
        break;
      }
    }
    if (foundRow === -1) return { success: false, msg: "ไม่พบชื่อนักเรียนเดิมในระบบ" };

    studentSheet.getRange(foundRow, 2).setValue(newName);

    // อัปเดตชื่อในชีตอื่นๆ ที่อ้างอิงชื่อนักเรียนไว้ (คอลัมน์ที่ 2 ของทุกชีตในระบบนี้คือชื่อนักเรียน)
    ['Logs', 'Works', 'Savings', 'Documents'].forEach(function (sheetName) {
      var sh = ss.getSheetByName(sheetName);
      if (!sh || sh.getLastRow() <= 1) return;
      var range = sh.getRange(2, 2, sh.getLastRow() - 1, 1);
      var values = range.getValues();
      var changed = false;
      for (var r = 0; r < values.length; r++) {
        if (values[r][0] && values[r][0].toString().trim() === oldName) {
          values[r][0] = newName;
          changed = true;
        }
      }
      if (changed) range.setValues(values);
    });

    clearStudentsCache(spreadsheetId);
    return { success: true, msg: "แก้ไขชื่อเป็น " + newName + " สำเร็จ" };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะแก้ไขชื่อ: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// แก้ไข/อัปเดตรูปนักเรียนในชีต Students (คอลัมน์ "รูปภาพ")
// - รูปใหม่ ระบุได้ 2 แบบ เช่นเดียวกับโลโก้โรงเรียน: (1) แนบไฟล์รูป (photoBase64 + photoMimeType)
//   ระบบจะอัปโหลดขึ้น Drive ให้อัตโนมัติ (แยกโฟลเดอร์ตามบัญชี/รายนักเรียน)
//   หรือ (2) วางลิงก์ URL รูปตรงๆ ใน photoUrlInput
// - ไม่ระบุทั้งสองอย่าง = ล้างรูป กลับไปใช้ไอคอนเริ่มต้นของระบบแทน
function updateStudentPhoto(spreadsheetId, name, photoUrlInput, photoBase64, photoMimeType) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) {
    return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  }
  try {
    name = (name || "").toString().trim();
    if (!name) return { success: false, msg: "ไม่พบชื่อนักเรียนที่ระบุ" };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var studentSheet = ss.getSheetByName('Students');
    if (!studentSheet) return { success: false, msg: "ไม่พบชีต Students ในระบบ" };

    var data = studentSheet.getDataRange().getValues();
    var foundRow = -1;
    for (var i = 1; i < data.length; i++) {
      if (data[i][1] && data[i][1].toString().trim() === name) {
        foundRow = i + 1;
        break;
      }
    }
    if (foundRow === -1) return { success: false, msg: "ไม่พบชื่อนักเรียนนี้ในระบบ" };

    var newPhotoUrl = '';
    if (photoBase64 && photoMimeType) {
      // อัปโหลดไฟล์รูปใหม่เข้า Drive (แยกโฟลเดอร์ตามบัญชี เหมือนไฟล์อื่นๆ ในระบบ)
      try {
        var folder = getOrCreateFolder(folderNameForTenant_('StudentPhotos', spreadsheetId));
        var ext = (photoMimeType.indexOf('png') > -1) ? 'png' : 'jpg';
        var blob = Utilities.newBlob(Utilities.base64Decode(photoBase64), photoMimeType, 'StudentPhoto_' + name + '_' + new Date().getTime() + '.' + ext);
        var file = folder.createFile(blob);
        newPhotoUrl = convertToDirectLink(file.getId());
      } catch (eUp) {
        return { success: false, msg: "อัปโหลดรูปนักเรียนไม่สำเร็จ: " + eUp.message };
      }
    } else {
      photoUrlInput = (photoUrlInput || '').toString().trim();
      newPhotoUrl = photoUrlInput; // อาจเป็นค่าว่าง = ล้างรูป กลับไปใช้ไอคอนเริ่มต้น
    }

    // เผื่อคอลัมน์ D (รูปภาพ) ยังไม่มีในฐานข้อมูลเก่า ให้เติมหัวตารางให้อัตโนมัติก่อนเขียนค่า
    if (studentSheet.getLastColumn() < 4) {
      studentSheet.getRange(1, 4).setValue('รูปภาพ');
    }
    studentSheet.getRange(foundRow, 4).setValue(newPhotoUrl);

    clearStudentsCache(spreadsheetId);
    return { success: true, msg: "อัปเดตรูปนักเรียน " + name + " สำเร็จ", photo: newPhotoUrl || "https://cdn-icons-png.flaticon.com/512/3135/3135755.png" };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะอัปเดตรูป: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ลบนักเรียนออกจากชีต Students เท่านั้น (ไม่ลบประวัติเก่าในชีต Logs/Works/Savings/Documents
// เพื่อรักษาข้อมูลย้อนหลังไว้ให้ตรวจสอบได้ แต่นักเรียนคนนี้จะไม่แสดงในหน้ารายชื่อ/อันดับ/แดชบอร์ดอีกต่อไป)
// 🗑️ ก่อนลบจริง จะบันทึกสำเนาแถวไว้ในถังขยะ (ชีต Trash) ก่อนเสมอ กู้คืนได้ภายใน TRASH_RETENTION_DAYS วัน ผ่าน restoreTrashItem()
function deleteStudent(spreadsheetId, name, deletedByName) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) {
    return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  }
  try {
    name = (name || "").toString().trim();
    if (!name) return { success: false, msg: "ไม่พบชื่อนักเรียนที่ระบุ" };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var studentSheet = ss.getSheetByName('Students');
    if (!studentSheet) return { success: false, msg: "ไม่พบชีต Students ในระบบ" };

    var data = studentSheet.getDataRange().getValues();
    var rowToDelete = -1;
    for (var i = 1; i < data.length; i++) {
      if (data[i][1] && data[i][1].toString().trim() === name) {
        rowToDelete = i + 1;
        break;
      }
    }
    if (rowToDelete === -1) return { success: false, msg: "ไม่พบชื่อนักเรียนนี้ในระบบ" };

    moveRowToTrash_(ss, 'Students', data[rowToDelete - 1], name, deletedByName);
    studentSheet.deleteRow(rowToDelete);
    clearStudentsCache(spreadsheetId);
    return { success: true, msg: "ลบนักเรียน " + name + " ออกจากระบบสำเร็จ (กู้คืนได้ที่หน้าถังขยะภายใน " + TRASH_RETENTION_DAYS + " วัน)" };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะลบนักเรียน: " + e.message };
  } finally {
    lock.releaseLock();
  }
}
