function saveActionWithAI(spreadsheetId, type, studentName, data, timeStampString, base64, mimeType, manualAmount) {
  // 🔒 กันบันทึกซ้ำ: ถ้ามีการบันทึกของนักเรียนคนเดียวกัน ประเภทเดียวกันเข้ามาซ้อนกันภายใน 15 วิ (เช่น กดปุ่มรัวๆ
  // หรือเน็ตช้าแล้ว browser ยิงซ้ำ) จะบล็อกรายการที่ 2 ไว้ทันที ไม่ให้เขียนซ้ำลงชีต
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) {
    return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  }

  try {
    var cache = CacheService.getScriptCache();
    var dupKey = 'dup_' + (spreadsheetId || 'default') + '_' + type + '_' + studentName + '_' + data;
    if (cache.get(dupKey)) {
      return { success: false, msg: "รายการนี้เพิ่งถูกบันทึกไปแล้วเมื่อสักครู่ ระบบข้ามการบันทึกซ้ำให้อัตโนมัติครับ" };
    }
    cache.put(dupKey, '1', 15);

    var result = doSaveAction_(spreadsheetId, type, studentName, data, timeStampString, base64, mimeType, manualAmount);
    clearStudentsCache(spreadsheetId);
    return result;
  } finally {
    lock.releaseLock();
  }
}

// ฟังก์ชันเดิม (เนื้อหาไม่เปลี่ยน) แยกออกมาเพื่อให้ห่อด้วย Lock/กันซ้ำด้านบนได้
function doSaveAction_(spreadsheetId, type, studentName, data, timeStampString, base64, mimeType, manualAmount) {
  var ss = resolveTenantSpreadsheet_(spreadsheetId);
  var logSheet = ss.getSheetByName('Logs') || ss.insertSheet('Logs');
  var studentSheet = ss.getSheetByName('Students');
  var workSheet = ss.getSheetByName('Works') || ss.insertSheet('Works');
  
  var studentId = "-";
  var sData = studentSheet.getDataRange().getValues();
  for(var i=1; i<sData.length; i++) {
    if(sData[i][1] === studentName) {
      studentId = sData[i][0];
      break;
    } 
  }

  if (type === 'star') {
    var starCount = Number(manualAmount) || 1;
    logSheet.appendRow([new Date(), studentName, "[ความดี] " + data, starCount, timeStampString, studentId, "ไม่มีรูป"]);
    updateStarValue(studentSheet, studentName, starCount);
    return { success: true, msg: "บันทึกความดีสำเร็จ!" };
    
  } else if (type === 'work') {
    var score = parseFloat(manualAmount);
    if (isNaN(score)) score = 0;
    if (score < 0) score = 0;
    if (score > 10) score = 10;
    score = score.toFixed(1);
    var fileUrl = "https://cdn-icons-png.flaticon.com/512/3342/3342137.png";
    if (base64 && mimeType) {
      try {
        var folder = getOrCreateFolder(folderNameForTenant_("Smart_Student_Works", spreadsheetId));
        var blob = Utilities.newBlob(Utilities.base64Decode(base64), mimeType, "Work_" + studentName + "_" + new Date().getTime() + ".jpg");
        var file = folder.createFile(blob);
        fileUrl = convertToDirectLink(file.getId());
      } catch(e) {}
    }
    
    // บันทึกเข้าชีต Works (6 คอลัมน์หลักตามรูปแบบดั้งเดิมเพื่อไม่ให้โครงสร้างตารางพัง)
    workSheet.appendRow([new Date(), studentName, data, parseFloat(score), fileUrl, studentId]);
    logSheet.appendRow([new Date(), studentName, "[ส่งงาน] " + data + " (ได้คะแนน " + score + ")", 0, timeStampString, studentId, fileUrl]);
    return { success: true, msg: "บันทึกผลงานนักเรียนสำเร็จ!" };

  } else if (type === 'saving') {
    var amt = parseFloat(manualAmount) || 0;
    var slipUrl = "ไม่มีรูป";
    if (base64 && mimeType) {
      try {
        var folderSave = getOrCreateFolder(folderNameForTenant_("Smart_Savings_Slips", spreadsheetId));
        var blobSave = Utilities.newBlob(Utilities.base64Decode(base64), mimeType, "Save_" + studentName + "_" + new Date().getTime() + ".jpg");
        var fileSave = folderSave.createFile(blobSave);
        slipUrl = convertToDirectLink(fileSave.getId());
      } catch(e) {}
    }
    logSheet.appendRow([new Date(), studentName, "[เงินออม] ฝากเงินออมทรัพย์ ประจำวัน", amt, timeStampString, studentId, slipUrl]);
    updateSingleStudentSavings_(ss, studentName);
    return { success: true, msg: "บันทึกยอดออมเงินสำเร็จ!" };

  } else if (type === 'withdraw') {
    var withdrawAmt = parseFloat(manualAmount) || 0;
    var withdrawReason = data || "ถอนเงินออม";
    var proofUrl = "ไม่มีรูป";
    if (base64 && mimeType) {
      try {
        var folderWithdraw = getOrCreateFolder(folderNameForTenant_("Smart_Withdraw_Proofs", spreadsheetId));
        var blobWithdraw = Utilities.newBlob(Utilities.base64Decode(base64), mimeType, "Withdraw_" + studentName + "_" + new Date().getTime() + ".jpg");
        var fileWithdraw = folderWithdraw.createFile(blobWithdraw);
        proofUrl = convertToDirectLink(fileWithdraw.getId());
      } catch(e) {}
    }
    logSheet.appendRow([new Date(), studentName, "[ถอนเงิน] " + withdrawReason, -withdrawAmt, timeStampString, studentId, proofUrl]);
    updateSingleStudentSavings_(ss, studentName);
    return { success: true, msg: "บันทึกการถอนเงินจำนวน " + withdrawAmt + " บาท สำเร็จ!" };
  }
}

// คำนวณยอดเงินออมสุทธิของนักเรียนคนเดียว แล้วอัปเดตลงชีต Savings เฉพาะแถวของคนนั้น
// (แทนที่การวนลูปเขียนทุกคนทุกครั้งที่โหลดหน้า ซึ่งเป็นสาเหตุหลักที่ทำให้ระบบช้า)
function updateSingleStudentSavings_(ss, studentName) {
  var logSheet = ss.getSheetByName('Logs');
  if (!logSheet) return;
  var logData = logSheet.getDataRange().getValues();
  var total = 0;
  for (var l = 1; l < logData.length; l++) {
    var sName = logData[l][1];
    var actionDetail = logData[l][2] ? logData[l][2].toString() : "";
    var amount = Number(logData[l][3]) || 0;
    if (sName === studentName && (actionDetail.includes("ออมเงิน") || actionDetail.includes("เงินออม") || actionDetail.includes("ฝากเงิน") || actionDetail.includes("ถอนเงิน"))) {
      total += amount;
    }
  }
  updateSavingsSheetSummary(ss, studentName, total);
}

function updateStarValue(sheet, name, val) {
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][1] === name) {
      var current = Number(data[i][2]) || 0;
      sheet.getRange(i+1, 3).setValue(current + val);
      break;
    }
  }
}

function updateSavingsSheetSummary(ss, name, totalAmount) {
  var savingsSheet = ss.getSheetByName('Savings') || ss.insertSheet('Savings');
  var data = savingsSheet.getDataRange().getValues();
  if (data.length <= 1) {
    savingsSheet.appendRow(["ลำดับ", "ชื่อ-นามสกุล", "ยอดเงินออมสุทธิ (บาท)"]);
    data = savingsSheet.getDataRange().getValues();
  }

  var found = false;
  for (var i = 1; i < data.length; i++) {
    if (data[i][1] === name) {
      savingsSheet.getRange(i+1, 3).setValue(totalAmount);
      found = true;
      break;
    }
  }
  if (!found) {
    var nextRow = data.length;
    savingsSheet.appendRow([nextRow, name, totalAmount]);
  }
}

function callGeminiToEvaluateWork(base64Data, mimeType, workTitle) {
  var url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key=' + API_KEY;
  var promptText = "คุณคือครูผู้ช่วย ตรวจสอบภาพถ่ายใบงาน/ชิ้นงานนี้ในหัวข้อ '" + workTitle + "' แล้วให้คะแนนความถูกต้องสวยงามของใบงานนี้เป็นตัวเลขทศนิยมตั้งแต่ 0.0 ถึง 10.0 (ตอบเฉพาะตัวเลขคะแนนสุทธิเท่านั้น ห้ามอธิบายใดๆ ทั้งสิ้น เช่น 8.5)";
  var payload = {
    "contents": [{
      "parts": [
        { "text": promptText },
        { "inlineData": { "mimeType": mimeType, "data": base64Data } }
      ]
    }]
  };
  var options = {
    "method": "post",
    "contentType": "application/json",
    "payload": JSON.stringify(payload),
    "muteHttpExceptions": true
  };
  try {
    var response = UrlFetchApp.fetch(url, options);
    var json = JSON.parse(response.getContentText());
    var aiReply = json.candidates[0].content.parts[0].text.trim();
    var match = aiReply.match(/[0-9.]+/);
    return match ? parseFloat(match[0]).toFixed(1) : "7.5";
  } catch (e) {
    return "8.0";
  }
}

// ==============================================================
// ==== รายงานสรุปยอดฝาก-ถอนเงินออมทรัพย์ประจำเดือน (สำหรับพิมพ์เอกสาร) ====
// สรุปของนักเรียนแต่ละคนในเดือน/ปี (ค.ศ.) ที่ระบุ จากชีต Logs: ยอดฝากรวมของเดือนนั้น, ยอดถอนรวมของเดือนนั้น,
// เพิ่ม/ลดสุทธิของเดือนนั้น และ "ยอดคงเหลือสะสม" ณ สิ้นเดือนที่เลือก (นับรวมทุกรายการฝาก-ถอนตั้งแต่ต้นจนถึงสิ้นเดือนนั้น)
// ==============================================================
function getMonthlySavingsSummary(spreadsheetId, month, year) {
  try {
    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var logSheet = ss.getSheetByName('Logs');

    // เรียงรายชื่อนักเรียนตามลำดับในชีต Students (เลขที่) เหมือนรายงานอื่นๆ ในระบบ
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
    var monthEndExclusive = new Date(year, month, 1); // เที่ยงคืนของวันที่ 1 เดือนถัดไป = จุดตัดท้ายเดือนที่เลือก

    var statsMap = {}; // ชื่อนักเรียน -> { deposit: ยอดฝากของเดือนนี้, withdraw: ยอดถอนของเดือนนี้ (ค่าบวก), endingBalance: ยอดสะสม ณ สิ้นเดือนนี้ }

    if (logSheet && logSheet.getLastRow() > 1) {
      var data = logSheet.getDataRange().getValues();
      for (var r = 1; r < data.length; r++) {
        var ts = data[r][0];
        if (!(ts instanceof Date) || isNaN(ts.getTime())) continue;
        if (ts >= monthEndExclusive) continue; // รายการหลังสิ้นเดือนที่เลือก ไม่นับทั้งยอดของเดือนนี้และยอดสะสม

        var name = (data[r][1] || '').toString().trim();
        if (!name) continue;
        var actionDetail = (data[r][2] || '').toString();
        var amount = Number(data[r][3]) || 0;
        var isSaving = actionDetail.indexOf('เงินออม') > -1 || actionDetail.indexOf('ฝากเงิน') > -1 || actionDetail.indexOf('ถอนเงิน') > -1;
        if (!isSaving) continue;

        if (!statsMap[name]) statsMap[name] = { deposit: 0, withdraw: 0, endingBalance: 0 };
        statsMap[name].endingBalance += amount; // ยอดสะสม: นับรวมทุกรายการจนถึงสิ้นเดือนที่เลือก (ฝากเป็นบวก ถอนเป็นลบอยู่แล้ว)

        var isThisMonth = ts.getFullYear() === year && (ts.getMonth() + 1) === month;
        if (isThisMonth) {
          if (amount >= 0) statsMap[name].deposit += amount;
          else statsMap[name].withdraw += (-amount);
        }
      }
    }

    function buildRow_(name, id) {
      var st = statsMap[name] || { deposit: 0, withdraw: 0, endingBalance: 0 };
      return {
        id: id,
        name: name,
        totalDeposit: st.deposit,
        totalWithdraw: st.withdraw,
        netChange: st.deposit - st.withdraw,
        endingBalance: st.endingBalance
      };
    }

    // นักเรียนที่มีชื่ออยู่ในชีต Students ทุกคน (แม้บางเดือนจะยังไม่เคยมีรายการเลยก็ยังแสดงเป็น 0 ทุกช่อง)
    var list = studentOrder.map(function (s) { return buildRow_(s.name, s.id); });
    // เผื่อกรณีมีชื่อที่เคยมีรายการไว้แต่ปัจจุบันไม่พบในชีต Students แล้ว ให้ต่อท้ายรายการไว้ ไม่ทำให้ข้อมูลหาย
    Object.keys(statsMap).forEach(function (nm) {
      if (studentIndex[nm] !== undefined) return;
      list.push(buildRow_(nm, '-'));
    });

    return { success: true, month: month, year: year, data: list };
  } catch (e) {
    return { success: false, msg: 'เกิดข้อผิดพลาดขณะโหลดสรุปยอดฝาก-ถอนเงินออมทรัพย์ประจำเดือน: ' + e.message };
  }
}
