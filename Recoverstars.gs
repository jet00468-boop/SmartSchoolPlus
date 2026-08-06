// ==============================================================
// ==== สคริปต์กู้คืนยอดดาว (ใช้ครั้งเดียวแล้วลบทิ้งได้) ====
// ==============================================================
// วิธีใช้:
// 1. เปิด Apps Script editor ของระบบ (Extensions > Apps Script)
// 2. สร้างไฟล์ใหม่ (หรือวางต่อท้ายไฟล์ไหนก็ได้ชั่วคราว) แล้ววางโค้ดนี้ทั้งหมด
// 3. แก้ตัวแปร TARGET_NAME และ SPREADSHEET_ID ด้านล่างให้ตรงกับของจริง
//    - SPREADSHEET_ID ปล่อยว่าง '' ได้ถ้าเป็นฐานข้อมูลหลัก (สเปรดชีตที่ผูกกับสคริปต์)
// 4. เลือกฟังก์ชัน recoverStudentStars_ แล้วกด Run (▶) ครั้งเดียว
// 5. เปิด Logs ของการรัน (View > Logs) เพื่อดูผลลัพธ์ว่าเจอกี่รายการ รวมได้เท่าไหร่
// 6. เช็คชีต Students ว่าคอลัมน์ C ของนักเรียนคนนั้นอัปเดตแล้ว จากนั้นลบไฟล์นี้ทิ้งได้เลย

function recoverStudentStars_() {
  var SPREADSHEET_ID = ''; // เว้นว่างถ้าเป็นฐานข้อมูลหลัก
  var TARGET_NAME = 'เด็กชายธนวัฒน์ ศรีสว่าง'; // ต้องตรงกับชื่อในชีต Students เป๊ะๆ (รวมช่องว่าง)

  var ss = SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  var studentSheet = ss.getSheetByName('Students');
  var logSheet = ss.getSheetByName('Logs');
  if (!studentSheet || !logSheet) {
    Logger.log('ไม่พบชีต Students หรือ Logs');
    return;
  }

  // 1) หาแถวของนักเรียนคนนี้ในชีต Students (ต้องมีอยู่แล้ว เช่น เพิ่งเพิ่มกลับเข้าไปใหม่)
  var sData = studentSheet.getDataRange().getValues();
  var targetRow = -1;
  for (var i = 1; i < sData.length; i++) {
    if ((sData[i][1] || '').toString().trim() === TARGET_NAME.trim()) {
      targetRow = i + 1;
      break;
    }
  }
  if (targetRow === -1) {
    Logger.log('ไม่พบชื่อ "' + TARGET_NAME + '" ในชีต Students — ตรวจตัวสะกด/ช่องว่างอีกครั้ง');
    return;
  }

  // 2) วนอ่านชีต Logs ทั้งหมด รวมยอด [ความดี] ของชื่อนี้ (เทียบแบบ trim กันช่องว่างเกิน)
  var logData = logSheet.getDataRange().getValues();
  var total = 0;
  var matchCount = 0;
  var similarNamesFound = {}; // เผื่อเจอชื่อคล้ายๆ กันแต่สะกดไม่ตรงเป๊ะ จะได้รู้ตัว

  for (var r = 1; r < logData.length; r++) {
    var rName = (logData[r][1] || '').toString().trim();
    var detail = (logData[r][2] || '').toString();
    var amount = Number(logData[r][3]) || 0;

    if (detail.indexOf('[ความดี]') === -1) continue;

    if (rName === TARGET_NAME.trim()) {
      total += amount;
      matchCount++;
    } else if (rName.indexOf('ธนวัฒน์') > -1) {
      // ชื่อมีคำว่า "ธนวัฒน์" แต่ไม่ตรงเป๊ะกับ TARGET_NAME — เก็บไว้เตือน เผื่อสะกดไม่ตรง
      similarNamesFound[rName] = (similarNamesFound[rName] || 0) + amount;
    }
  }

  Logger.log('พบรายการ [ความดี] ที่ชื่อตรงเป๊ะ: ' + matchCount + ' รายการ รวม ' + total + ' ดาว');
  if (Object.keys(similarNamesFound).length > 0) {
    Logger.log('⚠️ พบชื่อคล้ายกันแต่สะกดไม่ตรงเป๊ะ (ไม่ถูกนับรวมด้านบน): ' + JSON.stringify(similarNamesFound));
  }

  // 3) เขียนยอดรวมกลับเข้าคอลัมน์ C (ดาว) ของแถวนักเรียนคนนี้
  studentSheet.getRange(targetRow, 3).setValue(total);
  Logger.log('อัปเดตคอลัมน์ C แถวที่ ' + targetRow + ' เป็น ' + total + ' ดาว เรียบร้อย');

  // 4) ล้าง cache กันหน้าเว็บแสดงค่าเก่าค้างอยู่ (ถ้าไม่มีฟังก์ชันนี้ในโปรเจกต์ ให้ลบบรรทัดนี้ทิ้ง)
  try { clearStudentsCache(SPREADSHEET_ID); } catch (e) { /* ไม่มีก็ข้ามไป */ }
}
