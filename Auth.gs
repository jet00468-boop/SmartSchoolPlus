// ==============================================================
// ==== ระบบผู้ใช้งาน (ครู/แอดมิน) แบบหลายบัญชี ====
// ==============================================================
// ชีต "Admins" (อยู่ในสเปรดชีตหลักเสมอ) คอลัมน์: ลำดับ, ชื่อผู้ใช้, รหัสผ่าน, ชื่อ-นามสกุล, บทบาท(super/teacher), สร้างเมื่อ, SpreadsheetId
// บทบาท "super" จัดการบัญชีผู้ใช้อื่นได้ (เพิ่ม/แก้ไข/ลบ) และเข้าดูฐานข้อมูลของบัญชีไหนก็ได้
// "teacher" ใช้งานระบบได้ตามปกติแต่จัดการบัญชีไม่ได้ และเข้าได้เฉพาะฐานข้อมูล (ลิงก์) ของตัวเองเท่านั้น
// SpreadsheetId = รหัสไฟล์ Google Sheet ที่เป็น "ฐานข้อมูลนักเรียน" ของบัญชีนั้นๆ (ถูกสร้างอัตโนมัติตอนเพิ่มบัญชีใหม่)

// ⚠️ ใช้ป้องกันการแก้ไขข้อมูลแดชบอร์ด (ภาพตารางสอน/ภาพปก/แถบข้อความวิ่ง) ที่ไม่ต้องล็อกอินก็เข้าถึงหน้าเว็บได้
// หมายเหตุ: แยกจากระบบ verifyAdminLogin (Admins sheet) ด้านล่าง - เป็นรหัสผ่านชุดเดียวคงที่ทั้งระบบ ยังไม่ได้ผูกกับบัญชีผู้ใช้จริง
function verifyAdminPassword(inputPassword) {
  var SECRET_PASSWORD = "123456";
  return inputPassword === SECRET_PASSWORD;
}

// สร้างชีต Admins อัตโนมัติถ้ายังไม่มี พร้อมสร้างบัญชีผู้ดูแลระบบเริ่มต้นให้ 1 บัญชี
// และย้ายข้อมูล (migrate) ชีต Admins รุ่นเก่าที่ยังไม่มีคอลัมน์ SpreadsheetId ให้ใช้ฐานข้อมูลหลักเป็นของตัวเองไปก่อน
function ensureAdminsSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Admins');
  if (!sheet) {
    sheet = ss.insertSheet('Admins');
    sheet.appendRow(['ลำดับ', 'ชื่อผู้ใช้', 'รหัสผ่าน', 'ชื่อ-นามสกุล', 'บทบาท', 'สร้างเมื่อ', 'SpreadsheetId', 'อีเมล']);
    // บัญชีเริ่มต้น: username=admin, password=123456 (ควรเปลี่ยนรหัสผ่านทันทีหลังใช้งานครั้งแรก)
    // ใช้สเปรดชีตหลัก (ตัวนี้) เป็นฐานข้อมูลของตัวเอง เพื่อให้ข้อมูลเดิมที่มีอยู่แล้วยังใช้งานได้ต่อเนื่อง
    sheet.appendRow([1, 'admin', '123456', 'ผู้ดูแลระบบ', 'super', new Date(), ss.getId(), '']);
    // 🧪 บัญชีทดลอง (Demo): ให้ผู้ที่ยังไม่มีบัญชีจริงกดปุ่ม "ทดลองใช้งาน (Demo)" ที่หน้าล็อกอินแล้วเข้าดูระบบได้ทันที
    // ใช้สเปรดชีตหลักร่วมกับบัญชี admin (ข้อมูลชุดเดียวกัน) บทบาท teacher เพื่อกันไม่ให้ผู้ใช้ทดลองไปยุ่งกับหน้าจัดการบัญชีผู้ใช้จริง
    sheet.appendRow([2, 'demo', 'demo1234', 'ผู้ใช้ทดลอง (Demo)', 'teacher', new Date(), ss.getId(), '']);
    return sheet;
  }

  // 🔄 Migration: ชีต Admins ที่สร้างไว้ก่อนอัปเดตนี้ยังไม่มีคอลัมน์ SpreadsheetId ให้เพิ่มคอลัมน์
  // แล้วเติมค่าเป็นรหัสสเปรดชีตหลักให้ทุกบัญชีเดิม (บัญชีเดิมทั้งหมดยังใช้ฐานข้อมูลเดียวกันเหมือนเดิมทุกประการ
  // มีผลเฉพาะบัญชีที่ "เพิ่มใหม่" หลังจากนี้เท่านั้นที่จะได้ฐานข้อมูลแยกเป็นของตัวเอง)
  if (sheet.getLastColumn() < 7) {
    sheet.getRange(1, 7).setValue('SpreadsheetId');
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      var idCol = [];
      for (var r = 2; r <= lastRow; r++) idCol.push([ss.getId()]);
      sheet.getRange(2, 7, idCol.length, 1).setValues(idCol);
    }
  }

  // 🔄 Migration: เพิ่มคอลัมน์ "อีเมล" (ใช้แชร์สิทธิ์แก้ไขฐานข้อมูล Google Sheet ให้เจ้าของบัญชีตอนสร้างบัญชีใหม่)
  // บัญชีเดิมที่ยังไม่เคยมีอีเมลบันทึกไว้ จะปล่อยว่างไว้ ไม่กระทบการใช้งานเดิม
  if (sheet.getLastColumn() < 8) {
    sheet.getRange(1, 8).setValue('อีเมล');
  }

  // 🔄 Migration: บัญชีที่สร้างไว้ก่อนมีฟีเจอร์ "ทดลองใช้งาน (Demo)" จะยังไม่มีบัญชี demo ให้เพิ่มให้อัตโนมัติ 1 ครั้ง
  var existingData = sheet.getDataRange().getValues();
  var hasDemoAccount = false;
  var maxOrder = 0;
  for (var d = 1; d < existingData.length; d++) {
    if ((existingData[d][1] || '').toString().trim().toLowerCase() === 'demo') hasDemoAccount = true;
    var ord = Number(existingData[d][0]);
    if (!isNaN(ord) && ord > maxOrder) maxOrder = ord;
  }
  if (!hasDemoAccount) {
    sheet.appendRow([maxOrder + 1, 'demo', 'demo1234', 'ผู้ใช้ทดลอง (Demo)', 'teacher', new Date(), ss.getId(), '']);
  }

  return sheet;
}

// ตรวจสอบชื่อผู้ใช้/รหัสผ่าน คืนข้อมูลผู้ใช้ (ไม่รวมรหัสผ่าน) ถ้าถูกต้อง
// spreadsheetId (ถ้าส่งมา) คือฐานข้อมูลของหน้าเว็บที่กำลังเปิดอยู่ ณ ขณะนี้ - ใช้กันไม่ให้บัญชีของครูคนหนึ่ง
// ล็อกอินเข้าไปแก้ไขข้อมูลของอีกบัญชีหนึ่งได้ (ยกเว้นบทบาท super ซึ่งดูแลภาพรวมทั้งระบบเข้าได้ทุกฐานข้อมูล)
function verifyAdminLogin(username, password, spreadsheetId) {
  username = (username || '').toString().trim();
  password = (password || '').toString();
  if (!username || !password) return { success: false, msg: 'กรุณากรอกชื่อผู้ใช้และรหัสผ่าน' };

  var sheet = ensureAdminsSheet_();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var rowUser = (data[i][1] || '').toString().trim();
    var rowPass = (data[i][2] || '').toString();
    if (rowUser && rowUser.toLowerCase() === username.toLowerCase() && rowPass === password) {
      var role = (data[i][4] || 'teacher').toString();
      var accountSpreadsheetId = (data[i][6] || '').toString().trim() || SpreadsheetApp.getActiveSpreadsheet().getId();

      if (role !== 'super' && spreadsheetId && accountSpreadsheetId !== spreadsheetId) {
        return { success: false, msg: 'บัญชีนี้ไม่ได้รับสิทธิ์เข้าใช้งานฐานข้อมูลนี้ครับ กรุณาเข้าผ่านลิงก์เฉพาะของคุณครูเอง' };
      }

      return { success: true, username: rowUser, displayName: data[i][3] || rowUser, role: role, spreadsheetId: accountSpreadsheetId };
    }
  }
  return { success: false, msg: 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้องครับ' };
}

// ตรวจสอบรูปแบบอีเมลแบบคร่าวๆ (พอกันพิมพ์ผิดชัดๆ ไม่ได้เข้มงวดระดับมาตรฐาน RFC)
function isValidEmail_(email) {
  return typeof email === 'string' && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}

// คืนรายชื่อบัญชีผู้ใช้ทั้งหมด (ไม่คืนรหัสผ่านออกไปเพื่อความปลอดภัยขั้นต่ำ) ใช้แสดงในหน้าจัดการผู้ใช้งาน
// พร้อมแนบ "ลิงก์เฉพาะ" ของแต่ละบัญชี (?t=ชื่อผู้ใช้) ให้ผู้ดูแลระบบคัดลอกไปส่งให้คุณครูเจ้าของบัญชีได้เลย
function getAdminAccounts() {
  var sheet = ensureAdminsSheet_();
  var data = sheet.getDataRange().getValues();
  var list = [];
  var baseUrl = '';
  try { baseUrl = ScriptApp.getService().getUrl(); } catch (e) {}
  for (var i = 1; i < data.length; i++) {
    if (!data[i][1]) continue;
    var acctSpreadsheetId = (data[i][6] || '').toString().trim();
    list.push({
      username: data[i][1],
      displayName: data[i][3] || data[i][1],
      role: (data[i][4] || 'teacher').toString(),
      email: (data[i][7] || '').toString(),
      link: baseUrl ? (baseUrl + '?t=' + encodeURIComponent(data[i][1])) : '',
      driveLink: acctSpreadsheetId ? ('https://drive.google.com/open?id=' + acctSpreadsheetId) : ''
    });
  }
  return list;
}

// 📧 ส่งอีเมลแจ้งลิงก์เข้าใช้งาน + ชื่อผู้ใช้/รหัสผ่าน ให้เจ้าของบัญชี (เรียกจาก resendAccountInviteEmail ด้านล่าง)
// แยกออกมาเป็นฟังก์ชันของตัวเอง เพื่อให้ผู้เรียกโยน error ออกมาได้ตรงจุดถ้าส่งไม่สำเร็จ (โควตาเต็ม/อีเมลผิด ฯลฯ)
function sendAccountInviteEmail_(toEmail, username, password, displayName, loginLink) {
  var systemName = DEFAULT_LOGIN_TITLE;
  try {
    var branding = getSystemBranding();
    if (branding && branding.loginTitle) systemName = branding.loginTitle;
  } catch (eBrand) { /* อ่านชื่อระบบไม่ได้ ก็ใช้ชื่อเริ่มต้นแทน ไม่กระทบการส่งอีเมล */ }

  var subject = 'บัญชีเข้าใช้งานระบบ ' + systemName + ' ของคุณพร้อมใช้งานแล้ว';
  var body =
    'สวัสดีครับ/ค่ะ คุณ' + displayName + '\n\n' +
    'ผู้ดูแลระบบได้สร้างบัญชีเข้าใช้งานระบบ "' + systemName + '" ให้คุณเรียบร้อยแล้ว ข้อมูลสำหรับเข้าสู่ระบบมีดังนี้ครับ\n\n' +
    'ลิงก์เข้าใช้งาน: ' + loginLink + '\n' +
    'ชื่อผู้ใช้: ' + username + '\n' +
    'รหัสผ่าน: ' + password + '\n\n' +
    'เพื่อความปลอดภัยของบัญชี แนะนำให้เข้าสู่ระบบแล้วเปลี่ยนรหัสผ่านทันทีที่เมนู "ประวัติส่วนตัว"\n\n' +
    'หากท่านไม่ได้เป็นผู้ร้องขอบัญชีนี้ กรุณาแจ้งผู้ดูแลระบบของท่านทราบด้วยครับ';

  MailApp.sendEmail({ to: toEmail, subject: subject, body: body });
}

// 🔁 ส่งอีเมลแจ้งลิงก์เข้าใช้งาน + ชื่อผู้ใช้/รหัสผ่าน "ซ้ำ" อีกครั้งให้บัญชีที่มีอีเมลระบุไว้อยู่แล้ว
// ใช้กรณีอีเมลตอนสร้างบัญชีครั้งแรกส่งไม่สำเร็จ หรือคุณครูทำอีเมลหาย/ลืมรหัสผ่าน ต้องการให้ส่งซ้ำ - ต้องเป็น super เท่านั้น
function resendAccountInviteEmail(requestorRole, username) {
  if (requestorRole !== 'super') return { success: false, msg: "เฉพาะผู้ดูแลระบบสูงสุดเท่านั้นที่ส่งอีเมลเชิญซ้ำได้" };

  username = (username || '').toString().trim();
  if (!username) return { success: false, msg: "ไม่พบชื่อผู้ใช้ที่ระบุ" };

  var sheet = ensureAdminsSheet_();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if ((data[i][1] || '').toString().trim().toLowerCase() !== username.toLowerCase()) continue;

    var email = (data[i][7] || '').toString().trim();
    if (!email) return { success: false, msg: "บัญชีนี้ยังไม่ได้ระบุอีเมลไว้ กรุณาแก้ไขบัญชีเพื่อเพิ่มอีเมลก่อนครับ" };

    var accountUsername = (data[i][1] || '').toString();
    var password = (data[i][2] || '').toString();
    var displayName = (data[i][3] || accountUsername).toString();
    var link = '';
    try { link = ScriptApp.getService().getUrl() + '?t=' + encodeURIComponent(accountUsername); } catch (e2) {}

    try {
      sendAccountInviteEmail_(email, accountUsername, password, displayName, link);
      return { success: true, msg: "ส่งอีเมลเชิญเข้าใช้งานซ้ำไปที่ " + email + " เรียบร้อยแล้วครับ" };
    } catch (mailErr) {
      return { success: false, msg: "ส่งอีเมลไม่สำเร็จ: " + mailErr.message };
    }
  }
  return { success: false, msg: "ไม่พบบัญชีนี้ในระบบ" };
}

// เพิ่มบัญชีผู้ใช้ใหม่ (ครู/ผู้ดูแลระบบสูงสุด) - ต้องเป็น super เท่านั้น
// สร้างฐานข้อมูล (สเปรดชีต) แยกเป็นของบัญชีนั้นๆ โดยอัตโนมัติ พร้อมชีต "Students" เริ่มต้น
// (ตามแนวคิด multi-tenant เดิมของระบบ - ดูคอมเมนต์หัวไฟล์ Code.gs) ถ้าระบุอีเมลไว้ จะพยายามส่งอีเมลเชิญให้ทันที
// (ส่งไม่สำเร็จก็ไม่เป็นไร บัญชีถูกสร้างแล้ว ผู้ดูแลระบบกดปุ่ม "ส่งอีเมลเชิญซ้ำ" ที่ตารางได้ภายหลัง)
function addAdminAccount(requestorRole, username, password, displayName, role, email) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(8000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    if (requestorRole !== 'super') return { success: false, msg: "เฉพาะผู้ดูแลระบบสูงสุดเท่านั้นที่เพิ่มบัญชีผู้ใช้ได้" };

    username = (username || '').toString().trim();
    password = (password || '').toString();
    displayName = (displayName || '').toString().trim();
    role = (role === 'super') ? 'super' : 'teacher';
    email = (email || '').toString().trim();

    if (!username) return { success: false, msg: "กรุณาระบุชื่อผู้ใช้" };
    if (!/^[A-Za-z0-9_.-]+$/.test(username)) return { success: false, msg: "ชื่อผู้ใช้ใช้ได้เฉพาะตัวอักษรอังกฤษ ตัวเลข และ . _ - เท่านั้น" };
    if (!password || password.length < 4) return { success: false, msg: "กรุณาระบุรหัสผ่านอย่างน้อย 4 ตัวอักษร" };
    if (email && !isValidEmail_(email)) return { success: false, msg: "รูปแบบอีเมลไม่ถูกต้อง" };

    var sheet = ensureAdminsSheet_();
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if ((data[i][1] || '').toString().trim().toLowerCase() === username.toLowerCase()) {
        return { success: false, msg: "มีชื่อผู้ใช้นี้อยู่ในระบบแล้วครับ กรุณาตั้งชื่อผู้ใช้อื่น" };
      }
    }

    // 🗂️ สร้างฐานข้อมูล (สเปรดชีต) แยกเป็นของบัญชีนี้โดยเฉพาะ พร้อมชีต Students เริ่มต้น
    // (ชีตอื่นๆ เช่น Logs/Works/Savings/Documents ฯลฯ ถูกสร้างอัตโนมัติตอนใช้งานครั้งแรกอยู่แล้ว โดยฟังก์ชัน ensureXxxSheet_ ในแต่ละไฟล์)
    var newSpreadsheetId;
    try {
      var newSs = SpreadsheetApp.create('ฐานข้อมูล - ' + (displayName || username));
      var defaultSheet = newSs.getSheets()[0];
      defaultSheet.setName('Students');
      defaultSheet.appendRow(['เลขที่', 'ชื่อ-นามสกุล', 'ดาวความดี', 'รูปภาพ']);
      newSpreadsheetId = newSs.getId();
      if (email) {
        try { DriveApp.getFileById(newSpreadsheetId).addEditor(email); } catch (eShare) { /* แชร์ไม่สำเร็จ ไม่กระทบการสร้างบัญชี ผู้ดูแลระบบแชร์เพิ่มเติมเองได้ภายหลัง */ }
      }
    } catch (eCreate) {
      return { success: false, msg: "สร้างฐานข้อมูลสำหรับบัญชีใหม่ไม่สำเร็จ: " + eCreate.message };
    }

    var nextOrder = data.length; // แถวข้อมูลถัดไป (ไม่นับหัวตาราง)
    var createdAt = new Date();
    sheet.appendRow([nextOrder, username, password, displayName || username, role, createdAt, newSpreadsheetId, email]);

    var loginLink = '';
    try { loginLink = ScriptApp.getService().getUrl() + '?t=' + encodeURIComponent(username); } catch (eLink) {}

    var emailSent = false;
    if (email) {
      try {
        sendAccountInviteEmail_(email, username, password, displayName || username, loginLink);
        emailSent = true;
      } catch (eMail) { /* ส่งอีเมลไม่สำเร็จ ไม่ทำให้การสร้างบัญชีล้มเหลว - แจ้งในผลลัพธ์แทน */ }
    }

    return {
      success: true,
      msg: "เพิ่มบัญชี " + username + " สำเร็จแล้ว" + (email ? (emailSent ? " และส่งอีเมลเชิญเรียบร้อยแล้ว" : " แต่ส่งอีเมลเชิญไม่สำเร็จ (กดปุ่มส่งอีเมลเชิญซ้ำได้ที่ตารางภายหลัง)") : ""),
      account: {
        username: username,
        displayName: displayName || username,
        role: role,
        email: email,
        link: loginLink,
        driveLink: newSpreadsheetId ? ('https://drive.google.com/open?id=' + newSpreadsheetId) : ''
      }
    };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะเพิ่มบัญชี: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// แก้ไขบัญชีผู้ใช้ (ชื่อผู้ใช้ใหม่/รหัสผ่านใหม่ถ้ามีการกรอก/ชื่อแสดงผล/บทบาท) - ต้องเป็น super เท่านั้น
function editAdminAccount(requestorRole, oldUsername, newUsername, newPassword, newDisplayName, newRole) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    if (requestorRole !== 'super') return { success: false, msg: "เฉพาะผู้ดูแลระบบสูงสุดเท่านั้นที่แก้ไขบัญชีผู้ใช้ได้" };

    oldUsername = (oldUsername || '').toString().trim();
    newUsername = (newUsername || '').toString().trim();
    newDisplayName = (newDisplayName || '').toString().trim();
    newRole = (newRole === 'super') ? 'super' : 'teacher';
    if (!oldUsername || !newUsername) return { success: false, msg: "ข้อมูลไม่ถูกต้อง" };

    var sheet = ensureAdminsSheet_();
    var data = sheet.getDataRange().getValues();
    var foundRow = -1;
    for (var i = 1; i < data.length; i++) {
      if ((data[i][1] || '').toString().trim().toLowerCase() === oldUsername.toLowerCase()) { foundRow = i + 1; break; }
    }
    if (foundRow === -1) return { success: false, msg: "ไม่พบบัญชีนี้ในระบบ" };

    // กันเปลี่ยนเป็นชื่อผู้ใช้ที่ซ้ำกับบัญชีอื่น (ยกเว้นตัวเอง)
    for (var i = 1; i < data.length; i++) {
      if (i + 1 !== foundRow && (data[i][1] || '').toString().trim().toLowerCase() === newUsername.toLowerCase()) {
        return { success: false, msg: "มีชื่อผู้ใช้นี้อยู่ในระบบแล้วครับ" };
      }
    }

    // กันลดบทบาทผู้ดูแลระบบสูงสุดคนสุดท้ายลงเป็น teacher (จะทำให้ไม่มีใครจัดการบัญชีได้อีกเลย)
    var wasSuper = (data[foundRow - 1][4] || '').toString() === 'super';
    if (wasSuper && newRole !== 'super') {
      var otherSuperCount = 0;
      for (var i = 1; i < data.length; i++) {
        if (i + 1 !== foundRow && (data[i][4] || '').toString() === 'super') otherSuperCount++;
      }
      if (otherSuperCount === 0) return { success: false, msg: "ไม่สามารถลดบทบาทได้ เนื่องจากเป็นผู้ดูแลระบบสูงสุดคนสุดท้าย" };
    }

    sheet.getRange(foundRow, 2).setValue(newUsername);
    if (newPassword) sheet.getRange(foundRow, 3).setValue(newPassword);
    sheet.getRange(foundRow, 4).setValue(newDisplayName || newUsername);
    sheet.getRange(foundRow, 5).setValue(newRole);
    return { success: true, msg: "แก้ไขบัญชี " + newUsername + " สำเร็จ" };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาด: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// เปลี่ยนรหัสผ่านของ "ตัวเอง" - ใช้ได้ทุกบทบาท (super/teacher) ไม่ต้องมีสิทธิ์ super เหมือน editAdminAccount
// ต่างจาก editAdminAccount ตรงที่ฟังก์ชันนี้ต้องยืนยัน "รหัสผ่านเดิม" ให้ถูกต้องก่อนเสมอ (กันคนอื่นแอบเปลี่ยนรหัสผ่านบัญชีที่ไม่ใช่ของตัวเอง)
function changeOwnPassword(username, oldPassword, newPassword) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    username = (username || '').toString().trim();
    oldPassword = (oldPassword || '').toString();
    newPassword = (newPassword || '').toString();

    if (!username) return { success: false, msg: "ไม่พบผู้ใช้งาน กรุณาเข้าสู่ระบบใหม่อีกครั้งครับ" };
    if (!oldPassword || !newPassword) return { success: false, msg: "กรุณากรอกรหัสผ่านเดิมและรหัสผ่านใหม่ให้ครบถ้วนครับ" };
    if (newPassword.length < 4) return { success: false, msg: "รหัสผ่านใหม่ควรมีอย่างน้อย 4 ตัวอักษร" };
    if (newPassword === oldPassword) return { success: false, msg: "รหัสผ่านใหม่ต้องไม่ซ้ำกับรหัสผ่านเดิมครับ" };

    var sheet = ensureAdminsSheet_();
    var data = sheet.getDataRange().getValues();
    var foundRow = -1;
    for (var i = 1; i < data.length; i++) {
      if ((data[i][1] || '').toString().trim().toLowerCase() === username.toLowerCase()) { foundRow = i + 1; break; }
    }
    if (foundRow === -1) return { success: false, msg: "ไม่พบบัญชีนี้ในระบบ" };

    var currentPassword = (data[foundRow - 1][2] || '').toString();
    if (currentPassword !== oldPassword) return { success: false, msg: "รหัสผ่านเดิมไม่ถูกต้อง กรุณาลองใหม่อีกครั้งครับ" };

    sheet.getRange(foundRow, 3).setValue(newPassword);
    return { success: true, msg: "เปลี่ยนรหัสผ่านสำเร็จแล้วครับ" };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาด: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ลบบัญชีผู้ใช้ - ต้องเป็น super เท่านั้น และห้ามลบผู้ดูแลระบบสูงสุดคนสุดท้ายของระบบ
// (หมายเหตุ: ลบเฉพาะบัญชีออกจากชีต Admins เท่านั้น ไม่ได้ลบไฟล์ Google Sheet ฐานข้อมูลของบัญชีนั้นทิ้งไปด้วย
// เผื่อคุณครูต้องการดึงข้อมูลย้อนหลัง สามารถลบไฟล์สเปรดชีตนั้นออกจาก Google Drive เองภายหลังได้)
function deleteAdminAccount(requestorRole, username) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    if (requestorRole !== 'super') return { success: false, msg: "เฉพาะผู้ดูแลระบบสูงสุดเท่านั้นที่ลบบัญชีผู้ใช้ได้" };

    username = (username || '').toString().trim();
    if (!username) return { success: false, msg: "ไม่พบชื่อผู้ใช้ที่ระบุ" };

    var sheet = ensureAdminsSheet_();
    var data = sheet.getDataRange().getValues();
    var rowToDelete = -1;
    var superCount = 0;
    for (var i = 1; i < data.length; i++) {
      if ((data[i][4] || '').toString() === 'super') superCount++;
      if ((data[i][1] || '').toString().trim().toLowerCase() === username.toLowerCase()) rowToDelete = i + 1;
    }
    if (rowToDelete === -1) return { success: false, msg: "ไม่พบบัญชีนี้ในระบบ" };

    var targetIsSuper = (data[rowToDelete - 1][4] || '').toString() === 'super';
    if (targetIsSuper && superCount <= 1) {
      return { success: false, msg: "ไม่สามารถลบได้ เนื่องจากเป็นผู้ดูแลระบบสูงสุดคนสุดท้ายของระบบ" };
    }

    sheet.deleteRow(rowToDelete);
    return { success: true, msg: "ลบบัญชี " + username + " สำเร็จ" };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาด: " + e.message };
  } finally {
    lock.releaseLock();
  }
}
