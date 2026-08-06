// =================================================================
// 🔑 ใส่ API KEY ของคุณครูตรงนี้ระหว่างเครื่องหมายคำพูดเดี่ยว
// =================================================================
var API_KEY = 'YOUR_GEMINI_API_KEY_HERE'; // <-- นำ API Key ของคุณครูมาใส่แทนข้อความนี้ครับ

// ==============================================================
// ==== ระบบ "หลายฐานข้อมูล" (Multi-tenant) ====
// ==============================================================
// แนวคิด: สเปรดชีตที่ผูกกับสคริปต์นี้ (Container-bound) ทำหน้าที่เป็น "ฐานข้อมูลหลัก"
// และเก็บชีต "Admins" (บัญชีผู้ใช้ทั้งหมดของทุกโรงเรียน/ทุกคุณครู) ไว้ที่เดียว
// ส่วนข้อมูลนักเรียน (Students/Logs/Works/Savings/Documents) ของ "แต่ละบัญชีที่สมัครใหม่"
// จะถูกแยกออกไปเป็นสเปรดชีตของตัวเอง (คนละไฟล์ Google Sheet กันเลย) โดยอัตโนมัติตอนสร้างบัญชี
// ทำให้ครูแต่ละคน/แต่ละโรงเรียนที่ใช้ระบบนี้ร่วมกัน มีข้อมูลนักเรียนแยกจากกันอย่างสมบูรณ์
//
// บัญชี "admin" เริ่มต้น (ค่าดั้งเดิมของระบบ) จะยังคงใช้สเปรดชีตหลัก (ตัวนี้) เป็นฐานข้อมูลของตัวเอง
// เพื่อไม่ให้ข้อมูลเดิมที่มีอยู่แล้วหายไปหรือต้องย้ายข้อมูล
//
// การเข้าใช้งาน: แต่ละบัญชีจะมีลิงก์เว็บของตัวเอง รูปแบบ  <ลิงก์เว็บแอป>?t=ชื่อผู้ใช้
// ถ้าเปิดโดยไม่มี ?t= ระบบจะเปิดฐานข้อมูลหลัก (ของบัญชี admin เริ่มต้น) เหมือนเดิมทุกประการ

function doGet(e) {
  var teacherParam = (e && e.parameter && e.parameter.t) ? e.parameter.t.toString().trim() : '';
  var initialSpreadsheetId = '';
  var initialTeacherLabel = '';

  try {
    var sheet = ensureAdminsSheet_();
    if (teacherParam) {
      var data = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if ((data[i][1] || '').toString().trim().toLowerCase() === teacherParam.toLowerCase()) {
          initialSpreadsheetId = (data[i][6] || '').toString().trim();
          initialTeacherLabel = (data[i][3] || data[i][1] || '').toString();
          break;
        }
      }
    }
  } catch (e2) {
    // ถ้าอ่านชีต Admins ไม่ได้ด้วยเหตุใดก็ตาม ให้ตกไปใช้ฐานข้อมูลหลักด้านล่างแทน ระบบจะได้ไม่ล่ม
  }

  if (!initialSpreadsheetId) {
    initialSpreadsheetId = SpreadsheetApp.getActiveSpreadsheet().getId();
  }

  // ⚙️ อ่านชื่อโรงเรียน/โลโก้ที่ตั้งค่าไว้ (ต่อฐานข้อมูล/ต่อบัญชี) เพื่อแสดงผลตั้งแต่โหลดหน้าเว็บครั้งแรก
  var schoolSettings = getSchoolSettings(initialSpreadsheetId);

  // ⚙️ อ่านตรา/ชื่อหน้าเข้าสู่ระบบ (ค่าเดียวใช้ร่วมกันทั้งระบบ ไม่ผูกกับบัญชีใดบัญชีหนึ่ง)
  // ถ้ายังไม่เคยตั้งค่าโลโก้แยกไว้ ให้ใช้โลโก้ของบัญชีนี้แทน (พฤติกรรมเดิม)
  var systemBranding = getSystemBranding();
  var loginLogoUrl = systemBranding.loginLogoUrl || schoolSettings.logoUrl;

  var template = HtmlService.createTemplateFromFile('Index');
  template.initialSpreadsheetId = initialSpreadsheetId;
  template.initialTeacherUsername = teacherParam;
  template.initialTeacherLabel = initialTeacherLabel;
  template.schoolName = schoolSettings.schoolName;
  template.logoUrl = schoolSettings.logoUrl;
  template.loginTitle = systemBranding.loginTitle;
  template.loginLogoUrl = loginLogoUrl;
  template.themePrimary = schoolSettings.themePrimary;
  template.themePrimaryDark = schoolSettings.themePrimaryDark;
  template.themeLight = schoolSettings.themeLight;
  template.themeBorderLight = schoolSettings.themeBorderLight;
  template.themePrimaryRgb = schoolSettings.themePrimaryRgb;
  template.scheduleImageUrl = schoolSettings.scheduleImageUrl;
  template.calendarEmbedUrl = schoolSettings.calendarEmbedUrl;
  template.activityNotes = schoolSettings.activityNotes;
  template.coverImageUrl = schoolSettings.coverImageUrl;
  template.announcementEnabled = schoolSettings.announcementEnabled;
  template.announcementText = schoolSettings.announcementText;
  template.announcementDirection = schoolSettings.announcementDirection;
  template.announcementColor = schoolSettings.announcementColor;
  template.announcementTextColor = schoolSettings.announcementTextColor;
  template.announcementSpeed = schoolSettings.announcementSpeed;

  return template.evaluate()
      .setTitle(systemBranding.loginTitle)
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
