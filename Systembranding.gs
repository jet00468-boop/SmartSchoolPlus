// ==============================================================
// ==== ตราสัญลักษณ์/ชื่อหน้าเข้าสู่ระบบ (System-wide, ไม่ผูกกับบัญชีใดบัญชีหนึ่ง) ====
// ==============================================================
// แนวคิด: ต่างจาก "ตั้งค่าโรงเรียน" (ผูกกับแต่ละบัญชี/ฐานข้อมูล) ค่านี้เป็นค่าเดียวใช้ร่วมกันทั้งระบบ
// เก็บไว้ในชีต "SystemSettings" ของสเปรดชีตหลัก (ที่ผูกกับสคริปต์นี้) เท่านั้น
// ถ้ายังไม่เคยตั้งค่า จะใช้ชื่อ "SmartSchool Plus" และคืนโลโก้ว่าง (ฝั่งเว็บจะ fallback ไปใช้โลโก้ของแต่ละบัญชีแทน)
var DEFAULT_LOGIN_TITLE = 'SmartSchool Plus';

function ensureSystemSettingsSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('SystemSettings');
  if (!sh) {
    sh = ss.insertSheet('SystemSettings');
    sh.appendRow(['Key', 'Value']);
    sh.appendRow(['loginTitle', DEFAULT_LOGIN_TITLE]);
    sh.appendRow(['loginLogoUrl', '']);
  }
  return sh;
}

var SYSTEM_BRANDING_CACHE_KEY_ = 'systemBrandingCache_v1';

// อ่านตราและชื่อหน้าเข้าสู่ระบบปัจจุบัน - ปลอดภัยแม้อ่านไม่ได้ (จะคืนค่าเริ่มต้นแทน ระบบจะได้ไม่ล่ม)
function getSystemBranding() {
  // ⚡ ใช้ Cache เก็บผลลัพธ์ไว้ 5 นาที เพราะฟังก์ชันนี้ถูกเรียกทุกครั้งที่มีคนเปิดหน้าเว็บ (ใน doGet) เหมือน getSchoolSettings
  var cache = CacheService.getScriptCache();
  var cached = cache.get(SYSTEM_BRANDING_CACHE_KEY_);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) { /* cache เสีย ก็อ่านใหม่ */ }
  }
  try {
    var sh = ensureSystemSettingsSheet_();
    var data = sh.getDataRange().getValues();
    var map = {};
    for (var i = 1; i < data.length; i++) {
      map[(data[i][0] || '').toString()] = data[i][1];
    }
    var branding = {
      loginTitle: (map.loginTitle || DEFAULT_LOGIN_TITLE).toString(),
      loginLogoUrl: (map.loginLogoUrl || '').toString()
    };
    try { cache.put(SYSTEM_BRANDING_CACHE_KEY_, JSON.stringify(branding), 300); } catch (eCache) { /* ไม่กระทบการทำงาน */ }
    return branding;
  } catch (e) {
    return { loginTitle: DEFAULT_LOGIN_TITLE, loginLogoUrl: '' };
  }
}

// บันทึกตรา/ชื่อหน้าเข้าสู่ระบบใหม่ - ต้องเป็นผู้ที่มีบทบาท super เท่านั้น (เหมือนการจัดการบัญชีผู้ใช้งาน)
// โลโก้ใหม่ ระบุได้ 2 แบบเหมือนหน้าตั้งค่าโรงเรียน: (1) แนบไฟล์รูป หรือ (2) วางลิงก์ URL รูปตรงๆ
function saveSystemBranding(requestorRole, loginTitle, logoUrlInput, logoBase64, logoMimeType) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    if (requestorRole !== 'super') return { success: false, msg: "เฉพาะผู้ดูแลระบบสูงสุดเท่านั้นที่แก้ไขตรา/ชื่อหน้าล็อกอินได้" };

    loginTitle = (loginTitle || '').toString().trim();
    if (!loginTitle) return { success: false, msg: "กรุณาระบุชื่อที่จะแสดงบนหน้าล็อกอิน" };

    var sh = ensureSystemSettingsSheet_();
    var data = sh.getDataRange().getValues();
    var rowMap = {};
    for (var i = 1; i < data.length; i++) rowMap[(data[i][0] || '').toString()] = i + 1;

    function setKV(key, value) {
      if (rowMap[key]) {
        sh.getRange(rowMap[key], 2).setValue(value);
      } else {
        sh.appendRow([key, value]);
        rowMap[key] = sh.getLastRow();
      }
    }

    setKV('loginTitle', loginTitle);

    var newLogoUrl = '';
    if (logoBase64 && logoMimeType) {
      try {
        var folder = getOrCreateFolder('SmartSchoolPlus_LoginLogo');
        var ext = (logoMimeType.indexOf('png') > -1) ? 'png' : 'jpg';
        var blob = Utilities.newBlob(Utilities.base64Decode(logoBase64), logoMimeType, 'LoginLogo_' + new Date().getTime() + '.' + ext);
        var file = folder.createFile(blob);
        newLogoUrl = convertToDirectLink(file.getId());
      } catch (eUp) {
        return { success: false, msg: "อัปโหลดรูปตราไม่สำเร็จ: " + eUp.message };
      }
    } else {
      logoUrlInput = (logoUrlInput || '').toString().trim();
      if (logoUrlInput) newLogoUrl = logoUrlInput;
    }

    if (newLogoUrl) setKV('loginLogoUrl', newLogoUrl);

    try { CacheService.getScriptCache().remove(SYSTEM_BRANDING_CACHE_KEY_); } catch (eCache) { /* ไม่กระทบการทำงาน */ }
    return { success: true, msg: "บันทึกตรา/ชื่อหน้าล็อกอินสำเร็จ", branding: getSystemBranding() };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาด: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// เหมือน getOrCreateFolder แต่ค้นหา/สร้างโฟลเดอร์ย่อยภายในโฟลเดอร์แม่ที่ระบุ (ใช้แยกโฟลเดอร์เอกสารเป็นรายนักเรียน)
function getOrCreateSubFolder(parentFolder, folderName) {
  var folders = parentFolder.getFoldersByName(folderName);
  return folders.hasNext() ? folders.next() : parentFolder.createFolder(folderName);
}

// คืนชื่อโฟลเดอร์ Drive ที่ใช้เก็บไฟล์ของบัญชีนี้ - ถ้าเป็นฐานข้อมูลหลัก (บัญชีเดิม) ใช้ชื่อเดิมตรงๆ
// (กันไฟล์เก่าหาไม่เจอ) ถ้าเป็นฐานข้อมูลใหม่ที่แยกออกไป จะเติมรหัสสเปรดชีตต่อท้ายชื่อ เพื่อไม่ให้ไฟล์ปนกันข้ามบัญชี
function folderNameForTenant_(baseName, spreadsheetId) {
  var masterId = SpreadsheetApp.getActiveSpreadsheet().getId();
  if (!spreadsheetId || spreadsheetId === masterId) return baseName;
  return baseName + '_' + spreadsheetId;
}

// เปิดสเปรดชีต "ฐานข้อมูล" ของบัญชีที่ระบุ (spreadsheetId มาจากฝั่งเว็บ) ถ้าไม่ระบุ/เปิดไม่ได้ ให้ใช้ฐานข้อมูลหลักแทน
function resolveTenantSpreadsheet_(spreadsheetId) {
  if (spreadsheetId) {
    try {
      return SpreadsheetApp.openById(spreadsheetId);
    } catch (e) {
      // รหัสสเปรดชีตไม่ถูกต้อง/ไม่มีสิทธิ์เข้าถึง -> กันระบบล่มด้วยการใช้ฐานข้อมูลหลักแทน
    }
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function convertToDirectLink(fileId) {
  if (!fileId) return "https://cdn-icons-png.flaticon.com/512/3342/3342137.png";
  try {
    var file = DriveApp.getFileById(fileId);
    file.setSharing(DriveApp.Access.ANYONE, DriveApp.Permission.VIEW);
    return "https://lh3.googleusercontent.com/d/" + fileId;
  } catch(e) {
    return "https://docs.google.com/uc?export=view&id=" + fileId;
  }
}
