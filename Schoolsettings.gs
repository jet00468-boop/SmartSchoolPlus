// ==============================================================
// ==== ตั้งค่าโรงเรียน (ชื่อโรงเรียน / โลโก้-ตราโรงเรียน) ====
// ==============================================================
// แนวคิด: เก็บแยกเป็นชีต "Settings" (Key/Value) ไว้ในฐานข้อมูล (สเปรดชีต) ของแต่ละบัญชี
// ทำให้แต่ละบัญชี/แต่ละโรงเรียนที่ใช้ระบบร่วมกัน ตั้งชื่อโรงเรียนและโลโก้ของตัวเองแยกจากกันได้อิสระ
var DEFAULT_SCHOOL_NAME = 'โรงเรียนตำรวจตระเวนชายแดนบ้านไทยเสรี';
var DEFAULT_LOGO_URL = 'https://i.postimg.cc/XvJM7Jyw/S-97894450-0.jpg';
var DEFAULT_THEME_PRIMARY = '#6a1b9a';
var DEFAULT_ANNOUNCEMENT_COLOR = '#c62828';
var DEFAULT_ANNOUNCEMENT_TEXT_COLOR = '#ffffff';
var DEFAULT_ANNOUNCEMENT_SPEED = '20';

// หา/สร้างชีต "Settings" ของฐานข้อมูลที่ระบุ พร้อมค่าเริ่มต้น (ชื่อ/โลโก้/สีธีมเดิมของระบบ) ถ้ายังไม่เคยมี
function ensureSettingsSheet_(ss) {
  var sh = ss.getSheetByName('Settings');
  if (!sh) {
    sh = ss.insertSheet('Settings');
    sh.appendRow(['Key', 'Value']);
    sh.appendRow(['schoolName', DEFAULT_SCHOOL_NAME]);
    sh.appendRow(['logoUrl', DEFAULT_LOGO_URL]);
    sh.appendRow(['themePrimary', DEFAULT_THEME_PRIMARY]);
  }
  return sh;
}

// ==== ฟังก์ชันช่วยคำนวณเฉดสี (เข้ม/อ่อน) จากสีหลักสีเดียวที่คุณครูเลือก เพื่อให้ธีมทั้งหน้าเว็บกลมกลืนกันโดยอัตโนมัติ ====
function isValidHexColor_(hex) {
  return typeof hex === 'string' && /^#[0-9A-Fa-f]{6}$/.test(hex);
}

function hexToRgbParts_(hex) {
  return {
    r: parseInt(hex.substring(1, 3), 16),
    g: parseInt(hex.substring(3, 5), 16),
    b: parseInt(hex.substring(5, 7), 16)
  };
}

function rgbPartsToHex_(r, g, b) {
  function clamp(v) { return Math.max(0, Math.min(255, Math.round(v))); }
  function toHex(v) { var s = clamp(v).toString(16); return s.length === 1 ? '0' + s : s; }
  return '#' + toHex(r) + toHex(g) + toHex(b);
}

// ผสมสีเข้ากับสีดำตามสัดส่วน ratio (0-1) เพื่อให้ได้เฉดที่เข้มขึ้น (ใช้ทำสีไล่เฉดเข้ม/ตัวหนังสือเข้ม)
function mixWithBlack_(hex, ratio) {
  var c = hexToRgbParts_(hex);
  return rgbPartsToHex_(c.r * (1 - ratio), c.g * (1 - ratio), c.b * (1 - ratio));
}

// ผสมสีเข้ากับสีขาวตามสัดส่วน ratio (0-1) เพื่อให้ได้เฉดที่อ่อนลง (ใช้ทำพื้นหลังอ่อน/เส้นขอบอ่อน)
function mixWithWhite_(hex, ratio) {
  var c = hexToRgbParts_(hex);
  return rgbPartsToHex_(c.r + (255 - c.r) * ratio, c.g + (255 - c.g) * ratio, c.b + (255 - c.b) * ratio);
}

// คำนวณชุดเฉดสีทั้งหมดที่ระบบใช้ (เข้ม/อ่อน/เส้นขอบอ่อน/ค่า RGB สำหรับ rgba()) จากสีหลักสีเดียว
function getThemeVariants_(primaryHex) {
  if (!isValidHexColor_(primaryHex)) primaryHex = DEFAULT_THEME_PRIMARY;
  var rgb = hexToRgbParts_(primaryHex);
  return {
    themePrimary: primaryHex,
    themePrimaryDark: mixWithBlack_(primaryHex, 0.30),
    themeLight: mixWithWhite_(primaryHex, 0.92),
    themeBorderLight: mixWithWhite_(primaryHex, 0.78),
    themePrimaryRgb: rgb.r + ',' + rgb.g + ',' + rgb.b
  };
}

// ⚡ คีย์ Cache ของการตั้งค่าโรงเรียน แยกตาม spreadsheetId (เรียกทุกครั้งที่มีคนเปิดหน้าเว็บผ่าน doGet เป็นจุดที่ถูกเรียกบ่อยที่สุดในระบบ)
function schoolSettingsCacheKey_(spreadsheetId) {
  return 'schoolSettingsCache_' + (spreadsheetId || 'default');
}

// ล้าง Cache การตั้งค่าโรงเรียน - เรียกทุกครั้งที่มีการบันทึก/แก้ไขค่าตั้งค่าใดๆ ของฐานข้อมูลนี้
function clearSchoolSettingsCache_(spreadsheetId) {
  try { CacheService.getScriptCache().remove(schoolSettingsCacheKey_(spreadsheetId)); } catch (e) { /* ไม่กระทบการทำงาน */ }
}

// อ่านค่าตั้งค่าโรงเรียน (ชื่อ/โลโก้/สีธีม) ของฐานข้อมูลที่ระบุ - ปลอดภัยแม้อ่านไม่ได้ (จะคืนค่าเริ่มต้นแทน ระบบจะได้ไม่ล่ม)
function getSchoolSettings(spreadsheetId) {
  // ⚡ ใช้ Cache เก็บผลลัพธ์ไว้ 5 นาที เพราะฟังก์ชันนี้ถูกเรียกทุกครั้งที่มีคนเปิดหน้าเว็บ (ใน doGet)
  // ลดการอ่านชีต Settings ซ้ำๆ บ่อยมากเวลามีคนเข้าเว็บพร้อมกันหลายคน
  var cache = CacheService.getScriptCache();
  var cacheKey = schoolSettingsCacheKey_(spreadsheetId);
  var cached = cache.get(cacheKey);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) { /* cache เสีย ก็อ่านใหม่ */ }
  }
  try {
    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ensureSettingsSheet_(ss);
    var data = sh.getDataRange().getValues();
    var map = {};
    for (var i = 1; i < data.length; i++) {
      map[(data[i][0] || '').toString()] = data[i][1];
    }
    var settings = {
      schoolName: (map.schoolName || DEFAULT_SCHOOL_NAME).toString(),
      logoUrl: (map.logoUrl || DEFAULT_LOGO_URL).toString(),
      scheduleImageUrl: (map.scheduleImageUrl || '').toString(),
      calendarEmbedUrl: (map.calendarEmbedUrl || '').toString(),
      activityNotes: (map.activityNotes || '').toString(),
      coverImageUrl: (map.coverImageUrl || '').toString(),
      announcementEnabled: (map.announcementEnabled || 'false').toString(),
      announcementText: (map.announcementText || '').toString(),
      announcementDirection: (map.announcementDirection === 'ltr') ? 'ltr' : 'rtl',
      announcementColor: (map.announcementColor || DEFAULT_ANNOUNCEMENT_COLOR).toString(),
      announcementTextColor: (map.announcementTextColor || DEFAULT_ANNOUNCEMENT_TEXT_COLOR).toString(),
      announcementSpeed: (map.announcementSpeed || DEFAULT_ANNOUNCEMENT_SPEED).toString()
    };
    var themeVariants = getThemeVariants_((map.themePrimary || DEFAULT_THEME_PRIMARY).toString());
    for (var k in themeVariants) settings[k] = themeVariants[k];
    try { cache.put(cacheKey, JSON.stringify(settings), 300); } catch (eCache) { /* ข้อมูลใหญ่เกิน cache ก็ข้ามไป ไม่กระทบการทำงาน */ }
    return settings;
  } catch (e) {
    var fallback = { schoolName: DEFAULT_SCHOOL_NAME, logoUrl: DEFAULT_LOGO_URL, scheduleImageUrl: '', calendarEmbedUrl: '', activityNotes: '', coverImageUrl: '',
      announcementEnabled: 'false', announcementText: '', announcementDirection: 'rtl', announcementColor: DEFAULT_ANNOUNCEMENT_COLOR, announcementTextColor: DEFAULT_ANNOUNCEMENT_TEXT_COLOR, announcementSpeed: DEFAULT_ANNOUNCEMENT_SPEED };
    var fallbackTheme = getThemeVariants_(DEFAULT_THEME_PRIMARY);
    for (var k2 in fallbackTheme) fallback[k2] = fallbackTheme[k2];
    return fallback;
  }
}

// บันทึกชื่อโรงเรียน/โลโก้/สีธีมใหม่ของบัญชีที่ระบุ
// - โลโก้ใหม่ ระบุได้ 2 แบบ: (1) แนบไฟล์รูป (logoBase64 + logoMimeType) ระบบจะอัปโหลดขึ้น Drive ให้อัตโนมัติ
//   หรือ (2) วางลิงก์ URL รูปตรงๆ ใน logoUrlInput ถ้าไม่ระบุทั้งสองอย่าง จะคงโลโก้เดิมไว้ (เปลี่ยนแค่ชื่อโรงเรียนอย่างเดียวก็ได้)
// - themePrimary คือรหัสสี Hex สีหลักที่คุณครูเลือก (เช่น #6a1b9a) ระบบจะคำนวณเฉดเข้ม/อ่อนที่เหลือให้อัตโนมัติ
function saveSchoolSettings(spreadsheetId, schoolName, logoUrlInput, logoBase64, logoMimeType, themePrimary) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    schoolName = (schoolName || '').toString().trim();
    if (!schoolName) return { success: false, msg: "กรุณาระบุชื่อโรงเรียน" };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ensureSettingsSheet_(ss);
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

    setKV('schoolName', schoolName);

    themePrimary = (themePrimary || '').toString().trim();
    if (themePrimary) {
      if (!isValidHexColor_(themePrimary)) {
        return { success: false, msg: "รหัสสีธีมไม่ถูกต้อง กรุณาเลือกสีใหม่อีกครั้ง" };
      }
      setKV('themePrimary', themePrimary);
    }

    var newLogoUrl = '';
    if (logoBase64 && logoMimeType) {
      // อัปโหลดไฟล์โลโก้ใหม่เข้า Drive (แยกโฟลเดอร์ตามบัญชี เหมือนไฟล์อื่นๆ ในระบบ)
      try {
        var folder = getOrCreateFolder(folderNameForTenant_('SchoolLogos', spreadsheetId));
        var ext = (logoMimeType.indexOf('png') > -1) ? 'png' : 'jpg';
        var blob = Utilities.newBlob(Utilities.base64Decode(logoBase64), logoMimeType, 'SchoolLogo_' + new Date().getTime() + '.' + ext);
        var file = folder.createFile(blob);
        newLogoUrl = convertToDirectLink(file.getId());
      } catch (eUp) {
        return { success: false, msg: "อัปโหลดรูปโลโก้ไม่สำเร็จ: " + eUp.message };
      }
    } else {
      logoUrlInput = (logoUrlInput || '').toString().trim();
      if (logoUrlInput) newLogoUrl = logoUrlInput;
    }

    if (newLogoUrl) setKV('logoUrl', newLogoUrl);

    clearSchoolSettingsCache_(spreadsheetId);
    return { success: true, msg: "บันทึกการตั้งค่าโรงเรียนสำเร็จ", settings: getSchoolSettings(spreadsheetId) };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาด: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ตั้งค่าหลาย Key/Value พร้อมกันในชีต Settings ของฐานข้อมูลที่ระบุ (สร้างแถวใหม่ให้ถ้ายังไม่เคยมี key นั้น)
// ใช้ร่วมกันโดยฟังก์ชันบันทึกภาพตารางสอน/ปฏิทิน-โน้ตกิจกรรมด้านล่าง เพื่อไม่ต้องเขียนโค้ดอ่าน-หา-เขียนซ้ำ
function setSettingsValues_(ss, kvObj) {
  var sh = ensureSettingsSheet_(ss);
  var data = sh.getDataRange().getValues();
  var rowMap = {};
  for (var i = 1; i < data.length; i++) rowMap[(data[i][0] || '').toString()] = i + 1;
  for (var key in kvObj) {
    if (rowMap[key]) {
      sh.getRange(rowMap[key], 2).setValue(kvObj[key]);
    } else {
      sh.appendRow([key, kvObj[key]]);
      rowMap[key] = sh.getLastRow();
    }
  }
}

// ==============================================================
// ==== แดชบอร์ด: ภาพตารางสอน / ปฏิทิน Google (iFrame) / โน้ตกิจกรรม ====
// ==============================================================
// ภาพตารางสอน: ต้องใส่รหัสผ่านก่อนอัปโหลดได้เสมอ (ใช้รหัสเดียวกับ verifyAdminPassword ด้านล่าง)
// เพื่อกันไม่ให้ใครก็ได้ที่เปิดหน้าเว็บ (ซึ่งไม่ต้องล็อกอินก็ดูแดชบอร์ดได้) มาเปลี่ยนรูปภาพเล่นได้ตามใจชอบ
function saveScheduleImage(spreadsheetId, password, base64, mimeType) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    if (!verifyAdminPassword(password)) {
      return { success: false, msg: "รหัสผ่านไม่ถูกต้อง กรุณาลองใหม่อีกครั้งครับ" };
    }
    if (!base64 || !mimeType) return { success: false, msg: "กรุณาเลือกไฟล์ภาพตารางสอนก่อนครับ" };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var folder = getOrCreateFolder(folderNameForTenant_('ScheduleImages', spreadsheetId));
    var ext = (mimeType.indexOf('png') > -1) ? 'png' : 'jpg';
    var blob = Utilities.newBlob(Utilities.base64Decode(base64), mimeType, 'ScheduleImage_' + new Date().getTime() + '.' + ext);
    var file = folder.createFile(blob);
    var imageUrl = convertToDirectLink(file.getId());

    setSettingsValues_(ss, { scheduleImageUrl: imageUrl });
    clearSchoolSettingsCache_(spreadsheetId);

    return { success: true, msg: "อัปโหลดภาพตารางสอนสำเร็จ", imageUrl: imageUrl };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะอัปโหลดภาพ: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ==============================================================
// ==== แดชบอร์ด: รูปภาพปก (Cover Image) เต็มความกว้างด้านบนสุดของหน้า ====
// ==============================================================
// เหมือนภาพตารางสอนด้านบน: ต้องใส่รหัสผ่านก่อนอัปโหลด/เปลี่ยนรูปได้เสมอ
// เพื่อกันไม่ให้ใครก็ได้ที่เปิดหน้าเว็บ (ซึ่งไม่ต้องล็อกอินก็ดูแดชบอร์ดได้) มาเปลี่ยนรูปภาพเล่นได้ตามใจชอบ
function saveCoverImage(spreadsheetId, password, base64, mimeType) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    if (!verifyAdminPassword(password)) {
      return { success: false, msg: "รหัสผ่านไม่ถูกต้อง กรุณาลองใหม่อีกครั้งครับ" };
    }
    if (!base64 || !mimeType) return { success: false, msg: "กรุณาเลือกไฟล์ภาพปกก่อนครับ" };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var folder = getOrCreateFolder(folderNameForTenant_('CoverImages', spreadsheetId));
    var ext = (mimeType.indexOf('png') > -1) ? 'png' : 'jpg';
    var blob = Utilities.newBlob(Utilities.base64Decode(base64), mimeType, 'CoverImage_' + new Date().getTime() + '.' + ext);
    var file = folder.createFile(blob);
    var imageUrl = convertToDirectLink(file.getId());

    setSettingsValues_(ss, { coverImageUrl: imageUrl });
    clearSchoolSettingsCache_(spreadsheetId);

    return { success: true, msg: "อัปโหลดภาพปกสำเร็จ", imageUrl: imageUrl };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะอัปโหลดภาพ: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ลบรูปภาพปกออก (คืนกลับเป็นสถานะไม่มีรูปปก) - ต้องใส่รหัสผ่านเช่นกัน
function removeCoverImage(spreadsheetId, password) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    if (!verifyAdminPassword(password)) {
      return { success: false, msg: "รหัสผ่านไม่ถูกต้อง กรุณาลองใหม่อีกครั้งครับ" };
    }
    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    setSettingsValues_(ss, { coverImageUrl: '' });
    clearSchoolSettingsCache_(spreadsheetId);
    return { success: true, msg: "ลบภาพปกเรียบร้อยแล้วครับ" };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาด: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// บันทึกลิงก์ฝัง (Embed URL) ปฏิทิน Google และโน้ตกิจกรรมของแดชบอร์ด
function saveCalendarAndNotes(spreadsheetId, calendarEmbedUrl, activityNotes) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    calendarEmbedUrl = (calendarEmbedUrl || '').toString().trim();
    activityNotes = (activityNotes || '').toString();

    // ตรวจสอบคร่าวๆ ว่าเป็นลิงก์ฝังจาก Google ปฏิทินจริง กันวางลิงก์อื่นที่ไม่เกี่ยวข้องมาแสดงในหน้าเว็บ
    if (calendarEmbedUrl && calendarEmbedUrl.indexOf('calendar.google.com') === -1) {
      return { success: false, msg: "กรุณาวางลิงก์ฝัง (Embed URL) จาก Google ปฏิทินเท่านั้นครับ" };
    }

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    setSettingsValues_(ss, { calendarEmbedUrl: calendarEmbedUrl, activityNotes: activityNotes });
    clearSchoolSettingsCache_(spreadsheetId);

    return { success: true, msg: "บันทึกข้อมูลปฏิทิน/โน้ตกิจกรรมสำเร็จ", calendarEmbedUrl: calendarEmbedUrl, activityNotes: activityNotes };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะบันทึกข้อมูล: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

// ==============================================================
// ==== 📢 แถบข้อความวิ่ง (Announcement Banner) - หัวหน้าแดชบอร์ด ====
// ==============================================================
// เหมือนภาพปก/ตารางสอนด้านบน: ต้องใส่รหัสผ่านก่อนแก้ไขได้เสมอ
// เพื่อกันไม่ให้ใครก็ได้ที่เปิดหน้าเว็บ (ไม่ต้องล็อกอินก็ดูแดชบอร์ดได้) มาแก้ข้อความประกาศเล่นได้ตามใจชอบ
function saveAnnouncementSettings(spreadsheetId, password, enabled, text, direction, color, textColor, speed) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: "ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ" };
  try {
    if (!verifyAdminPassword(password)) {
      return { success: false, msg: "รหัสผ่านไม่ถูกต้อง กรุณาลองใหม่อีกครั้งครับ" };
    }

    text = (text || '').toString().trim();
    direction = (direction === 'ltr') ? 'ltr' : 'rtl';
    color = (color || '').toString().trim();
    if (!isValidHexColor_(color)) color = DEFAULT_ANNOUNCEMENT_COLOR;
    textColor = (textColor || '').toString().trim();
    if (!isValidHexColor_(textColor)) textColor = DEFAULT_ANNOUNCEMENT_TEXT_COLOR;

    var speedNum = parseFloat(speed);
    if (isNaN(speedNum) || speedNum < 5) speedNum = 5;
    if (speedNum > 60) speedNum = 60;

    var enabledStr = (enabled === true || enabled === 'true') ? 'true' : 'false';
    if (enabledStr === 'true' && !text) {
      return { success: false, msg: "กรุณากรอกข้อความประกาศก่อนเปิดใช้งานครับ" };
    }

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    setSettingsValues_(ss, {
      announcementEnabled: enabledStr,
      announcementText: text,
      announcementDirection: direction,
      announcementColor: color,
      announcementTextColor: textColor,
      announcementSpeed: speedNum.toString()
    });
    clearSchoolSettingsCache_(spreadsheetId);

    return {
      success: true,
      msg: "บันทึกการตั้งค่าแถบข้อความวิ่งสำเร็จ",
      enabled: enabledStr, text: text, direction: direction, color: color, textColor: textColor, speed: speedNum
    };
  } catch (e) {
    return { success: false, msg: "เกิดข้อผิดพลาดขณะบันทึกการตั้งค่า: " + e.message };
  } finally {
    lock.releaseLock();
  }
}


function getOrCreateFolder(folderName) {
  var folders = DriveApp.getFoldersByName(folderName);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
}
