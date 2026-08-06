// ==============================================================
// ==== ประวัติส่วนตัวคุณครู (User Profile) ====
// ==============================================================
// แนวคิด: เก็บ 1 แถวต่อผู้ใช้ 1 คน (ผูกกับ username ของบัญชีที่ล็อกอิน) ในชีต "UserProfiles"
// ของฐานข้อมูล (สเปรดชีต) ของแต่ละบัญชี เช่นเดียวกับชีต Settings/Students อื่นๆ ในระบบ
// รูปโปรไฟล์อัปโหลดขึ้น Drive คนละโฟลเดอร์ต่อบัญชี เหมือนรูปแบบที่ใช้กับโลโก้โรงเรียน (saveSchoolSettings)
//
// หน้าแสดงผล (ทุกคนที่ล็อกอินเห็นของตัวเองได้): เมนู "ประวัติส่วนตัว" -> แสดงอย่างเดียว (read-only)
// หน้ากรอก/แก้ไขข้อมูล: ย้ายไปอยู่ในหน้า "ครูเข้าใช้งาน" (ระบบหลังบ้าน) แท็บ "ประวัติส่วนตัว" แทน

// รายชื่อคอลัมน์ทั้งหมดของชีต UserProfiles (ห้ามสลับลำดับคอลัมน์เดิม เพื่อไม่ให้ข้อมูลเก่าที่มีอยู่แล้วเพี้ยน
// - คอลัมน์ใหม่ทั้งหมดต่อท้ายจากของเดิมเสมอ)
var USER_PROFILE_HEADERS_ = [
  'Username', 'ชื่อ-นามสกุล', 'ตำแหน่ง', 'เบอร์โทรศัพท์', 'ข้อมูลติดต่อ', 'ที่อยู่', 'เกี่ยวกับฉัน',
  'ลิงก์รูปโปรไฟล์', 'อัปเดตล่าสุด',
  'สังกัด', 'วันเดือนปีเกิด', 'สัญชาติ', 'ศาสนา', 'หมู่เลือด', 'ประวัติการศึกษา', 'วันที่เริ่มรับราชการ/เริ่มสอน',
  // 🆕 ฟอร์มประวัติส่วนตัวรุ่นใหม่ (7 ช่อง) - คอลัมน์ใหม่ต่อท้ายเสมอ ไม่แทรก/สลับของเดิม (ดูหมายเหตุด้านบน)
  'กลุ่มสาระการเรียนรู้', 'รายวิชาที่สอน', 'บทบาทอื่นๆ'
];
// ดัชนีคอลัมน์ (0-based) ของฟิลด์ใหม่ 3 ช่อง เพื่ออ่านง่ายในโค้ดด้านล่าง
var UP_COL_SUBJECT_GROUP_ = 16;
var UP_COL_SUBJECTS_TAUGHT_ = 17;
var UP_COL_OTHER_ROLES_ = 18;

// หาหรือสร้างชีต UserProfiles พร้อมหัวตาราง ถ้ายังไม่เคยมี
// ถ้าเคยมีอยู่แล้วแบบหัวตารางรุ่นเก่า (ยังไม่มีคอลัมน์ใหม่) จะเติมหัวตารางคอลัมน์ใหม่ต่อท้ายให้อัตโนมัติ
// โดยไม่กระทบข้อมูลเดิมที่มีอยู่แล้วเลย (ไม่มีการสลับ/แทรกคอลัมน์กลาง)
function ensureUserProfileSheet_(ss) {
  var sh = ss.getSheetByName('UserProfiles');
  if (!sh) {
    sh = ss.insertSheet('UserProfiles');
    sh.appendRow(USER_PROFILE_HEADERS_);
    return sh;
  }
  var lastCol = sh.getLastColumn();
  if (lastCol < USER_PROFILE_HEADERS_.length) {
    var existingCount = lastCol > 0 ? lastCol : 0;
    var missingHeaders = USER_PROFILE_HEADERS_.slice(existingCount);
    if (missingHeaders.length > 0) {
      sh.getRange(1, existingCount + 1, 1, missingHeaders.length).setValues([missingHeaders]);
    }
  }
  return sh;
}

// แปลงค่าวันที่ (อาจเป็น Date object จากชีต หรือ string อยู่แล้ว) ให้เป็น string รูปแบบ YYYY-MM-DD เสมอ
// (ให้ตรงกับรูปแบบที่ <input type="date"> ต้องการ)
function formatProfileDate_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    var y = val.getFullYear();
    var m = ('0' + (val.getMonth() + 1)).slice(-2);
    var d = ('0' + val.getDate()).slice(-2);
    return y + '-' + m + '-' + d;
  }
  var s = val.toString().trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.substring(0, 10);
  return s;
}

// คำนวณจำนวนปีเต็มนับจากวันที่ระบุ (YYYY-MM-DD) จนถึงวันนี้ - ใช้ทั้งคำนวณ "อายุ" จากวันเกิด
// และ "ระยะเวลารับราชการ/ทำงาน" จากวันที่เริ่มสอน
function calculateYearsSince_(dateStr) {
  if (!dateStr) return null;
  var parts = dateStr.toString().split('-');
  if (parts.length < 3) return null;
  var y = parseInt(parts[0], 10), m = parseInt(parts[1], 10) - 1, d = parseInt(parts[2], 10);
  if (isNaN(y) || isNaN(m) || isNaN(d)) return null;
  var startDate = new Date(y, m, d);
  var today = new Date();
  var years = today.getFullYear() - startDate.getFullYear();
  var monthDiff = today.getMonth() - startDate.getMonth();
  if (monthDiff < 0 || (monthDiff === 0 && today.getDate() < startDate.getDate())) years--;
  return years >= 0 ? years : null;
}

function emptyUserProfile_(username) {
  return {
    username: username, fullName: '', position: '', phone: '', email: '', contactInfo: '', address: '', bio: '', photoUrl: '',
    affiliation: '', birthDate: '', age: null, nationality: '', religion: '', bloodType: '',
    education: '', startWorkDate: '', yearsOfService: null,
    subjectGroup: '', subjectsTaught: '', otherRoles: ''
  };
}

// ดึงข้อมูลประวัติส่วนตัวของผู้ใช้ที่ระบุ (username) จากฐานข้อมูลของบัญชีนั้น
// ถ้ายังไม่เคยกรอกไว้ จะคืนอ็อบเจกต์ค่าว่างเปล่า (ไม่ error) เพื่อให้หน้าเว็บแสดงฟอร์มเปล่าให้กรอกใหม่ได้ตามปกติ
function getUserProfile(spreadsheetId, username) {
  try {
    username = (username || '').toString().trim();
    if (!username) return { success: false, msg: 'ไม่พบชื่อผู้ใช้ที่ระบุ' };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ensureUserProfileSheet_(ss);
    var data = sh.getDataRange().getValues();

    for (var i = 1; i < data.length; i++) {
      if ((data[i][0] || '').toString().trim().toLowerCase() === username.toLowerCase()) {
        var birthDate = formatProfileDate_(data[i][10]);
        var startWorkDate = formatProfileDate_(data[i][15]);
        return {
          success: true,
          profile: {
            username: username,
            fullName: (data[i][1] || '').toString(),
            position: (data[i][2] || '').toString(),
            phone: (data[i][3] || '').toString(),
            email: (data[i][4] || '').toString(),
            contactInfo: (data[i][4] || '').toString(), // 🆕 คอลัมน์เดียวกับ 'อีเมล' เดิม เปลี่ยนความหมายเป็น "ข้อมูลติดต่อ" (อีเมล/ลิงก์ Social Media)
            address: (data[i][5] || '').toString(),
            bio: (data[i][6] || '').toString(),
            photoUrl: (data[i][7] || '').toString(),
            affiliation: (data[i][9] || '').toString(),
            birthDate: birthDate,
            age: calculateYearsSince_(birthDate),
            nationality: (data[i][11] || '').toString(),
            religion: (data[i][12] || '').toString(),
            bloodType: (data[i][13] || '').toString(),
            education: (data[i][14] || '').toString(),
            startWorkDate: startWorkDate,
            yearsOfService: calculateYearsSince_(startWorkDate),
            subjectGroup: (data[i][UP_COL_SUBJECT_GROUP_] || '').toString(),       // 🆕 กลุ่มสาระการเรียนรู้
            subjectsTaught: (data[i][UP_COL_SUBJECTS_TAUGHT_] || '').toString(),   // 🆕 รายวิชาที่สอน
            otherRoles: (data[i][UP_COL_OTHER_ROLES_] || '').toString()           // 🆕 บทบาทอื่นๆ
          }
        };
      }
    }

    // ยังไม่เคยมีข้อมูลของผู้ใช้คนนี้ - คืนค่าว่างเปล่าให้กรอกใหม่
    return { success: true, profile: emptyUserProfile_(username) };
  } catch (e) {
    return { success: false, msg: 'เกิดข้อผิดพลาดขณะโหลดประวัติส่วนตัว: ' + e.message };
  }
}

// บันทึก/อัปเดตประวัติส่วนตัวของผู้ใช้ที่ระบุ (username) ลงในฐานข้อมูลของบัญชีนั้น
// รูปโปรไฟล์ใหม่ (photoBase64 + photoMimeType) จะถูกอัปโหลดขึ้น Drive ให้อัตโนมัติ ถ้าไม่แนบรูปใหม่มา จะคงรูปเดิมไว้
//
// 🆕 ฟอร์มประวัติส่วนตัวรุ่นใหม่ (7 ช่อง): ชื่อ-สกุล, ตำแหน่ง, กลุ่มสาระการเรียนรู้, โรงเรียน/สังกัด,
// รายวิชาที่สอน, บทบาทอื่นๆ, ข้อมูลติดต่อ (อีเมล/ลิงก์ Social Media)
// ฟิลด์รุ่นเก่า (เบอร์โทร/ที่อยู่/วันเกิด/สัญชาติ/ศาสนา/หมู่เลือด/ประวัติการศึกษา/วันเริ่มงาน/เกี่ยวกับฉัน)
// ไม่มีในฟอร์มใหม่แล้ว แต่ยังคงค่าที่เคยกรอกไว้เดิมในชีตไม่ให้หายไป (ไม่เขียนทับด้วยค่าว่าง)
function saveUserProfile(spreadsheetId, username, fullName, position, subjectGroup, affiliation,
                          subjectsTaught, otherRoles, contactInfo, photoBase64, photoMimeType) {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000);
  if (!gotLock) return { success: false, msg: 'ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณารอสักครู่แล้วลองใหม่ครับ' };
  try {
    username = (username || '').toString().trim();
    fullName = (fullName || '').toString().trim();
    position = (position || '').toString().trim();
    subjectGroup = (subjectGroup || '').toString().trim();
    affiliation = (affiliation || '').toString().trim();
    subjectsTaught = (subjectsTaught || '').toString().trim();
    otherRoles = (otherRoles || '').toString().trim();
    contactInfo = (contactInfo || '').toString().trim();

    if (!username) return { success: false, msg: 'ไม่พบชื่อผู้ใช้ที่ระบุ' };
    if (!fullName) return { success: false, msg: 'กรุณากรอกชื่อ-นามสกุล' };

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ensureUserProfileSheet_(ss);
    var data = sh.getDataRange().getValues();

    var rowIndex = -1;
    var existingPhotoUrl = '';
    // ค่าฟิลด์รุ่นเก่าของแถวเดิม (ถ้ามี) - เก็บไว้เขียนกลับที่เดิม ไม่ให้ข้อมูลเก่าหายไปเพราะฟอร์มใหม่ไม่มีช่องเหล่านี้แล้ว
    var legacyPhone = '', legacyAddress = '', legacyBio = '', legacyBirthDate = '',
        legacyNationality = '', legacyReligion = '', legacyBloodType = '', legacyEducation = '', legacyStartWorkDate = '';
    for (var i = 1; i < data.length; i++) {
      if ((data[i][0] || '').toString().trim().toLowerCase() === username.toLowerCase()) {
        rowIndex = i + 1;
        existingPhotoUrl = (data[i][7] || '').toString();
        legacyPhone = data[i][3] || '';
        legacyAddress = data[i][5] || '';
        legacyBio = data[i][6] || '';
        legacyBirthDate = data[i][10] || '';
        legacyNationality = data[i][11] || '';
        legacyReligion = data[i][12] || '';
        legacyBloodType = data[i][13] || '';
        legacyEducation = data[i][14] || '';
        legacyStartWorkDate = data[i][15] || '';
        break;
      }
    }

    var newPhotoUrl = existingPhotoUrl;
    if (photoBase64 && photoMimeType) {
      // อัปโหลดรูปโปรไฟล์ใหม่เข้า Drive (แยกโฟลเดอร์ตามบัญชี เหมือนรูปแบบโลโก้โรงเรียน)
      try {
        var folder = getOrCreateFolder(folderNameForTenant_('ProfilePhotos', spreadsheetId));
        var ext = (photoMimeType.indexOf('png') > -1) ? 'png' : 'jpg';
        var blob = Utilities.newBlob(Utilities.base64Decode(photoBase64), photoMimeType, 'Profile_' + username + '_' + new Date().getTime() + '.' + ext);
        var file = folder.createFile(blob);
        newPhotoUrl = convertToDirectLink(file.getId());
      } catch (eUp) {
        return { success: false, msg: 'อัปโหลดรูปโปรไฟล์ไม่สำเร็จ: ' + eUp.message };
      }
    }

    var now = new Date();
    // ลำดับคอลัมน์ต้องตรงกับ USER_PROFILE_HEADERS_ ด้านบนเป๊ะๆ (คอลัมน์รุ่นเก่าคงค่าเดิมไว้ ไม่เขียนทับด้วยค่าว่าง)
    var rowValues = [
      username, fullName, position, legacyPhone, contactInfo, legacyAddress, legacyBio, newPhotoUrl, now,
      affiliation, legacyBirthDate, legacyNationality, legacyReligion, legacyBloodType, legacyEducation, legacyStartWorkDate,
      subjectGroup, subjectsTaught, otherRoles
    ];

    if (rowIndex !== -1) {
      sh.getRange(rowIndex, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      sh.appendRow(rowValues);
    }

    return {
      success: true,
      msg: 'บันทึกประวัติส่วนตัวสำเร็จ',
      profile: {
        username: username,
        fullName: fullName,
        position: position,
        subjectGroup: subjectGroup,
        affiliation: affiliation,
        subjectsTaught: subjectsTaught,
        otherRoles: otherRoles,
        contactInfo: contactInfo,
        email: contactInfo,
        photoUrl: newPhotoUrl
      }
    };
  } catch (e) {
    return { success: false, msg: 'เกิดข้อผิดพลาดขณะบันทึกประวัติส่วนตัว: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}
