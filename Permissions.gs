// ==============================================================
// ==== ระบบกำหนดสิทธิ์ในระบบ (Permission Matrix) ====
// ==============================================================
// แนวคิด: กำหนด "เมนู/สิทธิ์การเข้าถึง" ที่แต่ละบทบาท (role) มองเห็น/ใช้งานได้ ไว้ที่จุดเดียว (single source of truth)
// ทั้งฝั่ง Backend (กันเรียกฟังก์ชันข้ามสิทธิ์) และฝั่ง Frontend (ซ่อน/แสดงเมนูให้ตรงกับสิทธิ์จริง)
//
// หมายเหตุเรื่องบทบาทเดิมในระบบ (ชีต Admins คอลัมน์ "บทบาท" มีแค่ super/teacher เท่านั้น):
//   - บทบาทเดิม 'super'   ให้ใช้สิทธิ์ระดับ 'admin'   ใน matrix นี้
//   - บทบาทเดิม 'teacher' ให้ใช้สิทธิ์ระดับ 'teacher' ใน matrix นี้ ตรงกันพอดีอยู่แล้ว
//   - 'student' เป็นบทบาทใหม่ที่ยังไม่มีระบบล็อกอินรองรับจริงในโค้ดชุดนี้ (เผื่อไว้สำหรับพอร์ทัลนักเรียนในอนาคต)
//     ฟังก์ชัน normalizeRole_() ด้านล่างช่วยแปลงบทบาทเดิม -> บทบาทใน matrix ให้อัตโนมัติ

var PERMISSION_MATRIX = {
  admin:   ['dashboard', 'manage_users', 'edit_grades', 'view_grades'],
  teacher: ['dashboard', 'edit_grades', 'view_grades'],
  student: ['dashboard', 'view_grades']
};

// รายชื่อเมนูทั้งหมดในระบบ พร้อมป้ายชื่อภาษาไทย ใช้ตอนแสดงผล (เช่น ในหน้าจัดการสิทธิ์/เดโม)
var PERMISSION_MENU_LABELS_ = {
  dashboard:     'แดชบอร์ด',
  manage_users:  'จัดการบัญชีผู้ใช้',
  edit_grades:   'แก้ไขคะแนน/เกรด',
  view_grades:   'ดูคะแนน/เกรด'
};

// แปลงบทบาทเดิมของระบบ (super/teacher จากชีต Admins) ให้เป็นบทบาทที่ใช้ใน PERMISSION_MATRIX
// รับ 'admin'/'teacher'/'student' ตรงๆ ได้เลยเช่นกัน (เผื่ออนาคตเก็บบทบาทแบบใหม่ตรงๆ ในชีต)
function normalizeRole_(role) {
  role = (role || '').toString().trim().toLowerCase();
  if (role === 'super') return 'admin';
  if (PERMISSION_MATRIX[role]) return role;
  return 'teacher'; // ค่าเริ่มต้นปลอดภัยสุด ถ้าเจอบทบาทที่ไม่รู้จัก ให้สิทธิ์แคบสุดเท่าที่ยังใช้งานได้
}

// ตรวจสอบว่าบทบาทที่ระบุ มีสิทธิ์เข้าถึงเมนู/การกระทำ (menuKey) นี้หรือไม่ -> คืนค่า true/false ตรงๆ
// ใช้เรียกจากภายในฟังก์ชัน backend อื่นๆ เพื่อกันสิทธิ์ก่อนทำงานจริง เช่น:
//   if (!hasPermission_(requestorRole, 'manage_users')) return { success:false, msg:'ไม่มีสิทธิ์เข้าถึง' };
function hasPermission_(role, menuKey) {
  var normalized = normalizeRole_(role);
  var allowed = PERMISSION_MATRIX[normalized] || [];
  return allowed.indexOf(menuKey) > -1;
}

// คืนรายการเมนูทั้งหมดที่บทบาทนี้เข้าถึงได้ (array ของ menuKey) - ใช้ฝั่งหน้าเว็บตอนสร้างเมนูตาม role หลัง login
function getAllowedMenus(role) {
  var normalized = normalizeRole_(role);
  return (PERMISSION_MATRIX[normalized] || []).slice();
}

// เวอร์ชันสำหรับเรียกจากหน้าเว็บ (google.script.run) - ห่อผลลัพธ์เป็น success/data ตามรูปแบบฟังก์ชันอื่นๆ ในระบบ
// คืนทั้งรายการเมนูที่อนุญาต และตาราง allowed:true/false ของทุกเมนูในระบบ (สะดวกต่อการ render checklist/เดโม)
function checkPermission(role, menuKey) {
  var normalized = normalizeRole_(role);
  var allowedList = getAllowedMenus(role);

  var fullMatrix = {};
  Object.keys(PERMISSION_MENU_LABELS_).forEach(function (key) {
    fullMatrix[key] = allowedList.indexOf(key) > -1;
  });

  return {
    success: true,
    role: normalized,
    menu: menuKey || null,
    allowed: menuKey ? (allowedList.indexOf(menuKey) > -1) : null,
    allowedMenus: allowedList,
    matrix: fullMatrix
  };
}
