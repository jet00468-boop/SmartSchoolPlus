// ==============================================================
// ==== ระบบแสดงผลกราฟ/แผนภูมิ (Visual Analytics) ====
// ==============================================================
// แนวคิด: ฟังก์ชันด้านล่างนี้เป็น "ฟังก์ชันอ่านข้อมูลอย่างเดียว" (read-only) ไม่มีการเขียน/แก้ไขชีตใดๆ
// ใช้สำหรับส่งข้อมูลไปวาดกราฟด้วย Chart.js ฝั่งหน้าเว็บเท่านั้น จึงไม่ต้องใช้ LockService

// ดึงข้อมูล "แนวโน้มดาวความดีรายเดือน" และ "ยอดเงินออมสะสมรายเดือน" ย้อนหลัง monthsBack เดือน (ค่าเริ่มต้น 6 เดือน)
// ใช้ชีต Logs เป็นแหล่งข้อมูลหลัก (คอลัมน์ A=วันเวลา, C=รายละเอียด, D=จำนวน) เหมือนกับที่ใช้คำนวณยอดเงินออมของแต่ละคนอยู่แล้ว
// คืนค่าเป็น labels (ชื่อเดือน พ.ศ. แบบย่อ) พร้อมชุดข้อมูล starsByMonth (ผลรวมดาวของเดือนนั้นๆ)
// และ savingsCumulative (ยอดเงินออมสุทธิสะสมทั้งระบบ ณ สิ้นเดือนนั้นๆ นับรวมยอดยกมาก่อนหน้าช่วงที่แสดงด้วย)
function getMonthlyTrendData(spreadsheetId, monthsBack) {
  try {
    monthsBack = Number(monthsBack) || 6;
    if (monthsBack < 1) monthsBack = 6;
    if (monthsBack > 24) monthsBack = 24;

    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var logSheet = ss.getSheetByName('Logs');
    var monthNamesShort = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];

    var now = new Date();
    // จุดเริ่มต้นของ "เดือนแรก" ในช่วงที่จะแสดงบนกราฟ (นับถอยหลังจากเดือนปัจจุบัน)
    var rangeStart = new Date(now.getFullYear(), now.getMonth() - (monthsBack - 1), 1);

    var buckets = [];
    var bucketMap = {};
    for (var i = 0; i < monthsBack; i++) {
      var d = new Date(rangeStart.getFullYear(), rangeStart.getMonth() + i, 1);
      var key = d.getFullYear() + '-' + d.getMonth();
      var beYear2Digit = ((d.getFullYear() + 543) % 100).toString();
      if (beYear2Digit.length < 2) beYear2Digit = '0' + beYear2Digit;
      var bucket = { key: key, label: monthNamesShort[d.getMonth()] + ' ' + beYear2Digit, stars: 0, savingsNet: 0, savingsCumulative: 0 };
      buckets.push(bucket);
      bucketMap[key] = bucket;
    }

    var priorSavings = 0; // ยอดเงินออมสุทธิสะสมทั้งหมด "ก่อน" เดือนแรกของช่วงที่แสดง (ยอดยกมา)

    if (logSheet && logSheet.getLastRow() > 1) {
      var data = logSheet.getDataRange().getValues();
      for (var r = 1; r < data.length; r++) {
        var ts = data[r][0];
        if (!(ts instanceof Date) || isNaN(ts.getTime())) continue;
        var actionDetail = (data[r][2] || '').toString();
        var amount = Number(data[r][3]) || 0;
        var isSaving = actionDetail.indexOf('เงินออม') > -1 || actionDetail.indexOf('ฝากเงิน') > -1 || actionDetail.indexOf('ถอนเงิน') > -1;
        var isStar = actionDetail.indexOf('[ความดี]') > -1;

        if (ts < rangeStart) {
          if (isSaving) priorSavings += amount;
          continue;
        }
        var key2 = ts.getFullYear() + '-' + ts.getMonth();
        var bucket2 = bucketMap[key2];
        if (!bucket2) continue; // เผื่อกรณีวันที่ในอนาคต/นอกช่วงที่ขอ
        if (isStar) bucket2.stars += amount;
        if (isSaving) bucket2.savingsNet += amount;
      }
    }

    var running = priorSavings;
    buckets.forEach(function (b) {
      running += b.savingsNet;
      b.savingsCumulative = running;
    });

    return {
      success: true,
      labels: buckets.map(function (b) { return b.label; }),
      starsByMonth: buckets.map(function (b) { return b.stars; }),
      savingsCumulative: buckets.map(function (b) { return b.savingsCumulative; })
    };
  } catch (e) {
    return { success: false, msg: 'เกิดข้อผิดพลาดขณะโหลดข้อมูลกราฟแนวโน้ม: ' + e.message };
  }
}

// ดึงข้อมูล "ค่าดัชนีมวลกาย (BMI) ล่าสุด" ของนักเรียนทุกคนที่เคยมีการบันทึกน้ำหนัก-ส่วนสูงไว้ในชีต GrowthRecords
// ใช้ค่าจากเดือน/ปีล่าสุดที่บันทึกไว้ของนักเรียนแต่ละคน (คนละ 1 ค่าต่อคน) สำหรับวาดกราฟแท่ง/กราฟกระจายเปรียบเทียบทั้งห้อง
function getStudentsBmiOverview(spreadsheetId) {
  try {
    var ss = resolveTenantSpreadsheet_(spreadsheetId);
    var sh = ss.getSheetByName('GrowthRecords');
    var list = [];

    if (sh && sh.getLastRow() > 1) {
      var data = sh.getDataRange().getValues();
      var latestMap = {};
      for (var i = 1; i < data.length; i++) {
        var name = (data[i][2] || '').toString().trim();
        if (!name) continue;
        var month = Number(data[i][3]) || 0;
        var year = Number(data[i][4]) || 0;
        var weight = Number(data[i][5]) || 0;
        var height = Number(data[i][6]) || 0;
        var existing = latestMap[name];
        if (!existing || year > existing.year || (year === existing.year && month > existing.month)) {
          latestMap[name] = { month: month, year: year, weight: weight, height: height };
        }
      }
      for (var nm in latestMap) {
        var rec = latestMap[nm];
        var bmi = 0;
        if (rec.weight > 0 && rec.height > 0) {
          var h = rec.height / 100;
          bmi = Math.round((rec.weight / (h * h)) * 10) / 10;
        }
        list.push({ studentName: nm, weight: rec.weight, height: rec.height, bmi: bmi, month: rec.month, year: rec.year });
      }
    }

    list.sort(function (a, b) { return b.bmi - a.bmi; });
    return { success: true, data: list };
  } catch (e) {
    return { success: false, msg: 'เกิดข้อผิดพลาดขณะโหลดข้อมูลกราฟ BMI: ' + e.message };
  }
}
