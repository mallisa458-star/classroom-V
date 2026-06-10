/**
 * ╔══════════════════════════════════════════════════════╗
 * ║   ClassRoom v2 — Google Apps Script                  ║
 * ╠══════════════════════════════════════════════════════╣
 * ║  วิธีติดตั้ง:                                         ║
 * ║  1. script.google.com → New project                  ║
 * ║  2. วางโค้ดนี้ทั้งหมด (แทนที่โค้ดเดิม)               ║
 * ║  3. แก้ SPREADSHEET_ID ด้านล่าง                      ║
 * ║  4. Deploy → New deployment → Web app                ║
 * ║     • Execute as : Me                                ║
 * ║     • Who has access : Anyone  ← สำคัญมาก!          ║
 * ║  5. Copy URL → วางใน ClassRoom app                   ║
 * ║                                                      ║
 * ║  ⚠️  ทุกครั้งที่แก้โค้ด → Deploy ใหม่ (New)         ║
 * ║      ห้าม Deploy existing deployment                 ║
 * ╚══════════════════════════════════════════════════════╝
 *
 * Sheet ที่สร้างอัตโนมัติ (ภาษาไทยทั้งหมด):
 *   ผู้ใช้ · วิชา · ใบงาน · ประกาศ
 *   เช็คชื่อ · คะแนนงาน · คะแนนสอบ · ตั้งค่า
 */

// ══════════════════════════════
//  ตั้งค่า: ใส่ ID ของ Google Sheet
// ══════════════════════════════
var SPREADSHEET_ID = '1wFJa_r6jM3eCxm4TEaE7xcQTEaKcvmhVMritfTzFlRE'; // ← แก้ตรงนี้

var SH = {
  USERS        : 'ผู้ใช้',
  SUBJECTS     : 'วิชา',
  ASSIGNMENTS  : 'ใบงาน',
  ANNOUNCEMENTS: 'ประกาศ',
  ATTENDANCE   : 'เช็คชื่อ',
  SUBMISSIONS  : 'คะแนนงาน',
  EXAM         : 'คะแนนสอบ',
  CONFIG       : 'ตั้งค่า',
};

// ══════════════════════════════
//  doGet — JSONP pull_all
//  ?action=pull_all&callback=_cb_xxx
// ══════════════════════════════
function doGet(e) {
  var p  = e.parameter || {};
  var cb = p.callback  || '';
  var result;
  try {
    if ((p.action || 'pull_all') === 'pull_all') {
      initSheets();
      result = { ok: true, data: pullAll() };
    } else {
      result = { ok: false, error: 'Unknown GET action' };
    }
  } catch(err) {
    result = { ok: false, error: err.message };
  }

  var json = JSON.stringify(result);
  // JSONP mode — ใช้ JAVASCRIPT mime เพื่อส่ง callback()
  if (cb) {
    return ContentService
      .createTextOutput(cb + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  // JSON ธรรมดา (ทดสอบใน browser)
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

// ══════════════════════════════
//  doPost — รับ JSON body (text/plain)
//  fetch no-cors + Content-Type: text/plain
//  → simple request ไม่มี preflight → ส่งถึง server เสมอ
// ══════════════════════════════
function doPost(e) {
  var result;
  try {
    var raw     = e.postData ? e.postData.contents : '{}';
    var payload = JSON.parse(raw);
    result = { ok: true, result: handleAction(payload) };
  } catch(err) {
    result = { ok: false, error: err.message };
  }
  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// ══════════════════════════════
//  Router
// ══════════════════════════════
function handleAction(p) {
  switch (p.action) {
    case 'save_user'          : return saveUser(p);
    case 'delete_user'        : return delById(SH.USERS, p.id);
    case 'save_subject'       : return saveSubject(p);
    case 'delete_subject'     : return delById(SH.SUBJECTS, p.id);
    case 'save_assignment'    : return saveAssignment(p);
    case 'delete_assignment'  : return delById(SH.ASSIGNMENTS, p.id);
    case 'save_announcement'  : return saveAnnouncement(p);
    case 'delete_announcement': return delById(SH.ANNOUNCEMENTS, p.id);
    case 'save_attendance'    : return saveAttendance(p);
    case 'save_submission'    : return saveSubmission(p);
    case 'save_score'         : return saveScore(p);
    case 'save_exam_score'    : return saveExamScore(p);
    case 'save_exam_config'   : return saveExamConfig(p.config);
    default: throw new Error('ไม่รู้จัก action: ' + p.action);
  }
}

// ══════════════════════════════
//  PULL ALL
// ══════════════════════════════
function pullAll() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  return {
    users         : readUsers(ss),
    subjects      : readSubjects(ss),
    assignments   : readAssignments(ss),
    announcements : readAnnouncements(ss),
    attendance    : readAttendance(ss),
    student_data  : readStudentData(ss),
    exam_config   : readExamConfig(ss),
  };
}

// ══════════════════════════════
//  INIT SHEETS
// ══════════════════════════════
function initSheets() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  mkSheet(ss, SH.USERS,        ['id','บทบาท','อีเมล','รหัสผ่าน','ชื่อ','นามสกุล','เลขที่นักเรียน','ชั้นประถม','ห้อง','ชื่อเล่น']);
  mkSheet(ss, SH.SUBJECTS,     ['id','ชื่อวิชา','อีโมจิ','สี']);
  mkSheet(ss, SH.ASSIGNMENTS,  ['id','ชื่อใบงาน','รหัสวิชา','รายละเอียด','กำหนดส่ง','คะแนนเต็ม','วันที่สร้าง']);
  mkSheet(ss, SH.ANNOUNCEMENTS,['id','หัวข้อ','เนื้อหา','อีโมจิ','วันที่']);
  mkSheet(ss, SH.ATTENDANCE,   ['วันที่','รหัสนักเรียน','ชื่อนักเรียน','สถานะ','หมายเหตุ']);
  mkSheet(ss, SH.SUBMISSIONS,  ['sub_id','รหัสนักเรียน','ชื่อนักเรียน','รหัสใบงาน','ชื่อใบงาน','ชื่อไฟล์','ขนาดไฟล์(byte)','หมายเหตุ','วันเวลาที่ส่ง','สถานะ','คะแนน','ความคิดเห็นครู']);
  mkSheet(ss, SH.EXAM,         ['รหัสนักเรียน','ชื่อนักเรียน','รหัสวิชา','ชื่อวิชา','คะแนนเก็บ(อัตโนมัติ)','คะแนนกลางภาค','คะแนนปลายภาค','คะแนนรวม','วันที่บันทึก']);
  mkSheet(ss, SH.CONFIG,       ['รายการ','ค่า','คำอธิบาย']);
}

function mkSheet(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    var rng = sh.getRange(1, 1, 1, headers.length);
    rng.setValues([headers]);
    rng.setBackground('#4f46e5').setFontColor('#ffffff')
       .setFontWeight('bold').setFontSize(10);
    sh.setFrozenRows(1);
    sh.setColumnWidths(1, headers.length, 110);
  }
  return sh;
}

// ══════════════════════════════
//  READ FUNCTIONS
// ══════════════════════════════
function readUsers(ss) {
  return getRows(ss, SH.USERS).map(function(r) {
    return {
      id: toInt(r[0]), role: str(r[1]) || 'student',
      email: str(r[2]), password: str(r[3]) || '1234',
      first_name: str(r[4]), last_name: str(r[5]),
      student_no: str(r[6]), grade_level: toInt(r[7]),
      room: str(r[8]), nickname: str(r[9]),
    };
  }).filter(function(u) { return u.id && u.email; });
}

function readSubjects(ss) {
  return getRows(ss, SH.SUBJECTS).map(function(r) {
    return { id: toInt(r[0]), name: str(r[1]), emoji: str(r[2]) || '📖', color: str(r[3]) || '#6366f1' };
  }).filter(function(x) { return x.id; });
}

function readAssignments(ss) {
  return getRows(ss, SH.ASSIGNMENTS).map(function(r) {
    return {
      id: toInt(r[0]), title: str(r[1]), subject_id: toInt(r[2]),
      description: str(r[3]), due_date: toDate(r[4]),
      max_score: toFloat(r[5]) || 10, created_at: toDate(r[6]),
    };
  }).filter(function(x) { return x.id; });
}

function readAnnouncements(ss) {
  return getRows(ss, SH.ANNOUNCEMENTS).map(function(r) {
    return { id: toInt(r[0]), title: str(r[1]), body: str(r[2]), emoji: str(r[3]) || '📢', created_at: toDate(r[4]) };
  }).filter(function(x) { return x.id; });
}

function readAttendance(ss) {
  var out = {};
  getRows(ss, SH.ATTENDANCE).forEach(function(r) {
    var date = toDate(r[0]), uid = toInt(r[1]);
    if (!date || !uid) return;
    if (!out[date]) out[date] = [];
    out[date].push({ user_id: uid, status: str(r[3]) || 'absent', note: str(r[4]) });
  });
  return out;
}

function readStudentData(ss) {
  var out = {};

  // submissions
  getRows(ss, SH.SUBMISSIONS).forEach(function(r) {
    var sub_id = str(r[0]), uid = toInt(r[1]), aid = toInt(r[3]);
    if (!sub_id || !uid) return;
    if (!out[uid]) out[uid] = { submissions: [], exam: {} };
    var rawScore = r[10];
    var score = (rawScore !== '' && rawScore !== null && rawScore !== undefined)
                ? toFloat(rawScore) : null;
    var idx = -1;
    for (var i = 0; i < out[uid].submissions.length; i++) {
      if (out[uid].submissions[i].sub_id === sub_id) { idx = i; break; }
    }
    var obj = {
      sub_id: sub_id, assignment_id: aid,
      file_name: str(r[5]), file_size: toInt(r[6]),
      note: str(r[7]), submitted_at: str(r[8]),
      status: str(r[9]) || 'submitted',
      score: score, comment: str(r[11]),
    };
    if (idx >= 0) out[uid].submissions[idx] = obj;
    else          out[uid].submissions.push(obj);
  });

  // exam scores
  getRows(ss, SH.EXAM).forEach(function(r) {
    var uid = toInt(r[0]), sid = toInt(r[2]);
    if (!uid || !sid) return;
    if (!out[uid]) out[uid] = { submissions: [], exam: {} };
    function toN(v) { return (v !== '' && v !== null && v !== undefined) ? toFloat(v) : null; }
    out[uid].exam[sid] = { keep: toN(r[4]), mid: toN(r[5]), final: toN(r[6]) };
  });

  return out;
}

function readExamConfig(ss) {
  var cfg = { keepMax: 40, midMax: 30, finalMax: 30, totalMax: 100 };
  getRows(ss, SH.CONFIG).forEach(function(r) {
    var k = str(r[0]), v = toFloat(r[1]);
    if (k && v) cfg[k] = v;
  });
  return cfg;
}

// ══════════════════════════════
//  WRITE FUNCTIONS
// ══════════════════════════════
function saveUser(u) {
  upsert(SH.USERS, toInt(u.id), [
    toInt(u.id), u.role, u.email, u.password,
    u.first_name, u.last_name,
    str(u.student_no), u.grade_level || '', str(u.room), str(u.nickname),
  ]);
}

function saveSubject(s) {
  upsert(SH.SUBJECTS, toInt(s.id), [toInt(s.id), s.name, s.emoji, s.color]);
}

function saveAssignment(a) {
  upsert(SH.ASSIGNMENTS, toInt(a.id), [
    toInt(a.id), a.title, toInt(a.subject_id), str(a.description),
    str(a.due_date), toFloat(a.max_score) || 10, str(a.created_at),
  ]);
}

function saveAnnouncement(a) {
  upsert(SH.ANNOUNCEMENTS, toInt(a.id), [
    toInt(a.id), a.title, a.body, a.emoji || '📢', str(a.created_at),
  ]);
}

function saveAttendance(p) {
  var date    = p.date;
  var records = p.records || [];
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = getOrMake(ss, SH.ATTENDANCE);

  // ลบแถวของวันนี้ก่อน (จากล่างขึ้น)
  var data = sh.getDataRange().getValues();
  for (var i = data.length - 1; i >= 1; i--) {
    if (toDate(data[i][0]) === date) sh.deleteRow(i + 1);
  }

  // เพิ่มแถวใหม่
  var users = readUsers(ss);
  records.forEach(function(r) {
    var user = null;
    for (var i = 0; i < users.length; i++) {
      if (users[i].id == r.user_id) { user = users[i]; break; }
    }
    var name = user ? (user.first_name + ' ' + user.last_name) : '';
    sh.appendRow([date, r.user_id, name, r.status, r.note || '']);
  });
}

function saveSubmission(s) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = getOrMake(ss, SH.SUBMISSIONS);
  var aTitle = getAssignTitle(ss, s.assignment_id);
  var row = [
    s.sub_id, s.user_id, s.user_first_name || '',
    s.assignment_id, aTitle,
    s.file_name || '', s.file_size || 0,
    s.note || '', s.submitted_at || '',
    s.status || 'submitted',
    (s.score !== null && s.score !== undefined) ? s.score : '',
    s.comment || '',
  ];
  var data = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < data.length; i++) {
    if (str(data[i][0]) === str(s.sub_id)) {
      sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
      return;
    }
  }
  sh.appendRow(row);
}

function saveScore(s) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = getOrMake(ss, SH.SUBMISSIONS);
  var data = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < data.length; i++) {
    if (str(data[i][0]) === str(s.sub_id)) {
      sh.getRange(i + 2, 10).setValue('ตรวจแล้ว');
      sh.getRange(i + 2, 11).setValue(s.score);
      sh.getRange(i + 2, 12).setValue(s.comment || '');
      return;
    }
  }
}

function saveExamScore(s) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = getOrMake(ss, SH.EXAM);
  var subjName = getSubjName(ss, s.subject_id);
  var total = (toFloat(s.keep) || 0) + (toFloat(s.mid) || 0) + (toFloat(s.final) || 0);
  var today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  var row = [
    s.user_id, s.user_first_name || '',
    s.subject_id, subjName,
    s.keep  != null ? s.keep  : '',
    s.mid   != null ? s.mid   : '',
    s.final != null ? s.final : '',
    total, today,
  ];
  var data = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  for (var i = 0; i < data.length; i++) {
    if (toInt(data[i][0]) === toInt(s.user_id) && toInt(data[i][2]) === toInt(s.subject_id)) {
      sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
      return;
    }
  }
  sh.appendRow(row);
}

function saveExamConfig(cfg) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = getOrMake(ss, SH.CONFIG);
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, 3).clearContent();
  sh.appendRow(['keepMax',  cfg.keepMax,  'คะแนนเก็บ (คำนวณอัตโนมัติจากใบงาน)']);
  sh.appendRow(['midMax',   cfg.midMax,   'คะแนนกลางภาค']);
  sh.appendRow(['finalMax', cfg.finalMax, 'คะแนนปลายภาค']);
  sh.appendRow(['totalMax', cfg.totalMax, 'คะแนนรวมเต็ม']);
}

// ══════════════════════════════
//  HELPERS
// ══════════════════════════════
function getRows(ss, shName) {
  var sh = ss.getSheetByName(shName);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
}

function getOrMake(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) { initSheets(); sh = ss.getSheetByName(name); }
  return sh;
}

// upsert ด้วย id ที่ column A
function upsert(shName, id, row) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = getOrMake(ss, shName);
  var last = sh.getLastRow();
  if (last >= 2) {
    var col1 = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < col1.length; i++) {
      if (toInt(col1[i][0]) === id) {
        sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
        return;
      }
    }
  }
  sh.appendRow(row);
}

// ลบแถวด้วย id ที่ column A
function delById(shName, id) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ss.getSheetByName(shName);
  if (!sh || sh.getLastRow() < 2) return;
  var col1 = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = col1.length - 1; i >= 0; i--) {
    if (toInt(col1[i][0]) === toInt(id)) { sh.deleteRow(i + 2); break; }
  }
}

function getAssignTitle(ss, aid) {
  var sh = ss.getSheetByName(SH.ASSIGNMENTS);
  if (!sh || sh.getLastRow() < 2) return '';
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (toInt(rows[i][0]) === toInt(aid)) return str(rows[i][1]);
  }
  return '';
}

function getSubjName(ss, sid) {
  var sh = ss.getSheetByName(SH.SUBJECTS);
  if (!sh || sh.getLastRow() < 2) return '';
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (toInt(rows[i][0]) === toInt(sid)) return str(rows[i][1]);
  }
  return '';
}

// ── Type converters ──
function toInt(v)   { var n = parseInt(v);   return isNaN(n) ? 0 : n; }
function toFloat(v) { var n = parseFloat(v); return isNaN(n) ? 0 : n; }
function str(v)     { return (v === null || v === undefined) ? '' : String(v).trim(); }
function toDate(v) {
  if (!v) return '';
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Bangkok', 'yyyy-MM-dd');
  return str(v);
}
