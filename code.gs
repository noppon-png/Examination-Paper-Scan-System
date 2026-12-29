function doGet(e) {
  // รองรับการดึงรายชื่อจากภายนอก (เช่น GitHub Pages) ผ่าน ?action=roster
  if (e && e.parameter && e.parameter.action === 'roster') {
    return ContentService
      .createTextOutput(JSON.stringify(getStudentRoster()))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.action === 'keys') {
    return ContentService
      .createTextOutput(JSON.stringify({ success: true, subjectKeys: getSubjectAnswerKeys_() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.action === 'scores') {
    return ContentService
      .createTextOutput(JSON.stringify(getExamScores()))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('ระบบตรวจข้อสอบกลาง โรงเรียนจอมทอง')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * รองรับการส่งคะแนนจากหน้าเว็บภายนอก (เช่น GitHub Pages)
 * ใช้ Content-Type: text/plain;charset=utf-8 จากฝั่งหน้าเว็บเพื่อเลี่ยง CORS preflight
 */
function doPost(e) {
  var res;
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var payload = JSON.parse(raw);
    if (payload.action === 'roster') {
      res = getStudentRoster();
    } else if (payload.action === 'saveKey') {
      res = saveSubjectAnswerKey(payload);
    } else if (payload.action === 'saveAllKeys') {
      res = saveAllSubjectAnswerKeys(payload.keys || []);
    } else {
      var recs = Array.isArray(payload) ? payload : (payload.records || []);
      res = saveBatchScores(recs);
    }
  } catch (err) {
    res = { success: false, message: 'อ่านข้อมูลไม่สำเร็จ: ' + err.toString() };
  }
  return ContentService
    .createTextOutput(JSON.stringify(res))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * ค้นหาชีตรายชื่อนักเรียนทั้งหมด (รองรับทั้ง "รายชื่อนักเรียน" รวมทุกชั้น และ "รายชื่อนักเรียน_ม1" ถึง "รายชื่อนักเรียน_ม6")
 */
function getRosterSheets_(ss) {
  var sheets = ss.getSheets();
  var matched = [];
  for (var i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName();
    if (name === 'รายชื่อนักเรียน' || /^รายชื่อนักเรียน_ม[1-6]$/.test(name)) {
      matched.push(sheets[i]);
    }
  }
  return matched;
}

/**
 * ดึงรายชื่อนักเรียนทั้งหมด (ม.1–ม.6) ส่งไปให้หน้าเว็บ
 * โครงสร้างคอลัมน์ในแต่ละชีต: [ห้อง, เลขที่, รหัสนักเรียน, ชื่อ-นามสกุล]
 */
function getStudentRoster() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var rosterSheets = getRosterSheets_(ss);
  if (rosterSheets.length === 0) {
    return {
      success: false,
      roster: [],
      subjectKeys: getSubjectAnswerKeys_(),
      message: 'ไม่พบชีตรายชื่อนักเรียน (กรุณาตั้งชื่อชีตเป็น "รายชื่อนักเรียน" หรือ "รายชื่อนักเรียน_ม1"–"รายชื่อนักเรียน_ม6")'
    };
  }

  var roster = [];
  for (var s = 0; s < rosterSheets.length; s++) {
    var data = rosterSheets[s].getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      var room = String(data[i][0] || '').trim();
      var noRaw = String(data[i][1] || '').trim();
      var no = (noRaw !== '' && !isNaN(Number(noRaw))) ? String(Number(noRaw)) : noRaw;
      var stuId = String(data[i][2] || '').trim();
      var name = String(data[i][3] || '').trim();
      if (room && name) {
        roster.push({ room: room, no: no, stuId: stuId, name: name });
      }
    }
  }
  return { success: true, roster: roster, subjectKeys: getSubjectAnswerKeys_() };
}

/**
 * รับข้อมูลคะแนนเป็นชุด (Batch) แล้วบันทึกลง Google Sheets อัตโนมัติ (Smart Upsert)
 * รองรับ ม.1–ม.6, หลายรายวิชา, ข้อสอบปรนัยสูงสุด 60 ข้อ
 */
function saveBatchScores(records) {
  if (!records || records.length === 0) {
    return { success: false, message: 'ไม่มีข้อมูลสำหรับบันทึก' };
  }

  var MAX_Q = 60;
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = 'ผลสอบ_ตรวจข้อสอบกลาง';
    var sheet = ss.getSheetByName(sheetName);

    var headers = [
      'วัน-เวลาที่ส่ง', 'วิชา/ชุดข้อสอบ', 'ห้อง', 'เลขที่', 'รหัสนักเรียน', 'ชื่อ-นามสกุล',
      'คะแนนดิบ', 'คะแนนสุทธิ'
    ];
    for (var qh = 1; qh <= MAX_Q; qh++) {
      headers.push('ข้อ ' + qh);
    }
    headers.push('หมายเหตุ');

    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight('bold')
        .setBackground('#1e293b')
        .setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    } else if (sheet.getLastColumn() < headers.length) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight('bold')
        .setBackground('#1e293b')
        .setFontColor('#ffffff');
    }

    // สร้าง Map รายชื่อนักเรียนจากทุกชีตรายชื่อ (ม.1–ม.6)
    var rosterSheets = getRosterSheets_(ss);
    var rosterByRoomNo = {};
    var rosterById = {};
    for (var s = 0; s < rosterSheets.length; s++) {
      var rData = rosterSheets[s].getDataRange().getValues();
      for (var j = 1; j < rData.length; j++) {
        var rRoom = String(rData[j][0] || '').trim();
        var rNoRaw = String(rData[j][1] || '').trim();
        var rId = String(rData[j][2] || '').trim();
        var rName = String(rData[j][3] || '').trim();
        if (rRoom && rNoRaw !== '' && !isNaN(Number(rNoRaw))) {
          rosterByRoomNo[rRoom + '|' + Number(rNoRaw)] = {
            room: rRoom, no: Number(rNoRaw), stuId: rId, name: rName
          };
        }
        if (rId && rId !== '-') {
          rosterById[rId] = {
            room: rRoom,
            no: (rNoRaw !== '' && !isNaN(Number(rNoRaw))) ? Number(rNoRaw) : rNoRaw,
            stuId: rId,
            name: rName
          };
        }
      }
    }

    // สร้าง Map แถวเดิมในชีตผลสอบ แยกตาม วิชา + (stuId หรือ room|no) เพื่อไม่ให้ต่างวิชามาทับกัน
    var existingData = sheet.getDataRange().getValues();
    var existingRowMap = {};
    for (var e = 1; e < existingData.length; e++) {
      var eSubj = String(existingData[e][1] || '').trim();
      var eRoom = String(existingData[e][2] || '').trim();
      var eNoRaw = String(existingData[e][3] || '').trim();
      var eId = String(existingData[e][4] || '').trim();
      if (eId && eId !== '-') {
        existingRowMap[eSubj + '|ID:' + eId] = e + 1;
      }
      if (eRoom && eRoom !== '-' && eNoRaw !== '' && !isNaN(Number(eNoRaw))) {
        existingRowMap[eSubj + '|RN:' + eRoom + '|' + Number(eNoRaw)] = e + 1;
      }
    }

    var now = Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy HH:mm:ss');
    var rowsToAppend = [];
    var appendedKeys = {};
    var extraStudents = [];
    var updatedCount = 0;
    var noteColIdx = 8 + MAX_Q; // 0-based index = 68

    for (var i = 0; i < records.length; i++) {
      var r = records[i];
      var subject = String(r.subject || 'ไม่ระบุวิชา').trim();
      var room = String(r.room || '').trim();
      var noRaw = String(r.no || '').trim();
      var noNum = (noRaw !== '' && noRaw !== '-' && !isNaN(Number(noRaw))) ? Number(noRaw) : null;
      var stuId = String(r.stuId || '').trim();
      var name = String(r.name || '').trim();
      var isExtra = Boolean(r.isExtra);

      if (stuId && stuId !== '-' && rosterById[stuId] && (!name || name === '-')) {
        var mId = rosterById[stuId];
        room = room || mId.room;
        if (noNum === null && !isNaN(Number(mId.no))) noNum = Number(mId.no);
        name = mId.name;
        isExtra = false;
      }
      var rnKey = (room && noNum !== null) ? (room + '|' + noNum) : null;
      if (rnKey && rosterByRoomNo[rnKey] && (!name || name === '-')) {
        var mRn = rosterByRoomNo[rnKey];
        name = mRn.name;
        if (!stuId || stuId === '-') stuId = mRn.stuId;
        isExtra = false;
      }

      var noOut = (noNum !== null) ? noNum : (noRaw || '-');
      var upsertKey = (stuId && stuId !== '-')
        ? (subject + '|ID:' + stuId)
        : (rnKey ? (subject + '|RN:' + rnKey) : null);

      var ans = r.answers || [];
      var rawScore = Number(r.score) || 0;
      var scaledScore = (r.scaledScore !== undefined && r.scaledScore !== null && r.scaledScore !== '')
        ? Number(r.scaledScore)
        : rawScore;
      var styleLbl = r.choiceStyle ? (' • ' + r.choiceStyle) : '';
      var totalQLbl = r.totalQ ? (' (' + r.totalQ + ' ข้อ' + styleLbl + ')') : (r.choiceStyle ? (' (' + r.choiceStyle + ')') : '');
      var note = (isExtra ? 'ชื่อตกหล่น/เพิ่มเอง' : 'อัตโนมัติ') + totalQLbl;

      var row = [
        now,
        subject,
        room || '-',
        noOut,
        stuId || '-',
        name || '-',
        rawScore,
        scaledScore
      ];
      for (var q = 0; q < MAX_Q; q++) {
        row.push(ans[q] || '-');
      }
      row.push(note);

      var existingRow = null;
      if (stuId && stuId !== '-' && existingRowMap[subject + '|ID:' + stuId]) {
        existingRow = existingRowMap[subject + '|ID:' + stuId];
      } else if (rnKey && existingRowMap[subject + '|RN:' + rnKey]) {
        existingRow = existingRowMap[subject + '|RN:' + rnKey];
      }

      if (existingRow) {
        row[noteColIdx] = (isExtra ? 'ชื่อตกหล่น/อัปเดต' : 'อัปเดตล่าสุด (สแกนซ้ำ)') + totalQLbl;
        sheet.getRange(existingRow, 1, 1, row.length).setValues([row]);
        updatedCount++;
      } else if (upsertKey && appendedKeys[upsertKey] !== undefined) {
        row[noteColIdx] = (isExtra ? 'ชื่อตกหล่น/อัปเดต' : 'อัปเดตล่าสุด (สแกนซ้ำ)') + totalQLbl;
        rowsToAppend[appendedKeys[upsertKey]] = row;
      } else {
        if (upsertKey) appendedKeys[upsertKey] = rowsToAppend.length;
        rowsToAppend.push(row);
      }

      if (isExtra && name && name !== '-' && (!rnKey || !rosterByRoomNo[rnKey]) && (!stuId || !rosterById[stuId])) {
        extraStudents.push([room || '-', noOut, stuId || '-', name]);
        if (rnKey) rosterByRoomNo[rnKey] = { room: room, no: noOut, stuId: stuId, name: name };
        if (stuId && stuId !== '-') rosterById[stuId] = { room: room, no: noOut, stuId: stuId, name: name };
      }
    }

    if (rowsToAppend.length > 0) {
      var lastRow = sheet.getLastRow();
      sheet.getRange(lastRow + 1, 1, rowsToAppend.length, rowsToAppend[0].length)
        .setValues(rowsToAppend);
    }

    if (extraStudents.length > 0 && rosterSheets.length > 0) {
      var targetRoster = rosterSheets[0];
      targetRoster.getRange(targetRoster.getLastRow() + 1, 1, extraStudents.length, 4)
        .setValues(extraStudents);
    }

    return {
      success: true,
      inserted: rowsToAppend.length,
      updated: updatedCount,
      message: 'บันทึกสำเร็จ (เพิ่มใหม่ ' + rowsToAppend.length + ' คน, อัปเดตข้อมูลเดิม ' + updatedCount + ' คน)'
    };

  } catch (err) {
    return { success: false, message: 'เกิดข้อผิดพลาด: ' + err.toString() };
  } finally {
    lock.releaseLock();
  }
}
/**
 * อ่านเฉลยทั้งหมดที่ผูกไว้ตามรหัสวิชาจากชีต "เฉลย_ตามรหัสวิชา"
 */
function getSubjectAnswerKeys_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('เฉลย_ตามรหัสวิชา');
  var map = {};
  if (!sheet || sheet.getLastRow() < 2) return map;

  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var norm = String(data[i][0] || '').trim().toUpperCase();
    var subj = String(data[i][1] || '').trim();
    if (!norm) continue;
    var keyArr = [];
    try {
      keyArr = JSON.parse(String(data[i][6] || '[]'));
    } catch (e) {
      keyArr = [];
    }
    map[norm] = {
      subject: subj || norm,
      activeQCount: Number(data[i][2]) || 40,
      choiceCount: Number(data[i][3]) || 4,
      choiceStyle: String(data[i][4] || 'AE').trim(),
      fullScoreMax: Number(data[i][5]) || 20,
      key: Array.isArray(keyArr) ? keyArr : [],
      updatedAt: Number(data[i][7]) || 0
    };
  }
  return map;
}

/**
 * บันทึกหรืออัปเดตเฉลยตามรหัสวิชาลงชีต "เฉลย_ตามรหัสวิชา"
 */
function saveSubjectAnswerKey(payload) {
  if (!payload || !payload.subject) {
    return { success: false, message: 'ไม่พบรหัสวิชาสำหรับบันทึกเฉลย' };
  }
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = 'เฉลย_ตามรหัสวิชา';
    var sheet = ss.getSheetByName(sheetName);
    var headers = ['รหัสวิชา (มาตรฐาน)', 'ชื่อวิชา', 'จำนวนข้อ', 'จำนวนตัวเลือก', 'รูปแบบตัวเลือก', 'คะแนนเต็ม', 'เฉลย (JSON)', 'อัปเดตล่าสุด (Timestamp)'];
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight('bold')
        .setBackground('#1e293b')
        .setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    }

    var subj = String(payload.subject || '').trim();
    var norm = String(payload.normCode || subj).trim().replace(/\s+/g, ' ').toUpperCase();
    var row = [
      norm,
      subj,
      Number(payload.activeQCount) || 40,
      Number(payload.choiceCount) || 4,
      String(payload.choiceStyle || 'AE'),
      Number(payload.fullScoreMax) || 20,
      JSON.stringify(Array.isArray(payload.key) ? payload.key : []),
      Number(payload.updatedAt) || new Date().getTime()
    ];

    var data = sheet.getDataRange().getValues();
    var targetRow = -1;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0] || '').trim().toUpperCase() === norm) {
        targetRow = i + 1;
        break;
      }
    }
    if (targetRow > 0) {
      sheet.getRange(targetRow, 1, 1, row.length).setValues([row]);
    } else {
      sheet.appendRow(row);
    }
    return { success: true, message: 'บันทึกเฉลยวิชา ' + subj + ' ลงชีตเรียบร้อยแล้ว' };
  } catch (err) {
    return { success: false, message: 'บันทึกเฉลยไม่สำเร็จ: ' + err.toString() };
  } finally {
    lock.releaseLock();
  }
}
/**
 * ฟังก์ชันสาธารณะสำหรับดึงเฉลยทั้งหมด (ใช้กับ google.script.run)
 */
function getSubjectAnswerKeys() {
  return { success: true, subjectKeys: getSubjectAnswerKeys_() };
}

/**
 * บันทึกเฉลยหลายวิชาพร้อมกันลงชีต "เฉลย_ตามรหัสวิชา"
 */
function saveAllSubjectAnswerKeys(entries) {
  if (!entries || entries.length === 0) {
    return { success: false, message: 'ไม่มีเฉลยสำหรับซิงก์' };
  }
  var count = 0;
  for (var i = 0; i < entries.length; i++) {
    var r = saveSubjectAnswerKey(entries[i]);
    if (r && r.success) count++;
  }
  return { success: true, count: count, message: 'ซิงก์เฉลยขึ้น Google Sheets สำเร็จ ' + count + ' วิชา' };
}
/**
 * ดึงข้อมูลคะแนนสอบทั้งหมดจากชีต "ผลสอบ_ตรวจข้อสอบกลาง" สำหรับแสดงใน Dashboard สถิติ
 */
function getExamScores() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('ผลสอบ_ตรวจข้อสอบกลาง');
  if (!sheet || sheet.getLastRow() < 2) {
    return { success: true, scores: [] };
  }
  var data = sheet.getDataRange().getValues();
  var scores = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var subj = String(row[1] || '').trim();
    if (!subj) continue;
    var ans = [];
    for (var q = 0; q < 60; q++) {
      var v = String(row[8 + q] || '').trim();
      ans.push(v === '-' ? '' : v);
    }
    var note = String(row[68] || '');
    var qm = note.match(/(\d+)\s*ข้อ/);
    var totalQ = qm ? Number(qm[1]) : 40;
    scores.push({
      timestamp: String(row[0] || ''),
      subject: subj,
      room: String(row[2] || '-').trim(),
      no: String(row[3] || '-').trim(),
      stuId: String(row[4] || '-').trim(),
      name: String(row[5] || '-').trim(),
      score: Number(row[6]) || 0,
      scaledScore: Number(row[7]) || 0,
      totalQ: totalQ,
      answers: ans
    });
  }
  return { success: true, scores: scores };
}
