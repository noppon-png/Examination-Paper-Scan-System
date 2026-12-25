function doGet(e) {
  // รองรับการดึงรายชื่อจากภายนอก (เช่น GitHub Pages) ผ่าน ?action=roster
  if (e && e.parameter && e.parameter.action === 'roster') {
    return ContentService
      .createTextOutput(JSON.stringify(getStudentRoster()))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('ระบบตรวจข้อสอบ OMR - จ23202 ภาษาจีนพาเพลิน 6 (ม.3)')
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
 * ดึงรายชื่อนักเรียนทั้งหมดจากชีต "รายชื่อนักเรียน_ม3" ส่งไปให้หน้าเว็บ
 * โครงสร้างคอลัมน์: [ห้อง, เลขที่, รหัสนักเรียน, ชื่อ-นามสกุล]
 */
function getStudentRoster() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('รายชื่อนักเรียน_ม3');
  if (!sheet) {
    return { success: false, roster: [], message: 'ไม่พบชีต "รายชื่อนักเรียน_ม3" กรุณานำเข้าไฟล์รายชื่อก่อน' };
  }

  var data = sheet.getDataRange().getValues();
  var roster = [];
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
  return { success: true, roster: roster };
}

/**
 * รับข้อมูลคะแนนเป็นชุด (Batch) แล้วบันทึกลง Google Sheets อัตโนมัติ (Smart Upsert)
 * รองรับข้อสอบปรนัย 40 ข้อ (จ23202 ภาษาจีนพาเพลิน 6 ม.3)
 */
function saveBatchScores(records) {
  if (!records || records.length === 0) {
    return { success: false, message: 'ไม่มีข้อมูลสำหรับบันทึก' };
  }

  var TOTAL_Q = 40;
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = 'ผลสอบ_จ23202_ม3';
    var sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      var headers = [
        'วัน-เวลาที่ส่ง', 'ห้อง', 'เลขที่', 'รหัสนักเรียน', 'ชื่อ-นามสกุล',
        'คะแนนดิบ (40)', 'คะแนนสุทธิ'
      ];
      for (var qh = 1; qh <= TOTAL_Q; qh++) {
        headers.push('ข้อ ' + qh);
      }
      headers.push('หมายเหตุ');

      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight('bold')
        .setBackground('#1e293b')
        .setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    }

    // สร้าง Map จากรายชื่อนักเรียน ทั้งแบบ room|no และแบบ stuId
    var rosterSheet = ss.getSheetByName('รายชื่อนักเรียน_ม3');
    var rosterByRoomNo = {};
    var rosterById = {};
    if (rosterSheet) {
      var rData = rosterSheet.getDataRange().getValues();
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

    // สร้าง Map แถวเดิมในชีตผลสอบ เพื่อ Smart Upsert (สแกนซ้ำจะอัปเดตแถวเดิม)
    var existingData = sheet.getDataRange().getValues();
    var existingRowMap = {};
    for (var e = 1; e < existingData.length; e++) {
      var eRoom = String(existingData[e][1] || '').trim();
      var eNoRaw = String(existingData[e][2] || '').trim();
      var eId = String(existingData[e][3] || '').trim();
      if (eId && eId !== '-') {
        existingRowMap['ID:' + eId] = e + 1;
      }
      if (eRoom && eRoom !== '-' && eNoRaw !== '' && !isNaN(Number(eNoRaw))) {
        existingRowMap['RN:' + eRoom + '|' + Number(eNoRaw)] = e + 1;
      }
    }

    var now = Utilities.formatDate(new Date(), 'GMT+7', 'dd/MM/yyyy HH:mm:ss');
    var rowsToAppend = [];
    var appendedKeys = {};
    var extraStudents = [];
    var updatedCount = 0;
    var noteColIdx = 7 + TOTAL_Q; // 0-based index = 47

    for (var i = 0; i < records.length; i++) {
      var r = records[i];
      var room = String(r.room || '').trim();
      var noRaw = String(r.no || '').trim();
      var noNum = (noRaw !== '' && noRaw !== '-' && !isNaN(Number(noRaw))) ? Number(noRaw) : null;
      var stuId = String(r.stuId || '').trim();
      var name = String(r.name || '').trim();
      var isExtra = Boolean(r.isExtra);

      // เติมข้อมูลจาก Roster อัตโนมัติถ้าตรงรหัสนักเรียน หรือตรงห้อง+เลขที่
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
      var upsertKey = (stuId && stuId !== '-') ? ('ID:' + stuId) : (rnKey ? ('RN:' + rnKey) : null);

      var ans = r.answers || [];
      var rawScore = Number(r.score) || 0;
      var scaledScore = (r.scaledScore !== undefined && r.scaledScore !== null && r.scaledScore !== '')
        ? Number(r.scaledScore)
        : rawScore;
      var note = isExtra ? 'ชื่อตกหล่น/เพิ่มเอง' : 'อัตโนมัติ';

      var row = [
        now,
        room || '-',
        noOut,
        stuId || '-',
        name || '-',
        rawScore,
        scaledScore
      ];
      for (var q = 0; q < TOTAL_Q; q++) {
        row.push(ans[q] || '-');
      }
      row.push(note);

      var existingRow = null;
      if (stuId && stuId !== '-' && existingRowMap['ID:' + stuId]) {
        existingRow = existingRowMap['ID:' + stuId];
      } else if (rnKey && existingRowMap['RN:' + rnKey]) {
        existingRow = existingRowMap['RN:' + rnKey];
      }

      if (existingRow) {
        row[noteColIdx] = isExtra ? 'ชื่อตกหล่น/อัปเดต' : 'อัปเดตล่าสุด (สแกนซ้ำ)';
        sheet.getRange(existingRow, 1, 1, row.length).setValues([row]);
        updatedCount++;
      } else if (upsertKey && appendedKeys[upsertKey] !== undefined) {
        row[noteColIdx] = isExtra ? 'ชื่อตกหล่น/อัปเดต' : 'อัปเดตล่าสุด (สแกนซ้ำ)';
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

    if (extraStudents.length > 0 && rosterSheet) {
      rosterSheet.getRange(rosterSheet.getLastRow() + 1, 1, extraStudents.length, 4)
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
