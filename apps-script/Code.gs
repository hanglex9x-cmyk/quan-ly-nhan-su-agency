/**
 * BACKEND APPS SCRIPT — QUẢN LÝ NHÂN SỰ 6 AGENCY (Sheet là gốc)
 * Gắn vào file MASTER: Extensions > Apps Script > dán toàn bộ file này >
 * Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone.
 * Lấy link /exec dán vào web app (mục Agency & Sheet > Kết nối Sheet gốc).
 *
 * API:
 *  GET  ?action=data                 -> {ok, people:[...100], shifts:[...]}
 *  POST {action:'saveShift', shift}  -> ghi/cập nhật DOI_CA (khóa: ngày+tên+giờ)
 *  POST {action:'deleteShift', shift}
 *  POST {action:'savePerson', person}   -> ghi về đúng file agency (theo Mã NS)
 *  POST {action:'deletePerson', person} -> xóa dòng trong file agency
 * Kèm sẵn: thông báo Zalo OA khi đổi ngày đi/về/deadline + báo cáo 8:00
 * (chạy setupTriggers() 1 lần; token OA lưu ở Script Properties).
 */
var MASTER_ID = '1SAnvQngg2LMhPrTyiQU6V9cuuZwfLCvEdYch9Vdxtqk';
var AGENCY_IDS = {
  'Agency A':'1IHO-Q1gbFWXTKxVmChVFwiz0hL6VP6beBiHEWL_iZHU',
  'Agency B':'1EwbXIk5l70HWQn4GdN753nC5BJ7M5dw1VfzCmExi5Ag',
  'Agency C':'1PQzU-WDOgd5aaTDvPXJ6ZcX88MijZW57YUMfYprehF4',
  'Agency D':'19WCc81b2DpYWV33EieU4pyoamjaWm_onswBLWAuKYh4',
  'Agency E':'1TzD1r_LVCf8LtI2yT2gwPbWjmJj4dQm4GQATpzPGINs',
  'Agency F':'1QDS1hK7W1XnnaVTvUWrmFpp0Zr3i1tFIo2DtCN4XDIg'
};

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) || 'data';
    if (action === 'ping') return json_({ ok: true, app: 'nhan-su-agency', time: new Date().toISOString() });
    return json_({ ok: true, people: readPeople_(), shifts: readShifts_() });
  } catch (err) { return json_({ ok: false, error: String(err) }); }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action === 'saveShift') { saveShift_(body.shift); }
    else if (body.action === 'deleteShift') { deleteShift_(body.shift); }
    else if (body.action === 'savePerson') { savePerson_(body.person); }
    else if (body.action === 'deletePerson') { deletePerson_(body.person); }
    else throw new Error('Action không hỗ trợ: ' + body.action);
    return json_({ ok: true, people: readPeople_(), shifts: readShifts_() });
  } catch (err) { return json_({ ok: false, error: String(err) }); }
  finally { lock.releaseLock(); }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
function master_() { return SpreadsheetApp.openById(MASTER_ID); }
function dstr_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]')
    return Utilities.formatDate(v, 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
  var s = String(v).trim();
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return s.slice(0, 10);
}
function tstr_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]')
    return Utilities.formatDate(v, 'Asia/Ho_Chi_Minh', 'HH:mm');
  return String(v).trim().slice(0, 5);
}

function readPeople_() {
  var out = [];
  Object.keys(AGENCY_IDS).forEach(function (agency) {
    var sh = SpreadsheetApp.openById(AGENCY_IDS[agency]).getSheetByName('NHAN_SU');
    var rows = sh.getDataRange().getValues().slice(1);
    rows.forEach(function (r) {
      if (!r[2]) return;
      out.push({ ma: String(r[0] || ''), agency: agency, ten: String(r[2]),
        passport: String(r[3] || ''), ngayDi: dstr_(r[4]), ngayVe: dstr_(r[5]),
        hanVisa: dstr_(r[6]), viec: String(r[7] || ''), deadline: dstr_(r[8]),
        trangThai: String(r[9] || 'Chưa làm'), ghiChu: String(r[10] || ''),
        linkFile: String(r[11] || ''), capNhat: dstr_(r[12]) });
    });
  });
  return out;
}

function readShifts_() {
  var sh = master_().getSheetByName('DOI_CA');
  if (!sh) return [];
  return sh.getDataRange().getValues().slice(1).filter(function (r) { return r[1]; })
    .map(function (r) {
      return { ngay: dstr_(r[0]), ten: String(r[1]), agency: String(r[2] || ''),
        caCu: String(r[3] || ''), caMoi: String(r[4] || ''), gio: tstr_(r[5]),
        veBay: String(r[6] || ''), khachSan: String(r[7] || ''),
        xe: String(r[8] || ''), ghiChu: String(r[9] || '') };
    }).sort(function (a, b) { return a.ngay < b.ngay ? -1 : 1; });
}

function shiftRow_(s) {
  return [s.ngay, s.ten, s.agency, s.caCu, s.caMoi, s.gio, s.veBay, s.khachSan, s.xe, s.ghiChu];
}
function findShiftRow_(sh, s) {
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (dstr_(rows[i][0]) === s.ngay && String(rows[i][1]) === s.ten && tstr_(rows[i][5]) === tstr_(s.gio))
      return i + 1;
  }
  return -1;
}
function saveShift_(s) {
  if (!s || !s.ngay || !s.ten) throw new Error('Thiếu ngày/tên nhân sự đổi ca');
  var sh = master_().getSheetByName('DOI_CA');
  var row = findShiftRow_(sh, s);
  if (row > 0) sh.getRange(row, 1, 1, 10).setValues([shiftRow_(s)]);
  else sh.appendRow(shiftRow_(s));
}
function deleteShift_(s) {
  var sh = master_().getSheetByName('DOI_CA');
  var row = findShiftRow_(sh, s);
  if (row > 0) sh.deleteRow(row);
}

function personRow_(p) {
  return [p.ma, p.agency, p.ten, p.passport, p.ngayDi, p.ngayVe, p.hanVisa,
          p.viec, p.deadline, p.trangThai, p.ghiChu, p.linkFile || '',
          Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd')];
}
function agencySheet_(agency) {
  var id = AGENCY_IDS[agency];
  if (!id) throw new Error('Agency không hợp lệ: ' + agency);
  return SpreadsheetApp.openById(id).getSheetByName('NHAN_SU');
}
function savePerson_(p) {
  if (!p || !p.ten || !p.agency) throw new Error('Thiếu tên/agency nhân sự');
  var sh = agencySheet_(p.agency);
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (p.ma && String(rows[i][0]) === p.ma) {
      sh.getRange(i + 1, 1, 1, 13).setValues([personRow_(p)]);
      return;
    }
  }
  // dòng trống đầu tiên (cột C trống) để giữ công thức mã sẵn có
  for (var j = 1; j < rows.length; j++) {
    if (!rows[j][2]) { sh.getRange(j + 1, 1, 1, 13).setValues([personRow_(p)]); return; }
  }
  sh.appendRow(personRow_(p));
}
function deletePerson_(p) {
  var sh = agencySheet_(p.agency);
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if ((p.ma && String(rows[i][0]) === p.ma) || String(rows[i][2]) === p.ten) {
      sh.getRange(i + 1, 3, 1, 11).clearContent();
      return;
    }
  }
}

/* ===== ZALO OA: thông báo thay đổi + báo cáo 8:00 ===== */
function setupTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onEditMaster').forSpreadsheet(master_()).onEdit().create();
  ScriptApp.newTrigger('baoCaoSang').timeBased().atHour(8).nearMinute(0).everyDays(1).create();
}
function onEditMaster(e) {
  if (!e || !e.range) return;
  var sh = e.range.getSheet();
  if (sh.getName() !== 'TONG_HOP') return;
  var row = e.range.getRow(), col = e.range.getColumn();
  if (row < 2 || [5, 6, 7, 9, 10].indexOf(col) === -1) return;
  var v = sh.getRange(row, 1, 1, 11).getValues()[0];
  var tenCot = { 5: 'Ngày đi', 6: 'Ngày về', 7: 'Hạn visa', 9: 'Deadline', 10: 'Trạng thái' }[col];
  guiZaloChoAgency_(v[1], '🔔 CẬP NHẬT LỊCH NHÂN SỰ\n👤 ' + v[2] + ' (' + v[1] + ')\n'
    + '✈️ Ngày đi: ' + fmt_(v[4]) + '\n🏠 Ngày về: ' + fmt_(v[5]) + '\n'
    + '📌 ' + tenCot + ': ' + (e.oldValue || '(trống)') + ' → ' + (e.value || '(trống)') + '\n'
    + '🧾 ' + v[7] + ' · Deadline: ' + fmt_(v[8]) + ' · ' + v[9]
    + '\nVui lòng cập nhật công việc liên quan. Cảm ơn!');
}
function baoCaoSang() {
  var people = readPeople_(), today = new Date(); today.setHours(0, 0, 0, 0);
  var theo = {};
  people.forEach(function (p) {
    var dong = [], dl = p.deadline ? new Date(p.deadline) : null,
        visa = p.hanVisa ? new Date(p.hanVisa) : null;
    if (dl && p.trangThai !== 'Hoàn thành') {
      var n = Math.round((dl - today) / 864e5);
      if (n < 0) dong.push('⚠️ QUÁ HẠN ' + (-n) + ' ngày: ' + p.viec);
      else if (n <= 1) dong.push('⏰ Deadline ' + (n === 0 ? 'HÔM NAY' : 'NGÀY MAI') + ': ' + p.viec);
    }
    if (visa) {
      var c = Math.round((visa - today) / 864e5);
      if ([30, 15, 7, 3, 1, 0].indexOf(c) !== -1 || c < 0)
        dong.push('🛂 Visa ' + (c < 0 ? 'ĐÃ HẾT HẠN' : 'còn ' + c + ' ngày'));
    }
    if (dong.length) { theo[p.agency] = theo[p.agency] || []; theo[p.agency].push('👤 ' + p.ten + '\n   ' + dong.join('\n   ')); }
  });
  Object.keys(theo).forEach(function (ag) {
    guiZaloChoAgency_(ag, '📋 TỔNG HỢP CÔNG VIỆC HÔM NAY — ' + ag + '\n\n' + theo[ag].join('\n\n'));
  });
}
function guiZaloChoAgency_(agency, text) {
  var rows = master_().getSheetByName('PHAN_QUYEN').getDataRange().getValues().slice(1);
  var row = rows.filter(function (r) { return r[0] === agency; })[0];
  var userId = row && String(row[5] || '').trim();
  var token = PropertiesService.getScriptProperties().getProperty('ZALO_OA_ACCESS_TOKEN');
  if (!userId || userId.charAt(0) === '(' || !token) {
    Logger.log('Chưa nối Zalo cho ' + agency + ':\n' + text); return false;
  }
  var res = UrlFetchApp.fetch('https://openapi.zalo.me/v3.0/oa/message/cs', {
    method: 'post', contentType: 'application/json', headers: { access_token: token },
    payload: JSON.stringify({ recipient: { user_id: userId }, message: { text: text } }),
    muteHttpExceptions: true });
  Logger.log('Zalo -> ' + agency + ': ' + res.getContentText());
  return res.getResponseCode() === 200;
}
function fmt_(d) {
  return d ? Utilities.formatDate(new Date(d), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy') : '(chưa có)';
}
