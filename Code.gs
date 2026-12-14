const SPREADSHEET_ID = '1bki5YNuEY54gxm6ED3WAovft4FkUkU9xFcIzjTBcARI';
const DRIVE_FOLDER_NAME = 'CaLam_AnhChamCong';
const HEADERS = ['ID', 'Ngày', 'Giờ', 'Loại', 'Timestamp', 'Ảnh URL', 'Drive File ID'];
const MAX_IMAGE_BYTES = 5 * 1024 * 1024;

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'list') {
    try {
      return jsonOut_(getAttendanceData());
    } catch (err) {
      return jsonOut_({ ok: false, error: err.message || String(err) });
    }
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Ca Làm — Chấm công')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);
    return jsonOut_(submitAttendance(payload));
  } catch (err) {
    return jsonOut_({ ok: false, error: err.message || String(err) });
  }
}

function getTargetSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheets()[0]; // gid=0
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sheet;
}

function getPhotoFolder_() {
  const it = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(DRIVE_FOLDER_NAME);
}

function savePhotoToDrive_(base64Data, fileName) {
  const match = String(base64Data || '').match(/^data:(image\/(?:jpeg|png|webp));base64,(.+)$/);
  if (!match) {
    throw new Error('Ảnh chụp không hợp lệ.');
  }
  const mimeType = match[1];
  const bytes = Utilities.base64Decode(match[2]);
  if (bytes.length > MAX_IMAGE_BYTES) {
    throw new Error('Ảnh vượt quá giới hạn 5MB.');
  }

  const ext = mimeType === 'image/png' ? 'png' : (mimeType === 'image/webp' ? 'webp' : 'jpg');
  const blob = Utilities.newBlob(bytes, mimeType, fileName + '.' + ext);
  const folder = getPhotoFolder_();
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  const fileId = file.getId();
  return {
    fileId: fileId,
    // thumbnail endpoint renders reliably in <img> tags without Drive uc?export=view throttling
    photoUrl: 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w800'
  };
}

function formatSheetDate_(val, tz) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  const s = String(val || '').trim();
  const dmy = s.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (dmy) return dmy[3] + '-' + dmy[2] + '-' + dmy[1];
  return s;
}

function formatSheetTime_(val, tz) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, tz, 'HH:mm');
  }
  return String(val || '').trim().slice(0, 5);
}

function getAttendanceData() {
  const sheet = getTargetSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return { ok: true, records: [] };
  }

  const tz = Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh';
  const rows = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  const records = [];

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0] && !r[1] && !r[3]) continue;

    const rawType = String(r[3] || '').trim().toLowerCase();
    const type = (rawType === 'out' || rawType === 'ra ca') ? 'out' : 'in';
    const fileId = String(r[6] || '').trim();
    const photoUrl = String(r[5] || '').trim() ||
      (fileId ? 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w800' : '');

    records.push({
      id: String(r[0] || ('row-' + (i + 2))),
      date: formatSheetDate_(r[1], tz),
      time: formatSheetTime_(r[2], tz),
      type: type,
      timestamp: r[4] instanceof Date ? r[4].toISOString() : String(r[4] || ''),
      photoUrl: photoUrl,
      fileId: fileId
    });
  }

  records.sort(function(a, b) {
    return (b.date + ' ' + b.time + ' ' + b.timestamp).localeCompare(a.date + ' ' + a.time + ' ' + a.timestamp);
  });

  return { ok: true, records: records };
}

function submitAttendance(payload) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('Dữ liệu chấm công trống.');
  }

  const type = payload.type === 'out' ? 'out' : (payload.type === 'in' ? 'in' : null);
  if (!type) {
    throw new Error('Loại chấm công không hợp lệ.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const tz = Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh';
    const now = new Date();
    const dateStr = /^\d{4}-\d{2}-\d{2}$/.test(String(payload.date || ''))
      ? String(payload.date)
      : Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    const timeStr = /^\d{2}:\d{2}$/.test(String(payload.time || ''))
      ? String(payload.time)
      : Utilities.formatDate(now, tz, 'HH:mm');

    const id = 'CL-' + Utilities.formatDate(now, tz, 'yyyyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 900 + 100);
    const fileName = dateStr + '_' + timeStr.replace(':', '') + '_' + type + '_' + id;
    const uploaded = savePhotoToDrive_(payload.photoBase64, fileName);

    const sheet = getTargetSheet_();
    const label = type === 'in' ? 'Vào ca' : 'Ra ca';
    sheet.appendRow([
      id,
      "'" + dateStr,
      "'" + timeStr,
      label,
      now.toISOString(),
      uploaded.photoUrl,
      uploaded.fileId
    ]);

    return {
      ok: true,
      record: {
        id: id,
        date: dateStr,
        time: timeStr,
        type: type,
        timestamp: now.toISOString(),
        photoUrl: uploaded.photoUrl,
        fileId: uploaded.fileId
      }
    };
  } finally {
    lock.releaseLock();
  }
}
