/**
 * نظام جرد العدد والأدوات - Google Apps Script Web App
 *
 * خطوات النشر:
 * 1) افتح Google Sheet جديد
 * 2) Extensions > Apps Script والصق هذا الملف كاملاً
 * 3) Deploy > New deployment > Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4) انسخ رابط Web App وثبّته في index.html داخل SHEET_WEBAPP_URL
 */

var SHEET_NAME = 'الجرد';
var FOLDER_NAME = 'صور_جرد_العدد';

var HEADERS = [
  'submissionId',
  'timestamp',
  'employeeName',
  'locationName',
  'toolOrigin',
  'itemName',
  'qty',
  'condition',
  'notes',
  'imageUrl'
];

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) || 'list';
    if (action === 'list') {
      return jsonOut({ status: 'success', records: getAllRecords() });
    }
    return jsonOut({ status: 'ok', message: 'Web App is running. Use ?action=list' });
  } catch (err) {
    return jsonOut({ status: 'error', message: String(err) });
  }
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonOut({ status: 'error', message: 'Empty body' });
    }
    var data = JSON.parse(e.postData.contents);
    saveSubmission(data);
    return jsonOut({ status: 'success' });
  } catch (err) {
    return jsonOut({ status: 'error', message: String(err) });
  }
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  ensureHeaders_(sheet);
  return sheet;
}

function ensureHeaders_(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    return;
  }
  var first = sheet.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  if (String(first[0]) !== HEADERS[0]) {
    sheet.insertRowBefore(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  }
}

function getImagesFolder_() {
  var folders = DriveApp.getFoldersByName(FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(FOLDER_NAME);
}

function saveImage_(dataUrl, fileName) {
  if (!dataUrl || dataUrl.indexOf('base64,') === -1) return '';
  try {
    var parts = dataUrl.split('base64,');
    var contentType = 'image/jpeg';
    var meta = parts[0] || '';
    if (meta.indexOf('image/png') !== -1) contentType = 'image/png';
    else if (meta.indexOf('image/webp') !== -1) contentType = 'image/webp';

    var bytes = Utilities.base64Decode(parts[1]);
    var blob = Utilities.newBlob(bytes, contentType, fileName || ('item_' + Date.now() + '.jpg'));
    var file = getImagesFolder_().createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return 'https://drive.google.com/uc?export=view&id=' + file.getId();
  } catch (err) {
    return '';
  }
}

function saveSubmission(data) {
  var sheet = getSheet_();
  var submissionId = data.id || data.submissionId || String(new Date().getTime());
  var timestamp = data.timestamp || new Date().toLocaleString('ar');
  var employeeName = data.employeeName || '';
  var locationName = data.locationName || '';
  var toolOrigin = data.toolOrigin || '';
  var items = data.items || [];

  items.forEach(function (item, idx) {
    var imageUrl = '';
    if (item.image && String(item.image).indexOf('http') === 0) {
      imageUrl = item.image;
    } else if (item.image) {
      imageUrl = saveImage_(
        item.image,
        'inv_' + submissionId + '_' + (idx + 1) + '.jpg'
      );
    }

    sheet.appendRow([
      submissionId,
      timestamp,
      employeeName,
      locationName,
      toolOrigin,
      item.name || '',
      Number(item.qty) || 1,
      item.condition || '',
      item.notes || '-',
      imageUrl
    ]);
  });
}

function getAllRecords() {
  var sheet = getSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var values = sheet.getRange(2, 1, lastRow, HEADERS.length).getValues();
  var map = {};
  var order = [];

  values.forEach(function (row) {
    var submissionId = String(row[0] || '');
    if (!submissionId) return;

    if (!map[submissionId]) {
      map[submissionId] = {
        id: submissionId,
        timestamp: String(row[1] || ''),
        employeeName: String(row[2] || ''),
        locationName: String(row[3] || ''),
        toolOrigin: String(row[4] || ''),
        items: []
      };
      order.push(submissionId);
    }

    map[submissionId].items.push({
      name: String(row[5] || ''),
      qty: Number(row[6]) || 1,
      condition: String(row[7] || ''),
      notes: String(row[8] || '-'),
      image: String(row[9] || '')
    });
  });

  // الأحدث أولاً
  return order.reverse().map(function (id) { return map[id]; });
}
