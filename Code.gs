// Data Rekening PT ACM
var ADMIN_USER = 'teryacm';
var ADMIN_KEY = 'Adminacm';

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var d = JSON.parse(e.postData.contents);
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (d.action === 'delete' || d.action === 'update') {
      if (d.user !== ADMIN_USER || d.key !== ADMIN_KEY) throw new Error('auth');
      var row = parseInt(d.row, 10);
      if (!(row > 1 && row <= sheet.getLastRow())) throw new Error('row');
      if (d.action === 'delete') sheet.deleteRow(row);
      else sheet.getRange(row, 2, 1, 4).setValues([[d.nama || '', d.bank || '', "'" + (d.no_rek || ''), d.atas_nama || '']]);
      return ContentService.createTextOutput(JSON.stringify({ ok: true }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['Waktu', 'Nama', 'Bank', 'No. Rek', 'Atas Nama Rek']);
    }
    sheet.appendRow([new Date(), d.nama || '', d.bank || '', "'" + (d.no_rek || ''), d.atas_nama || '']);
    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  if (!e || !e.parameter || e.parameter.user !== ADMIN_USER || e.parameter.key !== ADMIN_KEY) {
    return ContentService.createTextOutput('OK');
  }
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  var values = sheet.getDataRange().getValues();
  var rows = values.slice(1).map(function (r, i) {
    return [i + 2, Utilities.formatDate(new Date(r[0]), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm'),
            String(r[1]), String(r[2]), String(r[3]), String(r[4])];
  }).reverse();
  return ContentService.createTextOutput(JSON.stringify({ ok: true, rows: rows }))
    .setMimeType(ContentService.MimeType.JSON);
}
