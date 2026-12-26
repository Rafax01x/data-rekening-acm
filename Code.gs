// Data Rekening PT ACM — tempel di Apps Script yang terikat ke Google Sheet
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var d = JSON.parse(e.postData.contents);
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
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
function doGet() {
  return ContentService.createTextOutput('OK');
}
