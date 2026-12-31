// Código para Google Apps Script (Code.gs) - PrestaControl Pro v11
// 1. Pega este código en https://script.google.com/home/start
// 2. Haz clic en Implementar > Nueva implementación > Aplicación web
//    - Ejecutar como: Yo
//    - Quién tiene acceso: Cualquier persona
// 3. Copia la URL /exec y pégala en Ajustes > Planilla de Subida Automática (Google Apps Script)

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.create('PrestaControl_Pro_DB');
  var sheet = ss.getSheetByName('Respaldo') || ss.insertSheet('Respaldo');
  var raw = sheet.getRange('A1').getValue();
  return ContentService
    .createTextOutput(raw || JSON.stringify({ status: 'ok', message: 'Sin datos aún' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents || '{}');
    var ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.create('PrestaControl_Pro_DB');
    var sheet = ss.getSheetByName('Respaldo') || ss.insertSheet('Respaldo');
    sheet.getRange('A1').setValue(JSON.stringify(payload));
    sheet.getRange('B1').setValue(new Date().toISOString());

    // Guardar también una copia en Google Drive como archivo JSON
    var folderName = 'PrestaControl_Pro_Backups';
    var folders = DriveApp.getFoldersByName(folderName);
    var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
    folder.createFile('prestacontrol_backup_' + new Date().getTime() + '.json', JSON.stringify(payload, null, 2), MimeType.PLAIN_TEXT);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, savedAt: new Date().toISOString(), sheetUrl: ss.getUrl() }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
