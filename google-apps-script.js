function doPost(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, 4).setValues([['Timestamp', 'Name', 'Email', 'Message']]);
    }
    
    const name = e.parameter.name || 'No name provided';
    const email = e.parameter.email || 'No email provided';
    const message = e.parameter.message || 'No message provided';
    const timestamp = new Date();
    
    sheet.appendRow([timestamp, name, email, message]);
    
    return ContentService
      .createTextOutput('success')
      .setMimeType(ContentService.MimeType.TEXT);
      
  } catch (error) {
    return ContentService
      .createTextOutput('error: ' + error.toString())
      .setMimeType(ContentService.MimeType.TEXT);
  }
}