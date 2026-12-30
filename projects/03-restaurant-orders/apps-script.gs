function doPost(e) {
  var data = JSON.parse(e.postData.contents);
  if (data.source !== 'restaurant-n8n') {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'bad source' }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  var ss = SpreadsheetApp.openById('YOUR_GOOGLE_SHEET_ID');
  var sheet = ss.getSheetByName('orders');
  sheet.appendRow([
    data.order_id || '',
    data.time || new Date().toISOString(),
    data.chat_id || '',
    data.customer || '',
    data.items || '',
    data.total || 0,
    data.status || 'New'
  ]);
  var cell = sheet.getRange(sheet.getLastRow(), 3);
  cell.setNumberFormat('@').setValue(String(data.chat_id || ''));
  return ContentService.createTextOutput(JSON.stringify({ ok: true, order_id: data.order_id }))
    .setMimeType(ContentService.MimeType.JSON);
}
