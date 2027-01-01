function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('WhatsApp Tools')
      .addItem('Send WhatsApp from Column I', 'sendWhatsAppFromColumnI')
      .addToUi();
}

/**
 * Sends WhatsApp messages using links in column I of the 'Messages' sheet.
 */
function sendWhatsAppFromColumnI() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Messages');
  if (!sheet) {
    SpreadsheetApp.getUi().alert('Error: "Messages" tab not found.');
    return;
  }
  
  var range = sheet.getActiveRange();
  var row = range.getRow();
  var col = range.getColumn();
  
  // Column I is column 9
  if (col !== 9 || row < 2) {
    SpreadsheetApp.getUi().alert('Please select a cell in Column I (starting from row 2) containing the WhatsApp link.');
    return;
  }
  
  var url = range.getValue();
  if (!url || typeof url !== 'string' || !url.includes('whatsapp.com')) {
    SpreadsheetApp.getUi().alert('The selected cell does not contain a valid WhatsApp link.');
    return;
  }
  
  // Open the URL using HTML Service dialog/popup or provide instructions/link
  var html = HtmlService.createHtmlOutput(
    '<p>Click the link below to open WhatsApp Web and send the message:</p>' +
    '<p><a href="' + url + '" target="_blank" style="font-size: 16px; font-weight: bold; color: #25D366;">Open WhatsApp Link</a></p>' +
    '<script>window.open("' + url + '", "_blank"); google.script.host.close();</script>'
  ).setWidth(400).setHeight(150);
  
  SpreadsheetApp.getUi().showModalDialog(html, 'Send WhatsApp Message');
}
