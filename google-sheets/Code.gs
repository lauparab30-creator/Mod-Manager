/** Galaxia i-Fest registration receiver for Google Sheets.
 *  Before deploying, set Script Property GALAXIA_TOKEN to the same value
 *  entered in the website Admin → Website & Google Sheets settings.
 */
function doPost(e) {
  const expected = PropertiesService.getScriptProperties().getProperty('GALAXIA_TOKEN');
  const supplied = e && e.parameter ? e.parameter.token : '';
  if (!expected || supplied !== expected) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Unauthorized' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName('Registrations') || spreadsheet.insertSheet('Registrations');
  const headers = ['Submitted At', 'Registration ID', 'Event', 'Name', 'Email', 'Phone', 'College', 'Registration Type', 'Amount (INR)', 'Payment Status', 'Registration Status', 'All Form Answers'];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  const answers = payload.answers || {};
  sheet.appendRow([
    payload.createdAt || new Date().toISOString(),
    payload.id || '', payload.eventTitle || '', payload.name || '', payload.email || '',
    payload.phone || '', payload.college || '', payload.paymentType || 'Free',
    Number(payload.amount || 0), payload.paymentStatus || '', payload.status || 'New',
    JSON.stringify(answers)
  ]);
  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}
