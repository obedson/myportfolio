/**
 * Portfolio contact form -> Google Sheet
 * ---------------------------------------------------------------
 * SETUP
 * 1. Open https://docs.google.com/spreadsheets and create a blank spreadsheet
 *    (or let this script create one on first submit).
 * 2. Extensions > Apps Script. Delete the default code and paste this file.
 * 3. Deploy > New deployment > Web app.
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 4. Authorize the app when prompted.
 * 5. Copy the Web app URL (https://script.google.com/macros/s/.../exec)
 *    and paste it into contact.html as GOOGLE_SCRIPT_URL.
 * ---------------------------------------------------------------
 */

var SHEET_NAME = 'Responses';

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);

    // Honeypot: pretend success but do not store spam.
    if (data.website) {
      return jsonOut({ status: 'ok' });
    }

    var sheet = getSheet_();

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['Submitted At', 'Name', 'Email', 'Subject', 'Service', 'Message', 'Page']);
      sheet.getRange(1, 1, 1, 7).setFontWeight('bold');
      sheet.setFrozenRows(1);
      sheet.setColumnWidth(1, 160);
    }

    sheet.appendRow([
      data.submittedAt ? new Date(data.submittedAt) : new Date(),
      data.name || '',
      data.email || '',
      data.subject || '',
      data.service || '',
      data.message || '',
      data.page || ''
    ]);

    return jsonOut({ status: 'ok' });
  } catch (err) {
    return jsonOut({ status: 'error', error: String(err) });
  }
}

function doGet() {
  return jsonOut({ status: 'ok', service: 'Portfolio contact form endpoint' });
}

function getSheet_() {
  var props = PropertiesService.getScriptProperties();
  var sheetId = props.getProperty('SHEET_ID');
  var ss = sheetId
    ? SpreadsheetApp.openById(sheetId)
    : SpreadsheetApp.create('Portfolio Contact Responses');

  if (!sheetId) {
    props.setProperty('SHEET_ID', ss.getId());
    Logger.log('Created sheet: ' + ss.getUrl());
  }

  return ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
