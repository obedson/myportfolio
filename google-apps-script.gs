/**
 * Portfolio contact form -> Google Sheet
 * ---------------------------------------------------------------
 * SETUP
 * 1. Open your Google Sheet (the one you want responses in).
 * 2. Extensions > Apps Script. Delete the default code and paste this file.
 * 3. Save, then Deploy > Manage deployments > edit the existing Web app
 *    and set it to the latest version (or Deploy > New deployment > Web app,
 *    Execute as: Me, Who has access: Anyone).
 * 4. Open the Web app URL in a browser. It returns JSON showing the exact
 *    spreadsheet name and URL being written to.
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

    var ss = sheet.getParent();
    sheet.appendRow([
      data.submittedAt ? new Date(data.submittedAt) : new Date(),
      data.name || '',
      data.email || '',
      data.subject || '',
      data.service || '',
      data.message || '',
      data.page || ''
    ]);

    return jsonOut({ status: 'ok', sheet: ss.getName(), url: ss.getUrl() });
  } catch (err) {
    return jsonOut({ status: 'error', error: String(err) });
  }
}

function doGet() {
  var info = { status: 'ok', service: 'Portfolio contact form endpoint' };
  try {
    var ss = getSpreadsheet_();
    info.sheet = ss.getName();
    info.url = ss.getUrl();
    info.tab = SHEET_NAME;
  } catch (e) {
    info.error = String(e);
  }
  return jsonOut(info);
}

function getSpreadsheet_() {
  // 1. The sheet this script is bound to (Extensions > Apps Script from a Sheet).
  var active = null;
  try { active = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (active) {
    return active;
  }

  // 2. A spreadsheet created by an earlier version of this script.
  var props = PropertiesService.getScriptProperties();
  var sheetId = props.getProperty('SHEET_ID');
  if (sheetId) {
    return SpreadsheetApp.openById(sheetId);
  }

  // 3. Create one as a last resort.
  var created = SpreadsheetApp.create('Portfolio Contact Responses');
  props.setProperty('SHEET_ID', created.getId());
  return created;
}

function getSheet_() {
  var ss = getSpreadsheet_();
  return ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
