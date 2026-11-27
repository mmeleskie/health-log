// Health Log bridge: receives one day's entry and writes it into the Daily Log.
//
// Rules:
// - Finds the existing row whose date (column A) matches. Never adds a new row.
// - Only writes columns F to O. Never touches columns A to E.
// - Only changes the fields that were sent. Fields left out keep their current value.
// - Requires the passphrase stored in Script Properties as SECRET_KEY.
// - Never sends sheet data back.

const SHEET_NAME = 'Daily Log';
const FIRST_COLUMN = 6; // Column F

// The order of columns F to O, using the same names as the form fields.
const FIELDS = ['done', 'felt', 'weight', 'protein', 'steps',
                'sleep', 'energy', 'knee', 'creatine', 'notes'];

function doPost(e) {
  // 1. Read the JSON that was sent.
  let entry;
  try {
    entry = JSON.parse(e.postData.contents);
  } catch (err) {
    return reply({ ok: false, error: 'could not read JSON' });
  }

  // 2. Check the passphrase.
  const secret = PropertiesService.getScriptProperties().getProperty('SECRET_KEY');
  if (!secret || entry.key !== secret) {
    return reply({ ok: false, error: 'not allowed' });
  }

  // 3. Check the date looks like 2026-11-28.
  if (!/^\d{4}-\d{2}-\d{2}$/.test(entry.date || '')) {
    return reply({ ok: false, error: 'date must look like 2026-11-28' });
  }

  // 4. Find the row for that date.
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(SHEET_NAME);
  const timeZone = spreadsheet.getSpreadsheetTimeZone();
  const dates = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();

  let row = 0;
  for (let i = 0; i < dates.length; i++) {
    const cell = dates[i][0];
    if (cell instanceof Date &&
        Utilities.formatDate(cell, timeZone, 'yyyy-MM-dd') === entry.date) {
      row = i + 2; // +2 because the list starts at row 2
      break;
    }
  }
  if (row === 0) {
    return reply({ ok: false, error: 'no row for that date' });
  }

  // 5. Update only the fields that were sent, in columns F to O.
  const range = sheet.getRange(row, FIRST_COLUMN, 1, FIELDS.length);
  const values = range.getValues()[0];
  FIELDS.forEach(function (field, index) {
    if (entry[field] !== undefined) {
      values[index] = entry[field];
    }
  });
  range.setValues([values]);

  return reply({ ok: true, row: row });
}

// Sends a JSON answer back to whoever made the request.
function reply(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
