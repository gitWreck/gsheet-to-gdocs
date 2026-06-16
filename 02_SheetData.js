function getStudentData_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) {
    throw new Error('No active spreadsheet found. Run this from the source Google Sheet.');
  }

  const sheet = spreadsheet.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    throw new Error('Missing sheet tab: "' + CONFIG.SHEET_NAME + '".');
  }

  const lastRow = Math.max(sheet.getLastRow(), 1);
  const lastColumn = Math.max(sheet.getLastColumn(), 1);
  const values = sheet.getRange(1, 1, lastRow, lastColumn).getDisplayValues();

  if (!values.length) {
    return [[]];
  }

  const rawHeader = normalizeRow_(values[0]);
  const header = rawHeader.some(function(cell) {
    return String(cell).trim() !== '';
  })
    ? rawHeader
    : CONFIG.DEFAULT_HEADERS.slice();

  const dataRows = values
    .slice(1)
    .map(normalizeRow_)
    .filter(function(row) {
      return row.some(function(cell) {
        return String(cell).trim() !== '';
      });
    });

  return [header].concat(dataRows);
}
