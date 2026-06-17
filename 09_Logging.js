function createSyncContext_(source, event) {
  const context = {
    source: source || 'UNKNOWN',
    editedSheet: '',
    editedRange: '',
    editedValue: '',
    oldValue: '',
    user: ''
  };

  try {
    context.user = Session.getActiveUser().getEmail() || '';
  } catch (error) {
    context.user = '';
  }

  if (event && event.range) {
    context.editedSheet = event.range.getSheet().getName();
    context.editedRange = event.range.getA1Notation();
    context.editedValue = event.value === undefined ? '' : String(event.value);
    context.oldValue = event.oldValue === undefined ? '' : String(event.oldValue);
  }

  return context;
}

function logAction_(action, context, details) {
  try {
    const sheet = getLogSheet_();
    const row = [
      Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss'),
      action,
      context && context.source ? context.source : '',
      context && context.editedSheet ? context.editedSheet : '',
      context && context.editedRange ? context.editedRange : '',
      context && context.oldValue ? context.oldValue : '',
      context && context.editedValue ? context.editedValue : '',
      context && context.user ? context.user : '',
      details || ''
    ];
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);
  } catch (error) {
    Logger.log('Log failed: ' + error.message);
  }
}

function getLogSheet_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(CONFIG.LOG_SHEET_NAME);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(CONFIG.LOG_SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 9).setValues([[
      'Timestamp',
      'Action',
      'Source',
      'Edited Sheet',
      'Edited Range',
      'Old Value',
      'New Value',
      'User',
      'Details'
    ]]);
  }

  return sheet;
}
