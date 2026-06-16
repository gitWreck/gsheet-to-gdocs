function onOpen() {
  const nameCaseMenu = SpreadsheetApp.getUi()
    .createMenu('Name Case')
    .addItem(getTitleCaseMenuLabel_('Student Names', isTitleCaseStudentNamesEnabled_()), 'toggleTitleCaseStudentNames')
    .addItem(getTitleCaseMenuLabel_('Adviser Names', isTitleCaseAdviserNamesEnabled_()), 'toggleTitleCaseAdviserNames');

  SpreadsheetApp.getUi()
    .createMenu('GDocs Sync')
    .addItem('Sync Student Table Now', 'syncStudentTableToDoc')
    .addItem('Setup Auto Sync Trigger', 'setupAutoSyncTrigger')
    .addSeparator()
    .addItem('Setup 5-Minute Sync Trigger', 'setupTimeDrivenSyncTrigger')
    .addSeparator()
    .addSubMenu(nameCaseMenu)
    .addToUi();
}

function syncStudentTableToDoc() {
  if (!CONFIG.DOC_ID || CONFIG.DOC_ID === 'PASTE_GOOGLE_DOC_ID_HERE') {
    throw new Error('Set CONFIG.DOC_ID before syncing.');
  }

  const rows = getStudentData_();
  const doc = DocumentApp.openById(CONFIG.DOC_ID);
  const body = doc.getBody();

  replaceContentBetweenMarkers_(
    body,
    CONFIG.START_MARKER,
    CONFIG.END_MARKER,
    rows
  );

  doc.saveAndClose();
  notifyUser_('Student table synced to Google Docs.');
}

function toggleTitleCaseStudentNames() {
  const nextValue = !isTitleCaseStudentNamesEnabled_();
  setBooleanProperty_('TITLE_CASE_STUDENT_NAMES', nextValue);
  notifyUser_('Student name title case is now ' + (nextValue ? 'ON' : 'OFF') + '. Reload Sheet to refresh menu label.');
}

function toggleTitleCaseAdviserNames() {
  const nextValue = !isTitleCaseAdviserNamesEnabled_();
  setBooleanProperty_('TITLE_CASE_ADVISER_NAMES', nextValue);
  notifyUser_('Adviser name title case is now ' + (nextValue ? 'ON' : 'OFF') + '. Reload Sheet to refresh menu label.');
}

function getTitleCaseMenuLabel_(label, enabled) {
  return (enabled ? 'Turn OFF ' : 'Turn ON ') + label;
}
