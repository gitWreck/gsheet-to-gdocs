function onOpen() {
  const nameCaseMenu = SpreadsheetApp.getUi()
    .createMenu('Name Case')
    .addItem(getCheckedMenuLabel_('Student Names Title Case', isTitleCaseStudentNamesEnabled_()), 'toggleTitleCaseStudentNames')
    .addItem(getCheckedMenuLabel_('Adviser Names Title Case', isTitleCaseAdviserNamesEnabled_()), 'toggleTitleCaseAdviserNames');

  SpreadsheetApp.getUi()
    .createMenu('GDocs Sync')
    .addItem('Sync Student Table Now', 'syncStudentTableToDoc')
    .addItem('Patch Updated Rows Only', 'patchUpdatedRowsOnly')
    .addItem(getCheckedMenuLabel_('Auto Sync Trigger', isAutoSyncMenuChecked_()), 'toggleAutoSyncTrigger')
    .addSeparator()
    .addItem(getCheckedMenuLabel_('5-Minute Sync Trigger', isTimeSyncMenuChecked_()), 'toggleTimeDrivenSyncTrigger')
    .addItem('Refresh Trigger Status', 'refreshTriggerStatus')
    .addSeparator()
    .addSubMenu(nameCaseMenu)
    .addToUi();
}

function syncStudentTableToDoc() {
  syncStudentTableToDoc_(createSyncContext_('MANUAL_REBUILD', null), {
    forceRebuild: true
  });
}

function patchUpdatedRowsOnly() {
  syncStudentTableToDoc_(createSyncContext_('MANUAL_PATCH', null), {
    forcePatch: true
  });
}

function syncStudentTableToDocFromTrigger(e) {
  if (e && e.range && e.range.getSheet().getName() === CONFIG.LOG_SHEET_NAME) {
    return;
  }

  syncStudentTableToDoc_(createSyncContext_('TRIGGER_EDIT', e), {
    forcePatch: true
  });
}

function syncStudentTableToDocFromClock() {
  syncStudentTableToDoc_(createSyncContext_('TRIGGER_TIME', null), {
    forcePatch: true
  });
}

function syncStudentTableToDoc_(context, options) {
  options = options || {};

  if (!CONFIG.DOC_ID || CONFIG.DOC_ID === 'PASTE_GOOGLE_DOC_ID_HERE') {
    throw new Error('Set CONFIG.DOC_ID before syncing.');
  }

  const lock = LockService.getScriptLock();
  const lockWaitMs = context && context.source === 'MANUAL_MENU'
    ? CONFIG.MANUAL_LOCK_WAIT_MS
    : CONFIG.TRIGGER_LOCK_WAIT_MS;
  const hasLock = lock.tryLock(lockWaitMs);

  if (!hasLock) {
    logAction_('SYNC_SKIPPED_LOCKED', context, 'Another sync is already running.');
    notifyUser_('Another sync is already running. Try again shortly.');
    return;
  }

  try {
    logAction_(
      'SYNC_START',
      context,
      'Starting Google Docs sync. Mode: ' + getRequestedSyncMode_(options) + '.'
    );

    const rows = getStudentData_();
    const doc = DocumentApp.openById(CONFIG.DOC_ID);
    const body = doc.getBody();

    replaceContentBetweenMarkers_(
      body,
      CONFIG.START_MARKER,
      CONFIG.END_MARKER,
      rows,
      context,
      options
    );

    doc.saveAndClose();
    logAction_('SYNC_DONE', context, 'Student table synced to Google Docs.');
    notifyUser_('Student table synced to Google Docs.');
  } catch (error) {
    logAction_('SYNC_ERROR', context, error.message);
    throw error;
  } finally {
    lock.releaseLock();
  }
}

function toggleTitleCaseStudentNames() {
  const nextValue = !isTitleCaseStudentNamesEnabled_();
  setBooleanProperty_('TITLE_CASE_STUDENT_NAMES', nextValue);
  logAction_('SETTING_CHANGED', createSyncContext_('MENU_SETTING', null), 'Student Names Title Case: ' + (nextValue ? 'ON' : 'OFF'));
  notifyUser_('Student name title case is now ' + (nextValue ? 'ON' : 'OFF') + '. Reload Sheet to refresh menu label.');
}

function toggleTitleCaseAdviserNames() {
  const nextValue = !isTitleCaseAdviserNamesEnabled_();
  setBooleanProperty_('TITLE_CASE_ADVISER_NAMES', nextValue);
  logAction_('SETTING_CHANGED', createSyncContext_('MENU_SETTING', null), 'Adviser Names Title Case: ' + (nextValue ? 'ON' : 'OFF'));
  notifyUser_('Adviser name title case is now ' + (nextValue ? 'ON' : 'OFF') + '. Reload Sheet to refresh menu label.');
}

function getCheckedMenuLabel_(label, enabled) {
  return (enabled ? '[x] ' : '[ ] ') + label;
}
