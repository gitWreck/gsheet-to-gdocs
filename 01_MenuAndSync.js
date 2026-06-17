function onOpen() {
  const nameCaseMenu = SpreadsheetApp.getUi()
    .createMenu('Name Case')
    .addItem(getCheckedMenuLabel_('Student Names Title Case', isTitleCaseStudentNamesEnabled_()), 'toggleTitleCaseStudentNames')
    .addItem(getCheckedMenuLabel_('Adviser Names Title Case', isTitleCaseAdviserNamesEnabled_()), 'toggleTitleCaseAdviserNames');
  const displayMenu = SpreadsheetApp.getUi()
    .createMenu('Display Options')
    .addItem(getCheckedMenuLabel_('Hide AScF/CIF Advisers', isHideAscfCifAdvisersEnabled_()), 'toggleHideAscfCifAdvisers')
    .addItem(getCheckedMenuLabel_('Include Phonetic Spelling', isIncludePhoneticSpellingEnabled_()), 'toggleIncludePhoneticSpelling');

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
    .addSubMenu(displayMenu)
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
  if (e && e.range && e.range.getSheet().getName() !== CONFIG.SHEET_NAME) {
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
  const lockWaitMs = isManualSyncContext_(context)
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
  toggleBooleanSetting_(
    'TITLE_CASE_STUDENT_NAMES',
    isTitleCaseStudentNamesEnabled_,
    'Student Names Title Case',
    'Student name title case'
  );
}

function toggleTitleCaseAdviserNames() {
  toggleBooleanSetting_(
    'TITLE_CASE_ADVISER_NAMES',
    isTitleCaseAdviserNamesEnabled_,
    'Adviser Names Title Case',
    'Adviser name title case'
  );
}

function toggleHideAscfCifAdvisers() {
  toggleBooleanSetting_(
    'HIDE_ASCF_CIF_ADVISERS',
    isHideAscfCifAdvisersEnabled_,
    'Hide AScF/CIF Advisers',
    'Hide AScF/CIF advisers'
  );
}

function toggleIncludePhoneticSpelling() {
  toggleBooleanSetting_(
    'INCLUDE_PHONETIC_SPELLING',
    isIncludePhoneticSpellingEnabled_,
    'Include Phonetic Spelling',
    'Include phonetic spelling'
  );
}

function getCheckedMenuLabel_(label, enabled) {
  return (enabled ? '[x] ' : '[ ] ') + label;
}

function toggleBooleanSetting_(propertyKey, isEnabledFn, logLabel, toastLabel) {
  const nextValue = !isEnabledFn();
  setBooleanProperty_(propertyKey, nextValue);
  logAction_(
    'SETTING_CHANGED',
    createSyncContext_('MENU_SETTING', null),
    logLabel + ': ' + formatOnOff_(nextValue)
  );
  notifyUser_(toastLabel + ' is now ' + formatOnOff_(nextValue) + '. Reload Sheet to refresh menu label.');
}

function isManualSyncContext_(context) {
  return context && /^MANUAL_/.test(context.source || '');
}
