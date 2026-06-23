function onOpen() {
  const nameCaseMenu = SpreadsheetApp.getUi()
    .createMenu('Name Case')
    .addItem(getCheckedMenuLabel_('Student Names Title Case', isTitleCaseStudentNamesEnabled_()), 'toggleTitleCaseStudentNames')
    .addItem(getCheckedMenuLabel_('Adviser Names Title Case', isTitleCaseAdviserNamesEnabled_()), 'toggleTitleCaseAdviserNames');
  const emceeColumnMenu = SpreadsheetApp.getUi()
    .createMenu('EMCEE Script')
    .addItem(getCheckedMenuLabel_('Stream', isTargetColumnVisible_('EMCEE_SCRIPT', 'STREAM')), 'toggleEmceeScriptStreamLine')
    .addItem(getCheckedMenuLabel_('Phonetic Spelling', isTargetColumnVisible_('EMCEE_SCRIPT', 'PHONETIC')), 'toggleEmceeScriptPhoneticLine')
    .addItem(getCheckedMenuLabel_('Honor', isTargetColumnVisible_('EMCEE_SCRIPT', 'HONOR')), 'toggleEmceeScriptHonorLine')
    .addItem(getCheckedMenuLabel_('Adviser', isTargetColumnVisible_('EMCEE_SCRIPT', 'ADVISER')), 'toggleEmceeScriptAdviserLine')
    .addItem(getCheckedMenuLabel_('Co-adviser', isTargetColumnVisible_('EMCEE_SCRIPT', 'CO_ADVISER')), 'toggleEmceeScriptCoAdviserLine')
    .addItem(getCheckedMenuLabel_('Final Awards', isTargetColumnVisible_('EMCEE_SCRIPT', 'FINAL_AWARDS')), 'toggleEmceeScriptFinalAwardsLine')
    .addItem(getCheckedMenuLabel_('DOST Scholarship Awards', isTargetColumnVisible_('EMCEE_SCRIPT', 'DOST_SCHOLARSHIP_AWARDS')), 'toggleEmceeScriptDostScholarshipAwardsLine')
    .addItem(getCheckedMenuLabel_('Org Awards', isTargetColumnVisible_('EMCEE_SCRIPT', 'ORG_AWARDS')), 'toggleEmceeScriptOrgAwardsLine')
    .addItem(getCheckedMenuLabel_('Additional Awards', isTargetColumnVisible_('EMCEE_SCRIPT', 'ADDITIONAL_AWARDS')), 'toggleEmceeScriptAdditionalAwardsLine')
    .addItem(getCheckedMenuLabel_('Private Info Highlight', isTargetPrivateRowHighlightEnabled_('EMCEE_SCRIPT')), 'toggleEmceeScriptPrivateRowHighlight');
  const slideDeckColumnMenu = SpreadsheetApp.getUi()
    .createMenu('Slide Deck')
    .addItem(getCheckedMenuLabel_('Stream', isTargetColumnVisible_('SLIDE_DECK', 'STREAM')), 'toggleSlideDeckStreamLine')
    .addItem(getCheckedMenuLabel_('Phonetic Spelling', isTargetColumnVisible_('SLIDE_DECK', 'PHONETIC')), 'toggleSlideDeckPhoneticLine')
    .addItem(getCheckedMenuLabel_('Honor', isTargetColumnVisible_('SLIDE_DECK', 'HONOR')), 'toggleSlideDeckHonorLine')
    .addItem(getCheckedMenuLabel_('Adviser', isTargetColumnVisible_('SLIDE_DECK', 'ADVISER')), 'toggleSlideDeckAdviserLine')
    .addItem(getCheckedMenuLabel_('Co-adviser', isTargetColumnVisible_('SLIDE_DECK', 'CO_ADVISER')), 'toggleSlideDeckCoAdviserLine')
    .addItem(getCheckedMenuLabel_('Final Awards', isTargetColumnVisible_('SLIDE_DECK', 'FINAL_AWARDS')), 'toggleSlideDeckFinalAwardsLine')
    .addItem(getCheckedMenuLabel_('DOST Scholarship Awards', isTargetColumnVisible_('SLIDE_DECK', 'DOST_SCHOLARSHIP_AWARDS')), 'toggleSlideDeckDostScholarshipAwardsLine')
    .addItem(getCheckedMenuLabel_('Org Awards', isTargetColumnVisible_('SLIDE_DECK', 'ORG_AWARDS')), 'toggleSlideDeckOrgAwardsLine')
    .addItem(getCheckedMenuLabel_('Additional Awards', isTargetColumnVisible_('SLIDE_DECK', 'ADDITIONAL_AWARDS')), 'toggleSlideDeckAdditionalAwardsLine');
  const columnVisibilityMenu = SpreadsheetApp.getUi()
    .createMenu('Column Visibility')
    .addSubMenu(emceeColumnMenu)
    .addSubMenu(slideDeckColumnMenu);

  SpreadsheetApp.getUi()
    .createMenu('GDocs Sync')
    .addItem('Sync All Docs Now', 'syncAllStudentDocsToDocs')
    .addItem('Sync EMCEE Script Now', 'syncStudentTableToDoc')
    .addItem('Sync Slide Deck Now', 'syncSlideDeckToDoc')
    .addItem('Patch All Docs Updated Rows Only', 'patchUpdatedRowsOnly')
    .addItem(getCheckedMenuLabel_('Auto Sync Trigger', isAutoSyncMenuChecked_()), 'toggleAutoSyncTrigger')
    .addSeparator()
    .addItem(getCheckedMenuLabel_('5-Minute Sync Trigger', isTimeSyncMenuChecked_()), 'toggleTimeDrivenSyncTrigger')
    .addItem('Refresh Trigger Status', 'refreshTriggerStatus')
    .addSeparator()
    .addSubMenu(columnVisibilityMenu)
    .addSubMenu(nameCaseMenu)
    .addToUi();
}

function syncStudentTableToDoc() {
  syncDocTargetByKey_('EMCEE_SCRIPT', createSyncContext_('MANUAL_PATCH', null), {
    forcePatch: true
  });
}

function syncSlideDeckToDoc() {
  syncDocTargetByKey_('SLIDE_DECK', createSyncContext_('MANUAL_PATCH', null), {
    forcePatch: true
  });
}

function syncAllStudentDocsToDocs() {
  syncStudentTableToDoc_(createSyncContext_('MANUAL_PATCH', null), {
    forcePatch: true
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
  const targets = getDocTargets_();

  targets.forEach(function(target) {
    syncDocTarget_(target, context, options);
  });
}

function syncDocTargetByKey_(targetKey, context, options) {
  const target = getDocTargetByKey_(targetKey);
  if (!target) {
    throw new Error('Missing doc target: ' + targetKey + '.');
  }

  syncDocTarget_(target, context, options);
}

function syncDocTarget_(target, context, options) {
  options = options || {};

  if (!target.docId || target.docId === 'PASTE_GOOGLE_DOC_ID_HERE') {
    throw new Error('Set docId before syncing target: ' + target.name + '.');
  }

  const lock = LockService.getScriptLock();
  const lockWaitMs = context && isManualSyncContext_(context)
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
      'Starting Google Docs sync for ' + target.name + '. Mode: ' + getRequestedSyncMode_(options) + '.'
    );

    const rows = getStudentData_();
    const doc = openDocumentByIdWithRetry_(target.docId, target.name);
    const body = doc.getBody();

    replaceContentBetweenMarkers_(
      body,
      target.startMarker || CONFIG.START_MARKER,
      target.endMarker || CONFIG.END_MARKER,
      rows,
      context,
      target,
      options
    );

    saveAndCloseDocumentWithRetry_(doc, target.name);
    logAction_('SYNC_DONE', context, target.name + ' synced to Google Docs.');
    notifyUser_(target.name + ' synced to Google Docs.');
  } catch (error) {
    const errorMessage = target.name + ' (' + target.docId + '): ' + error.message;
    logAction_('SYNC_ERROR', context, errorMessage);
    throw new Error(errorMessage);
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

function toggleEmceeScriptStreamLine() {
  toggleTargetColumnVisible_('EMCEE_SCRIPT', 'STREAM');
}

function toggleEmceeScriptPhoneticLine() {
  toggleTargetColumnVisible_('EMCEE_SCRIPT', 'PHONETIC');
}

function toggleEmceeScriptHonorLine() {
  toggleTargetColumnVisible_('EMCEE_SCRIPT', 'HONOR');
}

function toggleEmceeScriptAdviserLine() {
  toggleTargetColumnVisible_('EMCEE_SCRIPT', 'ADVISER');
}

function toggleEmceeScriptCoAdviserLine() {
  toggleTargetColumnVisible_('EMCEE_SCRIPT', 'CO_ADVISER');
}

function toggleEmceeScriptFinalAwardsLine() {
  toggleTargetColumnVisible_('EMCEE_SCRIPT', 'FINAL_AWARDS');
}

function toggleEmceeScriptDostScholarshipAwardsLine() {
  toggleTargetColumnVisible_('EMCEE_SCRIPT', 'DOST_SCHOLARSHIP_AWARDS');
}

function toggleEmceeScriptOrgAwardsLine() {
  toggleTargetColumnVisible_('EMCEE_SCRIPT', 'ORG_AWARDS');
}

function toggleEmceeScriptAdditionalAwardsLine() {
  toggleTargetColumnVisible_('EMCEE_SCRIPT', 'ADDITIONAL_AWARDS');
}

function toggleEmceeScriptPrivateRowHighlight() {
  toggleTargetPrivateRowHighlight_('EMCEE_SCRIPT');
}

function toggleSlideDeckStreamLine() {
  toggleTargetColumnVisible_('SLIDE_DECK', 'STREAM');
}

function toggleSlideDeckPhoneticLine() {
  toggleTargetColumnVisible_('SLIDE_DECK', 'PHONETIC');
}

function toggleSlideDeckHonorLine() {
  toggleTargetColumnVisible_('SLIDE_DECK', 'HONOR');
}

function toggleSlideDeckAdviserLine() {
  toggleTargetColumnVisible_('SLIDE_DECK', 'ADVISER');
}

function toggleSlideDeckCoAdviserLine() {
  toggleTargetColumnVisible_('SLIDE_DECK', 'CO_ADVISER');
}

function toggleSlideDeckFinalAwardsLine() {
  toggleTargetColumnVisible_('SLIDE_DECK', 'FINAL_AWARDS');
}

function toggleSlideDeckDostScholarshipAwardsLine() {
  toggleTargetColumnVisible_('SLIDE_DECK', 'DOST_SCHOLARSHIP_AWARDS');
}

function toggleSlideDeckOrgAwardsLine() {
  toggleTargetColumnVisible_('SLIDE_DECK', 'ORG_AWARDS');
}

function toggleSlideDeckAdditionalAwardsLine() {
  toggleTargetColumnVisible_('SLIDE_DECK', 'ADDITIONAL_AWARDS');
}

function getCheckedMenuLabel_(label, enabled) {
  return (enabled ? '[x] ' : '[ ] ') + label;
}
