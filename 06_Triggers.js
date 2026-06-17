function toggleAutoSyncTrigger() {
  const context = createSyncContext_('MENU_TRIGGER', null);
  logAction_('TRIGGER_TOGGLE_CLICKED', context, 'Auto sync trigger menu item clicked.');
  const actualTriggerExists = hasEditSyncTrigger_();

  if (isAutoSyncMenuChecked_() && actualTriggerExists) {
    deleteSyncTriggersByType_(ScriptApp.EventType.ON_EDIT);
    setBooleanProperty_('AUTO_SYNC_TRIGGER_ENABLED', false);
    setBooleanProperty_('TIME_SYNC_TRIGGER_ENABLED', hasTimeSyncTrigger_());
    logAction_('TRIGGER_REMOVED', context, 'Auto sync edit trigger removed.');
    notifyUser_('Auto sync trigger turned OFF. Reload Sheet to refresh menu label.');
    return;
  }

  if (isAutoSyncMenuChecked_() && !actualTriggerExists) {
    logAction_('TRIGGER_REPAIR', context, 'Menu showed ON, but edit trigger was missing. Recreating trigger.');
  }

  setupAutoSyncTrigger();
}

function toggleTimeDrivenSyncTrigger() {
  const context = createSyncContext_('MENU_TRIGGER', null);
  logAction_('TRIGGER_TOGGLE_CLICKED', context, '5-minute sync trigger menu item clicked.');
  const actualTriggerExists = hasTimeSyncTrigger_();

  if (isTimeSyncMenuChecked_() && actualTriggerExists) {
    deleteSyncTriggersByType_(ScriptApp.EventType.CLOCK);
    setBooleanProperty_('TIME_SYNC_TRIGGER_ENABLED', false);
    setBooleanProperty_('AUTO_SYNC_TRIGGER_ENABLED', hasEditSyncTrigger_());
    logAction_('TRIGGER_REMOVED', context, 'Time sync trigger removed.');
    notifyUser_('5-minute sync trigger turned OFF. Reload Sheet to refresh menu label.');
    return;
  }

  if (isTimeSyncMenuChecked_() && !actualTriggerExists) {
    logAction_('TRIGGER_REPAIR', context, 'Menu showed ON, but time trigger was missing. Recreating triggers.');
  }

  setupTimeDrivenSyncTrigger();
}

function refreshTriggerStatus() {
  const context = createSyncContext_('MENU_TRIGGER', null);
  const hasEdit = hasEditSyncTrigger_();
  const hasTime = hasTimeSyncTrigger_();

  setBooleanProperty_('AUTO_SYNC_TRIGGER_ENABLED', hasEdit);
  setBooleanProperty_('TIME_SYNC_TRIGGER_ENABLED', hasTime);
  logAction_(
    'TRIGGER_STATUS_REFRESHED',
    context,
    'Actual edit trigger: ' + formatOnOff_(hasEdit) +
      ', actual time trigger: ' + formatOnOff_(hasTime) + '.'
  );
  notifyUser_('Trigger status refreshed. Reload Sheet to update menu labels.');
}

function setupAutoSyncTrigger() {
  deleteSyncTriggersByType_(ScriptApp.EventType.ON_EDIT);

  ScriptApp.newTrigger('syncStudentTableToDocFromTrigger')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();

  setBooleanProperty_('AUTO_SYNC_TRIGGER_ENABLED', true);
  setBooleanProperty_('TIME_SYNC_TRIGGER_ENABLED', hasTimeSyncTrigger_());
  logAction_('TRIGGER_SETUP', createSyncContext_('MENU_TRIGGER', null), 'Auto patch edit trigger created.');
  logAction_('TRIGGER_STATE', createSyncContext_('MENU_TRIGGER', null), 'Auto sync trigger is ON.');
  notifyUser_('Auto patch trigger created. Sheet edits will patch the Google Docs table.');
}

function setupTimeDrivenSyncTrigger() {
  deleteSyncTriggersByType_(ScriptApp.EventType.ON_EDIT);
  deleteSyncTriggersByType_(ScriptApp.EventType.CLOCK);

  ScriptApp.newTrigger('syncStudentTableToDocFromTrigger')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();

  ScriptApp.newTrigger('syncStudentTableToDocFromClock')
    .timeBased()
    .everyMinutes(CONFIG.TIME_TRIGGER_MINUTES)
    .create();

  setBooleanProperty_('AUTO_SYNC_TRIGGER_ENABLED', true);
  setBooleanProperty_('TIME_SYNC_TRIGGER_ENABLED', true);
  logAction_('TRIGGER_SETUP', createSyncContext_('MENU_TRIGGER', null), 'Auto patch edit trigger and time trigger created.');
  logAction_('TRIGGER_STATE', createSyncContext_('MENU_TRIGGER', null), 'Auto sync trigger is ON. Time trigger is ON.');
  notifyUser_(
    'Auto patch and ' + CONFIG.TIME_TRIGGER_MINUTES + '-minute patch triggers created.'
  );
}

function deleteExistingSyncTriggers_() {
  const triggers = ScriptApp.getProjectTriggers();

  triggers.forEach(function(trigger) {
    if (isSyncTrigger_(trigger)) {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}

function deleteSyncTriggersByType_(eventType) {
  const triggers = ScriptApp.getProjectTriggers();

  triggers.forEach(function(trigger) {
    if (isSyncTrigger_(trigger) && trigger.getEventType() === eventType) {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}

function isSyncTrigger_(trigger) {
  return getSyncTriggerHandlers_().indexOf(trigger.getHandlerFunction()) !== -1;
}

function hasEditSyncTrigger_() {
  return hasSyncTriggerType_(ScriptApp.EventType.ON_EDIT);
}

function hasTimeSyncTrigger_() {
  return hasSyncTriggerType_(ScriptApp.EventType.CLOCK);
}

function hasSyncTriggerType_(eventType) {
  return ScriptApp.getProjectTriggers().some(function(trigger) {
    return isSyncTrigger_(trigger) && trigger.getEventType() === eventType;
  });
}

function getSyncTriggerHandlers_() {
  return [
    'syncStudentTableToDoc',
    'syncStudentTableToDocFromTrigger',
    'syncStudentTableToDocFromClock'
  ];
}

function isAutoSyncMenuChecked_() {
  return getBooleanProperty_('AUTO_SYNC_TRIGGER_ENABLED', false);
}

function isTimeSyncMenuChecked_() {
  return getBooleanProperty_('TIME_SYNC_TRIGGER_ENABLED', false);
}
