function setupAutoSyncTrigger() {
  deleteExistingSyncTriggers_();

  ScriptApp.newTrigger('syncStudentTableToDoc')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();

  notifyUser_('Auto sync trigger created. Sheet edits will update the Google Docs table.');
}

function setupTimeDrivenSyncTrigger() {
  deleteExistingSyncTriggers_();

  ScriptApp.newTrigger('syncStudentTableToDoc')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();

  ScriptApp.newTrigger('syncStudentTableToDoc')
    .timeBased()
    .everyMinutes(CONFIG.TIME_TRIGGER_MINUTES)
    .create();

  notifyUser_(
    'Auto sync and ' + CONFIG.TIME_TRIGGER_MINUTES + '-minute sync triggers created.'
  );
}

function deleteExistingSyncTriggers_() {
  const triggers = ScriptApp.getProjectTriggers();

  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'syncStudentTableToDoc') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}
