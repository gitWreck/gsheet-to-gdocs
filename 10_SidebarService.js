/**
 * GDocs Sync Settings Sidebar backend services.
 */

function showSidebarSettings() {
  const html = HtmlService.createHtmlOutputFromFile('10_Sidebar')
    .setTitle('GDocs Sync Configuration')
    .setWidth(350);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Returns data needed to build the settings sidebar.
 */
function getSidebarData() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = spreadsheet.getSheets();
  const sheetNames = sheets.map(function(sheet) {
    return sheet.getName();
  });

  const selectedSheetName = getSelectedSheetName_();
  const targets = getDocTargets_();
  
  // Build details for each target, including column visibility states
  const targetDetails = targets.map(function(target) {
    const key = getTargetKey_(target);
    return {
      key: key,
      name: target.name || 'Google Doc',
      docId: target.docId || '',
      outputFormat: getTargetOutputFormat_(target),
      startMarker: target.startMarker || CONFIG.START_MARKER,
      endMarker: target.endMarker || CONFIG.END_MARKER,
      // Current states loaded via helper function to check DocumentProperties
      showPhonetic: isTargetColumnVisible_(key, 'PHONETIC'),
      showStream: isTargetColumnVisible_(key, 'STREAM'),
      showHonor: isTargetColumnVisible_(key, 'HONOR'),
      showAdviser: isTargetColumnVisible_(key, 'ADVISER'),
      showCoAdviser: isTargetColumnVisible_(key, 'CO_ADVISER'),
      showFinalAwards: isTargetColumnVisible_(key, 'FINAL_AWARDS'),
      showDostScholarshipAwards: isTargetColumnVisible_(key, 'DOST_SCHOLARSHIP_AWARDS'),
      showOrgAwards: isTargetColumnVisible_(key, 'ORG_AWARDS'),
      showAdditionalAwards: isTargetColumnVisible_(key, 'ADDITIONAL_AWARDS'),
      privateRowHighlight: isTargetPrivateRowHighlightEnabled_(key)
    };
  });

  const validation = validateSheetFormat(selectedSheetName);

  return {
    sheetNames: sheetNames,
    selectedSheetName: selectedSheetName,
    targets: targetDetails,
    validation: validation
  };
}

/**
 * Validates if the given sheet follows the required graduation student layout.
 * Required columns: 'Sync ID', 'Fullname', 'Degree', 'Term'
 */
function validateSheetFormat(sheetName) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (!sheetName) {
      return { valid: false, error: 'No sheet selected.' };
    }
    const sheet = spreadsheet.getSheetByName(sheetName);
    if (!sheet) {
      return { valid: false, error: 'Sheet tab "' + sheetName + '" does not exist.' };
    }

    const lastColumn = Math.max(sheet.getLastColumn(), 1);
    const headerValues = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
    const headersNormalized = headerValues.map(function(h) {
      return normalizeKey_(h);
    });

    const required = [
      { key: 'Sync ID', name: 'Sync ID' },
      { key: 'Fullname', name: 'Fullname' },
      { key: 'Degree', name: 'Degree' },
      { key: 'Term', name: 'Term' }
    ];

    const missing = [];
    required.forEach(function(col) {
      const normalizedReq = normalizeKey_(col.name);
      if (headersNormalized.indexOf(normalizedReq) === -1) {
        missing.push(col.name);
      }
    });

    return {
      valid: missing.length === 0,
      missingColumns: missing
    };
  } catch (error) {
    return { valid: false, error: error.message };
  }
}

/**
 * Saves dynamic settings from the sidebar.
 */
function saveSidebarSettings(settings) {
  const context = createSyncContext_('SETTINGS_SAVE', null);
  try {
    const validation = validateSheetFormat(settings.sheetName);
    if (!validation.valid) {
      return {
        success: false,
        error: 'Validation failed: Required columns are missing (' + (validation.missingColumns || []).join(', ') + ').'
      };
    }

    const docProps = PropertiesService.getDocumentProperties();
    
    // Save selected sheet name
    docProps.setProperty('SELECTED_SHEET_NAME', settings.sheetName);

    // Save target configurations and properties
    const cleanedTargets = settings.targets.map(function(target) {
      const key = target.key || normalizeKey_(target.name).replace(/\s+/g, '_').toUpperCase();
      
      // Save individual property settings for each column toggle to feed into isTargetColumnVisible_()
      setBooleanProperty_(getTargetColumnPropertyKey_(key, 'PHONETIC'), target.showPhonetic);
      setBooleanProperty_(getTargetColumnPropertyKey_(key, 'STREAM'), target.showStream);
      setBooleanProperty_(getTargetColumnPropertyKey_(key, 'HONOR'), target.showHonor);
      setBooleanProperty_(getTargetColumnPropertyKey_(key, 'ADVISER'), target.showAdviser);
      setBooleanProperty_(getTargetColumnPropertyKey_(key, 'CO_ADVISER'), target.showCoAdviser);
      setBooleanProperty_(getTargetColumnPropertyKey_(key, 'FINAL_AWARDS'), target.showFinalAwards);
      setBooleanProperty_(getTargetColumnPropertyKey_(key, 'DOST_SCHOLARSHIP_AWARDS'), target.showDostScholarshipAwards);
      setBooleanProperty_(getTargetColumnPropertyKey_(key, 'ORG_AWARDS'), target.showOrgAwards);
      setBooleanProperty_(getTargetColumnPropertyKey_(key, 'ADDITIONAL_AWARDS'), target.showAdditionalAwards);
      setBooleanProperty_(getTargetPrivateRowHighlightPropertyKey_(key), target.privateRowHighlight);

      // Return clean targets structure to store as dynamic target configurations
      return {
        key: key,
        name: target.name,
        docId: target.docId,
        outputFormat: target.outputFormat,
        startMarker: target.startMarker || CONFIG.START_MARKER,
        endMarker: target.endMarker || CONFIG.END_MARKER,
        includeFinalAwardsLine: target.showFinalAwards,
        includeDostScholarshipAwardsLine: target.showDostScholarshipAwards,
        includeOrgAwardsLine: target.showOrgAwards,
        includeAdditionalAwardsLine: target.showAdditionalAwards
      };
    });

    docProps.setProperty('TARGETS_CONFIG', JSON.stringify(cleanedTargets));
    
    logAction_('SETTINGS_SAVED', context, 'Successfully saved dynamic settings for sheet "' + settings.sheetName + '" and ' + cleanedTargets.length + ' target(s).');
    return { success: true };
  } catch (error) {
    logAction_('SETTINGS_SAVE_ERROR', context, 'Error saving settings: ' + error.message);
    return { success: false, error: error.message };
  }
}
