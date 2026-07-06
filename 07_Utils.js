function ensureUsableRows_(rows) {
  const safeRows = rows && rows.length ? rows : [['']];
  const maxColumns = Math.max.apply(
    null,
    safeRows.map(function(row) {
      return row.length;
    })
  );

  return safeRows.map(function(row) {
    const safeRow = row.slice();
    while (safeRow.length < maxColumns) {
      safeRow.push('');
    }
    return safeRow.map(function(cell) {
      return cell === null || cell === undefined ? '' : String(cell);
    });
  });
}

function normalizeRow_(row) {
  return row.map(function(cell) {
    return cell === null || cell === undefined ? '' : String(cell);
  });
}

function getHeaderMap_(headers) {
  const headerMap = {};

  headers.forEach(function(header, index) {
    headerMap[normalizeKey_(header)] = index;
  });

  return headerMap;
}

function getValueByHeader_(row, headerMap, headerName) {
  const index = headerMap[normalizeKey_(headerName)];
  if (index === undefined || index >= row.length) {
    return '';
  }

  return String(row[index] || '').trim();
}

function getValueByConfiguredHeader_(row, headerMap, headerConfig) {
  const headers = Array.isArray(headerConfig) ? headerConfig : [headerConfig];

  for (let i = 0; i < headers.length; i++) {
    const value = getValueByHeader_(row, headerMap, headers[i]);
    if (value) {
      return value;
    }
  }

  return '';
}

function getCombinedValuesByHeaders_(row, headerMap, headerConfig) {
  const headers = Array.isArray(headerConfig) ? headerConfig : [headerConfig];
  const values = [];

  for (let i = 0; i < headers.length; i++) {
    const value = getValueByHeader_(row, headerMap, headers[i]);
    if (value) {
      values.push(value);
    }
  }

  return values;
}

function normalizeKey_(value) {
  return String(value || '')
    .toLowerCase()
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function isTruthyMarker_(value) {
  const normalized = normalizeKey_(value);
  return ['yes', 'y', 'true', '1', 'teal', 'color'].indexOf(normalized) !== -1;
}

function isPublishInfoDeniedValue_(value) {
  const normalized = normalizeKey_(value);
  if (!normalized) {
    return false;
  }

  return CONFIG.PUBLISH_INFO_DENIED_VALUES.some(function(deniedValue) {
    return normalized === normalizeKey_(deniedValue);
  });
}

function normalizeColorValue_(value) {
  const normalized = normalizeKey_(value);
  const namedColors = {
    black: '#000000',
    red: '#ff0000',
    teal: '#008080',
    blue: '#0000ff',
    green: '#008000',
    gray: '#808080',
    grey: '#808080',
    purple: '#800080',
    orange: '#ffa500'
  };

  if (/^#[0-9a-f]{6}$/i.test(String(value || '').trim())) {
    return String(value).trim();
  }

  return namedColors[normalized] || '';
}

function isTitleCaseStudentNamesEnabled_() {
  return getBooleanProperty_(
    'TITLE_CASE_STUDENT_NAMES',
    CONFIG.TITLE_CASE_STUDENT_NAMES_DEFAULT
  );
}

function isTitleCaseAdviserNamesEnabled_() {
  return getBooleanProperty_(
    'TITLE_CASE_ADVISER_NAMES',
    CONFIG.TITLE_CASE_ADVISER_NAMES_DEFAULT
  );
}

function getBooleanProperty_(key, defaultValue) {
  const value = PropertiesService.getDocumentProperties().getProperty(key);
  if (value === null) {
    return Boolean(defaultValue);
  }

  return value === 'true';
}

function setBooleanProperty_(key, value) {
  PropertiesService.getDocumentProperties().setProperty(key, value ? 'true' : 'false');
}

function getSelectedSheetName_() {
  return PropertiesService.getDocumentProperties().getProperty('SELECTED_SHEET_NAME') || CONFIG.SHEET_NAME;
}

function getDocTargets_() {
  const customTargetsJson = PropertiesService.getDocumentProperties().getProperty('TARGETS_CONFIG');
  if (customTargetsJson) {
    try {
      const customTargets = JSON.parse(customTargetsJson);
      if (customTargets && customTargets.length) {
        return customTargets;
      }
    } catch (e) {
      Logger.log('Error parsing custom targets: ' + e.message);
    }
  }

  if (CONFIG.DOC_TARGETS && CONFIG.DOC_TARGETS.length) {
    return CONFIG.DOC_TARGETS;
  }

  return [{
    key: 'DEFAULT',
    name: 'Google Doc',
    docId: CONFIG.DOC_ID,
    outputFormat: CONFIG.OUTPUT_FORMAT,
    startMarker: CONFIG.START_MARKER,
    endMarker: CONFIG.END_MARKER,
    includeFinalAwardsLine: false,
    includeDostScholarshipAwardsLine: false,
    includeOrgAwardsLine: false,
    includeAdditionalAwardsLine: true
  }];
}

function getDocTargetByKey_(targetKey) {
  const normalizedTargetKey = normalizeKey_(targetKey);
  const targets = getDocTargets_();

  for (let i = 0; i < targets.length; i++) {
    if (normalizeKey_(targets[i].key) === normalizedTargetKey) {
      return targets[i];
    }
  }

  return null;
}

function getTargetKey_(target) {
  return target && target.key ? target.key : 'DEFAULT';
}

function getTargetOutputFormat_(target) {
  return target && target.outputFormat ? target.outputFormat : CONFIG.OUTPUT_FORMAT;
}

function isManualSyncContext_(context) {
  return context && String(context.source || '').indexOf('MANUAL_') === 0;
}

function isTargetColumnVisible_(targetKey, columnKey) {
  if (!isTargetColumnAllowed_(targetKey, columnKey)) {
    return false;
  }

  const defaultValue = getTargetColumnDefault_(targetKey, columnKey);
  const value = PropertiesService.getDocumentProperties().getProperty(
    getTargetColumnPropertyKey_(targetKey, columnKey)
  );

  if (value === null) {
    return defaultValue;
  }

  return value === 'true';
}

function isTargetColumnAllowed_(targetKey, columnKey) {
  const allowedColumnsByTarget = {
    EMCEE_SCRIPT: {
      PHONETIC: true,
      FINAL_AWARDS: true,
      DOST_SCHOLARSHIP_AWARDS: true,
      ADDITIONAL_AWARDS: true,
      ADVISER: true,
      CO_ADVISER: true
    },
    SLIDE_DECK: {
      FINAL_AWARDS: true,
      DOST_SCHOLARSHIP_AWARDS: true,
      ADDITIONAL_AWARDS: true,
      ORG_AWARDS: true,
      ADVISER: true,
      CO_ADVISER: true
    }
  };
  const targetColumns = allowedColumnsByTarget[String(targetKey || 'DEFAULT').toUpperCase()];

  if (!targetColumns) {
    return true;
  }

  return Boolean(targetColumns[String(columnKey || '').toUpperCase()]);
}

function toggleTargetColumnVisible_(targetKey, columnKey) {
  const nextValue = !isTargetColumnVisible_(targetKey, columnKey);
  setBooleanProperty_(getTargetColumnPropertyKey_(targetKey, columnKey), nextValue);
  logAction_(
    'SETTING_CHANGED',
    createSyncContext_('MENU_SETTING', null),
    getTargetDisplayName_(targetKey) + ' ' + getColumnDisplayName_(columnKey) + ': ' +
      (nextValue ? 'ON' : 'OFF')
  );
  notifyUser_(
    getTargetDisplayName_(targetKey) + ' ' + getColumnDisplayName_(columnKey) +
      ' is now ' + (nextValue ? 'ON' : 'OFF') + '. Reload Sheet to refresh menu label.'
  );
}

function isTargetPrivateRowHighlightEnabled_(targetKey) {
  const value = PropertiesService.getDocumentProperties().getProperty(
    getTargetPrivateRowHighlightPropertyKey_(targetKey)
  );

  if (value === null) {
    return true;
  }

  return value === 'true';
}

function toggleTargetPrivateRowHighlight_(targetKey) {
  const nextValue = !isTargetPrivateRowHighlightEnabled_(targetKey);
  setBooleanProperty_(getTargetPrivateRowHighlightPropertyKey_(targetKey), nextValue);
  logAction_(
    'SETTING_CHANGED',
    createSyncContext_('MENU_SETTING', null),
    getTargetDisplayName_(targetKey) + ' Private Info Highlight: ' +
      (nextValue ? 'ON' : 'OFF')
  );
  notifyUser_(
    getTargetDisplayName_(targetKey) + ' Private Info Highlight is now ' +
      (nextValue ? 'ON' : 'OFF') + '. Reload Sheet to refresh menu label.'
  );
}

function getTargetColumnDefault_(targetKey, columnKey) {
  const target = getDocTargetByKey_(targetKey);

  if (columnKey === 'STREAM') {
    return CONFIG.INCLUDE_STREAM_LINE;
  }

  if (columnKey === 'PHONETIC') {
    return false;
  }

  if (columnKey === 'HONOR') {
    return CONFIG.INCLUDE_HONOR_LINE;
  }

  if (columnKey === 'ADVISER') {
    return CONFIG.INCLUDE_ADVISER_LINE;
  }

  if (columnKey === 'CO_ADVISER') {
    return CONFIG.INCLUDE_CO_ADVISER_LINE;
  }

  if (columnKey === 'FINAL_AWARDS') {
    return Boolean(target && target.includeFinalAwardsLine);
  }

  if (columnKey === 'DOST_SCHOLARSHIP_AWARDS') {
    return Boolean(target && target.includeDostScholarshipAwardsLine);
  }

  if (columnKey === 'ORG_AWARDS') {
    return Boolean(target && target.includeOrgAwardsLine);
  }

  if (columnKey === 'ADDITIONAL_AWARDS') {
    return Boolean(target && target.includeAdditionalAwardsLine);
  }

  return true;
}

function getTargetColumnPropertyKey_(targetKey, columnKey) {
  return 'TARGET_' + String(targetKey || 'DEFAULT').toUpperCase() +
    '_SHOW_' + String(columnKey || '').toUpperCase();
}

function getTargetPrivateRowHighlightPropertyKey_(targetKey) {
  return 'TARGET_' + String(targetKey || 'DEFAULT').toUpperCase() +
    '_PRIVATE_ROW_HIGHLIGHT';
}

function getTargetDisplayName_(targetKey) {
  const target = getDocTargetByKey_(targetKey);
  return target && target.name ? target.name : String(targetKey || 'Google Doc');
}

function getColumnDisplayName_(columnKey) {
  const names = {
    STREAM: 'Stream',
    PHONETIC: 'Phonetic Spelling',
    HONOR: 'Honor',
    ADVISER: 'Adviser',
    CO_ADVISER: 'Co-adviser',
    FINAL_AWARDS: 'Official UPLB/CFNR Awards',
    DOST_SCHOLARSHIP_AWARDS: 'DOST Scholarship Awards',
    ORG_AWARDS: 'Org Awards',
    ADDITIONAL_AWARDS: 'Additional Awards'
  };

  return names[columnKey] || String(columnKey || 'Column');
}

function toSmartTitleCaseName_(value) {
  const titleCased = String(value || '')
    .split(/(\s+)/)
    .map(function(part) {
      if (/^\s+$/.test(part)) {
        return part;
      }

      return titleCaseNameToken_(part);
    })
    .join('');

  return fixNameSuffixes_(titleCased);
}

function titleCaseNameToken_(token) {
  if (!token) {
    return '';
  }

  const abbreviations = {
    'asst.': 'Asst.',
    'assoc.': 'Assoc.',
    'prof.': 'Prof.',
    'dr.': 'Dr.',
    'engr.': 'Engr.',
    'for.': 'For.',
    'emer.': 'Emer.',
    'univ.': 'Univ.',
    'inst.': 'Inst.'
  };
  const lowercaseParticles = {
    'de': true,
    'del': true,
    'dela': true,
    'de la': true,
    'da': true,
    'das': true,
    'dos': true,
    'van': true,
    'von': true
  };
  const normalized = token.toLowerCase();

  if (abbreviations[normalized]) {
    return abbreviations[normalized];
  }

  if (lowercaseParticles[normalized]) {
    return normalized;
  }

  if (/^[a-z]\.$/i.test(token)) {
    return token.charAt(0).toUpperCase() + '.';
  }

  return token
    .split(/([-'/().,])/)
    .map(function(part) {
      if (/[-'/().,]/.test(part) || part === '') {
        return part;
      }

      const normalizedPart = part.toLowerCase();
      if (abbreviations[normalizedPart]) {
        return abbreviations[normalizedPart];
      }
      if (/^[a-z]$/i.test(part)) {
        return part.toUpperCase();
      }

      const lower = part.toLowerCase();
      return lower.charAt(0).toUpperCase() + lower.slice(1);
    })
    .join('');
}

function fixNameSuffixes_(value) {
  return String(value || '')
    .replace(/\bJr\b/g, 'Jr')
    .replace(/\bSr\b/g, 'Sr')
    .replace(/\bIi\b/g, 'II')
    .replace(/\bIii\b/g, 'III')
    .replace(/\bIv\b/g, 'IV')
    .replace(/\bVi\b/g, 'VI');
}

function notifyUser_(message) {
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(message, 'GDocs Sync', 5);
  } catch (error) {
    Logger.log(message);
  }
}

function openDocumentByIdWithRetry_(docId, targetName) {
  return runDocumentOperationWithRetry_(
    'Open ' + (targetName || 'Google Doc') + ' (' + docId + ')',
    function() {
      return DocumentApp.openById(docId);
    }
  );
}

function saveAndCloseDocumentWithRetry_(doc, targetName) {
  return runDocumentOperationWithRetry_(
    'Save ' + (targetName || 'Google Doc'),
    function() {
      doc.saveAndClose();
    }
  );
}

function runDocumentOperationWithRetry_(label, operation) {
  const maxAttempts = 3;
  let lastError = null;

  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    try {
      return operation();
    } catch (error) {
      lastError = error;
      if (attempt < maxAttempts) {
        Utilities.sleep(1000 * attempt);
      }
    }
  }

  throw new Error(label + ' failed after ' + maxAttempts + ' attempts: ' + lastError.message);
}

function getRequestedSyncMode_(options) {
  if (options && options.forceRebuild) {
    return 'REBUILD';
  }

  if (options && options.forcePatch) {
    return 'PATCH_BY_SYNC_ID';
  }

  return CONFIG.SYNC_MODE;
}
