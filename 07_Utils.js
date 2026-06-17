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

function isHideAscfCifAdvisersEnabled_() {
  return getBooleanProperty_(
    'HIDE_ASCF_CIF_ADVISERS',
    CONFIG.HIDE_ASCF_CIF_ADVISERS_DEFAULT
  );
}

function isIncludePhoneticSpellingEnabled_() {
  return getBooleanProperty_(
    'INCLUDE_PHONETIC_SPELLING',
    CONFIG.INCLUDE_PHONETIC_SPELLING_DEFAULT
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

function formatOnOff_(value) {
  return value ? 'ON' : 'OFF';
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

function getRequestedSyncMode_(options) {
  if (options && options.forceRebuild) {
    return 'REBUILD';
  }

  if (options && options.forcePatch) {
    return 'PATCH_BY_SYNC_ID';
  }

  return CONFIG.SYNC_MODE;
}
