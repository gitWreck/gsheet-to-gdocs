function insertEmceeScriptTable_(body, insertIndex, rows) {
  const groups = buildEmceeGroups_(rows);

  if (!groups.length) {
    const emptyParagraph = body.insertParagraph(insertIndex++, 'No student records found.');
    emptyParagraph
      .setFontFamily(CONFIG.EMCEE_FONT_FAMILY)
      .setFontSize(CONFIG.EMCEE_FONT_SIZE)
      .setForegroundColor(CONFIG.TEXT_COLOR)
      .setItalic(true);
    return insertIndex;
  }

  let autoStudentNumber = 1;

  groups.forEach(function(termGroup) {
    insertIndex = insertEmceeHeading_(
      body,
      insertIndex,
      termGroup.term + ' (' + termGroup.count + ')',
      {
        bold: true,
        italic: false,
        alignment: DocumentApp.HorizontalAlignment.CENTER
      }
    );

    termGroup.degrees.forEach(function(degreeGroup) {
      insertIndex = insertEmceeHeading_(
        body,
        insertIndex,
        degreeGroup.degree + ' (' + degreeGroup.students.length + ')',
        {
          bold: true,
          italic: true,
          alignment: DocumentApp.HorizontalAlignment.LEFT
        }
      );

      const table = body.insertTable(insertIndex++);
      const seedRow = table.appendTableRow();
      seedRow.appendTableCell('');
      seedRow.appendTableCell('');

      degreeGroup.students.forEach(function(student) {
        const studentNumber = student.number || autoStudentNumber;
        appendStudentEmceeRow_(table, studentNumber, student);
        autoStudentNumber++;
      });

      table.getRow(0).removeFromParent();
      insertIndex = insertEmceeSpacer_(body, insertIndex);
    });

    insertIndex = insertEmceeSpacer_(body, insertIndex);
  });

  return insertIndex;
}

function buildEmceeGroups_(rows) {
  if (!rows || rows.length < 2) {
    return [];
  }

  const headers = rows[0];
  const headerMap = getHeaderMap_(headers);
  const termGroups = [];
  const termLookup = {};

  rows.slice(1).forEach(function(row) {
    const fullname = getValueByHeader_(row, headerMap, CONFIG.EMCEE_COLUMNS.FULLNAME);
    if (!fullname) {
      return;
    }

    const term = getValueByHeader_(row, headerMap, CONFIG.EMCEE_COLUMNS.TERM);
    const degree = getValueByHeader_(row, headerMap, CONFIG.EMCEE_COLUMNS.DEGREE);
    if (!term || !degree) {
      return;
    }

    const termKey = normalizeKey_(term);
    const degreeKey = normalizeKey_(degree);

    if (!termLookup[termKey]) {
      termLookup[termKey] = {
        term: term,
        count: 0,
        degrees: [],
        degreeLookup: {}
      };
      termGroups.push(termLookup[termKey]);
    }

    const termGroup = termLookup[termKey];
    if (!termGroup.degreeLookup[degreeKey]) {
      termGroup.degreeLookup[degreeKey] = {
        degree: degree,
        students: []
      };
      termGroup.degrees.push(termGroup.degreeLookup[degreeKey]);
    }

    termGroup.degreeLookup[degreeKey].students.push({
      syncId: getValueByHeader_(row, headerMap, CONFIG.EMCEE_COLUMNS.SYNC_ID),
      number: getValueByHeader_(row, headerMap, CONFIG.EMCEE_COLUMNS.NUMBER),
      lines: buildEmceeStudentLines_(row, headerMap, degree),
      textColor: getStudentTextColor_(row, headerMap)
    });
    termGroup.count++;
  });

  return termGroups;
}

function buildEmceeStudentLines_(row, headerMap, degree) {
  const columns = CONFIG.EMCEE_COLUMNS;
  const lines = [];
  let fullname = getValueByHeader_(row, headerMap, columns.FULLNAME);
  const rawFullname = fullname;
  const phonetic = getValueByHeader_(row, headerMap, columns.PHONETIC);
  const stream = getValueByHeader_(row, headerMap, columns.STREAM);
  const honor = getValueByHeader_(row, headerMap, columns.HONOR);
  let adviser = getValueByHeader_(row, headerMap, columns.ADVISER);
  let coAdviser = getValueByHeader_(row, headerMap, columns.CO_ADVISER);
  const streamColor = getStreamTextColor_(row, headerMap);
  const syncId = getValueByHeader_(row, headerMap, columns.SYNC_ID);
  const hideAdvisers = shouldHideAdvisersForDegree_(degree);

  if (syncId) {
    lines.push(createStudentLine_(getSyncIdMarker_(syncId), '', false, true));
  }

  if (isTitleCaseStudentNamesEnabled_()) {
    fullname = toSmartTitleCaseName_(fullname);
  }

  if (isTitleCaseAdviserNamesEnabled_()) {
    adviser = toSmartTitleCaseName_(adviser);
    coAdviser = toSmartTitleCaseName_(coAdviser);
  }

  if (fullname) {
    lines.push(createStudentLine_(fullname));
  }

  if (isIncludePhoneticSpellingEnabled_() && phonetic) {
    lines.push(createStudentLine_(
      phonetic,
      CONFIG.PHONETIC_TEXT_COLOR
    ));
  }

  if (!CONFIG.INCLUDE_STUDENT_DETAIL_LINES) {
    return lines.length ? lines : [''];
  }

  if ((CONFIG.INCLUDE_STREAM_LINE || streamColor) && stream) {
    lines.push(createStudentLine_(stream, streamColor));
  }

  if (CONFIG.INCLUDE_HONOR_LINE && honor) {
    formatHonorOrAwardLines_(honor).forEach(function(honorLine) {
      lines.push(createStudentLine_(honorLine, '', true));
    });
  }

  if (!hideAdvisers && CONFIG.INCLUDE_ADVISER_LINE && adviser) {
    lines.push(createStudentLine_('Adviser: ' + adviser));
  }

  if (!hideAdvisers && CONFIG.INCLUDE_CO_ADVISER_LINE && coAdviser) {
    lines.push(createStudentLine_('Co-adviser: ' + coAdviser));
  }

  return lines.length ? lines : [''];
}

function shouldHideAdvisersForDegree_(degree) {
  if (!isHideAscfCifAdvisersEnabled_()) {
    return false;
  }

  const normalizedDegree = normalizeKey_(degree);
  return CONFIG.HIDE_ADVISER_DEGREE_KEYWORDS.some(function(keyword) {
    return normalizedDegree.indexOf(normalizeKey_(keyword)) !== -1;
  });
}

function formatHonorOrAward_(value) {
  const text = String(value || '').trim();
  const normalized = normalizeKey_(text);
  const latinHonors = [
    'cum laude',
    'magna cum laude',
    'summa cum laude'
  ];

  if (!text || /^recipient,/i.test(text)) {
    return text;
  }

  if (latinHonors.indexOf(normalized) !== -1) {
    return text;
  }

  if (normalized.indexOf('award') !== -1 || normalized.indexOf('faculty') !== -1) {
    return 'Recipient, ' + text;
  }

  return text;
}

function formatHonorOrAwardLines_(value) {
  return String(value || '')
    .split(/[;\n\r]+/)
    .map(formatHonorOrAward_)
    .filter(function(text) {
      return text;
    });
}

function createStudentLine_(text, color, italic, hidden) {
  return {
    text: text,
    color: color || '',
    italic: Boolean(italic),
    hidden: Boolean(hidden)
  };
}

function getStudentTextColor_(row, headerMap) {
  const status = getValueByConfiguredHeader_(
    row,
    headerMap,
    CONFIG.EMCEE_COLUMNS.ATTENDANCE_STATUS
  );

  if (isNotAttendingStatus_(status)) {
    return CONFIG.NOT_ATTENDING_TEXT_COLOR;
  }

  return '';
}

function getStreamTextColor_(row, headerMap) {
  const explicitColor = getValueByConfiguredHeader_(
    row,
    headerMap,
    CONFIG.EMCEE_COLUMNS.STREAM_COLOR
  );
  if (explicitColor) {
    return normalizeColorValue_(explicitColor);
  }

  const showStreamColor = getValueByConfiguredHeader_(
    row,
    headerMap,
    CONFIG.EMCEE_COLUMNS.SHOW_STREAM_COLOR
  );
  if (isTruthyMarker_(showStreamColor)) {
    return CONFIG.DEFAULT_STREAM_TEXT_COLOR;
  }

  return '';
}

function isNotAttendingStatus_(value) {
  const normalized = normalizeKey_(value);
  if (!normalized) {
    return false;
  }

  return CONFIG.NOT_ATTENDING_VALUES.some(function(status) {
    return normalized === normalizeKey_(status);
  });
}

function insertEmceeHeading_(body, insertIndex, text, options) {
  const paragraph = body.insertParagraph(insertIndex++, text);
  paragraph
    .setFontFamily(CONFIG.EMCEE_FONT_FAMILY)
    .setFontSize(CONFIG.EMCEE_FONT_SIZE)
    .setForegroundColor(CONFIG.TEXT_COLOR)
    .setBold(Boolean(options.bold))
    .setItalic(Boolean(options.italic))
    .setAlignment(options.alignment);

  return insertIndex;
}

function insertEmceeSpacer_(body, insertIndex) {
  const paragraph = body.insertParagraph(insertIndex++, '');
  paragraph
    .setFontFamily(CONFIG.EMCEE_FONT_FAMILY)
    .setFontSize(CONFIG.EMCEE_FONT_SIZE)
    .setForegroundColor(CONFIG.TEXT_COLOR);

  return insertIndex;
}

function appendStudentEmceeRow_(table, number, student) {
  const row = table.appendTableRow();
  const numberCell = row.appendTableCell(String(number));
  const lineTexts = student.lines.map(function(line) {
    return getStudentLineText_(line);
  });
  const nameCell = row.appendTableCell(lineTexts.join('\n'));

  styleEmceeStudentNumberCell_(numberCell, student.textColor);
  styleEmceeStudentNameCell_(nameCell, student.lines, student.textColor);
}

function getStudentLineText_(line) {
  if (typeof line === 'string') {
    return line;
  }

  return line.text || '';
}

function applyStudentLineStyles_(cell, lines, baseColor) {
  const text = cell.editAsText();
  let start = 0;

  lines.forEach(function(line) {
    const lineText = getStudentLineText_(line);
    const end = start + lineText.length - 1;
    const color = baseColor || (typeof line === 'string' ? '' : line.color) || CONFIG.TEXT_COLOR;
    const italic = typeof line === 'string' ? false : Boolean(line.italic);
    const hidden = typeof line === 'string' ? false : Boolean(line.hidden);

    if (lineText && end >= start) {
      text.setForegroundColor(start, end, hidden ? '#ffffff' : color);
      text.setItalic(start, end, italic);
      if (hidden) {
        text.setFontSize(start, end, 1);
      }
    }

    start += lineText.length + 1;
  });
}
