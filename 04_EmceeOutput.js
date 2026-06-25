function insertEmceeScriptTable_(body, insertIndex, rows, target) {
  const groups = buildEmceeGroups_(rows, target);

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

function buildEmceeGroups_(rows, target) {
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
      lines: buildEmceeStudentLines_(row, headerMap, target),
      textColor: getStudentTextColor_(row, headerMap, target),
      rowBackgroundColor: getStudentRowBackgroundColor_(row, headerMap, target)
    });
    termGroup.count++;
  });

  return termGroups;
}

function buildEmceeStudentLines_(row, headerMap, target) {
  const columns = CONFIG.EMCEE_COLUMNS;
  const lines = [];
  let fullname = getValueByHeader_(row, headerMap, columns.FULLNAME);
  const phonetic = getValueByHeader_(row, headerMap, columns.PHONETIC);
  const stream = getValueByHeader_(row, headerMap, columns.STREAM);
  const finalAwards = getValueByConfiguredHeader_(row, headerMap, columns.FINAL_AWARDS);
  const dostScholarshipAwards = getValueByConfiguredHeader_(row, headerMap, columns.DOST_SCHOLARSHIP_AWARDS);
  const orgAwards = getValueByConfiguredHeader_(row, headerMap, columns.ORG_AWARDS);
  const additionalAwardsList = getCombinedValuesByHeaders_(row, headerMap, getAdditionalAwardsColumnForTarget_(target));
  let adviser = getValueByConfiguredHeader_(row, headerMap, columns.ADVISER);
  let coAdviser = getValueByConfiguredHeader_(row, headerMap, columns.CO_ADVISER);
  const streamColor = getStreamTextColor_(row, headerMap);
  const syncId = getValueByHeader_(row, headerMap, columns.SYNC_ID);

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

  if (isTargetColumnVisible_(getTargetKey_(target), 'PHONETIC') && phonetic) {
    lines.push(createStudentLine_(phonetic, CONFIG.PHONETIC_TEXT_COLOR));
  }

  if (!CONFIG.INCLUDE_STUDENT_DETAIL_LINES) {
    return lines.length ? lines : [''];
  }

  if (isTargetColumnVisible_(getTargetKey_(target), 'STREAM') && stream) {
    lines.push(createStudentLine_(stream, streamColor));
  }

  if (isTargetColumnVisible_(getTargetKey_(target), 'FINAL_AWARDS') && finalAwards) {
    lines.push(createStudentLine_(finalAwards, '', true));
  }

  if (isTargetColumnVisible_(getTargetKey_(target), 'DOST_SCHOLARSHIP_AWARDS') && dostScholarshipAwards) {
    lines.push(createStudentLine_(dostScholarshipAwards));
  }

  if (isTargetColumnVisible_(getTargetKey_(target), 'ADDITIONAL_AWARDS') && additionalAwardsList.length) {
    additionalAwardsList.forEach(function(award) {
      lines.push(createStudentLine_(award));
    });
  }

  if (isTargetColumnVisible_(getTargetKey_(target), 'ORG_AWARDS') && orgAwards) {
    lines.push(createStudentLine_(orgAwards));
  }

  if (isTargetColumnVisible_(getTargetKey_(target), 'ADVISER') && adviser) {
    lines.push(createStudentLine_('Adviser: ' + adviser));
  }

  if (isTargetColumnVisible_(getTargetKey_(target), 'CO_ADVISER') && coAdviser) {
    lines.push(createStudentLine_('Co-adviser: ' + coAdviser));
  }

  addSpacerLineForSingleVisibleDetail_(lines);

  return lines.length ? lines : [''];
}

function getAdditionalAwardsColumnForTarget_(target) {
  return getTargetKey_(target) === 'SLIDE_DECK'
    ? CONFIG.EMCEE_COLUMNS.SLIDE_DECK_ADDITIONAL_AWARDS
    : CONFIG.EMCEE_COLUMNS.ADDITIONAL_AWARDS;
}

function addSpacerLineForSingleVisibleDetail_(lines) {
  const visibleLines = lines.filter(function(line) {
    return !line.hidden && getStudentLineText_(line).trim() !== '';
  });

  if (visibleLines.length === 1) {
    lines.push(createStudentLine_(''));
  }
}

function createStudentLine_(text, color, italic, hidden) {
  return {
    text: text,
    color: color || '',
    italic: Boolean(italic),
    hidden: Boolean(hidden)
  };
}

function getStudentTextColor_(row, headerMap, target) {
  if (isPrivateRowHighlightEnabledForTarget_(target) && isPublishInfoDenied_(row, headerMap)) {
    return CONFIG.PRIVATE_ROW_TEXT_COLOR;
  }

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

function getStudentRowBackgroundColor_(row, headerMap, target) {
  return isPrivateRowHighlightEnabledForTarget_(target) && isPublishInfoDenied_(row, headerMap)
    ? CONFIG.PRIVATE_ROW_BACKGROUND_COLOR
    : '';
}

function isPrivateRowHighlightEnabledForTarget_(target) {
  return isTargetPrivateRowHighlightEnabled_(getTargetKey_(target));
}

function isPublishInfoDenied_(row, headerMap) {
  const value = getValueByConfiguredHeader_(
    row,
    headerMap,
    CONFIG.EMCEE_COLUMNS.PUBLISH_INFO_CONSENT
  );
  return isPublishInfoDeniedValue_(value);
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

  setCellWidth_(numberCell, CONFIG.EMCEE_NUMBER_COLUMN_WIDTH);
  setCellWidth_(nameCell, CONFIG.EMCEE_NAME_COLUMN_WIDTH);
  styleStudentEmceeRow_(numberCell, nameCell, student);
}

function styleStudentEmceeRow_(numberCell, nameCell, student) {
  const textColor = student.textColor || CONFIG.TEXT_COLOR;
  const backgroundColor = student.rowBackgroundColor || CONFIG.EMCEE_ROW_BACKGROUND_COLOR;
  styleEmceeCell_(numberCell, {
    bold: false,
    italic: false,
    alignment: DocumentApp.HorizontalAlignment.CENTER,
    textColor: textColor,
    backgroundColor: backgroundColor
  });
  styleEmceeCell_(nameCell, {
    bold: false,
    italic: false,
    alignment: DocumentApp.HorizontalAlignment.LEFT,
    textColor: textColor,
    backgroundColor: backgroundColor
  });
  applyStudentLineStyles_(
    nameCell,
    student.lines,
    student.textColor,
    Boolean(student.rowBackgroundColor),
    backgroundColor
  );
}

function getStudentLineText_(line) {
  if (typeof line === 'string') {
    return line;
  }

  return line.text || '';
}

function applyStudentLineStyles_(cell, lines, baseColor, forceBaseColor, hiddenColor) {
  const text = cell.editAsText();
  let start = 0;

  lines.forEach(function(line) {
    const lineText = getStudentLineText_(line);
    const end = start + lineText.length - 1;
    const color = forceBaseColor
      ? (baseColor || CONFIG.TEXT_COLOR)
      : ((typeof line === 'string' ? '' : line.color) || baseColor || CONFIG.TEXT_COLOR);
    const italic = typeof line === 'string' ? false : Boolean(line.italic);
    const hidden = typeof line === 'string' ? false : Boolean(line.hidden);

    if (lineText && end >= start) {
      text.setForegroundColor(start, end, hidden ? (hiddenColor || '#ffffff') : color);
      text.setItalic(start, end, italic);
      if (hidden) {
        text.setFontSize(start, end, 1);
      }
    }

    start += lineText.length + 1;
  });
}
