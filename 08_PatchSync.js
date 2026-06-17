function patchEmceeScriptBySyncId_(body, section, rows, context) {
  const groups = buildEmceeGroups_(rows);
  const expectedStudents = flattenEmceeStudents_(groups);
  const existing = scanExistingSyncRows_(body, section);
  const summary = {
    updated: 0,
    unchanged: 0
  };

  if (!expectedStudents.length || !Object.keys(existing.rowsById).length) {
    return false;
  }

  if (!canPatchExistingStudentSequence_(existing.orderRecords, expectedStudents)) {
    logAction_(
      'SYNC_PATCH_FALLBACK',
      context,
      'Student Sync ID sequence changed. Rebuilding output to preserve Sheet order and remove empty groups.'
    );
    return false;
  }

  expectedStudents.forEach(function(student) {
    if (!student.syncId) {
      return;
    }

    const existingRow = existing.rowsById[student.syncId];
    if (existingRow) {
      if (updateExistingStudentRow_(existingRow, student)) {
        summary.updated++;
      } else {
        summary.unchanged++;
      }
    }
  });

  updateExistingGroupCounts_(body, section, groups);
  logAction_(
    'SYNC_PATCH',
    context,
    'Patch sync completed. Updated: ' + summary.updated +
      ', Unchanged: ' + summary.unchanged + '.'
  );

  return true;
}

function canPatchExistingStudentSequence_(existingRecords, expectedStudents) {
  const expectedRecords = expectedStudents.map(function(student) {
    return {
      syncId: student.syncId,
      groupKey: makeGroupKey_(student.term, student.degree)
    };
  });
  const expectedIds = expectedRecords.map(function(record) { return record.syncId; });
  const existingIds = existingRecords.map(function(record) { return record.syncId; });

  if (expectedIds.some(function(syncId) { return !syncId; })) {
    return false;
  }

  if (!hasUniqueValues_(expectedIds) || !hasUniqueValues_(existingIds)) {
    return false;
  }

  if (existingIds.length !== expectedIds.length) {
    return false;
  }

  for (let i = 0; i < expectedIds.length; i++) {
    if (
      existingRecords[i].syncId !== expectedRecords[i].syncId ||
      existingRecords[i].groupKey !== expectedRecords[i].groupKey
    ) {
      return false;
    }
  }

  return true;
}

function hasUniqueValues_(values) {
  const seen = {};

  for (let i = 0; i < values.length; i++) {
    if (seen[values[i]]) {
      return false;
    }
    seen[values[i]] = true;
  }

  return true;
}

function flattenEmceeStudents_(groups) {
  const students = [];
  let autoStudentNumber = 1;

  groups.forEach(function(termGroup) {
    termGroup.degrees.forEach(function(degreeGroup) {
      degreeGroup.students.forEach(function(student) {
        students.push({
          syncId: student.syncId,
          number: student.number || autoStudentNumber,
          term: termGroup.term,
          degree: degreeGroup.degree,
          lines: student.lines,
          textColor: student.textColor
        });
        autoStudentNumber++;
      });
    });
  });

  return students;
}

function scanExistingSyncRows_(body, section) {
  const rowsById = {};
  const orderRecords = [];
  let currentTerm = '';
  let currentDegree = '';
  let pendingHeading = '';
  let previousSignificantWasHeading = false;

  for (let i = section.startIndex + 1; i < section.endIndex; i++) {
    const child = body.getChild(i);
    const type = child.getType();

    if (type === DocumentApp.ElementType.PARAGRAPH) {
      const text = child.asParagraph().getText().trim();
      if (text) {
        if (pendingHeading && previousSignificantWasHeading) {
          currentTerm = pendingHeading;
        }
        pendingHeading = stripHeadingCount_(text);
        previousSignificantWasHeading = true;
      }
      continue;
    }

    if (type !== DocumentApp.ElementType.TABLE) {
      continue;
    }

    currentDegree = pendingHeading;
    scanTableRowsForSyncIds_(child.asTable(), rowsById, orderRecords, currentTerm, currentDegree);
    previousSignificantWasHeading = false;
  }

  return {
    rowsById: rowsById,
    orderRecords: orderRecords
  };
}

function scanTableRowsForSyncIds_(table, rowsById, orderRecords, term, degree) {
  for (let rowIndex = 0; rowIndex < table.getNumRows(); rowIndex++) {
    const row = table.getRow(rowIndex);
    if (row.getNumCells() < 2) {
      continue;
    }

    const nameCell = row.getCell(1);
    const syncId = extractSyncIdFromText_(nameCell.getText());
    if (!syncId) {
      continue;
    }

    rowsById[syncId] = {
      row: row,
      numberCell: row.getCell(0),
      nameCell: nameCell
    };
    orderRecords.push({
      syncId: syncId,
      groupKey: makeGroupKey_(term, degree)
    });
  }
}

function updateExistingStudentRow_(existingRow, student) {
  const expectedNumber = String(student.number || '');
  const expectedText = student.lines.map(getStudentLineText_).join('\n');
  const currentText = existingRow.nameCell.getText();
  let changed = false;

  if (existingRow.numberCell.getText() !== expectedNumber) {
    existingRow.numberCell.setText(expectedNumber);
    styleEmceeStudentNumberCell_(existingRow.numberCell, student.textColor);
    changed = true;
  }
  if (getTextColorAt_(existingRow.numberCell, 0) !== (student.textColor || CONFIG.TEXT_COLOR)) {
    styleEmceeStudentNumberCell_(existingRow.numberCell, student.textColor);
    changed = true;
  }

  if (currentText === expectedText) {
    return changed;
  }

  existingRow.nameCell.setText(expectedText);
  styleEmceeStudentNameCell_(existingRow.nameCell, student.lines, student.textColor);
  return true;
}

function updateExistingGroupCounts_(body, section, groups) {
  const termCounts = {};
  const degreeCounts = {};

  groups.forEach(function(termGroup) {
    termCounts[normalizeKey_(termGroup.term)] = termGroup.count;
    termGroup.degrees.forEach(function(degreeGroup) {
      degreeCounts[makeGroupKey_(termGroup.term, degreeGroup.degree)] =
        degreeGroup.students.length;
    });
  });

  let currentTerm = '';
  for (let i = section.startIndex + 1; i < section.endIndex; i++) {
    const child = body.getChild(i);
    if (child.getType() !== DocumentApp.ElementType.PARAGRAPH) {
      continue;
    }

    const text = child.asParagraph().getText().trim();
    if (!text) {
      continue;
    }

    const cleanHeading = stripHeadingCount_(text);
    const termKey = normalizeKey_(cleanHeading);
    if (termCounts[termKey] !== undefined) {
      currentTerm = cleanHeading;
      child.asParagraph().setText(cleanHeading + ' (' + termCounts[termKey] + ')');
      styleExistingEmceeHeading_(child.asParagraph(), {
        bold: true,
        italic: false,
        alignment: DocumentApp.HorizontalAlignment.CENTER
      });
      continue;
    }

    const degreeKey = makeGroupKey_(currentTerm, cleanHeading);
    if (degreeCounts[degreeKey] !== undefined) {
      child.asParagraph().setText(cleanHeading + ' (' + degreeCounts[degreeKey] + ')');
      styleExistingEmceeHeading_(child.asParagraph(), {
        bold: true,
        italic: true,
        alignment: DocumentApp.HorizontalAlignment.LEFT
      });
    }
  }
}

function styleExistingEmceeHeading_(paragraph, options) {
  paragraph
    .setFontFamily(CONFIG.EMCEE_FONT_FAMILY)
    .setFontSize(CONFIG.EMCEE_FONT_SIZE)
    .setForegroundColor(CONFIG.TEXT_COLOR)
    .setBold(Boolean(options.bold))
    .setItalic(Boolean(options.italic))
    .setAlignment(options.alignment);
}

function getSyncIdMarker_(syncId) {
  return '{{SYNC_ID:' + syncId + '}}';
}

function extractSyncIdFromText_(text) {
  const match = String(text || '').match(/\{\{SYNC_ID:([^}]+)\}\}/);
  return match ? match[1].trim() : '';
}

function stripHeadingCount_(text) {
  return String(text || '').replace(/\s+\(\d+\)\s*$/, '').trim();
}

function makeGroupKey_(term, degree) {
  return normalizeKey_(term) + '||' + normalizeKey_(degree);
}
