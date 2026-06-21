function patchEmceeScriptBySyncId_(body, section, rows, context, target) {
  const groups = buildEmceeGroups_(rows, target);
  const expectedStudents = flattenEmceeStudents_(groups);
  const expectedById = mapExpectedStudentsById_(expectedStudents);
  const existing = scanExistingSyncRows_(body, section);
  const summary = {
    added: 0,
    updated: 0,
    deleted: 0,
    unchanged: 0
  };

  if (!expectedStudents.length || !Object.keys(existing.rowsById).length) {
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
      return;
    }

    const table = findExistingDegreeTable_(existing, student.term, student.degree);
    if (table) {
      appendStudentEmceeRow_(table, student.number, student);
      summary.added++;
    }
  });

  summary.added += appendMissingGroups_(body, section, groups, existing, expectedById);

  summary.deleted = removeDeletedStudentRows_(existing.rowsById, expectedStudents);
  updateExistingGroupCounts_(body, section, groups);
  logAction_(
    'SYNC_PATCH',
    context,
    'Patch sync completed. Added: ' + summary.added +
      ', Updated: ' + summary.updated +
      ', Deleted: ' + summary.deleted +
      ', Unchanged: ' + summary.unchanged + '.'
  );

  return true;
}

function mapExpectedStudentsById_(students) {
  const result = {};

  students.forEach(function(student) {
    if (student.syncId) {
      result[student.syncId] = student;
    }
  });

  return result;
}

function appendMissingGroups_(body, section, groups, existing, expectedById) {
  let insertIndex = section.endIndex;
  let addedCount = 0;

  groups.forEach(function(termGroup) {
    let termHeadingInserted = false;

    termGroup.degrees.forEach(function(degreeGroup) {
      const groupKey = makeGroupKey_(termGroup.term, degreeGroup.degree);
      if (findExistingDegreeTable_(existing, termGroup.term, degreeGroup.degree)) {
        return;
      }
      if (degreeGroupHasExistingStudent_(degreeGroup, existing.rowsById)) {
        return;
      }

      if (!termHeadingInserted && !hasExistingTermHeading_(body, section, termGroup.term)) {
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
        termHeadingInserted = true;
      }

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
        const expectedStudent = expectedById[student.syncId] || student;
        appendStudentEmceeRow_(table, expectedStudent.number, expectedStudent);
        addedCount++;
      });

      table.getRow(0).removeFromParent();
      existing.tablesByGroup[groupKey] = table;
      existing.tablesByDegree[normalizeKey_(degreeGroup.degree)] = table;
      insertIndex = insertEmceeSpacer_(body, insertIndex);
    });
  });

  return addedCount;
}

function degreeGroupHasExistingStudent_(degreeGroup, rowsById) {
  return degreeGroup.students.some(function(student) {
    return student.syncId && rowsById[student.syncId];
  });
}

function hasExistingTermHeading_(body, section, term) {
  const termKey = normalizeKey_(term);

  for (let i = section.startIndex + 1; i < section.endIndex; i++) {
    const child = body.getChild(i);
    if (child.getType() !== DocumentApp.ElementType.PARAGRAPH) {
      continue;
    }

    if (normalizeKey_(stripHeadingCount_(child.asParagraph().getText())) === termKey) {
      return true;
    }
  }

  return false;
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
  const tablesByGroup = {};
  const tablesByDegree = {};
  const duplicateDegrees = {};
  let currentTerm = '';
  let currentDegree = '';

  for (let i = section.startIndex + 1; i < section.endIndex; i++) {
    const child = body.getChild(i);
    const type = child.getType();

    if (type === DocumentApp.ElementType.PARAGRAPH) {
      const text = child.asParagraph().getText().trim();
      if (text) {
        const cleanHeading = stripHeadingCount_(text);
        const nextType = getNextSignificantChildType_(body, section, i);

        if (nextType === DocumentApp.ElementType.TABLE) {
          currentDegree = cleanHeading;
        } else if (nextType === DocumentApp.ElementType.PARAGRAPH) {
          currentTerm = cleanHeading;
        }
      }
      continue;
    }

    if (type !== DocumentApp.ElementType.TABLE) {
      continue;
    }

    tablesByGroup[makeGroupKey_(currentTerm, currentDegree)] = child.asTable();
    const degreeKey = normalizeKey_(currentDegree);
    if (tablesByDegree[degreeKey]) {
      duplicateDegrees[degreeKey] = true;
    } else {
      tablesByDegree[degreeKey] = child.asTable();
    }
    scanTableRowsForSyncIds_(child.asTable(), rowsById);
  }

  return {
    rowsById: rowsById,
    tablesByGroup: tablesByGroup,
    tablesByDegree: tablesByDegree,
    duplicateDegrees: duplicateDegrees
  };
}

function getNextSignificantChildType_(body, section, currentIndex) {
  for (let i = currentIndex + 1; i < section.endIndex; i++) {
    const child = body.getChild(i);
    const type = child.getType();

    if (type === DocumentApp.ElementType.PARAGRAPH) {
      if (child.asParagraph().getText().trim()) {
        return type;
      }
      continue;
    }

    if (type === DocumentApp.ElementType.TABLE) {
      return type;
    }
  }

  return null;
}

function findExistingDegreeTable_(existing, term, degree) {
  const groupTable = existing.tablesByGroup[makeGroupKey_(term, degree)];
  if (groupTable) {
    return groupTable;
  }

  const degreeKey = normalizeKey_(degree);
  if (!existing.duplicateDegrees[degreeKey]) {
    return existing.tablesByDegree[degreeKey] || null;
  }

  return null;
}

function scanTableRowsForSyncIds_(table, rowsById) {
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
  }
}

function updateExistingStudentRow_(existingRow, student) {
  const expectedNumber = String(student.number || '');
  const expectedText = student.lines.map(getStudentLineText_).join('\n');
  const currentText = existingRow.nameCell.getText();
  let changed = false;

  if (existingRow.numberCell.getText() !== expectedNumber) {
    existingRow.numberCell.setText(expectedNumber);
    setCellWidth_(existingRow.numberCell, CONFIG.EMCEE_NUMBER_COLUMN_WIDTH);
    styleEmceeCell_(existingRow.numberCell, {
      bold: false,
      italic: false,
      alignment: DocumentApp.HorizontalAlignment.CENTER
    });
    changed = true;
  }

  if (currentText === expectedText) {
    return changed;
  }

  existingRow.nameCell.setText(expectedText);
  setCellWidth_(existingRow.nameCell, CONFIG.EMCEE_NAME_COLUMN_WIDTH);
  styleEmceeCell_(existingRow.nameCell, {
    bold: false,
    italic: false,
    alignment: DocumentApp.HorizontalAlignment.LEFT,
    textColor: student.textColor || CONFIG.TEXT_COLOR
  });
  applyStudentLineStyles_(existingRow.nameCell, student.lines, student.textColor);
  return true;
}

function removeDeletedStudentRows_(rowsById, expectedStudents) {
  const expectedIds = {};
  let deletedCount = 0;
  expectedStudents.forEach(function(student) {
    if (student.syncId) {
      expectedIds[student.syncId] = true;
    }
  });

  Object.keys(rowsById).forEach(function(syncId) {
    if (!expectedIds[syncId]) {
      rowsById[syncId].row.removeFromParent();
      deletedCount++;
    }
  });

  return deletedCount;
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
