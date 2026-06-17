function insertRawTable_(body, insertIndex, rows) {
  const safeRows = ensureUsableRows_(rows);
  const table = body.insertTable(insertIndex++, safeRows);
  formatStudentTable_(table);

  if (CONFIG.INCLUDE_EMPTY_MESSAGE && safeRows.length === 1) {
    const paragraph = body.insertParagraph(insertIndex++, 'No student records found.');
    paragraph
      .setFontFamily(CONFIG.FONT_FAMILY)
      .setFontSize(CONFIG.BODY_FONT_SIZE)
      .setForegroundColor(CONFIG.TEXT_COLOR)
      .setItalic(true);
  }

  return insertIndex;
}

function formatStudentTable_(table) {
  const rowCount = table.getNumRows();

  for (let rowIndex = 0; rowIndex < rowCount; rowIndex++) {
    const row = table.getRow(rowIndex);
    const cellCount = row.getNumCells();

    for (let cellIndex = 0; cellIndex < cellCount; cellIndex++) {
      const cell = row.getCell(cellIndex);
      cell.setPaddingTop(3);
      cell.setPaddingBottom(3);
      cell.setPaddingLeft(4);
      cell.setPaddingRight(4);

      const text = cell.editAsText();
      text.setFontFamily(CONFIG.FONT_FAMILY);
      text.setForegroundColor(CONFIG.TEXT_COLOR);
      text.setFontSize(
        rowIndex === 0 ? CONFIG.HEADER_FONT_SIZE : CONFIG.BODY_FONT_SIZE
      );
      text.setBold(rowIndex === 0);

      for (let childIndex = 0; childIndex < cell.getNumChildren(); childIndex++) {
        const child = cell.getChild(childIndex);
        if (child.getType() === DocumentApp.ElementType.PARAGRAPH) {
          child.asParagraph().setAlignment(
            rowIndex === 0
              ? DocumentApp.HorizontalAlignment.CENTER
              : DocumentApp.HorizontalAlignment.LEFT
          );
        }
      }

      if (rowIndex === 0) {
        cell.setBackgroundColor(CONFIG.HEADER_BACKGROUND);
      }
    }
  }
}

function styleEmceeCell_(cell, options) {
  cell.setPaddingTop(2);
  cell.setPaddingBottom(2);
  cell.setPaddingLeft(4);
  cell.setPaddingRight(4);

  const text = cell.editAsText();
  text.setFontFamily(CONFIG.EMCEE_FONT_FAMILY);
  text.setFontSize(CONFIG.EMCEE_FONT_SIZE);
  text.setForegroundColor(options.textColor || CONFIG.TEXT_COLOR);
  text.setBold(Boolean(options.bold));
  text.setItalic(Boolean(options.italic));

  for (let childIndex = 0; childIndex < cell.getNumChildren(); childIndex++) {
    const child = cell.getChild(childIndex);
    if (child.getType() === DocumentApp.ElementType.PARAGRAPH) {
      child.asParagraph().setAlignment(options.alignment);
    }
  }
}

function styleEmceeStudentNumberCell_(cell, textColor) {
  setCellWidth_(cell, CONFIG.EMCEE_NUMBER_COLUMN_WIDTH);
  styleEmceeCell_(cell, {
    bold: false,
    italic: false,
    alignment: DocumentApp.HorizontalAlignment.CENTER,
    textColor: textColor || CONFIG.TEXT_COLOR
  });
}

function styleEmceeStudentNameCell_(cell, lines, textColor) {
  setCellWidth_(cell, CONFIG.EMCEE_NAME_COLUMN_WIDTH);
  styleEmceeCell_(cell, {
    bold: false,
    italic: false,
    alignment: DocumentApp.HorizontalAlignment.LEFT,
    textColor: textColor || CONFIG.TEXT_COLOR
  });
  applyStudentLineStyles_(cell, lines, textColor);
}

function getTextColorAt_(cell, offset) {
  const text = cell.editAsText();
  if (!text.getText()) {
    return '';
  }

  return text.getForegroundColor(offset || 0);
}

function setCellWidth_(cell, width) {
  try {
    cell.setWidth(width);
  } catch (error) {
    Logger.log('Could not set table cell width: ' + error.message);
  }
}
