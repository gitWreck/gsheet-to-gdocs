function replaceContentBetweenMarkers_(body, startMarker, endMarker, rows, context, target, options) {
  options = options || {};
  let section = getMarkerSection_(body, startMarker, endMarker);

  if (!section || section.startIndex >= section.endIndex) {
    appendMarkerSection_(body, startMarker, endMarker);
    section = getMarkerSection_(body, startMarker, endMarker);
  }

  if (!section || section.startIndex >= section.endIndex) {
    throw new Error('Could not create a valid marker section in the Google Docs file.');
  }

  if (
    !options.forceRebuild &&
    getTargetOutputFormat_(target) === 'EMCEE_SCRIPT' &&
    (options.forcePatch || CONFIG.SYNC_MODE === 'PATCH_BY_SYNC_ID') &&
    patchEmceeScriptBySyncId_(body, section, rows, context, target)
  ) {
    return;
  }

  for (let i = section.endIndex - 1; i > section.startIndex; i--) {
    body.getChild(i).removeFromParent();
  }

  let insertIndex = section.startIndex + 1;

  if (CONFIG.INCLUDE_LAST_UPDATED) {
    insertIndex = insertLastUpdated_(body, insertIndex);
  }

  if (getTargetOutputFormat_(target) === 'EMCEE_SCRIPT') {
    insertIndex = insertEmceeScriptTable_(body, insertIndex, rows, target);
  } else {
    insertIndex = insertRawTable_(body, insertIndex, rows);
  }

  body.insertParagraph(insertIndex, '');
  logAction_('SYNC_REBUILD', context, 'Generated output was rebuilt.');
}

function insertLastUpdated_(body, insertIndex) {
  const timestamp = Utilities.formatDate(
    new Date(),
    CONFIG.TIMEZONE,
    'MMMM d, yyyy h:mm a'
  );
  const paragraph = body.insertParagraph(insertIndex++, 'Last updated: ' + timestamp);
  paragraph
    .setFontFamily(CONFIG.FONT_FAMILY)
    .setFontSize(CONFIG.BODY_FONT_SIZE)
    .setForegroundColor(CONFIG.TEXT_COLOR)
    .setItalic(true);
  body.insertParagraph(insertIndex++, '');

  return insertIndex;
}

function getMarkerSection_(body, startMarker, endMarker) {
  const startIndexes = findMarkerParagraphIndexes_(body, startMarker);
  const endIndexes = findMarkerParagraphIndexes_(body, endMarker);

  if (!startIndexes.length || !endIndexes.length) {
    return null;
  }

  for (let startPosition = 0; startPosition < startIndexes.length; startPosition++) {
    const startIndex = startIndexes[startPosition];
    for (let endPosition = 0; endPosition < endIndexes.length; endPosition++) {
      const endIndex = endIndexes[endPosition];
      if (endIndex > startIndex) {
        return {
          startIndex: startIndex,
          endIndex: endIndex
        };
      }
    }
  }

  return null;
}

function findMarkerParagraphIndexes_(body, marker) {
  const indexes = [];

  for (let i = 0; i < body.getNumChildren(); i++) {
    const child = body.getChild(i);
    if (
      child.getType() === DocumentApp.ElementType.PARAGRAPH &&
      child.asParagraph().getText().indexOf(marker) !== -1
    ) {
      indexes.push(i);
    }
  }

  return indexes;
}

function appendMarkerSection_(body, startMarker, endMarker) {
  if (body.getNumChildren() > 0) {
    body.appendParagraph('');
  }

  body.appendParagraph(startMarker);
  body.appendParagraph('');
  body.appendParagraph(endMarker);
}
