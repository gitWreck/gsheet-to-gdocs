# GSheet to GDocs Auto-Sync Apps Script Specification

## Goal

Create a Google Apps Script project that syncs a default Google Sheet student table into a Google Docs document.

The Google Sheet is the **source of truth**.

The Google Docs file is only a **formatted output/view** of the Sheet data.

When student data is inserted, updated, or deleted in Google Sheets, the Google Docs table should be rebuilt/refreshed from the latest Sheet data.

Edits made directly inside Google Docs must **not** affect Google Sheets.

If a user deletes rows/data from the Google Docs output area, the next sync/reload should repopulate the missing data from the Sheet.

---

## Important Behavior

### Source of Truth

- Google Sheets contains the official data.
- Google Docs only displays the data.
- There should be no sync from Docs back to Sheets.

### Sheet to Docs Sync

When the Sheet changes:

- New rows in Sheets should appear in Docs.
- Updated rows in Sheets should update in Docs.
- Deleted rows in Sheets should be removed from Docs.
- Reordered rows in Sheets should follow the same order in Docs.
- Docs should be rebuilt from the latest Sheet values.

### Docs Manual Edits

Users may adjust some formatting in the Google Docs file, such as:

- Font size
- Font family
- Paragraph spacing
- Table position
- Page margins
- Text before/after the table

But manual edits inside the generated student table area may be overwritten on the next sync.

If a user deletes the generated student table in Docs, the next sync should recreate it.

---

## Desired Setup

The system should use:

- Google Sheets
- Google Docs
- Google Apps Script

No external backend is required.

---

## Sheet Structure

Create/use a Google Sheet with a sheet tab named:

```txt
Students
```

Expected columns:

```txt
Student No. | Full Name | Degree | Year Level | Status | Remarks
```

The script should be easy to modify if more columns are added later.

The first row is the header row.

Data starts on row 2.

Example:

| Student No. | Full Name | Degree | Year Level | Status | Remarks |
|---|---|---|---|---|---|
| 2021-12345 | Juan Dela Cruz | BSF | 4th Year | Enrolled | Complete |
| 2021-67890 | Maria Santos | ASCF | 3rd Year | Pending | Missing TCG |

---

## Google Docs Structure

The Google Docs document should contain normal editable content before and after the synced table.

The generated/synced area should be identified using marker text.

Use these markers in the Google Docs file:

```txt
{{STUDENT_TABLE_START}}
{{STUDENT_TABLE_END}}
```

Example Google Docs content:

```txt
List of Students

Below is the current student list:

{{STUDENT_TABLE_START}}

{{STUDENT_TABLE_END}}

Prepared by:
Office of the College Secretary
```

The Apps Script should only replace the content between these two markers.

Do not clear the entire Google Docs body unless absolutely necessary.

---

## Sync Behavior

The script should:

1. Open the default Google Sheet.
2. Read data from the `Students` sheet.
3. Open the target Google Docs document.
4. Find the markers:

```txt
{{STUDENT_TABLE_START}}
{{STUDENT_TABLE_END}}
```

5. Delete any existing generated table/content between the markers.
6. Insert a fresh table using the latest Sheet data.
7. Apply default table formatting.
8. Save and close the document.

---

## Important Formatting Requirements

The generated table should be readable and clean.

Apply default formatting:

### Document Title / Heading

The script may optionally insert a timestamp line above the table, such as:

```txt
Last updated: June 10, 2026 10:30 AM
```

This should be configurable.

### Table Header

Header row should be:

- Bold
- Center aligned
- Light gray background
- Font size 10 or 11

### Table Body

Body cells should be:

- Font size 9 or 10
- Font family: Arial
- Vertically readable
- Wrapped text where possible

### Table Borders

Use standard Google Docs table borders.

### Column Widths

Google Apps Script `DocumentApp` has limited direct control over exact table column widths.

Implement best-effort formatting only.

If possible, use the Google Docs API Advanced Service for more precise column width control, but keep the base implementation working with `DocumentApp`.

---

## Required Functions

Create the following Apps Script functions.

### `onOpen()`

Adds a custom menu in Google Sheets:

```txt
GDocs Sync
- Sync Student Table Now
- Setup Auto Sync Trigger
```

### `syncStudentTableToDoc()`

Main function that:

- Reads Sheet data.
- Opens Docs.
- Finds marker section.
- Clears old generated table/content between markers.
- Inserts updated table.
- Applies formatting.
- Saves the document.

### `getStudentData_()`

Helper function that:

- Reads all values from `Students` sheet.
- Returns header + data rows.
- Ignores completely blank rows.
- Preserves row order from Sheet.
- Handles empty cells safely.

### `replaceContentBetweenMarkers_(body, startMarker, endMarker, rows)`

Helper function that:

- Locates marker paragraphs.
- Deletes content between them.
- Inserts the updated table after the start marker.
- Keeps the start and end marker paragraphs intact.

### `formatStudentTable_(table)`

Helper function that:

- Styles header row.
- Styles body rows.
- Applies font settings.
- Applies alignment where appropriate.

### `setupAutoSyncTrigger()`

Creates an installable trigger for automatic sync.

Preferred behavior:

- Use an installable `onEdit` trigger for the spreadsheet.
- On Sheet edit, run `syncStudentTableToDoc()`.

Also support a time-driven trigger as a fallback:

- Every 5 minutes or every 10 minutes.
- This is useful because some changes may not trigger simple `onEdit`, such as formula-driven updates or external imports.

### `deleteExistingSyncTriggers_()`

Optional helper:

- Prevents duplicate triggers.
- Deletes previous triggers for the same sync function before creating a new one.

---

## Config Section

At the top of the Apps Script file, include a config object:

```javascript
const CONFIG = {
  SHEET_NAME: 'Students',
  DOC_ID: 'PASTE_GOOGLE_DOC_ID_HERE',
  START_MARKER: '{{STUDENT_TABLE_START}}',
  END_MARKER: '{{STUDENT_TABLE_END}}',
  INCLUDE_LAST_UPDATED: true,
  TIMEZONE: 'Asia/Manila',
  FONT_FAMILY: 'Arial',
  HEADER_FONT_SIZE: 10,
  BODY_FONT_SIZE: 9,
  HEADER_BACKGROUND: '#eeeeee'
};
```

The user should only need to change:

```javascript
DOC_ID
SHEET_NAME
```

---

## Trigger Requirements

Use an installable trigger, not just a simple trigger, because the script needs authorization to open and edit Google Docs.

The setup function should create a trigger like:

```javascript
ScriptApp.newTrigger('syncStudentTableToDoc')
  .forSpreadsheet(SpreadsheetApp.getActive())
  .onEdit()
  .create();
```

Also provide optional time trigger creation:

```javascript
ScriptApp.newTrigger('syncStudentTableToDoc')
  .timeBased()
  .everyMinutes(5)
  .create();
```

Avoid creating duplicate triggers.

---

## Handling Docs Reload / Repopulation

Google Docs does not have a normal "reload trigger" like a web app.

To support repopulation after the user deletes content in Docs:

- The Sheet edit trigger should rebuild the Docs output.
- The custom menu manual sync should rebuild the Docs output.
- The time-driven trigger should also rebuild the Docs output periodically.

This means if the table is deleted from Docs, it will be recreated on the next manual sync, Sheet edit, or scheduled sync.

---

## Edge Cases

Handle these cases:

### Missing Sheet

If the `Students` sheet is missing, show/log a clear error.

### Empty Sheet

If the Sheet only has headers or no data:

- Still generate a table with headers.
- Optionally add a line: `No student records found.`

### Missing Markers in Docs

If the Docs file does not contain the required markers:

- Append the markers at the end of the document.
- Then insert the table between them.

### Deleted Table in Docs

If the generated table was deleted but markers remain:

- Recreate the table.

### Deleted Markers in Docs

If markers were deleted:

- Recreate marker section at the bottom of the document.
- Insert the table there.

### Blank Rows in Sheet

Ignore completely blank rows.

### Special Characters

Handle names and remarks with:

- Apostrophes
- Ñ/ñ
- Accents
- Parentheses
- Slashes
- Ampersands

---

## Expected Output in Google Docs

The synced section should look like this:

```txt
{{STUDENT_TABLE_START}}
Last updated: June 10, 2026 10:30 AM

[Generated student table here]
{{STUDENT_TABLE_END}}
```

The generated table should contain the same columns as the Sheet.

---

## Important Notes for Implementation

- Do not use bidirectional sync.
- Do not write changes from Google Docs back to Google Sheets.
- Do not clear the whole Google Docs document.
- Only replace the content between the start and end markers.
- Keep content outside the markers untouched.
- The script should be safe to run repeatedly.
- The script should be readable and easy to modify.

---

## Deliverables

Generate a complete Google Apps Script code file.

The output should include:

1. Config object
2. `onOpen()`
3. `syncStudentTableToDoc()`
4. `getStudentData_()`
5. `replaceContentBetweenMarkers_()`
6. `formatStudentTable_()`
7. `setupAutoSyncTrigger()`
8. `deleteExistingSyncTriggers_()`
9. Optional `setupTimeDrivenSyncTrigger()`
10. Helpful comments
11. Clear setup instructions

---

## Setup Instructions to Include in the Code Comments

The generated code should explain:

1. Open the Google Sheet.
2. Go to Extensions > Apps Script.
3. Paste the code.
4. Set `CONFIG.DOC_ID`.
5. Make sure the Sheet tab is named `Students`.
6. Create or open the target Google Docs file.
7. Add the markers:

```txt
{{STUDENT_TABLE_START}}
{{STUDENT_TABLE_END}}
```

8. Run `syncStudentTableToDoc()` once and authorize.
9. Reload the Google Sheet.
10. Use the custom menu `GDocs Sync`.
11. Click `Setup Auto Sync Trigger`.

---

## Preferred User Experience

After setup, the user should be able to:

1. Add, edit, or delete student rows in the Google Sheet.
2. The Google Docs student table updates automatically.
3. The user can manually click `GDocs Sync > Sync Student Table Now`.
4. If the Docs table is deleted, syncing should recreate it.
5. Formatting in Docs outside the marker area remains untouched.

---

## Limitation Notice to Include

Add a comment/note that Google Docs does not update in real time like a live webpage.

The sync is automatic based on:

- Sheet edits
- Manual menu sync
- Optional timed trigger

If the Google Docs file is already open, the user may need to refresh/reopen it to visually see the latest synced content.

