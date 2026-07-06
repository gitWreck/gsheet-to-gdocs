# GSheet to GDocs Sync

Google Apps Script to sync student graduation list from Google Sheet to Google Docs.

## What It Do

- **Source of Truth**: Google Sheet holds official data.
- **One-Way Sync**: Push data from Sheet to Google Docs. Never write back.
- **Marker Based**: Only updates area between `{{STUDENT_TABLE_START}}` and `{{STUDENT_TABLE_END}}`. Keep other document text safe.

## Features

- **Interactive Configuration Sidebar**: Configure everything visually in Google Sheets without modifying code. Open via `GDocs Sync > Configure Sync (Sidebar)`.
- **Strict Format Validation**: Automatic warning in the sidebar if the selected sheet lacks required columns (`Sync ID`, `Fullname`, `Degree`, `Term`). Prevents sync operations on malformed data.
- **Multiple Targets**: Syncs to multiple Docs (e.g., Emcee Script, Slide Deck).
- **Two Sync Modes**:
  - `REBUILD`: Full rebuild of target sections.
  - `PATCH_BY_SYNC_ID`: Quick, precise update of changed rows using Sync IDs.
- **Two Output Formats**:
  - `EMCEE_SCRIPT`: Styled text lists grouped by Term and Degree (e.g., Name, Phonetic spelling, Stream, Adviser, Awards).
  - `RAW_TABLE`: Standard spreadsheet table import.
- **Auto-Sync Triggers**:
  - Edit trigger runs sync when Sheet changes.
  - 5-Minute time trigger runs periodic updates.
- **Custom UI Menu (`GDocs Sync`)**:
  - Open Configuration Sidebar.
  - Run manual sync (patch or rebuild).
  - Toggle triggers on/off.
  - Change visibility of details (Phonetic spelling, Awards, Adviser).
  - Toggle name formatting (Title Case).
- **Special Formatting**:
  - Highlights students who are not attending (Red text).
  - Highlights students with denied publication consent (Red background for privacy).
  - Color-codes degree streams.
- **Fail-safe**: Recreates missing markers at the end of the document.
- **Logging**: Writes sync events and errors to a `Log` sheet tab.

## Limitations

- **No Live Sync**: Google Docs does not reload in real-time. Must reopen/refresh Doc to see updates.
- **Best-Effort Formatting**: Column width controls in Apps Script are limited.
- **One-Way**: Edits made in Docs are overwritten on the next sync.
- **Locking**: Prevents multiple syncs from running at the same time.

## Setup

1. Open Google Sheet.
2. Go to **Extensions > Apps Script**.
3. Create script files matching the project files, paste code.
4. Set target Google Doc IDs and Sheet name in `00_Config.js`.
5. Add markers in Google Doc:
   ```text
   {{STUDENT_TABLE_START}}
   {{STUDENT_TABLE_END}}
   ```
6. Run `syncStudentTableToDoc()` once to authorize.
7. Reload Sheet, use custom **GDocs Sync** menu.
