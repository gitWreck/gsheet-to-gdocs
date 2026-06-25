/**
 * GSheet to GDocs Student Table Sync
 *
 * Apps Script setup:
 * 1. Open the Google Sheet.
 * 2. Go to Extensions > Apps Script.
 * 3. Create script files matching these local files, then paste each file's code.
 * 4. Confirm CONFIG.DOC_ID and CONFIG.SHEET_NAME.
 * 5. Add these marker lines in the Google Doc:
 *      {{STUDENT_TABLE_START}}
 *      {{STUDENT_TABLE_END}}
 * 6. Run syncStudentTableToDoc() once and authorize.
 * 7. Reload the Sheet and use GDocs Sync menu.
 *
 * Docs refresh note: Google Docs is not live like a webpage. If already open,
 * refresh/reopen the Doc after sync to see latest output.
 */

const CONFIG = {
  SHEET_NAME: 'MY 2025, 1st Sem AY 2025-2026, ProsCands 1252',
  DOC_ID: '1ROgEu5APjgZ7k5hxqcsM3WvWMwM_nRic_XMB0ntbTGI',
  DOC_TARGETS: [
    {
      key: 'EMCEE_SCRIPT',
      name: 'EMCEE Script',
      docId: '1ROgEu5APjgZ7k5hxqcsM3WvWMwM_nRic_XMB0ntbTGI',
      outputFormat: 'EMCEE_SCRIPT',
      startMarker: '{{STUDENT_TABLE_START}}',
      endMarker: '{{STUDENT_TABLE_END}}',
      includeFinalAwardsLine: true,
      includeDostScholarshipAwardsLine: true,
      includeOrgAwardsLine: false,
      includeAdditionalAwardsLine: true
    },
    {
      key: 'SLIDE_DECK',
      name: 'Slide Deck',
      docId: '1ebpv0u3dVYM5-vdSbad1xbiodKVgJbRn1eYJuoKY4Bs',
      outputFormat: 'EMCEE_SCRIPT',
      startMarker: '{{STUDENT_TABLE_START}}',
      endMarker: '{{STUDENT_TABLE_END}}',
      includeFinalAwardsLine: true,
      includeDostScholarshipAwardsLine: true,
      includeOrgAwardsLine: true,
      includeAdditionalAwardsLine: true
    }
  ],
  LOG_SHEET_NAME: 'Log',
  START_MARKER: '{{STUDENT_TABLE_START}}',
  END_MARKER: '{{STUDENT_TABLE_END}}',
  OUTPUT_FORMAT: 'EMCEE_SCRIPT', // Use 'EMCEE_SCRIPT' or 'RAW_TABLE'.
  SYNC_MODE: 'PATCH_BY_SYNC_ID', // Use 'PATCH_BY_SYNC_ID' or 'REBUILD'.

  INCLUDE_LAST_UPDATED: false,
  INCLUDE_EMPTY_MESSAGE: true,
  TIMEZONE: 'Asia/Manila',
  MANUAL_LOCK_WAIT_MS: 30000,
  TRIGGER_LOCK_WAIT_MS: 1000,
  TEXT_COLOR: '#000000',
  TITLE_CASE_STUDENT_NAMES_DEFAULT: false,
  TITLE_CASE_ADVISER_NAMES_DEFAULT: false,

  EMCEE_FONT_FAMILY: 'Palatino',
  EMCEE_FONT_SIZE: 15,
  EMCEE_NUMBER_COLUMN_WIDTH: 36,
  EMCEE_NAME_COLUMN_WIDTH: 432,
  EMCEE_COLUMNS: {
    SYNC_ID: 'Sync ID',
    NUMBER: 'No.',
    TERM: 'Term',
    DEGREE: 'Degree',
    FULLNAME: 'Fullname',
    PHONETIC: 'Phonetic spelling of names',
    STREAM: 'Stream',
    ADVISER: 'ADVISER (FINAL for slide deck and script)',
    CO_ADVISER: 'Co-adviser(s) (Final)',
    HONOR: 'With Latin Honor/Faculty Award for Academic Excellence',
    FINAL_AWARDS: [
      'Offical UPLB/CFNR Awards (Latin Honor/Faculty Award/OSLA/Pahinungod)',
      'Offical UPLB/CFNR Awards (Latin Honor/Faculty Award/\nOSLA/Pahinungod)',
      'FINAL AWARDS (FOR SLIDE DECK)',
      'With Latin Honor/Faculty Award for Academic Excellence'
    ],
    DOST_SCHOLARSHIP_AWARDS: 'DOST SCHOLARSHIP AWARDS',
    ORG_AWARDS: 'ORG AWARDS (FOR SLIDE DECK)',
    ADDITIONAL_AWARDS: [
      'ADDITIONAL AWARDS for SLIDE DECK and EMCEE SCRIPT',
      // 'ADDITIONAL AWARDS for EMCEE SCRIPT',
      // 'ADDITIONAL AWARDS (FOR EMCEE SCRIPT)'
    ],
    SLIDE_DECK_ADDITIONAL_AWARDS: [
      'ADDITIONAL AWARDS for SLIDE DECK ONLY',
      'ADDITIONAL AWARDS for SLIDE DECK and EMCEE SCRIPT',
      // 'ADDITIONAL AWARDS (FOR SLIDE DECK)'
    ],
    ATTENDANCE_STATUS: ['Attending Recognition', 'Attendance Status', 'Attendance', 'Not Attending'],
    PUBLISH_INFO_CONSENT: 'Allow CFNR & UPLB to publish info about graduation (GForm)',
    STREAM_COLOR: ['Stream Text Color', 'Stream Color'],
    SHOW_STREAM_COLOR: ['Show Stream Color', 'Color Stream', 'Teal Stream']
  },
  NOT_ATTENDING_VALUES: ['not attending', 'no', 'false', 'n', 'absent'],
  NOT_ATTENDING_TEXT_COLOR: '#ff0000',
  PUBLISH_INFO_DENIED_VALUES: ['no', 'false', 'n'],
  PRIVATE_ROW_BACKGROUND_COLOR: '#ff0000',
  PRIVATE_ROW_TEXT_COLOR: '#ffff00',
  EMCEE_ROW_BACKGROUND_COLOR: '#ffffff',
  PHONETIC_TEXT_COLOR: '#38761d',
  DEFAULT_STREAM_TEXT_COLOR: '#008080',
  INCLUDE_STUDENT_DETAIL_LINES: true,
  INCLUDE_ADVISER_LINE: true,
  INCLUDE_STREAM_LINE: false,
  INCLUDE_HONOR_LINE: true,
  INCLUDE_CO_ADVISER_LINE: true,

  DEFAULT_HEADERS: [
    'Sync ID',
    'Term/Year of Graduation Per Degree Program',
    'Term',
    'Degree',
    'Student No',
    'Fullname',
    'Phonetic spelling of names',
    'Email add',
    'Stream',
    'ADVISER (FINAL for slide deck and script)',
    'Academic/Registration Adviser',
    'Co-adviser(s) (Final)',
    'Gender',
    'Allow CFNR & UPLB to publish info about graduation (GForm)',
    'Offical UPLB/CFNR Awards (Latin Honor/Faculty Award/OSLA/Pahinungod)',
    'ADDITIONAL AWARDS for SLIDE DECK ONLY',
    'ADDITIONAL AWARDS for  SLIDE DECK and EMCEE SCRIPT',
    'ORG AWARDS (FOR SLIDE DECK)',
    'DOST SCHOLARSHIP AWARDS',
    // 'ADDITIONAL AWARDS for EMCEE SCRIPT',
    'Link to Sablay Photo',
    'Attending Recognition',
    'Attendance Status',
    'Show Stream Color',
    'Stream Text Color'
  ],

  FONT_FAMILY: 'Arial',
  HEADER_FONT_SIZE: 10,
  BODY_FONT_SIZE: 9,
  HEADER_BACKGROUND: '#eeeeee',
  TIME_TRIGGER_MINUTES: 5
};
