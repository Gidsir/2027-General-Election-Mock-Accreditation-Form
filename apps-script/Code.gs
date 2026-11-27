/**
 * KDI — 2027 General Election Mock Accreditation Form
 * Google Sheets endpoint (Apps Script Web App)
 *
 * WHAT THIS DOES
 * The form is filled section by section. Every submission is captured twice:
 *
 *   1. Section tabs (one per section, the data you analyse):
 *      Observer & Location | BVAS Readiness | Biometric Tests | IReV Upload
 *      Incident Log | Citizen Turnout | Perception | Overall Assessment
 *
 *   2. Raw Log (one row per accepted submission): the Response ID, the tabs that
 *      were written, the observer's location, and the complete payload as JSON.
 *      Whatever the section tabs do with a field, the Raw Log keeps the original.
 *
 * Anything that fails is written to Error Log with the payload, so a failed write
 * never loses an observer's answers.
 *
 * Each section tab repeats the observer block (Response ID, received time, email,
 * state, LGA, ward, polling unit, observation time) so any tab can be filtered on
 * its own. One Response ID is sent per browser session, so all sections filled in
 * one sitting share it and can be matched across tabs.
 *
 * BIOMETRIC TESTS (Test 1, Test 2, ...)
 * The card in the form advances to the next test number after each submission.
 * This script reads the highest test number in a submission and appends a labelled
 * column block for it the first time it arrives ("10. Participant gender (Test 2)").
 * No action is needed on the sheet between participants.
 *
 * That section tab is wide: ten possible tests, eight columns each, and a row fills
 * only the block of the test it reports. "Participants" is the same data in long
 * format, one row per participant test (Response ID + Test number + the eight
 * answers), which is what you filter, pivot and chart.
 *
 * GUARANTEES
 * - A retried submission (same Response ID, same section, same answers) is not
 *   written twice; the retry returns success with duplicate: true.
 * - Every written row is read back and checked after the write.
 * - Email and consent are required; they are rejected before anything is written.
 *
 * SETUP (about two minutes)
 * 1. Create a Google Sheet, then Extensions > Apps Script (this binds the script).
 * 2. Replace the default Code.gs content with this whole file. Save.
 * 3. Run the `setup` function once and approve the permissions prompt: it creates
 *    and formats all eleven tabs. Then run `rebuildParticipants` once if the sheet
 *    already holds biometric answers you want in the long-format tab.
 * 4. Deploy > Manage deployments > edit the existing Web app > Version: New version
 *    > Deploy. (Or Deploy > New deployment > type "Web app", Execute as: Me,
 *    Who has access: Anyone.)
 * 5. The /exec URL stays the same for an existing deployment. If it changes,
 *    replace SCRIPT_URL in index.html and redeploy the page.
 *
 * Standalone (not container-bound) scripts: put the spreadsheet ID in SPREADSHEET_ID.
 *
 * Column labels are matched by their text, so keep a label stable once real
 * responses exist. Renaming a label starts a new column next to the old one.
 */

// ---------------------------------------------------------------------------
// Configuration
// ---------------------------------------------------------------------------

// Leave blank when the script is bound to the spreadsheet (Extensions > Apps Script).
const SPREADSHEET_ID = '';
const TIMEZONE = 'Africa/Lagos';
const HEADER_BACKGROUND = '#42067e';

// Tab that receives a submission carrying no optional-section answers.
const CORE_TAB = 'Observer & Location';

// Capture tabs.
const LOG_TAB = 'Raw Log';
const ERROR_TAB = 'Error Log';

// Long-format biometric tab: one row per participant test.
const PARTICIPANTS_TAB = 'Participants';

// Number of biometric column blocks created by setup(); higher test numbers are
// appended automatically the first time they are submitted.
const DEFAULT_TEST_COUNT = 1;

// Answers stored as numbers so Sheets can sum and average them.
const NUMERIC_FIELDS = {
  Q20_Attempts: true,
  Q31_Arrived: true,
  Q32_Completed: true,
  Q33_LeftBefore: true,
  Q34_WaitingAtEnd: true
};

// ---------------------------------------------------------------------------
// Column definitions. Keys must match the form field names in index.html.
// ---------------------------------------------------------------------------

// Repeated on every tab so each tab can be filtered on its own.
const IDENTITY_COLUMNS = [
  ['SubmissionID', 'Response ID'],
  ['__timestamp', 'Submitted at (' + TIMEZONE + ')'],
  ['Email', 'Email'],
  ['Q1_State', '1. State'],
  ['Q2_LGA', '2. LGA'],
  ['Q2_Ward', '2b. Ward'],
  ['Q3_PollingUnit', '3. Polling unit'],
  ['Q3_PollingUnit_Code', '3b. Polling unit code'],
  ['Q5_ObservationTime', '5. Observation time']
];

const OBSERVER_COLUMNS = [
  ['Q0_Consent', '0. Consent given'],
  ['Q4_BVAS_DeviceID', '4. BVAS device ID']
];

const READINESS_COLUMNS = [
  ['Q6_PoweredOn', '6. BVAS powered on and ready'],
  ['Q7_OpenedApp', '7. Accreditation app opened successfully'],
  ['Q8_NoFreezing', '8. Device operated without freezing or restarting'],
  ['Q9_PowerNetworkIssues', '9. Power or network problems observed']
];

const TEST_QUESTIONS = [
  ['Q10_Gender_T', '10. Participant gender'],
  ['Q11_AgeBand_T', '11. Age band'],
  ['Q12_FirstMethod_T', '12. First method used'],
  ['Q14_FirstResult_T', '14. Final result (first method)'],
  ['Q13_FirstTime_T', '13. First method time'],
  ['Q15_SecondMethod_T', '15. Second method used'],
  ['Q16_SecondTime_T', '16. Second method time'],
  ['Q17_SecondResult_T', '17. Final result (second method)']
];

// Long-format answers: the test number becomes a column, so every row is complete.
const PARTICIPANT_COLUMNS = [
  ['__TestNumber', 'Test number'],
  ['__TestCount', 'Tests in this submission']
].concat(TEST_QUESTIONS.map(function (question) {
  return [question[0].replace(/_T$/, ''), question[1]];
}));

const UPLOAD_COLUMNS = [
  ['Q18_UploadSuccess', '18. EC8A uploaded to IReV'],
  ['Q19_FirstAttempt', '19. Upload completed on first attempt'],
  ['Q20_Attempts', '20. Attempts before upload succeeded'],
  ['Q21_FailureReason', '21. Reason given for failed upload'],
  ['Q22_EventuallySuccessful', '22. Upload eventually successful'],
  ['Q23_UploadDuration', '23. Time from first attempt to success']
];

const INCIDENT_COLUMNS = [
  ['Q24_ProblemOccurred', '24. Problem occurred with BVAS or accreditation'],
  ['Q25_WhatHappened', '25. What happened'],
  ['Q26_IncidentTime', '26. Time it happened'],
  ['Q27_Duration', '27. How long accreditation was affected'],
  ['Q28_ActionTaken', '28. Action taken to resolve'],
  ['Q29_Assistance', '29. Who provided assistance'],
  ['Q30_Continued', '30. Accreditation continued after problem']
];

const TURNOUT_COLUMNS = [
  ['Q31_Arrived', '31. Citizens who arrived'],
  ['Q32_Completed', '32. Citizens who completed a test'],
  ['Q33_LeftBefore', '33. Citizens who left before completing'],
  ['Q34_WaitingAtEnd', '34. Citizens waiting at end'],
  ['Q35_Turnout', '35. Turnout description'],
  ['Q36_LeftDueToDelay', '36. Left because of delay or technical problem']
];

const PERCEPTION_COLUMNS = [
  ['Q37_EasyToFollow', '37. Process easy to follow'],
  ['Q38_TimeAcceptable', '38. Time taken acceptable'],
  ['Q39_RecognisedCorrectly', '39. Device recognised correctly'],
  ['Q40_Satisfied', '40. Satisfied with the process']
];

const ASSESSMENT_COLUMNS = [
  ['Q41_Orderly', '41. Exercise generally orderly'],
  ['Q42_OperatorConfident', '42. Operator appeared confident'],
  ['Q43_HelpAvailable', '43. Help available when a problem occurred'],
  ['Q44_Findings', '44. Most important findings / comments']
];

const LOG_COLUMNS = [
  ['__key', 'Dedup key'],
  ['__receivedAt', 'Received at (' + TIMEZONE + ')'],
  ['SubmissionID', 'Response ID'],
  ['Sections', 'Sections written'],
  ['Email', 'Email'],
  ['Location', 'State / LGA / Ward / Polling unit'],
  ['Payload', 'Complete payload (JSON)']
];

const ERROR_COLUMNS = [
  ['__receivedAt', 'Failed at (' + TIMEZONE + ')'],
  ['Message', 'Error'],
  ['Stack', 'Where it failed'],
  ['SubmissionID', 'Response ID'],
  ['Email', 'Email'],
  ['Payload', 'Payload that failed (JSON)']
];

// One tab per section. `core` marks the tab used when a submission carries no
// optional-section answers. `tests` marks the biometric tab, whose columns depend
// on the highest test number in the submission.
const TABS = [
  { name: CORE_TAB, core: true, columns: OBSERVER_COLUMNS },
  { name: 'BVAS Readiness', columns: READINESS_COLUMNS },
  { name: 'Biometric Tests', tests: true },
  { name: 'IReV Upload', columns: UPLOAD_COLUMNS },
  { name: 'Incident Log', columns: INCIDENT_COLUMNS },
  { name: 'Citizen Turnout', columns: TURNOUT_COLUMNS },
  { name: 'Perception', columns: PERCEPTION_COLUMNS },
  { name: 'Overall Assessment', columns: ASSESSMENT_COLUMNS }
];

// ---------------------------------------------------------------------------
// Biometric test helpers
// ---------------------------------------------------------------------------

/** Q10_Gender_T1 ... Q17_SecondResult_T2, grouped by test number. */
function testKeys(maxTest) {
  const keys = [];
  for (let test = 1; test <= (maxTest || DEFAULT_TEST_COUNT); test++) {
    TEST_QUESTIONS.forEach(function (question) {
      keys.push(question[0] + test);
    });
  }
  return keys;
}

/** Biometric test columns, labelled per test. */
function testColumns(maxTest) {
  const columns = [];
  for (let test = 1; test <= (maxTest || DEFAULT_TEST_COUNT); test++) {
    TEST_QUESTIONS.forEach(function (question) {
      columns.push([question[0] + test, question[1] + ' (Test ' + test + ')']);
    });
  }
  return columns;
}

/** Field keys written to a tab, for the highest test number in this submission. */
function tabKeys(tab, maxTest) {
  if (tab.tests) return testKeys(maxTest);
  return tab.columns.map(function (pair) { return pair[0]; });
}

/** Column definitions for a tab, including the biometric columns of each test. */
function tabColumns(tab, maxTest) {
  if (tab.tests) return testColumns(maxTest);
  return tab.columns;
}

/** Highest test number present in a submission (1 when it has no test answers). */
function highestTestNumber(data) {
  let max = DEFAULT_TEST_COUNT;
  Object.keys(data || {}).forEach(function (key) {
    const match = /_T(\d+)$/.exec(key);
    if (match) max = Math.max(max, parseInt(match[1], 10));
  });
  return max;
}

/** Column definitions of the long-format biometric tab. */
function participantColumnDefinitions() {
  return IDENTITY_COLUMNS.concat(PARTICIPANT_COLUMNS).map(function (pair) {
    return { key: pair[0], label: pair[1] };
  });
}

/**
 * Biometric answers in long format: one row per participant test, each repeating the
 * observer block. The wide section tab mirrors the form; this is the analysable one.
 */
function participantRows(data) {
  const maxTest = highestTestNumber(data);
  const rows = [];

  for (let test = 1; test <= maxTest; test++) {
    // Written as text ("Test 2") so it reads as a label, not a quantity to add up.
    const values = { __TestNumber: 'Test ' + test };
    IDENTITY_COLUMNS.forEach(function (pair) {
      values[pair[0]] = data[pair[0]] || '';
    });

    let answered = false;
    TEST_QUESTIONS.forEach(function (question) {
      const key = question[0].replace(/_T$/, '');
      const value = data[question[0] + test];
      values[key] = hasValue(value) ? value : '';
      if (hasValue(value)) answered = true;
    });

    if (answered) rows.push(values);
  }

  rows.forEach(function (values) { values.__TestCount = rows.length; });
  return rows;
}

/** Appends one row per participant test. Returns where they were written. */
function logParticipants(data) {
  const rows = participantRows(data);
  if (!rows.length) return { startRow: 0, count: 0 };

  const sheet = getSheet(PARTICIPANTS_TAB);
  const layout = ensureHeaderRow(sheet, participantColumnDefinitions());
  const values = rows.map(function (values) { return fillFromValues(layout, values); });
  return { startRow: appendValues(sheet, values), count: values.length };
}

/** Reads the participant rows back and fails loudly if any row is not this submission. */
function verifyParticipants(participants, submissionId) {
  if (!participants || !participants.count) return;
  const sheet = getSheet(PARTICIPANTS_TAB);
  const found = sheet.getRange(participants.startRow, 1, participants.count, 1).getValues();
  found.forEach(function (row) {
    if (String(row[0] || '').trim() !== String(submissionId)) {
      throw new Error('Verification failed on tab "' + PARTICIPANTS_TAB + '".');
    }
  });
}

function columnDefinitions(tab, maxTest) {
  const columns = [];
  IDENTITY_COLUMNS.concat(tabColumns(tab, maxTest)).forEach(function (pair) {
    columns.push({ key: pair[0], label: pair[1] });
  });
  return columns;
}

function logColumnDefinitions() {
  return LOG_COLUMNS.map(function (pair) { return { key: pair[0], label: pair[1] }; });
}

function errorColumnDefinitions() {
  return ERROR_COLUMNS.map(function (pair) { return { key: pair[0], label: pair[1] }; });
}

// ---------------------------------------------------------------------------
// Header helpers
// ---------------------------------------------------------------------------

/** Creates/extends the header row and returns each field's column index. */
function ensureHeaderRow(sheet, columns) {
  const needed = columns.length + 5;
  if (sheet.getMaxColumns() < needed) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), needed - sheet.getMaxColumns());
  }
  const width = Math.max(sheet.getMaxColumns(), needed);
  const existing = sheet.getRange(1, 1, 1, width).getValues()[0].map(function (value) {
    return String(value).trim();
  });

  let lastUsed = 0;
  for (let i = 0; i < existing.length; i++) {
    if (existing[i]) lastUsed = i + 1;
  }

  const positions = [];
  let nextIndex = lastUsed + 1;
  let changed = false;

  columns.forEach(function (column) {
    let index = existing.indexOf(column.label) + 1;
    if (!index) {
      index = nextIndex++;
      existing[index - 1] = column.label;
      changed = true;
    }
    positions.push({ key: column.key, index: index });
  });

  if (changed) {
    sheet.getRange(1, 1, 1, width).setValues([existing]);
    formatHeader(sheet, width);
  }

  return { positions: positions, width: width };
}

function formatHeader(sheet, width) {
  const range = sheet.getRange(1, 1, 1, width);
  range.setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground(HEADER_BACKGROUND)
    .setWrap(true)
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 60);
  if (sheet.getFrozenRows() < 1) {
    sheet.setFrozenRows(1);
  }
}

// ---------------------------------------------------------------------------
// Request handling
// ---------------------------------------------------------------------------

function doGet() {
  const spreadsheet = getSpreadsheet();
  const names = TABS.map(function (tab) { return tab.name; })
    .concat([PARTICIPANTS_TAB, LOG_TAB, ERROR_TAB]);
  const detail = names.map(function (name) {
    const sheet = spreadsheet.getSheetByName(name);
    return { tab: name, rows: sheet ? Math.max(sheet.getLastRow() - 1, 0) : 0 };
  });

  return jsonResponse({
    result: 'ok',
    message: 'KDI mock accreditation endpoint is live. POST form data to this URL.',
    tabs: names,
    rows: detail
  });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let data = null;
  let locked = false;

  try {
    locked = lock.tryLock(30000);
    if (!locked) {
      return jsonResponse({ result: 'error', error: 'The sheet is busy. Please try again in a moment.' });
    }

    data = readSubmission(e);
    const problem = validateSubmission(data);
    if (problem) {
      return jsonResponse({ result: 'error', error: problem });
    }

    const maxTest = highestTestNumber(data);
    const tabs = targetTabs(data, maxTest);
    const key = submissionKey(data, tabs);
    const receivedAt = formatNow();

    // A retried submission is acknowledged, not written twice.
    const existingRow = findLoggedRow(key);
    if (existingRow) {
      return jsonResponse({
        result: 'success',
        duplicate: true,
        sheets: tabs.map(function (tab) { return tab.name; }),
        row: existingRow,
        submissionId: data.SubmissionID,
        message: 'This submission was already saved.'
      });
    }

    data.__timestamp = receivedAt;

    const written = tabs.map(function (tab) {
      const sheet = getSheet(tab.name);
      const layout = ensureHeaderRow(sheet, columnDefinitions(tab, maxTest));
      return { sheet: tab.name, row: appendRow(sheet, buildRow(layout, data)) };
    });

    const participants = logParticipants(data);

    logSubmission(key, data, tabs, receivedAt);
    SpreadsheetApp.flush();
    verifyRows(written, data.SubmissionID);
    verifyParticipants(participants, data.SubmissionID);

    return jsonResponse({
      result: 'success',
      sheets: written.map(function (item) { return item.sheet; }),
      row: written[0].row,
      tests: participants.count,
      submissionId: data.SubmissionID,
      receivedAt: receivedAt
    });
  } catch (error) {
    logError(error, data);
    return jsonResponse({ result: 'error', error: (error && error.message) || String(error) });
  } finally {
    if (locked) {
      try {
        lock.releaseLock();
      } catch (ignored) {
        // Lock was already released.
      }
    }
  }
}

/**
 * Reads a submission from either multipart form data (what the page sends) or a
 * JSON body, and flattens it to single strings. Repeated names, such as a
 * checkbox group, are joined with "; ".
 */
function readSubmission(e) {
  if (!e) throw new Error('Empty request.');

  const contentType = String((e.postData && e.postData.type) || '');
  if (contentType.indexOf('application/json') !== -1) {
    let parsed;
    try {
      parsed = JSON.parse((e.postData && e.postData.contents) || '{}');
    } catch (error) {
      throw new Error('The JSON body could not be parsed.');
    }
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
      throw new Error('The JSON body must be an object of field names and values.');
    }
    return normalize(parsed);
  }

  return normalize(e.parameters || {});
}

function normalize(source) {
  const data = {};
  Object.keys(source || {}).forEach(function (key) {
    const raw = source[key];
    const values = Array.isArray(raw) ? raw : [raw];
    data[key] = values
      .map(function (value) {
        return value === undefined || value === null ? '' : String(value).trim();
      })
      .filter(function (value) {
        return value !== '';
      })
      .join('; ');
  });
  return data;
}

/** Returns a readable problem, or null when the submission may be saved. */
function validateSubmission(data) {
  if (!data.SubmissionID) {
    data.SubmissionID = 'R' + Utilities.getUuid().slice(0, 8).toUpperCase();
  }
  if (!data.Email) {
    return 'Missing responder email address.';
  }
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(data.Email)) {
    return 'That responder email address is not valid.';
  }
  if (String(data.Q0_Consent || '').toLowerCase() !== 'yes') {
    return 'Consent is required before a report can be saved.';
  }
  return null;
}

/**
 * Tabs that should receive this submission: every optional section that carries
 * an answer. A submission with no optional answers goes to Observer & Location.
 */
function targetTabs(data, maxTest) {
  const filled = TABS.filter(function (tab) {
    if (tab.core) return false;
    return tabKeys(tab, maxTest).some(function (key) { return hasValue(data[key]); });
  });

  if (filled.length) return filled;
  return TABS.filter(function (tab) { return tab.core; });
}

function hasValue(value) {
  return value !== undefined && value !== null && String(value).trim() !== '';
}

/**
 * Identity of one submission: Response ID + sections + every answer. Answers are
 * sorted so the same content always produces the same key.
 */
function submissionKey(data, tabs) {
  const parts = Object.keys(data).sort().map(function (key) {
    return key + '=' + data[key];
  });
  return [
    data.SubmissionID,
    tabs.map(function (tab) { return tab.name; }).join('+'),
    hashString(parts.join('&'))
  ].join('|');
}

/** Small deterministic hash (FNV-1a, 32 bit) used only for the dedup key. */
function hashString(text) {
  let hash = 2166136261;
  for (let i = 0; i < text.length; i++) {
    hash ^= text.charCodeAt(i);
    hash = Math.imul(hash, 16777619);
  }
  return (hash >>> 0).toString(16);
}

function buildRow(layout, data) {
  const row = [];
  for (let i = 0; i < layout.width; i++) row.push('');

  layout.positions.forEach(function (position) {
    const value = data[position.key];
    if (value !== undefined && value !== null) {
      row[position.index - 1] = fieldValue(position.key, value);
    }
  });

  return row;
}

function fieldValue(key, value) {
  const text = String(value).trim();
  if (NUMERIC_FIELDS[key] && /^-?\d+(\.\d+)?$/.test(text)) {
    return Number(text);
  }
  return value;
}

function appendValues(sheet, rows) {
  if (!rows.length) return 0;
  const startRow = Math.max(sheet.getLastRow() + 1, 2);
  const endRow = startRow + rows.length - 1;
  if (sheet.getMaxRows() < endRow) {
    sheet.insertRowsAfter(sheet.getMaxRows(), endRow - sheet.getMaxRows());
  }
  sheet.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);
  return startRow;
}

function appendRow(sheet, row) {
  const targetRow = Math.max(sheet.getLastRow() + 1, 2);
  if (sheet.getMaxRows() < targetRow) {
    sheet.insertRowsAfter(sheet.getMaxRows(), targetRow - sheet.getMaxRows());
  }
  sheet.getRange(targetRow, 1, 1, row.length).setValues([row]);
  return targetRow;
}

/** Reads every written row back and fails loudly if it does not hold the data. */
function verifyRows(written, submissionId) {
  written.forEach(function (item) {
    const sheet = getSheet(item.sheet);
    const stored = String(sheet.getRange(item.row, 1, 1, 1).getValues()[0][0] || '').trim();
    if (stored !== String(submissionId)) {
      throw new Error('Verification failed on tab "' + item.sheet + '", row ' + item.row + '.');
    }
  });
}

// ---------------------------------------------------------------------------
// Capture tabs
// ---------------------------------------------------------------------------

function logSubmission(key, data, tabs, receivedAt) {
  const sheet = getSheet(LOG_TAB);
  const layout = ensureHeaderRow(sheet, logColumnDefinitions());
  const values = {
    __key: key,
    __receivedAt: receivedAt,
    SubmissionID: data.SubmissionID || '',
    Sections: tabs.map(function (tab) { return tab.name; }).join('; '),
    Email: data.Email || '',
    Location: [data.Q1_State, data.Q2_LGA, data.Q2_Ward, data.Q3_PollingUnit]
      .filter(function (value) { return hasValue(value); })
      .join(' / '),
    Payload: JSON.stringify(withoutMeta(data))
  };
  return appendRow(sheet, fillFromValues(layout, values));
}

/** Row number of a previously logged submission, or 0 when it is new. */
function findLoggedRow(key) {
  const sheet = getSpreadsheet().getSheetByName(LOG_TAB);
  if (!sheet || sheet.getLastRow() < 2) return 0;

  const match = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1)
    .createTextFinder(key)
    .matchEntireCell(true)
    .matchCase(true)
    .findNext();

  return match ? match.getRow() : 0;
}

function logError(error, data) {
  try {
    const sheet = getSheet(ERROR_TAB);
    const layout = ensureHeaderRow(sheet, errorColumnDefinitions());
    const values = {
      __receivedAt: formatNow(),
      Message: (error && error.message) || String(error),
      Stack: String((error && error.stack) || '').slice(0, 4000),
      SubmissionID: (data && data.SubmissionID) || '',
      Email: (data && data.Email) || '',
      Payload: data ? JSON.stringify(withoutMeta(data)).slice(0, 45000) : ''
    };
    appendRow(sheet, fillFromValues(layout, values));
  } catch (ignored) {
    // Logging must never hide the original failure.
  }
}

function fillFromValues(layout, values) {
  const row = [];
  for (let i = 0; i < layout.width; i++) row.push('');
  layout.positions.forEach(function (position) {
    if (values[position.key] !== undefined && values[position.key] !== null) {
      row[position.index - 1] = values[position.key];
    }
  });
  return row;
}

/** Drops internal keys (those starting with "__") from a logged payload. */
function withoutMeta(data) {
  const copy = {};
  Object.keys(data || {}).forEach(function (key) {
    if (key.indexOf('__') !== 0) copy[key] = data[key];
  });
  return copy;
}

// ---------------------------------------------------------------------------
// Spreadsheet helpers
// ---------------------------------------------------------------------------

function getSpreadsheet() {
  const spreadsheet = SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();

  if (!spreadsheet) {
    throw new Error('No spreadsheet found. Bind the script to a sheet or set SPREADSHEET_ID.');
  }
  return spreadsheet;
}

function getSheet(name) {
  const spreadsheet = getSpreadsheet();
  return spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
}

function formatNow() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------------------------------------------------------------------------
// Backfill: turn biometric answers already captured in Raw Log into the
// long-format Participants tab. Run it once from the editor after pasting.
// It replaces the tab's contents, so run it again only for a full rebuild.
// ---------------------------------------------------------------------------

function rebuildParticipants() {
  const spreadsheet = getSpreadsheet();
  const log = spreadsheet.getSheetByName(LOG_TAB);
  if (!log || log.getLastRow() < 2) return 'Raw Log is empty; nothing to rebuild.';

  const header = log.getRange(1, 1, 1, log.getLastColumn()).getValues()[0]
    .map(function (value) { return String(value).trim(); });
  const payloadIndex = header.indexOf('Payload') + 1;
  if (!payloadIndex) throw new Error('Raw Log has no Payload column.');
  const receivedIndex = columnIndexStartingWith(header, 'Received at');

  const depth = log.getLastRow() - 1;
  const payloads = log.getRange(2, payloadIndex, depth, 1).getValues();
  const received = receivedIndex ? log.getRange(2, receivedIndex, depth, 1).getValues() : [];

  let all = [];
  payloads.forEach(function (row, index) {
    const text = String(row[0] || '').trim();
    if (!text) return;

    let data;
    try {
      data = JSON.parse(text);
    } catch (error) {
      return;
    }
    if (!data || typeof data !== 'object') return;

    if (!data.__timestamp && received[index]) {
      data.__timestamp = received[index][0];
    }
    all = all.concat(participantRows(data));
  });

  const sheet = getSheet(PARTICIPANTS_TAB);
  const layout = ensureHeaderRow(sheet, participantColumnDefinitions());
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getMaxColumns()).clearContent();
  }
  appendValues(sheet, all.map(function (values) { return fillFromValues(layout, values); }));
  SpreadsheetApp.flush();

  return 'Participants rebuilt: ' + all.length + ' test rows from ' + payloads.length + ' submissions.';
}

function columnIndexStartingWith(header, prefix) {
  for (let i = 0; i < header.length; i++) {
    if (header[i].indexOf(prefix) === 0) return i + 1;
  }
  return 0;
}

// ---------------------------------------------------------------------------
// Run once from the editor after pasting this file.
// ---------------------------------------------------------------------------

function setup() {
  const created = [];

  TABS.forEach(function (tab) {
    const sheet = getSheet(tab.name);
    ensureHeaderRow(sheet, columnDefinitions(tab, DEFAULT_TEST_COUNT));
    if (sheet.getLastRow() === 1) {
      sheet.setFrozenRows(1);
    }
    created.push(tab.name);
  });

  [
    [PARTICIPANTS_TAB, participantColumnDefinitions()],
    [LOG_TAB, logColumnDefinitions()],
    [ERROR_TAB, errorColumnDefinitions()]
  ].forEach(function (entry) {
    const sheet = getSheet(entry[0]);
    ensureHeaderRow(sheet, entry[1]);
    if (sheet.getLastRow() === 1) {
      sheet.setFrozenRows(1);
    }
    created.push(sheet.getName());
  });

  SpreadsheetApp.flush();
  return 'Tabs ready: ' + created.join(', ') + '.';
}
