/**
 * KDI — 2027 General Election Mock Accreditation Form
 * Google Sheets endpoint (Apps Script Web App)
 *
 * Each form section writes to its OWN tab in the spreadsheet:
 *   Observer & Location | BVAS Readiness | Biometric Tests | IReV Upload
 *   Incident Log | Citizen Turnout | Perception | Overall Assessment
 *
 * Every row carries the shared observer fields (Response ID, time, email, state, LGA,
 * ward, polling unit, observation time) so rows can be matched across tabs by Response ID.
 * The form sends one Response ID per browser session, so all sections filled in one sitting
 * share the same ID.
 *
 * SETUP (about two minutes)
 * 1. Create a Google Sheet, then Extensions > Apps Script (this binds the script to the sheet).
 * 2. Delete the default Code.gs content and paste this whole file. Save.
 * 3. Run the `setup` function once and approve the permissions prompt: it creates and formats
 *    the eight section tabs.
 * 4. Deploy > Manage deployments > edit the existing Web app > Version: New version > Deploy.
 *    (Or Deploy > New deployment > type "Web app", Execute as: Me, Who has access: Anyone.)
 * 5. The /exec URL stays the same for an existing deployment. If it changes, replace SCRIPT_URL
 *    in index.html and redeploy the page.
 *
 * If you prefer a standalone script instead of a container-bound one, paste the target
 * spreadsheet's ID into SPREADSHEET_ID below.
 */

// Leave blank when the script is bound to the spreadsheet (Extensions > Apps Script).
const SPREADSHEET_ID = '';
const TIMEZONE = 'Africa/Lagos';
const HEADER_BACKGROUND = '#42067e';

// ---------------------------------------------------------------------------
// Column definitions. Keys must match the form field names in index.html.
// Renaming a label after data has been collected starts a new column, so keep
// labels stable once real responses exist.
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

// The form numbers biometric tests per submission (Test 1, Test 2, ...). Columns
// for a higher test number are appended the first time one arrives, so Test 2,
// Test 3 and so on need no setup on the sheet side.
const DEFAULT_TEST_COUNT = 1;

// One tab per section. `core` marks the tab used when a submission carries no
// optional-section answers (consent, email, location and BVAS device ID).
// `tests` marks the biometric tab, whose columns depend on the test number.
const TABS = [
  { name: 'Observer & Location', core: true, columns: OBSERVER_COLUMNS },
  { name: 'BVAS Readiness', columns: READINESS_COLUMNS },
  { name: 'Biometric Tests', tests: true },
  { name: 'IReV Upload', columns: UPLOAD_COLUMNS },
  { name: 'Incident Log', columns: INCIDENT_COLUMNS },
  { name: 'Citizen Turnout', columns: TURNOUT_COLUMNS },
  { name: 'Perception', columns: PERCEPTION_COLUMNS },
  { name: 'Overall Assessment', columns: ASSESSMENT_COLUMNS }
];

// ---------------------------------------------------------------------------
// Column helpers
// ---------------------------------------------------------------------------

/** Q10_Gender_T1 ... Q17_SecondResult_T1, grouped by test number. */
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

function columnDefinitions(tab, maxTest) {
  const columns = [];
  IDENTITY_COLUMNS.concat(tabColumns(tab, maxTest)).forEach(function (pair) {
    columns.push({ key: pair[0], label: pair[1] });
  });
  return columns;
}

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
  return jsonResponse({
    result: 'ok',
    message: 'KDI mock accreditation endpoint is live. Submit the form to this URL with POST.',
    tabs: TABS.map(function (tab) { return tab.name; })
  });
}

function doPost(e) {
  const lock = LockService.getScriptLock();

  try {
    if (e && e.postData && String(e.postData.type || '').indexOf('application/json') !== -1) {
      return jsonResponse({ result: 'error', error: 'Send the form as multipart form data.' });
    }

    if (!lock.tryLock(30000)) {
      return jsonResponse({ result: 'error', error: 'Server busy. Please try again.' });
    }

    const parameters = (e && e.parameters) || {};
    const data = flatten(parameters);

    if (!data.Email) {
      return jsonResponse({ result: 'error', error: 'Missing responder email address.' });
    }

    const maxTest = highestTestNumber(data);
    const tabs = targetTabs(parameters, maxTest);
    data.__timestamp = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

    const written = tabs.map(function (tab) {
      const sheet = getSheet(tab.name);
      const layout = ensureHeaderRow(sheet, columnDefinitions(tab, maxTest));
      const row = buildRow(layout, data);
      return { sheet: tab.name, row: appendRow(sheet, row) };
    });

    SpreadsheetApp.flush();

    return jsonResponse({
      result: 'success',
      sheets: written.map(function (item) { return item.sheet; }),
      row: written[0].row
    });
  } catch (error) {
    return jsonResponse({ result: 'error', error: error.message || String(error) });
  } finally {
    try {
      lock.releaseLock();
    } catch (ignored) {
      // Lock was never acquired.
    }
  }
}

/**
 * Tabs that should receive this submission: every optional section that carries
 * an answer. Sections with no answers are skipped, and a submission with no
 * optional answers goes to the Observer & Location tab.
 */
function targetTabs(parameters, maxTest) {
  const filled = TABS.filter(function (tab) {
    if (tab.core) return false;
    const keys = tabKeys(tab, maxTest);
    return keys.some(function (key) { return hasValue(parameters[key]); });
  });

  if (filled.length) return filled;
  return TABS.filter(function (tab) { return tab.core; });
}

function hasValue(raw) {
  if (raw === undefined || raw === null) return false;
  const values = Array.isArray(raw) ? raw : [raw];
  return values.some(function (value) {
    return String(value).trim() !== '';
  });
}

/** Every Apps Script parameter is an array; join repeated names (e.g. checkboxes). */
function flatten(parameters) {
  const data = {};
  Object.keys(parameters || {}).forEach(function (key) {
    const raw = parameters[key];
    const value = Array.isArray(raw) ? raw.join('; ') : raw;
    data[key] = value === undefined || value === null ? '' : String(value).trim();
  });
  return data;
}

function buildRow(layout, data) {
  const row = [];
  for (let i = 0; i < layout.width; i++) row.push('');

  layout.positions.forEach(function (position) {
    const value = data[position.key];
    if (value !== undefined && value !== null) {
      row[position.index - 1] = value;
    }
  });

  return row;
}

function appendRow(sheet, row) {
  const targetRow = Math.max(sheet.getLastRow() + 1, 2);
  if (sheet.getMaxRows() < targetRow) {
    sheet.insertRowsAfter(sheet.getMaxRows(), targetRow - sheet.getMaxRows());
  }
  sheet.getRange(targetRow, 1, 1, row.length).setValues([row]);
  return targetRow;
}

function getSheet(name) {
  const spreadsheet = SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();

  if (!spreadsheet) {
    throw new Error('No spreadsheet found. Bind the script to a sheet or set SPREADSHEET_ID.');
  }

  return spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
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

  return 'Section tabs ready: ' + created.join(', ') + '.';
}
