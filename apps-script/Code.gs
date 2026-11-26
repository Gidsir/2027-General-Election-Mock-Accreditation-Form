/**
 * KDI — 2027 General Election Mock Accreditation Form
 * Google Sheets endpoint (Apps Script Web App)
 *
 * SETUP (about two minutes)
 * 1. Create a Google Sheet, then Extensions > Apps Script (this binds the script to the sheet).
 * 2. Delete the default Code.gs content and paste this whole file. Save.
 * 3. Run the `setup` function once and approve the permissions prompt: it creates and formats
 *    the "Responses" sheet.
 * 4. Deploy > New deployment > type "Web app".
 *      Description : KDI Mock Accreditation endpoint
 *      Execute as  : Me
 *      Who has access : Anyone
 *    Copy the deployment URL (ends in /exec).
 * 5. In index.html replace the value of SCRIPT_URL with that URL and redeploy the page.
 *
 * Each submission writes ONE row containing the shared observer/location fields plus only the
 * section the responder submitted. The "Sections in this submission" column tells you which.
 *
 * If you prefer a standalone script instead of a container-bound one, paste the target
 * spreadsheet's ID into SPREADSHEET_ID below.
 */

// Leave blank when the script is bound to the spreadsheet (Extensions > Apps Script).
const SPREADSHEET_ID = '';
const SHEET_NAME = 'Responses';
const TIMEZONE = 'Africa/Lagos';
const HEADER_BACKGROUND = '#42067e';

// ---------------------------------------------------------------------------
// Column definitions. Keys must match the form field names in index.html.
// Renaming a label after data has been collected starts a new column, so keep
// labels stable once real responses exist.
// ---------------------------------------------------------------------------

const CORE_COLUMNS = [
  ['Q0_Consent', '0. Consent given'],
  ['Email', 'Email'],
  ['Q1_State', '1. State'],
  ['Q2_LGA', '2. LGA'],
  ['Q2_Ward', '2b. Ward'],
  ['Q3_PollingUnit', '3. Polling unit'],
  ['Q3_PollingUnit_Code', '3b. Polling unit code'],
  ['Q4_BVAS_DeviceID', '4. BVAS device ID'],
  ['Q5_ObservationTime', '5. Observation time']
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
  ['Q13_FirstTime_T', '13. First method time'],
  ['Q14_FirstResult_T', '14. Final result (first method)'],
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

const TEST_COUNT = 10;

const SECTIONS = [
  {
    name: 'Observer & location',
    keys: CORE_COLUMNS.map(function (c) { return c[0]; })
  },
  {
    name: 'BVAS readiness',
    keys: READINESS_COLUMNS.map(function (c) { return c[0]; })
  },
  {
    name: 'Biometric tests',
    keys: testKeys()
  },
  {
    name: 'IReV upload',
    keys: UPLOAD_COLUMNS.map(function (c) { return c[0]; })
  },
  {
    name: 'Incident log',
    keys: INCIDENT_COLUMNS.map(function (c) { return c[0]; })
  },
  {
    name: 'Citizen turnout',
    keys: TURNOUT_COLUMNS.map(function (c) { return c[0]; })
  },
  {
    name: 'Perception',
    keys: PERCEPTION_COLUMNS.map(function (c) { return c[0]; })
  },
  {
    name: 'Overall assessment',
    keys: ASSESSMENT_COLUMNS.map(function (c) { return c[0]; })
  }
];

// ---------------------------------------------------------------------------
// Column helpers
// ---------------------------------------------------------------------------

/** Q10_Gender_T1 ... Q17_SecondResult_T10, grouped by test number. */
function testKeys() {
  const keys = [];
  for (let test = 1; test <= TEST_COUNT; test++) {
    TEST_QUESTIONS.forEach(function (question) {
      keys.push(question[0] + test);
    });
  }
  return keys;
}

function columnDefinitions() {
  const columns = [{ key: '__timestamp', label: 'Submitted at (' + TIMEZONE + ')' }];

  function add(pairs) {
    pairs.forEach(function (pair) {
      columns.push({ key: pair[0], label: pair[1] });
    });
  }

  add(CORE_COLUMNS);
  add(READINESS_COLUMNS);

  for (let test = 1; test <= TEST_COUNT; test++) {
    TEST_QUESTIONS.forEach(function (question) {
      columns.push({
        key: question[0] + test,
        label: question[1] + ' (Test ' + test + ')'
      });
    });
  }

  add(UPLOAD_COLUMNS);
  add(INCIDENT_COLUMNS);
  add(TURNOUT_COLUMNS);
  add(PERCEPTION_COLUMNS);
  add(ASSESSMENT_COLUMNS);

  columns.push({ key: '__sections', label: 'Sections in this submission' });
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
    message: 'KDI mock accreditation endpoint is live. Submit the form to this URL with POST.'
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

    const sheet = getSheet();
    const layout = ensureHeaderRow(sheet, columnDefinitions());

    data.__timestamp = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    data.__sections = sectionsIncluded(parameters);

    const row = buildRow(layout, data);
    const targetRow = sheet.getLastRow() + 1;

    if (sheet.getMaxRows() < targetRow) {
      sheet.insertRowsAfter(sheet.getMaxRows(), targetRow - sheet.getMaxRows());
    }

    sheet.getRange(targetRow, 1, 1, row.length).setValues([row]);
    SpreadsheetApp.flush();

    return jsonResponse({ result: 'success', row: targetRow });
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

function sectionsIncluded(parameters) {
  const names = SECTIONS.filter(function (section) {
    return section.keys.some(function (key) {
      const raw = parameters[key];
      if (raw === undefined || raw === null) return false;
      const values = Array.isArray(raw) ? raw : [raw];
      return values.some(function (value) {
        return String(value).trim() !== '';
      });
    });
  }).map(function (section) {
    return section.name;
  });

  return names.join(', ');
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

function getSheet() {
  const spreadsheet = SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();

  if (!spreadsheet) {
    throw new Error('No spreadsheet found. Bind the script to a sheet or set SPREADSHEET_ID.');
  }

  return spreadsheet.getSheetByName(SHEET_NAME) || spreadsheet.insertSheet(SHEET_NAME);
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
  const sheet = getSheet();
  ensureHeaderRow(sheet, columnDefinitions());
  if (sheet.getLastRow() === 1) {
    sheet.setFrozenRows(1);
  }
  return 'Sheet "' + SHEET_NAME + '" is ready.';
}
