/**
 * Utility functions and helpers for the Real Estate CRM Command Center.
 */

const CRM_SHEET_NAMES = Object.freeze({
  HQ: '🚀 AI CRM HQ',
  ACTIVE_PIPELINE: '📊 Active Transaction Pipeline',
  ACTIVITY_LOG: '📋 Activity Log',
  LISTINGS_INBOX: 'Listings Inbox',
  PRIORITY_QUEUE: 'Priority Action Queue',
});

const COLUMN_MAP_CACHE = {};
const DASHBOARD_HEIGHT = 12;
const HEADER_ROWS = 3;
const HEADER_START_ROW = 13;
const HEADER_FREEZE_ROW = HEADER_START_ROW + HEADER_ROWS - 1; // 15

const DASHBOARD_TITLE_RANGE = 'A1:K2';
const DASHBOARD_METRIC_RANGES = [
  { label: 'Active Leads', labelRange: 'A4:C4', valueRange: 'A5:C6', formula: '=COUNTIF(B16:B, "<>Closed")' },
  { label: 'Est. GCI', labelRange: 'D4:F4', valueRange: 'D5:F6', formula: '=SUM(J16:J)' },
  { label: 'GCI Closed (YTD)', labelRange: 'G4:I4', valueRange: 'G5:I6', formula: '=SUMIF(B16:B, "Closed", K16:K)' },
  { label: 'Action Items', labelRange: 'J4:L4', valueRange: 'J5:L6', formula: '=COUNTA(\'Priority Action Queue\'!A2:A)' },
];

const SHEET_TEMPLATES = Object.freeze({
  [CRM_SHEET_NAMES.ACTIVITY_LOG]: {
    headers: ['Timestamp', 'Type', 'Function', 'Status', 'Details', 'Stack'],
    freezeRows: 1,
    headerBackground: '#1f2937',
    headerFontColor: '#ffffff',
    bandingTheme: SpreadsheetApp.BandingTheme.TEAL,
  },
  [CRM_SHEET_NAMES.ACTIVE_PIPELINE]: {
    headers: CRM_REQUIRED_HEADERS,
    freezeRows: 1,
    headerBackground: '#0f172a',
    headerFontColor: '#ffffff',
    bandingTheme: SpreadsheetApp.BandingTheme.BLUE,
  },
  [CRM_SHEET_NAMES.LISTINGS_INBOX]: {
    headers: ['Received', 'Client Name', 'Property Address', 'Source', 'Status', 'Assigned Agent', 'Notes'],
    freezeRows: 1,
    headerBackground: '#1d4ed8',
    headerFontColor: '#ffffff',
    bandingTheme: SpreadsheetApp.BandingTheme.CYAN,
  },
});

const CRM_REQUIRED_HEADERS = [
  'Client ID',
  'Status',
  'Client Name',
  'Primary Email',
  'Primary Phone',
  'Source',
  'Lead Type',
  'Lead Stage',
  'Assigned Agent',
  'Last Contacted',
  'Next Action Date',
  'Next Action Owner',
  'Action Item',
  'Pipeline Category',
  'Transaction Type',
  'Property Address',
  'City',
  'State',
  'ZIP',
  'Price',
  'Commission %',
  'Est. GCI',
  'Closed GCI',
  'Close Date',
  'Projected Close',
  'Financing Type',
  'Lender',
  'Escrow Company',
  'Title Company',
  'Inspection Date',
  'Appraisal Date',
  'Contingency Removal',
  'Notes',
  'Tags',
  'Campaign',
  'Smart Plan',
  'Last AI Summary',
  'AI Next Best Action',
  'kvCORE ID',
  'Gemini Thread ID',
  'Last Synced',
  'Record Owner',
];

const SCRIPT_PROPERTY_KEYS = [
  'KVCORE_API_KEY',
  'GEMINI_API_KEY',
  'GEMINI_MODEL_NAME',
];

/**
 * Append a new log entry to the Activity Log sheet.
 *
 * @param {string} type Log type (INFO, ERROR, WARN, etc.).
 * @param {string} functionName Name of the function generating the log.
 * @param {string} status Status string summarizing the state (e.g., START, COMPLETE).
 * @param {string} details Additional details for the log entry.
 * @param {string} stack Stack trace or serialized error information.
 */
function logToSheet_(type, functionName, status, details, stack) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(CRM_SHEET_NAMES.ACTIVITY_LOG);
  if (!sheet) {
    sheet = initializeLogSheet_(CRM_SHEET_NAMES.ACTIVITY_LOG);
  }

  const timestamp = new Date();
  const row = [timestamp, type, functionName, status, details, stack];
  sheet.appendRow(row);
}

/**
 * Initialize and format a log-oriented sheet.
 *
 * @param {string} sheetName The name of the sheet to initialize.
 * @return {GoogleAppsScript.Spreadsheet.Sheet} The created or updated sheet instance.
 */
function initializeLogSheet_(sheetName) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(sheetName);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  } else {
    sheet.clearContents();
    sheet.clearFormats();
  }

  const template = SHEET_TEMPLATES[sheetName] || SHEET_TEMPLATES[CRM_SHEET_NAMES.ACTIVITY_LOG];
  const headers = template.headers;
  const freezeRows = template.freezeRows || 1;

  if (sheet.getMaxColumns() < headers.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), headers.length - sheet.getMaxColumns());
  }

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.setFrozenRows(freezeRows);
  const headerRange = sheet.getRange(1, 1, freezeRows, headers.length);
  headerRange
    .setFontWeight('bold')
    .setBackground(template.headerBackground || '#1f2937')
    .setFontColor(template.headerFontColor || '#ffffff')
    .setHorizontalAlignment('center');
  sheet.autoResizeColumns(1, headers.length);

  // Basic alternating row colors for readability.
  sheet.getBandings().forEach(banding => banding.remove());
  if (template.bandingTheme) {
    const bandingHeight = Math.max(1, sheet.getMaxRows() - freezeRows);
    sheet.getRange(freezeRows + 1, 1, bandingHeight, headers.length)
      .applyRowBanding(template.bandingTheme, true, false);
  }

  return sheet;
}

/**
 * Primary control function that builds the CRM HQ sheet layout and dashboard.
 */
function _CONTROL_initializeCrmSheetLayout() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(CRM_SHEET_NAMES.HQ);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(CRM_SHEET_NAMES.HQ);
  } else {
    sheet.clearContents();
    sheet.clearFormats();
  }

  // Ensure enough rows and columns for headers and data.
  const requiredRows = HEADER_FREEZE_ROW + 100;
  const requiredColumns = CRM_REQUIRED_HEADERS.length;
  if (sheet.getMaxRows() < requiredRows) {
    sheet.insertRowsAfter(sheet.getMaxRows(), requiredRows - sheet.getMaxRows());
  }
  if (sheet.getMaxColumns() < requiredColumns) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), requiredColumns - sheet.getMaxColumns());
  }

  buildDashboard_(sheet);
  buildHeaderRows_(sheet);
  setColumnWidths_(sheet);
  applyNumberFormats_(sheet);
  applyDataValidations_(sheet);
  util_applyAdvancedConditionalFormatting_(sheet);

  sheet.setFrozenRows(HEADER_FREEZE_ROW);
  resetColMapCache(sheet.getSheetId());
}

/**
 * Create dashboard area including title and metric boxes.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function buildDashboard_(sheet) {
  sheet.getRange(1, 1, DASHBOARD_HEIGHT, sheet.getMaxColumns()).setBackground('#f8fafc');
  sheet.setRowHeights(1, DASHBOARD_HEIGHT, 28);

  const titleRange = sheet.getRange(DASHBOARD_TITLE_RANGE);
  titleRange.merge();
  titleRange.setValue('🚀 AI REAL ESTATE COMMAND CENTER');
  titleRange
    .setFontSize(20)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBackground('#0f172a')
    .setFontColor('#ffffff');

  DASHBOARD_METRIC_RANGES.forEach(metric => {
    const labelRange = sheet.getRange(metric.labelRange);
    labelRange.merge();
    labelRange
      .setValue(metric.label)
      .setFontSize(12)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setBackground('#1d4ed8')
      .setFontColor('#ffffff');

    const valueRange = sheet.getRange(metric.valueRange);
    valueRange.merge();
    valueRange
      .setFormula(metric.formula)
      .setFontSize(18)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setBackground('#fbbf24')
      .setFontColor('#0f172a');
  });
}

/**
 * Build header rows in the CRM HQ sheet.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function buildHeaderRows_(sheet) {
  const mainGroupRow = HEADER_START_ROW;
  const subGroupRow = HEADER_START_ROW + 1;
  const columnNameRow = HEADER_START_ROW + 2;

  sheet.getRange(mainGroupRow, 1, HEADER_ROWS, sheet.getMaxColumns()).breakApart();
  sheet.getRange(mainGroupRow, 1, HEADER_ROWS, CRM_REQUIRED_HEADERS.length).clear({ contentsOnly: true, formatOnly: false });

  const mainGroups = CRM_REQUIRED_HEADERS.map(() => 'Pipeline');
  const subGroups = CRM_REQUIRED_HEADERS.map(() => '');

  sheet.getRange(mainGroupRow, 1, 1, mainGroups.length).setValues([mainGroups]);
  sheet.getRange(subGroupRow, 1, 1, subGroups.length).setValues([subGroups]);
  sheet.getRange(columnNameRow, 1, 1, CRM_REQUIRED_HEADERS.length).setValues([CRM_REQUIRED_HEADERS]);

  const headerRange = sheet.getRange(mainGroupRow, 1, HEADER_ROWS, CRM_REQUIRED_HEADERS.length);
  headerRange
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBackground('#e5e7eb');

  sheet.setRowHeights(mainGroupRow, HEADER_ROWS, 24);
  headerRange.setWrap(true);
}

/**
 * Retrieve the column index for a header, leveraging the cache.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet The sheet to inspect.
 * @param {string} header Header name to resolve.
 * @return {number} One-based column index, or -1 if not found.
 */
function getColIndex(sheet, header) {
  const cacheKey = sheet.getSheetId();
  if (!COLUMN_MAP_CACHE[cacheKey]) {
    buildColumnMapCache_(sheet);
  }

  return COLUMN_MAP_CACHE[cacheKey][header] || -1;
}

/**
 * Build the column map cache for the provided sheet.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function buildColumnMapCache_(sheet) {
  const cacheKey = sheet.getSheetId();
  const headerValues = sheet
    .getRange(HEADER_FREEZE_ROW, 1, 1, sheet.getLastColumn())
    .getDisplayValues()[0];

  COLUMN_MAP_CACHE[cacheKey] = {};
  headerValues.forEach((header, index) => {
    if (header) {
      COLUMN_MAP_CACHE[cacheKey][header] = index + 1;
    }
  });
}

/**
 * Reset the column map cache for a sheet or for all sheets if no id provided.
 *
 * @param {number=} sheetId Optional sheet ID to reset. If omitted, resets all caches.
 */
function resetColMapCache(sheetId) {
  if (typeof sheetId === 'number') {
    delete COLUMN_MAP_CACHE[sheetId];
    return;
  }

  Object.keys(COLUMN_MAP_CACHE).forEach(key => delete COLUMN_MAP_CACHE[key]);
}

/**
 * Apply data validations for key CRM fields.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function applyDataValidations_(sheet) {
  const dataRowCount = Math.max(1, sheet.getMaxRows() - HEADER_FREEZE_ROW);
  const statusCol = getColIndex(sheet, 'Status');
  if (statusCol > 0) {
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['Active', 'Pending', 'Closed', 'Nurture', 'Archive'], true)
      .setAllowInvalid(false)
      .build();
    sheet.getRange(HEADER_FREEZE_ROW + 1, statusCol, dataRowCount).setDataValidation(rule);
  }

  const leadStageCol = getColIndex(sheet, 'Lead Stage');
  if (leadStageCol > 0) {
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['New', 'Contacted', 'Meeting Scheduled', 'Negotiation', 'Client'], true)
      .setAllowInvalid(false)
      .build();
    sheet.getRange(HEADER_FREEZE_ROW + 1, leadStageCol, dataRowCount).setDataValidation(rule);
  }
}

/**
 * Apply number formats for currency and date columns.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function applyNumberFormats_(sheet) {
  const dataRowCount = Math.max(1, sheet.getMaxRows() - HEADER_FREEZE_ROW);
  const currencyColumns = ['Price', 'Est. GCI', 'Closed GCI'];
  const dateColumns = ['Last Contacted', 'Next Action Date', 'Close Date', 'Projected Close', 'Inspection Date', 'Appraisal Date', 'Contingency Removal', 'Last Synced'];

  currencyColumns.forEach(header => {
    const col = getColIndex(sheet, header);
    if (col > 0) {
      sheet.getRange(HEADER_FREEZE_ROW + 1, col, dataRowCount)
        .setNumberFormat('$#,##0.00');
    }
  });

  dateColumns.forEach(header => {
    const col = getColIndex(sheet, header);
    if (col > 0) {
      sheet.getRange(HEADER_FREEZE_ROW + 1, col, dataRowCount)
        .setNumberFormat('yyyy-mm-dd');
    }
  });
}

/**
 * Apply preferred column widths for readability.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function setColumnWidths_(sheet) {
  sheet.setColumnWidths(1, CRM_REQUIRED_HEADERS.length, 140);
  const narrowColumns = ['Status', 'Lead Stage', 'State', 'Commission %'];
  narrowColumns.forEach(header => {
    const col = getColIndex(sheet, header);
    if (col > 0) {
      sheet.setColumnWidth(col, 110);
    }
  });
  const wideColumns = ['Property Address', 'Notes', 'Action Item', 'Last AI Summary', 'AI Next Best Action'];
  wideColumns.forEach(header => {
    const col = getColIndex(sheet, header);
    if (col > 0) {
      sheet.setColumnWidth(col, 260);
    }
  });
}

/**
 * Apply advanced conditional formatting rules to enhance pipeline visibility.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function util_applyAdvancedConditionalFormatting_(sheet) {
  sheet.clearConditionalFormatRules();

  const rules = [];
  const dataRowCount = Math.max(1, sheet.getMaxRows() - HEADER_FREEZE_ROW);
  const statusCol = getColIndex(sheet, 'Status');
  if (statusCol > 0) {
    const statusRange = sheet.getRange(HEADER_FREEZE_ROW + 1, 1, dataRowCount, sheet.getMaxColumns());
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .setRanges([statusRange])
      .whenFormulaSatisfied(`=$${columnToLetter_(statusCol)}${HEADER_FREEZE_ROW + 1}="Closed"`)
      .setBackground('#bbf7d0')
      .build());
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .setRanges([statusRange])
      .whenFormulaSatisfied(`=$${columnToLetter_(statusCol)}${HEADER_FREEZE_ROW + 1}="Active"`)
      .setBackground('#bfdbfe')
      .build());
  }

  const nextActionCol = getColIndex(sheet, 'Next Action Date');
  if (nextActionCol > 0) {
    const range = sheet.getRange(HEADER_FREEZE_ROW + 1, nextActionCol, dataRowCount, 1);
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .setRanges([range])
      .whenDatePast()
      .setBackground('#fecaca')
      .build());
  }

  sheet.setConditionalFormatRules(rules);
}

/**
 * Fetch helper with exponential backoff for API reliability.
 *
 * @param {string} url
 * @param {GoogleAppsScript.URL_Fetch.URLFetchRequestOptions=} options
 * @param {number=} maxRetries
 * @return {GoogleAppsScript.URL_Fetch.HTTPResponse}
 */
function fetchWithBackoff_(url, options, maxRetries) {
  const retries = typeof maxRetries === 'number' ? maxRetries : 3;
  const baseDelay = 500; // ms
  let attempt = 0;
  let lastError;

  while (attempt <= retries) {
    try {
      return UrlFetchApp.fetch(url, options);
    } catch (error) {
      lastError = error;
      if (attempt === retries) {
        throw error;
      }
      Utilities.sleep(Math.pow(2, attempt) * baseDelay);
      attempt += 1;
    }
  }

  throw lastError || new Error('Unknown fetch error.');
}

/**
 * Parse API error responses into a readable string.
 *
 * @param {GoogleAppsScript.URL_Fetch.HTTPResponse|Object|string} errorResponse
 * @return {string}
 */
function parseApiError_(errorResponse) {
  if (!errorResponse) {
    return 'Unknown API error (empty response).';
  }

  if (typeof errorResponse === 'string') {
    return errorResponse;
  }

  if (errorResponse && typeof errorResponse === 'object' && errorResponse.message) {
    return errorResponse.message;
  }

  try {
    if (typeof errorResponse.getContentText === 'function') {
      const content = errorResponse.getContentText();
      return content || errorResponse.getResponseCode();
    }

    return JSON.stringify(errorResponse);
  } catch (error) {
    return `Failed to parse API error: ${error}`;
  }
}

/**
 * Run a full system health check and return diagnostic information.
 *
 * @return {{ok: boolean, issues: string[]}}
 */
function util_runFullHealthCheck_() {
  const issues = [];
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  // Sheet existence checks
  Object.values(CRM_SHEET_NAMES).forEach(sheetName => {
    if (!spreadsheet.getSheetByName(sheetName)) {
      issues.push(`Missing required sheet: ${sheetName}`);
    }
  });

  // Script property checks
  const props = PropertiesService.getScriptProperties();
  SCRIPT_PROPERTY_KEYS.forEach(key => {
    if (!props.getProperty(key)) {
      issues.push(`Missing Script Property: ${key}`);
    }
  });

  // Header checks for CRM HQ sheet
  const hqSheet = spreadsheet.getSheetByName(CRM_SHEET_NAMES.HQ);
  if (hqSheet) {
    const headers = hqSheet.getRange(HEADER_FREEZE_ROW, 1, 1, CRM_REQUIRED_HEADERS.length).getDisplayValues()[0];
    CRM_REQUIRED_HEADERS.forEach(header => {
      if (!headers.includes(header)) {
        issues.push(`Missing header in CRM HQ: ${header}`);
      }
    });
  } else {
    issues.push('CRM HQ sheet not available to validate headers.');
  }

  const ok = issues.length === 0;
  const details = ok ? 'Health check passed.' : issues.join('\n');
  logToSheet_(ok ? 'INFO' : 'ERROR', 'util_runFullHealthCheck_', ok ? 'OK' : 'ISSUES', details, '');

  return { ok, issues };
}

/**
 * Convert a column index to its spreadsheet letter representation.
 *
 * @param {number} colIndex
 * @return {string}
 */
function columnToLetter_(colIndex) {
  let temp;
  let letter = '';
  while (colIndex > 0) {
    temp = (colIndex - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    colIndex = (colIndex - temp - 1) / 26;
  }
  return letter;
}
