/**
 * Main control surface for the Real Estate CRM Command Center.
 */

var CRM_SHEET_NAME = typeof CRM_SHEET_NAMES !== 'undefined' ? CRM_SHEET_NAMES.HQ : '🚀 AI CRM HQ';
var PIPELINE_SHEET_NAME = typeof CRM_SHEET_NAMES !== 'undefined' ? CRM_SHEET_NAMES.ACTIVE_PIPELINE : '📊 Active Transaction Pipeline';
var ACTIVITY_LOG_SHEET_NAME = typeof CRM_SHEET_NAMES !== 'undefined' ? CRM_SHEET_NAMES.ACTIVITY_LOG : '📋 Activity Log';
var LISTINGS_INBOX_SHEET_NAME = typeof CRM_SHEET_NAMES !== 'undefined' ? CRM_SHEET_NAMES.LISTINGS_INBOX : 'Listings Inbox';
var PRIORITY_QUEUE_SHEET_NAME = typeof CRM_SHEET_NAMES !== 'undefined' ? CRM_SHEET_NAMES.PRIORITY_QUEUE : 'Priority Action Queue';

var CONFIG = {
  BOLDTRAIL_BASE_URL: 'app.boldtrail.com',
  GEMINI_TEXT_MODEL: 'models/gemini-1.5-flash-latest',
  PROPERTY_MATCH_SYSTEM_PROMPT: 'You are an elite buyer-agent assistant. Match clients with listings and justify each match succinctly.',
  PIPELINE_ACTIVE_STATUSES: ['Active', 'Under Contract'],
  PIPELINE_REMOVAL_STATUSES: ['Closed', 'Lost'],
  PIPELINE_HEADERS: ['Client ID', 'Client Name', 'Status', 'Process Stage', 'Transaction Type', 'Property Address', 'Price', 'Next Action Date'],
};

/**
 * Add the custom CRM menu on open.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('AI CRM Command Center')
    .addItem('Run AI Analysis Now', 'runAiAnalysisNow')
    .addItem('Initialize CRM Layout', 'initializeCrmSheet')
    .addSeparator()
    .addItem('Sync kvCORE Contacts', 'syncKvCoreContactsOnly')
    .addItem('Setup Fast Lead Sync Trigger', 'setupFastLeadSync')
    .addSeparator()
    .addItem('Find Property Matches', '_runPropertyMatcher')
    .addItem('Open AI Command Console', 'openAiChatDialog_')
    .addSeparator()
    .addItem('Configure Credentials', 'configureAllCredentials')
    .addToUi();
}

/**
 * Handle CRM edits for AI re-analysis and pipeline mirroring.
 *
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e
 */
function onEdit(e) {
  if (!e || !e.range) {
    return;
  }

  const range = e.range;
  const sheet = range.getSheet();
  if (sheet.getName() !== CRM_SHEET_NAME) {
    return;
  }
  if (range.getRow() <= HEADER_FREEZE_ROW) {
    return;
  }

  try {
    const editedColumn = range.getColumn();
    const statusCol = getColIndex(sheet, 'Status');
    const typeCol = getColIndex(sheet, 'Type') > 0 ? getColIndex(sheet, 'Type') : getColIndex(sheet, 'Lead Type');
    const stageCol = getColIndex(sheet, 'Process Stage') > 0 ? getColIndex(sheet, 'Process Stage') : getColIndex(sheet, 'Lead Stage');

    if ([statusCol, typeCol, stageCol].some(col => col === editedColumn)) {
      flagRowForAi_(sheet, range.getRow());
    }

    _PIPELINE_updateVisualTracker(sheet, range.getRow());
  } catch (error) {
    logToSheet_('ERROR', 'onEdit', 'FAILED', error.message || error, error.stack || '');
  }
}

/**
 * Webhook endpoint for new inbound leads.
 *
 * @param {GoogleAppsScript.Events.DoPost} e
 * @return {GoogleAppsScript.Content.TextOutput}
 */
function doPost(e) {
  const functionName = 'doPost';
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('Missing POST body.');
    }

    const payload = JSON.parse(e.postData.contents);
    const result = appendLeadToCrm_(payload);

    const summary = payload.summary || payload.notes || payload.message || '';
    _TOOL_createActionQueueItem({
      clientName: result.clientName,
      status: 'New',
      message: `Follow up on inbound lead from ${payload.source || 'Webhook'}. ${summary}`.trim(),
      urgency: 'High',
      dueDate: new Date(),
      metadata: JSON.stringify(payload).slice(0, 500),
    });

    logToSheet_('INFO', functionName, 'SUCCESS', `Lead captured for ${result.clientName || 'Unknown Client'}`, '');
    return ContentService.createTextOutput(JSON.stringify({ success: true, row: result.rowNumber }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    logToSheet_('ERROR', functionName, 'FAILED', error.message || error, error.stack || '');
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: error.message || String(error) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Run property matching between Listings Inbox and active clients.
 */
function _runPropertyMatcher() {
  const functionName = '_runPropertyMatcher';
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const listingsSheet = spreadsheet.getSheetByName(LISTINGS_INBOX_SHEET_NAME);
    if (!listingsSheet) {
      throw new Error('Listings Inbox sheet not found.');
    }

    const listings = readListings_(listingsSheet);
    if (!listings.length) {
      SpreadsheetApp.getUi().alert('No listings available to match.');
      return;
    }

    const crmSheet = spreadsheet.getSheetByName(CRM_SHEET_NAME);
    if (!crmSheet) {
      throw new Error('CRM HQ sheet not found.');
    }

    const matches = buildMatchesForClients_(crmSheet, listings);
    const summary = matches.map(entry => `• ${entry.clientName}: ${entry.recommendation}`).join('\n');
    logToSheet_('INFO', functionName, 'COMPLETE', `Generated matches for ${matches.length} client(s).`, '');

    if (summary) {
      SpreadsheetApp.getUi().alert(`Property Matcher Results\n\n${summary}`);
    } else {
      SpreadsheetApp.getUi().alert('No strong matches identified.');
    }
  } catch (error) {
    logToSheet_('ERROR', functionName, 'FAILED', error.message || error, error.stack || '');
    SpreadsheetApp.getUi().alert(`Property matcher failed: ${error.message || error}`);
  }
}

/**
 * Alias for legacy form calls.
 *
 * @return {!Array<!Object>}
 */
function _FORM_getClientList() {
  return buildClientListForForms_();
}

function getClientList() {
  return _FORM_getClientList();
}

function getClientData() {
  return _FORM_getClientList();
}

function getAllClientsForDropdown() {
  return _FORM_getClientList();
}

/**
 * Send a conversational request to Gemini.
 *
 * @param {string} message
 * @param {string=} context
 * @return {{success: boolean, response?: string, message?: string}}
 */
function sendToAI(message, context) {
  const functionName = 'sendToAI';
  try {
    if (!message) {
      throw new Error('Message is required.');
    }

    const promptParts = [];
    if (context) {
      promptParts.push('Context:', context, '---');
    }
    promptParts.push('Agent Message:', message);

    const responseText = _callGeminiTextOnly(promptParts.join('\n'));
    logToSheet_('INFO', functionName, 'COMPLETE', 'AI response generated.', '');
    return { success: true, response: responseText };
  } catch (e) {
    logToSheet_('ERROR', functionName, 'FAILED', e.message || e, e.stack || '');
    return { success: false, message: 'Error: ' + e.message };
  }
}

/**
 * Triggerable wrappers & helpers exposed via the custom menu.
 */
function runAiAnalysisNow() {
  const functionName = 'runAiAnalysisNow';
  try {
    ai_runFullAiAnalysis();
    SpreadsheetApp.getUi().alert('AI analysis completed. Check the Activity Log for details.');
  } catch (error) {
    logToSheet_('ERROR', functionName, 'FAILED', error.message || error, error.stack || '');
    SpreadsheetApp.getUi().alert(`AI analysis failed: ${error.message || error}`);
  }
}

function configureAllCredentials() {
  const functionName = 'configureAllCredentials';
  try {
    const props = PropertiesService.getScriptProperties();
    const keys = ['KVCORE_API_KEY', 'GEMINI_API_KEY', 'KVCORE_BOLDTRAIL_BASE_URL'];
    const missing = keys.filter(key => !props.getProperty(key));

    const ui = SpreadsheetApp.getUi();
    if (missing.length) {
      ui.alert(`Missing credential keys:\n${missing.join('\n')}\n\nSet them in Script Properties.`);
    } else {
      ui.alert('All required credentials are configured.');
    }
  } catch (error) {
    logToSheet_('ERROR', functionName, 'FAILED', error.message || error, error.stack || '');
    SpreadsheetApp.getUi().alert(`Credential check failed: ${error.message || error}`);
  }
}

function setupFastLeadSync() {
  const functionName = 'setupFastLeadSync';
  try {
    const existing = ScriptApp.getProjectTriggers();
    existing
      .filter(trigger => trigger.getHandlerFunction() === 'syncKvCoreContacts')
      .forEach(trigger => ScriptApp.deleteTrigger(trigger));

    ScriptApp.newTrigger('syncKvCoreContacts')
      .timeBased()
      .everyHours(1)
      .create();

    SpreadsheetApp.getUi().alert('kvCORE sync trigger scheduled to run hourly.');
    logToSheet_('INFO', functionName, 'COMPLETE', 'Hourly kvCORE sync trigger configured.', '');
  } catch (error) {
    logToSheet_('ERROR', functionName, 'FAILED', error.message || error, error.stack || '');
    SpreadsheetApp.getUi().alert(`Lead sync setup failed: ${error.message || error}`);
  }
}

function syncKvCoreContactsOnly() {
  const functionName = 'syncKvCoreContactsOnly';
  try {
    syncKvCoreContacts();
    SpreadsheetApp.getUi().alert('kvCORE sync completed.');
  } catch (error) {
    logToSheet_('ERROR', functionName, 'FAILED', error.message || error, error.stack || '');
    SpreadsheetApp.getUi().alert(`kvCORE sync failed: ${error.message || error}`);
  }
}

function initializeCrmSheet() {
  const functionName = 'initializeCrmSheet';
  try {
    _CONTROL_initializeCrmSheetLayout();
    initializeLogSheet_(ACTIVITY_LOG_SHEET_NAME);
    initializeLogSheet_(PIPELINE_SHEET_NAME);
    initializeLogSheet_(LISTINGS_INBOX_SHEET_NAME);
    getOrCreateActionQueueSheet_();
    SpreadsheetApp.getUi().alert('CRM layout refreshed.');
  } catch (error) {
    logToSheet_('ERROR', functionName, 'FAILED', error.message || error, error.stack || '');
    SpreadsheetApp.getUi().alert(`Initialization failed: ${error.message || error}`);
  }
}

function openAiChatDialog_() {
  const html = HtmlService.createHtmlOutputFromFile('ai_chat_dialog')
    .setWidth(420)
    .setHeight(520);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Mirror CRM row changes into the Active Pipeline sheet.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} rowNumber
 */
function _PIPELINE_updateVisualTracker(sheet, rowNumber) {
  if (!sheet || rowNumber <= HEADER_FREEZE_ROW) {
    return;
  }

  try {
    const statusCol = getColIndex(sheet, 'Status');
    if (statusCol <= 0) {
      return;
    }

    const status = sheet.getRange(rowNumber, statusCol).getDisplayValue();
    const pipelineSheet = getOrCreatePipelineSheet_();
    const activeStatuses = CONFIG.PIPELINE_ACTIVE_STATUSES;
    const removalStatuses = CONFIG.PIPELINE_REMOVAL_STATUSES;

    const keyValue = getRowKey_(sheet, rowNumber);
    const existingRow = findPipelineRow_(pipelineSheet, keyValue);

    if (activeStatuses.indexOf(status) !== -1) {
      const sourceValues = sheet.getRange(rowNumber, 1, 1, sheet.getLastColumn()).getValues()[0];
      const pipelineColumnCount = pipelineSheet.getLastColumn();
      const payload = new Array(pipelineColumnCount).fill('');
      const limit = Math.min(pipelineColumnCount, sourceValues.length);
      for (let i = 0; i < limit; i += 1) {
        payload[i] = sourceValues[i];
      }

      if (existingRow > 0) {
        pipelineSheet.getRange(existingRow, 1, 1, pipelineColumnCount).setValues([payload]);
      } else {
        pipelineSheet.appendRow(payload);
      }
    } else if (removalStatuses.indexOf(status) !== -1 || activeStatuses.indexOf(status) === -1) {
      if (existingRow > 0) {
        pipelineSheet.deleteRow(existingRow);
      }
    }
  } catch (error) {
    logToSheet_('ERROR', '_PIPELINE_updateVisualTracker', 'FAILED', error.message || error, error.stack || '');
  }
}

/**
 * Add an entry to the Priority Action Queue sheet.
 *
 * @param {{clientName: string, message: string, urgency: string, dueDate:(Date|string), status:(string|undefined), metadata:(string|undefined)}} item
 */
function _TOOL_createActionQueueItem(item) {
  if (!item) {
    return;
  }

  try {
    const sheet = getOrCreateActionQueueSheet_();
    const headers = ['Created', 'Client Name', 'Status', 'Urgency', 'Due Date', 'Action', 'Metadata'];
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(headers);
    }

    const row = [
      new Date(),
      item.clientName || '',
      item.status || '',
      item.urgency || 'Medium',
      item.dueDate || '',
      item.message || '',
      item.metadata || '',
    ];
    sheet.appendRow(row);
  } catch (error) {
    logToSheet_('ERROR', '_TOOL_createActionQueueItem', 'FAILED', error.message || error, error.stack || '');
  }
}

/**
 * Build a client list for forms and dropdowns.
 *
 * @return {!Array<!Object>}
 */
function buildClientListForForms_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(CRM_SHEET_NAME);
  if (!sheet || sheet.getLastRow() <= HEADER_FREEZE_ROW) {
    return [];
  }

  const nameCol = getColIndex(sheet, 'Client Name');
  const idCol = getColIndex(sheet, 'Client ID');
  const emailCol = getColIndex(sheet, 'Primary Email');
  const phoneCol = getColIndex(sheet, 'Primary Phone');
  const statusCol = getColIndex(sheet, 'Status');
  const stageCol = getColIndex(sheet, 'Process Stage') > 0 ? getColIndex(sheet, 'Process Stage') : getColIndex(sheet, 'Lead Stage');

  const dataRange = sheet.getRange(HEADER_FREEZE_ROW + 1, 1, sheet.getLastRow() - HEADER_FREEZE_ROW, sheet.getLastColumn());
  const values = dataRange.getValues();
  return values.map(row => ({
    clientId: idCol > 0 ? row[idCol - 1] : '',
    clientName: nameCol > 0 ? row[nameCol - 1] : '',
    email: emailCol > 0 ? row[emailCol - 1] : '',
    phone: phoneCol > 0 ? row[phoneCol - 1] : '',
    status: statusCol > 0 ? row[statusCol - 1] : '',
    processStage: stageCol > 0 ? row[stageCol - 1] : '',
  })).filter(entry => entry.clientName);
}

/**
 * Append a lead from webhook payload and flag for AI review.
 *
 * @param {!Object} payload
 * @return {{rowNumber: number, clientName: string}}
 */
function appendLeadToCrm_(payload) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(CRM_SHEET_NAME);
  if (!sheet) {
    throw new Error('CRM HQ sheet not found.');
  }

  const columnCount = sheet.getLastColumn();
  const row = new Array(columnCount).fill('');

  const columnMap = {
    'Client Name': payload.name || payload.fullName || '',
    'Primary Email': payload.email || '',
    'Primary Phone': payload.phone || '',
    'Status': payload.status || 'New Lead',
    'Lead Type': payload.type || payload.leadType || '',
    'Source': payload.source || 'Webhook',
    'Notes': payload.notes || payload.message || '',
    'Pipeline Category': payload.pipelineCategory || '',
    'Transaction Type': payload.transactionType || '',
    'Preferred Areas': payload.preferredAreas || '',
    'Price': payload.priceBudget || payload.price || '',
    'Record Owner': payload.owner || '',
  };

  Object.keys(columnMap).forEach(header => {
    const colIndex = getColIndex(sheet, header);
    if (colIndex > 0) {
      row[colIndex - 1] = columnMap[header];
    }
  });

  const lastUpdateCol = getColIndex(sheet, AI_LAST_UPDATE_HEADER);
  if (lastUpdateCol > 0) {
    row[lastUpdateCol - 1] = '2000-01-01';
  }

  const lastActivityCol = getColIndex(sheet, AI_LAST_ACTIVITY_HEADER);
  if (lastActivityCol > 0 && !row[lastActivityCol - 1]) {
    row[lastActivityCol - 1] = new Date();
  }

  sheet.appendRow(row);
  const rowNumber = sheet.getLastRow();
  _PIPELINE_updateVisualTracker(sheet, rowNumber);

  return {
    rowNumber,
    clientName: columnMap['Client Name'],
  };
}

/**
 * Force an AI re-analysis by setting the Last AI Update sentinel.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} rowNumber
 */
function flagRowForAi_(sheet, rowNumber) {
  const lastUpdateCol = getColIndex(sheet, AI_LAST_UPDATE_HEADER);
  if (lastUpdateCol <= 0) {
    return;
  }
  sheet.getRange(rowNumber, lastUpdateCol).setValue('2000-01-01');
}

/**
 * Collect listing data for AI matching.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} listingsSheet
 * @return {!Array<!Object>}
 */
function readListings_(listingsSheet) {
  if (listingsSheet.getLastRow() < 2) {
    return [];
  }

  const range = listingsSheet.getRange(2, 1, listingsSheet.getLastRow() - 1, listingsSheet.getLastColumn());
  const values = range.getValues();
  const headers = listingsSheet.getRange(1, 1, 1, listingsSheet.getLastColumn()).getDisplayValues()[0];
  return values
    .map(row => {
      const listing = {};
      headers.forEach((header, index) => {
        listing[header || `Col${index + 1}`] = row[index];
      });
      return listing;
    })
    .filter(listing => listing['Property Address'] || listing['Client Name'] || listing['Notes']);
}

/**
 * Build AI-driven property matches for active clients.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} crmSheet
 * @param {!Array<!Object>} listings
 * @return {!Array<{clientName: string, recommendation: string}>}
 */
function buildMatchesForClients_(crmSheet, listings) {
  if (crmSheet.getLastRow() <= HEADER_FREEZE_ROW) {
    return [];
  }

  const statusCol = getColIndex(crmSheet, 'Status');
  const nameCol = getColIndex(crmSheet, 'Client Name');
  const notesCol = getColIndex(crmSheet, 'Notes');
  const areasCol = getColIndex(crmSheet, 'Preferred Areas');
  const priceCol = getColIndex(crmSheet, 'Price');

  const dataRange = crmSheet.getRange(HEADER_FREEZE_ROW + 1, 1, crmSheet.getLastRow() - HEADER_FREEZE_ROW, crmSheet.getLastColumn());
  const values = dataRange.getValues();
  const matches = [];

  values.forEach(row => {
    const status = statusCol > 0 ? row[statusCol - 1] : '';
    if (CONFIG.PIPELINE_ACTIVE_STATUSES.indexOf(status) === -1) {
      return;
    }

    const clientName = nameCol > 0 ? row[nameCol - 1] : '';
    if (!clientName) {
      return;
    }

    const preferences = [
      areasCol > 0 ? `Preferred Areas: ${row[areasCol - 1]}` : '',
      priceCol > 0 ? `Budget: ${row[priceCol - 1]}` : '',
      notesCol > 0 ? `Notes: ${row[notesCol - 1]}` : '',
    ].filter(Boolean).join('\n');

    const prompt = [
      `Client: ${clientName}`,
      `Status: ${status}`,
      preferences || 'No specific preferences provided.',
      '',
      'Available Listings:',
      listings.slice(0, 10).map(listing => formatListingForPrompt_(listing)).join('\n---\n'),
      '',
      'Select the top 2 matches and explain why they are a fit in under 80 words.',
    ].join('\n');

    const recommendation = _callGeminiTextOnly(prompt, CONFIG.PROPERTY_MATCH_SYSTEM_PROMPT);
    matches.push({ clientName, recommendation });
  });

  return matches;
}

/**
 * Format a listing dictionary for inclusion in AI prompt context.
 *
 * @param {!Object} listing
 * @return {string}
 */
function formatListingForPrompt_(listing) {
  const address = listing['Property Address'] || listing['Address'] || 'Unknown Address';
  const price = listing['Price'] || listing['List Price'] || 'Unknown Price';
  const notes = listing['Notes'] || listing['Details'] || '';
  return `${address} | Price: ${price}\n${notes}`.trim();
}

/**
 * Call Gemini in text mode and return the response string.
 *
 * @param {string} prompt
 * @param {string=} systemPrompt
 * @return {string}
 */
function _callGeminiTextOnly(prompt, systemPrompt) {
  const props = PropertiesService.getScriptProperties();
  const apiKey = props.getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    throw new Error('Missing GEMINI_API_KEY script property.');
  }

  const model = CONFIG.GEMINI_TEXT_MODEL || 'models/gemini-1.5-flash-latest';
  const url = `https://generativelanguage.googleapis.com/v1beta/${model}:generateContent?key=${encodeURIComponent(apiKey)}`;
  const payload = {
    contents: [
      {
        role: 'user',
        parts: [{ text: prompt }],
      },
    ],
  };

  if (systemPrompt) {
    payload.systemInstruction = {
      role: 'system',
      parts: [{ text: systemPrompt }],
    };
  }

  const options = {
    method: 'post',
    muteHttpExceptions: true,
    contentType: 'application/json',
    payload: JSON.stringify(payload),
  };

  const response = fetchWithBackoff_(url, options, 2);
  if (response.getResponseCode() >= 400) {
    throw new Error(parseApiError_(response));
  }

  const json = JSON.parse(response.getContentText());
  const candidate = json && json.candidates && json.candidates[0];
  if (!candidate || !candidate.content || !candidate.content.parts || !candidate.content.parts.length) {
    throw new Error('No content returned from Gemini.');
  }

  return candidate.content.parts.map(part => part.text || '').join('').trim();
}

/**
 * Retrieve or create the action queue sheet.
 *
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getOrCreateActionQueueSheet_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(PRIORITY_QUEUE_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(PRIORITY_QUEUE_SHEET_NAME);
  }
  return sheet;
}

/**
 * Retrieve or create the Active Pipeline sheet with required structure.
 *
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getOrCreatePipelineSheet_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(PIPELINE_SHEET_NAME);
  if (!sheet) {
    sheet = initializeLogSheet_(PIPELINE_SHEET_NAME);
  }
  if (sheet.getLastColumn() < CRM_REQUIRED_HEADERS.length) {
    sheet.insertColumnsAfter(sheet.getLastColumn(), CRM_REQUIRED_HEADERS.length - sheet.getLastColumn());
  }
  return sheet;
}

/**
 * Find a pipeline row index using a composite key.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} pipelineSheet
 * @param {string} key
 * @return {number}
 */
function findPipelineRow_(pipelineSheet, key) {
  const frozenRows = Math.max(1, pipelineSheet.getFrozenRows());
  const dataStartRow = frozenRows + 1;
  if (!key || pipelineSheet.getLastRow() < dataStartRow) {
    return -1;
  }

  const keyCol = getColIndex(pipelineSheet, 'Client ID');
  const nameCol = getColIndex(pipelineSheet, 'Client Name');
  const dataRange = pipelineSheet.getRange(dataStartRow, 1, pipelineSheet.getLastRow() - frozenRows, pipelineSheet.getLastColumn());
  const values = dataRange.getValues();

  for (let i = 0; i < values.length; i += 1) {
    const row = values[i];
    const pipelineKey = keyCol > 0 ? row[keyCol - 1] : '';
    const pipelineName = nameCol > 0 ? row[nameCol - 1] : '';
    if ((pipelineKey && pipelineKey === key) || (!pipelineKey && pipelineName && pipelineName === key)) {
      return dataStartRow + i;
    }
  }
  return -1;
}

/**
 * Build a stable key for locating a CRM row in the pipeline sheet.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} rowNumber
 * @return {string}
 */
function getRowKey_(sheet, rowNumber) {
  const idCol = getColIndex(sheet, 'Client ID');
  if (idCol > 0) {
    const value = sheet.getRange(rowNumber, idCol).getDisplayValue();
    if (value) {
      return value;
    }
  }

  const nameCol = getColIndex(sheet, 'Client Name');
  if (nameCol > 0) {
    return sheet.getRange(rowNumber, nameCol).getDisplayValue();
  }
  return '';
}
