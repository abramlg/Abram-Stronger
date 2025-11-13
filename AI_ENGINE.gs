/**
 * AI engine responsible for orchestrating Gemini analyses for CRM records.
 */

const AI_ANALYSIS_BATCH_SIZE = 5;
const AI_ANALYSIS_JSON_HEADER = 'AI Analysis JSON';
const AI_LAST_UPDATE_HEADER = 'Last AI Update';
const AI_LAST_ACTIVITY_HEADER = 'Last Activity Date';
const AI_FALLBACK_ACTIVITY_HEADER = 'Last Contacted';
const AI_CALL_NOTES_HEADER = 'Call Text Notes';
const AI_FALLBACK_NOTES_HEADER = 'Notes';
const AI_PROCESS_STAGE_HEADER = 'Process Stage';
const AI_FALLBACK_STAGE_HEADER = 'Lead Stage';

/**
 * Run a full AI analysis sweep over CRM records that require it.
 */
function ai_runFullAiAnalysis() {
  const functionName = 'ai_runFullAiAnalysis';
  try {
    logToSheet_('INFO', functionName, 'START', 'Beginning AI analysis sweep.', '');

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getSheetByName(CRM_SHEET_NAMES.HQ);
    if (!sheet) {
      throw new Error('CRM HQ sheet not found.');
    }

    const lastRow = sheet.getLastRow();
    if (lastRow <= HEADER_FREEZE_ROW) {
      logToSheet_('INFO', functionName, 'NO_DATA', 'No client rows available for analysis.', '');
      return;
    }

    const columnIndexes = resolveAiColumnIndexes_(sheet);
    validateAiColumnIndexes_(columnIndexes);

    const dataRange = sheet.getRange(HEADER_FREEZE_ROW + 1, 1, lastRow - HEADER_FREEZE_ROW, sheet.getLastColumn());
    const values = dataRange.getValues();

    const targets = [];
    values.forEach((row, index) => {
      const rowNumber = HEADER_FREEZE_ROW + 1 + index;
      const lastActivity = toDate_(row[columnIndexes.lastActivityDate - 1]);
      if (!lastActivity) {
        return;
      }

      const lastUpdate = toDate_(row[columnIndexes.lastAiUpdate - 1]);
      const needsAnalysis = !lastUpdate || lastUpdate.getTime() < lastActivity.getTime();
      if (!needsAnalysis) {
        return;
      }

      const record = {
        rowNumber,
        clientName: row[columnIndexes.clientName - 1] || '',
        status: row[columnIndexes.status - 1] || '',
        processStage: row[columnIndexes.processStage - 1] || '',
        callNotes: row[columnIndexes.callNotes - 1] || '',
        lastActivity,
      };
      targets.push(record);
    });

    if (!targets.length) {
      logToSheet_('INFO', functionName, 'UP_TO_DATE', 'All clients are up to date with AI analysis.', '');
      return;
    }

    logToSheet_('INFO', functionName, 'PROCESSING', `Processing ${targets.length} client(s) with AI analysis.`, '');

    for (let i = 0; i < targets.length; i += AI_ANALYSIS_BATCH_SIZE) {
      const batch = targets.slice(i, i + AI_ANALYSIS_BATCH_SIZE);
      batch.forEach(target => {
        const prompt = ai_buildAnalysisPrompt_(target);
        const analysis = ai_generateAiAnalysis(prompt);

        updateAiAnalysisRow_(sheet, columnIndexes, target.rowNumber, analysis);
        handleUnansweredQuestions_(target, analysis);
      });

      if (i + AI_ANALYSIS_BATCH_SIZE < targets.length) {
        Utilities.sleep(500);
      }
    }

    logToSheet_('INFO', functionName, 'COMPLETE', `AI analysis completed for ${targets.length} client(s).`, '');
  } catch (error) {
    logToSheet_('ERROR', functionName, 'FAILED', error.message || error, error.stack || '');
    throw error;
  }
}

/**
 * Build the AI prompt context for a given client record.
 *
 * @param {{clientName: string, status: string, processStage: string, callNotes: string, lastActivity: Date}} record
 * @return {string}
 */
function ai_buildAnalysisPrompt_(record) {
  const safeName = record.clientName || 'Unknown Client';
  const safeStatus = record.status || 'Unknown Status';
  const safeStage = record.processStage || 'Unknown Stage';
  const safeNotes = record.callNotes || 'No recent call notes available.';
  const lastActivityText = record.lastActivity ? record.lastActivity.toISOString().split('T')[0] : 'Unknown';

  return [
    'You are assisting a real estate CRM team. Analyze the following client context and respond using the specified JSON schema.',
    '',
    `CLIENT_NAME: ${safeName}`,
    `STATUS: ${safeStatus}`,
    `PROCESS_STAGE: ${safeStage}`,
    `LAST_ACTIVITY_DATE: ${lastActivityText}`,
    'CALL_TEXT_NOTES:',
    safeNotes,
    '',
    'Provide concise, data-rich insights that a real estate professional can act on immediately.',
  ].join('\n');
}

/**
 * Call the Gemini API to generate AI analysis.
 *
 * @param {string} prompt
 * @return {{aiScore:number, engagementScore:number, urgency:string, buyingSignals:!Array<string>, sentiment:string, lastContactDays:number, priceRange:string, preferredAreas:!Array<string>, dealProbability:number, summary:string, recommendedAction:string, unansweredQuestions:!Array<string>, rapportOpportunities:!Array<string>}}
 */
function ai_generateAiAnalysis(prompt) {
  const functionName = 'ai_generateAiAnalysis';
  const props = PropertiesService.getScriptProperties();
  const apiKey = props.getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    throw new Error('Missing GEMINI_API_KEY script property.');
  }

  const modelName = 'models/gemini-1.5-flash-latest';
  const url = `https://generativelanguage.googleapis.com/v1beta/${modelName}:generateContent?key=${encodeURIComponent(apiKey)}`;

  const systemPrompt = [
    'You are an elite real estate sales strategist generating insights for agents.',
    'Return a JSON object that exactly matches the following schema:',
    '{ "aiScore": 0, "engagementScore": 0, "urgency": "N/A", "buyingSignals": [], "sentiment": "N/A", "lastContactDays": 0, "priceRange": "Unknown", "preferredAreas": [], "dealProbability": 0, "summary": "", "recommendedAction": "", "unansweredQuestions": [], "rapportOpportunities": [] }',
    'Do not include any additional keys or commentary.',
  ].join('\n');

  const payload = {
    systemInstruction: {
      role: 'system',
      parts: [{ text: systemPrompt }],
    },
    contents: [
      {
        role: 'user',
        parts: [{ text: prompt }],
      },
    ],
    generationConfig: {
      responseMimeType: 'application/json',
    },
  };

  const options = {
    method: 'post',
    muteHttpExceptions: true,
    contentType: 'application/json',
    payload: JSON.stringify(payload),
  };

  try {
    const response = fetchWithBackoff_(url, options, 2);
    const responseCode = response.getResponseCode();
    const text = response.getContentText();
    if (responseCode >= 400) {
      throw new Error(parseApiError_(response));
    }

    const json = JSON.parse(text);
    const candidate = json && json.candidates && json.candidates[0];
    if (!candidate || !candidate.content || !candidate.content.parts || !candidate.content.parts.length) {
      throw new Error('No AI content returned.');
    }

    const aiText = candidate.content.parts[0].text;
    if (!aiText) {
      throw new Error('Empty AI response text.');
    }

    return JSON.parse(aiText);
  } catch (error) {
    logToSheet_('ERROR', functionName, 'API_ERROR', error.message || error, error.stack || '');
    throw error;
  }
}

/**
 * Ensure unanswered questions create action queue items when available.
 *
 * @param {{clientName: string, rowNumber: number}} target
 * @param {{unansweredQuestions: !Array<string>, recommendedAction: string, urgency: string}} analysis
 */
function handleUnansweredQuestions_(target, analysis) {
  if (!analysis || !analysis.unansweredQuestions || !analysis.unansweredQuestions.length) {
    return;
  }

  if (typeof _TOOL_createActionQueueItem === 'function') {
    try {
      _TOOL_createActionQueueItem({
        clientName: target.clientName,
        questions: analysis.unansweredQuestions,
        recommendedAction: analysis.recommendedAction || '',
        urgency: analysis.urgency || 'N/A',
      });
    } catch (error) {
      logToSheet_('ERROR', 'handleUnansweredQuestions_', 'ACTION_QUEUE_FAILED', error.message || error, error.stack || '');
    }
  } else {
    logToSheet_('WARN', 'handleUnansweredQuestions_', 'MISSING_HANDLER', 'Action queue tool is not available.', '');
  }
}

/**
 * Update a sheet row with the AI analysis payload.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {{analysisJson: number, lastAiUpdate: number}} columnIndexes
 * @param {number} rowNumber
 * @param {Object} analysis
 */
function updateAiAnalysisRow_(sheet, columnIndexes, rowNumber, analysis) {
  const now = new Date();
  const jsonText = JSON.stringify(analysis || {});

  if (columnIndexes.analysisJson > 0) {
    sheet.getRange(rowNumber, columnIndexes.analysisJson).setValue(jsonText);
  }

  if (columnIndexes.lastAiUpdate > 0) {
    sheet.getRange(rowNumber, columnIndexes.lastAiUpdate).setValue(now);
  }
}

/**
 * Resolve the column indexes used by the AI engine.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @return {{clientName:number,status:number,processStage:number,callNotes:number,lastAiUpdate:number,lastActivityDate:number,analysisJson:number}}
 */
function resolveAiColumnIndexes_(sheet) {
  const processStageCol = getColIndex(sheet, AI_PROCESS_STAGE_HEADER);
  const fallbackStageCol = processStageCol > 0 ? processStageCol : getColIndex(sheet, AI_FALLBACK_STAGE_HEADER);
  const callNotesCol = getColIndex(sheet, AI_CALL_NOTES_HEADER);
  const fallbackNotesCol = callNotesCol > 0 ? callNotesCol : getColIndex(sheet, AI_FALLBACK_NOTES_HEADER);
  const activityCol = getColIndex(sheet, AI_LAST_ACTIVITY_HEADER);
  const fallbackActivityCol = activityCol > 0 ? activityCol : getColIndex(sheet, AI_FALLBACK_ACTIVITY_HEADER);
  const analysisCol = getColIndex(sheet, AI_ANALYSIS_JSON_HEADER);

  return {
    clientName: getColIndex(sheet, 'Client Name'),
    status: getColIndex(sheet, 'Status'),
    processStage: fallbackStageCol,
    callNotes: fallbackNotesCol,
    lastAiUpdate: getColIndex(sheet, AI_LAST_UPDATE_HEADER),
    lastActivityDate: fallbackActivityCol,
    analysisJson: analysisCol > 0 ? analysisCol : getColIndex(sheet, 'Last AI Summary'),
  };
}

/**
 * Validate that required columns exist before running analysis.
 *
 * @param {{clientName:number,status:number,processStage:number,callNotes:number,lastAiUpdate:number,lastActivityDate:number,analysisJson:number}} indexes
 */
function validateAiColumnIndexes_(indexes) {
  const missing = [];
  Object.keys(indexes).forEach(key => {
    if (indexes[key] <= 0) {
      missing.push(key);
    }
  });

  if (missing.length) {
    throw new Error(`Missing required CRM columns for AI analysis: ${missing.join(', ')}`);
  }
}

/**
 * Convert a cell value into a Date if possible.
 *
 * @param {*} value
 * @return {Date|null}
 */
function toDate_(value) {
  if (!value) {
    return null;
  }

  if (value instanceof Date && !isNaN(value.getTime())) {
    return value;
  }

  const parsed = new Date(value);
  return isNaN(parsed.getTime()) ? null : parsed;
}
