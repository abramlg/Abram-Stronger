/**
 * kvCORE synchronization logic for importing and updating CRM contacts.
 */

const KVCORE_DEFAULT_BATCH_SIZE = 200;

/**
 * Primary entry point for syncing kvCORE contacts into the CRM sheet.
 */
function syncKvCoreContacts() {
  const functionName = 'syncKvCoreContacts';
  try {
    logToSheet_('INFO', functionName, 'START', 'Beginning kvCORE contact synchronization.', '');

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getSheetByName(CRM_SHEET_NAMES.HQ);
    if (!sheet) {
      throw new Error('CRM HQ sheet not found. Run _CONTROL_initializeCrmSheetLayout first.');
    }

    const columnIndexes = resolveKvCoreColumnIndexes_(sheet);
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();

    const existingContacts = new Map();
    const existingByEmail = new Map();
    const existingByPhone = new Map();

    if (lastRow > HEADER_FREEZE_ROW) {
      const dataRange = sheet.getRange(HEADER_FREEZE_ROW + 1, 1, lastRow - HEADER_FREEZE_ROW, lastColumn);
      const dataValues = dataRange.getValues();

      dataValues.forEach((row, index) => {
        const rowNumber = HEADER_FREEZE_ROW + 1 + index;
        const entry = buildExistingEntry_(row, rowNumber, columnIndexes);
        if (!entry) {
          return;
        }

        if (entry.kvcoreId) {
          existingContacts.set(entry.kvcoreId, entry);
        }

        if (entry.emailKey) {
          existingByEmail.set(entry.emailKey, entry);
        }

        if (entry.phoneKey) {
          existingByPhone.set(entry.phoneKey, entry);
        }
      });
    }

    const apiContacts = fetchAllKvCoreContacts_();
    if (!apiContacts.length) {
      logToSheet_('INFO', functionName, 'NO_CONTACTS', 'No kvCORE contacts retrieved.', '');
      return;
    }

    const rowsToUpdate = [];
    const pipelineUpdates = [];
    const rowsToAppend = [];

    apiContacts.forEach(contact => {
      const processed = processKvCoreContactWithLinks_(contact, columnIndexes);
      const kvcoreId = processed.kvcoreId;
      const emailKey = processed.emailKey;
      const phoneKey = processed.phoneKey;

      let entry = null;
      if (kvcoreId && existingContacts.has(kvcoreId)) {
        entry = existingContacts.get(kvcoreId);
      } else if (emailKey && existingByEmail.has(emailKey)) {
        entry = existingByEmail.get(emailKey);
      } else if (phoneKey && existingByPhone.has(phoneKey)) {
        entry = existingByPhone.get(phoneKey);
      }

      if (entry) {
        const updatedRow = applyKvCoreUpdatesToRow_(entry.values.slice(), processed.updates, columnIndexes, entry.source);
        rowsToUpdate.push({
          rowNumber: entry.rowNumber,
          values: updatedRow,
          previousStatus: entry.status,
          newStatus: processed.updates.Status || entry.status,
          clientName: processed.updates['Client Name'] || entry.clientName,
        });
      } else {
        const newRow = buildNewKvCoreRow_(processed.updates, columnIndexes, lastColumn);
        rowsToAppend.push(newRow);
      }
    });

    rowsToUpdate.forEach(update => {
      sheet.getRange(update.rowNumber, 1, 1, lastColumn).setValues([update.values]);
      pipelineUpdates.push(update);
    });

    if (rowsToAppend.length) {
      const startRow = sheet.getLastRow() + 1;
      sheet.insertRowsAfter(sheet.getLastRow(), rowsToAppend.length);
      sheet.getRange(startRow, 1, rowsToAppend.length, lastColumn).setValues(rowsToAppend);
    }

    pipelineUpdates.forEach(update => {
      _Transaction_initializePipeline(sheet, columnIndexes, update.rowNumber, update.previousStatus, update.newStatus, update.clientName);
    });

    logToSheet_('INFO', functionName, 'COMPLETE', `kvCORE sync finished. Updated ${rowsToUpdate.length} row(s), added ${rowsToAppend.length} row(s).`, '');
  } catch (error) {
    logToSheet_('ERROR', functionName, 'FAILED', error.message || error, error.stack || '');
    throw error;
  }
}

/**
 * Build a structured representation of an existing sheet row for indexing.
 *
 * @param {!Array<*>} row
 * @param {number} rowNumber
 * @param {!Object<string, number>} columnIndexes
 * @return {?{rowNumber: number, kvcoreId: string, emailKey: string, phoneKey: string, status: string, source: string, clientName: string, values: !Array<*>}}
 */
function buildExistingEntry_(row, rowNumber, columnIndexes) {
  const kvcoreCol = columnIndexes['kvCORE ID'];
  const emailCol = columnIndexes['Primary Email'];
  const phoneCol = columnIndexes['Primary Phone'];
  const statusCol = columnIndexes['Status'];
  const sourceCol = columnIndexes['Source'];
  const nameCol = columnIndexes['Client Name'];

  const kvcoreId = kvcoreCol ? String(row[kvcoreCol - 1] || '').trim() : '';
  const email = emailCol ? String(row[emailCol - 1] || '') : '';
  const phone = phoneCol ? String(row[phoneCol - 1] || '') : '';
  const status = statusCol ? String(row[statusCol - 1] || '') : '';
  const source = sourceCol ? String(row[sourceCol - 1] || '') : '';
  const clientName = nameCol ? String(row[nameCol - 1] || '') : '';

  if (!kvcoreId && !email && !phone) {
    return null;
  }

  return {
    rowNumber,
    kvcoreId,
    emailKey: normalizeEmail_(email),
    phoneKey: normalizePhone_(phone),
    status,
    source,
    clientName,
    values: row,
  };
}

/**
 * Apply kvCORE-derived updates to an existing row snapshot.
 *
 * @param {!Array<*>} rowValues
 * @param {!Object<string, *>} updates
 * @param {!Object<string, number>} columnIndexes
 * @param {string} existingSource
 * @return {!Array<*>}
 */
function applyKvCoreUpdatesToRow_(rowValues, updates, columnIndexes, existingSource) {
  Object.keys(updates).forEach(header => {
    const column = columnIndexes[header];
    if (column) {
      rowValues[column - 1] = updates[header];
    }
  });

  const sourceCol = columnIndexes['Source'];
  if (sourceCol && existingSource === 'Local') {
    rowValues[sourceCol - 1] = 'kvCORE';
  }

  const kvcoreCol = columnIndexes['kvCORE ID'];
  if (kvcoreCol && !rowValues[kvcoreCol - 1] && updates['kvCORE ID']) {
    rowValues[kvcoreCol - 1] = updates['kvCORE ID'];
  }

  return rowValues;
}

/**
 * Construct a new CRM row seeded with kvCORE information.
 *
 * @param {!Object<string, *>} updates
 * @param {!Object<string, number>} columnIndexes
 * @param {number} columnCount
 * @return {!Array<*>}
 */
function buildNewKvCoreRow_(updates, columnIndexes, columnCount) {
  const row = new Array(columnCount).fill('');
  Object.keys(updates).forEach(header => {
    const column = columnIndexes[header] || resolveHeaderIndex_(header);
    if (column > 0) {
      row[column - 1] = updates[header];
    }
  });
  return row;
}

/**
 * Resolve the column index for a header using the cached CRM mapping.
 *
 * @param {string} header
 * @return {number}
 */
function resolveHeaderIndex_(header) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(CRM_SHEET_NAMES.HQ);
  if (!sheet) {
    return -1;
  }
  return getColIndex(sheet, header);
}

/**
 * Handle pipeline initialization activities when statuses advance.
 *
 * @param {!GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {!Object<string, number>} columnIndexes
 * @param {number} rowNumber
 * @param {string} previousStatus
 * @param {string} newStatus
 * @param {string} clientName
 */
function _Transaction_initializePipeline(sheet, columnIndexes, rowNumber, previousStatus, newStatus, clientName) {
  if (previousStatus === 'New Lead' && newStatus === 'Active') {
    const processStageCol = columnIndexes['Process Stage'] || columnIndexes['Lead Stage'];
    if (processStageCol) {
      sheet.getRange(rowNumber, processStageCol).setValue('Initial Consultation');
    }

    if (typeof _TOOL_createActionQueueItem === 'function') {
      try {
        _TOOL_createActionQueueItem({
          clientName: clientName || 'Unnamed Client',
          reason: 'Status moved to Active from New Lead',
          sheetRow: rowNumber,
          createdAt: new Date(),
        });
      } catch (error) {
        logToSheet_('ERROR', '_Transaction_initializePipeline', 'ACTION_QUEUE_FAILED', error.message || error, error.stack || '');
      }
    }
  }
}

/**
 * Convert a kvCORE API contact into CRM header updates.
 *
 * @param {!Object} contact
 * @param {!Object<string, number>} columnIndexes
 * @return {{kvcoreId: string, emailKey: string, phoneKey: string, updates: !Object<string, *>, clientName: string}}
 */
function processKvCoreContactWithLinks_(contact, columnIndexes) {
  const kvcoreId = String(getContactValue_(contact, 'id') || getContactValue_(contact, 'kvcore_id') || '').trim();
  const firstName = getContactValue_(contact, 'first_name') || getContactValue_(contact, 'name.first') || '';
  const lastName = getContactValue_(contact, 'last_name') || getContactValue_(contact, 'name.last') || '';
  const clientName = `${firstName} ${lastName}`.trim() || getContactValue_(contact, 'name') || 'Unknown Client';

  const rawEmail = getPrimaryEmail_(contact);
  const rawPhone = getPrimaryPhone_(contact);
  const emailKey = normalizeEmail_(rawEmail);
  const phoneKey = normalizePhone_(rawPhone);

  const translatedStatus = translateStatus_(getContactValue_(contact, 'status') || getContactValue_(contact, 'stage'));
  const leadStage = getContactValue_(contact, 'sub_status') || getContactValue_(contact, 'pipeline_sub_status') || '';
  const processStage = getContactValue_(contact, 'process_stage') || getContactValue_(contact, 'pipeline_stage') || leadStage;
  const assignedAgent = getContactValue_(contact, 'assigned_agent.name') || getContactValue_(contact, 'assigned_to') || '';
  const pipelineCategory = getContactValue_(contact, 'pipeline_category') || '';
  const transactionType = getContactValue_(contact, 'transaction_type') || '';
  const leadType = getContactValue_(contact, 'lead_type') || '';
  const source = (getContactValue_(contact, 'source') || 'kvCORE').toString();

  const stats = extractCommunicationStats_(contact);
  const history = buildCommunicationHistory_(contact, stats);

  const updates = {};
  assignIfPresent_(updates, columnIndexes, 'kvCORE ID', kvcoreId);
  assignIfPresent_(updates, columnIndexes, 'Client Name', clientName);
  assignIfPresent_(updates, columnIndexes, 'Primary Email', rawEmail);
  assignIfPresent_(updates, columnIndexes, 'Primary Phone', rawPhone);
  assignIfPresent_(updates, columnIndexes, 'Status', translatedStatus);
  assignIfPresent_(updates, columnIndexes, 'Lead Stage', leadStage);
  assignIfPresent_(updates, columnIndexes, 'Process Stage', processStage);
  assignIfPresent_(updates, columnIndexes, 'Record Owner', assignedAgent);
  assignIfPresent_(updates, columnIndexes, 'Pipeline Category', pipelineCategory);
  assignIfPresent_(updates, columnIndexes, 'Transaction Type', transactionType);
  assignIfPresent_(updates, columnIndexes, 'Lead Type', leadType);
  assignIfPresent_(updates, columnIndexes, 'Source', source);
  assignIfPresent_(updates, columnIndexes, 'Last Synced', new Date());

  assignIfPresent_(updates, columnIndexes, 'Last Contacted', stats.lastContacted);

  if (history) {
    assignIfPresent_(updates, columnIndexes, 'Notes', history);
  }

  const boldTrailLink = generateBoldTrailLink_(kvcoreId);
  if (boldTrailLink && updates['Notes']) {
    updates['Notes'] = `${updates['Notes']}\nBoldTrail: ${boldTrailLink}`;
  }

  return {
    kvcoreId,
    emailKey,
    phoneKey,
    clientName,
    updates,
  };
}

/**
 * Generate a BoldTrail CRM link for quick navigation.
 *
 * @param {string} kvcoreId
 * @return {string}
 */
function generateBoldTrailLink_(kvcoreId) {
  if (!kvcoreId) {
    return '';
  }

  const props = PropertiesService.getScriptProperties();
  const baseUrl = props.getProperty('KVCORE_BOLDTRAIL_BASE_URL') || 'app.boldtrail.com';
  const sanitizedBase = baseUrl.replace(/^https?:\/\//i, '');
  return `https://${sanitizedBase}/contacts?cid=${encodeURIComponent(kvcoreId)}`;
}

/**
 * Retrieve all kvCORE contacts, handling pagination automatically.
 *
 * @return {!Array<!Object>}
 */
function fetchAllKvCoreContacts_() {
  const props = PropertiesService.getScriptProperties();
  const apiKey = props.getProperty('KVCORE_API_KEY');
  if (!apiKey) {
    throw new Error('Missing KVCORE_API_KEY script property.');
  }

  const baseUrl = props.getProperty('KVCORE_API_BASE_URL') || 'https://api.kvcore.com/api/v2';
  const contacts = [];
  let page = 1;
  let hasMore = true;

  while (hasMore) {
    const url = `${baseUrl}/contacts?page=${page}&per_page=${KVCORE_DEFAULT_BATCH_SIZE}`;
    const options = {
      method: 'get',
      muteHttpExceptions: true,
      headers: {
        Authorization: `Bearer ${apiKey}`,
        Accept: 'application/json',
      },
    };

    const response = fetchWithBackoff_(url, options, 2);
    const status = response.getResponseCode();
    if (status >= 400) {
      throw new Error(parseApiError_(response));
    }

    const payload = JSON.parse(response.getContentText() || '{}');
    const batch = payload.contacts || payload.data || [];
    if (Array.isArray(batch) && batch.length) {
      contacts.push.apply(contacts, batch);
    }

    const nextPage = payload.next_page || (payload.pagination && payload.pagination.next);
    if (nextPage) {
      page = typeof nextPage === 'number' ? nextPage : nextPage.page || page + 1;
    } else {
      hasMore = false;
    }

    if (!nextPage) {
      hasMore = false;
    }
  }

  return contacts;
}

/**
 * Extract communication statistics (last contact / activity) from a kvCORE contact.
 *
 * @param {!Object} contact
 * @return {{lastContacted: (Date|''), lastActivity: (Date|''), lastNote: string}}
 */
function extractCommunicationStats_(contact) {
  const stats = contact.communication_stats || contact.communicationStats || {};
  const lastContacted = stats.last_contact_at || stats.last_contacted || contact.last_contacted;
  const lastActivity = stats.last_activity_at || contact.updated_at || contact.last_activity_at;
  const lastNote = (stats.last_note && stats.last_note.body) || (contact.last_note && contact.last_note.body) || '';

  return {
    lastContacted: toValidDate_(lastContacted),
    lastActivity: toValidDate_(lastActivity),
    lastNote: lastNote || '',
  };
}

/**
 * Build a condensed communication history string for CRM visibility.
 *
 * @param {!Object} contact
 * @param {{lastNote: string}=} stats
 * @return {string}
 */
function buildCommunicationHistory_(contact, stats) {
  const interactions = contact.communications || contact.communication_history || [];
  if (Array.isArray(interactions) && interactions.length) {
    const latest = interactions.slice(-5).map(entry => {
      const timestamp = entry.date || entry.created_at || entry.timestamp;
      const label = entry.type || entry.channel || 'Touch';
      const summary = entry.summary || entry.body || entry.note || '';
      const formattedDate = timestamp ? new Date(timestamp).toISOString().split('T')[0] : 'Unknown';
      return `[${formattedDate}] ${label}: ${summary}`.trim();
    });
    return latest.join('\n');
  }

  const derived = stats || extractCommunicationStats_(contact);
  if (derived.lastNote) {
    return derived.lastNote;
  }

  const fallbackNotes = getContactValue_(contact, 'notes');
  return Array.isArray(fallbackNotes) ? fallbackNotes.join('\n') : (fallbackNotes || '');
}

/**
 * Safely extract deeply nested kvCORE values.
 *
 * @param {!Object} contact
 * @param {string} path
 * @return {*}
 */
function getContactValue_(contact, path) {
  if (!contact || !path) {
    return '';
  }
  const segments = path.split('.');
  let cursor = contact;
  for (let i = 0; i < segments.length; i++) {
    if (cursor == null) {
      return '';
    }
    const key = segments[i];
    if (Array.isArray(cursor)) {
      cursor = cursor[0];
    }
    cursor = cursor[key];
  }
  return cursor == null ? '' : cursor;
}

/**
 * Translate kvCORE statuses into CRM-friendly equivalents.
 *
 * @param {string} status
 * @return {string}
 */
function translateStatus_(status) {
  if (!status) {
    return 'New Lead';
  }
  const normalized = String(status).toLowerCase();
  const STATUS_MAP = {
    active: 'Active',
    buyer: 'Active',
    seller: 'Active',
    prospect: 'New Lead',
    lead: 'New Lead',
    new: 'New Lead',
    nurture: 'Nurture',
    cold: 'Nurture',
    warm: 'Active',
    hot: 'Active',
    pending: 'Pending',
    contract: 'Pending',
    closed: 'Closed',
    sold: 'Closed',
    dead: 'Archive',
    archived: 'Archive',
  };
  return STATUS_MAP[normalized] || status;
}

/**
 * Normalize an email address for de-duplication.
 *
 * @param {string} email
 * @return {string}
 */
function normalizeEmail_(email) {
  return email ? String(email).trim().toLowerCase() : '';
}

/**
 * Normalize a phone number for de-duplication.
 *
 * @param {string} phone
 * @return {string}
 */
function normalizePhone_(phone) {
  return phone ? String(phone).replace(/\D+/g, '') : '';
}

/**
 * Convert arbitrary input into a valid Date object or empty string.
 *
 * @param {*} value
 * @return {(Date|'')}
 */
function toValidDate_(value) {
  if (!value) {
    return '';
  }
  const date = value instanceof Date ? value : new Date(value);
  return isNaN(date.getTime()) ? '' : date;
}

/**
 * Resolve kvCORE-relevant column indexes.
 *
 * @param {!GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @return {!Object<string, number>}
 */
function resolveKvCoreColumnIndexes_(sheet) {
  const headers = [
    'kvCORE ID',
    'Client Name',
    'Primary Email',
    'Primary Phone',
    'Status',
    'Lead Stage',
    'Process Stage',
    'Source',
    'Record Owner',
    'Pipeline Category',
    'Transaction Type',
    'Lead Type',
    'Last Contacted',
    'Last Synced',
    'Notes',
    'Action Item',
  ];

  const indexes = {};
  headers.forEach(header => {
    const index = getColIndex(sheet, header);
    if (index > 0) {
      indexes[header] = index;
    }
  });

  ['Client Name', 'Primary Email', 'Primary Phone', 'Status', 'Source', 'kvCORE ID'].forEach(required => {
    if (!indexes[required]) {
      throw new Error(`Missing required CRM column: ${required}`);
    }
  });

  return indexes;
}

/**
 * Assign a value to the updates map when the target column exists.
 *
 * @param {!Object<string, *>} updates
 * @param {!Object<string, number>} columnIndexes
 * @param {string} header
 * @param {*} value
 */
function assignIfPresent_(updates, columnIndexes, header, value) {
  if (!columnIndexes[header]) {
    return;
  }
  if (value === undefined || value === null || value === '') {
    return;
  }
  updates[header] = value;
}

/**
 * Determine the primary email value from a kvCORE contact.
 *
 * @param {!Object} contact
 * @return {string}
 */
function getPrimaryEmail_(contact) {
  const email = getContactValue_(contact, 'email');
  if (email) {
    return email;
  }
  const emails = getContactValue_(contact, 'emails');
  if (Array.isArray(emails) && emails.length) {
    return emails[0].value || emails[0].email || '';
  }
  return '';
}

/**
 * Determine the primary phone value from a kvCORE contact.
 *
 * @param {!Object} contact
 * @return {string}
 */
function getPrimaryPhone_(contact) {
  const phone = getContactValue_(contact, 'phone');
  if (phone) {
    return phone;
  }
  const phones = getContactValue_(contact, 'phones');
  if (Array.isArray(phones) && phones.length) {
    return phones[0].number || phones[0].value || '';
  }
  return '';
}
