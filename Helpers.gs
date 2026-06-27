function normalizeOps(value) {
  if (!value) return '';
  return value.toString().replace(/\D/g, '').trim();
}

function normalizeStatus(value) {
  const clean = (value || 'Pending').toString().trim();
  return VALID_STATUSES.indexOf(clean) !== -1 ? clean : 'Pending';
}

function parseDate(value) {
  if (!value) return null;
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) return value;

  const text = value.toString().trim();
  const direct = new Date(text);
  if (!isNaN(direct.getTime())) return direct;

  const slashMatch = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  if (slashMatch) {
    const first = Number(slashMatch[1]);
    const second = Number(slashMatch[2]);
    const year = Number(slashMatch[3]);
    const hours = Number(slashMatch[4] || 0);
    const minutes = Number(slashMatch[5] || 0);
    const seconds = Number(slashMatch[6] || 0);

    let month = first;
    let day = second;
    if (first > 12 && second <= 12) {
      day = first;
      month = second;
    }

    const parsed = new Date(year, month - 1, day, hours, minutes, seconds);
    return isNaN(parsed.getTime()) ? null : parsed;
  }

  const dashParts = text.split('-');
  if (dashParts.length === 3) {
    const parsed = new Date(Number(dashParts[0]), Number(dashParts[1]) - 1, Number(dashParts[2]));
    return isNaN(parsed.getTime()) ? null : parsed;
  }

  return null;
}

function getDaysPending_(dateValue) {
  const ticketDate = parseDate(dateValue);
  if (!ticketDate) return 0;
  const start = new Date(ticketDate.getFullYear(), ticketDate.getMonth(), ticketDate.getDate());
  const today = new Date();
  const end = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  return Math.max(0, Math.floor((end.getTime() - start.getTime()) / 86400000));
}

function escapeHtml_(value) {
  return (value == null ? '' : value.toString())
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function safeUrl_(value) {
  const url = (value || '').toString().trim();
  if (!url) return '';
  return /^https?:\/\//i.test(url) ? url : '';
}

function getSpreadsheet_() {
  try {
    const spreadsheetId = getTicketsSpreadsheetId_();
    if (spreadsheetId) return SpreadsheetApp.openById(spreadsheetId);
  } catch (e) {
    console.error('Failed to open tickets spreadsheet by ID:', e);
  }

  try {
    const spreadsheetUrl = getTicketsSheetUrl_();
    if (spreadsheetUrl) return SpreadsheetApp.openByUrl(spreadsheetUrl);
  } catch (e) {
    console.error('Failed to open tickets spreadsheet by URL:', e);
  }

  const active = SpreadsheetApp.getActive();
  if (active) return active;
  throw new Error('Tickets spreadsheet is not accessible. Set TICKETS_SPREADSHEET_ID or TICKETS_SHEET_URL in Script Properties.');
}

function getSheet_() {
  const ss = getSpreadsheet_();

  let sheet = null;
  const sheetGid = getTicketsSheetGid_();
  if (sheetGid) {
    sheet = ss.getSheets().find(function(item) {
      return item.getSheetId() === sheetGid;
    }) || null;
  }

  const sheetName = getSheetName_();
  if (!sheet && sheetName) {
    sheet = ss.getSheetByName(sheetName);
  }

  if (!sheet) {
    sheet = ss.getSheets().find(function(item) {
      const header = item.getLastColumn()
        ? item.getRange(1, 1, 1, item.getLastColumn()).getDisplayValues()[0]
        : [];
      const keys = header.map(normalizeHeaderKey_);
      return keys.indexOf(normalizeHeaderKey_('jira tkt')) !== -1 &&
        keys.indexOf(normalizeHeaderKey_('ops id')) !== -1;
    }) || null;
  }

  if (!sheet) {
    throw new Error('Ticket sheet not found in spreadsheet: ' + ss.getName());
  }

  return sheet;
}

function normalizeHeaderKey_(value) {
  return (value || '')
    .toString()
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .replace(/[^a-z0-9\u0600-\u06ff]+/g, '');
}

function getTicketColumns_(sheet) {
  sheet = sheet || getSheet_();
  const header = sheet.getLastColumn()
    ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0]
    : [];
  const normalized = header.map(normalizeHeaderKey_);
  const map = {};

  Object.keys(COLUMN_ALIASES).forEach(function(key) {
    const aliases = COLUMN_ALIASES[key] || [];
    for (let i = 0; i < aliases.length; i++) {
      const aliasKey = normalizeHeaderKey_(aliases[i]);
      const index = normalized.indexOf(aliasKey);
      if (index !== -1) {
        map[key] = index + 1;
        return;
      }
    }
  });

  Object.keys(COLS).forEach(function(key) {
    if (!map[key] && COLS[key] <= header.length) {
      map[key] = COLS[key];
    }
  });

  const required = ['date', 'jira', 'customerId', 'customerNumber', 'customerName', 'opsFull', 'status', 'jiraComment', 'opsId', 'jiraLink', 'lastUpdated', 'leaderComment'];
  const missing = required.filter(function(key) { return !map[key]; });
  if (missing.length) {
    throw new Error('Missing required columns: ' + missing.join(', '));
  }

  return map;
}

function getContactsSpreadsheet_() {
  try {
    const spreadsheetId = getContactsSpreadsheetId_();
    if (spreadsheetId) return SpreadsheetApp.openById(spreadsheetId);
  } catch (e) {
    console.error('Failed to open contacts spreadsheet by ID:', e);
  }

  const spreadsheetUrl = getContactsSheetUrl_();
  if (spreadsheetUrl) return SpreadsheetApp.openByUrl(spreadsheetUrl);
  throw new Error('Contacts spreadsheet is not accessible. Set CONTACTS_SPREADSHEET_ID or CONTACTS_SHEET_URL in Script Properties.');
}

function getRowValue_(row, cols, key) {
  const column = cols[key];
  return column ? (row[column - 1] || '') : '';
}

function compactName_(opsFull, fallback) {
  const value = (opsFull || '').toString().trim();
  if (!value) return fallback || '';
  return value.length > 6 ? value.substring(6).trim() : value;
}

function getCacheKey_(name) {
  return CACHE_NAMESPACE + ':' + name;
}

function decodeCachedJsonPayload_(raw) {
  if (!raw) return null;
  if (raw.indexOf('gz:') === 0) {
    const bytes = Utilities.base64Decode(raw.substring(3));
    const blob = Utilities.newBlob(bytes);
    return Utilities.ungzip(blob).getDataAsString();
  }
  return raw;
}

function getCachedJson_(name) {
  const cache = CacheService.getScriptCache();
  const cacheKey = getCacheKey_(name);
  const raw = cache.get(cacheKey);
  try {
    if (raw) {
      return JSON.parse(decodeCachedJsonPayload_(raw));
    }

    const chunkCount = Number(cache.get(cacheKey + ':chunks') || 0);
    if (!chunkCount) return null;

    const keys = [];
    for (let i = 0; i < chunkCount; i++) {
      keys.push(cacheKey + ':chunk:' + i);
    }

    const chunkMap = cache.getAll(keys);
    const encoded = keys.map(function(key) { return chunkMap[key] || ''; }).join('');
    if (!encoded || encoded.length === 0 || keys.some(function(key) { return !chunkMap[key]; })) {
      return null;
    }

    const payload = Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(encoded))).getDataAsString();
    return JSON.parse(payload);
  } catch (e) {
    return null;
  }
}

function removeCachedJson_(name) {
  const cache = CacheService.getScriptCache();
  const cacheKey = getCacheKey_(name);
  const keys = [cacheKey, cacheKey + ':chunks'];
  const chunkCount = Number(cache.get(cacheKey + ':chunks') || 0);
  for (let i = 0; i < chunkCount; i++) {
    keys.push(cacheKey + ':chunk:' + i);
  }
  cache.removeAll(keys);
}

function putCachedJson_(name, value, ttlSeconds) {
  const cache = CacheService.getScriptCache();
  const cacheKey = getCacheKey_(name);
  const payload = JSON.stringify(value);
  const payloadSize = Utilities.newBlob(payload).getBytes().length;

  removeCachedJson_(name);

  if (payloadSize <= CACHE_CHUNK_SIZE) {
    cache.put(cacheKey, payload, ttlSeconds);
    return;
  }

  const encoded = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(payload)).getBytes());
  const encodedSize = Utilities.newBlob(encoded).getBytes().length;
  if (encodedSize <= CACHE_CHUNK_SIZE - 3) {
    cache.put(cacheKey, 'gz:' + encoded, ttlSeconds);
    return;
  }

  const parts = [];
  for (let i = 0; i < encoded.length; i += CACHE_CHUNK_SIZE) {
    parts.push(encoded.substring(i, i + CACHE_CHUNK_SIZE));
  }

  const values = {};
  values[cacheKey + ':chunks'] = String(parts.length);
  parts.forEach(function(part, index) {
    values[cacheKey + ':chunk:' + index] = part;
  });
  cache.putAll(values, ttlSeconds);
}

function clearAppCaches_() {
  removeCachedJson_('tickets');
  removeCachedJson_('contacts');
}

function getPriorityRank_(priority) {
  return ({ High: 3, Medium: 2, Low: 1 })[priority] || 0;
}

function getStatusRank_(status) {
  return ({ Pending: 3, Resolved: 2, Closed: 1 })[status] || 0;
}

function buildTicketSearchText_(ticket) {
  return [
    ticket.jira,
    ticket.jiraUrl,
    ticket.customerId,
    ticket.customerNumber,
    ticket.customerName,
    ticket.opsFull,
    ticket.opsId,
    ticket.jiraComment,
    ticket.leaderComment,
    ticket.status,
    ticket.priority
  ].join(' ').toLowerCase();
}

function buildSearchScore_(ticket, searchTerm) {
  const term = (searchTerm || '').toString().trim().toLowerCase();
  if (!term) return 0;

  const jira = (ticket.jira || '').toString().toLowerCase();
  const customerNumber = (ticket.customerNumber || '').toString().toLowerCase();
  const customerName = (ticket.customerName || '').toString().toLowerCase();
  const opsId = (ticket.opsId || '').toString().toLowerCase();
  const opsFull = (ticket.opsFull || '').toString().toLowerCase();
  const comments = ((ticket.jiraComment || '') + ' ' + (ticket.leaderComment || '')).toLowerCase();

  let score = 0;

  if (jira === term) score += 140;
  else if (jira.indexOf(term) === 0) score += 100;
  else if (jira.indexOf(term) !== -1) score += 70;

  if (customerNumber === term) score += 125;
  else if (customerNumber.indexOf(term) === 0) score += 90;
  else if (customerNumber.indexOf(term) !== -1) score += 60;

  if (opsId === term) score += 90;
  else if (opsId.indexOf(term) !== -1) score += 45;

  if (customerName.indexOf(term) === 0) score += 55;
  else if (customerName.indexOf(term) !== -1) score += 35;

  if (opsFull.indexOf(term) === 0) score += 45;
  else if (opsFull.indexOf(term) !== -1) score += 25;

  if (comments.indexOf(term) !== -1) score += 20;
  if (ticket.status === 'Pending') score += 8;
  if (ticket.isOverdue) score += 12;

  return score + Math.min(Number(ticket.daysPending) || 0, 10);
}
