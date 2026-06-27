function mapTicketRow_(displayRow, richTextRow, rowIndex, cols) {
  const jiraRichCell = richTextRow && cols.jiraLink ? richTextRow[cols.jiraLink - 1] : null;
  const jiraUrl = jiraRichCell ? safeUrl_(jiraRichCell.getLinkUrl()) : '';
  const status = normalizeStatus(getRowValue_(displayRow, cols, 'status'));
  const ticketDate = getRowValue_(displayRow, cols, 'date');
  const parsedDate = parseDate(ticketDate);
  const daysPending = status === 'Pending' ? getDaysPending_(ticketDate) : 0;
  const isOverdue = status === 'Pending' && daysPending >= 3;
  const dueSoon = status === 'Pending' && daysPending === 2;
  const priority = isOverdue ? 'High' : (status === 'Pending' && daysPending >= 2 ? 'Medium' : 'Low');
  const ticket = {
    rowIndex: rowIndex,
    date: ticketDate || '',
    jira: getRowValue_(displayRow, cols, 'jira'),
    customerId: getRowValue_(displayRow, cols, 'customerId'),
    customerNumber: getRowValue_(displayRow, cols, 'customerNumber'),
    customerName: getRowValue_(displayRow, cols, 'customerName'),
    opsFull: getRowValue_(displayRow, cols, 'opsFull'),
    status: status,
    jiraComment: getRowValue_(displayRow, cols, 'jiraComment'),
    opsId: getRowValue_(displayRow, cols, 'opsId') ? getRowValue_(displayRow, cols, 'opsId').toString().trim() : '',
    jiraUrl: jiraUrl,
    lastUpdated: getRowValue_(displayRow, cols, 'lastUpdated'),
    leaderComment: getRowValue_(displayRow, cols, 'leaderComment'),
    daysPending: daysPending,
    isOverdue: isOverdue,
    dueSoon: dueSoon,
    needsAttention: isOverdue || dueSoon,
    overdueWarning: isOverdue ? 'Overdue: ' + daysPending + ' days' : (daysPending === 2 ? 'Will be overdue tomorrow' : ''),
    priority: priority,
    priorityRank: getPriorityRank_(priority),
    statusRank: getStatusRank_(status),
    dateMs: parsedDate ? parsedDate.getTime() : 0
  };

  ticket.searchText = buildTicketSearchText_(ticket);
  return ticket;
}

function loadAllTickets() {
  const cachedTickets = getCachedJson_('tickets');
  if (cachedTickets) return cachedTickets;

  const sheet = getSheet_();
  const cols = getTicketColumns_(sheet);
  const range = sheet.getDataRange();
  const values = range.getDisplayValues();
  const richText = range.getRichTextValues();

  if (values.length < 2) return [];

  const tickets = values
    .slice(1)
    .filter(function(row) {
      const jira = getRowValue_(row, cols, 'jira');
      return jira && jira.toString().trim() !== '';
    })
    .map(function(row, i) {
      return mapTicketRow_(row, richText[i + 1], i + 2, cols);
    });

  putCachedJson_('tickets', tickets, TICKETS_CACHE_TTL_SECONDS);
  return tickets;
}

function applyAccessFilter_(tickets, access) {
  if (access.role === 'leader') return tickets;
  return tickets.filter(ticket => normalizeOps(ticket.opsId) === access.opsKey);
}

function getTicketsByOPS(request) {
  const access = resolveAccess_(request);
  const tickets = applyAccessFilter_(loadAllTickets(), access);
  return {
    success: true,
    role: access.role,
    ops: access.ops,
    tickets: tickets,
    summary: buildSummary_(tickets),
    generatedAt: new Date().toISOString()
  };
}

function reloadTickets(request) {
  return getTicketsByOPS(request);
}

function searchTicketsByTerm(term, request) {
  const text = (term || '').toString().trim().toLowerCase();
  if (!text) return [];

  const access = resolveAccess_(request);
  const tickets = applyAccessFilter_(loadAllTickets(), access);
  return tickets
    .filter(ticket => (ticket.searchText || '').indexOf(text) !== -1)
    .map(ticket => ({
      ticket: ticket,
      score: buildSearchScore_(ticket, text)
    }))
    .sort((a, b) => (b.score - a.score) || ((b.ticket.dateMs || 0) - (a.ticket.dateMs || 0)))
    .slice(0, 150)
    .map(entry => entry.ticket);
}

function buildSummary_(tickets) {
  const total = tickets.length;
  const pending = tickets.filter(t => t.status === 'Pending').length;
  const resolved = tickets.filter(t => t.status === 'Resolved').length;
  const closed = tickets.filter(t => t.status === 'Closed').length;
  const overdue = tickets.filter(t => t.isOverdue).length;
  const dueSoon = tickets.filter(t => t.status === 'Pending' && t.daysPending === 2).length;
  const highPriority = tickets.filter(t => t.priority === 'High').length;
  const needsAttention = tickets.filter(t => t.needsAttention).length;
  const avgPendingDays = pending
    ? Math.round((tickets.filter(t => t.status === 'Pending').reduce((sum, t) => sum + (t.daysPending || 0), 0) / pending) * 10) / 10
    : 0;
  const completionRate = total ? Math.round(((resolved + closed) / total) * 100) : 0;

  return {
    total: total,
    pending: pending,
    resolved: resolved,
    closed: closed,
    overdue: overdue,
    dueSoon: dueSoon,
    highPriority: highPriority,
    needsAttention: needsAttention,
    avgPendingDays: avgPendingDays,
    completionRate: completionRate
  };
}

function buildAgents_(tickets, contacts) {
  const map = {};
  tickets.forEach(ticket => {
    const opsKey = normalizeOps(ticket.opsId);
    const key = opsKey || ticket.opsId || 'Unknown';
    const contact = contacts[opsKey] || {};

    if (!map[key]) {
      map[key] = {
        opsId: ticket.opsId || key,
        opsKey: opsKey,
        opsFull: ticket.opsFull || contact.name || key,
        name: contact.name || compactName_(ticket.opsFull, ticket.opsId || key),
        email: contact.email || '',
        total: 0,
        pending: 0,
        overdue: 0,
        dueSoon: 0,
        resolved: 0,
        closed: 0,
        avgPendingDays: 0,
        pendingDaysTotal: 0
      };
    }

    const agent = map[key];
    agent.total++;
    if (ticket.status === 'Pending') {
      agent.pending++;
      agent.pendingDaysTotal += ticket.daysPending || 0;
      if (ticket.isOverdue) agent.overdue++;
      if (ticket.daysPending === 2) agent.dueSoon++;
    } else if (ticket.status === 'Resolved') {
      agent.resolved++;
    } else if (ticket.status === 'Closed') {
      agent.closed++;
    }
  });

  return Object.keys(map).map(key => {
    const agent = map[key];
    agent.avgPendingDays = agent.pending ? Math.round((agent.pendingDaysTotal / agent.pending) * 10) / 10 : 0;
    agent.completionRate = agent.total ? Math.round(((agent.resolved + agent.closed) / agent.total) * 100) : 0;
    delete agent.pendingDaysTotal;
    return agent;
  }).sort((a, b) => (b.overdue - a.overdue) || (b.pending - a.pending) || (b.total - a.total));
}

function getDashboardData(request) {
  const access = resolveAccess_(request);
  const allTickets = loadAllTickets();
  const visibleTickets = applyAccessFilter_(allTickets, access);
  const response = {
    success: true,
    role: access.role,
    ops: access.ops,
    tickets: visibleTickets,
    summary: buildSummary_(visibleTickets),
    generatedAt: new Date().toISOString()
  };

  if (access.role === 'leader') {
    const contacts = getOpsContacts();
    response.agents = buildAgents_(allTickets, contacts);
    response.overdue = visibleTickets.filter(ticket => ticket.isOverdue);
  }

  return response;
}

function getAgentDetails(request, targetOps) {
  const access = resolveAccess_(request);
  const targetKey = normalizeOps(targetOps);
  if (access.role !== 'leader' && targetKey !== access.opsKey) {
    throw new Error('You can only view your own tickets.');
  }

  const contacts = getOpsContacts();
  const allTickets = loadAllTickets();
  const tickets = allTickets.filter(ticket => normalizeOps(ticket.opsId) === targetKey);
  return {
    success: true,
    agent: contacts[targetKey] || null,
    ops: targetOps,
    tickets: tickets,
    summary: buildSummary_(tickets)
  };
}

function saveAllChanges(payload) {
  payload = payload || {};
  const access = resolveAccess_(payload);
  const changes = Array.isArray(payload.changes) ? payload.changes : [];
  if (!changes.length) return { success: true, updatedRows: 0, changedRows: [], message: 'No changes detected' };

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);

  try {
    const sheet = getSheet_();
    const cols = getTicketColumns_(sheet);
    const lastRow = sheet.getLastRow();
    const now = new Date();
    const formattedDate = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    const changedRows = [];
    const skippedRows = [];

    changes.forEach(change => {
      const rowIndex = Number(change.rowIndex);
      if (!rowIndex || rowIndex < 2 || rowIndex > lastRow) {
        skippedRows.push({ rowIndex: change.rowIndex, reason: 'Invalid row index' });
        return;
      }

      const currentOps = normalizeOps(sheet.getRange(rowIndex, cols.opsId).getDisplayValue());
      if (access.role !== 'leader' && currentOps !== access.opsKey) {
        skippedRows.push({ rowIndex: rowIndex, reason: 'Not allowed for this OPS' });
        return;
      }

      const nextStatus = normalizeStatus(change.status);
      const nextJiraComment = (change.jiraComment || '').toString().trim();
      const nextLeaderComment = (change.leaderComment || '').toString().trim();

      if ((nextStatus === 'Resolved' || nextStatus === 'Closed') && !nextJiraComment) {
        skippedRows.push({ rowIndex: rowIndex, reason: 'Jira comment is required for Resolved or Closed' });
        return;
      }

      const currentStatus = normalizeStatus(sheet.getRange(rowIndex, cols.status).getDisplayValue());
      const currentJiraComment = sheet.getRange(rowIndex, cols.jiraComment).getDisplayValue();
      const currentLeaderComment = sheet.getRange(rowIndex, cols.leaderComment).getDisplayValue();

      const statusChanged = currentStatus !== nextStatus;
      const jiraCommentChanged = currentJiraComment !== nextJiraComment;
      const leaderCommentChanged = access.role === 'leader' && currentLeaderComment !== nextLeaderComment;

      if (!statusChanged && !jiraCommentChanged && !leaderCommentChanged) return;

      if (statusChanged) sheet.getRange(rowIndex, cols.status).setValue(nextStatus);
      if (jiraCommentChanged) sheet.getRange(rowIndex, cols.jiraComment).setValue(nextJiraComment);
      if (leaderCommentChanged) sheet.getRange(rowIndex, cols.leaderComment).setValue(nextLeaderComment);
      sheet.getRange(rowIndex, cols.lastUpdated).setValue(formattedDate);

      changedRows.push(rowIndex);
    });

    return {
      success: true,
      updatedRows: changedRows.length,
      changedRows: changedRows,
      skippedRows: skippedRows,
      message: changedRows.length > 0 ? 'Updated ' + changedRows.length + ' ticket(s)' : 'No changes detected'
    };
  } finally {
    clearAppCaches_();
    lock.releaseLock();
  }
}

function testConnection() {
  const sheet = getSheet_();
  const spreadsheet = getSpreadsheet_();
  const columns = getTicketColumns_(sheet);
  return {
    status: 'success',
    message: 'Google Apps Script is working properly',
    timestamp: new Date().toISOString(),
    spreadsheetName: spreadsheet.getName(),
    spreadsheetId: spreadsheet.getId(),
    sheetName: sheet.getName(),
    sheetId: sheet.getSheetId(),
    columns: columns
  };
}

function getSheetData() {
  try {
    const sheet = getSheet_();
    const spreadsheet = getSpreadsheet_();
    const columns = getTicketColumns_(sheet);
    const header = sheet.getLastColumn()
      ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0]
      : [];
    const preview = sheet.getLastRow() > 1
      ? sheet.getRange(2, 1, Math.min(3, sheet.getLastRow() - 1), sheet.getLastColumn()).getDisplayValues()
      : [];
    return {
      spreadsheetName: spreadsheet.getName(),
      spreadsheetId: spreadsheet.getId(),
      spreadsheetUrl: spreadsheet.getUrl(),
      sheetName: sheet.getName(),
      sheetId: sheet.getSheetId(),
      lastRow: sheet.getLastRow(),
      lastColumn: sheet.getLastColumn(),
      dataRange: sheet.getLastRow() + ' rows x ' + sheet.getLastColumn() + ' columns',
      header: header,
      resolvedColumns: columns,
      preview: preview
    };
  } catch (e) {
    return { error: e.toString() };
  }
}

function getOpsContacts() {
  const cachedContacts = getCachedJson_('contacts');
  if (cachedContacts) return cachedContacts;

  try {
    const ss = getContactsSpreadsheet_();
    const sheet = ss.getSheets()[0];
    const values = sheet.getDataRange().getDisplayValues();
    const map = {};
    if (!values || values.length < 2) return map;

    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const opsRaw = row[4];
      const name = row[5] || '';
      const email = row[7] || '';
      const opsKey = normalizeOps(opsRaw);
      if (opsKey) {
        map[opsKey] = {
          ops: opsRaw ? opsRaw.toString().trim() : '',
          name: name.toString().trim(),
          email: email.toString().trim()
        };
      }
    }
    putCachedJson_('contacts', map, CONTACTS_CACHE_TTL_SECONDS);
    return map;
  } catch (e) {
    console.error('Failed to open contacts sheet:', e);
    return {};
  }
}
