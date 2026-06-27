function getOverdueTickets(request) {
  const access = resolveAccess_(request);
  const contacts = getOpsContacts();
  return applyAccessFilter_(loadAllTickets(), access)
    .filter(ticket => ticket.isOverdue)
    .map(ticket => {
      const contact = contacts[normalizeOps(ticket.opsId)] || null;
      return Object.assign({}, ticket, {
        contactEmail: contact ? contact.email : '',
        contactName: contact ? contact.name : ''
      });
    });
}

function _sendOverdueEmail(ticket) {
  try {
    const contactEmail = (ticket.contactEmail || '').toString().trim();
    if (!contactEmail) return { success: false, error: 'Missing contact email' };

    const jiraUrl = safeUrl_(ticket.jiraUrl);
    const jiraLink = jiraUrl
      ? '<a href="' + escapeHtml_(jiraUrl) + '" target="_blank" style="color:#00e5ff;text-decoration:none;">Open in Jira</a>'
      : escapeHtml_(ticket.jira || '');

    let inlineImages = {};
    try {
      const logoFileId = getLogoFileId_();
      if (logoFileId) {
        const file = DriveApp.getFileById(logoFileId);
        if (file) inlineImages.logo = file.getBlob();
      }
    } catch (e) {
      console.warn('Logo file access failed. Proceeding without inline image.', e);
    }

    const contactNameDisplay = ticket.contactName || compactName_(ticket.opsFull, ticket.opsId) || 'Agent';
    const subject = 'Urgent: Ticket ' + (ticket.jira || '') + ' overdue (' + ticket.daysPending + ' days)';
    const htmlBody =
      '<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>' +
      '<body style="margin:0;padding:24px;background:#0b0f1a;color:#e6eaf0;font-family:Arial,Helvetica,sans-serif;">' +
      '<div style="max-width:700px;margin:0 auto;border-radius:12px;overflow:hidden;border:1px solid #1f2940;background:#0f1724;">' +
      '<div style="padding:22px 20px 8px;text-align:center;background:#081826;">' +
      (inlineImages.logo ? '<img src="cid:logo" alt="Jira Tracking" style="max-width:320px;width:70%;height:auto;display:block;margin:0 auto 12px;border-radius:6px;">' : '<div style="display:inline-block;padding:10px 16px;border-radius:10px;background:#071927;color:#00e5ff;font-weight:700;font-size:20px">Jira Tracking</div>') +
      '<div style="font-size:13px;color:#8a93a6;margin-top:6px;">Support & Ticket Monitoring</div></div>' +
      '<div style="padding:22px;">' +
      '<h2 style="margin:0 0 8px;color:#fff;">Overdue Ticket Notification</h2>' +
      '<p style="margin:0 0 18px;color:#9aa6bf;font-size:14px;">This ticket has been pending for <strong style="color:#ffb4b4">' + escapeHtml_(ticket.daysPending) + ' days</strong>.</p>' +
      '<table role="presentation" cellpadding="8" cellspacing="0" width="100%" style="border-collapse:collapse;font-size:14px;color:#dbe6f2;">' +
      '<tr><td style="width:36%;color:#8a93a6;border:1px solid #1f2940;"><strong>Jira</strong></td><td style="border:1px solid #1f2940;">' + jiraLink + '</td></tr>' +
      '<tr><td style="color:#8a93a6;border:1px solid #1f2940;"><strong>Created</strong></td><td style="border:1px solid #1f2940;">' + escapeHtml_(ticket.date || '-') + '</td></tr>' +
      '<tr><td style="color:#8a93a6;border:1px solid #1f2940;"><strong>Agent</strong></td><td style="border:1px solid #1f2940;">' + escapeHtml_(contactNameDisplay) + '</td></tr>' +
      '<tr><td style="color:#8a93a6;border:1px solid #1f2940;"><strong>Agent Email</strong></td><td style="border:1px solid #1f2940;">' + escapeHtml_(contactEmail) + '</td></tr>' +
      '<tr><td style="color:#8a93a6;border:1px solid #1f2940;"><strong>Customer</strong></td><td style="border:1px solid #1f2940;">' + escapeHtml_(ticket.customerName || '-') + ' / ' + escapeHtml_(ticket.customerNumber || '-') + '</td></tr>' +
      '<tr><td style="color:#8a93a6;border:1px solid #1f2940;"><strong>Jira Comment</strong></td><td style="border:1px solid #1f2940;">' + escapeHtml_(ticket.jiraComment || '-').replace(/\n/g, '<br>') + '</td></tr>' +
      '</table>' +
      (jiraUrl ? '<div style="margin-top:18px;text-align:center;"><a href="' + escapeHtml_(jiraUrl) + '" target="_blank" style="display:inline-block;padding:12px 22px;border-radius:10px;background:#00e5ff;color:#00101a;font-weight:700;text-decoration:none;">View & Update Ticket</a></div>' : '') +
      '<p style="margin:18px 0 0;color:#8a93a6;font-size:12px;text-align:center;">This is an automated no-reply email.</p>' +
      '</div></div></body></html>';

    const mailOptions = {
      to: contactEmail,
      subject: subject,
      htmlBody: htmlBody
    };
    if (Object.keys(inlineImages).length) mailOptions.inlineImages = inlineImages;

    MailApp.sendEmail(mailOptions);
    return { success: true, sentTo: contactEmail };
  } catch (err) {
    console.error('_sendOverdueEmail error', err);
    return { success: false, error: err.toString() };
  }
}

function sendOverdueNotificationsFor(selectedRowIndexes, request) {
  requireLeader_(request);

  const indexes = Array.isArray(selectedRowIndexes)
    ? selectedRowIndexes.map(Number).filter(Boolean)
    : [];
  const overdue = getOverdueTickets(request);
  const toSend = overdue.filter(ticket => indexes.indexOf(Number(ticket.rowIndex)) !== -1);
  const sent = [];
  const missing = [];
  const errors = [];

  toSend.forEach(ticket => {
    if (!ticket.contactEmail) {
      missing.push({ rowIndex: ticket.rowIndex, jira: ticket.jira, opsId: ticket.opsId, daysPending: ticket.daysPending });
      return;
    }

    const result = _sendOverdueEmail(ticket);
    if (result && result.success) {
      sent.push({ rowIndex: ticket.rowIndex, jira: ticket.jira, email: ticket.contactEmail, daysPending: ticket.daysPending });
    } else {
      errors.push({ rowIndex: ticket.rowIndex, error: result && result.error ? result.error : 'Unknown error' });
    }
  });

  return {
    success: true,
    requested: indexes.length,
    sentCount: sent.length,
    sent: sent,
    missingCount: missing.length,
    missing: missing,
    errors: errors
  };
}

function sendOverdueNotificationsForAll(request) {
  requireLeader_(request);
  const overdue = getOverdueTickets(request);
  const rowIndexes = overdue.map(ticket => ticket.rowIndex);
  return sendOverdueNotificationsFor(rowIndexes, request);
}
