function redirectToPage(role, ops, sessionToken) {
  const params = ['role=' + encodeURIComponent(role || 'agent')];
  if (ops) params.push('ops=' + encodeURIComponent(ops));
  if (sessionToken) params.push('st=' + encodeURIComponent(sessionToken));
  return getWebAppBaseUrl_() + '?' + params.join('&');
}

function getLeaderCodes_() {
  return getListConfig_('TEAM_LEADER_CODES', DEFAULT_TEAM_LEADER_CODES);
}

function isTeamLeader(inputOps) {
  if (!inputOps) return false;
  return getLeaderCodes_().indexOf(inputOps.toString().trim()) !== -1;
}

function createSession_(role, ops, contact) {
  const token = Utilities.getUuid() + '-' + Utilities.getUuid();
  const session = {
    role: role,
    ops: ops || '',
    opsKey: normalizeOps(ops),
    contact: contact || null,
    createdAt: new Date().toISOString()
  };
  CacheService.getScriptCache().put('session:' + token, JSON.stringify(session), SESSION_TTL_SECONDS);
  return {
    token: token,
    expiresAt: new Date(Date.now() + SESSION_TTL_SECONDS * 1000).toISOString()
  };
}

function readSession_(token) {
  if (!token) return null;
  const raw = CacheService.getScriptCache().get('session:' + token);
  if (!raw) return null;
  try {
    return JSON.parse(raw);
  } catch (e) {
    return null;
  }
}

function resolveAccess_(request) {
  if (request && typeof request === 'object') {
    const session = readSession_(request.sessionToken || request.st || '');
    if (session) {
      return {
        authenticated: true,
        role: session.role,
        ops: session.ops,
        opsKey: session.opsKey,
        contact: session.contact || null
      };
    }

    const fallbackOps = request.ops || request.inputOps || '';
    if (fallbackOps) return resolveAccess_(fallbackOps);
  }

  const rawOps = (request || '').toString().trim();
  if (isTeamLeader(rawOps)) {
    return {
      authenticated: false,
      role: 'leader',
      ops: rawOps,
      opsKey: normalizeOps(rawOps),
      contact: null
    };
  }

  return {
    authenticated: false,
    role: 'agent',
    ops: rawOps,
    opsKey: normalizeOps(rawOps),
    contact: null
  };
}

function requireLeader_(request) {
  const access = resolveAccess_(request);
  if (access.role !== 'leader') throw new Error('Leader access required.');
  return access;
}

function handleLogin(inputOps) {
  const normalizedInput = (inputOps || '').toString().trim();
  if (!normalizedInput) {
    return { success: false, message: 'Please enter your OPS ID or Leader Code.' };
  }

  if (isTeamLeader(normalizedInput)) {
    const session = createSession_('leader', normalizedInput, null);
    return {
      success: true,
      role: 'leader',
      ops: normalizedInput,
      sessionToken: session.token,
      expiresAt: session.expiresAt,
      redirectUrl: redirectToPage('leader', normalizedInput, session.token)
    };
  }

  const contacts = getOpsContacts();
  const opsKey = normalizeOps(normalizedInput);
  const contact = contacts[opsKey];
  if (!contact) {
    return {
      success: false,
      message: 'Invalid OPS code. Please check and try again.'
    };
  }

  const session = createSession_('agent', contact.ops || normalizedInput, contact);
  return {
    success: true,
    role: 'agent',
    ops: contact.ops || normalizedInput,
    sessionToken: session.token,
    expiresAt: session.expiresAt,
    redirectUrl: redirectToPage('agent', contact.ops || normalizedInput, session.token),
    agentData: contact
  };
}
