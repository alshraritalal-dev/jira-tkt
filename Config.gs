const DEFAULT_CONFIG = Object.freeze({
  WEB_APP_EXEC_URL: 'https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec',
  TICKETS_SPREADSHEET_ID: 'YOUR_TICKETS_SPREADSHEET_ID',
  TICKETS_SHEET_URL: '',
  TICKETS_SHEET_GID: '0',
  SHEET_NAME: 'Form Responses 1',
  TEAM_LEADER_CODES: '12345#,67890#',
  CONTACTS_SPREADSHEET_ID: 'YOUR_CONTACTS_SPREADSHEET_ID',
  CONTACTS_SHEET_URL: '',
  LOGO_FILE_ID: '',
  NEW_TICKET_FORM_URL: ''
});

const DEFAULT_TEAM_LEADER_CODES = ['12345#', '67890#'];
const SESSION_TTL_SECONDS = 21600;
const VALID_STATUSES = ['Pending', 'Resolved', 'Closed'];
const TICKETS_CACHE_TTL_SECONDS = 45;
const CONTACTS_CACHE_TTL_SECONDS = 300;
const CACHE_NAMESPACE = 'ops-ticket-portal-v4';
const CACHE_CHUNK_SIZE = 90000;

const COLS = {
  date: 1,
  jira: 2,
  customerId: 3,
  customerNumber: 4,
  customerName: 5,
  opsFull: 6,
  status: 7,
  jiraComment: 8,
  opsId: 9,
  jiraLink: 10,
  lastUpdated: 11,
  leaderComment: 12,
  lastNotification: 13
};

const COLUMN_ALIASES = {
  date: ['timestamp', 'date'],
  jira: ['jira tkt', 'jira ticket', 'jira'],
  customerId: ['customer id', 'customerid'],
  customerNumber: ['customer number', 'customer no', 'customernumber'],
  customerName: ['customer name', 'customername'],
  opsFull: ['ops id & agent name', 'ops id agent name', 'agent name', 'opsagentname'],
  status: ['ticket status', 'status', 'ticketstatus'],
  jiraComment: ['jira l-2 reply', 'jira l2 reply', 'jira reply', 'jira comment', 'jiral2reply'],
  opsId: ['ops id', 'opsid'],
  jiraLink: ['jira url', 'jira link', 'jiraurl'],
  lastUpdated: ['last updated', 'lastupdated'],
  leaderComment: ['coments', 'comments', 'comment', 'leader comment', 'leadercomment'],
  lastNotification: ['last notification', 'lastnotification']
};

function getScriptProperty_(key) {
  const value = PropertiesService.getScriptProperties().getProperty(key);
  return value == null ? '' : value.toString().trim();
}

function getConfigValue_(key, fallback) {
  const propertyValue = getScriptProperty_(key);
  if (propertyValue) return propertyValue;
  if (fallback !== undefined) return fallback;
  return DEFAULT_CONFIG[key] || '';
}

function isPlaceholderConfig_(value) {
  const text = (value || '').toString().trim();
  return !text || text.indexOf('YOUR_') !== -1;
}

function getOptionalConfigValue_(key, fallback) {
  const value = getConfigValue_(key, fallback).toString().trim();
  return isPlaceholderConfig_(value) ? '' : value;
}

function getNumericConfig_(key, fallback) {
  const raw = getConfigValue_(key, String(fallback));
  const value = Number(raw);
  return Number.isFinite(value) ? value : fallback;
}

function getListConfig_(key, fallbackList) {
  const raw = getScriptProperty_(key);
  if (!raw) return fallbackList.slice();
  return raw
    .split(',')
    .map(function(item) { return item.trim(); })
    .filter(Boolean);
}

function getWebAppBaseUrl_() {
  return ScriptApp.getService().getUrl() || getConfigValue_('WEB_APP_EXEC_URL');
}

function getTicketsSpreadsheetId_() {
  return getOptionalConfigValue_('TICKETS_SPREADSHEET_ID');
}

function getTicketsSheetUrl_() {
  return getOptionalConfigValue_('TICKETS_SHEET_URL');
}

function getTicketsSheetGid_() {
  return getNumericConfig_('TICKETS_SHEET_GID', 0);
}

function getSheetName_() {
  return getConfigValue_('SHEET_NAME');
}

function getContactsSpreadsheetId_() {
  return getOptionalConfigValue_('CONTACTS_SPREADSHEET_ID');
}

function getContactsSheetUrl_() {
  return getOptionalConfigValue_('CONTACTS_SHEET_URL');
}

function getLogoFileId_() {
  return getOptionalConfigValue_('LOGO_FILE_ID');
}

function getNewTicketFormUrl_() {
  return getOptionalConfigValue_('NEW_TICKET_FORM_URL');
}
