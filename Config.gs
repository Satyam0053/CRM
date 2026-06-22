// ============================================================
// Config.gs — Central Configuration for Enterprise CRM
// Replace SPREADSHEET_ID before deploying
// ============================================================

var CONFIG = {
  SPREADSHEET_ID: '1XpsJq0tIvjxkdV5V5q2gqV4MMalU9hVH0cEfC9KD9zc',
  APP_NAME: 'Enterprise CRM',
  VERSION: '1.0.0',
  SESSION_DURATION_HOURS: 8,

  SHEETS: {
    USERS: 'UserMaster',
    LEADS: 'Leads',
    CALLS: 'Calls',
    FOLLOWUPS: 'FollowUps',
    CUSTOMERS: 'Customers',
    DISTRIBUTORS: 'Distributors',
    QUERIES: 'Queries',
    COMPLAINTS: 'Complaints',
    PAYMENTS: 'Payments',
    ACTIVITIES: 'Activities',
    SETTINGS: 'Settings',
    SESSIONS: 'Sessions'
  },

  ROLES: {
    SUPER_ADMIN: 'Super Admin',
    ADMIN: 'Admin',
    CRM_MANAGER: 'CRM Manager',
    CRM_EXECUTIVE: 'CRM Executive',
    VIEWER: 'Viewer'
  },

  THEMES: {
    EMERALD_GLASS: 'Emerald Glass',
    PLATINUM_PRO: 'Platinum Pro',
    ROYAL_BLUE: 'Royal Blue',
    MIDNIGHT_DARK: 'Midnight Dark',
    EXECUTIVE_GOLD: 'Executive Gold'
  },

  LEAD_STATUS: ['New', 'Contacted', 'Interested', 'Follow-Up', 'Proposal Sent', 'Negotiation', 'Converted', 'Lost'],
  CALL_STATUS: ['Connected', 'Busy', 'Not Reachable', 'Switched Off', 'Not Interested', 'Call Back Requested', 'Converted'],
  PAYMENT_STATUS: ['Cleared', 'Pending', 'Partial'],
  PRIORITY: ['Low', 'Medium', 'High', 'Critical'],
  COMPLAINT_SEVERITY: ['Minor', 'Moderate', 'Major', 'Critical']
};

function getSpreadsheet() {
  return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
}

function getSheet(sheetName) {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  return sheet;
}

function generateId(prefix) {
  var timestamp = new Date().getTime().toString(36).toUpperCase();
  var random = Math.random().toString(36).substring(2, 6).toUpperCase();
  return prefix + '-' + timestamp + random;
}

function formatDate(date) {
  if (!date) return '';
  var d = new Date(date);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function formatDateTime(date) {
  if (!date) return '';
  var d = new Date(date);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
}

function jsonResponse(success, data, message) {
  return JSON.stringify({ success: success, data: data || null, message: message || '' });
}
