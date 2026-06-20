// ============================================================
// QueryService.gs
// ============================================================

var QueryService = (function() {
  function sheetToObjects(sheet) {
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    var headers = data[0];
    var results = [];
    for (var i = 1; i < data.length; i++) {
      var obj = {};
      headers.forEach(function(h, idx) { obj[h] = data[i][idx]; });
      results.push(obj);
    }
    return results;
  }

  function getQueries(token, filters) {
    try {
      AuthService.getSessionUser(token);
      var f = filters || {};
      var items = sheetToObjects(getSheet(CONFIG.SHEETS.QUERIES));
      if (f.status) items = items.filter(function(q) { return q.Status === f.status; });
      if (f.priority) items = items.filter(function(q) { return q.Priority === f.priority; });
      if (f.search) { var s = f.search.toLowerCase(); items = items.filter(function(q) { return (q.CustomerName + q.Category).toLowerCase().indexOf(s) !== -1; }); }
      items.sort(function(a, b) { return new Date(b.CreatedAt) - new Date(a.CreatedAt); });
      return jsonResponse(true, items, '');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  function createQuery(token, d) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.QUERIES);
      var id = generateId('QR');
      sheet.appendRow([id, formatDate(new Date()), d.customerName, d.category, d.priority || 'Medium', d.assignedTo || user.name, 'Open', d.resolutionDate || '', d.remarks || '', formatDateTime(new Date())]);
      logActivity(user.employeeId, 'Query Created: ' + id, 'Queries');
      return jsonResponse(true, { queryId: id }, 'Query logged.');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  function updateQuery(token, d) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.QUERIES);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      for (var i = 1; i < data.length; i++) {
        if (data[i][headers.indexOf('QueryID')] === d.queryId) {
          var r = i + 1;
          sheet.getRange(r, headers.indexOf('Status') + 1).setValue(d.status);
          sheet.getRange(r, headers.indexOf('AssignedTo') + 1).setValue(d.assignedTo);
          sheet.getRange(r, headers.indexOf('Remarks') + 1).setValue(d.remarks || '');
          sheet.getRange(r, headers.indexOf('ResolutionDate') + 1).setValue(d.resolutionDate || '');
          logActivity(user.employeeId, 'Query Updated: ' + d.queryId, 'Queries');
          return jsonResponse(true, null, 'Query updated.');
        }
      }
      return jsonResponse(false, null, 'Query not found.');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  return { getQueries: getQueries, createQuery: createQuery, updateQuery: updateQuery };
})();


// ============================================================
// ComplaintService.gs
// ============================================================

var ComplaintService = (function() {
  function sheetToObjects(sheet) {
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    var headers = data[0];
    var results = [];
    for (var i = 1; i < data.length; i++) {
      var obj = {};
      headers.forEach(function(h, idx) { obj[h] = data[i][idx]; });
      results.push(obj);
    }
    return results;
  }

  function getComplaints(token, filters) {
    try {
      AuthService.getSessionUser(token);
      var f = filters || {};
      var items = sheetToObjects(getSheet(CONFIG.SHEETS.COMPLAINTS));
      if (f.status) items = items.filter(function(c) { return c.Status === f.status; });
      if (f.severity) items = items.filter(function(c) { return c.Severity === f.severity; });
      if (f.search) { var s = f.search.toLowerCase(); items = items.filter(function(c) { return (c.CustomerName + c.ComplaintType).toLowerCase().indexOf(s) !== -1; }); }
      items.sort(function(a, b) { return new Date(b.CreatedAt) - new Date(a.CreatedAt); });
      return jsonResponse(true, items, '');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  function createComplaint(token, d) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.COMPLAINTS);
      var id = generateId('COMP');
      sheet.appendRow([id, d.customerName, d.complaintType, d.severity || 'Moderate', d.assignedTo || user.name, 'Open', d.resolution || '', d.closureDate || '', formatDateTime(new Date())]);
      logActivity(user.employeeId, 'Complaint Created: ' + id, 'Complaints');
      return jsonResponse(true, { complaintId: id }, 'Complaint filed.');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  function updateComplaint(token, d) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.COMPLAINTS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      for (var i = 1; i < data.length; i++) {
        if (data[i][headers.indexOf('ComplaintID')] === d.complaintId) {
          var r = i + 1;
          sheet.getRange(r, headers.indexOf('Status') + 1).setValue(d.status);
          sheet.getRange(r, headers.indexOf('AssignedTo') + 1).setValue(d.assignedTo);
          sheet.getRange(r, headers.indexOf('Resolution') + 1).setValue(d.resolution || '');
          sheet.getRange(r, headers.indexOf('Severity') + 1).setValue(d.severity);
          sheet.getRange(r, headers.indexOf('ClosureDate') + 1).setValue(d.closureDate || '');
          logActivity(user.employeeId, 'Complaint Updated: ' + d.complaintId, 'Complaints');
          return jsonResponse(true, null, 'Complaint updated.');
        }
      }
      return jsonResponse(false, null, 'Complaint not found.');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  return { getComplaints: getComplaints, createComplaint: createComplaint, updateComplaint: updateComplaint };
})();


// ============================================================
// PaymentService.gs
// ============================================================

var PaymentService = (function() {
  function sheetToObjects(sheet) {
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    var headers = data[0];
    var results = [];
    for (var i = 1; i < data.length; i++) {
      var obj = {};
      headers.forEach(function(h, idx) { obj[h] = data[i][idx]; });
      results.push(obj);
    }
    return results;
  }

  function getPayments(token, filters) {
    try {
      AuthService.getSessionUser(token);
      var f = filters || {};
      var items = sheetToObjects(getSheet(CONFIG.SHEETS.PAYMENTS));
      if (f.status) items = items.filter(function(p) { return p.Status === f.status; });
      if (f.search) { var s = f.search.toLowerCase(); items = items.filter(function(p) { return (p.CustomerName + p.InvoiceNumber).toLowerCase().indexOf(s) !== -1; }); }

      // Summary
      var totalCollection = 0;
      var pendingAmount = 0;
      items.forEach(function(p) {
        var amt = parseFloat(p.Amount) || 0;
        if (p.Status === 'Cleared') totalCollection += amt;
        else if (p.Status === 'Pending') pendingAmount += amt;
      });

      items.sort(function(a, b) { return new Date(b.CreatedAt) - new Date(a.CreatedAt); });
      return jsonResponse(true, { payments: items, totalCollection: totalCollection, pendingAmount: pendingAmount }, '');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  function createPayment(token, d) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.PAYMENTS);
      var id = generateId('PAY');
      sheet.appendRow([id, d.customerName, d.invoiceNumber, d.amount, d.paymentMode, d.transactionId || '', d.paymentDate || formatDate(new Date()), d.status || 'Pending', formatDateTime(new Date())]);
      logActivity(user.employeeId, 'Payment Created: ' + id, 'Payments');
      return jsonResponse(true, { paymentId: id }, 'Payment recorded.');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  function updatePayment(token, d) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.PAYMENTS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      for (var i = 1; i < data.length; i++) {
        if (data[i][headers.indexOf('PaymentID')] === d.paymentId) {
          var r = i + 1;
          sheet.getRange(r, headers.indexOf('Status') + 1).setValue(d.status);
          sheet.getRange(r, headers.indexOf('TransactionID') + 1).setValue(d.transactionId || '');
          sheet.getRange(r, headers.indexOf('PaymentDate') + 1).setValue(d.paymentDate || '');
          logActivity(user.employeeId, 'Payment Updated: ' + d.paymentId, 'Payments');
          return jsonResponse(true, null, 'Payment updated.');
        }
      }
      return jsonResponse(false, null, 'Payment not found.');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  return { getPayments: getPayments, createPayment: createPayment, updatePayment: updatePayment };
})();


// ============================================================
// DashboardService.gs
// ============================================================

var DashboardService = (function() {
  function sheetCount(sheetName, colName, val) {
    var sheet = getSheet(sheetName);
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return val ? 0 : data.length - 1;
    var headers = data[0];
    var idx = headers.indexOf(colName);
    if (!val) return data.length - 1;
    var count = 0;
    for (var i = 1; i < data.length; i++) { if (data[i][idx] === val) count++; }
    return count;
  }

  function getDashboardData(token, filter) {
    try {
      AuthService.getSessionUser(token);
      var today = formatDate(new Date());

      // KPI cards
      var kpi = {
        totalLeads: sheetCount(CONFIG.SHEETS.LEADS),
        activeLeads: sheetCount(CONFIG.SHEETS.LEADS, 'Status', 'Interested') + sheetCount(CONFIG.SHEETS.LEADS, 'Status', 'Follow-Up') + sheetCount(CONFIG.SHEETS.LEADS, 'Status', 'Contacted'),
        convertedLeads: sheetCount(CONFIG.SHEETS.LEADS, 'Status', 'Converted'),
        lostLeads: sheetCount(CONFIG.SHEETS.LEADS, 'Status', 'Lost'),
        todaysCalls: sheetCount(CONFIG.SHEETS.CALLS, 'Date', today),
        openComplaints: sheetCount(CONFIG.SHEETS.COMPLAINTS, 'Status', 'Open'),
        openQueries: sheetCount(CONFIG.SHEETS.QUERIES, 'Status', 'Open'),
        totalCustomers: sheetCount(CONFIG.SHEETS.CUSTOMERS),
        activeDistributors: sheetCount(CONFIG.SHEETS.DISTRIBUTORS, 'Status', 'Active')
      };

      // Payment summary
      var payData = getSheet(CONFIG.SHEETS.PAYMENTS).getDataRange().getValues();
      var payHeaders = payData[0] || [];
      var amtIdx = payHeaders.indexOf('Amount');
      var statusIdx = payHeaders.indexOf('Status');
      var dateIdx = payHeaders.indexOf('PaymentDate');
      var thisMonth = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM');
      var collectionThisMonth = 0;
      var pendingPayments = 0;
      for (var i = 1; i < payData.length; i++) {
        var amt = parseFloat(payData[i][amtIdx]) || 0;
        var payDate = String(payData[i][dateIdx] || '');
        if (payData[i][statusIdx] === 'Cleared' && payDate.indexOf(thisMonth) === 0) collectionThisMonth += amt;
        if (payData[i][statusIdx] === 'Pending') pendingPayments += amt;
      }
      kpi.collectionThisMonth = collectionThisMonth;
      kpi.pendingPayments = pendingPayments;

      // Follow-up counts
      var fuData = getSheet(CONFIG.SHEETS.FOLLOWUPS).getDataRange().getValues();
      var fuHeaders = fuData[0] || [];
      var fuDateIdx = fuHeaders.indexOf('FollowUpDate');
      var fuStatusIdx = fuHeaders.indexOf('Status');
      var todayFU = 0; var overdueFU = 0;
      var todayDate = new Date(); todayDate.setHours(0,0,0,0);
      for (var j = 1; j < fuData.length; j++) {
        if (fuData[j][fuStatusIdx] !== 'Done') {
          var fuDate = new Date(fuData[j][fuDateIdx]); fuDate.setHours(0,0,0,0);
          if (fuDate.getTime() === todayDate.getTime()) todayFU++;
          else if (fuDate < todayDate) overdueFU++;
        }
      }
      kpi.todaysFollowUps = todayFU;
      kpi.overdueFollowUps = overdueFU;

      // Chart data: lead status distribution
      var leadStatusChart = {};
      CONFIG.LEAD_STATUS.forEach(function(s) { leadStatusChart[s] = 0; });
      var leadsData = getSheet(CONFIG.SHEETS.LEADS).getDataRange().getValues();
      var leadsHeaders = leadsData[0] || [];
      var lStatusIdx = leadsHeaders.indexOf('Status');
      for (var k = 1; k < leadsData.length; k++) {
        var st = leadsData[k][lStatusIdx];
        if (leadStatusChart[st] !== undefined) leadStatusChart[st]++;
      }

      return jsonResponse(true, { kpi: kpi, leadStatusChart: leadStatusChart }, '');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  return { getDashboardData: getDashboardData };
})();


// ============================================================
// NotificationService.gs
// ============================================================

var NotificationService = (function() {
  function getNotifications(token) {
    try {
      var user = AuthService.getSessionUser(token);
      var notifications = [];
      var today = new Date(); today.setHours(0,0,0,0);

      // Overdue follow-ups
      var fuData = getSheet(CONFIG.SHEETS.FOLLOWUPS).getDataRange().getValues();
      var fuHeaders = fuData[0] || [];
      var fuDateIdx = fuHeaders.indexOf('FollowUpDate');
      var fuStatusIdx = fuHeaders.indexOf('Status');
      var fuExecIdx = fuHeaders.indexOf('Executive');
      var fuNameIdx = fuHeaders.indexOf('CustomerName');
      for (var i = 1; i < fuData.length; i++) {
        var row = fuData[i];
        if (row[fuStatusIdx] === 'Done') continue;
        if (user.role === CONFIG.ROLES.CRM_EXECUTIVE && row[fuExecIdx] !== user.name) continue;
        var fuDate = new Date(row[fuDateIdx]); fuDate.setHours(0,0,0,0);
        if (fuDate < today) {
          notifications.push({ id: 'FU-' + i, type: 'overdue', icon: 'warning', message: 'Overdue follow-up: ' + row[fuNameIdx], time: row[fuDateIdx], color: 'red' });
        } else if (fuDate.getTime() === today.getTime()) {
          notifications.push({ id: 'FUT-' + i, type: 'today', icon: 'schedule', message: 'Follow-up due today: ' + row[fuNameIdx], time: 'Today', color: 'orange' });
        }
      }

      // Open complaints
      var compData = getSheet(CONFIG.SHEETS.COMPLAINTS).getDataRange().getValues();
      var compHeaders = compData[0] || [];
      var compStatusIdx = compHeaders.indexOf('Status');
      var openComps = 0;
      for (var j = 1; j < compData.length; j++) { if (compData[j][compStatusIdx] === 'Open') openComps++; }
      if (openComps > 0) {
        notifications.push({ id: 'COMP-OPEN', type: 'complaint', icon: 'error', message: openComps + ' open complaint(s) awaiting resolution', time: 'Now', color: 'red' });
      }

      // Open queries
      var queryData = getSheet(CONFIG.SHEETS.QUERIES).getDataRange().getValues();
      var queryHeaders = queryData[0] || [];
      var queryStatusIdx = queryHeaders.indexOf('Status');
      var openQueries = 0;
      for (var k = 1; k < queryData.length; k++) { if (queryData[k][queryStatusIdx] === 'Open') openQueries++; }
      if (openQueries > 0) {
        notifications.push({ id: 'QR-OPEN', type: 'query', icon: 'help', message: openQueries + ' open quer(ies) need attention', time: 'Now', color: 'blue' });
      }

      return jsonResponse(true, notifications, '');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  function markRead(token, notifId) {
    return jsonResponse(true, null, 'Marked read.');
  }

  return { getNotifications: getNotifications, markRead: markRead };
})();


// ============================================================
// ReportService.gs
// ============================================================

var ReportService = (function() {
  function sheetToObjects(sheet) {
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    var headers = data[0];
    var results = [];
    for (var i = 1; i < data.length; i++) {
      var obj = {};
      headers.forEach(function(h, idx) { obj[h] = data[i][idx]; });
      results.push(obj);
    }
    return results;
  }

  function getReport(token, reportType, filters) {
    try {
      var user = AuthService.getSessionUser(token);
      var f = filters || {};
      var data = [];

      if (reportType === 'leads') data = sheetToObjects(getSheet(CONFIG.SHEETS.LEADS));
      else if (reportType === 'calls') data = sheetToObjects(getSheet(CONFIG.SHEETS.CALLS));
      else if (reportType === 'followups') data = sheetToObjects(getSheet(CONFIG.SHEETS.FOLLOWUPS));
      else if (reportType === 'payments') data = sheetToObjects(getSheet(CONFIG.SHEETS.PAYMENTS));
      else if (reportType === 'queries') data = sheetToObjects(getSheet(CONFIG.SHEETS.QUERIES));
      else if (reportType === 'complaints') data = sheetToObjects(getSheet(CONFIG.SHEETS.COMPLAINTS));
      else if (reportType === 'activities') data = sheetToObjects(getSheet(CONFIG.SHEETS.ACTIVITIES));

      // Date filter
      if (f.fromDate && f.toDate) {
        var from = new Date(f.fromDate); from.setHours(0,0,0,0);
        var to = new Date(f.toDate); to.setHours(23,59,59,999);
        var dateFields = { leads: 'Date', calls: 'Date', followups: 'FollowUpDate', payments: 'PaymentDate', queries: 'Date', complaints: 'CreatedAt', activities: 'Date' };
        var dField = dateFields[reportType] || 'Date';
        data = data.filter(function(row) {
          var d = new Date(row[dField]);
          return d >= from && d <= to;
        });
      }

      logActivity(user.employeeId, 'Report Generated: ' + reportType, 'Reports');
      return jsonResponse(true, { reportType: reportType, data: data, count: data.length }, '');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  return { getReport: getReport };
})();


// ============================================================
// SettingsService.gs
// ============================================================

var SettingsService = (function() {
  function getSettings(token) {
    try {
      AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.SETTINGS);
      var data = sheet.getDataRange().getValues();
      var settings = {};
      for (var i = 1; i < data.length; i++) {
        settings[data[i][0]] = data[i][1];
      }
      // Defaults
      if (!settings.companyName) settings.companyName = 'Enterprise CRM';
      if (!settings.departments) settings.departments = 'Sales,Marketing,Support,Operations,Management';
      if (!settings.designations) settings.designations = 'Executive,Manager,Director,Analyst,Lead';
      if (!settings.leadSources) settings.leadSources = 'Website,Referral,Cold Call,Trade Show,Social Media,Email Campaign';
      if (!settings.callTypes) settings.callTypes = 'Inbound,Outbound,Follow-Up,Demo Call,Support Call';
      if (!settings.complaintCategories) settings.complaintCategories = 'Product Quality,Delivery,Payment,Technical,Service';
      if (!settings.queryCategories) settings.queryCategories = 'Pricing,Product Info,Availability,After Sales,General';
      return jsonResponse(true, settings, '');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  function saveSettings(token, settingsData) {
    try {
      var user = AuthService.getSessionUser(token);
      if ([CONFIG.ROLES.SUPER_ADMIN, CONFIG.ROLES.ADMIN].indexOf(user.role) === -1) {
        return jsonResponse(false, null, 'Admin access required.');
      }
      var sheet = getSheet(CONFIG.SHEETS.SETTINGS);
      var data = sheet.getDataRange().getValues();
      var now = formatDateTime(new Date());

      Object.keys(settingsData).forEach(function(key) {
        var found = false;
        for (var i = 1; i < data.length; i++) {
          if (data[i][0] === key) {
            sheet.getRange(i + 1, 2).setValue(settingsData[key]);
            sheet.getRange(i + 1, 3).setValue(now);
            found = true; break;
          }
        }
        if (!found) sheet.appendRow([key, settingsData[key], now]);
      });

      logActivity(user.employeeId, 'Settings Updated', 'Settings');
      return jsonResponse(true, null, 'Settings saved successfully.');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  return { getSettings: getSettings, saveSettings: saveSettings };
})();
