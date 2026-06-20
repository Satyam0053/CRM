// ============================================================
// Code.gs — Main Entry Point & Request Router
// ============================================================

function doGet(e) {
  var page = (e && e.parameter && e.parameter.page) ? e.parameter.page : 'Login';
  var template = HtmlService.createTemplateFromFile(page);
  var html = template.evaluate()
    .setTitle(CONFIG.APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  return html;
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ---- Central API Dispatcher ----
function apiCall(action, payload) {
  try {
    var p = payload || {};
    // Auth
    if (action === 'login') return AuthService.login(p.username, p.employeeId, p.password);
    if (action === 'logout') return AuthService.logout(p.token);
    if (action === 'validateSession') return AuthService.validateSession(p.token);
    if (action === 'changePassword') return AuthService.changePassword(p.token, p.oldPassword, p.newPassword);

    // Users
    if (action === 'getUsers') return UserService.getUsers(p.token);
    if (action === 'createUser') return UserService.createUser(p.token, p.userData);
    if (action === 'updateUser') return UserService.updateUser(p.token, p.userData);
    if (action === 'toggleUserStatus') return UserService.toggleUserStatus(p.token, p.employeeId, p.status);
    if (action === 'resetPassword') return UserService.resetPassword(p.token, p.employeeId);
    if (action === 'saveTheme') return UserService.saveTheme(p.token, p.theme);

    // Dashboard
    if (action === 'getDashboardData') return DashboardService.getDashboardData(p.token, p.filter);

    // Leads
    if (action === 'getLeads') return LeadService.getLeads(p.token, p.filters);
    if (action === 'createLead') return LeadService.createLead(p.token, p.leadData);
    if (action === 'updateLead') return LeadService.updateLead(p.token, p.leadData);
    if (action === 'transferLead') return LeadService.transferLead(p.token, p.leadId, p.toExecutive);
    if (action === 'deleteLead') return LeadService.deleteLead(p.token, p.leadId);

    // Calls
    if (action === 'getCalls') return CallService.getCalls(p.token, p.filters);
    if (action === 'createCall') return CallService.createCall(p.token, p.callData);
    if (action === 'updateCall') return CallService.updateCall(p.token, p.callData);

    // Follow-Ups
    if (action === 'getFollowUps') return FollowUpService.getFollowUps(p.token, p.filters);
    if (action === 'updateFollowUp') return FollowUpService.updateFollowUp(p.token, p.followUpData);

    // Customers
    if (action === 'getCustomers') return CustomerService.getCustomers(p.token, p.filters);
    if (action === 'createCustomer') return CustomerService.createCustomer(p.token, p.customerData);
    if (action === 'updateCustomer') return CustomerService.updateCustomer(p.token, p.customerData);

    // Distributors
    if (action === 'getDistributors') return DistributorService.getDistributors(p.token, p.filters);
    if (action === 'createDistributor') return DistributorService.createDistributor(p.token, p.distributorData);
    if (action === 'updateDistributor') return DistributorService.updateDistributor(p.token, p.distributorData);

    // Queries
    if (action === 'getQueries') return QueryService.getQueries(p.token, p.filters);
    if (action === 'createQuery') return QueryService.createQuery(p.token, p.queryData);
    if (action === 'updateQuery') return QueryService.updateQuery(p.token, p.queryData);

    // Complaints
    if (action === 'getComplaints') return ComplaintService.getComplaints(p.token, p.filters);
    if (action === 'createComplaint') return ComplaintService.createComplaint(p.token, p.complaintData);
    if (action === 'updateComplaint') return ComplaintService.updateComplaint(p.token, p.complaintData);

    // Payments
    if (action === 'getPayments') return PaymentService.getPayments(p.token, p.filters);
    if (action === 'createPayment') return PaymentService.createPayment(p.token, p.paymentData);
    if (action === 'updatePayment') return PaymentService.updatePayment(p.token, p.paymentData);

    // Reports
    if (action === 'getReport') return ReportService.getReport(p.token, p.reportType, p.filters);

    // Notifications
    if (action === 'getNotifications') return NotificationService.getNotifications(p.token);
    if (action === 'markNotificationRead') return NotificationService.markRead(p.token, p.notifId);

    // Settings
    if (action === 'getSettings') return SettingsService.getSettings(p.token);
    if (action === 'saveSettings') return SettingsService.saveSettings(p.token, p.settingsData);

    return jsonResponse(false, null, 'Unknown action: ' + action);
  } catch (err) {
    Logger.log('apiCall error [' + action + ']: ' + err.message);
    return jsonResponse(false, null, 'Server error: ' + err.message);
  }
}

// ---- Sheet Initializer (run once) ----
function initializeSheets() {
  var headers = {
    UserMaster: ['EmployeeID','Name','Email','Mobile','Department','Designation','Role','Username','PasswordHash','Status','Theme','CreatedAt'],
    Leads: ['LeadID','Date','CompanyName','ContactPerson','Mobile','Email','City','State','Source','LeadType','ProductInterest','LeadValue','Priority','AssignedTo','Status','NextFollowUp','Remarks','CreatedBy','CreatedAt','UpdatedAt'],
    Calls: ['CallID','Date','Time','CustomerName','ContactPerson','Mobile','CallType','CallStatus','Duration','Remarks','FollowUpDate','Executive','CreatedAt'],
    FollowUps: ['FollowUpID','LeadID','CustomerName','Mobile','FollowUpDate','Status','Remarks','Executive','CreatedAt'],
    Customers: ['CustomerID','CompanyName','ContactPerson','Mobile','Email','GST','Address','City','State','Pincode','CustomerType','Status','CreatedAt'],
    Distributors: ['DistributorID','CompanyName','ContactPerson','Mobile','Email','Territory','State','Status','CreatedAt'],
    Queries: ['QueryID','Date','CustomerName','Category','Priority','AssignedTo','Status','ResolutionDate','Remarks','CreatedAt'],
    Complaints: ['ComplaintID','CustomerName','ComplaintType','Severity','AssignedTo','Status','Resolution','ClosureDate','CreatedAt'],
    Payments: ['PaymentID','CustomerName','InvoiceNumber','Amount','PaymentMode','TransactionID','PaymentDate','Status','CreatedAt'],
    Activities: ['ActivityID','User','Action','Module','Date','Time','Device','CreatedAt'],
    Settings: ['Key','Value','UpdatedAt'],
    Sessions: ['Token','EmployeeID','Username','Role','CreatedAt','ExpiresAt','Active']
  };

  Object.keys(headers).forEach(function(sheetName) {
    var sheet = getSheet(sheetName);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(headers[sheetName]);
      sheet.getRange(1, 1, 1, headers[sheetName].length).setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
    }
  });

  // Seed default Super Admin
  var userSheet = getSheet(CONFIG.SHEETS.USERS);
  if (userSheet.getLastRow() <= 1) {
    var hash = AuthService.hashPassword('Admin@123');
    userSheet.appendRow(['EMP001','Super Admin','admin@crm.com','9999999999','Management','Administrator','Super Admin','admin',hash,'Active','Royal Blue',formatDateTime(new Date())]);
  }

  return 'Sheets initialized successfully. Default login: username=admin, password=Admin@123';
}
