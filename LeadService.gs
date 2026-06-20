// ============================================================
// LeadService.gs — Lead Management
// ============================================================

var LeadService = (function() {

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

  function getLeads(token, filters) {
    try {
      AuthService.getSessionUser(token);
      var f = filters || {};
      var leads = sheetToObjects(getSheet(CONFIG.SHEETS.LEADS));

      if (f.status) leads = leads.filter(function(l) { return l.Status === f.status; });
      if (f.assignedTo) leads = leads.filter(function(l) { return l.AssignedTo === f.assignedTo; });
      if (f.priority) leads = leads.filter(function(l) { return l.Priority === f.priority; });
      if (f.search) {
        var s = f.search.toLowerCase();
        leads = leads.filter(function(l) {
          return (l.CompanyName + l.ContactPerson + l.Mobile + l.Email).toLowerCase().indexOf(s) !== -1;
        });
      }

      leads.sort(function(a, b) { return new Date(b.CreatedAt) - new Date(a.CreatedAt); });
      return jsonResponse(true, leads, '');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  function createLead(token, leadData) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.LEADS);
      var now = new Date();
      var leadId = generateId('LD');

      sheet.appendRow([
        leadId, formatDate(now), leadData.companyName, leadData.contactPerson,
        leadData.mobile, leadData.email, leadData.city, leadData.state,
        leadData.source, leadData.leadType, leadData.productInterest,
        leadData.leadValue || 0, leadData.priority || 'Medium',
        leadData.assignedTo || user.name, leadData.status || 'New',
        leadData.nextFollowUp || '', leadData.remarks || '',
        user.name, formatDateTime(now), formatDateTime(now)
      ]);

      // Auto create follow-up if nextFollowUp is set
      if (leadData.nextFollowUp) {
        var fuSheet = getSheet(CONFIG.SHEETS.FOLLOWUPS);
        fuSheet.appendRow([generateId('FU'), leadId, leadData.contactPerson, leadData.mobile, leadData.nextFollowUp, 'Pending', '', leadData.assignedTo || user.name, formatDateTime(now)]);
      }

      logActivity(user.employeeId, 'Lead Created: ' + leadId, 'Leads');
      return jsonResponse(true, { leadId: leadId }, 'Lead created successfully.');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  function updateLead(token, leadData) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.LEADS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      var idxLeadId = headers.indexOf('LeadID');

      for (var i = 1; i < data.length; i++) {
        if (data[i][idxLeadId] === leadData.leadId) {
          var r = i + 1;
          var now = formatDateTime(new Date());
          sheet.getRange(r, headers.indexOf('CompanyName') + 1).setValue(leadData.companyName);
          sheet.getRange(r, headers.indexOf('ContactPerson') + 1).setValue(leadData.contactPerson);
          sheet.getRange(r, headers.indexOf('Mobile') + 1).setValue(leadData.mobile);
          sheet.getRange(r, headers.indexOf('Email') + 1).setValue(leadData.email);
          sheet.getRange(r, headers.indexOf('City') + 1).setValue(leadData.city);
          sheet.getRange(r, headers.indexOf('State') + 1).setValue(leadData.state);
          sheet.getRange(r, headers.indexOf('Priority') + 1).setValue(leadData.priority);
          sheet.getRange(r, headers.indexOf('Status') + 1).setValue(leadData.status);
          sheet.getRange(r, headers.indexOf('LeadValue') + 1).setValue(leadData.leadValue || 0);
          sheet.getRange(r, headers.indexOf('NextFollowUp') + 1).setValue(leadData.nextFollowUp || '');
          sheet.getRange(r, headers.indexOf('Remarks') + 1).setValue(leadData.remarks || '');
          sheet.getRange(r, headers.indexOf('UpdatedAt') + 1).setValue(now);

          logActivity(user.employeeId, 'Lead Updated: ' + leadData.leadId, 'Leads');
          return jsonResponse(true, null, 'Lead updated.');
        }
      }
      return jsonResponse(false, null, 'Lead not found.');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  function transferLead(token, leadId, toExecutive) {
    try {
      var user = AuthService.getSessionUser(token);
      if ([CONFIG.ROLES.SUPER_ADMIN, CONFIG.ROLES.ADMIN, CONFIG.ROLES.CRM_MANAGER].indexOf(user.role) === -1) {
        return jsonResponse(false, null, 'Insufficient permissions to transfer leads.');
      }
      var sheet = getSheet(CONFIG.SHEETS.LEADS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      var idxLeadId = headers.indexOf('LeadID');
      var idxAssigned = headers.indexOf('AssignedTo');

      for (var i = 1; i < data.length; i++) {
        if (data[i][idxLeadId] === leadId) {
          sheet.getRange(i + 1, idxAssigned + 1).setValue(toExecutive);
          sheet.getRange(i + 1, headers.indexOf('UpdatedAt') + 1).setValue(formatDateTime(new Date()));
          logActivity(user.employeeId, 'Lead Transferred: ' + leadId + ' to ' + toExecutive, 'Leads');
          return jsonResponse(true, null, 'Lead transferred to ' + toExecutive + '.');
        }
      }
      return jsonResponse(false, null, 'Lead not found.');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  function deleteLead(token, leadId) {
    try {
      var user = AuthService.getSessionUser(token);
      if ([CONFIG.ROLES.SUPER_ADMIN].indexOf(user.role) === -1) {
        return jsonResponse(false, null, 'Only Super Admin can delete leads.');
      }
      var sheet = getSheet(CONFIG.SHEETS.LEADS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      var idxLeadId = headers.indexOf('LeadID');

      for (var i = 1; i < data.length; i++) {
        if (data[i][idxLeadId] === leadId) {
          sheet.deleteRow(i + 1);
          logActivity(user.employeeId, 'Lead Deleted: ' + leadId, 'Leads');
          return jsonResponse(true, null, 'Lead deleted.');
        }
      }
      return jsonResponse(false, null, 'Lead not found.');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  return { getLeads: getLeads, createLead: createLead, updateLead: updateLead, transferLead: transferLead, deleteLead: deleteLead };
})();
