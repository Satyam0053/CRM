// ============================================================
// FollowUpService.gs — Follow-Up Tracker
// ============================================================

var FollowUpService = (function() {

  function sheetToObjects(sheet) {
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    var headers = data[0];
    var results = [];
    for (var i = 1; i < data.length; i++) {
      var obj = {};
      headers.forEach(function(h, idx) { obj[h] = data[i][idx]; });
      // Add computed color indicator
      var fuDate = new Date(obj.FollowUpDate);
      var today = new Date(); today.setHours(0,0,0,0);
      fuDate.setHours(0,0,0,0);
      if (obj.Status !== 'Done') {
        if (fuDate < today) obj._indicator = 'overdue';
        else if (fuDate.getTime() === today.getTime()) obj._indicator = 'today';
        else obj._indicator = 'upcoming';
      } else {
        obj._indicator = 'done';
      }
      results.push(obj);
    }
    return results;
  }

  function getFollowUps(token, filters) {
    try {
      var user = AuthService.getSessionUser(token);
      var f = filters || {};
      var followUps = sheetToObjects(getSheet(CONFIG.SHEETS.FOLLOWUPS));

      if (user.role === CONFIG.ROLES.CRM_EXECUTIVE) {
        followUps = followUps.filter(function(fu) { return fu.Executive === user.name; });
      }
      if (f.status) followUps = followUps.filter(function(fu) { return fu.Status === f.status; });
      if (f.indicator) followUps = followUps.filter(function(fu) { return fu._indicator === f.indicator; });

      followUps.sort(function(a, b) { return new Date(a.FollowUpDate) - new Date(b.FollowUpDate); });
      return jsonResponse(true, followUps, '');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  function updateFollowUp(token, followUpData) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.FOLLOWUPS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      var idxId = headers.indexOf('FollowUpID');

      for (var i = 1; i < data.length; i++) {
        if (data[i][idxId] === followUpData.followUpId) {
          sheet.getRange(i + 1, headers.indexOf('Status') + 1).setValue(followUpData.status);
          sheet.getRange(i + 1, headers.indexOf('Remarks') + 1).setValue(followUpData.remarks || '');
          if (followUpData.newDate) {
            sheet.getRange(i + 1, headers.indexOf('FollowUpDate') + 1).setValue(followUpData.newDate);
          }
          logActivity(user.employeeId, 'Follow-Up Updated: ' + followUpData.followUpId, 'FollowUps');
          return jsonResponse(true, null, 'Follow-up updated.');
        }
      }
      return jsonResponse(false, null, 'Follow-up not found.');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  return { getFollowUps: getFollowUps, updateFollowUp: updateFollowUp };
})();


// ============================================================
// CustomerService.gs — Customer Database
// ============================================================

var CustomerService = (function() {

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

  function getCustomers(token, filters) {
    try {
      AuthService.getSessionUser(token);
      var f = filters || {};
      var customers = sheetToObjects(getSheet(CONFIG.SHEETS.CUSTOMERS));
      if (f.status) customers = customers.filter(function(c) { return c.Status === f.status; });
      if (f.search) {
        var s = f.search.toLowerCase();
        customers = customers.filter(function(c) {
          return (c.CompanyName + c.ContactPerson + c.Mobile + c.Email).toLowerCase().indexOf(s) !== -1;
        });
      }
      customers.sort(function(a, b) { return new Date(b.CreatedAt) - new Date(a.CreatedAt); });
      return jsonResponse(true, customers, '');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  function createCustomer(token, d) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.CUSTOMERS);
      var custId = generateId('CUST');
      sheet.appendRow([custId, d.companyName, d.contactPerson, d.mobile, d.email, d.gst || '', d.address || '', d.city, d.state, d.pincode || '', d.customerType || 'Regular', d.status || 'Active', formatDateTime(new Date())]);
      logActivity(user.employeeId, 'Customer Created: ' + custId, 'Customers');
      return jsonResponse(true, { customerId: custId }, 'Customer added successfully.');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  function updateCustomer(token, d) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.CUSTOMERS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      for (var i = 1; i < data.length; i++) {
        if (data[i][headers.indexOf('CustomerID')] === d.customerId) {
          var r = i + 1;
          ['CompanyName','ContactPerson','Mobile','Email','GST','Address','City','State','Pincode','CustomerType','Status'].forEach(function(field) {
            var key = field.charAt(0).toLowerCase() + field.slice(1);
            if (d[key] !== undefined) sheet.getRange(r, headers.indexOf(field) + 1).setValue(d[key]);
          });
          logActivity(user.employeeId, 'Customer Updated: ' + d.customerId, 'Customers');
          return jsonResponse(true, null, 'Customer updated.');
        }
      }
      return jsonResponse(false, null, 'Customer not found.');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  return { getCustomers: getCustomers, createCustomer: createCustomer, updateCustomer: updateCustomer };
})();


// ============================================================
// DistributorService.gs — Distributor Management
// ============================================================

var DistributorService = (function() {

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

  function getDistributors(token, filters) {
    try {
      AuthService.getSessionUser(token);
      var f = filters || {};
      var dist = sheetToObjects(getSheet(CONFIG.SHEETS.DISTRIBUTORS));
      if (f.state) dist = dist.filter(function(d) { return d.State === f.state; });
      if (f.status) dist = dist.filter(function(d) { return d.Status === f.status; });
      if (f.search) {
        var s = f.search.toLowerCase();
        dist = dist.filter(function(d) {
          return (d.CompanyName + d.ContactPerson + d.Territory).toLowerCase().indexOf(s) !== -1;
        });
      }
      return jsonResponse(true, dist, '');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  function createDistributor(token, d) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.DISTRIBUTORS);
      var distId = generateId('DIST');
      sheet.appendRow([distId, d.companyName, d.contactPerson, d.mobile, d.email || '', d.territory, d.state, d.status || 'Active', formatDateTime(new Date())]);
      logActivity(user.employeeId, 'Distributor Created: ' + distId, 'Distributors');
      return jsonResponse(true, { distributorId: distId }, 'Distributor added.');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  function updateDistributor(token, d) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.DISTRIBUTORS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      for (var i = 1; i < data.length; i++) {
        if (data[i][headers.indexOf('DistributorID')] === d.distributorId) {
          var r = i + 1;
          sheet.getRange(r, headers.indexOf('CompanyName') + 1).setValue(d.companyName);
          sheet.getRange(r, headers.indexOf('ContactPerson') + 1).setValue(d.contactPerson);
          sheet.getRange(r, headers.indexOf('Mobile') + 1).setValue(d.mobile);
          sheet.getRange(r, headers.indexOf('Territory') + 1).setValue(d.territory);
          sheet.getRange(r, headers.indexOf('State') + 1).setValue(d.state);
          sheet.getRange(r, headers.indexOf('Status') + 1).setValue(d.status);
          logActivity(user.employeeId, 'Distributor Updated: ' + d.distributorId, 'Distributors');
          return jsonResponse(true, null, 'Distributor updated.');
        }
      }
      return jsonResponse(false, null, 'Distributor not found.');
    } catch (err) { return jsonResponse(false, null, err.message); }
  }

  return { getDistributors: getDistributors, createDistributor: createDistributor, updateDistributor: updateDistributor };
})();
