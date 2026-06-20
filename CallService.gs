// ============================================================
// CallService.gs — Daily Calling Master
// ============================================================

var CallService = (function() {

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

  function getCalls(token, filters) {
    try {
      var user = AuthService.getSessionUser(token);
      var f = filters || {};
      var calls = sheetToObjects(getSheet(CONFIG.SHEETS.CALLS));

      // Executives only see their own calls
      if (user.role === CONFIG.ROLES.CRM_EXECUTIVE) {
        calls = calls.filter(function(c) { return c.Executive === user.name; });
      }
      if (f.status) calls = calls.filter(function(c) { return c.CallStatus === f.status; });
      if (f.date) calls = calls.filter(function(c) { return c.Date === f.date; });
      if (f.search) {
        var s = f.search.toLowerCase();
        calls = calls.filter(function(c) {
          return (c.CustomerName + c.ContactPerson + c.Mobile).toLowerCase().indexOf(s) !== -1;
        });
      }

      calls.sort(function(a, b) { return new Date(b.CreatedAt) - new Date(a.CreatedAt); });
      return jsonResponse(true, calls, '');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  function createCall(token, callData) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.CALLS);
      var now = new Date();
      var callId = generateId('CL');
      var timeStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'HH:mm:ss');

      sheet.appendRow([
        callId,
        callData.date || formatDate(now),
        callData.time || timeStr,
        callData.customerName,
        callData.contactPerson || '',
        callData.mobile,
        callData.callType || 'Outbound',
        callData.callStatus,
        callData.duration || '',
        callData.remarks || '',
        callData.followUpDate || '',
        callData.executive || user.name,
        formatDateTime(now)
      ]);

      // Auto follow-up
      if (callData.followUpDate && callData.callStatus === 'Call Back Requested') {
        var fuSheet = getSheet(CONFIG.SHEETS.FOLLOWUPS);
        fuSheet.appendRow([generateId('FU'), '', callData.customerName, callData.mobile, callData.followUpDate, 'Pending', callData.remarks || '', user.name, formatDateTime(now)]);
      }

      logActivity(user.employeeId, 'Call Logged: ' + callId, 'Calls');
      return jsonResponse(true, { callId: callId }, 'Call logged successfully.');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  function updateCall(token, callData) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.CALLS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      var idxCallId = headers.indexOf('CallID');

      for (var i = 1; i < data.length; i++) {
        if (data[i][idxCallId] === callData.callId) {
          var r = i + 1;
          sheet.getRange(r, headers.indexOf('CallStatus') + 1).setValue(callData.callStatus);
          sheet.getRange(r, headers.indexOf('Duration') + 1).setValue(callData.duration || '');
          sheet.getRange(r, headers.indexOf('Remarks') + 1).setValue(callData.remarks || '');
          sheet.getRange(r, headers.indexOf('FollowUpDate') + 1).setValue(callData.followUpDate || '');
          logActivity(user.employeeId, 'Call Updated: ' + callData.callId, 'Calls');
          return jsonResponse(true, null, 'Call updated.');
        }
      }
      return jsonResponse(false, null, 'Call not found.');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  return { getCalls: getCalls, createCall: createCall, updateCall: updateCall };
})();
