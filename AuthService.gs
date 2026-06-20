// ============================================================
// AuthService.gs — Authentication & Session Management
// ============================================================

var AuthService = (function() {

  function hashPassword(password) {
    var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password, Utilities.Charset.UTF_8);
    return bytes.map(function(b) {
      var hex = (b & 0xFF).toString(16);
      return hex.length === 1 ? '0' + hex : hex;
    }).join('');
  }

  function generateToken() {
    var chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';
    var token = '';
    for (var i = 0; i < 64; i++) {
      token += chars.charAt(Math.floor(Math.random() * chars.length));
    }
    return token;
  }

  function login(username, employeeId, password) {
    try {
      var sheet = getSheet(CONFIG.SHEETS.USERS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];

      var idxEmpId = headers.indexOf('EmployeeID');
      var idxUsername = headers.indexOf('Username');
      var idxPwdHash = headers.indexOf('PasswordHash');
      var idxStatus = headers.indexOf('Status');
      var idxRole = headers.indexOf('Role');
      var idxName = headers.indexOf('Name');
      var idxDept = headers.indexOf('Department');
      var idxDesig = headers.indexOf('Designation');
      var idxTheme = headers.indexOf('Theme');

      var userRow = null;
      for (var i = 1; i < data.length; i++) {
        var row = data[i];
        if (row[idxUsername] === username && row[idxEmpId] === employeeId) {
          userRow = row;
          break;
        }
      }

      if (!userRow) {
        return jsonResponse(false, null, 'Invalid credentials. Please check your Employee ID and Username.');
      }

      if (userRow[idxStatus] !== 'Active') {
        return jsonResponse(false, null, 'Your account is inactive. Please contact the administrator.');
      }

      var inputHash = hashPassword(password);
      if (inputHash !== userRow[idxPwdHash]) {
        return jsonResponse(false, null, 'Incorrect password. Please try again.');
      }

      // Create session
      var token = generateToken();
      var now = new Date();
      var expiry = new Date(now.getTime() + CONFIG.SESSION_DURATION_HOURS * 3600000);

      var sessionSheet = getSheet(CONFIG.SHEETS.SESSIONS);
      sessionSheet.appendRow([token, userRow[idxEmpId], username, userRow[idxRole], formatDateTime(now), formatDateTime(expiry), 'true']);

      // Log activity
      logActivity(userRow[idxEmpId], 'Login', 'Auth');

      var userData = {
        token: token,
        employeeId: userRow[idxEmpId],
        name: userRow[idxName],
        username: username,
        department: userRow[idxDept],
        designation: userRow[idxDesig],
        role: userRow[idxRole],
        theme: userRow[idxTheme] || 'Royal Blue',
        expiresAt: formatDateTime(expiry)
      };

      return jsonResponse(true, userData, 'Login successful. Welcome, ' + userRow[idxName] + '!');
    } catch (err) {
      Logger.log('Login error: ' + err.message);
      return jsonResponse(false, null, 'Login failed: ' + err.message);
    }
  }

  function validateSession(token) {
    try {
      if (!token) return jsonResponse(false, null, 'No session token provided.');
      var sheet = getSheet(CONFIG.SHEETS.SESSIONS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];

      var idxToken = headers.indexOf('Token');
      var idxEmpId = headers.indexOf('EmployeeID');
      var idxUsername = headers.indexOf('Username');
      var idxRole = headers.indexOf('Role');
      var idxExpiry = headers.indexOf('ExpiresAt');
      var idxActive = headers.indexOf('Active');

      for (var i = 1; i < data.length; i++) {
        var row = data[i];
        if (row[idxToken] === token && row[idxActive] === 'true') {
          var expiry = new Date(row[idxExpiry]);
          if (new Date() > expiry) {
            sheet.getRange(i + 1, idxActive + 1).setValue('false');
            return jsonResponse(false, null, 'Session expired. Please log in again.');
          }

          // Get full user info
          var userSheet = getSheet(CONFIG.SHEETS.USERS);
          var userData = userSheet.getDataRange().getValues();
          var uHeaders = userData[0];
          var uEmpIdx = uHeaders.indexOf('EmployeeID');
          var uNameIdx = uHeaders.indexOf('Name');
          var uDeptIdx = uHeaders.indexOf('Department');
          var uDesigIdx = uHeaders.indexOf('Designation');
          var uThemeIdx = uHeaders.indexOf('Theme');

          var userInfo = { token: token, employeeId: row[idxEmpId], username: row[idxUsername], role: row[idxRole] };
          for (var j = 1; j < userData.length; j++) {
            if (userData[j][uEmpIdx] === row[idxEmpId]) {
              userInfo.name = userData[j][uNameIdx];
              userInfo.department = userData[j][uDeptIdx];
              userInfo.designation = userData[j][uDesigIdx];
              userInfo.theme = userData[j][uThemeIdx] || 'Royal Blue';
              break;
            }
          }
          return jsonResponse(true, userInfo, 'Session valid.');
        }
      }
      return jsonResponse(false, null, 'Invalid or expired session.');
    } catch (err) {
      return jsonResponse(false, null, 'Session validation error: ' + err.message);
    }
  }

  function logout(token) {
    try {
      var sheet = getSheet(CONFIG.SHEETS.SESSIONS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      var idxToken = headers.indexOf('Token');
      var idxActive = headers.indexOf('Active');
      var idxEmpId = headers.indexOf('EmployeeID');

      for (var i = 1; i < data.length; i++) {
        if (data[i][idxToken] === token) {
          sheet.getRange(i + 1, idxActive + 1).setValue('false');
          logActivity(data[i][idxEmpId], 'Logout', 'Auth');
          return jsonResponse(true, null, 'Logged out successfully.');
        }
      }
      return jsonResponse(true, null, 'Logged out.');
    } catch (err) {
      return jsonResponse(false, null, 'Logout error: ' + err.message);
    }
  }

  function changePassword(token, oldPassword, newPassword) {
    try {
      var sessionResult = JSON.parse(validateSession(token));
      if (!sessionResult.success) return validateSession(token);

      var empId = sessionResult.data.employeeId;
      var sheet = getSheet(CONFIG.SHEETS.USERS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      var idxEmpId = headers.indexOf('EmployeeID');
      var idxPwd = headers.indexOf('PasswordHash');

      for (var i = 1; i < data.length; i++) {
        if (data[i][idxEmpId] === empId) {
          if (hashPassword(oldPassword) !== data[i][idxPwd]) {
            return jsonResponse(false, null, 'Current password is incorrect.');
          }
          sheet.getRange(i + 1, idxPwd + 1).setValue(hashPassword(newPassword));
          logActivity(empId, 'Password Changed', 'Auth');
          return jsonResponse(true, null, 'Password changed successfully.');
        }
      }
      return jsonResponse(false, null, 'User not found.');
    } catch (err) {
      return jsonResponse(false, null, 'Error: ' + err.message);
    }
  }

  function getSessionUser(token) {
    var result = JSON.parse(validateSession(token));
    if (!result.success) throw new Error('Unauthorized. Please log in again.');
    return result.data;
  }

  function logActivity(employeeId, action, module) {
    try {
      var sheet = getSheet(CONFIG.SHEETS.ACTIVITIES);
      var now = new Date();
      sheet.appendRow([generateId('ACT'), employeeId, action, module, formatDate(now), Utilities.formatDate(now, Session.getScriptTimeZone(), 'HH:mm:ss'), 'Web', formatDateTime(now)]);
    } catch (e) { /* silent */ }
  }

  return {
    hashPassword: hashPassword,
    login: login,
    logout: logout,
    validateSession: validateSession,
    changePassword: changePassword,
    getSessionUser: getSessionUser,
    logActivity: logActivity
  };
})();

function logActivity(employeeId, action, module) {
  AuthService.logActivity(employeeId, action, module);
}
