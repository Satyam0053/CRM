// ============================================================
// UserService.gs — User Management
// ============================================================

var UserService = (function() {

  function requireRole(token, allowedRoles) {
    var user = AuthService.getSessionUser(token);
    if (allowedRoles.indexOf(user.role) === -1) {
      throw new Error('Access denied. Insufficient permissions.');
    }
    return user;
  }

  function getUsers(token) {
    try {
      requireRole(token, [CONFIG.ROLES.SUPER_ADMIN, CONFIG.ROLES.ADMIN]);
      var sheet = getSheet(CONFIG.SHEETS.USERS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      var users = [];
      for (var i = 1; i < data.length; i++) {
        var row = data[i];
        var user = {};
        headers.forEach(function(h, idx) {
          if (h !== 'PasswordHash') user[h] = row[idx];
        });
        users.push(user);
      }
      return jsonResponse(true, users, '');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  function createUser(token, userData) {
    try {
      requireRole(token, [CONFIG.ROLES.SUPER_ADMIN, CONFIG.ROLES.ADMIN]);
      var sheet = getSheet(CONFIG.SHEETS.USERS);
      var data = sheet.getDataRange().getValues();

      // Check duplicate
      for (var i = 1; i < data.length; i++) {
        if (data[i][0] === userData.employeeId || data[i][6] === userData.username) {
          return jsonResponse(false, null, 'Employee ID or Username already exists.');
        }
      }

      var hash = AuthService.hashPassword(userData.password || 'Welcome@123');
      sheet.appendRow([
        userData.employeeId, userData.name, userData.email, userData.mobile,
        userData.department, userData.designation, userData.role,
        userData.username, hash, userData.status || 'Active',
        'Royal Blue', formatDateTime(new Date())
      ]);
      logActivity(userData.employeeId, 'User Created', 'Users');
      return jsonResponse(true, null, 'User created. Default password: Welcome@123');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  function updateUser(token, userData) {
    try {
      requireRole(token, [CONFIG.ROLES.SUPER_ADMIN, CONFIG.ROLES.ADMIN]);
      var sheet = getSheet(CONFIG.SHEETS.USERS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      var idxEmpId = headers.indexOf('EmployeeID');

      for (var i = 1; i < data.length; i++) {
        if (data[i][idxEmpId] === userData.employeeId) {
          var row = i + 1;
          sheet.getRange(row, headers.indexOf('Name') + 1).setValue(userData.name);
          sheet.getRange(row, headers.indexOf('Email') + 1).setValue(userData.email);
          sheet.getRange(row, headers.indexOf('Mobile') + 1).setValue(userData.mobile);
          sheet.getRange(row, headers.indexOf('Department') + 1).setValue(userData.department);
          sheet.getRange(row, headers.indexOf('Designation') + 1).setValue(userData.designation);
          sheet.getRange(row, headers.indexOf('Role') + 1).setValue(userData.role);
          sheet.getRange(row, headers.indexOf('Status') + 1).setValue(userData.status);
          logActivity(userData.employeeId, 'User Updated', 'Users');
          return jsonResponse(true, null, 'User updated successfully.');
        }
      }
      return jsonResponse(false, null, 'User not found.');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  function toggleUserStatus(token, employeeId, status) {
    try {
      requireRole(token, [CONFIG.ROLES.SUPER_ADMIN, CONFIG.ROLES.ADMIN]);
      var sheet = getSheet(CONFIG.SHEETS.USERS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      var idxEmpId = headers.indexOf('EmployeeID');
      var idxStatus = headers.indexOf('Status');

      for (var i = 1; i < data.length; i++) {
        if (data[i][idxEmpId] === employeeId) {
          sheet.getRange(i + 1, idxStatus + 1).setValue(status);
          logActivity(employeeId, 'Status Changed to ' + status, 'Users');
          return jsonResponse(true, null, 'User status updated to ' + status + '.');
        }
      }
      return jsonResponse(false, null, 'User not found.');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  function resetPassword(token, employeeId) {
    try {
      requireRole(token, [CONFIG.ROLES.SUPER_ADMIN, CONFIG.ROLES.ADMIN]);
      var sheet = getSheet(CONFIG.SHEETS.USERS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      var idxEmpId = headers.indexOf('EmployeeID');
      var idxPwd = headers.indexOf('PasswordHash');

      for (var i = 1; i < data.length; i++) {
        if (data[i][idxEmpId] === employeeId) {
          var defaultPwd = 'Reset@' + employeeId;
          sheet.getRange(i + 1, idxPwd + 1).setValue(AuthService.hashPassword(defaultPwd));
          logActivity(employeeId, 'Password Reset', 'Users');
          return jsonResponse(true, { newPassword: defaultPwd }, 'Password reset to: ' + defaultPwd);
        }
      }
      return jsonResponse(false, null, 'User not found.');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  function saveTheme(token, theme) {
    try {
      var user = AuthService.getSessionUser(token);
      var sheet = getSheet(CONFIG.SHEETS.USERS);
      var data = sheet.getDataRange().getValues();
      var headers = data[0];
      var idxEmpId = headers.indexOf('EmployeeID');
      var idxTheme = headers.indexOf('Theme');

      for (var i = 1; i < data.length; i++) {
        if (data[i][idxEmpId] === user.employeeId) {
          sheet.getRange(i + 1, idxTheme + 1).setValue(theme);
          return jsonResponse(true, null, 'Theme saved.');
        }
      }
      return jsonResponse(false, null, 'User not found.');
    } catch (err) {
      return jsonResponse(false, null, err.message);
    }
  }

  return { getUsers: getUsers, createUser: createUser, updateUser: updateUser, toggleUserStatus: toggleUserStatus, resetPassword: resetPassword, saveTheme: saveTheme };
})();
