var SHEET_MEMBERS = 'Members';
var SHEET_SETTINGS = 'Settings';
var SHEET_MEAL_ENTRIES = 'MealEntries';
var SHEET_BAZAR_ENTRIES = 'BazarEntries';
var SHEET_DEPOSITS = 'Deposits';
var SHEET_ARCHIVE = 'Archive';
var SHEET_SESSIONS = 'Sessions';

var __sheetCache_ = {};
var __authToken_ = null;
var SESSION_DAYS_ = 17;
var OTP_TTL_SECONDS_ = 600;
var OTP_MAX_PER_DAY_ = 5;
var OTP_MAX_ATTEMPTS_ = 3;
var OTP_LOCKOUT_SECONDS_ = 900;

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getClientScriptBase64() {
  var raw = HtmlService.createHtmlOutputFromFile('JavaScript').getContent();
  var cleanJs = raw.replace(/^<script[^>]*>/i, '').replace(/<\/script>\s*$/i, '');
  return Utilities.base64Encode(Utilities.newBlob(cleanJs, 'text/plain', 'UTF-8').getBytes());
}

function setupSystem() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  createSheetIfMissing_(ss, SHEET_MEMBERS, [
    'Name', 'Email', 'Role', 'Status', 'LowBalanceAlertSent'
  ]);

  createSheetIfMissing_(ss, SHEET_SETTINGS, ['Key', 'Value']);
  seedDefaultSettings_(ss);

  createSheetIfMissing_(ss, SHEET_MEAL_ENTRIES, [
    'Date', 'Member', 'Breakfast', 'Lunch', 'Dinner', 'GuestMeal', 'Timestamp'
  ]);

  createSheetIfMissing_(ss, SHEET_BAZAR_ENTRIES, [
    'Date', 'Member1', 'Member2', 'Amount', 'Timestamp'
  ]);

  createSheetIfMissing_(ss, SHEET_DEPOSITS, [
    'Date', 'Member', 'Amount', 'Timestamp'
  ]);

  createSheetIfMissing_(ss, SHEET_ARCHIVE, [
    'MonthName', 'Name', 'TotalDeposit', 'TotalMeal', 'MealRate', 'GrossMeal', 'DuePayment', 'ArchivedDate'
  ]);

  createSheetIfMissing_(ss, SHEET_SESSIONS, ['Token', 'Email', 'ExpiresAt']);

  ensurePlainTextColumns_(ss);
  SpreadsheetApp.flush();
}

function createSheetIfMissing_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function seedDefaultSettings_(ss) {
  var sheet = ss.getSheetByName(SHEET_SETTINGS);
  var existing = sheet.getDataRange().getValues();
  var keys = existing.map(function (row) { return row[0]; });

  var defaults = [
    ['LowDepositThreshold', 100],
    ['WeeklyEmailDay', 'FRIDAY'],
    ['WeeklyEmailHour', 8],
    ['CurrentMonth', getDefaultCurrentMonthLabel_()],
    ['AssignedMember1', ''],
    ['AssignedMember2', ''],
    ['AssignedDate', '']
  ];

  defaults.forEach(function (pair) {
    if (keys.indexOf(pair[0]) === -1) {
      sheet.appendRow(pair);
    }
  });
}

function ensurePlainTextColumns_(ss) {
  var archive = ss.getSheetByName(SHEET_ARCHIVE);
  if (archive) archive.getRange('A:A').setNumberFormat('@');

  var settings = ss.getSheetByName(SHEET_SETTINGS);
  if (settings) settings.getRange('B:B').setNumberFormat('@');
}

function getDefaultCurrentMonthLabel_() {
  var now = new Date();
  return Utilities.formatDate(now, Session.getScriptTimeZone(), 'MMMM yyyy');
}

function installTriggers() {
  removeExistingTriggers_();
  var settings = getSettings_();
  var day = String(settings.WeeklyEmailDay || 'FRIDAY').toUpperCase();
  var hour = Number(settings.WeeklyEmailHour) || 9;

  ScriptApp.newTrigger('sendWeeklyStatusEmails')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay[day])
    .atHour(hour)
    .create();

  ScriptApp.newTrigger('sendLowDepositAlerts')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay[day])
    .atHour(hour)
    .create();
}

function removeExistingTriggers_() {
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function (t) {
    var fn = t.getHandlerFunction();
    if (fn === 'sendWeeklyStatusEmails' || fn === 'sendLowDepositAlerts') {
      ScriptApp.deleteTrigger(t);
    }
  });
}

function resetCache_() {
  __sheetCache_ = {};
}

function getSheet_(name) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) {
    throw new Error('Sheet "' + name + '" not found. Run setupSystem() first.');
  }
  return sheet;
}

function sheetToObjects_(sheetName) {
  if (__sheetCache_[sheetName]) return __sheetCache_[sheetName];

  var sheet = getSheet_(sheetName);
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2) {
    __sheetCache_[sheetName] = [];
    return [];
  }

  var values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

  var results = [];
  for (var r = 0; r < values.length; r++) {
    var row = values[r];
    var isEmpty = row.every(function (cell) { return cell === '' || cell === null; });
    if (isEmpty) continue;

    var obj = { _row: r + 2 };
    for (var c = 0; c < headers.length; c++) {
      obj[headers[c]] = row[c];
    }
    results.push(obj);
  }
  __sheetCache_[sheetName] = results;
  return results;
}

function appendRowToSheet_(sheetName, rowArray) {
  var sheet = getSheet_(sheetName);
  sheet.appendRow(rowArray);
  delete __sheetCache_[sheetName];
}

function clearDataRows_(sheetName) {
  var sheet = getSheet_(sheetName);
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
  }
  delete __sheetCache_[sheetName];
}

function getSettings_() {
  var rows = sheetToObjects_(SHEET_SETTINGS);
  var settings = {};
  rows.forEach(function (row) {
    settings[row.Key] = row.Value;
  });
  return settings;
}

function setSetting_(key, value) {
  var sheet = getSheet_(SHEET_SETTINGS);
  var data = sheet.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
    if (data[r][0] === key) {
      sheet.getRange(r + 1, 2).setValue(value);
      delete __sheetCache_[SHEET_SETTINGS];
      return;
    }
  }
  sheet.appendRow([key, value]);
  delete __sheetCache_[SHEET_SETTINGS];
}

function formatDate_(date) {
  if (!(date instanceof Date)) {
    date = new Date(date);
  }
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function isSameMonth_(dateValue, monthLabel) {
  var d = (dateValue instanceof Date) ? dateValue : new Date(dateValue);
  var label = Utilities.formatDate(d, Session.getScriptTimeZone(), 'MMMM yyyy');
  return label === monthLabel;
}

function normalizeMonthLabel_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'MMMM yyyy');
  }
  return String(val || '').trim();
}

function getCurrentMonthLabel_() {
  return normalizeMonthLabel_(getSettings_().CurrentMonth);
}

function normalizeEmail_(email) {
  return String(email || '')
    .replace(/[\u200B-\u200D\uFEFF\u00A0]/g, '')
    .trim()
    .toLowerCase();
}

function findActiveMemberByEmail_(email) {
  email = normalizeEmail_(email);
  if (!email) return null;
  var members = getAllMembers_();
  for (var i = 0; i < members.length; i++) {
    if (normalizeEmail_(members[i].Email) === email &&
        String(members[i].Status).toLowerCase() === 'active') {
      return members[i];
    }
  }
  return null;
}

function otpBlocked_(normEmail) {
  return !!CacheService.getScriptCache().get('otpblock_' + normEmail);
}

function checkDailyOtpLimit_(normEmail) {
  var props = PropertiesService.getScriptProperties();
  var propKey = 'otpcount_' + normEmail;
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var raw = props.getProperty(propKey);
  var state = raw ? JSON.parse(raw) : null;
  if (!state || state.date !== today) state = { date: today, count: 0 };

  if (state.count >= OTP_MAX_PER_DAY_) {
    throw new Error('Daily code limit reached for this email (max ' + OTP_MAX_PER_DAY_ + ' per day). Try again tomorrow.');
  }
  state.count += 1;
  props.setProperty(propKey, JSON.stringify(state));
}

function requestLoginOtp(email) {
  var member = findActiveMemberByEmail_(email);
  if (!member) {
    throw new Error('That email is not registered or is inactive. Ask the Manager.');
  }
  var normEmail = normalizeEmail_(member.Email);

  if (otpBlocked_(normEmail)) {
    throw new Error('Too many incorrect attempts. Try again in 15 minutes.');
  }
  checkDailyOtpLimit_(normEmail);

  var code = String(Math.floor(100000 + Math.random() * 900000));
  var cache = CacheService.getScriptCache();
  cache.put('otp_' + normEmail, code, OTP_TTL_SECONDS_);
  cache.remove('otpfail_' + normEmail);

  MailApp.sendEmail(
    member.Email,
    'Your Meal Management login code',
    'Hi ' + member.Name + ',\n\n' +
    'Your one-time login code is: ' + code + '\n\n' +
    'It expires in 10 minutes. If you did not request this, you can ignore this email.'
  );
  return { success: true };
}

function verifyLoginOtp(email, code) {
  var member = findActiveMemberByEmail_(email);
  if (!member) throw new Error('That email is not registered.');
  var normEmail = normalizeEmail_(member.Email);
  var cache = CacheService.getScriptCache();

  if (otpBlocked_(normEmail)) {
    throw new Error('Too many incorrect attempts. Try again in 15 minutes.');
  }

  var key = 'otp_' + normEmail;
  var cached = cache.get(key);
  if (!cached || cached !== String(code || '').trim()) {
    var failKey = 'otpfail_' + normEmail;
    var fails = Number(cache.get(failKey) || 0) + 1;
    if (fails >= OTP_MAX_ATTEMPTS_) {
      cache.put('otpblock_' + normEmail, '1', OTP_LOCKOUT_SECONDS_);
      cache.remove(failKey);
      cache.remove(key);
      throw new Error('Too many incorrect attempts. Try again in 15 minutes.');
    }
    cache.put(failKey, String(fails), OTP_TTL_SECONDS_);
    throw new Error('Incorrect or expired code. ' + (OTP_MAX_ATTEMPTS_ - fails) + ' attempt(s) left before a 15-minute lock.');
  }

  cache.remove(key);
  cache.remove('otpfail_' + normEmail);

  var token = Utilities.getUuid();
  var expiresAt = new Date(Date.now() + SESSION_DAYS_ * 24 * 60 * 60 * 1000);
  appendRowToSheet_(SHEET_SESSIONS, [token, member.Email, expiresAt]);

  var role = String(member.Role).toLowerCase() === 'manager' ? 'manager' : 'member';
  return { token: token, name: member.Name, role: role };
}

function getSessionUser_(token) {
  if (!token) return null;
  var rows = sheetToObjects_(SHEET_SESSIONS);
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].Token === token) {
      var expires = (rows[i].ExpiresAt instanceof Date) ? rows[i].ExpiresAt : new Date(rows[i].ExpiresAt);
      if (expires < new Date()) return null;
      var member = getMemberByEmail_(rows[i].Email);
      if (!member || String(member.Status).toLowerCase() !== 'active') return null;
      return member;
    }
  }
  return null;
}

function logout(token) {
  if (!token) return { success: true };
  var sheet = getSheet_(SHEET_SESSIONS);
  var data = sheet.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
    if (data[r][0] === token) {
      sheet.deleteRow(r + 1);
      delete __sheetCache_[SHEET_SESSIONS];
      break;
    }
  }
  return { success: true };
}

function getActiveMembers_() {
  return sheetToObjects_(SHEET_MEMBERS).filter(function (m) {
    return String(m.Status).toLowerCase() === 'active';
  });
}

function getAllMembers_() {
  return sheetToObjects_(SHEET_MEMBERS);
}

function getMemberByEmail_(email) {
  var members = getAllMembers_();
  email = String(email).toLowerCase();
  for (var i = 0; i < members.length; i++) {
    if (String(members[i].Email).toLowerCase() === email) return members[i];
  }
  return null;
}

function getMemberByName_(name) {
  var members = getAllMembers_();
  for (var i = 0; i < members.length; i++) {
    if (members[i].Name === name) return members[i];
  }
  return null;
}

function getCurrentUserInfo_() {
  var member = getSessionUser_(__authToken_);
  if (!member) {
    return { email: '', name: null, role: 'unknown' };
  }
  var role = String(member.Role).toLowerCase() === 'manager' ? 'manager' : 'member';
  return { email: member.Email, name: member.Name, role: role };
}

function requireManager_() {
  var info = getCurrentUserInfo_();
  if (info.role !== 'manager') {
    throw new Error('Only the Manager can perform this action.');
  }
  return info;
}

function addMember_(name, email) {
  requireManager_();
  name = String(name || '').trim();
  email = String(email || '').trim();
  if (!name || !email) throw new Error('Name and email are required.');

  var sheet = getSheet_(SHEET_MEMBERS);
  var data = sheet.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
    var sameName = String(data[r][0]).trim().toLowerCase() === name.toLowerCase();
    var sameEmail = String(data[r][1]).trim().toLowerCase() === email.toLowerCase();
    if (sameName || sameEmail) {
      if (String(data[r][3]).toLowerCase() === 'active') {
        throw new Error('A member with this ' + (sameName ? 'name' : 'email') + ' already exists.');
      }
      sheet.getRange(r + 1, 2).setValue(email);
      sheet.getRange(r + 1, 4).setValue('Active');
      delete __sheetCache_[SHEET_MEMBERS];
      return { success: true, reactivated: true };
    }
  }

  appendRowToSheet_(SHEET_MEMBERS, [name, email, 'Member', 'Active', false]);
  return { success: true };
}

function removeMember_(name) {
  requireManager_();
  name = String(name || '').trim();
  if (!name) throw new Error('Select a member to mark inactive.');

  var sheet = getSheet_(SHEET_MEMBERS);
  var data = sheet.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][0]).trim() === name) {
      if (String(data[r][2]).toLowerCase() === 'manager') {
        throw new Error('The Manager cannot be marked inactive. Change their Role in the Members sheet first.');
      }
      sheet.getRange(r + 1, 4).setValue('Inactive');
      delete __sheetCache_[SHEET_MEMBERS];
      return { success: true };
    }
  }
  throw new Error('Member "' + name + '" not found.');
}

function updateMember_(oldName, newName, newEmail) {
  requireManager_();
  oldName = String(oldName || '').trim();
  newName = String(newName || '').trim();
  newEmail = String(newEmail || '').trim();
  if (!newName || !newEmail) throw new Error('Name and email are required.');

  var sheet = getSheet_(SHEET_MEMBERS);
  var data = sheet.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][0]).trim() === oldName) {
      sheet.getRange(r + 1, 1).setValue(newName);
      sheet.getRange(r + 1, 2).setValue(newEmail);
      delete __sheetCache_[SHEET_MEMBERS];
      return { success: true };
    }
  }
  throw new Error('Member "' + oldName + '" not found.');
}

function deleteMember_(name) {
  requireManager_();
  name = String(name || '').trim();
  var sheet = getSheet_(SHEET_MEMBERS);
  var data = sheet.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][0]).trim() === name) {
      if (String(data[r][2]).toLowerCase() === 'manager') {
        throw new Error('The Manager cannot be deleted. Change their Role in the Members sheet first.');
      }
      sheet.deleteRow(r + 1);
      delete __sheetCache_[SHEET_MEMBERS];
      return { success: true };
    }
  }
  throw new Error('Member "' + name + '" not found.');
}

function addMealEntriesBatch_(date, entries) {
  requireManager_();
  if (!entries || !entries.length) throw new Error('No entries to save.');

  var formattedDate = formatDate_(date);
  var existing = sheetToObjects_(SHEET_MEAL_ENTRIES);
  var seenInBatch = {};

  entries.forEach(function (e) {
    if (!getMemberByName_(e.member)) throw new Error('Unknown member: ' + e.member);
    if (seenInBatch[e.member]) throw new Error('"' + e.member + '" is selected more than once in this batch.');
    seenInBatch[e.member] = true;
    var dup = existing.some(function (row) {
      return row.Member === e.member && formatDate_(row.Date) === formattedDate;
    });
    if (dup) throw new Error(e.member + ' already has a meal entry for ' + formattedDate + '. Update it instead.');
  });

  var rows = entries.map(function (e) {
    return [
      formattedDate, e.member,
      Number(e.breakfast) || 0, Number(e.lunch) || 0, Number(e.dinner) || 0, Number(e.guestMeal) || 0,
      new Date()
    ];
  });

  var sheet = getSheet_(SHEET_MEAL_ENTRIES);
  var startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, rows.length, 7).setValues(rows);
  delete __sheetCache_[SHEET_MEAL_ENTRIES];

  return { success: true, count: rows.length };
}

function addMealEntry_(date, memberName, breakfast, lunch, dinner, guestMeal) {
  requireManager_();
  if (!getMemberByName_(memberName)) {
    throw new Error('Unknown member: ' + memberName);
  }

  var formattedDate = formatDate_(date);
  var alreadyExists = sheetToObjects_(SHEET_MEAL_ENTRIES).some(function (row) {
    return row.Member === memberName && formatDate_(row.Date) === formattedDate;
  });
  if (alreadyExists) {
    throw new Error(memberName + ' already has a meal entry for ' + formattedDate + '. Tap their name to update it instead.');
  }

  appendRowToSheet_(SHEET_MEAL_ENTRIES, [
    formattedDate, memberName, Number(breakfast) || 0, Number(lunch) || 0, Number(dinner) || 0, Number(guestMeal) || 0, new Date()
  ]);

  return { success: true };
}

function getAllMealEntriesForCurrentMonth_() {
  var currentMonth = getCurrentMonthLabel_();
  return sheetToObjects_(SHEET_MEAL_ENTRIES).filter(function (row) {
    return isSameMonth_(row.Date, currentMonth);
  });
}

function getMemberMealHistory_(memberName) {
  return getAllMealEntriesForCurrentMonth_()
    .filter(function (row) { return row.Member === memberName; })
    .map(function (row) {
      var dailyTotal = Number(row.Breakfast) + Number(row.Lunch) + Number(row.Dinner) + Number(row.GuestMeal);
      return {
        date: formatDate_(row.Date),
        breakfast: row.Breakfast,
        lunch: row.Lunch,
        dinner: row.Dinner,
        guest: row.GuestMeal,
        dailyTotal: dailyTotal
      };
    })
    .sort(function (a, b) { return a.date < b.date ? -1 : 1; });
}

function getMemberTotalMeal_(memberName) {
  var entries = getAllMealEntriesForCurrentMonth_().filter(function (row) {
    return row.Member === memberName;
  });
  var total = 0;
  entries.forEach(function (row) {
    total += Number(row.Breakfast) + Number(row.Lunch) + Number(row.Dinner) + Number(row.GuestMeal);
  });
  return total;
}

function getTotalMealAll_() {
  var entries = getAllMealEntriesForCurrentMonth_();
  var total = 0;
  entries.forEach(function (row) {
    total += Number(row.Breakfast) + Number(row.Lunch) + Number(row.Dinner) + Number(row.GuestMeal);
  });
  return total;
}

function getRecentMealEntries_() {
  requireManager_();
  return getAllMealEntriesForCurrentMonth_().map(function (row) {
    return {
      row: row._row, date: formatDate_(row.Date), member: row.Member,
      breakfast: row.Breakfast, lunch: row.Lunch, dinner: row.Dinner, guest: row.GuestMeal
    };
  }).sort(function (a, b) { return b.row - a.row; });
}

function updateMealEntry_(rowNum, date, memberName, breakfast, lunch, dinner, guestMeal) {
  requireManager_();
  var formattedDate = formatDate_(date);
  var conflict = sheetToObjects_(SHEET_MEAL_ENTRIES).some(function (row) {
    return row._row !== Number(rowNum) && row.Member === memberName && formatDate_(row.Date) === formattedDate;
  });
  if (conflict) {
    throw new Error(memberName + ' already has a different meal entry for ' + formattedDate + '.');
  }
  getSheet_(SHEET_MEAL_ENTRIES).getRange(Number(rowNum), 1, 1, 6).setValues([[
    formattedDate, memberName, Number(breakfast) || 0, Number(lunch) || 0, Number(dinner) || 0, Number(guestMeal) || 0
  ]]);
  delete __sheetCache_[SHEET_MEAL_ENTRIES];
  return { success: true };
}

function findMealRow_(formattedDate, memberName) {
  var rows = sheetToObjects_(SHEET_MEAL_ENTRIES);
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].Member === memberName && formatDate_(rows[i].Date) === formattedDate) return rows[i]._row;
  }
  return -1;
}

function updateMealEntryByKey_(date, memberName, breakfast, lunch, dinner, guestMeal) {
  requireManager_();
  var formattedDate = formatDate_(date);
  var row = findMealRow_(formattedDate, memberName);
  if (row === -1) {
    throw new Error('No meal entry found for ' + memberName + ' on ' + formattedDate + '. Save it as a new entry instead.');
  }
  getSheet_(SHEET_MEAL_ENTRIES).getRange(row, 1, 1, 6).setValues([[
    formattedDate, memberName, Number(breakfast) || 0, Number(lunch) || 0, Number(dinner) || 0, Number(guestMeal) || 0
  ]]);
  delete __sheetCache_[SHEET_MEAL_ENTRIES];
  return { success: true };
}

function deleteMealEntryByKey_(date, memberName) {
  requireManager_();
  var formattedDate = formatDate_(date);
  var row = findMealRow_(formattedDate, memberName);
  if (row === -1) {
    throw new Error('No meal entry found for ' + memberName + ' on ' + formattedDate + '.');
  }
  getSheet_(SHEET_MEAL_ENTRIES).deleteRow(row);
  delete __sheetCache_[SHEET_MEAL_ENTRIES];
  return { success: true };
}

function deleteMealEntry_(rowNum) {
  requireManager_();
  getSheet_(SHEET_MEAL_ENTRIES).deleteRow(Number(rowNum));
  delete __sheetCache_[SHEET_MEAL_ENTRIES];
  return { success: true };
}

function addBazarEntry_(date, member1, member2, amount) {
  requireManager_();
  if (!member1) throw new Error('At least one member is required for a bazar entry.');
  amount = Number(amount) || 0;

  appendRowToSheet_(SHEET_BAZAR_ENTRIES, [
    formatDate_(date), member1, member2 || '', amount, new Date()
  ]);

  clearAssignmentIfMatches_(member1, member2);
  return { success: true };
}

function getAllBazarEntriesForCurrentMonth_() {
  var currentMonth = getCurrentMonthLabel_();
  return sheetToObjects_(SHEET_BAZAR_ENTRIES).filter(function (row) {
    return isSameMonth_(row.Date, currentMonth);
  });
}

function getTotalBazar_() {
  var entries = getAllBazarEntriesForCurrentMonth_();
  var total = 0;
  entries.forEach(function (row) { total += Number(row.Amount); });
  return total;
}

function getRecentBazarEntries_() {
  requireManager_();
  return getAllBazarEntriesForCurrentMonth_().map(function (row) {
    return { row: row._row, date: formatDate_(row.Date), member1: row.Member1, member2: row.Member2, amount: row.Amount };
  }).sort(function (a, b) { return b.row - a.row; });
}

function updateBazarEntry_(rowNum, date, member1, member2, amount) {
  requireManager_();
  getSheet_(SHEET_BAZAR_ENTRIES).getRange(Number(rowNum), 1, 1, 4).setValues([[
    formatDate_(date), member1, member2 || '', Number(amount) || 0
  ]]);
  delete __sheetCache_[SHEET_BAZAR_ENTRIES];
  return { success: true };
}

function deleteBazarEntry_(rowNum) {
  requireManager_();
  getSheet_(SHEET_BAZAR_ENTRIES).deleteRow(Number(rowNum));
  delete __sheetCache_[SHEET_BAZAR_ENTRIES];
  return { success: true };
}

function getMemberBazarHistory_(memberName) {
  return getAllBazarEntriesForCurrentMonth_()
    .filter(function (row) { return row.Member1 === memberName || row.Member2 === memberName; })
    .map(function (row) {
      var partner = row.Member1 === memberName ? row.Member2 : row.Member1;
      return { date: formatDate_(row.Date), partner: partner || '', amount: Number(row.Amount) };
    })
    .sort(function (a, b) { return a.date < b.date ? -1 : 1; });
}

function assignNextBazar_(member1, member2, date) {
  requireManager_();
  if (!member1) throw new Error('Select at least one member.');

  setSetting_('AssignedMember1', member1);
  setSetting_('AssignedMember2', member2 || '');
  setSetting_('AssignedDate', date || '');

  sendBazarAssignmentEmail_(member1, date);
  if (member2) sendBazarAssignmentEmail_(member2, date);

  return { success: true };
}

function getCurrentAssignment_() {
  var settings = getSettings_();
  return {
    member1: settings.AssignedMember1 || '',
    member2: settings.AssignedMember2 || '',
    date: settings.AssignedDate || ''
  };
}

function clearAssignmentIfMatches_(enteredMember1, enteredMember2) {
  var settings = getSettings_();
  var assigned1 = settings.AssignedMember1 || '';
  var assigned2 = settings.AssignedMember2 || '';
  if (!assigned1) return;

  var enteredSet = [enteredMember1, enteredMember2 || ''].filter(Boolean).sort().join('|');
  var assignedSet = [assigned1, assigned2].filter(Boolean).sort().join('|');

  if (enteredSet === assignedSet) {
    setSetting_('AssignedMember1', '');
    setSetting_('AssignedMember2', '');
    setSetting_('AssignedDate', '');
  }
}

function addDeposit_(date, memberName, amount) {
  requireManager_();
  if (!getMemberByName_(memberName)) {
    throw new Error('Unknown member: ' + memberName);
  }
  amount = Number(amount) || 0;

  appendRowToSheet_(SHEET_DEPOSITS, [
    formatDate_(date), memberName, amount, new Date()
  ]);

  return { success: true };
}

function getAllDepositsForCurrentMonth_() {
  var currentMonth = getCurrentMonthLabel_();
  return sheetToObjects_(SHEET_DEPOSITS).filter(function (row) {
    return isSameMonth_(row.Date, currentMonth);
  });
}

function getMemberDepositHistory_(memberName) {
  return getAllDepositsForCurrentMonth_()
    .filter(function (row) { return row.Member === memberName; })
    .map(function (row) {
      return { date: formatDate_(row.Date), amount: Number(row.Amount) };
    })
    .sort(function (a, b) { return a.date < b.date ? -1 : 1; });
}

function getMemberTotalDeposit_(memberName) {
  var deposits = getAllDepositsForCurrentMonth_().filter(function (row) {
    return row.Member === memberName;
  });
  var total = 0;
  deposits.forEach(function (row) { total += Number(row.Amount); });
  return total;
}

function getTotalDepositAll_() {
  var deposits = getAllDepositsForCurrentMonth_();
  var total = 0;
  deposits.forEach(function (row) { total += Number(row.Amount); });
  return total;
}

function getRecentDepositEntries_() {
  requireManager_();
  return getAllDepositsForCurrentMonth_().map(function (row) {
    return { row: row._row, date: formatDate_(row.Date), member: row.Member, amount: row.Amount };
  }).sort(function (a, b) { return b.row - a.row; });
}

function updateDepositEntry_(rowNum, date, memberName, amount) {
  requireManager_();
  getSheet_(SHEET_DEPOSITS).getRange(Number(rowNum), 1, 1, 3).setValues([[
    formatDate_(date), memberName, Number(amount) || 0
  ]]);
  delete __sheetCache_[SHEET_DEPOSITS];
  return { success: true };
}

function deleteDepositEntry_(rowNum) {
  requireManager_();
  getSheet_(SHEET_DEPOSITS).deleteRow(Number(rowNum));
  delete __sheetCache_[SHEET_DEPOSITS];
  return { success: true };
}

function getOverallSummary_() {
  var totalBazar = getTotalBazar_();
  var totalMeal = getTotalMealAll_();
  var totalDeposit = getTotalDepositAll_();
  var mealRate = totalMeal > 0 ? totalBazar / totalMeal : 0;
  var cashInHand = totalDeposit - totalBazar;

  return {
    totalBazar: round2_(totalBazar),
    totalMeal: totalMeal,
    mealRate: round2_(mealRate),
    cashInHand: round2_(cashInHand),
    totalDeposit: round2_(totalDeposit)
  };
}

function getMemberSummary_(memberName, precomputedOverall) {
  var overall = precomputedOverall || getOverallSummary_();
  var totalMeal = getMemberTotalMeal_(memberName);
  var totalDeposit = getMemberTotalDeposit_(memberName);
  var grossMeal = totalMeal * overall.mealRate;
  var due = totalDeposit - grossMeal;

  return {
    name: memberName,
    totalMeal: totalMeal,
    totalDeposit: round2_(totalDeposit),
    mealRate: overall.mealRate,
    grossMeal: round2_(grossMeal),
    due: round2_(due)
  };
}

function getAllMemberSummaries_() {
  var overall = getOverallSummary_();
  return getActiveMembers_().map(function (m) {
    return getMemberSummary_(m.Name, overall);
  });
}

function round2_(n) {
  return Math.round(n * 100) / 100;
}

function clearMonth_(nextMonthLabel) {
  requireManager_();
  var closingMonth = getCurrentMonthLabel_();
  var summaries = getAllMemberSummaries_();
  var archivedDate = new Date();

  summaries.forEach(function (s) {
    appendRowToSheet_(SHEET_ARCHIVE, [
      closingMonth, s.name, s.totalDeposit, s.totalMeal, s.mealRate, s.grossMeal, s.due, archivedDate
    ]);
  });

  sendMonthEndSummaryEmails_(closingMonth);

  clearDataRows_(SHEET_MEAL_ENTRIES);
  clearDataRows_(SHEET_BAZAR_ENTRIES);
  clearDataRows_(SHEET_DEPOSITS);

  var sheet = getSheet_(SHEET_MEMBERS);
  var lastRow = sheet.getLastRow();
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var alertCol = headers.indexOf('LowBalanceAlertSent') + 1;
  if (lastRow > 1 && alertCol > 0) {
    sheet.getRange(2, alertCol, lastRow - 1, 1).setValue(false);
  }
  delete __sheetCache_[SHEET_MEMBERS];

  var newMonth = nextMonthLabel || getNextMonthLabel_(closingMonth);
  setSetting_('CurrentMonth', newMonth);
  setSetting_('AssignedMember1', '');
  setSetting_('AssignedMember2', '');
  setSetting_('AssignedDate', '');

  return { success: true, closedMonth: closingMonth, newMonth: newMonth };
}

function getNextMonthLabel_(monthLabel) {
  var parts = monthLabel.split(' ');
  var monthName = parts[0];
  var year = Number(parts[1]);
  var d = new Date(monthName + ' 1, ' + year);
  d.setMonth(d.getMonth() + 1);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'MMMM yyyy');
}

function getArchivedMonthList_() {
  var rows = sheetToObjects_(SHEET_ARCHIVE);
  var months = [];
  rows.forEach(function (row) {
    var label = normalizeMonthLabel_(row.MonthName);
    if (label && months.indexOf(label) === -1) months.push(label);
  });
  return months.reverse();
}

function getArchivedMonthData_(monthName) {
  return sheetToObjects_(SHEET_ARCHIVE)
    .filter(function (row) { return normalizeMonthLabel_(row.MonthName) === monthName; })
    .map(function (row) {
      return {
        name: row.Name,
        totalDeposit: row.TotalDeposit,
        totalMeal: row.TotalMeal,
        mealRate: row.MealRate,
        grossMeal: row.GrossMeal,
        due: row.DuePayment
      };
    });
}

function sendWeeklyStatusEmails() {
  var members = getActiveMembers_();
  members.forEach(function (m) {
    if (!m.Email) return;
    var summary = getMemberSummary_(m.Name);
    var subject = 'Weekly Meal Status - ' + m.Name;
    var body =
      'Hi ' + m.Name + ',\n\n' +
      'Here is your meal status so far this month:\n\n' +
      'Total Meal: ' + summary.totalMeal + '\n' +
      'Meal Rate: ' + Math.round(summary.mealRate) + '\n' +
      'Total Deposit: ' + summary.totalDeposit + '\n' +
      'Gross Meal Cost: ' + summary.grossMeal + '\n' +
      (summary.due >= 0
        ? 'Balance (you are ahead by): ' + Math.round(summary.due)
        : 'Due (you owe): ' + Math.round(Math.abs(summary.due))) +
      '\n\nThis is an automated weekly update.';

    MailApp.sendEmail(m.Email, subject, body);
  });
}

function sendLowDepositAlerts() {
  var settings = getSettings_();
  var threshold = Number(settings.LowDepositThreshold) || 100;
  var sheet = getSheet_(SHEET_MEMBERS);
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var statusCol = headers.indexOf('Status');
  var alertCol = headers.indexOf('LowBalanceAlertSent');
  var nameCol = headers.indexOf('Name');
  var emailCol = headers.indexOf('Email');

  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    if (String(row[statusCol]).toLowerCase() !== 'active') continue;

    var name = row[nameCol];
    var email = row[emailCol];
    var summary = getMemberSummary_(name);
    var alreadySent = row[alertCol] === true;

    if (summary.due < threshold && !alreadySent) {
      MailApp.sendEmail(
        email,
        'Low Balance Alert',
        'Hi ' + name + ',\n\n' +
        'Your current balance is ' + Math.round(summary.due) + ' Tk, which is below the ' +
        threshold + ' Tk threshold. Please deposit soon.\n\n' +
        'This is an automated alert.'
      );
      sheet.getRange(r + 1, alertCol + 1).setValue(true);
    } else if (summary.due >= threshold && alreadySent) {
      sheet.getRange(r + 1, alertCol + 1).setValue(false);
    }
  }
  delete __sheetCache_[SHEET_MEMBERS];
}

function sendMonthEndSummaryEmails_(monthLabel) {
  var summaries = getAllMemberSummaries_();
  var overall = getOverallSummary_();

  var tableRows = summaries.map(function (s) {
    return s.name + ': Total Meal ' + s.totalMeal +
      ', Total Deposit ' + s.totalDeposit +
      ', Gross Meal ' + s.grossMeal +
      ', ' + (s.due >= 0 ? 'Balance ' + Math.round(s.due) : 'Due ' + Math.round(Math.abs(s.due)));
  }).join('\n');

  var body =
    'Month End Summary - ' + monthLabel + '\n\n' +
    'Total Bazar: ' + overall.totalBazar + '\n' +
    'Total Meal: ' + overall.totalMeal + '\n' +
    'Meal Rate: ' + Math.round(overall.mealRate) + '\n' +
    'Cash In Hand: ' + overall.cashInHand + '\n\n' +
    'Per Member:\n' + tableRows +
    '\n\nAccounts have been settled between members and the new month starts fresh.';

  getActiveMembers_().forEach(function (m) {
    if (!m.Email) return;
    MailApp.sendEmail(m.Email, 'Month End Summary - ' + monthLabel, body);
  });
}

function sendBazarAssignmentEmail_(memberName, date) {
  var member = getMemberByName_(memberName);
  if (!member || !member.Email) return;

  var whenText = date ? ('on ' + date) : 'next';
  var body =
    'Hi ' + memberName + ',\n\n' +
    'You are assigned to do the bazar ' + whenText + '. ' +
    'Please collect the money from the Manager before you go.\n\n' +
    'This is an automated notice.';

  MailApp.sendEmail(member.Email, 'You are assigned the next bazar', body);
}

function sendWeeklyStatusEmailsNow_() {
  requireManager_();
  sendWeeklyStatusEmails();
  return { success: true };
}

function checkLowBalanceAlertsNow_() {
  requireManager_();
  sendLowDepositAlerts();
  return { success: true };
}

function sendMonthEndSummaryNow_() {
  requireManager_();
  sendMonthEndSummaryEmails_(getCurrentMonthLabel_());
  return { success: true };
}

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Meal Management System')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getDashboardData(token) {
  try {
    __authToken_ = token;
    resetCache_();
    var user = getCurrentUserInfo_();

    var data = {
      user: user,
      currentMonth: getCurrentMonthLabel_(),
      overallSummary: getOverallSummary_()
    };

    if (user.role === 'manager') {
      data.members = getActiveMembers_().map(function (m) { return m.Name; });
      data.allMembers = getAllMembers_().map(function (m) {
        return { name: m.Name, email: m.Email, role: m.Role, status: m.Status };
      });
      data.memberSummaries = getAllMemberSummaries_();
      data.currentAssignment = getCurrentAssignment_();
      data.archivedMonths = getArchivedMonthList_();
      data.recentMeals = getRecentMealEntries_();
      data.recentBazar = getRecentBazarEntries_();
      data.recentDeposits = getRecentDepositEntries_();
      data.mySummary = getMemberSummary_(user.name);
      data.myMealHistory = getMemberMealHistory_(user.name);
      data.myDepositHistory = getMemberDepositHistory_(user.name);
      data.myBazarHistory = getMemberBazarHistory_(user.name);
    } else if (user.role === 'member') {
      data.mySummary = getMemberSummary_(user.name);
      data.myMealHistory = getMemberMealHistory_(user.name);
      data.myDepositHistory = getMemberDepositHistory_(user.name);
      data.myBazarHistory = getMemberBazarHistory_(user.name);
      data.archivedMonths = getArchivedMonthList_();
    }

    return JSON.parse(JSON.stringify(data));
  } catch (err) {
    return { error: (err && err.message) ? err.message : String(err) };
  }
}

function getMyArchivedMonth(token, monthName, onlyMine) {
  __authToken_ = token;
  var user = getCurrentUserInfo_();
  var monthData = getArchivedMonthData_(monthName);
  if (user.role === 'manager' && !onlyMine) return monthData;
  return monthData.filter(function (row) { return row.name === user.name; });
}

function getClientActions_() {
  return {
    addMealEntry: addMealEntry_,
    addMealEntriesBatch: addMealEntriesBatch_,
    updateMealEntry: updateMealEntry_,
    deleteMealEntry: deleteMealEntry_,
    updateMealEntryByKey: updateMealEntryByKey_,
    deleteMealEntryByKey: deleteMealEntryByKey_,
    addBazarEntry: addBazarEntry_,
    updateBazarEntry: updateBazarEntry_,
    deleteBazarEntry: deleteBazarEntry_,
    assignNextBazar: assignNextBazar_,
    addDeposit: addDeposit_,
    updateDepositEntry: updateDepositEntry_,
    deleteDepositEntry: deleteDepositEntry_,
    addMember: addMember_,
    removeMember: removeMember_,
    updateMember: updateMember_,
    deleteMember: deleteMember_,
    clearMonth: clearMonth_,
    sendWeeklyStatusEmailsNow: sendWeeklyStatusEmailsNow_,
    checkLowBalanceAlertsNow: checkLowBalanceAlertsNow_,
    sendMonthEndSummaryNow: sendMonthEndSummaryNow_
  };
}

function callServer(token, fnName, args) {
  try {
    __authToken_ = token;
    var actions = getClientActions_();
    if (!Object.prototype.hasOwnProperty.call(actions, fnName)) {
      throw new Error('Unknown action: ' + fnName);
    }
    resetCache_();
    var result = actions[fnName].apply(null, args || []);
    return { ok: true, result: (result === undefined ? null : result) };
  } catch (err) {
    console.error(fnName + ' failed: ' + ((err && err.stack) ? err.stack : err));
    return { ok: false, error: (err && err.message) ? err.message : String(err) };
  }
}