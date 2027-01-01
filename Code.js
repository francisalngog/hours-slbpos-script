/**
 * Creates custom menu in Google Sheets UI upon opening the spreadsheet.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Consolidator')
    .addItem('Consolidate Schedules', 'showDialog')
    .addToUi();
}

/**
 * Displays modal dialog for date range consolidation inside Google Sheets.
 */
function showDialog() {
  var html = HtmlService.createHtmlOutputFromFile('Index')
      .setWidth(400)
      .setHeight(320);
  SpreadsheetApp.getUi().showModalDialog(html, 'Select Dates to Consolidate');
}

/**
 * Serves the web app HTML interface for WFM Command Center.
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('WebApp')
      .setTitle('WFM Command Center')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

/**
 * Connects to external User sheet or falls back to local spreadsheet.
 */
function getUserSheet() {
  var externalSheetId = '1tJ1GQEvU8ins0O8-NwKTqQc19Wy6Ox29lMEN4ti3kvo';
  try {
    var extSs = SpreadsheetApp.openById(externalSheetId);
    var sheet = extSs.getSheetByName('User') || extSs.getSheetByName('Users');
    if (sheet) return sheet;
  } catch (err) {
    Logger.log("External sheet access info: " + err.message);
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName('User') || ss.getSheetByName('Users');
}

/**
 * Primary Super User Email Constant
 */
var SUPER_USER_EMAIL = "alngog.francisjoy@slbpos.com";

/**
 * Authenticates user login against the User sheet tab.
 */
function authenticateUser(username, password) {
  var userSheet = getUserSheet();
  if (!userSheet) return { success: false, message: "User tab missing in database." };
  
  if (!username || !password) return { success: false, message: "Username and password required." };
  
  var cleanInputUser = username.toString().trim().toLowerCase();
  var cleanInputPass = password.toString().trim();
  
  if (cleanInputUser === SUPER_USER_EMAIL.toLowerCase() && cleanInputPass === "Alngog753951.") {
    return { success: true, role: "Admin", username: SUPER_USER_EMAIL, isSuperUser: true };
  }

  var data = userSheet.getDataRange().getDisplayValues();
  for (var i = 1; i < data.length; i++) {
    var u = data[i][0] ? data[i][0].toString().trim().toLowerCase() : "";
    var p = data[i][1] ? data[i][1].toString().trim() : "";
    var r = data[i][2] ? data[i][2].toString().trim() : "User";
    
    if (u === cleanInputUser && p === cleanInputPass) {
      var isSuper = (cleanInputUser === SUPER_USER_EMAIL.toLowerCase());
      return { success: true, role: isSuper ? "Admin" : r, username: data[i][0].toString().trim(), isSuperUser: isSuper };
    }
  }
  return { success: false, message: "Invalid username or password." };
}

function changeUserPassword(username, oldPassword, newPassword) {
  var userSheet = getUserSheet();
  if (!userSheet) return { success: false, message: "User database tab missing." };
  if (!username || !oldPassword || !newPassword) return { success: false, message: "All fields are required." };

  var cleanUser = username.toString().trim().toLowerCase();
  var data = userSheet.getDataRange().getDisplayValues();

  for (var i = 1; i < data.length; i++) {
    var u = data[i][0] ? data[i][0].toString().trim().toLowerCase() : "";
    var p = data[i][1] ? data[i][1].toString().trim() : "";

    if (u === cleanUser) {
      if (p !== oldPassword.toString().trim()) {
        return { success: false, message: "Current password does not match." };
      }
      userSheet.getRange(i + 1, 2).setValue(newPassword.toString().trim());
      return { success: true, message: "Password updated successfully!" };
    }
  }
  return { success: false, message: "User account not found." };
}

function addNewUser(newUsername, newPassword, newRole) {
  var userSheet = getUserSheet();
  if (!userSheet) return { success: false, message: "User database tab missing." };

  if (!newUsername || !newPassword || !newRole) {
    return { success: false, message: "All fields are required." };
  }

  var cleanUser = newUsername.toString().trim().toLowerCase();
  var cleanPass = newPassword.toString().trim();
  var cleanRole = newRole.toString().trim();

  if (!cleanUser.endsWith("@slbpos.com")) {
    return { success: false, message: "Username must end strictly with '@slbpos.com'." };
  }

  var data = userSheet.getDataRange().getDisplayValues();
  for (var i = 1; i < data.length; i++) {
    var existingUser = data[i][0] ? data[i][0].toString().trim().toLowerCase() : "";
    if (existingUser === cleanUser) {
      return { success: false, message: "User '" + cleanUser + "' already exists!" };
    }
  }

  userSheet.appendRow([cleanUser, cleanPass, cleanRole]);
  return { success: true, message: "User '" + cleanUser + "' added successfully!" };
}

function resetUserPassword(targetUsername, newPassword) {
  var userSheet = getUserSheet();
  if (!userSheet) return { success: false, message: "User database tab missing." };

  if (!targetUsername || !newPassword) {
    return { success: false, message: "Target username and new password are required." };
  }

  var cleanTarget = targetUsername.toString().trim().toLowerCase();
  var cleanPass = newPassword.toString().trim();
  var data = userSheet.getDataRange().getDisplayValues();

  for (var i = 1; i < data.length; i++) {
    var u = data[i][0] ? data[i][0].toString().trim().toLowerCase() : "";
    if (u === cleanTarget) {
      userSheet.getRange(i + 1, 2).setValue(cleanPass);
      return { success: true, message: "Password for '" + cleanTarget + "' reset successfully!" };
    }
  }
  return { success: false, message: "User account not found." };
}

function getUsersList() {
  var userSheet = getUserSheet();
  if (!userSheet) return { success: false, users: [] };

  var data = userSheet.getDataRange().getDisplayValues();
  var users = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] && data[i][0].toString().trim().length > 0) {
      users.push({
        username: data[i][0].toString().trim(),
        role: data[i][2] ? data[i][2].toString().trim() : "User"
      });
    }
  }
  return { success: true, users: users };
}

function verifyAdminLogin(username, password) {
  if (!username || !password) return { success: false, message: "Credentials required." };
  var cleanU = username.toString().trim().toLowerCase();
  if ((cleanU === "alngogfrancis@slbpos.com" || cleanU === SUPER_USER_EMAIL.toLowerCase()) && password.toString().trim() === "Alngog753951.") {
    return { success: true };
  }
  return { success: false, message: "Invalid Admin Credentials." };
}

function normalizeName(rawName) {
  if (!rawName) return "";
  var clean = rawName.toString().replace(/"/g, "").trim().toLowerCase();
  if (clean.indexOf(",") !== -1) {
    var parts = clean.split(",");
    return parts[1].trim() + " " + parts[0].trim();
  }
  return clean;
}

function parseDateToMs(dateStr) {
  if (!dateStr) return 0;
  var s = dateStr.toString().trim();
  var parts = [];
  if (s.indexOf('/') !== -1) {
    parts = s.split('/');
    if (parts.length === 3) {
      var y = parseInt(parts[2], 10);
      if (y < 100) y += 2000;
      return new Date(y, parseInt(parts[0], 10) - 1, parseInt(parts[1], 10)).setHours(0,0,0,0);
    }
  } else if (s.indexOf('-') !== -1) {
    parts = s.split('-');
    if (parts.length === 3) {
      var y = parseInt(parts[0], 10);
      if (y < 100) y += 2000;
      return new Date(y, parseInt(parts[1], 10) - 1, parseInt(parts[2], 10)).setHours(0,0,0,0);
    }
  }
  var d = new Date(s);
  if (isNaN(d.getTime())) return 0;
  if (d.getFullYear() < 100) d.setFullYear(d.getFullYear() + 2000);
  return d.setHours(0,0,0,0);
}

function parseDateTimeStr(dateStr, timeStr) {
  if (!dateStr || !timeStr) return null;
  var dMs = parseDateToMs(dateStr);
  if (!dMs) return null;
  var d = new Date(dMs);
  
  var match = timeStr.toString().match(/(\d+):(\d+)(?::\d+)?\s*(AM|PM)?/i);
  if (!match) return null;
  
  var hours = parseInt(match[1], 10);
  var mins = parseInt(match[2], 10);
  var ampm = match[3] ? match[3].toUpperCase() : "";
  
  if (ampm === "PM" && hours < 12) hours += 12;
  if (ampm === "AM" && hours === 12) hours = 0;
  
  return new Date(d.getFullYear(), d.getMonth(), d.getDate(), hours, mins, 0).getTime();
}

function parseFormattedTimeToMs(formattedStr) {
  if (!formattedStr || formattedStr === '-' || formattedStr === '0:00') return 0;
  var parts = formattedStr.toString().replace('+', '').split(':');
  if (parts.length < 2) return 0;
  var h = parseInt(parts[0], 10) || 0;
  var m = parseInt(parts[1], 10) || 0;
  var sign = formattedStr.indexOf('-') !== -1 ? -1 : 1;
  return (Math.abs(h) * 3600000 + m * 60000) * sign;
}

function formatMs(ms) {
  if (ms <= 0) return "0:00";
  var totalMins = Math.round(ms / 60000); 
  var h = Math.floor(totalMins / 60);
  var m = totalMins % 60;
  return h + ":" + (m < 10 ? "0" + m : m);
}

function sortEventsByState(rawEvents, inSymbol, outSymbol) {
  if (!rawEvents || rawEvents.length === 0) return [];
  var list = rawEvents.slice();
  list.sort(function(a, b) { return (a.t !== undefined ? a.t : a.timeMs) - (b.t !== undefined ? b.t : b.timeMs); });

  var timeGroups = [], currentGroup = [], currentT = null;
  for (var i = 0; i < list.length; i++) {
    var ev = list[i];
    var evT = ev.t !== undefined ? ev.t : ev.timeMs;
    if (currentT === null || evT === currentT) { currentGroup.push(ev); currentT = evT; } 
    else { timeGroups.push(currentGroup); currentGroup = [ev]; currentT = evT; }
  }
  if (currentGroup.length > 0) timeGroups.push(currentGroup);

  var sortedEvents = [];
  var isLoggedIn = false;

  for (var g = 0; g < timeGroups.length; g++) {
    var group = timeGroups[g];
    if (group.length === 1) {
      sortedEvents.push(group[0]);
      if (group[0].type === inSymbol) isLoggedIn = true;
      if (group[0].type === outSymbol) isLoggedIn = false;
    } else {
      var ins = [], outs = [];
      for (var k = 0; k < group.length; k++) {
        if (group[k].type === inSymbol) ins.push(group[k]); else outs.push(group[k]);
      }
      if (isLoggedIn) {
        outs.forEach(function(e) { sortedEvents.push(e); });
        if (outs.length > 0) isLoggedIn = false;
        ins.forEach(function(e) { sortedEvents.push(e); });
        if (ins.length > 0) isLoggedIn = true;
      } else {
        ins.forEach(function(e) { sortedEvents.push(e); });
        if (ins.length > 0) isLoggedIn = true;
        outs.forEach(function(e) { sortedEvents.push(e); });
        if (outs.length > 0) isLoggedIn = false;
      }
    }
  }
  return sortedEvents;
}

// ---------------------------------------------------------------------------
// SCHEDULE SOURCE - single "Master Upload (Baseline)" tab
// ---------------------------------------------------------------------------
// Week Start is the date key. Each day column is Week Start + its position, so
// Monday is Week Start and Sunday is Week Start + 6. Week End is only used to
// sanity-check the row and Scheduled Hours is not read at all.
var MASTER_SCHEDULE_SHEET_NAME = 'Master Upload (Baseline)';
// Master schedule workbook. The tab is found by name, so the gid in the URL
// (1001) does not need to be tracked here - renaming the tab is what breaks it.
var MASTER_SCHEDULE_SPREADSHEET_ID = '1Q4XCRhRZ1_xTCFO6f9ry97dmzDZeQ4qx9rKsRJL1yAE';
var MASTER_DAY_HEADERS = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];

var FIVE_HOURS_MS = 18000000;
var TWELVE_HOURS_MS = 43200000;
var ONE_HOUR_MS = 3600000;

// ---------------------------------------------------------------------------
// UNIFIED ACTIVITY SOURCE - "Hours by activity type" ("Raw Data" tab)
// ---------------------------------------------------------------------------
// Col M (index 12) = Initials (used directly as agent ID)
// Cols N:O (indexes 13-14) = Activity type -> Normalized tagging map
var ACTIVITY_SOURCE_SPREADSHEET_ID = '1BdfzajJrqnXERasMwtf-xqgJiRm1iwHcsuAgAQPhUAY';
var ACTIVITY_SOURCE_SHEET_NAME = 'Raw Data';
var ACTIVITY_FALLBACK_TAG_MAP = {
  'Break 30 Minute': 'Lunch',
  'Break Away From Desk': 'Break',
  'Coordinator Start': 'Login',
  'Coordinator Stop': 'Logout',
  'Training Coaching': 'Coaching',
  'Training In Class': 'Training In Class',
  'Training In Seat': 'Training In Seat',
  'Training Mentoring': 'Training Mentoring',
  'Training Program': 'Training Program',
  'Training Client Coaching': 'Training Client Coaching',
  'System/Equipment Internal Issue': 'System/Equipment Internal Issue'
};
var OTHER_ACTIVITY_TAGS = [
  'Coaching',
  'Training In Class',
  'Training In Seat',
  'Training Mentoring',
  'Training Program',
  'Training Client Coaching',
  'System/Equipment Internal Issue'
];

function loadUnifiedActivityData_(filterAgentId) {
  var result = {
    agentEvents: {},
    breakLunchMap: {},
    otherActivitiesMap: {},
    rawEventsById: {}
  };
  var targetId = filterAgentId ? String(filterAgentId).trim().toUpperCase() : null;
  var actSs = SpreadsheetApp.openById(ACTIVITY_SOURCE_SPREADSHEET_ID);
  var rawSheet = actSs.getSheetByName(ACTIVITY_SOURCE_SHEET_NAME);
  if (!rawSheet) {
    throw new Error('Sheet "' + ACTIVITY_SOURCE_SHEET_NAME + '" not found in Hours by activity type workbook.');
  }
  var data = rawSheet.getDataRange().getDisplayValues();
  if (data.length <= 1) return result;

  // Build normalized tag map dynamically from cols N:O with fallback
  var tagMap = {};
  for (var tk in ACTIVITY_FALLBACK_TAG_MAP) tagMap[tk] = ACTIVITY_FALLBACK_TAG_MAP[tk];
  for (var m = 1; m < data.length; m++) {
    var rawTypeKey = data[m].length > 13 ? String(data[m][13] || '').trim() : '';
    var normVal = data[m].length > 14 ? String(data[m][14] || '').trim() : '';
    if (rawTypeKey && normVal && rawTypeKey !== 'Activity type') {
      tagMap[rawTypeKey] = normVal;
    }
  }

  var tz = Session.getScriptTimeZone();
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var actType = String(row[0] || '').trim();
    var id = row.length > 12 ? String(row[12] || '').trim().toUpperCase() : '';
    if (!actType || !id) continue;
    if (targetId && id !== targetId) continue;

    var normTag = tagMap[actType] || actType;
    var startDateStr = String(row[1] || '').trim();
    var startTimeStr = String(row[5] || '').trim();
    var endTimeStr = String(row[6] || '').trim();
    var endDateStr = String(row[7] || '').trim() || startDateStr;
    var durHours = parseFloat(row[11]) || 0;
    var durMs = Math.round(durHours * 3600000);
    var startMs = parseDateTimeStr(startDateStr, startTimeStr);
    var endMs = parseDateTimeStr(endDateStr, endTimeStr);

    if (normTag === 'Login') {
      if (startMs) {
        if (!result.agentEvents[id]) result.agentEvents[id] = { logins: [], logouts: [] };
        result.agentEvents[id].logins.push(startMs);
      }
    } else if (normTag === 'Logout') {
      var outMs = startMs || endMs;
      if (outMs) {
        if (!result.agentEvents[id]) result.agentEvents[id] = { logins: [], logouts: [] };
        result.agentEvents[id].logouts.push(outMs);
      }
    } else if (normTag === 'Lunch' || normTag === 'Break') {
      var blDateMs = parseDateToMs(startDateStr);
      if (blDateMs) {
        var blKey = Utilities.formatDate(new Date(blDateMs), tz, 'M/d/yyyy') + '_' + id;
        if (!result.breakLunchMap[blKey]) result.breakLunchMap[blKey] = { lunchMs: 0, breakMs: 0 };
        if (normTag === 'Lunch') result.breakLunchMap[blKey].lunchMs += durMs;
        if (normTag === 'Break') result.breakLunchMap[blKey].breakMs += durMs;
      }
    } else if (OTHER_ACTIVITY_TAGS.indexOf(normTag) !== -1) {
      var oDateMs = parseDateToMs(startDateStr);
      if (oDateMs) {
        var oKey = Utilities.formatDate(new Date(oDateMs), tz, 'M/d/yyyy') + '_' + id;
        if (!result.otherActivitiesMap[oKey]) {
          result.otherActivitiesMap[oKey] = {
            'Coaching': 0,
            'Training In Class': 0,
            'Training In Seat': 0,
            'Training Mentoring': 0,
            'Training Program': 0,
            'Training Client Coaching': 0,
            'System/Equipment Internal Issue': 0,
            totalOtherMs: 0
          };
        }
        result.otherActivitiesMap[oKey][normTag] += durMs;
        result.otherActivitiesMap[oKey].totalOtherMs += durMs;
      }
    }

    if (targetId && startMs) {
      if (!result.rawEventsById[id]) result.rawEventsById[id] = [];
      result.rawEventsById[id].push({
        tag: normTag,
        startMs: startMs,
        endMs: endMs,
        durMs: durMs,
        startTimeStr: startTimeStr,
        endTimeStr: endTimeStr
      });
    }
  }

  for (var key in result.agentEvents) {
    result.agentEvents[key].logins.sort(function(a, b) { return a - b; });
    result.agentEvents[key].logouts.sort(function(a, b) { return a - b; });
  }
  return result;
}

// Tolerant COX OB detection: "COX OB", "COX-OB", "COXOB" and "cox ob" all match.
// "COX BIL" does not, so billing agents stay on the standard schedule cap.
function isCoxObLob_(lob) {
  var key = (lob || '').toString().toUpperCase().replace(/[^A-Z0-9]/g, '');
  return key.indexOf('COXOB') !== -1;
}

// Per-day payable cap = scheduled duration minus that day's lunch allowance.
// 5 hours or less is a part-time day: no lunch is plotted, so no allowance.
// Anything over 12 hours is treated as a 12-hour schedule.
// Returns null when the day has no parseable shift (OFF or unscheduled).
function getDayCapMs_(dateStr, schedStr) {
  if (!schedStr) return null;
  var sched = schedStr.toString().trim();
  if (!sched || sched.toUpperCase() === 'OFF') return null;
  var parts = sched.split(/\s*-\s*|\s+to\s+/i);
  var startMs = parseDateTimeStr(dateStr, parts[0] ? parts[0].trim() : "");
  var endMs = parseDateTimeStr(dateStr, parts[1] ? parts[1].trim() : "");
  if (!startMs) return null;
  if (!endMs) endMs = startMs + (9 * ONE_HOUR_MS);
  if (endMs <= startMs) endMs += (24 * ONE_HOUR_MS);
  var durationMs = Math.min(endMs - startMs, TWELVE_HOURS_MS);
  var lunchAllowanceMs = (durationMs <= FIVE_HOURS_MS) ? 0 : ONE_HOUR_MS;
  return Math.max(0, durationMs - lunchAllowanceMs);
}

function addDaysToMs_(ms, days) {
  var d = new Date(ms);
  return new Date(d.getFullYear(), d.getMonth(), d.getDate() + days).getTime();
}

function getMasterScheduleSheet_() {
  var ss = MASTER_SCHEDULE_SPREADSHEET_ID
    ? SpreadsheetApp.openById(MASTER_SCHEDULE_SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(MASTER_SCHEDULE_SHEET_NAME);
  if (!sheet) {
    throw new Error("Schedule source tab '" + MASTER_SCHEDULE_SHEET_NAME + "' was not found.");
  }
  return sheet;
}

// The master tab carries banner rows above its header and three of its headers
// are blank, so the header is located by content and never by row number.
function findScheduleHeaderRow_(data) {
  for (var i = 0; i < data.length; i++) {
    var cells = data[i].map(function(c) { return (c || '').toString().trim().toLowerCase(); });
    if (cells.indexOf('agent name') !== -1 && cells.indexOf('monday') !== -1) return i;
  }
  return -1;
}

function dateMsFromCell_(rawValue, displayValue) {
  if (rawValue instanceof Date) {
    return new Date(rawValue.getFullYear(), rawValue.getMonth(), rawValue.getDate()).getTime();
  }
  return parseDateToMs(displayValue);
}

// Flattens the master tab into one entry per agent per scheduled day.
function buildScheduleEntries_() {
  var sheet = getMasterScheduleSheet_();
  var data = sheet.getDataRange().getDisplayValues();
  var headerIndex = findScheduleHeaderRow_(data);
  if (headerIndex < 0) {
    throw new Error("'" + MASTER_SCHEDULE_SHEET_NAME + "': header row not found. It must contain 'Agent Name' and 'Monday'.");
  }

  var header = data[headerIndex].map(function(c) { return (c || '').toString().trim(); });
  function columnOf(name, fallback) {
    for (var i = 0; i < header.length; i++) {
      if (header[i].toLowerCase() === name.toLowerCase()) return i;
    }
    return fallback;
  }

  var cWeekStart = columnOf('Week Start', 0);
  var cId = columnOf('ID', 2);
  var cOm = columnOf('Operation Manager', 3);
  var cSup = columnOf('SUPERVISOR', 4);
  var cName = columnOf('Agent Name', 5);
  var cLob = columnOf('LOB', 13);
  var dayColumns = MASTER_DAY_HEADERS.map(function(day, index) {
    return columnOf(day, 6 + index);
  });

  var firstDataRow = headerIndex + 2;
  var rowCount = data.length - (headerIndex + 1);
  var weekStartRaw = rowCount > 0
    ? sheet.getRange(firstDataRow, cWeekStart + 1, rowCount, 1).getValues()
    : [];

  var entries = [];
  for (var r = headerIndex + 1; r < data.length; r++) {
    var row = data[r];
    var agentId = (row[cId] || '').toString().trim();
    var rawWeekStart = weekStartRaw[r - headerIndex - 1] ? weekStartRaw[r - headerIndex - 1][0] : null;
    var weekStartMs = dateMsFromCell_(rawWeekStart, row[cWeekStart]);
    if (!agentId || !weekStartMs) continue;

    for (var d = 0; d < 7; d++) {
      var schedHour = (row[dayColumns[d]] || '').toString().trim();
      if (schedHour === '') continue;

      var dayMs = addDaysToMs_(weekStartMs, d);
      entries.push({
        dateMs: dayMs,
        dateStr: Utilities.formatDate(new Date(dayMs), Session.getScriptTimeZone(), "M/d/yyyy"),
        agentId: agentId,
        om: (row[cOm] || '').toString().trim(),
        sup: (row[cSup] || '').toString().trim(),
        agent: (row[cName] || '').toString().trim(),
        lob: (row[cLob] || '').toString().trim(),
        schedHour: schedHour,
        source: MASTER_SCHEDULE_SHEET_NAME
      });
    }
  }
  return entries;
}

/**
 * AUTOMATED CONSOLIDATOR RISK ENGINE & MAIN DATA PROCESSOR
 */
function consolidateData(startDateStr, endDateStr) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  var targetSheetName = 'Consolidated File';
  var targetSheet = ss.getSheetByName(targetSheetName);
  if (!targetSheet) targetSheet = ss.insertSheet(targetSheetName);
  targetSheet.clear();

  var anomalySheetName = 'System Adjusted Hours';
  var anomalySheet = ss.getSheetByName(anomalySheetName);
  var approvalsMap = {};
  
  if (!anomalySheet) {
    anomalySheet = ss.insertSheet(anomalySheetName);
    var aHeaders = ['Date', 'ID', 'Agent Name', 'LOB', 'Scheduled Hour', 'System Adjustment', 'Approval Status', 'Remarks', 'Payout Status', 'Paid Batch ID'];
    anomalySheet.getRange(1, 1, 1, aHeaders.length).setValues([aHeaders]).setFontWeight("bold");
  } else {
    var aData = anomalySheet.getDataRange().getDisplayValues();
    for (var a = 1; a < aData.length; a++) {
      var dKey = aData[a][0] + "_" + aData[a][1];
      approvalsMap[dKey] = { adj: aData[a][5], status: aData[a][6], remarks: aData[a][7] };
    }
  }

  // --- RISK BANNERS SHEET PREPARATION & PERSISTENCE ---
  var riskSheetName = 'Risk Banners';
  var riskSheet = ss.getSheetByName(riskSheetName);
  var existingRiskMap = {};
  if (!riskSheet) {
    riskSheet = ss.insertSheet(riskSheetName);
    var rHeaders = ['Date', 'ID', 'Agent Name', 'LOB', 'Scheduled Hour', 'Risk Banner Tag', 'Severity', 'Description', 'Status', 'Resolution Remarks', 'Resolved By', 'Resolved Timestamp', 'Risk Key'];
    riskSheet.getRange(1, 1, 1, rHeaders.length).setValues([rHeaders]).setFontWeight("bold");
  } else {
    var rData = riskSheet.getDataRange().getDisplayValues();
    for (var r = 1; r < rData.length; r++) {
      var rKey = rData[r][12]; 
      if (rKey) {
        existingRiskMap[rKey] = {
          status: rData[r][8] || "Unresolved",
          remarks: rData[r][9] || "",
          resolvedBy: rData[r][10] || "",
          timestamp: rData[r][11] || ""
        };
      }
    }
  }
  var newRiskRows = [];

  var disputeSheetName = 'Dispute';
  var disputeSheet = ss.getSheetByName(disputeSheetName);
  var disputeMap = {};
  if (!disputeSheet) {
    disputeSheet = ss.insertSheet(disputeSheetName);
    var dispHeaders = [
      'Date', 'ID', 'Agent Name', 'LOB', 'Scheduled Hour', 'Type of Lost Time', 
      'Dispute Duration', 'Reason for the Dispute', 'Manager Approval', 'WFM Approval', 
      'Final Status', 'Proof', 'Agent Remarks', 'Dispute Key', 'Payout Status', 
      'Paid Batch ID', 'L1 Approver', 'L1 Remarks', 'L1 Timestamp', 'L2 Approver', 
      'L2 Remarks', 'L2 Timestamp'
    ];
    disputeSheet.getRange(1, 1, 1, dispHeaders.length).setValues([dispHeaders]).setFontWeight("bold");
  } else {
    var dispData = disputeSheet.getDataRange().getDisplayValues();
    for (var d = 1; d < dispData.length; d++) {
      var dKey = dispData[d][0] + "_" + dispData[d][1];
      if (!disputeMap[dKey]) disputeMap[dKey] = { totalMs: 0, status: "Pending", items: [] };
      var fStat = dispData[d][10] || "Pending";
      var reasonStr = dispData[d][7] || "";
      var durMs = (reasonStr === 'Incorrect Schedule') ? 0 : parseFormattedTimeToMs(dispData[d][6]);
      
      disputeMap[dKey].items.push({ gapType: dispData[d][5], durationMs: durMs, finalStatus: fStat, reason: reasonStr });

      if (fStat === 'Approved') {
        disputeMap[dKey].totalMs += durMs;
        disputeMap[dKey].status = 'Approved';
      } else if (fStat === 'Disapproved' && disputeMap[dKey].status !== 'Approved') {
        disputeMap[dKey].status = 'Disapproved';
      } else if (fStat === 'Pending Manager' || fStat === 'Pending WFM') {
        if (disputeMap[dKey].status !== 'Approved') disputeMap[dKey].status = fStat;
      }
    }
  }

  var autoAdjSheetName = 'Auto Adjusted Hours';
  var autoAdjSheet = ss.getSheetByName(autoAdjSheetName);
  var autoAdjMap = {};
  if (!autoAdjSheet) {
    autoAdjSheet = ss.insertSheet(autoAdjSheetName);
    var autoHeaders = ['Date', 'ID', 'Agent Name', 'LOB', 'Scheduled Hour', 'Inshift Auto Adj', 'System Auto Adj', 'Auto-Adjusted Count', 'Timestamp'];
    autoAdjSheet.getRange(1, 1, 1, autoHeaders.length).setValues([autoHeaders]).setFontWeight("bold");
  } else {
    var autoData = autoAdjSheet.getDataRange().getDisplayValues();
    for (var au = 1; au < autoData.length; au++) {
      var auKey = autoData[au][0] + "_" + autoData[au][1];
      autoAdjMap[auKey] = {
        inshiftAutoMs: parseFormattedTimeToMs(autoData[au][5]),
        sysAutoMs: parseFormattedTimeToMs(autoData[au][6]),
        autoCount: parseInt(autoData[au][7], 10) || 0
      };
    }
  }

  var headers = [
    'Date', 'ID', 'Operation Manager', 'SUPERVISOR', 'Agent Name', 'LOB', 
    'Scheduled Hour', 'Source Tab', 'Login Time', 'Logout Time', 'Late', 
    'Undertime', 'Lost Hours', 'Inshift Lost hours', 'Status', 'Productive Hours',
    'System Adjustment', 'Approval Status', 'Disputed Hours', 'Dispute Status',
    'Inshift Auto Adj', 'System Auto Adj', 'Total Punch Count', 'Auto-Adjusted Count',
    'Pending System Lost', 'Total Lunch', 'Total Break', 'Over Lunch Lost', 'Over Break Lost',
    'Coaching', 'Training In Class', 'Training In Seat', 'Training Mentoring', 'Training Program', 'Training Client Coaching', 'System/Equipment Internal Issue', 'Total Other Activity'
  ];
  targetSheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
  
  var filterStartDate = parseDateToMs(startDateStr);
  var filterEndDate = parseDateToMs(endDateStr) + 86399999;
  
  var unifiedActivity = loadUnifiedActivityData_(null);
  var agentEvents = unifiedActivity.agentEvents;
  var breakLunchMap = unifiedActivity.breakLunchMap;
  var otherActivitiesMap = unifiedActivity.otherActivitiesMap;

  var finalData = [];
  var ONE_HOUR_LUNCH_MS = 3600000;
  var TWENTY_MINS_BREAK_MS = 1200000;

  // Schedule comes from the single master tab, flattened to one entry per agent per day.
  var scheduleEntries = buildScheduleEntries_();

  for (var i = 0; i < scheduleEntries.length; i++) {
      var entry = scheduleEntries[i];
      var dateHeaderTime = entry.dateMs;

      if (dateHeaderTime >= filterStartDate && dateHeaderTime <= filterEndDate) {
            var schedHour = entry.schedHour;
            var agentId = entry.agentId;
            var om = entry.om;
            var sup = entry.sup;
            var agent = entry.agent;
            var lob = entry.lob;
            var sheetName = entry.source;
            var isCoxOb = isCoxObLob_(lob);
            if (schedHour !== "") {
              var isOff = (schedHour.toUpperCase() === "OFF");
              var formattedDate = Utilities.formatDate(new Date(dateHeaderTime), Session.getScriptTimeZone(), "M/d/yyyy");
              var dateAgentKey = formattedDate + "_" + agentId;
              
              var outLogin = "", outLogout = "", outLate = "", outUnder = "";
              var outLost = "", outInshift = "", outStatus = "", outProductive = "";
              var outSysAdj = "0:00", outApproval = "-";
              var outDispAdj = "0:00", outDispStatus = "-";
              var outInshiftAutoStr = "0:00", outSysAutoStr = "0:00";
              var outPendingSysLostStr = "0:00";
              var totalPunchCount = 0, autoAdjustedCount = 0;
              
              var blRec = breakLunchMap[dateAgentKey] || { lunchMs: 0, breakMs: 0 };
              var loggedLunchMs = blRec.lunchMs;
              var loggedBreakMs = blRec.breakMs;

              var outTotalLunchStr = "0:00";
              var outTotalBreakStr = "0:00";
              var outOverLunchLostStr = "0:00";
              var outOverBreakLostStr = "0:00";
              var overLunchLostMs = 0;
              var overBreakLostMs = 0;

              var myEvents = agentEvents[agentId] || { logins: [], logouts: [] };
              var windowStart = dateHeaderTime - (4 * 3600000); 
              var windowEnd = dateHeaderTime + (28 * 3600000); 
              var rawLogins = myEvents.logins.filter(function(t) { return t >= windowStart && t <= windowEnd; });

              var dispRec = disputeMap[dateAgentKey];

              // --- RISK ENGINE EVALUATION HELPER ---
              function registerRiskBanner(tag, severity, description) {
                // SELF-HEALING / SMART SUPPRESSION:
                if (dispRec && dispRec.status === 'Approved') {
                  if (tag === "Unscheduled Shift Activity" || tag === "Shift Offset Variance") {
                    var hasSchedDisp = dispRec.items.some(function(it) { return it.reason === 'Incorrect Schedule' && it.finalStatus === 'Approved'; });
                    if (hasSchedDisp) return; 
                  }
                }
                var riskKey = dateAgentKey + "_" + tag.replace(/\s+/g, '_');
                var prev = existingRiskMap[riskKey] || { status: "Unresolved", remarks: "", resolvedBy: "", timestamp: "" };
                newRiskRows.push([
                  formattedDate, agentId, agent, lob, schedHour,
                  tag, severity, description,
                  prev.status, prev.remarks, prev.resolvedBy, prev.timestamp, riskKey
                ]);
              }

              if (isOff) {
                outStatus = "OFF";
                if (rawLogins.length > 0) {
                  registerRiskBanner("Unscheduled Shift Activity", "High", "Agent logged in on scheduled OFF day (" + rawLogins.length + " logins captured).");
                  
                  var firstActualLogin = rawLogins[0];
                  var rawLogouts = myEvents.logouts.filter(function(t) { return t >= firstActualLogin && t <= windowEnd; });
                  outLogin = Utilities.formatDate(new Date(firstActualLogin), Session.getScriptTimeZone(), "h:mm a");
                  if (rawLogouts.length > 0) outLogout = Utilities.formatDate(new Date(rawLogouts[rawLogouts.length - 1]), Session.getScriptTimeZone(), "h:mm a");
                }
              } else {
                var shiftStartStr = schedHour; var shiftEndStr = "";
                var splitStr = schedHour.split(/\s*-\s*|\s+to\s+/i);
                if (splitStr.length > 1) { shiftStartStr = splitStr[0].trim(); shiftEndStr = splitStr[1].trim(); }
                
                var shiftStartTime = parseDateTimeStr(entry.dateStr, shiftStartStr);
                var shiftEndTime = parseDateTimeStr(entry.dateStr, shiftEndStr);
                
                if (shiftStartTime) {
                  if (!shiftEndTime) shiftEndTime = shiftStartTime + (9 * 3600000);
                  if (shiftEndTime <= shiftStartTime) shiftEndTime += (24 * 3600000); 
                  var grossShiftMs = shiftEndTime - shiftStartTime;
                  var schedDurationMs = Math.min(grossShiftMs, TWELVE_HOURS_MS);
                  var isPartTimeDay = (schedDurationMs <= FIVE_HOURS_MS);
                  
                  windowStart = shiftStartTime - (4 * 3600000); 
                  windowEnd = shiftStartTime + (15 * 3600000); 
                  
                  rawLogins = myEvents.logins.filter(function(t) { return t >= windowStart && t <= windowEnd; });
                  
                  if (rawLogins.length === 0) {
                    outStatus = "Absent";
                    var netAbsentMs = grossShiftMs;
                    outLost = formatMs(netAbsentMs); 
                  } else {
                    var firstActualLogin = rawLogins[0];
                    var rawLogouts = myEvents.logouts.filter(function(t) { return t >= firstActualLogin && t <= windowEnd; });
                    var actualLogoutTime = rawLogouts.length > 0 ? rawLogouts[rawLogouts.length - 1] : firstActualLogin;
                    
                    outLogin = Utilities.formatDate(new Date(firstActualLogin), Session.getScriptTimeZone(), "h:mm a");
                    if (rawLogouts.length > 0) outLogout = Utilities.formatDate(new Date(actualLogoutTime), Session.getScriptTimeZone(), "h:mm a");
                    
                    if (firstActualLogin > (shiftStartTime + 59000)) outStatus = "Late"; else outStatus = "On-Time";
                    
                    var shiftOffsetMs = Math.abs(firstActualLogin - shiftStartTime);
                    if (shiftOffsetMs >= 2700000) { 
                      registerRiskBanner("Shift Offset Variance", "Medium", "Actual login (" + outLogin + ") varies significantly from scheduled start (" + shiftStartStr + ").");
                    }

                    var combined = [];
                    rawLogins.forEach(function(t) { combined.push({t: t, type: 'IN'}); });
                    rawLogouts.forEach(function(t) { combined.push({t: t, type: 'OUT'}); });
                    combined = sortEventsByState(combined, 'IN', 'OUT');
                    totalPunchCount = combined.length;
                    
                    var pureInshiftLostMs = 0, inshiftProductiveMs = 0, systemLostMs = 0; 
                    var totalActiveLoggedMs = 0;
                    var lastIn = null, lastOut = null;

                    for (var k = 0; k < combined.length; k++) {
                      var ev = combined[k];
                      if (ev.type === 'IN') {
                        if (lastIn !== null) {
                          var cGapStart = Math.max(lastIn, shiftStartTime);
                          var cGapEnd = Math.min(ev.t, shiftEndTime);
                          if (cGapEnd > cGapStart) {
                            var sysGap = cGapEnd - cGapStart;
                            systemLostMs += sysGap;
                          }
                          if (isCoxOb) {
                            var activeBeforeGap = Math.max(0, cGapStart - lastIn);
                            var activeAfterGap = Math.max(0, ev.t - cGapEnd);
                            totalActiveLoggedMs += (activeBeforeGap + activeAfterGap);
                          }
                        }
                        if (lastOut !== null) {
                          var gapStart = Math.max(lastOut, shiftStartTime);
                          var gapEnd = Math.min(ev.t, shiftEndTime);
                          if (gapEnd > gapStart) pureInshiftLostMs += (gapEnd - gapStart);
                        }
                        lastIn = ev.t;
                        lastOut = null;
                      } else if (ev.type === 'OUT') {
                        if (lastIn === null) {
                          var inferredLogin = (lastOut !== null) ? lastOut : firstActualLogin;
                          var gStart = Math.max(inferredLogin, shiftStartTime);
                          var gEnd = Math.min(ev.t, shiftEndTime);
                          if (gEnd > gStart) {
                             systemLostMs += (gEnd - gStart);
                          }
                        } else {
                          var pStart = isCoxOb ? lastIn : Math.max(lastIn, shiftStartTime);
                          var pEnd = isCoxOb ? ev.t : Math.min(ev.t, shiftEndTime);
                          if (pEnd > pStart) {
                            inshiftProductiveMs += (pEnd - pStart);
                            if (ev.t > lastIn) totalActiveLoggedMs += (ev.t - lastIn);
                          }
                        }
                        lastOut = ev.t; lastIn = null;
                      }
                    }

                    if (lastIn !== null) {
                        var tailStart = Math.max(lastIn, shiftStartTime);
                        if (shiftEndTime > tailStart) {
                            systemLostMs += (shiftEndTime - tailStart);
                        }
                        registerRiskBanner("Missing Logout Anomaly", "Medium", "Agent logged in at " + Utilities.formatDate(new Date(lastIn), Session.getScriptTimeZone(), "h:mm a") + " without matching logout.");
                    }
                    
                    var autoAdjRec = autoAdjMap[dateAgentKey];
                    var inshiftAutoMs = 0, sysAutoMs = 0;

                    if (autoAdjRec) {
                      inshiftAutoMs = autoAdjRec.inshiftAutoMs || 0;
                      sysAutoMs = autoAdjRec.sysAutoMs || 0;
                      autoAdjustedCount = autoAdjRec.autoCount || 0;

                      outInshiftAutoStr = formatMs(inshiftAutoMs);
                      outSysAutoStr = formatMs(sysAutoMs);

                      pureInshiftLostMs = Math.max(0, pureInshiftLostMs - inshiftAutoMs);
                      systemLostMs = Math.max(0, systemLostMs - sysAutoMs);
                      inshiftProductiveMs += (inshiftAutoMs + sysAutoMs);
                      totalActiveLoggedMs += (inshiftAutoMs + sysAutoMs);
                    }

                    var hasRemainingAnomaly = systemLostMs > 0;
                    var hasAutoAdjustedSys = sysAutoMs > 0;
                    var approvalRecord = approvalsMap[dateAgentKey];

                    if (approvalRecord) {
                        outApproval = approvalRecord.status;
                        if (outApproval === 'Approved') {
                            outSysAdj = approvalRecord.adj;
                            var adjMs = parseFormattedTimeToMs(outSysAdj);
                            inshiftProductiveMs += Math.max(0, adjMs - sysAutoMs); 
                            totalActiveLoggedMs += Math.max(0, adjMs - sysAutoMs);
                            outPendingSysLostStr = formatMs(Math.max(0, systemLostMs - adjMs));
                        } else if (outApproval === 'Disapproved') {
                            outSysAdj = "0:00";
                            outPendingSysLostStr = formatMs(systemLostMs);
                        } else {
                            outApproval = "Pending";
                            outPendingSysLostStr = formatMs(systemLostMs);
                        }
                    } else if (hasRemainingAnomaly) {
                        outApproval = "Pending";
                        outSysAdj = "0:00";
                        outPendingSysLostStr = formatMs(systemLostMs);
                    } else if (hasAutoAdjustedSys) {
                        outApproval = "Approved";
                        outSysAdj = outSysAutoStr;
                        outPendingSysLostStr = "0:00";
                    } else {
                        outApproval = "-";
                        outSysAdj = "0:00";
                        outPendingSysLostStr = "0:00";
                    }

                    if (dispRec) {
                      outDispStatus = dispRec.status;
                      if (dispRec.status === 'Approved') {
                        outDispAdj = formatMs(dispRec.totalMs);
                        inshiftProductiveMs += dispRec.totalMs;
                        totalActiveLoggedMs += dispRec.totalMs;
                      }
                    }

                    outTotalLunchStr = formatMs(loggedLunchMs);
                    outTotalBreakStr = formatMs(loggedBreakMs);

                    var lunchAllowanceMs = isPartTimeDay ? 0 : ONE_HOUR_LUNCH_MS;
                    if (loggedLunchMs > lunchAllowanceMs) {
                      overLunchLostMs = loggedLunchMs - lunchAllowanceMs;
                    }
                    if (loggedBreakMs > TWENTY_MINS_BREAK_MS) {
                      overBreakLostMs = loggedBreakMs - TWENTY_MINS_BREAK_MS;
                    }

                    if (loggedLunchMs > 7200000 || loggedBreakMs > 3600000) {
                      registerRiskBanner("Excessive Break/Lunch Anomaly", "Low", "Excessive breaks logged: Lunch=" + outTotalLunchStr + ", Break=" + outTotalBreakStr + ".");
                    }

                    outOverLunchLostStr = formatMs(overLunchLostMs);
                    outOverBreakLostStr = formatMs(overBreakLostMs);

                    var mandatoryLunchDeductionMs = lunchAllowanceMs;
                    var totalOvertimeLunchBreakLostMs = overLunchLostMs + overBreakLostMs;

                    var rawProductiveMs = 0;
                    var finalProductiveMs = 0;

                    // Calculate max possible valid time (elapsed physical time + all approved system additions)
                    var approvedTimeMs = 0;
                    if (dispRec && dispRec.status === 'Approved') approvedTimeMs += dispRec.totalMs;
                    if (approvalRecord && approvalRecord.status === 'Approved') approvedTimeMs += parseFormattedTimeToMs(approvalRecord.adj);
                    approvedTimeMs += inshiftAutoMs + sysAutoMs;
                    var elapsedMs = Math.max(1, actualLogoutTime - firstActualLogin);
                    var maxPossibleMs = elapsedMs + approvedTimeMs;

                    if (isCoxOb) {
                      rawProductiveMs = totalActiveLoggedMs - mandatoryLunchDeductionMs - totalOvertimeLunchBreakLostMs;
                      finalProductiveMs = Math.max(0, rawProductiveMs);
                      
                      if (rawProductiveMs > maxPossibleMs) {
                         registerRiskBanner("Productivity Overflow", "Critical", "Calculated productive hours (" + formatMs(rawProductiveMs) + ") exceed physical elapsed boundaries + approved adjustments (" + formatMs(maxPossibleMs) + ").");
                      }
                    } else {
                      rawProductiveMs = inshiftProductiveMs - mandatoryLunchDeductionMs - totalOvertimeLunchBreakLostMs;
                      finalProductiveMs = rawProductiveMs;
                      if (finalProductiveMs < 0) finalProductiveMs = 0;
                      
                      // Cap comes from the day's own schedule: duration minus the lunch allowance.
                      // Anything over 12 hours was already trimmed to 12 when the shift was read.
                      var dayCapMs = Math.max(0, schedDurationMs - mandatoryLunchDeductionMs);

                      if (rawProductiveMs > dayCapMs) {
                         registerRiskBanner("Productivity Overflow", "Critical", "Raw calculated hours (" + formatMs(rawProductiveMs) + ") exceeded the day's scheduled cap of " + formatMs(dayCapMs) + ". System clamped to the schedule.");
                      } else if (rawProductiveMs > maxPossibleMs) {
                         registerRiskBanner("Productivity Overflow", "Critical", "Calculated productive hours (" + formatMs(rawProductiveMs) + ") exceed physical elapsed boundaries + approved adjustments (" + formatMs(maxPossibleMs) + ").");
                      }
                      
                      if (finalProductiveMs > dayCapMs) finalProductiveMs = dayCapMs;
                    }

                    var lateMs = Math.max(0, Math.min(firstActualLogin, shiftEndTime) - shiftStartTime);
                    
                    var underMs = 0;
                    if (lastOut !== null && lastOut < shiftEndTime) {
                        underMs = Math.max(0, shiftEndTime - Math.max(lastOut, shiftStartTime));
                    }
                    
                    outLate = formatMs(lateMs);
                    outUnder = formatMs(underMs);
                    outInshift = formatMs(pureInshiftLostMs);
                    var calculatedTotalLostMs = lateMs + pureInshiftLostMs + underMs + parseFormattedTimeToMs(outPendingSysLostStr) + totalOvertimeLunchBreakLostMs;
                    outLost = formatMs(calculatedTotalLostMs);

                    if (calculatedTotalLostMs >= 14400000) {
                      registerRiskBanner("High Lost Time Variance", "High", "High total lost time recorded (" + outLost + ") despite valid shift logins.");
                    }

                    outProductive = formatMs(finalProductiveMs);
                  }
                }
              }
              
              var oAct = otherActivitiesMap[formattedDate + "_" + String(agentId || '').trim().toUpperCase()] || null;
              finalData.push([
                formattedDate, agentId, om, sup, agent, lob, schedHour, sheetName,
                outLogin, outLogout, outLate, outUnder, outLost, outInshift, outStatus,
                outProductive, outSysAdj, outApproval, outDispAdj, outDispStatus,
                outInshiftAutoStr, outSysAutoStr, totalPunchCount, autoAdjustedCount,
                outPendingSysLostStr, outTotalLunchStr, outTotalBreakStr, outOverLunchLostStr, outOverBreakLostStr,
                oAct ? formatMs(oAct['Coaching']) : "0:00",
                oAct ? formatMs(oAct['Training In Class']) : "0:00",
                oAct ? formatMs(oAct['Training In Seat']) : "0:00",
                oAct ? formatMs(oAct['Training Mentoring']) : "0:00",
                oAct ? formatMs(oAct['Training Program']) : "0:00",
                oAct ? formatMs(oAct['Training Client Coaching']) : "0:00",
                oAct ? formatMs(oAct['System/Equipment Internal Issue']) : "0:00",
                oAct ? formatMs(oAct.totalOtherMs) : "0:00"
              ]);
            }
      }
  }
  
  if (finalData.length > 0) {
    targetSheet.getRange(2, 1, finalData.length, headers.length).setValues(finalData);
  }

  // --- WRITE / UPDATE RISK BANNERS SHEET CLEANLY ---
  var maxRows = Math.max(1, riskSheet.getLastRow());
  if (maxRows > 1) {
    riskSheet.getRange(2, 1, maxRows - 1, 13).clearContent();
  }

  if (newRiskRows.length > 0) {
    riskSheet.getRange(2, 1, newRiskRows.length, 13).setValues(newRiskRows);
  } else {
    var rHeaders = ['Date', 'ID', 'Agent Name', 'LOB', 'Scheduled Hour', 'Risk Banner Tag', 'Severity', 'Description', 'Status', 'Resolution Remarks', 'Resolved By', 'Resolved Timestamp', 'Risk Key'];
    riskSheet.getRange(1, 1, 1, rHeaders.length).setValues([rHeaders]).setFontWeight("bold");
  }

  return "Success! Consolidated " + finalData.length + " records and identified " + newRiskRows.length + " risk banners.";
}

function getDashboardInitData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Consolidated File');
  if (!sheet) return { error: "Consolidated File not found." };
  
  var data = sheet.getDataRange().getDisplayValues();
  if(data.length <= 1) return { names: [], coverage: "No data available" };
  
  var nameSet = {}, dateArr = [];
  for (var i = 1; i < data.length; i++) {
    var aName = data[i][4]; var dStr = data[i][0]; 
    if (aName) { var cleanName = aName.trim(); if (cleanName.length > 0 && cleanName !== "Agent Name") nameSet[cleanName] = true; }
    if (dStr) { var ms = parseDateToMs(dStr); if (ms > 0) dateArr.push(ms); }
  }
  
  var uniqueNames = Object.keys(nameSet).sort();
  var coverageStr = "N/A";
  if (dateArr.length > 0) {
    dateArr.sort(function(a, b){ return a - b; });
    var minFmt = Utilities.formatDate(new Date(dateArr[0]), Session.getScriptTimeZone(), "MMM d, yyyy");
    var maxFmt = Utilities.formatDate(new Date(dateArr[dateArr.length - 1]), Session.getScriptTimeZone(), "MMM d, yyyy");
    coverageStr = (minFmt === maxFmt) ? minFmt : (minFmt + " to " + maxFmt);
  }
  return { names: uniqueNames, coverage: coverageStr, bounds: { min: dateArr[0] || null, max: dateArr[dateArr.length-1] || null } };
}

function searchAgentDashboard(searchName) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Consolidated File');
  if (!sheet) return { data: [] };
  var data = sheet.getDataRange().getDisplayValues();
  var results = [], nameQuery = normalizeName(searchName);
  
  for (var i = 1; i < data.length; i++) {
    if (normalizeName(data[i][4]).indexOf(nameQuery) !== -1) {
      results.push({
        date: data[i][0], id: data[i][1], manager: data[i][2], supervisor: data[i][3],
        agentName: data[i][4], lob: data[i][5], sched: data[i][6], login: data[i][8],
        logout: data[i][9], late: data[i][10], under: data[i][11], lost: data[i][12],
        inshift: data[i][13], status: data[i][14], productive: data[i][15],
        sysAdj: data[i][16] || "0:00", approvalStatus: data[i][17] || "-",
        dispAdj: data[i][18] || "0:00", dispStatus: data[i][19] || "-",
        inshiftAuto: data[i][20] || "0:00", sysAuto: data[i][21] || "0:00",
        punchCount: data[i][22] || "0", autoCount: data[i][23] || "0",
        pendingSysLost: data[i][24] || "0:00",
        totalLunch: data[i][25] || "0:00", totalBreak: data[i][26] || "0:00",
        overLunch: data[i][27] || "0:00", overBreak: data[i][28] || "0:00",
        coaching: data[i][29] || "0:00",
        trainingInClass: data[i][30] || "0:00",
        trainingInSeat: data[i][31] || "0:00",
        trainingMentoring: data[i][32] || "0:00",
        trainingProgram: data[i][33] || "0:00",
        trainingClientCoaching: data[i][34] || "0:00",
        systemIssue: data[i][35] || "0:00",
        totalOtherActivity: data[i][36] || "0:00"
      });
    }
  }
  return { data: results };
}

function getAllDashboardData() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Consolidated File');
  if (!sheet) return { data: [] };
  var data = sheet.getDataRange().getDisplayValues();
  var results = [];
  for (var i = 1; i < data.length; i++) {
    results.push({
      date: data[i][0], id: data[i][1], manager: data[i][2], supervisor: data[i][3],
      agentName: data[i][4], lob: data[i][5], sched: data[i][6], login: data[i][8],
      logout: data[i][9], late: data[i][10], under: data[i][11], lost: data[i][12],
      inshift: data[i][13], status: data[i][14], productive: data[i][15],
      sysAdj: data[i][16] || "0:00", approvalStatus: data[i][17] || "-",
      dispAdj: data[i][18] || "0:00", dispStatus: data[i][19] || "-",
      inshiftAuto: data[i][20] || "0:00", sysAuto: data[i][21] || "0:00",
      punchCount: data[i][22] || "0", autoCount: data[i][23] || "0",
      pendingSysLost: data[i][24] || "0:00",
      totalLunch: data[i][25] || "0:00", totalBreak: data[i][26] || "0:00",
      overLunch: data[i][27] || "0:00", overBreak: data[i][28] || "0:00",
        coaching: data[i][29] || "0:00",
        trainingInClass: data[i][30] || "0:00",
        trainingInSeat: data[i][31] || "0:00",
        trainingMentoring: data[i][32] || "0:00",
        trainingProgram: data[i][33] || "0:00",
        trainingClientCoaching: data[i][34] || "0:00",
        systemIssue: data[i][35] || "0:00",
        totalOtherActivity: data[i][36] || "0:00"
    });
  }
  return { data: results };
}

function getRiskDashboardData(username) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Risk Banners');
  
  if (!sheet || sheet.getLastRow() <= 1) {
    return refreshRiskBannersScan(username);
  }

  var data = sheet.getDataRange().getDisplayValues();
  var results = [];
  var cleanUser = (username || "").toString().trim().toLowerCase();
  var isSuper = (cleanUser === SUPER_USER_EMAIL.toLowerCase());

  for (var i = 1; i < data.length; i++) {
    results.push({
      rowIndex: i + 1,
      date: data[i][0], id: data[i][1], agentName: data[i][2], lob: data[i][3],
      sched: data[i][4], tag: data[i][5], severity: data[i][6], description: data[i][7],
      status: data[i][8] || "Unresolved", remarks: data[i][9] || "",
      resolvedBy: data[i][10] || "-", timestamp: data[i][11] || "-", riskKey: data[i][12]
    });
  }

  return { data: results, isSuperUser: isSuper };
}

function refreshRiskBannersScan(username) {
  var initData = getDashboardInitData();
  if (initData.bounds && initData.bounds.min && initData.bounds.max) {
    var minDate = new Date(initData.bounds.min);
    var maxDate = new Date(initData.bounds.max);
    var startFmt = Utilities.formatDate(minDate, Session.getScriptTimeZone(), "M/d/yyyy");
    var endFmt = Utilities.formatDate(maxDate, Session.getScriptTimeZone(), "M/d/yyyy");
    consolidateData(startFmt, endFmt);
  } else {
    var now = new Date();
    var startFmt = Utilities.formatDate(new Date(now.getTime() - (15 * 86400000)), Session.getScriptTimeZone(), "M/d/yyyy");
    var endFmt = Utilities.formatDate(now, Session.getScriptTimeZone(), "M/d/yyyy");
    consolidateData(startFmt, endFmt);
  }
  
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Risk Banners');
  if (!sheet) return { data: [], isSuperUser: false };

  var data = sheet.getDataRange().getDisplayValues();
  var results = [];
  var cleanUser = (username || "").toString().trim().toLowerCase();
  var isSuper = (cleanUser === SUPER_USER_EMAIL.toLowerCase());

  for (var i = 1; i < data.length; i++) {
    results.push({
      rowIndex: i + 1,
      date: data[i][0], id: data[i][1], agentName: data[i][2], lob: data[i][3],
      sched: data[i][4], tag: data[i][5], severity: data[i][6], description: data[i][7],
      status: data[i][8] || "Unresolved", remarks: data[i][9] || "",
      resolvedBy: data[i][10] || "-", timestamp: data[i][11] || "-", riskKey: data[i][12]
    });
  }

  return { data: results, isSuperUser: isSuper };
}

function updateRiskBannerStatus(riskKey, newStatus, remarks, resolverUsername) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Risk Banners');
  if (!sheet) return { success: false, error: "Risk Banners tab missing." };

  var data = sheet.getDataRange().getDisplayValues();
  var nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "M/d/yyyy h:mm a");

  for (var i = 1; i < data.length; i++) {
    if (data[i][12] === riskKey) { 
      var rRow = i + 1;
      sheet.getRange(rRow, 9).setValue(newStatus); 
      sheet.getRange(rRow, 10).setValue(remarks || ""); 
      sheet.getRange(rRow, 11).setValue(resolverUsername || SUPER_USER_EMAIL); 
      sheet.getRange(rRow, 12).setValue(nowStr); 
      return { success: true };
    }
  }
  return { success: false, error: "Risk record not found." };
}

function processBatchApproval(payload) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var consSheet = ss.getSheetByName('Consolidated File');
  var adjSheet = ss.getSheetByName('System Adjusted Hours');
  if (!consSheet || !adjSheet) return { success: false, error: "Required sheets missing." };

  var cData = consSheet.getDataRange().getDisplayValues();
  var aData = adjSheet.getDataRange().getDisplayValues();
  
  var cMap = {};
  for (var i = 1; i < cData.length; i++) { cMap[cData[i][0] + "_" + cData[i][1]] = { rowIndex: i + 1, rowData: cData[i] }; }
  
  var aMap = {};
  for (var a = 1; a < aData.length; a++) { aMap[aData[a][0] + "_" + aData[a][1]] = { rowIndex: a + 1 }; }

  var approverTag = payload.approver ? (" [Approved by: " + payload.approver + "]") : "";

  payload.items.forEach(function(item) {
      var dKey = item.date + "_" + item.id;
      var cRecord = cMap[dKey];
      if (!cRecord) return;
      
      var newAdjStr = (item.status === 'Approved') ? item.adjStr : "0:00";
      consSheet.getRange(cRecord.rowIndex, 17).setValue(newAdjStr); 
      consSheet.getRange(cRecord.rowIndex, 18).setValue(item.status); 

      var lob = cRecord.rowData[5];
      var isCoxOb = isCoxObLob_(lob);

      if (item.status === 'Approved') {
         var currentProdMs = parseFormattedTimeToMs(cRecord.rowData[15]);
         var currentAdjMs = parseFormattedTimeToMs(cRecord.rowData[16]);
         var baseProdMs = currentProdMs;
         if (cRecord.rowData[17] === 'Approved') { baseProdMs = Math.max(0, currentProdMs - currentAdjMs); } 
         
         var adjMs = parseFormattedTimeToMs(item.adjStr);
         var newProdMs = baseProdMs + adjMs;
         var batchCapMs = getDayCapMs_(cRecord.rowData[0], cRecord.rowData[6]);
         if (!isCoxOb && batchCapMs !== null && newProdMs > batchCapMs) newProdMs = batchCapMs;
         consSheet.getRange(cRecord.rowIndex, 16).setValue(formatMs(newProdMs));
         
         var currentPendingMs = parseFormattedTimeToMs(cRecord.rowData[24]);
         var remainingPendingMs = Math.max(0, currentPendingMs - adjMs);
         consSheet.getRange(cRecord.rowIndex, 25).setValue(formatMs(remainingPendingMs));
      } else {
         var cProdMs = parseFormattedTimeToMs(cRecord.rowData[15]);
         var cAdjMs = parseFormattedTimeToMs(cRecord.rowData[16]);
         if (cRecord.rowData[17] === 'Approved') {
             consSheet.getRange(cRecord.rowIndex, 16).setValue(formatMs(Math.max(0, cProdMs - cAdjMs)));
         }
      }

      var combinedRemarks = (item.remarks || "") + approverTag;

      var aRecord = aMap[dKey];
      if (aRecord) {
          adjSheet.getRange(aRecord.rowIndex, 6).setValue(newAdjStr);
          adjSheet.getRange(aRecord.rowIndex, 7).setValue(item.status);
          adjSheet.getRange(aRecord.rowIndex, 8).setValue(combinedRemarks);
      } else {
          adjSheet.appendRow([item.date, item.id, cRecord.rowData[4], cRecord.rowData[5], cRecord.rowData[6], newAdjStr, item.status, combinedRemarks]);
      }
  });

  return { success: true };
}

function getAgentChronologicalDetails(agentId, dateStr, schedStr, lobStr) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var consolidatedSheet = ss.getSheetByName('Consolidated File');
  var disputeSheet = ss.getSheetByName('Dispute');
  var autoAdjSheet = ss.getSheetByName('Auto Adjusted Hours');

  var events = [];
  var shiftStartTime = null, shiftEndTime = null;
  var isCoxOb = isCoxObLob_(lobStr);
  var isOff = (schedStr && schedStr.toUpperCase() === "OFF");

  if (!isOff && schedStr) {
    var splitStr = schedStr.split(/\s*-\s*|\s+to\s+/i);
    shiftStartTime = parseDateTimeStr(dateStr, splitStr[0] ? splitStr[0].trim() : "");
    shiftEndTime = parseDateTimeStr(dateStr, splitStr[1] ? splitStr[1].trim() : "");
    if (shiftStartTime) {
      if (!shiftEndTime) shiftEndTime = shiftStartTime + (9 * 3600000);
      if (shiftEndTime <= shiftStartTime) shiftEndTime += (24 * 3600000); 
    }
  }

  var approvalState = "Pending", currentProdStr = "0:00", agentName = "", lob = lobStr || "";
  var basePendingSysLostMs = 0;
  if (consolidatedSheet) {
    var cData = consolidatedSheet.getDataRange().getDisplayValues();
    for (var c = 1; c < cData.length; c++) {
      if (cData[c][0] === dateStr && cData[c][1] === agentId) {
        approvalState = cData[c][17] || "-";
        currentProdStr = cData[c][15] || "0:00";
        agentName = cData[c][4] || "";
        lob = cData[c][5] || lobStr;
        basePendingSysLostMs = parseFormattedTimeToMs(cData[c][24] || "0:00");
        break;
      }
    }
  }

  var hasBeenAutoAdjusted = false;
  if (autoAdjSheet) {
    var autoData = autoAdjSheet.getDataRange().getDisplayValues();
    for (var au = 1; au < autoData.length; au++) {
      if (autoData[au][0] === dateStr && autoData[au][1] === agentId) {
        var aCount = parseInt(autoData[au][7], 10) || 0;
        if (aCount > 0) hasBeenAutoAdjusted = true;
        break;
      }
    }
  }

  var existingDisputes = {};
  if (disputeSheet) {
    var dData = disputeSheet.getDataRange().getDisplayValues();
    for (var d = 1; d < dData.length; d++) {
      if (dData[d][0] === dateStr && dData[d][1] === agentId) {
        var dKey = dData[d][13]; 
        existingDisputes[dKey] = {
          reason: dData[d][7],
          duration: dData[d][6],
          mgrApproval: dData[d][8],
          wfmApproval: dData[d][9],
          finalStatus: dData[d][10],
          proof: dData[d][11],
          remarks: dData[d][12]
        };
      }
    }
  }

  var baseDateMs = parseDateToMs(dateStr);
  var windowStart = shiftStartTime ? (shiftStartTime - (4 * 3600000)) : baseDateMs;
  var windowEnd = shiftStartTime ? (shiftStartTime + (15 * 3600000)) : (baseDateMs + 86399999);
  
  var unified = loadUnifiedActivityData_(agentId);
  var rawList = unified.rawEventsById[String(agentId || '').trim().toUpperCase()] || [];
  var baseDay = new Date(baseDateMs).getDate();
  for (var ri = 0; ri < rawList.length; ri++) {
    var ev = rawList[ri];
    if ((ev.tag === 'Login' || ev.tag === 'Logout') && ev.startMs && ev.startMs >= windowStart && ev.startMs <= windowEnd) {
      var timeDisplay = ev.startTimeStr || '';
      var eventDay = new Date(ev.startMs).getDate();
      if (baseDay !== eventDay) timeDisplay += " (+1d)";
      events.push({ timeMs: ev.startMs, timeStr: timeDisplay, type: ev.tag.toUpperCase(), originalMs: ev.startMs });
    }
  }
  events = sortEventsByState(events, 'LOGIN', 'LOGOUT');

  var loggedLunchMs = 0;
  var loggedBreakMs = 0;
  var breakLunchEvents = [];

  if (!isOff || events.length > 0) {
    for (var bi = 0; bi < rawList.length; bi++) {
      var bev = rawList[bi];
      if (!bev.startMs || bev.startMs < windowStart || bev.startMs > windowEnd) continue;
      var upTag = bev.tag.toUpperCase();
      if (upTag === 'LOGIN' || upTag === 'LOGOUT') continue;
      if (upTag === 'LUNCH') loggedLunchMs += bev.durMs;
      if (upTag === 'BREAK') loggedBreakMs += bev.durMs;
      breakLunchEvents.push({
        timeMs: bev.startMs,
        endTimeMs: bev.endMs,
        type: upTag,
        durStr: formatMs(bev.durMs),
        timeRange: (bev.startTimeStr || "") + " - " + (bev.endTimeStr || "")
      });
    }
  }

  var rawLogins = events.filter(function(e) { return e.type === 'LOGIN'; });
  var firstActualLoginTime = rawLogins.length > 0 ? rawLogins[0].timeMs : null;

  var validEvents = events.filter(function(e) {
    if (e.type === 'LOGOUT' && firstActualLoginTime && e.timeMs < firstActualLoginTime) return false;
    return true;
  });

  var processedEvents = [];
  var firstLogin = validEvents.length > 0 && validEvents[0].type === 'LOGIN' ? validEvents[0].timeMs : firstActualLoginTime;
  var lastLogout = validEvents.length > 0 ? validEvents[validEvents.length - 1].timeMs : null;

  if (isOff && validEvents.length > 0) {
    var offGapKey = dateStr + "_" + agentId + "_OffShift_0";
    processedEvents.push({
      isGap: true, duration: "0:00", desc: "Unscheduled Shift Activity (OFF Shift Worked)",
      gapKey: offGapKey, gapType: "Incorrect Schedule",
      dispute: existingDisputes[offGapKey] || null
    });
  }

  var earlyOtMs = 0, lateOtMs = 0;
  if (isCoxOb) {
      var tempIn = null;
      for (var i=0; i<validEvents.length; i++) {
          if (validEvents[i].type === 'LOGIN') {
              if (tempIn !== null && shiftStartTime && tempIn < shiftStartTime) {
                  earlyOtMs += (Math.min(validEvents[i].timeMs, shiftStartTime) - tempIn);
              }
              tempIn = validEvents[i].timeMs;
          } else if (validEvents[i].type === 'LOGOUT' && tempIn !== null) {
              if (shiftStartTime && tempIn < shiftStartTime) {
                  earlyOtMs += (Math.min(validEvents[i].timeMs, shiftStartTime) - tempIn);
              }
              if (shiftEndTime && validEvents[i].timeMs > shiftEndTime) {
                  lateOtMs += (validEvents[i].timeMs - Math.max(tempIn, shiftEndTime));
              }
              tempIn = null;
          }
      }
      if (earlyOtMs > 0) {
          processedEvents.push({ isGap: true, isOT: true, duration: "+" + formatMs(earlyOtMs), desc: "Early Login (Overtime)" });
      }
  }

  if (shiftStartTime && firstLogin && firstLogin > shiftStartTime + 59000) {
    var tardyMs = firstLogin - shiftStartTime;
    var gKey = dateStr + "_" + agentId + "_Tardy_0";
    processedEvents.push({
      isGap: true, duration: formatMs(tardyMs), desc: "Late Login",
      gapKey: gKey, gapType: "Tardy",
      dispute: existingDisputes[gKey] || null
    });
  }

  var lastOut = null, lastIn = null;
  var anomalyCounter = 0;
  var inshiftGapCounter = 0;

  for (var i = 0; i < validEvents.length; i++) {
    var ev = validEvents[i];
    if (ev.type === 'LOGIN') {
      if (lastIn !== null && shiftStartTime && shiftEndTime) {
        var gapDurationMs = Math.max(0, Math.min(ev.timeMs, shiftEndTime) - Math.max(lastIn, shiftStartTime));
        if (gapDurationMs > 0) {
          var recTotalMins = Math.round(gapDurationMs / 60000);
          var isAutoAdj = hasBeenAutoAdjusted && (recTotalMins <= 5);
          var gapObj = {
            isGap: true, isSystemAnomaly: true, approvalStatus: approvalState,
            isAutoAdjusted: isAutoAdj,
            duration: formatMs(gapDurationMs), 
            desc: isAutoAdj ? "Auto Adjusted (System)" : "System Lost Time", 
            id: "anom_" + anomalyCounter++,
            recH: Math.floor(recTotalMins / 60),
            recM: recTotalMins % 60,
            rawMs: gapDurationMs
          };
          processedEvents.push(gapObj);
        }
      } else if (lastOut !== null && shiftStartTime && shiftEndTime) {
        var gapMs = Math.min(ev.timeMs, shiftEndTime) - Math.max(lastOut, shiftStartTime);
        if (gapMs > 0) {
          var recTotalMinsInshift = Math.round(gapMs / 60000);
          var isAutoAdjInshift = hasBeenAutoAdjusted && (recTotalMinsInshift <= 5);
          var gKey = dateStr + "_" + agentId + "_Inshift_" + (inshiftGapCounter++);
          processedEvents.push({
            isGap: true, duration: formatMs(gapMs), 
            isAutoAdjusted: isAutoAdjInshift,
            desc: isAutoAdjInshift ? "Auto Adjusted (Inshift)" : "Inshift Lost Time",
            isSystemAnomaly: false, gapKey: gKey, gapType: "Inshift Lost",
            dispute: existingDisputes[gKey] || null
          });
        }
      }
      lastIn = ev.timeMs; lastOut = null;
      processedEvents.push(ev);

      breakLunchEvents.forEach(function(bl) {
        if (bl.timeMs >= ev.timeMs && (!validEvents[i+1] || bl.timeMs < validEvents[i+1].timeMs)) {
          processedEvents.push({
            isBreakLunch: true,
            desc: bl.type === 'LUNCH' ? ("Lunch Break (" + bl.durStr + ")") : ("Break (" + bl.durStr + ")"),
            timeRange: bl.timeRange,
            duration: bl.durStr,
            activityType: bl.type
          });
        }
      });

    } else if (ev.type === 'LOGOUT') {
      if (lastIn === null) { 
        var inferredTimeMs = (lastOut !== null) ? lastOut : (firstActualLoginTime || shiftStartTime || baseDateMs);
        var gapDurationMs = Math.max(0, Math.min(ev.timeMs, shiftEndTime || (baseDateMs + 86399999)) - inferredTimeMs);
        var recTotalMins = Math.round(gapDurationMs / 60000);
        var isAutoAdj = hasBeenAutoAdjusted && (recTotalMins <= 5);
        
        var gapObj = {
          isGap: true, isSystemAnomaly: true, approvalStatus: approvalState,
          isAutoAdjusted: isAutoAdj,
          duration: formatMs(gapDurationMs), 
          desc: isAutoAdj ? "Auto Adjusted (System)" : "System Lost Time", 
          id: "anom_" + anomalyCounter++,
          recH: Math.floor(recTotalMins / 60),
          recM: recTotalMins % 60,
          rawMs: gapDurationMs
        };
        processedEvents.push(gapObj);
      }
      lastOut = ev.timeMs; lastIn = null;
      processedEvents.push(ev);
    }
  }

  if (shiftEndTime && lastIn !== null && lastOut === null) {
    var missingLogMs = Math.max(0, shiftEndTime - lastIn);
    var gKey = dateStr + "_" + agentId + "_MissingLogout_0";
    processedEvents.push({
      isGap: true, duration: formatMs(missingLogMs), desc: "Logout Not Captured",
      gapKey: gKey, gapType: "Logout Not Captured",
      dispute: existingDisputes[gKey] || null,
      isSystemAnomaly: true, id: "anom_" + anomalyCounter++,
      recH: Math.floor(Math.round(missingLogMs / 60000) / 60),
      recM: Math.round(missingLogMs / 60000) % 60,
      approvalStatus: approvalState
    });
  } else if (shiftEndTime && lastLogout && lastLogout < shiftEndTime) {
    var underMs = shiftEndTime - lastLogout;
    var gKey = dateStr + "_" + agentId + "_Undertime_0";
    processedEvents.push({
      isGap: true, duration: formatMs(underMs), desc: "Early Logout (Undertime)",
      gapKey: gKey, gapType: "Undertime",
      dispute: existingDisputes[gKey] || null
    });
  }

  if (loggedLunchMs > 3600000) {
    var overLunchMs = loggedLunchMs - 3600000;
    var olKey = dateStr + "_" + agentId + "_OverLunch_0";
    processedEvents.push({
      isGap: true, duration: formatMs(overLunchMs), 
      desc: "Over Lunch Lost Time (" + formatMs(loggedLunchMs) + " Logged)",
      gapKey: olKey, gapType: "Over Lunch Lost",
      dispute: existingDisputes[olKey] || null
    });
  }

  if (loggedBreakMs > 1200000) {
    var overBreakMs = loggedBreakMs - 1200000;
    var obKey = dateStr + "_" + agentId + "_OverBreak_0";
    processedEvents.push({
      isGap: true, duration: formatMs(overBreakMs), 
      desc: "Over Break Lost Time (" + formatMs(loggedBreakMs) + " Logged)",
      gapKey: obKey, gapType: "Over Break Lost",
      dispute: existingDisputes[obKey] || null
    });
  }

  if (isCoxOb && lateOtMs > 0) {
      processedEvents.push({ isGap: true, isOT: true, duration: "+" + formatMs(lateOtMs), desc: "Extended Shift (Overtime)" });
  }

  return { timeline: processedEvents, currentProdStr: currentProdStr, agentName: agentName, lob: lob };
}

function saveDisputeProof(base64Data, fileName, mimeType) {
  var cleanBase64 = base64Data.indexOf(',') !== -1 ? base64Data.split(',')[1] : base64Data;
  var fullBase64 = base64Data.indexOf('data:') === 0 ? base64Data : ("data:" + (mimeType || "image/png") + ";base64," + cleanBase64);

  try {
    var folderId = '1IW6yGlSbHRSPOSfKUhWX1YHcVh4nrN2V';
    var folder;
    
    try {
      folder = DriveApp.getFolderById(folderId);
    } catch (fErr) {
      folder = DriveApp.getRootFolder();
    }
    
    var bytes = Utilities.base64Decode(cleanBase64);
    var blob = Utilities.newBlob(bytes, mimeType || 'image/png', fileName || ('Proof_' + new Date().getTime() + '.png'));
    var file = folder.createFile(blob);
    
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (sErr) {}
    
    return { success: true, url: file.getUrl() };
  } catch (err) {
    Logger.log("Drive upload fallback triggered: " + err.toString());
    return { success: true, url: fullBase64, isFallback: true };
  }
}

function authorizeDrivePermissions() {
  try {
    var folderId = '1IW6yGlSbHRSPOSfKUhWX1YHcVh4nrN2V';
    var folder = DriveApp.getFolderById(folderId);
    var testBlob = Utilities.newBlob("Drive authorization test", "text/plain", "auth_test.txt");
    var testFile = folder.createFile(testBlob);
    testFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {}
}

function submitAgentDispute(payload) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var disputeSheet = ss.getSheetByName('Dispute');
  if (!disputeSheet) return { success: false, error: "Dispute sheet not found." };

  var finalDuration = (payload.reason === 'Incorrect Schedule') ? "0:00" : payload.duration;
  var dData = disputeSheet.getDataRange().getDisplayValues();
  var existingRowIndex = -1;

  for (var i = 1; i < dData.length; i++) {
    if (dData[i][13] === payload.gapKey) {
      existingRowIndex = i + 1;
      break;
    }
  }

  if (existingRowIndex > 0) {
    disputeSheet.getRange(existingRowIndex, 7).setValue(finalDuration); 
    disputeSheet.getRange(existingRowIndex, 8).setValue(payload.reason); 
    disputeSheet.getRange(existingRowIndex, 9).setValue("Pending");      
    disputeSheet.getRange(existingRowIndex, 10).setValue("Pending");     
    disputeSheet.getRange(existingRowIndex, 11).setValue("Pending Manager"); 
    disputeSheet.getRange(existingRowIndex, 12).setValue(payload.proofUrl || "-"); 
    disputeSheet.getRange(existingRowIndex, 13).setValue(payload.remarks || "");   
  } else {
    var row = [
      payload.date, payload.id, payload.agentName, payload.lob, payload.sched,
      payload.gapType, finalDuration, payload.reason,
      "Pending", "Pending", "Pending Manager", payload.proofUrl || "-", payload.remarks || "", payload.gapKey,
      "UNPAID", "", "", "", "", "", "", ""
    ];
    disputeSheet.appendRow(row);
  }

  return { success: true };
}

function getDisputesForManager() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Dispute');
  if (!sheet) return { data: [] };
  
  var data = sheet.getDataRange().getDisplayValues();
  var results = [];
  for (var i = 1; i < data.length; i++) {
    results.push({
      rowIndex: i + 1,
      date: data[i][0], id: data[i][1], agentName: data[i][2], lob: data[i][3],
      sched: data[i][4], gapType: data[i][5], duration: data[i][6], reason: data[i][7],
      mgrApproval: data[i][8], wfmApproval: data[i][9], finalStatus: data[i][10],
      proofUrl: data[i][11], agentRemarks: data[i][12], gapKey: data[i][13],
      payoutStatus: data[i][14] || "UNPAID", paidBatchId: data[i][15] || "",
      l1Approver: data[i][16] || "", l1Remarks: data[i][17] || "", l1Timestamp: data[i][18] || "",
      l2Approver: data[i][19] || "", l2Remarks: data[i][20] || "", l2Timestamp: data[i][21] || ""
    });
  }
  return { data: results };
}

function processManagerDisputeDecision(rowIndex, status, remarks, approver) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Dispute');
  if (!sheet) return { success: false };

  var nextFinal = status === 'Approved' ? 'Pending WFM' : 'Disapproved';
  var nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "M/d/yyyy h:mm a");

  sheet.getRange(rowIndex, 9).setValue(status);
  sheet.getRange(rowIndex, 11).setValue(nextFinal);
  sheet.getRange(rowIndex, 17).setValue(approver || "Manager");
  sheet.getRange(rowIndex, 18).setValue(remarks || "");
  sheet.getRange(rowIndex, 19).setValue(nowStr);

  return { success: true };
}

function processAdminDisputeDecision(rowIndex, status, remarks, approver) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Dispute');
  var consSheet = ss.getSheetByName('Consolidated File');
  if (!sheet || !consSheet) return { success: false };

  var dData = sheet.getRange(rowIndex, 1, 1, 22).getValues()[0];
  var dateStr = dData[0];
  var agentId = dData[1];
  var reasonStr = dData[7];
  var durStr = (reasonStr === 'Incorrect Schedule') ? "0:00" : dData[6];
  var nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "M/d/yyyy h:mm a");

  sheet.getRange(rowIndex, 10).setValue(status);
  sheet.getRange(rowIndex, 11).setValue(status);
  sheet.getRange(rowIndex, 20).setValue(approver || "Admin");
  sheet.getRange(rowIndex, 21).setValue(remarks || "");
  sheet.getRange(rowIndex, 22).setValue(nowStr);

  var cData = consSheet.getDataRange().getValues();
  for (var c = 1; c < cData.length; c++) {
    if (cData[c][0] === dateStr && cData[c][1] === agentId) {
      var cRow = c + 1;
      consSheet.getRange(cRow, 20).setValue(status);

      if (status === 'Approved') {
        consSheet.getRange(cRow, 19).setValue(durStr);
        var lob = cData[c][5];
        var isCoxOb = isCoxObLob_(lob);
        
        var curProdMs = parseFormattedTimeToMs(cData[c][15]);
        var dispMs = parseFormattedTimeToMs(durStr);
        var newProdMs = curProdMs + dispMs;
        var disputeCapMs = getDayCapMs_(cData[c][0], cData[c][6]);
        if (!isCoxOb && disputeCapMs !== null && newProdMs > disputeCapMs) newProdMs = disputeCapMs;
        
        consSheet.getRange(cRow, 16).setValue(formatMs(newProdMs));
        
        var currentPendingMs = parseFormattedTimeToMs(cData[c][24]);
        var remainingPendingMs = Math.max(0, currentPendingMs - dispMs);
        consSheet.getRange(cRow, 25).setValue(formatMs(remainingPendingMs));
      } else {
        consSheet.getRange(cRow, 19).setValue("0:00");
      }
      
      var adjSheet = ss.getSheetByName('System Adjusted Hours');
      if (adjSheet) {
          var aData = adjSheet.getDataRange().getValues();
          var found = false;
          for (var a = 1; a < aData.length; a++) {
             if (aData[a][0] === dateStr && aData[a][1] === agentId) {
                adjSheet.getRange(a + 1, 6).setValue(status === 'Approved' ? durStr : "0:00");
                adjSheet.getRange(a + 1, 7).setValue(status);
                adjSheet.getRange(a + 1, 8).setValue((remarks || "") + " [L2 WFM: " + approver + "]");
                found = true;
                break;
             }
          }
          if (!found) {
             adjSheet.appendRow([dateStr, agentId, cData[c][4], cData[c][5], cData[c][6], status === 'Approved' ? durStr : "0:00", status, (remarks || "") + " [L2 WFM: " + approver + "]", "UNPAID", ""]);
          }
      }

      break;
    }
  }

  return { success: true };
}

function lockAndExportPayroll(batchLabel, approver) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  var batchSheetName = 'Payroll Batches';
  var batchSheet = ss.getSheetByName(batchSheetName);
  if (!batchSheet) {
    batchSheet = ss.insertSheet(batchSheetName);
    var bHeaders = ['Batch ID', 'Batch Label', 'Date Window', 'Lock Timestamp', 'Executed By', 'Total Regular Hours', 'Total Retro Hours'];
    batchSheet.getRange(1, 1, 1, bHeaders.length).setValues([bHeaders]).setFontWeight("bold");
  }

  var disputeSheet = ss.getSheetByName('Dispute');
  var adjSheet = ss.getSheetByName('System Adjusted Hours');

  var now = new Date();
  var timestampStr = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyyMMdd-HHmmss");
  var batchId = "BATCH-" + timestampStr;
  var lockTimestampDisplay = Utilities.formatDate(now, Session.getScriptTimeZone(), "M/d/yyyy h:mm a");

  var totalRegMs = 0;
  var totalRetroMs = 0;

  if (disputeSheet) {
    var dData = disputeSheet.getDataRange().getDisplayValues();
    for (var i = 1; i < dData.length; i++) {
      var finalStatus = dData[i][10] || ""; 
      var payoutStatus = dData[i][14] || ""; 
      
      if (finalStatus === "Approved" && (payoutStatus === "" || payoutStatus === "UNPAID")) {
        disputeSheet.getRange(i + 1, 15).setValue("PAID");
        disputeSheet.getRange(i + 1, 16).setValue(batchId);
        
        var durMs = parseFormattedTimeToMs(dData[i][6] || "0:00");
        totalRetroMs += durMs;
      }
    }
  }

  if (adjSheet) {
    var aData = adjSheet.getDataRange().getDisplayValues();
    for (var a = 1; a < aData.length; a++) {
      var appStatus = aData[a][6] || ""; 
      var payoutStatus = aData[a][8] || ""; 
      
      if (appStatus === "Approved" && (payoutStatus === "" || payoutStatus === "UNPAID")) {
        adjSheet.getRange(a + 1, 9).setValue("PAID");
        adjSheet.getRange(a + 1, 10).setValue(batchId);
        
        var adjMs = parseFormattedTimeToMs(aData[a][5] || "0:00");
        totalRegMs += adjMs;
      }
    }
  }

  var consSheet = ss.getSheetByName('Consolidated File');
  var dateWindowStr = "N/A";
  if (consSheet) {
    var cData = consSheet.getDataRange().getDisplayValues();
    if (cData.length > 1) {
      var dateArr = [];
      for (var c = 1; c < cData.length; c++) {
        var ms = parseDateToMs(cData[c][0]);
        if (ms > 0) dateArr.push(ms);
      }
      if (dateArr.length > 0) {
        dateArr.sort(function(a, b){ return a - b; });
        var minFmt = Utilities.formatDate(new Date(dateArr[0]), Session.getScriptTimeZone(), "M/d/yyyy");
        var maxFmt = Utilities.formatDate(new Date(dateArr[dateArr.length - 1]), Session.getScriptTimeZone(), "M/d/yyyy");
        dateWindowStr = minFmt + " - " + maxFmt;
      }
    }
  }

  var regHrsStr = (totalRegMs / 3600000).toFixed(2);
  var retroHrsStr = (totalRetroMs / 3600000).toFixed(2);

  batchSheet.appendRow([
    batchId,
    batchLabel || ("Payroll Run " + Utilities.formatDate(now, Session.getScriptTimeZone(), "MMM d, yyyy")),
    dateWindowStr,
    lockTimestampDisplay,
    approver || "Admin",
    regHrsStr,
    retroHrsStr
  ]);

  return {
    success: true,
    batchId: batchId,
    totalRegHrs: regHrsStr,
    totalRetroHrs: retroHrsStr
  };
}

function getDisputeTrackerData(role, username) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Dispute');
  if (!sheet) return { data: [] };

  var data = sheet.getDataRange().getDisplayValues();
  var results = [];
  var cleanUser = (username || "").toString().trim().toLowerCase();

  for (var i = 1; i < data.length; i++) {
    var agentName = data[i][2] || "";
    var agentId = data[i][1] || "";
    
    if (role === 'User') {
      var normAgent = normalizeName(agentName);
      var normUser = normalizeName(cleanUser);
      if (normAgent.indexOf(normUser) === -1 && agentId.toLowerCase() !== cleanUser) {
        continue;
      }
    }

    results.push({
      rowIndex: i + 1,
      date: data[i][0], id: agentId, agentName: agentName, lob: data[i][3],
      sched: data[i][4], gapType: data[i][5], duration: data[i][6], reason: data[i][7],
      mgrApproval: data[i][8], wfmApproval: data[i][9], finalStatus: data[i][10],
      proofUrl: data[i][11], agentRemarks: data[i][12], gapKey: data[i][13],
      payoutStatus: data[i][14] || "UNPAID", paidBatchId: data[i][15] || "",
      l1Approver: data[i][16] || "-", l1Remarks: data[i][17] || "-", l1Timestamp: data[i][18] || "-",
      l2Approver: data[i][19] || "-", l2Remarks: data[i][20] || "-", l2Timestamp: data[i][21] || "-"
    });
  }

  return { data: results };
}

function executeAutoAdjustEngine(thresholdMins) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var consSheet = ss.getSheetByName('Consolidated File');
  var autoAdjSheet = ss.getSheetByName('Auto Adjusted Hours');
  
  if (!consSheet) return { success: false, error: "Consolidated File not found." };
  
  if (!autoAdjSheet) {
    autoAdjSheet = ss.insertSheet('Auto Adjusted Hours');
    var autoHeaders = ['Date', 'ID', 'Agent Name', 'LOB', 'Scheduled Hour', 'Inshift Auto Adj', 'System Auto Adj', 'Auto-Adjusted Count', 'Timestamp'];
    autoAdjSheet.getRange(1, 1, 1, autoHeaders.length).setValues([autoHeaders]).setFontWeight("bold");
  }

  var maxMs = (thresholdMins || 5) * 60000;
  var cData = consSheet.getDataRange().getDisplayValues();
  if (cData.length <= 1) return { success: false, error: "No consolidated data available." };

  var agentEvents = loadUnifiedActivityData_(null).agentEvents;

  var autoMap = {};
  var timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
  var totalRecordsAdjusted = 0;
  var totalInstancesAdjusted = 0;
  var totalMinsRestored = 0;

  for (var i = 1; i < cData.length; i++) {
    var dateStr = cData[i][0];
    var agentId = cData[i][1];
    var agentName = cData[i][4];
    var lob = cData[i][5];
    var sched = cData[i][6];
    
    if (sched.toUpperCase() === "OFF") continue;

    var splitStr = sched.split(/\s*-\s*|\s+to\s+/i);
    var shiftStartTime = parseDateTimeStr(dateStr, splitStr[0] ? splitStr[0].trim() : "");
    var shiftEndTime = parseDateTimeStr(dateStr, splitStr[1] ? splitStr[1].trim() : "");
    if (!shiftStartTime) continue;
    if (!shiftEndTime) shiftEndTime = shiftStartTime + (9 * 3600000);
    if (shiftEndTime <= shiftStartTime) shiftEndTime += (24 * 3600000);

    var windowStart = shiftStartTime - (4 * 3600000);
    var windowEnd = shiftStartTime + (15 * 3600000);

    var myEvents = agentEvents[agentId] || { logins: [], logouts: [] };
    var rawLogins = myEvents.logins.filter(function(t) { return t >= windowStart && t <= windowEnd; });
    if (rawLogins.length === 0) continue;

    var firstActualLogin = rawLogins[0];
    var rawLogouts = myEvents.logouts.filter(function(t) { return t >= firstActualLogin && t <= windowEnd; });

    var combined = [];
    rawLogins.forEach(function(t) { combined.push({t: t, type: 'IN'}); });
    rawLogouts.forEach(function(t) { combined.push({t: t, type: 'OUT'}); });
    combined = sortEventsByState(combined, 'IN', 'OUT');

    var inshiftAutoMs = 0;
    var sysAutoMs = 0;
    var dayAutoCount = 0;
    var lastIn = null;
    var lastOut = null;

    for (var k = 0; k < combined.length; k++) {
      var ev = combined[k];
      if (ev.type === 'IN') {
        if (lastIn !== null) {
          var cGapStart = Math.max(lastIn, shiftStartTime);
          var cGapEnd = Math.min(ev.t, shiftEndTime);
          if (cGapEnd > cGapStart) {
            var sysGap = cGapEnd - cGapStart;
            if (sysGap > 0 && sysGap <= maxMs) {
              sysAutoMs += sysGap;
              dayAutoCount++;
            }
          }
        }
        if (lastOut !== null) {
          var gapStart = Math.max(lastOut, shiftStartTime);
          var gapEnd = Math.min(ev.t, shiftEndTime);
          if (gapEnd > gapStart) {
            var inshiftGap = gapEnd - gapStart;
            if (inshiftGap > 0 && inshiftGap <= maxMs) {
              inshiftAutoMs += inshiftGap;
              dayAutoCount++;
            }
          }
        }
        lastIn = ev.t; lastOut = null;
      } else if (ev.type === 'OUT') {
        if (lastIn === null) {
          var inferredLogin = (lastOut !== null) ? lastOut : firstActualLogin;
          var gStart = Math.max(inferredLogin, shiftStartTime);
          var gEnd = Math.min(ev.t, shiftEndTime);
          if (gEnd > gStart) {
            var unpairSysGap = gEnd - gStart;
            if (unpairSysGap > 0 && unpairSysGap <= maxMs) {
              sysAutoMs += unpairSysGap;
              dayAutoCount++;
            }
          }
        }
        lastOut = ev.t; lastIn = null;
      }
    }

    if (inshiftAutoMs > 0 || sysAutoMs > 0) {
      var dKey = dateStr + "_" + agentId;
      var totalDayMs = inshiftAutoMs + sysAutoMs;
      
      autoMap[dKey] = [
        dateStr, agentId, agentName, lob, sched,
        formatMs(inshiftAutoMs), formatMs(sysAutoMs), dayAutoCount, timestamp
      ];

      totalRecordsAdjusted++;
      totalInstancesAdjusted += dayAutoCount;
      totalMinsRestored += Math.round(totalDayMs / 60000);
    }
  }

  var existingData = autoAdjSheet.getDataRange().getDisplayValues();
  var rowMap = {};
  for (var e = 1; e < existingData.length; e++) {
    rowMap[existingData[e][0] + "_" + existingData[e][1]] = e + 1;
  }

  for (var k in autoMap) {
    var rowVal = autoMap[k];
    if (rowMap[k]) {
      autoAdjSheet.getRange(rowMap[k], 1, 1, rowVal.length).setValues([rowVal]);
    } else {
      autoAdjSheet.appendRow(rowVal);
    }
  }

  var dateArr = [];
  for (var d = 1; d < cData.length; d++) {
    var ms = parseDateToMs(cData[d][0]);
    if (ms > 0) dateArr.push(ms);
  }
  
  if (dateArr.length > 0) {
    dateArr.sort(function(a, b){ return a - b; });
    var startFmt = Utilities.formatDate(new Date(dateArr[0]), Session.getScriptTimeZone(), "M/d/yyyy");
    var endFmt = Utilities.formatDate(new Date(dateArr[dateArr.length - 1]), Session.getScriptTimeZone(), "M/d/yyyy");
    consolidateData(startFmt, endFmt);
  }

  return { 
    success: true, 
    recordsCount: totalRecordsAdjusted,
    instancesCount: totalInstancesAdjusted, 
    minsRestored: totalMinsRestored 
  };
}

function getExportData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Consolidated File');
  if (!sheet) return { success: false, error: "Consolidated File tab missing." };

  var data = sheet.getDataRange().getDisplayValues();
  return { success: true, rows: data };
}
