/**
 * DBB RAFFLE — Google Apps Script Web App Bridge (Code.gs)
 *
 * Bridges the DBB Raffle web application with Google Sheets for real-time
 * employee sync, append-only raffle results, activity logging, and snapshots.
 *
 * Script Properties required:
 *   DBB_SYNC_SECRET  -> Shared verification secret matching the app's Settings
 *   DBB_SPREADSHEET_ID (optional) -> Target Spreadsheet ID if deployed standalone
 */

var SHEET_NAMES = {
  EMPLOYEES: 'Employees',
  RAFFLE_RESULTS: 'Raffle Results',
  ACTIVITY_LOGS: 'Activity Logs',
  BACKUP_SNAPSHOTS: 'Backup Snapshots',
  SYNC_EVENTS: '_SyncEvents'
};

var HEADERS = {
  EMPLOYEES: [
    'Employee ID',
    'Employee Name',
    'Assigned Group',
    'Date Added',
    'Last Updated',
    'Employee Status'
  ],
  RAFFLE_RESULTS: [
    'Unique Draw ID',
    'Employee ID',
    'Employee Name',
    'Assigned Group',
    'Assigned Raffle Number',
    'Draw Date',
    'Draw Time'
  ],
  ACTIVITY_LOGS: [
    'Log ID',
    'Timestamp',
    'Action Type',
    'Employee ID',
    'Employee Name',
    'Previous Value',
    'New Value',
    'Description'
  ],
  BACKUP_SNAPSHOTS: [
    'Snapshot ID',
    'Timestamp',
    'Application Version',
    'Complete Employee Data',
    'Group Assignments',
    'Raffle Results',
    'Relevant Settings'
  ],
  SYNC_EVENTS: ['Event ID', 'Event Type', 'Processed At']
};

var MAX_CELL_CHARS = 49000;

/**
 * Run once from the Apps Script Editor to create/verify all required sheets
 * and header rows. Safe to re-run at any time without deleting existing data.
 */
function initializeSheets() {
  var ss = getTargetSpreadsheet_();
  ensureSheetWithHeaders_(ss, SHEET_NAMES.EMPLOYEES, HEADERS.EMPLOYEES, true);
  ensureSheetWithHeaders_(ss, SHEET_NAMES.RAFFLE_RESULTS, HEADERS.RAFFLE_RESULTS, true);
  ensureSheetWithHeaders_(ss, SHEET_NAMES.ACTIVITY_LOGS, HEADERS.ACTIVITY_LOGS, true);
  ensureSheetWithHeaders_(ss, SHEET_NAMES.BACKUP_SNAPSHOTS, HEADERS.BACKUP_SNAPSHOTS, true);

  var syncSheet = ensureSheetWithHeaders_(
    ss,
    SHEET_NAMES.SYNC_EVENTS,
    HEADERS.SYNC_EVENTS,
    true
  );
  if (!syncSheet.isSheetHidden()) {
    syncSheet.hideSheet();
  }

  return {
    ok: true,
    spreadsheetUrl: ss.getUrl(),
    sheets: [
      SHEET_NAMES.EMPLOYEES,
      SHEET_NAMES.RAFFLE_RESULTS,
      SHEET_NAMES.ACTIVITY_LOGS,
      SHEET_NAMES.BACKUP_SNAPSHOTS
    ]
  };
}

/**
 * Optional helper: run once from Apps Script Editor or set DBB_SYNC_SECRET
 * directly in Project Settings -> Script Properties.
 */
function configureSyncSecret(secretValue) {
  var cleaned = String(secretValue || '').trim();
  if (!cleaned || cleaned.length < 8) {
    throw new Error('Shared secret must be at least 8 characters long.');
  }
  PropertiesService.getScriptProperties().setProperty('DBB_SYNC_SECRET', cleaned);
  return 'DBB_SYNC_SECRET saved to Script Properties.';
}

/**
 * Lightweight GET health endpoint (does not expose spreadsheet contents or mutate data).
 */
function doGet() {
  return jsonResponse_({
    ok: true,
    service: 'DBB Raffle Google Sheets Sync',
    timestamp: new Date().toISOString()
  });
}

/**
 * Main POST endpoint receiving JSON payloads from the DBB Raffle web app.
 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  var lockAcquired = false;

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ ok: false, error: 'Missing request body.' });
    }

    var payload;
    try {
      payload = JSON.parse(e.postData.contents);
    } catch (parseErr) {
      return jsonResponse_({ ok: false, error: 'Invalid JSON payload.' });
    }

    if (!payload || typeof payload !== 'object') {
      return jsonResponse_({ ok: false, error: 'Payload must be a JSON object.' });
    }

    // Verify shared secret configured in Script Properties
    var configuredSecret = PropertiesService.getScriptProperties().getProperty('DBB_SYNC_SECRET');
    if (!configuredSecret) {
      return jsonResponse_({
        ok: false,
        error: 'Server secret DBB_SYNC_SECRET is not configured in Apps Script Properties.'
      });
    }

    var providedSecret = typeof payload.secret === 'string' ? payload.secret : '';
    if (!constantTimeEquals_(providedSecret, configuredSecret)) {
      return jsonResponse_({ ok: false, error: 'Unauthorized: invalid shared secret.' });
    }

    var eventType = String(payload.eventType || '').trim().toUpperCase();
    var eventId = String(payload.eventId || '').trim();
    if (!eventType) {
      return jsonResponse_({ ok: false, error: 'Missing required field: eventType.' });
    }

    // PING verifies endpoint + shared secret + initializes sheets if needed
    if (eventType === 'PING') {
      lock.waitLock(30000);
      lockAcquired = true;
      var initInfo = initializeSheets();
      return jsonResponse_({
        ok: true,
        eventType: 'PING',
        message: 'Connected and spreadsheet initialized.',
        spreadsheetUrl: initInfo.spreadsheetUrl,
        serverTime: new Date().toISOString()
      });
    }

    if (!eventId) {
      return jsonResponse_({ ok: false, error: 'Missing required field: eventId.' });
    }

    lock.waitLock(30000);
    lockAcquired = true;

    var ss = getTargetSpreadsheet_();
    ensureAllSheets_(ss);

    // Check idempotency across both CacheService and persistent _SyncEvents sheet
    if (isDuplicateEvent_(ss, eventId)) {
      return jsonResponse_({
        ok: true,
        duplicate: true,
        eventId: eventId,
        eventType: eventType,
        message: 'Event already processed.'
      });
    }

    var result = processEvent_(ss, eventId, eventType, payload);
    markEventProcessed_(ss, eventId, eventType);

    return jsonResponse_({
      ok: true,
      duplicate: false,
      eventId: eventId,
      eventType: eventType,
      details: result,
      spreadsheetUrl: ss.getUrl(),
      serverTime: new Date().toISOString()
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? String(err.message) : 'Unexpected Apps Script error.'
    });
  } finally {
    if (lockAcquired) {
      lock.releaseLock();
    }
  }
}

function processEvent_(ss, eventId, eventType, payload) {
  var nowIso = String(payload.timestamp || new Date().toISOString());
  var data = payload.data && typeof payload.data === 'object' ? payload.data : {};

  switch (eventType) {
    case 'EMPLOYEE_ADDED':
      validateEmployeePayload_(data.employee);
      upsertEmployeeRow_(ss, data.employee, nowIso);
      appendActivityFromPayload_(ss, eventId, nowIso, data.activity);
      return { employeesUpdated: 1 };

    case 'EMPLOYEE_UPDATED':
    case 'GROUP_ASSIGNMENT_CHANGED':
      validateEmployeePayload_(data.employee);
      upsertEmployeeRow_(ss, data.employee, nowIso);
      if (Array.isArray(data.activities) && data.activities.length > 0) {
        for (var i = 0; i < data.activities.length; i += 1) {
          appendActivityFromPayload_(
            ss,
            eventId + '_' + String(i + 1),
            nowIso,
            data.activities[i]
          );
        }
      } else {
        appendActivityFromPayload_(ss, eventId, nowIso, data.activity);
      }
      return { employeesUpdated: 1 };

    case 'EMPLOYEE_DELETED':
      if (!data.employeeId) {
        throw new Error('Missing employeeId for EMPLOYEE_DELETED.');
      }
      deleteEmployeeRow_(ss, String(data.employeeId));
      appendActivityFromPayload_(ss, eventId, nowIso, data.activity);
      return { employeesDeleted: 1 };

    case 'RAFFLE_DRAW_COMPLETED':
    case 'RAFFLE_RESULT_UPDATED':
      validateEmployeePayload_(data.employee);
      validateRaffleResultPayload_(data.raffleResult);
      upsertEmployeeRow_(ss, data.employee, nowIso);
      var appendedDraw = appendRaffleResultRow_(ss, data.raffleResult);
      appendActivityFromPayload_(ss, eventId, nowIso, data.activity);
      if (data.snapshot) {
        appendBackupSnapshotRow_(ss, data.snapshot, nowIso);
      }
      return { raffleResultAppended: appendedDraw };

    case 'EMPLOYEES_IMPORTED':
      if (!Array.isArray(data.employees) || data.employees.length === 0) {
        throw new Error('Missing employees array for EMPLOYEES_IMPORTED.');
      }
      upsertEmployeeRowsBatch_(ss, data.employees, nowIso);
      if (data.activity) {
        appendActivityFromPayload_(ss, eventId, nowIso, data.activity);
      }
      if (data.snapshot) {
        appendBackupSnapshotRow_(ss, data.snapshot, nowIso);
      }
      return { employeesImported: data.employees.length };

    case 'SETTINGS_CHANGED':
      appendActivityFromPayload_(ss, eventId, nowIso, data.activity);
      if (data.snapshot) {
        appendBackupSnapshotRow_(ss, data.snapshot, nowIso);
      }
      return { settingsLogged: true };

    case 'BACKUP_RESTORED':
    case 'DATA_RESET':
      if (!Array.isArray(data.employees)) {
        throw new Error('Missing employees array for ' + eventType + '.');
      }
      syncAllEmployeesSheet_(ss, data.employees, nowIso);
      appendActivityFromPayload_(ss, eventId, nowIso, data.activity);
      if (data.snapshot) {
        appendBackupSnapshotRow_(ss, data.snapshot, nowIso);
      }
      return { employeesSynced: data.employees.length };

    case 'BACKUP_SNAPSHOT':
      if (!data.snapshot) {
        throw new Error('Missing snapshot payload for BACKUP_SNAPSHOT.');
      }
      if (Array.isArray(data.employees)) {
        syncAllEmployeesSheet_(ss, data.employees, nowIso);
      }
      if (Array.isArray(data.raffleResults) && data.raffleResults.length > 0) {
        reconcileMissingRaffleResults_(ss, data.raffleResults);
      }
      appendBackupSnapshotRow_(ss, data.snapshot, nowIso);
      if (data.activity) {
        appendActivityFromPayload_(ss, eventId, nowIso, data.activity);
      }
      return { snapshotCreated: true };

    default:
      throw new Error('Unsupported eventType: ' + eventType);
  }
}

function validateEmployeePayload_(emp) {
  if (!emp || typeof emp !== 'object') {
    throw new Error('Missing employee object.');
  }
  if (!emp.id || !emp.name || !emp.group) {
    throw new Error('Employee requires id, name, and group.');
  }
}

function validateRaffleResultPayload_(res) {
  if (!res || typeof res !== 'object') {
    throw new Error('Missing raffleResult object.');
  }
  if (!res.drawId || !res.employeeId || !res.employeeName || !res.group || !res.raffleNumber) {
    throw new Error('raffleResult requires drawId, employeeId, employeeName, group, and raffleNumber.');
  }
}

function getTargetSpreadsheet_() {
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;

  var propId = PropertiesService.getScriptProperties().getProperty('DBB_SPREADSHEET_ID');
  if (propId) {
    return SpreadsheetApp.openById(propId);
  }

  throw new Error(
    'No active spreadsheet found. Bind Code.gs to a Google Spreadsheet or set DBB_SPREADSHEET_ID in Script Properties.'
  );
}

function ensureAllSheets_(ss) {
  ensureSheetWithHeaders_(ss, SHEET_NAMES.EMPLOYEES, HEADERS.EMPLOYEES, false);
  ensureSheetWithHeaders_(ss, SHEET_NAMES.RAFFLE_RESULTS, HEADERS.RAFFLE_RESULTS, false);
  ensureSheetWithHeaders_(ss, SHEET_NAMES.ACTIVITY_LOGS, HEADERS.ACTIVITY_LOGS, false);
  ensureSheetWithHeaders_(ss, SHEET_NAMES.BACKUP_SNAPSHOTS, HEADERS.BACKUP_SNAPSHOTS, false);
  var syncSheet = ensureSheetWithHeaders_(
    ss,
    SHEET_NAMES.SYNC_EVENTS,
    HEADERS.SYNC_EVENTS,
    false
  );
  if (!syncSheet.isSheetHidden()) {
    syncSheet.hideSheet();
  }
}

function ensureSheetWithHeaders_(ss, name, headers, forceStyle) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeaderRow_(sheet, headers.length);
    return sheet;
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeaderRow_(sheet, headers.length);
  } else if (forceStyle) {
    styleHeaderRow_(sheet, headers.length);
  }
  return sheet;
}

function styleHeaderRow_(sheet, colCount) {
  var headerRange = sheet.getRange(1, 1, 1, colCount);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#0f172a');
  headerRange.setFontColor('#f8fafc');
  sheet.setFrozenRows(1);
}

function buildEmployeeRow_(emp, nowIso) {
  var status = emp.raffleNumber ? 'Assigned' : 'Unassigned';
  var dateAdded = formatIsoDateTime_(emp.createdAt || nowIso);
  var lastUpdated = formatIsoDateTime_(nowIso);

  return [
    sanitizeTextCell_(emp.id),
    sanitizeTextCell_(emp.name),
    sanitizeTextCell_(emp.group),
    sanitizeTextCell_(dateAdded),
    sanitizeTextCell_(lastUpdated),
    sanitizeTextCell_(status)
  ];
}

function upsertEmployeeRow_(ss, emp, nowIso) {
  var sheet = ss.getSheetByName(SHEET_NAMES.EMPLOYEES);
  var rowValues = buildEmployeeRow_(emp, nowIso);
  var lastRow = sheet.getLastRow();

  if (lastRow >= 2) {
    var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    var targetId = String(emp.id);
    for (var i = 0; i < ids.length; i += 1) {
      if (stripFormulaPrefix_(ids[i][0]) === targetId) {
        var existingAdded = sheet.getRange(i + 2, 4).getValue();
        if (existingAdded) {
          rowValues[3] = sanitizeTextCell_(existingAdded);
        }
        var updateRange = sheet.getRange(i + 2, 1, 1, HEADERS.EMPLOYEES.length);
        updateRange.setNumberFormat('@');
        updateRange.setValues([rowValues]);
        return;
      }
    }
  }

  var nextRow = lastRow + 1;
  var insertRange = sheet.getRange(nextRow, 1, 1, HEADERS.EMPLOYEES.length);
  insertRange.setNumberFormat('@');
  insertRange.setValues([rowValues]);
}

function upsertEmployeeRowsBatch_(ss, employees, nowIso) {
  var sheet = ss.getSheetByName(SHEET_NAMES.EMPLOYEES);
  var lastRow = sheet.getLastRow();
  var indexById = {};

  if (lastRow >= 2) {
    var existingData = sheet.getRange(2, 1, lastRow - 1, HEADERS.EMPLOYEES.length).getValues();
    for (var i = 0; i < existingData.length; i += 1) {
      var idVal = stripFormulaPrefix_(existingData[i][0]);
      if (idVal) {
        indexById[idVal] = { rowNum: i + 2, dateAdded: existingData[i][3] };
      }
    }
  }

  var toAppend = [];
  for (var j = 0; j < employees.length; j += 1) {
    var emp = employees[j];
    validateEmployeePayload_(emp);
    var rowValues = buildEmployeeRow_(emp, nowIso);
    var existing = indexById[String(emp.id)];

    if (existing) {
      if (existing.dateAdded) {
        rowValues[3] = sanitizeTextCell_(existing.dateAdded);
      }
      var updateRange = sheet.getRange(existing.rowNum, 1, 1, HEADERS.EMPLOYEES.length);
      updateRange.setNumberFormat('@');
      updateRange.setValues([rowValues]);
    } else {
      toAppend.push(rowValues);
    }
  }

  if (toAppend.length > 0) {
    var startRow = sheet.getLastRow() + 1;
    var batchRange = sheet.getRange(startRow, 1, toAppend.length, HEADERS.EMPLOYEES.length);
    batchRange.setNumberFormat('@');
    batchRange.setValues(toAppend);
  }
}

function deleteEmployeeRow_(ss, employeeId) {
  var sheet = ss.getSheetByName(SHEET_NAMES.EMPLOYEES);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = ids.length - 1; i >= 0; i -= 1) {
    if (stripFormulaPrefix_(ids[i][0]) === employeeId) {
      sheet.deleteRow(i + 2);
      return;
    }
  }
}

function syncAllEmployeesSheet_(ss, employees, nowIso) {
  var sheet = ss.getSheetByName(SHEET_NAMES.EMPLOYEES);
  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, HEADERS.EMPLOYEES.length).clearContent();
  }

  if (!employees || employees.length === 0) return;

  var rows = [];
  for (var i = 0; i < employees.length; i += 1) {
    validateEmployeePayload_(employees[i]);
    rows.push(buildEmployeeRow_(employees[i], nowIso));
  }

  var range = sheet.getRange(2, 1, rows.length, HEADERS.EMPLOYEES.length);
  range.setNumberFormat('@');
  range.setValues(rows);
}

function appendRaffleResultRow_(ss, res) {
  var sheet = ss.getSheetByName(SHEET_NAMES.RAFFLE_RESULTS);
  var lastRow = sheet.getLastRow();

  if (lastRow >= 2) {
    var existingIds = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    var targetDrawId = String(res.drawId);
    for (var i = 0; i < existingIds.length; i += 1) {
      if (stripFormulaPrefix_(existingIds[i][0]) === targetDrawId) {
        return false;
      }
    }
  }

  var splitDt = splitDateAndTime_(res.assignedAt);
  var row = [
    sanitizeTextCell_(res.drawId),
    sanitizeTextCell_(res.employeeId),
    sanitizeTextCell_(res.employeeName),
    sanitizeTextCell_(res.group),
    sanitizeTextCell_(res.raffleNumber),
    sanitizeTextCell_(splitDt.date),
    sanitizeTextCell_(splitDt.time)
  ];

  var nextRow = lastRow + 1;
  var range = sheet.getRange(nextRow, 1, 1, HEADERS.RAFFLE_RESULTS.length);
  range.setNumberFormat('@');
  range.setValues([row]);
  return true;
}

function reconcileMissingRaffleResults_(ss, raffleResults) {
  var sheet = ss.getSheetByName(SHEET_NAMES.RAFFLE_RESULTS);
  var lastRow = sheet.getLastRow();
  var seenDrawIds = {};

  if (lastRow >= 2) {
    var existingIds = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < existingIds.length; i += 1) {
      var id = stripFormulaPrefix_(existingIds[i][0]);
      if (id) seenDrawIds[id] = true;
    }
  }

  var rowsToAdd = [];
  for (var j = 0; j < raffleResults.length; j += 1) {
    var res = raffleResults[j];
    if (!res || !res.drawId || seenDrawIds[String(res.drawId)]) continue;
    validateRaffleResultPayload_(res);
    seenDrawIds[String(res.drawId)] = true;

    var splitDt = splitDateAndTime_(res.assignedAt);
    rowsToAdd.push([
      sanitizeTextCell_(res.drawId),
      sanitizeTextCell_(res.employeeId),
      sanitizeTextCell_(res.employeeName),
      sanitizeTextCell_(res.group),
      sanitizeTextCell_(res.raffleNumber),
      sanitizeTextCell_(splitDt.date),
      sanitizeTextCell_(splitDt.time)
    ]);
  }

  if (rowsToAdd.length > 0) {
    var startRow = sheet.getLastRow() + 1;
    var range = sheet.getRange(startRow, 1, rowsToAdd.length, HEADERS.RAFFLE_RESULTS.length);
    range.setNumberFormat('@');
    range.setValues(rowsToAdd);
  }
}

function appendActivityFromPayload_(ss, logId, timestampIso, activity) {
  if (!activity || typeof activity !== 'object') return;
  var sheet = ss.getSheetByName(SHEET_NAMES.ACTIVITY_LOGS);
  var row = [
    sanitizeTextCell_(logId),
    sanitizeTextCell_(formatIsoDateTime_(timestampIso)),
    sanitizeTextCell_(activity.actionType || 'Activity'),
    sanitizeTextCell_(activity.employeeId || ''),
    sanitizeTextCell_(activity.employeeName || ''),
    sanitizeTextCell_(activity.previousValue || ''),
    sanitizeTextCell_(activity.newValue || ''),
    sanitizeTextCell_(activity.description || '')
  ];

  var nextRow = sheet.getLastRow() + 1;
  var range = sheet.getRange(nextRow, 1, 1, HEADERS.ACTIVITY_LOGS.length);
  range.setNumberFormat('@');
  range.setValues([row]);
}

function appendBackupSnapshotRow_(ss, snapshot, nowIso) {
  var sheet = ss.getSheetByName(SHEET_NAMES.BACKUP_SNAPSHOTS);
  var snapshotId = String(snapshot.snapshotId || 'snap_' + Date.now());
  var lastRow = sheet.getLastRow();

  if (lastRow >= 2) {
    var existingIds = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < existingIds.length; i += 1) {
      if (stripFormulaPrefix_(existingIds[i][0]) === snapshotId) {
        return;
      }
    }
  }

  var row = [
    sanitizeTextCell_(snapshotId),
    sanitizeTextCell_(formatIsoDateTime_(snapshot.timestamp || nowIso)),
    sanitizeTextCell_(String(snapshot.appVersion || '2')),
    truncateCell_(sanitizeTextCell_(JSON.stringify(snapshot.employees || []))),
    truncateCell_(sanitizeTextCell_(JSON.stringify(snapshot.groupAssignments || {}))),
    truncateCell_(sanitizeTextCell_(JSON.stringify(snapshot.raffleResults || []))),
    truncateCell_(sanitizeTextCell_(JSON.stringify(snapshot.settings || {})))
  ];

  var nextRow = lastRow + 1;
  var range = sheet.getRange(nextRow, 1, 1, HEADERS.BACKUP_SNAPSHOTS.length);
  range.setNumberFormat('@');
  range.setValues([row]);
}

function isDuplicateEvent_(ss, eventId) {
  var cache = CacheService.getScriptCache();
  var cacheKey = 'evt_' + eventId;
  if (cache.get(cacheKey)) {
    return true;
  }

  var syncSheet = ss.getSheetByName(SHEET_NAMES.SYNC_EVENTS);
  var lastRow = syncSheet.getLastRow();
  if (lastRow >= 2) {
    var values = syncSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = values.length - 1; i >= 0; i -= 1) {
      if (stripFormulaPrefix_(values[i][0]) === eventId) {
        cache.put(cacheKey, '1', 21600);
        return true;
      }
    }
  }
  return false;
}

function markEventProcessed_(ss, eventId, eventType) {
  var cache = CacheService.getScriptCache();
  cache.put('evt_' + eventId, '1', 21600);

  var syncSheet = ss.getSheetByName(SHEET_NAMES.SYNC_EVENTS);
  var nextRow = syncSheet.getLastRow() + 1;
  var range = syncSheet.getRange(nextRow, 1, 1, HEADERS.SYNC_EVENTS.length);
  range.setNumberFormat('@');
  range.setValues([
    [
      sanitizeTextCell_(eventId),
      sanitizeTextCell_(eventType),
      sanitizeTextCell_(new Date().toISOString())
    ]
  ]);
}

/**
 * Neutralize spreadsheet formula injection (=, +, -, @, tab, CR) by prefixing
 * a literal apostrophe so Google Sheets displays and stores text safely.
 */
function sanitizeTextCell_(value) {
  var str = value === null || value === undefined ? '' : String(value);
  if (/^[=+\-@\t\r]/.test(str)) {
    return "'" + str;
  }
  return str;
}

function stripFormulaPrefix_(value) {
  var str = value === null || value === undefined ? '' : String(value);
  if (str.charAt(0) === "'") {
    return str.slice(1);
  }
  return str;
}

function truncateCell_(str) {
  if (str.length <= MAX_CELL_CHARS) return str;
  return str.slice(0, MAX_CELL_CHARS - 24) + '...[TRUNCATED_50K_LIMIT]';
}

function formatIsoDateTime_(isoOrDate) {
  var d = isoOrDate ? new Date(isoOrDate) : new Date();
  if (isNaN(d.getTime())) {
    return String(isoOrDate || '');
  }
  return Utilities.formatDate(d, Session.getScriptTimeZone() || 'UTC', 'yyyy-MM-dd HH:mm:ss');
}

function splitDateAndTime_(isoOrDate) {
  var d = isoOrDate ? new Date(isoOrDate) : new Date();
  if (isNaN(d.getTime())) {
    return { date: String(isoOrDate || ''), time: '' };
  }
  var tz = Session.getScriptTimeZone() || 'UTC';
  return {
    date: Utilities.formatDate(d, tz, 'yyyy-MM-dd'),
    time: Utilities.formatDate(d, tz, 'HH:mm:ss')
  };
}

function constantTimeEquals_(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string') return false;
  var maxLen = Math.max(a.length, b.length);
  var diff = a.length ^ b.length;
  for (var i = 0; i < maxLen; i += 1) {
    var ca = i < a.length ? a.charCodeAt(i) : 0;
    var cb = i < b.length ? b.charCodeAt(i) : 0;
    diff |= ca ^ cb;
  }
  return diff === 0;
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}
