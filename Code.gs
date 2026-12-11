// CycleCount Pro v2 — Google Apps Script backend
//
// Setup (Project Settings -> Script properties):
//   * SPREADSHEET_ID  only if this script was not created from the Sheet
//                     (Extensions -> Apps Script); otherwise not needed.
//   * MONITOR_CODE    access code for the manager monitor page (?view=monitor).
//                     Use a long code; changing it signs out every monitor screen.
// Times written by versions before Nov 2026 were UTC text: run fixSheetTimes once.
// Monthly archive (keeps the last 90 days in this Sheet): select setupMonthlyArchive
// in the editor and press Run once, then approve the permissions it asks for.
// HTML files in the project: "index" (counter app) and "monitor" (monitor page).

var HTML_FILE_NAMES = ['index', 'Index'];
var MONITOR_FILE_NAMES = ['monitor', 'Monitor'];
var MASTER_TAB = 'Master_Audit_Log';
var TASK_TAB = 'Count_Tasks';
var EXPECTED_TAB = 'Task_Expected';
// End-of-count export of the same system as the task's list (same columns): items that
// changed between the two exports were moved by picking during the count.
var CLOSING_TAB = 'Task_Closing';

var HEADERS = [
  'Timestamp', 'Warehouse ID', 'Auditor', 'Pallet LP', 'Inbound ID', 'PO No',
  'Sys Location', 'Actual Location', 'Item ID', 'Item Description',
  'Sys Actual', 'Allocation', 'Remaining', 'Counted Qty', 'Variance',
  'Status', 'Reason', 'Notes', 'Record ID', 'Task ID', 'Customer No', 'Customer Name',
  // Counting while picking: were Sys Actual / Allocation / Remaining checked in WMS live at
  // count time (Live / Live (changed since list) / Not in WMS) or taken from the list (List)?
  'Qty Source', 'List On Hand', 'List Remaining'
];
var COL = {};
HEADERS.forEach(function(h, i) { COL[h] = i; });
var RECORD_ID_COL = COL['Record ID'] + 1;

var TASK_HEADERS = [
  'Task ID', 'Warehouse ID', 'Customer No', 'Customer Name', 'Locations', 'Assigned To',
  'Status', 'Source', 'Created At', 'Created By', 'Started At', 'Completed At',
  'Expected Pallets', 'Notes', 'Completed By', 'Recount Of'
];
var TCOL = {};
TASK_HEADERS.forEach(function(h, i) { TCOL[h] = i; });

var EXPECTED_HEADERS = [
  'Task ID', 'Warehouse ID', 'Pallet LP', 'Item ID', 'Item Description', 'Sys Location',
  'Sys Actual', 'Customer No', 'Uploaded At',
  // Added for the task pool: whoever picks a task gets its full pallet list.
  'Sys Allocated', 'Sys Available', 'Customer Name', 'Inbound No', 'PO No'
];

var OPEN_STATUSES = ['Open', 'In Progress'];

// Times are stored as real date-times (shown in the Sheet's time zone, File > Settings),
// not as UTC text, so they read as local time and sort and filter as dates.
var DATE_TIME_FORMAT = 'yyyy-mm-dd hh:mm:ss';
var SHEET_TIME_ZONE = 'America/Los_Angeles';
var TASK_TIME_COLS = ['Created At', 'Started At', 'Completed At'];

// Bumped when the JSON API changes. Clients check it (GET ?health=1) before sending
// actions, so an outdated deployment is reported instead of misreading requests.
var API_VERSION = 4;
var CODE_VERSION = '2.14.0'; // keep in step with the app's version (index.html CCP_VERSION)

// ---------------------------------------------------------------------------
// Web app entry points
// ---------------------------------------------------------------------------

function doGet(e) {
  var params = (e && e.parameter) || {};
  if (params.health === '1') {
    return jsonOutput_(getSyncHealth());
  }

  var isMonitor = params.view === 'monitor';
  return loadTemplate_(isMonitor ? MONITOR_FILE_NAMES : HTML_FILE_NAMES)
    .evaluate()
    .setTitle(isMonitor ? 'CycleCount Pro — Monitoring Center' : 'CycleCount Pro v2 — Warehouse Inventory Count & Audit')
    // ALLOWALL is kept so the app can be embedded in Google Sites.
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

// JSON API for clients that are not hosted by this script (fetch POST, text/plain body).
var POST_ACTIONS = {
  appendAuditRecords: function(p) { return appendAuditRecords(p); },
  listTasks: function(p) { return listTasks(p); },
  createTask: function(p) { return createTask(p); },
  startTask: function(p) { return startTask(p); },
  claimTask: function(p) { return claimTask(p); },
  getTaskCounts: function(p) { return getTaskCounts(p); },
  releaseTask: function(p) { return releaseTask(p); },
  splitTask: function(p) { return splitTask(p); },
  setClosingSnapshot: function(p) { return setClosingSnapshot(p); },
  monitorCreateRecountTask: function(p) { return monitorCreateRecountTask(p); },
  monitorSplitTask: function(p) { return monitorSplitTask(p); },
  completeTask: function(p) { return completeTask(p); },
  getMonitorData: function(p) { return getMonitorData(p); },
  getCustomerProgress: function(p) { return getCustomerProgress(p); },
  getTaskRecords: function(p) { return getTaskRecords(p); },
  getRecords: function(p) { return getRecords(p); },
  getActivity: function(p) { return getActivity(p); },
  getCountRecords: function(p) { return getCountRecords(p); },
  monitorCreateTask: function(p) { return monitorCreateTask(p); },
  monitorUpdateTask: function(p) { return monitorUpdateTask(p); },
  monitorArchive: function(p) { return monitorArchive(p); }
};

function doPost(e) {
  try {
    var raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    var payload = JSON.parse(raw);

    if (payload.action === 'ping') {
      return jsonOutput_(getSyncHealth());
    }
    if (payload.action) {
      if (POST_ACTIONS[payload.action]) return jsonOutput_(POST_ACTIONS[payload.action](payload.payload || {}));
      return jsonOutput_({ ok: false, error: 'Unknown action: ' + payload.action });
    }
    // No action (older clients): payload is an audit batch.
    return jsonOutput_(appendAuditRecords(payload));
  } catch (err) {
    return jsonOutput_({ ok: false, error: errorMessage_(err) });
  }
}

// Confirms the target spreadsheet can be opened.
function getSyncHealth() {
  try {
    var ss = getSpreadsheet_();
    return {
      ok: true,
      service: 'CycleCount Pro Google Sheet Sync',
      status: 'READY',
      version: CODE_VERSION,
      apiVersion: API_VERSION,
      spreadsheet: ss.getName(),
      timestamp: new Date().toISOString()
    };
  } catch (err) {
    return { ok: false, status: 'NOT_CONFIGURED', version: CODE_VERSION, apiVersion: API_VERSION, error: errorMessage_(err) };
  }
}

// ---------------------------------------------------------------------------
// Count records
// ---------------------------------------------------------------------------

// Records carrying a recordId that is already in the Master log are skipped,
// so the client can safely retry a batch whose response it never received.
function appendAuditRecords(payload) {
  payload = payload || {};
  return withLock_(function() {
    var records = Array.isArray(payload.records) ? payload.records : [payload];
    records = records.filter(function(r) { return r && typeof r === 'object' && (r.lpn || r.recordId); });
    if (!records.length) {
      return { ok: true, saved: 0, skipped: 0, savedIds: [] };
    }

    var ss = getSpreadsheet_();
    var master = getOrCreateSheet_(ss, MASTER_TAB, HEADERS);
    var existingIds = readExistingIds_(master);

    var rowsByTab = {};
    var savedIds = [];
    var skipped = 0;

    records.forEach(function(r) {
      var recordId = r.recordId ? String(r.recordId) : '';
      if (recordId && existingIds[recordId]) {
        skipped++;
        savedIds.push(recordId); // already stored earlier: report as confirmed
        return;
      }
      if (recordId) existingIds[recordId] = true;

      var row = buildRow_(r, recordId);
      var whTab = safeTabName_(r.warehouseId || 'UNASSIGNED');
      [whTab, MASTER_TAB].forEach(function(tabName) {
        (rowsByTab[tabName] = rowsByTab[tabName] || []).push(row);
      });
      if (recordId) savedIds.push(recordId);
    });

    Object.keys(rowsByTab).forEach(function(tabName) {
      var sheet = tabName === MASTER_TAB ? master : getOrCreateSheet_(ss, tabName, HEADERS);
      var rows = rowsByTab[tabName];
      var start = sheet.getLastRow() + 1;
      sheet.getRange(start, 1, rows.length, HEADERS.length).setValues(rows);
      sheet.getRange(start, COL['Timestamp'] + 1, rows.length, 1).setNumberFormat(DATE_TIME_FORMAT);
    });
    SpreadsheetApp.flush();
    clearMonitorCache_();

    return { ok: true, saved: records.length - skipped, skipped: skipped, savedIds: savedIds };
  });
}

// ---------------------------------------------------------------------------
// Count tasks (used by the counter app)
// ---------------------------------------------------------------------------

// Open / In Progress tasks in a warehouse that are unassigned or assigned to this counter.
function listTasks(params) {
  params = params || {};
  try {
    var ss = getSpreadsheet_();
    var wh = normWh_(params.warehouseId);
    // counter may be one name or several (WMS username and display name).
    var me = (Array.isArray(params.counter) ? params.counter : [params.counter])
      .map(normName_).filter(Boolean);
    var tasks = readTasks_(ss).filter(function(t) {
      if (wh && normWh_(t.warehouseId) !== wh) return false;
      if (OPEN_STATUSES.indexOf(t.status) === -1) return false;
      var assigned = normName_(t.assignedTo);
      return !assigned || me.indexOf(assigned) !== -1;
    });
    return { ok: true, tasks: tasks };
  } catch (err) {
    return { ok: false, error: errorMessage_(err) };
  }
}

// Counter creates a task. It goes to the pool (unassigned, Open): anyone signed in
// can pick it. Pallets imported for it (params.items) are stored with the task, so
// whoever picks it gets them.
function createTask(params) {
  params = params || {};
  return withLock_(function() {
    if (!params.warehouseId) throw new Error('Warehouse is required.');
    if (!params.customerNo) throw new Error('Customer number is required.');
    var counter = String(params.counter || '').trim();
    var ss = getSpreadsheet_();
    var task = addTask_(ss, {
      warehouseId: params.warehouseId,
      customerNo: params.customerNo,
      customerName: params.customerName,
      locations: params.locations,
      assignedTo: '',
      status: 'Open',
      source: 'Counter',
      createdBy: counter || 'Counter',
      notes: params.notes
    });
    var items = Array.isArray(params.items) ? params.items : [];
    if (items.length) {
      var n = replaceExpected_(ss, task, items);
      var found = findTask_(ss, task.taskId);
      writeTaskFields_(found.sheet, found.row, { 'Expected Pallets': n });
      task = findTask_(ss, task.taskId).task;
    }
    clearMonitorCache_();
    return { ok: true, task: task };
  });
}

// A counter picks a task from the pool. First come, first served: a task already
// picked by someone else is refused. Returns the task's stored pallet list, if any.
function claimTask(params) {
  params = params || {};
  return withLock_(function() {
    var ss = getSpreadsheet_();
    var found = findTask_(ss, params.taskId);
    if (!found) throw new Error('Task ' + params.taskId + ' not found.');
    var t = found.task;
    if (OPEN_STATUSES.indexOf(t.status) === -1) throw new Error('Task ' + t.taskId + ' is ' + t.status + '.');
    var me = (Array.isArray(params.counter) ? params.counter : [params.counter]).map(function(v) { return String(v || '').trim(); }).filter(Boolean);
    if (!me.length) throw new Error('Sign in to WMS first.');
    var mine = me.map(normName_);
    if (t.assignedTo && mine.indexOf(normName_(t.assignedTo)) === -1) {
      throw new Error('Already picked by ' + t.assignedTo + '.');
    }
    var updates = { 'Assigned To': t.assignedTo || me[0], 'Status': 'In Progress' };
    if (!t.startedAt) updates['Started At'] = new Date();
    writeTaskFields_(found.sheet, found.row, updates);
    SpreadsheetApp.flush();
    clearMonitorCache_();
    return { ok: true, task: findTask_(ss, t.taskId).task, items: readExpected_(ss, t.taskId), counts: taskCounts_(ss, t.taskId) };
  });
}

// The latest count of every pallet of a task, saved from any device or counter, so a
// task continued on another device (or by another counter) shows what is already done.
function taskCounts_(ss, taskId) {
  var latest = {};
  readAuditRecs_(ss).forEach(function(r) { if (r.taskId === String(taskId)) latest[r.lpn] = r; });
  return Object.keys(latest).map(function(k) {
    var r = latest[k];
    return { lpn: r.lpn, itemId: r.itemId, itemName: r.itemName, sysLocation: r.sysLocation, actualLocation: r.actualLocation,
      sysActual: r.sysActual, remaining: r.remaining, counted: r.counted, reason: r.reason, notes: r.notes,
      auditor: r.auditor, ts: r.ts, customerNo: r.customerNo, customerName: r.customerName, qtySource: r.qtySource };
  });
}
function getTaskCounts(params) {
  params = params || {};
  try {
    var ss = getSpreadsheet_();
    var found = findTask_(ss, params.taskId);
    if (!found) throw new Error('Task ' + params.taskId + ' not found.');
    return { ok: true, taskId: found.task.taskId, counts: taskCounts_(ss, found.task.taskId) };
  } catch (err) {
    return { ok: false, error: errorMessage_(err) };
  }
}

// The counter who picked a task puts it back in the pool.
function releaseTask(params) {
  params = params || {};
  return withLock_(function() {
    var ss = getSpreadsheet_();
    var found = findTask_(ss, params.taskId);
    if (!found) throw new Error('Task ' + params.taskId + ' not found.');
    var t = found.task;
    var mine = (Array.isArray(params.counter) ? params.counter : [params.counter]).map(normName_).filter(Boolean);
    if (t.assignedTo && mine.indexOf(normName_(t.assignedTo)) === -1) {
      throw new Error('This task is picked by ' + t.assignedTo + ', not you.');
    }
    writeTaskFields_(found.sheet, found.row, { 'Assigned To': '', 'Status': 'Open' });
    clearMonitorCache_();
    return { ok: true, task: findTask_(ss, t.taskId).task };
  });
}

// Replaces a task's stored pallet list. Returns how many pallets were stored.
function replaceExpected_(ss, t, items) {
  return replaceExpectedMany_(ss, [{ task: t, items: items }])[0];
}

// Replaces the stored pallet lists of several tasks in one read and one write.
// entries: [{ task, items }]; tasks listed in dropTaskIds lose their list.
function replaceExpectedMany_(ss, entries, dropTaskIds, tabName) {
  var expSheet = getOrCreateSheet_(ss, tabName || EXPECTED_TAB, EXPECTED_HEADERS);
  var width = EXPECTED_HEADERS.length;
  var drop = {};
  entries.forEach(function(e) { drop[e.task.taskId] = true; });
  (dropTaskIds || []).forEach(function(id) { drop[id] = true; });
  var lastRow = expSheet.getLastRow();
  var keep = [];
  if (lastRow >= 2) {
    keep = expSheet.getRange(2, 1, lastRow - 1, width).getValues()
      .filter(function(r) { return !drop[String(r[0])]; });
    expSheet.getRange(2, 1, lastRow - 1, width).clearContent();
  }
  var now = new Date();
  var counts = [];
  var fresh = [];
  entries.forEach(function(e) {
    var t = e.task;
    counts.push(e.items.length);
    e.items.forEach(function(i) {
      fresh.push([t.taskId, t.warehouseId, i.lpn || '', i.itemId || '', i.itemName || '', normLocs_(i.sysLocation),
        Number(i.sysActualQty || 0), i.customerNo || t.customerNo, now,
        Number(i.sysAllocQty || 0), i.sysAvailQty === null || i.sysAvailQty === undefined || i.sysAvailQty === '' ? '' : Number(i.sysAvailQty),
        i.customerName || t.customerName || '', i.inboundNo || '', i.poNo || '']);
    });
  });
  var all = keep.concat(fresh);
  if (all.length) {
    expSheet.getRange(2, 1, all.length, width).setValues(all.map(function(r) {
      while (r.length < width) r.push('');
      r[8] = sheetTime_(r[8]); return r;
    }));
    expSheet.getRange(2, 9, all.length, 1).setNumberFormat(DATE_TIME_FORMAT);
  }
  return counts;
}

// ---------------------------------------------------------------------------
// Split a task into parts for several teams. The task's pallet list is divided by
// location (a location is never split between parts), balanced by pallet count.
// Each part is a new task in the pool; the original is cancelled. Only before any
// count was saved for the task.
// ---------------------------------------------------------------------------
function splitTask(params) {
  params = params || {};
  var me = (Array.isArray(params.counter) ? params.counter : [params.counter]).map(function(v) { return String(v || '').trim(); }).filter(Boolean);
  if (!me.length) return { ok: false, error: 'Sign in to WMS first.' };
  return splitTask_(params, me[0], me.map(normName_));
}

function monitorSplitTask(params) {
  params = params || {};
  try { checkMonitorCode_(params.code); }
  catch (err) { return { ok: false, error: errorMessage_(err), authError: !!(err && err.authError) }; }
  return splitTask_(params, 'Monitor', null);
}

function splitTask_(params, by, mine) {
  return withLock_(function() {
    var parts = Math.floor(Number(params.parts));
    if (!(parts >= 2 && parts <= 20)) throw new Error('Split into 2 to 20 parts.');
    var ss = getSpreadsheet_();
    var found = findTask_(ss, params.taskId);
    if (!found) throw new Error('Task ' + params.taskId + ' not found.');
    var t = found.task;
    if (OPEN_STATUSES.indexOf(t.status) === -1) throw new Error('Task ' + t.taskId + ' is ' + t.status + '.');
    if (mine && t.assignedTo && mine.indexOf(normName_(t.assignedTo)) === -1) {
      throw new Error('This task is picked by ' + t.assignedTo + '. Only they or a supervisor can split it.');
    }
    if (taskHasCounts_(ss, t.taskId)) throw new Error('Counts are already saved for ' + t.taskId + '. Split before counting starts.');
    var items = readExpected_(ss, t.taskId);
    if (!items.length) throw new Error('Task ' + t.taskId + ' has no pallet list yet. Pull from WMS or import for it first.');

    var chunks = splitByLocation_(items, parts);
    var entries = chunks.map(function(chunk, i) {
      var locs = chunk.locations;
      var task = addTask_(ss, {
        warehouseId: t.warehouseId, customerNo: t.customerNo, customerName: t.customerName,
        locations: 'Part ' + (i + 1) + '/' + chunks.length + ': ' + (locs.length ? locs[0] + (locs.length > 1 ? ' – ' + locs[locs.length - 1] : '') : 'no location'),
        assignedTo: '', status: 'Open', source: t.source || 'Split', createdBy: by,
        notes: 'Part ' + (i + 1) + ' of ' + chunks.length + ', split from ' + t.taskId
      });
      return { task: task, items: chunk.items };
    });
    var counts = replaceExpectedMany_(ss, entries, [t.taskId]);
    entries.forEach(function(e, i) {
      var f = findTask_(ss, e.task.taskId);
      writeTaskFields_(f.sheet, f.row, { 'Expected Pallets': counts[i] });
    });
    found = findTask_(ss, t.taskId);
    writeTaskFields_(found.sheet, found.row, {
      'Status': 'Cancelled', 'Assigned To': '',
      'Notes': (t.notes ? t.notes + ' · ' : '') + 'Split into ' + entries.map(function(e) { return e.task.taskId; }).join(', ')
    });
    SpreadsheetApp.flush();
    clearMonitorCache_();
    return { ok: true, original: t.taskId, tasks: entries.map(function(e) { return findTask_(ss, e.task.taskId).task; }) };
  });
}

function taskHasCounts_(ss, taskId) {
  var master = ss.getSheetByName(MASTER_TAB);
  if (!master || master.getLastRow() < 2 || master.getLastColumn() < COL['Task ID'] + 1) return false;
  var ids = master.getRange(2, COL['Task ID'] + 1, master.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(taskId)) return true;
  return false;
}

// A list line can name several storage locations separated by commas ("A01, A02"):
// the item is spread over them and the quantity is their total.
function locList_(v) {
  return String(v || '').toUpperCase().split(/\s*[,\uFF0C;\uFF1B\n]+\s*/).map(function(x) { return x.trim(); }).filter(Boolean);
}
function normLocs_(v) { return locList_(v).join(', '); }

// Natural order for locations: A2 before A10.
function locKey_(loc) {
  return String(loc || '').toUpperCase().replace(/\d+/g, function(d) { return ('0000000000' + d).slice(-10); });
}

// Divides pallets into up to `parts` groups of whole locations, in location order,
// as even in pallet count as the locations allow.
function splitByLocation_(items, parts) {
  var byLoc = {};
  items.forEach(function(i) {
    var loc = locList_(i.sysLocation)[0] || '(no location)';
    (byLoc[loc] = byLoc[loc] || []).push(i);
  });
  var locs = Object.keys(byLoc).sort(function(a, b) { return locKey_(a) < locKey_(b) ? -1 : locKey_(a) > locKey_(b) ? 1 : 0; });
  parts = Math.min(parts, locs.length);
  var chunks = [];
  var cur = { items: [], locations: [] };
  var done = 0;
  locs.forEach(function(loc, idx) {
    var left = parts - chunks.length;            // parts still to fill, including cur
    var target = (items.length - done) / left;   // even share of what is left
    var size = byLoc[loc].length;
    var locsLeft = locs.length - idx;
    // Close the current part when adding this location overshoots more than leaving it short,
    // but keep enough locations for the remaining parts.
    if (cur.items.length && left > 1 &&
        (Math.abs(cur.items.length + size - target) > Math.abs(cur.items.length - target) || locsLeft <= left - 1)) {
      chunks.push(cur); done += cur.items.length; cur = { items: [], locations: [] };
    }
    cur.items = cur.items.concat(byLoc[loc]);
    cur.locations.push(loc);
  });
  if (cur.items.length) chunks.push(cur);
  return chunks;
}

function readExpected_(ss, taskId) {
  var seq = {};
  var exp = ss.getSheetByName(EXPECTED_TAB);
  if (!exp || exp.getLastRow() < 2) return [];
  var width = Math.min(EXPECTED_HEADERS.length, Math.max(9, exp.getLastColumn()));
  return exp.getRange(2, 1, exp.getLastRow() - 1, width).getValues()
    .filter(function(r) { return String(r[0]) === String(taskId); })
    .map(function(r) {
      return {
        lpn: expLpn_(r, seq), itemId: String(r[3] || ''), itemName: String(r[4] || ''),
        sysLocation: String(r[5] || ''), sysActualQty: Number(r[6] || 0), customerNo: String(r[7] || ''),
        sysAllocQty: Number(r[9] || 0), sysAvailQty: r[10] === '' || r[10] === undefined ? null : Number(r[10]),
        customerName: String(r[11] || ''), inboundNo: String(r[12] || ''), poNo: String(r[13] || '')
      };
    });
}

// Called after the counter loads the task's inventory: stores the expected pallet
// list (replacing any earlier upload for this task) and marks the task In Progress.
function startTask(params) {
  params = params || {};
  return withLock_(function() {
    var ss = getSpreadsheet_();
    var found = findTask_(ss, params.taskId);
    if (!found) throw new Error('Task ' + params.taskId + ' not found.');
    var t = found.task;
    var items = Array.isArray(params.items) ? params.items : [];
    var now = new Date();

    var stored = replaceExpected_(ss, t, items);

    var updates = { 'Status': 'In Progress', 'Expected Pallets': stored };
    if (!t.startedAt) updates['Started At'] = now;
    if (!t.assignedTo && params.counter) updates['Assigned To'] = String(params.counter).trim();
    writeTaskFields_(found.sheet, found.row, updates);
    SpreadsheetApp.flush();
    clearMonitorCache_();
    return { ok: true, task: findTask_(ss, t.taskId).task };
  });
}

function completeTask(params) {
  params = params || {};
  return withLock_(function() {
    var ss = getSpreadsheet_();
    var found = findTask_(ss, params.taskId);
    if (!found) throw new Error('Task ' + params.taskId + ' not found.');
    var by = Array.isArray(params.counter) ? params.counter[0] : params.counter;
    writeTaskFields_(found.sheet, found.row, {
      'Status': 'Completed', 'Completed At': new Date(), 'Completed By': String(by || '').trim()
    });
    clearMonitorCache_();
    return { ok: true, task: findTask_(ss, params.taskId).task };
  });
}

// ---------------------------------------------------------------------------
// Monitor (manager) API — every call needs the MONITOR_CODE access code
// ---------------------------------------------------------------------------

function getMonitorData(params) {
  params = params || {};
  try {
    checkMonitorCode_(params.code);
    var cache = CacheService.getScriptCache();
    var cacheKey = 'monitor_v1';
    var cached = cache.get(cacheKey);
    if (cached) return JSON.parse(cached);

    var result = buildMonitorData_(getSpreadsheet_());
    try { cache.put(cacheKey, JSON.stringify(result), 15); } catch (e) { /* too large to cache */ }
    return result;
  } catch (err) {
    return { ok: false, error: errorMessage_(err), authError: !!(err && err.authError) };
  }
}

// Supervisor creates a task from the monitor page. It goes to the pool.
function monitorCreateTask(params) {
  params = params || {};
  try {
    checkMonitorCode_(params.code);
  } catch (err) {
    return { ok: false, error: errorMessage_(err), authError: true };
  }
  return withLock_(function() {
    if (!params.warehouseId) throw new Error('Warehouse is required.');
    if (!params.customerNo) throw new Error('Customer number is required.');
    var task = addTask_(getSpreadsheet_(), {
      warehouseId: params.warehouseId,
      customerNo: params.customerNo,
      customerName: params.customerName,
      locations: params.locations,
      assignedTo: '', // every new task goes to the pool; counters pick it
      status: 'Open',
      source: 'Supervisor',
      createdBy: 'Monitor',
      notes: params.notes
    });
    clearMonitorCache_();
    return { ok: true, task: task };
  });
}

// Supervisor reassigns / reopens / cancels / completes a task.
function monitorUpdateTask(params) {
  params = params || {};
  try {
    checkMonitorCode_(params.code);
  } catch (err) {
    return { ok: false, error: errorMessage_(err), authError: true };
  }
  return withLock_(function() {
    var ss = getSpreadsheet_();
    var found = findTask_(ss, params.taskId);
    if (!found) throw new Error('Task ' + params.taskId + ' not found.');
    var updates = {};
    if (params.status) {
      var allowed = ['Open', 'In Progress', 'Completed', 'Cancelled'];
      if (allowed.indexOf(params.status) === -1) throw new Error('Unknown status ' + params.status);
      updates['Status'] = params.status;
      if (params.status === 'Completed') { updates['Completed At'] = new Date(); updates['Completed By'] = 'Monitor'; }
      if (params.status === 'Open' || params.status === 'In Progress') { updates['Completed At'] = ''; updates['Completed By'] = ''; }
    }
    if (params.assignedTo !== undefined) updates['Assigned To'] = String(params.assignedTo || '').trim();
    writeTaskFields_(found.sheet, found.row, updates);
    clearMonitorCache_();
    return { ok: true, task: findTask_(ss, params.taskId).task };
  });
}

function buildMonitorData_(ss) {
  var now = Date.now();
  var tasks = readTasks_(ss);
  var taskById = {};
  tasks.forEach(function(t) {
    t.expectedLpns = {};
    t.expected = Number(t.expectedPallets || 0);
    t.counted = 0; t.countedExpected = 0; t.extra = 0; t.noLp = 0; t.noLpUnits = 0; t.noLpStandalone = 0;
    t.variances = 0; t.netUnits = 0; t.lastActivity = ''; t.counters = {};
    t.lines = []; t.latestByLpn = {};
    taskById[t.taskId] = t;
  });

  // Expected pallets per task
  var expRows = readExpectedRows_(ss);
  if (expRows.length) {
    var seqM = {};
    expRows.forEach(function(r) {
      var t = taskById[String(r[0])];
      if (!t) return;
      var lpn = expLpn_(r, seqM);
      if (t.expectedLpns[lpn]) return;
      t.expectedLpns[lpn] = true;
      t.lines.push({ lpn: lpn, itemId: String(r[3] || '').toUpperCase(), w: Math.max(0, Number(r[6]) || 0) });
    });
    tasks.forEach(function(t) {
      var n = Object.keys(t.expectedLpns).length;
      if (n) t.expected = n;
    });
  }

  // Latest count per (task, warehouse, pallet), plus activity
  var master = ss.getSheetByName(MASTER_TAB);
  var rows = [];
  if (master && master.getLastRow() >= 2) {
    var width = Math.min(HEADERS.length, master.getLastColumn());
    rows = master.getRange(2, 1, master.getLastRow() - 1, width).getValues();
  }
  var latest = {};
  var perPallet = {};
  var counters = {};
  var recent = [];
  var startOfDay = new Date(); startOfDay.setHours(0, 0, 0, 0);

  var allRecs = [];
  rows.forEach(function(r) {
    var rec = parseAuditRow_(r);
    if (!rec.lpn) return;
    rec.noLp = rec.lpn.indexOf('NO-LP') === 0;
    allRecs.push(rec);
    latest[rec.taskId + '|' + rec.warehouseId + '|' + rec.lpn] = rec;

    var pk = rec.warehouseId + '|' + (isRowLp_(rec.lpn) ? rec.taskId + '|' : '') + rec.lpn;
    var p = perPallet[pk] = perPallet[pk] || { warehouseId: rec.warehouseId, lpn: rec.lpn, itemId: rec.itemId, tasks: {}, auditors: {}, counts: [] };
    p.tasks[rec.taskId || '(no task)'] = true;
    p.auditors[rec.auditor || '(unknown)'] = true;
    p.counts.push({ auditor: rec.auditor, taskId: rec.taskId, counted: rec.counted, ts: rec.ts });

    var c = counters[rec.auditor || '(unknown)'] = counters[rec.auditor || '(unknown)'] ||
      { name: rec.auditor || '(unknown)', lastActivity: '', countsToday: 0, countsTotal: 0, warehouseId: '', taskId: '', customerNo: '' };
    c.countsTotal++;
    if (!c.lastActivity || rec.ts > c.lastActivity) {
      c.lastActivity = rec.ts; c.warehouseId = rec.warehouseId; c.taskId = rec.taskId; c.customerNo = rec.customerNo;
    }
    if (rec.ts && new Date(rec.ts).getTime() >= startOfDay.getTime()) c.countsToday++;
    recent.push(rec);
  });

  var variances = [];
  Object.keys(latest).forEach(function(k) {
    var rec = latest[k];
    var t = taskById[rec.taskId];
    var locMismatch = rec.actualLocation && rec.sysLocation && rec.actualLocation !== rec.sysLocation &&
      locList_(rec.sysLocation).indexOf(String(rec.actualLocation).toUpperCase()) === -1;
    // A NO-LP-… pallet has no system qty of its own (it stands in for a listed pallet whose
    // label is missing), so its count is not a +variance.
    var standaloneNoLp = rec.lpn.indexOf('NO-LP') === 0;
    rec.noLp = standaloneNoLp;
    if (t) {
      t.latestByLpn[rec.lpn] = rec;
      t.counted++;
      if (t.expectedLpns[rec.lpn]) t.countedExpected++; else if (!standaloneNoLp) t.extra++;
      // Counted without an LP label: a new NO-LP-… pallet, or a listed pallet verified by item.
      if (standaloneNoLp || rec.notes.indexOf('[No-LP') === 0) { t.noLp++; t.noLpUnits += rec.counted; }
      if (standaloneNoLp) t.noLpStandalone++;
      else {
        if (rec.variance !== 0 || locMismatch) t.variances++;
        t.netUnits += rec.variance;
      }
      if (!t.lastActivity || rec.ts > t.lastActivity) t.lastActivity = rec.ts;
      t.counters[rec.auditor] = true;
    }
    if (standaloneNoLp || rec.variance !== 0 || locMismatch) variances.push(rec);
  });
  variances.sort(function(a, b) { return a.ts < b.ts ? 1 : -1; });
  // Closing snapshots (lists from another system): what moved during the count.
  var closeRows = readClosingRows_(ss);
  var withClosing = {};
  closeRows.forEach(function(r) { withClosing[String(r[0])] = true; });
  var taskIdx = {};
  tasks.forEach(function(t) { taskIdx[t.taskId] = t; });
  tasks.forEach(function(t) {
    if (!withClosing[t.taskId]) return;
    var kids = {};
    tasks.forEach(function(x) {
      if (x.recountOf !== t.taskId) return;
      Object.keys(x.latestByLpn || {}).forEach(function(lpn) { kids[lpn] = x.latestByLpn[lpn]; });
    });
    var cmp = snapshotCompare_(expRows, closeRows, t.latestByLpn, t.taskId, kids);
    if (cmp) t.closing = cmp.summary;
  });
  tasks.forEach(function(t) {
    var p = taskProgress_(t.lines, t.latestByLpn, t.expected, t.countedExpected + t.noLpStandalone);
    t.progressMode = p.mode; t.progressDone = p.done; t.progressTotal = p.total; t.progressPct = p.pct;
  });

  var duplicates = [];
  Object.keys(perPallet).forEach(function(k) {
    var p = perPallet[k];
    var taskIds = Object.keys(p.tasks);
    var auditors = Object.keys(p.auditors);
    if (taskIds.length > 1 || auditors.length > 1) {
      duplicates.push({ warehouseId: p.warehouseId, lpn: p.lpn, itemId: p.itemId, tasks: taskIds, auditors: auditors, counts: p.counts.slice(-6) });
    }
  });

  recent.sort(function(a, b) { return a.ts < b.ts ? 1 : -1; });

  var outTasks = tasks.map(function(t) {
    return {
      taskId: t.taskId, warehouseId: t.warehouseId, customerNo: t.customerNo, customerName: t.customerName,
      locations: t.locations, assignedTo: t.assignedTo, status: t.status, source: t.source,
      createdAt: t.createdAt, startedAt: t.startedAt, completedAt: t.completedAt, completedBy: t.completedBy,
      expected: t.expected, counted: t.counted, countedExpected: t.countedExpected, extra: t.extra,
      noLp: t.noLp, noLpUnits: t.noLpUnits, noLpStandalone: t.noLpStandalone,
      progressMode: t.progressMode, progressDone: t.progressDone, progressTotal: t.progressTotal, progressPct: t.progressPct,
      closing: t.closing || null, recountOf: t.recountOf || '',
      variances: t.variances, netUnits: t.netUnits, lastActivity: t.lastActivity,
      counters: Object.keys(t.counters).filter(Boolean)
    };
  });

  return {
    ok: true,
    generatedAt: new Date(now).toISOString(),
    tasks: outTasks,
    counters: Object.keys(counters).map(function(k) { return counters[k]; })
      .sort(function(a, b) { return a.lastActivity < b.lastActivity ? 1 : -1; }),
    // The newest 500 go to the screen; totals carry the full count. A task's full
    // record list is loaded on demand (getTaskRecords).
    variances: variances.slice(0, 500),
    duplicates: duplicates.slice(0, 200),
    // Records of the last 36 hours (the screen keeps today's); older ones: getActivity.
    recent: recent.filter(function(r) { return r.ts && now - new Date(r.ts).getTime() < 36 * 3600 * 1000; }).slice(0, 600),
    customers: buildCountGroups_(tasks, allRecs, expRows, null),
    totals: { records: rows.length, varianceCount: variances.length, duplicateCount: duplicates.length,
      varianceByWh: variances.reduce(function(m, v) { m[v.warehouseId] = (m[v.warehouseId] || 0) + 1; return m; }, {}) },
    archive: lastArchiveInfo_()
  };
}

// ---------------------------------------------------------------------------
// Customer count progress: several teams (tasks) count one customer's inventory in
// a warehouse at the same time. Their tasks form one "customer count":
//   baseline = the pallet lists the teams pulled from WMS or imported (Task_Expected),
//              one row per pallet (latest upload wins when teams pulled the same pallet)
//   counts   = the latest count per pallet across the group's tasks
// Item Diff = counted - remaining of the counted pallets; for an item with NO-LP pallets
// (no label, no system qty) the item's unscanned pallets are included, as in the app.
// ---------------------------------------------------------------------------
var COUNT_GROUP_DAYS = 14; // tasks of one customer created within this span are one count

function getCustomerProgress(params) {
  params = params || {};
  try {
    checkMonitorCode_(params.code);
    var key = String(params.warehouseId || '').toUpperCase() + '|' + String(params.customerNo || '').toUpperCase();
    var cache = CacheService.getScriptCache();
    var cacheKey = 'cp_' + key.replace(/[^A-Z0-9|_-]/g, '_');
    var cached = cache.get(cacheKey);
    if (cached) return JSON.parse(cached);

    var ss = getSpreadsheet_();
    var tasks = readTasks_(ss);
    var recs = readAuditRecs_(ss);
    var groups = buildCountGroups_(tasks, recs, readExpectedRows_(ss), key);
    var result = groups.length
      ? { ok: true, generatedAt: new Date().toISOString(), group: groups[0] }
      : { ok: false, error: 'No count found for ' + key + '.' };
    try { cache.put(cacheKey, JSON.stringify(result), 20); } catch (e) { /* too large to cache */ }
    return result;
  } catch (err) {
    return { ok: false, error: errorMessage_(err), authError: !!(err && err.authError) };
  }
}

// A stored list line's LP. Lines saved with a blank Pallet LP (imports without an LP
// column) each get their own placeholder ROW-n, numbered per task in sheet order, so
// they are not merged into one line. seq: { taskId: n } shared by one pass over the rows.
function expLpn_(r, seq) {
  var lpn = String(r[2] || '').trim().toUpperCase();
  if (lpn) return lpn;
  var id = String(r[0]);
  seq[id] = (seq[id] || 0) + 1;
  return 'ROW-' + seq[id];
}

// Imported rows without an LP get a placeholder ROW-n; such a line can't be scanned.
function isRowLp_(lpn) { return !lpn || /^ROW-\d+$/i.test(String(lpn)); }

// Progress of a task (same rule as the app's countProgress):
// - lines with an LP are done when counted (+ NO-LP pallets that stand in for them);
// - lines without an LP (ROW-n) are tracked by quantity per item: counted qty of that item
//   without an LP (ROW-n or NO-LP-... records) against the on-hand qty of its no-LP lines.
// A list with any no-LP line is measured in units (on-hand qty), else in pallets.
// lines: [{ lpn, itemId, w }]; latestByLpn: { lpn: rec }.
function taskProgress_(lines, latestByLpn, expectedPallets, donePallets) {
  var hasRow = lines.some(function(l) { return isRowLp_(l.lpn); });
  if (!hasRow) {
    var total = expectedPallets || lines.length;
    var done = Math.min(donePallets, total);
    return { mode: 'pallets', done: done, total: total, pct: total ? Math.round(done / total * 100) : 0 };
  }
  var unitsTotal = 0, unitsDone = 0, pool = {};
  lines.forEach(function(l) {
    unitsTotal += l.w;
    if (isRowLp_(l.lpn)) {
      var p = pool[l.itemId] = pool[l.itemId] || { need: 0, got: 0, lines: 0, cnt: 0 };
      p.need += l.w; p.lines++;
    } else if (latestByLpn[l.lpn]) unitsDone += l.w;
  });
  Object.keys(latestByLpn).forEach(function(lpn) {
    var r = latestByLpn[lpn];
    if (!(isRowLp_(lpn) || lpn.indexOf('NO-LP') === 0)) return;
    var p = pool[String(r.itemId || '').toUpperCase()];
    if (p) { p.got += r.counted; p.cnt++; }
  });
  Object.keys(pool).forEach(function(k) { unitsDone += Math.min(pool[k].got, pool[k].need); });
  if (!unitsTotal) {
    // A list without quantities (e.g. item + location only): track lines. Each count of
    // an item without an LP covers one of that item's lines.
    var linesDone = 0;
    lines.forEach(function(l) { if (!isRowLp_(l.lpn) && latestByLpn[l.lpn]) linesDone++; });
    Object.keys(pool).forEach(function(k) { linesDone += Math.min(pool[k].cnt, pool[k].lines); });
    return { mode: 'lines', done: linesDone, total: lines.length, pct: lines.length ? Math.round(linesDone / lines.length * 100) : 0 };
  }
  return { mode: 'units', done: unitsDone, total: unitsTotal, pct: Math.round(unitsDone / unitsTotal * 100) };
}

// Count history before a time, newest first, optionally for one counter (name contains)
// and one warehouse. Pages with `before`. Read-only.
function getActivity(params) {
  params = params || {};
  try {
    checkMonitorCode_(params.code);
    var before = params.before ? new Date(params.before).getTime() : Date.now();
    var q = String(params.counter || '').trim().toLowerCase();
    var wh = String(params.warehouseId || '').toUpperCase();
    var limit = Math.min(500, Math.max(1, Number(params.limit) || 200));
    var recs = readAuditRecs_(getSpreadsheet_()).filter(function(r) {
      var t = r.ts ? new Date(r.ts).getTime() : 0;
      return t && t < before && (!wh || r.warehouseId.toUpperCase() === wh) && (!q || r.auditor.toLowerCase().indexOf(q) !== -1);
    }).sort(function(a, b) { return a.ts < b.ts ? 1 : -1; });
    return { ok: true, records: recs.slice(0, limit), more: recs.length > limit, total: recs.length };
  } catch (err) {
    return { ok: false, error: errorMessage_(err), authError: !!(err && err.authError) };
  }
}

// ---------------------------------------------------------------------------
// Closing snapshot: for lists imported from another system (no live WMS check), an
// export of that system at the end of the count. Per item and location:
//   same in both exports      -> nothing moved: the count stands
//   changed, count = closing  -> counted after the picking: fine
//   changed, count = opening  -> counted before the picking: fine
//   changed, neither          -> recount
// Quantities compared are remaining (on hand - allocated), as in the report.
// ---------------------------------------------------------------------------
function setClosingSnapshot(params) {
  params = params || {};
  return withLock_(function() {
    var ss = getSpreadsheet_();
    var found = findTask_(ss, params.taskId);
    if (!found) throw new Error('Task ' + params.taskId + ' not found.');
    var items = Array.isArray(params.items) ? params.items : [];
    if (!items.length) throw new Error('The closing snapshot has no rows for this task.');
    var n = replaceExpectedMany_(ss, [{ task: found.task, items: items }], [], CLOSING_TAB)[0];
    clearMonitorCache_();
    var cmp = snapshotCompareForTask_(ss, found.task.taskId);
    return { ok: true, lines: n, summary: cmp ? cmp.summary : null };
  });
}

function readClosingRows_(ss) {
  var sh = ss.getSheetByName(CLOSING_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, Math.min(EXPECTED_HEADERS.length, sh.getLastColumn())).getValues();
}

// Remaining per ITEM|LOCATION of one task's list rows; also the newest upload time.
function snapshotQty_(rows, taskId) {
  var q = {}, at = 0;
  rows.forEach(function(r) {
    if (String(r[0]) !== String(taskId)) return;
    var k = String(r[3] || '').toUpperCase() + '|' + String(r[5] || '').toUpperCase();
    var onHand = Number(r[6]) || 0, alloc = Number(r[9]) || 0;
    var rem = r.length > 10 && r[10] !== '' && r[10] !== null ? Number(r[10]) : onHand - alloc;
    q[k] = (q[k] || 0) + rem;
    var t = timeOf_(r[8]); if (t > at) at = t;
  });
  return { q: q, at: at };
}

// openRows/closeRows: Task_Expected / Task_Closing values; latestByLpn: the task's latest
// count per pallet. Returns null when the task has no closing snapshot.
// childLatest: latest counts of the task's recount tasks; where they counted an item and
// location, their count replaces the first one.
function snapshotCompare_(openRows, closeRows, latestByLpn, taskId, childLatest) {
  var close = snapshotQty_(closeRows, taskId);
  if (!close.at) return null;
  var open = snapshotQty_(openRows, taskId);
  // A line over several locations: a count at one of them belongs to that line.
  var alias = snapshotAlias_(openRows.concat(closeRows), taskId);
  // Where each listed pallet is (counts are keyed by the list's location).
  var listLoc = {};
  openRows.forEach(function(r) {
    if (String(r[0]) !== String(taskId)) return;
    var lpn = String(r[2] || '').toUpperCase();
    if (lpn) listLoc[lpn] = String(r[5] || '').toUpperCase();
  });
  var sumByKey = function(byLpn) {
    var out = {};
    Object.keys(byLpn || {}).forEach(function(lpn) {
      var rec = byLpn[lpn];
      var loc = listLoc[lpn] || String(rec.actualLocation || rec.sysLocation || '').toUpperCase();
      var k = String(rec.itemId || '').toUpperCase() + '|' + loc;
      k = alias[k] || k;
      out[k] = (out[k] || 0) + (Number(rec.counted) || 0);
    });
    return out;
  };
  var counted = sumByKey(latestByLpn);
  var recounted = sumByKey(childLatest);
  Object.keys(recounted).forEach(function(k) { counted[k] = recounted[k]; });
  var keys = {};
  Object.keys(open.q).concat(Object.keys(close.q)).forEach(function(k) { keys[k] = true; });
  var byKey = {}, s = { closingAt: new Date(close.at).toISOString(), keys: 0, moved: 0, movedCounted: 0, matchClosing: 0, matchOpening: 0, recount: 0, recounted: 0 };
  Object.keys(keys).forEach(function(k) {
    var o = open.q[k] || 0, c = close.q[k] || 0, n = counted[k];
    s.keys++;
    var st = 'same';
    if (o !== c) {
      s.moved++;
      if (n === undefined) st = 'moved-not-counted';
      else {
        s.movedCounted++;
        if (n === c) { st = 'match-closing'; s.matchClosing++; }
        else if (n === o) { st = 'match-opening'; s.matchOpening++; }
        else { st = 'recount'; s.recount++; }
      }
    }
    var re = recounted[k] !== undefined;
    if (re && st !== 'same') s.recounted++;
    byKey[k] = { open: o, close: c, counted: n === undefined ? null : n, status: st, recounted: re };
  });
  return { byKey: byKey, summary: s, listLoc: listLoc, alias: alias };
}

// ITEM|ONE-LOCATION -> ITEM|"A01, A02" for list lines over several locations.
function snapshotAlias_(rows, taskId) {
  var alias = {};
  rows.forEach(function(r) {
    if (String(r[0]) !== String(taskId)) return;
    var locs = locList_(r[5]);
    if (locs.length < 2) return;
    var item = String(r[3] || '').toUpperCase(), full = item + '|' + String(r[5] || '').toUpperCase();
    locs.forEach(function(l) { if (!alias[item + '|' + l]) alias[item + '|' + l] = full; });
  });
  return alias;
}

function snapshotCompareForTask_(ss, taskId) {
  var latest = {};
  readAuditRecs_(ss).forEach(function(rec) { if (rec.taskId === String(taskId)) latest[rec.lpn] = rec; });
  return snapshotCompare_(readExpectedRows_(ss), readClosingRows_(ss), latest, taskId);
}

// Latest count per pallet of the recount tasks made from taskId (see monitorCreateRecountTask).
function childLatest_(tasks, recs, taskId) {
  var kids = {};
  tasks.forEach(function(t) { if (t.recountOf === String(taskId)) kids[t.taskId] = true; });
  var out = {};
  recs.forEach(function(rec) { if (kids[rec.taskId]) out[rec.lpn] = rec; });
  return out;
}

// Supervisor: a new task in the pool with only the pallets to recount of a task (the
// Recount list). With a closing snapshot, it lists the closing quantities of those
// items and locations (all pallets there); else the task's list rows of those pallets.
// Its counts replace the first counts on the original task's Recount list.
function monitorCreateRecountTask(params) {
  params = params || {};
  try {
    checkMonitorCode_(params.code);
  } catch (err) {
    return { ok: false, error: errorMessage_(err), authError: true };
  }
  return withLock_(function() {
    var ss = getSpreadsheet_();
    var found = findTask_(ss, params.taskId);
    if (!found) throw new Error('Task ' + params.taskId + ' not found.');
    var t = found.task;
    var lpns = {};
    (Array.isArray(params.lpns) ? params.lpns : []).forEach(function(l) { lpns[String(l).toUpperCase()] = true; });
    if (!Object.keys(lpns).length) throw new Error('Nothing to recount.');
    var recs = {};
    readAuditRecs_(ss).forEach(function(rec) { if (rec.taskId === t.taskId && lpns[rec.lpn]) recs[rec.lpn] = rec; });
    var openRows = readExpectedRows_(ss).filter(function(r) { return String(r[0]) === t.taskId; });
    var closeRows = readClosingRows_(ss).filter(function(r) { return String(r[0]) === t.taskId; });
    var listLoc = {};
    openRows.forEach(function(r) { if (r[2]) listLoc[String(r[2]).toUpperCase()] = String(r[5] || '').toUpperCase(); });
    var alias = snapshotAlias_(openRows.concat(closeRows), t.taskId);
    var keys = {}, wantLp = {};
    Object.keys(lpns).forEach(function(lpn) {
      var rec = recs[lpn];
      var loc = listLoc[lpn] || (rec ? String(rec.actualLocation || rec.sysLocation || '').toUpperCase() : '');
      if (rec) { var rk = String(rec.itemId || '').toUpperCase() + '|' + loc; keys[alias[rk] || rk] = true; }
      wantLp[lpn] = true;
    });
    var keyOf = function(r) { return String(r[3] || '').toUpperCase() + '|' + String(r[5] || '').toUpperCase(); };
    var rows = closeRows.length
      ? closeRows.filter(function(r) { return keys[keyOf(r)]; })
      : openRows.filter(function(r) { return wantLp[String(r[2] || '').toUpperCase()] || (!r[2] && keys[keyOf(r)]); });
    var items = rows.map(function(r) {
      return { lpn: String(r[2] || ''), itemId: r[3], itemName: r[4], sysLocation: r[5], sysActualQty: r[6],
        customerNo: r[7], sysAllocQty: r[9], sysAvailQty: r[10], customerName: r[11], inboundNo: r[12], poNo: r[13] };
    });
    // Pallets counted but not on any list row (e.g. found elsewhere): recount at the count's location.
    Object.keys(wantLp).forEach(function(lpn) {
      var rec = recs[lpn];
      if (!rec || rec.lpn.indexOf('NO-LP') === 0 || listLoc[lpn] !== undefined) return;
      items.push({ lpn: lpn, itemId: rec.itemId, itemName: rec.itemName, sysLocation: rec.actualLocation || rec.sysLocation,
        sysActualQty: rec.remaining, sysAllocQty: 0, sysAvailQty: '', customerNo: rec.customerNo || t.customerNo });
    });
    if (!items.length) throw new Error('Could not find the list rows of these pallets.');
    var locs = {};
    items.forEach(function(i) { if (i.sysLocation) locs[i.sysLocation] = true; });
    var task = addTask_(ss, {
      warehouseId: t.warehouseId, customerNo: t.customerNo, customerName: t.customerName,
      locations: Object.keys(locs).slice(0, 30).join(', '),
      assignedTo: '', status: 'Open', source: 'Recount', createdBy: 'Monitor',
      notes: 'Recount of ' + t.taskId + (closeRows.length ? ' (closing snapshot qty)' : ''),
      recountOf: t.taskId
    });
    var n = replaceExpected_(ss, task, items);
    var f2 = findTask_(ss, task.taskId);
    writeTaskFields_(f2.sheet, f2.row, { 'Expected Pallets': n });
    clearMonitorCache_();
    return { ok: true, task: findTask_(ss, task.taskId).task, pallets: n };
  });
}

var SNAPSHOT_LABEL_ = {
  'match-closing': 'Moved during count: matches closing snapshot',
  'match-opening': 'Moved during count: matches opening snapshot',
  'recount': 'Moved during count: recount'
};

// Records of one task, or of several (taskIds), latest count per pallet, newest first,
// plus what is not counted yet. Read-only.
function getRecords(params) {
  params = params || {};
  try {
    checkMonitorCode_(params.code);
    var ss = getSpreadsheet_();
    var ids = (params.taskIds || (params.taskId ? [params.taskId] : [])).map(String);
    var want = {};
    ids.forEach(function(id) { want[id] = true; });
    var tasks = readTasks_(ss).filter(function(t) { return want[t.taskId]; });
    var latest = {}, history = {}, palletTasks = {}, palletCounters = {};
    readAuditRecs_(ss).forEach(function(rec) {
      if (!want[rec.taskId]) return;
      rec.noLp = rec.lpn.indexOf('NO-LP') === 0;
      var k = rec.taskId + '|' + rec.lpn;
      latest[k] = rec;
      history[k] = (history[k] || 0) + 1;
      var pk = rec.warehouseId + '|' + (isRowLp_(rec.lpn) ? rec.taskId + '|' : '') + rec.lpn;
      (palletTasks[pk] = palletTasks[pk] || {})[rec.taskId] = true;
      (palletCounters[pk] = palletCounters[pk] || {})[rec.auditor] = true;
    });
    var records = Object.keys(latest).map(function(k) {
      var r = latest[k];
      var pk = r.warehouseId + '|' + (isRowLp_(r.lpn) ? r.taskId + '|' : '') + r.lpn;
      r.times = history[k];
      // Double = the pallet was counted in two tasks or by two counters (same as the
      // Doubles card); a recount by the same counter is shown as "counted 2x" only.
      r.double = Object.keys(palletTasks[pk]).length > 1 || Object.keys(palletCounters[pk]).length > 1;
      return r;
    }).sort(function(a, b) { return a.ts < b.ts ? 1 : -1; });

    // Not counted yet: listed pallets with an LP, and per item the quantity of no-LP lines
    // not covered by counts of that item without an LP.
    var notCounted = [];
    var expRows = readExpectedRows_(ss);
    tasks.forEach(function(t) {
      var byLpn = {};
      records.forEach(function(r) { if (r.taskId === t.taskId) byLpn[r.lpn] = r; });
      var pool = {};
      var seen = {};
      var seqR = {};
      expRows.forEach(function(r) {
        if (String(r[0]) !== t.taskId) return;
        var lpn = expLpn_(r, seqR);
        if (seen[lpn]) return;
        seen[lpn] = true;
        var line = { taskId: t.taskId, customerNo: t.customerNo, lpn: lpn, itemId: String(r[3] || ''), itemName: String(r[4] || ''),
          sysLocation: String(r[5] || ''), onHand: Number(r[6]) || 0,
          remaining: r.length > 10 && r[10] !== '' && r[10] !== null ? Number(r[10]) : (Number(r[6]) || 0) - (Number(r[9]) || 0) };
        if (isRowLp_(lpn)) {
          var k = line.itemId.toUpperCase();
          var p = pool[k] = pool[k] || { item: line, need: 0, got: 0, lines: 0, cnt: 0, locs: {} };
          p.need += line.onHand; p.lines++; p.locs[line.sysLocation] = true;
        } else if (!byLpn[lpn]) notCounted.push(line);
      });
      Object.keys(byLpn).forEach(function(lpn) {
        var r = byLpn[lpn];
        if (!(isRowLp_(lpn) || r.noLp)) return;
        var p = pool[String(r.itemId || '').toUpperCase()];
        if (p) { p.got += r.counted; p.cnt++; }
      });
      Object.keys(pool).forEach(function(k) {
        var p = pool[k];
        if (!p.need) {
          // Lines without a quantity: not counted while the item has fewer counts than lines.
          if (p.cnt >= p.lines) return;
          notCounted.push({ taskId: t.taskId, customerNo: t.customerNo, lpn: '(no LP, no qty)', itemId: p.item.itemId, itemName: p.item.itemName,
            sysLocation: Object.keys(p.locs).filter(Boolean).slice(0, 6).join(', '), onHand: '', remaining: '',
            linesLeft: p.lines - p.cnt, byQty: false, byLine: true });
          return;
        }
        if (p.got >= p.need) return;
        notCounted.push({ taskId: t.taskId, customerNo: t.customerNo, lpn: '(no LP)', itemId: p.item.itemId, itemName: p.item.itemName,
          sysLocation: Object.keys(p.locs).filter(Boolean).slice(0, 6).join(', '), onHand: p.need, remaining: p.need - p.got, byQty: true });
      });
    });
    // Lists from another system: compare with the closing snapshot, if one was imported.
    // Recount tasks made from these tasks: their counts replace the first ones.
    var closeRows = readClosingRows_(ss);
    var snapshots = {};
    var allTasks = readTasks_(ss);
    var allRecs = null;
    tasks.forEach(function(t) {
      if (!allTasks.some(function(x) { return x.recountOf === t.taskId; })) return;
      allRecs = allRecs || readAuditRecs_(ss);
      var kids = childLatest_(allTasks, allRecs, t.taskId);
      t.childLatest = kids;
      t.recountTasks = allTasks.filter(function(x) { return x.recountOf === t.taskId; })
        .map(function(x) { return { taskId: x.taskId, status: x.status, assignedTo: x.assignedTo }; });
      // Pallets with an LP recounted in a recount task (live WMS check tasks).
      records.forEach(function(r) {
        if (r.taskId !== t.taskId) return;
        var c = kids[r.lpn];
        if (!c) return;
        r.recount = { taskId: c.taskId, counted: c.counted, variance: c.variance, ts: c.ts };
        r.qtySource = c.variance === 0 ? 'Recounted: OK (' + c.counted + ')' : 'Recounted: still differs (' + c.counted + ', diff ' + c.variance + ')';
      });
    });
    if (closeRows.length) {
      tasks.forEach(function(t) {
        var byLpn = {};
        records.forEach(function(r) { if (r.taskId === t.taskId) byLpn[r.lpn] = r; });
        var cmp = snapshotCompare_(expRows, closeRows, byLpn, t.taskId, t.childLatest);
        if (!cmp) return;
        snapshots[t.taskId] = cmp.summary;
        records.forEach(function(r) {
          if (r.taskId !== t.taskId) return;
          var loc = cmp.listLoc[r.lpn] || String(r.actualLocation || r.sysLocation || '').toUpperCase();
          var rk = String(r.itemId || '').toUpperCase() + '|' + loc;
          var k = cmp.byKey[cmp.alias[rk] || rk];
          if (!k || k.status === 'same') return;
          r.snapshot = k;
          if (k.recounted) {
            r.qtySource = k.status === 'recount'
              ? 'Recounted: still differs (' + k.counted + ' vs ' + k.close + ' at close)'
              : 'Recounted: OK (' + k.counted + ')';
          } else if (!r.qtySource || r.qtySource === 'List') r.qtySource = SNAPSHOT_LABEL_[k.status] || r.qtySource;
        });
      });
    }
    tasks.forEach(function(t) { delete t.childLatest; });
    return { ok: true, generatedAt: new Date().toISOString(), tasks: tasks, task: tasks[0] || null, records: records, notCounted: notCounted, snapshots: snapshots };
  } catch (err) {
    return { ok: false, error: errorMessage_(err), authError: !!(err && err.authError) };
  }
}

// Every pallet counted for one task (latest count per pallet), newest first, plus the
// task's listed pallets not counted yet. Read-only. (v2.7.3 name; same as getRecords.)
function getTaskRecords(params) {
  params = params || {};
  return getRecords({ code: params.code, taskIds: [params.taskId] });
}

// Counted records for the export on the monitor: one warehouse (or all), optionally one
// customer, the latest count per task and pallet or every count. Read-only; rows are
// arrays in EXPORT_COLUMNS order to keep the reply small.
var EXPORT_COLUMNS = ['Time', 'Warehouse', 'Task ID', 'Customer No', 'Customer Name', 'Pallet LP', 'Item ID',
  'Description', 'Sys Location', 'Actual Location', 'On Hand', 'Remaining', 'Counted', 'Diff (counted - remaining)',
  'Counter', 'Reason', 'Notes', 'Times Counted'];
function getCountRecords(params) {
  params = params || {};
  try {
    checkMonitorCode_(params.code);
    var wh = String(params.warehouseId || '').toUpperCase();
    var cust = String(params.customerNo || '').trim().toUpperCase();
    var every = !!params.everyCount;
    var recs = readAuditRecs_(getSpreadsheet_()).filter(function(r) {
      return (!wh || r.warehouseId.toUpperCase() === wh) && (!cust || r.customerNo.toUpperCase() === cust);
    });
    var times = {};
    recs.forEach(function(r) { var k = r.taskId + '|' + r.warehouseId + '|' + r.lpn; times[k] = (times[k] || 0) + 1; });
    if (!every) {
      var latest = {};
      recs.forEach(function(r) { latest[r.taskId + '|' + r.warehouseId + '|' + r.lpn] = r; });
      recs = Object.keys(latest).map(function(k) { return latest[k]; });
    }
    recs.sort(function(a, b) { return a.ts < b.ts ? -1 : a.ts > b.ts ? 1 : 0; });
    return {
      ok: true, generatedAt: new Date().toISOString(), columns: EXPORT_COLUMNS,
      rows: recs.map(function(r) {
        var noLp = r.lpn.indexOf('NO-LP') === 0;
        return [r.ts, r.warehouseId, r.taskId, r.customerNo, r.customerName, r.lpn, r.itemId, r.itemName,
          r.sysLocation, r.actualLocation, r.sysActual, noLp ? '' : r.remaining, r.counted, noLp ? 'No LP' : r.variance,
          r.auditor, r.reason, r.notes, times[r.taskId + '|' + r.warehouseId + '|' + r.lpn], r.qtySource];
      })
    };
  } catch (err) {
    return { ok: false, error: errorMessage_(err), authError: !!(err && err.authError) };
  }
}

function readExpectedRows_(ss) {
  var exp = ss.getSheetByName(EXPECTED_TAB);
  if (!exp || exp.getLastRow() < 2) return [];
  var width = Math.min(EXPECTED_HEADERS.length, exp.getLastColumn());
  return exp.getRange(2, 1, exp.getLastRow() - 1, width).getValues();
}

// One Master_Audit_Log row as a count record.
function parseAuditRow_(r) {
  var remCell = r[COL['Remaining']];
  return {
    ts: toIso_(r[COL['Timestamp']]),
    warehouseId: String(r[COL['Warehouse ID']] || ''),
    auditor: String(r[COL['Auditor']] || ''),
    lpn: String(r[COL['Pallet LP']] || '').toUpperCase(),
    sysLocation: String(r[COL['Sys Location']] || ''),
    actualLocation: String(r[COL['Actual Location']] || ''),
    itemId: String(r[COL['Item ID']] || ''),
    itemName: String(r[COL['Item Description']] || ''),
    sysActual: Number(r[COL['Sys Actual']] || 0),
    remaining: Number(remCell || 0),
    counted: Number(r[COL['Counted Qty']] || 0),
    // Diff = counted - remaining (as in the report). Rows without Remaining: the sheet's Variance.
    variance: remCell === '' || remCell === null || remCell === undefined
      ? Number(r[COL['Variance']] || 0)
      : Number(r[COL['Counted Qty']] || 0) - Number(remCell || 0),
    reason: String(r[COL['Reason']] || ''),
    notes: String(r[COL['Notes']] || ''),
    taskId: String(r[COL['Task ID']] || ''),
    customerNo: String(r[COL['Customer No']] || ''),
    customerName: String(r[COL['Customer Name']] || ''),
    qtySource: String(r[COL['Qty Source']] || '')
  };
}

function readAuditRecs_(ss) {
  var master = ss.getSheetByName(MASTER_TAB);
  if (!master || master.getLastRow() < 2) return [];
  var width = Math.min(HEADERS.length, master.getLastColumn());
  return master.getRange(2, 1, master.getLastRow() - 1, width).getValues().map(parseAuditRow_).filter(function(r) { return r.lpn; });
}

// tasks: readTasks_ rows; recs: audit records in sheet order; expRows: Task_Expected values.
// onlyKey: 'WH|CUSTOMER' to build one group with its item report; null for all summaries.
function buildCountGroups_(tasks, recs, expRows, onlyKey) {
  var now = Date.now();
  var dayMs = 24 * 3600 * 1000;
  var keyOf = function(t) { return String(t.warehouseId || '').toUpperCase() + '|' + String(t.customerNo || '').toUpperCase(); };
  var byKey = {};
  tasks.forEach(function(t) {
    if (t.status === 'Cancelled' || !t.customerNo) return;
    var k = keyOf(t);
    if (onlyKey && k !== onlyKey) return;
    (byKey[k] = byKey[k] || []).push(t);
  });

  var taskGroup = {};
  var groups = [];
  Object.keys(byKey).forEach(function(k) {
    var list = byKey[k].slice().sort(function(a, b) { return timeOf_(b.createdAt) - timeOf_(a.createdAt); });
    var anchor = timeOf_(list[0].createdAt);
    var inGroup = list.filter(function(t) { return timeOf_(t.createdAt) >= anchor - COUNT_GROUP_DAYS * dayMs; });
    var active = inGroup.some(function(t) { return OPEN_STATUSES.indexOf(t.status) !== -1; });
    // Show a finished count for 7 days after its last task closed.
    var lastClose = Math.max.apply(null, inGroup.map(function(t) { return timeOf_(t.completedAt) || timeOf_(t.createdAt); }));
    if (!active && !onlyKey && now - lastClose > 7 * dayMs) return;
    var g = { key: k, warehouseId: list[0].warehouseId, customerNo: list[0].customerNo,
      customerName: (inGroup.filter(function(t) { return t.customerName; })[0] || {}).customerName || '',
      active: active, tasks: inGroup, taskIds: {} };
    inGroup.forEach(function(t) { g.taskIds[t.taskId] = true; taskGroup[t.taskId] = g; });
    groups.push(g);
  });

  // Baseline: one row per pallet across the group's pallet lists (latest upload wins).
  groups.forEach(function(g) { g.baseline = {}; g.lastUpload = 0; });
  var seqB = {};
  expRows.forEach(function(r) {
    var g = taskGroup[String(r[0])];
    if (!g) return;
    var lpn = expLpn_(r, seqB);
    lpn = isRowLp_(lpn) ? String(r[0]) + '|' + lpn : lpn; // ROW-n is unique only within its task
    var at = timeOf_(r[8]);
    var prev = g.baseline[lpn];
    if (prev && prev.at > at) return;
    var sysActual = Number(r[6] || 0), alloc = Number(r[9] || 0);
    var avail = r.length > 10 && r[10] !== '' && r[10] !== null ? Number(r[10]) : sysActual - alloc;
    g.baseline[lpn] = { lpn: lpn, row: lpn.indexOf('|') !== -1, itemId: String(r[3] || ''), itemName: String(r[4] || ''), loc: String(r[5] || ''),
      sysActual: sysActual, rem: avail, at: at, taskId: String(r[0]) };
    if (at > g.lastUpload) g.lastUpload = at;
  });

  // Counts: latest per pallet across the group's tasks; note pallets counted by 2+ tasks.
  groups.forEach(function(g) { g.counts = {}; g.countTasks = {}; g.taskStats = {}; g.lastActivity = ''; });
  recs.forEach(function(rec) {
    var g = taskGroup[rec.taskId];
    if (!g) return;
    var key = isRowLp_(rec.lpn) ? rec.taskId + '|' + rec.lpn : rec.lpn;
    g.counts[key] = rec;
    (g.countTasks[key] = g.countTasks[key] || {})[rec.taskId] = true;
    if (rec.ts > g.lastActivity) g.lastActivity = rec.ts;
  });

  return groups.map(function(g) { return summarizeCountGroup_(g, !!onlyKey); })
    .sort(function(a, b) { return (b.active - a.active) || String(b.lastActivity).localeCompare(String(a.lastActivity)); });
}

function summarizeCountGroup_(g, withItems) {
  var items = {};
  var item = function(id, name) {
    var k = String(id || '(no item)');
    var it = items[k] = items[k] || { itemId: k, itemName: '', sysPallets: 0, countedPallets: 0, noLpPallets: 0,
      extraPallets: 0, sysQty: 0, remQty: 0, countedQty: 0, countedRem: 0, uncountedRem: 0, locMismatch: 0, pending: [],
      unscanned: [], noLpRecs: [], pairedPallets: 0, pairedRem: 0,
      lpW: 0, lpDoneW: 0, rowW: 0, rowGot: 0, rowRem: 0, rowLines: 0, rowCnt: 0, rowLocs: {} };
    if (!it.itemName && name && name !== k) it.itemName = name;
    return it;
  };
  var taskStats = {};
  g.tasks.forEach(function(t) { taskStats[t.taskId] = { counted: 0, lastActivity: '' }; });

  Object.keys(g.baseline).forEach(function(lpn) {
    var b = g.baseline[lpn];
    var it = item(b.itemId, b.itemName);
    it.sysPallets++; it.sysQty += b.sysActual; it.remQty += b.rem;
    var c = g.counts[lpn];
    var w = Math.max(0, b.sysActual);
    if (b.row) {
      // A line without an LP: tracked by quantity per item (see below), not as a pallet.
      it.rowW += w; it.rowRem += b.rem; it.rowLines++; it.rowLocs[b.loc] = true;
      if (c) { it.rowGot += c.counted; it.rowCnt++; it.countedQty += c.counted; }
      return;
    }
    it.lpW += w; if (c) it.lpDoneW += w;
    if (c) {
      it.countedPallets++; it.countedQty += c.counted; it.countedRem += b.rem;
      if (c.actualLocation && b.loc && locList_(b.loc).indexOf(String(c.actualLocation).toUpperCase()) === -1) it.locMismatch++;
    } else {
      it.uncountedRem += b.rem;
      it.unscanned.push({ lpn: lpn, loc: b.loc, rem: b.rem });
    }
  });
  var duplicates = 0;
  Object.keys(g.counts).forEach(function(lpn) {
    var c = g.counts[lpn];
    if (Object.keys(g.countTasks[lpn]).length > 1) duplicates++;
    var ts = taskStats[c.taskId];
    if (ts) { ts.counted++; if (c.ts > ts.lastActivity) ts.lastActivity = c.ts; }
    if (g.baseline[lpn]) return;
    var it = item(c.itemId, c.itemName);
    it.countedQty += c.counted;
    if (lpn.indexOf('NO-LP') === 0) {
      it.noLpPallets++;
      // Counts without an LP fill the item's no-LP lines first; else they stand in for
      // unscanned pallets of the item.
      if (it.rowLines > 0) { it.rowGot += c.counted; it.rowCnt++; } else it.noLpRecs.push(c);
    }
    else { it.extraPallets++; it.countedRem += c.remaining; } // found, but on no team's list
  });

  var s = { sysPallets: 0, donePallets: 0, countedPallets: 0, noLpPallets: 0, extraPallets: 0,
    sysQty: 0, remQty: 0, countedQty: 0, countedRem: 0, todoRem: 0, diff: 0, unitsTotal: 0, unitsDone: 0, rowLines: 0,
    items: 0, itemsDone: 0, itemsMatch: 0, itemsShort: 0, itemsOver: 0, itemsNotStarted: 0, locMismatch: 0 };
  var list = Object.keys(items).map(function(k) {
    var it = items[k];
    var started = it.countedPallets + it.noLpPallets + it.extraPallets + it.rowGot > 0;
    pairNoLp_(it);
    // Lines without an LP: the share of them covered by quantity counted (on-hand basis);
    // their remaining qty counts in that share, so a part-way count shows no false short.
    // (lines without a quantity: one count of the item covers one line)
    var rowFrac = it.rowW > 0 ? Math.min(1, it.rowGot / it.rowW) : (it.rowLines ? Math.min(1, it.rowCnt / it.rowLines) : 0);
    var rowCountedRem = Math.round(it.rowRem * rowFrac);
    it.rowDone = Math.min(it.rowGot, it.rowW);
    var lpPallets = it.sysPallets - it.rowLines;
    var covered = it.countedPallets + it.pairedPallets;
    var done = (lpPallets ? covered >= lpPallets : true) && (it.rowLines ? rowFrac >= 1 : true) && (it.sysPallets ? true : started);
    it.diff = !started ? null : it.countedQty - it.countedRem - it.pairedRem - rowCountedRem;
    // Only lines without a quantity: nothing to compare against.
    var noQty = it.rowLines > 0 && it.rowW === 0 && lpPallets === 0;
    if (noQty) it.diff = null;
    if (it.rowLines) {
      it.rowTodo = Math.max(0, it.rowRem - rowCountedRem);
      if (it.rowTodo > 0 && it.pending.length < 40) {
        it.pending.push({ lpn: '(no LP) ' + it.rowLines + ' line' + (it.rowLines > 1 ? 's' : ''), loc: Object.keys(it.rowLocs).filter(Boolean).slice(0, 4).join(', '), rem: it.rowTodo });
      }
    }
    // Pallet counts in the report: lines without an LP count by the covered share.
    it.countedPallets += Math.round(it.rowLines * rowFrac);
    it.status = !started ? 'NOT_STARTED' : !done ? 'IN_PROGRESS' : noQty ? 'COUNTED' : it.diff === 0 ? 'MATCH' : it.diff < 0 ? 'SHORT' : 'OVER';
    s.items++; s.sysPallets += it.sysPallets; s.donePallets += covered + Math.round(it.rowLines * rowFrac); s.countedPallets += it.countedPallets;
    s.noLpPallets += it.noLpPallets; s.extraPallets += it.extraPallets; s.sysQty += it.sysQty; s.remQty += it.remQty;
    s.countedQty += it.countedQty; s.countedRem += it.countedRem + it.pairedRem + rowCountedRem; s.locMismatch += it.locMismatch;
    s.unitsTotal += it.lpW + it.rowW;
    s.unitsDone += it.lpDoneW + Math.min(it.rowGot, it.rowW);
    if (it.rowLines) s.rowLines++;
    if (it.diff !== null) s.diff += it.diff;
    s.todoRem += it.uncountedRem - it.pairedRem + (it.rowTodo || 0);
    if (done) s.itemsDone++;
    if (it.status === 'MATCH') s.itemsMatch++;
    if (it.status === 'SHORT') s.itemsShort++;
    if (it.status === 'OVER') s.itemsOver++;
    if (it.status === 'NOT_STARTED') s.itemsNotStarted++;
    it.countedRem += rowCountedRem; // shown as "Rem. counted pallets" in the item report
    delete it.unscanned; delete it.noLpRecs; delete it.rowLocs;
    return it;
  });
  s.duplicates = duplicates;
  // Same rule as a task: in units when some lines have no LP, else in pallets.
  if (s.rowLines && s.unitsTotal) {
    s.progressMode = 'units'; s.progressDone = s.unitsDone; s.progressTotal = s.unitsTotal;
  } else {
    s.progressMode = 'pallets'; s.progressDone = s.donePallets; s.progressTotal = s.sysPallets;
  }
  s.progressPct = s.progressTotal ? Math.min(100, Math.round(s.progressDone / s.progressTotal * 100)) : 0;

  var out = {
    key: g.key, warehouseId: g.warehouseId, customerNo: g.customerNo, customerName: g.customerName,
    active: g.active, lastActivity: g.lastActivity,
    baselineAt: g.lastUpload ? new Date(g.lastUpload).toISOString() : '',
    teams: g.tasks.map(function(t) {
      var ts = taskStats[t.taskId] || {};
      return { taskId: t.taskId, assignedTo: t.assignedTo, status: t.status, locations: t.locations,
        counted: ts.counted || 0, lastActivity: ts.lastActivity || '', hasList: false };
    }),
    summary: s
  };
  var withList = {};
  Object.keys(g.baseline).forEach(function(lpn) { withList[g.baseline[lpn].taskId] = true; });
  out.teams.forEach(function(t) { t.hasList = !!withList[t.taskId]; });
  if (withItems) {
    out.items = list.sort(function(a, b) {
      var rank = { SHORT: 0, OVER: 1, IN_PROGRESS: 2, NOT_STARTED: 3, COUNTED: 4, MATCH: 5 };
      return (rank[a.status] - rank[b.status]) || Math.abs(b.diff || 0) - Math.abs(a.diff || 0) || a.itemId.localeCompare(b.itemId);
    });
  }
  return out;
}

// Each NO-LP pallet (no label, no system qty) stands in for one unscanned listed pallet of
// the same item: one at the same location if there is one, else the next unscanned one.
// Their remaining qty is what the No-LP counts are compared with. Fills it.pending with the
// pallets still to count.
function pairNoLp_(it) {
  var left = it.unscanned.slice();
  var take = function(i) { var p = left.splice(i, 1)[0]; it.pairedPallets++; it.pairedRem += p.rem; };
  var rest = [];
  it.noLpRecs.forEach(function(c) {
    var loc = String(c.actualLocation || '').toUpperCase();
    var i = loc ? left.findIndex(function(p) { return String(p.loc).toUpperCase() === loc; }) : -1;
    if (i !== -1) take(i); else rest.push(c);
  });
  rest.forEach(function() { if (left.length) take(0); });
  it.pending = left.slice(0, 40).map(function(p) { return { lpn: p.lpn.split('|').pop(), loc: p.loc, rem: p.rem }; });
}

function timeOf_(v) {
  if (!v) return 0;
  var t = v instanceof Date ? v.getTime() : new Date(v).getTime();
  return isNaN(t) ? 0 : t;
}

function checkMonitorCode_(code) {
  var props = PropertiesService.getScriptProperties();
  var expected = props.getProperty('MONITOR_CODE');
  var fail = function(msg) { var e = new Error(msg); e.authError = true; throw e; };
  if (!expected) fail('Monitor is not set up yet: add a MONITOR_CODE script property in Apps Script.');

  // Slow down guessing: after 10 wrong codes in 10 minutes, refuse for 10 minutes.
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('monitor_fails') || 0);
  if (fails >= 10) fail('Too many wrong access codes. Try again in 10 minutes.');

  if (String(code || '') !== String(expected)) {
    cache.put('monitor_fails', String(fails + 1), 600);
    fail('Wrong access code.');
  }
}

function clearMonitorCache_() {
  try { CacheService.getScriptCache().remove('monitor_v1'); } catch (e) { /* ignore */ }
}

// ---------------------------------------------------------------------------
// Task sheet helpers
// ---------------------------------------------------------------------------

function readTasks_(ss) {
  var sheet = getOrCreateSheet_(ss, TASK_TAB, TASK_HEADERS);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, TASK_HEADERS.length).getValues();
  var tasks = [];
  var fills = [];
  values.forEach(function(r, i) {
    var hasContent = r.some(function(v) { return v !== '' && v !== null; });
    if (!hasContent) return;
    // Rows typed straight into the Sheet by a supervisor: fill in the blanks.
    var changed = false;
    if (!r[TCOL['Task ID']]) { r[TCOL['Task ID']] = newTaskId_(); changed = true; }
    if (!r[TCOL['Status']]) { r[TCOL['Status']] = 'Open'; changed = true; }
    if (!r[TCOL['Source']]) { r[TCOL['Source']] = 'Supervisor'; changed = true; }
    if (!r[TCOL['Created At']]) { r[TCOL['Created At']] = new Date(); changed = true; }
    if (changed) fills.push({ row: i + 2, values: r });
    tasks.push(taskFromRow_(r));
  });
  fills.forEach(function(f) {
    sheet.getRange(f.row, 1, 1, TASK_HEADERS.length).setValues([f.values]);
    formatTaskTimes_(sheet, f.row, 1);
  });
  return tasks;
}

function taskFromRow_(r) {
  return {
    taskId: String(r[TCOL['Task ID']]),
    warehouseId: String(r[TCOL['Warehouse ID']] || ''),
    customerNo: String(r[TCOL['Customer No']] || ''),
    customerName: String(r[TCOL['Customer Name']] || ''),
    locations: String(r[TCOL['Locations']] || ''),
    assignedTo: String(r[TCOL['Assigned To']] || ''),
    status: normStatus_(r[TCOL['Status']]),
    source: String(r[TCOL['Source']] || ''),
    createdAt: toIso_(r[TCOL['Created At']]),
    createdBy: String(r[TCOL['Created By']] || ''),
    startedAt: toIso_(r[TCOL['Started At']]),
    completedAt: toIso_(r[TCOL['Completed At']]),
    expectedPallets: Number(r[TCOL['Expected Pallets']] || 0),
    notes: String(r[TCOL['Notes']] || ''),
    completedBy: String(r[TCOL['Completed By']] || ''),
    recountOf: String(r[TCOL['Recount Of']] || '')
  };
}

function addTask_(ss, t) {
  var sheet = getOrCreateSheet_(ss, TASK_TAB, TASK_HEADERS);
  var row = [];
  row[TCOL['Task ID']] = newTaskId_();
  row[TCOL['Warehouse ID']] = String(t.warehouseId || '').trim();
  row[TCOL['Customer No']] = String(t.customerNo || '').trim();
  row[TCOL['Customer Name']] = String(t.customerName || '').trim();
  row[TCOL['Locations']] = String(t.locations || '').trim();
  row[TCOL['Assigned To']] = String(t.assignedTo || '').trim();
  row[TCOL['Status']] = t.status || 'Open';
  row[TCOL['Source']] = t.source || '';
  row[TCOL['Created At']] = new Date();
  row[TCOL['Created By']] = t.createdBy || '';
  row[TCOL['Started At']] = sheetTime_(t.startedAt);
  row[TCOL['Completed At']] = '';
  row[TCOL['Expected Pallets']] = '';
  row[TCOL['Notes']] = String(t.notes || '').trim();
  row[TCOL['Completed By']] = '';
  row[TCOL['Recount Of']] = String(t.recountOf || '');
  var at = sheet.getLastRow() + 1;
  sheet.getRange(at, 1, 1, TASK_HEADERS.length).setValues([row]);
  formatTaskTimes_(sheet, at, 1);
  return taskFromRow_(row);
}

function findTask_(ss, taskId) {
  if (!taskId) return null;
  var sheet = getOrCreateSheet_(ss, TASK_TAB, TASK_HEADERS);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  var values = sheet.getRange(2, 1, lastRow - 1, TASK_HEADERS.length).getValues();
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][TCOL['Task ID']]) === String(taskId)) {
      return { sheet: sheet, row: i + 2, task: taskFromRow_(values[i]) };
    }
  }
  return null;
}

function writeTaskFields_(sheet, row, updates) {
  Object.keys(updates).forEach(function(h) {
    var cell = sheet.getRange(row, TCOL[h] + 1);
    cell.setValue(updates[h]);
    if (Object.prototype.toString.call(updates[h]) === '[object Date]') cell.setNumberFormat(DATE_TIME_FORMAT);
  });
}

function newTaskId_() {
  var d = new Date();
  var stamp = Utilities.formatDate(d, Session.getScriptTimeZone() || 'America/Los_Angeles', 'yyMMdd-HHmm');
  return 'T' + stamp + '-' + Math.random().toString(36).slice(2, 5).toUpperCase();
}

function normStatus_(s) {
  var v = String(s || '').trim().toLowerCase();
  if (!v || v === 'open' || v === 'new' || v === 'assigned') return 'Open';
  if (v === 'in progress' || v === 'in-progress' || v === 'started' || v === 'counting') return 'In Progress';
  if (v === 'completed' || v === 'complete' || v === 'done') return 'Completed';
  if (v === 'cancelled' || v === 'canceled') return 'Cancelled';
  return String(s).trim();
}

function normWh_(s) { return String(s || '').trim().toUpperCase(); }
function normName_(s) { return String(s || '').trim().toLowerCase(); }

// ---------------------------------------------------------------------------
// One-off cleanup: run from the Apps Script editor (select cleanupBlankAuditRows, Run).
// Removes rows with no Pallet LP and no Record ID from Master_Audit_Log and every
// warehouse tab. Real counts always have a Pallet LP, so they are never touched.
// (An older backend saved monitor/task requests as such blank rows.)
// ---------------------------------------------------------------------------
function cleanupBlankAuditRows() {
  var ss = getSpreadsheet_();
  var skip = [TASK_TAB, EXPECTED_TAB];
  var report = [];
  ss.getSheets().forEach(function(sheet) {
    var name = sheet.getName();
    if (skip.indexOf(name) !== -1 || sheet.getLastRow() < 2) return;
    var header = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
    var lpCol = header.indexOf('Pallet LP');
    var idCol = header.indexOf('Record ID');
    if (lpCol === -1) return; // not an audit tab
    var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, header.length).getValues();
    var removed = 0;
    for (var i = values.length - 1; i >= 0; i--) {
      var noLp = String(values[i][lpCol] || '').trim() === '';
      var noId = idCol === -1 || String(values[i][idCol] || '').trim() === '';
      if (noLp && noId) { sheet.deleteRow(i + 2); removed++; }
    }
    if (removed) report.push(name + ': ' + removed);
    if (name === 'UNASSIGNED' && sheet.getLastRow() < 2 && ss.getSheets().length > 1) {
      ss.deleteSheet(sheet);
      report.push('UNASSIGNED tab removed (empty)');
    }
  });
  clearMonitorCache_();
  var msg = report.length ? 'Removed blank rows: ' + report.join(', ') : 'No blank rows found.';
  Logger.log(msg);
  return msg;
}

// ---------------------------------------------------------------------------
// One-off fix: run from the Apps Script editor (select fixSheetTimes, Run).
// Older versions wrote times as UTC text ("2026-11-23T15:40:12.345Z"), 8 hours ahead
// of California. This turns them into real date-times shown in local time, and sets
// the Sheet's time zone to America/Los_Angeles if it is something else.
// Safe to run more than once: cells that are already date-times are left alone.
// ---------------------------------------------------------------------------
function fixSheetTimes() {
  var ss = getSpreadsheet_();
  var report = [];
  var tz = ss.getSpreadsheetTimeZone();
  if (tz !== SHEET_TIME_ZONE) {
    ss.setSpreadsheetTimeZone(SHEET_TIME_ZONE);
    report.push('Sheet time zone ' + tz + ' -> ' + SHEET_TIME_ZONE);
  }
  ss.getSheets().forEach(function(sheet) {
    var last = sheet.getLastRow();
    if (last < 2) return;
    var head = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
    var cols;
    var name = sheet.getName();
    if (name === TASK_TAB) cols = TASK_TIME_COLS;
    else if (name === EXPECTED_TAB) cols = ['Uploaded At'];
    else if (head.indexOf('Pallet LP') !== -1) cols = ['Timestamp'];
    else return;
    var fixed = 0;
    cols.forEach(function(h) {
      var c = head.indexOf(h);
      if (c === -1) return;
      var range = sheet.getRange(2, c + 1, last - 1, 1);
      var values = range.getValues();
      var changed = false;
      values.forEach(function(r) {
        if (typeof r[0] === 'string' && /^\d{4}-\d{2}-\d{2}T/.test(r[0])) {
          var d = toDate_(r[0]);
          if (d) { r[0] = d; changed = true; fixed++; }
        }
      });
      if (changed) range.setValues(values);
      range.setNumberFormat(DATE_TIME_FORMAT);
    });
    if (fixed) report.push(name + ': ' + fixed + ' times converted');
  });
  clearMonitorCache_();
  var msg = report.length ? report.join('; ') : 'All times were already date-times.';
  Logger.log(msg);
  return msg;
}

// ---------------------------------------------------------------------------
// Archive: keeps the last ARCHIVE_KEEP_DAYS days in this Sheet and moves older rows
// to one archive spreadsheet per year ("CycleCount Archive 2026"), one tab per source
// tab and month ("Master_Audit_Log 2026-08"). Moved: count rows of Master_Audit_Log and
// every warehouse tab, plus Completed/Cancelled tasks (Count_Tasks) and their pallet
// lists (Task_Expected). Open tasks and their lists always stay.
// Before anything is removed, the tabs that will change are copied to a backup
// spreadsheet ("CycleCount Backup (before last archive)"), replaced on every run.
// ---------------------------------------------------------------------------
var ARCHIVE_KEEP_DAYS = 90;

// Run once from the editor: creates the monthly trigger (1st of each month, ~2 AM).
function setupMonthlyArchive() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'runMonthlyArchive') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('runMonthlyArchive').timeBased().onMonthDay(1).atHour(2).create();
  var msg = 'Monthly archive scheduled: 1st of each month around 2 AM (' + Session.getScriptTimeZone() +
    '). Keeps the last ' + ARCHIVE_KEEP_DAYS + ' days.';
  Logger.log(msg);
  return msg;
}

function runMonthlyArchive() {
  var res = archiveOldRecords_({});
  Logger.log(JSON.stringify(res));
  if (!res.ok) throw new Error(res.error); // shows in Executions and the failure email
  return res;
}

// Monitor page: { code, dryRun } — dryRun only reports what would be moved.
function monitorArchive(params) {
  params = params || {};
  try {
    checkMonitorCode_(params.code);
  } catch (err) {
    return { ok: false, error: errorMessage_(err), authError: true };
  }
  return archiveOldRecords_({ dryRun: !!params.dryRun });
}

function archiveOldRecords_(opts) {
  opts = opts || {};
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { ok: false, error: 'Sheet is busy (lock timeout). Please retry.' };
  try {
    var ss = getSpreadsheet_();
    var tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    var cutoff = new Date(Date.now() - ARCHIVE_KEEP_DAYS * 86400000);
    var plans = planArchive_(ss, cutoff);
    var total = plans.reduce(function(n, p) { return n + p.old.length; }, 0);
    var summary = { ok: true, dryRun: !!opts.dryRun, keepDays: ARCHIVE_KEEP_DAYS,
      cutoff: cutoff.toISOString(), total: total, moved: {} };
    plans.forEach(function(p) { if (p.old.length) summary.moved[p.name] = p.old.length; });
    if (opts.dryRun || !total) return summary;

    var changing = plans.filter(function(p) { return p.old.length; });
    summary.backupUrl = backupTabs_(changing.map(function(p) { return p.sheet; }), tz);

    // 1) copy old rows to the archive (by year, then source tab + month)
    var archives = {};
    changing.forEach(function(p) {
      var groups = {};
      p.old.forEach(function(o) {
        var key = Utilities.formatDate(o.date, tz, 'yyyy-MM');
        (groups[key] = groups[key] || []).push(o);
      });
      Object.keys(groups).sort().forEach(function(month) {
        var year = month.slice(0, 4);
        var arc = archives[year] = archives[year] || getArchiveSpreadsheet_(year);
        var tab = getOrCreateSheet_(arc, (p.name + ' ' + month).slice(0, 100), p.header);
        var rows = groups[month];
        var range = tab.getRange(tab.getLastRow() + 1, 1, rows.length, p.header.length);
        range.setNumberFormats(rows.map(function(o) { return o.formats; }));
        range.setValues(rows.map(function(o) { return o.values; }));
      });
    });
    SpreadsheetApp.flush();
    summary.archiveUrls = Object.keys(archives).sort().map(function(y) { return archives[y].getUrl(); });

    // 2) only then remove them here, bottom-up in runs of adjacent rows
    changing.forEach(function(p) {
      var rowsIdx = p.old.map(function(o) { return o.row; }).sort(function(a, b) { return b - a; });
      var i = 0;
      while (i < rowsIdx.length) {
        var end = rowsIdx[i], start = end;
        while (i + 1 < rowsIdx.length && rowsIdx[i + 1] === start - 1) { i++; start--; }
        deleteRowsSafe_(p.sheet, start, end - start + 1);
        i++;
      }
    });
    SpreadsheetApp.flush();
    clearMonitorCache_();
    summary.ranAt = new Date().toISOString();
    PropertiesService.getScriptProperties().setProperty('ARCHIVE_LAST_RUN', JSON.stringify(summary));
    return summary;
  } catch (err) {
    return { ok: false, error: errorMessage_(err) };
  } finally {
    lock.releaseLock();
  }
}

// Works out which rows of which tabs are older than the cutoff. Nothing is changed.
function planArchive_(ss, cutoff) {
  var plans = [];
  var oldTasks = {};
  var taskSheet = ss.getSheetByName(TASK_TAB);
  if (taskSheet) {
    var tp = readTabForArchive_(taskSheet);
    var tId = tp.header.indexOf('Task ID'), tSt = tp.header.indexOf('Status');
    var tDone = tp.header.indexOf('Completed At'), tMade = tp.header.indexOf('Created At');
    tp.old = [];
    if (tId !== -1 && tSt !== -1) {
      tp.rows.forEach(function(r) {
        var st = String(r.values[tSt] || '');
        if (st !== 'Completed' && st !== 'Cancelled') return;
        var d = toDate_(tDone !== -1 && r.values[tDone] ? r.values[tDone] : (tMade !== -1 ? r.values[tMade] : ''));
        if (d && d < cutoff) { r.date = d; tp.old.push(r); oldTasks[String(r.values[tId])] = d; }
      });
    }
    plans.push(tp);
  }
  var expSheet = ss.getSheetByName(EXPECTED_TAB);
  if (expSheet) {
    var ep = readTabForArchive_(expSheet);
    var eId = ep.header.indexOf('Task ID');
    ep.old = eId === -1 ? [] : ep.rows.filter(function(r) {
      var d = oldTasks[String(r.values[eId])];
      if (d) r.date = d;
      return !!d;
    });
    plans.push(ep);
  }
  ss.getSheets().forEach(function(sheet) {
    var name = sheet.getName();
    if (name === TASK_TAB || name === EXPECTED_TAB || sheet.getLastRow() < 2) return;
    var head = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
    if (head.indexOf('Pallet LP') === -1 || head.indexOf('Timestamp') === -1) return; // not an audit tab
    var p = readTabForArchive_(sheet);
    var tsCol = p.header.indexOf('Timestamp');
    p.old = p.rows.filter(function(r) {
      var d = toDate_(r.values[tsCol]);
      if (d) r.date = d;
      return d && d < cutoff; // rows without a readable date always stay
    });
    plans.push(p);
  });
  plans.forEach(function(p) { delete p.rows; });
  return plans;
}

function readTabForArchive_(sheet) {
  var width = Math.max(1, sheet.getLastColumn());
  var header = sheet.getRange(1, 1, 1, width).getValues()[0];
  var rows = [];
  var last = sheet.getLastRow();
  if (last >= 2) {
    var range = sheet.getRange(2, 1, last - 1, width);
    var values = range.getValues(), formats = range.getNumberFormats();
    values.forEach(function(v, i) {
      if (v.some(function(x) { return x !== '' && x !== null; })) rows.push({ row: i + 2, values: v, formats: formats[i] });
    });
  }
  return { sheet: sheet, name: sheet.getName(), header: header, rows: rows, old: [] };
}

function getArchiveSpreadsheet_(year) {
  var props = PropertiesService.getScriptProperties();
  var key = 'ARCHIVE_ID_' + year;
  var id = props.getProperty(key);
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) { /* deleted or no access: make a new one */ }
  }
  var arc = SpreadsheetApp.create('CycleCount Archive ' + year);
  var about = arc.getSheets()[0].setName('About');
  about.getRange(1, 1, 3, 2).setValues([
    ['CycleCount Pro archive', year],
    ['What', 'Count rows and closed tasks older than ' + ARCHIVE_KEEP_DAYS + ' days, moved here from the live Sheet'],
    ['Live Sheet', getSpreadsheet_().getUrl()]
  ]);
  props.setProperty(key, arc.getId());
  return arc;
}

// Copies the given tabs to the backup spreadsheet, replacing the previous backup.
function backupTabs_(sheets, tz) {
  var props = PropertiesService.getScriptProperties();
  var backup = null;
  var id = props.getProperty('ARCHIVE_BACKUP_ID');
  if (id) { try { backup = SpreadsheetApp.openById(id); } catch (e) { backup = null; } }
  if (!backup) {
    backup = SpreadsheetApp.create('CycleCount Backup (before last archive)');
    props.setProperty('ARCHIVE_BACKUP_ID', backup.getId());
  }
  var temp = backup.insertSheet('_tmp_' + Date.now());
  backup.getSheets().forEach(function(sh) { if (sh.getSheetId() !== temp.getSheetId()) backup.deleteSheet(sh); });
  sheets.forEach(function(sh) { sh.copyTo(backup).setName(sh.getName()); });
  var info = backup.insertSheet('Backup info', 0);
  info.getRange(1, 1, 2, 2).setValues([
    ['Backed up at', Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm')],
    ['From', getSpreadsheet_().getUrl()]
  ]);
  backup.deleteSheet(temp);
  return backup.getUrl();
}

// A sheet must keep at least one row below its frozen header.
function deleteRowsSafe_(sheet, start, count) {
  var spare = sheet.getMaxRows() - Math.max(1, sheet.getFrozenRows()) - count;
  if (spare < 1) sheet.insertRowsAfter(sheet.getMaxRows(), 1 - spare);
  sheet.deleteRows(start, count);
}

function lastArchiveInfo_() {
  var info = { keepDays: ARCHIVE_KEEP_DAYS, lastRun: null, lastTotal: 0 };
  try {
    var last = JSON.parse(PropertiesService.getScriptProperties().getProperty('ARCHIVE_LAST_RUN') || 'null');
    if (last) { info.lastRun = last.ranAt || null; info.lastTotal = last.total || 0; }
  } catch (e) { /* ignore */ }
  return info;
}

function toDate_(v) {
  if (v === '' || v === null || v === undefined) return null;
  var d = Object.prototype.toString.call(v) === '[object Date]' ? v : new Date(v);
  return isNaN(d.getTime()) ? null : d;
}

// ---------------------------------------------------------------------------
// General helpers
// ---------------------------------------------------------------------------

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) {
    return { ok: false, error: 'Sheet is busy (lock timeout). Please retry.' };
  }
  try {
    return fn();
  } catch (err) {
    return { ok: false, error: errorMessage_(err) };
  } finally {
    lock.releaseLock();
  }
}

function loadTemplate_(names) {
  var lastErr;
  for (var i = 0; i < names.length; i++) {
    try {
      return HtmlService.createTemplateFromFile(names[i]);
    } catch (err) {
      lastErr = err;
    }
  }
  throw new Error('No HTML file named "' + names[0] + '" found in this Apps Script project. ' + errorMessage_(lastErr));
}

function getSpreadsheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  throw new Error('No spreadsheet linked. Create the script from the Sheet (Extensions -> Apps Script) ' +
    'or set the SPREADSHEET_ID script property.');
}

// Creates the tab with headers, or adds any missing header columns to an existing tab
// (tabs created by older versions keep their data; new columns are added on the right).
function getOrCreateSheet_(ss, tabName, headers) {
  var sheet = ss.getSheetByName(tabName);
  if (!sheet) {
    sheet = ss.insertSheet(tabName);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    styleHeader_(sheet, headers.length);
    return sheet;
  }
  if (sheet.getMaxColumns() < headers.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), headers.length - sheet.getMaxColumns());
  }
  var current = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  var needsFix = false;
  for (var i = 0; i < headers.length; i++) {
    if (current[i] !== headers[i]) {
      if (current[i] === '' || current[i] === null) { current[i] = headers[i]; needsFix = true; }
    }
  }
  if (needsFix) {
    sheet.getRange(1, 1, 1, headers.length).setValues([current]);
    styleHeader_(sheet, headers.length);
  }
  return sheet;
}

function styleHeader_(sheet, width) {
  sheet.getRange(1, 1, 1, width)
    .setFontWeight('bold')
    .setBackground('#1e293b')
    .setFontColor('#ffffff');
}

function readExistingIds_(sheet) {
  var ids = {};
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return ids;
  var values = sheet.getRange(2, RECORD_ID_COL, lastRow - 1, 1).getValues();
  for (var i = 0; i < values.length; i++) {
    if (values[i][0]) ids[String(values[i][0])] = true;
  }
  return ids;
}

function buildRow_(r, recordId) {
  var sysActual = Number(r.sysActualQty || 0);
  var counted = Number(r.actualQty || 0);
  var variance = counted - sysActual;
  return [
    sheetTime_(r.countedAt) || new Date(),
    r.warehouseId || '',
    r.auditor || '',
    r.lpn || '',
    r.inboundNo || '',
    r.poNo || '',
    r.sysLocation || '',
    r.actualLocation || '',
    r.itemId || '',
    r.itemName || '',
    sysActual,
    Number(r.sysAllocQty || 0),
    Number(r.sysAvailQty || 0),
    counted,
    variance,
    r.status || (variance === 0 ? 'Matched' : 'Variance'),
    r.reasonCode || '',
    r.notes || '',
    recordId || '',
    r.taskId || '',
    r.customerNo || '',
    r.customerName || '',
    r.qtySource || '',
    r.listActualQty === '' || r.listActualQty === undefined || r.listActualQty === null ? '' : Number(r.listActualQty),
    r.listAvailQty === '' || r.listAvailQty === undefined || r.listAvailQty === null ? '' : Number(r.listAvailQty)
  ];
}

function safeTabName_(s) {
  return String(s).replace(/[^\w-]/g, '_');
}

// ISO text or Date -> Date for the Sheet; blank stays blank; unreadable text is kept as is.
function sheetTime_(v) {
  if (v === '' || v === null || v === undefined) return '';
  var d = toDate_(v);
  return d || v;
}

function formatTaskTimes_(sheet, row, count) {
  TASK_TIME_COLS.forEach(function(h) {
    sheet.getRange(row, TCOL[h] + 1, count, 1).setNumberFormat(DATE_TIME_FORMAT);
  });
}

function toIso_(v) {
  if (v === '' || v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v.getTime()) ? '' : v.toISOString();
  var d = new Date(v);
  return isNaN(d.getTime()) ? String(v) : d.toISOString();
}

function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function errorMessage_(err) {
  return err && err.message ? err.message : String(err);
}
