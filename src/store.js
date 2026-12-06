/**
 * ReplyRadar storage layer (Google Sheet + Script Properties).
 * All Apps Script APIs live here (or in gmail/calendar/main).
 */

var RRStore = (function () {
  'use strict';

  var SPREADSHEET_ID_KEY = 'RR_SPREADSHEET_ID';
  var SHEET_NAME = 'ReplyRadar Data';
  var TABS = {
    Config: ['key', 'value', 'description'],
    Contacts: ['contactKey', 'email', 'samplesJson', 'sampleCount', 'medianHours', 'k', 'lastReplyMs', 'updatedMs'],
    Waiting: ['threadId', 'contactKey', 'subject', 'lastSentMs', 'expectedHours', 'k', 'status', 'lastPingMs', 'pingCount', 'nextEligibleMs', 'lastOutcome', 'createdMs', 'updatedMs'],
    Snoozed: ['threadId', 'subject', 'requiredMinutes', 'snoozedAtMs', 'status', 'returnedAtMs', 'updatedMs'],
    Checkpoint: ['job', 'cursor', 'updatedMs', 'extraJson'],
    Log: ['ts', 'iso', 'level', 'job', 'action', 'threadId', 'contact', 'details', 'dryRun'],
    Summary: ['date', 'job', 'lastSuccessIso', 'runs', 'threadsScanned', 'remindersTriggered', 'repliesDetected', 'snoozedReturned', 'samplesAdded', 'errors', 'durationMs', 'lastDetails']
  };

  var DEFAULT_CONFIG = {
    DRY_RUN: { value: 'true', description: 'If true, log actions but do not modify mail/calendar state.' },
    LOOKBACK_DAYS: { value: '90', description: 'Days of sent mail to learn from.' },
    DEFAULT_WAIT_HOURS: { value: '48', description: 'Fallback expected reply time when contact has few samples.' },
    MIN_WAIT_HOURS: { value: '12', description: 'Minimum overdue threshold floor in hours.' },
    MIN_SAMPLES: { value: '3', description: 'Minimum samples before using contact median.' },
    K_START: { value: '1.5', description: 'Initial sensitivity multiplier per contact.' },
    K_MIN: { value: '1.2', description: 'Minimum sensitivity multiplier.' },
    K_MAX: { value: '4.0', description: 'Maximum sensitivity multiplier.' },
    FALSE_ALARM_HOURS: { value: '24', description: 'Reply within this many hours after ping = false alarm.' },
    GHOST_DAYS: { value: '7', description: 'No reply this many days after ping = ghosted.' },
    MAX_REMINDERS_PER_DAY: { value: '5', description: 'Max threads surfaced per day (shared across modules).' },
    MAX_PER_SLOT: { value: '3', description: 'Max snoozed threads returned per free-slot run.' },
    WORK_HOURS: { value: '09:00-18:00', description: 'Working hours for free-slot detection (local script timezone).' },
    WORK_DAYS: { value: 'Mon-Fri', description: 'Working days for free-slot detection.' },
    TIMEZONE: { value: '', description: 'Timezone (blank = script timezone). Stored for reference.' },
    BUSINESS_HOURS_ONLY: { value: 'false', description: 'If true, count only working hours toward overdue elapsed time.' },
    HASH_CONTACTS: { value: 'false', description: 'If true, store SHA-256 hashes of contact emails instead of addresses.' },
    IGNORE_SENDERS_REGEX: { value: 'no-?reply|noreply|newsletter|mailer-daemon|postmaster|notifications?@|digest@|updates?@', description: 'Regex for senders to ignore.' },
    BATCH_SIZE_THREADS: { value: '25', description: 'Threads processed per run before checkpointing.' },
    MAX_RUNTIME_MS: { value: '270000', description: 'Stop before this runtime (ms) to stay under 6-min limit.' },
    FREE_SLOT_LOOKAHEAD_MIN: { value: '120', description: 'Minutes ahead to scan calendar for a fitting gap.' },
    REMINDER_COOLDOWN_HOURS: { value: '24', description: 'Minimum hours between nudges for the same thread (prevents duplicates).' },
    SLA_RULES: { value: '', description: 'Optional SLA overrides: "alice@example.com=4, *@client.com=8" (hours). Exact email wins over domain.' },
    MEETING_AWARE_DEFERRAL: { value: 'true', description: 'If true, defer nudges while you are in a calendar meeting.' }
  };

  function getScriptProp_(key) {
    return PropertiesService.getScriptProperties().getProperty(key);
  }
  function setScriptProp_(key, value) {
    PropertiesService.getScriptProperties().setProperty(key, value);
  }
  function deleteScriptProp_(key) {
    PropertiesService.getScriptProperties().deleteProperty(key);
  }

  function getOrCreateSpreadsheet_() {
    var id = getScriptProp_(SPREADSHEET_ID_KEY);
    var ss = null;
    if (id) {
      try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; }
    }
    if (!ss) {
      // Create a new spreadsheet. (We avoid DriveApp to keep scopes minimal.)
      ss = SpreadsheetApp.create(SHEET_NAME);
      setScriptProp_(SPREADSHEET_ID_KEY, ss.getId());
    }
    ensureTabs_(ss);
    return ss;
  }

  function getSpreadsheet_() {
    return getOrCreateSpreadsheet_();
  }

  function getSpreadsheetId() {
    return getOrCreateSpreadsheet_().getId();
  }

  function ensureTabs_(ss) {
    Object.keys(TABS).forEach(function (name) {
      var sheet = ss.getSheetByName(name);
      if (!sheet) {
        sheet = ss.insertSheet(name);
        sheet.appendRow(TABS[name]);
        sheet.setFrozenRows(1);
      } else {
        // Ensure header row exists
        if (sheet.getLastRow() === 0) {
          sheet.appendRow(TABS[name]);
          sheet.setFrozenRows(1);
        }
      }
    });
    // Remove default Sheet1 if empty and other tabs exist
    var sheet1 = ss.getSheetByName('Sheet1');
    if (sheet1 && ss.getSheets().length > 1 && sheet1.getLastRow() === 0) {
      try { ss.deleteSheet(sheet1); } catch (e) { /* ignore */ }
    }
  }

  function getSheet_(name) {
    var ss = getSpreadsheet_();
    var sheet = ss.getSheetByName(name);
    if (!sheet) {
      ensureTabs_(ss);
      sheet = ss.getSheetByName(name);
    }
    return sheet;
  }

  function getHeaders_(sheet) {
    var lastCol = sheet.getLastColumn();
    if (lastCol < 1) return [];
    return sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h).trim(); });
  }

  function rowToObject_(headers, row) {
    var obj = {};
    headers.forEach(function (h, i) { obj[h] = row[i]; });
    return obj;
  }

  function objectToRow_(headers, obj) {
    return headers.map(function (h) {
      var v = obj[h];
      if (v === undefined || v === null) return '';
      return v;
    });
  }

  function readAll_(sheetName) {
    var sheet = getSheet_(sheetName);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];
    var headers = getHeaders_(sheet);
    var values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
    return values.map(function (row) { return rowToObject_(headers, row); });
  }

  function findRowIndex_(sheet, keyColIndex1, keyValue) {
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return -1;
    var values = sheet.getRange(2, keyColIndex1, lastRow - 1, 1).getValues();
    for (var i = 0; i < values.length; i++) {
      if (String(values[i][0]) === String(keyValue)) return i + 2; // 1-based row
    }
    return -1;
  }

  function upsertByKey_(sheetName, keyField, obj) {
    var sheet = getSheet_(sheetName);
    var headers = getHeaders_(sheet);
    var keyIndex = headers.indexOf(keyField);
    if (keyIndex === -1) throw new Error('Missing key field ' + keyField + ' in ' + sheetName);
    var rowIndex = findRowIndex_(sheet, keyIndex + 1, obj[keyField]);
    var row = objectToRow_(headers, obj);
    if (rowIndex === -1) {
      sheet.appendRow(row);
    } else {
      sheet.getRange(rowIndex, 1, 1, headers.length).setValues([row]);
    }
  }

  function deleteByKey_(sheetName, keyField, keyValue) {
    var sheet = getSheet_(sheetName);
    var headers = getHeaders_(sheet);
    var keyIndex = headers.indexOf(keyField);
    if (keyIndex === -1) return false;
    var rowIndex = findRowIndex_(sheet, keyIndex + 1, keyValue);
    if (rowIndex === -1) return false;
    sheet.deleteRow(rowIndex);
    return true;
  }

  // ---- Config ----

  function ensureConfigDefaults_() {
    var sheet = getSheet_('Config');
    var existing = readAll_('Config');
    var seen = {};
    existing.forEach(function (r) { seen[String(r.key)] = true; });
    Object.keys(DEFAULT_CONFIG).forEach(function (key) {
      if (!seen[key]) {
        sheet.appendRow([key, DEFAULT_CONFIG[key].value, DEFAULT_CONFIG[key].description]);
      }
    });
    // Always refresh TIMEZONE display value if blank
    var cfg = readConfig();
    if (!cfg.TIMEZONE) {
      setConfigValue('TIMEZONE', Session.getScriptTimeZone() || 'UTC');
    }
  }

  function readConfig() {
    var rows = readAll_('Config');
    var cfg = {};
    // defaults first
    Object.keys(DEFAULT_CONFIG).forEach(function (k) { cfg[k] = DEFAULT_CONFIG[k].value; });
    rows.forEach(function (r) {
      var k = String(r.key || '').trim();
      if (!k) return;
      cfg[k] = r.value === '' || r.value === null || r.value === undefined ? '' : String(r.value);
    });
    return cfg;
  }

  function setConfigValue(key, value) {
    upsertByKey_('Config', 'key', {
      key: key,
      value: String(value),
      description: (DEFAULT_CONFIG[key] && DEFAULT_CONFIG[key].description) || ''
    });
  }

  function getConfig() {
    var raw = readConfig();
    return {
      DRY_RUN: toBool(raw.DRY_RUN, true),
      LOOKBACK_DAYS: toInt(raw.LOOKBACK_DAYS, 90),
      DEFAULT_WAIT_HOURS: toNum(raw.DEFAULT_WAIT_HOURS, 48),
      MIN_WAIT_HOURS: toNum(raw.MIN_WAIT_HOURS, 12),
      MIN_SAMPLES: toInt(raw.MIN_SAMPLES, 3),
      K_START: toNum(raw.K_START, 1.5),
      K_MIN: toNum(raw.K_MIN, 1.2),
      K_MAX: toNum(raw.K_MAX, 4.0),
      FALSE_ALARM_HOURS: toNum(raw.FALSE_ALARM_HOURS, 24),
      GHOST_DAYS: toNum(raw.GHOST_DAYS, 7),
      MAX_REMINDERS_PER_DAY: toInt(raw.MAX_REMINDERS_PER_DAY, 5),
      MAX_PER_SLOT: toInt(raw.MAX_PER_SLOT, 3),
      WORK_HOURS: String(raw.WORK_HOURS || '09:00-18:00'),
      WORK_DAYS: String(raw.WORK_DAYS || 'Mon-Fri'),
      TIMEZONE: String(raw.TIMEZONE || Session.getScriptTimeZone() || 'UTC'),
      BUSINESS_HOURS_ONLY: toBool(raw.BUSINESS_HOURS_ONLY, false),
      HASH_CONTACTS: toBool(raw.HASH_CONTACTS, false),
      IGNORE_SENDERS_REGEX: String(raw.IGNORE_SENDERS_REGEX || 'noreply|no-reply|newsletter'),
      BATCH_SIZE_THREADS: toInt(raw.BATCH_SIZE_THREADS, 25),
      MAX_RUNTIME_MS: toInt(raw.MAX_RUNTIME_MS, 270000),
      FREE_SLOT_LOOKAHEAD_MIN: toInt(raw.FREE_SLOT_LOOKAHEAD_MIN, 120),
      REMINDER_COOLDOWN_HOURS: toNum(raw.REMINDER_COOLDOWN_HOURS, 24),
      SLA_RULES: String(raw.SLA_RULES || ''),
      MEETING_AWARE_DEFERRAL: toBool(raw.MEETING_AWARE_DEFERRAL, true)
    };
  }

  // ---- Logging ----

  function logEvent(entry) {
    try {
      var sheet = getSheet_('Log');
      var now = new Date();
      sheet.appendRow([
        now.getTime(),
        now.toISOString(),
        entry.level || 'INFO',
        entry.job || '',
        entry.action || '',
        entry.threadId || '',
        entry.contact || '',
        truncate_(entry.details || '', 5000),
        entry.dryRun === true ? 'true' : (entry.dryRun === false ? 'false' : '')
      ]);
    } catch (e) {
      // Last resort: Logger
      try { Logger.log('[RRLog fallback] ' + (entry.action || '') + ' ' + (entry.details || '') + ' err=' + e); } catch (e2) {}
    }
  }

  // ---- Checkpoints ----

  function getCheckpoint(job) {
    var rows = readAll_('Checkpoint');
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i].job) === String(job)) {
        var extra = {};
        try { extra = rows[i].extraJson ? JSON.parse(String(rows[i].extraJson)) : {}; } catch (e) { extra = {}; }
        return { job: job, cursor: String(rows[i].cursor || ''), updatedMs: toNum(rows[i].updatedMs, 0), extra: extra };
      }
    }
    return { job: job, cursor: '', updatedMs: 0, extra: {} };
  }

  function setCheckpoint(job, cursor, extra) {
    upsertByKey_('Checkpoint', 'job', {
      job: job,
      cursor: cursor || '',
      updatedMs: Date.now(),
      extraJson: extra ? JSON.stringify(extra) : ''
    });
  }

  function clearCheckpoint(job) {
    deleteByKey_('Checkpoint', 'job', job);
  }

  // ---- Contacts ----

  function contactKeyForEmail(email, cfg) {
    var norm = RRCore.normalizeEmail(email);
    if (!norm) return '';
    if (cfg && cfg.HASH_CONTACTS) return 'h:' + sha256Hex_(norm);
    return norm;
  }

  function sha256Hex_(str) {
    var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str, Utilities.Charset.UTF_8);
    return bytes.map(function (b) {
      var v = (b < 0) ? b + 256 : b;
      return (v < 16 ? '0' : '') + v.toString(16);
    }).join('');
  }

  function getContact(contactKey) {
    var rows = readAll_('Contacts');
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i].contactKey) === String(contactKey)) {
        return normalizeContactRow_(rows[i]);
      }
    }
    return null;
  }

  function getAllContacts() {
    return readAll_('Contacts').map(normalizeContactRow_);
  }

  function normalizeContactRow_(row) {
    var raw = [];
    try { raw = row.samplesJson ? JSON.parse(String(row.samplesJson)) : []; } catch (e) { raw = []; }
    if (!Array.isArray(raw)) raw = [];
    var sampleMeta = [];
    var samples = [];
    raw.forEach(function (x) {
      if (x && typeof x === 'object' && ('h' in x)) {
        var h = Number(x.h);
        if (isFinite(h) && h >= 0) {
          samples.push(h);
          sampleMeta.push({ h: h, s: toNum(x.s, 0), r: toNum(x.r, 0) });
        }
      } else {
        var n = Number(x);
        if (isFinite(n) && n >= 0) samples.push(n);
      }
    });
    return {
      contactKey: String(row.contactKey || ''),
      email: String(row.email || ''),
      samples: samples,
      _sampleMeta: sampleMeta,
      sampleCount: toInt(row.sampleCount, samples.length),
      medianHours: toNum(row.medianHours, 0),
      k: toNum(row.k, 1.5),
      lastReplyMs: toNum(row.lastReplyMs, 0),
      updatedMs: toNum(row.updatedMs, 0)
    };
  }

  function upsertContact(contact) {
    var samples = (contact.samples || []).slice(-20);
    var meta = (contact._sampleMeta || []).slice(-20);
    // If we have meta, store meta objects; else store plain numbers.
    var samplesJson = meta.length > 0 ? JSON.stringify(meta) : JSON.stringify(samples);
    var median = RRCore.median(samples);
    upsertByKey_('Contacts', 'contactKey', {
      contactKey: contact.contactKey,
      email: contact.email || '',
      samplesJson: samplesJson,
      sampleCount: samples.length,
      medianHours: median === null ? '' : median,
      k: RRCore.clampK(contact.k, contact.kMin || 1.2, contact.kMax || 4.0),
      lastReplyMs: contact.lastReplyMs || '',
      updatedMs: Date.now()
    });
  }

  function recordReplySample(contactKey, email, hours, cfg, meta) {
    var c = getContact(contactKey) || {
      contactKey: contactKey,
      email: (cfg && cfg.HASH_CONTACTS) ? '' : email,
      samples: [],
      k: (cfg && cfg.K_START) || 1.5,
      lastReplyMs: 0
    };
    if (!c.email && !(cfg && cfg.HASH_CONTACTS)) c.email = email;
    // Dedupe by replyMs if provided
    if (meta && meta.replyMs) {
      var exists = (c._sampleMeta || []).some(function (m) { return m && m.r === meta.replyMs && m.s === meta.sentMs; });
      // Also store meta alongside samples for dedupe
      if (!c._sampleMeta) c._sampleMeta = [];
      if (exists) return c;
      c._sampleMeta.push({ h: Number(hours), s: meta.sentMs || 0, r: meta.replyMs || 0 });
      if (c._sampleMeta.length > 20) c._sampleMeta = c._sampleMeta.slice(-20);
      c.samples = c._sampleMeta.map(function (m) { return m.h; });
      if (meta.replyMs > (c.lastReplyMs || 0)) c.lastReplyMs = meta.replyMs;
    } else {
      c.samples.push(Number(hours));
      if (c.samples.length > 20) c.samples = c.samples.slice(-20);
      c.lastReplyMs = Date.now();
    }
    c.kMin = (cfg && cfg.K_MIN) || 1.2;
    c.kMax = (cfg && cfg.K_MAX) || 4.0;
    upsertContact(c);
    return c;
  }

  // ---- Waiting ----

  function getWaiting(threadId) {
    var rows = readAll_('Waiting');
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i].threadId) === String(threadId)) return normalizeWaitingRow_(rows[i]);
    }
    return null;
  }

  function listWaiting(status) {
    var rows = readAll_('Waiting').map(normalizeWaitingRow_);
    if (!status) return rows;
    return rows.filter(function (r) { return r.status === status; });
  }

  function upsertWaiting(row) {
    row.updatedMs = Date.now();
    if (!row.createdMs) row.createdMs = Date.now();
    upsertByKey_('Waiting', 'threadId', row);
  }

  function normalizeWaitingRow_(row) {
    return {
      threadId: String(row.threadId || ''),
      contactKey: String(row.contactKey || ''),
      subject: String(row.subject || ''),
      lastSentMs: toNum(row.lastSentMs, 0),
      expectedHours: toNum(row.expectedHours, 48),
      k: toNum(row.k, 1.5),
      status: String(row.status || ''),
      lastPingMs: toNum(row.lastPingMs, 0),
      pingCount: toInt(row.pingCount, 0),
      nextEligibleMs: toNum(row.nextEligibleMs, 0),
      lastOutcome: String(row.lastOutcome || ''),
      createdMs: toNum(row.createdMs, 0),
      updatedMs: toNum(row.updatedMs, 0)
    };
  }

  // ---- Snoozed ----

  function getSnoozed(threadId) {
    var rows = readAll_('Snoozed');
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i].threadId) === String(threadId)) return normalizeSnoozedRow_(rows[i]);
    }
    return null;
  }

  function listSnoozed(status) {
    var rows = readAll_('Snoozed').map(normalizeSnoozedRow_);
    if (!status) return rows;
    return rows.filter(function (r) { return r.status === status; });
  }

  function upsertSnoozed(row) {
    row.updatedMs = Date.now();
    upsertByKey_('Snoozed', 'threadId', row);
  }

  function normalizeSnoozedRow_(row) {
    return {
      threadId: String(row.threadId || ''),
      subject: String(row.subject || ''),
      requiredMinutes: toInt(row.requiredMinutes, 30),
      snoozedAtMs: toNum(row.snoozedAtMs, 0),
      status: String(row.status || ''),
      returnedAtMs: toNum(row.returnedAtMs, 0),
      updatedMs: toNum(row.updatedMs, 0)
    };
  }

  // ---- Daily reminder counter (stored in Checkpoint extra) ----

  function getDailyCounter_(name, dateStr) {
    var cp = getCheckpoint('daily_counter_' + name);
    if (cp.extra && cp.extra.date === dateStr) return toInt(cp.extra.count, 0);
    return 0;
  }

  function setDailyCounter_(name, dateStr, count) {
    setCheckpoint('daily_counter_' + name, String(count), { date: dateStr, count: count });
  }

  function getTodayDateStr_(tz) {
    // Use Utilities.formatDate in GAS
    try {
      return Utilities.formatDate(new Date(), tz || Session.getScriptTimeZone() || 'UTC', 'yyyy-MM-dd');
    } catch (e) {
      return new Date().toISOString().slice(0, 10);
    }
  }

  function getRemindersSentToday(cfg) {
    var tz = (cfg && cfg.TIMEZONE) || Session.getScriptTimeZone() || 'UTC';
    var dateStr = getTodayDateStr_(tz);
    return getDailyCounter_('reminders', dateStr);
  }

  function incrementRemindersSentToday(cfg, n) {
    var tz = (cfg && cfg.TIMEZONE) || Session.getScriptTimeZone() || 'UTC';
    var dateStr = getTodayDateStr_(tz);
    var cur = getDailyCounter_('reminders', dateStr);
    var next = cur + (n || 1);
    setDailyCounter_('reminders', dateStr, next);
    return next;
  }

  // ---- Utils ----

  function toBool(v, fallback) {
    if (v === true || v === false) return v;
    var s = String(v).trim().toLowerCase();
    if (s === 'true' || s === '1' || s === 'yes') return true;
    if (s === 'false' || s === '0' || s === 'no') return false;
    return fallback;
  }
  function toInt(v, fallback) {
    var n = parseInt(v, 10);
    return isFinite(n) ? n : fallback;
  }
  function toNum(v, fallback) {
    var n = Number(v);
    return isFinite(n) ? n : fallback;
  }
  function truncate_(s, n) {
    s = String(s);
    return s.length > n ? s.slice(0, n) + '...[truncated]' : s;
  }

  function clearAllDataSheets() {
    var ss = getSpreadsheet_();
    ['Contacts', 'Waiting', 'Snoozed', 'Checkpoint', 'Log', 'Summary'].forEach(function (name) {
      var sheet = ss.getSheetByName(name);
      if (!sheet) return;
      var last = sheet.getLastRow();
      if (last > 1) sheet.deleteRows(2, last - 1);
    });
  }

  // ---- Summary / monitoring ----

  function normalizeDateCell_(value, tz) {
    if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
      try { return Utilities.formatDate(value, tz || Session.getScriptTimeZone() || 'UTC', 'yyyy-MM-dd'); } catch (e) {}
      return value.toISOString().slice(0, 10);
    }
    var s = String(value || '').trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
    // Handle ISO/date strings
    var m = s.match(/^(\d{4}-\d{2}-\d{2})/);
    if (m) return m[1];
    var d = new Date(s);
    if (!isNaN(d.getTime())) {
      try { return Utilities.formatDate(d, tz || Session.getScriptTimeZone() || 'UTC', 'yyyy-MM-dd'); } catch (e2) {}
      return d.toISOString().slice(0, 10);
    }
    return s;
  }

  function recordJobRun(job, stats, durationMs, ok, details) {
    var lock = null;
    try {
      lock = LockService.getScriptLock();
      lock.tryLock(5000); // best-effort; still safe if not acquired
    } catch (e) { lock = null; }
    try {
    var cfg = getConfig();
    var tz = cfg.TIMEZONE || Session.getScriptTimeZone() || 'UTC';
    var dateStr = getTodayDateStr_(tz);
    var sheet = getSheet_('Summary');
    var headers = getHeaders_(sheet);
    var lastRow = sheet.getLastRow();
    var matchingRows = []; // {rowIndex, obj}
    if (lastRow >= 2) {
      var values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
      for (var i = 0; i < values.length; i++) {
        var cellDateStr = normalizeDateCell_(values[i][0], tz);
        if (cellDateStr === String(dateStr) && String(values[i][1]) === String(job)) {
          matchingRows.push({ rowIndex: i + 2, obj: rowToObject_(headers, values[i]) });
        }
      }
    }

    // Merge any existing duplicate rows for this (date,job) to preserve historical metrics.
    var prev = {
      date: dateStr, job: job, lastSuccessIso: '', runs: 0, threadsScanned: 0, remindersTriggered: 0,
      repliesDetected: 0, snoozedReturned: 0, samplesAdded: 0, errors: 0, durationMs: 0, lastDetails: ''
    };
    if (matchingRows.length > 0) {
      matchingRows.forEach(function (mrow) {
        var p = mrow.obj || {};
        prev.runs = toInt(prev.runs, 0) + toInt(p.runs, 0);
        prev.threadsScanned = toInt(prev.threadsScanned, 0) + toInt(p.threadsScanned, 0);
        prev.remindersTriggered = toInt(prev.remindersTriggered, 0) + toInt(p.remindersTriggered, 0);
        prev.repliesDetected = toInt(prev.repliesDetected, 0) + toInt(p.repliesDetected, 0);
        prev.snoozedReturned = toInt(prev.snoozedReturned, 0) + toInt(p.snoozedReturned, 0);
        prev.samplesAdded = toInt(prev.samplesAdded, 0) + toInt(p.samplesAdded, 0);
        prev.errors = toInt(prev.errors, 0) + toInt(p.errors, 0);
        prev.durationMs = toInt(prev.durationMs, 0) + toInt(p.durationMs, 0);
        // keep latest success/details
        if (String(p.lastSuccessIso || '') > String(prev.lastSuccessIso || '')) prev.lastSuccessIso = p.lastSuccessIso;
        if (p.lastDetails) prev.lastDetails = p.lastDetails;
      });
    }
    var m = (typeof RRCore !== 'undefined' && RRCore.normalizeJobMetrics) ? RRCore.normalizeJobMetrics(stats) : (stats || {});
    var next = {
      date: dateStr,
      job: job,
      lastSuccessIso: ok ? new Date().toISOString() : (prev.lastSuccessIso || ''),
      runs: toInt(prev.runs, 0) + 1,
      threadsScanned: toInt(prev.threadsScanned, 0) + toInt(m.scanned != null ? m.scanned : (stats && stats.scanned), 0),
      remindersTriggered: toInt(prev.remindersTriggered, 0) + toInt(m.reminders != null ? m.reminders : (stats && stats.pinged), 0),
      repliesDetected: toInt(prev.repliesDetected, 0) + toInt(m.replies != null ? m.replies : (stats && stats.replied), 0),
      snoozedReturned: toInt(prev.snoozedReturned, 0) + toInt(m.returned != null ? m.returned : (stats && stats.returned), 0),
      samplesAdded: toInt(prev.samplesAdded, 0) + toInt(m.samplesAdded != null ? m.samplesAdded : (stats && stats.samplesAdded), 0),
      errors: toInt(prev.errors, 0) + toInt(m.errors != null ? m.errors : (stats && stats.errors), 0) + (ok ? 0 : 1),
      durationMs: toInt(prev.durationMs, 0) + toInt(durationMs, 0),
      lastDetails: truncate_(details || '', 500)
    };
    var row = objectToRow_(headers, next);
    if (matchingRows.length === 0) {
      sheet.appendRow(row);
    } else {
      // Update first matching row with merged totals.
      sheet.getRange(matchingRows[0].rowIndex, 1, 1, headers.length).setValues([row]);
      // Remove extra duplicate rows (metrics already merged above) from bottom to top.
      for (var d = matchingRows.length - 1; d >= 1; d--) {
        try { sheet.deleteRow(matchingRows[d].rowIndex); } catch (e3) { /* preserve if delete fails */ }
      }
    }

    // also store last run status in checkpoint
    setCheckpoint('job_status_' + job, ok ? 'ok' : 'error', {
      lastRunIso: new Date().toISOString(),
      lastSuccessIso: next.lastSuccessIso,
      durationMs: toInt(durationMs, 0),
      ok: !!ok,
      details: truncate_(details || '', 1000),
      stats: stats || {}
    });
    return next;
    } finally {
      try { if (lock) lock.releaseLock(); } catch (e4) {}
    }
  }

  function getJobStatus(job) {
    var cp = getCheckpoint('job_status_' + job);
    return cp.extra || {};
  }

  function recordBacktestResult(results, summary) {
    setCheckpoint('last_backtest', 'ok', {
      atIso: new Date().toISOString(),
      results: results,
      summary: truncate_(summary || '', 5000)
    });
  }

  function getLastBacktestResult() {
    var cp = getCheckpoint('last_backtest');
    return cp.extra || null;
  }

  return {
    getOrCreateSpreadsheet_: getOrCreateSpreadsheet_,
    getSpreadsheetId: getSpreadsheetId,
    ensureConfigDefaults_: ensureConfigDefaults_,
    readConfig: readConfig,
    getConfig: getConfig,
    setConfigValue: setConfigValue,
    logEvent: logEvent,
    getCheckpoint: getCheckpoint,
    setCheckpoint: setCheckpoint,
    clearCheckpoint: clearCheckpoint,
    contactKeyForEmail: contactKeyForEmail,
    sha256Hex_: sha256Hex_,
    getContact: getContact,
    getAllContacts: getAllContacts,
    upsertContact: upsertContact,
    recordReplySample: recordReplySample,
    getWaiting: getWaiting,
    listWaiting: listWaiting,
    upsertWaiting: upsertWaiting,
    getSnoozed: getSnoozed,
    listSnoozed: listSnoozed,
    upsertSnoozed: upsertSnoozed,
    getRemindersSentToday: getRemindersSentToday,
    incrementRemindersSentToday: incrementRemindersSentToday,
    getTodayDateStr_: getTodayDateStr_,
    clearAllDataSheets: clearAllDataSheets,
    recordJobRun: recordJobRun,
    getJobStatus: getJobStatus,
    recordBacktestResult: recordBacktestResult,
    getLastBacktestResult: getLastBacktestResult
  };
})();

if (typeof module !== 'undefined' && module.exports) {
  module.exports = RRStore;
}