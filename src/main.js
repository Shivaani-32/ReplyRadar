/**
 * ReplyRadar entry points.
 *
 * Main functions to run from Apps Script editor / triggers:
 * - setup()
 * - teardown()
 * - learnFromHistory()
 * - runFollowUps()
 * - runFreeSlots()
 * - backtest()
 */

var RR = (function () {
  'use strict';

  var TRIGGER_FNAMES = ['runScheduledJobs', 'runFollowUps', 'runFreeSlots', 'learnFromHistory', 'backtest'];

  function nowMs_() { return Date.now(); }

  function runtimeGuard_(startMs, cfg) {
    var limit = (cfg && cfg.MAX_RUNTIME_MS) || 270000;
    return function () {
      return (Date.now() - startMs) > limit;
    };
  }

  function withJobLock_(jobName, fn) {
    var lock = LockService.getScriptLock();
    var got = false;
    try {
      got = lock.tryLock(5000);
    } catch (e) {
      got = false;
    }
    if (!got) {
      RRStore.logEvent({ level: 'WARN', job: jobName, action: 'skipped_lock', details: 'Another execution is running; skipped to prevent overlap.', dryRun: RRStore.getConfig().DRY_RUN });
      return { status: 'skipped_lock', job: jobName };
    }
    try {
      return fn();
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  function runJob_(jobName, fn) {
    var start = nowMs_();
    var cfg = RRStore.getConfig();
    return withJobLock_(jobName, function () {
      try {
        var result = fn(cfg, start) || {};
        var durationMs = nowMs_() - start;
        var stats = result.stats || result;
        RRStore.recordJobRun(jobName, stats, durationMs, true, result.summary || JSON.stringify(stats));
        maybeWriteDailySummary_(cfg);
        return result;
      } catch (e) {
        var durationMs2 = nowMs_() - start;
        RRStore.logEvent({ level: 'ERROR', job: jobName, action: 'error', details: String(e && e.stack || e), dryRun: cfg.DRY_RUN });
        try { RRStore.recordJobRun(jobName, { errors: 1 }, durationMs2, false, String(e)); } catch (e2) {}
        throw e;
      }
    });
  }

  function writeWeeklyDigest_(cfg) {
    try {
      var ss = RRStore.getOrCreateSpreadsheet_();
      var sheet = ss.getSheetByName('Summary');
      if (!sheet || sheet.getLastRow() < 2) return null;
      var headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
      var values = sheet.getRange(2,1,sheet.getLastRow()-1,headers.length).getValues();
      var now = new Date();
      var cutoff = now.getTime() - 7 * 24 * 3600000;
      var totals = { runs:0, threadsScanned:0, remindersTriggered:0, repliesDetected:0, snoozedReturned:0, samplesAdded:0, errors:0 };
      for (var i=0;i<values.length;i++) {
        var row = {};
        headers.forEach(function(h,idx){ row[h]=values[i][idx]; });
        var tz = cfg.TIMEZONE || Session.getScriptTimeZone() || 'UTC';
        if (row.date instanceof Date) { try { row.date = Utilities.formatDate(row.date, tz, 'yyyy-MM-dd'); } catch(e) { row.date = new Date(row.date).toISOString().slice(0,10); } }
        else { row.date = String(row.date || '').slice(0,10); }
        // include if date is within last 7 days (date is yyyy-mm-dd)
        var d = new Date(String(row.date) + 'T00:00:00Z');
        if (isNaN(d.getTime()) || d.getTime() < cutoff) continue;
        var t = RRCore.aggregateSummaryRows([row], row.date);
        Object.keys(totals).forEach(function(k){ totals[k] += Number(t[k]||0); });
      }
      var digest = { periodDays: 7, generatedAt: now.toISOString(), totals: totals, lastBacktest: RRStore.getLastBacktestResult() };
      RRStore.logEvent({ level:'INFO', job:'summary', action:'weekly_digest', details: JSON.stringify(digest), dryRun: cfg.DRY_RUN });
      RRStore.setCheckpoint('weekly_digest', now.toISOString(), digest);
      return digest;
    } catch (e) {
      RRStore.logEvent({ level:'WARN', job:'summary', action:'weekly_digest_error', details: String(e), dryRun: cfg.DRY_RUN });
      return null;
    }
  }

  function maybeWriteDailySummary_(cfg) {
    try {
      var tz = cfg.TIMEZONE || Session.getScriptTimeZone() || 'UTC';
      var today = RRStore.getTodayDateStr_(tz);
      // Build summary from Summary sheet rows for today (always refresh; do not freeze first write).
      var ss = RRStore.getOrCreateSpreadsheet_();
      var sheet = ss.getSheetByName('Summary');
      if (!sheet || sheet.getLastRow() < 2) return;
      var headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
      var values = sheet.getRange(2,1,sheet.getLastRow()-1,headers.length).getValues();
      var rows = [];
      for (var i=0;i<values.length;i++) {
        var row = {};
        headers.forEach(function(h,idx){ row[h]=values[i][idx]; });
        if (row.date instanceof Date) { try { row.date = Utilities.formatDate(row.date, tz, 'yyyy-MM-dd'); } catch(e) { row.date = new Date(row.date).toISOString().slice(0,10); } }
        else { row.date = String(row.date || '').slice(0,10); }
        rows.push(row);
      }
      var totals = RRCore.aggregateSummaryRows(rows, today);
      var cp = RRStore.getCheckpoint('daily_summary');
      var prev = (cp && cp.extra && cp.extra.date === today) ? cp.extra : null;
      var changed = !prev || JSON.stringify(prev.totals || {}) !== JSON.stringify(totals);
      RRStore.setCheckpoint('daily_summary', today, { date: today, totals: totals, atIso: new Date().toISOString() });
      if (changed) {
        RRStore.logEvent({ level:'INFO', job:'summary', action:'daily_summary', details: JSON.stringify({ date: today, totals: totals }), dryRun: cfg.DRY_RUN });
      }
    } catch (e) {
      // non-fatal
    }
  }

  function getTzOffsetMinutes_(tz, date) {
    // Apps Script doesn't expose numeric offset directly; compute via Utilities.formatDate.
    // We format the date in the tz and compare to UTC.
    try {
      var d = date || new Date();
      var utc = d.getTime();
      // Format as yyyy-MM-dd HH:mm:ss in target tz, then parse as UTC to get offset.
      var parts = Utilities.formatDate(d, tz, 'yyyy-MM-dd HH:mm:ss');
      var m = parts.match(/(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2}):(\d{2})/);
      if (!m) return 0;
      var asUtc = Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +m[6]);
      return Math.round((asUtc - utc) / 60000);
    } catch (e) {
      return 0;
    }
  }

  function workHoursObj_(cfg) {
    return RRCore.parseWorkHours(cfg.WORK_HOURS) || { startMin: 9 * 60, endMin: 18 * 60 };
  }
  function workDaysObj_(cfg) {
    return RRCore.parseWorkDays(cfg.WORK_DAYS);
  }

  // ---- Setup / teardown ----

  function setup() {
    var ss = RRStore.getOrCreateSpreadsheet_();
    RRStore.ensureConfigDefaults_();
    var createdLabels = RRGmail.ensureLabels();
    var triggers = enforceTriggerPlan_(); // idempotent: removes managed triggers and recreates desired schedule

    var plan = RRCore.triggerPlan().map(function (p) {
      var s = p.schedule;
      if (s.type === 'minutes') return p.handler + ': every ' + s.every + ' min';
      if (s.type === 'hours') return p.handler + ': every ' + s.every + ' hour(s)';
      if (s.type === 'days') return p.handler + ': daily @' + s.atHour + ':00';
      if (s.type === 'weeks') return p.handler + ': weekly ' + s.onWeekDay + ' @' + s.atHour + ':00';
      return p.handler;
    });

    var msg = 'ReplyRadar setup complete.\n' +
      'Spreadsheet: ' + ss.getUrl() + '\n' +
      'Labels ensured: ' + RRGmail.getLabelNames().join(', ') + '\n' +
      (createdLabels.length ? ('New labels created: ' + createdLabels.join(', ') + '\n') : '') +
      'Triggers (managed): ' + triggers.map(function (t) { return t.handlerFunction; }).join(', ') + '\n' +
      'Schedule:\n- ' + plan.join('\n- ') + '\n' +
      'DRY_RUN is ' + (RRStore.getConfig().DRY_RUN ? 'ON (safe). No Gmail changes will be made.' : 'OFF. Gmail changes WILL be made.');
    RRStore.logEvent({ level: 'INFO', job: 'setup', action: 'setup', details: msg, dryRun: RRStore.getConfig().DRY_RUN });
    Logger.log(msg);
    return msg;
  }

  function triggerScheduleKey_(spec) {
    var s = spec.schedule || {};
    return spec.handler + '|' + s.type + '|' + (s.every || '') + '|' + (s.atHour || '') + '|' + (s.onWeekDay || '');
  }

  function ensureTriggers_() {
    var plan = RRCore.triggerPlan();
    var desired = {};
    plan.forEach(function (p) { desired[p.handler] = p; });

    var existing = ScriptApp.getProjectTriggers();
    // Remove duplicate/obsolete RR triggers: keep one matching trigger per handler.
    var kept = {};
    existing.forEach(function (t) {
      var fn = t.getHandlerFunction();
      if (!desired[fn]) return; // leave unrelated triggers alone
      // Apps Script doesn't expose full schedule details reliably; keep first, delete extras.
      if (kept[fn]) {
        ScriptApp.deleteTrigger(t);
      } else {
        kept[fn] = t;
      }
    });

    // Create missing triggers according to plan
    plan.forEach(function (spec) {
      if (kept[spec.handler]) return;
      var builder = ScriptApp.newTrigger(spec.handler).timeBased();
      var s = spec.schedule;
      if (s.type === 'minutes') {
        builder.everyMinutes(s.every);
      } else if (s.type === 'hours') {
        builder.everyHours(s.every);
      } else if (s.type === 'days') {
        builder.everyDays(s.every || 1);
        if (typeof s.atHour === 'number') builder.atHour(s.atHour);
      } else if (s.type === 'weeks') {
        builder.everyWeeks(s.every || 1);
        if (s.onWeekDay && ScriptApp.WeekDay[s.onWeekDay]) builder.onWeekDay(ScriptApp.WeekDay[s.onWeekDay]);
        if (typeof s.atHour === 'number') builder.atHour(s.atHour);
      } else {
        throw new Error('Unknown trigger schedule type: ' + s.type);
      }
      builder.create();
    });

    // For schedule changes (e.g. runFreeSlots hourly -> 15min), we can't always inspect old schedule.
    // Recreate managed triggers when setup() is run to enforce desired schedule.
    // (Safe: idempotent and only touches RR handlers.)
    // To avoid churn on every run, we only recreate if handler is in a "needs refresh" set passed by setup.
    return listManagedTriggers_();
  }

  function enforceTriggerPlan_() {
    var plan = RRCore.triggerPlan();
    var desiredHandlers = {};
    plan.forEach(function (p) { desiredHandlers[p.handler] = true; });
    var existing = ScriptApp.getProjectTriggers();
    // Delete all managed triggers then recreate from plan. This guarantees schedule updates.
    existing.forEach(function (t) {
      if (desiredHandlers[t.getHandlerFunction()]) ScriptApp.deleteTrigger(t);
    });
    plan.forEach(function (spec) {
      var builder = ScriptApp.newTrigger(spec.handler).timeBased();
      var s = spec.schedule;
      if (s.type === 'minutes') builder.everyMinutes(s.every);
      else if (s.type === 'hours') builder.everyHours(s.every);
      else if (s.type === 'days') { builder.everyDays(s.every || 1); if (typeof s.atHour === 'number') builder.atHour(s.atHour); }
      else if (s.type === 'weeks') { builder.everyWeeks(s.every || 1); if (s.onWeekDay && ScriptApp.WeekDay[s.onWeekDay]) builder.onWeekDay(ScriptApp.WeekDay[s.onWeekDay]); if (typeof s.atHour === 'number') builder.atHour(s.atHour); }
      builder.create();
    });
    return listManagedTriggers_();
  }

  function listManagedTriggers_() {
    var desiredHandlers = {};
    RRCore.triggerPlan().forEach(function (p) { desiredHandlers[p.handler] = true; });
    var result = [];
    ScriptApp.getProjectTriggers().forEach(function (t) {
      var fn = t.getHandlerFunction();
      if (desiredHandlers[fn]) {
        result.push({ handlerFunction: fn, eventType: String(t.getEventType()), uid: t.getUniqueId() });
      }
    });
    return result;
  }

  function teardown(opts) {
    opts = opts || {};
    var triggers = ScriptApp.getProjectTriggers();
    var removed = [];
    triggers.forEach(function (t) {
      if (TRIGGER_FNAMES.indexOf(t.getHandlerFunction()) !== -1) {
        ScriptApp.deleteTrigger(t);
        removed.push(t.getHandlerFunction());
      }
    });
    // Labels: only remove if explicitly requested
    var labelsRemoved = [];
    if (opts.removeLabels) {
      RRGmail.getLabelNames().forEach(function (name) {
        var label = GmailApp.getUserLabelByName(name);
        if (label) {
          // GmailApp has no deleteLabel; need Gmail UsersLabels delete via Advanced service or skip.
          // We'll log that manual removal is needed if Advanced service not available.
          try {
            if (typeof Gmail !== 'undefined' && Gmail.Users && Gmail.Users.Labels) {
              Gmail.Users.Labels.remove('me', label.getId());
              labelsRemoved.push(name);
            } else {
              labelsRemoved.push(name + ' (manual removal needed; Advanced Gmail service not enabled)');
            }
          } catch (e) {
            labelsRemoved.push(name + ' (could not remove: ' + e + ')');
          }
        }
      });
    }
    var msg = 'Teardown complete. Removed triggers: ' + (removed.join(', ') || 'none') +
      (opts.removeLabels ? ('. Labels: ' + (labelsRemoved.join(', ') || 'none')) : '. Labels kept (pass {removeLabels:true} to attempt removal).');
    RRStore.logEvent({ level: 'INFO', job: 'teardown', action: 'teardown', details: msg });
    Logger.log(msg);
    return msg;
  }

  // ---- Learn from history ----

  function learnFromHistory() {
    var start = nowMs_();
    var cfg = RRStore.getConfig();
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) {
      RRStore.logEvent({ level: 'WARN', job: 'learnFromHistory', action: 'skipped_lock', details: 'Skipped overlapping execution.', dryRun: cfg.DRY_RUN });
      return { status: 'skipped_lock' };
    }
    try {
    var isOverTime = runtimeGuard_(start, cfg);
    var myEmails = RRGmail.getMyEmails_();
    var lookbackDays = Math.max(1, cfg.LOOKBACK_DAYS);
    var query = 'in:sent newer_than:' + lookbackDays + 'd';
    var batchSize = Math.max(5, Math.min(cfg.BATCH_SIZE_THREADS, 50));

    var cp = RRStore.getCheckpoint('learnFromHistory');
    var offset = parseInt(cp.cursor || '0', 10) || 0;
    var processed = 0;
    var threadsScanned = 0;
    var samplesAdded = 0;
    var contactsUpdated = {};

    RRStore.logEvent({ level: 'INFO', job: 'learnFromHistory', action: 'start', details: 'offset=' + offset + ' query=' + query, dryRun: cfg.DRY_RUN });

    while (!isOverTime()) {
      var threads = RRGmail.searchThreads(query, offset, batchSize);
      if (!threads || threads.length === 0) {
        // Done; reset checkpoint
        RRStore.setCheckpoint('learnFromHistory', '0', { doneAt: new Date().toISOString(), lastRunSamplesAdded: samplesAdded });
        RRStore.logEvent({ level: 'INFO', job: 'learnFromHistory', action: 'complete', details: 'scanned=' + threadsScanned + ' samplesAdded=' + samplesAdded + ' contacts=' + Object.keys(contactsUpdated).length, dryRun: cfg.DRY_RUN });
        var __r = { status: 'complete', scanned: threadsScanned, samplesAdded: samplesAdded, contacts: Object.keys(contactsUpdated).length };
        RRStore.recordJobRun('learnFromHistory', __r, nowMs_()-start, true, JSON.stringify(__r));
        maybeWriteDailySummary_(cfg);
        return __r;
      }

      for (var i = 0; i < threads.length; i++) {
        if (isOverTime()) break;
        var thread = threads[i];
        threadsScanned++;
        try {
          var messages = RRGmail.getThreadMessages_(thread, myEmails);
          var delays = RRCore.replyDelays(messages, myEmails, { ignoreRegexStr: cfg.IGNORE_SENDERS_REGEX });
          delays.forEach(function (d) {
            var key = RRStore.contactKeyForEmail(d.contact, cfg);
            if (!key) return;
            var before = RRStore.getContact(key);
            var beforeCount = before ? before.samples.length : 0;
            var after = RRStore.recordReplySample(key, d.contact, d.hours, cfg, { sentMs: d.sentMs, replyMs: d.replyMs });
            // count only if actually added (dedupe may skip)
            if (!before || after.samples.length !== beforeCount || (before.lastReplyMs !== after.lastReplyMs)) {
              samplesAdded++;
              contactsUpdated[key] = true;
            }
          });
        } catch (e) {
          RRStore.logEvent({ level: 'WARN', job: 'learnFromHistory', action: 'thread_error', threadId: thread.getId(), details: String(e), dryRun: cfg.DRY_RUN });
        }
        processed++;
      }

      offset += threads.length;
      RRStore.setCheckpoint('learnFromHistory', String(offset), { inProgress: true });

      if (threads.length < batchSize) {
        // No more results
        RRStore.setCheckpoint('learnFromHistory', '0', { doneAt: new Date().toISOString(), lastRunSamplesAdded: samplesAdded });
        RRStore.logEvent({ level: 'INFO', job: 'learnFromHistory', action: 'complete', details: 'scanned=' + threadsScanned + ' samplesAdded=' + samplesAdded + ' contacts=' + Object.keys(contactsUpdated).length, dryRun: cfg.DRY_RUN });
        var __r = { status: 'complete', scanned: threadsScanned, samplesAdded: samplesAdded, contacts: Object.keys(contactsUpdated).length };
        RRStore.recordJobRun('learnFromHistory', __r, nowMs_()-start, true, JSON.stringify(__r));
        maybeWriteDailySummary_(cfg);
        return __r;
      }
    }

    RRStore.setCheckpoint('learnFromHistory', String(offset), { inProgress: true, partialSamplesAdded: samplesAdded });
    RRStore.logEvent({ level: 'INFO', job: 'learnFromHistory', action: 'checkpoint', details: 'offset=' + offset + ' scanned=' + threadsScanned + ' samplesAdded=' + samplesAdded, dryRun: cfg.DRY_RUN });
    var __r2 = { status: 'checkpointed', offset: offset, scanned: threadsScanned, samplesAdded: samplesAdded };
    RRStore.recordJobRun('learnFromHistory', __r2, nowMs_()-start, true, JSON.stringify(__r2));
    maybeWriteDailySummary_(cfg);
    return __r2;
    } catch (e) {
      RRStore.logEvent({ level: 'ERROR', job: 'learnFromHistory', action: 'error', details: String(e && e.stack || e), dryRun: cfg.DRY_RUN });
      try { RRStore.recordJobRun('learnFromHistory', { errors: 1 }, nowMs_()-start, false, String(e)); } catch (e2) {}
      throw e;
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
  // ---- Follow-ups ----

  function runFollowUps() {
    var start = nowMs_();
    var cfg = RRStore.getConfig();
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) {
      RRStore.logEvent({ level: 'WARN', job: 'runFollowUps', action: 'skipped_lock', details: 'Skipped overlapping execution.', dryRun: cfg.DRY_RUN });
      return { status: 'skipped_lock' };
    }
    try {
    var isOverTime = runtimeGuard_(start, cfg);
    var myEmails = RRGmail.getMyEmails_();
    var tz = cfg.TIMEZONE || Session.getScriptTimeZone() || 'UTC';
    var tzOffsetMin = getTzOffsetMinutes_(tz, new Date());
    var wh = workHoursObj_(cfg);
    var wd = workDaysObj_(cfg);

    var stats = { scanned: 0, newWaiting: 0, replied: 0, pinged: 0, deferred: 0, ghosted: 0, errors: 0, skipped: 0 };

    // Meeting-aware deferral (one check per run)
    var inMeetingNow = false;
    if (cfg.MEETING_AWARE_DEFERRAL) {
      try {
        var now = new Date();
        var busyNow = RRCalendar.getBusyIntervals(new Date(now.getTime() - 60000), new Date(now.getTime() + 5 * 60000), { ignoreDeclined: true, ignoreTransparent: true, ignoreAllDay: false });
        inMeetingNow = RRCore.isInMeetingNow(busyNow, now.getTime());
      } catch (e) {
        RRStore.logEvent({ level: 'WARN', job: 'runFollowUps', action: 'meeting_check_error', details: String(e), dryRun: cfg.DRY_RUN });
        inMeetingNow = false; // fail open
      }
    }

    RRStore.logEvent({ level: 'INFO', job: 'runFollowUps', action: 'start', details: 'dryRun=' + cfg.DRY_RUN + ' inMeetingNow=' + inMeetingNow, dryRun: cfg.DRY_RUN });

    // 1) Process existing RR/waiting labeled threads
    var waitingLabel = GmailApp.getUserLabelByName(RRGmail.LABELS.WAITING);
    if (waitingLabel) {
      var startIndex = parseInt(RRStore.getCheckpoint('runFollowUps_waiting').cursor || '0', 10) || 0;
      var batchSize = Math.max(5, Math.min(cfg.BATCH_SIZE_THREADS, 50));
      while (!isOverTime()) {
        var threads = waitingLabel.getThreads(startIndex, batchSize);
        if (!threads || threads.length === 0) {
          RRStore.setCheckpoint('runFollowUps_waiting', '0', { doneAt: new Date().toISOString() });
          break;
        }
        for (var i = 0; i < threads.length; i++) {
          if (isOverTime()) break;
          stats.scanned++;
          try {
            processWaitingThread_(threads[i], cfg, myEmails, tzOffsetMin, wh, wd, stats, inMeetingNow);
          } catch (e) {
            stats.errors++;
            RRStore.logEvent({ level: 'ERROR', job: 'runFollowUps', action: 'thread_error', threadId: threads[i].getId(), details: String(e), dryRun: cfg.DRY_RUN });
          }
        }
        startIndex += threads.length;
        RRStore.setCheckpoint('runFollowUps_waiting', String(startIndex), { inProgress: true });
        if (threads.length < batchSize) {
          RRStore.setCheckpoint('runFollowUps_waiting', '0', { doneAt: new Date().toISOString() });
          break;
        }
      }
    }

    // 2) Discover new waiting threads from recent sent mail (limited scan)
    if (!isOverTime()) {
      discoverNewWaiting_(cfg, myEmails, isOverTime, stats);
    }

    RRStore.logEvent({ level: 'INFO', job: 'runFollowUps', action: 'complete', details: JSON.stringify(stats), dryRun: cfg.DRY_RUN });
    Logger.log('runFollowUps: ' + JSON.stringify(stats));
    RRStore.recordJobRun('runFollowUps', stats, nowMs_() - start, true, JSON.stringify(stats));
    maybeWriteDailySummary_(cfg);
    return stats;
    } catch (e) {
      RRStore.logEvent({ level: 'ERROR', job: 'runFollowUps', action: 'error', details: String(e && e.stack || e), dryRun: cfg.DRY_RUN });
      try { RRStore.recordJobRun('runFollowUps', { errors: 1 }, nowMs_() - start, false, String(e)); } catch (e2) {}
      throw e;
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  function processWaitingThread_(thread, cfg, myEmails, tzOffsetMin, wh, wd, stats, inMeetingNow) {
    var threadId = thread.getId();
    var messages = RRGmail.getThreadMessages_(thread, myEmails);
    var nonDraft = messages.filter(function (m) { return !m.isDraft; });
    if (nonDraft.length === 0) return;
    var last = nonDraft[nonDraft.length - 1];
    var waitingRow = RRStore.getWaiting(threadId);

    // If last message is not from me, they replied.
    if (!last.isMe) {
      var replyMs = last.dateMs;
      var contactKey = waitingRow ? waitingRow.contactKey : RRStore.contactKeyForEmail(RRCore.normalizeEmail(last.from), cfg);
      var outcome = RRStore && waitingRow && waitingRow.lastPingMs
        ? RRCore.outcomeForPing(waitingRow.lastPingMs, replyMs, nowMs_(), { falseAlarmHours: cfg.FALSE_ALARM_HOURS, ghostDays: cfg.GHOST_DAYS })
        : 'replied';

      // Update sensitivity if there was a ping
      if (waitingRow && waitingRow.lastPingMs && contactKey && !cfg.DRY_RUN) {
        var contact = RRStore.getContact(contactKey);
        if (contact) {
          var newK = RRCore.updateSensitivity({ k: contact.k, outcome: outcome, kMin: cfg.K_MIN, kMax: cfg.K_MAX });
          if (newK !== contact.k) {
            contact.k = newK;
            RRStore.upsertContact(contact);
            RRStore.logEvent({ level: 'INFO', job: 'runFollowUps', action: 'k_adjusted', threadId: threadId, contact: contactKey,
              details: 'outcome=' + outcome + ' newK=' + newK, dryRun: cfg.DRY_RUN });
          }
        }
      }

      // Record reply sample (the delay from last sent by me to this reply)
      var lastSent = null;
      for (var i = nonDraft.length - 2; i >= 0; i--) {
        if (nonDraft[i].isMe) { lastSent = nonDraft[i]; break; }
      }
      if (lastSent && !cfg.DRY_RUN) {
        var delayHours = (replyMs - lastSent.dateMs) / 3600000;
        var contactEmail = RRCore.normalizeEmail(last.from);
        var ck = RRStore.contactKeyForEmail(contactEmail, cfg);
        if (ck && delayHours >= 0) {
          RRStore.recordReplySample(ck, contactEmail, delayHours, cfg, { sentMs: lastSent.dateMs, replyMs: replyMs });
        }
      }

      if (cfg.DRY_RUN) {
        RRStore.logEvent({ level: 'INFO', job: 'runFollowUps', action: 'would_clear_waiting_replied', threadId: threadId, contact: contactKey,
          details: 'Reply detected. Would remove RR/waiting,RR/overdue labels. outcome=' + outcome, dryRun: true });
      } else {
        RRGmail.clearWaitingLabels_(thread);
        RRStore.logEvent({ level: 'INFO', job: 'runFollowUps', action: 'cleared_waiting_replied', threadId: threadId, contact: contactKey,
          details: 'Reply detected. Removed waiting labels. outcome=' + outcome, dryRun: false });
      }

      if (waitingRow && !cfg.DRY_RUN) {
        waitingRow.status = 'replied';
        waitingRow.lastOutcome = outcome;
        RRStore.upsertWaiting(waitingRow);
      }
      stats.replied++;
      return;
    }

    // Still waiting (last is from me). Ensure we have a waiting row.
    var info = RRGmail.threadWaitingInfo_(thread, myEmails, cfg.IGNORE_SENDERS_REGEX);
    if (!info) return;
    var contactKey2 = RRStore.contactKeyForEmail(info.contact, cfg);
    var contact2 = RRStore.getContact(contactKey2);
    var expectedHours = RRCore.expectedReplyHours(contact2 ? contact2.samples : [], cfg);
    var k = contact2 ? RRCore.clampK(contact2.k, cfg.K_MIN, cfg.K_MAX) : cfg.K_START;

    if (!waitingRow) {
      waitingRow = {
        threadId: threadId,
        contactKey: contactKey2,
        subject: info.subject,
        lastSentMs: info.lastSentMs,
        expectedHours: expectedHours,
        k: k,
        status: 'waiting',
        lastPingMs: 0,
        pingCount: 0,
        nextEligibleMs: 0,
        lastOutcome: '',
        createdMs: nowMs_(),
        updatedMs: nowMs_()
      };
      if (!cfg.DRY_RUN) RRStore.upsertWaiting(waitingRow);
    } else {
      // refresh
      waitingRow.contactKey = contactKey2;
      waitingRow.subject = info.subject;
      waitingRow.lastSentMs = info.lastSentMs;
      waitingRow.expectedHours = expectedHours;
      waitingRow.k = k;
      waitingRow.status = 'waiting';
    }

    // Check ghosted (after a ping, no reply for GHOST_DAYS)
    if (waitingRow.lastPingMs) {
      var outcome2 = RRCore.outcomeForPing(waitingRow.lastPingMs, null, nowMs_(), { falseAlarmHours: cfg.FALSE_ALARM_HOURS, ghostDays: cfg.GHOST_DAYS });
      if (outcome2 === 'ghosted') {
        if (contact2 && !cfg.DRY_RUN) {
          var newK2 = RRCore.updateSensitivity({ k: contact2.k, outcome: 'ghosted', kMin: cfg.K_MIN, kMax: cfg.K_MAX });
          if (newK2 !== contact2.k) {
            contact2.k = newK2;
            RRStore.upsertContact(contact2);
          }
        }
        if (cfg.DRY_RUN) {
          RRStore.logEvent({ level: 'INFO', job: 'runFollowUps', action: 'would_mark_ghosted', threadId: threadId, contact: contactKey2,
            details: 'Silent for ' + cfg.GHOST_DAYS + 'd after ping. Would label RR/ghosted and lower k.', dryRun: true });
        } else {
          RRGmail.markGhosted_(thread);
          RRStore.logEvent({ level: 'INFO', job: 'runFollowUps', action: 'marked_ghosted', threadId: threadId, contact: contactKey2,
            details: 'Silent for ' + cfg.GHOST_DAYS + 'd after ping. Labeled RR/ghosted; lowered k.', dryRun: false });
          waitingRow.status = 'ghosted';
          waitingRow.lastOutcome = 'ghosted';
          RRStore.upsertWaiting(waitingRow);
        }
        stats.ghosted++;
        return;
      }
    }

    // SLA override (VIP/domain rules)
    var slaRules = RRCore.parseSlaRules((cfg.SLA_RULES || ''));
    var slaHours = RRCore.matchSlaHours(info.contact || (contact2 && contact2.email) || '', slaRules);
    var eff = RRCore.effectiveThresholdHours({ expectedHours: expectedHours, k: k, minWaitHours: cfg.MIN_WAIT_HOURS, slaHours: slaHours });

    // Overdue decision
    var decision = RRCore.isOverdue({
      lastSentMs: info.lastSentMs,
      nowMs: nowMs_(),
      expectedHours: expectedHours,
      k: k,
      minWaitHours: cfg.MIN_WAIT_HOURS,
      businessHoursOnly: cfg.BUSINESS_HOURS_ONLY,
      workHours: wh,
      workDays: wd,
      tzOffsetMinutes: tzOffsetMin
    });
    // Apply SLA threshold override if present
    if (eff.source === 'sla') {
      decision.thresholdHours = eff.thresholdHours;
      decision.overdue = decision.elapsedHours >= eff.thresholdHours;
      decision.thresholdSource = 'sla';
    } else {
      decision.thresholdSource = 'adaptive';
    }

    if (!decision.overdue) {
      if (!cfg.DRY_RUN) RRStore.upsertWaiting(waitingRow);
      return;
    }

    // Meeting-aware deferral
    if (inMeetingNow && cfg.MEETING_AWARE_DEFERRAL) {
      RRStore.logEvent({ level: 'INFO', job: 'runFollowUps', action: 'deferred_in_meeting', threadId: threadId, contact: contactKey2,
        details: 'Overdue but user is in a meeting now; deferring nudge. thresholdSource=' + (decision.thresholdSource || 'adaptive'), dryRun: cfg.DRY_RUN });
      stats.deferred++;
      return;
    }

    // Cooldown guard (prevents duplicate reminders)
    var cooldown = RRCore.canPingNow({ lastPingMs: waitingRow.lastPingMs, nowMs: nowMs_(), cooldownHours: cfg.REMINDER_COOLDOWN_HOURS || 24 });
    if (!cooldown.ok) {
      RRStore.logEvent({ level: 'INFO', job: 'runFollowUps', action: 'skipped_cooldown', threadId: threadId, contact: contactKey2,
        details: 'Overdue but cooldown active. hoursSincePing=' + (cooldown.hoursSince || 0).toFixed(2) + ' cooldownH=' + (cfg.REMINDER_COOLDOWN_HOURS || 24), dryRun: cfg.DRY_RUN });
      stats.skipped = (stats.skipped || 0) + 1;
      return;
    }

    // Check daily cap
    var sentToday = RRStore.getRemindersSentToday(cfg);
    if (sentToday >= cfg.MAX_REMINDERS_PER_DAY) {
      RRStore.logEvent({ level: 'INFO', job: 'runFollowUps', action: 'deferred_daily_cap', threadId: threadId, contact: contactKey2,
        details: 'Overdue but daily cap reached (' + sentToday + '/' + cfg.MAX_REMINDERS_PER_DAY + '). elapsedH=' + decision.elapsedHours.toFixed(2) + ' thresholdH=' + decision.thresholdHours.toFixed(2), dryRun: cfg.DRY_RUN });
      if (!cfg.DRY_RUN) {
        waitingRow.nextEligibleMs = nowMs_() + 3600000; // try next run
        RRStore.upsertWaiting(waitingRow);
      }
      stats.deferred++;
      return;
    }

    // Nudge
    if (cfg.DRY_RUN) {
      RRStore.logEvent({ level: 'INFO', job: 'runFollowUps', action: 'would_nudge', threadId: threadId, contact: contactKey2,
        details: 'Would add RR/overdue, move to inbox, mark unread. elapsedH=' + decision.elapsedHours.toFixed(2) + ' thresholdH=' + decision.thresholdHours.toFixed(2) + ' source=' + (decision.thresholdSource||'adaptive') + ' k=' + k, dryRun: true });
    } else {
      RRGmail.markOverdueAndNudge_(thread);
      RRStore.incrementRemindersSentToday(cfg, 1);
      RRStore.logEvent({ level: 'INFO', job: 'runFollowUps', action: 'nudged', threadId: threadId, contact: contactKey2,
        details: 'Added RR/overdue, moved to inbox, marked unread. elapsedH=' + decision.elapsedHours.toFixed(2) + ' thresholdH=' + decision.thresholdHours.toFixed(2) + ' source=' + (decision.thresholdSource||'adaptive') + ' k=' + k, dryRun: false });
      waitingRow.lastPingMs = nowMs_();
      waitingRow.pingCount = (waitingRow.pingCount || 0) + 1;
      waitingRow.status = 'waiting';
      waitingRow.lastOutcome = 'pinged';
      RRStore.upsertWaiting(waitingRow);
    }
    stats.pinged++;
  }

  function discoverNewWaiting_(cfg, myEmails, isOverTime, stats) {
    var batchSize = Math.max(5, Math.min(cfg.BATCH_SIZE_THREADS, 50));
    var cp = RRStore.getCheckpoint('runFollowUps_discover');
    var offset = parseInt(cp.cursor || '0', 10) || 0;
    var query = 'in:sent newer_than:' + Math.max(1, cfg.LOOKBACK_DAYS || 90) + 'd';

    while (!isOverTime()) {
      var threads = RRGmail.searchThreads(query, offset, batchSize);
      if (!threads || threads.length === 0) {
        RRStore.setCheckpoint('runFollowUps_discover', '0', { doneAt: new Date().toISOString() });
        return;
      }
      for (var i = 0; i < threads.length; i++) {
        if (isOverTime()) break;
        var thread = threads[i];
        try {
          var info = RRGmail.threadWaitingInfo_(thread, myEmails, cfg.IGNORE_SENDERS_REGEX);
          if (!info) continue;
          var existing = RRStore.getWaiting(info.threadId);
          if (existing && existing.status === 'replied') continue;
          var contactKey = RRStore.contactKeyForEmail(info.contact, cfg);
          var contact = RRStore.getContact(contactKey);
          var expectedHours = RRCore.expectedReplyHours(contact ? contact.samples : [], cfg);
          var k = contact ? RRCore.clampK(contact.k, cfg.K_MIN, cfg.K_MAX) : cfg.K_START;

          if (!existing) {
            if (cfg.DRY_RUN) {
              RRStore.logEvent({ level: 'INFO', job: 'runFollowUps', action: 'would_mark_waiting', threadId: info.threadId, contact: contactKey,
                details: 'New waiting thread: "' + info.subject + '" expectedH=' + expectedHours.toFixed(1) + ' k=' + k, dryRun: true });
            } else {
              RRGmail.markWaiting_(thread);
              RRStore.logEvent({ level: 'INFO', job: 'runFollowUps', action: 'marked_waiting', threadId: info.threadId, contact: contactKey,
                details: 'New waiting thread: "' + info.subject + '" expectedH=' + expectedHours.toFixed(1) + ' k=' + k, dryRun: false });
            }
            if (!cfg.DRY_RUN) {
              RRStore.upsertWaiting({
                threadId: info.threadId,
                contactKey: contactKey,
                subject: info.subject,
                lastSentMs: info.lastSentMs,
                expectedHours: expectedHours,
                k: k,
                status: 'waiting',
                lastPingMs: 0,
                pingCount: 0,
                nextEligibleMs: 0,
                lastOutcome: '',
                createdMs: nowMs_(),
                updatedMs: nowMs_()
              });
            }
            stats.newWaiting++;
          } else if (!cfg.DRY_RUN) {
            // Update existing row's timing/subject
            existing.lastSentMs = info.lastSentMs;
            existing.expectedHours = expectedHours;
            existing.k = k;
            existing.subject = info.subject;
            existing.status = 'waiting';
            RRStore.upsertWaiting(existing);
          }
        } catch (e) {
          stats.errors++;
          RRStore.logEvent({ level: 'WARN', job: 'runFollowUps', action: 'discover_error', threadId: thread.getId(), details: String(e), dryRun: cfg.DRY_RUN });
        }
      }
      offset += threads.length;
      RRStore.setCheckpoint('runFollowUps_discover', String(offset), { inProgress: true });
      if (threads.length < batchSize) {
        RRStore.setCheckpoint('runFollowUps_discover', '0', { doneAt: new Date().toISOString() });
        return;
      }
    }
    RRStore.setCheckpoint('runFollowUps_discover', String(offset), { inProgress: true });
  }
  // ---- Free slots ----

  function runFreeSlots() {
    var start = nowMs_();
    var cfg = RRStore.getConfig();
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) {
      RRStore.logEvent({ level: 'WARN', job: 'runFreeSlots', action: 'skipped_lock', details: 'Skipped overlapping execution.', dryRun: cfg.DRY_RUN });
      return { status: 'skipped_lock' };
    }
    try {
    var isOverTime = runtimeGuard_(start, cfg);
    var tz = cfg.TIMEZONE || Session.getScriptTimeZone() || 'UTC';
    var tzOffsetMin = getTzOffsetMinutes_(tz, new Date());
    var wh = workHoursObj_(cfg);
    var wd = workDaysObj_(cfg);
    var stats = { discovered: 0, returned: 0, deferred: 0, skipped: 0, errors: 0 };

    RRStore.logEvent({ level: 'INFO', job: 'runFreeSlots', action: 'start', details: 'dryRun=' + cfg.DRY_RUN, dryRun: cfg.DRY_RUN });

    // 1) Discover threads newly labeled RR/free-XX and archive+record them
    discoverSnoozed_(cfg, isOverTime, stats);

    // 2) If within work hours, see if we can return snoozed threads
    if (!isOverTime()) {
      var window = RRCore.currentWorkWindow({ nowMs: nowMs_(), workHours: wh, workDays: wd, tzOffsetMinutes: tzOffsetMin });
      if (!window) {
        RRStore.logEvent({ level: 'INFO', job: 'runFreeSlots', action: 'outside_work_window', details: 'Not in work hours/day; skipping return check.', dryRun: cfg.DRY_RUN });
        Logger.log('runFreeSlots: outside work window ' + JSON.stringify(stats));
        return stats;
      }

      // Build busy intervals from now to end of work window
      var busy = [];
      try {
        busy = RRCalendar.getBusyIntervals(new Date(window.startMs), new Date(window.endMs), {
          ignoreDeclined: true,
          ignoreTransparent: true,
          ignoreAllDay: false // all-day blocks by default (conservative); configurable later
        });
      } catch (e) {
        RRStore.logEvent({ level: 'ERROR', job: 'runFreeSlots', action: 'calendar_error', details: String(e), dryRun: cfg.DRY_RUN });
        return stats;
      }

      var snoozed = RRStore.listSnoozed('snoozed');
      if (snoozed.length === 0) {
        RRStore.logEvent({ level: 'INFO', job: 'runFreeSlots', action: 'no_snoozed', details: 'No snoozed threads.', dryRun: cfg.DRY_RUN });
        Logger.log('runFreeSlots: ' + JSON.stringify(stats));
        return stats;
      }

      // Determine the max gap available starting now.
      var gaps = RRCore.findFreeGaps(busy, window.startMs, window.endMs, 1, nowMs_());
      var gapStartingNow = null;
      for (var g = 0; g < gaps.length; g++) {
        if (gaps[g].startMs <= nowMs_() + 60000) { // starts now (within 1 min tolerance)
          gapStartingNow = gaps[g];
          break;
        }
      }
      if (!gapStartingNow) {
        RRStore.logEvent({ level: 'INFO', job: 'runFreeSlots', action: 'no_gap_now', details: 'No free gap starting now. busyCount=' + busy.length, dryRun: cfg.DRY_RUN });
        Logger.log('runFreeSlots: ' + JSON.stringify(stats));
        return stats;
      }

      var gapMinutes = gapStartingNow.minutes;
      var sentToday = RRStore.getRemindersSentToday(cfg);
      var remainingDaily = Math.max(0, cfg.MAX_REMINDERS_PER_DAY - sentToday);
      var cap = Math.min(cfg.MAX_PER_SLOT, remainingDaily);

      var pick = RRCore.pickSnoozedForGap(snoozed, gapMinutes, cap);
      if (cap <= 0 && pick.toReturn.length === 0) {
        // compute how many would be eligible for logging
        var eligibleCount = RRCore.pickSnoozedForGap(snoozed, gapMinutes, 999).toReturn.length;
        if (eligibleCount > 0) {
          RRStore.logEvent({ level: 'INFO', job: 'runFreeSlots', action: 'deferred_daily_cap', details: 'Gap ' + gapMinutes.toFixed(0) + 'm available, ' + eligibleCount + ' eligible, but daily cap reached.', dryRun: cfg.DRY_RUN });
          stats.deferred = eligibleCount;
        }
      }

      for (var i = 0; i < pick.toReturn.length; i++) {
        if (isOverTime()) break;
        var item = pick.toReturn[i];
        var thread = RRGmail.getThreadById_(item.threadId);
        if (!thread) {
          // Thread missing; mark returned to avoid loop
          item.status = 'missing';
          RRStore.upsertSnoozed(item);
          continue;
        }
        var labelName = RRGmail.getFreeSlotLabel_(thread);
        if (cfg.DRY_RUN) {
          RRStore.logEvent({ level: 'INFO', job: 'runFreeSlots', action: 'would_return', threadId: item.threadId,
            details: 'Would return to inbox (unread), remove ' + (labelName || 'RR/free-*') + ', add RR/returned. required=' + item.requiredMinutes + 'm gap=' + gapMinutes.toFixed(0) + 'm', dryRun: true });
        } else {
          RRGmail.returnToInbox_(thread);
          if (labelName) RRGmail.removeLabelFromThread_(thread, labelName);
          RRGmail.addLabelToThread_(thread, RRGmail.LABELS.RETURNED);
          RRStore.incrementRemindersSentToday(cfg, 1);
          item.status = 'returned';
          item.returnedAtMs = nowMs_();
          RRStore.upsertSnoozed(item);
          RRStore.logEvent({ level: 'INFO', job: 'runFreeSlots', action: 'returned', threadId: item.threadId,
            details: 'Returned to inbox. required=' + item.requiredMinutes + 'm gap=' + gapMinutes.toFixed(0) + 'm', dryRun: false });
        }
        stats.returned++;
      }

      // Deferred due to cap (eligible but not picked)
      var eligibleAll = RRCore.pickSnoozedForGap(snoozed, gapMinutes, 999).toReturn;
      var returnedIds = {};
      pick.toReturn.forEach(function (x) { returnedIds[x.threadId] = true; });
      var notPicked = eligibleAll.filter(function (x) { return !returnedIds[x.threadId]; });
      if (notPicked.length > 0) {
        stats.deferred += notPicked.length;
        RRStore.logEvent({ level: 'INFO', job: 'runFreeSlots', action: 'deferred_cap', details: notPicked.length + ' eligible threads deferred (cap).', dryRun: cfg.DRY_RUN });
      }
    }

    RRStore.logEvent({ level: 'INFO', job: 'runFreeSlots', action: 'complete', details: JSON.stringify(stats), dryRun: cfg.DRY_RUN });
    Logger.log('runFreeSlots: ' + JSON.stringify(stats));
    RRStore.recordJobRun('runFreeSlots', stats, nowMs_() - start, true, JSON.stringify(stats));
    maybeWriteDailySummary_(cfg);
    return stats;
    } catch (e) {
      RRStore.logEvent({ level: 'ERROR', job: 'runFreeSlots', action: 'error', details: String(e && e.stack || e), dryRun: cfg.DRY_RUN });
      try { RRStore.recordJobRun('runFreeSlots', { errors: 1 }, nowMs_() - start, false, String(e)); } catch (e2) {}
      throw e;
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  function discoverSnoozed_(cfg, isOverTime, stats) {
    var labels = ['RR/free-15', 'RR/free-30', 'RR/free-60'];
    for (var li = 0; li < labels.length; li++) {
      if (isOverTime()) return;
      var labelName = labels[li];
      var label = GmailApp.getUserLabelByName(labelName);
      if (!label) continue;
      var threads = label.getThreads(0, 50); // bounded
      for (var i = 0; i < threads.length; i++) {
        if (isOverTime()) return;
        var thread = threads[i];
        try {
          var threadId = thread.getId();
          var existing = RRStore.getSnoozed(threadId);
          if (existing && existing.status === 'snoozed') continue; // already recorded
          var minutes = RRGmail.parseFreeMinutes_(labelName);
          if (!minutes) continue;
          var subject = thread.getFirstMessageSubject() || '';
          if (cfg.DRY_RUN) {
            RRStore.logEvent({ level: 'INFO', job: 'runFreeSlots', action: 'would_archive_snoozed', threadId: threadId,
              details: 'Would archive and record snoozed thread "' + subject + '" for ' + minutes + 'm gap.', dryRun: true });
          } else {
            RRGmail.archiveThread_(thread);
            RRStore.upsertSnoozed({
              threadId: threadId,
              subject: subject,
              requiredMinutes: minutes,
              snoozedAtMs: nowMs_(),
              status: 'snoozed',
              returnedAtMs: 0,
              updatedMs: nowMs_()
            });
            RRStore.logEvent({ level: 'INFO', job: 'runFreeSlots', action: 'archived_snoozed', threadId: threadId,
              details: 'Archived and recorded snoozed thread "' + subject + '" for ' + minutes + 'm gap.', dryRun: false });
          }
          stats.discovered++;
        } catch (e) {
          stats.errors++;
          RRStore.logEvent({ level: 'WARN', job: 'runFreeSlots', action: 'discover_error', threadId: thread.getId(), details: String(e), dryRun: cfg.DRY_RUN });
        }
      }
    }
  }
  // ---- Backtest ----

  function backtest() {
    var start = nowMs_();
    var cfg = RRStore.getConfig();
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) {
      RRStore.logEvent({ level: 'WARN', job: 'backtest', action: 'skipped_lock', details: 'Skipped overlapping execution.', dryRun: cfg.DRY_RUN });
      return { status: 'skipped_lock' };
    }
    try {
    var isOverTime = runtimeGuard_(start, cfg);
    var myEmails = RRGmail.getMyEmails_();
    var lookbackDays = Math.max(1, cfg.LOOKBACK_DAYS);
    var query = 'in:sent newer_than:' + lookbackDays + 'd';
    var batchSize = Math.max(5, Math.min(cfg.BATCH_SIZE_THREADS, 50));

    // First pass: collect delays per contact (for adaptive expected)
    var contactSamples = {}; // contactKey -> [hours]
    var cases = []; // {contactKey, sentMs, replyMs|null, delayHours|null}
    var offset = 0;

    RRStore.logEvent({ level: 'INFO', job: 'backtest', action: 'start', details: 'query=' + query, dryRun: cfg.DRY_RUN });

    while (!isOverTime()) {
      var threads = RRGmail.searchThreads(query, offset, batchSize);
      if (!threads || threads.length === 0) break;
      for (var i = 0; i < threads.length; i++) {
        if (isOverTime()) break;
        var thread = threads[i];
        try {
          var messages = RRGmail.getThreadMessages_(thread, myEmails);
          var nonDraft = messages.filter(function (m) { return !m.isDraft; });
          // collect resolved reply delays
          var delays = RRCore.replyDelays(nonDraft, myEmails, { ignoreRegexStr: cfg.IGNORE_SENDERS_REGEX });
          delays.forEach(function (d) {
            var key = RRStore.contactKeyForEmail(d.contact, cfg);
            if (!key) return;
            if (!contactSamples[key]) contactSamples[key] = [];
            contactSamples[key].push(d.hours);
            cases.push({ contactKey: key, sentMs: d.sentMs, replyMs: d.replyMs, delayHours: d.hours, resolved: true });
          });

          // collect unresolved last-sent-no-reply cases
          if (nonDraft.length > 0) {
            var last = nonDraft[nonDraft.length - 1];
            if (last.isMe) {
              var contact = RRGmail.primaryContactForThread_(nonDraft, myEmails, cfg.IGNORE_SENDERS_REGEX);
              var ck = RRStore.contactKeyForEmail(contact, cfg);
              if (ck) {
                cases.push({ contactKey: ck, sentMs: last.dateMs, replyMs: null, delayHours: null, resolved: false });
              }
            }
          }
        } catch (e) {
          // skip thread
        }
      }
      offset += threads.length;
      if (threads.length < batchSize) break;
    }

    // Evaluate rules
    var fixedThreshold = 72; // 3 days
    var results = {
      fixed: { reminders: 0, falseAlarms: 0, caughtStalls: 0, totalCases: 0 },
      adaptive: { reminders: 0, falseAlarms: 0, caughtStalls: 0, totalCases: 0 },
      meta: { cases: cases.length, contacts: Object.keys(contactSamples).length, lookbackDays: lookbackDays }
    };

    cases.forEach(function (c) {
      var samples = contactSamples[c.contactKey] || [];
      var expected = RRCore.expectedReplyHours(samples, cfg);
      var adaptiveThreshold = RRCore.overdueThresholdHours(expected, cfg.K_START, cfg.MIN_WAIT_HOURS);

      // Evaluate fixed
      evalCase_(c, fixedThreshold, cfg, results.fixed);
      // Evaluate adaptive
      evalCase_(c, adaptiveThreshold, cfg, results.adaptive);
    });

    var summary = formatBacktestSummary_(results);
    RRStore.logEvent({ level: 'INFO', job: 'backtest', action: 'result', details: summary, dryRun: cfg.DRY_RUN });
    Logger.log(summary);
    try { RRStore.recordBacktestResult(results, summary); } catch (e) {}
    RRStore.recordJobRun('backtest', { scanned: cases.length, errors: 0 }, nowMs_()-start, true, 'cases=' + cases.length);
    writeWeeklyDigest_(cfg);
    maybeWriteDailySummary_(cfg);
    return { summary: summary, results: results };
    } catch (e) {
      RRStore.logEvent({ level: 'ERROR', job: 'backtest', action: 'error', details: String(e && e.stack || e), dryRun: cfg.DRY_RUN });
      try { RRStore.recordJobRun('backtest', { errors: 1 }, nowMs_()-start, false, String(e)); } catch (e2) {}
      throw e;
    } finally {
      try { lock.releaseLock(); } catch (e) {}
    }
  }

  function evalCase_(c, thresholdHours, cfg, out) {
    out.totalCases++;
    var wouldPing = false;
    if (c.resolved) {
      // Would ping if reply took longer than threshold
      wouldPing = c.delayHours > thresholdHours;
    } else {
      // Unresolved: would ping if it's been long enough since sent
      var elapsed = (nowMs_() - c.sentMs) / 3600000;
      wouldPing = elapsed > thresholdHours;
    }
    if (!wouldPing) return;
    out.reminders++;

    if (c.resolved) {
      // False alarm: reply came within FALSE_ALARM_HOURS after the would-be ping
      var hoursAfterPing = c.delayHours - thresholdHours;
      if (hoursAfterPing >= 0 && hoursAfterPing <= cfg.FALSE_ALARM_HOURS) {
        out.falseAlarms++;
      }
      // Caught stall: no reply within GHOST_DAYS after the ping
      if (hoursAfterPing > (cfg.GHOST_DAYS * 24)) {
        out.caughtStalls++;
      }
    } else {
      // Unresolved and would have pinged: count as caught stall if it's been ghost_days since ping
      var elapsedSincePing = (nowMs_() - c.sentMs) / 3600000 - thresholdHours;
      if (elapsedSincePing >= cfg.GHOST_DAYS * 24) {
        out.caughtStalls++;
      }
      // false alarm can't be known (no reply observed)
    }
  }

  function formatBacktestSummary_(r) {
    var lines = [];
    lines.push('ReplyRadar Backtest (last ' + r.meta.lookbackDays + ' days)');
    lines.push('Cases analyzed: ' + r.meta.cases + ' (contacts: ' + r.meta.contacts + ')');
    lines.push('');
    lines.push('Fixed 72h rule:');
    lines.push('  Reminders:     ' + r.fixed.reminders);
    lines.push('  False alarms:  ' + r.fixed.falseAlarms + ' (replied within 24h after would-be ping)');
    lines.push('  Caught stalls: ' + r.fixed.caughtStalls + ' (no reply within 7d after would-be ping)');
    lines.push('');
    lines.push('Adaptive rule (median * k_start, per-contact):');
    lines.push('  Reminders:     ' + r.adaptive.reminders);
    lines.push('  False alarms:  ' + r.adaptive.falseAlarms + ' (replied within 24h after would-be ping)');
    lines.push('  Caught stalls: ' + r.adaptive.caughtStalls + ' (no reply within 7d after would-be ping)');
    lines.push('');
    lines.push('Definitions:');
    lines.push('- Case: a sent message that got a reply (resolved) or was last in thread with no reply (unresolved).');
    lines.push('- Reminder: the rule would have pinged (elapsed > threshold).');
    lines.push('- False alarm: resolved case where reply arrived within 24h after the would-be ping.');
    lines.push('- Caught stall: no reply observed within 7 days after the would-be ping (or still unresolved after 7d).');
    lines.push('- Adaptive uses per-contact median reply hours (from same lookback window) * K_START, floored by MIN_WAIT_HOURS.');
    return lines.join('\n');
  }

  function runScheduledJobs() {
    var cfg = RRStore.getConfig();
    var results = {};
    // Always run hourly jobs
    results.runFollowUps = runFollowUps();
    results.runFreeSlots = runFreeSlots();

    // Daily learn (once per day)
    try {
      var tz = cfg.TIMEZONE || Session.getScriptTimeZone() || 'UTC';
      var today = RRStore.getTodayDateStr_(tz);
      var learnCp = RRStore.getCheckpoint('job_status_learnFromHistory');
      var lastLearnDay = learnCp && learnCp.extra && learnCp.extra.lastRunIso ? RRStore.getTodayDateStr_(tz) : '';
      // Use checkpoint date guard
      var learnGuard = RRStore.getCheckpoint('schedule_learn_daily');
      if (!learnGuard.extra || learnGuard.extra.date !== today) {
        results.learnFromHistory = learnFromHistory();
        RRStore.setCheckpoint('schedule_learn_daily', today, { date: today, atIso: new Date().toISOString() });
      } else {
        results.learnFromHistory = { status: 'skipped_already_ran_today' };
      }
    } catch (e) {
      results.learnFromHistory = { status: 'error', error: String(e) };
    }

    // Weekly backtest (once every 7 days)
    try {
      var btGuard = RRStore.getCheckpoint('schedule_backtest_weekly');
      var last = btGuard && btGuard.extra && btGuard.extra.atMs ? Number(btGuard.extra.atMs) : 0;
      if (!last || (nowMs_() - last) >= 7 * 24 * 3600000) {
        results.backtest = backtest();
        RRStore.setCheckpoint('schedule_backtest_weekly', String(nowMs_()), { atMs: nowMs_(), atIso: new Date().toISOString() });
      } else {
        results.backtest = { status: 'skipped_not_due' };
      }
    } catch (e) {
      results.backtest = { status: 'error', error: String(e) };
    }
    return results;
  }

  // ---- Public API ----
  return {
    setup: setup,
    teardown: teardown,
    ensureTriggers_: ensureTriggers_,
    learnFromHistory: learnFromHistory,
    runFollowUps: runFollowUps,
    runFreeSlots: runFreeSlots,
    backtest: backtest,
    runScheduledJobs: runScheduledJobs
  };
})();

// Top-level Apps Script entry points (trigger targets)
function setup() { return RR.setup(); }
function teardown() { return RR.teardown(); }
function learnFromHistory() { return RR.learnFromHistory(); }
function runFollowUps() { return RR.runFollowUps(); }
function runFreeSlots() { return RR.runFreeSlots(); }
function backtest() { return RR.backtest(); }
function runScheduledJobs() { return RR.runScheduledJobs(); }
