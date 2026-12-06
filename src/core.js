/**
 * ReplyRadar core logic - PURE functions only (no Apps Script calls).
 * Works as Apps Script globals and as a Node module for tests.
 */

var RRCore = (function () {
  'use strict';

  /** Median of a numeric array. Returns null for empty input. */
  function median(values) {
    if (!values || values.length === 0) return null;
    var sorted = values.slice().sort(function (a, b) { return a - b; });
    var mid = Math.floor(sorted.length / 2);
    if (sorted.length % 2 === 0) {
      return (sorted[mid - 1] + sorted[mid]) / 2;
    }
    return sorted[mid];
  }

  /**
   * Normalize an email address for identity comparison.
   * Extracts the address from "Name <addr>" forms and lowercases.
   */
  function normalizeEmail(raw) {
    if (!raw) return '';
    var s = String(raw).trim().toLowerCase();
    var m = s.match(/<([^>]+)>/);
    if (m) s = m[1].trim();
    return s;
  }

  /**
   * Extract the domain from a normalized email.
   */
  function emailDomain(email) {
    var e = normalizeEmail(email);
    var i = e.lastIndexOf('@');
    return i === -1 ? '' : e.slice(i + 1);
  }

  /**
   * Whether an address should be ignored (no-reply / mailing list / newsletter).
   * ignoreRegexStr is a JS regex source string (e.g. "no-?reply|noreply|newsletter").
   */
  function isIgnoredSender(email, ignoreRegexStr) {
    var e = normalizeEmail(email);
    if (!e) return true;
    if (ignoreRegexStr) {
      try {
        var re = new RegExp(ignoreRegexStr, 'i');
        if (re.test(e)) return true;
      } catch (err) {
        // Invalid regex: fall back to not ignoring by pattern.
      }
    }
    return false;
  }

  /**
   * Compute reply-delay samples (in hours) from a thread's messages.
   *
   * messages: Array of { from: string, dateMs: number, isMe: boolean }
   *   ordered by date ascending.
   * myEmails: Array of normalized emails that belong to me (lowercased).
   * options: { ignoreRegexStr, minHours, maxHours }
   *
   * For each message I sent, find the next message from a non-me, non-ignored sender.
   * The elapsed hours is one sample attributed to that responder.
   * Returns Array of { contact, hours, sentMs, replyMs }.
   */
  function replyDelays(messages, myEmails, options) {
    options = options || {};
    var minHours = typeof options.minHours === 'number' ? options.minHours : 0.01;
    var maxHours = typeof options.maxHours === 'number' ? options.maxHours : 24 * 30; // cap at 30 days
    var ignoreRegexStr = options.ignoreRegexStr || '';
    var meSet = {};
    (myEmails || []).forEach(function (e) { meSet[normalizeEmail(e)] = true; });

    function fromIsMe(msg) {
      if (typeof msg.isMe === 'boolean') return msg.isMe;
      return !!meSet[normalizeEmail(msg.from)];
    }

    var out = [];
    for (var i = 0; i < messages.length; i++) {
      var m = messages[i];
      if (!fromIsMe(m)) continue;
      // Find next reply from someone else (not me, not ignored).
      // If I send another message before they reply, skip this sample (I followed up / double-sent).
      var found = false;
      for (var j = i + 1; j < messages.length; j++) {
        var r = messages[j];
        if (fromIsMe(r)) break; // followed up before getting a reply; no sample for this sent message
        var contact = normalizeEmail(r.from);
        if (!contact || isIgnoredSender(contact, ignoreRegexStr)) continue;
        var hours = (r.dateMs - m.dateMs) / (1000 * 60 * 60);
        if (isFinite(hours) && hours >= minHours && hours <= maxHours) {
          out.push({ contact: contact, hours: hours, sentMs: m.dateMs, replyMs: r.dateMs });
          found = true;
          break; // only the first real reply counts for this sent message
        }
        // Invalid timestamp/sample: skip and keep looking for a valid reply.
      }
    }
    return out;
  }

  /**
   * Expected reply time in hours for a contact.
   * samples: array of numbers (hours).
   * cfg: { minSamples, defaultWaitHours, minWaitHours }
   */
  function expectedReplyHours(samples, cfg) {
    cfg = cfg || {};
    var minSamples = num(cfg.minSamples, 3);
    var defaultWait = num(cfg.defaultWaitHours, 48);
    var minWait = num(cfg.minWaitHours, 12);
    if (samples && samples.length >= minSamples) {
      var med = median(samples);
      if (med !== null && isFinite(med)) {
        return Math.max(minWait, med);
      }
    }
    return Math.max(minWait, defaultWait);
  }

  /**
   * Compute the overdue threshold hours for a contact.
   * threshold = max(minWaitHours, k * expectedHours)
   */
  function overdueThresholdHours(expectedHours, k, minWaitHours) {
    var base = num(expectedHours, 48);
    var kk = num(k, 1.5);
    var minW = num(minWaitHours, 12);
    return Math.max(minW, kk * base);
  }

  /**
   * Parse "HH:MM-HH:MM" work hours string.
   * Returns { startMin, endMin } in minutes since midnight, or null.
   */
  function parseWorkHours(str) {
    if (!str || typeof str !== 'string') return null;
    var m = str.trim().match(/^(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})$/);
    if (!m) return null;
    var startMin = parseInt(m[1], 10) * 60 + parseInt(m[2], 10);
    var endMin = parseInt(m[3], 10) * 60 + parseInt(m[4], 10);
    if (startMin < 0 || startMin > 1439 || endMin < 0 || endMin > 1440 || endMin <= startMin) return null;
    return { startMin: startMin, endMin: endMin };
  }

  /**
   * Parse work days string like "Mon-Fri" or "Mon,Tue,Wed,Thu,Fri".
   * Returns a Set of JS day numbers (0=Sun..6=Sat).
   */
  function parseWorkDays(str) {
    var map = { sun: 0, mon: 1, tue: 2, wed: 3, thu: 4, fri: 5, sat: 6 };
    var days = {};
    if (!str || typeof str !== 'string') {
      [1, 2, 3, 4, 5].forEach(function (d) { days[d] = true; });
      return days;
    }
    var s = str.trim().toLowerCase();
    // Range form Mon-Fri
    var range = s.match(/^(sun|mon|tue|wed|thu|fri|sat)\s*-\s*(sun|mon|tue|wed|thu|fri|sat)$/);
    if (range) {
      var start = map[range[1]];
      var end = map[range[2]];
      var i = start;
      while (true) {
        days[i] = true;
        if (i === end) break;
        i = (i + 1) % 7;
        if (i === start) break; // safety
      }
      return days;
    }
    // Comma/space list
    var parts = s.split(/[\s,]+/);
    parts.forEach(function (p) {
      var key = p.slice(0, 3);
      if (key in map) days[map[key]] = true;
    });
    if (Object.keys(days).length === 0) {
      [1, 2, 3, 4, 5].forEach(function (d) { days[d] = true; });
    }
    return days;
  }

  /**
   * Convert a Date/ms to minutes-since-midnight in a given timezone offset.
   * For pure computation we accept a "local" minute-of-day extractor function.
   * In core, we use a simple helper that takes (dateMs, tzOffsetMinutes).
   * tzOffsetMinutes is the offset such that local = utc + offset.
   */
  function minutesSinceMidnight(dateMs, tzOffsetMinutes) {
    var offsetMs = (tzOffsetMinutes || 0) * 60 * 1000;
    var localMs = dateMs + offsetMs;
    var d = new Date(localMs);
    return d.getUTCHours() * 60 + d.getUTCMinutes() + d.getUTCSeconds() / 60;
  }

  function dayOfWeek(dateMs, tzOffsetMinutes) {
    var offsetMs = (tzOffsetMinutes || 0) * 60 * 1000;
    var localMs = dateMs + offsetMs;
    return new Date(localMs).getUTCDay();
  }

  /**
   * Calculate elapsed business hours between startMs and endMs.
   * Counts only time within workHours on workDays.
   * tzOffsetMinutes: offset of the user's timezone from UTC in minutes (e.g. -240 for EDT).
   * For simplicity and testability this uses a fixed offset; real GAS code should compute
   * per-day offsets if DST matters, but for v1 fixed offset is documented.
   */
  function businessHoursBetween(startMs, endMs, workHours, workDays, tzOffsetMinutes) {
    if (endMs <= startMs) return 0;
    var wh = workHours || { startMin: 9 * 60, endMin: 18 * 60 };
    var wd = workDays || { 1: true, 2: true, 3: true, 4: true, 5: true };
    var offsetMs = (tzOffsetMinutes || 0) * 60 * 1000;

    // Walk day by day in local time.
    var totalMinutes = 0;
    // Start at local midnight of start day.
    var localStart = new Date(startMs + offsetMs);
    var dayStartUtc = Date.UTC(localStart.getUTCFullYear(), localStart.getUTCMonth(), localStart.getUTCDate());
    // iterate days
    var cursorDayUtc = dayStartUtc;
    var safety = 0;
    while (cursorDayUtc <= endMs + offsetMs + 86400000 && safety < 400) {
      safety++;
      var dayStartMs = cursorDayUtc - offsetMs; // actual UTC ms of local midnight
      var dayEndMs = dayStartMs + 86400000;
      var dow = new Date(cursorDayUtc).getUTCDay();
      if (wd[dow]) {
        var workStart = dayStartMs + wh.startMin * 60000;
        var workEnd = dayStartMs + wh.endMin * 60000;
        var a = Math.max(startMs, workStart);
        var b = Math.min(endMs, workEnd);
        if (b > a) totalMinutes += (b - a) / 60000;
      }
      if (dayStartMs > endMs) break;
      cursorDayUtc += 86400000;
    }
    return totalMinutes / 60;
  }

  /**
   * Decide if a waiting thread is overdue.
   * args: {
   *   lastSentMs, nowMs, expectedHours, k, minWaitHours,
   *   businessHoursOnly, workHours, workDays, tzOffsetMinutes
   * }
   * Returns { overdue, elapsedHours, thresholdHours }
   */
  function isOverdue(args) {
    args = args || {};
    var lastSentMs = num(args.lastSentMs, 0);
    var nowMs = num(args.nowMs, Date.now());
    var expectedHours = num(args.expectedHours, 48);
    var k = num(args.k, 1.5);
    var minWaitHours = num(args.minWaitHours, 12);
    var threshold = overdueThresholdHours(expectedHours, k, minWaitHours);

    var elapsedHours;
    if (args.businessHoursOnly) {
      var wh = args.workHours || { startMin: 9 * 60, endMin: 18 * 60 };
      var wd = args.workDays || { 1: true, 2: true, 3: true, 4: true, 5: true };
      elapsedHours = businessHoursBetween(lastSentMs, nowMs, wh, wd, num(args.tzOffsetMinutes, 0));
    } else {
      elapsedHours = Math.max(0, (nowMs - lastSentMs) / (1000 * 60 * 60));
    }

    return {
      overdue: elapsedHours >= threshold,
      elapsedHours: elapsedHours,
      thresholdHours: threshold
    };
  }

  /**
   * Update sensitivity k based on outcome.
   * outcome: 'false_alarm' | 'ghosted' | 'good' | 'replied'
   * Returns new k clamped to [kMin, kMax].
   */
  function updateSensitivity(args) {
    args = args || {};
    var k = num(args.k, 1.5);
    var kMin = num(args.kMin, 1.2);
    var kMax = num(args.kMax, 4.0);
    var falseAlarmBump = num(args.falseAlarmBump, 0.15); // +15%
    var ghostDrop = num(args.ghostDrop, 0.10); // -10%
    var outcome = args.outcome;

    if (outcome === 'false_alarm') {
      k = k * (1 + falseAlarmBump);
    } else if (outcome === 'ghosted') {
      k = k * (1 - ghostDrop);
    }
    // 'good' / 'replied' / unknown: no change
    if (k < kMin) k = kMin;
    if (k > kMax) k = kMax;
    // round to avoid float drift
    return Math.round(k * 10000) / 10000;
  }

  /**
   * Determine outcome of a ping.
   * pingedAtMs: when we nudged
   * repliedAtMs: when they replied (or null)
   * nowMs: current time
   * cfg: { falseAlarmHours, ghostDays }
   * Returns 'false_alarm' | 'ghosted' | 'pending' | 'no_ping'
   */
  function outcomeForPing(pingedAtMs, repliedAtMs, nowMs, cfg) {
    cfg = cfg || {};
    if (!pingedAtMs) return 'no_ping';
    var falseAlarmHours = num(cfg.falseAlarmHours, 24);
    var ghostDays = num(cfg.ghostDays, 7);
    if (repliedAtMs) {
      var hoursAfterPing = (repliedAtMs - pingedAtMs) / (1000 * 60 * 60);
      if (hoursAfterPing >= 0 && hoursAfterPing <= falseAlarmHours) return 'false_alarm';
      return 'replied_late';
    }
    var daysSincePing = (nowMs - pingedAtMs) / (1000 * 60 * 60 * 24);
    if (daysSincePing >= ghostDays) return 'ghosted';
    return 'pending';
  }

  /**
   * Merge busy intervals and return merged sorted intervals.
   * intervals: Array of { startMs, endMs }
   */
  function mergeIntervals(intervals) {
    if (!intervals || intervals.length === 0) return [];
    var sorted = intervals
      .filter(function (it) { return it && isFinite(it.startMs) && isFinite(it.endMs) && it.endMs > it.startMs; })
      .slice()
      .sort(function (a, b) { return a.startMs - b.startMs || a.endMs - b.endMs; });
    if (sorted.length === 0) return [];
    var merged = [{ startMs: sorted[0].startMs, endMs: sorted[0].endMs }];
    for (var i = 1; i < sorted.length; i++) {
      var last = merged[merged.length - 1];
      var cur = sorted[i];
      if (cur.startMs <= last.endMs) { // overlap or touching
        if (cur.endMs > last.endMs) last.endMs = cur.endMs;
      } else {
        merged.push({ startMs: cur.startMs, endMs: cur.endMs });
      }
    }
    return merged;
  }

  /**
   * Find free gaps within a window, given busy intervals.
   * busyIntervals: Array of { startMs, endMs }
   * windowStartMs, windowEndMs: the window to search (e.g. now until end of work day)
   * minMinutes: minimum gap length
   * nowMs: current time (gaps must start >= nowMs)
   *
   * Returns Array of { startMs, endMs, minutes } sorted by start.
   */
  function findFreeGaps(busyIntervals, windowStartMs, windowEndMs, minMinutes, nowMs) {
    var start = Math.max(num(windowStartMs, 0), num(nowMs, 0));
    var end = num(windowEndMs, 0);
    var minMin = num(minMinutes, 0);
    if (end <= start) return [];

    // Clip and merge busy intervals to window.
    var clipped = [];
    (busyIntervals || []).forEach(function (it) {
      if (!it) return;
      var s = Math.max(num(it.startMs, 0), start);
      var e = Math.min(num(it.endMs, 0), end);
      if (e > s) clipped.push({ startMs: s, endMs: e });
    });
    var merged = mergeIntervals(clipped);

    var gaps = [];
    var cursor = start;
    for (var i = 0; i < merged.length; i++) {
      var b = merged[i];
      if (b.startMs > cursor) {
        var gapMin = (b.startMs - cursor) / 60000;
        if (gapMin >= minMin) gaps.push({ startMs: cursor, endMs: b.startMs, minutes: gapMin });
      }
      if (b.endMs > cursor) cursor = b.endMs;
      if (cursor >= end) break;
    }
    if (cursor < end) {
      var tailMin = (end - cursor) / 60000;
      if (tailMin >= minMin) gaps.push({ startMs: cursor, endMs: end, minutes: tailMin });
    }
    return gaps;
  }

  /**
   * Compute the "now" work window for free-slot detection.
   * Returns { startMs, endMs } for today's work window intersected with [nowMs, endOfDay],
   * or null if now is outside work hours / not a work day.
   *
   * args: { nowMs, workHours, workDays, tzOffsetMinutes }
   */
  function currentWorkWindow(args) {
    args = args || {};
    var nowMs = num(args.nowMs, Date.now());
    var wh = args.workHours || { startMin: 9 * 60, endMin: 18 * 60 };
    var wd = args.workDays || { 1: true, 2: true, 3: true, 4: true, 5: true };
    var offsetMs = num(args.tzOffsetMinutes, 0) * 60 * 1000;

    var localNow = new Date(nowMs + offsetMs);
    var dow = localNow.getUTCDay();
    if (!wd[dow]) return null;

    var dayStartUtc = Date.UTC(localNow.getUTCFullYear(), localNow.getUTCMonth(), localNow.getUTCDate());
    var dayStartMs = dayStartUtc - offsetMs;
    var workStart = dayStartMs + wh.startMin * 60000;
    var workEnd = dayStartMs + wh.endMin * 60000;
    var start = Math.max(nowMs, workStart);
    var end = workEnd;
    if (end <= start) return null;
    return { startMs: start, endMs: end };
  }

  /**
   * Pick snoozed threads to return given a free gap starting now.
   * snoozed: Array of { threadId, requiredMinutes, snoozedAtMs, ... }
   * gapMinutes: available free minutes starting now
   * cap: max items to return
   * Returns { toReturn: [...], remaining: [...] } preserving oldest-first by snoozedAtMs.
   */
  function pickSnoozedForGap(snoozed, gapMinutes, cap) {
    var eligible = (snoozed || [])
      .filter(function (s) { return s && num(s.requiredMinutes, Infinity) <= gapMinutes; })
      .slice()
      .sort(function (a, b) { return num(a.snoozedAtMs, 0) - num(b.snoozedAtMs, 0); });
    var toReturn = eligible.slice(0, Math.max(0, num(cap, 0)));
    var toReturnIds = {};
    toReturn.forEach(function (s) { toReturnIds[s.threadId] = true; });
    var remaining = (snoozed || []).filter(function (s) { return !toReturnIds[s.threadId]; });
    return { toReturn: toReturn, remaining: remaining };
  }

  /**
   * Apply a daily cap across items, preserving order.
   * items: array
   * dailyCap: max total per day
   * alreadySentToday: number already sent
   * Returns { toSend, deferred, remainingCap }
   */
  function applyDailyCap(items, dailyCap, alreadySentToday) {
    var cap = Math.max(0, num(dailyCap, 0));
    var used = Math.max(0, num(alreadySentToday, 0));
    var remaining = Math.max(0, cap - used);
    var list = (items || []).slice();
    return {
      toSend: list.slice(0, remaining),
      deferred: list.slice(remaining),
      remainingCap: remaining
    };
  }

  /**
   * Decide which waiting threads should be pinged now.
   * waiting: Array of {
   *   threadId, contact, lastSentMs, expectedHours, k, remindersSentToday, lastPingMs
   * }
   * cfg: { minWaitHours, businessHoursOnly, workHours, workDays, tzOffsetMinutes, maxRemindersPerDay, alreadySentToday }
   * nowMs: number
   *
   * Returns { toPing: [{threadId, reason, elapsedHours, thresholdHours}], deferred: [...], skipped: [...] }
   * toPing is ordered oldest-lastSent first (longest waiting first).
   */
  function selectOverdueToPing(waiting, cfg, nowMs) {
    cfg = cfg || {};
    var now = num(nowMs, Date.now());
    var overdue = [];
    var skipped = [];

    (waiting || []).forEach(function (w) {
      if (!w || !w.threadId) return;
      var decision = isOverdue({
        lastSentMs: w.lastSentMs,
        nowMs: now,
        expectedHours: num(w.expectedHours, cfg.defaultWaitHours || 48),
        k: num(w.k, cfg.kStart || 1.5),
        minWaitHours: num(cfg.minWaitHours, 12),
        businessHoursOnly: !!cfg.businessHoursOnly,
        workHours: cfg.workHours,
        workDays: cfg.workDays,
        tzOffsetMinutes: num(cfg.tzOffsetMinutes, 0)
      });
      if (decision.overdue) {
        overdue.push({
          threadId: w.threadId,
          contact: w.contact || '',
          lastSentMs: w.lastSentMs,
          elapsedHours: decision.elapsedHours,
          thresholdHours: decision.thresholdHours,
          reason: 'overdue'
        });
      } else {
        skipped.push({ threadId: w.threadId, reason: 'not_overdue', elapsedHours: decision.elapsedHours, thresholdHours: decision.thresholdHours });
      }
    });

    // Oldest waiting first (smallest lastSentMs = waiting longest)
    overdue.sort(function (a, b) { return num(a.lastSentMs, 0) - num(b.lastSentMs, 0); });

    var capped = applyDailyCap(overdue, num(cfg.maxRemindersPerDay, 5), num(cfg.alreadySentToday, 0));
    return {
      toPing: capped.toSend,
      deferred: capped.deferred,
      skipped: skipped,
      remainingCap: capped.remainingCap
    };
  }

  /**
   * Clamp k into bounds.
   */
  function clampK(k, kMin, kMax) {
    var v = num(k, 1.5);
    v = Math.max(num(kMin, 1.2), Math.min(num(kMax, 4.0), v));
    return Math.round(v * 10000) / 10000;
  }

  function num(v, fallback) {
    var n = typeof v === 'number' ? v : (typeof v === 'string' && v.trim() !== '' ? Number(v) : NaN);
    return isFinite(n) ? n : fallback;
  }

  function clamp(v, lo, hi) {
    return Math.min(hi, Math.max(lo, v));
  }

  /**
   * Parse a "HH:MM" time to minutes since midnight.
   */
  function parseTimeHM(str) {
    if (!str || typeof str !== 'string') return null;
    var m = str.trim().match(/^(\d{1,2}):(\d{2})$/);
    if (!m) return null;
    var h = parseInt(m[1], 10);
    var min = parseInt(m[2], 10);
    if (h < 0 || h > 23 || min < 0 || min > 59) return null;
    return h * 60 + min;
  }

  /**
   * Format ms epoch to ISO-like UTC string (pure, for logs/tests).
   */
  function fmtIso(ms) {
    if (!isFinite(ms)) return '';
    return new Date(ms).toISOString();
  }

  /**
   * Desired trigger plan (pure data). Used by setup() to create/update triggers.
   * schedule: { type: 'hours', every: N } | { type: 'minutes', every: N } | { type: 'days', every: 1, atHour: H } | { type: 'weeks', every: 1, onWeekDay, atHour }
   */
  function triggerPlan() {
    return [
      { handler: 'runFollowUps', schedule: { type: 'hours', every: 1 } },
      { handler: 'runFreeSlots', schedule: { type: 'minutes', every: 15 } },
      { handler: 'learnFromHistory', schedule: { type: 'days', every: 1, atHour: 3 } },
      { handler: 'backtest', schedule: { type: 'weeks', every: 1, onWeekDay: 'SUNDAY', atHour: 4 } }
    ];
  }

  /**
   * Decide whether to nudge now given last ping and cooldown.
   */
  function canPingNow(args) {
    args = args || {};
    var lastPingMs = num(args.lastPingMs, 0);
    var nowMs = num(args.nowMs, Date.now());
    var cooldownHours = num(args.cooldownHours, 24);
    if (!lastPingMs) return { ok: true, reason: 'never_pinged' };
    var hoursSince = (nowMs - lastPingMs) / 3600000;
    if (hoursSince < cooldownHours) return { ok: false, reason: 'cooldown', hoursSince: hoursSince };
    return { ok: true, reason: 'cooldown_elapsed', hoursSince: hoursSince };
  }

  /**
   * Normalize a job metrics object for logging/summary.
   */
  function normalizeJobMetrics(metrics) {
    metrics = metrics || {};
    return {
      scanned: Math.max(0, num(metrics.scanned, 0)),
      reminders: Math.max(0, num(metrics.reminders || metrics.pinged, 0)),
      replies: Math.max(0, num(metrics.replies || metrics.replied, 0)),
      returned: Math.max(0, num(metrics.returned, 0)),
      samplesAdded: Math.max(0, num(metrics.samplesAdded, 0)),
      errors: Math.max(0, num(metrics.errors, 0)),
      deferred: Math.max(0, num(metrics.deferred, 0)),
      ghosted: Math.max(0, num(metrics.ghosted, 0)),
      newWaiting: Math.max(0, num(metrics.newWaiting, 0)),
      discovered: Math.max(0, num(metrics.discovered, 0))
    };
  }

  /**
   * Parse SLA rules from a string.
   * Format: comma/newline separated entries like:
   *   alice@example.com=4
   *   *@client.com=8
   *   client.com=12
   * Returns array of { pattern, hours }.
   */
  function parseSlaRules(str) {
    if (!str || typeof str !== 'string') return [];
    return str.split(/[\n,]+/).map(function (part) {
      var s = part.trim();
      if (!s) return null;
      var m = s.match(/^(.+?)\s*=\s*(\d+(?:\.\d+)?)\s*h?$/i);
      if (!m) return null;
      var pattern = m[1].trim().toLowerCase();
      var hours = Number(m[2]);
      if (!isFinite(hours) || hours <= 0) return null;
      return { pattern: pattern, hours: hours };
    }).filter(Boolean);
  }

  /**
   * Match SLA override for a contact email. Returns hours or null.
   * Supports exact email, @domain, *@domain, domain.
   */
  function matchSlaHours(email, rules) {
    var e = normalizeEmail(email);
    if (!e) return null;
    var domain = emailDomain(e);
    var best = null;
    (rules || []).forEach(function (r) {
      if (!r || !r.pattern) return;
      var p = String(r.pattern).toLowerCase();
      var match = false;
      if (p === e) match = true;
      else if (p === domain) match = true;
      else if (p === '*@' + domain) match = true;
      else if (p.indexOf('@') === 0 && p.slice(1) === domain) match = true;
      if (match) {
        // exact email wins over domain
        if (best === null || p === e || (best.pattern !== e && p.indexOf('@') !== -1)) best = r;
      }
    });
    return best ? best.hours : null;
  }

  /**
   * Determine effective threshold with optional SLA override.
   */
  function effectiveThresholdHours(args) {
    args = args || {};
    var base = overdueThresholdHours(args.expectedHours, args.k, args.minWaitHours);
    var slaHours = (args.slaHours === null || args.slaHours === undefined) ? null : num(args.slaHours, NaN);
    if (slaHours !== null && isFinite(slaHours) && slaHours > 0) {
      return { thresholdHours: Math.max(num(args.minWaitHours, 12), slaHours), source: 'sla', baseThresholdHours: base };
    }
    return { thresholdHours: base, source: 'adaptive', baseThresholdHours: base };
  }

  /**
   * Meeting-aware deferral: if busy intervals overlap now, defer.
   */
  function isInMeetingNow(busyIntervals, nowMs) {
    var now = num(nowMs, Date.now());
    return (busyIntervals || []).some(function (it) {
      return it && num(it.startMs, 0) <= now && num(it.endMs, 0) > now;
    });
  }

  /**
   * Aggregate Summary sheet rows for a given date (yyyy-mm-dd).
   * rows: array of objects with numeric/string fields.
   */
  function aggregateSummaryRows(rows, dateStr) {
    var totals = { runs:0, threadsScanned:0, remindersTriggered:0, repliesDetected:0, snoozedReturned:0, samplesAdded:0, errors:0 };
    function normDate(v) {
      if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime())) return v.toISOString().slice(0,10);
      var s = String(v || '').trim();
      var m = s.match(/^(\d{4}-\d{2}-\d{2})/);
      return m ? m[1] : s;
    }
    var want = normDate(dateStr);
    (rows || []).forEach(function (row) {
      if (!row) return;
      if (normDate(row.date) !== want) return;
      totals.runs += num(row.runs, 0);
      totals.threadsScanned += num(row.threadsScanned, 0);
      totals.remindersTriggered += num(row.remindersTriggered, 0);
      totals.repliesDetected += num(row.repliesDetected, 0);
      totals.snoozedReturned += num(row.snoozedReturned, 0);
      totals.samplesAdded += num(row.samplesAdded, 0);
      totals.errors += num(row.errors, 0);
    });
    return totals;
  }

  return {
    median: median,
    normalizeEmail: normalizeEmail,
    emailDomain: emailDomain,
    isIgnoredSender: isIgnoredSender,
    replyDelays: replyDelays,
    expectedReplyHours: expectedReplyHours,
    overdueThresholdHours: overdueThresholdHours,
    parseWorkHours: parseWorkHours,
    parseWorkDays: parseWorkDays,
    businessHoursBetween: businessHoursBetween,
    isOverdue: isOverdue,
    updateSensitivity: updateSensitivity,
    outcomeForPing: outcomeForPing,
    mergeIntervals: mergeIntervals,
    findFreeGaps: findFreeGaps,
    currentWorkWindow: currentWorkWindow,
    pickSnoozedForGap: pickSnoozedForGap,
    applyDailyCap: applyDailyCap,
    selectOverdueToPing: selectOverdueToPing,
    clampK: clampK,
    parseTimeHM: parseTimeHM,
    fmtIso: fmtIso,
    num: num,
    clamp: clamp,
    triggerPlan: triggerPlan,
    canPingNow: canPingNow,
    normalizeJobMetrics: normalizeJobMetrics,
    parseSlaRules: parseSlaRules,
    matchSlaHours: matchSlaHours,
    effectiveThresholdHours: effectiveThresholdHours,
    isInMeetingNow: isInMeetingNow,
    aggregateSummaryRows: aggregateSummaryRows
  };
})();

// Node/test export
if (typeof module !== 'undefined' && module.exports) {
  module.exports = RRCore;
}
