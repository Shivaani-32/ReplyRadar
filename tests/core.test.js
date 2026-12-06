const test = require('node:test');
const assert = require('node:assert/strict');
const core = require('../src/core.js');

test('median: empty and odd/even', () => {
  assert.equal(core.median([]), null);
  assert.equal(core.median([5]), 5);
  assert.equal(core.median([1, 2, 3]), 2);
  assert.equal(core.median([3, 1, 2]), 2);
  assert.equal(core.median([1, 2, 3, 4]), 2.5);
  assert.equal(core.median([10, 1]), 5.5);
});

test('normalizeEmail extracts and lowercases', () => {
  assert.equal(core.normalizeEmail('Alice <Alice@Example.COM>'), 'alice@example.com');
  assert.equal(core.normalizeEmail('  BOB@EXAMPLE.com  '), 'bob@example.com');
  assert.equal(core.normalizeEmail(''), '');
});

test('isIgnoredSender matches no-reply/newsletter patterns', () => {
  const re = 'no-?reply|noreply|newsletter';
  assert.equal(core.isIgnoredSender('noreply@example.com', re), true);
  assert.equal(core.isIgnoredSender('no-reply@foo.com', re), true);
  assert.equal(core.isIgnoredSender('newsletter@bar.com', re), true);
  assert.equal(core.isIgnoredSender('alice@example.com', re), false);
  assert.equal(core.isIgnoredSender('', re), true);
});

test('replyDelays: finds next non-me reply per sent message', () => {
  const msgs = [
    { from: 'me@example.com', dateMs: 0, isMe: true },
    { from: 'alice@example.com', dateMs: 2 * 3600000, isMe: false }, // 2h
    { from: 'me@example.com', dateMs: 10 * 3600000, isMe: true },
    { from: 'me@example.com', dateMs: 11 * 3600000, isMe: true }, // double send, previous should be ignored
    { from: 'alice@example.com', dateMs: 35 * 3600000, isMe: false }, // 24h after 11h
  ];
  const samples = core.replyDelays(msgs, ['me@example.com'], { ignoreRegexStr: 'noreply' });
  assert.equal(samples.length, 2);
  assert.equal(samples[0].contact, 'alice@example.com');
  assert.equal(samples[0].hours, 2);
  assert.equal(samples[1].hours, 24);
});

test('replyDelays: ignores no-reply and ignores me-to-me', () => {
  const msgs = [
    { from: 'me@example.com', dateMs: 0, isMe: true },
    { from: 'noreply@service.com', dateMs: 1 * 3600000, isMe: false },
    { from: 'bob@example.com', dateMs: 5 * 3600000, isMe: false },
  ];
  const samples = core.replyDelays(msgs, ['me@example.com'], { ignoreRegexStr: 'no-?reply|noreply' });
  assert.equal(samples.length, 1);
  assert.equal(samples[0].contact, 'bob@example.com');
  assert.equal(samples[0].hours, 5);
});

test('expectedReplyHours uses median when enough samples, else default', () => {
  const cfg = { minSamples: 3, defaultWaitHours: 48, minWaitHours: 12 };
  assert.equal(core.expectedReplyHours([10, 20, 30], cfg), 20);
  assert.equal(core.expectedReplyHours([1, 2, 100], cfg), 12); // median 2 but minWait clamps to 12
  assert.equal(core.expectedReplyHours([10, 20], cfg), 48); // not enough samples
  assert.equal(core.expectedReplyHours([], cfg), 48);
});

test('overdueThresholdHours: max(minWait, k*expected)', () => {
  assert.equal(core.overdueThresholdHours(20, 1.5, 12), 30);
  assert.equal(core.overdueThresholdHours(5, 1.5, 12), 12); // clamp up
  assert.ok(Math.abs(core.overdueThresholdHours(48, 1.2, 12) - 57.6) < 1e-9);
});

test('updateSensitivity adjusts and clamps', () => {
  const base = { kMin: 1.2, kMax: 4.0, falseAlarmBump: 0.15, ghostDrop: 0.10 };
  assert.equal(core.updateSensitivity({ ...base, k: 1.5, outcome: 'false_alarm' }), 1.725);
  assert.equal(core.updateSensitivity({ ...base, k: 2.0, outcome: 'ghosted' }), 1.8);
  assert.equal(core.updateSensitivity({ ...base, k: 1.2, outcome: 'ghosted' }), 1.2); // clamp at min
  assert.equal(core.updateSensitivity({ ...base, k: 3.8, outcome: 'false_alarm' }), 4.0); // clamp at max
  assert.equal(core.updateSensitivity({ ...base, k: 1.5, outcome: 'replied' }), 1.5); // no change
});

test('isOverdue: boundary decisions (wall clock)', () => {
  const base = {
    lastSentMs: 0,
    expectedHours: 10,
    k: 1.5, // threshold 15
    minWaitHours: 12, // threshold becomes max(12,15)=15
    businessHoursOnly: false,
  };
  const atBoundary = core.isOverdue({ ...base, nowMs: 15 * 3600000 });
  assert.equal(atBoundary.overdue, true);
  assert.equal(atBoundary.thresholdHours, 15);
  assert.equal(atBoundary.elapsedHours, 15);

  const justBefore = core.isOverdue({ ...base, nowMs: 15 * 3600000 - 1 });
  assert.equal(justBefore.overdue, false);

  const justAfter = core.isOverdue({ ...base, nowMs: 15 * 3600000 + 1 });
  assert.equal(justAfter.overdue, true);
});

test('isOverdue: minWaitHours dominates small expected', () => {
  const r = core.isOverdue({
    lastSentMs: 0,
    nowMs: 12 * 3600000,
    expectedHours: 2,
    k: 1.5, // 3 hours, but min is 12
    minWaitHours: 12,
  });
  assert.equal(r.thresholdHours, 12);
  assert.equal(r.overdue, true);
});

test('businessHoursBetween counts only work hours on work days', () => {
  const wh = { startMin: 9 * 60, endMin: 18 * 60 }; // 9h day
  const wd = { 1: true, 2: true, 3: true, 4: true, 5: true }; // Mon-Fri
  // Monday 2026-06-01 is a Monday. Use UTC offset 0 for simplicity.
  const mon9 = Date.UTC(2026, 5, 1, 9, 0, 0);  // Mon 09:00 UTC
  const mon17 = Date.UTC(2026, 5, 1, 17, 0, 0); // Mon 17:00 UTC
  assert.equal(core.businessHoursBetween(mon9, mon17, wh, wd, 0), 8);

  // Spans overnight: Mon 17:00 to Tue 10:00 => 1h (Mon 17-18) + 1h (Tue 9-10) = 2h
  const tue10 = Date.UTC(2026, 5, 2, 10, 0, 0);
  assert.equal(core.businessHoursBetween(mon17, tue10, wh, wd, 0), 2);

  // Spans weekend: Fri 17:00 to Mon 10:00 => 1h (Fri) + 0 (Sat/Sun) + 1h (Mon) = 2h
  const fri17 = Date.UTC(2026, 5, 5, 17, 0, 0); // 2026-06-05 is Fri
  const mon10 = Date.UTC(2026, 5, 8, 10, 0, 0); // 2026-06-08 is Mon
  assert.equal(core.businessHoursBetween(fri17, mon10, wh, wd, 0), 2);

  // Entirely outside work hours: Mon 18:00 to Tue 09:00 => 0
  const mon18 = Date.UTC(2026, 5, 1, 18, 0, 0);
  const tue9 = Date.UTC(2026, 5, 2, 9, 0, 0);
  assert.equal(core.businessHoursBetween(mon18, tue9, wh, wd, 0), 0);
});

test('isOverdue: business hours only mode', () => {
  const wh = { startMin: 9 * 60, endMin: 18 * 60 };
  const wd = { 1: true, 2: true, 3: true, 4: true, 5: true };
  // Sent Fri 17:00, now Mon 10:00 => 2 business hours elapsed
  const fri17 = Date.UTC(2026, 5, 5, 17, 0, 0);
  const mon10 = Date.UTC(2026, 5, 8, 10, 0, 0);
  const r = core.isOverdue({
    lastSentMs: fri17,
    nowMs: mon10,
    expectedHours: 2,
    k: 1.5, // threshold 3
    minWaitHours: 1,
    businessHoursOnly: true,
    workHours: wh,
    workDays: wd,
    tzOffsetMinutes: 0,
  });
  assert.equal(r.elapsedHours, 2);
  assert.equal(r.thresholdHours, 3);
  assert.equal(r.overdue, false);

  const r2 = core.isOverdue({ ...r, nowMs: Date.UTC(2026, 5, 8, 11, 0, 0), lastSentMs: fri17,
    expectedHours: 2, k: 1.5, minWaitHours: 1, businessHoursOnly: true, workHours: wh, workDays: wd, tzOffsetMinutes: 0 });
  assert.equal(r2.elapsedHours, 3);
  assert.equal(r2.overdue, true);
});

test('applyDailyCap preserves order and defers overflow', () => {
  const items = [{ id: 'a' }, { id: 'b' }, { id: 'c' }, { id: 'd' }];
  const r = core.applyDailyCap(items, 5, 3); // 2 remaining
  assert.deepEqual(r.toSend.map(x => x.id), ['a', 'b']);
  assert.deepEqual(r.deferred.map(x => x.id), ['c', 'd']);
  assert.equal(r.remainingCap, 2);

  const r2 = core.applyDailyCap(items, 3, 3); // none remaining
  assert.deepEqual(r2.toSend, []);
  assert.deepEqual(r2.deferred.map(x => x.id), ['a', 'b', 'c', 'd']);
});

test('selectOverdueToPing: oldest-first and respects daily cap', () => {
  const now = Date.UTC(2026, 5, 1, 12, 0, 0);
  const waiting = [
    { threadId: 't1', lastSentMs: now - 20 * 3600000, expectedHours: 10, k: 1.5 }, // overdue (20 >= 15)
    { threadId: 't2', lastSentMs: now - 16 * 3600000, expectedHours: 10, k: 1.5 }, // overdue (16 >= 15)
    { threadId: 't3', lastSentMs: now - 10 * 3600000, expectedHours: 10, k: 1.5 }, // not overdue
    { threadId: 't4', lastSentMs: now - 30 * 3600000, expectedHours: 10, k: 1.5 }, // overdue, oldest
  ];
  const res = core.selectOverdueToPing(waiting, { minWaitHours: 12, maxRemindersPerDay: 2, alreadySentToday: 0 }, now);
  assert.deepEqual(res.toPing.map(x => x.threadId), ['t4', 't1']); // oldest first, capped to 2
  assert.deepEqual(res.deferred.map(x => x.threadId), ['t2']);
  assert.equal(res.skipped.length, 1);
  assert.equal(res.skipped[0].threadId, 't3');
});

test('findFreeGaps: overlapping and back-to-back events', () => {
  const start = Date.UTC(2026, 5, 1, 9, 0, 0);
  const end = Date.UTC(2026, 5, 1, 12, 0, 0);
  const busy = [
    { startMs: Date.UTC(2026, 5, 1, 9, 0, 0), endMs: Date.UTC(2026, 5, 1, 9, 30, 0) },
    { startMs: Date.UTC(2026, 5, 1, 9, 15, 0), endMs: Date.UTC(2026, 5, 1, 10, 0, 0) }, // overlaps
    { startMs: Date.UTC(2026, 5, 1, 10, 0, 0), endMs: Date.UTC(2026, 5, 1, 10, 30, 0) }, // back-to-back
    { startMs: Date.UTC(2026, 5, 1, 11, 0, 0), endMs: Date.UTC(2026, 5, 1, 11, 30, 0) },
  ];
  const gaps = core.findFreeGaps(busy, start, end, 15, start);
  // Free: 10:30-11:00 (30m), 11:30-12:00 (30m)
  assert.equal(gaps.length, 2);
  assert.equal(gaps[0].minutes, 30);
  assert.equal(gaps[0].startMs, Date.UTC(2026, 5, 1, 10, 30, 0));
  assert.equal(gaps[1].minutes, 30);
  assert.equal(gaps[1].startMs, Date.UTC(2026, 5, 1, 11, 30, 0));
});

test('findFreeGaps: respects now and minMinutes', () => {
  const start = Date.UTC(2026, 5, 1, 9, 0, 0);
  const end = Date.UTC(2026, 5, 1, 10, 0, 0);
  const busy = [];
  const gaps = core.findFreeGaps(busy, start, end, 30, Date.UTC(2026, 5, 1, 9, 45, 0));
  // Only 15 min left after now => filtered by minMinutes 30
  assert.equal(gaps.length, 0);

  const gaps2 = core.findFreeGaps(busy, start, end, 15, Date.UTC(2026, 5, 1, 9, 30, 0));
  assert.equal(gaps2.length, 1);
  assert.equal(gaps2[0].minutes, 30);
});

test('currentWorkWindow returns null outside work hours or on weekend', () => {
  const wh = { startMin: 9 * 60, endMin: 18 * 60 };
  const wd = { 1: true, 2: true, 3: true, 4: true, 5: true };
  // Saturday
  const sat = Date.UTC(2026, 5, 6, 12, 0, 0); // 2026-06-06 is Sat
  assert.equal(core.currentWorkWindow({ nowMs: sat, workHours: wh, workDays: wd, tzOffsetMinutes: 0 }), null);
  // Before work hours
  const monEarly = Date.UTC(2026, 5, 1, 7, 0, 0);
  const w = core.currentWorkWindow({ nowMs: monEarly, workHours: wh, workDays: wd, tzOffsetMinutes: 0 });
  assert.equal(w.startMs, Date.UTC(2026, 5, 1, 9, 0, 0));
  assert.equal(w.endMs, Date.UTC(2026, 5, 1, 18, 0, 0));
  // After work hours
  const monLate = Date.UTC(2026, 5, 1, 19, 0, 0);
  assert.equal(core.currentWorkWindow({ nowMs: monLate, workHours: wh, workDays: wd, tzOffsetMinutes: 0 }), null);
});

test('pickSnoozedForGap picks oldest-first fitting items up to cap', () => {
  const snoozed = [
    { threadId: 'a', requiredMinutes: 30, snoozedAtMs: 100 },
    { threadId: 'b', requiredMinutes: 15, snoozedAtMs: 50 },
    { threadId: 'c', requiredMinutes: 60, snoozedAtMs: 10 },
    { threadId: 'd', requiredMinutes: 15, snoozedAtMs: 200 },
  ];
  const r = core.pickSnoozedForGap(snoozed, 30, 2);
  assert.deepEqual(r.toReturn.map(x => x.threadId), ['b', 'a']); // oldest fitting first, cap 2
  assert.deepEqual(r.remaining.map(x => x.threadId), ['c', 'd']);
});

test('outcomeForPing classifies false alarm / ghosted / pending', () => {
  const cfg = { falseAlarmHours: 24, ghostDays: 7 };
  const ping = Date.UTC(2026, 5, 1, 12, 0, 0);
  assert.equal(core.outcomeForPing(ping, ping + 2 * 3600000, ping + 3 * 3600000, cfg), 'false_alarm');
  assert.equal(core.outcomeForPing(ping, ping + 48 * 3600000, ping + 72 * 3600000, cfg), 'replied_late');
  assert.equal(core.outcomeForPing(ping, null, ping + 8 * 24 * 3600000, cfg), 'ghosted');
  assert.equal(core.outcomeForPing(ping, null, ping + 2 * 24 * 3600000, cfg), 'pending');
  assert.equal(core.outcomeForPing(null, null, ping, cfg), 'no_ping');
});

test('parseWorkHours and parseWorkDays', () => {
  assert.deepEqual(core.parseWorkHours('09:00-18:00'), { startMin: 540, endMin: 1080 });
  assert.deepEqual(core.parseWorkHours('9:30-17:00'), { startMin: 570, endMin: 1020 });
  assert.equal(core.parseWorkHours('bad'), null);
  const days = core.parseWorkDays('Mon-Fri');
  assert.equal(days[1], true);
  assert.equal(days[5], true);
  assert.equal(days[0], undefined);
  assert.equal(days[6], undefined);
  const days2 = core.parseWorkDays('Mon,Wed,Fri');
  assert.deepEqual(Object.keys(days2).sort(), ['1', '3', '5']);
});

test('triggerPlan defines required automated schedules', () => {
  const plan = core.triggerPlan();
  const by = Object.fromEntries(plan.map(p => [p.handler, p.schedule]));
  assert.deepEqual(by.runFollowUps, { type: 'hours', every: 1 });
  assert.deepEqual(by.runFreeSlots, { type: 'minutes', every: 15 });
  assert.deepEqual(by.learnFromHistory, { type: 'days', every: 1, atHour: 3 });
  assert.deepEqual(by.backtest, { type: 'weeks', every: 1, onWeekDay: 'SUNDAY', atHour: 4 });
});

test('canPingNow enforces reminder cooldown (prevents duplicates)', () => {
  const now = Date.UTC(2026, 5, 1, 12, 0, 0);
  assert.equal(core.canPingNow({ lastPingMs: 0, nowMs: now, cooldownHours: 24 }).ok, true);
  assert.equal(core.canPingNow({ lastPingMs: now - 23 * 3600000, nowMs: now, cooldownHours: 24 }).ok, false);
  assert.equal(core.canPingNow({ lastPingMs: now - 24 * 3600000, nowMs: now, cooldownHours: 24 }).ok, true);
  assert.equal(core.canPingNow({ lastPingMs: now - 48 * 3600000, nowMs: now, cooldownHours: 24 }).ok, true);
});

test('normalizeJobMetrics fills defaults and maps pinged/replied', () => {
  const m = core.normalizeJobMetrics({ scanned: 10, pinged: 2, replied: 1, errors: 0 });
  assert.equal(m.scanned, 10);
  assert.equal(m.reminders, 2);
  assert.equal(m.replies, 1);
  assert.equal(m.errors, 0);
  assert.equal(m.samplesAdded, 0);
});

test('parseSlaRules and matchSlaHours support contact and domain overrides', () => {
  const rules = core.parseSlaRules('alice@example.com=4, *@client.com=8, vip.co=12');
  assert.equal(core.matchSlaHours('alice@example.com', rules), 4); // exact wins
  assert.equal(core.matchSlaHours('bob@client.com', rules), 8);
  assert.equal(core.matchSlaHours('ceo@vip.co', rules), 12);
  assert.equal(core.matchSlaHours('nobody@other.com', rules), null);
});

test('effectiveThresholdHours uses SLA override when present', () => {
  const adaptive = core.effectiveThresholdHours({ expectedHours: 10, k: 1.5, minWaitHours: 12, slaHours: null });
  assert.deepEqual({ thresholdHours: adaptive.thresholdHours, source: adaptive.source }, { thresholdHours: 15, source: 'adaptive' });
  const sla = core.effectiveThresholdHours({ expectedHours: 10, k: 1.5, minWaitHours: 12, slaHours: 4 });
  assert.deepEqual({ thresholdHours: sla.thresholdHours, source: sla.source }, { thresholdHours: 12, source: 'sla' }); // floored by minWaitHours
  const sla2 = core.effectiveThresholdHours({ expectedHours: 10, k: 1.5, minWaitHours: 12, slaHours: 24 });
  assert.equal(sla2.thresholdHours, 24);
});

test('isInMeetingNow detects overlap with current time', () => {
  const now = Date.UTC(2026, 5, 1, 12, 0, 0);
  const busy = [{ startMs: now - 60000, endMs: now + 60000 }];
  assert.equal(core.isInMeetingNow(busy, now), true);
  assert.equal(core.isInMeetingNow(busy, now + 2 * 60000), false);
  assert.equal(core.isInMeetingNow([], now), false);
});

test('aggregateSummaryRows sums real job rows for the day (regression: no zeroed summary)', () => {
  const rows = [
    { date: '2026-12-06', job: 'runFollowUps', runs: 1, threadsScanned: 10, remindersTriggered: 2, repliesDetected: 1, snoozedReturned: 0, samplesAdded: 0, errors: 0 },
    { date: '2026-12-06', job: 'runFreeSlots', runs: 2, threadsScanned: 0, remindersTriggered: 0, repliesDetected: 0, snoozedReturned: 1, samplesAdded: 0, errors: 0 },
    { date: '2026-12-05', job: 'runFollowUps', runs: 9, threadsScanned: 99, remindersTriggered: 9, repliesDetected: 9, snoozedReturned: 9, samplesAdded: 9, errors: 9 },
  ];
  assert.deepEqual(core.aggregateSummaryRows(rows, '2026-12-06'), {
    runs: 3, threadsScanned: 10, remindersTriggered: 2, repliesDetected: 1, snoozedReturned: 1, samplesAdded: 0, errors: 0
  });
  assert.deepEqual(core.aggregateSummaryRows(rows, '2099-01-01'), {
    runs: 0, threadsScanned: 0, remindersTriggered: 0, repliesDetected: 0, snoozedReturned: 0, samplesAdded: 0, errors: 0
  });
});

