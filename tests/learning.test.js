const test = require('node:test');
const assert = require('node:assert/strict');

// Isolated in-memory GAS stubs (no real Gmail/Sheets/Calendar).
global.Logger = { log: () => {} };
global.Session = { getScriptTimeZone: () => 'Asia/Kolkata', getActiveUser: () => ({ getEmail: () => 'me@example.com' }) };
global.Utilities = {
  DigestAlgorithm: { SHA_256: 'SHA_256' },
  Charset: { UTF_8: 'UTF_8' },
  computeDigest: (algo, str) => {
    // deterministic fake hash for test isolation (not crypto, but exercises HASH_CONTACTS path)
    let h = 2166136261;
    for (let i = 0; i < str.length; i++) { h ^= str.charCodeAt(i); h = Math.imul(h, 16777619); }
    const hex = (h >>> 0).toString(16).padStart(8, '0');
    // return 32 bytes like SHA-256
    const bytes = [];
    for (let j = 0; j < 32; j++) bytes.push(parseInt(hex[(j % hex.length)], 16));
    return bytes;
  },
  formatDate: (d, tz, fmt) => {
    // simple UTC formatter for yyyy-MM-dd
    const iso = new Date(d).toISOString();
    if (fmt === 'yyyy-MM-dd') return iso.slice(0, 10);
    return iso.replace('T', ' ').slice(0, 19);
  }
};

function makeSheet() {
  const rows = []; // array of arrays, row 0 = headers
  return {
    name: '',
    headers: [],
    rows,
    getLastRow() { return rows.length; },
    getLastColumn() { return (rows[0] || []).length; },
    appendRow(row) { rows.push(row.slice()); },
    getRange(r, c, numR, numC) {
      const slice = [];
      for (let i = r - 1; i < r - 1 + numR; i++) {
        const src = rows[i] || [];
        const out = [];
        for (let j = c - 1; j < c - 1 + numC; j++) out.push(src[j] === undefined ? '' : src[j]);
        slice.push(out);
      }
      return {
        getValues() { return slice.map(r => r.slice()); },
        setValues(vals) {
          for (let i = 0; i < vals.length; i++) {
            const rr = r - 1 + i;
            if (!rows[rr]) rows[rr] = [];
            for (let j = 0; j < vals[i].length; j++) rows[rr][c - 1 + j] = vals[i][j];
          }
        }
      };
    },
    deleteRows(start, howMany) { rows.splice(start - 1, howMany); },
    deleteRow(rowPosition) { rows.splice(rowPosition - 1, 1); },
    setFrozenRows() {}
  };
}

const sheets = {};
const ss = {
  getId: () => 'test-sheet',
  getUrl: () => 'https://example.test/sheet',
  getSheetByName: (name) => sheets[name] || null,
  insertSheet: (name) => { sheets[name] = makeSheet(); sheets[name].name = name; return sheets[name]; },
  getSheets: () => Object.values(sheets),
  deleteSheet: (s) => { delete sheets[s.name]; }
};
global.SpreadsheetApp = {
  create: () => ss,
  openById: () => ss
};
const props = {};
global.PropertiesService = { getScriptProperties: () => ({ getProperty: (k) => props[k] || null, setProperty: (k,v) => { props[k]=v; }, deleteProperty: (k)=>{ delete props[k]; } }) };
global.DriveApp = { getFilesByName: () => ({ hasNext: () => false }) };

// Load actual project code
const core = require('../src/core.js');
global.RRCore = core;
delete require.cache[require.resolve('../src/store.js')];
const RRStore = require('../src/store.js');
global.RRStore = RRStore;

function resetStore() {
  for (const k of Object.keys(sheets)) delete sheets[k];
  for (const k of Object.keys(props)) delete props[k];
  // initialize
  RRStore.getOrCreateSpreadsheet_();
  RRStore.ensureConfigDefaults_();
}

test('median response time calculated correctly for A/B/C', () => {
  const A = [4,5,6,7,8];
  const B = [24,36,48,60,72];
  const C = [96,120,144,168,192];
  assert.equal(core.median(A), 6);
  assert.equal(core.median(B), 48);
  assert.equal(core.median(C), 144);
});

test('contacts A/B/C get different personalized thresholds (max(MIN_WAIT_HOURS, k*median))', () => {
  const cfg = { minSamples: 3, defaultWaitHours: 48, minWaitHours: 12 };
  const k = 1.5;
  const expA = core.expectedReplyHours([4,5,6,7,8], cfg); // median 6, but floor minWait 12
  const expB = core.expectedReplyHours([24,36,48,60,72], cfg); // 48
  const expC = core.expectedReplyHours([96,120,144,168,192], cfg); // 144
  const thA = core.overdueThresholdHours(expA, k, cfg.minWaitHours);
  const thB = core.overdueThresholdHours(expB, k, cfg.minWaitHours);
  const thC = core.overdueThresholdHours(expC, k, cfg.minWaitHours);
  assert.deepEqual({ expA, expB, expC }, { expA: 12, expB: 48, expC: 144 });
  assert.deepEqual({ thA, thB, thC }, { thA: 18, thB: 72, thC: 216 });
  assert.notEqual(thA, thB);
  assert.notEqual(thB, thC);
});

test('threshold follows max(MIN_WAIT_HOURS, k * median)', () => {
  assert.equal(core.overdueThresholdHours(6, 1.5, 12), 12); // 9 < 12
  assert.equal(core.overdueThresholdHours(48, 1.5, 12), 72);
  assert.equal(core.overdueThresholdHours(100, 2, 12), 200);
});

test('fewer than MIN_SAMPLES uses DEFAULT_WAIT_HOURS', () => {
  const cfg = { minSamples: 3, defaultWaitHours: 48, minWaitHours: 12 };
  assert.equal(core.expectedReplyHours([10, 20], cfg), 48);
  assert.equal(core.expectedReplyHours([], cfg), 48);
  assert.equal(core.expectedReplyHours([10, 20, 30], cfg), 20);
});

test('false alarm increases k without exceeding K_MAX; ghost decreases without below K_MIN', () => {
  const cfg = { kMin: 1.2, kMax: 4.0, falseAlarmBump: 0.15, ghostDrop: 0.10 };
  let k = 1.5;
  k = core.updateSensitivity({ ...cfg, k, outcome: 'false_alarm' });
  assert.ok(Math.abs(k - 1.725) < 1e-9);
  // push to max
  let kMax = 3.9;
  kMax = core.updateSensitivity({ ...cfg, k: kMax, outcome: 'false_alarm' });
  assert.equal(kMax, 4.0);
  kMax = core.updateSensitivity({ ...cfg, k: kMax, outcome: 'false_alarm' });
  assert.equal(kMax, 4.0);

  let k2 = 1.5;
  k2 = core.updateSensitivity({ ...cfg, k: k2, outcome: 'ghosted' });
  assert.ok(Math.abs(k2 - 1.35) < 1e-9);
  let kMin = 1.25;
  kMin = core.updateSensitivity({ ...cfg, k: kMin, outcome: 'ghosted' });
  assert.equal(kMin, 1.2);
  kMin = core.updateSensitivity({ ...cfg, k: kMin, outcome: 'ghosted' });
  assert.equal(kMin, 1.2);
});

test('learning does not duplicate historical samples and repeated runs are stable', () => {
  resetStore();
  const cfg = RRStore.getConfig();
  const contactKey = RRStore.contactKeyForEmail('alice@example.com', cfg);
  const sample = { sentMs: 1000, replyMs: 1000 + 6 * 3600000 }; // 6h
  RRStore.recordReplySample(contactKey, 'alice@example.com', 6, cfg, sample);
  RRStore.recordReplySample(contactKey, 'alice@example.com', 6, cfg, sample); // duplicate
  RRStore.recordReplySample(contactKey, 'alice@example.com', 6, cfg, sample); // duplicate
  let c = RRStore.getContact(contactKey);
  assert.equal(c.samples.length, 1);
  assert.equal(c.samples[0], 6);

  // repeated "learning run" with same set
  const samples = [
    { sentMs: 1000, replyMs: 1000 + 4 * 3600000, h: 4 },
    { sentMs: 2000, replyMs: 2000 + 5 * 3600000, h: 5 },
    { sentMs: 3000, replyMs: 3000 + 6 * 3600000, h: 6 },
  ];
  for (const s of samples) RRStore.recordReplySample(contactKey, 'alice@example.com', s.h, cfg, { sentMs: s.sentMs, replyMs: s.replyMs });
  for (const s of samples) RRStore.recordReplySample(contactKey, 'alice@example.com', s.h, cfg, { sentMs: s.sentMs, replyMs: s.replyMs });
  c = RRStore.getContact(contactKey);
  assert.deepEqual(c.samples, [6,4,5,6].slice(0,4)); // first 6h + 4,5,6 unique
  const before = JSON.stringify(c.samples);
  for (const s of samples) RRStore.recordReplySample(contactKey, 'alice@example.com', s.h, cfg, { sentMs: s.sentMs, replyMs: s.replyMs });
  c = RRStore.getContact(contactKey);
  assert.equal(JSON.stringify(c.samples), before);
});

test('invalid or missing timestamps are ignored safely in replyDelays', () => {
  const msgs = [
    { from: 'me@example.com', dateMs: 0, isMe: true },
    { from: 'a@example.com', dateMs: NaN, isMe: false }, // invalid timestamp
    { from: 'b@example.com', dateMs: 2 * 3600000, isMe: false },
  ];
  const out = core.replyDelays(msgs, ['me@example.com'], {});
  // should pick b (2h) not NaN
  assert.equal(out.length, 1);
  assert.equal(out[0].contact, 'b@example.com');
  assert.equal(out[0].hours, 2);

  const bad = core.replyDelays([
    { from: 'me@example.com', dateMs: undefined, isMe: true },
    { from: 'a@example.com', dateMs: 1000, isMe: false }
  ], ['me@example.com'], {});
  // undefined date leads to NaN hours; should be filtered out
  assert.equal(bad.length, 0);
});

test('HASH_CONTACTS behavior is respected', () => {
  resetStore();
  RRStore.setConfigValue('HASH_CONTACTS', 'true');
  RRStore.ensureConfigDefaults_();
  const cfg = RRStore.getConfig();
  assert.equal(cfg.HASH_CONTACTS, true);
  const key = RRStore.contactKeyForEmail('Alice@Example.com', cfg);
  assert.match(key, /^h:/);
  assert.notEqual(key, 'alice@example.com');
  RRStore.recordReplySample(key, 'Alice@Example.com', 5, cfg, { sentMs: 1, replyMs: 2 });
  const c = RRStore.getContact(key);
  assert.equal(c.contactKey, key);
  assert.equal(c.email, ''); // not stored when hashed
  assert.deepEqual(c.samples, [5]);
});

test('recordJobRun accumulates metrics (regression for zero totals summary)', () => {
  resetStore();
  RRStore.recordJobRun('runFollowUps', { scanned: 10, pinged: 2, replied: 1, errors: 0 }, 100, true, 'ok');
  RRStore.recordJobRun('runFollowUps', { scanned: 5, pinged: 1, replied: 0, errors: 0 }, 80, true, 'ok');
  RRStore.recordJobRun('runFreeSlots', { returned: 1, discovered: 2, errors: 0 }, 50, true, 'ok');
  const ss = SpreadsheetApp.openById('test-sheet');
  const sheet = ss.getSheetByName('Summary');
  const headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
  const values = sheet.getRange(2,1,sheet.getLastRow()-1,headers.length).getValues();
  const rows = values.map(r => Object.fromEntries(headers.map((h,i)=>[h,r[i]])));
  const today = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
  const totals = RRCore.aggregateSummaryRows(rows, today);
  assert.equal(totals.runs, 3);
  assert.equal(totals.threadsScanned, 15);
  assert.equal(totals.remindersTriggered, 3);
  assert.equal(totals.repliesDetected, 1);
  assert.equal(totals.snoozedReturned, 1);
  assert.equal(totals.errors, 0);
});

test('recordJobRun does not create duplicate (date,job) rows when sheet stores Date objects', () => {
  resetStore();
  // Simulate Google Sheets coercing date string to Date object
  RRStore.recordJobRun('runFollowUps', { scanned: 1, pinged: 0, replied: 0, errors: 0 }, 10, true, 'first');
  const ss = SpreadsheetApp.openById('test-sheet');
  const sheet = ss.getSheetByName('Summary');
  const headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
  // Coerce the stored date cell to a Date object (like Sheets does)
  const rowVals = sheet.getRange(2,1,1,headers.length).getValues()[0];
  const dateIdx = headers.indexOf('date');
  rowVals[dateIdx] = new Date(String(rowVals[dateIdx]) + 'T00:00:00Z');
  sheet.getRange(2,1,1,headers.length).setValues([rowVals]);

  // Second run should update same row, not append duplicate
  RRStore.recordJobRun('runFollowUps', { scanned: 2, pinged: 1, replied: 0, errors: 0 }, 20, true, 'second');
  const values = sheet.getRange(2,1,sheet.getLastRow()-1,headers.length).getValues();
  const rows = values.map(r => Object.fromEntries(headers.map((h,i)=>[h,r[i]])));
  const followUpsRows = rows.filter(r => String(r.job) === 'runFollowUps');
  assert.equal(followUpsRows.length, 1);
  assert.equal(Number(followUpsRows[0].runs), 2);
  assert.equal(Number(followUpsRows[0].threadsScanned), 3);
  assert.equal(Number(followUpsRows[0].remindersTriggered), 1);
});

test('recordJobRun merges existing duplicate (date,job) rows preserving metrics', () => {
  resetStore();
  const ss = SpreadsheetApp.openById('test-sheet');
  const sheet = ss.getSheetByName('Summary');
  // Manually create duplicate historical rows
  sheet.appendRow(['2026-12-06','runFollowUps','2026-12-06T01:00:00Z',1,10,1,0,0,0,0,100,'a']);
  sheet.appendRow(['2026-12-06','runFollowUps','2026-12-06T02:00:00Z',1,5,2,1,0,0,0,200,'b']);
  // Force today's date to match by stubbing formatDate? Easier: call with same date by setting cfg timezone and using a fixed "today".
  // Instead, use the actual function: it will use today's date. So create duplicates for today.
  const today = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
  // reset and recreate
  resetStore();
  const sheet2 = SpreadsheetApp.openById('test-sheet').getSheetByName('Summary');
  sheet2.appendRow([today,'runFollowUps','2026-12-06T01:00:00Z',1,10,1,0,0,0,0,100,'a']);
  sheet2.appendRow([today,'runFollowUps','2026-12-06T02:00:00Z',1,5,2,1,0,0,0,200,'b']);
  RRStore.recordJobRun('runFollowUps', { scanned: 2, pinged: 1, replied: 0, errors: 0 }, 50, true, 'c');
  const headers = sheet2.getRange(1,1,1,sheet2.getLastColumn()).getValues()[0];
  const values = sheet2.getRange(2,1,sheet2.getLastRow()-1,headers.length).getValues();
  const rows = values.map(r => Object.fromEntries(headers.map((h,i)=>[h,r[i]]))).filter(r=>String(r.job)==='runFollowUps');
  assert.equal(rows.length, 1);
  assert.equal(Number(rows[0].runs), 3); // 1+1+1
  assert.equal(Number(rows[0].threadsScanned), 17); // 10+5+2
  assert.equal(Number(rows[0].remindersTriggered), 4); // 1+2+1
  assert.equal(Number(rows[0].repliesDetected), 1); // 0+1+0
  assert.equal(Number(rows[0].durationMs), 350);
});

test('SLA rules do not override safety constraints (cooldown/cap checked by core decisions)', () => {
  // SLA can lower/raise threshold but cooldown and daily cap are independent guards in main.
  const rules = core.parseSlaRules('*@vip.com=1');
  const sla = core.matchSlaHours('boss@vip.com', rules);
  assert.equal(sla, 1);
  const eff = core.effectiveThresholdHours({ expectedHours: 48, k: 1.5, minWaitHours: 12, slaHours: sla });
  assert.equal(eff.source, 'sla');
  assert.equal(eff.thresholdHours, 12); // floored by MIN_WAIT_HOURS
  // cooldown still blocks
  assert.equal(core.canPingNow({ lastPingMs: Date.now() - 1000, nowMs: Date.now(), cooldownHours: 24 }).ok, false);
  // daily cap still blocks
  const cap = core.applyDailyCap([{id:1},{id:2}], 1, 1);
  assert.deepEqual(cap.toSend, []);
});

