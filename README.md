# ReplyRadar (Google Apps Script)

ReplyRadar is a Google Apps Script project that automates email follow-up inside **one** Gmail account. No AI/LLM, no external servers — rules and statistics only.

It has two modules that share one config and one data store (a Google Sheet named **"ReplyRadar Data"**):

## Module 1 — Adaptive follow-up ("Close the Loop")
- Tracks threads you **sent** that are waiting on a reply.
- Learns each contact's typical reply time from your own sent-mail history (median of observed reply delays).
- When a contact has been silent longer than **their own norm**, ReplyRadar resurfaces the thread in your inbox (adds label, moves to inbox, marks unread).
- Stops tracking as soon as they reply.
- Learns from outcomes:
  - **False alarm**: they replied within `FALSE_ALARM_HOURS` (default 24h) after a nudge → raise that contact's sensitivity `k` by 15% (slower to nudge next time).
  - **Ghosted**: no reply within `GHOST_DAYS` (default 7d) after a nudge → lower `k` by 10% (nudge sooner next time).
- `k` is clamped to `[K_MIN, K_MAX]` (default `[1.2, 4.0]`).

## Module 2 — Free-slot snooze
- Apply a label like `RR/free-30` (or `RR/free-15`, `RR/free-60`) to a thread. The thread is archived and recorded.
- When your default calendar shows a free gap of at least that length during your working hours, the thread returns to your inbox (marked unread), the `RR/free-*` label is removed, and `RR/returned` is added.
- Respects a daily cap and a per-slot cap so you are not flooded.

## Safety / what it can and cannot do
- **DRY_RUN defaults to `true`.** In dry-run, `runFollowUps()` and `runFreeSlots()` log what *would* happen to the **RR Log** sheet and **do not** change Gmail (no labels, no inbox moves, no mark-unread, no archive) and do not mutate tracking state.
- The script **never sends, deletes, or trashes email**. It only adds/removes labels, archives, and moves threads to inbox / marks unread.
- No data leaves your Google account. Storage is a Google Sheet in your Drive.
- Optional `HASH_CONTACTS=true` stores SHA-256 hashes of contact emails instead of raw addresses.
- Minimal OAuth scopes (declared in `appsscript.json`):
  - `https://www.googleapis.com/auth/gmail.modify` (labels, archive, inbox, read metadata/messages)
  - `https://www.googleapis.com/auth/calendar.readonly` (read busy intervals)
  - `https://www.googleapis.com/auth/spreadsheets` (data store)
  - `https://www.googleapis.com/auth/script.scriptapp` (create/remove triggers)

## Project structure
```
appsscript.json
.clasp.json.example
.claspignore
src/
  core.js      # Pure logic (no Apps Script calls) — used by Node tests
  store.js     # Google Sheet storage (Config/Contacts/Waiting/Snoozed/Checkpoint/Log/Summary)
  gmail.js     # Gmail read/label/move helpers
  calendar.js  # Calendar busy intervals
  main.js      # Entry points: setup/teardown/learnFromHistory/runFollowUps/runFreeSlots/backtest
tests/
  core.test.js     # core unit tests
  learning.test.js # isolated learning/summary regression tests (mocked GAS services)
```

## Architecture
```text
Gmail (sent threads/labels) ──┐
                              ├─> Apps Script (ReplyRadar) ──> Gmail labels/inbox/archive (only when DRY_RUN=false)
Calendar (busy/free) ─────────┘            │
                                           ├─> Google Sheet "ReplyRadar Data" (config/state/log/summary)
                                           └─> Time-driven triggers (hourly/15min/daily/weekly)

core.js  = pure rules/math (testable in Node)
store.js = Sheet persistence + metrics
gmail.js = Gmail read/actions
calendar.js = Calendar busy windows
main.js  = orchestration, locks, checkpoints, triggers
```

## Setup (run these yourself)
Prereqs: Node.js (for tests), `clasp` installed (`npm i -g @google/clasp`).

1. **Run unit tests locally (safe, no Gmail access):**
   ```bash
   cd ReplyRadar
   node --test
   ```
   Expected: all tests pass.

2. **Login to clasp (opens browser):**
   ```bash
   clasp login
   ```

3. **Create an Apps Script project bound to this folder:**
   ```bash
   cp .clasp.json.example .clasp.json
   clasp create --type standalone --title "ReplyRadar" --rootDir .
   ```
   This writes the real `scriptId` into `.clasp.json`.

4. **Push code:**
   ```bash
   clasp push --force
   ```

5. **Open the script in the Apps Script editor:**
   ```bash
   clasp open
   ```

6. **Run `setup()` once** from the editor (select `setup` function, click Run). Approve permissions.
   - Creates the "ReplyRadar Data" spreadsheet (tabs: Config, Contacts, Waiting, Snoozed, Checkpoint, Log, Summary).
   - Creates labels: `RR/waiting`, `RR/overdue`, `RR/ghosted`, `RR/returned`, `RR/free-15`, `RR/free-30`, `RR/free-60`.
   - Creates/refreshes managed time-driven triggers automatically (idempotent; rerun `setup()` safely to repair schedules/duplicates):
     - `runFollowUps` — every 1 hour
     - `runFreeSlots` — every 1 hour (Workspace Add-on trigger minimum) (work-day/work-hour window checks apply inside the job)
     - `learnFromHistory` — daily at 03:00 (script timezone)
     - `backtest` — weekly Sunday at 04:00 (script timezone)
   - Logs the spreadsheet URL.

7. **Run `learnFromHistory()`** (optional but recommended) to seed contact reply-time stats from the last 90 days.
   - Reads sent mail in batches and writes samples to the Contacts sheet.
   - Checkpointed; if it stops early (time limit), run again or wait for the next trigger.

8. **Run `backtest()`** to see the fixed-vs-adaptive comparison for your last 90 days.
   - Output is written to the Log sheet and to `Logger.log` (View > Executions / Logs).
   - No Gmail changes.

9. **Dry-run check:** run `runFollowUps()` and `runFreeSlots()` with `DRY_RUN=true` (default).
   - Confirm the Log sheet shows `would_*` actions and no Gmail labels/moves were changed.

10. **Go live (only when ready):** set `DRY_RUN` to `false` in the Config sheet.

## Config (Config sheet)
| Key | Default | Meaning |
|---|---:|---|
| `DRY_RUN` | `true` | Log only; no Gmail changes by follow-up/free-slot runs |
| `LOOKBACK_DAYS` | `90` | Sent-mail history window for learning/backtest |
| `DEFAULT_WAIT_HOURS` | `48` | Fallback expected reply time when few samples |
| `MIN_WAIT_HOURS` | `12` | Floor for overdue threshold |
| `MIN_SAMPLES` | `3` | Samples needed before using contact median |
| `K_START` | `1.5` | Initial sensitivity multiplier |
| `K_MIN` / `K_MAX` | `1.2` / `4.0` | Sensitivity clamp bounds |
| `FALSE_ALARM_HOURS` | `24` | Reply within this after ping = false alarm |
| `GHOST_DAYS` | `7` | No reply this long after ping = ghosted |
| `MAX_REMINDERS_PER_DAY` | `5` | Max surfaced threads/day (shared) |
| `MAX_PER_SLOT` | `3` | Max snoozed threads returned per free-slot run |
| `WORK_HOURS` | `09:00-18:00` | Working hours (local script timezone) |
| `WORK_DAYS` | `Mon-Fri` | Working days |
| `TIMEZONE` | *(script tz)* | Reference; script uses Apps Script timezone |
| `BUSINESS_HOURS_ONLY` | `false` | Count only working hours toward overdue elapsed time |
| `HASH_CONTACTS` | `false` | Store SHA-256 of contact emails instead of addresses |
| `IGNORE_SENDERS_REGEX` | `no-?reply\|noreply\|newsletter\|...` | Skip matching senders |
| `BATCH_SIZE_THREADS` | `25` | Threads per batch |
| `MAX_RUNTIME_MS` | `270000` | Stop before ~5 min |
| `FREE_SLOT_LOOKAHEAD_MIN` | `120` | (reserved) calendar lookahead |
| `REMINDER_COOLDOWN_HOURS` | `24` | Min hours between nudges for the same thread (prevents duplicate reminders) |
| `SLA_RULES` | *(empty)* | Optional SLA overrides: `alice@example.com=4, *@client.com=8` (hours). Exact email wins over domain |
| `MEETING_AWARE_DEFERRAL` | `true` | Defer nudges while you are currently in a meeting (calendar-aware) |

## Automation & monitoring

- **Fully automated:** after `setup()`, triggers run the jobs on schedule (no manual execution needed).
- **Idempotent triggers:** `setup()` removes managed RR triggers and recreates the desired plan, preventing duplicates and updating obsolete schedules.
- **Overlap protection:** each job uses a Script lock; overlapping runs are skipped safely.
- **Reliability:** reminders respect daily cap + per-thread cooldown; replied threads are cleared from waiting tracking; snoozed threads are returned once (status tracked).
- **Recovery:** batched jobs persist checkpoints and continue on the next scheduled run.
- **Monitoring (Sheet):** `Log` tab records events/errors; `Summary` tab records per-job daily metrics (runs, scanned, reminders, replies detected, returned, samples added, errors, duration, last success). `backtest()` stores last result in checkpoint and writes a weekly digest (Sheet/log only, no email).

## How the algorithms work

### Module 1
1. **Learn:** scan `in:sent newer_than:LOOKBACK_DAYSd`. For each message you sent, find the next message from a non-me, non-ignored sender; elapsed hours = one sample. Keep last 20 samples per contact (deduped by sent/reply timestamps).
2. **Track:** a thread is "waiting" when the last non-draft message is from you and there's a valid recipient. Labeled `RR/waiting`.
3. **Expected reply:** if contact has >= `MIN_SAMPLES`, `expected = median(samples)` (clamped >= `MIN_WAIT_HOURS`). Else `DEFAULT_WAIT_HOURS`. Threshold = `max(MIN_WAIT_HOURS, k_contact * expected)`.
4. **Overdue:** when elapsed waiting time >= threshold, add `RR/overdue`, move to inbox, mark unread. At most `MAX_REMINDERS_PER_DAY` per day (oldest-waiting first); overflow deferred.
5. **Reply arrives:** remove `RR/waiting`/`RR/overdue`, record delay sample, evaluate outcome vs last ping.
6. **Learning loop:** false alarm (reply within 24h after ping) => `k *= 1.15`. Ghosted (no reply 7d after ping) => `k *= 0.90`. `k` clamped to `[K_MIN,K_MAX]`.

### Module 2
1. Label a thread `RR/free-15|30|60` => recorded in Snoozed tab and archived.
2. `runFreeSlots()` runs hourly. During `WORK_HOURS` on `WORK_DAYS`, it reads default-calendar busy intervals (ignores declined and transparent/free events).
3. If there is a free gap starting now >= required minutes, it returns up to `MAX_PER_SLOT` fitting threads (oldest first), unread, labeled `RR/returned`. Respects shared daily cap.

### Backtest definitions (explicit)
`backtest()` scans the last `LOOKBACK_DAYS` of sent mail and compares:
- **Fixed rule:** ping after 72 hours.
- **Adaptive rule:** ping after `max(MIN_WAIT_HOURS, K_START * median(contact samples))`.

For each case (a sent message that got a reply = *resolved*, or a last-sent message with no reply = *unresolved*):
- **Reminder:** the rule would have pinged (elapsed > threshold).
- **False alarm:** resolved case where the reply arrived within 24h after the would-be ping.
- **Caught stall:** no reply observed within 7 days after the would-be ping (or unresolved and still silent 7d after ping).

Notes: adaptive median is computed from the same lookback window (in-sample approximation, documented). The backtest reads mail and writes a summary to the Log sheet; it does not change Gmail.

## Uninstall / teardown
1. Run `teardown()` from the Apps Script editor. This removes ReplyRadar triggers.
2. (Optional) Remove labels manually in Gmail, or enable the Advanced Gmail service and call `RR.teardown({removeLabels:true})` from script.
3. Delete the "ReplyRadar Data" spreadsheet from Drive if you want.
4. Remove the Apps Script project (clasp / script.google.com).

## Privacy & security
- Runs entirely inside your Google account (Apps Script + Google Sheet). No external server, no AI, no tracking pixels.
- No email sending, deleting, or trashing. Gmail mutations are limited to labels/archive/move-to-inbox/mark-unread.
- `DRY_RUN=true` by default logs intended actions without Gmail mutations.
- `HASH_CONTACTS=true` stores hashed contact keys instead of raw emails.
- Do not commit `.clasp.json`, tokens, spreadsheet IDs, or personal mailbox data.

## Validation status (honest)
- **Automated (verified in this repo):** Node unit/integration-style tests for pure logic and mocked store/summary flows (`node --test`).
- **Manually verified by user in Apps Script (reported):** setup/trigger runs and core flows exercised separately.
- **Not independently live-verified by this agent:** real Gmail/Calendar trigger execution in your account. Run DRY_RUN first.

## Known limits
- **Apps Script quotas:** 6 min/execution, 20 triggers/user/script, Script Properties 500 KB total. Processing is batched with checkpoints.
- **New contacts:** fewer than `MIN_SAMPLES` => default wait is used (no personalization yet).
- **Mailing lists / no-reply:** filtered by `IGNORE_SENDERS_REGEX`; may need tuning.
- **Shared/delegated mailboxes:** not supported (uses the effective user's mailbox only).
- **Multi-recipient threads:** contact is chosen heuristically (first non-me, non-ignored participant). May be imperfect for group threads.
- **Business-hours mode:** uses a fixed timezone offset computed at runtime; DST edge cases around transitions may be approximate.
- **All-day calendar events:** treated as busy by default (conservative). Transparent/declined events are ignored.
- **Dry-run state:** dry-run does not change Gmail. It also avoids mutating follow-up/snooze tracking state; it does write Log rows and (for setup/learn) the script's own data sheet.

## API notes verified
- `GmailMessage.getHeader(name)` exists in GmailApp (used only if needed; current implementation does not require it).
- `CalendarEvent.getTransparency()`, `getMyStatus()`, `isAllDayEvent()`, `getStartTime()/getEndTime()` exist in CalendarApp.
- Label deletion is not available in plain GmailApp; teardown can use Advanced Gmail Service if enabled (optional).

## License
Internal/personal use.
