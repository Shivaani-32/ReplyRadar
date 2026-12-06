# ReplyRadar

**An adaptive Gmail follow-up assistant that brings unanswered conversations back to your attention at the right time.**

ReplyRadar monitors email conversations, learns contact response patterns, and uses Google Calendar to help manage follow-ups and snoozed emails.

Built using Google Apps Script, Gmail, Google Calendar, and Google Sheets. No external backend or AI service required.

## Features

### Adaptive Email Follow-ups
- Detects sent conversations where the recipient hasn't replied.
- Learns typical response times from historical email interactions.
- Calculates personalized follow-up thresholds.
- Resurfaces overdue conversations in your Gmail inbox.
- Stops tracking conversations when a reply arrives.
- Adjusts reminder behavior based on previous outcomes.
- Supports VIP and SLA-based overrides.

### Calendar-Aware Follow-ups
- Checks Google Calendar before resurfacing conversations.
- Avoids reminders during meetings.
- Supports configurable working hours and working days.

### Free-Slot Snooze
- Label emails with `RR/free-15`, `RR/free-30`, or `RR/free-60`.
- Archives and records the selected conversations.
- Checks Calendar for suitable free slots.
- Returns conversations to your inbox when an eligible gap is available.

### Adaptive Learning
- Analyzes historical email interactions.
- Calculates contact-specific response-time patterns.
- Uses default thresholds when insufficient historical data is available.

### Monitoring and Reporting
- Records scheduled job executions.
- Tracks follow-up decisions and outcomes.
- Maintains summary statistics in Google Sheets.
- Provides historical backtesting.

## Tech Stack

- Google Apps Script (JavaScript)
- Gmail
- Google Calendar
- Google Sheets
- Node.js built-in test runner
- Google Apps Script CLI (`clasp`)

## Scheduled Jobs

| Function | Schedule |
|---|---|
| `runScheduledJobs` | Hourly |

The dispatcher runs:

- `runFollowUps` — every hour
- `runFreeSlots` — every hour
- `learnFromHistory` — once per day
- `backtest` — once per week

A single hourly trigger is used to stay within Google Workspace add-on trigger limits.

## Setup

### Requirements

- Google account
- Node.js and npm
- Gmail and Google Calendar

### 1. Clone the repository

```bash
git clone https://github.com/Shivaani-32/ReplyRadar.git
cd ReplyRadar
```

### 2. Install dependencies

```bash
npm install
```

### 3. Log in to Google Apps Script

```bash
npx clasp login
```

A browser window will open. Sign in using the Google account you want ReplyRadar to access.

If authentication fails, try:

```bash
npx clasp logout
npx clasp login
```

### 4. Enable the Apps Script API

Open:

https://script.google.com/home/usersettings

Enable **Google Apps Script API**.

### 5. Create your Apps Script project

From the ReplyRadar project directory, run:

```bash
npx clasp create --type standalone --title "ReplyRadar"
```

This creates a new Apps Script project and generates a local `.clasp.json` file containing your Script ID.

Use your own Google account and project.

### 6. Push the code

```bash
npx clasp push
```

This uploads the local source files to your Apps Script project.

### 7. Open the Apps Script project

```bash
npx clasp open
```

### 8. Deploy the Gmail add-on

In the Apps Script editor:

1. Open **Deploy → Test deployments**.
2. Select **Google Workspace Add-on**.
3. Select Gmail.
4. Install the test deployment.
5. Open Gmail using the same Google account.
6. Find ReplyRadar in the right-side panel.
7. Click **Connect & Set Up ReplyRadar**.
8. Grant the requested permissions.

If required, click the setup button again after completing authorization.

ReplyRadar initializes its spreadsheet, Gmail labels, and scheduled trigger.

**Important:** A test deployment is for testing. Public distribution requires a separate Google Workspace Marketplace publishing process.

## Configuration

Settings are maintained in the ReplyRadar spreadsheet.

| Setting | Purpose |
|---|---|
| `DRY_RUN` | Preview actions without modifying Gmail |
| `LOOKBACK_DAYS` | Historical scanning window |
| `DEFAULT_WAIT_HOURS` | Default follow-up waiting period |
| `MIN_WAIT_HOURS` | Minimum follow-up threshold |
| `MIN_SAMPLES` | Minimum samples required for learning |
| `MAX_REMINDERS_PER_DAY` | Daily reminder limit |
| `WORK_HOURS` | Configured working hours |
| `WORK_DAYS` | Configured working days |
| `TIMEZONE` | Scheduling timezone |
| `HASH_CONTACTS` | Option to hash stored contact identifiers |

## Running Tests

Run the test suite locally:

```bash
node --test
```

Latest reported result: **42 tests passed, 0 failed.**

## Safety and Privacy

- Never sends emails.
- Never deletes or trashes emails.
- Uses Gmail labels and inbox resurfacing.
- Starts with `DRY_RUN = TRUE`.
- Supports cooldowns and daily reminder limits.
- Uses execution locking and checkpoints.
- Runs within the user's own Google account.
- Does not require an external backend or AI service.

Google Apps Script quotas and execution limits apply.


## Project Goal

ReplyRadar reduces the need to manually remember unanswered emails.

It helps ensure important conversations don't get lost in a busy inbox by bringing them back when they deserve attention.
