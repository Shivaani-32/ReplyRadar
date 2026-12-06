# ReplyRadar

**An adaptive Gmail follow-up assistant that helps you stay on top of conversations without sending emails on your behalf.**

ReplyRadar monitors unanswered emails, learns your typical response patterns, and brings important conversations back to your attention at the right time. It can also snooze conversations until you have a suitable free slot in your Google Calendar.

Built using Google Apps Script, Gmail, Google Calendar, and Google Sheets — with no external backend or AI service.

## Features

### 1. Adaptive Email Follow-ups
- Detects sent email conversations where the recipient hasn't replied.
- Learns typical response times for individual contacts using historical email interactions.
- Calculates follow-up thresholds based on contact response patterns.
- Resurfaces overdue conversations in your Gmail inbox.
- Stops tracking conversations when a reply arrives.
- Adjusts reminder aggressiveness using feedback from previous reminders.
- Supports VIP and SLA-based follow-up overrides.

### 2. Calendar-Aware Follow-ups
- Checks Google Calendar before resurfacing conversations.
- Avoids interrupting you during meetings.
- Uses configurable working hours and working days.

### 3. Free-Slot Snooze
- Label conversations with `RR/free-15`, `RR/free-30`, or `RR/free-60`.
- ReplyRadar archives and records these conversations.
- Checks your Google Calendar for suitable free slots.
- Returns snoozed conversations to your inbox when an eligible gap is available.
- Prevents repeated resurfacing through cooldowns and per-slot limits.

### 4. Adaptive Learning
- Analyzes historical email interactions.
- Calculates contact-specific response-time patterns.
- Adjusts follow-up thresholds based on reminder outcomes.
- Uses configurable defaults when insufficient historical data is available.

### 5. Monitoring and Reporting
- Tracks scheduled job executions.
- Records follow-up decisions and outcomes.
- Maintains summary statistics in Google Sheets.
- Includes historical backtesting to evaluate follow-up behavior.

## How It Works

1. ReplyRadar scans your sent Gmail conversations.
2. It identifies conversations where you sent the last message.
3. It estimates when a response should normally arrive.
4. It checks follow-up eligibility, cooldowns, daily limits, and calendar availability.
5. Eligible conversations are resurfaced in your inbox.
6. When a reply arrives, tracking stops.

For free-slot snoozing, ReplyRadar checks your calendar and returns labeled conversations when a suitable gap is found.

## Tech Stack

- **Backend:** Google Apps Script (JavaScript)
- **Email:** Gmail API / GmailApp
- **Calendar:** Google Calendar
- **Storage and reporting:** Google Sheets
- **Testing:** Node.js built-in test runner
- **Deployment:** Google Apps Script CLI (`clasp`)
- **Integration:** Google Workspace Gmail Add-on

## Scheduled Jobs

| Function | Schedule |
|---|---|
| `runScheduledJobs` | Hourly (single Workspace add-on dispatcher trigger) |

`runScheduledJobs` dispatches the following jobs:

- `runFollowUps` — every hour
- `runFreeSlots` — every hour
- `learnFromHistory` — once per day
- `backtest` — once per week

This design uses a single time-driven trigger because Google Workspace add-ons have stricter time-trigger limits.

## Getting Started

### Requirements

- Google account
- Gmail
- Google Calendar
- Google Sheets
- Node.js and npm
- Google Apps Script CLI (`clasp`)

### 1. Clone the Repository

```bash
git clone https://github.com/Shivaani-32/ReplyRadar.git
cd ReplyRadar
```

### 2. Install Dependencies

```bash
npm install
```

### 3. Install clasp

```bash
npm install -g @google/clasp
```

### 4. Sign In to Google

```bash
clasp login
```

Sign in using the Google account you want ReplyRadar to access.

### 5. Create Your Apps Script Project

Create a standalone Google Apps Script project using your Google account.

Connect the local project to your Apps Script project using:

```bash
clasp create
```

If you already have a project, configure `.clasp.json` with your own Script ID.

**Do not commit `.clasp.json` to GitHub.**

### 6. Push the Code

```bash
clasp push
```

### 7. Deploy the Gmail Add-on

In the Google Apps Script editor:

1. Open **Deploy → Test deployments**.
2. Select **Google Workspace Add-on**.
3. Select Gmail as the application.
4. Install the test deployment.
5. Open Gmail using the same Google account.
6. Open ReplyRadar from the right-side add-on panel.
7. Click **Connect & Set Up ReplyRadar**.
8. Grant the requested Google permissions.

If prompted, click the setup button again after authorization completes.

ReplyRadar will initialize its required labels, spreadsheet storage, and scheduled trigger.

**Note:** This repository provides the add-on implementation. A test deployment is not the same as a publicly published Google Workspace Marketplace add-on.

## Configuration

ReplyRadar supports configurable settings, including:

| Setting | Purpose |
|---|---|
| `DRY_RUN` | Preview actions without modifying Gmail |
| `LOOKBACK_DAYS` | Historical email scanning window |
| `DEFAULT_WAIT_HOURS` | Default follow-up waiting period |
| `MIN_WAIT_HOURS` | Minimum follow-up threshold |
| `MIN_SAMPLES` | Minimum historical samples for learning |
| `MAX_REMINDERS_PER_DAY` | Daily reminder limit |
| `WORK_HOURS` | Configured working hours |
| `WORK_DAYS` | Configured working days |
| `TIMEZONE` | Timezone used for scheduling |
| `HASH_CONTACTS` | Option to hash stored contact identifiers |

The configuration can be adjusted through the ReplyRadar spreadsheet.

## Safety and Privacy

ReplyRadar is designed to operate within the user's own Google account.

- Never sends emails.
- Never deletes or trashes emails.
- Uses Gmail labels and inbox resurfacing to manage conversations.
- Starts with `DRY_RUN = TRUE`.
- Supports cooldowns and daily reminder limits.
- Uses locking and checkpointing to improve execution reliability.
- Does not require an external backend.
- Does not use external AI services or send email content to third-party AI providers.

Google Apps Script execution quotas and runtime limits still apply.

## Running Tests

Run the test suite locally:

```bash
node --test
```

The current reported test result is **42 passing tests, 0 failures**.

## Current Limitations

- Adaptive learning requires sufficient historical email interactions.
- Contact response-time estimates may fall back to configured defaults when there are insufficient samples.
- Group email conversations can make recipient identification less precise.
- Calendar availability depends on the events and permissions accessible to the connected Google account.
- Apps Script quotas and execution limits can affect large inbox scans.
- Gmail add-on test deployment and public Marketplace publishing are separate steps.

## Project Goal

ReplyRadar aims to make email follow-ups less dependent on memory and manual reminders.

Instead of asking you to remember which conversations need attention, it monitors your communication patterns and brings conversations back when they deserve your attention.
