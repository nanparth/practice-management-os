# How it works

How a day runs, how time gets in, and how a new fiscal year starts. The interactive guide in the download zip walks through every step with practice drills.

## A tour of the pages

The workbook opens on seven pages. Behind them sit your tables (Files, Tasks, TimeLog, Notes, Contacts, Documents, Activities and Career) and the engine sheets Copilot works with. The pictures are the sample workbook in Excel. Every name in it is fictional.

### Today

Your hours this week, this month and this fiscal year against target, and whether the workbook is healthy. Below that: the command words, the start line, today's five tasks and the key dates coming up.

![The Your numbers band on the Today page: hours against target and workbook health](img/your-numbers.png)

### Key Dates

Court dates, hearings, filing and service deadlines, closing and contract deadlines, undertakings and hard tasks, nearest first. Dates not yet in your docket are marked NOT DOCKETED.

![The Key Dates page](img/key-dates.png)

### File view

One file at a time. Pick a file in the yellow box; the page shows where it stands, the next action, hours against budget, and its open tasks and dates.

![The File view page](img/file-view.png)

### Year

Hours by month: target, counted, billable and non-billable, and how far ahead or behind you are. Below that, the fiscal year to date.

### Growth

The record for your annual review: days to your review month, wins and praise, feedback awaiting action, training hours against your requirement, pro bono and activities.

![The Growth page](img/growth.png)

### Your tables

Everything on the pages comes from plain Excel tables. Copilot fills them; you can read and filter them like any table. This is the Tasks table.

![The Tasks table](img/tasks.png)

### Rollover

Once a year, your open work moves into a fresh workbook. The Rollover page shows every step with a live status and names your next one in the yellow bar.

![The Rollover page](img/rollover.png)

### Help

The instructions, inside the workbook: how to start a session, what to do and when, setup, what to do when something looks wrong, how to keep client data safe, and the colour key.

## A session

1. **Paste the start line.** Open the workbook in Excel and open Copilot on the Excel ribbon (Agent Mode if offered). Not the separate Copilot app: it cannot see the workbook. Copy the start line from the Today page into Copilot. It replies Ready and today's date.
2. **Type a word, say what happened, or ask a question.** Copilot fetches the mail, meetings and documents it needs; you stay in Excel.
3. **Copilot proposes.** It shows a numbered list of what it will write. Nothing is written yet.
4. **You reply.** apply or yes writes it. apply 1,3 writes only those. no writes nothing. Anything else writes nothing.

![The command words and the start line on the Today page](img/start-line.png)

## The command words

| Word | When | What happens |
| --- | --- | --- |
| morning | Start of day | Copilot reads your new mail, Teams messages and calendar. You see your pace, urgent items and hearings, and settle today's five. |
| (just talk) | Any time | Type what happened: "Partner called on Birch, wants the list by Friday". Copilot works out where it goes. A plain question is just answered. |
| time | When importing time | Attach a time report or a screenshot; Copilot proposes the time entries, one day or many. |
| evening | End of day | Copilot checks today's mail and calendar for anything not yet recorded. You approve tomorrow's five. |
| friday | Weekly | Three parts: a review of your files, a harvest of praise, training and leave, and a health check of the workbook. |

Other words: inbox, new file, plan, narrative, partner update, review prep, brief and undo. Each is explained on the Help page and in the guide.

Two safety words:

- **confirm.** Court dates, hearings, filing deadlines, closing or contract deadlines, undertakings and voided time need the reply confirm, not apply.
- **undo.** Something went wrong? Reply undo, and Copilot proposes reversing the last change.

## Time tracking

The workbook is written for Intapp. If your firm uses another timekeeping system, it works the same way: wherever the workbook says Intapp, read your firm's time system.

1. Attach a time report or a screenshot of a day in the Copilot box, or name the report on OneDrive.
2. Type time. Copilot proposes the entries.
3. Check the proposal and reply apply.
4. Read the time check. For each day, it compares the report's total hours and entries with the workbook's. Each day reads MATCH or DIFF, and morning tells you about any day that differs.

![The time check: each day's report totals against the workbook's](img/timelog-time-check.png)

Your firm's time system stays the official record of time. The workbook is your working view of pace against target.

## A new fiscal year

One workbook holds one fiscal year, so it stays fast and last year's totals stay final. About ten minutes, once a year.

1. **In last year's workbook:** freeze the date (Settings > TodayOverride) and clear anything red with friday.
2. **In a fresh copy of the blank workbook:** paste the start line and type import year end. Typing it is your approval. Copilot finds last year's workbook on OneDrive (or asks you to attach it), reads it with a fixed Python script, writes every row and your settings, and compares every cell. It stops and asks only if something does not match.
3. **Check it arrived.** On the Rollover page every line reads Imported, and Data issues reads 0.
4. **Lock last year:** in the old workbook, set Settings > WorkbookStatus to Closed. Save it, then rename it with the year and closed. From then on, open only the new workbook.

Moving to a newer version mid-year works the same way: set Settings > RolloverKind to Version move in the old workbook, then type import upgrade in the new one.

If the import does not work, there is a backup. In the old workbook, type rollover paste and reply confirm, then copy the block it prepares. In the new workbook, paste it at the yellow cell, then type import year end or import upgrade. Copilot files what you pasted.

## Not only Copilot

The workbook is aimed at Microsoft 365 Copilot in Excel because many lawyers cannot use other AI models at work. Copilot is often the one their firm has approved.

It should also work with other AI tools that can read and edit an uploaded Excel file (untested). Use only a tool your firm approves for client data. Upload a copy, work through it the same way, and download the edited copy. A tool that cannot see your mail or calendar needs you to paste in what it needs. Only Microsoft 365 Copilot in Excel has been tested.

## Related

- [Front page](../README.md)
- [Safety and limits](safety-and-limits.md)
- [Building from source](building.md)
