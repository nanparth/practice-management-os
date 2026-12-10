# Safety and limits

Read this before you put real work in the workbook.

## What it is not

- **Not a docket or diary.** Your firm's docket or diary is the record of court dates and deadlines. Never rely on this workbook alone for a limitation date, a court date or a closing. The Key Dates page is a reminder; compare it with your docket every Friday.
- **Not your time record.** Your firm's time system stays the official record of time. The workbook is your working view of pace against target.

## Before you start

- **Check your firm's policies first.** Read your firm's AI policy and its rules on outside activities before you use it.
- **What it uses.** Excel and Microsoft 365 Copilot, signed in with your work account. For the year-end import, Copilot runs a short Python script. Check that your firm allows each of these.
- **Client data stays in approved tools.** Put client data only in tools your firm approves. Use Copilot signed in with your work account, as your firm allows.

## While you use it

- **Copilot can make mistakes.** Read every proposal before you reply apply. The rules ask Copilot to behave; they cannot force it.
- **Nothing is written until you reply.** Court dates, hearings, filing deadlines, closing or contract deadlines, undertakings and voided time need the reply confirm, not apply.
- **undo.** Reply undo and Copilot proposes reversing the last change. Nothing is reversed until you reply apply or confirm.

## Sharing

- **Never share a filled copy.** The Import, Outbox and ChangeLog sheets and the file's version history keep client data. Share only the blank workbook.
- **Text updates.** The Updates tab takes a new wording of the rules and cards. Paste an update only if it comes from where you got this workbook.

## The one script

The year-end import runs a short, fixed Python script that reads the old workbook and nothing else. It is in the attach card on the Cards sheet. The published script is IMPORT_SCRIPT in `Build/content.py`; if the one in your workbook differs, do not run it.

## Related

- [Front page](../README.md)
- [How it works](how-it-works.md)
- [Building from source](building.md)
