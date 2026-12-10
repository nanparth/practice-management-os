"""Data model for Practice Management OS: vocabularies, settings data and table specs.

Each table spec lists its input columns, then its formula (fx) columns. finish_cols() adds the ID
column, PriorID (carried tables), RowNo, CarryNext and ExportRank (if carry is given) and Check. Formula templates
use [Col] for this row's cell, [$Col] for the column's first data cell and [USED] for "row has any
input"; render() turns them into cell formulas.
"""
import re
from datetime import date, timedelta

from openpyxl.utils import get_column_letter

DATE_FMT = "yyyy-mm-dd"

# ------------------------------------------------------------------ vocabularies
LISTS = {
    "FileStatus": ["Intake", "Active", "On hold", "Closing", "Closed", "Internal"],
    "MyRole": ["Lead associate", "Associate", "Support", "Supervising"],
    "Stage": ["Pre-litigation", "Pleadings", "Discovery", "Applications", "Resolution", "Trial prep",
              "Trial/hearing", "Post-judgment", "Non-litigation"],
    "TaskKind": ["To-do", "Court date", "Hearing or event", "Undertaking", "Filing or service deadline", "Closing or contract deadline"],   # 4.0 adds the last, so the old values keep their places
    "TaskStatus": ["Inbox", "Next", "In progress", "Waiting", "Done", "Cancelled"],
    "Priority": ["P1 Urgent", "P2 High", "P3 Normal", "P4 Low"],
    "DueType": ["Hard", "Soft"],
    "YN": ["Y", "N"],
    "IntappStatus": ["Unreleased", "Released", "Billed", "Void"],
    "TimeSource": ["Intapp screenshot", "Intapp report", "Intapp passive", "Manual"],
    "ContactRole": ["Partner", "Associate", "Paralegal/clerk", "Assistant", "Client contact", "Opposing counsel",
                    "Adverse party", "Co-counsel", "Expert", "Witness", "Court/registry", "Other"],
    "Side": ["Our team", "Client", "Adverse", "Neutral"],
    "ConflictStatus": ["n/a", "Pending", "Cleared", "Issue"],
    "DocKind": ["Draft", "Sent", "Received", "Filed", "Executed", "Precedent", "Research memo", "Template",
                "Checklist", "Evidence", "Other"],
    "NoteType": ["Instruction", "Update", "Decision", "Call/meeting", "Email", "Filing", "Stage change", "Note"],
    "ActivityKind": ["Business development", "Client relations", "Firm citizenship", "Recruiting",
                     "Pro bono and community", "Training received", "Training given"],
    "ActivityType": ["Coffee/lunch", "Check-in call", "Pitch", "Event", "Speaking", "Article", "Client alert",
                     "Referral", "Committee meeting", "Recruiting interview", "Firm event", "Bar or association role",
                     "Community event", "Course", "Internal session", "On-the-job", "Shadowing", "Presentation",
                     "Mentoring", "Writing", "Other"],
    "Relationship": ["Client", "Prospect", "Referral source", "Colleague", "Firm", "Other"],
    "ActivityStatus": ["Open", "Done"],
    "CareerKind": ["Win", "Praise", "Constructive", "Formal review"],
    "CareerStatus": ["Open", "Closed"],
    "WinRole": ["Lead", "Shared", "Support"],
    "Competency": ["Technical skill", "Judgment and problem-solving", "Client service", "Communication and writing",
                   "Efficiency and reliability", "Business development", "Leadership and mentoring",
                   "Firm citizenship", "KM and innovation"],
    "Routine": ["START", "MORNING", "NOTE", "TIME", "EVENING", "FRIDAY", "SETUP", "NEW FILE", "PLAN", "UNDO",
                "IMPORT", "ROLLOVER", "MANUAL", "SEED", "INBOX"],
    "Reach": ["Not tested", "Broad", "Directed only", "Not reached"],
    "WorkbookStatus": ["Live", "Closed"],
    "RolloverKind": ["Year end", "Version move"],
}
LIST_ROWS = 40

# (Category, Billable, CountsToTarget, YearlyCap): the cap is the most hours per fiscal year that count toward target
CATEGORIES = [
    ("Client billable", "Y", "Y", None), ("Pro bono", "N", "Y", 150), ("Business development", "N", "N", None),
    ("Professional development", "N", "N", None), ("Knowledge management", "N", "N", None),
    ("Mentoring/recruiting", "N", "N", None), ("Firm admin", "N", "N", None), ("Firm citizenship", "N", "N", None),
    ("No charge/write-off", "N", "N", None),
]
CAT_HEADERS = ["Category", "Billable", "CountsToTarget", "YearlyCap"]
CAT_ROWS = 15
MAP_HEADERS = ["IntappCode", "IntappName", "Category"]   # Intapp activity map on Settings
MAP_ROWS = 40
TIMECHECK_ROWS = 400                                      # one row per calendar day from HistoryStart
TIMECHECK_HEADERS = ["Date", "IntappTotal", "IntappEntries", "WorkbookTotal", "WorkbookEntries", "Result"]

def _second_tuesday(year, month):
    d = date(year, month, 8)
    return d + timedelta(days=(1 - d.weekday()) % 7)


# Sample dates for the sample and fixture workbooks only, plainly invented so they are nobody's calendar: the second Tuesday
# of every month (the 8th to the 14th, so never a 1st, 11 November, 25 or 26 December), January 2026 to January 2028, numbered.
# The clean workbook ships with no holidays: an invented date left in a working workbook would take a real working day away.
HOLIDAYS = [(_second_tuesday(2026 + k // 12, k % 12 + 1).isoformat(), f"SAMPLE holiday {k + 1}") for k in range(25)]
HOL_ROWS = 60
MONTH_ROWS = 13
SAMPLE_TODAY = date(2026, 11, 13)
CAT_BANNED = "*?~"               # a category name may not hold these: Excel reads them as wildcards when it looks a name up


# ------------------------------------------------------------------ column specs
def C(h, w, kind="in", v=None, fmt=None, req=False):
    if kind == "in" and fmt is None:
        fmt = {"date": DATE_FMT, "hours": "0.0", "num": "0.0", "int": "0", "file": "@", "file_opt": "@",
               "task": "@", "text": "@"}.get(v or "")
    return dict(h=h, w=w, kind=kind, v=v, fmt=fmt, req=req)


def esc(ref):
    """COUNTIF criterion for an exact match: wildcards and leading operators in the data are neutralised."""
    return f'"="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({ref},"~","~~"),"*","~*"),"?","~?")'


T = "cfg_Today"
MQ = esc("[FileNo]")
PICK = "fv_FileNo"   # the file number of the file chosen on the File view page (its picker shows "number, short name")
TILE = "td_ComingTile"   # which Coming up tile the Today page shows: 1, 2 or 3 (the typed td_Coming, kept inside that range)
BUCKETS = ["Overdue", "This week", "Next week", "Later this month", "After this month"]   # where an open task's due date falls, from Settings > Today
NO_DUE = "No due date"                                                                    # an open task with no real due date
NOW_BUCKETS, COMING_BUCKETS = BUCKETS[:2], BUCKETS[2:]   # the Today page's "Overdue and this week" list, and the three tiles of "Coming up"
UNDATED = 2958465    # sort key of an item with no date: after every real date
DONE_DAYS = 30       # the Key Dates page lists hard dates completed in this many days
DOCKET_KINDS = ("Court date", "Hearing or event", "Filing or service deadline", "Closing or contract deadline")   # docket items: Watch reads Docket (4.0: was Court)
DOCKET = "Docket"   # the Watch value of a docket item, shown in the Tasks table: neutral, since a closing is one
OPEN_T = '[CarryNext]="Y"'
KIND_YEAR, KIND_MOVE = LISTS["RolloverKind"]        # Settings > RolloverKind: what the export block carries
MOVE = f'cfg_RolloverKind="{KIND_MOVE}"'             # true in a workbook being left for a new version mid-year
NOTE_SEQ = "[LastNoteSeq]"   # Files: the Seq of the file's latest note, searched once per row and reused
ID_NAMES = {"Tasks": "TaskID", "TimeLog": "EntryID", "Notes": "NoteID", "Contacts": "ContactID",
            "Documents": "DocID", "Activities": "ActivityID", "Career": "CareerID", "ChangeLog": "ChangeID"}



def file_key(ref):
    """A file number's key: client and file parts with leading zeros removed (00051697-98 and 51697-98 are one file).

    A part counts as a number only when writing it back with the same count of digits reproduces it, so no
    decimal or date reading of the text can slip in, whatever the locale. Anything else is its own upper-cased key.
    """
    f = f'TRIM({ref}&"")'
    cut = f'FIND("-",{f})'
    left, right = f"LEFT({f},{cut}-1)", f"MID({f},{cut}+1,99)"
    whole = lambda part, n: f'TEXT(VALUE({part}),REPT("0",{n}))={part}'  # noqa: E731
    return (f'=IF({ref}="","",IFERROR(IF(AND({cut}>1,LEN({f})>{cut},{whole(left, cut + "-1")},{whole(right, f"LEN({f})-{cut}")}),'
            f'TEXT(VALUE({left}),"0")&"-"&TEXT(VALUE({right}),"0"),UPPER({f})),UPPER({f})))')


TASK_FLAG = (f'=IF(NOT({OPEN_T}),"",'
             f'IF(AND(ISNUMBER([DueDate]),[DueDate]<{T}),"Overdue",'
             f'IF(AND(ISNUMBER([WorkBy]),{T}>=[WorkBy]),"Work now",'
             f'IF(AND(ISNUMBER([DueDate]),N([DueDate])-{T}<=IF([Watch]<>"",cfg_CourtSoonDays,cfg_DueSoonDays)),"Due soon",'
             f'IF(AND([Status]="Waiting",ISNUMBER([WaitingSince]),{T}-N([WaitingSince])>cfg_WaitingStaleDays),"Stale wait",'
             'IF(AND(ISNUMBER([EstHours]),N([EstHours])>0,N([ActualHours])>[EstHours]),"Over estimate",'
             'IF([DueDate]="","No due","")))))))')

DUE_KEY = f"IF(ISNUMBER([DueDate]),[DueDate],{UNDATED})+ROW()/100000"   # nearest due first, undated last, table order within a day
# Bucket: weeks start on Monday. This week is today to Sunday, next week the seven days after, later this month what is left
# of the month after that, and after this month everything beyond; each open task with a real due date is in exactly one.
BUCKET = (f'=IF(NOT({OPEN_T}),"",IF(NOT(ISNUMBER([DueDate])),"{NO_DUE}",IF([DueDate]<{T},"Overdue",IF([DueDate]<=cfg_WeekStart+6,"This week",'
          'IF([DueDate]<=cfg_WeekStart+13,"Next week",IF([DueDate]<=cfg_MonthEnd,"Later this month","After this month"))))))')
# Overdue and this week: every open task that is overdue or due from today to Sunday, overdue first.
NOW_KEY = '=IF(OR(' + ",".join(f'[Bucket]="{b}"' for b in NOW_BUCKETS) + '),[DueDate]+ROW()/100000,"")'
# Coming up: the open tasks in the bucket of the tile now chosen.
COMING_KEY = f'=IF([Bucket]=CHOOSE({TILE},' + ",".join(f'"{b}"' for b in COMING_BUCKETS) + '),[DueDate]+ROW()/100000,"")'
# The No due date list: priority first (P1 to P4, then none), oldest Created first within a priority, then table order.
NO_DUE_KEY = (f'=IF([Bucket]="{NO_DUE}",IFERROR(VALUE(MID([Priority],2,1)),5)*100000+IF(ISNUMBER([Created]),[Created],99999)+ROW()/100000,"")')

TABLES = [
    dict(name="Files", prefix="fil", rows=150, idp=None,
         carry='=IF(OR([Status]="Intake",[Status]="Active",[Status]="On hold",[Status]="Closing"),"Y","")',
         inputs=[C("FileNo", 14, "in", "text", req=True), C("ShortName", 30, req=True), C("Client", 26),
                 C("Status", 11, "in", "FileStatus", req=True), C("PracticeArea", 16), C("ResponsiblePartner", 18),
                 C("MyRole", 15, "in", "MyRole"), C("Stage", 15, "in", "Stage"), C("SubStage", 40),
                 C("StageSince", 11, "in", "date"), C("StatusNote", 44), C("NextAction", 40),
                 C("LastReviewed", 11, "in", "date"), C("Opened", 11, "in", "date"), C("BudgetHours", 9, "in", "num"),
                 C("BillingRules", 40), C("GuidelinesLink", 26), C("WhereToLook", 30), C("LessonsLearned", 40), C("PriorHours", 9, "in", "num")],
         fx=[C("LastNoteSeq", 12, "fx", '=IF([FileNo]="",0,SUMPRODUCT(MAX((nt_FileNo&""=[FileNo]&"")*nt_Seq)))', "0;-0;;@"),
             C("LastActivity", 11, "fx", f'=IF([FileNo]="","",IFERROR(1/(1/MAX(INT({NOTE_SEQ}/10000),SUMPRODUCT(MAX((tl_FileNo&""=[FileNo]&"")*tl_DateN)),SUMPRODUCT(MAX((tsk_FileNo&""=[FileNo]&"")*tsk_CompletedN)),N([Opened]))),""))', DATE_FMT),
             C("LastNote", 44, "fx", f'=IF([FileNo]="","",IF({NOTE_SEQ}=0,"",IFERROR(INDEX(nt_Summary,MATCH({NOTE_SEQ},nt_Seq,0))&"","")))'),
             C("DaysIdle", 8, "fx", f'=IF(ISNUMBER([LastActivity]),{T}-[LastActivity],"")', "0"),
             C("DaysInStage", 8, "fx", f'=IF(AND([FileNo]<>"",ISNUMBER([StageSince])),{T}-[StageSince],"")', "0"),
             C("Idle", 11, "fx", '=IF([Status]<>"Active","",IF(NOT(ISNUMBER([LastActivity])),"No activity",IF([DaysIdle]>cfg_DormantDays,"Dormant","")))'),
             C("OpenTasks", 8, "fx", f'=IF([FileNo]="","",COUNTIFS(tsk_FileNo,{MQ},tsk_CarryNext,"Y"))', "0"),
             C("OverdueTasks", 8, "fx", f'=IF([FileNo]="","",COUNTIFS(tsk_FileNo,{MQ},tsk_Flag,"Overdue"))', "0"),
             C("NextDocketDate", 11, "fx", '=IF([FileNo]="","",IF(SUMPRODUCT(MAX((tsk_FileNo&""=[FileNo]&"")*tsk_DocketN))=0,"",100000-SUMPRODUCT(MAX((tsk_FileNo&""=[FileNo]&"")*tsk_DocketN))))', DATE_FMT),
             C("HoursToDate", 8, "fx", f'=IF([FileNo]="","",N([PriorHours])+SUMIFS(tl_NetHours,tl_FileNo,{MQ}))', "0.0"),
             C("BudgetUsed", 8, "fx", '=IF(OR([FileNo]="",N([BudgetHours])=0),"",[HoursToDate]/[BudgetHours])', "0%"),
             C("Alert", 15, "fx", f'=IF(OR([FileNo]="",[Status]<>"Active"),"",IF([NextAction]="","No next action",IF(NOT(ISNUMBER([LastReviewed])),"Never reviewed",IF({T}-[LastReviewed]>cfg_StaleReviewDays,"Review stale",IF(AND(ISNUMBER([BudgetUsed]),N([BudgetUsed])>=cfg_BudgetAlert),"Budget alert","")))))'),
             C("ActiveRank", 7, "fx", '=IF([Status]="Active",COUNTIF([$Status]:[Status],"Active"),"")', "0"),
             C("FileKey", 14, "fx", file_key("[FileNo]")),
             C("FileLabel", 40, "fx", '=IF([FileNo]="","",[FileNo]&", "&[ShortName])')],   # what the File view picker lists
         custom=[(f'COUNTIF(fil_FileNo,{MQ})>1', "DUP file"),
                 ('AND([FileKey]<>"",SUMPRODUCT(--(fil_FileKey=[FileKey]))>1)', "Same file as another row")]),

    dict(name="Tasks", prefix="tsk", rows=800, idp="T", carry='=IF(AND([USED],[Status]<>"Done",[Status]<>"Cancelled"),"Y","")',
         inputs=[C("FileNo", 14, "in", "file", req=True), C("Title", 40, req=True),
                 C("Kind", 22, "in", "TaskKind", req=True), C("Status", 11, "in", "TaskStatus", req=True),
                 C("Priority", 10, "in", "Priority"), C("DueDate", 11, "in", "date"), C("DueType", 8, "in", "DueType"),
                 C("Time", 7, "in", "text"), C("Place", 22), C("SourceRule", 28), C("Docketed", 8, "in", "YN"),
                 C("VerifiedBy", 12), C("EstHours", 8, "in", "num"), C("RequestedBy", 16), C("Source", 30),
                 C("ParentID", 10, "in", "task"), C("DependsOn", 10, "in", "task"), C("WaitingOn", 22),
                 C("WaitingSince", 11, "in", "date"), C("Created", 11, "in", "date"), C("Completed", 11, "in", "date"),
                 C("FocusDate", 11, "in", "date"), C("Notes", 34)],
         fx=[C("Watch", 11, "fx", '=IF(NOT([USED]),"",IF(OR(' + ",".join(f'[Kind]="{k}"' for k in DOCKET_KINDS) + f'),"{DOCKET}",'
                                    'IF([Kind]="Undertaking","Undertaking",IF(AND([Kind]="To-do",[DueType]="Hard"),"Hard",""))))'),
             C("File", 24, "fx", '=IF([USED],IFERROR(INDEX(fil_ShortName,MATCH(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE([FileNo],"~","~~"),"*","~*"),"?","~?"),fil_FileNo,0)),[FileNo]&""),"")'),
             C("WorkBy", 11, "fx", '=IF(AND([Watch]<>"",ISNUMBER([DueDate])),WORKDAY([DueDate],-cfg_CushionDays,Holidays),"")', DATE_FMT),
             C("ActualHours", 8, "fx", '=IF([USED],SUMIFS(tl_NetHours,tl_TaskID,[TaskID]),"")', "0.0"),
             C("Flag", 12, "fx", TASK_FLAG),
             C("Hygiene", 14, "fx", f'=IF(OR([Watch]<>"{DOCKET}",NOT([CarryNext]="Y")),"",IF([Docketed]<>"Y","NOT DOCKETED",IF(OR([VerifiedBy]="",[VerifiedBy]="Me",[VerifiedBy]=cfg_Owner),"UNVERIFIED","")))'),
             C("Bucket", 15, "fx", BUCKET),
             C("WatchKey", 9, "fx", f'=IF(AND([Watch]<>"",{OPEN_T},ISNUMBER([DueDate])),[DueDate]+ROW()/100000,"")', "0.00000"),   # the red window: every open hard date
             C("NowKey", 9, "fx", NOW_KEY, "0.00000"),          # the Today list of tasks overdue or due this week
             C("ComingKey", 9, "fx", COMING_KEY, "0.00000"),    # the Today list of tasks due later, for the tile chosen
             C("NoDueKey", 11, "fx", NO_DUE_KEY, "0.00000"),    # the Today list of open tasks with no due date
             C("DocketKey", 9, "fx", f'=IF([Hygiene]="","",{DUE_KEY})', "0.00000"),   # Key Dates: open court items not docketed or not verified
             C("UndertakingKey", 9, "fx", f'=IF(AND([Watch]="Undertaking",{OPEN_T}),{DUE_KEY},"")', "0.00000"),   # Key Dates: open undertakings
             C("DoneKey", 12, "fx", f'=IF(AND([Watch]<>"",[Status]="Done",ISNUMBER([Completed])),'   # Key Dates: hard dates completed in the last 30 days, latest first
                                    f'IF(AND([Completed]>={T}-{DONE_DAYS},[Completed]<={T}),-([Completed]*10000+ROW()),""),"")', "0"),
             C("FocusKey", 9, "fx", f'=IF(AND({OPEN_T},ISNUMBER([FocusDate])),IF(INT([FocusDate])={T},IFERROR(VALUE(MID([Priority],2,1)),5)*10000+ROW(),""),"")', "0"),
             C("FileKey", 9, "fx", f'=IF(AND({OPEN_T},{PICK}<>"",[FileNo]={PICK}),{DUE_KEY},"")', "0.00000"),
             C("CompletedN", 9, "fx", '=IF(ISNUMBER([Completed]),[Completed],0)', "yyyy-mm-dd;;;@"),
             C("DocketN", 9, "fx", f'=IF(AND([Watch]="{DOCKET}",{OPEN_T},ISNUMBER([DueDate])),100000-[DueDate],0)', "0;-0;;@")],
         custom=[('AND([Status]="Waiting",[WaitingOn]="")', "WaitingOn missing"),
                 (f'AND([Watch]="{DOCKET}",[DueDate]="")', "Missing DueDate"),
                 (f'AND([Watch]="{DOCKET}",[SourceRule]="")', "Missing SourceRule")]),

    dict(name="TimeLog", prefix="tl", rows=3500, idp="E", carry=None,
         inputs=[C("Date", 11, "in", "date", req=True), C("FileNo", 14, "in", "file", req=True), C("TaskID", 10, "in", "task"),
                 C("Category", 22, "in", "Category", req=True), C("Hours", 7, "in", "hours", req=True), C("Narrative", 50),
                 C("IntappStatus", 11, "in", "IntappStatus"), C("Source", 15, "in", "TimeSource"), C("Notes", 24),
                 C("IntappActivity", 26, "in", "text")],
         fx=[C("NetHours", 8, "fx", '=IF(OR(NOT(ISNUMBER([Date])),[IntappStatus]="Void"),0,N([Hours]))', "0.0"),
             C("Billable", 7, "fx", '=IF([USED],IFERROR(INDEX(cat_Billable,MATCH([Category],cat_Category,0)),"?"),"")'),
             C("CountsToTarget", 8, "fx", '=IF([USED],IFERROR(INDEX(cat_Counts,MATCH([Category],cat_Category,0)),"?"),"")'),
             C("Week", 11, "fx", '=IF(ISNUMBER([Date]),[Date]-WEEKDAY([Date],2)+1,"")', DATE_FMT),
             C("Month", 9, "fx", '=IF(ISNUMBER([Date]),DATE(YEAR([Date]),MONTH([Date]),1),"")', "yyyy-mm"),
             C("DateN", 9, "fx", '=IF(ISNUMBER([Date]),[Date],0)', "yyyy-mm-dd;;;@")],
         custom=[('AND(ISNUMBER([Hours]),MOD(ROUND([Hours]*100,0),10)<>0)', "Not 0.1 step"),
                 ('AND(ISNUMBER([Hours]),OR([Hours]<=0,[Hours]>24))', "Hours out of range")]),

    dict(name="Notes", prefix="nt", rows=2500, idp="N",   # notes travel with their file, so its history is still there in January
         carry=f'=IF(NOT([USED]),"",IF(OR([FileNo]="ADMIN",COUNTIFS(fil_FileNo,{MQ},fil_CarryNext,"Y")>0),"Y",""))',
         inputs=[C("Date", 11, "in", "date", req=True), C("FileNo", 14, "in", "file", req=True),
                 C("NoteType", 13, "in", "NoteType", req=True), C("Summary", 60, req=True), C("Source", 36),
                 C("People", 24), C("FollowUpTaskID", 10, "in", "task")],
         fx=[C("Seq", 12, "fx", '=IF(ISNUMBER([Date]),[Date]*10000+ROW(),0)', "0;-0;;@"),
             C("FileKey", 12, "fx", f'=IF(AND([Seq]>0,{PICK}<>"",[FileNo]={PICK}),-[Seq],"")', "0")],
         custom=[]),

    dict(name="Contacts", prefix="ct", rows=600, idp="C",
         carry=f'=IF(NOT([USED]),"",IF(OR([FileNo]="GENERAL",COUNTIFS(fil_FileNo,{MQ},fil_CarryNext,"Y")>0),"Y",""))',
         inputs=[C("FileNo", 14, "in", "file_opt", req=True), C("Name", 24, req=True), C("Organisation", 24),
                 C("Role", 16, "in", "ContactRole"), C("Side", 10, "in", "Side"), C("Email", 28), C("Phone", 15, "in", "text"),
                 C("Notes", 30), C("Added", 11, "in", "date"), C("ConflictStatus", 10, "in", "ConflictStatus")],
         fx=[C("Alert", 18, "fx", '=IF(NOT([USED]),"",IF([ConflictStatus]="Issue","CONFLICT ISSUE",IF(OR([ConflictStatus]="Pending",AND([Side]="Adverse",[ConflictStatus]<>"Cleared")),"Run conflict check","")))'),
             C("FileKey", 8, "fx", f'=IF(AND([USED],{PICK}<>"",[FileNo]={PICK}),ROW(),"")', "0")],
         custom=[]),

    dict(name="Documents", prefix="doc", rows=1000, idp="DOC",
         carry=f'=IF(AND([USED],OR([FileNo]="GENERAL",COUNTIFS(fil_FileNo,{MQ},fil_CarryNext,"Y")>0)),"Y","")',
         inputs=[C("Date", 11, "in", "date", req=True), C("FileNo", 14, "in", "file_opt", req=True), C("Title", 36, req=True),
                 C("Kind", 13, "in", "DocKind", req=True), C("Location", 36, req=True), C("Version", 7, "in", "text"),
                 C("FromTo", 22), C("LinkedTask", 10, "in", "task"), C("WhatItIs", 44), C("Reuse", 7, "in", "YN")],
         fx=[C("Open", 7, "fx", '=IF([Location]="","",IF(LEN([Location])>255,"link too long",HYPERLINK([Location],"open")))'),
             C("FileKey", 12, "fx", f'=IF(AND(ISNUMBER([Date]),{PICK}<>"",[FileNo]={PICK}),-([Date]*10000+ROW()),"")', "0")],
         custom=[]),

    dict(name="Activities", prefix="act", rows=900, idp="ACT",   # the whole record travels: training credits and relationships span years
         carry='=IF([USED],"Y","")',
         inputs=[C("Date", 11, "in", "date", req=True), C("Kind", 20, "in", "ActivityKind", req=True),
                 C("Type", 18, "in", "ActivityType", req=True), C("What", 34, req=True), C("Person", 22),
                 C("Organisation", 24), C("Relationship", 14, "in", "Relationship"), C("Outcome", 34),
                 C("Hours", 7, "in", "hours"), C("CreditHours", 8, "in", "hours"), C("ResponsibilityHours", 9, "in", "hours"),
                 C("Reported", 8, "in", "YN"), C("FollowUp", 30), C("FollowUpDate", 11, "in", "date"),
                 C("Status", 8, "in", "ActivityStatus", req=True), C("Competency", 24, "in", "Competency"),
                 C("EvidenceLink", 30), C("FileNo", 14, "in", "text"), C("Notes", 26)],
         fx=[C("CreditYear", 9, "fx", '=IF(ISNUMBER([Date]),YEAR([Date])-IF(MONTH([Date])<cfg_CPDYearStartMonth,1,0),"")', "0"),
             C("FollowKey", 9, "fx", f'=IF(AND([Status]="Open",[FollowUp]<>""),IF(ISNUMBER([FollowUpDate]),[FollowUpDate],{UNDATED})+ROW()/100000,"")', "0.00000"),   # open follow-ups, soonest first
             C("Alert", 17, "fx", f'=IF([Status]<>"Open","",IF([FollowUp]="","",IF(NOT(ISNUMBER([FollowUpDate])),"No follow-up date",IF([FollowUpDate]<{T},"Follow-up overdue",IF([FollowUpDate]-{T}<=cfg_DueSoonDays,"Follow-up due","")))))')],
         custom=[('AND(ISNUMBER([ResponsibilityHours]),N([ResponsibilityHours])>N([CreditHours]))', "Responsibility exceeds credit")]),

    dict(name="Career", prefix="car", rows=600, idp="CR", carry='=IF([USED],"Y","")',   # a career record is multi-year: every row travels
         inputs=[C("Date", 11, "in", "date", req=True), C("Kind", 13, "in", "CareerKind", req=True), C("From", 20),
                 C("FileNo", 14, "in", "text"), C("What", 50, req=True), C("MyRole", 9, "in", "WinRole"),
                 C("Impact", 36), C("Competency", 24, "in", "Competency"), C("ActionTaken", 36),
                 C("FollowUpDate", 11, "in", "date"), C("Status", 9, "in", "CareerStatus", req=True), C("EvidenceLink", 32)],
         fx=[C("Alert", 17, "fx", f'=IF(NOT([USED]),"",IF([Kind]="Win",IF([EvidenceLink]="","No evidence",""),IF(OR([Status]<>"Open",[Kind]="Praise"),"",IF(ISNUMBER([FollowUpDate]),IF([FollowUpDate]<{T},"Follow-up overdue",IF([FollowUpDate]-{T}<=cfg_DueSoonDays,"Follow-up due","")),IF(AND(ISNUMBER([Date]),{T}-N([Date])>30),"Act on this","")))))'),
             C("RecentKey", 12, "fx", '=IF(AND([USED],ISNUMBER([Date])),-([Date]*10000+ROW()),"")', "0")],   # wins and feedback, latest first
         custom=[]),

    dict(name="ChangeLog", prefix="cl", rows=2500, idp="X", carry=None,
         inputs=[C("Date", 11, "in", "date", req=True), C("Routine", 12, "in", "Routine"), C("Summary", 60, req=True),
                 C("Records", 30), C("Sources", 36), C("Before", 50)],
         fx=[C("PastDate", 11, "fx", f'=IF(AND(ISNUMBER([Date]),[Date]<{T}),[Date],0)', "yyyy-mm-dd;;;@")], custom=[]),
]
TABLE = {s["name"]: s for s in TABLES}
FLAG_COLS = ("Check", "Alert", "Flag", "Hygiene", "Idle")
AMBER = ("Due soon", "Follow-up due", "No due")
INPUT_TIPS = {
    "RowNo": "Type this row's own number (shown at the left edge). Sorting by RowNo restores the table.",
    "FileNo": "The firm's file number, exactly as the firm writes it: client number, hyphen, file number (Intapp calls it the matter number). GENERAL or ADMIN where the table allows it.",
    "IntappActivity": "Intapp's activity code and name as shown, for example: 123 SAMPLE internal training.",
    "Category": "From the Category table on Settings.",
    "Kind": "Court date, Hearing or event, Filing or service deadline, Closing or contract deadline and Undertaking rows need the reply 'confirm' to change.",
    "Docketed": "Y only once the date is entered in your firm's docket or diary.",
    "IntappStatus": "Void removes an entry from every total without clearing the row. Needs 'confirm'.",
    "Before": "Old values of overwritten cells, as Sheet!Cell=value; read by undo.",
}


def finish_cols(spec, n):
    """n: the table's place in TABLES, counted from 1 (its line in Settings > Tables, which holds its NextRow)."""
    cols = []
    if spec["idp"]:
        cols.append(C(ID_NAMES[spec["name"]], 11, "id"))
    cols += spec["inputs"]
    if spec["carry"] and spec["name"] != "Files":
        cols.append(C("PriorID", 11, "in", "text"))
    cols.append(C("RowNo", 7, "in", "int", req=True))
    cols += spec["fx"]
    if spec["carry"]:
        cols.append(C("CarryNext", 8, "fx", spec["carry"]))
        # Position in the export block. Year end: the rows marked CarryNext, packed. Version move: every row down to the
        # last one used, in place, so each row keeps its row number and with it its ID (Files: below its ADMIN row).
        top = 2 if spec["name"] == "Files" else 1
        cols.append(C("ExportRank", 8, "fx", f'=IF({MOVE},IF(AND(ROW()>{top},ROW()<INDEX(ids_NextRow,{n})),ROW()-{top},""),'
                                             'IF([CarryNext]="Y",COUNTIF([$CarryNext]:[CarryNext],"Y"),""))', "0"))
    cols.append(C("Check", 24, "fx", "CHECK"))
    return cols


for _n, _s in enumerate(TABLES, start=1):
    _s["cols"] = finish_cols(_s, _n)
    _s["letters"] = {c["h"]: get_column_letter(i + 1) for i, c in enumerate(_s["cols"])}
    _ins = [c["h"] for c in _s["cols"] if c["kind"] == "in"]
    _s["first_in_name"] = _ins[0]
    _s["first_in"], _s["rowno"] = _s["letters"][_ins[0]], _s["letters"]["RowNo"]
    _s["id_col"] = _s["cols"][0]["h"] if _s["idp"] else None


def check_template(spec):
    moved = [('AND(ISNUMBER([RowNo]),[RowNo]<>ROW())', "MOVED")]
    types, missing, refs = [], [], []
    for c in spec["cols"]:
        if c["kind"] != "in":
            continue
        h, v = c["h"], c["v"]
        if c["req"]:
            missing.append((f'[{h}]=""', f"Missing {h}"))
        if v == "date":
            types.append((f'AND([{h}]<>"",OR(NOT(ISNUMBER([{h}])),N([{h}])<DATE(2000,1,1),N([{h}])>DATE(2100,12,31)))', f"Bad date {h}"))
        elif v in ("num", "hours", "int"):
            types.append((f'AND([{h}]<>"",NOT(ISNUMBER([{h}])))', f"Bad number {h}"))
        elif v == "file":
            refs.append((f'AND([{h}]<>"",COUNTIF(fil_FileNo,{esc(f"[{h}]")})=0)', "Unknown file"))
        elif v == "file_opt":
            refs.append((f'AND([{h}]<>"",[{h}]<>"GENERAL",COUNTIF(fil_FileNo,{esc(f"[{h}]")})=0)', "Unknown file"))
        elif v == "task":
            refs.append((f'AND([{h}]<>"",COUNTIF(tsk_TaskID,{esc(f"[{h}]")})=0)', f"Unknown task {h}"))
        elif v in LISTS or v == "Category":
            refs.append((f'AND([{h}]<>"",COUNTIF(lst_{v},{esc(f"[{h}]")})=0)', f"Bad {h}"))
    conds = moved + types + missing + refs + spec["custom"]
    expr = '""'
    for cond, msg in reversed(conds):
        expr = f'IF({cond},"{msg}",{expr})'
    return f'=IF(NOT([USED]),"",{expr})'


def render(tpl, spec, r):
    s = tpl.replace("[USED]", f'COUNTA({spec["first_in"]}{r}:{spec["rowno"]}{r})>0')
    s = re.sub(r"\[\$(\w+)\]", lambda m: f'${spec["letters"][m.group(1)]}$2', s)
    return re.sub(r"\[(\w+)\]", lambda m: f'{spec["letters"][m.group(1)]}{r}', s)
