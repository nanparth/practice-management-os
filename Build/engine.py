"""Engine-room sheets: the data tables, Settings, Numbers and Rules (whose text cells read the Updates sheet, updates.py).

Nothing here is meant to be read by the user day to day; the front pages (pages.py) show it.
Every derived value is an Excel formula. Copilot quotes Numbers and never recalculates it.
"""
from datetime import date

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

import content as K
import updates
from samples import ACTIVITY_MAP, ADMIN_ROW, FIXTURE_ROWS, HOUSE_NOTES, M1, M3, REPORT_CHECK, SAMPLES, TIME_CHECK
from schema import (DOCKET, CAT_BANNED, CAT_HEADERS, CAT_ROWS, CATEGORIES, DATE_FMT, HOL_ROWS, HOLIDAYS, INPUT_TIPS, KIND_YEAR, LIST_ROWS, LISTS,
                    MAP_HEADERS, MAP_ROWS, MONTH_ROWS, NO_DUE, SAMPLE_TODAY, TABLE, TABLES, TIMECHECK_HEADERS, TIMECHECK_ROWS,
                    check_template, render)
from style import (BODY_FX, F_BASE, F_BOLD, F_NOTE, F_SEC, F_TITLE, FLAG_RED, FONT, GREY, RED, SECTION, UNLOCK,
                   WRAP, add_flag_formatting, hdr, must, protect)

SETTINGS = "Settings"
TIMECHECK = "TimeCheck"
MONTHS_COL = 16   # Months block starts in column P of Settings
LISTS_COL = 27    # Lists block starts in column AA of Settings
HOUSE_NOTE_ROWS = 5   # Settings > HouseNote1 to HouseNote5: the owner's preferences, read with the start line
COMPETENCY_ROWS = 12  # Numbers > Wins by competency: one line for each of the first twelve values of the Competency list
COMPETENCY_TAG = "Wins: "   # what each of those lines' labels starts with
OWNER_DEFAULT = "XX"        # Settings > Owner as built, until setup 1 writes your initials
# The general settings, in sheet order (row 3 down). A rollover carries the white cells from CARRY_FIRST to CARRY_LAST as
# one range: NEVER_CARRIED keeps this workbook's value, and MOVE_ONLY is taken from the old workbook only in a version move.
# RolloverKind and TodayOverride sit below that range, so they are never carried either.
SETTING_KEYS = (["SchemaVersion", "BuildDate", "Owner", "WorkbookStatus", "FYCode", "MonthlyBillableTarget", "WeeklyTargetOverride",
                 "FiscalYearStartMonth", "ReviewMonth", "HistoryStart", "CPDYearStartMonth", "CPDRequiredHours", "CPDRequiredResponsibility",
                 "DueSoonDays", "CourtSoonDays", "CushionDays", "StaleReviewDays", "WaitingStaleDays", "DormantDays", "BudgetAlert",
                 "CapacityWarnPct", "IntappFirmClient", "MailFolders", "DocumentPlaces", "ReachMail", "ReachCalendar", "ReachDocuments",
                 "ReachTested"] + [f"HouseNote{i}" for i in range(1, HOUSE_NOTE_ROWS + 1)]
                + ["RolloverKind", "TodayOverride", "Today", "MonthStart", "MonthEnd", "WeekStart", "FYStart", "CPDYearNow", "QuarterStart",
                   "MonthIdx", "LastLogDate", "NumbersFormulas", "ExpectedNumbersFormulas", "ExpectedSettingsFormulas"])
CARRY_FIRST, CARRY_LAST = "Owner", f"HouseNote{HOUSE_NOTE_ROWS}"
NEVER_CARRIED = ("WorkbookStatus",)
MOVE_ONLY = ("FYCode", "HistoryStart")


def settings_layout():
    """Where each block of the Settings sheet sits: read by build_settings and by the rollover's settings band and landing.
    Row pairs are (first, last) data rows; a block's headings are in the row above."""
    cat = (len(SETTING_KEYS) + 6, len(SETTING_KEYS) + 5 + CAT_ROWS)
    amap = (cat[1] + 4, cat[1] + 3 + MAP_ROWS)
    tables_last = 2 + len(TABLES)
    return dict(keys={k: 3 + i for i, k in enumerate(SETTING_KEYS)}, cat=cat, map=amap, tables_last=tables_last,
                hol=(tables_last + 5, tables_last + 4 + HOL_ROWS), months=(3, MONTH_ROWS + 2), lists=(3, LIST_ROWS + 2),
                mon_cols={h: get_column_letter(MONTHS_COL + i) for i, (h, _, _) in enumerate(MONTH_FX)},
                list_cols={k: get_column_letter(LISTS_COL + j) for j, k in enumerate(LISTS)})


def filled(blk):
    """How many cells of a one-column block hold something. A blank pasted as a value is empty text in Excel: it is not counted."""
    return f'COUNTIF({blk},"?*")+COUNT({blk})'


def table_validation(c):
    v = c["v"]
    if v == "date":
        return DataValidation(type="date", operator="between", formula1="DATE(2000,1,1)", formula2="DATE(2100,12,31)",
                              allow_blank=True, showErrorMessage=True, error="Enter a real date (yyyy-mm-dd).")
    if v in ("num", "hours"):
        return DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                              showErrorMessage=True, error="Enter a number.")
    if v == "int":
        return DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                              showErrorMessage=True, error="Enter a whole number.")
    if v in ("file", "file_opt"):
        return DataValidation(type="list", formula1="=lst_FilePick", allow_blank=True, showErrorMessage=False)
    if v in LISTS or v == "Category":
        return DataValidation(type="list", formula1=f"=lst_{v}", allow_blank=True, showErrorMessage=True,
                              errorTitle="Not in list", error="Pick a value from the list (lists on Settings).")
    return None


def build_tables(wb, add_name, mode):
    with_rows = mode in ("sample", "fixture")
    for spec in TABLES:
        name, prefix, nrows, cols, letters = spec["name"], spec["prefix"], spec["rows"], spec["cols"], spec["letters"]
        ws = wb.create_sheet(name)
        ws.sheet_properties.tabColor = GREY
        check_tpl = check_template(spec)
        id_tpl = f'=IF([USED],"{spec["idp"]}"&cfg_FYCode&"-"&TEXT(ROW()-1,"0000"),"")' if spec["idp"] else None
        for i, c in enumerate(cols):
            hdr(ws.cell(row=1, column=i + 1, value=c["h"]), fx=c["kind"] != "in")
            ws.column_dimensions[letters[c["h"]]].width = c["w"]
        ws.row_dimensions[1].height = 30
        rows = list(SAMPLES.get(name, [])) if with_rows else ([ADMIN_ROW] if name == "Files" else [])
        if mode == "fixture":
            # the fixture keeps the sample as it was before 4.0 added the transactional file, so its bad rows stay where its checks expect them
            rows = [x for x in rows if x.get("FileNo") != M3] + FIXTURE_ROWS.get(name, [])
        for r in range(2, nrows + 2):
            data = rows[r - 2] if r - 2 < len(rows) else None
            for i, c in enumerate(cols):
                cell = ws.cell(row=r, column=i + 1)
                cell.font = F_BASE
                if c["kind"] == "id":
                    cell.value, cell.fill = render(id_tpl, spec, r), BODY_FX
                elif c["kind"] == "fx":
                    cell.value, cell.fill = render(check_tpl if c["v"] == "CHECK" else c["v"], spec, r), BODY_FX
                else:
                    cell.protection = UNLOCK
                    if data is not None:
                        if c["h"] == "RowNo":
                            cell.value = data.get("RowNo", r)
                        elif c["h"] in data:
                            cell.value = data[c["h"]]
                if c["fmt"]:
                    cell.number_format = c["fmt"]
                if data is not None and c["kind"] == "in" and isinstance(data.get(c["h"]), int) and c["v"] == "date":
                    cell.number_format = "General"  # fixture: a yyyymmdd number typed into a date column
        for c in cols:
            lt = letters[c["h"]]
            add_name(f"{prefix}_{c['h']}", f"'{name}'!${lt}$2:${lt}${nrows + 1}")
            if c["kind"] != "in":
                continue
            dv = table_validation(c) if c["v"] else None
            tip = INPUT_TIPS.get(c["h"])
            if dv is None and tip:
                dv = DataValidation(type="custom", formula1="TRUE", allow_blank=True)
            if dv is None:
                continue
            if tip:
                dv.prompt, dv.promptTitle, dv.showInputMessage = tip, c["h"], True
            dv.add(f"{lt}2:{lt}{nrows + 1}")
            ws.add_data_validation(dv)
        add_flag_formatting(ws, letters, nrows)
        t = Table(displayName=f"tbl{name}", ref=f"A1:{get_column_letter(len(cols))}{nrows + 1}")
        t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False)
        ws.add_table(t)
        ws.freeze_panes = "B2" if name == "Files" else "C2"
        protect(ws)
    m = TABLE["Files"]
    a = m["letters"]["FileNo"]
    blk = f"'Files'!${a}$2:${a}${m['rows'] + 1}"
    add_name("lst_FilePick", f"'Files'!${a}$2:INDEX({blk},MAX(1,COUNTA({blk})))")
    lab = m["letters"]["FileLabel"]   # the File view picker's list: one "number, short name" label per file row, no trailing blanks
    add_name("lst_FileLabel", f"'Files'!${lab}$2:INDEX('Files'!${lab}$2:${lab}${m['rows'] + 1},MAX(1,COUNTA({blk})))")

    if mode == "fixture":
        sp = TABLE["Contacts"]  # a row written below the Contacts table
        ws = wb["Contacts"]
        ws.cell(row=sp["rows"] + 2, column=2, value=M1)
        ws.cell(row=sp["rows"] + 2, column=3, value="Row outside table")


def history_start(mode, today):
    """HistoryStart as built: the sample's fixed date, else the first day of the build month."""
    return date(2026, 9, 1) if mode in ("sample", "fixture") else date(today.year, today.month, 1)


def over_cap(fy_start, before):
    """Hours beyond a category's YearlyCap, summed over capped categories that count toward target, for time
    dated from fy_start up to (not including) before. One SUMIFS per category row, inside SUMPRODUCT."""
    cum = f'SUMIFS(tl_NetHours,tl_Category,cat_Category,tl_Date,">="&{fy_start},tl_Date,"<"&{before})'
    over = f'--(cat_Counts="Y"),--ISNUMBER(cat_Cap),--({cum}>cat_Cap)'
    # the caps are subtracted as a range of their own: a cap cell holding empty text (a blank pasted as a value) then counts
    # as no cap, where arithmetic on it would turn the whole sum into an error
    return f'(SUMPRODUCT({over},{cum})-SUMPRODUCT({over},cat_Cap))'


def build_settings(wb, add_name, mode, today):
    with_rows = mode in ("sample", "fixture")
    cfg = wb.create_sheet(SETTINGS)
    cfg.sheet_properties.tabColor = GREY
    for col, w in zip("ABCDEFGHIJKLMNO", [26, 30, 54, 10, 14, 8, 10, 9, 11, 7, 9, 8, 7, 8, 3]):
        cfg.column_dimensions[col].width = w
    hist = history_start(mode, today)
    fy = f"{today.year % 100:02d}"
    lay = settings_layout()
    settings = [  # (key, value, kind, validation, note)
        ("SchemaVersion", K.VERSION, "fx", None, "Set by the build."),
        ("BuildDate", date.today(), "fx", None, "Date this workbook was generated."),
        ("Owner", OWNER_DEFAULT, "in", None, "Your initials."),
        ("WorkbookStatus", "Live", "in", "WorkbookStatus", "Live or Closed. Closed: Copilot writes nothing."),
        ("FYCode", fy, "in", "fycode", "Two digits of the fiscal year this workbook covers. Appears in every ID."),
        ("MonthlyBillableTarget", 140, "in", "num", "Hours counted to target per month."),
        ("WeeklyTargetOverride", None, "in", "num", "Blank = monthly target pro-rated by this month's working days."),
        ("FiscalYearStartMonth", 1, "in", "month", "1 to 12."),
        ("ReviewMonth", 12, "in", "month", "Month of your annual review, 1 to 12."),
        ("HistoryStart", hist, "in", "date", "First month on the Months table (column P) and first day on the TimeCheck sheet. The fiscal year target on Today counts from its month."),
        ("CPDYearStartMonth", 1, "in", "month", "Month your regulator's credit year starts. Set to your regulator's rule."),
        ("CPDRequiredHours", 12 if with_rows else None, "in", "num", "Set to your regulator's rule (the sample workbook holds a sample value only)."),
        ("CPDRequiredResponsibility", 2 if with_rows else None, "in", "num", "Professional-responsibility hours within that total, if any. Set to your regulator's rule (sample value only)."),
        ("DueSoonDays", 3, "in", "whole", "To-do and follow-up 'due soon' window, calendar days."),
        ("CourtSoonDays", 14, "in", "whole", "'Due soon' window for hard dates (court dates, hearings, filing and closing deadlines, undertakings, hard to-dos), calendar days."),
        ("CushionDays", 2, "in", "whole", "Working-day cushion before a hard date: WorkBy, the start-by date on the Today page."),
        ("StaleReviewDays", 14, "in", "whole", "Active file flagged if not reviewed in this many days."),
        ("WaitingStaleDays", 7, "in", "whole", "Waiting task flagged after this many days."),
        ("DormantDays", 21, "in", "whole", "Active file flagged Dormant after this many days without activity."),
        ("BudgetAlert", 0.8, "in", "pct", "File alert when hours reach this share of BudgetHours."),
        ("CapacityWarnPct", 0.1, "in", "pct", "friday warns when a table has less than this share of rows left."),
        ("IntappFirmClient", "900000" if with_rows else None, "in", "text", "The client number Intapp shows for firm, non-client time. Time on it goes to ADMIN."),
        ("MailFolders", "Current Files > client > file" if with_rows else None, "in", None, "Where file mail lives in Outlook, in your own words. Copilot searches there first."),
        ("DocumentPlaces", "SharePoint > Litigation > client > file" if with_rows else None, "in", None, "Where file documents live: the site, library or folder. Copilot searches there first."),
        ("ReachMail", "Directed only" if with_rows else "Not tested", "in", "Reach", "What Copilot in Excel could do with your mail when last tested (gate test G10)."),
        ("ReachCalendar", "Broad" if with_rows else "Not tested", "in", "Reach", "The same, for your calendar."),
        ("ReachDocuments", "Directed only" if with_rows else "Not tested", "in", "Reach", "The same, for OneDrive and SharePoint documents."),
        ("ReachTested", SAMPLE_TODAY if with_rows else None, "in", "date", "Date reach was last tested. Test again after Copilot is updated."),
        *[(f"HouseNote{i}", HOUSE_NOTES[i - 1] if with_rows and i <= len(HOUSE_NOTES) else None, "in", "text",
           "House notes 1 to 5: your preferences, one per line. Copilot reads them with the start line; they never override a rule." if i == 1
           else "House note: one preference.") for i in range(1, HOUSE_NOTE_ROWS + 1)],
        ("RolloverKind", KIND_YEAR, "in", "RolloverKind", "What rollover puts in the export block. Year end: open work. Version move: every row and the year's time entries, for moving to a new version mid-year."),
        ("TodayOverride", SAMPLE_TODAY if with_rows else None, "in", "date", "Blank in daily use. Set to the fiscal year's last day when closing a year's workbook; the sample workbook fixes its date here."),
        ("Today", "=IF(ISNUMBER(cfg_TodayOverride),cfg_TodayOverride,TODAY())", "fx", None, "Every formula reads this date."),
        ("MonthStart", "=DATE(YEAR(cfg_Today),MONTH(cfg_Today),1)", "fx", None, ""),
        ("MonthEnd", "=EOMONTH(cfg_MonthStart,0)", "fx", None, ""),
        ("WeekStart", "=cfg_Today-WEEKDAY(cfg_Today,2)+1", "fx", None, "Monday of the current week."),
        ("FYStart", "=DATE(YEAR(cfg_Today)-IF(MONTH(cfg_Today)<cfg_FiscalYearStartMonth,1,0),cfg_FiscalYearStartMonth,1)", "fx", None, "Start of the current fiscal year."),
        ("CPDYearNow", "=YEAR(cfg_Today)-IF(MONTH(cfg_Today)<cfg_CPDYearStartMonth,1,0)", "fx", None, "Current credit year (the year it starts in)."),
        ("QuarterStart", "=DATE(YEAR(cfg_Today),INT((MONTH(cfg_Today)-1)/3)*3+1,1)", "fx", None, "Start of the calendar quarter."),
        ("MonthIdx", "=IFERROR(MATCH(cfg_MonthStart,mon_Month,0),0)", "fx", None, "Row of this month on Months (0 = not covered)."),
        ("LastLogDate", '=IFERROR(1/(1/MAX(cl_PastDate)),"")', "fx", None, "Last ChangeLog date before today."),
        ("NumbersFormulas", "=SUMPRODUCT(0+_xlfn.ISFORMULA(num_TamperA))+SUMPRODUCT(0+_xlfn.ISFORMULA(num_TamperB))", "fx", None, "Tamper check: formula cells now on Numbers."),
        ("ExpectedNumbersFormulas", 0, "fx", None, "Tamper check: formula cells on Numbers when built. Set by the build."),
        ("ExpectedSettingsFormulas", 0, "fx", None, "Tamper check: formula cells on this sheet when built. Set by the build."),
    ]
    # every setting that holds a date carries the date format itself, so a value written without a format still shows a date
    date_keys = {"BuildDate", "HistoryStart", "TodayOverride", "Today", "MonthStart", "MonthEnd", "WeekStart",
                 "FYStart", "QuarterStart", "LastLogDate", "ReachTested"}
    must(date_keys >= {k for k, _, _, val, _ in settings if val == "date"}, "a date setting has no date format")
    must([k for k, *_ in settings] == SETTING_KEYS, "engine.SETTING_KEYS must list the general settings in sheet order")
    cfg["A1"] = "General settings"
    cfg["A1"].font = F_SEC
    for j, h in enumerate(["Setting", "Value", "Notes"]):
        hdr(cfg.cell(row=2, column=1 + j, value=h))
    for i, (k, v, kind, val, note) in enumerate(settings, start=3):
        cfg.cell(row=i, column=1, value=k).font = F_BOLD
        vc = cfg.cell(row=i, column=2, value=v)
        vc.font = F_BASE
        if kind == "fx":
            vc.fill = BODY_FX
        else:
            vc.protection = UNLOCK
        if k in date_keys:
            vc.number_format = DATE_FMT
        elif val == "pct":
            vc.number_format = "0%"
        elif val in ("fycode", "text"):
            vc.number_format = "@"
        cfg.cell(row=i, column=3, value=note).font = F_NOTE
        add_name(f"cfg_{k}", f"'{SETTINGS}'!$B${i}")
        if val and val != "text":
            dv = {"WorkbookStatus": DataValidation(type="list", formula1="=lst_WorkbookStatus", allow_blank=False),
                  "Reach": DataValidation(type="list", formula1="=lst_Reach", allow_blank=False),
                  "RolloverKind": DataValidation(type="list", formula1="=lst_RolloverKind", allow_blank=False),
                  "fycode": DataValidation(type="textLength", operator="equal", formula1="2"),
                  "num": DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True),
                  "month": DataValidation(type="whole", operator="between", formula1="1", formula2="12"),
                  "date": DataValidation(type="date", operator="between", formula1="DATE(2000,1,1)", formula2="DATE(2100,12,31)", allow_blank=True),
                  "whole": DataValidation(type="whole", operator="between", formula1="0", formula2="365"),
                  "pct": DataValidation(type="decimal", operator="between", formula1="0", formula2="1")}[val]
            dv.showErrorMessage, dv.error = True, "See the note beside this setting."
            dv.add(f"B{i}")
            cfg.add_data_validation(dv)
    num_keys = ["MonthlyBillableTarget", "FiscalYearStartMonth", "ReviewMonth", "HistoryStart", "CPDYearStartMonth",
                "DueSoonDays", "CourtSoonDays", "CushionDays", "StaleReviewDays",
                "WaitingStaleDays", "DormantDays", "BudgetAlert", "CapacityWarnPct"]

    # category table
    r0 = len(settings) + 5
    cfg.cell(row=r0 - 1, column=1, value="Category table. YearlyCap: the most hours in a fiscal year that count toward target (blank = no cap). To change a credit rule going forward, add a new category; editing one rewrites past months.").font = F_SEC
    for j, h in enumerate(CAT_HEADERS):
        hdr(cfg.cell(row=r0, column=1 + j, value=h))
    for i in range(CAT_ROWS):
        rr_ = r0 + 1 + i
        for j in range(len(CAT_HEADERS)):
            c = cfg.cell(row=rr_, column=1 + j, value=CATEGORIES[i][j] if i < len(CATEGORIES) else None)
            c.font, c.protection = F_BASE, UNLOCK
        cfg.cell(row=rr_, column=4).number_format = "0.0"
    a, b = r0 + 1, r0 + CAT_ROWS
    must((a, b) == lay["cat"], "settings_layout() and build_settings disagree on the Category table rows")
    add_name("cat_Category", f"'{SETTINGS}'!$A${a}:$A${b}")
    add_name("cat_Billable", f"'{SETTINGS}'!$B${a}:$B${b}")
    add_name("cat_Counts", f"'{SETTINGS}'!$C${a}:$C${b}")
    add_name("cat_Cap", f"'{SETTINGS}'!$D${a}:$D${b}")
    cap = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                         showErrorMessage=True, error="Hours per fiscal year, or blank for no cap.")
    cap.add(f"D{a}:D{b}")
    cfg.add_data_validation(cap)
    no_wild = DataValidation(type="custom", formula1="AND(" + ",".join(f'ISERROR(FIND("{ch}",A{a}))' for ch in CAT_BANNED) + ")",
                             allow_blank=True, showErrorMessage=True, errorTitle="Category name",
                             error="A category name cannot contain *, ? or ~.")
    no_wild.add(f"A{a}:A{b}")
    cfg.add_data_validation(no_wild)
    blk = f"'{SETTINGS}'!$A${a}:$A${b}"
    add_name("lst_Category", f"'{SETTINGS}'!$A${a}:INDEX({blk},MAX(1,{filled(blk)}))")
    yn = DataValidation(type="list", formula1="=lst_YN", allow_blank=True)
    yn.add(f"B{a}:C{b}")
    cfg.add_data_validation(yn)

    # Intapp activity map: which Category each Intapp non-billable activity code is logged under (read by TIME)
    m0 = b + 3
    cfg.cell(row=m0 - 1, column=1, value="Intapp activity map: the Category for each Intapp non-billable activity code. The time card reads it; one row per code.").font = F_SEC
    for j, h in enumerate(MAP_HEADERS):
        hdr(cfg.cell(row=m0, column=1 + j, value=h))
    map_rows = ACTIVITY_MAP if with_rows else []
    for i in range(MAP_ROWS):
        for j in range(len(MAP_HEADERS)):
            c = cfg.cell(row=m0 + 1 + i, column=1 + j, value=map_rows[i][j] if i < len(map_rows) else None)
            c.font, c.protection = F_BASE, UNLOCK
            if j < 2:
                c.number_format = "@"
    ma, mb = m0 + 1, m0 + MAP_ROWS
    must((ma, mb) == lay["map"], "settings_layout() and build_settings disagree on the activity map rows")
    for nm, col in zip(("map_Code", "map_Name", "map_Category"), "ABC"):
        add_name(nm, f"'{SETTINGS}'!${col}${ma}:${col}${mb}")
    mc = DataValidation(type="list", formula1="=lst_Category", allow_blank=True, showErrorMessage=True,
                        errorTitle="Not in list", error="Pick a category from the Category table above.")
    mc.add(f"C{ma}:C{mb}")
    cfg.add_data_validation(mc)

    # tables block
    cfg["E1"] = "Tables"
    cfg["E1"].font = F_SEC
    for j, h in enumerate(["Table", "Prefix", "FirstInput", "NextRow", "NextID", "Used", "Capacity", "% left", "Blank", "Outside"]):
        hdr(cfg.cell(row=2, column=5 + j, value=h), fx=j >= 3)
    for i, spec in enumerate(TABLES, start=3):
        p = spec["prefix"]
        if spec["idp"]:
            idr = f"{p}_{spec['id_col']}"
            used = f'COUNTIF({idr},"?*")'
            nextrow = f'IFERROR(LOOKUP(2,1/({idr}<>""),ROW({idr}))+1,2)'
        else:
            used = f"SUMPRODUCT(--(LEN({p}_FileNo&{p}_ShortName&{p}_RowNo)>0))"
            nextrow = f'IFERROR(LOOKUP(2,1/(LEN({p}_FileNo&{p}_ShortName&{p}_RowNo)>0),ROW({p}_FileNo))+1,2)'
        first = spec["first_in"]
        vals = [spec["name"], spec["idp"] or "(firm no.)", first, f"={nextrow}",
                f'=F{i}&cfg_FYCode&"-"&TEXT(H{i}-1,"0000")' if spec["idp"] else "use firm no.",
                f"={used}", f"=ROWS({p}_RowNo)", f"=(K{i}-(H{i}-2))/K{i}", f"=(H{i}-2)-J{i}",
                f"=COUNTA({spec['name']}!{first}:{first})-1-COUNTA({p}_{spec['first_in_name']})"]
        for j, v in enumerate(vals):
            cell = cfg.cell(row=i, column=5 + j, value=v)
            cell.font = F_BOLD if j in (0, 4) else F_BASE
            if j >= 3:
                cell.fill = BODY_FX
            if j == 7:
                cell.number_format = "0%"
    last = 2 + len(TABLES)
    must(last == lay["tables_last"], "settings_layout() and build_settings disagree on the Tables block")
    for nm, col in (("ids_NextRow", "H"), ("ids_Used", "J"), ("ids_PctLeft", "L"), ("ids_Blank", "M"), ("ids_Outside", "N")):
        add_name(nm, f"'{SETTINGS}'!${col}$3:${col}${last}")
    cfg.cell(row=last + 1, column=5, value="NextRow: where the next new row goes. NextID: the ID it will show. FirstInput: first column to copy at rollover (through RowNo). Blank and Outside should be 0.").font = F_NOTE

    # holidays
    h0 = last + 4
    must((h0 + 1, h0 + HOL_ROWS) == lay["hol"], "settings_layout() and build_settings disagree on the holiday rows")
    own_holidays = HOLIDAYS if with_rows else []   # a working workbook starts with none: setup lists the user's own
    cfg.cell(row=h0 - 1, column=5, value="Holidays (sample dates only; replace with your firm's calendar)" if with_rows else
             "Holidays: none listed yet, so every weekday counts as a working day. Type setup 1: Copilot lists yours for you to confirm.").font = F_SEC
    hdr(cfg.cell(row=h0, column=5, value="Date"))
    hdr(cfg.cell(row=h0, column=6, value="Name"))
    for i in range(HOL_ROWS):
        rr_ = h0 + 1 + i
        if i < len(own_holidays):
            cfg.cell(row=rr_, column=5, value=date.fromisoformat(own_holidays[i][0]))
            cfg.cell(row=rr_, column=6, value=own_holidays[i][1])
        for col in (5, 6):
            c = cfg.cell(row=rr_, column=col)
            c.font, c.protection = F_BASE, UNLOCK
        cfg.cell(row=rr_, column=5).number_format = DATE_FMT
    if mode == "fixture":
        cfg.cell(row=h0 + 1 + len(HOLIDAYS), column=5, value="2026-12-31")
    add_name("Holidays", f"'{SETTINGS}'!$E${h0 + 1}:$E${h0 + HOL_ROWS}")
    dv = DataValidation(type="date", operator="between", formula1="DATE(2000,1,1)", formula2="DATE(2100,12,31)",
                        allow_blank=True, showErrorMessage=True, error="Enter a real date.")
    dv.add(f"E{h0 + 1}:E{h0 + HOL_ROWS}")
    cfg.add_data_validation(dv)

    build_months(cfg, add_name)
    build_lists(cfg, add_name)
    # tamper check covers only locked formula blocks, so a formula typed into a white input cell is not a tamper
    keys = [s[0] for s in settings]
    mon = lambda h: MONTHS_COL + [m[0] for m in MONTH_FX].index(h)  # noqa: E731
    boxes = [(2, keys.index("Today") + 3, 2, keys.index("NumbersFormulas") + 3),   # derived settings
             (8, 3, 14, last),                                                        # tables block NextRow..Outside
             (mon("Month"), 3, mon("Month"), MONTH_ROWS + 2),                         # months: Month
             (mon("WorkDays"), 3, mon("Entries"), MONTH_ROWS + 2)]                    # months: WorkDays..Entries
    for i, (c1, r1, c2, r2) in enumerate(boxes, start=1):
        add_name(f"set_Fx{i}", f"'{SETTINGS}'!${get_column_letter(c1)}${r1}:${get_column_letter(c2)}${r2}")
    cfg.freeze_panes = "A3"
    protect(cfg)
    return num_keys, boxes


MONTH_FX = [("Month", 10, "fx"), ("LeaveDays", 11, "in"), ("TargetOverride", 15, "in"), ("WorkDays", 11, "fx"),
            ("Target", 9, "fx"), ("Billable", 9, "fx"), ("Counted", 9, "fx"), ("NonBillable", 12, "fx"),
            ("Variance", 9, "fx"), ("Entries", 8, "fx")]


def build_months(ws, add_name):
    mcols = MONTH_FX
    L = {h: get_column_letter(MONTHS_COL + i) for i, (h, _, _) in enumerate(mcols)}
    ws.cell(row=1, column=MONTHS_COL, value="Months").font = F_SEC
    ws.cell(row=MONTH_ROWS + 4, column=MONTHS_COL, value="Months: one row per month from HistoryStart. White cells: leave days taken, and a target for that month if it differs. Counted leaves out hours beyond a category's YearlyCap.").font = F_NOTE
    for i, (h, w, kind) in enumerate(mcols):
        hdr(ws.cell(row=2, column=MONTHS_COL + i, value=h), fx=kind == "fx")
        ws.column_dimensions[L[h]].width = w
        add_name(f"mon_{h}", f"'{SETTINGS}'!${L[h]}$3:${L[h]}${MONTH_ROWS + 2}")
    for r in range(3, MONTH_ROWS + 3):
        mth = f"{L['Month']}{r}"
        fy = f"DATE(YEAR({mth})-IF(MONTH({mth})<cfg_FiscalYearStartMonth,1,0),cfg_FiscalYearStartMonth,1)"   # that month's fiscal year start
        f = {"Month": "=DATE(YEAR(cfg_HistoryStart),MONTH(cfg_HistoryStart),1)" if r == 3 else f"=EDATE({L['Month']}{r - 1},1)",
             "WorkDays": f"=MAX(0,NETWORKDAYS({L['Month']}{r},EOMONTH({L['Month']}{r},0),Holidays)-N({L['LeaveDays']}{r}))",
             "Target": f"=IF(ISNUMBER({L['TargetOverride']}{r}),{L['TargetOverride']}{r},N(cfg_MonthlyBillableTarget))",
             "Billable": f'=SUMIFS(tl_NetHours,tl_Month,{L["Month"]}{r},tl_Billable,"Y")',
             # counted hours stop growing once a capped category's fiscal-year total reaches its YearlyCap:
             # the month's own hours, less the month's growth in hours over cap (zero in the fiscal year's first month)
             "Counted": (f'=SUMIFS(tl_NetHours,tl_Month,{mth},tl_CountsToTarget,"Y")'
                         f'-IFERROR({over_cap(fy, f"EDATE({mth},1)")}-{over_cap(fy, mth)},0)'),
             "NonBillable": f'=SUMIFS(tl_NetHours,tl_Month,{L["Month"]}{r},tl_Billable,"N")',
             "Variance": f'=IF({L["Month"]}{r}>cfg_MonthStart,"",{L["Counted"]}{r}-{L["Target"]}{r})',
             "Entries": f'=COUNTIFS(tl_Month,{L["Month"]}{r},tl_NetHours,">0")'}
        for h, _, kind in mcols:
            cell = ws[f"{L[h]}{r}"]
            cell.font = F_BASE
            if h in f:
                cell.value, cell.fill = f[h], BODY_FX
            else:
                cell.protection = UNLOCK
            cell.number_format = {"Month": "yyyy-mm", "WorkDays": "0", "Entries": "0", "Variance": "+0.0;-0.0;0.0"}.get(h, "0.0")
    for h, dv in (("LeaveDays", DataValidation(type="decimal", operator="between", formula1="0", formula2="31", allow_blank=True, showErrorMessage=True, error="Leave days: a number from 0 to 31.")),
                  ("TargetOverride", DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True, showErrorMessage=True, error="Enter a number of hours."))):
        dv.add(f"{L[h]}3:{L[h]}{MONTH_ROWS + 2}")
        ws.add_data_validation(dv)


def build_lists(ws, add_name):
    ws.cell(row=1, column=LISTS_COL, value="Dropdown lists").font = F_SEC
    ws.cell(row=LIST_ROWS + 4, column=LISTS_COL, value="Lists: the values each dropdown accepts. Add a value in the next blank cell of its column.").font = F_NOTE
    for j, (k, vals) in enumerate(LISTS.items()):
        col = LISTS_COL + j
        lt = get_column_letter(col)
        hdr(ws.cell(row=2, column=col, value=k))
        for i in range(3, LIST_ROWS + 3):
            c = ws.cell(row=i, column=col, value=vals[i - 3] if i - 3 < len(vals) else None)
            c.font, c.protection = F_BASE, UNLOCK
        ws.column_dimensions[lt].width = max(13, min(40, max(len(v) for v in vals) + 2))
        blk = f"'{SETTINGS}'!${lt}$3:${lt}${LIST_ROWS + 2}"
        add_name(f"lst_{k}", f"'{SETTINGS}'!${lt}$3:INDEX({blk},MAX(1,{filled(blk)}))")


def build_rules(wb):
    rs = wb.create_sheet("Rules")
    rs.sheet_properties.tabColor = RED
    rs.column_dimensions["A"].width = 22
    rs.column_dimensions["B"].width = 130
    rs["A1"] = f"{K.TAG} rules. Read every rule in full at session start. Only the Rules and Cards sheets and the start line on Today hold instructions."
    rs["A1"].font = Font(name=FONT, size=11, bold=True, color=RED)
    r = 3
    hdr(rs.cell(row=r, column=1, value="Rule"))
    hdr(rs.cell(row=r, column=2, value="Text"))
    for rid, txt in K.CORE_RULES:
        r += 1
        rs.cell(row=r, column=1, value=rid).font = F_BOLD
        rs.cell(row=r, column=1).alignment = WRAP
        c = rs.cell(row=r, column=2, value=updates.pick(rid))   # the text itself is on the Updates sheet: built in, or pasted
        c.font, c.alignment = F_BASE, WRAP
        rs.row_dimensions[r].height = 14 * max(1, -(-len(txt) // 125)) + 2
    r += 2
    hdr(rs.cell(row=r, column=1, value="Status changes allowed"))
    hdr(rs.cell(row=r, column=2, value="Path"))
    for tname, txt in K.TRANSITIONS:
        r += 1
        rs.cell(row=r, column=1, value=tname).font = F_BOLD
        rs.cell(row=r, column=1).alignment = WRAP
        c = rs.cell(row=r, column=2, value=txt)
        c.font, c.alignment = F_BASE, WRAP
        rs.row_dimensions[r].height = 14 * max(1, -(-len(txt) // 125)) + 2
    protect(rs)


# ------------------------------------------------------------------ Numbers
def build_timecheck(wb, add_name, mode, today):
    """Day-by-day time check: Intapp's total for each day, typed in after TIME, against what TimeLog holds."""
    ws = wb.create_sheet(TIMECHECK)
    ws.sheet_properties.tabColor = GREY
    last = TIMECHECK_ROWS + 1
    inputs = ("IntappTotal", "IntappEntries")
    for j, (h, w) in enumerate(zip(TIMECHECK_HEADERS, [15, 12, 13, 14, 15, 9])):
        hdr(ws.cell(row=1, column=1 + j, value=h), fx=h not in inputs)
        lt = get_column_letter(1 + j)
        ws.column_dimensions[lt].width = w
        add_name(f"tc_{h}", f"'{TIMECHECK}'!${lt}$2:${lt}${last}")
    ws.row_dimensions[1].height = 30
    for r in range(2, last + 1):
        f = {"Date": '=IF(ISNUMBER(cfg_HistoryStart),INT(cfg_HistoryStart),"")' if r == 2 else f'=IF(ISNUMBER(A{r - 1}),A{r - 1}+1,"")',
             "WorkbookTotal": f'=IF(ISNUMBER(A{r}),SUMIFS(tl_NetHours,tl_Date,A{r}),"")',
             "WorkbookEntries": f'=IF(ISNUMBER(A{r}),COUNTIFS(tl_Date,A{r},tl_NetHours,">0"),"")',
             "Result": (f'=IF(B{r}="","",IF(NOT(AND(ISNUMBER(A{r}),ISNUMBER(B{r}))),"DIFF",'
                        f'IF(AND(ROUND(D{r}-B{r},2)=0,OR(C{r}="",E{r}=C{r})),"MATCH","DIFF")))')}
        for j, h in enumerate(TIMECHECK_HEADERS):
            cell = ws.cell(row=r, column=1 + j)
            cell.font = F_BASE
            if h in f:
                cell.value, cell.fill = f[h], BODY_FX
            else:
                cell.protection = UNLOCK
            cell.number_format = {"Date": "ddd yyyy-mm-dd", "IntappEntries": "0", "WorkbookEntries": "0", "Result": "@"}.get(h, "0.0")
    for col, dv in (("B", DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True, showErrorMessage=True, error="Enter Intapp's total hours for the day.")),
                    ("C", DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True, showErrorMessage=True, error="Enter Intapp's number of entries for the day."))):
        dv.add(f"{col}2:{col}{last}")
        ws.add_data_validation(dv)
    ws.conditional_formatting.add(f"A2:F{last}", FormulaRule(formula=['$F2="DIFF"'], fill=FLAG_RED))

    # report check: an Intapp report's own Total and Number of Entries against TimeLog for the report's dates
    ws.column_dimensions["G"].width = 3
    ws.column_dimensions["H"].width = 34
    ws.column_dimensions["I"].width = 13
    ws["H1"] = "Report check (after an Intapp report is imported)"
    for col in "HI":
        ws[f"{col}1"].fill = SECTION
    ws["H1"].font = F_SEC
    rf, rt, tot, n, wt, wn = "$I$2", "$I$3", "$I$4", "$I$5", "$I$6", "$I$7"
    span = f"AND(ISNUMBER({rf}),ISNUMBER({rt}))"
    rows = [("Report first date", None, DATE_FMT, "tc_ReportFrom"), ("Report last date", None, DATE_FMT, "tc_ReportTo"),
            ("Report Total", None, "0.0", "tc_ReportTotal"), ("Report Number of Entries", None, "0", "tc_ReportEntries"),
            ("Workbook total for those dates", f'=IF({span},SUMIFS(tl_NetHours,tl_Date,">="&{rf},tl_Date,"<="&{rt}),"")', "0.0", None),
            ("Workbook entries for those dates", f'=IF({span},COUNTIFS(tl_Date,">="&{rf},tl_Date,"<="&{rt},tl_NetHours,">0"),"")', "0", None),
            ("Report result", f'=IF(OR(NOT({span}),{tot}=""),"",IF(NOT(ISNUMBER({tot})),"DIFF",IF(AND(ROUND({wt}-{tot},2)=0,OR({n}="",{wn}={n})),"MATCH","DIFF")))', "@", "tc_ReportResult")]
    sample = dict(zip(("tc_ReportFrom", "tc_ReportTo", "tc_ReportTotal", "tc_ReportEntries"), REPORT_CHECK)) if mode in ("sample", "fixture") else {}
    for i, (label, formula, fmt, name) in enumerate(rows, start=2):
        ws[f"H{i}"] = label
        ws[f"H{i}"].font = F_BASE
        c = ws[f"I{i}"]
        c.value, c.font, c.number_format = (formula if formula else sample.get(name)), F_BOLD, fmt
        if formula:
            c.fill = BODY_FX
        else:
            c.protection = UNLOCK
        if name:
            add_name(name, f"'{TIMECHECK}'!$I${i}")
    add_name("tc_ReportFx", f"'{TIMECHECK}'!$I$6:$I$8")
    ws.conditional_formatting.add("I8", FormulaRule(formula=['$I$8="DIFF"'], fill=FLAG_RED))
    dd = DataValidation(type="date", operator="between", formula1="DATE(2000,1,1)", formula2="DATE(2100,12,31)", allow_blank=True, showErrorMessage=True, error="Enter a real date (yyyy-mm-dd).")
    dd.add("I2:I3")
    dn = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True, showErrorMessage=True, error="Enter a number.")
    dn.add("I4:I5")
    ws.add_data_validation(dd)
    ws.add_data_validation(dn)
    notes = ["One row per calendar day, starting at Settings > HistoryStart.",
             "The row for a date is: date - HistoryStart + 2.",
             "White cells: Intapp's subtotal for the day, and its number of entries (optional).",
             "Result: MATCH when Intapp's total equals the TimeLog total for that day (and the entries agree, if typed); DIFF otherwise; blank until a total is typed.",
             "Numbers > Time check counts the days checked and the days differing."]
    for i, t in enumerate(notes, start=10):
        ws[f"H{i}"] = t
        ws[f"H{i}"].font = F_NOTE
    if mode in ("sample", "fixture"):
        hist = history_start(mode, today)
        for day, total, entries in TIME_CHECK:
            r = (day - hist).days + 2
            ws[f"B{r}"], ws[f"C{r}"] = total, entries
    ws.freeze_panes = "B2"
    protect(ws)


def build_numbers(wb, add_name, num_keys):
    """The old Dashboard: every figure Copilot quotes. Returns {label: 'Numbers!$B$n'}."""
    d = wb.create_sheet("Numbers")
    d.sheet_properties.tabColor = GREY
    for col, w in zip("ABCDEFGH", [46, 14, 4, 44, 12, 11, 11, 9]):
        d.column_dimensions[col].width = w
    d["A1"] = "Numbers"
    d["A1"].font = F_TITLE
    d["A2"] = "Every figure is a formula. Copilot quotes these cells and never recalculates them. The Today, Key Dates, File view, Year and Growth pages show them."
    d["A2"].font = F_NOTE
    refs = {}

    def section(rr_, title, col=1, span=2):
        for k_ in range(span):
            d.cell(row=rr_, column=col + k_).fill = SECTION
        d.cell(row=rr_, column=col, value=title).font = F_SEC

    def metric(rr_, label, formula, fmt="0.0", col=1, health=False):
        d.cell(row=rr_, column=col, value=label).font = F_BASE
        c = d.cell(row=rr_, column=col + 1, value=formula)
        c.font = F_BOLD
        c.number_format = fmt
        c.fill = BODY_FX
        ref = f"${get_column_letter(col + 1)}${rr_}"
        if health:
            d.conditional_formatting.add(ref.replace("$", ""), FormulaRule(formula=[f"AND(ISNUMBER({ref}),{ref}>0)"], fill=FLAG_RED))
        refs[label] = f"Numbers!{ref}"
        return ref

    PM = "+0.0;-0.0;0.0"
    I_ = "cfg_MonthIdx"
    r = 4
    section(r, "This month (primary)"); r += 1
    metric(r, "Month", "=cfg_MonthStart", "mmm yyyy"); r += 1
    m_tg = metric(r, "Monthly target (hours counted)", f"=IF({I_}=0,N(cfg_MonthlyBillableTarget),INDEX(mon_Target,{I_}))"); r += 1
    m_wd = metric(r, "Working days in month (less leave)", f"=IF({I_}=0,NETWORKDAYS(cfg_MonthStart,cfg_MonthEnd,Holidays),INDEX(mon_WorkDays,{I_}))", "0"); r += 1
    m_el = metric(r, "Working days elapsed (incl. today)", f"=MIN({m_wd},NETWORKDAYS(cfg_MonthStart,cfg_Today,Holidays))", "0"); r += 1
    m_rem = metric(r, "Working days remaining", f"={m_wd}-{m_el}", "0"); r += 1
    metric(r, "Billable hours MTD", f"=IF({I_}=0,0,INDEX(mon_Billable,{I_}))"); r += 1
    m_cnt = metric(r, "Hours counted to target MTD", f"=IF({I_}=0,0,INDEX(mon_Counted,{I_}))"); r += 1
    metric(r, "Non-billable hours MTD", f"=IF({I_}=0,0,INDEX(mon_NonBillable,{I_}))"); r += 1
    m_pace = metric(r, "Pace target to date", f"=IFERROR({m_tg}*{m_el}/{m_wd},0)"); r += 1
    metric(r, "Ahead (+) / behind (-) pace", f"={m_cnt}-{m_pace}", PM); r += 1
    metric(r, "Projected month-end at current rate", f"=IFERROR({m_cnt}/{m_el}*{m_wd},0)"); r += 1
    metric(r, "Needed per remaining working day", f"=IF({m_rem}<=0,MAX(0,{m_tg}-{m_cnt}),MAX(0,{m_tg}-{m_cnt})/{m_rem})"); r += 1

    r += 1
    section(r, "This week (at this month's daily rate; a yearly cap is not applied to weekly hours)"); r += 1
    w_ws = metric(r, "Week starting", "=cfg_WeekStart", DATE_FMT); r += 1
    w_wd = metric(r, "Working days this week", f"=NETWORKDAYS({w_ws},{w_ws}+4,Holidays)", "0"); r += 1
    w_el = metric(r, "Working days elapsed this week", f"=NETWORKDAYS({w_ws},MIN(cfg_Today,{w_ws}+4),Holidays)", "0"); r += 1
    w_tg = metric(r, "Weekly target", f"=IF(ISNUMBER(cfg_WeeklyTargetOverride),cfg_WeeklyTargetOverride,IFERROR({m_tg}/{m_wd}*{w_wd},0))"); r += 1
    metric(r, "Billable hours this week", f'=SUMIFS(tl_NetHours,tl_Week,{w_ws},tl_Billable,"Y")'); r += 1
    w_cnt = metric(r, "Hours counted to target this week", f'=SUMIFS(tl_NetHours,tl_Week,{w_ws},tl_CountsToTarget,"Y")'); r += 1
    metric(r, "Ahead (+) / behind (-) weekly pace", f"={w_cnt}-IFERROR({w_tg}*{w_el}/{w_wd},0)", PM); r += 1

    r += 1
    section(r, "Fiscal year to date"); r += 1
    metric(r, "Fiscal year started", "=cfg_FYStart", DATE_FMT); r += 1
    y_cnt = metric(r, "Hours counted to target YTD", '=SUMIFS(mon_Counted,mon_Month,">="&cfg_FYStart,mon_Month,"<="&cfg_MonthStart)'); r += 1
    metric(r, "Billable hours YTD", '=SUMIFS(mon_Billable,mon_Month,">="&cfg_FYStart,mon_Month,"<="&cfg_MonthStart)'); r += 1
    metric(r, "Non-billable hours YTD", '=SUMIFS(mon_NonBillable,mon_Month,">="&cfg_FYStart,mon_Month,"<="&cfg_MonthStart)'); r += 1
    y_tg = metric(r, "Target to date", f'=SUMIFS(mon_Target,mon_Month,">="&cfg_FYStart,mon_Month,"<"&cfg_MonthStart)+{m_pace}'); r += 1
    metric(r, "Ahead (+) / behind (-) YTD", f"={y_cnt}-{y_tg}", PM); r += 1
    metric(r, "Sum of Months table targets this fiscal year", '=SUMIFS(mon_Target,mon_Month,">="&cfg_FYStart,mon_Month,"<"&EDATE(cfg_FYStart,12))'); r += 1
    # the fiscal year's target from the HistoryStart month (4.0): only fiscal months on or after the month HistoryStart falls in
    # count. One the Months table holds counts at its own target, one it lacks at Settings > MonthlyBillableTarget, the default
    # the month card uses for a month that is not covered. The Today year card and the Year page read this one.
    first = "MAX(cfg_FYStart,IFERROR(DATE(YEAR(cfg_HistoryStart),MONTH(cfg_HistoryStart),1),cfg_FYStart))"   # read as the Months table reads it, text dates included   # the first fiscal month tracked
    fy_next = "EDATE(cfg_FYStart,12)"
    in_fy = f'mon_Month,">="&{first},mon_Month,"<"&{fy_next}'
    tracked = f"MAX(0,(YEAR({fy_next})-YEAR({first}))*12+MONTH({fy_next})-MONTH({first}))"   # fiscal months from that month to the year end
    y_full = metric(r, "Fiscal year target (from HistoryStart)",
                    f"=SUMIFS(mon_Target,{in_fy})+MAX(0,{tracked}-COUNTIFS({in_fy}))*N(cfg_MonthlyBillableTarget)"); r += 1
    # the Today year card: what is left of the full fiscal year target, spread over the fiscal months left, this month counted as left
    lm = f"MAX(cfg_MonthStart,{first})"   # M5 review: before the HistoryStart month, months left count from that month
    left = f"(YEAR(EDATE(cfg_FYStart,12))-YEAR({lm}))*12+MONTH(EDATE(cfg_FYStart,12))-MONTH({lm})"
    metric(r, "Needed per remaining month", f"=MAX(0,{y_full}-{y_cnt})/MAX(1,{left})"); r += 1
    fy_end = "EDATE(cfg_MonthStart,1)"   # the same window as the YTD lines: fiscal year start through this month
    metric(r, "Hours over a yearly cap this fiscal year (not counted)", f'=IFERROR({over_cap("cfg_FYStart", fy_end)},0)'); r += 1
    metric(r, "Pro bono hours this fiscal year", f'=SUMIFS(tl_NetHours,tl_Category,"Pro bono",tl_Date,">="&cfg_FYStart,tl_Date,"<"&{fy_end})'); r += 1
    metric(r, "Pro bono yearly cap", '=IFERROR(IF(INDEX(cat_Cap,MATCH("Pro bono",cat_Category,0))="","No cap",INDEX(cat_Cap,MATCH("Pro bono",cat_Category,0))),"No Pro bono category")'); r += 1

    r += 1
    section(r, "Workload and risk"); r += 1
    metric(r, "Active files", '=COUNTIF(fil_Status,"Active")', "0"); r += 1
    metric(r, "Files with an alert", '=COUNTIF(fil_Alert,"?*")', "0"); r += 1
    metric(r, "Dormant or no activity", '=COUNTIF(fil_Idle,"?*")', "0"); r += 1
    metric(r, "Open tasks", '=COUNTIF(tsk_CarryNext,"Y")', "0"); r += 1
    metric(r, "Overdue tasks", '=COUNTIF(tsk_Flag,"Overdue")', "0"); r += 1
    metric(r, "Work now (key dates at their start-by date)", '=COUNTIF(tsk_Flag,"Work now")', "0"); r += 1
    metric(r, "Tasks due soon", '=COUNTIF(tsk_Flag,"Due soon")', "0"); r += 1
    metric(r, "Stale waiting tasks", '=COUNTIF(tsk_Flag,"Stale wait")', "0"); r += 1
    metric(r, "Open docket dates", f'=COUNTIFS(tsk_Watch,"{DOCKET}",tsk_CarryNext,"Y")', "0"); r += 1
    metric(r, "Docket dates overdue", f'=COUNTIFS(tsk_Watch,"{DOCKET}",tsk_Flag,"Overdue")', "0"); r += 1
    metric(r, "Dates not docketed", '=COUNTIF(tsk_Hygiene,"NOT DOCKETED")', "0"); r += 1
    metric(r, "Dates unverified", '=COUNTIF(tsk_Hygiene,"UNVERIFIED")', "0"); r += 1
    metric(r, "Open undertakings", '=COUNTIFS(tsk_Watch,"Undertaking",tsk_CarryNext,"Y")', "0"); r += 1
    metric(r, "Undertakings overdue", '=COUNTIFS(tsk_Watch,"Undertaking",tsk_Flag,"Overdue")', "0"); r += 1
    metric(r, "Conflict checks to run", '=COUNTIF(ct_Alert,"?*")', "0"); r += 1

    r += 1
    section(r, "Data health"); r += 1
    checks = "+".join(f'COUNTIF({s["prefix"]}_Check,"?*")' for s in TABLES)
    moved = "+".join(f'COUNTIF({s["prefix"]}_Check,"MOVED")' for s in TABLES)
    formula_cols = [f"{s['prefix']}_{c['h']}" for s in TABLES for c in s["cols"] if c["kind"] in ("id", "fx")]
    overwritten = "+".join(f"SUMPRODUCT(1-_xlfn.ISFORMULA({n}))" for n in formula_cols)
    settings_bad = "+".join(f"N(NOT(ISNUMBER(cfg_{k})))" for k in num_keys)
    settings_bad += ('+N(LEN(cfg_FYCode)<>2)+SUMPRODUCT((mon_LeaveDays<>"")*NOT(ISNUMBER(mon_LeaveDays)))'
                     '+SUMPRODUCT((mon_TargetOverride<>"")*NOT(ISNUMBER(mon_TargetOverride)))'
                     '+SUMPRODUCT((cat_Cap<>"")*NOT(ISNUMBER(cat_Cap)))')
    settings_bad += "+SUMPRODUCT(--(" + "+".join(f'ISNUMBER(FIND("{ch}",cat_Category))' for ch in CAT_BANNED) + ">0))"   # category names holding a wildcard
    overwritten += "+" + "+".join(f"SUMPRODUCT(1-_xlfn.ISFORMULA(tc_{h}))" for h in ("Date", "WorkbookTotal", "WorkbookEntries", "Result", "ReportFx"))
    overwritten += ("+ABS(cfg_ExpectedSettingsFormulas-(" + "+".join(f"SUMPRODUCT(0+_xlfn.ISFORMULA(set_Fx{i}))" for i in range(1, 5))
                    + "))+ABS(cfg_ExpectedNumbersFormulas-cfg_NumbersFormulas)")
    dh_row = r - 1
    di = metric(r, "Data issues", f"={checks}", "0", health=True); r += 1
    mv = metric(r, "Rows moved", f"={moved}", "0", health=True); r += 1
    bl = metric(r, "Blank rows", "=SUM(ids_Blank)", "0", health=True); r += 1
    ou = metric(r, "Rows outside tables", "=SUM(ids_Outside)", "0", health=True); r += 1
    th = metric(r, "Text holidays", "=SUMPRODUCT(--ISTEXT(Holidays))", "0", health=True); r += 1
    tamper_a_end = r - 1  # Numbers cells above this row are covered by the tamper count
    fo = metric(r, "Formula cells overwritten", f"={overwritten}", "0", health=True); r += 1
    si = metric(r, "Settings issues", f"={settings_bad}", "0", health=True); r += 1
    metric(r, "Time entries with unknown category", '=COUNTIF(tl_Billable,"~?")', "0", health=True); r += 1
    wbk = metric(r, "Writes blocked", f"={mv}+{bl}+{th}+{fo}", "0", health=True); r += 1
    na = metric(r, "Needs attention", f"={wbk}+{di}+{ou}+{si}", "0", health=True); r += 1
    metric(r, "Lowest share of rows left", "=MIN(ids_PctLeft)", "0%"); r += 1
    hol = metric(r, "Holiday list covers this month", '=IF(MAX(Holidays)>=cfg_MonthEnd,"Yes","ADD HOLIDAYS")', "@"); r += 1
    mon = metric(r, "Months sheet covers this month", f'=IF({I_}>0,"Yes","SET HistoryStart")', "@"); r += 1
    # Setup gaps: a closed list, in priority order. They are not health: no Health, Writes blocked or Needs attention formula reads
    # them (blank or non-number settings stay under Settings issues). A fresh template shows the reach gap until gate test G10 runs.
    gaps = [(f'{hol}<>"Yes"', "Holiday list misses this month"), (f'{mon}<>"Yes"', "Months sheet misses this month"),
            ('OR(cfg_ReachMail="Not tested",cfg_ReachCalendar="Not tested",cfg_ReachDocuments="Not tested")', "Reach not tested (gate test G10)")]
    metric(r, "Setup gaps", "=" + "+".join(f"N({cond})" for cond, _ in gaps), "0"); r += 1
    first_gap = '"None"'
    for cond, name in reversed(gaps):
        first_gap = f'IF({cond},"{name}",{first_gap})'
    metric(r, "First setup gap", "=" + first_gap, "@"); r += 1
    metric(r, "Last log date before today", "=cfg_LastLogDate", DATE_FMT); r += 1
    gate_cells = ",".join(f"NOT(_xlfn.ISFORMULA({x}))" for x in (di, mv, bl, ou, th, fo, si, wbk, na))
    metric(r, "Health", (f'=IF(OR({gate_cells},{fo}>0),"Formula typed over",IF({mv}>0,"Rows moved",IF({bl}>0,"Blank rows",'
                         f'IF({th}>0,"Text holidays",IF({di}>0,{di}&" to fix",IF({ou}>0,"Row outside a table",'
                         f'IF({si}>0,"Settings issue","All good")))))))'), "@"); r += 1

    r += 1
    section(r, "Lists on the Today page"); r += 1   # how many items each list holds; a page shows a window of them
    metric(r, "Today's five listed", "=COUNT(tsk_FocusKey)", "0"); r += 1
    metric(r, "Key dates listed", "=COUNT(tsk_WatchKey)", "0"); r += 1   # the red window: every open hard date
    metric(r, "To-dos due next listed", "=COUNT(tsk_NowKey)", "0"); r += 1                   # the Overdue and this week list
    metric(r, "File view tasks listed", "=COUNT(tsk_FileKey)", "0"); r += 1

    r += 1
    section(r, "Open tasks by due date (weeks start Monday; this week is today to Sunday)"); r += 1   # with Overdue tasks: the counts behind the Today page's task lists and tiles
    for label, bucket in (("Open tasks due this week", "This week"), ("Open tasks due next week", "Next week"),
                          ("Open tasks due later this month", "Later this month"), ("Open tasks due after this month", "After this month"),
                          ("Open tasks with no due date", NO_DUE)):
        metric(r, label, f'=COUNTIF(tsk_Bucket,"{bucket}")', "0"); r += 1

    r += 1
    section(r, "Hard dates, open and dated (in 30 days includes in 7 days)"); r += 1   # the tiles of the Key Dates page: every kind the red window lists
    metric(r, "Hard dates overdue", '=COUNTIF(tsk_WatchKey,"<"&cfg_Today)', "0"); r += 1
    metric(r, "Hard dates in 7 days", '=COUNTIFS(tsk_WatchKey,">="&cfg_Today,tsk_WatchKey,"<"&cfg_Today+8)', "0"); r += 1
    metric(r, "Hard dates in 30 days", '=COUNTIFS(tsk_WatchKey,">="&cfg_Today,tsk_WatchKey,"<"&cfg_Today+31)', "0"); r += 1
    metric(r, "Hard dates later", '=COUNTIF(tsk_WatchKey,">="&cfg_Today+31)', "0"); r += 1

    r += 1
    section(r, "Rules and cards (the Updates sheet says why)"); r += 1   # the wording in force: built in, or from a pasted text update
    metric(r, "Text version in force", "=upd_Version", "@"); r += 1

    # ---------------- right-hand column
    section(4, "Last 14 days", col=4, span=5)
    for j, h in enumerate(["Date", "Billable", "Non-bill.", "Counted", "Entries"], start=4):
        hdr(d.cell(row=5, column=j, value=h), fx=True)
    for i in range(14):
        rr = 6 + i
        d.cell(row=rr, column=4, value=f"=cfg_Today-{13 - i}").number_format = "ddd yyyy-mm-dd"
        d.cell(row=rr, column=5, value=f'=SUMIFS(tl_NetHours,tl_Date,D{rr},tl_Billable,"Y")')
        d.cell(row=rr, column=6, value=f'=SUMIFS(tl_NetHours,tl_Date,D{rr},tl_Billable,"N")')
        d.cell(row=rr, column=7, value=f'=SUMIFS(tl_NetHours,tl_Date,D{rr},tl_CountsToTarget,"Y")')
        d.cell(row=rr, column=8, value=f'=COUNTIFS(tl_Date,D{rr},tl_NetHours,">0")')
        for j in range(4, 9):
            c = d.cell(row=rr, column=j)
            c.font, c.fill = F_BASE, BODY_FX
            if j in (5, 6, 7):
                c.number_format = "0.0"

    rr = 21
    section(rr, "Hours by category, this month", col=4, span=2); rr += 1
    for i in range(CAT_ROWS):
        c1 = d.cell(row=rr, column=4, value=f'=INDEX(cat_Category,{i + 1})&""')
        c2 = d.cell(row=rr, column=5, value=f'=IF(D{rr}="","",SUMIFS(tl_NetHours,tl_Category,D{rr},tl_Month,cfg_MonthStart))')
        c1.font = c2.font = F_BASE
        c1.fill = c2.fill = BODY_FX
        c2.number_format = "0.0"
        rr += 1

    rr += 1
    section(rr, "Time check (day by day on the TimeCheck sheet)", col=4, span=2); rr += 1
    metric(rr, "Time check: days checked", '=COUNTIF(tc_Result,"?*")', "0", col=4); rr += 1
    metric(rr, "Time check: days differing", '=COUNTIF(tc_Result,"DIFF")', "0", col=4, health=True); rr += 1
    metric(rr, "Time check: first day differing", '=IFERROR(INDEX(tc_Date,MATCH("DIFF",tc_Result,0)),"")', DATE_FMT, col=4); rr += 1
    metric(rr, "Time check: last day checked", '=IFERROR(LOOKUP(2,1/(tc_Result<>""),tc_Date),"")', DATE_FMT, col=4); rr += 1
    metric(rr, "Time loaded to", '=IF(COUNT(tl_Date)=0,"No time loaded",MAX(tl_Date))', DATE_FMT, col=4); rr += 1   # the latest TimeLog date (Today's stamp)

    rr += 1
    section(rr, "Activities", col=4, span=2); rr += 1
    metric(rr, "Activities this quarter", '=COUNTIFS(act_Date,">="&cfg_QuarterStart,act_Date,"<="&cfg_Today,act_Kind,"<>Training*")', "0", col=4); rr += 1
    for kind in LISTS["ActivityKind"][:5]:
        metric(rr, f"{kind} this fiscal year", f'=COUNTIFS(act_Kind,"{kind}",act_Date,">="&cfg_FYStart,act_Date,"<="&cfg_Today)', "0", col=4); rr += 1
    metric(rr, "Follow-ups due or overdue", '=COUNTIF(act_Alert,"Follow-up*")', "0", col=4); rr += 1
    metric(rr, "Open activities without a follow-up date", '=COUNTIF(act_Alert,"No follow-up date")', "0", col=4); rr += 1
    metric(rr, "Business development hours this fiscal year", '=SUMIFS(tl_NetHours,tl_Category,"Business development",tl_Date,">="&cfg_FYStart,tl_Date,"<="&cfg_Today)', "0.0", col=4); rr += 1

    rr += 1
    section(rr, "Training", col=4, span=2); rr += 1
    metric(rr, "Training received this fiscal year", '=COUNTIFS(act_Kind,"Training received",act_Date,">="&cfg_FYStart,act_Date,"<="&cfg_Today)', "0", col=4); rr += 1
    metric(rr, "Training given this fiscal year", '=COUNTIFS(act_Kind,"Training given",act_Date,">="&cfg_FYStart,act_Date,"<="&cfg_Today)', "0", col=4); rr += 1
    cp_h = metric(rr, "Credit hours this credit year", "=SUMIFS(act_CreditHours,act_CreditYear,cfg_CPDYearNow)", "0.0", col=4); rr += 1
    cp_r = metric(rr, "Responsibility hours this credit year", "=SUMIFS(act_ResponsibilityHours,act_CreditYear,cfg_CPDYearNow)", "0.0", col=4); rr += 1
    metric(rr, "Credit hours still needed", f'=IF(ISNUMBER(cfg_CPDRequiredHours),MAX(0,cfg_CPDRequiredHours-{cp_h}),"Set in Settings")', "0.0", col=4); rr += 1
    metric(rr, "Responsibility hours still needed", f'=IF(ISNUMBER(cfg_CPDRequiredResponsibility),MAX(0,cfg_CPDRequiredResponsibility-{cp_r}),"Set in Settings")', "0.0", col=4); rr += 1
    metric(rr, "Credit year ends", "=DATE(cfg_CPDYearNow+1,cfg_CPDYearStartMonth,1)-1", DATE_FMT, col=4); rr += 1
    metric(rr, "Credit courses not yet reported", '=COUNTIFS(act_CreditYear,cfg_CPDYearNow,act_CreditHours,">0",act_Reported,"<>Y")', "0", col=4); rr += 1

    rr += 1
    section(rr, "Career", col=4, span=2); rr += 1
    metric(rr, "Wins this fiscal year", '=COUNTIFS(car_Kind,"Win",car_Date,">="&cfg_FYStart,car_Date,"<="&cfg_Today)', "0", col=4); rr += 1
    metric(rr, "Wins without evidence", '=COUNTIF(car_Alert,"No evidence")', "0", col=4); rr += 1
    metric(rr, "Praise this fiscal year", '=COUNTIFS(car_Kind,"Praise",car_Date,">="&cfg_FYStart,car_Date,"<="&cfg_Today)', "0", col=4); rr += 1
    metric(rr, "Feedback awaiting action", '=COUNTIFS(car_Alert,"?*",car_Kind,"<>Win")', "0", col=4); rr += 1
    nr = metric(rr, "Next review month starts", "=IF(EOMONTH(DATE(YEAR(cfg_Today),cfg_ReviewMonth,1),0)>=cfg_Today,DATE(YEAR(cfg_Today),cfg_ReviewMonth,1),DATE(YEAR(cfg_Today)+1,cfg_ReviewMonth,1))", DATE_FMT, col=4); rr += 1
    metric(rr, "Review prep", f'=IF({nr}-28<=cfg_Today,"Prep now","Starts in "&({nr}-28-cfg_Today)&" days")', "@", col=4); rr += 1
    metric(rr, "Days to next review month", f"=MAX(0,{nr}-cfg_Today)", "0", col=4); rr += 1

    rr += 1
    section(rr, "Wins by competency, this fiscal year", col=4, span=2); rr += 1
    in_fy = 'car_Date,">="&cfg_FYStart,car_Date,"<="&cfg_Today'
    refs["_competency_tag"] = COMPETENCY_TAG
    refs["_competency"] = []   # (label cell, count cell): the first COMPETENCY_ROWS values of the Competency list, then everything else
    for i in range(COMPETENCY_ROWS):
        c1 = d.cell(row=rr, column=4, value=f'=IFERROR("{COMPETENCY_TAG}"&INDEX(lst_Competency,{i + 1}),"")')   # the tag keeps the label unlike any other on this sheet
        c2 = d.cell(row=rr, column=5, value=f'=IF(D{rr}="","",COUNTIFS(car_Kind,"Win",car_Competency,MID(D{rr},{len(COMPETENCY_TAG) + 1},99),{in_fy}))')
        c1.font = c2.font = F_BASE
        c1.fill = c2.fill = BODY_FX
        c2.number_format = "0"
        refs["_competency"].append((f"Numbers!$D${rr}", f"Numbers!$E${rr}"))
        rr += 1
    metric(rr, "Wins with another or no competency", f'=COUNTIFS(car_Kind,"Win",{in_fy})-SUM(E{rr - COMPETENCY_ROWS}:E{rr - 1})', "0", col=4); rr += 1

    rr += 1
    section(rr, "Year-end carry-over", col=4, span=2); rr += 1
    for spec in TABLES:
        if spec["carry"]:
            metric(rr, f"{spec['name']} to carry", f'=COUNTIF({spec["prefix"]}_CarryNext,"Y")', "0", col=4); rr += 1

    rr += 1
    section(rr, "Problems by table (first row with a Check)", col=4, span=5); rr += 1
    for j, h in enumerate(["Table", "Count", "First row", "Order"], start=4):
        hdr(d.cell(row=rr, column=j, value=h), fx=True)
    rr += 1
    p0 = rr
    for i, spec in enumerate(TABLES, start=1):
        p = spec["prefix"]
        d.cell(row=rr, column=4, value=spec["name"])
        d.cell(row=rr, column=5, value=f'=COUNTIF({p}_Check,"?*")')
        d.cell(row=rr, column=6, value=f'=IFERROR(MATCH("?*",{p}_Check,0)+1,"")')
        d.cell(row=rr, column=7, value=f"=IF(E{rr}>0,{i},99)")
        for j in range(4, 8):
            d.cell(row=rr, column=j).font = F_BASE
            d.cell(row=rr, column=j).fill = BODY_FX
        rr += 1
    p1 = rr - 1
    fp_s = metric(rr, "First problem sheet", f'=IF(MIN(G{p0}:G{p1})=99,"",INDEX(D{p0}:D{p1},MATCH(MIN(G{p0}:G{p1}),G{p0}:G{p1},0)))', "@", col=4); rr += 1
    fp_r = metric(rr, "First problem row", f'=IF({fp_s}="","",INDEX(F{p0}:F{p1},MATCH(MIN(G{p0}:G{p1}),G{p0}:G{p1},0)))', "0", col=4); rr += 1
    hl = refs["Health"]  # the link follows the Health text: rows with a Check go to the row, anything else to Data health
    refs["first_link"] = (f'IF({hl}="All good","",IF(AND(ISNUMBER(SEARCH(" to fix",{hl})),Numbers!{fp_s}<>""),'
                          f'HYPERLINK("#\'"&Numbers!{fp_s}&"\'!A"&Numbers!{fp_r},"Go to first problem: "&Numbers!{fp_s}&" row "&Numbers!{fp_r}),'
                          f'HYPERLINK("#\'Numbers\'!A{dh_row}","Open Numbers > Data health to see what to fix")))')
    add_name("num_TamperA", f"'Numbers'!$B$5:$B${tamper_a_end}")
    add_name("num_TamperB", f"'Numbers'!$D$5:$H${rr}")   # Numbers holds no input cells
    refs["_tamper"] = [(2, 5, 2, tamper_a_end), (4, 5, 8, rr)]
    d.freeze_panes = "A4"
    protect(d)
    return refs
