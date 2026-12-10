"""Export, Import and Rollover sheets: moving a year's open work into a fresh workbook.

Export (formulas only) lists every row marked CarryNext = Y, packed tight, in one block per table whose
columns are already in the destination order (first white input column through RowNo, with the old ID in
PriorID and the destination row number in RowNo). The block's first line is its passport: marker,
version, year code, date, row count, rows cut off and the kind of move. Import has the same block shape as
plain unlocked cells, so one copy and one paste moves everything; beside it, formulas say what arrived,
where each band goes, and how many cells still differ from the destination tables. The Rollover page turns
those cells into steps that tick themselves. No workbook reads another: the new workbook learns the old
one's state from the passport.

The block is a contract between versions. The seven table bands (Files to Career) keep their rows, columns
and order; anything newer comes after them: the Settings band (settings_band.py), then one band per table
that travels only in a version move (TimeLog). A band is found by its name, a column by its heading and a
setting by its key; what this version does not know is counted and ignored; a block from a newer version,
or from before 4.0 (OLDEST), is refused. In a version move (Settings > RolloverKind) the seven bands carry every row in place, so rows
keep their numbers and IDs, and the time entries come too.
"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

import content as K
import settings_band as SB
from engine import settings_layout
from pages import PAD, band, frame, list_row, nav, panel
from schema import KIND_MOVE, KIND_YEAR, MOVE, TABLE, TABLES
from style import (BODY_FX, CARD, DIV, F_BASE, F_BOLD, F_NOTE, F_SEC, FLAG_AMBER, GOOD, GREY, PICKER, RED, U_BOLD,
                   U_LABEL, U_LINK, U_SB, U_SUB, U_SUBHEAD, U_TEXT, U_TITLE, UI, UNLOCK, hdr, must, page, protect, put)

MARK = "PMOS-EXPORT"
HEAD_ROW = 4          # the passport line
FIRST_BAND_ROW = 6
# C3: a version move carries the time entries in the block. False drops that band (hours are then reloaded with the time card).
TIME_BAND = True
# rows each table can send in one export: the whole table (Files less its ADMIN row), so nothing can be cut off
BAND_CAP = {s["name"]: s["rows"] - (1 if s["name"] == "Files" else 0) for s in TABLES if s["carry"] or s["name"] == "TimeLog"}
# links between rows are re-pointed after import, so the proof leaves these columns out
LINK_COLS = {"Tasks": ("ParentID", "DependsOn"), "Documents": ("LinkedTask",), "Notes": ("FollowUpTaskID",)}


def carried():
    """The seven tables whose bands open the block, in every kind of move."""
    return [s for s in TABLES if s["carry"]]


def moved():
    """Tables that travel only in a version move: each has a band after the Settings band."""
    return [TABLE["TimeLog"]] if TIME_BAND else []


def landed():
    """Every table with a band: the Landing sheet rearranges each, and Import lists each."""
    return carried() + moved()


def dest_cols(spec):
    """Destination columns of one table, in sheet order: first white input through RowNo."""
    hs = [c["h"] for c in spec["cols"]]
    return hs[hs.index(spec["first_in_name"]):hs.index("RowNo") + 1]


def _plan():
    """The whole block: the seven bands, the bands after them, its last column letter and its last row."""
    seven, more, r = {}, {}, FIRST_BAND_ROW
    for s in carried():
        cap = BAND_CAP[s["name"]]
        seven[s["name"]] = dict(head=r, first=r + 1, last=r + cap, cols=dest_cols(s), dest=3 if s["name"] == "Files" else 2)
        r += cap + 2
    more[SB.BAND] = dict(head=r, first=r + 1, last=r + SB.CAP)
    r += SB.CAP + 2
    for s in moved():
        cap = BAND_CAP[s["name"]]
        more[s["name"]] = dict(head=r, first=r + 1, last=r + cap, cols=dest_cols(s), dest=2)
        r += cap + 2
    width = max(len(dest_cols(s)) for s in landed()) + 2
    return seven, more, get_column_letter(width), r - 2


def layout():
    """{table: dict(head, first, last, cols, dest)} for the seven bands that open the block, and the block's last column
    letter and last row (the bands of more_layout() included). dest is the first destination row."""
    seven, _, last_col, last_row = _plan()
    return seven, last_col, last_row


def more_layout():
    """The bands after the seven, in block order: Settings (head, first, last), then each table of moved() (as in layout())."""
    return _plan()[1]


def table_bands():
    """{table: dict(head, first, last, cols, dest)} for every table band, the seven first."""
    seven, more, _, _ = _plan()
    return {**seven, **{s["name"]: more[s["name"]] for s in moved()}}


def build_export(wb, add_name):
    ws = wb.create_sheet("Export")
    ws.sheet_properties.tabColor = GREY
    _, last_col, last_row = layout()
    bands, sets = table_bands(), more_layout()[SB.BAND]
    ws["A1"] = "Export: every row that moves to next year's workbook, ready to copy as one block"
    ws["A1"].font = F_SEC
    ws["A2"] = "All formulas, so never copy this sheet to another workbook. Import reads it with Python. For the paste backup, type rollover paste: Copilot copies it to the Outbox as plain values."
    ws["A2"].font = F_NOTE
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 9
    for i in range(3, 30):
        ws.column_dimensions[get_column_letter(i)].width = 14
    counts = "+".join(f"C{b['head']}" for b in list(bands.values()) + [sets])   # every row of every band; the Settings band cannot overflow
    over = "+".join(f"MAX(0,C{b['head']}-D{b['head']})" for b in bands.values())
    kind = f'=IF({MOVE},"{KIND_MOVE}","{KIND_YEAR}")'   # the kind of move: the passport's last cell
    for col, val in zip("ABCDEFG", [MARK, "=cfg_SchemaVersion", "=cfg_FYCode", "=cfg_Today", f"={counts}", f"={over}", kind]):
        c = ws[f"{col}{HEAD_ROW}"]
        c.value, c.font, c.fill = val, F_BOLD, BODY_FX
    ws[f"D{HEAD_ROW}"].number_format = "yyyy-mm-dd"
    for col, lab in zip("ABCDEFG", ["marker", "version", "year code", "date", "rows", "rows cut off", "kind"]):
        ws[f"{col}{HEAD_ROW - 1}"] = lab
        ws[f"{col}{HEAD_ROW - 1}"].font = F_NOTE
    SB.build_band(ws, sets["head"])
    for spec in landed():
        name, p, b = spec["name"], spec["prefix"], bands[spec["name"]]
        # Rows this band sends. A carried table: the rows with an ExportRank (those marked CarryNext; in a version move every
        # row down to the last one used). A table that travels only in a version move: nothing, or every row down to the last used.
        sends = f"=COUNT({p}_ExportRank)" if spec["carry"] else f"=IF({MOVE},INDEX(ids_NextRow,{TABLES.index(spec) + 1})-2,0)"
        for col, val in zip("ABCD", ["TABLE", name, sends, BAND_CAP[name]]):
            hdr(ws[f"{col}{b['head']}"], fx=True)
            ws[f"{col}{b['head']}"].value = val
        for j, h in enumerate(b["cols"]):
            if j >= 2:   # columns C and D of the header row hold the count and the cap
                hdr(ws.cell(row=b["head"], column=3 + j, value=h), fx=True)
        for k in range(1, BAND_CAP[name] + 1):
            r = b["first"] + k - 1
            ws[f"B{r}"] = f'=IF({k}>$C${b["head"]},"",MATCH({k},{p}_ExportRank,0))' if spec["carry"] else f'=IF({k}>$C${b["head"]},"",{k})'
            ws[f"A{r}"] = f'=IF(B{r}="","","{name}")'
            for j, h in enumerate(b["cols"]):
                if h == "RowNo":
                    f = f'=IF($B{r}="","",{b["dest"] + k - 1})'
                elif (name, h) == ("Files", "PriorHours"):
                    # year end: the file's hours to date become one number. Version move: the time entries travel too, so the
                    # number carried before stays as it is and the entries add to it again in the new workbook
                    f = (f'=IF($B{r}="","",IFERROR(IF({MOVE},IF(INDEX({p}_{h},$B{r})="","",INDEX({p}_{h},$B{r})),'
                         f'IF(INDEX(fil_HoursToDate,$B{r})="","",INDEX(fil_HoursToDate,$B{r}))),""))')
                else:
                    src = f"{p}_{spec['id_col']}" if h == "PriorID" else f"{p}_{h}"
                    f = f'=IF($B{r}="","",IFERROR(IF(INDEX({src},$B{r})="","",INDEX({src},$B{r})),""))'
                ws.cell(row=r, column=3 + j, value=f)   # no number format: this block carries values; the tables format them
    add_name("xp_Block", f"'Export'!$A${HEAD_ROW}:${last_col}${last_row}")
    add_name("xp_Rows", f"'Export'!$E${HEAD_ROW}")
    add_name("xp_CutOff", f"'Export'!$F${HEAD_ROW}")
    ws.freeze_panes = "C5"
    protect(ws)


def build_outbox(wb, add_name):
    """Plain cells in the export block's shape. Copilot copies the export here as values (ROLLOVER), so the block the
    user carries to the new workbook holds no formulas and no names: any paste works, and Excel has nothing to ask."""
    ws = wb.create_sheet("Outbox")
    ws.sheet_properties.tabColor = GREY
    _, last_col, last_row = layout()
    width = ws[f"{last_col}1"].column
    ws["A1"] = "Outbox: the export block as plain values, ready to copy to next year's workbook"
    ws["A1"].font = F_SEC
    ws["A2"] = "Only for the paste backup. Filled by Copilot when you type rollover paste. By hand instead: on Export select the block, Ctrl+C, then here right-click the yellow cell and choose Paste Values."
    ws["A2"].font = F_NOTE
    for row in ws.iter_rows(min_row=HEAD_ROW, max_row=last_row, min_col=1, max_col=width):
        for c in row:
            c.protection = UNLOCK
            c.font = F_BASE
    ws[f"A{HEAD_ROW}"].fill = PICKER
    ws[f"D{HEAD_ROW}"].number_format = "yyyy-mm-dd"   # the pasted block's date: a Paste Values brings no format
    ws.column_dimensions["A"].width = 14
    for i in range(2, width + 1):
        ws.column_dimensions[get_column_letter(i)].width = 12
    s0 = width + 2
    a, b = get_column_letter(s0), get_column_letter(s0 + 1)
    ws.column_dimensions[a].width, ws.column_dimensions[b].width = 30, 44
    block = f"Outbox!$A${HEAD_ROW}:${last_col}${last_row}"
    for col in "BC":   # version and year code are text; keep them text however they are written
        ws[f"{col}{HEAD_ROW}"].number_format = "@"
    # compared as text: a write that turns "26" into 26 is the same block, and 0 is not the same as blank
    # 4.0: a version written as a number reads "4", not "4.0"; the version cell then counts as the same when both are the same version
    ver_same = (f'AND(ISNUMBER($B${HEAD_ROW}),$B${HEAD_ROW}&""<>INDEX(xp_Block,1,2)&"",'
                f'{ver_num(f"$B${HEAD_ROW}")}={ver_num("INDEX(xp_Block,1,2)")})')
    rows = [("Cells differing from Export", f'=IFERROR(SUMPRODUCT(--(xp_Block&""<>{block}&""))-{ver_same},-1)'),
            ("Status", f'=IF($A${HEAD_ROW}<>"{MARK}","Not prepared: type rollover paste",IF({b}{HEAD_ROW}=0,"Current: "&N($E${HEAD_ROW})&" rows, ready to copy",'
                       f'"Out of date: type rollover paste again"))')]
    for i, (lab, f) in enumerate(rows):
        ws[f"{a}{HEAD_ROW + i}"] = lab
        ws[f"{a}{HEAD_ROW + i}"].font = F_BOLD
        c = ws[f"{b}{HEAD_ROW + i}"]
        c.value, c.font, c.fill = f, F_BOLD, BODY_FX
    add_name("ob_Differ", f"'Outbox'!${b}${HEAD_ROW}")
    add_name("ob_Status", f"'Outbox'!${b}${HEAD_ROW + 1}")
    add_name("ob_Marker", f"'Outbox'!$A${HEAD_ROW}")
    ws.freeze_panes = "A4"
    protect(ws)


# the Rollover page's What will travel panel: one line per band, named as the "Did every row arrive?" table names them
MANIFEST_TITLE = "What will travel"
STAY_WHY = {"Files": "Closed or Internal", "Tasks": "Done or Cancelled", "Notes": "on a file that stays", "Contacts": "on a file that stays",
            "Documents": "on a file that stays", "TimeLog": "each file's hours carry as one number"}   # why a row stays at year end
NEVER_TRAVELS = ("ChangeLog (each workbook keeps its own), and Settings > TodayOverride, WorkbookStatus and RolloverKind. "
                 "At year end the new workbook also keeps its own year code, start date and leave days.")
# which rows a table sends at year end, in words (the CarryNext rule of schema.py); the guide's What travels table
TRAVEL_WHEN = {"Files": "Intake, Active, On hold or Closing", "Tasks": "Open: not Done or Cancelled", "Notes": "On a file that travels, or ADMIN",
               "Contacts": "On a file that travels, or GENERAL", "Documents": "On a file that travels, or GENERAL", "Activities": "Every row",
               "Career": "Every row", "TimeLog": "None", SB.BAND: "Every setting, time category, activity map row, list and holiday"}
MOVE_TRAVELS = {"TimeLog": "Every time entry of the year", SB.BAND: "The same, with the year code, start date and leave days"}   # a version move; any other: every row


def manifest_lines():
    """The What will travel panel's lines, in order: (label, band name). The Rollover page and the guide's table read this."""
    return [(s["name"], s["name"]) for s in carried()] + [("Time entries", s["name"]) for s in moved()] + [("Settings and lists", SB.BAND)]


def travel_table():
    """(label, travels at year end, stays at year end and why, travels in a version move): one row per line of the What will travel
    panel, from the same names, the same stay reasons (STAY_WHY) and the carry rules they describe."""
    rows = []
    for label, name in manifest_lines():
        why = STAY_WHY.get(name, "")
        stays = "Nothing" if not why else ("All of them: " + why) if name == "TimeLog" else why[0].upper() + why[1:]
        rows.append((label, TRAVEL_WHEN[name], stays, MOVE_TRAVELS.get(name, "Every row, each keeping its ID")))
    return rows

ZONE_COLS, ZONE_ROWS = 10, 400   # the paste zone is this much wider and longer than this version's block, for blocks from other versions
OLDEST = "4.0"                   # the oldest version whose block this template imports; an older block is refused
OLDEST_NUM = int(OLDEST.split(".")[0]) * 1000 + int(OLDEST.split(".")[1])   # as ver_num() reads it
ARRIVAL_COL = 9                  # Import: the arrival lines start this many columns right of the status table's first column


def landing_layout():
    """{table: dict(names, idx, first, last)}: on Landing each band has a row of this version's column names, a row saying
    which pasted column feeds each, then one row per carried row."""
    out, r = {}, 4
    for s in landed():
        cap = BAND_CAP[s["name"]]
        out[s["name"]] = dict(names=r, idx=r + 1, first=r + 2, last=r + 1 + cap)
        r += cap + 4
    return out


def ver_num(x):
    """A version text such as 4.1 as a number that orders correctly (4001), whatever the decimal separator of the user's Excel."""
    t = f'SUBSTITUTE({x}&"",",",".")'
    return (f'(IFERROR(VALUE(LEFT({t},FIND(".",{t}&".")-1)),0)*1000+IFERROR(VALUE(MID({t},FIND(".",{t}&".")+1,4)),0))')


def build_import(wb, add_name):
    """Import: the paste zone and its status. Landing: the pasted rows rearranged into this version's column order, by column
    name, so a 4.0 block lands correctly in a later template whose columns moved. SettingsIn (settings_band.py): the settings the block brings,
    merged with this workbook's. Copilot copies Landing into the tables and SettingsIn into Settings; formulas prove it."""
    ws = wb.create_sheet("Import")
    ws.sheet_properties.tabColor = GREY
    _, last_col, last_row = layout()
    bands, lands = table_bands(), landing_layout()
    width = ws[f"{last_col}1"].column
    zw, zh = width + ZONE_COLS, last_row + ZONE_ROWS
    zc = get_column_letter(zw)
    ws["A1"] = "Import: paste last year's block here, at the yellow cell"
    ws["A1"].font = F_SEC
    ws["A2"] = ("Type import year end, or import upgrade: Copilot writes last year's block here with Python (attach the old workbook if it asks). Or click the yellow cell and paste: Ctrl+V. "
                "The table on the right shows what arrived and proves every row landed.")
    ws["A2"].font = F_NOTE
    for row in ws.iter_rows(min_row=HEAD_ROW, max_row=zh, min_col=1, max_col=zw):
        for c in row:
            c.protection = UNLOCK
            c.font = F_BASE
    ws[f"A{HEAD_ROW}"].fill = PICKER
    ws[f"D{HEAD_ROW}"].number_format = "yyyy-mm-dd"   # the pasted block's date: a Paste Values brings no format
    ws.column_dimensions["A"].width = 14
    for i in range(2, zw + 1):
        ws.column_dimensions[get_column_letter(i)].width = 12
    zone = f"Import!$C$1:${zc}${zh}"                 # pasted data columns, addressed by row and column number

    # ---------------------------------------------------------------- Landing
    ld = wb.create_sheet("Landing")
    ld.sheet_properties.tabColor = GREY
    ld["A1"] = "Landing: the pasted rows in this workbook's column order. All formulas. Copilot copies each band from here into its table."
    ld["A1"].font = F_SEC
    ld["A2"] = "Columns are matched by name, so a block whose columns are in another order lands in the right columns; a column the block does not have stays empty."
    ld["A2"].font = F_NOTE
    ld.column_dimensions["A"].width, ld.column_dimensions["B"].width = 14, 9
    for i in range(3, width + 1):
        ld.column_dimensions[get_column_letter(i)].width = 14
    for spec in landed():
        name, b, g = spec["name"], bands[spec["name"]], lands[spec["name"]]
        hdr(ld[f"A{g['names']}"], fx=True)
        ld[f"A{g['names']}"].value = name
        hdr(ld[f"B{g['names']}"], fx=True)
        # the pasted band's heading row, found by its name (not by position), and how many of its rows arrived
        ld[f"A{g['idx']}"] = f'=IFERROR(MATCH("{name}",Import!$B$1:$B${zh},0),"")'
        ld[f"B{g['idx']}"] = f'=IF($A${g["idx"]}="",0,COUNTIF(Import!$A${HEAD_ROW + 1}:$A${zh},"{name}"))'
        ld[f"B{g['names']}"] = f'=$B${g["idx"]}'
        for j, h in enumerate(b["cols"]):
            col = get_column_letter(3 + j)
            hdr(ld[f"{col}{g['names']}"], fx=True)
            ld[f"{col}{g['names']}"].value = h
            if j < 2:      # the heading row keeps a count and a cap over the first two columns, which never move
                ld[f"{col}{g['idx']}"] = f'=IF($A${g["idx"]}="","",{j + 1})'
            else:
                ld[f"{col}{g['idx']}"] = f'=IF($A${g["idx"]}="","",IFERROR(MATCH("{h}",INDEX({zone},$A${g["idx"]},0),0),""))'
            for k in range(1, BAND_CAP[name] + 1):
                r = g["first"] + k - 1
                if h == "RowNo":
                    f = f'=IF({k}>$B${g["idx"]},"",{b["dest"] + k - 1})'
                else:
                    cell = f'INDEX({zone},$A${g["idx"]}+{k},{col}${g["idx"]})'
                    f = f'=IF(OR({k}>$B${g["idx"]},{col}${g["idx"]}=""),"",IF({cell}="","",{cell}))'
                ld[f"{col}{r}"] = f
        for cc in ld[g["idx"]][:2 + len(b["cols"])]:
            cc.font, cc.fill = F_NOTE, BODY_FX
    ld.freeze_panes = "C4"
    protect(ld)
    landed_rows = "+".join(f"Landing!$B${g['idx']}" for g in lands.values())
    regions = SB.build_landing(wb, zc, zh)           # the settings the block brings, region by region

    # ---------------------------------------------------------------- status table, to the right of the paste zone
    s0 = zw + 2
    L = lambda i: get_column_letter(s0 + i)          # noqa: E731
    for i, w in enumerate([16, 12, 12, 22, 26, 14, 10, 12]):   # the second column holds dates as yyyy-mm-dd
        ws.column_dimensions[L(i)].width = w
    ws[f"{L(0)}1"] = "What arrived, and where it goes"
    ws[f"{L(0)}1"].font = F_SEC
    for i, h in enumerate(["Table", "Pasted", "Cells differing", "Destination", "Copy from (values)", "Copy to", "Other rows", "Not carried"]):
        hdr(ws[f"{L(i)}{HEAD_ROW + 1}"], fx=True)
        ws[f"{L(i)}{HEAD_ROW + 1}"].value = h
    marker = f'$A${HEAD_ROW}="{MARK}"'
    tables = landed()
    r1 = HEAD_ROW + 2                 # first table row
    r2t = r1 + len(tables) - 1        # last table row
    r2 = r2t + len(regions)           # last settings row
    tot = r2 + 1
    st = tot + 2                      # first of the lines below the table
    done, forms = f"${L(1)}${st + 3}", f"${L(1)}${st + 4}"         # the "Imported on" cell, and "Formulas in the paste zone"
    all_rows, unknown = f"${L(1)}${st + 9}", f"${L(1)}${st + 10}"  # every row in the pasted block, and those in no band or kind this version knows
    live = f"AND({marker},{forms}=0)"   # pasted formulas may hold errors: read nothing until the block is plain values
    rows = {}
    for i, spec in enumerate(tables):
        name, b, g, r = spec["name"], bands[spec["name"]], lands[spec["name"]], r1 + i
        rows[name] = r
        cap = BAND_CAP[name]
        diffs = []
        for j, h in enumerate(b["cols"]):
            if h in LINK_COLS.get(name, ()):
                continue
            src = get_column_letter(3 + j)
            dst = spec["letters"][h]
            diffs.append(f"SUMPRODUCT(--(Landing!${src}${g['first']}:${src}${g['last']}&\"\"<>{name}!${dst}${b['dest']}:${dst}${b['dest'] + cap - 1}&\"\"))")   # as text: see Outbox   # table sheet names have no spaces
        last_src = get_column_letter(2 + len(b["cols"]))
        own = f"COUNTA({spec['prefix']}_{spec['first_in_name']})" + ("-1" if name == "Files" else "")   # rows already in the table (Files: besides ADMIN)
        # other rows: more rows than were pasted, or a filled destination row whose first two columns are not the pasted row's.
        # An unfinished copy or a later correction is not a conflict; a row the user made before importing is.
        keys = []
        for j in (0, 1):
            src, dst = get_column_letter(3 + j), spec["letters"][b["cols"][j]]
            keys.append(f"SUMPRODUCT(--({name}!${dst}${b['dest']}:${dst}${b['dest'] + cap - 1}<>\"\"),--(Landing!${src}${g['first']}:${src}${g['last']}&\"\"<>{name}!${dst}${b['dest']}:${dst}${b['dest'] + cap - 1}&\"\"))")   # two arrays: a product of comparisons errors in LibreOffice
        other = f"MAX(0,{own}-{L(1)}{r})+" + "+".join(keys)
        if not spec["carry"]:   # a table that travels only in a version move: its own rows are in the way only when the block brings rows for it
            other = f"IF({L(1)}{r}=0,0,{other})"
        # columns the pasted band has that this version has no home for (its heading row, from the third column on)
        last_l = get_column_letter(2 + len(b["cols"]))
        lost = (f'IF(Landing!$A${g["idx"]}="",0,COUNTA(INDEX(Import!$E$1:${zc}${zh},Landing!$A${g["idx"]},0))'
                f'-COUNT(Landing!$E${g["idx"]}:${last_l}${g["idx"]}))')
        vals = [name, f'=COUNTIF($A${HEAD_ROW + 1}:$A${zh},"{name}")',
                f'=IF({live},IF({L(1)}{r}=0,0,{"+".join(diffs)}),0)',   # 0 pasted rows: nothing to file, so rows the user adds to that table never count
                (f'=IF(OR(NOT({marker}),{forms}>0),"",IF(ISNUMBER({done}),"Imported",IF({L(6)}{r}>0,"HAS OTHER ROWS",IF({L(1)}{r}=0,"Nothing to copy",'
                 f'IF({L(2)}{r}=0,"Matches",IF({own}<=0,"Empty: ready","Partly copied"))))))'),
                f'=IF({L(1)}{r}=0,"","Landing!C{g["first"]}:{last_src}"&({g["first"] - 1}+{L(1)}{r}))',
                f'=IF({L(1)}{r}=0,"","{name}!{spec["first_in"]}{b["dest"]}")',
                f'=IF({live},{other},0)',
                f'=IF({live},MAX(0,{lost}),0)']
        for k, val in enumerate(vals):
            c = ws[f"{L(k)}{r}"]
            c.value, c.font, c.fill = val, F_BOLD if k == 0 else F_BASE, BODY_FX
    # the settings regions: this workbook always holds settings of its own, so a region is ready to copy or it matches
    for i, reg in enumerate(regions):
        r = r2t + 1 + i
        vals = [reg["name"], f'=IF({live},{reg["pasted"]},0)', f'=IF({live},{reg["differ"]},0)',
                (f'=IF(OR(NOT({marker}),{forms}>0),"",IF(ISNUMBER({done}),"Imported",IF({L(1)}{r}=0,"Nothing to copy",'
                 f'IF({L(2)}{r}=0,"Matches","Ready to copy"))))'),
                f'=IF(OR({L(1)}{r}=0,{L(2)}{r}=0),"",{reg["src"]})',
                f'=IF({L(4)}{r}="","","{reg["dst"]}")',
                None,
                f'=IF({live},MAX(0,{reg["lost"]}),0)']
        for k, val in enumerate(vals):
            c = ws[f"{L(k)}{r}"]
            c.value, c.font, c.fill = val, F_BOLD if k == 0 else F_BASE, BODY_FX
    ws[f"{L(0)}{tot}"] = "Total"
    ws[f"{L(1)}{tot}"] = f"=SUM({L(1)}{r1}:{L(1)}{r2})"
    ws[f"{L(2)}{tot}"] = f"=SUM({L(2)}{r1}:{L(2)}{r2})"
    ws[f"{L(3)}{tot}"] = f'=COUNTIF({L(3)}{r1}:{L(3)}{r2t},"HAS OTHER ROWS")'
    ws[f"{L(7)}{tot}"] = f"=SUM({L(7)}{r1}:{L(7)}{r2})+{unknown}"
    for k in (0, 1, 2, 3, 7):
        ws[f"{L(k)}{tot}"].font, ws[f"{L(k)}{tot}"].fill = F_BOLD, BODY_FX
    src_v = f"$B${HEAD_ROW}"
    kind = f"$G${HEAD_ROW}"            # the kind of move, the passport's last cell

    # arrival: one line per band of the block, the seven tables, then the Settings and TimeLog bands.
    # Each band is found by its name, as Landing finds it, and its rows (column A) are compared with its own heading count (column C),
    # so a block written band by band (the ATTACH card) or pasted short shows which band is missing or short. Beside the status
    # table, never in the paste zone: a formula there would read as Pasted as formulas.
    names = [s["name"] for s in carried()] + [SB.BAND] + [s["name"] for s in moved()]
    A = lambda i: L(ARRIVAL_COL + i)   # noqa: E731
    ws[f"{A(0)}1"] = "Arrival, band by band"
    ws[f"{A(0)}1"].font = F_SEC
    for i, (h, w) in enumerate(zip(["Band", "Rows sent", "Rows arrived", "Arrival"], [14, 11, 12, 20])):
        ws.column_dimensions[A(i)].width = w
        hdr(ws[f"{A(i)}{HEAD_ROW + 1}"], fx=True)
        ws[f"{A(i)}{HEAD_ROW + 1}"].value = h
    a1 = HEAD_ROW + 2
    a2 = a1 + len(names) - 1
    for k, name in enumerate(names):
        r = a1 + k
        held = live
        sent, got = f"{A(1)}{r}", f"{A(2)}{r}"
        vals = [f'=IF({held},"{name}","")',
                f'=IF({held},IFERROR(INDEX($C$1:$C${zh},MATCH("{name}",$B$1:$B${zh},0)),""),"")',
                f'=IF({held},COUNTIF($A${HEAD_ROW + 1}:$A${zh},"{name}"),"")',
                (f'=IF(NOT({held}),"",IF({sent}="","Not yet",IF({got}=N({sent}),"Arrived",'
                 f'IF({got}<N({sent}),"Short ("&{got}&" of "&N({sent})&")","Too many ("&{got}&" of "&N({sent})&")"))))')]
        for i, val in enumerate(vals):
            c = ws[f"{A(i)}{r}"]
            c.value, c.font, c.fill = val, F_BOLD if i in (0, 3) else F_BASE, BODY_FX
    n_arr, n_exp = f"${A(1)}${a2 + 1}", f"${A(1)}${a2 + 2}"
    for r, (lab, f) in enumerate([("Bands arrived", f'=IF({live},COUNTIF({A(3)}{a1}:{A(3)}{a2},"Arrived"),"")'),
                                  ("Bands expected", f'=IF({live},COUNTIF({A(0)}{a1}:{A(0)}{a2},"?*"),"")')], start=a2 + 1):
        ws[f"{A(0)}{r}"] = lab
        ws[f"{A(0)}{r}"].font = F_BOLD
        c = ws[f"{A(1)}{r}"]
        c.value, c.font, c.fill = f, F_BOLD, BODY_FX
    ws[f"{A(0)}{a2 + 4}"] = ("Arrived: every row the band's heading counts is here. Short: write or paste that band again from its heading row. "
                            "Not yet: its heading row is not here.")
    ws[f"{A(0)}{a2 + 4}"].font = F_NOTE
    add_name("imp_Arrival", f"'Import'!${A(0)}${a1}:${A(3)}${a2}")
    add_name("imp_BandsArrived", f"'Import'!{n_arr}")
    add_name("imp_BandsExpected", f"'Import'!{n_exp}")
    table_dest = f"{L(3)}{r1}:{L(3)}{r2t}"
    status = (f'=IF(NOT({marker}),"Nothing pasted yet",'
              f'IF({forms}>0,"Pasted as formulas: press Ctrl+Z, then paste as values",'
              # a dated import is finished: rows edited or added later are ordinary use, not a problem. The IMPORT card guards against dating too early
              f'IF({done}<>"",IF(NOT(ISNUMBER({done})),"Imported on must be a date: retype it as a date","Imported on "&TEXT({done},"yyyy-mm-dd")),'
              f'IF({ver_num(src_v)}>{ver_num("cfg_SchemaVersion")},"Block is from newer version "&{src_v}&": use a newer template",'
              f'IF({ver_num(src_v)}<{OLDEST_NUM},"Block is from version "&{src_v}&": this template takes blocks from {OLDEST} on",'
              f'IF(N($F${HEAD_ROW})>0,"Export was cut off: too many open rows",'
              f'IF(OR(N($E${HEAD_ROW})<>{all_rows},{landed_rows}<>SUM({L(1)}{r1}:{L(1)}{r2t})),"Incomplete: "&{n_arr}&" of "&{n_exp}&" bands arrived. Paste the whole block again, or type attach to resume.",'
              f'IF({L(3)}{tot}>0,"Not a fresh workbook: a table already has other rows (see Destination)",'
              f'IF({L(1)}{tot}=0,"Nothing to import: the block held 0 rows",'
              f'IF({L(2)}{tot}=0,"Every row matches: finish the import (links, then the date)",'
              f'IF(COUNTIF({table_dest},"Matches")+COUNTIF({table_dest},"Partly copied")=0,"Ready to import",'
              f'"Import under way: "&{L(2)}{tot}&" cells still differ")))))))))))')
    must(status.count("(") == status.count(")"), "Import status formula: unbalanced parentheses")
    keys = settings_layout()["keys"]
    carried_fy, carried_start = f"{SB.SHEET}!$B${keys['FYCode']}", f"{SB.SHEET}!$B${keys['HistoryStart']}"   # in a version move these read the old workbook's
    labels = [("Status", status),
              ("From", f'=IF(NOT({marker}),"","FY"&$C${HEAD_ROW}&", dated "&TEXT($D${HEAD_ROW},"yyyy-mm-dd")&", "&$E${HEAD_ROW}&" rows sent"'
                       f'&IF({ver_num(src_v)}<>{ver_num("cfg_SchemaVersion")},", from version "&{src_v},""))'),
              ("Rows sent equals rows pasted", f'=IF(NOT({marker}),"",IF(N($E${HEAD_ROW})={all_rows},"Yes","NO: paste the whole block again, starting at the yellow cell"))'),
              ("Imported on", None),
              ("Formulas in the paste zone", f"=SUMPRODUCT(0+_xlfn.ISFORMULA($A${HEAD_ROW}:${zc}${zh}))"),
              ("Kind of move", f'=IF(NOT({live}),"",IF({kind}="{KIND_MOVE}","{KIND_MOVE}","{KIND_YEAR}"))'),
              # year end: the old year code plus one and the day after the old workbook's date, as suggestions. Version move:
              # the old workbook's own. Every 4.0 block names its kind (G4); anything but Version move reads as Year end, as Kind of move does.
              ("Year code", f'=IF(NOT({live}),"",IF({kind}="{KIND_MOVE}",{carried_fy}&"",'
                            f'IFERROR(TEXT(MOD(VALUE($C${HEAD_ROW}&"")+1,100),"00"),"")))'),
              ("Start date", f'=IF(NOT({live}),"",IF({kind}="{KIND_MOVE}",{carried_start},IF(ISNUMBER($D${HEAD_ROW}),$D${HEAD_ROW}+1,"")))'),
              ("Year code and start date are", f'=IF(NOT({live}),"",IF({kind}="{KIND_MOVE}","Carried: the fiscal year goes on in this workbook",'
                                               f'"Suggested: the old year code plus one, and the day after the old workbook\'s date"))'),
              ("Rows in the pasted block", f'=IF({live},COUNTIF($A${HEAD_ROW + 1}:$A${zh},"?*")-COUNTIF($A${HEAD_ROW + 1}:$A${zh},"TABLE"),0)'),
              ("Rows this version does not know", f"=MAX(0,{all_rows}-{L(1)}{tot})"),
              ("Settings band rows", f'=IF({live},COUNTIF($A${HEAD_ROW + 1}:$A${zh},"{SB.BAND}"),0)'),
              ("Settings rows pasted", f"=SUM({L(1)}{r2t + 1}:{L(1)}{r2})"),
              ("Settings cells differing", f"=SUM({L(2)}{r2t + 1}:{L(2)}{r2})"),
              # the year code is outside the proof of cells: at year end the block only suggests it. So say whether Settings holds the
              # code the block gives, while a code is given and the import is not dated. A warning: another code may be chosen on purpose.
              ("Year code in Settings", f'=IF(OR(NOT({live}),{L(1)}{st + 6}&""="",{done}<>""),"",IF(cfg_FYCode&""={L(1)}{st + 6}&"","Yes",'
                                        f'"NO: Settings > FYCode is "&cfg_FYCode&", the block gives "&{L(1)}{st + 6}))')]
    must((labels[3][0], labels[4][0], labels[6][0], labels[9][0], labels[10][0]) == ("Imported on", "Formulas in the paste zone", "Year code", "Rows in the pasted block",
                                                                                      "Rows this version does not know"), "Import's label rows moved: the cells named by offset would be wrong")
    for i, (lab, f) in enumerate(labels):
        ws[f"{L(0)}{st + i}"] = lab
        ws[f"{L(0)}{st + i}"].font = F_BOLD
        c = ws[f"{L(1)}{st + i}"]
        c.value, c.font = f, F_BOLD
        if f is None:   # the one input here: Copilot types the date when the import is complete, which retires this block
            c.protection, c.fill, c.number_format = UNLOCK, PICKER, "yyyy-mm-dd"
            dv = DataValidation(type="date", operator="between", formula1="DATE(2000,1,1)", formula2="DATE(2100,12,31)", allow_blank=True,
                                showErrorMessage=True, errorTitle="Imported on", error="Type the date the import was finished, as a real date.")
            dv.add(c.coordinate)
            ws.add_data_validation(dv)
        else:
            c.fill = BODY_FX
    ws[f"{L(1)}{st + 7}"].number_format = "yyyy-mm-dd"
    label_names = ["imp_Status", "imp_From", "imp_Complete", "imp_Done", "imp_Formulas", "imp_Kind", "imp_YearCode", "imp_StartDate", "imp_YearNote",
                   "imp_Rows", "imp_UnknownRows", "imp_SettingsBand", "imp_SettingsPasted", "imp_SettingsDiffer", "imp_YearSet"]
    for i, (name, _) in enumerate(zip(label_names, labels, strict=True)):   # one name for each label row, in the same order
        add_name(name, f"'Import'!${L(1)}${st + i}")
    add_name("imp_Pasted", f"'Import'!${L(1)}${tot}")
    add_name("imp_Differ", f"'Import'!${L(2)}${tot}")
    add_name("imp_NotCarried", f"'Import'!${L(7)}${tot}")
    add_name("imp_Marker", f"'Import'!$A${HEAD_ROW}")
    for name, r in rows.items():
        add_name(f"imp_{name}Pasted", f"'Import'!${L(1)}${r}")
        add_name(f"imp_{name}Differ", f"'Import'!${L(2)}${r}")
    ws[f"{L(0)}{st + len(labels) + 1}"] = (
        "Copilot copies each band from Landing into its table, and each settings region from SettingsIn into Settings, as values (type import), then types today's "
        "date beside Imported on, which retires this block. By hand instead: select Copy from, Ctrl+C, click Copy to, right-click, Paste Values. Links between tasks "
        "are re-pointed afterwards, so those columns are left out of the count. Not carried counts what this version has no place for: columns, settings, lists and "
        "bands of another version. A setting the block leaves blank keeps this workbook's value; lists keep their own values and gain the ones they lack.")
    ws[f"{L(0)}{st + len(labels) + 1}"].font = F_NOTE
    ws.freeze_panes = "A5"
    protect(ws)


# ------------------------------------------------------------------ Rollover page
def build_rollover(ws, refs):
    """A front page of steps that tick themselves. Status text is Done, Do this now or Later; colour repeats it."""
    page(ws, {"A": 2, "B": 21, "C": 28, "D": 40, "E": 44, "F": 2})
    _, last_col, last_row = layout()
    put(ws, "B2", "Rollover", U_TITLE, merge_to="C2")
    put(ws, "D2", "Once a year. About ten minutes. Each step ticks itself.", U_SUB, merge_to="E2",
        align=Alignment(horizontal="right", vertical="center"))
    ws.row_dimensions[2].height = 34

    # the route, drawn with cells so it never goes stale
    band(ws, 4, "How it works", "Nothing moves until one block reaches the new workbook", last="E", split="D")
    for col, (top, sub) in zip("BCDE", [("Export sheet", "open rows, listed by formula"), ("Fixed script", "Copilot reads them with Python"),
                                        ("Import sheet", "every cell compared with the old workbook"),
                                        ("Your tables", "Copilot files every row; formulas prove it")]):
        put(ws, f"{col}5", top, U_SB, CARD, align=PAD)
        put(ws, f"{col}6", sub, U_LABEL, CARD, align=Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1))
        frame(ws, 5, 6, col, col, DIV)
    ws.row_dimensions[6].height = 32
    panel(ws, 4, 6, last="E")

    health = refs["Health"]

    def steps(top, title, hint, rows):
        band(ws, top, title, hint, last="E", split="D")
        for col, h in zip("BCDE", ["Status", "Step", "What to do", "Right now"]):
            put(ws, f"{col}{top + 1}", h, U_SB, CARD, align=PAD)
        r = top + 2
        for done, name, what, detail, link, *tall in rows:
            put(ws, f"B{r}", done, U_BOLD, align=PAD)
            put(ws, f"C{r}", name, U_BOLD, align=PAD)
            put(ws, f"D{r}", what, U_TEXT, align=Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1))
            put(ws, f"E{r}", link or detail, U_LINK if link else U_TEXT, align=Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1))
            list_row(ws, f"B{r}:E{r}")
            ws.row_dimensions[r].height = tall[0] if tall else 50
            ws.conditional_formatting.add(f"B{r}:C{r}", FormulaRule(formula=[f'$B{r}="Done"'], fill=GOOD, stopIfTrue=True))
            ws.conditional_formatting.add(f"B{r}:C{r}", FormulaRule(formula=[f'$B{r}="Do this now"'], fill=PICKER, font=Font(name=UI, size=11, bold=True, color=RED)))
            r += 1
        panel(ws, top, r - 1, last="E")
        return r + 1

    # which side of the move this workbook is on: a fresh template, or one part-way through an import, is the new side.
    # Once the import is marked done the workbook is an ordinary working one again, and next year it is the old side.
    used = "+".join(f"COUNTA({s['prefix']}_{s['first_in_name']})" for s in carried())
    ws["G2"] = f'=OR({used}<=1,AND(imp_Marker="{MARK}",NOT(ISNUMBER(imp_Done))))'
    ws.column_dimensions["G"].hidden = True

    def state(done_expr, earlier, new_side, idle="Do this now"):
        """Done when its own test holds; Do this now when every earlier step is done; otherwise Later.
        Steps that belong to the other workbook say so. A finished import keeps its steps at Done."""
        other = "NOT($G$2)" if new_side else "$G$2"
        core = f'IF({done_expr},"Done","{idle}")' if not earlier else (
            f'IF({done_expr},"Done",IF(AND(' + ",".join(f'{x}="Done"' for x in earlier) + '),"Do this now","Later"))')
        if new_side:
            return f'=IF(ISNUMBER(imp_Done),"Done",IF({other},"Other workbook",{core}))'
        return f'=IF({other},"Other workbook",{core})'

    a = 8
    old = [
        # at year end the date waits for the year to end; a version move starts whenever its kind is chosen
        (f'=IF($G$2,"Other workbook",IF(ISNUMBER(cfg_TodayOverride),"Done",IF({MOVE},"Do this now","At year end")))', "1. Freeze the date",
         f'=IF({MOVE},"On Settings, type today\'s date into TodayOverride. This workbook stops here and the new one carries on.",'
         '"On Settings, type the last day of the fiscal year into TodayOverride. Last year\'s figures stop moving.")',
         '=IF(ISNUMBER(cfg_TodayOverride),"Frozen at "&TEXT(cfg_TodayOverride,"yyyy-mm-dd"),"Not frozen yet")', None),
        (state(f'{health}="All good"', [f"$B${a + 2}"], False), "2. Clear anything red",
         "Type friday in Copilot and fix what part 3 lists, so only clean rows travel.",
         f'="Workbook health: "&{health}', None),
        (state('cfg_WorkbookStatus="Closed"', [f"$B${a + 2}", f"$B${a + 3}"], False), "3. Import into the new one",
         f'="Open a fresh copy of the template, paste the start line and type "&IF({MOVE},"import upgrade","import year end")&". Copilot does the rest."',
         '=xp_Rows&" rows will travel"&IF(xp_CutOff>0,"  ·  "&xp_CutOff&" ROWS WILL BE CUT OFF","")', None),
        # the backup: never the next step, so it reads If import fails until the workbook is locked
        ('=IF($G$2,"Other workbook",IF(cfg_WorkbookStatus="Closed","Done","If import fails"))', "4. Backup: paste",
         "Type rollover paste and reply confirm. Then click the link, press Ctrl+C, and paste at the new workbook's yellow cell.",
         None, f'=HYPERLINK("#\'Outbox\'!A{HEAD_ROW}:{last_col}{last_row}","Select "&xp_Rows&" rows to copy")'),
        ('=IF($G$2,"Other workbook",IF(cfg_WorkbookStatus="Closed","Done","After the import"))', "5. Lock last year",
         "After the import proves itself: on Settings set WorkbookStatus to Closed, then rename the workbook with the year.",
         '="Workbook status: "&cfg_WorkbookStatus', None),
    ]
    # step 3 cannot be sensed here (the import happens in the other workbook), so it stays Do this now until the workbook is locked
    b = steps(a, "A.  Last year's workbook", "The workbook you are leaving", old)
    # the kind of move decides what the block carries: open work (year end) or everything (version move)
    ws[f"D{a}"] = '=IF($G$2,"The other workbook: nothing to do here","Rollover kind: "&cfg_RolloverKind&"  ·  to change it: Settings > RolloverKind")'

    new = [
        (state(f'AND(imp_Marker="{MARK}",imp_Formulas=0)', [], True, idle="If moving from last year"), "1. Bring in the block",
         "Type import year end, or import upgrade: Copilot brings everything in (attach the old workbook if it asks). Or click the link, then paste: "
         "Ctrl+V.",
         None, f'=HYPERLINK("#\'Import\'!A{HEAD_ROW}",IF(imp_Formulas>0,"Pasted as formulas: undo, then paste as values",IF(imp_Marker="{MARK}","Received: "&imp_From,"Go to the yellow paste cell")))', 64),
        (state('AND(imp_Pasted>0,imp_Formulas=0,LEFT(imp_Status,17)="Every row matches")', [f"$B${b + 2}"], True), "2. Type import",
         "Copilot goes on to this step by itself. After a paste, type import year end or import upgrade.",
         '=imp_Status&IF(imp_YearCode="","","  ·  "&LEFT(imp_YearNote,FIND(":",imp_YearNote&":")-1)&": year code "&imp_YearCode&", start "&TEXT(imp_StartDate,"yyyy-mm-dd"))', None),
        (state('ISNUMBER(imp_Done)', [f"$B${b + 2}", f"$B${b + 3}"], True), "3. Check it arrived",
         "Every table below must read Every row matches, and Data issues 0. Copilot then dates the import, which finishes it.",
         f'=IF(OR(imp_Pasted=0,imp_Formulas>0),"",imp_Pasted&" rows pasted  ·  "&imp_Differ&" cells still to file  ·  Data issues "&{refs["Data issues"]}&IF(LEFT(imp_YearSet,2)="NO","  ·  Year code: Settings holds "&cfg_FYCode&", the block gives "&imp_YearCode&". Set it, or keep yours on purpose",""))', None),
    ]
    c = steps(b, "B.  This year's workbook", "A fresh copy of the template", new)
    ws.conditional_formatting.add(f"E{b + 4}", FormulaRule(formula=['LEFT(imp_YearSet,2)="NO"'], fill=FLAG_AMBER))   # step 3: the year code is not the block's
    ws[f"D{b}"] = ('=IF(ISNUMBER(imp_Done),"Finished: nothing more to do",'
                   'IF($G$2,"You are here: a fresh copy of the template","The other workbook: nothing to do here"))')

    # the one next step, in words, above everything else
    def pick(first, last):
        return (f'MID(INDEX($C${first}:$C${last},MATCH("Do this now",$B${first}:$B${last},0)),4,99)&".  "'
                f'&INDEX($D${first}:$D${last},MATCH("Do this now",$B${first}:$B${last},0))')
    put(ws, "B3", "Your next step", U_BOLD, PICKER, align=PAD)
    put(ws, "C3", f'=IFERROR({pick(a + 2, a + 6)},IFERROR({pick(b + 2, b + 4)},"Nothing to do now. When the fiscal year ends, start with step 1 below: freeze the date."))',
        U_BOLD, PICKER, merge_to="E3", align=Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1))
    ws.row_dimensions[3].height = 38
    frame(ws, 3, 3, last="E")

    band(ws, c, "Did every row arrive?", "Rows pasted, and cells not yet filed in your tables", last="E", split="D")
    for col, h in zip("BCDE", ["Table", "Rows pasted", "Cells still to file", "Result"]):
        put(ws, f"{col}{c + 1}", h, U_SB, CARD, align=PAD)
    r = c + 2
    proof = [(s["name"], f"imp_{s['name']}") for s in carried()] + [("Time entries", f"imp_{s['name']}") for s in moved()] + [("Settings and lists", "imp_Settings")]
    for label, n in proof:
        put(ws, f"B{r}", label, U_BOLD, align=PAD)
        put(ws, f"C{r}", f"={n}Pasted", U_TEXT, align=PAD).number_format = "0"
        put(ws, f"D{r}", f'=IF(OR(imp_Pasted=0,imp_Formulas>0,ISNUMBER(imp_Done)),"",{n}Differ)', U_TEXT, align=PAD).number_format = "0"
        put(ws, f"E{r}", f'=IF(OR(imp_Pasted=0,imp_Formulas>0),"",IF(ISNUMBER(imp_Done),"Imported",IF({n}Differ=0,"Every row matches","Not yet")))', U_TEXT, align=PAD)
        list_row(ws, f"B{r}:E{r}")
        ws.conditional_formatting.add(f"E{r}", FormulaRule(formula=[f'OR($E{r}="Every row matches",$E{r}="Imported")'], fill=GOOD, stopIfTrue=True))
        ws.conditional_formatting.add(f"E{r}", FormulaRule(formula=[f'$E{r}="Not yet"'], fill=FLAG_AMBER))
        r += 1
    panel(ws, c, r - 1, last="E")
    put(ws, f"B{r + 1}", "What travels", U_SUBHEAD, CARD, align=PAD)
    put(ws, f"C{r + 1}", K.TRAVELS, U_TEXT, merge_to=f"E{r + 1}", align=Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1))
    ws.row_dimensions[r + 1].height = 84
    frame(ws, r + 1, r + 1, "B", "B", DIV)
    frame(ws, r + 1, r + 1, last="E")

    # what will travel, live: this workbook's own rows, table by table, before anything moves. Rows in the table come from
    # Settings > Tables (Used); the rows that travel are the Export band's own count, so the panel and the block can never disagree;
    # what stays is the difference, with why. It follows Settings > RolloverKind.
    m0 = r + 3
    band(ws, m0, MANIFEST_TITLE, "Rows each table holds, sends and keeps", last="E", split="D")
    ws[f"D{m0}"] = '="Rollover kind: "&cfg_RolloverKind&"  ·  the counts follow it"'
    for col, h in zip("BCDE", ["Table", "Rows in the table", "Travel", "Stay, and why"]):
        put(ws, f"{col}{m0 + 1}", h, U_SB, CARD, align=PAD)
    heads = {**{n: b_["head"] for n, b_ in table_bands().items()}, SB.BAND: more_layout()[SB.BAND]["head"]}
    lines = manifest_lines()
    m = m0 + 2
    for label, name in lines:
        travel = f"Export!$C${heads[name]}"
        if name == SB.BAND:
            rows = f"={travel}"   # every settings row the band can send is sent
        else:
            rows = f"=INDEX(ids_Used,{TABLES.index(TABLE[name]) + 1})" + ('-COUNTIF(fil_FileNo,"ADMIN")' if name == "Files" else "")   # Files: besides ADMIN
        why = STAY_WHY.get(name, "")
        stay = f"MAX(0,C{m}-D{m})"
        put(ws, f"B{m}", label, U_BOLD, align=PAD)
        put(ws, f"C{m}", rows, U_TEXT, align=PAD).number_format = "0"
        put(ws, f"D{m}", f"={travel}", U_TEXT, align=PAD).number_format = "0"
        put(ws, f"E{m}", f'={stay}&" stay"' + (f'&IF({stay}>0,": {why}","")' if why else ""), U_TEXT, align=PAD)
        list_row(ws, f"B{m}:E{m}")
        m += 1
    put(ws, f"B{m}", "Never travels", U_BOLD, align=PAD)
    put(ws, f"C{m}", NEVER_TRAVELS, U_TEXT, merge_to=f"E{m}", align=Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1))
    list_row(ws, f"B{m}:E{m}")
    ws.row_dimensions[m].height = 34
    panel(ws, m0, m, last="E")
    nav(ws, m + 2, "Rollover", last="E")
    protect(ws)
