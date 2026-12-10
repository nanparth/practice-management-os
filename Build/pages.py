"""Front pages (Today, Key Dates, File view, Year, Growth, Help) and the Cards sheet. Pure views over the engine room; formulas only.

Layout follows plain readability rules: each page reads top to bottom in framed panels (a filled title
band with a one-line note on what the panel is, an outline around everything that belongs to it, thin
dividers between the elements inside); white space separates panels; text left-aligned, figures right-aligned;
colour is always paired with words (Overdue, NOT DOCKETED).

Every list on a page is the same mechanism, drawn by scroll_list(): N rows over a helper key column on a table
(NowKey, ComingKey, NoDueKey, WatchKey, DocketKey, UndertakingKey, DoneKey, FocusKey, FileKey, RecentKey, FollowKey,
ActiveRank), shown a page at a time.
A small unlocked cell beside the list is a click counter, not a row number: a control put on it by a later build
step moves it up or down from PAGE_HOME, and the page shown is the count of clicks down, wrapped around the number
of pages, so the down arrow is always the next page and nothing can run past the end. The counter says what is on
screen ("1 to 6 of 14", led by the dates when the list is ordered by date), a cell beside it gives the page ("page
2 of 3"), and off the first page the counter turns amber and ends "not at the top", because the position is saved
with the workbook. Each row finds its item's position once, in a cell of the hidden helper column O, and its
visible cells (separate wrapped columns at a fixed two-line height) read the table through it. Excel does not
re-fit a row when formula text changes, so text beyond two lines is cut; the counter and the tables give the rest.

Four registries are filled while a workbook is drawn and emptied by reset(): PANELS (every framed panel, read
by the frame check), INPUTS (every cell a person types or chooses in), LINKED (every click-counter cell) and
FIGURES (page cells that show one Numbers cell). Each page builder returns its pagers: one record per list (kind
"list") and one per choice (kind "choice": the Coming up tile), each naming its counter cell and the cells a
control would sit beside. Every formula is a plain per-cell formula that works in Excel 2013 or later and in LibreOffice.
"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

import content as K
import updates
from schema import COMING_BUCKETS, DONE_DAYS, MONTH_ROWS, NO_DUE, TABLE, TILE
from style import (BAND_RED, BOX, CARD, CARD_DARK, DIV, F_BASE, F_HDR, FLAG_AMBER, FLAG_RED, FRAME, FRAME_RED, GOOD,
                   GREEN, HDR_IN, NAVY, PICKER, RED, RULE, SECTION, THIN, U_AMBER, U_BAND, U_BAND_RED, U_BAR, U_BIG,
                   U_BOLD, U_CARD, U_HEAD, U_LABEL,
                   U_LINK, U_RED, U_S, U_SB, U_SG, U_SN, U_SUB, U_SUBHEAD, U_TEXT, U_TITLE, U_WORD, U_WORD2,
                   U_WORD2_SUB, U_WORD_SUB, UI, UNLOCK, WRAP, page, protect, put)

TOPWRAP = Alignment(vertical="top", wrap_text=True)
MIDWRAP = Alignment(vertical="center", wrap_text=True)
PAD = Alignment(horizontal="left", vertical="center", indent=1)
PADWRAP = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
RIGHT = Alignment(horizontal="right", vertical="bottom")
NUM = Alignment(horizontal="right", vertical="center", indent=1)
GRID12 = {"A": 2, **{c: 11 for c in "BCDEFGHIJKLM"}, "N": 2, "O": 10}
# Key Dates: date, days, start by, what (three columns), kind, file, time and place (two), docket state (two)
DEAD_GRID = {"A": 2, "B": 15, "C": 7, "D": 9, "E": 14, "F": 14, "G": 14, "H": 19, "I": 17, "J": 11, "K": 11, "L": 7, "M": 7, "N": 2, "O": 10}
FILE_GRID = {"A": 2, "B": 16, **{c: 11 for c in "CDEFGHIKLM"}, "J": 13, "N": 2, "O": 10}
# window sizes: how many rows each list shows at a time
TODAY_ROWS, WATCH_ROWS, NOW_ROWS, COMING_ROWS, NO_DUE_ROWS = 5, 6, 6, 6, 5
FILE_TASKS, FILE_NOTES, FILE_PEOPLE, FILE_DOCS, FILE_ALL = 8, 6, 6, 6, 10
WIN_ROWS, FOLLOW_ROWS = 6, 6
HARD_ROWS, DOCKET_ROWS, UNDERTAKING_ROWS, DONE_ROWS = 12, 6, 6, 5
DOCKET_LINE = "Your firm's docket or diary is the record. This page is a reminder; compare it with that record every Friday."
LIST_H = 32                         # points: a list row holds two lines of the 11-point list font and no more
STRIP_H, HEAD_H = 22, 20            # a list's control row and its column headings
HELP_COLS = {"A": 2, "B": 24, "C": 30, "D": 84}
HELP_CHARS, LABEL_CHARS = 120, 26   # rough characters per line in Help's C:D text and B label
CARD_CHARS = 125                    # characters per line in the Cards sheet text column
HELPER_COLS = "OPQRSTU"             # hidden: O a row's position (or a list's count), P to U a row's flags or a list's start, pages and dates
PAGE_HOME, PAGE_MAX = 15000, 30000  # a click counter starts at PAGE_HOME, in the middle of the 0 to PAGE_MAX a control can hold
RED_TEXT = Font(name=UI, size=11, color=RED)

PANELS = []    # (sheet, first column, first row, last column, last row) of every panel drawn
INPUTS = []    # (sheet, range) of every cell a person types or chooses in
LINKED = []    # (sheet, cell) of every click counter: unlocked for the control on it, its number not shown
FIGURES = []   # (sheet, cell, Numbers label): a page cell that shows exactly one Numbers cell
NAV = {}       # the Numbers cells the nav link to Key Dates counts: set by use_numbers() before any page is drawn


def reset():
    """Empty the registries: build.py calls this before it draws a workbook."""
    for reg in (PANELS, INPUTS, LINKED, FIGURES, NAV):
        reg.clear()


def use_numbers(refs):
    """Give nav() the Numbers cells it counts: open key dates overdue and in the next 7 days."""
    NAV.update(overdue=refs["Hard dates overdue"], in7=refs["Hard dates in 7 days"])


def bar(value, target, width=20):
    n = f"ROUND({width}*MAX(0,MIN(1,IFERROR({value}/{target},0))),0)"
    return f'=REPT("█",{n})&REPT("·",{width}-{n})'


def hide_helpers(ws):
    for letter in HELPER_COLS:
        ws.column_dimensions[letter].hidden = True


def at(pos, body):
    """A list cell's text: nothing when the row has no item, else body (which reads the table at pos)."""
    return f'IF({pos}=0,"",IFERROR({body},""))'


def due_text(d):
    """A due date as a list shows it: Mon Nov 23, with the year added when it is not this year; no date when blank."""
    return f'IF(ISNUMBER({d}),TEXT({d},"ddd mmm d")&IF(YEAR({d})=YEAR(cfg_Today),"",", "&YEAR({d})),"no date")'


def section(ws, row, title, hint="", last="M", hint_from="G"):
    """A section heading with a one-line note on the right and a rule underneath."""
    put(ws, f"B{row}", title, U_HEAD)
    if hint:
        put(ws, f"{hint_from}{row}", hint, U_LABEL, merge_to=f"{last}{row}", align=RIGHT)
    for c in range(2, column_index_from_string(last) + 1):
        ws.cell(row=row, column=c).border = Border(bottom=RULE)
    ws.row_dimensions[row].height = 28


def list_row(ws, rng):
    """One row of a list: ruled along its top with a fixed border, filled or not, so a panel reads as a set of
    slots and its outline is never repainted."""
    for row in ws[rng]:
        for c in row:
            b = c.border
            c.border = Border(left=b.left, right=b.right, top=THIN, bottom=b.bottom)


# Points each nav label needs at 100% in desktop Excel 2016 (Segoe UI 10), measured there (tools/m36_visual.ps1); Key Dates at its
# widest, a three-digit count in bold. A column gives 5.4 points per width unit; a column with no width set has Excel's 8.43.
NAV_PT = {"Today": 33.0, "Key Dates": 82.0, "File view": 43.2, "Year": 25.2, "Growth": 39.0, "Rollover": 42.0, "Help": 26.4, "Cards": 31.2,
          "Numbers": 60.0, "Tasks": 55.2}
PT_PER_UNIT, NAV_SPARE = 5.4, 1.0


def nav(ws, row, here, last="M"):
    """The links block. The Key Dates link carries the count of open key dates overdue or due in the next 7 days, and turns
    red when any is overdue, so a date about to pass shows on every page. Each link is merged across as many of the page's own
    columns, from C, as its label needs, never through a hidden column; a link that would pass the page's last column starts the
    next row at C, so on a page of few wide columns the links take two or three rows and none is cut."""
    targets = [("Today", "Today"), ("Key Dates", "Key Dates"), ("File view", "File view"), ("Year", "Year"), ("Growth", "Growth"), ("Rollover", "Rollover"), ("Help", "Help"),
               ("Cards", "Cards"), ("Numbers", "All numbers"), ("Tasks", "Tasks table")]
    put(ws, f"B{row}", "Go to:", U_LABEL)
    end = column_index_from_string(last)

    def room(i):
        d = ws.column_dimensions.get(get_column_letter(i))   # .get: never adds a column entry
        return 8.43 * PT_PER_UNIT if d is None else None if d.hidden else (d.width or 8.43) * PT_PER_UNIT

    def span(start):
        """The last column of a run from start that holds the label, or None when it would pass the last column or a hidden one."""
        have, i = 0.0, start
        while i <= end and room(i) is not None:
            have += room(i)
            if have >= need:
                return i
            i += 1
        return None

    c_ = 3
    for sheet, label in targets:
        if sheet == here:
            continue
        need = NAV_PT[sheet] + NAV_SPARE
        to = span(c_)
        while to is None and c_ <= end:          # skip a narrow or hidden column, or start the next row
            c_ += 1
            to = span(c_)
        if to is None:
            row, c_ = row + 1, 3
            to = span(c_)
        if to is None:
            raise ValueError(f"{ws.title}: no room for the {label} link from column C to {last}")
        text = f'"{label}"'
        if sheet == "Key Dates":
            text = f'"{label} ("&({NAV["overdue"]}+{NAV["in7"]})&")"'
        ref = f"{get_column_letter(c_)}{row}"
        put(ws, ref, f'=HYPERLINK("#\'{sheet}\'!A1",{text})', U_LINK, merge_to=f"{get_column_letter(to)}{row}" if to > c_ else None)
        if sheet == "Key Dates":
            ws.conditional_formatting.add(ref, FormulaRule(formula=[f"{NAV['overdue']}>0"],
                                                           font=Font(name=UI, size=10, bold=True, color=RED, underline="single")))
        c_ = to + 1


def tile(ws, a, b, row, value, font, fill, align=PAD):
    """One row of a card: merged a:b. The card's outline is drawn afterwards with frame()."""
    return put(ws, f"{a}{row}", value, font, fill, merge_to=f"{b}{row}", align=align)


def band(ws, row, title, hint="", first="B", last="M", split="G", fill=SECTION, font=U_BAND):
    """The filled title band of a panel: its name on the left, one line on what it is on the right."""
    if hint:
        before = get_column_letter(column_index_from_string(split) - 1)
        put(ws, f"{first}{row}", title, font, fill, merge_to=f"{before}{row}", align=PAD)
        put(ws, f"{split}{row}", hint, U_LABEL, fill, merge_to=f"{last}{row}",
            align=Alignment(horizontal="right", vertical="center", indent=1))
    else:
        put(ws, f"{first}{row}", title, font, fill, merge_to=f"{last}{row}", align=PAD)
    ws.row_dimensions[row].height = 24


def frame(ws, r1, r2, first="B", last="M", side=FRAME):
    """Outline the block first{r1}:last{r2}. Only the outer edges change; borders inside are kept."""
    c1, c2 = column_index_from_string(first), column_index_from_string(last)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            if r not in (r1, r2) and c not in (c1, c2):
                continue
            cell = ws.cell(row=r, column=c)
            b = cell.border
            cell.border = Border(left=side if c == c1 else b.left, right=side if c == c2 else b.right,
                                 top=side if r == r1 else b.top, bottom=side if r == r2 else b.bottom)


def panel(ws, r1, r2, first="B", last="M", side=FRAME):
    """Outline a panel and enter it in PANELS, so the frame check finds it without knowing its rows."""
    frame(ws, r1, r2, first, last, side)
    PANELS.append((ws.title, first, r1, last, r2))


def rule_above(ws, row, first="B", last="M", side=DIV):
    """A divider along the top of one row, across first:last."""
    for c in range(column_index_from_string(first), column_index_from_string(last) + 1):
        cell = ws.cell(row=row, column=c)
        b = cell.border
        cell.border = Border(left=b.left, right=b.right, top=side, bottom=b.bottom)


def input_cell(ws, ref, value, merge_to=None, font=U_BOLD, align=PAD, fmt="@"):
    """A yellow, unlocked cell a person types or chooses in, entered in INPUTS."""
    put(ws, ref, value, font, PICKER, merge_to=merge_to, border=BOX, align=align)
    for row in ws[f"{ref}:{merge_to or ref}"]:
        for c in row:
            c.protection = UNLOCK
    ws[ref].number_format = fmt
    INPUTS.append((ws.title, f"{ref}:{merge_to}" if merge_to else ref))


def click_counter(ws, ref):
    """The cell a paging control is linked to: unlocked, as a control needs, holding PAGE_HOME, its number not shown.
    Returns the count of clicks down from PAGE_HOME as a formula fragment; a cell that holds no number counts as none."""
    c = put(ws, ref, PAGE_HOME, U_S)
    c.protection, c.number_format = UNLOCK, ";;;"
    LINKED.append((ws.title, ref))
    cell = "$" + ref[0] + "$" + ref[1:]
    return f"{PAGE_HOME}-IF(ISNUMBER({cell}),INT({cell}),{PAGE_HOME})"


def figure(ws, ref, label, refs, font=U_BOLD, fmt="0", align=NUM, fill=None, merge_to=None, border=None):
    """A page cell that shows one Numbers cell, entered in FIGURES so a check can compare the two."""
    c = put(ws, ref, f"={refs[label]}", font, fill, merge_to=merge_to, align=align, border=border)
    c.number_format = fmt
    FIGURES.append((ws.title, ref, label))
    return c


def lines(ws, start, items, refs, first, value_col):
    """Label and figure lines, one per row from start: (label, Numbers label, number format), the label from first
    to the column before value_col. Returns the next row."""
    label_to = get_column_letter(column_index_from_string(value_col) - 1)
    for i, (label, source, fmt) in enumerate(items):
        r = start + i
        put(ws, f"{first}{r}", label, U_TEXT, merge_to=f"{label_to}{r}" if label_to != first else None, align=PAD, border=Border(top=THIN))
        figure(ws, f"{value_col}{r}", source, refs, fmt=fmt, border=Border(top=THIN))
        ws.row_dimensions[r].height = 21
    return start + len(items)


# ------------------------------------------------------------------ the one list mechanism
def col(label, c1, c2, body, font=U_TEXT, main=False):
    """One visible column of a list: its heading, the columns it spans, and body(m, rank), the text of a row whose
    item sits at table position m and is number rank in the list. The main column carries the empty-list message."""
    return dict(label=label, c1=c1, c2=c2, body=body, font=font, main=main)


def scroll_list(ws, add_name, top, pid, title, hint, key, n, capacity, cols, empty='"None"', helpers=None, rules=(), span=None,
                lead=0, foot=None, first="B", last="M", split="G", side=FRAME, fill=SECTION, font=U_BAND):
    """Draw one list as a panel from row top: title band, control row, column headings, then one page of n rows over key.

    key       a named helper column: a number on every row that belongs in the list, smallest first; anything else is left out
    capacity  the rows of the table behind key: the most items the list can ever hold
    helpers   {hidden column: body(m)} extra per-row cells the colouring rules read (a flag, say), beside the position in O
    rules     (formula(row), FormulaRule keywords): conditional formats over the window, written for its first row
    span      body(m): the date of an item as text, for a list ordered by date; its counter then leads with the dates on screen
    lead      rows kept free between the band and the control row, which the caller has already drawn (the Coming up tiles)
    foot      a formula for one line under the rows, inside the panel (a link to the page with the whole list)
    Returns the pager record and the row after the panel.
    """
    strip = top + 1 + lead
    head = strip + 1
    rows = [head + k for k in range(1, n + 1)]
    count, start, pages, page = f"$O${strip}", f"$P${strip}", f"$Q${strip}", f"$U${strip}"
    band(ws, top, title, hint, first=first, last=last, split=split, fill=fill, font=font)

    # control row: how many items and pages there are, the page shown, and what is on screen
    clicks = click_counter(ws, f"M{strip}")
    ws[f"O{strip}"] = f"=COUNT({key})"
    ws[f"Q{strip}"] = f"=MAX(1,ROUNDUP({count}/{n},0))"     # pages
    ws[f"U{strip}"] = f"=MOD({clicks},{pages})"             # page index, from 0: clicks down from home, wrapped around the pages
    ws[f"P{strip}"] = f"={page}*{n}+1"                      # the first item on screen
    counter = f'{start}&" to "&MIN({count},{start}+{n - 1})&" of "&{count}'
    if span:   # the dates of the first and the last row on screen, read through their position cells
        ws[f"T{strip}"] = f"=IF({count}=0,0,INDEX($O${rows[0]}:$O${rows[-1]},MIN({count},{start}+{n - 1})-{start}+1))"
        ws[f"R{strip}"] = "=" + at(f"$O${rows[0]}", span(f"$O${rows[0]}"))
        ws[f"S{strip}"] = "=" + at(f"$T${strip}", span(f"$T${strip}"))
        counter = f'IF($R${strip}=$S${strip},$R${strip},$R${strip}&" to "&$S${strip})&"  ·  "&' + counter
    counter = f'IF({count}=0,"nothing to show",{counter})&IF({page}>0,"  ·  not at the top","")'
    put(ws, f"{first}{strip}", "=" + counter, U_LABEL, merge_to=f"J{strip}", align=PAD)
    ws.conditional_formatting.add(f"{first}{strip}:J{strip}", FormulaRule(formula=[f"{page}>0"], fill=FLAG_AMBER))   # left on a later page
    put(ws, f"K{strip}", f'="page "&({page}+1)&" of "&{pages}', U_LABEL, merge_to=f"L{strip}", align=Alignment(horizontal="right", vertical="center", indent=1))
    add_name(f"st_{pid}", f"'{ws.title}'!$M${strip}")
    ws.row_dimensions[strip].height = STRIP_H

    for c in range(column_index_from_string(first), column_index_from_string(last) + 1):
        ws.cell(row=head, column=c).fill = CARD
    for c_ in cols:
        put(ws, f"{c_['c1']}{head}", c_["label"], U_SB, CARD, merge_to=f"{c_['c2']}{head}" if c_["c2"] != c_["c1"] else None, align=PAD)
    rule_above(ws, head, first, last)
    ws.row_dimensions[head].height = HEAD_H

    for k, r in enumerate(rows, start=1):
        rank = f"{start}+{k - 1}" if k > 1 else start
        ws[f"O{r}"] = f"=IFERROR(MATCH(SMALL({key},{rank}),{key},0),0)"   # the row's one search: its item's position in the table
        m = f"$O{r}"
        for letter, body in (helpers or {}).items():
            ws[f"{letter}{r}"] = "=" + at(m, body(m))
        for c_ in cols:
            f = at(m, c_["body"](m, f"({rank})"))
            if c_["main"]:
                f = f'IF({count}=0,{empty if k == 1 else chr(34) * 2},{f})'
            put(ws, f"{c_['c1']}{r}", "=" + f, c_["font"], merge_to=f"{c_['c2']}{r}" if c_["c2"] != c_["c1"] else None, align=PADWRAP)
        list_row(ws, f"{first}{r}:{last}{r}")
        ws.row_dimensions[r].height = LIST_H
    window = f"{first}{rows[0]}:{last}{rows[-1]}"
    for formula, style in rules:
        ws.conditional_formatting.add(window, FormulaRule(formula=[formula(rows[0])], **style))
    end = rows[-1]
    if foot:
        end += 1
        put(ws, f"{first}{end}", foot, U_LINK, merge_to=f"{last}{end}", align=PAD)
        list_row(ws, f"{first}{end}:{last}{end}")
        ws.row_dimensions[end].height = HEAD_H
    panel(ws, top, end, first, last, side)
    pager = dict(kind="list", id=pid, sheet=ws.title, title=title, key=key, n=n, step=1, min=0, max=PAGE_MAX, value=PAGE_HOME, capacity=capacity,
                 start=f"M{strip}", start_name=f"st_{pid}", beside=f"N{rows[0]}:N{rows[-1]}", rows=rows, strip=strip, head=head, window=window,
                 count=f"O{strip}", first=f"P{strip}", pages=f"Q{strip}", page=f"U{strip}", page_text=f"K{strip}", counter=f"{first}{strip}",
                 counter_range=f"{first}{strip}:J{strip}", dated=bool(span), main=next(c_["c1"] for c_ in cols if c_["main"]), cols=[(c_["label"], c_["c1"], c_["c2"], bool(c_["font"].b)) for c_ in cols],
                 helpers=sorted(helpers or {}), foot=f"{first}{end}" if foot else None)
    return pager, end + 2


def task_rules():
    """Colours of a task list, read from the row's hidden flag (P), hygiene (Q) and watch (R) cells: red text for
    overdue, work now and not docketed; amber for due soon; pink for a hard date."""
    return [(lambda r: f'OR($P{r}="Overdue",$P{r}="Work now",$Q{r}="NOT DOCKETED")', dict(font=RED_TEXT)),
            (lambda r: f'$P{r}="Due soon"', dict(fill=FLAG_AMBER, stopIfTrue=True)),
            (lambda r: f'$R{r}<>""', dict(fill=BAND_RED))]


ALERT_RULES = [(lambda r: f'$P{r}="Follow-up due"', dict(fill=FLAG_AMBER, stopIfTrue=True)),   # a list whose rows carry an Alert in P
               (lambda r: f'$P{r}<>""', dict(font=RED_TEXT))]
# The Numbers label of the count of open tasks in each bucket: the figures on the Coming up tiles, and what Copilot quotes
BUCKET_LABELS = {"Overdue": "Overdue tasks", "This week": "Open tasks due this week", "Next week": "Open tasks due next week",
                 "Later this month": "Open tasks due later this month", "After this month": "Open tasks due after this month",
                 NO_DUE: "Open tasks with no due date"}
TASK_HELPERS = {"P": lambda m: f"INDEX(tsk_Flag,{m})", "Q": lambda m: f"INDEX(tsk_Hygiene,{m})", "R": lambda m: f"INDEX(tsk_Watch,{m})"}


def asked_by(m):
    """ for SAMPLE Partner A: who asked for a task, when RequestedBy is filled; nothing when it is not."""
    return f'&IF(INDEX(tsk_RequestedBy,{m})&""="","",IF(INDEX(tsk_Kind,{m})="Undertaking"," to "," for ")&INDEX(tsk_RequestedBy,{m}))'


def task_what(m, _rank):
    return f'IF(INDEX(tsk_Kind,{m})="To-do","",INDEX(tsk_Kind,{m})&": ")&INDEX(tsk_Title,{m})' + asked_by(m)


def flag_text(m):
    """A task's flag as a list shows it: an overdue one says how late it is (1 day late, 14 days late); others as flagged."""
    late = f"(INT(cfg_Today)-INT(INDEX(tsk_DueDate,{m})))"
    return f'IF(INDEX(tsk_Flag,{m})="Overdue",{late}&IF({late}=1," day late"," days late"),INDEX(tsk_Flag,{m}))'


def task_status(m, _rank):
    return (f'INDEX(tsk_Status,{m})&IF(INDEX(tsk_Flag,{m})="","","  ·  "&{flag_text(m)})'
            f'&IF(INDEX(tsk_Hygiene,{m})="","",CHAR(10)&INDEX(tsk_Hygiene,{m}))')


# ------------------------------------------------------------------ Today
def build_today(ws, refs, add_name):
    page(ws, GRID12)
    n = refs
    pagers = []
    ws.row_dimensions[2].height = 34
    put(ws, "B2", '="Today  ·  "&TEXT(cfg_Today,"ddd mmm d, yyyy")', U_TITLE, merge_to="H2")
    put(ws, "I2", f'="FY"&cfg_FYCode&"  ·  "&IF(cfg_WorkbookStatus="Closed","closed workbook: read only","workbook open")&"  ·  {K.TAG}"',
        U_SUB, merge_to="M2", align=Alignment(horizontal="right", vertical="center"))

    # helper cells for conditional formatting (column O is hidden)
    loaded = n["Time loaded to"]
    stale = f"INT(cfg_Today)-{loaded}>7"
    ws["O4"] = f"={n['Ahead (+) / behind (-) pace']}"
    ws["O5"] = f'=IF({n["Health"]}="All good",0,1)'  # follows Health, which also catches a typed-over gate cell
    ws["O6"] = f"={n['Ahead (+) / behind (-) weekly pace']}"
    ws["O7"] = f"=IF({n['Ahead (+) / behind (-) YTD']}<0,1,0)"          # the year card's line turns red when behind
    ws["O8"] = f"=IF({n['Setup gaps']}>0,1,0)"                           # the setup line turns amber; never the health colour
    ws["O9"] = f"=IF(ISNUMBER({loaded}),IF({stale},1,0),0)"              # the time stamp turns amber after a week

    # 1. numbers: four cards in one panel, each line one row and short enough not to be cut; then the time stamp
    band(ws, 4, "Your numbers", "Hours that count toward your target, and whether the workbook is healthy")
    cards = [
        ("B", "C", "This week",
         f'=TEXT({n["Hours counted to target this week"]},"0.0")&" / "&TEXT({n["Weekly target"]},"0.0")',
         bar(n["Hours counted to target this week"], n["Weekly target"], 14),
         f'=TEXT({n["Ahead (+) / behind (-) weekly pace"]},"+0.0;-0.0;0.0")&" vs weekly pace"', None),
        ("D", "F", "This month: hours counted",
         f'=TEXT({n["Hours counted to target MTD"]},"0.0")&" / "&TEXT({n["Monthly target (hours counted)"]},"0")',
         bar(n["Hours counted to target MTD"], n["Monthly target (hours counted)"]),
         f'=TEXT({n["Ahead (+) / behind (-) pace"]},"+0.0;-0.0;0.0")&" vs pace"',
         f'=TEXT({n["Needed per remaining working day"]},"0.0")&" a day to finish"'),
        ("G", "I", "This fiscal year: hours counted",
         f'=TEXT({n["Hours counted to target YTD"]},"0.0")&" / "&TEXT({n["Fiscal year target (from HistoryStart)"]},"0")',
         bar(n["Hours counted to target YTD"], n["Fiscal year target (from HistoryStart)"]),
         f'=TEXT({n["Ahead (+) / behind (-) YTD"]},"+0.0;-0.0;0.0")&" vs target to date"',
         f'=TEXT({n["Needed per remaining month"]},"0.0")&" a month to finish"'),
        ("J", "M", "Workbook health", f"={n['Health']}",
         f'=IF({n["Writes blocked"]}>0,"Copilot will not write until this is fixed",IF({n["Needs attention"]}>0,"Copilot lists the fixes when you start","Nothing to fix"))',
         f'=IF({n["Setup gaps"]}=0,"Setup complete","Setup: "&{n["First setup gap"]})',
         f"={n['first_link']}"),
    ]
    for a, b, label, value, line3, line4, line5 in cards:
        health = a == "J"
        tile(ws, a, b, 5, label, U_LABEL, CARD)
        tile(ws, a, b, 6, value, U_BIG, CARD)
        tile(ws, a, b, 7, line3, U_CARD if health else U_BAR, CARD)
        tile(ws, a, b, 8, line4, U_CARD, CARD)
        tile(ws, a, b, 9, line5, U_LINK if health else U_CARD, CARD)
        frame(ws, 5, 9, a, b, DIV)
    for r_, h in ((5, 18), (6, 30), (7, 16), (8, 18), (9, 18)):
        ws.row_dimensions[r_].height = h
    # the time stamp: how far TimeLog goes, so a gap in loading shows before the figures above mislead
    put(ws, "B10", f'=IF(ISNUMBER({loaded}),"Time loaded to "&TEXT({loaded},"ddd mmm d, yyyy")'
                   f'&IF({stale},"  ·  more than a week old: type time with an Intapp report",""),'
                   '"No time loaded  ·  type time with an Intapp report or screenshot")',
        U_LABEL, merge_to="M10", align=PAD)
    rule_above(ws, 10)
    ws.row_dimensions[10].height = 20
    panel(ws, 4, 10)
    ws.conditional_formatting.add("J8:M8", FormulaRule(formula=["$O$8>0"], font=Font(name=UI, size=10, bold=True, color="8A5A00")))   # first: the red rule stops later ones
    ws.conditional_formatting.add("J5:M9", FormulaRule(formula=["$O$5>0"], fill=FLAG_RED, stopIfTrue=True))
    ws.conditional_formatting.add("J5:M9", FormulaRule(formula=["$O$5=0"], fill=GOOD))
    ws.conditional_formatting.add("B8:C8", FormulaRule(formula=["$O$6<0"], font=Font(name=UI, size=10, color=RED)))
    ws.conditional_formatting.add("B8:C8", FormulaRule(formula=["$O$6>=0"], font=Font(name=UI, size=10, color=GREEN)))
    ws.conditional_formatting.add("D8:F8", FormulaRule(formula=["$O$4<0"], font=Font(name=UI, size=10, color=RED)))
    ws.conditional_formatting.add("D8:F8", FormulaRule(formula=["$O$4>=0"], font=Font(name=UI, size=10, color=GREEN)))
    ws.conditional_formatting.add("G8:I8", FormulaRule(formula=["$O$7>0"], font=Font(name=UI, size=10, color=RED)))
    ws.conditional_formatting.add("G8:I8", FormulaRule(formula=["$O$7=0"], font=Font(name=UI, size=10, color=GREEN)))
    ws.conditional_formatting.add("B10:M10", FormulaRule(formula=["$O$9=1"], fill=FLAG_AMBER))

    # 2. talking to Copilot: six word tiles, the replies, and the start line box
    band(ws, 12, "Talk to Copilot", "Copilot inside Excel. Paste the start line, then type a word, say what happened, or ask. Nothing is written until you reply.", split="D")
    pairs = [("B", "C"), ("D", "E"), ("F", "G"), ("H", "I"), ("J", "K"), ("L", "M")]
    for i, ((a, b), (word, sub, hint)) in enumerate(zip(pairs, K.WORDS)):
        dark = i == 0
        tile(ws, a, b, 13, word, U_WORD if dark else U_WORD2, CARD_DARK if dark else CARD)
        tile(ws, a, b, 14, sub, U_WORD_SUB if dark else U_WORD2_SUB, CARD_DARK if dark else CARD)
        tile(ws, a, b, 15, hint, U_WORD_SUB if dark else U_WORD2_SUB, CARD_DARK if dark else CARD, align=PADWRAP)
        frame(ws, 13, 15, a, b, DIV)
    ws.row_dimensions[13].height = 24
    ws.row_dimensions[15].height = 30
    put(ws, "B16", K.REPLY_LINE, U_LABEL, merge_to="M16", align=Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1))
    ws.row_dimensions[16].height = 32
    put(ws, "B17", None, U_LABEL, merge_to="M17")
    ws.row_dimensions[17].height = 5
    put(ws, "B18", "Start line  ·  your first message each session, in Copilot inside Excel. Click the box below, press Ctrl+C, paste it.",
        U_SUBHEAD, CARD, merge_to="M18", align=PAD)
    rule_above(ws, 18)
    ws.row_dimensions[18].height = 22
    put(ws, "B19", updates.pick(updates.START_NAME), U_CARD, merge_to="M19", align=Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1))
    rule_above(ws, 19)
    ws.row_dimensions[19].height = 60
    # the wording in force: the built-in text, or a text update pasted on the Updates sheet (which says why one is not used)
    put(ws, "B20", '="Rules and cards: text version "&upd_Version&IF(upd_OK,"  ·  from a text update",IF(upd_Pasted>0,'
                   '"  ·  built-in text; the update pasted on the Updates tab is not in force","  ·  built-in text"))',
        U_LABEL, merge_to="M20", align=Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1))
    rule_above(ws, 20)
    ws.row_dimensions[20].height = 18
    panel(ws, 12, 20)

    # 3. the day: five lists, each a window with its own start cell. The four task lists are stacked full width: at half
    #    width a title has about 31 characters a line and a file name about 9, and the sample's own rows would be cut.
    put(ws, "B22", "Your day", U_HEAD, merge_to="C22")
    put(ws, "D22", "Kept current from the Tasks table. The arrows beside a list turn its pages: down for the next, up for the one before.", U_LABEL, merge_to="M22", align=RIGHT)
    ws.row_dimensions[22].height = 26
    tasks = TABLE["Tasks"]["rows"]
    due_at = lambda m: due_text(f"INDEX(tsk_DueDate,{m})")    # noqa: E731
    due = lambda m, _r: due_at(m)                             # noqa: E731
    on_file = lambda m, _r: f"INDEX(tsk_File,{m})"            # noqa: E731
    task_cols = lambda first_col: [first_col, col("What", "D", "H", task_what, main=True), col("File", "I", "J", on_file), col("Status", "K", "M", task_status)]   # noqa: E731

    pager, r = scroll_list(ws, add_name, 23, "Focus", "Today's five", "Picked with morning or evening", "tsk_FocusKey", TODAY_ROWS, tasks,
                           [col("#", "B", "B", lambda m, rank: f'{rank}&"."', U_BOLD), col("What", "C", "H", lambda m, _r: f"INDEX(tsk_Title,{m})" + asked_by(m), U_BOLD, main=True),
                            col("File", "I", "K", on_file), col("Due", "L", "M", due)],
                           empty='"Nothing picked yet. Type: morning"')
    pagers.append(pager)

    pager, r = scroll_list(ws, add_name, r, "Hard", "Key dates: court dates, deadlines, undertakings", "Dated ones; hard to-dos too. Your docket or diary is the record.",
                           "tsk_WatchKey", WATCH_ROWS, tasks,
                           [col("Due", "B", "C", lambda m, _r: due_at(m) + f'&IF(INDEX(tsk_Time,{m})&""="","",CHAR(10)&INDEX(tsk_Time,{m}))', U_RED),
                            col("Start by", "D", "D", lambda m, _r: f'IF(ISNUMBER(INDEX(tsk_WorkBy,{m})),TEXT(INDEX(tsk_WorkBy,{m}),"mmm d"),"")', U_RED),
                            col("What", "E", "I", task_what, U_RED, main=True), col("File", "J", "K", on_file, U_RED),
                            col("Status", "L", "M", lambda m, _r: (f'{flag_text(m)}&IF(AND(INDEX(tsk_Flag,{m})<>"",INDEX(tsk_Hygiene,{m})<>""),CHAR(10),"")'
                                                                    f'&INDEX(tsk_Hygiene,{m})'), U_RED)],
                           empty='"Nothing open. Say a court date, deadline or undertaking to add one."', helpers={k_: TASK_HELPERS[k_] for k_ in "PQ"}, span=due_at,
                           rules=[(lambda r_: f'OR($P{r_}="Overdue",$P{r_}="Work now",$Q{r_}="NOT DOCKETED")', dict(fill=FLAG_RED, stopIfTrue=True)),
                                  (lambda r_: f"$O{r_}>0", dict(fill=BAND_RED))],
                           foot='=HYPERLINK("#\'Key Dates\'!A1","All on the Key Dates page")', split="H", side=FRAME_RED, fill=FLAG_RED, font=U_BAND_RED)
    pagers.append(pager)

    pager, r = scroll_list(ws, add_name, r, "Now", "Overdue and this week", "Every open task that is overdue or due from today to Sunday, overdue first. Red text: overdue. Pink: a hard date.",
                           "tsk_NowKey", NOW_ROWS, tasks, task_cols(col("Due", "B", "C", due)),
                           empty='"Nothing overdue or due this week. Good. Coming up is below."', helpers=TASK_HELPERS, rules=task_rules(), span=due_at, split="E")
    pagers.append(pager)

    # Coming up: three tiles, one per bucket, each with its count; the click counter beside them picks the tile the list shows
    tiles, chosen = r + 1, f"$P${r + 1}"
    ws[f"P{tiles}"] = f"=1+MOD({click_counter(ws, f'M{tiles}')},{len(COMING_BUCKETS)})"   # the tile shown: clicks from home, wrapped around the tiles
    add_name(TILE, f"'{ws.title}'!{chosen}")
    for i, (bucket, (a, b)) in enumerate(zip(COMING_BUCKETS, (("B", "D"), ("E", "G"), ("H", "J"))), start=1):
        tile_text = f'="{bucket} "&{n[BUCKET_LABELS[bucket]]}&IF({chosen}={i},"  ·  shown below","")'
        put(ws, f"{a}{tiles}", tile_text, U_SB, CARD, merge_to=f"{b}{tiles}", align=PAD)
        frame(ws, tiles, tiles, a, b, DIV)
        ws.conditional_formatting.add(f"{a}{tiles}:{b}{tiles}", FormulaRule(formula=[f"{chosen}={i}"], fill=SECTION, font=Font(name=UI, size=10, bold=True, color=NAVY)))
    add_name("td_Coming", f"'{ws.title}'!$M${tiles}")
    ws.row_dimensions[tiles].height = STRIP_H + 2
    pagers.append(dict(kind="choice", id="ComingTile", sheet=ws.title, title="Coming up tile", start=f"M{tiles}", start_name="td_Coming", min=0,
                       max=PAGE_MAX, step=1, value=PAGE_HOME, choices=len(COMING_BUCKETS), beside=f"N{tiles}:N{tiles}", first=f"P{tiles}",
                       tiles=[f"{a}{tiles}:{b}{tiles}" for a, b in ("BD", "EG", "HJ")]))
    pager, r = scroll_list(ws, add_name, r, "Coming", "Coming up", "Open tasks due after this Sunday. The arrows beside the tiles pick next week, later this month or after this month.",
                           "tsk_ComingKey", COMING_ROWS, tasks, task_cols(col("Due", "B", "C", due)),
                           empty=f'"Nothing due "&LOWER(CHOOSE({chosen},' + ",".join(f'"{b}"' for b in COMING_BUCKETS) + '))&". The arrows beside the tiles pick another."',
                           helpers=TASK_HELPERS, rules=task_rules(), span=due_at, lead=1, split="D")
    pagers.append(pager)

    pager, r = scroll_list(ws, add_name, r, "NoDue", NO_DUE, "Open tasks with no due date: highest priority first, then oldest first",
                           "tsk_NoDueKey", NO_DUE_ROWS, tasks, task_cols(col("Priority", "B", "C", lambda m, _r: f'INDEX(tsk_Priority,{m})&""')),
                           empty='"Every open task has a due date. Dated tasks are in the lists above."', split="D")
    pagers.append(pager)

    parts = [("Follow-ups due or overdue", "Activity follow-ups due"), ("Feedback awaiting action", "Feedback to act on"),
             ("Conflict checks to run", "Conflict checks to run"), ("Files with an alert", "Files needing a look")]
    also = "=MID(" + "&".join(f'IF({n[k]}>0,"   ·   {lab}: "&{n[k]},"")' for k, lab in parts) + ",8,400)"
    put(ws, f"B{r}", "Also waiting", U_SUBHEAD, CARD, merge_to=f"C{r}", align=PAD)
    put(ws, f"D{r}", also, U_AMBER, merge_to=f"M{r}", align=PAD)
    ws.row_dimensions[r].height = 22
    frame(ws, r, r, "B", "C", DIV)
    panel(ws, r, r)
    nav(ws, r + 2, "Today")
    hide_helpers(ws)
    protect(ws)
    return pagers


# ------------------------------------------------------------------ Key Dates
KD_SUBTITLE = "Court dates, hearings, filing, service, closing and contract deadlines, undertakings and Hard tasks."


def build_key_dates(ws, refs, add_name):
    """Every open key date on every file, in one place: counts, the whole list, what is not docketed or verified,
    undertakings, and what was completed lately. The same tasks the Today page's red window lists."""
    page(ws, DEAD_GRID)
    pagers = []
    put(ws, "B2", "Key Dates", U_TITLE, merge_to="E2")
    put(ws, "F2", KD_SUBTITLE, U_SUB, merge_to="M2",
        align=Alignment(horizontal="right", vertical="center"))
    ws.row_dimensions[2].height = 34
    put(ws, "B3", DOCKET_LINE, U_RED, merge_to="M3", align=PAD)
    ws.row_dimensions[3].height = 20

    # 1. count tiles: plain figures, each one a Numbers cell
    band(ws, 4, "At a glance", "Open hard dates with a due date. Next 30 days includes the next 7.")
    for a, b, label, source, alarm in (("B", "C", "Overdue", "Hard dates overdue", FLAG_RED), ("D", "E", "Next 7 days", "Hard dates in 7 days", None),
                                       ("F", "G", "Next 30 days", "Hard dates in 30 days", None), ("H", "I", "Later", "Hard dates later", None),
                                       ("J", "K", "Not docketed", "Dates not docketed", FLAG_RED), ("L", "M", "Unverified", "Dates unverified", FLAG_AMBER)):
        tile(ws, a, b, 5, label, U_LABEL, CARD)
        figure(ws, f"{a}6", source, refs, font=U_BIG, fill=CARD, align=PAD, merge_to=f"{b}6")
        frame(ws, 5, 6, a, b, DIV)
        if alarm:
            ws.conditional_formatting.add(f"{a}5:{b}6", FormulaRule(formula=[f"${a}$6>0"], fill=alarm))
    ws.row_dimensions[5].height, ws.row_dimensions[6].height = 18, 30
    panel(ws, 4, 6)

    tasks = TABLE["Tasks"]["rows"]
    date_at = lambda name: (lambda m: due_text(f"INDEX(tsk_{name},{m})"))   # noqa: E731
    due_at = date_at("DueDate")
    text = lambda name: (lambda m, _r: f'INDEX(tsk_{name},{m})&""')          # noqa: E731
    left = lambda m, _r: f'IF(ISNUMBER(INDEX(tsk_DueDate,{m})),INDEX(tsk_DueDate,{m})-cfg_Today,"")'   # noqa: E731
    start_by = lambda m, _r: f'IF(ISNUMBER(INDEX(tsk_WorkBy,{m})),TEXT(INDEX(tsk_WorkBy,{m}),"mmm d"),"")'   # noqa: E731
    hygiene = lambda m: f"INDEX(tsk_Hygiene,{m})"   # noqa: E731

    def dated(font=U_TEXT):
        """The columns every list of open hard dates starts with: due, days left, start by, what, kind, file."""
        return [col("Due", "B", "B", lambda m, _r: due_at(m), font), col("Days", "C", "C", left, font), col("Start by", "D", "D", start_by, font),
                col("What", "E", "G", lambda m, _r: f"INDEX(tsk_Title,{m})" + asked_by(m), font, main=True), col("Kind", "H", "H", text("Kind"), font), col("File", "I", "I", text("File"), font)]

    r = 8
    pager, r = scroll_list(ws, add_name, r, "AllHard", "All hard dates", "Every dated one, nearest first. Days: days left, negative when overdue. Start by: the cushion before the date.",
                           "tsk_WatchKey", HARD_ROWS, tasks,
                           dated(U_RED) + [col("Time and place", "J", "K", lambda m, _r: (f'INDEX(tsk_Time,{m})&IF(AND(INDEX(tsk_Time,{m})&""<>"",INDEX(tsk_Place,{m})&""<>""),", ","")'
                                                                                           f'&INDEX(tsk_Place,{m})'), U_RED),
                                           col("Docket", "L", "M", text("Hygiene"), U_RED)],
                           empty='"No open key dates. For ordinary due dates, see Today: Overdue and this week."', helpers={k_: TASK_HELPERS[k_] for k_ in "PQ"}, span=due_at,
                           rules=[(lambda r_: f'OR($P{r_}="Overdue",$P{r_}="Work now",$Q{r_}="NOT DOCKETED")', dict(fill=FLAG_RED, stopIfTrue=True)),
                                  (lambda r_: f"$O{r_}>0", dict(fill=BAND_RED))],
                           split="E", side=FRAME_RED, fill=FLAG_RED, font=U_BAND_RED)
    pagers.append(pager)

    pager, r = scroll_list(ws, add_name, r, "Docket", "Needs your attention", "Court dates, hearings, filing and closing deadlines that are not docketed, or that nobody else has verified",
                           "tsk_DocketKey", DOCKET_ROWS, tasks,
                           dated() + [col("Docket", "J", "M", lambda m, _r: (f'{hygiene(m)}&IF({hygiene(m)}="NOT DOCKETED",": enter it in your docket or diary, then say so",'
                                                                             f'IF({hygiene(m)}="UNVERIFIED",": say who verified it",""))'), U_RED)],
                           empty='"Nothing to docket or verify. Each Friday, compare with your docket or diary."', span=due_at, split="E")
    pagers.append(pager)

    pager, r = scroll_list(ws, add_name, r, "Undertakings", "Undertakings", "Open undertakings, nearest first, and who each was given to",
                           "tsk_UndertakingKey", UNDERTAKING_ROWS, tasks,
                           [col("Due", "B", "B", lambda m, _r: due_at(m)), col("Days", "C", "C", left), col("What", "D", "G", text("Title"), main=True),
                            col("Given to", "H", "H", text("RequestedBy")), col("File", "I", "I", text("File")), col("Status", "J", "M", task_status)],
                           empty='"No open undertakings. Say one when you give it, and to whom."', helpers={k_: TASK_HELPERS[k_] for k_ in "PQ"}, rules=task_rules()[:2], span=due_at)
    pagers.append(pager)

    done_at = date_at("Completed")
    pager, r = scroll_list(ws, add_name, r, "Done", "Recently completed", f"Hard dates marked Done in the last {DONE_DAYS} days, latest first: check what was done, and when",
                           "tsk_DoneKey", DONE_ROWS, tasks,
                           [col("Completed", "B", "B", lambda m, _r: done_at(m)), col("Was due", "C", "D", lambda m, _r: f'IF(ISNUMBER(INDEX(tsk_DueDate,{m})),TEXT(INDEX(tsk_DueDate,{m}),"mmm d"),"")'),   # an undated item had no due date
                            col("What", "E", "G", text("Title"), main=True), col("Kind", "H", "H", text("Kind")), col("File", "I", "I", text("File")),
                            col("How long ago", "J", "M", lambda m, _r: f'INT(cfg_Today-INDEX(tsk_Completed,{m}))&IF(INT(cfg_Today-INDEX(tsk_Completed,{m}))=1," day ago"," days ago")')],
                           empty=f'"No hard date completed in the last {DONE_DAYS} days. Older ones: the Tasks table."', span=done_at, split="E")
    pagers.append(pager)
    nav(ws, r, "Key Dates")
    hide_helpers(ws)
    protect(ws)
    return pagers


# ------------------------------------------------------------------ File view
def build_file(ws, add_name, default_label):
    page(ws, FILE_GRID)
    pagers = []
    put(ws, "B2", "File view", U_TITLE, merge_to="E2")
    put(ws, "F2", "One file at a time. A file is one client matter; its number is the Intapp matter number.", U_SUB, merge_to="M2",
        align=Alignment(horizontal="right", vertical="center"))
    ws.row_dimensions[2].height = 34

    # picker strip and facts: one panel. The picker lists "file number, short name"; O4 finds the row, P4 gives its number.
    put(ws, "B4", "Choose a file", U_SUBHEAD, CARD, align=PAD)
    input_cell(ws, "C4", default_label, merge_to="G4")
    dv = DataValidation(type="list", formula1="=lst_FileLabel", allow_blank=False, showErrorMessage=True,
                        errorTitle="Not a file", error="Pick a file from the list.")
    dv.prompt, dv.promptTitle, dv.showInputMessage = "Pick a file: its number, then its short name. The page follows it.", "File", True
    dv.add("C4")
    ws.add_data_validation(dv)
    add_name("fv_File", "'File view'!$C$4")
    ws["O4"] = '=IFERROR(MATCH(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(fv_File,"~","~~"),"*","~*"),"?","~?"),fil_FileLabel,0),0)'
    ws["P4"] = '=IF($O$4=0,"",INDEX(fil_FileNo,$O$4))'
    add_name("fv_FileNo", "'File view'!$P$4")
    put(ws, "H4", '=IF($O$4=0,"Not found: pick a file from the list",INDEX(fil_ShortName,$O$4))', U_HEAD, merge_to="M4", align=PAD)
    ws.row_dimensions[4].height = 30
    band(ws, 5, "About this file", "Yellow box: pick the file. Everything on this page follows it.")

    def v(name, kind="text"):
        x = f"INDEX(fil_{name},$O$4)"
        if kind == "date":
            return f'=IF($O$4=0,"",IF(ISNUMBER({x}),TEXT({x},"yyyy-mm-dd"),""))'
        return f'=IF($O$4=0,"",{x}&"")'

    alert, idle = "INDEX(fil_Alert,$O$4)", "INDEX(fil_Idle,$O$4)"
    left = [("Client", v("Client")), ("Status", v("Status")), ("Stage", v("Stage")), ("Sub-stage", v("SubStage")),
            ("In stage since", '=IF($O$4=0,"",IF(ISNUMBER(INDEX(fil_StageSince,$O$4)),TEXT(INDEX(fil_StageSince,$O$4),"yyyy-mm-dd")&"  ("&INDEX(fil_DaysInStage,$O$4)&" days)",""))'),
            ("Partner", v("ResponsiblePartner")), ("My role", v("MyRole"))]
    right = [("Where it stands", v("StatusNote")), ("Next action", v("NextAction")),
             ("Next docket date", v("NextDocketDate", "date")),
             ("Hours to date", '=IF($O$4=0,"",TEXT(N(INDEX(fil_HoursToDate,$O$4)),"0.0")&IF(N(INDEX(fil_BudgetHours,$O$4))>0," of "&TEXT(INDEX(fil_BudgetHours,$O$4),"0")&" budget ("&TEXT(N(INDEX(fil_BudgetUsed,$O$4)),"0%")&")",""))'),
             ("Last reviewed", v("LastReviewed", "date")),
             ("Needs a look", f'=IF($O$4=0,"",IF(AND({alert}<>"",{idle}<>""),{alert}&"  ·  "&{idle},{alert}&{idle}))'),
             ("Last note", v("LastNote"))]
    cell_box = Border(top=DIV, right=DIV)
    for i, ((ll, lf), (rl, rf)) in enumerate(zip(left, right)):
        r = 6 + i
        put(ws, f"B{r}", ll, U_LABEL, CARD, align=PAD, border=cell_box)
        put(ws, f"C{r}", lf, U_TEXT, merge_to=f"G{r}", align=PAD, border=Border(top=DIV))
        put(ws, f"H{r}", rl, U_LABEL, CARD, merge_to=f"I{r}", align=PAD, border=Border(top=DIV))
        put(ws, f"J{r}", rf, U_RED if rl == "Needs a look" else U_TEXT, merge_to=f"M{r}",
            align=Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1), border=Border(top=DIV))
        for letter, edge in (("G", "right"), ("H", "left"), ("I", "right"), ("J", "left")):   # column dividers
            b = ws[f"{letter}{r}"].border
            ws[f"{letter}{r}"].border = Border(top=b.top, left=DIV if edge == "left" else b.left, right=DIV if edge == "right" else b.right)
        ws.row_dimensions[r].height = 30 if rl in ("Where it stands", "Next action", "Last note") else 18
    panel(ws, 4, 6 + len(left) - 1)
    r = 6 + len(left) + 1

    ymd = lambda name: (lambda m, _r: f'TEXT(INDEX({name},{m}),"yyyy-mm-dd")')   # noqa: E731
    text = lambda name: (lambda m, _r: f'INDEX({name},{m})&""')                    # noqa: E731
    doc_title = lambda m, _r: f"IF(LEN(INDEX(doc_Location,{m}))>255,INDEX(doc_Title,{m}),HYPERLINK(INDEX(doc_Location,{m}),INDEX(doc_Title,{m})))"   # noqa: E731
    lists = [
        ("FileTasks", "Open tasks and dates", "Nearest first. Amber: due soon. Red text: overdue, work now or not docketed. Pink: a hard date.", "tsk_FileKey", FILE_TASKS, "Tasks",
         [col("Due", "B", "B", lambda m, _r: due_text(f"INDEX(tsk_DueDate,{m})")), col("What", "C", "I", task_what, main=True), col("Status", "J", "M", task_status)],
         dict(helpers=TASK_HELPERS, rules=task_rules(), span=lambda m: due_text(f"INDEX(tsk_DueDate,{m})"), split="E",
              empty='"No open tasks on this file. Say what needs doing to add one."')),
        ("FileNotes", "Latest notes", "Newest first", "nt_FileKey", FILE_NOTES, "Notes",
         [col("Date", "B", "B", ymd("nt_Date")), col("Type", "C", "D", text("nt_NoteType")), col("Summary", "E", "M", text("nt_Summary"), main=True)],
         dict(span=lambda m: f'TEXT(INDEX(nt_Date,{m}),"yyyy-mm-dd")', empty='"No notes on this file yet. Say what happened to add one."')),
        ("FilePeople", "People", "Team, client and other side", "ct_FileKey", FILE_PEOPLE, "Contacts",
         [col("Name", "B", "D", text("ct_Name"), main=True), col("Role", "E", "G", text("ct_Role")), col("Side", "H", "I", text("ct_Side")),
          col("Check", "J", "M", text("ct_Alert"), U_RED)], dict(empty='"No people yet. Say who is on this file."')),
        ("FileDocs", "Documents", "Newest first. Click a title to open it.", "doc_FileKey", FILE_DOCS, "Documents",
         [col("Date", "B", "B", ymd("doc_Date")), col("Title", "C", "J", doc_title, U_LINK, main=True), col("Kind", "K", "M", text("doc_Kind"))], dict(empty='"No documents yet. Say a document saved, sent or filed."')),
        ("FileAll", "All active files", "Every active file, in table order. This list does not follow the yellow box.", "fil_ActiveRank", FILE_ALL, "Files",
         [col("File number", "B", "B", text("fil_FileNo")), col("File", "C", "E", text("fil_ShortName"), main=True), col("Stage", "F", "F", text("fil_Stage")),
          col("Next action", "G", "I", text("fil_NextAction")), col("Docket date", "J", "J", lambda m, _r: f'TEXT(1/(1/INDEX(fil_NextDocketDate,{m})),"yyyy-mm-dd")'),
          col("Open", "K", "K", text("fil_OpenTasks")), col("Needs a look", "L", "M", text("fil_Alert"), U_RED)], dict(split="E", empty='"No active files. Type: new file"')),
    ]
    for pid, title, hint, key, n, source, cols, more in lists:
        pager, r = scroll_list(ws, add_name, r, pid, title, hint, key, n, TABLE[source]["rows"], cols, **more)
        pagers.append(pager)
    nav(ws, r, "File view")
    hide_helpers(ws)
    protect(ws)
    return pagers


# ------------------------------------------------------------------ Year
def build_year(ws, refs):
    """Hours only: by month, and the year to date. Training, activities and career are on the Growth page."""
    page(ws, {"A": 2, "B": 14, **{c: 13 for c in "CDEFG"}, "H": 30, "I": 2})
    put(ws, "B2", '="Year  ·  fiscal year from "&TEXT(cfg_FYStart,"mmm d, yyyy")', U_TITLE, merge_to="F2")
    put(ws, "G2", "Read only. Every figure comes from your tables.", U_SUB, merge_to="H2",
        align=Alignment(horizontal="right", vertical="center"))
    ws.row_dimensions[2].height = 34

    band(ws, 4, "Hours by month", "Counted = hours that count toward target", last="H", split="E")
    for letter, h in zip("BCDEFGH", ["Month", "Target", "Counted", "Billable", "Non-billable", "+ / -", "Counted vs target"]):
        put(ws, f"{letter}5", h, U_SB, CARD, align=PAD if letter in "BH" else NUM)
    rule_above(ws, 5, last="H")
    ws.row_dimensions[5].height = 20
    for k in range(1, MONTH_ROWS + 1):
        r = 5 + k
        idx = lambda nm: f"INDEX(mon_{nm},{k})"  # noqa: E731
        put(ws, f"B{r}", f"={idx('Month')}", U_BOLD, border=Border(top=THIN), align=Alignment(horizontal="left", vertical="center", indent=1)).number_format = "mmm yyyy"
        for letter, nm in zip("CDEF", ["Target", "Counted", "Billable", "NonBillable"]):
            put(ws, f"{letter}{r}", f"={idx(nm)}", U_TEXT, border=Border(top=THIN), align=NUM).number_format = "0.0"
        put(ws, f"G{r}", f"={idx('Variance')}", U_TEXT, border=Border(top=THIN), align=NUM).number_format = "+0.0;-0.0;0.0"
        put(ws, f"H{r}", f'=IF({idx("Month")}>cfg_MonthStart,"",{bar(idx("Counted"), idx("Target"), 22)[1:]})', U_BAR, border=Border(top=THIN), align=PAD)
        ws.conditional_formatting.add(f"B{r}:H{r}", FormulaRule(formula=[f"$B{r}=cfg_MonthStart"], fill=CARD))
    panel(ws, 4, 5 + MONTH_ROWS, last="H")
    r = 6 + MONTH_ROWS + 1

    band(ws, r, "Year to date", "This fiscal year so far", last="H", split="E")
    end = lines(ws, r + 1, [(x, x, fmt) for x, fmt in (("Hours counted to target YTD", "0.0"), ("Target to date", "0.0"), ("Ahead (+) / behind (-) YTD", "+0.0;-0.0;0.0"),
                                                       ("Billable hours YTD", "0.0"), ("Non-billable hours YTD", "0.0"), ("Fiscal year target (from HistoryStart)", "0.0"))],
                refs, "B", "H")
    panel(ws, r, end - 1, last="H")
    nav(ws, end + 1, "Year", last="H")
    protect(ws)


# ------------------------------------------------------------------ Growth
def build_growth(ws, refs, add_name):
    """Review, recognition, training, pro bono and activities: every figure is a Numbers cell; then two lists."""
    page(ws, GRID12)
    n = refs
    pagers = []
    put(ws, "B2", "Growth", U_TITLE, merge_to="D2")
    put(ws, "E2", "Your review, wins and feedback, training, pro bono and activities. Every figure comes from your tables.", U_SUB, merge_to="M2",
        align=Alignment(horizontal="right", vertical="center"))
    ws.row_dimensions[2].height = 34

    # 1. the review and what there is to show for it: four cards in one panel
    band(ws, 4, "Review and recognition", "Days until your review month, and this fiscal year's wins, praise and open feedback")
    cards = [
        ("B", "D", "Days to your review month", "Days to next review month",
         f'="Starts "&TEXT({n["Next review month starts"]},"mmm d, yyyy")', f'="Review prep: "&{n["Review prep"]}'),
        ("E", "G", "Wins (you called them wins)", "Wins this fiscal year", f'={n["Wins without evidence"]}&" without evidence"', None),
        ("H", "J", "Praise (said by others)", "Praise this fiscal year", None, None),
        ("K", "M", "Feedback awaiting action", "Feedback awaiting action",
         f'=IF({n["Feedback awaiting action"]}>0,"Act on it, then close the row","Nothing waiting")', None),
    ]
    for a, b, label, source, line3, line4 in cards:
        tile(ws, a, b, 5, label, U_LABEL, CARD)
        figure(ws, f"{a}6", source, refs, font=U_BIG, fill=CARD, align=PAD, merge_to=f"{b}6")
        tile(ws, a, b, 7, line3, U_CARD, CARD)
        tile(ws, a, b, 8, line4, U_CARD, CARD)
        frame(ws, 5, 8, a, b, DIV)
    for r_, h in ((5, 18), (6, 30), (7, 18), (8, 18)):
        ws.row_dimensions[r_].height = h
    panel(ws, 4, 8)

    # 2. left: training against the requirement, then pro bono against the yearly cap; right: wins by competency
    credit, need = n["Credit hours this credit year"], "cfg_CPDRequiredHours"
    band(ws, 10, "Training  ·  this credit year", last="G")
    put(ws, "B11", f'=TEXT({credit},"0.0")&IF(ISNUMBER({need})," of "&TEXT({need},"0.0")&" required credit hours"," credit hours  ·  no requirement set on Settings")',
        U_BOLD, merge_to="G11", align=PAD)
    put(ws, "B12", bar(credit, need, 30), U_BAR, merge_to="G12", align=PAD)
    end = lines(ws, 13, [("Credit hours still needed", "Credit hours still needed", "0.0"), ("Responsibility hours still needed", "Responsibility hours still needed", "0.0"),
                         ("Credit year ends", "Credit year ends", "mmm d"), ("Credit courses not yet reported", "Credit courses not yet reported", "0"),
                         ("Training received this fiscal year", "Training received this fiscal year", "0"),
                         ("Training given this fiscal year", "Training given this fiscal year", "0")], refs, "B", "G")
    panel(ws, 10, end - 1, last="G")

    pb, cap = n["Pro bono hours this fiscal year"], n["Pro bono yearly cap"]
    top = end + 1
    band(ws, top, "Pro bono  ·  this fiscal year", last="G")
    put(ws, f"B{top + 1}", f'=TEXT({pb},"0.0")&IF(ISNUMBER({cap})," of "&TEXT({cap},"0")&" hours a year that count toward target","  ·  "&{cap})',
        U_BOLD, merge_to=f"G{top + 1}", align=PAD)
    put(ws, f"B{top + 2}", bar(pb, cap, 30), U_BAR, merge_to=f"G{top + 2}", align=PAD)   # the meter stops at the cap
    left_end = lines(ws, top + 3, [("Hours over a yearly cap (not counted)", "Hours over a yearly cap this fiscal year (not counted)", "0.0")], refs, "B", "G")
    panel(ws, top, left_end - 1, last="G")

    band(ws, 10, "Wins by competency  ·  this fiscal year", first="I")
    r = 11
    for name, count in n["_competency"]:
        put(ws, f"I{r}", f"=MID({name},{len(n['_competency_tag']) + 1},99)", U_TEXT, merge_to=f"L{r}", align=PAD, border=Border(top=THIN))
        put(ws, f"M{r}", f"={count}", U_BOLD, align=NUM, border=Border(top=THIN)).number_format = "0"
        r += 1
    right_end = lines(ws, r, [("Another or no competency", "Wins with another or no competency", "0")], refs, "I", "M")
    panel(ws, 10, right_end - 1, first="I")
    for r_ in range(11, max(left_end, right_end)):
        ws.row_dimensions[r_].height = 21
    ws.row_dimensions[top].height = 24

    # 3. activities: counts this fiscal year, in two columns of lines
    top = max(left_end, right_end) + 1
    band(ws, top, "Activities  ·  this fiscal year", "Follow-ups: open activities whose follow-up is due soon or overdue")
    kinds = [(k, f"{k} this fiscal year", "0") for k in ("Business development", "Client relations", "Firm citizenship", "Recruiting", "Pro bono and community")]
    kinds += [("Business development hours", "Business development hours this fiscal year", "0.0"), ("Follow-ups due or overdue", "Follow-ups due or overdue", "0")]
    lines(ws, top + 1, kinds[:4], refs, "B", "G")
    lines(ws, top + 1, kinds[4:], refs, "H", "M")
    put(ws, f"H{top + 4}", None, U_TEXT, merge_to=f"M{top + 4}", border=Border(top=THIN))
    for r_ in range(top + 1, top + 5):
        b = ws[f"H{r_}"].border
        ws[f"H{r_}"].border = Border(top=b.top, left=DIV)
    panel(ws, top, top + 4)

    # 4. two lists
    r = top + 6
    pager, r = scroll_list(ws, add_name, r, "Wins", "Recent wins and feedback", "Career rows, latest first. Red text: needs something. Amber: follow-up due.",
                           "car_RecentKey", WIN_ROWS, TABLE["Career"]["rows"],
                           [col("Date", "B", "C", lambda m, _r: f'TEXT(INDEX(car_Date,{m}),"yyyy-mm-dd")'), col("Kind", "D", "E", lambda m, _r: f'INDEX(car_Kind,{m})&""'),
                            col("From", "F", "G", lambda m, _r: f'IF(INDEX(car_From,{m})&""="","Not recorded",INDEX(car_From,{m})&"")'),
                            col("What", "H", "K", lambda m, _r: f'INDEX(car_What,{m})&""', main=True), col("Needs", "L", "M", lambda m, _r: f'INDEX(car_Alert,{m})&""')],
                           empty='"None yet. Say praise or a win when it happens."', helpers={"P": lambda m: f"INDEX(car_Alert,{m})"}, rules=ALERT_RULES,
                           span=lambda m: f'TEXT(INDEX(car_Date,{m}),"yyyy-mm-dd")')
    pagers.append(pager)
    pager, r = scroll_list(ws, add_name, r, "FollowUps", "Activities with a follow-up", "Open follow-ups, soonest first. Red text: overdue or undated. Amber: due soon.",
                           "act_FollowKey", FOLLOW_ROWS, TABLE["Activities"]["rows"],
                           [col("Due", "B", "C", lambda m, _r: due_text(f"INDEX(act_FollowUpDate,{m})")), col("Follow-up", "D", "H", lambda m, _r: f'INDEX(act_FollowUp,{m})&""', main=True),
                            col("With", "I", "K", lambda m, _r: f'IF(INDEX(act_Person,{m})&""="",INDEX(act_What,{m})&"",INDEX(act_Person,{m})&"")'),
                            col("Needs", "L", "M", lambda m, _r: f'INDEX(act_Alert,{m})&""')],
                           empty='"No follow-ups open. Say an activity and when to follow up."', helpers={"P": lambda m: f"INDEX(act_Alert,{m})"}, rules=ALERT_RULES,
                           span=lambda m: due_text(f"INDEX(act_FollowUpDate,{m})"))
    pagers.append(pager)
    nav(ws, r, "Growth")
    hide_helpers(ws)
    protect(ws)
    return pagers


# ------------------------------------------------------------------ Help and Cards
card_text = K.card_text   # a card as the workbook holds it: its lines joined with spaces


def _lines(text, width):
    return max(1, -(-len(text) // width))


def build_help(ws):
    """A compact guide: the words you type, then the short how-to. Card texts live on the Cards sheet."""
    page(ws, HELP_COLS, tab=NAVY)
    put(ws, "B2", "Help", U_TITLE)
    put(ws, "C2", "How to use this workbook. The full text of every card is on the Cards tab; Copilot reads it when you type the word.",
        U_SUB, merge_to="D2", align=MIDWRAP)
    ws.row_dimensions[2].height = 34
    # Start here: three doors, each a link to the part of this page (or the page) that answers it
    section(ws, 4, "Start here", "Click the line that fits", last="D", hint_from="C")
    anchors = {}

    def how_to(parts, r):
        for title, rows in parts:
            anchors[title] = r
            section(ws, r, title, last="D")
            r += 1
            for a_, b_ in rows:
                if a_.endswith(".") and a_[:-1].isdigit():   # numbered step: number and text in one cell
                    put(ws, f"B{r}", f"{a_}  {b_}", U_S, merge_to=f"D{r}", align=PAD)
                    ws.row_dimensions[r].height = 16
                else:
                    put(ws, f"B{r}", a_, U_SB, align=PADWRAP)
                    put(ws, f"C{r}", b_, U_S, merge_to=f"D{r}", align=TOPWRAP)
                    ws.row_dimensions[r].height = 14 * max(_lines(b_, HELP_CHARS), _lines(a_, LABEL_CHARS)) + 4
                list_row(ws, f"B{r}:D{r}")
                r += 1
            r += 1
        return r

    SETUP, SESSION = "Setup (once)", "Every session in six steps"
    r = how_to([(SESSION, [(f"{i}.", s) for i, s in enumerate(K.CHEAT, start=1)]),
                ("What to do, and when", [(w if j == 0 else "", s) for w, steps in K.DAY for j, s in enumerate(steps)]),
                (SETUP, [(f"{i}. {t}", d_) for i, (t, d_) in enumerate(K.SETUP_STEPS, start=1)])], 9)
    for row, label, target, text in ((5, "First time here", f"#'Help'!B{anchors[SETUP]}", "Setup: five steps, about half an hour"),
                                     (6, "Every day", f"#'Help'!B{anchors[SESSION]}", "Every session in six steps: start line, a word, apply"),
                                     (7, "New fiscal year", "#'Rollover'!A1", "The Rollover page: it names your next step")):
        put(ws, f"B{row}", label, U_SB, align=PAD)
        put(ws, f"C{row}", f'=HYPERLINK("{target}","{text}")', U_LINK, merge_to=f"D{row}", align=PAD)
        ws.row_dimensions[row].height = 18
        list_row(ws, f"B{row}:D{row}")
    section(ws, r, "Words you can type", "Type the word in Copilot. Copy its card from the Cards tab only if Copilot does not know it.",
            last="D", hint_from="C")
    r += 1
    for letter, h in zip("BCD", ["Type", "When", "What it does"]):
        put(ws, f"{letter}{r}", h, U_SG)
    r += 1
    for group, cards in K.CARD_GROUPS:
        put(ws, f"B{r}", group, U_SN, merge_to=f"D{r}")
        ws.row_dimensions[r].height = 20
        r += 1
        for name, when, what, _ in cards:
            put(ws, f"B{r}", name.lower(), U_SB, align=PAD)
            put(ws, f"C{r}", when, U_S, align=MIDWRAP)
            put(ws, f"D{r}", what, U_S, align=MIDWRAP)
            ws.row_dimensions[r].height = 15 * max(_lines(when, 30), _lines(what, 84)) + 3
            list_row(ws, f"B{r}:D{r}")
            r += 1
    r += 1
    r = how_to([("If something looks wrong", K.TROUBLE),
                ("New fiscal year: rollover (one workbook per fiscal year)", K.ROLLOVER),
                ("Keep client data safe", K.SAFETY), ("Colour key", K.COLOUR_KEY), ("Three records, three jobs", K.RECORDS),
                ("Gate tests (sample workbook, before setup)", [(f"{a} {b}", f"{c}  Pass: {d_}") for a, b, c, d_ in K.GATE_TESTS]),
                ("First-week tests (sample workbook)", [(f"{a} {b}", f"{c}  Pass: {d_}") for a, b, c, d_ in K.FIRST_WEEK_TESTS])], r)
    section(ws, r, "About", last="D")
    for label, value, font in (("Created by", f'=HYPERLINK("{K.AUTHOR_URL}","{K.AUTHOR} on LinkedIn")', U_LINK), ("Licence", K.LICENCE_LINE, U_S)):
        r += 1
        put(ws, f"B{r}", label, U_SB, align=PAD)
        put(ws, f"C{r}", value, font, merge_to=f"D{r}", align=PAD)
        ws.row_dimensions[r].height = 18
        list_row(ws, f"B{r}:D{r}")
    nav(ws, r + 2, "Help", last="F")
    protect(ws)


def build_cards(ws):
    """Engine room: one card per row. Copilot reads these; the user copies one only as a fallback."""
    ws.sheet_properties.tabColor = RED
    for letter, w in {"A": 16, "B": 26, "C": 34, "D": CARD_CHARS}.items():
        ws.column_dimensions[letter].width = w
    for j, h in enumerate(["Card", "When", "What it does",
                           "Card text (Copilot reads this when you type the card name; click the cell and press Ctrl+C to copy it)"]):
        c = ws.cell(row=1, column=1 + j, value=h)
        c.font, c.fill, c.alignment = F_HDR, HDR_IN, Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[1].height = 30
    r = 2
    for _, cards in K.CARD_GROUPS:
        for name, when, what, text in cards:
            t = card_text(text)
            for j, val in enumerate((name.lower(), when, what, updates.pick(name.lower())), start=1):   # the text is on the Updates sheet
                c = ws.cell(row=r, column=j, value=val)
                c.font, c.alignment = F_BASE, WRAP
            ws.cell(row=r, column=1).font = Font(name=F_BASE.name, size=10, bold=True)
            height = 13 * _lines(t, int(CARD_CHARS * 1.15)) + 8   # Arial 10 fits about 1.15 to 1.25 characters per width unit; err tall
            if height > 409:  # Excel's largest row height; a taller card would be cut off
                raise SystemExit(f"Card {name} needs {height} points; shorten it or widen the text column")
            ws.row_dimensions[r].height = height
            r += 1
    ws.freeze_panes = "B2"
    protect(ws)
