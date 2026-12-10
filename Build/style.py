"""Shared styles and small sheet helpers for every Practice Management OS sheet."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side

from schema import AMBER, FLAG_COLS

FONT = "Arial"
UI = "Segoe UI"
NAVY, GREY, GOLD, RED, GREEN = "1F3A5F", "5B6770", "C9A227", "8B1E3F", "1E6B3A"
HDR_IN = PatternFill("solid", fgColor=NAVY, bgColor=NAVY)
HDR_FX = PatternFill("solid", fgColor=GREY, bgColor=GREY)
BODY_FX = PatternFill("solid", fgColor="EDEFF1", bgColor="EDEFF1")
SECTION = PatternFill("solid", fgColor="DCE6F0", bgColor="DCE6F0")
FLAG_RED = PatternFill("solid", fgColor="F4C7C3", bgColor="F4C7C3")
FLAG_AMBER = PatternFill("solid", fgColor="FCE8B2", bgColor="FCE8B2")
CARD = PatternFill("solid", fgColor="F3F5F8", bgColor="F3F5F8")
CARD_DARK = PatternFill("solid", fgColor=NAVY, bgColor=NAVY)
BAND_RED = PatternFill("solid", fgColor="FBEAEA", bgColor="FBEAEA")
GOOD = PatternFill("solid", fgColor="E3F1E7", bgColor="E3F1E7")
PICKER = PatternFill("solid", fgColor="FFF4C2", bgColor="FFF4C2")
UNLOCK = Protection(locked=False)

F_BASE = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_HDR = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_NOTE = Font(name=FONT, size=10, italic=True, color=GREY)
F_SEC = Font(name=FONT, size=11, bold=True, color=NAVY)
F_TITLE = Font(name=FONT, size=16, bold=True, color=NAVY)
WRAP = Alignment(wrap_text=True, vertical="top")

U_TITLE = Font(name=UI, size=20, bold=True, color=NAVY)
U_SUB = Font(name=UI, size=11, color=GREY)
U_LABEL = Font(name=UI, size=10, color=GREY)
U_BIG = Font(name=UI, size=18, bold=True, color=NAVY)
U_TEXT = Font(name=UI, size=11, color="222222")
U_BOLD = Font(name=UI, size=11, bold=True, color="222222")
U_RED = Font(name=UI, size=11, color=RED)
U_AMBER = Font(name=UI, size=11, color="8A5A00")
U_BAR = Font(name=UI, size=10, color=NAVY)
U_WORD = Font(name=UI, size=13, bold=True, color="FFFFFF")
U_WORD_SUB = Font(name=UI, size=9, color="DCE6F0")
U_WORD2 = Font(name=UI, size=13, bold=True, color=NAVY)
U_WORD2_SUB = Font(name=UI, size=9, color=GREY)
U_LINK = Font(name=UI, size=10, color="1F5FA8", underline="single")
U_CARD = Font(name=UI, size=10, color="222222")
U_HEAD = Font(name=UI, size=14, bold=True, color=NAVY)      # section heading
U_SUBHEAD = Font(name=UI, size=11, bold=True, color=NAVY)   # sub-heading inside a section
U_S = Font(name=UI, size=10, color="222222")               # compact body (Help)
U_SB = Font(name=UI, size=10, bold=True, color="222222")
U_SN = Font(name=UI, size=10, bold=True, color=NAVY)
U_SG = Font(name=UI, size=10, italic=True, color=GREY)
THIN = Side(style="thin", color="D5DAE1")
RULE = Side(style="medium", color=NAVY)                    # line under a section heading
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
# frames and bands (front pages): every section is a box with a filled title band
U_BAND = Font(name=UI, size=12, bold=True, color=NAVY)
U_BAND_RED = Font(name=UI, size=12, bold=True, color=RED)
FRAME = Side(style="thin", color=NAVY)          # outline of a panel
FRAME_RED = Side(style="thin", color=RED)       # outline of the court-date panel
DIV = Side(style="thin", color="AAB4C3")        # divider between elements inside a panel


def must(ok, message):
    """Stop the build unless ok holds. A layout guard is written with this, not with assert, which python -O removes."""
    if not ok:
        raise SystemExit("build stopped: " + message)


def hdr(cell, fx=False):
    cell.font = F_HDR
    cell.fill = HDR_FX if fx else HDR_IN
    cell.alignment = Alignment(wrap_text=True, vertical="center")


def protect(ws):
    """No password. Formula cells, sorting, row inserts and deletes blocked; filtering allowed."""
    p = ws.protection
    p.sheet = True
    p.autoFilter = False
    p.formatColumns = False
    p.sort = True
    p.insertRows = True
    p.deleteRows = True
    p.selectLockedCells = False
    p.selectUnlockedCells = False


def add_flag_formatting(ws, letters, nrows):
    for h in FLAG_COLS:
        if h not in letters:
            continue
        lt = letters[h]
        rng = f"{lt}2:{lt}{nrows + 1}"
        amber = "OR(" + ",".join(f'{lt}2="{a}"' for a in AMBER) + ")"
        ws.conditional_formatting.add(rng, FormulaRule(formula=[amber], fill=FLAG_AMBER, stopIfTrue=True))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEN({lt}2)>0'], fill=FLAG_RED))


def page(ws, widths, tab=GOLD):
    """A front page: no gridlines or headings, fixed column widths, white background."""
    ws.sheet_properties.tabColor = tab
    ws.sheet_view.showGridLines = False
    ws.sheet_view.showRowColHeaders = False
    ws.sheet_view.zoomScale = 100
    ws.page_setup.orientation = "landscape"   # prints one page wide
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def put(ws, ref, value, font=U_TEXT, fill=None, align=None, merge_to=None, border=None):
    """Write one cell (optionally merged across to merge_to) and style every cell in the block."""
    ws[ref] = value
    if merge_to:
        ws.merge_cells(f"{ref}:{merge_to}")
        block = ws[f"{ref}:{merge_to}"]
    else:
        block = ((ws[ref],),)
    for row in block:
        for c in row:
            c.font = font
            if fill is not None:
                c.fill = fill
            if border is not None:
                c.border = border
            c.alignment = align or Alignment(vertical="center", wrap_text=False)
    return ws[ref]

