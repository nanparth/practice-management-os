"""Text updates: new wording for the rules, the cards and the start line reaches a built workbook in one paste.

The Updates sheet holds one row per rule and per card (the start line is the first card) with its name and its
built-in text as locked constants. Beside them is a paste zone of plain unlocked cells. An update workbook
(write_text_update) carries one block for that zone: a passport line (marker, text version, the structure version it
was written for, row count, characters in all), then one line per row with its name, its stated length and its text.

Formulas on the sheet check the pasted block, and one named cell, upd_OK, is TRUE only when all of it holds: the marker
is right, the structure version is this workbook's, the row count is this workbook's, every row carries the built-in
name of its row, every text is as long as the block states and not empty, the stated total is the sum, and no cell of
the zone is a formula. The text cells of Rules and Cards and the start line on Today are short formulas, pick(), that
show the pasted text while upd_OK is TRUE and the built-in text otherwise, so an update is used whole or not at all;
upd_Status says which, and why not, in plain words. No rule or card text is ever inside a formula: the text lives in
cells here, and the formulas only choose between two cells.

What this guards against is a paste that was cut off or mangled. It is not proof of origin: a block whose lengths were
recomputed passes, and so does one character swapped for another. A text update cannot change a formula, a page, a
column or the list of command words: the names are this workbook's own.
"""
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment

import content as K
from style import BODY_FX, F_BASE, F_BOLD, F_NOTE, F_SEC, FLAG_AMBER, GOOD, GREY, PICKER, UNLOCK, hdr, must, protect

SHEET = "Updates"
MARK = "PMOS-TEXT"
FILE_SHEET = "Update"     # the one sheet of an update workbook; its block sits at the paste zone's addresses
START_NAME = "start line"
PASSPORT_ROW = 9          # the first line of the block: marker, text version, base version, rows, characters
FIRST_ROW = 10            # the first rule
CELL_LIMIT = 32767        # the most characters an Excel cell holds
PASSPORT = ["marker", "text version", "base version", "rows", "characters"]
# columns: A to E the paste zone (name, length, text; the passport line uses all five), G each row's check, H and I the
# built-in name and text, J the over-length flag, L and M the figures the guard reads
NAME_COL, LEN_COL, TEXT_COL, ZONE_LAST = "A", "B", "C", "E"
CHECK_COL, OWN_NAME_COL, OWN_TEXT_COL, OVER_COL, FIG_LABEL, FIG_VALUE = "G", "H", "I", "J", "L", "M"
FIGURES = ["Built-in text version", "Structure version", "Rows", "Cells filled in the paste zone", "Formulas in the paste zone", "Rows that fail",
           "First row that fails", "Characters pasted", f"Rows over {K.PROMPT_LIMIT:,} characters", f"First row over {K.PROMPT_LIMIT:,} characters"]
IN_FORCE = "Built-in text in force"


def rows(rules=None, cards=None, start_line=None):
    """The text rows, in sheet order, as (name, text): every rule by its number, then every card by the name typed for
    it, the start line first. With no arguments, this build's own text. rules: (number, text) pairs. cards: tuples
    whose first item is the card name and whose last is its text, written one step per line or already joined.
    start_line, when given, is the text of the start line row, whatever cards holds for it."""
    rules = K.CORE_RULES if rules is None else rules
    cards = [c for _, group in K.CARD_GROUPS for c in group] if cards is None else cards
    named = [(str(c[0]).lower(), K.card_text(str(c[-1]))) for c in cards]
    if start_line is not None:
        named = [(START_NAME, str(start_line))] + [x for x in named if x[0] != START_NAME]
    return [(str(rid), str(text)) for rid, text in rules] + named


def layout(n=None):
    """Where things sit on the Updates sheet, and in an update workbook: rows and columns of the paste zone, of the
    built-in rows beside it and of the figures, for n rows of text (this build's own count when n is None)."""
    n = len(rows()) if n is None else n
    last = FIRST_ROW + n - 1
    fig = {label: f"${FIG_VALUE}${FIRST_ROW + i}" for i, label in enumerate(FIGURES)}
    return dict(n=n, passport=PASSPORT_ROW, first=FIRST_ROW, last=last, zone=f"{NAME_COL}{PASSPORT_ROW}:{ZONE_LAST}{last}", yellow=f"{NAME_COL}{PASSPORT_ROW}",
                paste_name_col=NAME_COL, len_col=LEN_COL, paste_text_col=TEXT_COL, check_col=CHECK_COL, name_col=OWN_NAME_COL, text_col=OWN_TEXT_COL,
                over_col=OVER_COL, status="C4", guard="C5", version="C6", link="A7", figures=fig)


def row_of(name):
    """The sheet row of a rule or card, by its name as rows() gives it."""
    return FIRST_ROW + [n for n, _ in rows()].index(name)


def pick(name):
    """The formula of a cell that shows one rule or card: the pasted text while a complete update is in force, else the
    built-in text. It only chooses between two cells, so no text is ever inside a formula."""
    r = row_of(name)
    return f"=IF(upd_OK,{SHEET}!${TEXT_COL}${r},{SHEET}!${OWN_TEXT_COL}${r})"


def check_text(data):
    """Stop the build unless every name and text can travel as a cell value whose Excel LEN equals its Python len:
    characters of the Basic Multilingual Plane only (Excel counts the others as two), no control characters, no
    leading or trailing space, nothing empty, nothing Excel would read as a formula, nothing longer than a cell holds."""
    wrong = []
    for name, text in data:
        for what, t in (("name", name), ("text", text)):
            if not t or t != t.strip():
                wrong.append(f"{name}: {what} is empty or has a space at an end")
            elif t.startswith("="):
                wrong.append(f"{name}: {what} starts with =, which Excel reads as a formula")
            elif len(t) > CELL_LIMIT:
                wrong.append(f"{name}: {what} is {len(t)} characters; a cell holds {CELL_LIMIT}")
            odd = sorted({f"U+{ord(ch):04X}" for ch in t if ord(ch) > 0xFFFF or ord(ch) < 0x20 or 0xD800 <= ord(ch) <= 0xDFFF or ord(ch) in (0xFFFE, 0xFFFF)})
            if odd:
                wrong.append(f"{name}: {what} holds {', '.join(odd)}; use characters of the Basic Multilingual Plane, on one line")
    if wrong:
        raise SystemExit("Text that cannot travel in a text update: " + "; ".join(wrong))


def block(text_version, data, base_version):
    """The block an update carries, as rows of five values: the passport line, then name, length and text per row."""
    out = [[MARK, str(text_version), str(base_version), len(data), sum(len(t) for _, t in data)]]
    return out + [[name, len(text), text, None, None] for name, text in data]


def build_updates(wb, add_name):
    """Draw the Updates sheet: what to do, the status, the paste zone, the built-in rows and the checks."""
    ws = wb.create_sheet(SHEET)
    ws.sheet_properties.tabColor = GREY
    data = rows()
    check_text(data)
    must(data[len(K.CORE_RULES)][0] == START_NAME, "the start line must be the first card: Today reads its row")
    lay = layout(len(data))
    p, a, b, n = lay["passport"], lay["first"], lay["last"], lay["n"]
    zone = f"${NAME_COL}${p}:${ZONE_LAST}${b}"
    col = lambda letter: f"${letter}${a}:${letter}${b}"   # noqa: E731
    fig = lay["figures"]
    filled, formulas, failing, first_bad, chars, over, first_over = (fig[k] for k in FIGURES[3:])
    own_rows = fig["Rows"]
    fixed = lambda ref: f"${ref[0]}${ref[1:]}"   # noqa: E731
    ok = fixed(lay["guard"])
    for letter, w in zip("ABCDEFGHIJKLM", [18, 13, 90, 8, 12, 2, 46, 16, 90, 9, 2, 34, 18]):
        ws.column_dimensions[letter].width = w

    ws["A1"] = "Updates: paste a text update here, at the yellow cell"
    ws["A1"].font = F_SEC
    ws["A2"] = ("Open the update workbook, click its link to select the block and press Ctrl+C. Then click the yellow cell here and press Ctrl+V, and read "
                "Status below. A text update changes the wording of the rules, the cards and the start line, nothing else; it always carries every rule and card.")
    ws["A3"] = ("The check catches a paste that was cut off or mangled. It cannot tell a forged update from a real one, and one character swapped for another "
                "of the same length is not detected: paste only an update from the source of your workbook. Copilot never writes on this sheet.")
    for ref in ("A2", "A3"):
        ws[ref].font = F_NOTE

    marker = f'EXACT(${NAME_COL}${p}&"","{MARK}")'
    version, base, stated_rows, stated_chars = (f"${letter}${p}" for letter in "BCDE")
    same_base = f'{base}&""=cfg_SchemaVersion&""'
    rows_ok, chars_ok = f"AND(ISNUMBER({stated_rows}),{stated_rows}={own_rows})", f"AND(ISNUMBER({stated_chars}),{stated_chars}={chars})"
    # an unreadable paste is not an update: 1=0 is FALSE without the word, which LibreOffice would rewrite as FALSE()
    guard = f'=IFERROR(AND({filled}>0,{formulas}=0,{marker},LEN({version}&"")>0,{same_base},{failing}=0,{rows_ok},{chars_ok}),1=0)'
    again = " Paste the whole block again at the yellow cell."
    kept = f" {IN_FORCE}."
    warn = (f'IF({over}>0,". Warning: "&INDEX({col(OWN_NAME_COL)},{first_over})&" is "&LEN(INDEX({col(TEXT_COL)},{first_over}))&" characters, over {K.PROMPT_LIMIT:,}"'
            f'&IF({over}>1,"; "&{over}&" rows are over",""),"")')
    status = (f'=IFERROR(IF({ok},"Text update "&{version}&" in force"&{warn},'
              f'IF({filled}=0,"{IN_FORCE}",'
              f'IF({formulas}>0,"Pasted as formulas: press Ctrl+Z, then paste the update again.{kept}",'
              f'IF(NOT({marker}),"Not a text update: the yellow cell must read {MARK}.{again}{kept}",'
              f'IF(NOT({same_base}),"Update not used: it is for version "&{base}&", and this workbook is version "&cfg_SchemaVersion&".{kept}",'
              f'IF({failing}>0,"Update not used: row "&{first_bad}&" of "&{own_rows}&", "&INDEX({col(OWN_NAME_COL)},{first_bad})&", "&INDEX({col(CHECK_COL)},{first_bad})&".{again}{kept}",'
              f'IF(NOT({rows_ok}),"Update not used: it states "&{stated_rows}&" rows, and this workbook has "&{own_rows}&".{kept}",'
              f'IF(NOT({chars_ok}),"Update not used: it states "&{stated_chars}&" characters in all, and "&{chars}&" arrived.{again}{kept}",'
              f'"Update not used: it states no text version.{kept}")))))))),"Update not used: it cannot be read.{again}{kept}")')
    for key, label, formula in (("status", "Status", status), ("guard", "Update in force", guard),
                                ("version", "Text version in force", f'=IF({ok},{version}&"",{fig[FIGURES[0]]})')):
        c = ws[lay[key]]
        ws[f"A{c.row}"] = label
        ws[f"A{c.row}"].font = F_BOLD
        c.value, c.font, c.fill = formula, F_BOLD, BODY_FX
        c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    ws.row_dimensions[ws[lay["status"]].row].height = 30   # a status that names a row runs to two lines
    ws.conditional_formatting.add(lay["status"], FormulaRule(formula=[f"AND({filled}>0,NOT({ok}))"], fill=FLAG_AMBER, stopIfTrue=True))   # pasted, and not in force
    ws.conditional_formatting.add(lay["status"], FormulaRule(formula=[ok], fill=GOOD))
    ws[lay["link"]] = f'=HYPERLINK("#\'{SHEET}\'!{lay["zone"]}","To go back to the built-in text: click here to select the paste zone, then press Delete")'
    ws[lay["link"]].font = F_NOTE

    for letter, h in ((NAME_COL, "Name, pasted"), (LEN_COL, "Characters"), (TEXT_COL, "Text, pasted"), ("D", ""), (ZONE_LAST, "")):
        hdr(ws[f"{letter}{p - 1}"])
        ws[f"{letter}{p - 1}"].value = h or None
    for letter, h in ((CHECK_COL, "Check (blank: the row is right)"), (OWN_NAME_COL, "Name"), (OWN_TEXT_COL, "Built-in text"), (OVER_COL, "Over")):
        hdr(ws[f"{letter}{p - 1}"], fx=True)
        ws[f"{letter}{p - 1}"].value = h
    for row in ws[lay["zone"]]:
        for c in row:
            c.protection, c.font = UNLOCK, F_BASE
    ws[lay["yellow"]].fill = PICKER
    for letter in "BC":   # the two versions are text; keep them text however they arrive
        ws[f"{letter}{p}"].number_format = "@"
    ws[f"{CHECK_COL}{p}"] = "The passport: " + ", ".join(PASSPORT)
    ws[f"{CHECK_COL}{p}"].font = F_NOTE
    for i, (name, text) in enumerate(data):
        r = a + i
        pasted = "+".join(f"_xlfn.ISFORMULA({letter}{r})" for letter in (NAME_COL, LEN_COL, TEXT_COL))
        nm, ln, tx = f"{NAME_COL}{r}", f"{LEN_COL}{r}", f"{TEXT_COL}{r}"
        check = (f'=IF({filled}=0,"",IFERROR(IF({pasted}>0,"holds a formula",IF(LEN({nm}&{ln}&{tx})=0,"is missing",IF(LEN({nm}&"")=0,"has no name",'
                 f'IF(NOT(EXACT({nm}&"",{OWN_NAME_COL}{r})),"is named "&{nm}&" in the update",IF(NOT(ISNUMBER({ln})),"states no length",'
                 f'IF(LEN({tx})=0,"has no text",IF(LEN({tx})<>{ln},"holds "&LEN({tx})&" characters where the update states "&{ln},""))))))),"cannot be read"))')
        for letter, value, font in ((CHECK_COL, check, F_BASE), (OWN_NAME_COL, name, F_BOLD), (OWN_TEXT_COL, text, F_BASE),
                                    (OVER_COL, f"=IF(LEN({tx})>{K.PROMPT_LIMIT},1,0)", F_BASE)):
            c = ws[f"{letter}{r}"]
            c.value, c.font = value, font
            if letter in (CHECK_COL, OVER_COL):
                c.fill = BODY_FX

    hdr(ws[f"{FIG_LABEL}{p}"], fx=True)
    hdr(ws[f"{FIG_VALUE}{p}"], fx=True)
    ws[f"{FIG_LABEL}{p}"].value, ws[f"{FIG_VALUE}{p}"].value = "What the check reads", "Value"
    # cells filled: counted with LEN, because Excel's wildcard counting does not see a cell that holds more than 255 characters;
    # a cell LEN cannot read is an error value, and that is something pasted too
    values = [K.TEXT_VERSION, '=cfg_SchemaVersion&""', n, f"=IFERROR(SUMPRODUCT(--(LEN({zone})>0)),1)", f"=SUMPRODUCT(0+_xlfn.ISFORMULA({zone}))",
              f'=COUNTIF({col(CHECK_COL)},"?*")', f'=IFERROR(MATCH("?*",{col(CHECK_COL)},0),0)', f"=IFERROR(SUMPRODUCT(LEN({col(TEXT_COL)})),-1)",
              f"=SUM({col(OVER_COL)})", f"=IFERROR(MATCH(1,{col(OVER_COL)},0),0)"]
    for label, value in zip(FIGURES, values):
        ref = fig[label].replace("$", "")
        ws[f"{FIG_LABEL}{ref[1:]}"] = label
        ws[f"{FIG_LABEL}{ref[1:]}"].font = F_BASE
        c = ws[ref]
        c.value, c.font, c.fill = value, F_BOLD, BODY_FX
        c.alignment = Alignment(horizontal="left")
    ws[fig[FIGURES[0]].replace("$", "")].number_format = "@"

    add_name("upd_OK", f"'{SHEET}'!{ok}")
    add_name("upd_Status", f"'{SHEET}'!{fixed(lay['status'])}")
    add_name("upd_Version", f"'{SHEET}'!{fixed(lay['version'])}")
    add_name("upd_Pasted", f"'{SHEET}'!{filled}")
    add_name("upd_Zone", f"'{SHEET}'!{zone}")
    ws.freeze_panes = f"A{p}"
    protect(ws)
    return lay


def write_text_update(path, text_version, rules=None, cards=None, start_line=None, base_version=None):
    """Write an update workbook: one sheet holding the block as plain values at the paste zone's addresses, a link that
    selects it, and three lines on what to do. The block's cells are unlocked and styled as the paste zone is, because
    an ordinary paste brings a cell's lock and fill with its value. An update always carries every rule and card, under
    this build's names: anything else stops here. Returns the block as written."""
    data = rows(rules, cards, start_line)
    check_text(data)
    own = [name for name, _ in rows()]
    if [name for name, _ in data] != own:
        raise SystemExit(f"A text update carries every rule and card, in order, under this workbook's names; got {[name for name, _ in data]}")
    base_version = K.VERSION if base_version is None else base_version
    lay = layout(len(data))
    blk = block(text_version, data, base_version)
    wb = Workbook()
    wb.properties.creator = K.AUTHOR
    ws = wb.active
    ws.title = FILE_SHEET
    for letter, w in zip("ABCDE", [18, 13, 90, 8, 12]):
        ws.column_dimensions[letter].width = w
    ws["A1"] = f"Practice Management OS text update {text_version}, for workbooks of version {base_version}"
    ws["A1"].font = F_SEC
    ws["A2"] = "1. Click the link in cell A6: it selects the whole block. Press Ctrl+C."
    ws["A3"] = ("2. In your Practice Management OS workbook open the Updates tab. If an earlier update is pasted there, clear it first (its link selects the paste zone; "
                "press Delete). Click the yellow cell and press Ctrl+V.")
    ws["A4"] = (f"3. Read Status on the Updates tab. It must read: Text update {text_version} in force. "
                f"The block has {blk[0][3]} rows and {blk[0][4]:,} characters; to go back, clear the paste zone.")
    for ref in ("A2", "A3", "A4"):
        ws[ref].font = F_BASE
    ws["A6"] = f'=HYPERLINK("#\'{FILE_SHEET}\'!{lay["zone"]}","Click here to select the block: {len(blk)} lines, {lay["zone"]}")'
    ws["A6"].font = F_BOLD
    ws[f"A{lay['passport'] - 1}"] = "The block. First line: " + ", ".join(PASSPORT) + ". Then one line per rule and card: name, characters, text."
    ws[f"A{lay['passport'] - 1}"].font = F_NOTE
    for i, line in enumerate(blk):
        for j, value in enumerate(line):
            c = ws.cell(row=lay["passport"] + i, column=1 + j, value=value)
            c.protection, c.font = UNLOCK, F_BASE
    ws[lay["yellow"]].fill = PICKER
    for letter in "BC":
        ws[f"{letter}{lay['passport']}"].number_format = "@"
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)
    return blk


def read_block(path):
    """The block of an update workbook, as Ctrl+C on its link would carry it: the cells at the paste zone's addresses."""
    ws = load_workbook(path)[FILE_SHEET]
    return [[c.value for c in row] for row in ws[layout()["zone"]]]
