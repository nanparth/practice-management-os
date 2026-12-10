"""Settings in the export block, and the sheet that lands them (SettingsIn).

The band: one narrow band of the export block, named Settings, with a row per carried value: Kind, Key, then up to
three values under the headings Value1 to Value3. Kinds: setting (key, value), category (name, Billable,
CountsToTarget, YearlyCap), map (Intapp code, name, category), list (list name, value), holiday (date, name) and
leave (month, leave days, target override). A slot whose source cell is empty sends no row, so the receiver reads
the band by kind and key, never by position.

The landing: SettingsIn shows, in the Settings sheet's own cell addresses, what Settings should hold after the
move, so Copilot copies each region as values to the same address on Settings, as it copies Landing into the tables.
Rules: a pasted blank never overwrites; a key, list or kind this version does not know is counted and ignored; a
list, the category table and the activity map keep this workbook's rows and gain the pasted ones they lack, each
once; holidays are replaced by the pasted list; FYCode, HistoryStart and leave days are taken only in a version
move. A region read again after it was copied equals Settings, so a second copy changes nothing.
"""
from openpyxl.utils import column_index_from_string, get_column_letter

from engine import CARRY_FIRST, CARRY_LAST, MOVE_ONLY, NEVER_CARRIED, SETTING_KEYS, SETTINGS, settings_layout
from schema import CAT_HEADERS, CAT_ROWS, DATE_FMT, HOL_ROWS, KIND_MOVE, LIST_ROWS, LISTS, MAP_HEADERS, MAP_ROWS, MONTH_ROWS
from style import BODY_FX, F_BASE, F_BOLD, F_NOTE, F_SEC, GREY, hdr, protect

BAND = "Settings"        # the band's name in the block, and what its rows say in column A
SHEET = "SettingsIn"     # the landing sheet
VALUE_COLS = ["Value1", "Value2", "Value3"]   # the band's value headings (its first two columns, Kind and Key, never move)
KINDS = ["setting", "category", "map", "list", "holiday", "leave"]
HELPER_OFFSET = 60       # a landing cell's helper cell sits this many columns to its right
READ_MARGIN = 100        # the reader takes this many rows more than this version's band holds
REPEAT = "(repeat of the last date)"   # the name of a holiday row that repeats the last pasted date (see holidays below)


def carried_keys():
    """The general settings a block carries, in sheet order: Owner to the last house note, less the never-carried."""
    span = SETTING_KEYS[SETTING_KEYS.index(CARRY_FIRST):SETTING_KEYS.index(CARRY_LAST) + 1]
    return [k for k in span if k not in NEVER_CARRIED]


def own(ref):
    """What this workbook holds in a Settings cell (a formula cannot return a blank, so an empty cell reads as empty text)."""
    return f'IF({SETTINGS}!{ref}="","",{SETTINGS}!{ref})'


def slots():
    """Every row the band can send, in order: (kind, key, present, values). key and each value are formula text
    (a quoted word or a cell); present is the test that makes the slot send a row."""
    lay = settings_layout()
    S = f"{SETTINGS}!"
    out = [("setting", f'"{k}"', f'cfg_{k}<>""', [f"cfg_{k}"]) for k in carried_keys()]
    out += [("category", f"{S}$A${r}", f'{S}$A${r}<>""', [f"{S}${c}${r}" for c in "BCD"]) for r in range(lay["cat"][0], lay["cat"][1] + 1)]
    out += [("map", f"{S}$A${r}", f'{S}$A${r}<>""', [f"{S}${c}${r}" for c in "BC"]) for r in range(lay["map"][0], lay["map"][1] + 1)]
    for name, col in lay["list_cols"].items():
        out += [("list", f'"{name}"', f'{S}${col}${r}<>""', [f"{S}${col}${r}"]) for r in range(lay["lists"][0], lay["lists"][1] + 1)]
    out += [("holiday", f"{S}$E${r}", f'{S}$E${r}<>""', [f"{S}$F${r}"]) for r in range(lay["hol"][0], lay["hol"][1] + 1)]
    m = lay["mon_cols"]
    out += [("leave", f"{S}${m['Month']}${r}", f'OR({S}${m["LeaveDays"]}${r}<>"",{S}${m["TargetOverride"]}${r}<>"")',
             [f"{S}${m['LeaveDays']}${r}", f"{S}${m['TargetOverride']}${r}"]) for r in range(lay["months"][0], lay["months"][1] + 1)]
    return out


CAP = len(slots())       # rows the band can hold: one per slot, so nothing can be cut off


def build_band(ws, head):
    """Write the band into the Export sheet from its heading row down. Returns the cell that counts its rows."""
    first = head + 1
    for col, val in zip("ABCD", ["TABLE", BAND, f'=COUNTIF($A${first}:$A${head + CAP},"{BAND}")', CAP]):
        hdr(ws[f"{col}{head}"], fx=True)
        ws[f"{col}{head}"].value = val
    for j, h in enumerate(VALUE_COLS):
        hdr(ws.cell(row=head, column=5 + j, value=h), fx=True)
    for k, (kind, key, present, values) in enumerate(slots(), start=1):
        r = head + k
        ws[f"A{r}"] = f'=IF({present},"{BAND}","")'
        ws[f"B{r}"] = f'=IF($A{r}="","",{k})'
        ws[f"C{r}"] = f'=IF($A{r}="","","{kind}")'
        ws[f"D{r}"] = f'=IF($A{r}="","",{key})'
        for j, v in enumerate(values):
            ws.cell(row=r, column=5 + j, value=f'=IF($A{r}="","",IF({v}="","",{v}))')
    return f"C{head}"


def build_landing(wb, zc, zh):
    """Create SettingsIn. zc, zh: the last column and row of Import's paste zone.
    Returns the regions for Import's status table, in the order they are copied: dicts of name, pasted, differ (formula
    text), src (formula text that gives the range to copy), dst (the cell to copy to) and lost (formula text: rows not carried)."""
    ws = wb.create_sheet(SHEET)
    ws.sheet_properties.tabColor = GREY
    lay = settings_layout()
    S, me = f"{SETTINGS}!", f"{SHEET}!"
    ws["A1"] = "Settings as they should read after the move: this workbook's own, with what the pasted block brings. All formulas."
    ws["A1"].font = F_SEC
    ws["E1"] = ("Each cell sits at the address of the Settings cell it is for. Copilot copies each region as values to the same address on Settings "
                "(the Import sheet lists the ranges). Columns from BI on are working cells.")
    ws["E1"].font = F_NOTE
    for letter, w in zip("ABCDEF", [26, 30, 16, 10, 14, 26]):
        ws.column_dimensions[letter].width = w

    def helper(col):
        return get_column_letter(column_index_from_string(col) + HELPER_OFFSET)

    def cell(ref, value, fmt=None, bold=False):
        c = ws[ref]
        c.value, c.font, c.fill = value, F_BOLD if bold else F_BASE, BODY_FX
        if fmt:
            c.number_format = fmt
        return c

    # ---------------------------------------------------------------- the reader: the pasted band, one line per row it can hold
    n_read = CAP + READ_MARGIN
    r0, r1 = 5, 4 + n_read
    c0 = max(column_index_from_string(helper(c)) for c in ("B", "C", lay["mon_cols"]["LeaveDays"])) + 3
    K, KEY, V1, V2, V3, CK, GRP, NEW, TAG = (get_column_letter(c0 + i) for i in range(9))
    LAB, VAL = get_column_letter(c0 + 10), get_column_letter(c0 + 11)
    col = lambda x: f"${x}${r0}:${x}${r1}"   # noqa: E731
    zone = f"Import!$C$1:${zc}${zh}"
    ws[f"{K}3"] = "The pasted Settings band, read by kind and key"
    ws[f"{K}3"].font = F_SEC
    for letter, h in zip((K, KEY, V1, V2, V3, CK, GRP, NEW, TAG), ["Kind", "Key", *VALUE_COLS, "Kind and key", "Appends to", "New here", "Place"]):
        hdr(ws[f"{letter}4"], fx=True)
        ws[f"{letter}4"].value = h
        ws.column_dimensions[letter].width = 14
    ws.column_dimensions[LAB].width, ws.column_dimensions[VAL].width = 44, 12
    ctl_row = [2]

    def ctl(label, formula):
        """One working figure, labelled; returns its absolute address."""
        ctl_row[0] += 1
        ws[f"{LAB}{ctl_row[0]}"] = label
        ws[f"{LAB}{ctl_row[0]}"].font = F_BASE
        cell(f"{VAL}{ctl_row[0]}", formula)
        return f"${VAL}${ctl_row[0]}"

    list_first, list_last = list(lay["list_cols"].values())[0], list(lay["list_cols"].values())[-1]
    l0, l1 = lay["lists"]
    list_heads = f"{S}${list_first}$2:${list_last}$2"
    list_cells = f"${list_first}${l0}:${list_last}${l1}"
    ca, cb = lay["cat"]
    ma, mb = lay["map"]
    ha, hb = lay["hol"]
    mo0, mo1 = lay["months"]
    own_cats, own_codes, own_hols = f"{S}$A${ca}:$A${cb}", f"{S}$A${ma}:$A${mb}", f"{S}$E${ha}:$E${hb}"

    head = ctl("Row of the band's headings on Import (blank: the block has no settings band)", f'=IFERROR(MATCH("{BAND}",Import!$B$1:$B${zh},0),"")')
    vcol = [ctl(f"Column of {h} in the paste zone", f'=IF({head}="","",IFERROR(MATCH("{h}",INDEX({zone},{head},0),0),""))') for h in VALUE_COLS]
    odd_cols = ctl("Value columns this version does not know", f'=IF({head}="",0,MAX(0,COUNTA(INDEX(Import!$E$1:${zc}${zh},{head},0))-COUNT({vcol[0]}:{vcol[-1]})))')
    move = ctl("Version move (1) or year end (0)", f'=IF(Import!$G$4="{KIND_MOVE}",1,0)')
    rows = {k: ctl(f"Rows of kind {k}", f'=COUNTIF({col(K)},"{k}")') for k in KINDS}

    esc = lambda x: f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'   # noqa: E731
    for i in range(1, n_read + 1):
        r = r0 + i - 1
        at = f"{head}+{i}"
        first_one = f'IF(MATCH({esc(f"${CK}{r}")},{col(CK)},0)={i},1,"")'   # only the first of two equal pasted rows is new
        which = f"MATCH(${KEY}{r},{list_heads},0)"
        cell(f"{K}{r}", f'=IFERROR(IF({head}="","",IF(INDEX(Import!$A$1:$A${zh},{at})<>"{BAND}","",INDEX(Import!$C$1:$C${zh},{at})&"")),"")')
        cell(f"{KEY}{r}", f'=IF(${K}{r}="","",IF(INDEX(Import!$D$1:$D${zh},{at})="","",INDEX(Import!$D$1:$D${zh},{at})))')
        for letter, vc in zip((V1, V2, V3), vcol):
            cell(f"{letter}{r}", f'=IF(OR(${K}{r}="",{vc}=""),"",IF(INDEX({zone},{at},{vc})="","",INDEX({zone},{at},{vc})))')
        cell(f"{CK}{r}", f'=IF(${K}{r}="","",IF(${K}{r}="list","list|"&${KEY}{r}&"|"&${V1}{r},${K}{r}&"|"&${KEY}{r}))')
        cell(f"{GRP}{r}", f'=IF(${K}{r}="list","list|"&${KEY}{r},${K}{r})')
        # New here: 1 for a list value, category or map code this workbook lacks; x for a value of a list it does not have
        cell(f"{NEW}{r}", (f'=IFERROR(IF(${K}{r}="list",IF(ISNUMBER({which}),IF(${V1}{r}="","",'
                           f'IF(COUNTIF(INDEX({S}{list_cells},0,{which}),"="&{esc(f"${V1}{r}")})=0,{first_one},"")),"x"),'
                           f'IF(${K}{r}="category",IF(COUNTIF({own_cats},"="&{esc(f"${KEY}{r}")})=0,{first_one},""),'
                           f'IF(${K}{r}="map",IF(COUNTIF({own_codes},"="&{esc(f"${KEY}{r}")})=0,{first_one},""),""))),"")'))
        # Place: where a new row goes among its own kind (list|Stage#1 is the first value to add to Stage), or which holiday it is
        cell(f"{TAG}{r}", (f'=IF(${NEW}{r}=1,${GRP}{r}&"#"&COUNTIFS(${GRP}${r0}:${GRP}{r},${GRP}{r},${NEW}${r0}:${NEW}{r},1),'
                           f'IF(${K}{r}="holiday","holiday#"&COUNTIF(${K}${r0}:${K}{r},"holiday"),""))'))

    def pasted(letter, idx):
        """A pasted value by its reader line, or this workbook's own when the block has none or sends a blank."""
        return lambda ref: f'=IF({idx}=0,{own(ref)},IF(INDEX({col(letter)},{idx})="",{own(ref)},INDEX({col(letter)},{idx})))'

    # ---------------------------------------------------------------- general settings: column B, Owner to the last house note
    g0, g1 = lay["keys"][CARRY_FIRST], lay["keys"][CARRY_LAST]
    hb_, hc_ = helper("B"), helper("C")
    hdr(ws["A2"], fx=True)
    hdr(ws["B2"], fx=True)
    ws["A2"].value, ws["B2"].value = "Setting", "Value"
    for k in SETTING_KEYS[SETTING_KEYS.index(CARRY_FIRST):SETTING_KEYS.index(CARRY_LAST) + 1]:
        r = lay["keys"][k]
        ws[f"A{r}"] = k
        ws[f"A{r}"].font = F_BOLD
        fmt = DATE_FMT if k in ("HistoryStart", "ReachTested") else None
        if k in NEVER_CARRIED:
            cell(f"B{r}", "=" + own(f"$B${r}"), fmt)
            continue
        cell(f"{hb_}{r}", f'=IFERROR(MATCH("setting|"&$A{r},{col(CK)},0),0)')
        cell(f"{hc_}{r}", f'=IF(OR(${hb_}{r}=0,{move}=0),"",INDEX({col(V1)},${hb_}{r}))' if k in MOVE_ONLY else f'=IF(${hb_}{r}=0,"",INDEX({col(V1)},${hb_}{r}))')
        got = f'IF(ISNUMBER(${hc_}{r}),TEXT(${hc_}{r},"00"),${hc_}{r})' if k == "FYCode" else f"${hc_}{r}"   # the year code is two digits of text
        cell(f"B{r}", f'=IF(${hc_}{r}="",{own(f"$B${r}")},{got})', fmt)
    found = ctl("Pasted settings this version has a place for", f'=COUNTIF(${hb_}${g0}:${hb_}${g1},">0")')

    def keyed(a, b, kind, heads, owned, letters):
        """A block keyed by its first column (the category table, the activity map): this workbook's rows stay where they are
        and take the pasted values for the same key; each empty row below takes the next pasted row this workbook lacks."""
        h = helper("A")
        for j, text in enumerate(heads):
            hdr(ws.cell(row=a - 1, column=1 + j, value=text), fx=True)
        for r in range(a, b + 1):
            gap = f'{r - a + 1}-COUNTIF({S}$A${a}:$A{r},"?*")-COUNT({S}$A${a}:$A{r})'   # which empty row of this block it is
            cell(f"{h}{r}", (f'=IF({S}$A{r}<>"",IFERROR(MATCH("{kind}|"&{S}$A{r},{col(CK)},0),0),'
                             f'IFERROR(MATCH("{kind}#"&({gap}),{col(TAG)},0),0))'))
            cell(f"A{r}", f'=IF({S}$A{r}<>"",{S}$A{r},IF(${h}{r}=0,"",INDEX({col(KEY)},${h}{r})))')
            for letter, c in zip(letters, "BCD"):
                cell(f"{c}{r}", pasted(letter, f"${h}{r}")(f"${c}{r}"))
        news = ctl(f"New rows of kind {kind}", f'=COUNTIFS({col(K)},"{kind}",{col(NEW)},1)')
        room = ctl(f"Empty rows for kind {kind}", f"={b - a + 1}-COUNTIF({owned},\"?*\")-COUNT({owned})")
        return (ctl(f"Last row to copy, kind {kind}", f'=IFERROR(LOOKUP(2,1/({me}$A${a}:$A${b}<>""),ROW({me}$A${a}:$A${b})),{a - 1})'),
                f"MAX(0,{me}{news}-{me}{room})")

    cat_last, cat_lost = keyed(ca, cb, "category", CAT_HEADERS, own_cats, (V1, V2, V3))
    map_last, map_lost = keyed(ma, mb, "map", MAP_HEADERS, own_codes, (V1, V2))

    # ---------------------------------------------------------------- lists: own values, then the pasted values the list lacks
    ws[f"{list_first}1"] = "Dropdown lists"
    ws[f"{list_first}1"].font = F_SEC
    for name, c in lay["list_cols"].items():
        hdr(ws[f"{c}2"], fx=True)
        ws[f"{c}2"].value = name
        ws.column_dimensions[c].width = max(13, min(40, max(len(v) for v in LISTS[name]) + 2))
        for r in range(l0, l1 + 1):
            gap = f'{r - l0 + 1}-COUNTIF({S}{c}${l0}:{c}{r},"?*")-COUNT({S}{c}${l0}:{c}{r})'
            cell(f"{c}{r}", f'=IF({S}{c}{r}<>"",{S}{c}{r},IFERROR(INDEX({col(V1)},MATCH("list|"&{c}$2&"#"&({gap}),{col(TAG)},0)),""))')
        cell(f"{c}{l1 + 2}", f'=IFERROR(LOOKUP(2,1/({c}{l0}:{c}{l1}<>""),ROW({c}{l0}:{c}{l1})),{l0})')   # the list's last filled row
    grid_in, grid_own = f"{me}{list_cells}", f"{S}{list_cells}"
    new_vals = ctl("New list values", f'=COUNTIFS({col(K)},"list",{col(NEW)},1)')
    shown = ctl("New list values that found an empty row", f'=SUMPRODUCT(--({grid_own}=""),--({grid_in}<>""))')
    odd_lists = ctl("Values of lists this version does not have", f'=COUNTIF({col(NEW)},"x")')
    list_last_row = ctl("Last row to copy, lists", f"=MAX({list_first}{l1 + 2}:{list_last}{l1 + 2})")

    # ---------------------------------------------------------------- holidays: the pasted list replaces this workbook's
    # A copy cannot empty a cell, and a holiday cell holding empty text breaks every working-day count. So the rows this
    # workbook has beyond the pasted list repeat the last pasted date, which changes no count, and the copy stops there.
    he = helper("E")
    hdr(ws[f"E{ha - 1}"], fx=True)
    hdr(ws[f"F{ha - 1}"], fx=True)
    ws[f"E{ha - 1}"].value, ws[f"F{ha - 1}"].value = "Date", "Name"
    n_hol = rows["holiday"]
    own_last = ctl("Holiday rows this workbook has (to its last filled row)", f'=IFERROR(LOOKUP(2,1/({own_hols}<>""),ROW({own_hols}))-{ha - 1},0)')
    for r in range(ha, hb + 1):
        i = r - ha + 1
        cell(f"{he}{r}", f'=IF(OR({n_hol}=0,{i}>MAX({n_hol},{own_last})),0,IFERROR(MATCH("holiday#"&MIN({i},{n_hol}),{col(TAG)},0),0))')
        cell(f"E{r}", f'=IF({n_hol}=0,{own(f"$E${r}")},IF(${he}{r}=0,"",INDEX({col(KEY)},${he}{r})))', DATE_FMT)
        cell(f"F{r}", f'=IF({n_hol}=0,{own(f"$F${r}")},IF(${he}{r}=0,"",IF({i}>{n_hol},"{REPEAT}",INDEX({col(V1)},${he}{r}))))')

    # ---------------------------------------------------------------- months: leave days and target overrides, by month, in a version move
    m = lay["mon_cols"]
    mm, ml, mt = m["Month"], m["LeaveDays"], m["TargetOverride"]
    hl = helper(ml)
    hs = f"$B${lay['keys']['HistoryStart']}"
    ws[f"{mm}1"] = "Months"
    ws[f"{mm}1"].font = F_SEC
    for c in (mm, ml, mt):
        hdr(ws[f"{c}2"], fx=True)
        ws[f"{c}2"].value = next(h for h, x in m.items() if x == c)
        ws.column_dimensions[c].width = 14
    for r in range(mo0, mo1 + 1):
        cell(f"{mm}{r}", f'=IFERROR(DATE(YEAR({hs}),MONTH({hs})+{r - mo0},1),"")', "yyyy-mm")   # the month this row will be, once HistoryStart is copied
        cell(f"{hl}{r}", f'=IF({move}=0,0,IFERROR(MATCH("leave|"&${mm}{r},{col(CK)},0),0))')
        cell(f"{ml}{r}", pasted(V1, f"${hl}{r}")(f"${ml}${r}"), "0.0")
        cell(f"{mt}{r}", pasted(V2, f"${hl}{r}")(f"${mt}${r}"), "0.0")
    months_found = ctl("Pasted leave rows whose month is on the Months table", f'=COUNTIF(${hl}${mo0}:${hl}${mo1},">0")')
    ws.freeze_panes = "C3"
    protect(ws)

    def differ(rng):
        return f'SUMPRODUCT(--({me}{rng}&""<>{S}{rng}&""))'   # as text, like the tables

    q = lambda x: f"{me}{x}"   # noqa: E731
    return [
        dict(name="General settings", pasted=q(rows["setting"]), differ=differ(f"$B${g0}:$B${g1}"),
             src=f'"{SHEET}!B{g0}:B{g1}"', dst=f"{SETTINGS}!B{g0}", lost=f"{q(rows['setting'])}-{q(found)}+{q(odd_cols)}"),
        dict(name="Category table", pasted=q(rows["category"]), differ=differ(f"$A${ca}:$D${cb}"),
             src=f'"{SHEET}!A{ca}:D"&{q(cat_last)}', dst=f"{SETTINGS}!A{ca}", lost=cat_lost),
        dict(name="Activity map", pasted=q(rows["map"]), differ=differ(f"$A${ma}:$C${mb}"),
             src=f'"{SHEET}!A{ma}:C"&{q(map_last)}', dst=f"{SETTINGS}!A{ma}", lost=map_lost),
        dict(name="Lists", pasted=q(rows["list"]), differ=differ(list_cells),
             src=f'"{SHEET}!{list_first}{l0}:{list_last}"&{q(list_last_row)}', dst=f"{SETTINGS}!{list_first}{l0}",
             lost=f"{q(odd_lists)}+MAX(0,{q(new_vals)}-{q(shown)})"),
        dict(name="Holidays", pasted=q(n_hol), differ=differ(f"$E${ha}:$F${hb}"),
             src=f'"{SHEET}!E{ha}:F"&({ha - 1}+MAX({q(n_hol)},{q(own_last)}))', dst=f"{SETTINGS}!E{ha}", lost=f"MAX(0,{q(n_hol)}-{HOL_ROWS})"),
        dict(name="Months", pasted=q(rows["leave"]), differ=differ(f"${ml}${mo0}:${mt}${mo1}"),
             src=f'"{SHEET}!{ml}{mo0}:{mt}{mo1}"', dst=f"{SETTINGS}!{ml}{mo0}", lost=f"IF({q(move)}=0,0,{q(rows['leave'])}-{q(months_found)})"),
    ]


if (CAT_ROWS, MAP_ROWS, LIST_ROWS, MONTH_ROWS) != tuple(b - a + 1 for a, b in (settings_layout()[k] for k in ("cat", "map", "lists", "months"))):
    raise SystemExit("build stopped: settings_layout() does not give the Category table, the activity map, the lists and the months the rows schema.py counts")
