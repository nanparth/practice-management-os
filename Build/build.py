"""Build Practice Management OS workbooks.

Usage: python build.py <out_dir> <fixture_dir>
Writes Practice_Management_OS.xlsx (clean), Practice_Management_OS_Sample.xlsx (fictional rows,
date frozen by TodayOverride), LICENSE.txt and practice-management-os-text-update.xlsx
(the current wording of the rules and cards as a text update, see updates.py) into out_dir, and
pmos_fixture.xlsx (sample plus deliberately bad rows) into fixture_dir. verify.py recalculates and
checks them. The workbooks are plain Excel: every derived value is a formula; no macros or scripts.

Modules: content.py (all instruction text), schema.py (lists and table specs), samples.py (sample
and fixture rows), style.py (styles), engine.py (tables, Settings, Numbers, TimeCheck, Rules), pages.py
(Today, Key Dates, File view, Year, Growth, Help), transfer.py (Export, Outbox, Import, Landing, Rollover),
settings_band.py (the settings band of the export block, and SettingsIn, the sheet that lands it), updates.py (the
Updates sheet, through which Rules, Cards and the start line read their text, and the update workbook).

After a build, PAGERS holds one record per list and choice on the front pages (sheet, click-counter cell, page size,
the cells a control sits beside) and PANELS every framed panel. controls_hook() runs on each saved workbook and puts
the control PAGER_CONTROL names on each click counter.
"""
import os
import re
import sys
import zipfile
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.workbook.protection import WorkbookProtection

import content as K
import controls
import engine
import pages
import transfer
import updates
from samples import ADMIN_ROW, SAMPLES
from schema import LISTS, MONTH_ROWS, SAMPLE_TODAY, TABLES  # noqa: F401  (LISTS and MONTH_ROWS re-exported for verify.py)
__all__ = ["LISTS", "TABLES", "TABLE_ROWS", "PROMPT_ITEMS", "FRONT", "ORDER", "PAGERS", "PANELS", "PAGER_CONTROL", "UPDATE_FILE", "build", "controls_hook", "set_cfg",
           "write_text_update"]
TABLE_ROWS = {s["name"]: s["rows"] for s in TABLES}

FILE_VIEW = "File view"
FRONT = ["Today", "Key Dates", FILE_VIEW, "Year", "Growth", "Rollover", "Help"]
PAGERS = []            # one record per list, as the page builders returned them in the latest build
PANELS = []            # (sheet, first column, first row, last column, last row) of every panel drawn in the latest build
PAGER_CONTROL = "spin"  # the control put beside each list's start cell: "spin" (a Form Control spin button), or None for none
ORDER = FRONT + [s["name"] for s in TABLES] + ["Cards", "Numbers", engine.TIMECHECK, engine.SETTINGS, "Rules", updates.SHEET, "Export", "Outbox", "Import", "Landing", "SettingsIn"]
PROMPT_ITEMS = [c for _, group in K.CARD_GROUPS for c in group]
UPDATE_FILE = "practice-management-os-text-update.xlsx"   # the current wording as a text update, written beside the workbooks


def count_formulas(ws, boxes):
    return sum(1 for c1, r1, c2, r2 in boxes for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2)
               for c in row if isinstance(c.value, str) and c.value.startswith("="))


def set_cfg(wb, **kv):
    ws = wb[engine.SETTINGS]
    for r in range(2, 60):
        if ws.cell(r, 1).value in kv:
            ws.cell(r, 2).value = kv[ws.cell(r, 1).value]


def file_label(row):
    """A Files row as the File view picker lists it: the Files table's FileLabel formula, worked here for the default."""
    return f"{row['FileNo']}, {row['ShortName']}"


def controls_hook(path, pagers):
    """Runs on every workbook after it is saved: puts the chosen control on each list's and each choice's click
    counter, then checks the saved file and returns what it holds. While PAGER_CONTROL is None it does nothing.

    "spin": a Form Control spin button linked to the click counter. The counter is not a row number: it starts at
    pages.PAGE_HOME, each click moves it by one between 0 and pages.PAGE_MAX, and the page's own formulas turn the
    clicks into a page (or a tile), wrapping around, so the down arrow is the next page and no click runs past the end.
    A list gets a small up-down button at the top of its `beside` cells, as wide as that narrow column and a row and a
    half tall. A choice gets a left-right one, drawn wider than tall, starting in its `beside` cell. The sheets' objects
    are locked so nobody drags a control. Excel takes a control's position from its linked cell when the workbook
    opens, so each counter must hold PAGE_HOME in the saved file: that is checked here too.
    openpyxl cannot keep controls: loading and saving the workbook with it afterwards drops them."""
    if PAGER_CONTROL is None:
        return None
    if PAGER_CONTROL != "spin":
        raise SystemExit(f"PAGER_CONTROL is {PAGER_CONTROL!r}; controls_hook knows only 'spin' ({path}, {len(pagers)} pagers)")
    specs = []
    for p in pagers:
        spec = dict(kind="spin", sheet=p["sheet"], anchor=p["beside"].split(":")[0], linked_cell=p["start"],
                    min=p["min"], max=p["max"], step=p["step"], value=p["value"])
        if p["kind"] == "list":
            spec.update(height=pages.LIST_H * 1.5, horizontal=False)
        else:   # left and right arrows, in a box wider than tall; column N is too narrow to hold it, so it runs past it
            spec.update(width=32, height=20, dy=2, horizontal=True)
        specs.append(spec)
    found = controls.add_controls(str(path), specs, lock_objects=True)

    wrong = []
    saved = load_workbook(path, read_only=True)   # read only: saving it with openpyxl would drop the controls
    held = {(p["sheet"], p["start"]): saved[p["sheet"]][p["start"]].value for p in pagers}
    saved.close()
    for p in pagers:
        mine = [c for c in found if (c["sheet"], c["linked_cell"]) == (p["sheet"], p["start"])]
        if (p["min"], p["max"], p["step"], p["value"]) != (0, pages.PAGE_MAX, 1, pages.PAGE_HOME):
            wrong.append(f"{p['id']}: the pager asks for min, max, step, value {(p['min'], p['max'], p['step'], p['value'])}, not 0, {pages.PAGE_MAX}, 1, {pages.PAGE_HOME}")
        if held[(p["sheet"], p["start"])] != pages.PAGE_HOME:
            wrong.append(f"{p['id']}: linked cell {p['sheet']}!{p['start']} holds {held[(p['sheet'], p['start'])]!r} in the saved workbook, not {pages.PAGE_HOME}")
        if len(mine) != 1:
            wrong.append(f"{p['id']}: {len(mine)} controls linked to {p['sheet']}!{p['start']}, expected 1")
            continue
        c = mine[0]
        if not c["complete"] or c["kind"] != "spin":
            wrong.append(f"{p['id']}: the control on {p['sheet']}!{p['start']} is incomplete or not a spin button")
        if (c["min"], c["max"], c["step"], c["value"]) != (p["min"], p["max"], p["step"], p["value"]):
            wrong.append(f"{p['id']}: min, max, step, value are {(c['min'], c['max'], c['step'], c['value'])}, expected {(p['min'], p['max'], p['step'], p['value'])}")
        if c["horizontal"] != (p["kind"] == "choice"):
            wrong.append(f"{p['id']}: drawn {'left-right' if c['horizontal'] else 'up-down'} ({c['size']} points)")
        if c["linked_unlocked"] is not True:
            wrong.append(f"{p['id']}: linked cell {p['sheet']}!{p['start']} is not unlocked in the saved workbook, so a click would be refused")
        if not c["objects_locked"]:
            wrong.append(f"{p['id']}: sheet {p['sheet']} is not protected with its objects locked, so the control can be moved")
    if len(found) != len(pagers):
        wrong.append(f"{len(found)} controls in the workbook, {len(pagers)} pagers")
    if wrong:
        raise SystemExit(f"controls_hook: {path}: " + "; ".join(wrong))
    return found


def build(mode, out_path):
    """mode: clean | sample | fixture. With out_path None the workbook is returned unsaved (verify.py reads its borders)."""
    pages.reset()
    wb = Workbook()
    wb.remove(wb.worksheets[0])
    wb.properties.creator = K.AUTHOR
    with_rows = mode in ("sample", "fixture")
    today = SAMPLE_TODAY if with_rows else date.today()

    def add_name(name, ref):
        wb.defined_names[name] = DefinedName(name, attr_text=ref)

    front = {n: wb.create_sheet(n) for n in FRONT}
    engine.build_tables(wb, add_name, mode)
    num_keys, settings_box = engine.build_settings(wb, add_name, mode, today)
    engine.build_rules(wb)
    updates.build_updates(wb, add_name)   # the text Rules, Cards and the start line show: built in, or pasted as a text update
    engine.build_timecheck(wb, add_name, mode, today)
    refs = engine.build_numbers(wb, add_name, num_keys)
    pages.use_numbers(refs)   # the nav link to Key Dates counts from Numbers, on every page that has the links row
    PAGERS[:] = (pages.build_today(front["Today"], refs, add_name)
                 + pages.build_key_dates(front["Key Dates"], refs, add_name)
                 + pages.build_file(front[FILE_VIEW], add_name, file_label(SAMPLES["Files"][1] if with_rows else ADMIN_ROW))
                 + pages.build_growth(front["Growth"], refs, add_name))
    pages.build_year(front["Year"], refs)
    pages.build_help(front["Help"])
    pages.build_cards(wb.create_sheet("Cards"))
    transfer.build_export(wb, add_name)
    transfer.build_outbox(wb, add_name)
    transfer.build_import(wb, add_name)
    transfer.build_rollover(front["Rollover"], refs)
    PANELS[:] = pages.PANELS

    # tamper check baseline: how many formula cells Settings and Numbers hold as built
    set_cfg(wb, ExpectedSettingsFormulas=count_formulas(wb[engine.SETTINGS], settings_box),
            ExpectedNumbersFormulas=count_formulas(wb["Numbers"], refs["_tamper"]))
    if mode == "fixture":  # formula cells typed over, one on a table and one on Settings
        wb["Tasks"]["A2"] = "T26-0001"
        set_cfg(wb, QuarterStart=date(2026, 10, 1))

    wb._sheets = [wb[n] for n in ORDER]  # type: ignore[attr-defined]
    wb.active = 0
    wb.security = WorkbookProtection(lockStructure=True)  # no password: Review > Protect Workbook undoes it
    wb.calculation.fullCalcOnLoad = True  # shipped without cached values; Excel calculates on open
    if out_path is None:
        return wb
    # Saved under a working name, given its controls and checked there, and only then given its real name: a failure on the
    # way never leaves a workbook without its controls, or with unchecked ones, under the name that ships.
    out_path = Path(out_path)
    working = out_path.with_name(out_path.stem + ".tmp.xlsx")
    try:
        wb.save(working)
        controls_hook(working, PAGERS)
        os.replace(working, out_path)
    finally:
        working.unlink(missing_ok=True)
    return out_path


def text_totals():
    """(characters in all rules, characters in all cards): the figures the limits in content.py are set against."""
    return sum(len(t) for _, t in K.CORE_RULES), sum(len(t) for _, _, _, t in PROMPT_ITEMS)


def removed_words(rules=None, cards=None):
    """Removed features that a rule or a card (its name or its text) still names; empty when none does."""
    texts = [t for _, t in (K.CORE_RULES if rules is None else rules)]
    texts += [x for n, _, _, t in (PROMPT_ITEMS if cards is None else cards) for x in (n, t)]
    return sorted({w for w in K.REMOVED_WORDS for t in texts if w in pages.card_text(t).lower()})


def check_prompts():
    too_long = [(n, len(t)) for n, _, _, t in PROMPT_ITEMS if len(pages.card_text(t)) > K.PROMPT_LIMIT]
    if too_long:
        raise SystemExit(f"Cards over {K.PROMPT_LIMIT} characters: {too_long}")
    rules, cards = text_totals()
    if rules > K.RULES_LIMIT or cards > K.CARDS_LIMIT:
        raise SystemExit(f"Instruction text too long: rules {rules} (limit {K.RULES_LIMIT}), cards {cards} (limit {K.CARDS_LIMIT})")
    if removed_words():
        raise SystemExit(f"A rule or card names something removed: {removed_words()}")
    updates.check_text(updates.rows())   # Basic Multilingual Plane only, so Python len equals Excel LEN: a text update states lengths


def write_text_update(path, text_version=None, rules=None, cards=None, start_line=None, base_version=None):
    """Write an update workbook for the given wording (this build's own when nothing is given): updates.write_text_update,
    then a look through the written parts for anything of the machine that built it. Returns the block as written.
    rules: (number, text) pairs. cards: tuples of a card name first and its text last. start_line: the start line text."""
    blk = updates.write_text_update(path, K.TEXT_VERSION if text_version is None else text_version, rules, cards, start_line, base_version)
    local = re.compile(r"[A-Za-z]:[\\/]Users|[\\/]home[\\/]|[\w.+-]+@[\w-]+\.[a-z]{2,}", re.I)   # a user path, or an email address
    with zipfile.ZipFile(path) as z:
        found = sorted({m.group(0) for name in z.namelist() for m in local.finditer(z.read(name).decode("utf-8", "replace"))})
    if found:
        raise SystemExit(f"{path}: the update workbook holds a user path or an email address: {found}")
    return blk


if __name__ == "__main__":
    check_prompts()
    out = Path(sys.argv[1])
    out.mkdir(parents=True, exist_ok=True)
    print(build("clean", out / "Practice_Management_OS.xlsx"))
    print(build("sample", out / "Practice_Management_OS_Sample.xlsx"))
    (out / "LICENSE.txt").write_text(K.MIT_TEXT, encoding="utf-8", newline="\n")
    write_text_update(out / UPDATE_FILE)
    print(out / UPDATE_FILE)
    fx_dir = Path(sys.argv[2])
    fx_dir.mkdir(parents=True, exist_ok=True)
    print(build("fixture", fx_dir / "pmos_fixture.xlsx"))
