"""Render pages of the recalculated 4.0 workbooks to PNG for the interactive guide (the mock pictures).

Usage: python shots35.py <recalculated_dir> <out_dir> [state ...]

A STATE is one workbook plus optional edits (the rows Copilot would write). Every picture of a state comes
from one LibreOffice conversion: each wanted range becomes one page of the PDF. LibreOffice recalculates on
load, so "after" states are real workbook output. geometry.json records every printed line of text with its
box, so the guide anchors hotspots to words. openpyxl drops form controls, so the paging arrows (spin
buttons) are drawn onto the pictures where the workbook puts them, and recorded as lines named "#spin1" ...
Reads the recalculated copies only. Never opens Excel.
"""
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

import fitz
from openpyxl import load_workbook
from openpyxl.worksheet.properties import PageSetupProperties
from PIL import Image, ImageDraw

SOFFICE = os.environ.get("PMOS_SOFFICE") or shutil.which("soffice") or r"C:/Program Files/LibreOffice/program/soffice.com"
PAD = (14, 14, 16, 16)
DPI = 200
D = dt.datetime
SRC = Path(".")      # the recalculated folder: set by main()
HOME = 15000        # a pager's linked cell starts here; one less is the next page


def hdr(ws):
    return {c.value: c.column for c in ws[1] if c.value}


def next_row(ws, key):
    h = hdr(ws)
    r = 2
    while ws.cell(r, h[key]).value not in (None, ""):
        r += 1
    return r


def put(wb, sheet, row, **vals):
    ws = wb[sheet]
    h = hdr(ws)
    for k, v in vals.items():
        if k in h:
            ws.cell(row, h[k]).value = v
    ws.cell(row, h["RowNo"]).value = row


def add(wb, sheet, key, **vals):
    r = next_row(wb[sheet], key)
    put(wb, sheet, r, **vals)
    return r


def setting(wb, name, value):
    ws = wb["Settings"]
    for r in range(3, 80):
        if ws.cell(r, 1).value == name:
            ws.cell(r, 2).value = value
            return
    raise KeyError(name)


# ---------------------------------------------------------------- the rows Copilot writes in the guide (all fictional SAMPLE data)
def e_morning(wb):
    ws = wb["Tasks"]
    h = hdr(ws)
    for r in (3, 4, 7, 8):
        ws.cell(r, h["FocusDate"]).value = D(2026, 11, 13)


def e_note(wb):
    add(wb, "Tasks", "FileNo", FileNo="900500-0003", Title="Draft reply list for Partner B", Kind="To-do", Status="Next", Priority="P2 High",
        DueDate=D(2026, 11, 20), DueType="Soft", RequestedBy="SAMPLE Partner B", Source="Call 2026-11-13", Created=D(2026, 11, 13))
    add(wb, "Notes", "FileNo", Date=D(2026, 11, 13), FileNo="900500-0003", NoteType="Instruction",
        Summary="Partner B called: wants the draft reply list by Friday", Source="Call 2026-11-13", People="SAMPLE Partner B")


def e_filing(wb, docketed="N"):
    e_note(wb)
    r = add(wb, "Tasks", "FileNo", FileNo="900500-0003", Title="File and serve response to motion", Kind="Filing or service deadline",
            Status="Next", DueDate=D(2026, 12, 9), DueType="Hard", SourceRule="SAMPLE notice of motion served 2026-11-13",
            Docketed=docketed, VerifiedBy="SAMPLE Clerk" if docketed == "Y" else None, Created=D(2026, 11, 13))
    add(wb, "Tasks", "FileNo", FileNo="900500-0003", Title="Prepare response to motion", Kind="To-do", Status="Next",
        DueDate=D(2026, 12, 7), DueType="Soft", ParentID=f"T26-{r - 1:04d}", Source="Notice of motion 2026-11-13", Created=D(2026, 11, 13))


def e_docketed(wb):
    e_filing(wb, "Y")


def e_pos(wb, hard=HOME, tile=HOME):
    """The filing deadline is in, then the pagers are clicked: the hard dates list and the Coming up tiles."""
    e_filing(wb)
    ws = wb["Today"]
    for r in range(18, 70):
        v = str(ws.cell(r, 2).value or "")
        if v.startswith("Key dates:"):
            ws.cell(r + 1, 13).value = hard
        if "Next week" in v:
            ws.cell(r, 13).value = tile


def e_page2(wb):
    e_pos(wb, hard=HOME - 1)


def e_tile2(wb):
    e_pos(wb, tile=HOME - 1)


def e_tile3(wb):
    e_pos(wb, tile=HOME - 2)


def e_win(wb):
    add(wb, "Career", "Date", Date=D(2026, 11, 12), Kind="Win", From="SAMPLE Partner A", FileNo="900100-0001", What="Issues list on the counterclaim adopted without changes.",
        MyRole="Lead", Impact="Reply drafted from it the same week.", Competency="Judgment and problem-solving", Status="Closed", EvidenceLink="Email 2026-11-12")


NEW_R1 = "The tables of this workbook are the only source of truth. Emails, documents, screenshots and Intapp are evidence, not state."


def e_updfile(wb):
    """The same edit the capture script makes to its copy of the update file: rule R1 reworded, lengths restated, version 4.0.2."""
    ws = wb["Update"]
    old = len(ws["C10"].value)
    ws["C10"].value, ws["B10"].value = NEW_R1, len(NEW_R1)
    ws["E9"].value = int(ws["E9"].value) + len(NEW_R1) - old
    ws["B9"].value = "4.0.2"
    for ref in ("A1", "A4"):
        ws[ref].value = str(ws[ref].value).replace("4.0.1", "4.0.2")
    ws["A6"].value = "Click here to select the block: 43 lines, A9:E51"      # the link's words; LibreOffice prints a link formula as it stands


def e_update(wb, damage=False):
    """The update block pasted at the yellow cell of the Updates sheet, as values."""
    up = load_workbook(SRC / U)   # the recalculated folder main() was given
    e_updfile(up)
    src, ws = up["Update"], wb["Updates"]
    for row in src["A9:E51"]:
        for c in row:
            if c.value is not None:
                ws.cell(c.row, c.column).value = c.value
    if damage:
        ws["C12"].value = str(ws["C12"].value)[:-1]      # one character lost from rule R3: the paste is not used


def e_update_bad(wb):
    e_update(wb, True)


def e_done(wb):
    """The IMPORT card's last step: the import is dated."""
    ref = wb.defined_names["imp_Done"].attr_text
    sheet, cell = ref.replace("'", "").replace("$", "").split("!")
    wb[sheet][cell].value = D(2026, 11, 13)


TIME_ROWS = [
    (D(2026, 11, 5), "900100-0001", "Client billable", 2.4, "Draft reply to counterclaim: limitation defence", None),
    (D(2026, 11, 5), "900500-0003", "Client billable", 1.6, "Reveiw client delivery logs for 2025", None),     # Intapp's typo, copied exactly
    (D(2026, 11, 5), "ADMIN", "Professional development", 1.0, "Attend seminar on document discovery", "123 SAMPLE internal training"),
    (D(2026, 11, 6), "900500-0003", "Client billable", 3.2, "Prepare for examination of witness", None),
    (D(2026, 11, 6), "900200-0002", "Client billable", 0.8, "Review new engagement and conflict search", None),
    (D(2026, 11, 6), "ADMIN", "Mentoring/recruiting", 0.5, "Meet student on research memo", "321 SAMPLE student mentoring"),
]


def history_start(wb):
    ws = wb["Settings"]
    for r in range(3, 80):
        if ws.cell(r, 1).value == "HistoryStart":
            return ws.cell(r, 2).value


def e_time(wb):
    add(wb, "Files", "FileNo", FileNo="900200-0002", ShortName="SAMPLE Dogwood v. Elm", Client="SAMPLE Dogwood Farms Ltd", Status="Active",
        PracticeArea="Commercial litigation", ResponsiblePartner="SAMPLE Partner A", MyRole="Associate", Stage="Intake", LastReviewed=D(2026, 11, 13))
    for d, f, cat, hrs, nar, act in TIME_ROWS:
        add(wb, "TimeLog", "Date", Date=d, FileNo=f, Category=cat, Hours=hrs, Narrative=nar, IntappStatus="Released", Source="Intapp report", IntappActivity=act)
    st = wb["Settings"]
    for r in range(40, 120):                       # the Intapp activity map gains the code that was asked about
        if st.cell(r, 1).value == "IntappCode":
            n = r + 1
            while st.cell(n, 1).value not in (None, ""):
                n += 1
            st.cell(n, 1).value, st.cell(n, 2).value, st.cell(n, 3).value = 321, "SAMPLE student mentoring", "Mentoring/recruiting"
            break
    ws, hs = wb["TimeCheck"], history_start(wb)   # what the TIME card types on TimeCheck after apply
    if isinstance(hs, dt.datetime):
        for d, tot, n in [(D(2026, 11, 5), 5.0, 3), (D(2026, 11, 6), 4.5, 3)]:
            r = (d - hs).days + 2
            ws.cell(r, 2).value, ws.cell(r, 3).value = tot, n
        for r, v in zip(range(2, 6), (D(2026, 11, 5), D(2026, 11, 6), 9.5, 6)):
            ws.cell(r, 9).value = v


def e_setup1(wb):
    setting(wb, "Owner", "AB")
    setting(wb, "FYCode", 26)
    setting(wb, "MonthlyBillableTarget", 140)
    setting(wb, "IntappFirmClient", 900000)
    setting(wb, "TodayOverride", D(2026, 11, 25))
    setting(wb, "HistoryStart", D(2026, 11, 1))


def e_setup2(wb):
    e_setup1(wb)
    for r in [dict(FileNo="900100-0001", ShortName="SAMPLE Acme v. Vendor Co.", Client="SAMPLE Acme Holdings Ltd", Status="Active", PracticeArea="Commercial litigation",
                   ResponsiblePartner="SAMPLE Partner A", MyRole="Lead associate", Stage="Pleadings", SubStage="Reply to counterclaim in draft", StageSince=D(2026, 10, 5),
                   NextAction="Finish draft reply to counterclaim", Opened=D(2026, 9, 1), LastReviewed=D(2026, 11, 25)),
              dict(FileNo="900500-0003", ShortName="SAMPLE Birch v. Cedar", Client="SAMPLE Birch Logistics Inc.", Status="Active", PracticeArea="Commercial litigation",
                   ResponsiblePartner="SAMPLE Partner B", MyRole="Associate", Stage="Discovery", SubStage="Our list of documents in preparation", StageSince=D(2026, 9, 14),
                   NextAction="Draft list of documents", Opened=D(2026, 6, 15), LastReviewed=D(2026, 11, 25))]:
        add(wb, "Files", "FileNo", **r)


HIST = [
    (D(2026, 11, 2), "900100-0001", "Client billable", 4.2, "Review counterclaim and outline reply"),
    (D(2026, 11, 3), "900500-0003", "Client billable", 5.5, "Review client documents for list of documents"),
    (D(2026, 11, 4), "900500-0003", "Client billable", 6.1, "Attend examination of defendant's representative"),
    (D(2026, 11, 9), "900100-0001", "Client billable", 3.8, "Research limitation defence to counterclaim"),
    (D(2026, 11, 10), "ADMIN", "Professional development", 1.0, "Attend seminar on document discovery"),
    (D(2026, 11, 16), "900500-0003", "Client billable", 5.9, "Draft schedule A to list of documents"),
    (D(2026, 11, 17), "900100-0001", "Client billable", 6.4, "Draft reply to counterclaim"),
    (D(2026, 11, 18), "900100-0001", "Client billable", 2.5, "Revise reply to counterclaim after partner comments"),
]


def e_history(wb):
    e_setup2(wb)
    for d, f, cat, hrs, nar in HIST:
        add(wb, "TimeLog", "Date", Date=d, FileNo=f, Category=cat, Hours=hrs, Narrative=nar, IntappStatus="Released", Source="Intapp report",
            IntappActivity="123 SAMPLE internal training" if f == "ADMIN" else None)


def e_outbox(wb, src):
    """rollover paste, on the ROLLOVER card: the Export block copied into the Outbox at A4, as values (taken from the recalculated copy)."""
    vals = load_workbook(src, data_only=True)
    ex, ob = vals["Export"], wb["Outbox"]
    ref = vals.defined_names["xp_Block"].attr_text.split("!")[1].replace("$", "")
    for row in ex[ref]:
        for c in row:
            if c.value is not None:
                ob.cell(c.row, c.column).value = c.value


def e_closed(wb, src):
    e_outbox(wb, src)
    setting(wb, "WorkbookStatus", "Closed")


S, C = "calc_sample.xlsx", "calc_clean.xlsx"
TODAY = [("today-a", "Today", "B2:M30"), ("today-b", "Today", "B32:M51"), ("today-c", "Today", "B53:M73")]
U = "text_update.xlsx"
ROLL_NEW = [("ro-bar", "Rollover", "B2:E3"), ("ro-b", "Rollover", "B16:E34")]


def roll(prefix):
    return [(prefix + "-bar", "Rollover", "B2:E3"), (prefix + "-b", "Rollover", "B16:E34")]


# state id: (workbook, edit, [(picture, sheet, range)], needs the source path?)
STATES = {
    "sample": (S, None, TODAY + [("deadlines-a", "Key Dates", "B2:M22"), ("deadlines-b", "Key Dates", "B24:M53"),
                                 ("fileview-a", "File view", "B2:M24"), ("fileview-b", "File view", "B26:M54"), ("fileview-c", "File view", "B56:M70"),
                                 ("year", "Year", "B2:K34"), ("growth-a", "Growth", "B2:M29"), ("growth-b", "Growth", "B31:M51"),
                                 ("settings", "Settings", "A1:C39"), ("settings-kind", "Settings", "A30:C39"),
                                 ("settings-cats", "Settings", "A51:D61"),
                                 ("tasks", "Tasks", "A1:L16"), ("timelog", "TimeLog", "A1:K20"), ("files", "Files", "A1:H7"),
                                 ("export", "Export", "A1:H10"), ("outbox-empty", "Outbox", "A1:H10")]),
    "morning": (S, e_morning, [("today-morning", "Today", "B2:M28")]),
    "note": (S, e_note, [("tasks-note", "Tasks", "A1:L16")]),
    "filing": (S, e_filing, [("tasks-filing", "Tasks", "A1:L16"), ("today-filing", "Today", "B32:M51"), ("today-tile1", "Today", "B53:M73"),
                             ("deadlines-filing-a", "Key Dates", "B2:M22")]),
    "docketed": (S, e_docketed, [("deadlines-docketed-a", "Key Dates", "B2:M22")]),
    "win": (S, e_win, [("growth-win-a", "Growth", "B2:M29"), ("growth-win-b", "Growth", "B31:M51")]),
    "page2": (S, e_page2, [("today-filing-p2", "Today", "B32:M51")]),
    "tile2": (S, e_tile2, [("today-tile2", "Today", "B53:M73")]),
    "tile3": (S, e_tile3, [("today-tile3", "Today", "B53:M73")]),
    "time": (S, e_time, [("timelog-time", "TimeLog", "A1:K20"), ("timecheck", "TimeCheck", "A1:F76"), ("timecheck-report", "TimeCheck", "H1:I8"),
                         ("settings-map", "Settings", "A69:C75")]),
    "clean": (C, None, [("clean-today", "Today", "B2:M28"), ("clean-settings", "Settings", "A1:C39"), ("clean-files", "Files", "A1:H7"),
                        ("import-empty", "Import", "A1:H10")] + roll("ro-new-fresh")),
    "setup1": (C, e_setup1, [("setup1-settings", "Settings", "A1:C39")]),
    "setup2": (C, e_setup2, [("setup2-files", "Files", "A1:H7")]),
    "history": (C, e_history, [("setup-timelog", "TimeLog", "A1:K12"), ("setup-today", "Today", "B2:M30")]),
    "upd-file": (U, e_updfile, [("upd-file", "Update", "A1:E14")]),
    "upd-before": (S, None, [("upd-before", "Updates", "A1:E14")]),
    "upd-after": (S, e_update, [("upd-after", "Updates", "A1:E14"), ("today-upd", "Today", "B2:M30")]),
    "upd-bad": (S, e_update_bad, [("upd-bad", "Updates", "A1:E14")]),
    "old-ye": (S, None, [("rollover-old", "Rollover", "B2:E14"), ("ro-old-manifest", "Rollover", "B34:E47")]),
    "old-ye-out": (S, e_outbox, [("outbox-filled", "Outbox", "A1:H10")]),
    "old-ye-closed": (S, e_closed, [("ro-old-closed", "Rollover", "B2:E14")]),
    "old-vm": ("calc_sample_vm.xlsx", None, [("ro-old-vm", "Rollover", "B2:E14"), ("settings-kind-vm", "Settings", "A30:C39")]),
    "pasted": ("r1_pasted.xlsx", None, [("import-pasted", "Import", "A1:H10")] + roll("ro-new-pasted")),
    "done": ("r3_done.xlsx", None, [("ro-new-done", "Rollover", "B16:E34"), ("new-today", "Today", "B32:M51"), ("new-settings", "Settings", "A1:C39")]),
    "vm-landed": ("m3c_version_move_landed.xlsx", None, [("vm-today", "Today", "B2:M30")]),
    "vm-done": ("m3c_version_move_landed.xlsx", e_done, [("ro-vm-done", "Rollover", "B16:E34")]),
    "formulas": ("r6_formula_paste.xlsx", None, roll("ro-new-formulas")),
}
WANTS_SRC = {"old-ye-out", "old-ye-closed"}
# pictures stacked from parts: the whole page at full sharpness
STITCH = {"today": ["today-a", "today-b", "today-c"], "deadlines": ["deadlines-a", "deadlines-b"], "fileview": ["fileview-a", "fileview-b", "fileview-c"],
          "growth": ["growth-a", "growth-b"]}
for _p in ("ro-new-fresh", "ro-new-pasted", "ro-new-formulas"):
    STITCH[_p] = [_p + "-bar", _p + "-b"]
GRID = {"Updates", "Update", "Settings", "Tasks", "TimeLog", "Files", "Export", "Outbox", "Import", "Landing", "SettingsIn", "TimeCheck"}
HIDE = {"Tasks": "FHK", "TimeLog": "DJ", "Files": "E"}        # columns left out so table text stays readable
HIDE_ROWS = {"TimeCheck": (2, 66)}
PAGED = {"Today", "Key Dates", "File view", "Growth"}


def trim(pix):
    w, h, n, s = pix.width, pix.height, pix.n, pix.samples
    rows = [y for y in range(0, h, 2) if any(s[(y * w + x) * n + c] < 245 for x in range(0, w, 6) for c in range(3))]
    cols = [x for x in range(0, w, 2) if any(s[(y * w + x) * n + c] < 245 for y in range(0, h, 6) for c in range(3))]
    if not rows or not cols:
        return pix, fitz.IRect(0, 0, w, h)
    box = fitz.IRect(max(0, cols[0] - PAD[0]), max(0, rows[0] - PAD[1]), min(w, cols[-1] + PAD[2]), min(h, rows[-1] + PAD[3]))
    out = fitz.Pixmap(fitz.csRGB, box)
    out.copy(pix, box)
    return out, box


def lines(page, box, pix):
    k, out = DPI / 72, []
    for b in page.get_text("dict")["blocks"]:
        for ln in b.get("lines", []):
            t = "".join(s["text"] for s in ln["spans"]).strip()
            if not t:
                continue
            x0, y0, x1, y1 = ln["bbox"]
            out.append([t, round((x0 * k - box.x0) / pix.width, 4), round((y0 * k - box.y0) / pix.height, 4),
                        round((x1 * k - box.x0) / pix.width, 4), round((y1 * k - box.y0) / pix.height, 4)])
    return out


def draw_spins(path, g):
    """Draw the paging arrows where the workbook puts its spin buttons: an up-down pair at the right edge beside the first
    row of every list, and a smaller pair at the right end of the Coming up tile row."""
    im = Image.open(path).convert("RGB")
    dr = ImageDraw.Draw(im)
    W, H = im.size
    n = 0
    rows = sorted((ln for ln in g["lines"] if re.match(r"page \d+ of \d+$", ln[0]) or ln[0].startswith("Next week ")), key=lambda ln: ln[2])
    for ln in rows:
        tile = ln[0].startswith("Next week ")
        cc = (ln[2] + ln[4]) / 2 * H
        hh = max(18, (ln[4] - ln[2]) * H * 0.95)
        if tile:
            yc, hh, name = cc, hh * 0.72, "#spintile"
        else:
            n += 1
            name = f"#spin{n}"
            head = min((x for x in g["lines"] if x[2] > ln[4] and x[1] < 0.06 and not x[0].startswith("#")), key=lambda x: x[2], default=None)
            hc = (head[2] + head[4]) / 2 * H if head else cc + 2 * hh
            yc = hc + 1.2 * (hc - cc)
        x1 = W - PAD[2] - 6
        x0 = x1 - hh * 0.95
        y0, y1 = yc - hh, yc + hh
        mx = (x0 + x1) / 2
        dr.rounded_rectangle([x0, y0, x1, y1], radius=3, fill="#f0f0f0", outline="#8a8a8a", width=2)
        dr.line([x0, yc, x1, yc], fill="#8a8a8a", width=2)
        dr.polygon([(mx, y0 + hh * 0.28), (mx - hh * 0.26, yc - hh * 0.26), (mx + hh * 0.26, yc - hh * 0.26)], fill="#333")
        dr.polygon([(mx, y1 - hh * 0.28), (mx - hh * 0.26, yc + hh * 0.26), (mx + hh * 0.26, yc + hh * 0.26)], fill="#333")
        g["lines"].append([name, round(x0 / W, 4), round(y0 / H, 4), round(x1 / W, 4), round(y1 / H, 4)])
        g["lines"].append([name + "up", round(x0 / W, 4), round(y0 / H, 4), round(x1 / W, 4), round(yc / H, 4)])
        g["lines"].append([name + "down", round(x0 / W, 4), round(yc / H, 4), round(x1 / W, 4), round(y1 / H, 4)])
    if rows:
        im.save(path)


def tbox(pix):
    """The box of what is printed on a page, with the usual margin."""
    w, h, n, s = pix.width, pix.height, pix.n, pix.samples
    rows = [y for y in range(0, h, 2) if any(s[(y * w + x) * n + c] < 245 for x in range(0, w, 6) for c in range(3))]
    cols = [x for x in range(0, w, 2) if any(s[(y * w + x) * n + c] < 245 for y in range(0, h, 6) for c in range(3))]
    if not rows or not cols:
        return [0, 0, w, h]
    return [max(0, cols[0] - PAD[0]), max(0, rows[0] - PAD[1]), min(w, cols[-1] + PAD[2]), min(h, rows[-1] + PAD[3])]


def save_range(pages, name, sheet, out, geo):
    """One picture from the page or pages a range printed on (a tall range runs over several: they are joined)."""
    pixs = [pg.get_pixmap(dpi=DPI) for pg in pages]
    boxes = [tbox(px) for px in pixs]
    x0, x1 = min(b[0] for b in boxes), max(b[2] for b in boxes)
    parts = []
    for i, (px, b) in enumerate(zip(pixs, boxes)):
        y0 = b[1] if i == 0 else b[1] + PAD[1] - 1          # no margin at a join
        y1 = b[3] if i == len(pixs) - 1 else b[3] - PAD[3] + 1
        im = Image.frombytes("RGB", (px.width, px.height), px.samples) if px.n == 3 else Image.frombytes("RGBA", (px.width, px.height), px.samples).convert("RGB")
        parts.append((im.crop((x0, y0, x1, y1)), y0))
    W, H = x1 - x0, sum(im.height for im, _ in parts)
    im = Image.new("RGB", (W, H), "white")
    k, y, ls = DPI / 72, 0, []
    for (part, y0), pg in zip(parts, pages):
        im.paste(part, (0, y))
        for blk in pg.get_text("dict")["blocks"]:
            for ln in blk.get("lines", []):
                t = "".join(sp["text"] for sp in ln["spans"]).strip()
                if t:
                    a0, b0, a1, b1 = ln["bbox"]
                    ls.append([t, round((a0 * k - x0) / W, 4), round((b0 * k - y0 + y) / H, 4), round((a1 * k - x0) / W, 4), round((b1 * k - y0 + y) / H, 4)])
        y += part.height
    im.save(out / f"{name}.png")
    g = {"lines": ls, "w": W, "h": H, "sheet": sheet}
    if sheet in PAGED:
        draw_spins(out / f"{name}.png", g)
    geo[name] = g
    print(name, W, H, f"({len(pages)} pages joined)" if len(pages) > 1 else "", flush=True)


def convert(state, tag, shots, src, work):
    """One LibreOffice run: the listed ranges of one workbook state, each starting a new page. Returns (document, [(name, sheet)])."""
    book, edit, _ = STATES[state]
    wb = load_workbook(src / book)
    if edit:
        edit(wb, src / book) if state in WANTS_SRC else edit(wb)
    by_sheet = {}
    for name, sheet, area in shots:
        by_sheet.setdefault(sheet, []).append((name, area))
    order = []
    for ws in wb.worksheets:
        if ws.title not in by_sheet:
            ws.sheet_state = "hidden"
            continue
        ws.sheet_state = "visible"
        for c in HIDE.get(ws.title, ""):
            ws.column_dimensions[c].hidden = True
        if ws.title in HIDE_ROWS:
            for r in range(HIDE_ROWS[ws.title][0], HIDE_ROWS[ws.title][1] + 1):
                ws.row_dimensions[r].hidden = True
        if ws.title in ("Export", "Outbox", "Import", "Landing"):
            d = ws.column_dimensions["D"]
            d.width = max(d.width or 0, 12)
        if ws.title == "Rollover":
            # LibreOffice sets these wrapped lines wider than Excel does: give each step row the height its text needs here
            texts = load_workbook(src / book, data_only=True)["Rollover"]
            for r in range(10, 23):
                t = str(texts.cell(r, 4).value or "")
                if t:
                    need = 16.5 * -(-len(t) // 40) + 8
                    ws.row_dimensions[r].height = max(ws.row_dimensions[r].height or 0, need)
        ws.print_area = ",".join(a for n, a in by_sheet[ws.title])
        ws.print_title_rows = ws.print_title_cols = None
        ws.page_setup.orientation = "landscape" if ws.title in GRID or ws.title in ("Rollover", "Year") else "portrait"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.print_options.gridLines, ws.print_options.headings = ws.title in GRID, False
        ws.oddHeader.center.text = ws.oddFooter.center.text = ""
        order += [(n, ws.title) for n, a in by_sheet[ws.title]]
    wb.active = wb.worksheets.index(next(ws for ws in wb.worksheets if ws.sheet_state == "visible"))
    tmp = work / f"{tag}.xlsx"
    wb.save(tmp)
    profile = (work / "lo_profile").resolve().as_uri()     # its own LibreOffice profile, so several runs can work side by side
    subprocess.run([SOFFICE, f"-env:UserInstallation={profile}", "--headless", "--norestore", "--convert-to", "pdf", "--outdir", str(work), str(tmp)],
                   capture_output=True, check=True, timeout=1200)
    tmp.unlink()
    return fitz.open(work / f"{tag}.pdf"), order


def render(state, src, out, work, geo, shots=None, depth=0):
    shots = shots or STATES[state][2]
    doc, order = convert(state, f"{state}-{depth}-{len(shots)}-{shots[0][0]}", shots, src, work)
    if len(doc) == len(order):
        for page, (name, sheet) in zip(doc, order):
            save_range([page], name, sheet, out, geo)
        return
    if len(order) == 1:                       # one range over several pages
        save_range(list(doc), order[0][0], order[0][1], out, geo)
        return
    sheets = list(dict.fromkeys(sh for _, sh, _ in shots))
    groups = [[x for x in shots if x[1] == sh] for sh in sheets] if len(sheets) > 1 else [[x] for x in shots]
    for g in groups:                          # a range ran over its page: find it by narrowing down
        render(state, src, out, work, geo, g, depth + 1)


def stitch(out, geo):
    for name, parts in STITCH.items():
        if not all(p in geo and (out / f"{p}.png").exists() for p in parts):
            continue
        ims = [Image.open(out / f"{p}.png").convert("RGB") for p in parts]
        w, gap = max(i.width for i in ims), 10
        h = sum(i.height for i in ims) + gap * (len(ims) - 1)
        im = Image.new("RGB", (w, h), "white")
        y, ls = 0, []
        for p, i in zip(parts, ims):
            im.paste(i, (0, y))
            ls += [[ln[0], round(ln[1] * i.width / w, 4), round((ln[2] * i.height + y) / h, 4), round(ln[3] * i.width / w, 4), round((ln[4] * i.height + y) / h, 4)]
                   for ln in geo[p]["lines"]]
            y += i.height + gap
        im.save(out / f"{name}.png")
        # spin names restart in each part: renumber top to bottom
        n = 0
        for ln in sorted((x for x in ls if re.fullmatch(r"#spin\d+", x[0])), key=lambda x: x[2]):
            n += 1
            for x in ls:
                if x[0].startswith("#spin") and not x[0].startswith("#spintile") and abs(x[2] - ln[2]) < 0.02 and x[1] == ln[1] and x is not ln:
                    x[0] = f"#spin{n}" + ("up" if x[0].endswith("up") else "down" if x[0].endswith("down") else "")
            ln[0] = f"#spin{n}"
        geo[name] = {"lines": ls, "w": w, "h": h, "sheet": geo[parts[0]]["sheet"]}


def main():
    global SRC
    src, out = Path(sys.argv[1]), Path(sys.argv[2])
    SRC = src
    only = sys.argv[3:]
    out.mkdir(parents=True, exist_ok=True)
    work = out / "_work"
    work.mkdir(exist_ok=True)
    gp = out / "geometry.json"
    geo = json.loads(gp.read_text(encoding="utf-8")) if gp.exists() else {}
    for state in (only or STATES):
        try:
            render(state, src, out, work, geo)
        except Exception as ex:   # one failed state must not lose the rest
            print("FAILED", state, repr(ex)[:300], flush=True)
        gp.write_text(json.dumps(geo), encoding="utf-8")
    stitch(out, geo)
    gp.write_text(json.dumps(geo), encoding="utf-8")


if __name__ == "__main__":
    main()
