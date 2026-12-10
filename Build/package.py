"""Assemble the release zip of Practice Management OS from a built out folder.

Usage: python package.py <out_dir> <dist_dir>
out_dir holds what build.py and the guide (guide/make_interactive.py) wrote: the two workbooks, LICENSE.txt and the guide as
HTML and PDF. Writes <dist_dir>/Practice_Management_OS-<text version>.zip with MEMBERS only, in that order, each with one
fixed timestamp, so the same inputs give the same zip. Nothing else: not the text update workbook, not the source.
verify.py builds the zip into its scratch folder, checks its make-up and sweeps every member.
"""
import sys
import zipfile
from pathlib import Path

import content as K

STAMP = (2026, 12, 1, 0, 0, 0)   # every member's date and time: a fixed one, so a rebuild gives the same zip
# name in the zip: name in out_dir (None: written here)
MEMBERS = {
    "Start here.txt": None,
    "Practice_Management_OS.xlsx": "Practice_Management_OS.xlsx",
    "Practice_Management_OS_Sample.xlsx": "Practice_Management_OS_Sample.xlsx",
    "Guide (interactive).html": "practice-management-os-guide.html",
    "Guide.pdf": "practice-management-os-guide.pdf",
    "LICENSE.txt": "LICENSE.txt",
}


def zip_name():
    return f"Practice_Management_OS-{K.TEXT_VERSION}.zip"


def start_here():
    """The one-page note at the top of the zip."""
    lines = [
        f"Practice Management OS {K.TEXT_VERSION}",
        "",
        "An Excel workbook for one fiscal year of practice: files, tasks, key dates, time against target, and the",
        "record you need for your annual review. Microsoft 365 Copilot in Excel does the typing; nothing is written",
        "until you reply apply. No macros, no add-ins, nothing to install.",
        "",
        "Before you start",
        "",
        "- Check your firm's policies first: its AI policy and its rules on outside activities. Put client data only in",
        "  tools your firm approves. The workbook uses Excel and Microsoft 365 Copilot; the year-end import",
        "  has Copilot run a short Python script. Check your firm allows each.",
        "- The Copilot route needs a Microsoft 365 Copilot licence, with Copilot in Excel.",
        "- This workbook is not a docket or diary. Your firm's docket or diary is the record of court dates and",
        "  deadlines; never rely on this workbook alone for a limitation date, a court date or a closing.",
        "- Copilot can make mistakes. Read every proposal before you reply apply.",
        "- Never share a filled copy: it keeps client data. Share only the blank workbook.",
        "",
        "What is in this folder",
        "",
        "  Practice_Management_OS.xlsx         The blank workbook. Keep this file untouched; copy it and use the copy.",
        "  Practice_Management_OS_Sample.xlsx  The same workbook filled with SAMPLE data, to explore and to test Copilot.",
        "  Guide (interactive).html            The guide: every page, every step, and practice drills. Opens in a browser.",
        "  Guide.pdf                           The same guide, to print or read offline.",
        "  LICENSE.txt                         The MIT License: free to use, change and share.",
        "",
        "First three steps",
        "",
        "1. Open the sample workbook in Excel.",
        "2. Open Copilot on the Excel ribbon (not the separate Copilot app). Copy the start line on the Today page",
        "   into Copilot, then run the gate tests in the guide. They show whether Copilot can work in your setup.",
        "3. Make a copy of the blank workbook for this fiscal year. Paste the start line, type setup 1, then setup 2.",
        "   After that, each day: paste the start line, then type morning.",
        "",
        f"Created by {K.AUTHOR} ({K.AUTHOR_URL}). {K.LICENCE_LINE}",
    ]
    return "\r\n".join(lines) + "\r\n"


def package(out_dir, dist_dir):
    """Write the release zip from out_dir into dist_dir; check it holds MEMBERS only, in order. Returns its path."""
    out, dist = Path(out_dir), Path(dist_dir)
    missing = [src for src in MEMBERS.values() if src and not (out / src).exists()]
    if missing:
        raise SystemExit(f"{out}: not built yet: {', '.join(missing)}")
    dist.mkdir(parents=True, exist_ok=True)
    path = dist / zip_name()
    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for name, src in MEMBERS.items():
            info = zipfile.ZipInfo(name, STAMP)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o644 << 16
            data = start_here().encode("utf-8") if src is None else (out / src).read_bytes()
            z.writestr(info, data)
    with zipfile.ZipFile(tmp) as z:
        if z.namelist() != list(MEMBERS) or z.testzip() is not None:
            raise SystemExit(f"{tmp}: the zip does not hold exactly {list(MEMBERS)}")
    tmp.replace(path)
    return path


if __name__ == "__main__":
    p = package(sys.argv[1], sys.argv[2])
    print(p, f"{p.stat().st_size / 1e6:.2f} MB")
    with zipfile.ZipFile(p) as z:
        for i in z.infolist():
            print(f"  {i.file_size:>12,}  {i.compress_size:>12,}  {i.filename}")
