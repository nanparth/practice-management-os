"""Recalculate an Excel workbook with LibreOffice and report its formula errors as JSON.

Usage: python recalc.py <workbook.xlsx> [timeout_seconds] --output <new.xlsx> [--soffice-bin <path>] [--scratch-root <folder>]

The input is only read. A private copy, with every formula's stored result removed, is opened by LibreOffice in
headless mode with a profile of its own (so a running LibreOffice and your settings are never touched; the profile
tells it to recalculate every file it loads) and saved as a new workbook at --output, which must not exist yet.
Prints one JSON object:
  {"status": "success" | "errors_found", "total_errors": n, "total_formulas": n,
   "error_summary": {"#VALUE!": {"count": n, "locations": ["Sheet!A1", ...]}, ...}, "output": path}
or {"error": "..."} when the workbook could not be recalculated (then nothing is written). A formula left with no
result counts as an error. verify.py uses this script unless PMOS_RECALC names another with the same interface.

--soffice-bin   the LibreOffice program (default: PMOS_SOFFICE, else soffice on the PATH, else the usual Windows place)
--scratch-root  an existing folder for the private copy and profile (default: the system's temporary folder)
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from openpyxl import load_workbook

WINDOWS_SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.com"
# the private profile: recalculate on load, always, for files from Excel 2007 on and for ODF files
PROFILE = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
"""
STORED = re.compile(rb"(</f>|<f\b[^>]*/>)<v>[^<]*</v>")   # a formula's stored result, right after the formula


def soffice(given):
    found = given or os.environ.get("PMOS_SOFFICE") or shutil.which("soffice") or WINDOWS_SOFFICE
    if not Path(found).is_file():
        raise ValueError(f"LibreOffice not found ({found}); name it with --soffice-bin")
    return found


def without_results(src, dst):
    """Copy the workbook, dropping every formula's stored result and asking for a full calculation on load."""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename.startswith("xl/worksheets/") and info.filename.endswith(".xml"):
                data = STORED.sub(rb"\1", data)
            elif info.filename == "xl/workbook.xml":
                if b"<calcPr" in data:
                    data = re.sub(rb"<calcPr\b", b'<calcPr fullCalcOnLoad="1"', re.sub(rb'\sfullCalcOnLoad="[^"]*"', b"", data), count=1)
                else:
                    data = data.replace(b"</workbook>", b'<calcPr fullCalcOnLoad="1"/></workbook>')
            zout.writestr(info, data)


def run(cmd, timeout):
    """Run LibreOffice; on timeout end that process and the processes it started, nothing else."""
    proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    try:
        out, err = proc.communicate(timeout=timeout)
    except subprocess.TimeoutExpired:
        if os.name == "nt":
            subprocess.run(["taskkill", "/T", "/F", "/PID", str(proc.pid)], capture_output=True)
        else:
            proc.kill()
        proc.communicate()
        raise ValueError(f"LibreOffice did not finish within {timeout} seconds")
    if proc.returncode != 0:
        raise ValueError(f"LibreOffice exited with {proc.returncode}: {(out + err).decode('utf-8', 'replace')[-300:]}")


def report(original, done):
    """Count error results and formulas left without a result. Cells are named, never their contents."""
    wb = load_workbook(original, read_only=True)
    formulas = {(ws.title, c.coordinate) for ws in wb.worksheets for row in ws.iter_rows() for c in row
                if c.data_type == "f"}
    wb.close()
    wb = load_workbook(done, data_only=True)
    errors = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.data_type == "e":
                    errors.setdefault(str(c.value), []).append(f"{ws.title}!{c.coordinate}")
                elif (ws.title, c.coordinate) in formulas and c.value is None and c.data_type not in ("s", "str"):
                    errors.setdefault("no result", []).append(f"{ws.title}!{c.coordinate}")
    wb.close()
    total = sum(len(v) for v in errors.values())
    return {"status": "errors_found" if total else "success", "total_errors": total, "total_formulas": len(formulas),
            "error_summary": {k: {"count": len(v), "locations": v[:20]} for k, v in errors.items()}}


def recalc(src, timeout, output, soffice_bin=None, scratch_root=None):
    src, output = Path(src).resolve(), Path(output).resolve()
    if src.suffix.lower() != ".xlsx":
        raise ValueError("the workbook must be an .xlsx file")
    if output.exists() or output == src:
        raise ValueError("--output must name a new file")
    if scratch_root and not Path(scratch_root).is_dir():
        raise ValueError("--scratch-root must be an existing folder")
    exe = soffice(soffice_bin)
    work = Path(tempfile.mkdtemp(prefix="pmos-recalc-", dir=scratch_root))
    try:
        user = work / "profile" / "user"
        user.mkdir(parents=True)
        (user / "registrymodifications.xcu").write_text(PROFILE, encoding="utf-8")
        copy = work / "in" / src.name
        copy.parent.mkdir()
        without_results(src, copy)
        done_dir = work / "done"
        done_dir.mkdir()
        run([exe, f"-env:UserInstallation={(work / 'profile').as_uri()}", "--headless", "--norestore", "--nologo",
             "--convert-to", "xlsx:Calc Office Open XML", "--outdir", str(done_dir), str(copy)], timeout)
        done = done_dir / src.name
        if not done.exists():
            raise ValueError("LibreOffice wrote no workbook")
        result = report(src, done)
        shutil.move(str(done), str(output))
        result["output"] = str(output)
        return result
    finally:
        shutil.rmtree(work, ignore_errors=True)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Recalculate a workbook with LibreOffice; report formula errors as JSON.")
    ap.add_argument("excel_file")
    ap.add_argument("timeout_seconds", nargs="?", type=int, default=300)
    ap.add_argument("--output", required=True)
    ap.add_argument("--soffice-bin")
    ap.add_argument("--scratch-root")
    a = ap.parse_args(argv)
    try:
        result = recalc(a.excel_file, a.timeout_seconds, a.output, a.soffice_bin, a.scratch_root)
    except (OSError, ValueError, zipfile.BadZipFile) as e:
        result = {"error": str(e)}
    print(json.dumps(result, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
