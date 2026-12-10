"""Gather the recalculated workbooks shots35.py renders, in one folder.

Usage: python prep_shots.py <out_dir> <verify_scratch_dir> <dest_dir>

  out_dir             the build (build.py) that verify.py checked
  verify_scratch_dir  the scratch folder of a verify.py run on that build; its recalculated cases are copied
  dest_dir            the folder to write; pass it to shots35.py as <recalculated_dir>

Copied from the verify run: calc_sample, calc_clean, r1_pasted, r3_done, r6_formula_paste and
m3c_version_move_landed. Made here: calc_sample_vm.xlsx (the built sample with Settings > RolloverKind set to
Version move, recalculated with LibreOffice through PMOS_RECALC, as verify.py does) and text_update.xlsx (the
built text update workbook, which LibreOffice recalculates when shots35.py opens it).
Reads out_dir and verify_scratch_dir only; writes dest_dir only.
"""
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import verify as V  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

FROM_VERIFY = ("calc_sample.xlsx", "calc_clean.xlsx", "r1_pasted.xlsx", "r3_done.xlsx", "r6_formula_paste.xlsx",
               "m3c_version_move_landed.xlsx")


def main():
    if len(sys.argv) != 4:
        raise SystemExit(__doc__)
    out, vs, dest = (Path(a) for a in sys.argv[1:4])
    missing = [n for n in FROM_VERIFY if not (vs / n).exists()]
    if missing:
        raise SystemExit(f"{vs}: not a verify.py scratch folder of this build (missing {', '.join(missing)})")
    dest.mkdir(parents=True, exist_ok=True)
    for n in FROM_VERIFY:
        shutil.copy(vs / n, dest / n)
    shutil.copy(out / V.B.UPDATE_FILE, dest / "text_update.xlsx")
    wb = load_workbook(out / "Practice_Management_OS_Sample.xlsx")
    V.set_cfg(wb, RolloverKind=V.KIND_MOVE)
    wb.save(dest / "calc_sample_vm.xlsx")
    ok = V.recalc_all([dest / "calc_sample_vm.xlsx"])[0]
    V.POOL.shutdown()
    if not ok or V.fails:
        raise SystemExit("calc_sample_vm.xlsx did not recalculate cleanly: " + " | ".join(V.fails))
    print(dest, sorted(p.name for p in dest.iterdir()))


if __name__ == "__main__":
    main()
