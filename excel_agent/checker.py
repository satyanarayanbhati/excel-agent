"""Checks a finished workbook before it goes to the outbox.

Static checks catch formulas that break in Excel (unbalanced brackets, bare
post-2007 functions, spill functions, missing or unquoted sheet names, error
values). If LibreOffice is available, a temporary copy is also recalculated and
every formula that evaluates to an error is listed. The workbook is not changed.
"""
from __future__ import annotations

import re
import shutil
from pathlib import Path

from openpyxl import load_workbook

ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")
NEEDS_PREFIX = ("TEXTJOIN", "CONCAT", "IFS", "SWITCH", "MAXIFS", "MINIFS")
FORBIDDEN = ("XLOOKUP", "XMATCH", "SORT", "SORTBY", "FILTER", "UNIQUE", "SEQUENCE", "LET", "LAMBDA")


def find_soffice(custom: str = "") -> str | None:
    if custom and Path(custom).exists():
        return custom
    for name in ("soffice", "libreoffice"):
        hit = shutil.which(name)
        if hit:
            return hit
    for p in (
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ):
        if Path(p).exists():
            return p
    return None


def static_checks(path: Path):
    wb = load_workbook(path)
    titles = {ws.title for ws in wb.worksheets}
    problems, n = [], 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                where = f"{ws.title}!{c.coordinate}"
                if isinstance(v, str) and v in ERRORS:
                    problems.append(f"{where}: error value {v}")
                if not (isinstance(v, str) and v.startswith("=")):
                    continue
                n += 1
                body = re.sub(r'"[^"]*"', '""', v)
                if body.count("(") != body.count(")"):
                    problems.append(f"{where}: unbalanced brackets in {v}")
                for fn in NEEDS_PREFIX:
                    if re.search(rf"(?<![\w.]){fn}\(", body):
                        problems.append(f"{where}: {fn} must be written _xlfn.{fn}")
                for fn in FORBIDDEN:
                    if re.search(rf"(?<![\w.]){fn}\(", body):
                        problems.append(f"{where}: avoid {fn} (use INDEX/MATCH or do it in Python)")
                for q, bare in re.findall(r"'([^']+)'!|(?<![\w'])([A-Za-z_][\w.]*)!", body):
                    sheet = q or bare
                    if sheet not in titles and not sheet.startswith("["):
                        problems.append(f"{where}: refers to missing sheet {sheet!r}")
                for t in titles:
                    if " " in t and f"{t}!" in body and f"'{t}'!" not in body:
                        problems.append(f"{where}: sheet name {t!r} must be quoted")
    return n, problems


def computed_errors(computed_path: Path) -> list[str]:
    computed = load_workbook(computed_path, data_only=True)
    errors = []
    for ws in computed.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value in ERRORS:
                    errors.append(f"{ws.title}!{c.coordinate}: {c.value}")
    return errors


def check(path, recalc_pref: str = "auto", soffice_custom: str = "") -> dict:
    """Static formula checks, then (if Excel or LibreOffice is available) a real
    recalculation of a copy, listing every cell that computes to an error."""
    from . import recalc

    path = Path(path)
    try:
        n, problems = static_checks(path)
    except Exception as e:  # noqa: BLE001
        return {"file": path.name, "ok": False, "formulas": 0, "problems": [f"cannot open workbook: {e}"], "recalc": {}}
    rc = {"recalculated": False, "engine": None, "notes": [], "formula_errors": []}
    if n and recalc_pref != "off":
        r = recalc.recalculated_copy(path, recalc_pref, soffice_custom)
        try:
            rc["notes"] = r["notes"]
            if r["path"]:
                errs = computed_errors(r["path"])
                rc.update(recalculated=True, engine=r["engine"], formula_errors=errs[:100], total_errors=len(errs))
        finally:
            recalc.cleanup(r)
    ok = not problems and not rc["formula_errors"]
    return {"file": path.name, "formulas": n, "ok": ok, "problems": problems[:100], "recalc": rc}
