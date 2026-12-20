"""Quick actions: common spreadsheet jobs done instantly on this computer, with no AI.

Each action reads the job's files, writes its result workbook(s) and a REPORT.md, and
returns a one-line summary. They run in seconds and use no API credit. A job asks for
one with a first line `#action: <name>` in its request, followed by optional JSON
parameters, e.g.

    #action: split
    {"column": "Region"}
"""
from __future__ import annotations

import datetime as dt
import json
import re
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .profiler import guess_header
from .prompts import currency_format, date_format

READABLE = {".xlsx", ".xlsm", ".xls", ".csv", ".tsv", ".ods"}


class ActionError(Exception):
    """A problem the user can fix (wrong column, too few files...)."""


# ---------------------------------------------------------------- catalogue (drives the UI)

CATALOGUE = [
    {"id": "merge", "short": "Stack files or sheets into one", "label": "Merge files", "min_files": 1,
     "help": "Stack files (or all sheets of one file) into one Data sheet with a Source file column.",
     "params": [{"id": "all_sheets", "label": "Use every sheet, not just the first", "type": "bool", "default": False},
                {"id": "skip_existing", "label": "Only add rows that are missing (keeps the first file whole)", "type": "bool", "default": False},
                {"id": "match_on", "label": "Rows match on (none ticked = all shared columns)", "type": "columns", "default": [], "show_if": "skip_existing"},
                {"id": "columns", "label": "Columns to keep", "type": "choice", "default": "all",
                 "choices": [["all", "All columns from every file"], ["common", "Only columns every file has"]]}]},
    {"id": "clean", "short": "Tidy spaces, numbers, dates", "label": "Clean data", "min_files": 1,
     "help": "Trim spaces, fix the same name in different case, turn numbers and dates stored as text into real ones, remove blank rows and exact duplicates. Every change is listed.",
     "params": [{"id": "remove_duplicates", "label": "Remove exact duplicate rows", "type": "bool", "default": True},
                {"id": "fix_case", "label": "Make the same name use one spelling (delhi / DELHI → Delhi)", "type": "bool", "default": True}]},
    {"id": "dedupe", "short": "Keep the first of repeated rows", "label": "Remove duplicates", "min_files": 1, "max_files": 1,
     "help": "Remove repeated rows, keeping the first. Choose columns to decide what counts as a repeat, or leave empty for whole rows.",
     "params": [{"id": "key_columns", "label": "Repeat means the same", "type": "columns", "default": []}]},
    {"id": "split", "short": "One sheet or file per value", "label": "Split by column", "min_files": 1, "max_files": 1,
     "help": "One sheet (or one file) for each value of a column, e.g. one per region.",
     "params": [{"id": "column", "label": "Split by", "type": "column", "required": True},
                {"id": "separate_files", "label": "Separate files instead of sheets", "type": "bool", "default": False}]},
    {"id": "totals", "short": "Sum, count, average per group", "label": "Totals by group", "min_files": 1, "max_files": 1,
     "help": "Sum, count and average of a number column for each value of a category column (and each month, if you pick a date), with live formulas.",
     "params": [{"id": "group_by", "label": "Group by", "type": "column", "required": True},
                {"id": "value", "label": "Number column to total", "type": "column", "required": True},
                {"id": "date", "label": "Also by month, using", "type": "column", "default": ""}]},
    {"id": "compare", "short": "Added, missing, changed rows", "label": "Compare two files", "min_files": 2, "max_files": 2,
     "help": "Rows only in the first file, only in the second, and rows whose values changed, matched by a key column.",
     "params": [{"id": "key_columns", "label": "Match rows by", "type": "columns", "required": True}]},
    {"id": "convert", "short": "CSV, XLS, ODS ↔ Excel", "label": "Convert format", "min_files": 1,
     "help": "Turn CSV, XLS or ODS files into Excel workbooks, or each sheet into a CSV file.",
     "params": [{"id": "to", "label": "Convert to", "type": "choice", "default": "xlsx",
                 "choices": [["xlsx", "Excel workbook (.xlsx)"], ["csv", "CSV, one file per sheet"]]}]},
]
BY_ID = {a["id"]: a for a in CATALOGUE}


def parse_request(request: str) -> tuple[str, dict] | None:
    """`#action: name` + optional JSON on the following lines -> (name, params)."""
    m = re.match(r"\s*#\s*action\s*:\s*([a-z_]+)\s*(.*)$", request or "", re.I | re.S)
    if not m:
        return None
    name, rest = m.group(1).lower(), m.group(2).strip()
    params = {}
    if rest:
        try:
            params = json.loads(rest)
        except ValueError:
            raise ActionError("The settings after the #action line must be JSON, e.g. {\"column\": \"Region\"}.") from None
        if not isinstance(params, dict):
            raise ActionError("The settings after the #action line must be a JSON object.")
    if name not in BY_ID:
        raise ActionError(f"Unknown quick action “{name}”. Available: {', '.join(BY_ID)}.")
    return name, params


# ---------------------------------------------------------------- reading

def read_sheets(path: Path) -> dict[str, pd.DataFrame]:
    """All sheets as DataFrames with the real header row found (titles above it skipped)."""
    path = Path(path)
    suf = path.suffix.lower()
    if suf == ".csv":
        raw = {"Sheet1": pd.read_csv(path, header=None, dtype=object, keep_default_na=False, sep=None, engine="python")}
    elif suf == ".tsv":
        raw = {"Sheet1": pd.read_csv(path, sep="\t", header=None, dtype=object, keep_default_na=False)}
    else:
        raw = pd.read_excel(path, sheet_name=None, header=None, dtype=object)
    out = {}
    for name, df in raw.items():
        df = df.replace({"": None})
        df = df.dropna(how="all").dropna(axis=1, how="all")
        if df.empty:
            out[str(name)] = pd.DataFrame()
            continue
        h = guess_header(df.fillna("").astype(str))
        header = [str(v).strip() if v is not None and str(v).strip() and str(v) != "nan" else f"Column {i + 1}"
                  for i, v in enumerate(df.iloc[h])]
        seen = {}
        for i, c in enumerate(header):  # unique names
            if c in seen:
                seen[c] += 1
                header[i] = f"{c} ({seen[c]})"
            else:
                seen[c] = 1
        body = df.iloc[h + 1:].copy()
        body.columns = header
        out[str(name)] = body.reset_index(drop=True)
    return out


def first_sheet(path: Path) -> pd.DataFrame:
    sheets = read_sheets(path)
    for df in sheets.values():
        if not df.empty:
            return df
    raise ActionError(f"{Path(path).name} has no data.")


def columns_of(paths: list[Path]) -> dict:
    """Column names per file (first sheet) and all names, for the UI's pickers."""
    per, all_cols = {}, []
    for p in paths:
        try:
            cols = list(first_sheet(p).columns)
        except Exception as e:  # noqa: BLE001
            per[Path(p).name] = {"error": str(e)}
            continue
        per[Path(p).name] = {"columns": cols}
        for c in cols:
            if re.sub(r"\s+", " ", str(c)).strip().lower() not in {re.sub(r"\s+", " ", str(x)).strip().lower() for x in all_cols}:
                all_cols.append(c)
    return {"files": per, "columns": all_cols}


def _find_col(df: pd.DataFrame, name: str) -> str:
    if name in df.columns:
        return name
    norm = {re.sub(r"\s+", " ", str(c)).strip().lower(): c for c in df.columns}
    key = re.sub(r"\s+", " ", str(name)).strip().lower()
    if key in norm:
        return norm[key]
    raise ActionError(f"No column “{name}”. Columns are: {', '.join(map(str, df.columns))}.")


# ---------------------------------------------------------------- writing

class Writer:
    """Writes DataFrames with the user's style: font, bold header, frozen panes, filters,
    date and number formats, sensible widths."""

    def __init__(self, prefs: dict):
        self.prefs = prefs
        self.font = Font(name=prefs.get("font_name", "Arial"), size=prefs.get("font_size", 10))
        self.bold = Font(name=prefs.get("font_name", "Arial"), size=prefs.get("font_size", 10), bold=True)
        self.fill = PatternFill("solid", fgColor="DDEBF7")
        self.datefmt = date_format(prefs)

    def sheet(self, wb: Workbook, title: str, df: pd.DataFrame, money_cols=()):
        ws = wb.create_sheet(safe_sheet_name(title, wb.sheetnames))
        cols = list(df.columns)
        for j, c in enumerate(cols, 1):
            cell = ws.cell(1, j, str(c))
            cell.font, cell.fill = self.bold, self.fill
        for i, row in enumerate(df.itertuples(index=False), 2):
            for j, v in enumerate(row, 1):
                v = to_cell(v)
                cell = ws.cell(i, j, v)
                cell.font = self.font
                if isinstance(v, (dt.datetime, dt.date)):
                    cell.number_format = self.datefmt
                elif cols[j - 1] in money_cols and isinstance(v, (int, float)):
                    cell.number_format = currency_format(self.prefs)
        widths(ws, df)
        ws.freeze_panes = "A2"
        if len(df) and cols:
            ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(df) + 1}"
        return ws

    def save(self, wb: Workbook, path: Path):
        if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1 and wb["Sheet"].max_row == 1 and wb["Sheet"]["A1"].value is None:
            del wb["Sheet"]
        wb.save(path)


def to_cell(v):
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    if hasattr(v, "item") and not isinstance(v, (str, bytes)):  # numpy scalars
        try:
            return v.item()
        except (ValueError, AttributeError):
            pass
    return v


def safe_sheet_name(name, taken=()) -> str:
    base = re.sub(r"[\[\]:*?/\\]", "_", str(name)).strip().strip("'")[:31] or "Sheet"
    n, i = base, 2
    while n in taken:
        suffix = f" ({i})"
        n = base[:31 - len(suffix)] + suffix
        i += 1
    return n


def widths(ws, df: pd.DataFrame):
    for j, c in enumerate(df.columns, 1):
        sample = [len(str(c))] + [len(str(to_cell(v) or "")) for v in df[c].head(200)]
        ws.column_dimensions[get_column_letter(j)].width = max(8, min(50, max(sample) + 2))


def new_book() -> Workbook:
    return Workbook()


# ---------------------------------------------------------------- cleaning helpers

NUM_RE = re.compile(r"^\(?-?[₹$€£]?\s*-?[\d,]*\.?\d+\s*\)?%?$")


def _to_number(s: str):
    t = s.strip()
    neg = t.startswith("(") and t.endswith(")")
    t = re.sub(r"[₹$€£,\s()]", "", t)
    pct = t.endswith("%")
    t = t.rstrip("%")
    try:
        v = float(t)
    except ValueError:
        return None
    v = -v if neg else v
    v = v / 100 if pct else v
    return int(v) if v.is_integer() and not pct else v


def _to_date(s: str, dayfirst: bool):
    t = s.strip()
    if re.match(r"^\d{4}-\d{1,2}-\d{1,2}", t):
        d = pd.to_datetime(t, errors="coerce", format="mixed")
    else:
        d = pd.to_datetime(t, errors="coerce", dayfirst=dayfirst, format="mixed")
    return None if pd.isna(d) else d.to_pydatetime()


def clean_frame(df: pd.DataFrame, sheet: str, prefs: dict, remove_duplicates=True, fix_case=True):
    """Returns (cleaned df, list of change dicts)."""
    changes = []
    dayfirst = prefs.get("ambiguous_dates", "day-first") == "day-first"
    df = df.copy()
    for c in df.columns:
        col = df[c]
        texts = col.map(lambda v: isinstance(v, str))
        # 1) spaces
        for i in col.index[texts]:
            v = col[i]
            nv = re.sub(r"\s+", " ", v).strip()
            if nv != v:
                changes.append({"Sheet": sheet, "Row": i + 2, "Column": c, "Before": v, "After": nv, "Why": "Extra spaces removed"})
                df.at[i, c] = nv
        col = df[c]
        nonblank = [v for v in col if v is not None and not (isinstance(v, float) and pd.isna(v)) and str(v).strip() != ""]
        strs = [v for v in nonblank if isinstance(v, str)]
        if not nonblank:
            continue
        # 2) numbers stored as text (only when the column is mostly numbers)
        if strs and all(isinstance(v, (int, float)) or (isinstance(v, str) and NUM_RE.match(v.strip()) and _to_number(v) is not None) for v in nonblank):
            for i in col.index:
                v = col[i]
                if isinstance(v, str) and v.strip():
                    nv = _to_number(v)
                    changes.append({"Sheet": sheet, "Row": i + 2, "Column": c, "Before": v, "After": nv, "Why": "Number stored as text converted"})
                    df.at[i, c] = nv
            continue
        # 3) dates stored as text (when the column name or 90% of values say date)
        if strs and len(strs) >= 0.9 * len(nonblank) and not any(re.search(r"[a-z]{4,}", s, re.I) and not re.search(r"\d", s) for s in strs):
            parsed = {i: _to_date(col[i], dayfirst) for i in col.index if isinstance(col[i], str) and col[i].strip()}
            ok = [v for v in parsed.values() if v is not None]
            looks_date = re.search(r"date|day|dob|joined|due|time", str(c), re.I) or all(re.search(r"\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}", s) for s in strs)
            if looks_date and len(ok) >= 0.9 * len(parsed):
                for i, v in parsed.items():
                    if v is not None:
                        changes.append({"Sheet": sheet, "Row": i + 2, "Column": c, "Before": col[i], "After": v.strftime("%d-%m-%Y"),
                                        "Why": "Text date converted" + (" (read day first)" if dayfirst and not re.match(r"^\d{4}-", col[i].strip()) else "")})
                        df.at[i, c] = v
                continue
        # 4) same name in different case
        if fix_case and strs:
            groups = {}
            for v in strs:
                groups.setdefault(v.lower(), []).append(v)
            if len(groups) <= max(50, len(strs) // 5):
                for variants in groups.values():
                    if len(set(variants)) > 1:
                        best = max(set(variants), key=lambda x: (variants.count(x), x[:1].isupper()))
                        for i in col.index:
                            v = df.at[i, c]
                            if isinstance(v, str) and v.lower() == best.lower() and v != best:
                                changes.append({"Sheet": sheet, "Row": i + 2, "Column": c, "Before": v, "After": best, "Why": "Same name, different case"})
                                df.at[i, c] = best
    # 5) blank rows and exact duplicates
    blank = df.apply(lambda r: all(v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() == "" for v in r), axis=1)
    for i in df.index[blank]:
        changes.append({"Sheet": sheet, "Row": i + 2, "Column": "(row)", "Before": "(blank)", "After": "(removed)", "Why": "Blank row removed"})
    df = df[~blank]
    if remove_duplicates:
        dup = df.astype(str).duplicated(keep="first")
        for i in df.index[dup]:
            changes.append({"Sheet": sheet, "Row": i + 2, "Column": "(row)", "Before": "duplicate", "After": "(removed)", "Why": "Exact duplicate row removed"})
        df = df[~dup]
    return df.reset_index(drop=True), changes


def normalize_col(df: pd.DataFrame, col: str) -> tuple[pd.DataFrame, int]:
    """Trims spaces and gives each name one spelling (delhi / Delhi / DELHI -> the most
    common one) in one column, so groups and Excel formulas agree. Returns (df, changes)."""
    df = df.copy()
    vals = df[col].map(lambda v: re.sub(r"\s+", " ", v).strip() if isinstance(v, str) else v)
    spell = {}
    counts = vals[vals.map(lambda v: isinstance(v, str))].value_counts()
    for v, n in counts.items():
        k = v.lower()
        if k not in spell or (n, v[:1].isupper()) > (counts[spell[k]], spell[k][:1].isupper()):
            spell[k] = v
    new = vals.map(lambda v: spell.get(v.lower(), v) if isinstance(v, str) else v)
    changed = int(sum(1 for a, b in zip(df[col], new) if a != b and not (pd.isna(a) if not isinstance(a, str) else False)))
    df[col] = new
    return df, changed


# ---------------------------------------------------------------- the actions

def _stem(paths):
    return Path(paths[0]).stem if len(paths) == 1 else "combined"


def _match_value(v):
    """Comparable form of a cell: trims and ignores case for text, treats 1000 and "1,000"
    as the same number, and compares dates by day."""
    v = to_cell(v)
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return "d:" + v.strftime("%Y-%m-%d")
    if isinstance(v, bool):
        return "b:" + str(v)
    if isinstance(v, (int, float)):
        return "n:" + repr(round(float(v), 9))
    t = re.sub(r"\s+", " ", str(v)).strip()
    if NUM_RE.match(t):
        n = _to_number(t)
        if n is not None:
            return "n:" + repr(round(float(n), 9))
    if re.match(r"^\d{4}-\d{1,2}-\d{1,2}([ T]\d|$)", t):
        d = pd.to_datetime(t, errors="coerce")
        if not pd.isna(d):
            return "d:" + d.strftime("%Y-%m-%d")
    return "s:" + t.lower()


def _row_keys(df: pd.DataFrame, cols: list) -> list:
    return ["\x1f".join(_match_value(v) for v in row) for row in df[cols].itertuples(index=False)]


def merge(paths, params, out: Path, prefs, job):
    w, frames, report_rows = Writer(prefs), [], []
    norm = lambda c: re.sub(r"\s+", " ", str(c)).strip().lower()  # noqa: E731
    for p in paths:
        sheets = read_sheets(p)
        items = list(sheets.items()) if params.get("all_sheets") else [next(((k, v) for k, v in sheets.items() if not v.empty), next(iter(sheets.items())))]
        for sheet, df in items:
            if df.empty:
                continue
            df = df.copy()
            df.insert(0, "Source file", Path(p).name)
            if params.get("all_sheets"):
                df.insert(1, "Source sheet", sheet)
            frames.append(df)
            report_rows.append((Path(p).name, sheet, len(df), [c for c in df.columns if c not in ("Source file", "Source sheet")]))
    if not frames:
        raise ActionError("None of the files had data to merge.")
    # line columns up by name, ignoring case and spaces
    canon = {}
    for f in frames:
        for c in f.columns:
            canon.setdefault(norm(c), c)
    frames = [f.rename(columns={c: canon[norm(c)] for c in f.columns}) for f in frames]
    sets = [set(f.columns) for f in frames]
    common = set.intersection(*sets)
    skipped_frames, skip_lines, match_desc = [], [], ""
    if params.get("skip_existing") and len(frames) > 1:
        src = {"Source file", "Source sheet"}
        wanted = [canon.get(norm(c), c) for c in (params.get("match_on") or [])]
        missing = [c for c in wanted if not all(c in f.columns for f in frames)]
        if missing:
            raise ActionError(f"Can't match on {', '.join(missing)}: not every file has that column.")
        kept = [frames[0]]
        base_cols = [c for c in frames[0].columns if c not in src]
        for f in frames[1:]:
            cols = wanted or [c for c in base_cols if c in f.columns]
            if not cols:
                raise ActionError("These files share no columns to compare; pick “Rows match when…” columns or merge without skipping.")
            existing = set()
            for k in kept:
                if all(c in k.columns for c in cols):
                    existing.update(_row_keys(k, cols))
            keys = _row_keys(f, cols)
            new_mask = []
            for key in keys:  # also skips a row repeated inside this file
                is_new = key not in existing
                new_mask.append(is_new)
                existing.add(key)
            new_mask = pd.Series(new_mask, index=f.index)
            kept.append(f[new_mask])
            skipped_frames.append(f[~new_mask])
            label = f["Source file"].iloc[0] + (f" / {f['Source sheet'].iloc[0]}" if "Source sheet" in f.columns else "")
            skip_lines.append(f"- {label}: {int(new_mask.sum()):,} new row(s) added, {int((~new_mask).sum()):,} already there (skipped)")
        frames = kept
        match_desc = ("rows match when " + ", ".join(wanted) + " are the same") if wanted else "rows match when every shared column is the same"
    data = pd.concat(frames, ignore_index=True, sort=False)
    order = [c for c in canon.values() if c in data.columns]
    if params.get("columns") == "common":
        order = [c for c in order if c in common]
    data = data[order]
    wb = new_book()
    w.sheet(wb, "Data", data)
    if params.get("skip_existing") and skipped_frames:
        sk = pd.concat(skipped_frames, ignore_index=True, sort=False) if any(len(x) for x in skipped_frames) else pd.DataFrame()
        sk = sk[[c for c in order if c in sk.columns]] if len(sk) else pd.DataFrame({"Skipped rows": ["None: every row was new"]})
        w.sheet(wb, "Skipped (already there)", sk)
    out_file = out / f"{_stem(paths)} - merged.xlsx"
    w.save(wb, out_file)
    odd = sorted({c for s in sets for c in s} - common)
    lines = [f"- {f} / {s}: {n:,} rows" for f, s, n, _ in report_rows]
    rep = [f"**Inputs:** {len(paths)} file(s), {len(report_rows)} sheet(s), {sum(r[2] for r in report_rows):,} rows",
           f"**Output:** `{out_file.name}`: one `Data` sheet with {len(data):,} rows and a `Source file` column",
           "", "## What I did", *lines]
    if params.get("skip_existing") and len(report_rows) > 1:
        first = report_rows[0][0] + (f" / {report_rows[0][1]}" if params.get("all_sheets") else "")
        rep += ["", "## Only rows that were missing were added",
                f"- {first} was kept in full ({report_rows[0][2]:,} rows); {match_desc} (text ignores case and extra spaces, 1000 = 1,000).",
                *skip_lines,
                "- The skipped rows are listed on the `Skipped (already there)` sheet so you can check them."]
    rep += (["", "## Columns that did not line up",
             "These are not in every file; " + ("they were left out." if params.get("columns") == "common" else "rows from files without them are blank there."),
             *[f"- {c}" for c in odd]] if odd else ["", "All files had the same columns."])
    if params.get("skip_existing") and len(report_rows) > 1:
        added = len(data) - report_rows[0][2]
        first = report_rows[0][0] + (f" / {report_rows[0][1]}" if params.get("all_sheets") else "")
        summary = f"Added {added:,} missing row(s) to {first}; {sum(len(x) for x in skipped_frames):,} already there"
    else:
        summary = f"Merged {len(report_rows)} sheet(s) into {len(data):,} rows"
    return {"files": [out_file], "report": rep, "summary": summary}


def clean(paths, params, out: Path, prefs, job):
    w, files, rep, total_changes = Writer(prefs), [], [], 0
    for p in paths:
        wb = new_book()
        all_changes = []
        for sheet, df in read_sheets(p).items():
            if df.empty:
                continue
            before = len(df)
            cdf, ch = clean_frame(df, sheet, prefs, params.get("remove_duplicates", True), params.get("fix_case", True))
            all_changes += ch
            w.sheet(wb, sheet, cdf)
            rep.append(f"- {Path(p).name} / {sheet}: {before:,} rows in, {len(cdf):,} out, {len(ch):,} change(s)")
        chdf = pd.DataFrame(all_changes or [{"Sheet": "", "Row": "", "Column": "", "Before": "", "After": "", "Why": "No changes were needed"}])
        w.sheet(wb, "Changes", chdf)
        f = out / f"{Path(p).stem} - cleaned.xlsx"
        w.save(wb, f)
        files.append(f)
        total_changes += len(all_changes)
        kinds = pd.Series([c["Why"].split(" (")[0] for c in all_changes]).value_counts() if all_changes else pd.Series(dtype=int)
        rep += [f"  - {k}: {v:,}" for k, v in kinds.items()]
    return {"files": files, "report": [f"**Output:** {', '.join(f'`{f.name}`' for f in files)} with a `Changes` sheet listing every change",
                                       "", "## What I did", *rep,
                                       "", "Nothing was filled in or guessed: blanks stay blank. Ambiguous dates were read "
                                       + ("day first (03/04 = 3 April)." if prefs.get("ambiguous_dates", "day-first") == "day-first" else "month first (03/04 = 4 March).")],
            "summary": f"Cleaned {len(files)} file(s): {total_changes:,} change(s)"}


def dedupe(paths, params, out: Path, prefs, job):
    df = first_sheet(paths[0])
    keys = [_find_col(df, k) for k in (params.get("key_columns") or [])]
    dup = (df[keys] if keys else df).astype(str).duplicated(keep="first")
    w, wb = Writer(prefs), new_book()
    w.sheet(wb, "Data", df[~dup].reset_index(drop=True))
    removed = df[dup].copy()
    removed.insert(0, "Original row", [i + 2 for i in removed.index])
    w.sheet(wb, "Removed", removed.reset_index(drop=True))
    f = out / f"{Path(paths[0]).stem} - deduplicated.xlsx"
    w.save(wb, f)
    rule = ("same " + ", ".join(keys)) if keys else "every column the same"
    return {"files": [f], "report": [f"**Output:** `{f.name}` (`Data` = rows kept, `Removed` = repeats)", "",
                                     "## What I did", f"- A repeat means {rule}; the first one was kept.",
                                     f"- {len(df):,} rows in, {int((~dup).sum()):,} kept, {int(dup.sum()):,} removed."],
            "summary": f"Removed {int(dup.sum()):,} duplicate row(s), kept {int((~dup).sum()):,}"}


def split(paths, params, out: Path, prefs, job):
    df = first_sheet(paths[0])
    col = _find_col(df, params.get("column") or "")
    df, fixed = normalize_col(df, col)
    groups = [(("(blank)" if (k is None or (isinstance(k, float) and pd.isna(k)) or str(k).strip() == "") else str(k)), g)
              for k, g in df.groupby(df[col].astype(object).where(df[col].notna(), None), dropna=False, sort=True)]
    if len(groups) > 200:
        raise ActionError(f"“{col}” has {len(groups)} different values; splitting is limited to 200.")
    w, files = Writer(prefs), []
    if params.get("separate_files"):
        for k, g in groups:
            wb = new_book()
            w.sheet(wb, "Data", g.reset_index(drop=True))
            f = out / f"{Path(paths[0]).stem} - {re.sub(r'[^\w .-]', '_', k)[:60]}.xlsx"
            w.save(wb, f)
            files.append(f)
    else:
        wb = new_book()
        for k, g in groups:
            w.sheet(wb, k, g.reset_index(drop=True))
        f = out / f"{Path(paths[0]).stem} - split by {re.sub(r'[^\w .-]', '_', col)}.xlsx"
        w.save(wb, f)
        files.append(f)
    lines = [f"- {k}: {len(g):,} rows" for k, g in groups]
    if fixed:
        lines.append(f"- Tidied {fixed} value(s) in {col} first (extra spaces, same name in different case).")
    return {"files": files, "report": [f"**Output:** {len(files)} file(s), one {'file' if params.get('separate_files') else 'sheet'} per {col}",
                                       "", "## What I did", *lines],
            "summary": f"Split {len(df):,} rows into {len(groups)} by {col}"}


def totals(paths, params, out: Path, prefs, job):
    df = first_sheet(paths[0])
    g = _find_col(df, params.get("group_by") or "")
    v = _find_col(df, params.get("value") or "")
    dcol = _find_col(df, params["date"]) if params.get("date") else None
    data, fixed = normalize_col(df, g)
    data[v] = pd.to_numeric(data[v].map(lambda x: _to_number(x) if isinstance(x, str) else x), errors="coerce")
    if data[v].notna().sum() == 0:
        raise ActionError(f"“{v}” has no numbers to total.")
    if dcol:
        dayfirst = prefs.get("ambiguous_dates", "day-first") == "day-first"
        data[dcol] = data[dcol].map(lambda x: _to_date(x, dayfirst) if isinstance(x, str) else x)
        data[dcol] = pd.to_datetime(data[dcol], errors="coerce")
    w, wb = Writer(prefs), new_book()
    ws_data = w.sheet(wb, "Data", data, money_cols=(v,))
    n = len(data) + 1
    letters = {c: get_column_letter(i + 1) for i, c in enumerate(data.columns)}
    G = f"Data!${letters[g]}$2:${letters[g]}${n}"
    V = f"Data!${letters[v]}$2:${letters[v]}${n}"
    ws = wb.create_sheet("Summary", 0)
    money = currency_format(prefs)
    ws.append([f"Totals of {v} by {g}"])
    ws["A1"].font = Font(name=w.font.name, size=(w.font.sz or 10) + 2, bold=True)
    ws.append([])
    ws.append([g, "Rows", f"Total {v}", f"Average {v}", "Share of total"])
    for c in ws[3]:
        c.font, c.fill = w.bold, w.fill
    keys = [k for k in data[g].dropna().astype(str).str.strip().unique() if k]
    keys.sort()
    start = 4
    for i, k in enumerate(keys):
        r = start + i
        ws.cell(r, 1, k)
        ws.cell(r, 2, f"=COUNTIFS({G},A{r})").number_format = "#,##0"
        ws.cell(r, 3, f"=SUMIFS({V},{G},A{r})").number_format = money
        ws.cell(r, 4, f"=IFERROR(AVERAGEIFS({V},{G},A{r}),0)").number_format = money
        ws.cell(r, 5, f"=IFERROR(C{r}/$C${start + len(keys)},0)").number_format = "0.0%"
    tr = start + len(keys)
    ws.cell(tr, 1, "Total").font = w.bold
    for col, f, fmt in ((2, f"=SUM(B{start}:B{tr - 1})", "#,##0"), (3, f"=SUM(C{start}:C{tr - 1})", money),
                        (4, f"=IFERROR(C{tr}/B{tr},0)", money), (5, f"=SUM(E{start}:E{tr - 1})", "0.0%")):
        c = ws.cell(tr, col, f)
        c.number_format, c.font = fmt, w.bold
    for row in ws.iter_rows(min_row=4, max_row=tr):
        for c in row:
            if c.font != w.bold:
                c.font = w.font
    rep_months = []
    if dcol:
        D = f"Data!${letters[dcol]}$2:${letters[dcol]}${n}"
        months = sorted({(d.year, d.month) for d in data[dcol].dropna()})
        r0 = tr + 3
        ws.cell(r0 - 1, 1, f"{v} by month").font = w.bold
        hdr = ["Month"] + keys + ["Total"]
        for j, h in enumerate(hdr, 1):
            c = ws.cell(r0, j, h)
            c.font, c.fill = w.bold, w.fill
        for i, (y, m) in enumerate(months):
            r = r0 + 1 + i
            c = ws.cell(r, 1, dt.datetime(y, m, 1))
            c.number_format, c.font = "mmm yyyy", w.font
            for j, k in enumerate(keys, 2):
                cell = ws.cell(r, j, f'=SUMIFS({V},{G},{get_column_letter(j)}${r0},{D},">="&$A{r},{D},"<"&EDATE($A{r},1))')
                cell.number_format, cell.font = money, w.font
            cell = ws.cell(r, len(hdr), f"=SUM(B{r}:{get_column_letter(len(hdr) - 1)}{r})")
            cell.number_format, cell.font = money, w.bold
        rep_months = [f"- Also by month ({len(months)} months) using {dcol}."]
    ws.column_dimensions["A"].width = max(14, min(40, max([len(str(k)) for k in keys] + [len(g)]) + 2))
    for col in range(2, 4 + max(1, len(keys))):
        ws.column_dimensions[get_column_letter(col)].width = 16
    ws.freeze_panes = "A4"
    f = out / f"{Path(paths[0]).stem} - totals by {re.sub(r'[^\w .-]', '_', g)}.xlsx"
    w.save(wb, f)
    sums = data.groupby(data[g].astype(str).str.strip())[v].sum().sort_values(ascending=False)
    top = [f"- {k}: {x:,.2f}" for k, x in sums.head(10).items()]
    return {"files": [f], "report": [f"**Output:** `{f.name}`: `Summary` sheet with live SUMIFS/COUNTIFS formulas over the `Data` sheet",
                                     "", "## What I did", f"- {len(keys)} groups of {g}, totalling {v} ({int(data[v].notna().sum()):,} numbers).",
                                     *([f"- Tidied {fixed} value(s) in {g} first (extra spaces, same name in different case), so the formulas match."] if fixed else []),
                                     *rep_months, "", "## Totals (largest first)", *top,
                                     f"- **All:** {sums.sum():,.2f}"],
            "summary": f"Totals of {v} by {g} for {len(keys)} groups"}


def compare(paths, params, out: Path, prefs, job):
    a, b = first_sheet(paths[0]), first_sheet(paths[1])
    keys = params.get("key_columns") or []
    if isinstance(keys, str):
        keys = [keys]
    if not keys:
        raise ActionError("Choose the column(s) that identify a row in both files, e.g. Invoice No.")
    ka = [_find_col(a, k) for k in keys]
    kb = [_find_col(b, k) for k in keys]
    b = b.rename(columns=dict(zip(kb, ka)))
    key = lambda df: df[ka].astype(str).agg(" | ".join, axis=1)  # noqa: E731
    a = a.assign(_k=key(a))
    b = b.assign(_k=key(b))
    only_a = a[~a["_k"].isin(b["_k"])].drop(columns="_k")
    only_b = b[~b["_k"].isin(a["_k"])].drop(columns="_k")
    shared_cols = [c for c in a.columns if c in b.columns and c not in ka and c != "_k"]
    bi = b.drop_duplicates("_k").set_index("_k")
    changed = []
    for _, ra in a[a["_k"].isin(b["_k"])].drop_duplicates("_k").iterrows():
        rb = bi.loc[ra["_k"]]
        for c in shared_cols:
            va, vb = to_cell(ra[c]), to_cell(rb[c])
            if str(va if va is not None else "").strip() != str(vb if vb is not None else "").strip():
                changed.append({**{k: ra[k] for k in ka}, "Column": c, Path(paths[0]).name: va, Path(paths[1]).name: vb})
    w, wb = Writer(prefs), new_book()
    w.sheet(wb, "Changed", pd.DataFrame(changed or [{**{k: "" for k in ka}, "Column": "No changed values", Path(paths[0]).name: "", Path(paths[1]).name: ""}]))
    w.sheet(wb, f"Only in {Path(paths[0]).stem}"[:31], only_a.reset_index(drop=True))
    w.sheet(wb, f"Only in {Path(paths[1]).stem}"[:31], only_b.reset_index(drop=True))
    f = out / f"{Path(paths[0]).stem} vs {Path(paths[1]).stem} - comparison.xlsx"
    w.save(wb, f)
    return {"files": [f], "report": [f"**Output:** `{f.name}`", "", "## What I did",
                                     f"- Matched rows by {', '.join(ka)}.",
                                     f"- {len(only_a):,} row(s) only in {Path(paths[0]).name}; {len(only_b):,} only in {Path(paths[1]).name}.",
                                     f"- {len(changed):,} changed value(s) in rows found in both (sheet `Changed`)."],
            "summary": f"{len(changed):,} changed value(s), {len(only_a):,} + {len(only_b):,} unmatched row(s)"}


def convert(paths, params, out: Path, prefs, job):
    w, files = Writer(prefs), []
    for p in paths:
        sheets = {k: v for k, v in read_sheets(p).items() if not v.empty}
        if params.get("to") == "csv":
            for k, df in sheets.items():
                f = out / (f"{Path(p).stem}.csv" if len(sheets) == 1 else f"{Path(p).stem} - {re.sub(r'[^\w .-]', '_', k)}.csv")
                df.map(to_cell).to_csv(f, index=False, encoding="utf-8-sig")
                files.append(f)
        else:
            wb = new_book()
            for k, df in sheets.items():
                w.sheet(wb, k, df)
            f = out / f"{Path(p).stem}.xlsx"
            if f.exists() or Path(p).suffix.lower() == ".xlsx":
                f = out / f"{Path(p).stem} - converted.xlsx"
            w.save(wb, f)
            files.append(f)
    return {"files": files, "report": [f"**Output:** {', '.join(f'`{f.name}`' for f in files)}", "", "## What I did",
                                       *[f"- {Path(p).name} → {params.get('to', 'xlsx')}" for p in paths]],
            "summary": f"Converted {len(paths)} file(s) to {params.get('to', 'xlsx').upper()}"}


RUN = {"merge": merge, "clean": clean, "dedupe": dedupe, "split": split, "totals": totals,
       "compare": compare, "convert": convert}


def run(name: str, params: dict, inputs: list[str], out_dir: Path, prefs: dict, job_name: str) -> dict:
    a = BY_ID[name]
    paths = [Path(p) for p in inputs if Path(p).suffix.lower() in READABLE]
    if len(paths) < a.get("min_files", 1):
        raise ActionError(f"{a['label']} needs {a.get('min_files', 1)} spreadsheet file(s); this job has {len(paths)}.")
    if a.get("max_files") and len(paths) > a["max_files"]:
        raise ActionError(f"{a['label']} works on {a['max_files']} file(s); this job has {len(paths)}.")
    for p in a["params"]:
        if p.get("required") and not params.get(p["id"]):
            raise ActionError(f"{a['label']}: choose “{p['label']}”.")
    out_dir.mkdir(parents=True, exist_ok=True)
    res = RUN[name](paths, params, out_dir, prefs, job_name)
    today = dt.date.today().strftime("%d-%m-%Y")
    head = [f"# {job_name} — {today}",
            f"**Quick action:** {a['label']} (done on this computer, no AI used)",
            f"**Inputs:** {', '.join(p.name for p in paths)}"]
    (out_dir / "REPORT.md").write_text("\n".join(head + res["report"]) + "\n", encoding="utf-8")
    return res
