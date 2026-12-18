"""Profiles a spreadsheet so the AI knows what it is working with.

Per sheet: size, header row guess, column types, blanks, duplicates, sample rows,
formula count, merged cells, error cells, and features openpyxl would lose on save.
Returns plain text for the prompt.
"""
from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pandas as pd

ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def package_warnings(path: Path) -> list[str]:
    notes = []
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        return notes
    try:
        z = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        return ["not a valid .xlsx package"]
    with z:
        names = z.namelist()
        if any(n.endswith("vbaProject.bin") for n in names):
            notes.append("has VBA macros: load with keep_vba=True and save as .xlsm")
        if any(n.startswith("xl/slicers/") for n in names):
            notes.append("has slicers: openpyxl drops them on save")
        if any(n.startswith("xl/pivotTables/") for n in names):
            notes.append("has pivot tables: openpyxl keeps them but cannot refresh them")
        if any(n.startswith("xl/threadedComments/") for n in names):
            notes.append("has threaded comments: openpyxl reduces them to plain notes")
        if any(n.lower().endswith((".emf", ".wmf")) for n in names):
            notes.append("has EMF/WMF pictures: openpyxl drops them on save")
        for n in names:
            if n.startswith("xl/drawings/") and n.endswith(".xml") and b"<xdr:sp " in z.read(n):
                notes.append("has shapes/text boxes: openpyxl drops them on save")
                break
        if any(n.startswith("xl/charts/") for n in names):
            notes.append("has charts: openpyxl drops them on save")
        if any(n.startswith("xl/media/") for n in names):
            notes.append("has pictures: they may be lost when openpyxl saves")
        if any(n.startswith("xl/externalLinks/") for n in names):
            notes.append("links to other workbooks")
    return notes


def formula_stats(path: Path) -> dict:
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        return {}
    from openpyxl import load_workbook

    try:
        wb = load_workbook(path)
        vals = load_workbook(path, data_only=True)
    except Exception as e:  # noqa: BLE001
        return {"(error)": str(e)}
    out = {}
    for ws in wb.worksheets:
        f, errs = 0, []
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    f += 1
                    v = vals[ws.title][c.coordinate].value
                    if isinstance(v, str) and v in ERRORS:
                        errs.append(f"{c.coordinate}={v}")
        out[ws.title] = {
            "formulas": f,
            "error_cells": errs[:20],
            "merged": [str(r) for r in ws.merged_cells.ranges][:10],
            "dimensions": ws.dimensions,
            "frozen": ws.freeze_panes,
            "tables": list(ws.tables.keys()),
        }
    return out


def read_all(path: Path) -> dict:
    suf = path.suffix.lower()
    if suf == ".csv":
        return {"(csv)": pd.read_csv(path, header=None, dtype=str, keep_default_na=False, sep=None, engine="python")}
    if suf == ".tsv":
        return {"(tsv)": pd.read_csv(path, sep="\t", header=None, dtype=str, keep_default_na=False)}
    return pd.read_excel(path, sheet_name=None, header=None, dtype=str, keep_default_na=False)


def guess_header(df: pd.DataFrame) -> int:
    for i in range(min(15, len(df))):
        row = [str(v).strip() for v in df.iloc[i]]
        filled = [v for v in row if v]
        if len(filled) >= max(2, 0.6 * df.shape[1]) and sum(
            bool(re.fullmatch(r"-?[\d.,]+", v)) for v in filled
        ) <= len(filled) // 4:
            return i
    return 0


def profile(path, sample_rows: int = 5) -> str:
    path = Path(path)
    w = io.StringIO()
    p = lambda *a: print(*a, file=w)  # noqa: E731
    p(f"# {path.name}  ({path.stat().st_size:,} bytes)")
    for note in package_warnings(path):
        p(f"! {note}")
    fstats = formula_stats(path)
    try:
        sheets = read_all(path)
    except Exception as e:  # noqa: BLE001
        p(f"! could not read: {e}")
        return w.getvalue()
    for name, raw in sheets.items():
        raw = raw.loc[:, (raw != "").any(axis=0)]
        raw = raw.loc[(raw != "").any(axis=1)]
        p(f"\n## Sheet: {name}   raw size {raw.shape[0]} rows x {raw.shape[1]} cols")
        if name in fstats:
            p(f"   openpyxl: {fstats[name]}")
        if raw.empty:
            p("   (empty)")
            continue
        h = guess_header(raw)
        hdr_row = raw.index[h] + 1
        if hdr_row > 1:
            p(f"   header row looks like sheet row {hdr_row} (rows above it are titles/notes)")
        df = raw.iloc[h + 1:].copy()
        df.columns = [str(c).strip() or f"(blank col {i})" for i, c in enumerate(raw.iloc[h])]
        p(f"   data rows: {len(df)}   exact duplicate rows: {int(df.duplicated().sum())}")
        p("   columns:")
        for col in df.columns:
            col_s = df[col]
            if isinstance(col_s, pd.DataFrame):  # duplicate header names
                col_s = col_s.iloc[:, 0]
            raw_s = col_s.astype(str)
            s = raw_s.str.strip()
            blanks = int((s == "").sum())
            nonblank = s[s != ""]
            num = pd.to_numeric(nonblank.str.replace(r"[,₹$€£\s]", "", regex=True), errors="coerce")
            iso = nonblank.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")
            try:
                dates = pd.concat([
                    pd.to_datetime(nonblank[iso], errors="coerce", format="mixed"),
                    pd.to_datetime(nonblank[~iso], errors="coerce", dayfirst=True, format="mixed"),
                ]).reindex(nonblank.index)
            except Exception:  # noqa: BLE001
                dates = pd.Series(pd.NaT, index=nonblank.index)
            kind, odd = "text", ""
            if len(nonblank) and num.notna().mean() > 0.9:
                if nonblank.str.contains(r"[,₹$€£]").any():
                    odd += ", numbers stored as text with commas/symbols"
                kind = f"number (min {num.min():g}, max {num.max():g}, sum {num.sum():g})"
            elif len(nonblank) and dates.notna().mean() > 0.9:
                kind = f"date ({dates.min():%Y-%m-%d} .. {dates.max():%Y-%m-%d}, day-first assumed)"
                if 0 < iso.sum() < len(nonblank):
                    kind += ", MIXED date formats"
            elif len(nonblank) and num.notna().mean() > 0.3:
                kind = "MIXED numbers/text (needs cleaning)"
            uniq = nonblank.nunique()
            if (raw_s != s).any() or nonblank.str.contains(r"\s{2,}").any():
                odd += ", stray spaces"
            if kind == "text" and nonblank.str.lower().nunique() < uniq:
                odd += ", same value in different CaSe"
            p(f"     - {col!r}: {kind}; blanks {blanks}; distinct {uniq}{odd}")
        if sample_rows > 0:
            p("   first rows:")
            p("     " + df.head(sample_rows).to_string(max_colwidth=25).replace("\n", "\n     "))
    p("")
    return w.getvalue()
