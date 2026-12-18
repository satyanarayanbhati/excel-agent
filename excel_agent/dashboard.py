"""Numbers for the in-app dashboard, read from the newest sales-style job.

A sales-style job is the newest outbox folder with a workbook holding a `Data`
sheet that has date, region, customer and amount columns.
"""
from __future__ import annotations

import re
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook


def _pick(cols, *words):
    for c in cols:
        lc = str(c).strip().lower()
        if any(w in lc for w in words):
            return c
    return None


def find_sales(outbox: Path):
    if not outbox.exists():
        return None
    folders = [p for p in outbox.iterdir() if p.is_dir() and re.match(r"\d{4}-\d{2}-\d{2}_", p.name)]
    folders.sort(key=lambda p: (p.name[:10], p.stat().st_mtime), reverse=True)
    for folder in folders:
        for wbp in sorted(folder.glob("*.xlsx")):
            try:
                if "Data" not in load_workbook(wbp, read_only=True).sheetnames:
                    continue
                df = pd.read_excel(wbp, sheet_name="Data")
            except Exception:  # noqa: BLE001
                continue
            cols = list(df.columns)
            m = {
                "date": _pick(cols, "date"),
                "region": _pick(cols, "region", "zone", "area", "branch"),
                "customer": _pick(cols, "customer", "client", "party"),
                "qty": _pick(cols, "qty", "quantity", "units"),
                "amount": _pick(cols, "amount", "sales", "value", "revenue"),
            }
            if all(m[k] is not None for k in ("date", "region", "customer", "amount")):
                return folder, wbp, df, m
    return None


def build(outbox: Path) -> dict:
    found = find_sales(outbox)
    if not found:
        return {"available": False}
    folder, wbp, df, m = found
    d = pd.DataFrame({
        "date": pd.to_datetime(df[m["date"]], errors="coerce"),
        "region": df[m["region"]].astype(str).str.strip(),
        "customer": df[m["customer"]].astype(str).str.strip(),
        "qty": pd.to_numeric(df[m["qty"]], errors="coerce") if m["qty"] else 0,
        "amount": pd.to_numeric(df[m["amount"]], errors="coerce"),
    }).dropna(subset=["date", "amount"])
    if d.empty:
        return {"available": False}
    total = float(d.amount.sum())
    by_region = d.groupby("region").amount.agg(["sum", "count"]).sort_values("sum", ascending=False)
    by_month = d.groupby(d.date.dt.strftime("%Y-%m")).amount.agg(["sum", "count"]).sort_index()
    by_cust = d.groupby("customer").amount.agg(["sum", "count"]).sort_values("sum", ascending=False).head(5)
    return {
        "available": True,
        "job": folder.name[11:],
        "folder": str(folder),
        "workbook": wbp.name,
        "first_date": d.date.min().strftime("%Y-%m-%d"),
        "last_date": d.date.max().strftime("%Y-%m-%d"),
        "total": total,
        "orders": int(len(d)),
        "units": float(pd.to_numeric(d.qty, errors="coerce").fillna(0).sum()) if m["qty"] else None,
        "regions": [{"name": k, "sales": float(v["sum"]), "orders": int(v["count"]),
                     "share": float(v["sum"]) / total if total else 0} for k, v in by_region.iterrows()],
        "months": [{"month": k, "sales": float(v["sum"]), "orders": int(v["count"])} for k, v in by_month.iterrows()],
        "customers": [{"name": k, "sales": float(v["sum"]), "orders": int(v["count"]),
                       "share": float(v["sum"]) / total if total else 0} for k, v in by_cust.iterrows()],
    }
