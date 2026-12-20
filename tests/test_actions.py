"""Quick actions: done locally, no AI (no network, no key).

Run: .venv/bin/python tests/test_actions.py
"""
import os
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pandas as pd  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

from excel_agent import actions, api, config, engine, llm  # noqa: E402

PREFS = config.DEFAULTS["preferences"]


def sample(dirpath: Path):
    a = dirpath / "north.xlsx"
    pd.DataFrame({
        "Date": ["2026-01-05", "12/02/2026", "2026-02-20", "2026-02-20", "03/03/2026"],
        "Region": ["North", "north ", "South", "South", "WEST"],
        "Customer": ["A", "B", "C", "C", "D"],
        "Amount": ["1,000", "₹ 2,500", "300", "300", "(50)"],
    }).to_excel(a, index=False)
    b = dirpath / "south.csv"
    pd.DataFrame({"date": ["2026-03-01"], "region": ["South"], "Customer": ["E"], "Amount": [700], "Note": ["x"]}).to_csv(b, index=False)
    return a, b


def test_each_action():
    with tempfile.TemporaryDirectory() as t:
        t = Path(t)
        a, b = sample(t)
        r = actions.run("merge", {}, [str(a), str(b)], t / "m", PREFS, "m")
        data = pd.read_excel(r["files"][0], sheet_name="Data")
        assert len(data) == 6 and list(data.columns)[:2] == ["Source file", "Date"] and "Note" in data.columns
        r = actions.run("clean", {}, [str(a)], t / "c", PREFS, "c")
        wb = load_workbook(r["files"][0])
        ws = wb.worksheets[0]
        assert ws["D2"].value == 1000 and ws["D5"].value == -50 or ws.max_row == 5  # numbers converted, duplicate removed
        assert "Changes" in wb.sheetnames
        r = actions.run("dedupe", {"key_columns": ["Customer"]}, [str(a)], t / "d", PREFS, "d")
        assert "removed" in r["summary"].lower() or "Removed" in r["summary"]
        r = actions.run("split", {"column": "Region"}, [str(a)], t / "s", PREFS, "s")
        assert load_workbook(r["files"][0]).sheetnames == ["North", "South", "WEST"]
        r = actions.run("totals", {"group_by": "Region", "value": "Amount", "date": "Date"}, [str(a)], t / "tt", PREFS, "t")
        ws = load_workbook(r["files"][0])["Summary"]
        assert ws["A4"].value == "North" and ws["C4"].value.startswith("=SUMIFS(")
        r = actions.run("compare", {"key_columns": ["Customer"]}, [str(a), str(b)], t / "cmp", PREFS, "cmp")
        assert len(load_workbook(r["files"][0]).sheetnames) == 3
        r = actions.run("convert", {"to": "csv"}, [str(a)], t / "cv", PREFS, "cv")
        assert r["files"][0].suffix == ".csv"
        for bad in (("split", {"column": "Nope"}, [a]), ("compare", {}, [a, b]), ("split", {"column": "Region"}, [a, b])):
            try:
                actions.run(bad[0], bad[1], [str(x) for x in bad[2]], t / "bad", PREFS, "bad")
                raise AssertionError(f"{bad[0]} should have failed")
            except actions.ActionError:
                pass


def test_merge_only_adds_missing_rows():
    with tempfile.TemporaryDirectory() as t:
        t = Path(t)
        a = t / "sheet1.xlsx"
        pd.DataFrame({"Invoice": ["A", "B", "C"], "Customer": ["Ravi", "Meena", "Kumar"], "Amount": [500, 700, 1000]}).to_excel(a, index=False)
        b = t / "sheet2.csv"
        pd.DataFrame({"invoice": ["B", "C ", "D", "D"], "Customer": ["Meena", "kumar", "Anu", "Anu"], "Amount": ["700", "1,000", "900", "900"]}).to_csv(b, index=False)
        r = actions.run("merge", {"skip_existing": True}, [str(a), str(b)], t / "m1", PREFS, "m1")
        d = pd.read_excel(r["files"][0], sheet_name=None)
        assert list(d["Data"]["Invoice"]) == ["A", "B", "C", "D"], d["Data"]
        assert len(d["Skipped (already there)"]) == 3
        r = actions.run("merge", {"skip_existing": True, "match_on": ["Invoice"]}, [str(b), str(a)], t / "m2", PREFS, "m2")
        data = pd.read_excel(r["files"][0], sheet_name="Data")
        assert list(data["invoice"].str.strip()) == ["B", "C", "D", "D", "A"]
        try:
            actions.run("merge", {"skip_existing": True, "match_on": ["Nope"]}, [str(a), str(b)], t / "m3", PREFS, "m3")
            raise AssertionError("should fail")
        except actions.ActionError:
            pass


def test_quick_job_runs_without_ai():
    calls = []
    llm.chat = lambda *a, **k: calls.append(1)
    with tempfile.TemporaryDirectory() as t:
        t = Path(t)
        s = config.Settings(t / "settings.json")
        d = s.get()
        d["workspace"]["root"] = str(t / "ws")
        d["checks"]["recalc_engine"] = "off"
        s.save(d)
        s.ensure_workspace()
        a, b = sample(t)
        e = engine.Engine(s)
        bridge = api.Api(s, e)
        r = bridge.add_quick_job("merge", {}, [{"path": str(a)}, {"path": str(b)}], "", False)
        assert r["ok"], r
        r = bridge.add_quick_job("split", {"column": "Region"}, [{"path": str(a)}], "", False)
        assert r["ok"], r
        r = bridge.add_quick_job("split", {}, [{"path": str(a)}], "", False)
        assert not r["ok"] and "Split by" in r["error"]
        old = time.time() - 600
        for f in s.folder("inbox").rglob("*"):
            os.utime(f, (old, old))
        t0 = time.time()
        e.run_once()
        assert not calls, "quick actions must not call the AI"
        jobs = e.jobs()
        assert len(jobs) == 2 and all(j["status"] == "done" for j in jobs), [(j["name"], j["status"]) for j in jobs]
        assert time.time() - t0 < 20
        for j in jobs:
            rep = (Path(j["folder"]) / "REPORT.md").read_text(encoding="utf-8")
            assert "no AI used" in rep
        assert not [p for p in s.folder("inbox").iterdir() if p.name != "README.txt"]


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn()
            print("ok", name)
