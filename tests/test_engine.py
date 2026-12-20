"""End-to-end engine test with a fake AI (no network, no API key).

Run: .venv/bin/python -m pytest -q tests   (or: .venv/bin/python tests/test_engine.py)
"""
import os
import shutil
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pandas as pd  # noqa: E402

from excel_agent import config, engine, inbox, llm  # noqa: E402

GOOD = '''```python
import os, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font
df = pd.read_excel(INPUTS[0])
wb = Workbook(); ws = wb.active; ws.title = "Data"
ws.append(list(df.columns))
for r in df.itertuples(index=False): ws.append(list(r))
s = wb.create_sheet("Summary"); s["A1"] = "Total"; s["B1"] = f"=SUM(Data!C2:C{len(df)+1})"
s["B1"].number_format = PREFS and "#,##0" or "0"
wb.save(os.path.join(OUT_DIR, f"{JOB_NAME} - report.xlsx"))
open(os.path.join(OUT_DIR, "REPORT.md"), "w").write("# test\\n\\nTotal is computed with a formula on the Summary sheet.\\n")
print("SUMMARY: total of", df["amount"].sum())
```'''
BAD_FORMULA = GOOD.replace('=SUM(Data!C2', '=XLOOKUP(1,Data!C2')
NETWORK = '''```python
import urllib.request
urllib.request.urlopen("http://example.com")
```'''
WRITE_OUTSIDE = '''```python
import os; open(os.path.expanduser("~/excel-agent-should-not-exist.txt"), "w").write("x")
```'''


def make_ws(tmp: Path):
    s = config.Settings(tmp / "settings.json")
    d = s.get()
    d["workspace"]["root"] = str(tmp / "ws")
    d["automation"]["max_attempts"] = 3
    d["checks"]["recalc_engine"] = "off"
    s.save(d)
    s.ensure_workspace()
    pd.DataFrame({"date": ["2026-01-02", "2026-02-03"], "region": ["North", "South"],
                  "amount": [100, 250], "customer": ["A", "B"]}).to_excel(s.folder("inbox") / "sales.xlsx", index=False)
    old = time.time() - 600
    os.utime(s.folder("inbox") / "sales.xlsx", (old, old))
    return s


def run_with(answers, tmp):
    s = make_ws(tmp)
    seq = iter(answers)
    llm.chat = lambda ai, messages, log=None: {"text": next(seq), "usage": {}, "model": "fake"}
    e = engine.Engine(s)
    e.run_once()
    return s, e


def test_success_after_fix():
    with tempfile.TemporaryDirectory() as t:
        s, e = run_with([BAD_FORMULA, GOOD], Path(t))
        jobs = e.jobs()
        assert jobs and jobs[0]["status"] == "done", [l["msg"] for l in e.log_lines]
        out = Path(jobs[0]["folder"])
        assert (out / "REPORT.md").exists() and (out / "sales - report.xlsx").exists()
        assert (out / "_agent" / "script_1.py").exists() and (out / "_agent" / "script_2.py").exists()
        assert not any(s.folder("inbox").glob("*.xlsx"))
        assert list(s.folder("archive").iterdir())
        assert "total of 350" in e.read_log()[0]["summary"]


def test_guard_blocks_network_and_outside_writes():
    target = Path.home() / "excel-agent-should-not-exist.txt"
    with tempfile.TemporaryDirectory() as t:
        s, e = run_with([NETWORK, WRITE_OUTSIDE, NETWORK], Path(t))
        jobs = e.jobs()
        assert jobs and jobs[0]["status"] == "failed"
        err = (Path(jobs[0]["folder"]) / "ERROR.md").read_text(encoding="utf-8")
        assert "Blocked by Excel Agent" in err
        logs = "\n".join((Path(jobs[0]["folder"]) / "_agent" / f"run_{i}.log").read_text(encoding="utf-8") for i in (1, 2))
        assert "network access" in logs and "writing outside the job folder" in logs
    assert not target.exists()


def test_provider_error_leaves_job_in_inbox():
    with tempfile.TemporaryDirectory() as t:
        s = make_ws(Path(t))
        def boom(*a, **k):
            raise llm.LLMError("HTTP 401: bad key")
        llm.chat = boom
        e = engine.Engine(s)
        e.run_once()
        assert (s.folder("inbox") / "sales.xlsx").exists()
        assert "401" in e.last_error


def test_add_job_shapes():
    with tempfile.TemporaryDirectory() as t:
        ib = Path(t)
        import base64
        b = base64.b64encode(b"a,b\n1,2\n").decode()
        r1 = inbox.add_job(ib, [{"name": "x.csv", "b64": b}], "do it")
        assert r1["files"] == ["x.csv", "x.txt"]
        r2 = inbox.add_job(ib, [{"name": "a.csv", "b64": b}, {"name": "b.csv", "b64": b}], "merge")
        assert (ib / r2["name"] / "request.txt").exists()
        r3 = inbox.add_job(ib, [], "Make a 2027 budget")
        assert (ib / f"{r3['name']}.txt").exists()
        found = inbox.scan(ib, 0)
        assert len(found["ready"]) == 3


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn()
            print("ok", name)
