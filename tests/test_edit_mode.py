"""Edit-in-place mode with a fake AI that calls tools (no network, no key).

Run: .venv/bin/python tests/test_edit_mode.py
"""
import json
import os
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from openpyxl import Workbook, load_workbook  # noqa: E402

from excel_agent import config, editor, engine, llm  # noqa: E402


def call(name, **args):
    return {"id": f"c_{name}_{time.time_ns()}", "type": "function", "function": {"name": name, "arguments": json.dumps(args)}}


def reply(*calls, text=""):
    msg = {"role": "assistant", "content": text or None}
    if calls:
        msg["tool_calls"] = list(calls)
    return {"text": text, "tool_calls": list(calls), "message": msg, "usage": {}, "model": "fake"}


def make(tmp: Path, request: str):
    s = config.Settings(tmp / "settings.json")
    d = s.get()
    d["workspace"]["root"] = str(tmp / "ws")
    d["checks"]["recalc_engine"] = "off"
    s.save(d)
    s.ensure_workspace()
    wb = Workbook()
    ws = wb.active
    ws.title = "Budget"
    ws.append(["Item", "Plan", "Actual"])
    for row in [["Rent", 1000, 1000], ["Food", 400, 520], ["Travel", 200, 150]]:
        ws.append(row)
    from openpyxl.styles import Font; ws["A1"].font = Font(bold=True)
    wb.create_sheet("Notes")["A1"] = "keep me"
    p = s.folder("inbox") / "budget.xlsx"
    wb.save(p)
    (s.folder("inbox") / "budget.txt").write_text(request, encoding="utf-8")
    old = time.time() - 600
    for f in s.folder("inbox").iterdir():
        os.utime(f, (old, old))
    return s


def test_decide_mode():
    job = {"sheets": ["/x/budget.xlsx"]}
    assert editor.decide_mode(job, "In my file, fill column D with the variance and highlight over 10% in red", "auto")[0] == "edit"
    assert editor.decide_mode(job, "Clean this and make a summary report with a chart", "auto")[0] == "build"
    assert editor.decide_mode(job, "#mode: edit\nTotals by month", "auto") == ("edit", "Totals by month")
    assert editor.decide_mode({"sheets": ["/x/a.csv"]}, "fix cell B2", "auto")[0] == "build"
    assert editor.decide_mode(job, "fix cell B2", "build")[0] == "build"
    assert editor.decide_mode({"sheets": ["/x/a.xlsx", "/x/b.xlsx"]}, "#mode: edit\nfix B2", "auto")[0] == "build"


def test_edit_job_changes_only_what_was_asked():
    with tempfile.TemporaryDirectory() as t:
        s = make(Path(t), "In my file add a Variance column D (Actual - Plan) and highlight rows over plan in light red.")
        script = iter([
            reply(call("workbook_info"), call("read_range", range="Budget!A1:C4")),
            reply(call("write_cells", cells=[{"cell": "Budget!D1", "value": "Variance"},
                                             {"cell": "Budget!D2", "value": "=C2-B2", "number_format": "#,##0"}])),
            reply(call("fill", source="Budget!D2", target="Budget!D3:D4"),
                  call("set_style", range="Budget!D1", bold=True),
                  call("add_conditional_format", range="Budget!A2:D4", kind="formula", formula="$D2>0", fill_color="light red"),
                  call("write_cells", cells=[{"cell": "Nope!A1", "value": 1}])),   # a mistake: unknown sheet
            reply(call("read_range", range="Budget!D2:D4", show="formulas")),
            reply(text="All done."),                                              # forgot to call finish -> nudged
            reply(call("finish", summary="Added Variance in D with =C-B and a light red highlight for rows over plan.",
                       notes="Assumed 'over plan' means Actual > Plan.")),
        ])
        seen = []

        def fake(ai, messages, log=None, tools=None):
            assert tools and any(t["function"]["name"] == "finish" for t in tools)
            seen.append(messages[-1])
            return next(script)
        llm.chat = fake
        e = engine.Engine(s)
        e.run_once()
        jobs = e.jobs()
        assert jobs and jobs[0]["status"] == "done", [l["msg"] for l in e.log_lines]
        out = Path(jobs[0]["folder"])
        wb = load_workbook(out / "budget - edited.xlsx")
        ws = wb["Budget"]
        assert [ws[f"D{r}"].value for r in range(1, 5)] == ["Variance", "=C2-B2", "=C3-B3", "=C4-B4"]
        assert ws["D3"].number_format == "#,##0"
        assert ws["D1"].font.b and ws["A1"].font.b
        assert ws["B3"].value == 400 and wb["Notes"]["A1"].value == "keep me"
        rules = [r for cf in ws.conditional_formatting for r in cf.rules]
        assert rules and rules[0].formula == ["$D2>0"]
        report = (out / "REPORT.md").read_text(encoding="utf-8")
        assert "Every change" in report and "Assumed" in report
        steps = json.loads((out / "_agent" / "steps.json").read_text(encoding="utf-8"))
        assert any(st["result"].startswith("ERROR: No sheet named 'Nope'") for st in steps)
        assert any(m.get("content", "").startswith("Use the tools") for m in seen if isinstance(m, dict) and m.get("role") == "user")
        original = load_workbook(next(s.folder("archive").iterdir()) / "budget.xlsx")
        assert original["Budget"]["D1"].value is None  # the original was not touched
        assert not any(s.folder("inbox").glob("budget*"))


def test_edit_job_out_of_steps_fails_with_partial_copy():
    with tempfile.TemporaryDirectory() as t:
        s = make(Path(t), "#mode: edit\nput 5 in B2")
        d = s.get(); d["modes"]["max_tool_steps"] = 5; s.save(d)
        llm.chat = lambda *a, **k: reply(call("write_cells", cells=[{"cell": "Budget!B2", "value": 5}]))
        e = engine.Engine(s)
        e.run_once()
        j = e.jobs()[0]
        assert j["status"] == "failed"
        assert "budget - partial edit.xlsx" in j["files"] and "ERROR.md" in j["files"]


def test_tools_directly():
    with tempfile.TemporaryDirectory() as t:
        p = Path(t) / "x.xlsx"
        wb = Workbook(); ws = wb.active; ws.title = "My Sheet"
        ws.append(["a", "b"]); ws.append([1, 2]); ws.append([3, 4]); wb.save(p)
        sess = editor.EditSession(p, p, "off", "", False)
        assert "ERROR" not in sess.call("write_cells", json.dumps({"cells": [{"cell": "'My Sheet'!C2", "value": "=A2*B2"}]}))
        assert "ERROR" not in sess.call("fill", json.dumps({"source": "'My Sheet'!C2", "target": "'My Sheet'!C3"}))
        assert sess.wb["My Sheet"]["C3"].value == "=A3*B3"
        r = sess.call("read_range", json.dumps({"range": "'My Sheet'!A1:C3"}))
        assert "C3==A3*B3 → ?" in r and "could not be computed" in r
        assert sess.call("add_data_validation", json.dumps({"range": "'My Sheet'!D2:D3", "kind": "list", "items": ["Yes", "No"]})).startswith("Validation")
        assert sess.call("set_style", json.dumps({"range": "'My Sheet'!A1:B1", "fill_color": "#zz"})).startswith("ERROR")
        assert sess.call("nope", "{}").startswith("ERROR")
        assert sess.call("read_range", "not json").startswith("ERROR")
        assert "3 matches" not in sess.call("search", json.dumps({"text": "a"}))


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn()
            print("ok", name)
