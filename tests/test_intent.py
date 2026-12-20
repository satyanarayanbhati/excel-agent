"""The up-front check for non-spreadsheet requests (no network, no key).

Run: .venv/bin/python tests/test_intent.py
"""
import os
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from excel_agent import config, engine, inbox, intent, llm  # noqa: E402

SHEET = [
    "Make a monthly household budget for next year with income, fixed costs, variable costs and savings rate.",
    "Combine all files into one Data sheet with a Source file column, then compare them.",
    "Build an invoice register with GST",
    "EMI calculator for a 20 lakh loan at 8.5% for 15 years",
    "Create an attendance tracker for 30 students",
    "Total sales by region and month, chart of monthly sales, top 10 customers.",
    "Create a weekly meal planner",
    "send me a budget tracker for my shop expenses",
    "#mode: build\nwrite a poem",
]
OTHER = [
    "What's the capital of France?", "write me a poem about the sea", "hello", "who won the world cup",
    "send an email to my boss", "tell me a joke", "how are you", "translate this to hindi", "what is love",
    "book a flight to Delhi",
]


def test_classifier():
    for t in SHEET:
        assert intent.check(t)["ok"], t
    for t in OTHER:
        r = intent.check(t)
        assert not r["ok"] and r["reason"] and r["examples"], t


def test_inbox_request_is_skipped_without_ai_call():
    calls = []
    llm.chat = lambda *a, **k: calls.append(1) or {"text": "", "usage": {}, "model": "x"}
    with tempfile.TemporaryDirectory() as t:
        s = config.Settings(Path(t) / "settings.json")
        d = s.get()
        d["workspace"]["root"] = str(Path(t) / "ws")
        s.save(d)
        s.ensure_workspace()
        inbox.add_job(s.folder("inbox"), [], "What's the capital of France?")
        old = time.time() - 600
        for f in s.folder("inbox").glob("*.txt"):
            if f.name != "README.txt":
                os.utime(f, (old, old))
        e = engine.Engine(s)
        e.run_once()
        assert not calls, "the AI must not be called"
        jobs = e.jobs()
        assert jobs and jobs[0]["status"] == "skipped", jobs
        err = (Path(jobs[0]["folder"]) / "ERROR.md").read_text(encoding="utf-8")
        assert "not a spreadsheet task" in err and "no API credit" in err
        assert e.read_log()[0]["status"] == "skipped"


def test_send_anyway_passes_the_check():
    with tempfile.TemporaryDirectory() as t:
        ib = Path(t)
        r = inbox.add_job(ib, [], "#mode: build\nwrite a poem")
        text = (ib / f"{r['name']}.txt").read_text(encoding="utf-8")
        assert intent.check(text)["ok"]


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn()
            print("ok", name)
