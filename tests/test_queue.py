"""Queueing and duplicate protection (no network, no key).

Run: .venv/bin/python tests/test_queue.py
"""
import sys
import tempfile
import threading
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pandas as pd  # noqa: E402

from excel_agent import api, config, engine  # noqa: E402


def setup(t: Path):
    s = config.Settings(t / "settings.json")
    d = s.get()
    d["workspace"]["root"] = str(t / "ws")
    d["checks"]["recalc_engine"] = "off"
    d["automation"]["auto_run"] = False
    s.save(d)
    s.ensure_workspace()
    f = t / "data.xlsx"
    pd.DataFrame({"Region": ["North", "South", "North"], "Amount": [1, 2, 3]}).to_excel(f, index=False)
    e = engine.Engine(s)
    return s, e, api.Api(s, e), f


def wait_idle(e, timeout=30):
    t0 = time.time()
    while time.time() - t0 < timeout:
        time.sleep(0.2)
        if not e.running and not e._again.is_set():
            time.sleep(0.5)
            if not e.running:
                return
    raise AssertionError("engine did not go idle")


def test_app_jobs_start_at_once():
    """A job sent from Home is run immediately, not left as 'still copying'."""
    with tempfile.TemporaryDirectory() as t:
        s, e, a, f = setup(Path(t))
        r = a.add_quick_job("split", {"column": "Region"}, [{"path": str(f)}], "", True)
        assert r["ok"] and not r["queued"]
        wait_idle(e)
        assert [j["status"] for j in e.jobs()] == ["done"]


def test_duplicate_is_caught_and_can_be_forced():
    with tempfile.TemporaryDirectory() as t:
        s, e, a, f = setup(Path(t))
        r1 = a.add_quick_job("split", {"column": "Region"}, [{"path": str(f)}], "", False)
        r2 = a.add_quick_job("split", {"column": "Region"}, [{"path": str(f)}], "", False)
        assert r1["ok"] and not r2["ok"] and r2["duplicate"] and "already waiting" in r2["error"]
        r3 = a.add_quick_job("split", {"column": "Region"}, [{"path": str(f)}], "", False, True)
        assert r3["ok"]
        r4 = a.add_quick_job("totals", {"group_by": "Region", "value": "Amount"}, [{"path": str(f)}], "", False)
        assert r4["ok"], "a different action on the same file is not a duplicate"


def test_job_added_during_a_run_starts_right_after():
    with tempfile.TemporaryDirectory() as t:
        s, e, a, f = setup(Path(t))
        gate = threading.Event()
        real = e.process

        def slow(job, st):
            if not gate.is_set():
                gate.set()
                time.sleep(1.5)   # the first job is "running" while the second is added
            return real(job, st)
        e.process = slow
        a.add_quick_job("split", {"column": "Region"}, [{"path": str(f)}], "", True)
        gate.wait(5)
        r = a.add_quick_job("totals", {"group_by": "Region", "value": "Amount"}, [{"path": str(f)}], "", True)
        assert r["ok"] and r["queued"], r
        wait_idle(e)
        assert sorted(j["status"] for j in e.jobs()) == ["done", "done"], e.jobs()


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn()
            print("ok", name)
