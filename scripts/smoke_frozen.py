"""Smoke test for the packaged app: runs one script through its built-in runner.

Usage: python scripts/smoke_frozen.py <path to ExcelAgent executable>
Checks that the packaged app can run a pandas/openpyxl script, capture its output,
and block network access, the same way it does for an AI-written script.
"""
import json
import subprocess
import sys
import tempfile
from pathlib import Path

exe = sys.argv[1]
t = Path(tempfile.mkdtemp())
(t / "out").mkdir()
(t / "work").mkdir()
(t / "s.py").write_text('''
import os, pandas as pd
from openpyxl import Workbook
wb = Workbook(); wb.active["A1"] = "=SUM(1,2)"; wb.save(os.path.join(OUT_DIR, "t.xlsx"))
open(os.path.join(OUT_DIR, "REPORT.md"), "w").write("# ok\\n")
print("SUMMARY: packaged runner works with pandas", pd.__version__)
try:
    import urllib.request; urllib.request.urlopen("http://example.com", timeout=5)
    print("NETWORK NOT BLOCKED")
except PermissionError as e:
    print("guard:", e)
''')
cfg = {"script": str(t / "s.py"), "out_dir": str(t / "out"), "work_dir": str(t / "work"), "inputs": [], "request": "",
       "job_name": "smoke", "today": "2026-01-01", "prefs": {}, "block_network": True, "block_subprocess": True,
       "restrict_writes": True, "stdout_path": str(t / "o.txt"), "stderr_path": str(t / "e.txt")}
(t / "job.json").write_text(json.dumps(cfg))
r = subprocess.run([exe, "--run-script", str(t / "job.json")], timeout=300)
out = (t / "o.txt").read_text() if (t / "o.txt").exists() else ""
err = (t / "e.txt").read_text() if (t / "e.txt").exists() else ""
print("exit code:", r.returncode)
print(out)
print(err[-2000:])
ok = (r.returncode == 0 and "SUMMARY: packaged runner works" in out and "guard: Blocked by Excel Agent" in out
      and (t / "out" / "t.xlsx").exists() and (t / "out" / "REPORT.md").exists())
print("SMOKE TEST", "PASSED" if ok else "FAILED")
sys.exit(0 if ok else 1)
