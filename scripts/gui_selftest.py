"""Opens the packaged app's real window, checks the page loaded, and prints any crash log.

Usage: python scripts/gui_selftest.py <path to ExcelAgent executable>
"""
import os
import subprocess
import sys
import tempfile
import time
from pathlib import Path

exe = sys.argv[1]
out = Path(tempfile.mkdtemp()) / "selftest.txt"
home = Path(tempfile.mkdtemp())
env = dict(os.environ, EXCEL_AGENT_SELFTEST="1", EXCEL_AGENT_SELFTEST_OUT=str(out))
if sys.platform == "win32":
    env["APPDATA"] = str(home / "AppData" / "Roaming")   # fresh settings, no saved keys
    logs = Path(env["APPDATA"]) / "ExcelAgent"
else:
    env["HOME"] = str(home)
    logs = home / "Library" / "Application Support" / "ExcelAgent"
p = subprocess.Popen([exe], env=env)
t0 = time.time()
while time.time() - t0 < 180 and p.poll() is None:
    if out.exists() and "SELFTEST {" in out.read_text(encoding="utf-8", errors="replace"):
        break
    time.sleep(1)
time.sleep(3)
if p.poll() is None:
    p.kill()
print("exit code:", p.poll())
print("--- self-test output ---")
print(out.read_text(encoding="utf-8", errors="replace") if out.exists() else "(none)")
for name in ("crash.log", "app.log"):
    f = logs / name
    print(f"--- {name} ---")
    print(f.read_text(encoding="utf-8", errors="replace")[-6000:] if f.exists() else "(none)")
text = out.read_text(encoding="utf-8", errors="replace") if out.exists() else ""
ok = "SELFTEST {" in text and '"providers":3' in text and '"quickActions":7' in text   # the page loaded and the app answered it
print("GUI SELF-TEST", "PASSED" if ok else "FAILED")
sys.exit(0 if ok else 1)
