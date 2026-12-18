"""Work out a workbook's formulas with a real spreadsheet program.

Python can write formulas but cannot calculate them. To see real results, a copy
of the workbook is opened in Microsoft Excel (preferred: exact Excel behaviour)
or LibreOffice, recalculated, saved and closed. The original file is never opened.

    Mac:      Excel is driven with AppleScript (osascript). The first time, macOS asks
              once to let Excel Agent control Microsoft Excel.
    Windows:  Excel is driven through its COM interface from PowerShell, in a
              separate hidden Excel instance that does not touch the user's open files.
    Any OS:   LibreOffice in headless mode as the fallback.
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import time
import uuid
from pathlib import Path

from . import checker

ENGINES = ("auto", "excel", "libreoffice", "off")
_NO_WINDOW = {"creationflags": 0x08000000} if sys.platform == "win32" else {}


# ---------- detection ----------

def _mac_excel_app() -> Path | None:
    for base in (Path("/Applications"), Path.home() / "Applications"):
        p = base / "Microsoft Excel.app"
        plist = p / "Contents" / "Info.plist"
        if plist.exists():  # a stub or half-finished install has no Info.plist
            try:
                import plistlib
                with open(plist, "rb") as f:
                    if plistlib.load(f).get("CFBundleIdentifier") == "com.microsoft.Excel":
                        return p
            except (OSError, ValueError):
                pass
    return None


def _win_excel_installed() -> bool:
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Excel.Application\CLSID"):
            return True
    except OSError:
        return False


def excel_available() -> bool:
    if sys.platform == "darwin":
        return _mac_excel_app() is not None
    if sys.platform == "win32":
        return _win_excel_installed()
    return False


def detect(soffice_custom: str = "") -> dict:
    return {
        "excel": excel_available(),
        "libreoffice": checker.find_soffice(soffice_custom) or "",
        "platform": sys.platform,
    }


def plan(pref: str, soffice_custom: str = "") -> list[str]:
    """Engines to try, in order, for a preference."""
    have = detect(soffice_custom)
    order = {"auto": ["excel", "libreoffice"], "excel": ["excel"], "libreoffice": ["libreoffice"], "off": []}[
        pref if pref in ENGINES else "auto"]
    return [e for e in order if (e == "excel" and have["excel"]) or (e == "libreoffice" and have["libreoffice"])]


# ---------- Excel ----------

def _mac_scratch_dir() -> Path:
    """Excel for Mac is sandboxed: files inside its own container open without a
    'Grant File Access' prompt, so the copy goes there when the container exists."""
    container = Path.home() / "Library" / "Containers" / "com.microsoft.Excel" / "Data"
    if container.exists():
        d = container / "ExcelAgentRecalc"
        d.mkdir(exist_ok=True)
        return d
    return Path(tempfile.gettempdir())


def _as_quote(s: str) -> str:
    return s.replace("\\", "\\\\").replace('"', '\\"')


def _excel_mac(path: Path, timeout: float) -> str | None:
    """Returns None on success, else an error message."""
    script = f'''
set p to "{_as_quote(str(path))}"
set n to "{_as_quote(path.name)}"
set wasRunning to application "Microsoft Excel" is running
tell application "Microsoft Excel"
    set display alerts to false
    open (POSIX file p)
    -- wait for this file's own workbook: while Excel starts, "active workbook" can be its start screen
    set wb to missing value
    repeat 120 times
        try
            set wb to workbook n
            exit repeat
        end try
        delay 0.5
    end repeat
    if wb is missing value then error "Excel did not open the file"
    try
        calculate full
    end try
    -- "save wb" gives a parameter error in Excel for Mac 16.x; closing with saving works
    close wb saving yes
    if not wasRunning then quit saving no
end tell
'''
    try:
        r = subprocess.run(["osascript", "-e", script], capture_output=True, text=True, timeout=timeout)
    except subprocess.TimeoutExpired:
        return f"Excel did not finish within {timeout:.0f} s"
    if r.returncode != 0:
        err = (r.stderr or r.stdout).strip()
        if "-1743" in err or "Not authorized" in err:
            return ("macOS has not allowed Excel Agent to control Microsoft Excel. Allow it in System Settings → "
                    "Privacy & Security → Automation, then try again.")
        if "-2740" in err or "-1728" in err:
            return "Microsoft Excel did not respond to automation; make sure it is fully installed and has been opened once"
        return f"Excel (Mac) failed: {err[:300]}"
    return None


_PS = r'''
$ErrorActionPreference = 'Stop'
$path = $env:EXCEL_AGENT_FILE
$xl = New-Object -ComObject Excel.Application
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
  $xl.AskToUpdateLinks = $false; $xl.EnableEvents = $false
  try { $xl.AutomationSecurity = 3 } catch {}
  $wb = $xl.Workbooks.Open($path, 0, $false)
  $xl.CalculateFull()
  $wb.Save()
  $wb.Close($false)
} finally {
  $xl.Quit()
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
'''


def _excel_win(path: Path, timeout: float) -> str | None:
    env = dict(os.environ, EXCEL_AGENT_FILE=str(path))
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", _PS],
                           capture_output=True, text=True, timeout=timeout, env=env, **_NO_WINDOW)
    except subprocess.TimeoutExpired:
        return f"Excel did not finish within {timeout:.0f} s"
    except OSError as e:
        return f"Could not start PowerShell: {e}"
    if r.returncode != 0:
        return f"Excel (Windows) failed: {(r.stderr or r.stdout).strip()[:300]}"
    return None


def _excel(path: Path, timeout: float) -> str | None:
    if sys.platform == "darwin":
        return _excel_mac(path, timeout)
    if sys.platform == "win32":
        return _excel_win(path, timeout)
    return "Microsoft Excel automation is available on Windows and Mac only"


# ---------- LibreOffice ----------

def _libreoffice(src: Path, dest_dir: Path, soffice: str, timeout: float) -> tuple[Path | None, str | None]:
    with tempfile.TemporaryDirectory() as tmp:
        prof = Path(tmp) / "profile"
        cmd = [soffice, f"-env:UserInstallation={prof.as_uri()}", "--headless", "--invisible", "--nologo",
               "--norestore", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(dest_dir), str(src)]
        env = dict(os.environ, HOME=tmp)
        try:
            subprocess.run(cmd, capture_output=True, timeout=timeout, check=False, env=env, **_NO_WINDOW)
        except (subprocess.TimeoutExpired, OSError) as e:
            return None, f"LibreOffice failed: {e}"
    out = dest_dir / (src.stem + ".xlsx")
    return (out, None) if out.exists() else (None, "LibreOffice did not produce a file")


# ---------- public ----------

def recalculated_copy(path, pref: str = "auto", soffice_custom: str = "", timeout: float = 120) -> dict:
    """Makes a recalculated copy of `path`.

    Returns {"path": Path|None, "engine": "excel"|"libreoffice"|None, "notes": [...], "tmpdir": Path|None}.
    The caller deletes tmpdir when done (see `cleanup`).
    """
    path = Path(path)
    notes = []
    for engine in plan(pref, soffice_custom):
        if engine == "excel":
            base = _mac_scratch_dir() if sys.platform == "darwin" else Path(tempfile.gettempdir())
            tmpdir = base / f"ea-{uuid.uuid4().hex[:10]}"
            tmpdir.mkdir(parents=True)
            copy = tmpdir / (f"calc-{uuid.uuid4().hex[:8]}" + path.suffix.lower())
            shutil.copy2(path, copy)
            t0 = time.time()
            err = _excel(copy, timeout)
            if err is None:
                return {"path": copy, "engine": "excel", "notes": notes + [f"Recalculated in Microsoft Excel in {time.time() - t0:.1f} s"], "tmpdir": tmpdir}
            notes.append(err)
            shutil.rmtree(tmpdir, ignore_errors=True)
        else:
            tmpdir = Path(tempfile.mkdtemp(prefix="ea-lo-"))
            src = tmpdir / ("src" + path.suffix.lower())
            shutil.copy2(path, src)
            out_dir = tmpdir / "out"
            out_dir.mkdir()
            out, err = _libreoffice(src, out_dir, checker.find_soffice(soffice_custom), timeout)
            if out:
                return {"path": out, "engine": "libreoffice", "notes": notes + ["Recalculated in LibreOffice"], "tmpdir": tmpdir}
            notes.append(err)
            shutil.rmtree(tmpdir, ignore_errors=True)
    if pref == "off":
        notes.append("Recalculation is turned off")
    elif not notes:
        notes.append("Neither Microsoft Excel nor LibreOffice was found, so formula results could not be computed")
    return {"path": None, "engine": None, "notes": notes, "tmpdir": None}


def cleanup(result: dict) -> None:
    if result.get("tmpdir"):
        shutil.rmtree(result["tmpdir"], ignore_errors=True)


def self_test(pref: str = "auto", soffice_custom: str = "") -> dict:
    """Recalculates a tiny workbook: =SUM(1,2) must come back as 3. Used by Settings → Test."""
    from openpyxl import Workbook, load_workbook
    with tempfile.TemporaryDirectory() as tmp:
        p = Path(tmp) / "test.xlsx"
        wb = Workbook()
        wb.active["A1"] = 1
        wb.active["A2"] = 2
        wb.active["A3"] = "=SUM(A1:A2)"
        wb.save(p)
        r = recalculated_copy(p, pref, soffice_custom, timeout=90)
        try:
            if not r["path"]:
                return {"ok": False, "engine": None, "message": "; ".join(r["notes"])}
            v = load_workbook(r["path"], data_only=True).active["A3"].value
            good = v == 3
            return {"ok": good, "engine": r["engine"],
                    "message": f"{r['notes'][-1]}. Test formula =SUM(1,2) gave {v!r}." if good else f"Test formula gave {v!r} instead of 3."}
        finally:
            cleanup(r)
