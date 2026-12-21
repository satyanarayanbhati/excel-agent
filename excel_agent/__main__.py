import os
import sys
import time
import traceback
from pathlib import Path


def _log_dir() -> Path:
    """Where start-up logs go: the settings folder (no imports that could fail)."""
    if sys.platform == "win32":
        base = Path(os.environ.get("APPDATA") or (Path.home() / "AppData" / "Roaming"))
    elif sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    else:
        base = Path(os.environ.get("XDG_CONFIG_HOME") or (Path.home() / ".config"))
    d = base / "ExcelAgent"
    try:
        d.mkdir(parents=True, exist_ok=True)
    except OSError:
        d = Path.home()
    return d


def _capture_output():
    """A windowed app has no console: send print/logging output to a log file instead of nowhere."""
    if sys.stdout is None or sys.stderr is None or getattr(sys, "frozen", False):
        try:
            f = open(_log_dir() / "app.log", "a", encoding="utf-8", buffering=1)
            f.write(f"\n=== Excel Agent starting {time.strftime('%Y-%m-%d %H:%M:%S')} ({sys.platform}) ===\n")
            if sys.stdout is None or getattr(sys, "frozen", False):
                sys.stdout = f
            if sys.stderr is None or getattr(sys, "frozen", False):
                sys.stderr = f
        except OSError:
            pass
    try:
        import logging
        logging.basicConfig(level=logging.INFO, stream=sys.stderr,
                            format="%(asctime)s %(levelname)s %(name)s: %(message)s")
    except Exception:  # noqa: BLE001
        pass


def _report_crash(exc: BaseException):
    """Write the error to crash.log and show it, instead of the app vanishing without a word."""
    text = "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))
    path = _log_dir() / "crash.log"
    try:
        with open(path, "a", encoding="utf-8") as f:
            f.write(f"\n=== {time.strftime('%Y-%m-%d %H:%M:%S')} ===\n{text}")
    except OSError:
        pass
    short = f"{type(exc).__name__}: {exc}"[:600]
    msg = (f"Excel Agent could not start.\n\n{short}\n\nThe full error is saved in:\n{path}\n\n"
           "Please send that file (or a screenshot of this message) so it can be fixed.")
    try:
        if sys.platform == "win32":
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, msg, "Excel Agent", 0x10)
        elif sys.platform == "darwin":
            import subprocess
            safe = msg.replace("\\", "\\\\").replace('"', '\\"')
            subprocess.run(["osascript", "-e", f'display alert "Excel Agent" message "{safe}" as critical'],
                           capture_output=True, timeout=120)
    except Exception:  # noqa: BLE001
        pass


def run():
    # The packaged app runs AI scripts by starting a copy of itself with --run-script.
    if len(sys.argv) >= 3 and sys.argv[1] == "--run-script":
        from excel_agent import runner
        sys.exit(runner.main(sys.argv[2]))
    _capture_output()
    try:
        from excel_agent import app
        app.main()
    except SystemExit:
        raise
    except BaseException as e:  # noqa: BLE001
        _report_crash(e)
        sys.exit(1)


if __name__ == "__main__":
    run()
