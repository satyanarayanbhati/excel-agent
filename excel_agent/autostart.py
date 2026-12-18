"""Start the app when the user logs in (only for the packaged app)."""
from __future__ import annotations

import os
import plistlib
import sys
from pathlib import Path

LABEL = "com.excelagent.app"


def supported() -> bool:
    return getattr(sys, "frozen", False) and sys.platform in ("darwin", "win32")


def _mac_plist() -> Path:
    return Path.home() / "Library" / "LaunchAgents" / f"{LABEL}.plist"


def _win_cmd() -> Path:
    return Path(os.environ.get("APPDATA", "")) / "Microsoft" / "Windows" / "Start Menu" / "Programs" / "Startup" / "Excel Agent.cmd"


def _mac_app_bundle() -> str | None:
    p = Path(sys.executable).resolve()
    for parent in p.parents:
        if parent.suffix == ".app":
            return str(parent)
    return None


def is_enabled() -> bool:
    if sys.platform == "darwin":
        return _mac_plist().exists()
    if sys.platform == "win32":
        return _win_cmd().exists()
    return False


def set_enabled(on: bool) -> str:
    if not supported():
        return "Start at login works only in the installed app."
    if sys.platform == "darwin":
        p = _mac_plist()
        if on:
            app = _mac_app_bundle()
            if not app:
                return "Could not find the .app bundle."
            p.parent.mkdir(parents=True, exist_ok=True)
            with open(p, "wb") as f:
                plistlib.dump({"Label": LABEL, "ProgramArguments": ["/usr/bin/open", "-g", app], "RunAtLoad": True}, f)
        elif p.exists():
            p.unlink()
        return "ok"
    p = _win_cmd()
    if on:
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(f'@echo off\r\nstart "" "{sys.executable}"\r\n', encoding="utf-8")
    elif p.exists():
        p.unlink()
    return "ok"
