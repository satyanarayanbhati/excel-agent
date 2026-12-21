"""Opens the Excel Agent window."""
from __future__ import annotations

import os
import sys
from pathlib import Path

import webview

from . import config
from .api import Api
from .engine import Engine


def resource(*parts) -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent))
    return base.joinpath(*parts)


def main():
    settings = config.Settings()
    try:
        settings.ensure_workspace()
    except OSError:
        pass  # shown in the UI; the user can pick another folder in Settings
    engine = Engine(settings)
    api = Api(settings, engine)
    window = webview.create_window(
        config.APP_NAME,
        url=str(resource("ui", "index.html")),
        js_api=api,
        width=1220,
        height=820,
        min_size=(900, 620),
        background_color="#FFFFFF",
        text_select=True,
    )
    api.set_window(window)
    window.events.closing += lambda: engine.shutdown()
    if os.environ.get("EXCEL_AGENT_SELFTEST"):
        _say(f"SELFTEST window created on {sys.platform}; starting the GUI")
    def on_start():
        engine.start()
        if os.environ.get("EXCEL_AGENT_SELFTEST"):
            _selftest(window)

    webview.start(
        func=on_start,
        debug=bool(os.environ.get("EXCEL_AGENT_DEBUG")),
        private_mode=True,  # no web cache between launches, so an updated app never shows an old page
        # Windows only takes .ico icons here (a .png throws before the window appears); with no
        # icon it uses the .exe's own icon, which is the app icon.
        icon=None if sys.platform == "win32" else str(resource("assets", "icon.png")),
    )


def _say(line: str):
    """Self-test output: stdout, plus EXCEL_AGENT_SELFTEST_OUT (the packaged app has no console)."""
    print(line, flush=True)
    out = os.environ.get("EXCEL_AGENT_SELFTEST_OUT")
    if out:
        with open(out, "a", encoding="utf-8") as f:
            f.write(line + "\n")


def _selftest(window):
    """Started with EXCEL_AGENT_SELFTEST=1: waits for the page to finish starting (up to 45 s),
    reports what it shows and any script errors, then closes."""
    import json
    import time

    t0 = time.time()
    try:
        while True:
            time.sleep(1)
            d = window.evaluate_js("JSON.stringify({diag: window.__diag || null, about: (document.querySelector('#about') || {}).textContent || '',"
                                   " hasBridge: !!(window.pywebview && window.pywebview.api),"
                                   " fns: window.pywebview && window.pywebview.api ? Object.keys(window.pywebview.api).length : 0})")
            d = json.loads(d) if isinstance(d, str) else (d or {})
            if d.get("about") or time.time() - t0 > 45:
                _say(f"SELFTEST waited {time.time() - t0:.0f}s; diagnostics {json.dumps(d)[:1500]}")
                break
        _selftest_check(window, json)
    except Exception as e:  # noqa: BLE001
        _say(f"SELFTEST FAILED {type(e).__name__}: {e}")
    finally:
        window.destroy()


def _selftest_check(window, json):
    r = window.evaluate_js(
        "JSON.stringify({about: document.querySelector('#about').textContent,"
        " state: document.querySelector('#agentState').textContent,"
        " providers: document.querySelectorAll('#provSeg button').length,"
        " quickActions: document.querySelectorAll('#qaChips .qa-card').length,"
        " helpSections: document.querySelectorAll('.hsec').length,"
        " helpStyled: getComputedStyle(document.querySelector('.flow')).display,"
        " font: document.fonts.check('16px Outfit'), accent: getComputedStyle(document.documentElement).getPropertyValue('--accent').trim(),"
        " model: document.querySelector('#sModel').textContent, clock: document.querySelector('#clock').textContent,"
        " search: (() => { const i = document.querySelector('#helpSearch'); i.value = '429';"
        "   i.dispatchEvent(new Event('input')); const n = [...document.querySelectorAll('.hsec')].filter(s => !s.hidden).length;"
        "   i.value = ''; i.dispatchEvent(new Event('input')); return n; })()})")
    _say("SELFTEST " + (r if isinstance(r, str) else json.dumps(r)))


if __name__ == "__main__":
    main()
