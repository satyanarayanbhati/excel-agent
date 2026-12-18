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
    def on_start():
        engine.start()
        if os.environ.get("EXCEL_AGENT_SELFTEST"):
            _selftest(window)

    webview.start(
        func=on_start,
        debug=bool(os.environ.get("EXCEL_AGENT_DEBUG")),
        private_mode=True,  # no web cache between launches, so an updated app never shows an old page
        icon=str(resource("assets", "icon.png")),
    )


def _selftest(window):
    """Started with EXCEL_AGENT_SELFTEST=1: checks the page booted, prints the result, closes."""
    import json
    import time

    time.sleep(6)
    try:
        _selftest_check(window, json)
    except Exception as e:  # noqa: BLE001
        print("SELFTEST FAILED", e, flush=True)
    finally:
        window.destroy()


def _selftest_check(window, json):
    r = window.evaluate_js(
        "JSON.stringify({about: document.querySelector('#about').textContent,"
        " state: document.querySelector('#agentState').textContent,"
        " providers: document.querySelectorAll('#provSeg button').length,"

        " helpSections: document.querySelectorAll('.hsec').length,"
        " helpStyled: getComputedStyle(document.querySelector('.flow')).display,"
        " font: document.fonts.check('16px Outfit'), accent: getComputedStyle(document.documentElement).getPropertyValue('--accent').trim(),"
        " model: document.querySelector('#sModel').textContent, clock: document.querySelector('#clock').textContent,"
        " search: (() => { const i = document.querySelector('#helpSearch'); i.value = '429';"
        "   i.dispatchEvent(new Event('input')); const n = [...document.querySelectorAll('.hsec')].filter(s => !s.hidden).length;"
        "   i.value = ''; i.dispatchEvent(new Event('input')); return n; })()})")
    print("SELFTEST", r if isinstance(r, str) else json.dumps(r), flush=True)


if __name__ == "__main__":
    main()
