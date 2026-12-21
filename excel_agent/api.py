"""The bridge the window's JavaScript calls (window.pywebview.api.*).

Every method returns plain JSON-able data. Errors come back as
{"ok": False, "error": "..."} so the UI can show them.
"""
from __future__ import annotations

import functools
import json
import platform
import re
import sys
import time
from pathlib import Path

from . import __version__, actions, autostart, config, dashboard, engine as eng, inbox, intent, llm, recalc


def safe(fn):
    @functools.wraps(fn)
    def wrap(*a, **kw):
        try:
            r = fn(*a, **kw)
            if isinstance(r, dict) and "ok" not in r:
                r = {"ok": True, **r}
            return r if r is not None else {"ok": True}
        except Exception as e:  # noqa: BLE001
            return {"ok": False, "error": str(e)}
    return wrap


class Api:
    def __init__(self, settings: config.Settings, engine: eng.Engine):
        self._s = settings
        self._e = engine
        self._window = None
        self._recent: dict = {}  # job fingerprint -> job name, to catch the same job sent twice

    # ---------- duplicate protection ----------
    @staticmethod
    def _fingerprint(kind: str, text: str, files: list) -> str:
        import hashlib
        h = hashlib.sha256((kind + "\0" + (text or "").strip()).encode("utf-8"))
        for f in files:
            if f.get("b64"):
                h.update(b"\0b64" + hashlib.sha256(f["b64"].encode("ascii", "ignore")).digest())
                h.update((f.get("name") or "").encode("utf-8"))
            elif f.get("path"):
                p = Path(f["path"])
                st = p.stat() if p.exists() else None
                h.update(f"\0{p.resolve()}|{st.st_size if st else 0}|{int(st.st_mtime) if st else 0}".encode("utf-8"))
        return h.hexdigest()

    def _still_pending(self, name: str) -> bool:
        if (self._e.current or {}).get("job") == name:
            return True
        ib = self._s.folder("inbox")
        return (ib / name).exists() or any(ib.glob(f"{name}.*"))

    def _duplicate(self, fp: str):
        name = self._recent.get(fp)
        if name and self._still_pending(name):
            state = "running now" if (self._e.current or {}).get("job") == name else "waiting in the inbox"
            return {"ok": False, "duplicate": True, "job": name,
                    "error": f"This exact job is already {state} (“{name}”). Press Send again to add it a second time."}
        return None

    def _queued(self, res: dict, fp: str, run_now: bool) -> dict:
        self._recent[fp] = res["name"]
        self._e.trusted.add(res["name"])
        res["queued"] = False
        if run_now:
            r = self._e.run_now()
            res["queued"] = bool(r.get("queued"))
        return res

    def set_window(self, w):
        self._window = w

    # ---------- start-up ----------
    @safe
    def bootstrap(self):
        import logging
        logging.getLogger("excel_agent").info("page asked for bootstrap")
        s = self._s.get()
        return {
            "version": __version__,
            "platform": sys.platform,
            "os": platform.platform(terse=True),
            "settings": s,
            "providers": config.PROVIDERS,
            "presets": config.CUSTOM_PRESETS,
            "keys": {p: self._key_info(p) for p in config.PROVIDERS},
            "config_dir": str(config.config_dir()),
            "autostart_supported": autostart.supported(),
            "libreoffice": eng.checker.find_soffice(s["checks"]["libreoffice_path"]) or "",
            "excel": recalc.excel_available(),
        }

    def _key_info(self, provider):
        ai = {**self._s.get()["ai"], "provider": provider, "key_source": "keychain", "auth": "bearer"}
        k = config.get_api_key(ai)
        return {"set": bool(k), "masked": config.mask(k)}

    # ---------- live status ----------
    @safe
    def status(self, since_log: float = 0, since_event: int = 0):
        st = self._e.state()
        with self._e.lock:
            logs = [l for l in self._e.log_lines if l["t"] > since_log]
            events = [e for e in self._e.events if e["id"] > since_event]
        a = self._s.get()["automation"]
        try:
            found = inbox.scan(self._s.folder("inbox"), int(a["ready_seconds"]))
            queue = [{"name": j["name"], "kind": j["kind"], "state": "ready"} for j in found["ready"]] + \
                    [{"name": j["name"], "kind": j["kind"], "state": "copying"} for j in found["waiting"]] + \
                    [{"name": n, "kind": "not a job", "state": "ignored"} for n in found["unrecognised"]]
        except OSError as e:
            queue = []
            st["last_error"] = st["last_error"] or f"Workspace not reachable: {e}"
        return {**st, "logs": logs, "events": events, "queue": queue, "now": time.time()}

    # ---------- settings ----------
    @safe
    def save_settings(self, data: dict):
        data = json.loads(json.dumps(data))  # plain copy
        ai = data["ai"]
        ai["base_url"] = (ai.get("base_url") or "").strip()
        if ai["base_url"] and not re.match(r"^https?://", ai["base_url"]):
            raise ValueError("The API base URL must start with https:// (or http:// for a local server).")
        if (ai.get("extra_headers") or "").strip():
            try:
                if not isinstance(json.loads(ai["extra_headers"]), dict):
                    raise ValueError
            except ValueError:
                raise ValueError('Extra headers must be a JSON object, e.g. {"HTTP-Referer": "https://example.com"}') from None
        a = data["automation"]
        a["interval_minutes"] = min(1440, max(1, float(a["interval_minutes"])))
        a["start_hour"] = min(23, max(0, int(a["start_hour"])))
        a["end_hour"] = min(23, max(0, int(a["end_hour"])))
        a["ready_seconds"] = min(3600, max(5, int(a["ready_seconds"])))
        a["max_attempts"] = min(10, max(1, int(a["max_attempts"])))
        a["script_timeout"] = min(3600, max(30, int(a["script_timeout"])))
        ws = data["workspace"]
        for k in ("inbox", "outbox", "archive", "failed", "logs"):
            ws[k] = inbox.safe_name(ws[k] or k)
        if len({ws[k] for k in ("inbox", "outbox", "archive", "failed", "logs")}) < 5:
            raise ValueError("The inbox, outbox, archive, failed and logs folders need different names.")
        data["recurring"] = [r for r in data.get("recurring", []) if (r.get("pattern") or "").strip()]
        before = self._s.get()
        saved = self._s.save(data)
        self._s.ensure_workspace()
        if before["automation"]["interval_minutes"] != a["interval_minutes"] or before["automation"]["auto_run"] != a["auto_run"]:
            self._e.reschedule()
        msg = ""
        if autostart.supported() and a.get("start_at_login") != autostart.is_enabled():
            msg = autostart.set_enabled(bool(a.get("start_at_login")))
        return {"settings": saved, "note": "" if msg in ("", "ok") else msg}

    @safe
    def switch_model(self, model: str):
        """Saves a new model name, clears the error and runs the inbox again."""
        model = (model or "").strip()
        if not model:
            raise ValueError("No model name given.")
        data = self._s.get()
        data["ai"]["model"] = model
        saved = self._s.save(data)
        self._e.last_error, self._e.last_error_fix = "", None
        self._e.log(f"Model changed to {model}.")
        self._e.run_now()
        return {"settings": saved}

    @safe
    def reset_settings(self):
        return {"settings": self._s.reset()}

    @safe
    def set_api_key(self, provider: str, key: str):
        if provider not in config.PROVIDERS:
            raise ValueError("unknown provider")
        where = config.set_api_key(provider, (key or "").strip())
        return {"where": where, **self._key_info(provider)}

    @safe
    def test_connection(self, ai: dict, key: str = ""):
        ai = dict(ai)
        if key:
            ai["_key"] = key.strip()
        return llm.test_connection(ai)

    @safe
    def list_models(self, ai: dict, key: str = ""):
        ai = dict(ai)
        if key:
            ai["_key"] = key.strip()
        return {"models": llm.list_models(ai)}

    @safe
    def quick_actions(self):
        return {"actions": actions.CATALOGUE}

    @safe
    def inspect_columns(self, files: list):
        """Column names of staged files (paths or base64), for the quick-action pickers."""
        import base64
        import tempfile
        tmp = Path(tempfile.mkdtemp(prefix="ea-inspect-"))
        try:
            paths = []
            for f in files:
                if f.get("path"):
                    paths.append(Path(f["path"]))
                elif f.get("b64"):
                    p = tmp / inbox.safe_name(f.get("name") or "file.xlsx")
                    p.write_bytes(base64.b64decode(f["b64"]))
                    paths.append(p)
            return actions.columns_of(paths)
        finally:
            import shutil
            shutil.rmtree(tmp, ignore_errors=True)

    @safe
    def add_quick_job(self, action: str, params: dict, files: list, job_name: str = "", run_now: bool = True, force: bool = False):
        if action not in actions.BY_ID:
            raise ValueError("Unknown quick action.")
        a = actions.BY_ID[action]
        if len(files) < a.get("min_files", 1):
            raise ValueError(f"{a['label']} needs at least {a.get('min_files', 1)} file(s).")
        if a.get("max_files") and len(files) > a["max_files"]:
            raise ValueError(f"{a['label']} works on {a['max_files']} file(s) at a time.")
        for p in a["params"]:
            if p.get("required") and not params.get(p["id"]):
                raise ValueError(f"Choose “{p['label']}”.")
        text = f"#action: {action}\n{json.dumps(params, ensure_ascii=False, sort_keys=True)}"
        fp = self._fingerprint("quick", text, files)
        dup = None if force else self._duplicate(fp)
        if dup:
            return dup
        name = job_name or (Path(files[0].get("name") or files[0]["path"]).stem + f" - {a['label'].lower()}")
        res = inbox.add_job(self._s.folder("inbox"), files, text, name if len(files) > 1 or job_name else "")
        self._e.log(f"Added quick action to inbox: {a['label']} on {res['name']}")
        return self._queued(res, fp, run_now)

    @safe
    def check_request(self, text: str):
        """Up-front check for instructions-only jobs (no AI call). The verdict is under
        "spreadsheet" because "ok" means "the call worked" in this bridge."""
        v = intent.check(text)
        return {"spreadsheet": v["ok"], "reason": v["reason"], "examples": v["examples"]}

    @safe
    def recalc_status(self):
        c = self._s.get()["checks"]
        return recalc.detect(c["libreoffice_path"])

    @safe
    def test_recalc(self, engine_pref: str = "auto", soffice: str = ""):
        return recalc.self_test(engine_pref, soffice)

    # ---------- dialogs ----------
    @safe
    def choose_folder(self, start: str = ""):
        import webview
        r = self._window.create_file_dialog(webview.FileDialog.FOLDER, directory=start or str(Path.home()))
        return {"path": (r[0] if r else "")}

    @safe
    def choose_file(self):
        import webview
        r = self._window.create_file_dialog(webview.FileDialog.OPEN)
        return {"path": (r[0] if r else "")}

    @safe
    def pick_spreadsheets(self):
        import webview
        types = ("Spreadsheets (*.xlsx;*.xlsm;*.xls;*.csv;*.tsv;*.ods)", "All files (*.*)")
        r = self._window.create_file_dialog(webview.FileDialog.OPEN, allow_multiple=True, file_types=types)
        return {"files": [{"path": p, "name": Path(p).name, "size": Path(p).stat().st_size} for p in (r or [])]}

    # ---------- jobs ----------
    @safe
    def add_job(self, files: list, instructions: str = "", job_name: str = "", run_now: bool = True, mode: str = "auto",
                force: bool = False):
        if mode == "edit":
            if len(files) != 1 or not (files[0].get("name") or files[0].get("path", "")).lower().endswith((".xlsx", ".xlsm")):
                raise ValueError("Edit-in-place works on exactly one .xlsx or .xlsm file.")
            if not instructions.strip():
                raise ValueError("Say what to change in the workbook.")
        if mode in ("edit", "build") and instructions.strip():
            instructions = f"#mode: {mode}\n{instructions}"
        fp = self._fingerprint("ai", instructions, files)
        dup = None if force else self._duplicate(fp)
        if dup:
            return dup
        res = inbox.add_job(self._s.folder("inbox"), files, instructions, job_name)
        self._e.log(f"Added to inbox: {res['name']} ({', '.join(res['files'])})")
        return self._queued(res, fp, run_now)

    @safe
    def run_now(self):
        return self._e.run_now()

    @safe
    def stop(self):
        self._e.stop()
        return {}

    @safe
    def jobs(self):
        return {"jobs": self._e.jobs(), "log": self._e.read_log()[:200]}

    @safe
    def job_detail(self, job_id: str):
        return self._e.job_detail(job_id)

    @safe
    def dashboard(self):
        return dashboard.build(self._s.folder("outbox"))

    # ---------- files ----------
    def _inside_workspace(self, path: str) -> Path:
        p = Path(path).expanduser().resolve()
        root = Path(self._s.get()["workspace"]["root"]).expanduser().resolve()
        if p != root and root not in p.parents:
            raise ValueError("Only files in the Excel Agent workspace can be opened from here.")
        return p

    @safe
    def open_path(self, path: str):
        eng.open_path(self._inside_workspace(path))
        return {}

    @safe
    def reveal(self, path: str):
        eng.reveal_path(self._inside_workspace(path))
        return {}

    @safe
    def open_folder(self, which: str):
        if which == "config":
            eng.open_path(config.config_dir())
            return {}
        if which == "root":
            p = Path(self._s.get()["workspace"]["root"]).expanduser()
        else:
            p = self._s.folder(which)
        p.mkdir(parents=True, exist_ok=True)
        eng.open_path(p)
        return {}
