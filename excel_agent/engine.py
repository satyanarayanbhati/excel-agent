"""The job engine: scan the inbox, have the AI write a script, run it, check, retry, file the results.

One Engine lives for the app's lifetime. A background thread checks the inbox on
the schedule from Settings; the UI can also start a run, stop it, and read the
engine's state and log at any time.
"""
from __future__ import annotations

import collections
import datetime as dt
import json
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path

from . import actions, checker, config, editor, inbox, intent, llm, profiler, prompts

LOG_RE = re.compile(r"^- (\S+) (\S+) \| (.+?) \| (.+?) \| (.*)$")
CODE_RE = re.compile(r"```(?:python|py)?\s*\n(.*?)```", re.S)


class Stop(Exception):
    pass


class Engine:
    def __init__(self, settings: config.Settings):
        self.settings = settings
        self.lock = threading.Lock()
        self.log_lines: collections.deque = collections.deque(maxlen=800)
        self.events: collections.deque = collections.deque(maxlen=50)  # toasts for the UI
        self.event_seq = 0
        self.running = False
        self.current = None  # {"job", "step", "attempt", "started"}
        self.last_run = None
        self.last_error = ""
        self.last_error_fix = None
        self.next_run = time.time() + 10
        self._stop = threading.Event()
        self._again = threading.Event()   # a job arrived while a run was going: do another pass
        self.trusted: set = set()         # names of jobs the app wrote itself (ready at once)
        self._proc = None
        self._wake = threading.Event()
        self._quit = False
        self.thread = threading.Thread(target=self._loop, daemon=True, name="excel-agent-scheduler")

    # ---------- public ----------
    def start(self):
        self.thread.start()

    def shutdown(self):
        self._quit = True
        self.stop()
        self._wake.set()

    def run_now(self) -> dict:
        if self.running:
            self._again.set()
            return {"ok": True, "queued": True,
                    "message": "The agent is busy; your job starts as soon as the current one finishes."}
        threading.Thread(target=self.run_once, kwargs={"manual": True}, daemon=True).start()
        return {"ok": True}

    def stop(self):
        self._stop.set()
        p = self._proc
        if p and p.poll() is None:
            try:
                p.kill()
            except OSError:
                pass

    def reschedule(self):
        a = self.settings.get()["automation"]
        self.next_run = time.time() + max(1, float(a["interval_minutes"])) * 60
        self._wake.set()

    def state(self) -> dict:
        s = self.settings.get()
        a = s["automation"]
        return {
            "running": self.running,
            "current": self.current,
            "last_run": self.last_run,
            "last_error": self.last_error,
            "last_error_fix": self.last_error_fix,
            "next_run": self.next_run if a["auto_run"] else None,
            "in_hours": self._in_hours(a),
            "event_seq": self.event_seq,
        }

    def log(self, msg: str, level: str = "info"):
        line = {"t": time.time(), "level": level, "msg": str(msg)}
        with self.lock:
            self.log_lines.append(line)

    def event(self, kind: str, text: str, folder: str = ""):
        with self.lock:
            self.event_seq += 1
            self.events.append({"id": self.event_seq, "kind": kind, "text": text, "folder": folder})

    # ---------- scheduler ----------
    @staticmethod
    def _in_hours(a: dict) -> bool:
        if not a.get("active_hours"):
            return True
        h = dt.datetime.now().hour
        s, e = int(a["start_hour"]), int(a["end_hour"])
        return s <= h <= e if s <= e else (h >= s or h <= e)

    def _loop(self):
        while not self._quit:
            self._wake.wait(timeout=1.0)
            self._wake.clear()
            if self._quit:
                return
            a = self.settings.get()["automation"]
            if not a["auto_run"] or self.running or time.time() < self.next_run:
                continue
            self.next_run = time.time() + max(1, float(a["interval_minutes"])) * 60
            if self._in_hours(a):
                try:
                    self.run_once()
                except Exception as e:  # noqa: BLE001
                    self.log(f"Run failed: {e}", "error")

    # ---------- a run ----------
    def run_once(self, manual: bool = False):
        with self.lock:
            if self.running:
                return
            self.running = True
        self._stop.clear()
        s = self.settings.get()
        done, failed = [], []
        try:
            self.settings.ensure_workspace()
            ready_s = 3 if manual else int(s["automation"]["ready_seconds"])
            seen = set()
            for pass_no in range(50):  # keep going while jobs arrive during the run
                self._again.clear()
                found = inbox.scan(self.settings.folder("inbox"), ready_s, self.trusted)
                found["ready"] = [j for j in found["ready"] if j["name"] not in seen]
                if found["unrecognised"] and pass_no == 0:
                    self.log("Not a job (ignored): " + ", ".join(found["unrecognised"]), "warn")
                if found["waiting"] and pass_no == 0:
                    self.log("Still copying, next time: " + ", ".join(j["name"] for j in found["waiting"]))
                if not found["ready"]:
                    if manual and pass_no == 0:
                        self.log("Inbox empty: nothing to do.")
                    break
                if not self._run_jobs(found["ready"], s, done, failed, seen):
                    break  # stopped, or the AI provider failed
                if not self._again.is_set():
                    break
                self.log("More jobs arrived during the run; continuing.")
            if done or failed:
                self._write_latest(done, failed)
        finally:
            self.running = False
            self.current = None
            self.last_run = time.time()
            # a job added in the moment between the last check and here still gets run
            if self._again.is_set() and not self._stop.is_set() and not self._quit:
                self._again.clear()
                threading.Thread(target=self.run_once, kwargs={"manual": True}, daemon=True).start()

    def _run_jobs(self, jobs, s, done, failed, seen) -> bool:
        """Runs jobs in order. Returns False when the run should stop."""
        self.last_error = ""
        self.last_error_fix = None
        self.log(f"Found {len(jobs)} job(s): " + ", ".join(j["name"] for j in jobs))
        for job in jobs:
            seen.add(job["name"])
            self.trusted.discard(job["name"])
            if self._stop.is_set():
                self.log("Stopped before the next job.", "warn")
                return False
            try:
                res = self.process(job, s)
            except llm.LLMError as e:
                # A provider or key problem is not the job's fault: leave it in the inbox.
                self.last_error = str(e)
                self.last_error_fix = getattr(e, "fix", None)
                self.log(f"{job['name']}: AI provider error, job left in the inbox: {e}", "error")
                self.event("error", f"AI provider error: {e}")
                return False
            except Stop:
                self.log(f"{job['name']}: stopped; job left in the inbox.", "warn")
                return False
            (done if res["status"] == "done" else failed).append(res)
        return True

    def _set(self, **kw):
        if self.current is None:
            self.current = {}
        if "step" in kw and kw["step"] != self.current.get("step"):
            kw["step_started"] = time.time()
        self.current.update(kw)

    def _check_stop(self):
        if self._stop.is_set():
            raise Stop()

    def process(self, job: dict, s: dict) -> dict:
        today = dt.date.today().isoformat()
        name = inbox.safe_name(job["name"])
        self._set(job=job["name"], step="reading inputs", attempt=0, started=time.time())
        self.log(f"▶ {job['name']} ({job['kind']})")

        request = ""
        for rf in job["request_files"]:
            try:
                request += Path(rf).read_text(encoding="utf-8", errors="replace").strip() + "\n"
            except OSError as e:
                self.log(f"Could not read {rf}: {e}", "warn")
        try:
            quick = actions.parse_request(request)
        except actions.ActionError as e:
            return self._finish_failed(job, today, str(e), None, s)
        if quick:
            return self.process_action(job, quick[0], quick[1], s, today, name)
        if job["kind"] == "request-only":
            verdict = intent.check(request)
            if not verdict["ok"]:
                return self._skip_not_spreadsheet(job, request, verdict, today)
        mode, request = editor.decide_mode(job, request, s["modes"]["default"])
        self.log(f"  mode: {'edit the workbook in place (tools)' if mode == 'edit' else 'build with a Python script'}")
        if mode == "edit":
            return self.process_edit(job, request, s, today, name)
        rules = inbox.match_recurring(job["name"], s["recurring"])
        priv = s["privacy"]
        rows = int(priv["sample_rows"]) if priv["send_sample_rows"] else 0
        profiles = ""
        for sh in job["sheets"]:
            try:
                profiles += profiler.profile(sh, rows)[:12000] + "\n"
            except Exception as e:  # noqa: BLE001
                profiles += f"# {Path(sh).name}\n! could not profile: {e}\n"

        out_final = inbox.unique_path(self.settings.folder("outbox") / f"{today}_{name}")
        tmp_root = Path(tempfile.mkdtemp(prefix="excel-agent-"))
        agent_dir = tmp_root / "_agent"
        agent_dir.mkdir()
        transcript = []
        messages = [
            {"role": "system", "content": prompts.system_prompt(s["preferences"])},
            {"role": "user", "content": prompts.job_prompt(job, request, profiles, rules, today)},
        ]
        attempts = max(1, int(s["automation"]["max_attempts"]))
        last_problems = ""
        try:
            for n in range(1, attempts + 1):
                self._check_stop()
                self._set(step="asking the AI for a script", attempt=n)
                self.log(f"  attempt {n}/{attempts}: asking {s['ai']['model']}…")
                r = llm.chat(s["ai"], messages, log=lambda m: self.log("  " + m, "warn"))
                usage = r.get("usage") or {}
                self.log(f"  got an answer ({usage.get('prompt_tokens', '?')} in / {usage.get('completion_tokens', '?')} out tokens)")
                messages.append({"role": "assistant", "content": r["text"]})
                transcript.append({"attempt": n, "usage": usage})
                m = CODE_RE.findall(r["text"])
                if not m:
                    last_problems = "Your answer had no ```python code block."
                    messages.append({"role": "user", "content": prompts.fix_prompt(last_problems)})
                    self.log("  no code block in the answer; asking again", "warn")
                    continue
                code = max(m, key=len)
                script = agent_dir / f"script_{n}.py"
                script.write_text(code, encoding="utf-8")

                self._check_stop()
                self._set(step="running the script")
                stage = tmp_root / f"attempt_{n}"
                out_dir, work_dir = stage / "out", stage / "work"
                out_dir.mkdir(parents=True)
                work_dir.mkdir()
                run = self._run_script(script, job, request, out_dir, work_dir, today, s)
                (agent_dir / f"run_{n}.log").write_text(
                    f"exit code: {run['code']}\n--- stdout ---\n{run['stdout']}\n--- stderr ---\n{run['stderr']}",
                    encoding="utf-8")
                self._check_stop()
                self._set(step="checking the output")
                problems, checks = self._evaluate(run, out_dir, s)
                transcript[-1]["checks"] = checks
                if not problems:
                    summary = self._summary(run["stdout"], out_dir)
                    self._finish_ok(job, out_dir, out_final, agent_dir, today, summary, s, transcript)
                    self.log(f"✔ {job['name']}: {summary}", "ok")
                    self.event("done", f"{job['name']} is done: {summary}", str(out_final))
                    if s["automation"]["open_outbox_when_done"]:
                        open_path(out_final)
                    return {"name": job["name"], "status": "done", "folder": str(out_final), "summary": summary}
                last_problems = problems
                self.log("  problems: " + problems.splitlines()[0][:200], "warn")
                messages.append({"role": "user", "content": prompts.fix_prompt(problems)})
            # out of attempts
            return self._finish_failed(job, today, last_problems, agent_dir, s)
        finally:
            shutil.rmtree(tmp_root, ignore_errors=True)

    def process_action(self, job: dict, action: str, params: dict, s: dict, today: str, name: str) -> dict:
        """A quick action: done on this computer in seconds, no AI call."""
        label = actions.BY_ID[action]["label"]
        self._set(step=f"quick action: {label}")
        self.log(f"  quick action: {label} (on this computer, no AI)")
        out_final = inbox.unique_path(self.settings.folder("outbox") / f"{today}_{name}")
        tmp_root = Path(tempfile.mkdtemp(prefix="excel-agent-action-"))
        try:
            stage = tmp_root / "out"
            t0 = time.time()
            try:
                res = actions.run(action, params, job["sheets"], stage, s["preferences"], job["name"])
            except actions.ActionError as e:
                return self._finish_failed(job, today, str(e), None, s)
            except Exception as e:  # noqa: BLE001
                return self._finish_failed(job, today, f"{label} could not read or write the files: {type(e).__name__}: {e}", None, s)
            checks = []
            for f in res["files"]:
                if f.suffix.lower() in (".xlsx", ".xlsm"):
                    c = checker.check(f, s["checks"]["recalc_engine"], s["checks"]["libreoffice_path"])
                    checks.append(c)
                    if not c["ok"]:
                        probs = c["problems"] + (c["recalc"].get("formula_errors") or [])
                        return self._finish_failed(job, today, f"{label}: the result had formula problems:\n" + "\n".join(probs[:20]), None, s)
            agent_dir = tmp_root / "_agent"
            agent_dir.mkdir()
            (agent_dir / "action.json").write_text(json.dumps({"action": action, "params": params}, indent=2), encoding="utf-8")
            summary = f"{res['summary']} ({time.time() - t0:.1f} s, no AI)"
            self._finish_ok(job, stage, out_final, agent_dir, today, summary, s, [])
            self.log(f"✔ {job['name']}: {summary}", "ok")
            self.event("done", f"{job['name']} is done: {summary}", str(out_final))
            if s["automation"]["open_outbox_when_done"]:
                open_path(out_final)
            return {"name": job["name"], "status": "done", "folder": str(out_final), "summary": summary}
        finally:
            shutil.rmtree(tmp_root, ignore_errors=True)

    def process_edit(self, job: dict, request: str, s: dict, today: str, name: str) -> dict:
        """Edit mode: the AI changes a copy of the user's workbook through tools, then the app checks it."""
        src = Path(job["sheets"][0])
        out_final = inbox.unique_path(self.settings.folder("outbox") / f"{today}_{name}")
        tmp_root = Path(tempfile.mkdtemp(prefix="excel-agent-edit-"))
        work = tmp_root / src.name
        shutil.copy2(src, work)
        warnings = profiler.package_warnings(src)
        ch = s["checks"]
        session = editor.EditSession(work, src, ch["recalc_engine"], ch["libreoffice_path"], s["modes"]["recalc_while_editing"])
        rules = inbox.match_recurring(job["name"], s["recurring"])
        user = [f"Task: {request.strip()}", f"Workbook: {src.name}", "Sheets:\n" + session.workbook_info()]
        if rules:
            user.append("Standing rules that match this file name:\n" + "\n".join(f"- {r.get('instructions', '')}" for r in rules))
        if warnings:
            user.append("Note: this file " + "; ".join(warnings) + ". Avoid relying on those features.")
        messages = [{"role": "system", "content": editor.EDIT_SYSTEM.replace("{prefs}", prompts.preferences_block(s["preferences"]))},
                    {"role": "user", "content": "\n\n".join(user)}]
        max_steps = max(5, int(s["modes"]["max_tool_steps"]))
        steps, nudges, last_problems = [], 0, ""
        out_name = f"{src.stem} - edited{src.suffix}"
        try:
            for n in range(1, max_steps + 1):
                self._check_stop()
                self._set(step=f"editing (step {n})", attempt=n)
                r = llm.chat(s["ai"], messages, log=lambda m: self.log("  " + m, "warn"), tools=editor.TOOLS)
                messages.append(r["message"])
                if not r["tool_calls"]:
                    nudges += 1
                    if nudges > 3:
                        last_problems = "The model stopped calling tools before finishing: " + r["text"][:300]
                        break
                    messages.append({"role": "user", "content": "Use the tools to make the changes, then call finish."})
                    continue
                for call in r["tool_calls"]:
                    fname, fargs = call["function"]["name"], call["function"]["arguments"]
                    result = session.call(fname, fargs)
                    steps.append({"step": n, "tool": fname, "args": fargs[:2000], "result": result[:2000]})
                    self.log(f"  {fname}: {result.splitlines()[0][:140] if result else ''}", "warn" if result.startswith("ERROR") else "info")
                    messages.append({"role": "tool", "tool_call_id": call["id"], "content": result[:8000]})
                if session.finished:
                    self._set(step="checking the edited workbook")
                    stage = tmp_root / "out"
                    stage.mkdir(exist_ok=True)
                    dest = stage / out_name
                    session.save(dest)
                    c = checker.check(dest, ch["recalc_engine"], ch["libreoffice_path"])
                    for note in c["recalc"].get("notes", []):
                        self.log("  " + note)
                    problems = c["problems"] + (c["recalc"].get("formula_errors") or [])
                    if problems and n < max_steps:
                        last_problems = "\n".join(problems[:40])
                        session.finished = None
                        messages.append({"role": "user", "content": "The saved workbook has problems. Fix them, read the cells back, then call finish again:\n"
                                         + "\n".join("- " + p for p in problems[:40])})
                        self.log("  check found problems; asking the AI to fix them", "warn")
                        continue
                    self._write_edit_report(stage, job, request, src, out_name, session, c, warnings, today, problems)
                    agent_dir = tmp_root / "_agent"
                    agent_dir.mkdir(exist_ok=True)
                    (agent_dir / "steps.json").write_text(json.dumps(steps, indent=2, ensure_ascii=False), encoding="utf-8")
                    summary = session.finished["summary"].replace("\n", " ")[:300] or "Workbook edited"
                    self._finish_ok(job, stage, out_final, agent_dir, today, summary, s, [])
                    self.log(f"✔ {job['name']}: {summary}", "ok")
                    self.event("done", f"{job['name']} is done: {summary}", str(out_final))
                    if s["automation"]["open_outbox_when_done"]:
                        open_path(out_final)
                    return {"name": job["name"], "status": "done", "folder": str(out_final), "summary": summary}
            if not last_problems:
                last_problems = f"The AI did not finish within {max_steps} tool steps (Settings → How jobs are done)."
            agent_dir = tmp_root / "_agent"
            agent_dir.mkdir(exist_ok=True)
            (agent_dir / "steps.json").write_text(json.dumps(steps, indent=2, ensure_ascii=False), encoding="utf-8")
            res = self._finish_failed(job, today, last_problems, agent_dir, s)
            if session.dirty:  # keep the partial result for the user to look at
                session.save(Path(res["folder"]) / f"{src.stem} - partial edit{src.suffix}")
            return res
        finally:
            shutil.rmtree(tmp_root, ignore_errors=True)

    @staticmethod
    def _write_edit_report(stage: Path, job, request, src: Path, out_name, session, check, warnings, today, problems):
        d = dt.date.fromisoformat(today).strftime("%d-%m-%Y")
        rc = check["recalc"]
        engine = {"excel": "Microsoft Excel", "libreoffice": "LibreOffice"}.get(rc.get("engine"), None)
        lines = [f"# {job['name']} — {d}", "",
                 f"**Request:** {request.strip().splitlines()[0] if request.strip() else '(none)'}",
                 f"**Input:** {src.name} (the original is in the archive, unchanged)",
                 f"**Output:** {out_name} — your workbook with only the changes below", "",
                 "## What I changed", session.finished["summary"], "", "### Every change, in order"]
        lines += [f"- {c}" for c in session.changes] or ["- (no changes)"]
        if session.finished.get("notes"):
            lines += ["", "## Assumptions & things to check", session.finished["notes"]]
        lines += ["", "## Checks",
                  f"- {check['formulas']} formula(s) in the workbook; static formula check {'passed' if not check['problems'] else 'found problems'}.",
                  f"- Formula results computed by {engine}: {'no errors' if not rc.get('formula_errors') else str(len(rc['formula_errors'])) + ' error cell(s)'}." if engine
                  else "- Formula results were not computed (no Microsoft Excel or LibreOffice found); Excel calculates them when you open the file."]
        if problems:
            lines += ["- Remaining problems:"] + [f"  - {p}" for p in problems[:20]]
        if warnings:
            lines += ["", "## Please note", "The original file " + "; ".join(warnings) + ". Check the edited copy for anything missing."]
        (stage / "REPORT.md").write_text("\n".join(lines) + "\n", encoding="utf-8")

    def _run_script(self, script: Path, job, request, out_dir: Path, work_dir: Path, today, s) -> dict:
        cfg = {
            "script": str(script), "out_dir": str(out_dir), "work_dir": str(work_dir),
            "inputs": job["sheets"], "request": request, "job_name": job["name"], "today": today,
            "prefs": s["preferences"],
            "block_network": s["safety"]["block_network"],
            "block_subprocess": s["safety"]["block_subprocess"],
            "restrict_writes": s["safety"]["restrict_writes"],
            "stdout_path": str(script.with_suffix(".out")),
            "stderr_path": str(script.with_suffix(".err")),
        }
        cfg_path = script.with_suffix(".json")
        cfg_path.write_text(json.dumps(cfg), encoding="utf-8")
        if getattr(sys, "frozen", False):
            cmd = [sys.executable, "--run-script", str(cfg_path)]
        else:
            cmd = [sys.executable, "-I", str(Path(__file__).with_name("runner.py")), str(cfg_path)]
        kw = {}
        if sys.platform == "win32":
            kw["creationflags"] = 0x08000000  # no console window
        env = None
        timeout = int(s["automation"]["script_timeout"])
        t0 = time.time()
        self._proc = subprocess.Popen(cmd, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                                      stderr=subprocess.PIPE, env=env, **kw)
        early = b""
        try:
            _, early = self._proc.communicate(timeout=timeout)
            code = self._proc.returncode
        except subprocess.TimeoutExpired:
            self._proc.kill()
            _, early = self._proc.communicate()
            code = None
        finally:
            self._proc = None
        read = lambda p: Path(p).read_text(encoding="utf-8", errors="replace") if Path(p).exists() else ""  # noqa: E731
        stdout, stderr = read(cfg["stdout_path"]), read(cfg["stderr_path"])
        stderr = (early or b"").decode("utf-8", "replace") + stderr  # errors before the redirect
        if code is None:
            stderr += f"\nThe script was stopped after {timeout} seconds (time limit in Settings → Automation)."
        if self._stop.is_set() and code not in (0, None):
            raise Stop()
        self.log(f"  script finished in {time.time() - t0:.1f} s (exit {code})")
        return {"code": code, "stdout": stdout[-20000:], "stderr": stderr[-20000:]}

    def _evaluate(self, run: dict, out_dir: Path, s) -> tuple[str, list]:
        probs, checks = [], []
        if run["code"] != 0:
            probs.append(f"The script stopped with an error (exit code {run['code']}):\n{run['stderr'][-4000:]}")
        files = [p for p in out_dir.rglob("*") if p.is_file()]
        report = out_dir / "REPORT.md"
        if not report.exists() or report.stat().st_size < 30:
            probs.append("REPORT.md is missing or empty in OUT_DIR.")
        for p in files:
            if p.suffix.lower() in (".xlsx", ".xlsm"):
                self._set(step=f"checking {p.name}")
                c = checker.check(p, s["checks"]["recalc_engine"], s["checks"]["libreoffice_path"])
                checks.append(c)
                for note in c["recalc"].get("notes", []):
                    self.log("  " + note, "info" if c["recalc"].get("recalculated") else "warn")
                if not c["ok"]:
                    lines = c["problems"] + (c["recalc"].get("formula_errors") or [])
                    probs.append(f"Workbook check failed for {p.name}:\n" + "\n".join("- " + x for x in lines[:40]))
        if run["code"] == 0 and run["stderr"].strip():
            # warnings are fine, but let the AI see them if something else failed
            if probs:
                probs.append("Warnings printed:\n" + run["stderr"][-1500:])
        return "\n\n".join(probs), checks

    @staticmethod
    def _summary(stdout: str, out_dir: Path) -> str:
        for line in reversed(stdout.splitlines()):
            if line.startswith("SUMMARY:"):
                return line[8:].strip()[:300] or "done"
        names = [p.name for p in out_dir.iterdir() if p.suffix.lower() in (".xlsx", ".xlsm")]
        return ("Produced " + ", ".join(names)) if names else "Report written"

    def _move_inputs(self, job, dest_root: Path, today: str) -> Path:
        dest = inbox.unique_path(dest_root / f"{today}_{inbox.safe_name(job['name'])}")
        dest.mkdir(parents=True)
        for p in job["move"]:
            src = Path(p)
            if src.exists():
                shutil.move(str(src), str(dest / src.name))
        return dest

    def _finish_ok(self, job, out_dir: Path, out_final: Path, agent_dir: Path, today, summary, s, transcript):
        out_final.mkdir(parents=True, exist_ok=True)
        for p in out_dir.iterdir():
            shutil.move(str(p), str(out_final / p.name))
        if s["privacy"]["keep_scripts"]:
            (agent_dir / "attempts.json").write_text(json.dumps(transcript, indent=2), encoding="utf-8")
            shutil.copytree(agent_dir, out_final / "_agent", dirs_exist_ok=True,
                            ignore=shutil.ignore_patterns("script_*.json", "script_*.out", "script_*.err"))
        self._move_inputs(job, self.settings.folder("archive"), today)
        self._append_log(job["name"], "done", summary)

    def _skip_not_spreadsheet(self, job, request, verdict, today) -> dict:
        dest = self._move_inputs(job, self.settings.folder("failed"), today)
        (dest / "ERROR.md").write_text(
            f"# {job['name']} — not a spreadsheet task ({today})\n\n"
            f"**Request:** {request.strip()[:500]}\n\n"
            f"{verdict['reason']}\n\nNo AI request was made, so this used no API credit.\n\n"
            "## What you can ask\n" + "\n".join(f"- {e}" for e in verdict["examples"]) +
            "\n\n## If this really is spreadsheet work\n"
            "Add the spreadsheet(s) to the job, or start the request file with a line `#mode: build`, "
            "then put it back in the inbox.\n", encoding="utf-8")
        self._append_log(job["name"], "skipped", "Not a spreadsheet task; no AI request made")
        self.log(f"⤼ {job['name']}: not a spreadsheet task, skipped (no AI request).", "warn")
        self.event("skipped", f"{job['name']}: not a spreadsheet task, so it was skipped.", str(dest))
        return {"name": job["name"], "status": "skipped", "folder": str(dest), "summary": "Not a spreadsheet task"}

    def _finish_failed(self, job, today, problems, agent_dir: Path, s) -> dict:
        dest = self._move_inputs(job, self.settings.folder("failed"), today)
        if s["privacy"]["keep_scripts"] and agent_dir:
            shutil.copytree(agent_dir, dest / "_agent", dirs_exist_ok=True,
                            ignore=shutil.ignore_patterns("script_*.json", "script_*.out", "script_*.err"))
        (dest / "ERROR.md").write_text(
            f"# {job['name']} — failed {today}\n\n"
            f"The AI tried {s['automation']['max_attempts']} time(s) and the result still had problems.\n\n"
            f"## Last problems\n```\n{problems[:6000]}\n```\n\n"
            "## What you can do\n"
            "- Make the request in the .txt more specific, or split it into smaller jobs.\n"
            "- Try a stronger model, or raise *Fix-and-retry rounds* in Settings → Automation.\n"
            "- Put the files back in the inbox to try again.\n", encoding="utf-8")
        first = problems.splitlines()[0][:160] if problems else "unknown problem"
        self._append_log(job["name"], "failed", first)
        self.log(f"✖ {job['name']} failed: {first}", "error")
        self.event("failed", f"{job['name']} failed: {first}", str(dest))
        return {"name": job["name"], "status": "failed", "folder": str(dest), "summary": first}

    def _append_log(self, name, status, summary):
        logs = self.settings.folder("logs")
        logs.mkdir(parents=True, exist_ok=True)
        stamp = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        summary = summary.replace("\n", " ").replace("|", "/")
        with open(logs / "run-log.md", "a", encoding="utf-8") as f:
            f.write(f"- {stamp} | {name} | {status} | {summary}\n")

    def _write_latest(self, done, failed):
        lines = [f"# Latest run — {dt.datetime.now():%d-%m-%Y %H:%M}", ""]
        for r in done + failed:
            lines.append(f"- **{r['name']}** — {r['status']} → `{r['folder']}`. {r['summary']}")
        (self.settings.folder("outbox") / "LATEST.md").write_text("\n".join(lines) + "\n", encoding="utf-8")

    # ---------- history for the UI ----------
    def read_log(self) -> list[dict]:
        p = self.settings.folder("logs") / "run-log.md"
        rows = []
        if p.exists():
            for line in p.read_text(encoding="utf-8", errors="replace").splitlines():
                m = LOG_RE.match(line.strip())
                if m:
                    d, t, job, status, summary = (g.strip() for g in m.groups())
                    rows.append({"date": d, "time": t, "job": job, "status": status, "summary": summary})
        return rows[::-1]

    def jobs(self) -> list[dict]:
        out = []
        for status, key in (("done", "outbox"), ("failed", "failed")):
            root = self.settings.folder(key)
            if not root.exists():
                continue
            for d in root.iterdir():
                if not d.is_dir() or not re.match(r"\d{4}-\d{2}-\d{2}_", d.name):
                    continue
                files = sorted(p.name for p in d.iterdir() if p.is_file())
                out.append({
                    "id": f"{key}/{d.name}", "name": d.name[11:], "date": d.name[:10], "status": status,
                    "folder": str(d), "files": files, "mtime": d.stat().st_mtime,
                })
        log = {}
        for r in self.read_log():
            log.setdefault((r["date"], r["job"]), r)
        for j in out:
            r = log.get((j["date"], re.sub(r"-\d+$", "", j["name"]))) or log.get((j["date"], j["name"]))
            j["summary"] = r["summary"] if r else ""
            j["time"] = r["time"] if r else ""
            if r and r["status"] == "skipped":
                j["status"] = "skipped"
        out.sort(key=lambda j: j["mtime"], reverse=True)
        return out

    def job_detail(self, job_id: str) -> dict:
        key, _, name = job_id.partition("/")
        if key not in ("outbox", "failed") or "/" in name or "\\" in name or name.startswith("."):
            raise ValueError("bad job id")
        d = self.settings.folder(key) / name
        doc = d / ("REPORT.md" if key == "outbox" else "ERROR.md")
        scripts = sorted((d / "_agent").glob("script_*.py")) if (d / "_agent").exists() else []
        return {
            "id": job_id,
            "folder": str(d),
            "doc": doc.read_text(encoding="utf-8", errors="replace") if doc.exists() else "",
            "files": [{"name": p.name, "path": str(p), "size": p.stat().st_size}
                      for p in sorted(d.iterdir()) if p.is_file()],
            "scripts": [{"name": p.name, "path": str(p),
                         "text": p.read_text(encoding="utf-8", errors="replace")[:60000]} for p in scripts],
            "steps": self._read_steps(d / "_agent" / "steps.json"),
        }

    @staticmethod
    def _read_steps(p: Path) -> list:
        try:
            return json.loads(p.read_text(encoding="utf-8"))[:400]
        except (OSError, ValueError):
            return []


def open_path(path) -> None:
    path = str(path)
    if sys.platform == "win32":
        import os
        os.startfile(path)  # noqa: S606
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


def reveal_path(path) -> None:
    path = str(path)
    if sys.platform == "win32":
        subprocess.Popen(["explorer", "/select,", path])
    elif sys.platform == "darwin":
        subprocess.Popen(["open", "-R", path])
    else:
        subprocess.Popen(["xdg-open", str(Path(path).parent)])
