"""Runs one AI-written script in a separate process, with guard rails.

Usage (dev):    python -m excel_agent.runner <job.json>
Usage (frozen): ExcelAgent --run-script <job.json>

job.json: {"script": path, "out_dir", "work_dir", "inputs": [...], "request", "job_name",
           "today", "prefs": {...}, "block_network", "block_subprocess", "restrict_writes"}

The guard is a Python audit hook: it refuses network connections, starting other
programs, and writing, deleting or renaming files outside the job's own folders
(and the system temp folder). It is a safety net against mistakes, not a sandbox
against deliberately hostile code.
"""
from __future__ import annotations

import json
import os
import sys
import tempfile
import traceback


def _install_guard(cfg: dict) -> None:
    roots = [os.path.realpath(p) for p in (cfg["out_dir"], cfg["work_dir"], tempfile.gettempdir())]
    block_net = cfg.get("block_network", True)
    block_proc = cfg.get("block_subprocess", True)
    restrict = cfg.get("restrict_writes", True)
    write_flags = os.O_WRONLY | os.O_RDWR | os.O_CREAT | os.O_APPEND | os.O_TRUNC

    def inside(path) -> bool:
        if isinstance(path, int) or path is None:
            return True
        if isinstance(path, bytes):
            path = os.fsdecode(path)
        p = os.path.realpath(os.fspath(path))
        return any(p == r or p.startswith(r + os.sep) for r in roots)

    net_events = {"socket.connect", "socket.bind", "socket.sendto", "socket.getaddrinfo", "urllib.Request"}
    proc_prefixes = ("subprocess.Popen", "os.system", "os.exec", "os.posix_spawn", "os.spawn", "os.fork",
                     "os.startfile", "os.forkpty", "pty.spawn")
    path_events = {"os.remove", "os.rmdir", "os.mkdir", "os.chmod", "os.chown", "os.truncate",
                   "os.symlink", "os.link", "shutil.rmtree", "shutil.copyfile", "shutil.move",
                   "os.utime"}

    def hook(event, args):
        if block_net and event in net_events:
            raise PermissionError(f"Blocked by Excel Agent: network access ({event}) is not allowed")
        if block_proc and event.startswith(proc_prefixes):
            raise PermissionError(f"Blocked by Excel Agent: starting programs ({event}) is not allowed")
        if not restrict:
            return
        if event == "open":
            path, mode, flags = (list(args) + [None, None, None])[:3]
            writing = (isinstance(mode, str) and any(c in mode for c in "wax+")) or (
                isinstance(flags, int) and flags & write_flags)
            if writing and not inside(path):
                raise PermissionError(f"Blocked by Excel Agent: writing outside the job folder ({path})")
        elif event == "os.rename":
            if not (inside(args[0]) and inside(args[1])):
                raise PermissionError(f"Blocked by Excel Agent: moving files outside the job folder ({args[0]})")
        elif event in path_events:
            target = args[1] if event in ("shutil.copyfile", "shutil.move", "os.symlink", "os.link") else args[0]
            if not inside(target):
                raise PermissionError(f"Blocked by Excel Agent: {event} outside the job folder ({target})")

    sys.addaudithook(hook)


def main(job_json: str) -> int:
    with open(job_json, encoding="utf-8") as f:
        cfg = json.load(f)
    # Output goes to files: a windowed (no console) app may have no usable stdout/stderr.
    if cfg.get("stdout_path"):
        sys.stdout = open(cfg["stdout_path"], "w", encoding="utf-8", buffering=1)
        sys.stderr = open(cfg["stderr_path"], "w", encoding="utf-8", buffering=1)
    with open(cfg["script"], encoding="utf-8") as f:
        code = f.read()

    # Heavy libraries load before the guard goes up, so their own start-up is unaffected.
    import datetime  # noqa: F401
    import numpy  # noqa: F401
    import openpyxl  # noqa: F401
    import pandas  # noqa: F401
    try:
        import xlrd  # noqa: F401
    except ImportError:
        pass

    sys.dont_write_bytecode = True
    os.makedirs(cfg["out_dir"], exist_ok=True)
    os.makedirs(cfg["work_dir"], exist_ok=True)
    os.chdir(cfg["work_dir"])
    _install_guard(cfg)

    g = {
        "__name__": "__main__",
        "__file__": cfg["script"],
        "INPUTS": cfg.get("inputs", []),
        "REQUEST": cfg.get("request", ""),
        "OUT_DIR": cfg["out_dir"],
        "WORK_DIR": cfg["work_dir"],
        "JOB_NAME": cfg.get("job_name", ""),
        "TODAY": cfg.get("today", ""),
        "PREFS": cfg.get("prefs", {}),
    }
    try:
        exec(compile(code, "agent_script.py", "exec"), g)
    except SystemExit as e:
        return int(e.code or 0) if isinstance(e.code, int) else 1
    except BaseException:  # noqa: BLE001
        traceback.print_exc()
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
