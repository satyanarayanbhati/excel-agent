"""Finds the jobs waiting in the inbox.

A job is one of:
  * a sub-folder of the inbox          -> every file inside belongs to one job
  * a spreadsheet + same-named .txt/.md -> do what the note asks
  * a spreadsheet on its own            -> default job (or a matching recurring rule)
  * a .txt/.md on its own               -> build a new workbook from the description
Files changed in the last `ready_seconds` are left alone (they may still be copying).
"""
from __future__ import annotations

import base64
import fnmatch
import re
import shutil
import time
from pathlib import Path

SHEETS = {".xlsx", ".xlsm", ".xls", ".csv", ".tsv", ".ods"}
NOTES = {".txt", ".md"}
IGNORE = {"README.txt", ".DS_Store", "desktop.ini", "Thumbs.db"}

INBOX_README = """HOW TO GIVE THE EXCEL AGENT WORK
================================
Drop files in this folder (or drag them onto the Excel Agent window).

1. Just a file            sales.xlsx               -> clean + summary workbook + insights
2. A file + instructions  sales.xlsx + sales.txt   -> does what sales.txt asks
3. Several files, one job a folder with the files and request.txt
4. Only instructions      budget-2027.txt          -> builds a new workbook

Results appear in the outbox folder; originals move to archive.
"""


def visible(p: Path) -> bool:
    return p.name not in IGNORE and not p.name.startswith((".", "~$"))


def _ready(paths, ready_seconds: int) -> bool:
    now = time.time()
    return all(now - p.stat().st_mtime >= ready_seconds for p in paths)


def scan(inbox: Path, ready_seconds: int = 120, trusted: set | None = None) -> dict:
    """trusted: names of jobs the app wrote itself (complete files): ready without waiting."""
    trusted = trusted or set()
    inbox.mkdir(parents=True, exist_ok=True)
    readme = inbox / "README.txt"
    if not readme.exists():
        readme.write_text(INBOX_README, encoding="utf-8")
    jobs, waiting = [], []
    entries = sorted(p for p in inbox.iterdir() if visible(p))

    for folder in (p for p in entries if p.is_dir()):
        files = sorted(f for f in folder.rglob("*") if f.is_file() and visible(f))
        if not files:
            continue
        job = {
            "name": folder.name,
            "kind": "folder",
            "sheets": [str(f) for f in files if f.suffix.lower() in SHEETS],
            "request_files": [str(f) for f in files if f.suffix.lower() in NOTES],
            "other_files": [str(f) for f in files if f.suffix.lower() not in SHEETS | NOTES],
            "move": [str(folder)],
        }
        (jobs if job["name"] in trusted or _ready(files, ready_seconds) else waiting).append(job)

    loose = [p for p in entries if p.is_file()]
    sheets = [p for p in loose if p.suffix.lower() in SHEETS]
    notes = {p.stem.lower(): p for p in loose if p.suffix.lower() in NOTES}
    used = set()
    for s in sheets:
        note = notes.get(s.stem.lower())
        parts = [s] + ([note] if note else [])
        used.update(parts)
        job = {
            "name": s.stem,
            "kind": "file+request" if note else "file-only",
            "sheets": [str(s)],
            "request_files": [str(note)] if note else [],
            "other_files": [],
            "move": [str(p) for p in parts],
        }
        (jobs if job["name"] in trusted or _ready(parts, ready_seconds) else waiting).append(job)

    for n in (p for p in notes.values() if p not in used):
        used.add(n)
        job = {"name": n.stem, "kind": "request-only", "sheets": [], "request_files": [str(n)],
               "other_files": [], "move": [str(n)]}
        (jobs if job["name"] in trusted or _ready([n], ready_seconds) else waiting).append(job)

    unknown = [p.name for p in loose if p not in used]
    return {"ready": jobs, "waiting": waiting, "unrecognised": unknown}


def match_recurring(name: str, rules: list[dict]) -> list[dict]:
    out = []
    for r in rules or []:
        pat = (r.get("pattern") or "").strip()
        if pat and fnmatch.fnmatch(name.lower(), pat.lower()):
            out.append(r)
    return out


def safe_name(name: str) -> str:
    name = re.sub(r"[\\/:*?\"<>|\x00-\x1f]", "_", name).strip().strip(".")
    return name[:120] or "job"


def unique_path(p: Path) -> Path:
    if not p.exists():
        return p
    stem, suf = p.stem, p.suffix
    i = 2
    while True:
        q = p.with_name(f"{stem}-{i}{suf}")
        if not q.exists():
            return q
        i += 1


def add_job(inbox: Path, files: list[dict], instructions: str = "", job_name: str = "") -> dict:
    """Puts a new job into the inbox.

    files: [{"name": "sales.xlsx", "b64": "..."}] or [{"path": "/abs/sales.xlsx"}]
    One file -> loose file (+ same-named .txt); several -> a folder with request.txt;
    none -> a request-only .txt.
    """
    inbox.mkdir(parents=True, exist_ok=True)
    instructions = (instructions or "").strip()
    names = [f.get("name") or Path(f["path"]).name for f in files]
    bad = [n for n in names if Path(n).suffix.lower() not in SHEETS]
    if bad:
        raise ValueError("Not a spreadsheet: " + ", ".join(bad) + ". Use .xlsx, .xlsm, .xls, .csv, .tsv or .ods.")
    if not files and not instructions:
        raise ValueError("Add a file or write what you want built.")

    def write(dest: Path, f: dict):
        if "b64" in f:
            dest.write_bytes(base64.b64decode(f["b64"]))
        else:
            shutil.copy2(f["path"], dest)
            dest.touch()  # pickup waits from now, not from the original file's date

    written = []
    if len(files) == 1 and not job_name:
        dest = unique_path(inbox / safe_name(names[0]))
        write(dest, files[0])
        written.append(dest)
        if instructions:
            note = dest.with_suffix(".txt")
            note.write_text(instructions, encoding="utf-8")
            written.append(note)
        name = dest.stem
    elif files:
        base = safe_name(job_name or Path(names[0]).stem + (f"-and-{len(files) - 1}-more" if len(files) > 1 else ""))
        folder = unique_path(inbox / base)
        folder.mkdir(parents=True)
        for f, n in zip(files, names):
            d = unique_path(folder / safe_name(n))
            write(d, f)
            written.append(d)
        if instructions:
            (folder / "request.txt").write_text(instructions, encoding="utf-8")
        name = folder.name
    else:
        base = safe_name(job_name or re.sub(r"\W+", "-", instructions[:40]).strip("-").lower() or "new-workbook")
        note = unique_path(inbox / f"{base}.txt")
        note.write_text(instructions, encoding="utf-8")
        written.append(note)
        name = note.stem
    return {"name": name, "files": [p.name for p in written]}
