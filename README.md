# Excel Agent — desktop app

A standalone Windows and Mac app that does spreadsheet work for you. Drop in an Excel or CSV file, then either:

- pick one of seven **⚡ quick actions** (merge, clean, remove duplicates, split, totals, compare, convert), which run on your computer in seconds with **no AI and no API cost**, or
- **ask the AI** in plain words. Your own AI provider (OpenAI, Google Gemini or any OpenAI-compatible service) writes a Python script or edits your workbook step by step, and the app checks the result in real Microsoft Excel before handing it back with a short report.

Nothing else is needed on the computer: no Claude and no Python. Microsoft Excel is optional; with it, formula results are checked for real.

This README describes version 1.4.5 (the source in this repository). Ready-made installers are on the [Releases](../../releases) page; a release may be older than the source.

## Using it

1. **Settings → AI provider.** Pick OpenAI, Google Gemini or *OpenAI-compatible*, paste your API key and press **Save key**. The key is kept in the system keychain (macOS Keychain or Windows Credential Manager), never in the settings file. Press **Test connection**. **Load models** lists the models your key can use. Quick actions work without a key.
2. **Settings → Checks → Test recalculation** if Microsoft Excel is installed. On a Mac, allow Excel Agent to control Excel the first time.
3. **Home.** Drag spreadsheets onto the blue drop area (or press **Choose files**) and pick the **Task**:
   - **⚡ Quick action**: choose a card, pick the columns it asks for, then **Send to agent**. Done in seconds.
   - **Ask the AI**: choose *How should it work?* (Let it decide · Edit in place · Build new), write what you want, then **Send to agent**.
4. **Results** go to the workspace's `outbox` folder: the workbook(s) and a `REPORT.md`. Originals move to `archive`, untouched. **Jobs** shows every report, file, AI script and edit step; **Activity** shows what's happening now; **Dashboard** charts the newest sales-style job.

You can also copy files straight into the `inbox` folder. While the app is open, it checks the inbox on the schedule set in **Settings → Automation**. Built-in **Help** explains everything in the app.

### What you can give it

| You give it | You get |
|---|---|
| A file, no instructions | The default job: a cleaned copy with a *Changes* sheet, a summary workbook with live formulas (and a chart when there's a clear trend), and 5–10 insights |
| A file + instructions (`sales.xlsx` + `sales.txt`) | Exactly what you asked: totals, lookups, cleaning, charts, answers to questions |
| Several files (a folder with `request.txt`) | One job across all the files: merge, compare, consolidate |
| Instructions only (`budget-2027.txt`) | A new workbook (budget, tracker, register, calculator) with labelled inputs, formulas and a *How to use* note |

## ⚡ Quick actions (no AI)

| Action | What it does |
|---|---|
| Merge files | Stacks files, or every sheet of one file, into one `Data` sheet with a *Source file* column; matches columns despite case or spacing differences. **Only add rows that are missing** keeps the first file whole and adds just the new rows from the others (matched on all shared columns or on columns you choose); skipped rows are listed on their own sheet |
| Clean data | Trims spaces, gives each name one spelling, turns numbers and dates stored as text into real ones, removes blank rows and exact duplicates; every change is listed on a *Changes* sheet |
| Remove duplicates | Keeps the first of each repeat, by whole row or by chosen columns; removed rows go on their own sheet |
| Split by column | One sheet, or separate files, per value (for example one per region) |
| Totals by group | Count, total, average and share per group (optionally by month) as live SUMIFS formulas |
| Compare two files | Rows only in one file and values that changed, matched by a key column |
| Convert format | CSV / XLS / ODS → .xlsx, or each sheet → CSV |

In a request file, write `#action: split` on the first line, optionally followed by JSON settings such as `{"column": "Region"}`.

## Asking the AI: two ways of working

- **Build** (Python script): for cleaning, merging, summaries, reports, new workbooks and large data. The AI writes a pandas/openpyxl script that runs in a guarded process and creates new workbooks. If the check finds problems, they go back to the AI (4 rounds by default).
- **Edit in place** (tools): for changes to one existing .xlsx or .xlsm, like "fill column H with the variance", "add a total row", "highlight anything over 10%", "add a drop-down" or "fix the formula in D7". The AI works through 17 tools (read range, write cells, fill, insert/delete rows and columns, styles, conditional formatting, data validation, search, sheets, merge, layout, finish) on a copy of your workbook. No code runs and nothing else in the file changes. The output is `<name> - edited.xlsx`, with every change listed.

*Let it decide* picks edit-in-place for small changes to one workbook and build for everything else. A request file can start with `#mode: edit` or `#mode: build`.

The AI never invents data: if a request needs files that weren't attached, the report says which files to send.

## Real formula results

Python can't calculate formulas, so before a workbook is accepted the app opens a **copy** in Microsoft Excel, recalculates it and reads the results. Any `#DIV/0!`, `#REF!`, `#VALUE!` or `#NAME?` cells go back to the AI to fix (quick actions are checked the same way).
- **On a Mac:** the app drives Excel with AppleScript.
- **On Windows:** it uses a hidden, separate Excel instance through PowerShell.
- **Without Excel:** LibreOffice is used if installed.

In edit mode the AI also sees the real results while it works.

## Built-in safeguards

- **Unrelated requests are stopped up front.** "What's the capital of France?" or "write a poem" are caught before any AI call, so they cost nothing. Press Send again to send anyway, or start a request file with `#mode: build`.
- **Duplicates and double-clicks.** Send ignores double-clicks. Sending the exact same files and instructions while that job is still waiting or running asks you first.
- **Queueing.** While the agent is busy, the button reads *Add to queue*, and each new job starts as soon as the current one finishes.
- **AI provider problems** don't fail your job. It stays in the inbox, and a red banner on Home explains the problem. When a provider retires a model, the banner offers **Switch to … and retry**.
- **Slow models.** *Reasoning effort* (Automatic = Low for Gemini) keeps answers quick. The request timeout is 600 s, and Activity shows how long the agent has been waiting.

## Settings

| Section | What you can set |
|---|---|
| AI provider | Provider; API base URL with presets for OpenRouter, Groq, Together, Mistral, DeepSeek, Azure, Ollama and LM Studio; key from the keychain or an environment variable; how the key is sent (Bearer, `api-key` or none); model; output limit parameter. Advanced: max tokens, reasoning effort, temperature, request timeout (600 s), retries, extra headers |
| Folders | Workspace location and the names of the inbox, results, archive, failed and logs folders |
| Automation | Automatic checks on or off, how often (5 min), active hours (08:00–22:00), wait before pickup (2 min), fix-and-retry rounds (4), time limit per script (300 s), a message or the results folder when a job finishes, start at login |
| How jobs are done | Default way of working (decide / edit in place / build), the most tool steps per edit job (40), whether the AI sees real results while editing |
| Spreadsheet style | Currency symbol, Indian or international grouping, decimals, date format, how to read ambiguous dates, financial year start, font, how big numbers appear in reports (lakh/crore, million/billion, in full), report language, the default job, your own standing rules |
| Standing rules | File-name patterns (`sales*`) with instructions that are added automatically |
| Privacy & safety | Whether to send sample rows to the AI and how many, whether to keep AI scripts, guard rails for scripts |
| Checks | Recalculate with Excel then LibreOffice / Excel only / LibreOffice only / off; LibreOffice path; Test recalculation |
| App | Light, dark or system appearance |

## Privacy and safety

- **What goes to your AI provider:** your instructions, each sheet's column profile and its first rows (turn the rows off in Privacy & safety), in edit mode the cells the AI reads, and errors from failed attempts. There is no Excel Agent server.
- **What stays on your computer:** quick actions and the unrelated-request check send nothing anywhere.
- **AI scripts run on your computer as you,** each in a separate process with a Python audit-hook guard. The guard refuses network access, starting other programs, and writing, deleting or renaming anything outside the job's own folders. Inputs are read-only. It is a safety net against mistakes, not a sandbox against deliberately malicious code, so use a provider and model you trust. Edit mode runs no code at all.

## Installing

Download from [Releases](../../releases):

- **Windows:** `Excel-Agent-…-Windows-Setup.exe` (per-user install, no admin needed), or the portable zip.
- **Mac (Apple silicon):** `Excel-Agent-…-macOS.zip`. Unzip it and move **Excel Agent** to Applications.

The apps are not code-signed:
- **First launch:** macOS needs right-click → **Open**, and Windows SmartScreen needs **More info → Run anyway**.
- **After an update on a Mac:** macOS asks again to read the saved key from the keychain. Click **Always Allow**.

## Building

Mac (produces `dist/Excel Agent.app` and `dist/Excel-Agent-mac.zip`):

```bash
./scripts/build_mac.sh
```

Windows (produces `dist\ExcelAgent\ExcelAgent.exe`, a zip, and `Excel-Agent-Setup.exe` when Inno Setup 6 is installed):

```bat
scripts\build_windows.bat
```

GitHub Actions builds both platforms when you push a `v*` tag or start the *Build desktop apps* workflow by hand (`.github/workflows/build.yml`). It runs all the tests, builds the apps, smoke-tests the packaged app's script runner, and attaches the installers to the run.

## Developing

```bash
uv venv --python 3.12 .venv && uv pip install --python .venv/bin/python -r requirements-build.txt
.venv/bin/python -m excel_agent                      # run the app
EXCEL_AGENT_DEBUG=1 .venv/bin/python -m excel_agent  # with the web inspector
for t in engine edit_mode intent actions queue; do .venv/bin/python tests/test_$t.py; done   # all tests, fake AI, no key
python3 -m http.server -d ui 8765                    # then open http://127.0.0.1:8765/demo.html to work on the UI with sample data
```

| File | What it does |
|---|---|
| `excel_agent/engine.py` | Scans the inbox, runs jobs in a queue, prompts the AI, runs scripts, checks results, retries, files results and logs |
| `excel_agent/actions.py` | The seven quick actions (no AI) |
| `excel_agent/intent.py` | The up-front check for requests that aren't spreadsheet work |
| `excel_agent/llm.py` | OpenAI-compatible client (standard library only): tool calling, reasoning effort, retired-model and slow-model handling |
| `excel_agent/runner.py` | Runs one AI script with the guard |
| `excel_agent/prompts.py` | The operating manual the AI follows, plus your preferences |
| `excel_agent/editor.py` | Edit-in-place tools, the edit-mode instructions, and how the mode is chosen |
| `excel_agent/recalc.py` | Recalculation in Microsoft Excel (Mac and Windows) or LibreOffice |
| `excel_agent/profiler.py`, `checker.py` | Input profiling and workbook checks |
| `excel_agent/api.py`, `app.py` | Window and JavaScript bridge (pywebview), duplicate and queue handling |
| `ui/` | The interface (`demo.html` and `demo.js` are for browser previews only and are not packaged) |
| `tests/` | Engine, edit mode, unrelated-request check, quick actions, queueing |
| `scripts/` | Build scripts, the Windows installer script, and the packaged-app smoke test |
