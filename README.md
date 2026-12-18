# Excel Agent — desktop app

A standalone Windows and Mac app that does spreadsheet work for you. You drop in an Excel or CSV file, optionally with instructions in plain words. The app sends the job to your own AI provider (OpenAI, Google Gemini, or any OpenAI-compatible service). The AI writes a Python script, and the app runs it on your computer. The app then checks the workbook, has the AI fix any problems, and saves the results with a short report.

No Claude, Python or other software is needed on the computer that runs the installed app.

## Using it

1. **Settings → AI provider.** Pick OpenAI, Google Gemini or *OpenAI-compatible*, paste your API key and press **Save key**. The key goes in the system keychain (macOS Keychain or Windows Credential Manager), never in the settings file. Press **Test connection**. **Load models** lists the models your key can use.
2. **Home.** Drag spreadsheets onto the orange area, or press it to choose files. Optionally write what you want, then press **Send to agent**.
   - One file and no instructions: a cleaned copy, a summary workbook with live formulas, and insights.
   - One file with instructions: exactly what you asked for.
   - Several files: they're treated as one job (merge, compare and so on).
   - Instructions only: a new workbook, such as a budget, tracker or calculator.
3. **Results** go to the workspace's `outbox` folder. Each job gets a folder with the workbook(s) and `REPORT.md`, and the originals move to `archive`. A job that fails after all its fix-and-retry rounds goes to `failed`, with an `ERROR.md` explaining why. **Jobs** shows every report, file and AI script. **Dashboard** charts the newest sales-style job.
4. You can also copy files straight into the `inbox` folder. While the app is open, it checks the inbox on the schedule set in **Settings → Automation**.

## Two ways of working

- **Build** (Python script): for cleaning, merging, summaries, reports, new workbooks and large data. The AI writes a pandas/openpyxl script that creates new workbooks.
- **Edit in place** (tools): for changes to one existing .xlsx or .xlsm, like "fill column H with the variance", "add a total row", "highlight anything over 10%", "add a drop-down" or "fix the formula in D7". The AI works through 17 tools (read range, write cells, fill, insert/delete rows and columns, styles, conditional formatting, data validation, search, sheets, merge, layout, finish) on a copy of your workbook, and nothing else in the file changes. No code runs. The output is `<name> - edited.xlsx`, with a REPORT.md listing every change, plus the step log in `_agent/steps.json`.

On Home, pick *Let the agent decide*, *Edit my workbook in place* or *Build new workbooks*. You can also start a request file with `#mode: edit` or `#mode: build`. The default is in Settings → How jobs are done.

## Real formula results

Python can't calculate formulas. So before a workbook is accepted, the app opens a **copy** in Microsoft Excel, recalculates it and reads the results. Any `#DIV/0!`, `#REF!`, `#VALUE!` or `#NAME?` cells go back to the AI to fix. On a Mac it uses AppleScript; the first time, macOS asks to let Excel Agent control Excel. On Windows it uses a hidden, separate Excel instance through PowerShell. LibreOffice is the fallback. In edit mode the AI also sees these real results while it works. Settings → Checks has the engine choice and a **Test recalculation** button.

## Settings

| Section | What you can set |
|---|---|
| AI provider | Provider; API base URL, with presets for OpenRouter, Groq, Together, Mistral, DeepSeek, Azure, Ollama and LM Studio; key from the keychain or an environment variable; how the key is sent (Bearer, `api-key` or none); model; output limit parameter; temperature; max tokens; timeout; retries; extra headers |
| Folders | Workspace location and the names of the inbox, results, archive, failed and logs folders |
| Automation | Automatic checks on or off, how often, active hours, how long a file must be unchanged before pickup, fix-and-retry rounds, time limit per script, a message or the results folder when a job finishes, start at login |
| Spreadsheet style | Currency symbol, Indian or international grouping, decimals, date format, how to read ambiguous dates, financial year start, font, how big numbers appear in reports, report language, the default job, your own standing rules |
| Standing rules | File-name patterns (`sales*`) with instructions that are added automatically |
| Privacy & safety | Whether to send sample rows to the AI and how many, whether to keep AI scripts, and guard rails (block network, block starting programs, writes only inside the job's folders) |
| How jobs are done | Default way of working (decide / edit in place / build), the most tool steps per edit job, and whether the AI sees real results while editing |
| Checks | Recalculate with Excel, then LibreOffice, with Excel only, with LibreOffice only, or not at all; the path to LibreOffice; Test recalculation |
| App | Light, dark or system appearance |

## Safety

The AI's scripts run on your computer as you. Each one runs in a separate process with a Python audit-hook guard. The guard refuses network access, refuses starting other programs, and refuses writing, deleting or renaming anything outside the job's own folders. Input files are only read. The guard is a safety net against mistakes, not a sandbox against deliberately malicious code, so use a provider and model you trust. The app sends each sheet's column profile to your AI provider. It also sends the first few rows, unless you turn that off in Privacy & safety.

## Building

Mac (produces `dist/Excel Agent.app` and `dist/Excel-Agent-mac.zip`):

```bash
./scripts/build_mac.sh
```

Windows (produces `dist\ExcelAgent\ExcelAgent.exe`, a zip, and `Excel-Agent-Setup.exe` when Inno Setup 6 is installed):

```bat
scripts\build_windows.bat
```

GitHub Actions builds both platforms when you push a `v*` tag or start the *Build desktop apps* workflow by hand. The workflow is in `.github/workflows/build.yml`, and the installers appear as run artifacts.

The apps are not code-signed. On first launch, macOS needs right-click → **Open**, and Windows SmartScreen needs **More info → Run anyway**.

## Developing

```bash
uv venv --python 3.12 .venv && uv pip install --python .venv/bin/python -r requirements-build.txt
.venv/bin/python -m excel_agent              # run the app
.venv/bin/python tests/test_engine.py        # engine tests with a fake AI
.venv/bin/python tests/test_edit_mode.py     # edit-in-place tests with a fake AI
python3 -m http.server -d ui 8765            # then open http://127.0.0.1:8765/demo.html to work on the UI with sample data
EXCEL_AGENT_DEBUG=1 .venv/bin/python -m excel_agent   # with web inspector
```

| File | What it does |
|---|---|
| `excel_agent/engine.py` | Scans the inbox, prompts the AI, runs scripts, checks results, retries, files results and logs |
| `excel_agent/llm.py` | OpenAI-compatible client (standard library only) that adapts to provider quirks |
| `excel_agent/runner.py` | Runs one AI script with the guard |
| `excel_agent/prompts.py` | The operating manual the AI follows, plus your preferences |
| `excel_agent/editor.py` | Edit-in-place tools, the edit-mode instructions, and how the mode is chosen |
| `excel_agent/recalc.py` | Recalculation in Microsoft Excel (Mac and Windows) or LibreOffice |
| `excel_agent/profiler.py`, `checker.py` | Input profiling and workbook checks |
| `excel_agent/api.py`, `app.py` | Window and JavaScript bridge (pywebview) |
| `ui/` | The interface (`demo.html` and `demo.js` are for browser previews only and are not packaged) |
