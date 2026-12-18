"""Settings: one JSON file in the user's config folder, API keys in the system keychain.

Every option the UI shows lives in DEFAULTS. A settings file written by an older
version is merged over DEFAULTS on load, so new options get their defaults.
"""
from __future__ import annotations

import copy
import json
import os
import sys
import threading
from pathlib import Path

APP_NAME = "Excel Agent"
APP_ID = "ExcelAgent"
KEYRING_SERVICE = "ExcelAgent"

PROVIDERS = {
    "openai": {
        "label": "OpenAI",
        "base_url": "https://api.openai.com/v1",
        "model": "gpt-4.1",
        "auth": "bearer",
        "token_param": "max_completion_tokens",
        "key_help": "Create a key at platform.openai.com → API keys.",
    },
    "gemini": {
        "label": "Google Gemini",
        "base_url": "https://generativelanguage.googleapis.com/v1beta/openai",
        "model": "gemini-3.8-flash",
        "auth": "bearer",
        "token_param": "max_tokens",
        "reasoning_auto": "low",   # Gemini 3 models think at length by default; low keeps answers quick
        "key_help": "Create a key in Google AI Studio → Get API key.",
    },
    "custom": {
        "label": "OpenAI-compatible (custom)",
        "base_url": "",
        "model": "",
        "auth": "bearer",
        "token_param": "max_tokens",
        "key_help": "Any service that speaks the OpenAI Chat Completions API.",
    },
}

CUSTOM_PRESETS = [
    {"label": "OpenRouter", "base_url": "https://openrouter.ai/api/v1", "auth": "bearer"},
    {"label": "Groq", "base_url": "https://api.groq.com/openai/v1", "auth": "bearer"},
    {"label": "Together AI", "base_url": "https://api.together.xyz/v1", "auth": "bearer"},
    {"label": "Mistral", "base_url": "https://api.mistral.ai/v1", "auth": "bearer"},
    {"label": "DeepSeek", "base_url": "https://api.deepseek.com/v1", "auth": "bearer"},
    {"label": "Azure OpenAI (v1 API)", "base_url": "https://YOUR-RESOURCE.openai.azure.com/openai/v1", "auth": "api-key"},
    {"label": "Ollama (local)", "base_url": "http://localhost:11434/v1", "auth": "none"},
    {"label": "LM Studio (local)", "base_url": "http://localhost:1234/v1", "auth": "none"},
]


def default_workspace() -> str:
    home = Path.home()
    legacy = home / "excelAgent"
    if legacy.exists():
        return str(legacy)
    if sys.platform == "win32":
        return str(home / "Documents" / "Excel Agent")
    return str(home / "Excel Agent")


DEFAULTS: dict = {
    "ai": {
        "provider": "openai",
        "base_url": PROVIDERS["openai"]["base_url"],
        "model": PROVIDERS["openai"]["model"],
        "auth": "bearer",              # bearer | api-key | none
        "key_source": "keychain",      # keychain | env
        "key_env_var": "OPENAI_API_KEY",
        "extra_headers": "",           # JSON object, e.g. {"HTTP-Referer": "..."}
        "temperature": 0.2,
        "send_temperature": True,
        "reasoning_effort": "auto",    # auto | default | none | low | medium | high
        "max_output_tokens": 16000,
        "token_param": "auto",         # auto | max_tokens | max_completion_tokens
        "request_timeout": 600,
        "retries_on_rate_limit": 3,
    },
    "workspace": {
        "root": default_workspace(),
        "inbox": "inbox",
        "outbox": "outbox",
        "archive": "archive",
        "failed": "failed",
        "logs": "logs",
    },
    "automation": {
        "auto_run": True,              # watch the inbox while the app is open
        "interval_minutes": 5,
        "active_hours": True,
        "start_hour": 8,
        "end_hour": 22,
        "ready_seconds": 120,          # a file must be unchanged this long before pickup
        "max_attempts": 4,             # AI fix-and-retry rounds per job
        "script_timeout": 300,         # seconds one generated script may run
        "open_outbox_when_done": False,
        "start_at_login": False,
        "notify_when_done": True,
    },
    "preferences": {
        "currency_symbol": "₹",
        "number_grouping": "indian",   # indian | international
        "decimals": 2,
        "date_format": "DD-MM-YYYY",
        "ambiguous_dates": "day-first",  # day-first | month-first
        "font_name": "Arial",
        "font_size": 10,
        "fy_start_month": 4,
        "big_numbers": "lakh-crore",   # lakh-crore | million-billion | full
        "report_language": "English",
        "default_job": "clean + summary + insights",
        "extra_rules": "",
    },
    "recurring": [
        # {"pattern": "sales*", "instructions": "Total by region and month ..."}
    ],
    "privacy": {
        "send_sample_rows": True,      # include first rows of each sheet in the AI prompt
        "sample_rows": 5,
        "keep_scripts": True,          # save every AI script and run log in the job's outbox
    },
    "safety": {
        "block_network": True,
        "block_subprocess": True,
        "restrict_writes": True,       # scripts may only write inside the job's folders
    },
    "checks": {
        "libreoffice_path": "",        # empty = look for it automatically
        "recalc_engine": "auto",       # auto (Excel, then LibreOffice) | excel | libreoffice | off
    },
    "modes": {
        "default": "auto",             # auto | edit (edit the workbook in place with tools) | build (Python script)
        "max_tool_steps": 40,          # tool calls the AI may make in one edit job
        "recalc_while_editing": True,  # let the AI see real formula results while it edits
    },
    "ui": {
        "theme": "system",             # system | light | dark
    },
}


def config_dir() -> Path:
    if sys.platform == "win32":
        base = Path(os.environ.get("APPDATA", Path.home() / "AppData" / "Roaming"))
    elif sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    else:
        base = Path(os.environ.get("XDG_CONFIG_HOME", Path.home() / ".config"))
    d = base / APP_ID
    d.mkdir(parents=True, exist_ok=True)
    return d


def _merge(base: dict, over: dict) -> dict:
    out = copy.deepcopy(base)
    for k, v in (over or {}).items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = _merge(out[k], v)
        else:
            out[k] = v
    return out


class Settings:
    """Thread-safe holder for the settings dict."""

    def __init__(self, path: Path | None = None):
        self.path = path or (config_dir() / "settings.json")
        self._lock = threading.Lock()
        self.data = self._load()

    def _load(self) -> dict:
        if self.path.exists():
            try:
                return _merge(DEFAULTS, json.loads(self.path.read_text(encoding="utf-8")))
            except (OSError, ValueError):
                pass
        return copy.deepcopy(DEFAULTS)

    def get(self) -> dict:
        with self._lock:
            return copy.deepcopy(self.data)

    def save(self, new: dict) -> dict:
        merged = _merge(DEFAULTS, new)
        merged["ai"].pop("_key", None)  # keys never go in the settings file
        with self._lock:
            self.data = merged
            tmp = self.path.with_suffix(".tmp")
            tmp.write_text(json.dumps(merged, indent=2, ensure_ascii=False), encoding="utf-8")
            tmp.replace(self.path)
        return self.get()

    def reset(self) -> dict:
        return self.save(copy.deepcopy(DEFAULTS))

    # ---- paths ----
    def folder(self, name: str) -> Path:
        ws = self.get()["workspace"]
        return Path(ws["root"]).expanduser() / ws[name]

    def ensure_workspace(self) -> None:
        for name in ("inbox", "outbox", "archive", "failed", "logs"):
            self.folder(name).mkdir(parents=True, exist_ok=True)


# ---- API keys: system keychain (macOS Keychain / Windows Credential Manager) ----

def _key_account(provider: str) -> str:
    return f"api-key:{provider}"


def get_api_key(ai: dict) -> str:
    if ai.get("auth") == "none":
        return ""
    if ai.get("_key"):  # a key typed in Settings but not saved yet (Test connection)
        return ai["_key"]
    if ai.get("key_source") == "env":
        return os.environ.get(ai.get("key_env_var") or "", "")
    try:
        import keyring
        return keyring.get_password(KEYRING_SERVICE, _key_account(ai["provider"])) or ""
    except Exception:
        return _file_key_store().get(ai["provider"], "")


def set_api_key(provider: str, key: str) -> str:
    """Stores the key; returns where it went ('keychain' or 'file')."""
    try:
        import keyring
        if key:
            keyring.set_password(KEYRING_SERVICE, _key_account(provider), key)
        else:
            try:
                keyring.delete_password(KEYRING_SERVICE, _key_account(provider))
            except Exception:
                pass
        return "keychain"
    except Exception:
        store = _file_key_store()
        if key:
            store[provider] = key
        else:
            store.pop(provider, None)
        p = config_dir() / "keys.json"
        p.write_text(json.dumps(store), encoding="utf-8")
        try:
            os.chmod(p, 0o600)
        except OSError:
            pass
        return "file"


def _file_key_store() -> dict:
    p = config_dir() / "keys.json"
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def mask(key: str) -> str:
    if not key:
        return ""
    return "•" * 8 + key[-4:] if len(key) > 8 else "•" * len(key)
