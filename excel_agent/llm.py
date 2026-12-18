"""A small client for any OpenAI-compatible Chat Completions API.

OpenAI, Google Gemini (its OpenAI-compatible endpoint), OpenRouter, Groq, Azure
OpenAI's v1 API, Ollama, LM Studio and others all accept the same request, so one
client covers them. Only the standard library is used.
"""
from __future__ import annotations

import json
import re
import time
import urllib.error
import urllib.request

from . import config


class LLMError(Exception):
    pass


def _headers(ai: dict, key: str) -> dict:
    h = {"Content-Type": "application/json", "User-Agent": "ExcelAgent/1.0"}
    auth = ai.get("auth", "bearer")
    if auth == "bearer" and key:
        h["Authorization"] = f"Bearer {key}"
    elif auth == "api-key" and key:
        h["api-key"] = key
    extra = (ai.get("extra_headers") or "").strip()
    if extra:
        try:
            obj = json.loads(extra)
        except ValueError as e:
            raise LLMError(f"Extra headers must be a JSON object: {e}") from None
        if not isinstance(obj, dict):
            raise LLMError('Extra headers must be a JSON object, e.g. {"HTTP-Referer": "https://example.com"}')
        for k, v in obj.items():
            h[str(k)] = str(v)
    return h


def _url(ai: dict, path: str) -> str:
    base = (ai.get("base_url") or "").strip().rstrip("/")
    if not base:
        raise LLMError("No API base URL is set (Settings → AI provider).")
    return f"{base}/{path.lstrip('/')}"


def _request(url: str, headers: dict, body: dict | None, timeout: float) -> dict:
    data = json.dumps(body).encode("utf-8") if body is not None else None
    req = urllib.request.Request(url, data=data, headers=headers, method="POST" if body is not None else "GET")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        text = e.read().decode("utf-8", "replace")[:2000]
        err = LLMError(f"HTTP {e.code}: {_short_error(text)}")
        err.status = e.code
        err.body = text
        err.retry_after = e.headers.get("Retry-After")
        raise err from None
    except urllib.error.URLError as e:
        if "timed out" in str(e.reason):
            raise LLMError(
                f"The AI did not answer within {timeout:.0f} s. Choose a faster model, set Reasoning effort to Low "
                "(Settings → AI provider → Advanced), or raise the request timeout there.") from None
        raise LLMError(f"Could not reach {url}: {e.reason}") from None
    except TimeoutError:
        raise LLMError(
            f"The AI did not answer within {timeout:.0f} s. The model may be overloaded or thinking at length: "
            "choose a faster model, set Reasoning effort to Low (Settings → AI provider → Advanced), "
            "or raise the request timeout there.") from None


def _short_error(text: str) -> str:
    try:
        j = json.loads(text)
        if isinstance(j, list) and j:
            j = j[0]
        e = j.get("error", j)
        if isinstance(e, dict):
            return e.get("message") or json.dumps(e)[:400]
        return str(e)[:400]
    except ValueError:
        return text[:400]


MODEL_HINT = re.compile(r"(?:use|try|switch to)\s+(?:the\s+)?(?:model\s+)?[`'\"]?(?:models/)?([A-Za-z0-9][\w.:/-]*[A-Za-z0-9])", re.I)


STOPWORDS = {"with", "the", "this", "that", "model", "models", "instead", "another", "a", "an", "it", "our", "latest"}
RETIRED = ("not found", "no longer available", "is not available", "not available to", "does not exist",
           "unknown model", "invalid model", "decommissioned", "deprecated", "has been retired", "was retired")


def _model_problem(e: "LLMError", model: str) -> "LLMError | None":
    """A 404/400 that says the model itself is gone becomes an error naming the fix.
    Refusals about a parameter (thinking, reasoning, temperature, tokens) are not this."""
    status = getattr(e, "status", None)
    body = (getattr(e, "body", "") or str(e))
    low = body.lower()
    if status not in (400, 404) or "model" not in low:
        return None
    if any(w in low for w in ("thinking", "reasoning", "budget", "temperature", "max_tokens",
                              "max_completion_tokens", "parameter", "argument")):
        return None
    if not any(w in low for w in RETIRED):
        return None
    suggested = ""
    for m in MODEL_HINT.finditer(_short_error(body)):
        cand = m.group(1).rstrip(".")
        if (cand.lower() not in STOPWORDS and cand.lower() != (model or "").lower()
                and len(cand) >= 4 and any(ch.isdigit() or ch == "-" for ch in cand)):
            suggested = cand
            break
    msg = f"The model “{model}” is not available for this key."
    msg += (f" The provider suggests “{suggested}”." if suggested else "")
    msg += " Pick another in Settings → AI provider → Load models."
    err = LLMError(msg)
    err.status, err.body, err.fix = status, body, {"kind": "model", "model": suggested}
    return err


def _token_param(ai: dict) -> str:
    p = ai.get("token_param", "auto")
    if p != "auto":
        return p
    return config.PROVIDERS.get(ai.get("provider"), {}).get("token_param", "max_tokens")


def chat(ai: dict, messages: list[dict], log=lambda *_: None, tools: list[dict] | None = None) -> dict:
    """Sends messages; returns {"text", "tool_calls", "message", "usage", "model"}.
    With `tools` (OpenAI function-calling format) the model may answer with tool calls. Adapts to providers that
    reject temperature or a token-limit parameter, and backs off on rate limits."""
    key = config.get_api_key(ai)
    if ai.get("auth", "bearer") != "none" and not key:
        raise LLMError("No API key is set (Settings → AI provider).")
    headers = _headers(ai, key)
    url = _url(ai, "chat/completions")
    body = {"model": ai.get("model") or "", "messages": messages}
    if not body["model"]:
        raise LLMError("No model is set (Settings → AI provider).")
    if ai.get("send_temperature", True):
        body["temperature"] = float(ai.get("temperature", 0.2))
    effort = (ai.get("reasoning_effort") or "auto").lower()
    if effort == "auto":
        effort = config.PROVIDERS.get(ai.get("provider"), {}).get("reasoning_auto", "default")
    if effort in ("none", "minimal", "low", "medium", "high"):
        body["reasoning_effort"] = effort
    if tools:
        body["tools"] = tools
        body["tool_choice"] = "auto"
    tp = _token_param(ai)
    if int(ai.get("max_output_tokens") or 0) > 0:
        body[tp] = int(ai["max_output_tokens"])

    tries = 0
    adjusted = set()
    while True:
        try:
            r = _request(url, headers, body, float(ai.get("request_timeout", 240)))
            break
        except LLMError as e:
            status = getattr(e, "status", None)
            low = (getattr(e, "body", "") or str(e)).lower()
            if (status == 400 and "reasoning_effort" in body and "reasoning_effort" not in adjusted
                    and any(w in low for w in ("reasoning", "thinking", "budget", "effort"))):
                adjusted.add("reasoning_effort")
                if body["reasoning_effort"] == "none":   # some models can't switch thinking off: try low
                    body["reasoning_effort"] = "low"
                    log("Model can't turn thinking off; retrying with low reasoning effort.")
                else:
                    body.pop("reasoning_effort")
                    log("Provider rejected reasoning_effort; retrying without it.")
                continue
            if status == 400 and "temperature" in low and "temperature" in body and "temperature" not in adjusted:
                body.pop("temperature")
                adjusted.add("temperature")
                log("Provider rejected temperature; retrying without it.")
                continue
            if status == 400 and tp in body and tp not in adjusted and (tp in low or "max_tokens" in low or "max_completion_tokens" in low):
                other = "max_tokens" if tp == "max_completion_tokens" else "max_completion_tokens"
                body[other] = body.pop(tp)
                adjusted.add(tp)
                tp = other
                log(f"Provider wants {other}; retrying.")
                continue
            better = _model_problem(e, body["model"])
            if better:
                raise better from None
            if status in (429, 500, 502, 503, 504) and tries < int(ai.get("retries_on_rate_limit", 3)):
                tries += 1
                wait = float(getattr(e, "retry_after", None) or 0) or min(60, 5 * 2 ** tries)
                log(f"{e} — waiting {wait:.0f} s and retrying ({tries}).")
                time.sleep(wait)
                continue
            raise
    try:
        choice = r["choices"][0]
        msg = choice.get("message") or {}
        text = msg.get("content")
        if isinstance(text, list):  # some providers return content parts
            text = "".join(p.get("text", "") for p in text if isinstance(p, dict))
        text = text or ""
        calls = msg.get("tool_calls") or []
    except (KeyError, IndexError, TypeError, AttributeError):
        raise LLMError(f"Unexpected answer from the provider: {json.dumps(r)[:400]}") from None
    if not text.strip() and not calls:
        reason = choice.get("finish_reason")
        raise LLMError(f"The model returned no text (finish_reason={reason}). Try a larger token limit or another model.")
    # The assistant turn as it must be sent back with the tool results.
    echo = {"role": "assistant", "content": text or None}
    if calls:
        echo["tool_calls"] = [{"id": c.get("id") or f"call_{i}", "type": "function",
                               "function": {"name": c["function"]["name"],
                                            "arguments": c["function"].get("arguments") or "{}"}}
                              for i, c in enumerate(calls)]
        for k in ("reasoning_details", "reasoning_content"):  # some providers need these echoed back
            if msg.get(k):
                echo[k] = msg[k]
    return {"text": text, "tool_calls": echo.get("tool_calls", []), "message": echo,
            "usage": r.get("usage") or {}, "model": r.get("model") or body["model"]}


def list_models(ai: dict) -> list[str]:
    key = config.get_api_key(ai)
    r = _request(_url(ai, "models"), _headers(ai, key), None, 30)
    items = r.get("data") if isinstance(r, dict) else r
    names = []
    for m in items or []:
        mid = m.get("id") if isinstance(m, dict) else str(m)
        if mid:
            names.append(mid.removeprefix("models/"))
    return sorted(set(names))


def test_connection(ai: dict) -> dict:
    t0 = time.time()
    r = chat(ai, [{"role": "user", "content": "Reply with the single word: ready"}])
    return {"ok": True, "model": r["model"], "reply": r["text"].strip()[:80], "seconds": round(time.time() - t0, 1)}
