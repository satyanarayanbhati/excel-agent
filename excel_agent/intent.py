"""Up-front check: does an instructions-only request look like spreadsheet work?

Runs on the user's computer before any AI call, so an unrelated request ("what's the
capital of France?", "write a poem") costs no API credit. It only applies to jobs with
no spreadsheet attached: a question about an attached file is always spreadsheet work.
A request can always be sent anyway (Home's "Send anyway", or "#mode: build" as the
first line of a request file).
"""
from __future__ import annotations

import re

# Words that mean spreadsheet work: a workbook to build, data to handle, numbers to work out.
SHEET = re.compile(r"""\b(
    excel|spreadsheets?|workbooks?|worksheets?|sheets?|xlsx?|csv|tsv|ods|tables?|columns?|rows?|cells?|
    formulas?|functions?|vlookup|xlookup|sumifs?|countifs?|pivot\w*|charts?|graphs?|dashboards?|
    budgets?|planners?|trackers?|tracking|track|registers?|ledgers?|invoices?|bills?|receipts?|
    calculators?|calculat\w*|comput\w*|forecasts?|projections?|models?|templates?|schedules?|rota|roster|timesheets?|
    attendance|payroll|salar(y|ies)|expenses?|income|costs?|prices?|pricing|profit|loss|p&l|revenue|sales|
    inventory|stock|orders?|customers?|clients?|vendors?|suppliers?|products?|items?|accounts?|
    balance|cash\s*flow|loans?|emi|interest|mortgage|amorti[sz]\w*|depreciation|gst|vat|tax(es)?|
    marks|grades|scores|results|totals?|sums?|averages?|percent\w*|ratios?|growth|kpis?|metrics?|
    data(set)?|records?|entries|list(s|ing)?|log|summar\w*|reports?|analy[sz]\w*|compare|comparison|
    clean\w*|merge|combine|consolidat\w*|dedupe|duplicates?|sort|filter|split|transpose|format\w*|
    monthly|weekly|quarterly|yearly|annual|fy|financial
)\b""", re.I | re.X)

# Clearly something else: general knowledge, chat, writing, or actions outside spreadsheets.
OTHER = re.compile(r"""(
    \b(hi|hello|hey|thanks|thank\s+you|good\s+(morning|night|evening))\b|
    \bwho\s+(is|was|are|won)\b|\bcapital\s+of\b|\bweather\b|\bnews\b|\bjoke\b|\bmeaning\s+of\s+life\b|
    \bwrite\s+(me\s+)?(a\s+|an\s+)?(poem|story|song|essay|letter|email|mail|tweet|post|speech|lyrics)\b|
    \btranslate\b|\brecipe\b|\bhoroscope\b|\bmovie\b|\bsing\b|
    \bsend\s+(an?\s+)?(e-?mail|message|sms|whatsapp)\b|\bbook\s+(a\s+)?(flight|ticket|hotel|cab|table)\b|
    \bplay\s+(a\s+)?(song|music|game)\b|\bhow\s+are\s+you\b|\bwhat\s+can\s+you\s+do\b
)""", re.I | re.X)

EXAMPLES = [
    "Make a monthly household budget for 2027 with income, fixed costs and savings rate.",
    "Build an invoice register with GST at 18% and a running total.",
    "Attach sales.xlsx and ask: total by region and month, with a chart.",
]


def check(text: str) -> dict:
    """Returns {"ok": bool, "reason": str, "examples": [...]} for an instructions-only request."""
    t = (text or "").strip()
    if not t:
        return {"ok": False, "reason": "There are no instructions.", "examples": EXAMPLES}
    if re.match(r"\s*#\s*mode\s*:", t, re.I):
        return {"ok": True, "reason": "", "examples": []}
    sheet_hits = len(SHEET.findall(t))
    other_hit = OTHER.search(t)
    if sheet_hits and not other_hit:
        return {"ok": True, "reason": "", "examples": []}
    if sheet_hits >= 2:  # e.g. "send me a budget tracker" still names spreadsheet work twice
        return {"ok": True, "reason": "", "examples": []}
    if other_hit:
        reason = (f"“{other_hit.group(0).strip()}” isn't spreadsheet work. Excel Agent only works with spreadsheets: "
                  "it builds workbooks and works on files you attach. It doesn't chat, answer general questions "
                  "or act outside Excel.")
    else:
        reason = ("This doesn't look like spreadsheet work. Excel Agent builds workbooks and works on files you "
                  "attach; it doesn't chat or answer general questions.")
    return {"ok": False, "reason": reason, "examples": EXAMPLES}
