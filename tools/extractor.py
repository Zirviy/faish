"""
tools/extractor.py
──────────────────
Extracts IS, BS, CFS line items from identified PDF pages.

PRIMARY: Groq llama-3.3-70b-versatile (free)
FALLBACK: Claude Haiku (text) → Gemini

KEY ACCURACY FIX vs old version:
  Old: pdfplumber.extract_text()          → flattens 2-column table into 1 column
                                            → LLM sees labels and values on SEPARATE lines
                                            → causes label-shift errors

  New: pdfplumber.extract_text(layout=True) → preserves horizontal spacing
                                             → LLM sees:
       "Revenue from Operations          5,432.10    4,201.30"
                                            → correct label-value pairing every time

FIXES IN THIS VERSION:
  FIX-A  EPS is per-share: _apply_multiplier() now skips EPS rows.
         Old code divided ₹7.80/share by 100 → 0.078, now outputs 7.80 correctly.
  FIX-B  Prompt Rule 3 (PAT attribution trap) made more explicit: clearly states
         "Profit for the year attributable to X" must NOT be labelled as PAT.
  FIX-C  Same-page hint added for PDFs where BS and IS share a page (FY2025 style).
  FIX-D  Unit anomaly safety-net: if values look like unconverted Lakhs, auto ÷100.

SETUP:
  pip install groq pdfplumber openpyxl
  export GROQ_API_KEY="gsk_..."
"""

import json
import re
import os
import pdfplumber
from typing import Optional

from tools.page_finder import find_statement_pages, clean_page_text


# ── Currency detection ─────────────────────────────────────────────────────────
#
# ORDER MATTERS: Lakh/Lac is checked BEFORE Crore so that a document header that
# says "all figures in ₹ Lakhs" is not overridden by a single word "crore" that
# might appear in a note elsewhere on the page.

_CURRENCY_CHECKS = [
    # ── Lakh / Lacs — CHECKED FIRST to prevent "crore" notes in Lakh docs
    (r"all amounts? in (?:indian )?rupees? (?:lakhs?|lacs?)"
     r"|₹\s*in (?:lakhs?|lacs?)"
     r"|inr\s*(?:lakh|lac)\b"
     r"|rs\.?\s*(?:lakhs?|lacs?)\b"
     r"|(?:amounts?\s+(?:are\s+)?(?:stated\s+)?in|figures?\s+in|expressed\s+in)"
     r"\s+(?:indian\s+rupees?\s+)?(?:lakhs?|lacs?)"
     r"|\((?:rs\.?|₹|inr)\s*in\s*(?:lakhs?|lacs?)\)"
     r"|\blacs\b|\blac\b|\blakhs?\b",              0.01,   "INR Lakh"),
    # ── Crore
    (r"all amounts? in (?:indian )?rupees? crores?"
     r"|₹\s*in crores?"
     r"|inr\s*cr\b|rs\.?\s*cr\b"
     r"|(?:amounts?\s+(?:are\s+)?(?:stated\s+)?in|figures?\s+in|expressed\s+in)"
     r"\s+(?:indian\s+rupees?\s+)?crores?"
     r"|\((?:rs\.?|₹|inr)\s*in\s*crores?\)"
     r"|\bcrores?\b",                               1.0,    "INR Cr"),
    # ── Million
    (r"all amounts? in (?:indian )?rupees? million"
     r"|all amounts? in million|₹\s*in millions?"
     r"|inr\s*mn\b|rs\.?\s*mn\b|\bmillions?\b|\bmn\b",  0.1,    "INR Mn"),
    # ── Thousands
    (r"all amounts? in (?:indian )?rupees? thousand"
     r"|\bthousands?\b",                                  0.0001, "INR Thousands"),
]


def _detect_currency(pdf_path: str, page_indices: list) -> tuple:
    """
    Detect the currency unit used in this PDF.

    Two-phase scan:
      Phase 1 — statement pages + their immediate headers (first 30 lines of
                each page).  This catches declarations printed on the face of
                the statement (the most reliable source).
      Phase 2 — wider context: first 20 pages of the PDF + ±5 pages around
                each statement page.  This catches declarations on a preceding
                'Notes' or 'Basis of Presentation' page.
    """
    with pdfplumber.open(pdf_path) as pdf:
        total = len(pdf.pages)

        # Phase 1: header lines of each statement page
        stmt_headers = ""
        for idx in page_indices:
            if idx < total:
                text = pdf.pages[idx].extract_text() or ""
                stmt_headers += "\n".join(text.splitlines()[:30]) + "\n"

        tl = stmt_headers.lower()
        for pattern, mult, label in _CURRENCY_CHECKS:
            if re.search(pattern, tl):
                return mult, label

        # Phase 2: broader scan
        scan_set: set = set(range(min(20, total)))
        for idx in page_indices:
            scan_set.update(range(max(0, idx - 5), min(total, idx + 5)))

        broad_text = ""
        for idx in sorted(scan_set):
            broad_text += (pdf.pages[idx].extract_text() or "") + "\n"

        tl2 = broad_text.lower()
        for pattern, mult, label in _CURRENCY_CHECKS:
            if re.search(pattern, tl2):
                return mult, label

    return 1.0, "INR Cr"


# ── Layout-preserving text extraction ─────────────────────────────────────────

def _extract_pages_text(pdf_path: str, page_indices: list) -> str:
    """
    Extract text with layout=True to preserve column alignment.

    Plain extract_text() collapses:
        Revenue from Operations    5,432    4,201
    into:
        Revenue from Operations
        5,432
        4,201
    causing the LLM to assign 5,432 to the NEXT label it sees.

    layout=True keeps horizontal spacing, so it reads:
        Revenue from Operations          5,432.10     4,201.30
    The LLM can then correctly pair each number with its label.
    """
    chunks = []
    with pdfplumber.open(pdf_path) as pdf:
        for idx in page_indices:
            if idx >= len(pdf.pages):
                continue
            page = pdf.pages[idx]

            try:
                layout_text = page.extract_text(layout=True) or ""
            except Exception:
                layout_text = ""

            plain_text = page.extract_text() or ""
            raw     = layout_text if len(layout_text) >= len(plain_text) else plain_text
            cleaned = clean_page_text(raw)
            chunks.append(f"--- PAGE {idx+1} ---\n{cleaned}\n")

    return "\n".join(chunks)


# ── System prompt ──────────────────────────────────────────────────────────────

_SYSTEM_PROMPT = (
    "You are a financial data extraction specialist for Indian annual reports. "
    "You ALWAYS return valid JSON only — no markdown, no preamble, no explanation. "
    "All numbers must be plain floats/ints (no commas, no ₹ symbol, no units). "
    "Negatives use minus sign. Blank/nil/dash means null."
)

_STMT_NAMES = {
    "IS":  "Statement of Profit and Loss",
    "BS":  "Balance Sheet",
    "CFS": "Cash Flow Statement",
}


# ── Extraction prompt ──────────────────────────────────────────────────────────

def _make_prompt(stmt: str, text: str, currency_unit: str,
                 same_page_hint: bool = False) -> str:
    # FIX-C: same-page hint for PDFs where BS and IS share one page
    same_page_note = ""
    if same_page_hint:
        same_page_note = f"""
══════════════════════════════════════════════
IMPORTANT — TWO STATEMENTS ON SAME PAGE
══════════════════════════════════════════════
This page contains BOTH the Balance Sheet AND the Statement of Profit and Loss
printed side-by-side. Extract ONLY the {_STMT_NAMES[stmt]}. Ignore all columns
belonging to the other statement.
"""

    return f"""Extract ALL line items from the Consolidated {_STMT_NAMES[stmt]}.
{same_page_note}
══════════════════════════════════════════════
HOW TO READ THE TEXT (CRITICAL — read this first)
══════════════════════════════════════════════
The text below uses spaces to preserve the original table layout.
Each data row looks like this (label LEFT, values RIGHT on the SAME line):

  Revenue from Operations                 5,432.10     4,201.30
  Other Income                              123.45        98.00
  Total Income                            5,555.55     4,299.30
  Employee Benefit Expenses               1,100.00       950.25

Rule: take the VALUE from the SAME LINE as its LABEL. Never from a different line.
"Particulars" is a column header — it is NOT a row label. Never use it as a label.

══════════════════════════════════════════════
RULE 1 — CONSOLIDATED ONLY
══════════════════════════════════════════════
Use CONSOLIDATED statements only. If Standalone tables also appear, ignore them.
Consolidated figures are larger and the heading says "Consolidated".

══════════════════════════════════════════════
RULE 2 — BOTH YEAR COLUMNS
══════════════════════════════════════════════
Two year columns exist (e.g. FY2024 and FY2023). Extract BOTH for every row.
Use null only if a cell is genuinely blank or a dash (—).
Year format: "2023-24" → "FY2024", "2022-23" → "FY2023".

══════════════════════════════════════════════
RULE 3 — PAT vs ATTRIBUTION ROWS (CRITICAL TRAP)
══════════════════════════════════════════════
The P&L has this structure — use EXACT labels:

  Profit for the year           9,350    ← Label: "Profit for the year"  → GROUP TOTAL = PAT

  Profit for the year attributable to:    ← This is a SECTION HEADER, not a data row
    Owners of the Company       8,986    ← Label: "Owners of the Company"
    Non-controlling interests     364    ← Label: "Non-controlling interests"

  Other comprehensive income / (loss)
    [sub-items...]
  Total OCI                       178

  Total comprehensive income    9,528    ← Label: "Total comprehensive income"
  Attributable to:
    Owners of the Company       9,110    ← Second "Owners of the Company" row
    Non-controlling interests     418    ← Second "Non-controlling interests" row

RULE: Extract EVERY row with its EXACT label as it appears. Do NOT relabel
"Owners of the Company" as PAT. Do NOT relabel "Non-controlling interests" as PAT.
"Profit for the year" and "Profit for the year attributable to X" are DIFFERENT rows.

══════════════════════════════════════════════
RULE 4 — EPS (Earnings Per Share)
══════════════════════════════════════════════
EPS values (Basic, Diluted) are in ₹ per share — they are NOT monetary amounts.
Extract them exactly as printed (e.g., "7.80" → 7.80, not divided by any factor).

══════════════════════════════════════════════
RULE 5 — NUMBERS
══════════════════════════════════════════════
Currency: {currency_unit}. Extract as-is, no conversion.
Strip commas, ₹, spaces. Brackets ( ) or negative sign = negative float.

RETURN ONLY THIS JSON — no markdown fences, no explanation:
{{
  "statement_type": "{stmt}",
  "entity": "Consolidated",
  "years_found": ["FY2024", "FY2023"],
  "line_items": [
    {{"label": "Revenue from Operations", "values": {{"FY2024": 6705.47, "FY2023": 5231.00}}}},
    {{"label": "Employee Benefit Expenses","values": {{"FY2024": 1234.56, "FY2023":  987.00}}}},
    {{"label": "Profit for the year",      "values": {{"FY2024":  832.10, "FY2023":  612.00}}}},
    {{"label": "Owners of the Company",   "values": {{"FY2024":  799.00, "FY2023":  583.00}}}},
    {{"label": "Non-controlling interests","values": {{"FY2024":   33.10, "FY2023":   29.00}}}}
  ]
}}

Include every row: subtotals, grand totals, section headers with values, EPS.
Preserve the exact order rows appear in the PDF.

TEXT TO EXTRACT:
{text}"""


# ── LLM clients ────────────────────────────────────────────────────────────────

def _call_groq(prompt: str) -> dict:
    """Groq — primary, free."""
    from groq import Groq
    import time

    api_key = os.environ.get("GROQ_API_KEY")
    if not api_key:
        raise ValueError("GROQ_API_KEY not set")

    client = Groq(api_key=api_key)
    models = ["llama-3.3-70b-versatile", "llama-3.1-70b-versatile", "llama-3.1-8b-instant"]
    last_error = None

    for model in models:
        try:
            full_prompt = f"{_SYSTEM_PROMPT}\n\n{prompt}"
            response = client.chat.completions.create(
                model=model,
                messages=[{"role": "user", "content": full_prompt}],
                temperature=0.0,
                max_tokens=8192,
            )
            raw = response.choices[0].message.content.strip()
            raw = re.sub(r"^```(?:json)?\s*", "", raw, flags=re.M)
            raw = re.sub(r"\s*```\s*$",       "", raw, flags=re.M)
            result = json.loads(raw)
            print(f"    ✓ Groq ({model})")
            return result

        except json.JSONDecodeError:
            print(f"    ✗ {model}: JSON parse error — trying next")
            last_error = None
            continue

        except Exception as e:
            err = str(e)
            last_error = e
            if "429" in err or "rate_limit" in err.lower():
                m = re.search(r"try again in\s+([\d.]+)s", err, re.I)
                wait = min(float(m.group(1)) + 3, 65) if m else 35
                print(f"    ⏳ {model} rate limited — waiting {int(wait)}s...")
                time.sleep(wait)
                try:
                    response = client.chat.completions.create(
                        model=model,
                        messages=[{"role": "user", "content": full_prompt}],
                        temperature=0.0,
                        max_tokens=8192,
                    )
                    raw = response.choices[0].message.content.strip()
                    raw = re.sub(r"^```(?:json)?\s*", "", raw, flags=re.M)
                    raw = re.sub(r"\s*```\s*$",       "", raw, flags=re.M)
                    result = json.loads(raw)
                    print(f"    ✓ Groq ({model}) after wait")
                    return result
                except Exception as e2:
                    last_error = e2
                    continue
            elif any(x in err for x in ("model_not_active", "404", "not found")):
                print(f"    ✗ {model}: unavailable — trying next")
                continue
            else:
                print(f"    ✗ {model}: {err[:100]} — trying next")
                continue

    raise RuntimeError(f"All Groq models failed. Last: {last_error}")


def _call_claude_text(prompt: str) -> dict:
    """Claude Haiku text — optional fallback."""
    import anthropic
    client = anthropic.Anthropic(api_key=os.environ["ANTHROPIC_API_KEY"])
    response = client.messages.create(
        model="claude-haiku-4-5-20251001",
        max_tokens=8192,
        system=_SYSTEM_PROMPT,
        messages=[{"role": "user", "content": prompt}],
    )
    raw = response.content[0].text.strip()
    raw = re.sub(r"^```(?:json)?\s*", "", raw)
    raw = re.sub(r"\s*```$",          "", raw)
    result = json.loads(raw)
    print(f"    ✓ Claude Haiku (fallback)")
    return result


def _call_gemini(prompt: str) -> dict:
    """Gemini — last-resort fallback."""
    from google import genai
    from google.genai import types
    import time

    api_key = os.environ.get("GEMINI_API_KEY")
    if not api_key:
        raise ValueError("GEMINI_API_KEY not set")

    client = genai.Client(api_key=api_key)
    last_error = None

    for model in ["gemini-2.0-flash-lite", "gemini-2.0-flash", "gemini-1.5-flash"]:
        try:
            response = client.models.generate_content(
                model=model,
                contents=f"{_SYSTEM_PROMPT}\n\n{prompt}",
                config=types.GenerateContentConfig(temperature=0.0, max_output_tokens=8192),
            )
            raw = response.text.strip()
            raw = re.sub(r"^```(?:json)?\s*", "", raw, flags=re.M)
            raw = re.sub(r"\s*```\s*$",       "", raw, flags=re.M)
            result = json.loads(raw)
            print(f"    ✓ Gemini ({model})")
            return result
        except Exception as e:
            err = str(e)
            last_error = e
            if "limit: 0" in err or "404" in err or "NOT_FOUND" in err:
                print(f"    ✗ {model}: not available")
                continue
            if "429" in err or "RESOURCE_EXHAUSTED" in err:
                m = re.search(r"retry in\s+(\d+)s", err, re.I)
                time.sleep(min(int(m.group(1)) + 5, 90) if m else 60)
                continue
            print(f"    ✗ {model}: {err[:80]}")
            continue

    raise RuntimeError(f"All Gemini models failed. Last: {last_error}")


def _call_llm(prompt: str, max_retries: int = 2) -> dict:
    """Priority: Groq → Claude Haiku → Gemini."""
    errors = []
    for attempt in range(max_retries + 1):
        if attempt > 0:
            print(f"    ⚠  Retrying (attempt {attempt+1}/{max_retries+1})...")

        if os.environ.get("GROQ_API_KEY"):
            try:
                return _call_groq(prompt)
            except Exception as e:
                errors.append(f"Groq: {e}")

        if os.environ.get("ANTHROPIC_API_KEY"):
            try:
                return _call_claude_text(prompt)
            except Exception as e:
                errors.append(f"Claude: {e}")

        if os.environ.get("GEMINI_API_KEY"):
            try:
                return _call_gemini(prompt)
            except Exception as e:
                errors.append(f"Gemini: {e}")

    raise RuntimeError(
        f"All LLMs failed after {max_retries+1} attempts.\n" + "\n".join(errors)
    )


# ── Value normalization ────────────────────────────────────────────────────────

# FIX-A: EPS (Earnings Per Share) is a per-share ratio — it must NEVER be scaled
# by the currency multiplier. Old code divided ₹7.80/share by 100 → 0.078.
_EPS_LABELS_RE = re.compile(
    r"\beps\b"
    r"|earnings\s+per\s+(?:equity\s+)?share"
    r"|\bbasic\s+eps\b"
    r"|\bdiluted\s+eps\b"
    r"|\bbasic\b.{0,30}\bper\s+share\b"
    r"|\bdiluted\b.{0,30}\bper\s+share\b"
    r"|\bbasic\s+\(in\s+[₹`]?\)"
    r"|\bdiluted\s+\(in\s+[₹`]?\)",
    re.I,
)


def _apply_multiplier(line_items: list, multiplier: float) -> list:
    """Apply currency multiplier to all line items EXCEPT EPS rows."""
    if multiplier == 1.0:
        return line_items
    for item in line_items:
        label = item.get("label", "")
        if _EPS_LABELS_RE.search(label):
            # EPS is dimensionless (₹/share) — conversion factor must not apply
            continue
        item["values"] = {
            yr: (round(v * multiplier, 2) if isinstance(v, (int, float)) else v)
            for yr, v in item.get("values", {}).items()
        }
    return line_items


def _normalize_years(line_items: list) -> list:
    for item in line_items:
        normalized = {}
        for yr, v in item.get("values", {}).items():
            m = re.search(r"(20\d{2})", str(yr))
            normalized[f"FY{m.group(1)}" if m else yr] = v
        item["values"] = normalized
    return line_items


# ── Post-extraction unit anomaly check ────────────────────────────────────────
# FIX-D: Safety net for cases where currency detection returned "INR Cr" but
# the PDF actually used Lakhs. If key metrics look unreasonably large,
# auto-apply ÷100 and warn loudly.

_UNIT_ANOMALY_IS_THRESHOLD  = 1_000_000   # Revenue in "Cr" that is actually Lakhs
_UNIT_ANOMALY_BS_THRESHOLD  = 2_000_000   # Total Assets


def _check_and_fix_units(line_items: list, year: str, stmt: str) -> list:
    val_map: dict = {}
    for item in line_items:
        lbl = (item.get("label") or "").lower().strip()
        v = (item.get("values") or {}).get(year)
        if v is not None and isinstance(v, (int, float)):
            val_map[lbl] = v

    flag = False
    if stmt == "IS":
        rev = next((v for k, v in val_map.items() if "revenue from operations" in k), None)
        if rev is not None and rev > _UNIT_ANOMALY_IS_THRESHOLD:
            flag = True
    elif stmt == "BS":
        ta = next((v for k, v in val_map.items() if "total assets" in k), None)
        if ta is not None and ta > _UNIT_ANOMALY_BS_THRESHOLD:
            flag = True

    if flag:
        print(f"    ⚠  UNIT ANOMALY in {stmt} {year}: values appear to be in Lakhs "
              f"(not converted). Auto-applying ÷100 correction...")
        line_items = _apply_multiplier(line_items, 0.01)

    return line_items


# ── Entity sanity check ────────────────────────────────────────────────────────

def _validate_entity(stmt_data: dict, stmt: str, year: str) -> bool:
    items = stmt_data.get("line_items", [])
    if not items:
        return True
    val_map = {}
    for item in items:
        lbl = (item.get("label") or "").lower().strip()
        for yr, v in (item.get("values") or {}).items():
            if v is not None and yr == year:
                val_map[lbl] = v
    if stmt == "IS":
        rev = next((v for k, v in val_map.items() if "revenue from operations" in k), None)
        if rev is not None and rev < 1000:
            print(f"    ⚠  Revenue={rev} Cr — may be standalone. Verify IS pages.")
            return False
    if stmt == "BS":
        ta = next((v for k, v in val_map.items() if "total assets" in k), None)
        if ta is not None and ta < 2000:
            print(f"    ⚠  Total Assets={ta} Cr — may be standalone. Verify BS pages.")
            return False
    return True


# ── Same-page detection ────────────────────────────────────────────────────────

def _stmts_share_page(page_map: dict) -> bool:
    """Returns True if any two statements start on the same page."""
    starts = [pages[0] for pages in page_map.values() if pages]
    return len(starts) != len(set(starts))


# ── Main entry point ───────────────────────────────────────────────────────────

def extract_year(pdf_path: str, year: str) -> dict:
    """
    Extract IS, BS, CFS from one PDF.
    Uses layout=True text extraction + Groq as primary LLM.
    """
    print(f"  → Locating statement pages (local, no API)...")
    page_map = find_statement_pages(pdf_path)

    all_pages = [p for pages in page_map.values() for p in pages]
    mult, unit = _detect_currency(pdf_path, all_pages)
    if mult != 1.0:
        print(f"  → Currency: {unit} (÷{int(1/mult)} → INR Cr)")
    else:
        print(f"  → Currency: {unit} (no conversion needed)")

    # FIX-C: detect same-page layouts (e.g. Fortis FY2025, Apollo FY2025)
    shared_page = _stmts_share_page(page_map)
    if shared_page:
        print(f"  → Same-page layout detected: BS and IS share a page. Hint added to prompts.")

    result = {"year": year, "currency": "INR Cr"}

    for stmt in ["IS", "BS", "CFS"]:
        pages_1b = [p + 1 for p in page_map[stmt]]
        print(f"  → Extracting {stmt} from pages {pages_1b}...")

        text   = _extract_pages_text(pdf_path, page_map[stmt])
        prompt = _make_prompt(stmt, text, unit, same_page_hint=shared_page)
        data   = _call_llm(prompt)

        items = data.get("line_items", [])
        items = _apply_multiplier(items, mult)
        items = _normalize_years(items)
        items = _check_and_fix_units(items, year, stmt)
        data["line_items"] = items

        result[stmt]       = data
        result["currency"] = "INR Cr"

        years_found = data.get("years_found", [year])
        print(f"    ✓ {stmt}: {len(items)} items | years: {years_found}")
        _validate_entity(data, stmt, year)

    return result


def dict_to_rows(data: dict) -> list:
    return [
        (item.get("label", "?"), item.get("values", {}))
        for item in data.get("line_items", [])
    ]