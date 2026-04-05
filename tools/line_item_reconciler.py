"""
tools/line_item_reconciler.py
──────────────────────────────
Reconciles LLM-extracted line items across multiple years into a clean
canonical structure for Excel output.

Key design decisions:
  1. Regex overrides run BEFORE fuzzy matching for known-ambiguous labels
  2. Highest-score wins (not first-wins) — prevents low-score mismatches
     from blocking the correct high-score match
  3. Duplicate raw labels (e.g. "Borrowings" × 2 in BS) remapped by position
  4. Trade Payables sub-items are SUMMED per-source-year only (FIX: prevents
     cross-PDF double counting from comparative year re-processing)
  5. CFS Finance Costs / D&A forced positive (add-backs in indirect method)

FIXES IN THIS VERSION:
  FIX-1  IS blocklist: removed `r"\binventor"` — it was blocking "Changes in
          Inventories" which is a valid IS line item.
  FIX-2  CFS blocklist: removed `r"\btrade\s+receivable"` and
          `r"\btrade\s+payable"` — these were blocking working-capital-change
          items before the WC override could fire, causing all WC items to be
          dropped from the reconciled CFS.
  FIX-3  PAT regex: added negative lookahead `(?!\s*attributable)` so
          "Profit for the year attributable to non-controlling interests"
          no longer maps to PAT. Without this fix the NCI attribution row
          overwrites the true PAT value.
  FIX-4  IS overrides: added explicit patterns for NCI-attribution and
          Owners-attribution rows BEFORE the generic PAT pattern so they
          are captured under their own canonicals first.
  FIX-5  Trade Payables cross-year double-counting: `is_tp_subitem` now
          requires `val_year_norm == year` (only sum sub-items from the
          current PDF's primary year). Comparative-year sub-items fall
          through to score-wins logic and cannot inflate the sum.
  FIX-6  Non-Current Financial Assets → duplicate remap to
          "Other Current Financial Assets" so the current-section "Other
          financial assets" is not mis-classified as non-current.
          Added "Other Current Financial Assets" to CANONICAL_BS.
  FIX-7  CFS: added Net CFO / CFI / CFF explicit overrides (these were
          previously matched only by fuzzy, which was unreliable and caused
          all four Net CFO rows to be missing from the reconciled output).
  FIX-8  CFS: added explicit overrides for Opening Cash, Closing Cash,
          Net Change in Cash, Proceeds from Borrowings, Repayment, Interest
          Paid, Dividends Paid, Payments for PPE, and Lease Repayments.
  FIX-9  Primary-year preference: when scores are equal, the value from
          the PDF whose primary year matches the value year wins. Prevents
          comparative-year data from overriding primary-year data.
  FIX-10 IS: "Changes in Inventories" whitelist added alongside blocklist
          removal, to make intent explicit.
"""

import re
from difflib import SequenceMatcher
from collections import defaultdict
from typing import Any, Optional


# ── Canonical line items per statement ────────────────────────────────────────

CANONICAL_IS = [
    "Revenue from Operations",
    "Other Income",
    "Total Income",
    "Cost of Materials & Consumables",
    "Purchases of Stock-in-Trade",
    "Changes in Inventories",
    "Employee Benefit Expenses",
    "Finance Costs",
    "Depreciation & Amortisation",
    "Other Operating Expenses",
    "Total Expenses",
    "Profit Before Exceptional Items & Tax",
    "Exceptional Items",
    "Profit Before Tax (PBT)",
    "Tax Expense — Current",
    "Tax Expense — Deferred",
    "Total Tax Expense",
    "Profit After Tax (PAT)",
    "Non-Controlling Interest (Minority)",
    "Profit Attributable to Owners",
    "Other Comprehensive Income (OCI)",
    "Total Comprehensive Income",
    "NCI — Total Comprehensive Income",
    "Owners — Total Comprehensive Income",
    "Basic EPS",
    "Diluted EPS",
]

CANONICAL_BS = [
    # Non-Current Assets
    "Property, Plant & Equipment (Net)",
    "Capital Work-in-Progress",
    "Intangible Assets",
    "Goodwill",
    "Right-of-Use Assets",
    "Non-Current Investments",
    "Non-Current Financial Assets",
    "Deferred Tax Assets (Net)",
    "Other Non-Current Assets",
    "Total Non-Current Assets",
    # Current Assets
    "Inventories",
    "Trade Receivables",
    "Cash & Cash Equivalents",
    "Bank Balances (Other)",
    "Short-Term Investments",
    "Other Current Financial Assets",    # FIX-6: 2nd occurrence of "Other financial assets"
    "Current Tax Assets (Net)",
    "Other Current Assets",
    "Total Current Assets",
    "TOTAL ASSETS",
    # Equity
    "Share Capital",
    "Other Equity / Reserves & Surplus",
    "Total Equity (Owners)",
    "Non-Controlling Interest",
    "Total Equity",
    # Non-Current Liabilities
    "Non-Current Borrowings",
    "Lease Liabilities (Non-Current)",
    "Non-Current Provisions",
    "Deferred Tax Liabilities (Net)",
    "Other Non-Current Liabilities",
    "Total Non-Current Liabilities",
    # Current Liabilities
    "Current Borrowings / Short-Term Debt",
    "Current Lease Liabilities",
    "Trade Payables",
    "Other Financial Liabilities (Current)",
    "Other Current Liabilities",
    "Short-Term Provisions",
    "Total Current Liabilities",
    "TOTAL EQUITY & LIABILITIES",
]

CANONICAL_CFS = [
    # Operating activities
    "Profit Before Tax (PBT)",
    "Depreciation & Amortisation",
    "Finance Costs",
    "Interest Income",
    "Other Non-Cash Adjustments",
    "Operating Profit Before Working Capital Changes",
    "Changes in Working Capital — Trade Receivables",
    "Changes in Working Capital — Inventories",
    "Changes in Working Capital — Financial Assets",
    "Changes in Working Capital — Financial Liabilities",
    "Changes in Working Capital — Provisions",
    "Cash Generated from Operations",
    "Less: Taxes Paid",
    "Net Cash from Operating Activities (CFO)",
    # Investing activities
    "Capital Expenditure (CapEx)",
    "Investment in Subsidiary",
    "Investment in Bank Deposits",
    "Proceeds from Sale of Assets",
    "Purchase of Investments",
    "Proceeds from Investments",
    "Interest & Dividend Received",
    "Other Investing Activities",
    "Net Cash from Investing Activities (CFI)",
    # Financing activities
    "Net Movement in Borrowings",
    "Proceeds from Borrowings",
    "Repayment of Borrowings",
    "Issue of Share Capital / Premium",
    "Dividends Paid",
    "Interest Paid",
    "Lease Liability Repayments",
    "Other Financing Activities",
    "Net Cash from Financing Activities (CFF)",
    # Cash position
    "Net Change in Cash",
    "Opening Cash Balance",
    "Add: Business Combination Cash",
    "Closing Cash Balance",
    "Cash & Cash Equivalents (End of Period)",
    # Reconciliation
    "Cash — Bank Current Accounts",
    "Cash — Cash in Hand",
    "Cash — Bank Deposits (Short-term)",
]

CANONICAL = {"IS": CANONICAL_IS, "BS": CANONICAL_BS, "CFS": CANONICAL_CFS}


# ── IS whitelist: items allowed through even if blocklist would catch them ─────
# FIX-1 / FIX-10: "Changes in inventories" is a valid IS line item that was
# previously blocked by the r"\binventor" blocklist entry.
_IS_WHITELIST_RE = re.compile(r"changes?\s+in\s+inventor", re.I)


# ── Strict keyword blocklists per statement ───────────────────────────────────

_BLOCKLIST = {
    "IS": [
        r"\bassets?\b", r"\bliabilit", r"\bequity\b", r"\breserves?\b",
        # FIX-1: removed r"\binventor" — blocked "Changes in Inventories"
        r"\breceivable", r"\bpayable", r"\bborrow",
        r"\bwork.in.progress\b", r"\bgoodwill\b", r"\bintangible",
        r"\bdeferred\s+tax\s+asset", r"\bshare\s+capital\b",
    ],
    "BS": [
        r"\bcash\s+from\s+operat", r"\bcash\s+from\s+invest",
        r"\bcash\s+from\s+financ", r"\bnet\s+cash\b",
    ],
    "CFS": [
        r"\btotal\s+assets\b", r"\bshare\s+capital\b",
        # FIX-2: removed r"\btrade\s+receivable" and r"\btrade\s+payable"
        # These were blocking working-capital-change items before the CFS
        # overrides could map them correctly. Result: all WC items were dropped.
    ],
}

_BLOCKLIST_COMPILED = {
    stmt: [re.compile(p, re.I) for p in patterns]
    for stmt, patterns in _BLOCKLIST.items()
}


def _is_blocked(label: str, stmt: str) -> bool:
    # FIX-1/FIX-10: whitelist check runs BEFORE blocklist for IS
    if stmt == "IS" and _IS_WHITELIST_RE.search(label):
        return False
    for pat in _BLOCKLIST_COMPILED.get(stmt, []):
        if pat.search(label):
            return True
    return False


# ── Regex overrides (run BEFORE fuzzy matching) ───────────────────────────────
# Fuzzy matching fails for ambiguous/long labels. These patterns force the
# correct canonical regardless of fuzzy score.

_REGEX_OVERRIDES = {
    # ── Income Statement overrides ────────────────────────────────────────────
    "IS": [
        # Revenue
        (re.compile(r"revenue\s+from\s+operations?", re.I),
         "Revenue from Operations"),
        (re.compile(r"other\s+income\b", re.I),
         "Other Income"),
        (re.compile(r"total\s+income\b", re.I),
         "Total Income"),
        # Expenses — order matters (most specific first)
        (re.compile(r"cost\s+of\s+(?:material|goods|pharmaceut)", re.I),
         "Cost of Materials & Consumables"),
        (re.compile(r"purchases?\s+of\s+(?:medical\s+consumable|stock.in.trade)", re.I),
         "Purchases of Stock-in-Trade"),
        (re.compile(r"changes?\s+in\s+inventor", re.I),
         "Changes in Inventories"),
        (re.compile(r"employee\s+benefit", re.I),
         "Employee Benefit Expenses"),
        (re.compile(r"finance\s+costs?\b", re.I),
         "Finance Costs"),
        (re.compile(r"depreciation\s*(?:and|&)\s*amortis", re.I),
         "Depreciation & Amortisation"),
        (re.compile(r"^other\s+expenses?\s*$", re.I),
         "Other Operating Expenses"),
        (re.compile(r"total\s+expenses?\b", re.I),
         "Total Expenses"),
        # Profitability
        (re.compile(r"profit\s+before\s+(?:exceptional|extraordinary|special)", re.I),
         "Profit Before Exceptional Items & Tax"),
        (re.compile(r"exceptional\s+(?:items?|gain|loss)", re.I),
         "Exceptional Items"),
        (re.compile(r"profit\s+before\s+tax\b", re.I),
         "Profit Before Tax (PBT)"),
        (re.compile(r"current\s+tax\b", re.I),
         "Tax Expense — Current"),
        (re.compile(r"deferred\s+tax\b(?!.*asset)", re.I),
         "Tax Expense — Deferred"),
        (re.compile(r"total\s+tax\s+expense", re.I),
         "Total Tax Expense"),
        # FIX-4: Attribution rows MUST come BEFORE generic PAT/NCI patterns.
        # Without this ordering, "Profit for the year attributable to NCI"
        # would match the PAT pattern below and overwrite the true PAT value.
        (re.compile(
            r"(?:profit|loss).{0,60}"
            r"attributable\s+to.{0,40}"
            r"(?:non.controlling|minority|nci)\b",
            re.I),
         "Non-Controlling Interest (Minority)"),
        (re.compile(
            r"(?:profit|loss).{0,60}"
            r"attributable\s+to.{0,40}"
            r"(?:owner|equity\s+holder|company|parent)\b",
            re.I),
         "Profit Attributable to Owners"),
        # FIX-3: PAT regex now has negative lookahead for "attributable" so
        # "Profit for the year attributable to NCI" no longer maps here.
        (re.compile(
            r"profit\s+(?:after\s+tax|for\s+the\s+year)\b"
            r"(?!\s*attributable|\s*\(viii|\s*\(ix|\s*\(x)",
            re.I),
         "Profit After Tax (PAT)"),
        # NCI — comprehensive income row MUST come before plain NCI.
        (re.compile(r"non.controlling.*comprehensive|nci.*comprehensive", re.I),
         "NCI — Total Comprehensive Income"),
        (re.compile(r"non.controlling\s+interest|minority\s+interest", re.I),
         "Non-Controlling Interest (Minority)"),
        (re.compile(r"profit\s+attributable\s+to\s+(?:owners|shareholders|equity)", re.I),
         "Profit Attributable to Owners"),
        (re.compile(r"equity\s+holders\s+of\s+the\s+(?:company|parent)", re.I),
         "Profit Attributable to Owners"),
        (re.compile(r"^owners?\s+of\s+the\s+(?:company|parent)\s*$", re.I),
         "Profit Attributable to Owners"),
        (re.compile(
            r"(?:total|net)\s+other\s+comprehensive\s+income"
            r"|other\s+comprehensive\s+income\s+(?:for\s+the\s+year"
            r"|\(net\)|\(net\s+of\s+tax\))",
            re.I),
         "Other Comprehensive Income (OCI)"),
        (re.compile(r"total\s+comprehensive\s+income", re.I),
         "Total Comprehensive Income"),
        (re.compile(r"\bbasic\b.*\beps\b|\bearnings\s+per\s+share.*basic", re.I),
         "Basic EPS"),
        (re.compile(r"\bdiluted\b.*\beps\b|\bearnings\s+per\s+share.*diluted", re.I),
         "Diluted EPS"),
    ],

    # ── Balance Sheet overrides ───────────────────────────────────────────────
    "BS": [
        (re.compile(r"property,?\s+plant\s+(?:and|&)\s+equipment", re.I),
         "Property, Plant & Equipment (Net)"),
        (re.compile(r"capital\s+work.in.progress|cwip\b", re.I),
         "Capital Work-in-Progress"),
        (re.compile(r"right.of.use\s+assets?", re.I),
         "Right-of-Use Assets"),
        (re.compile(r"goodwill\b", re.I),
         "Goodwill"),
        (re.compile(r"intangible\s+assets?\b(?!\s+under)", re.I),
         "Intangible Assets"),
        # FIX-6: "other financial assets" is used for BOTH NC and Current.
        # The first occurrence is NC (appears first in BS order).
        # The second occurrence (current section) is remapped via _DUPLICATE_REMAP.
        (re.compile(r"other\s+financial\s+assets?\b", re.I),
         "Non-Current Financial Assets"),
        (re.compile(r"current\s+tax\s+assets?", re.I),
         "Current Tax Assets (Net)"),
        (re.compile(r"total\s+non.current\s+assets?\b", re.I),
         "Total Non-Current Assets"),
        (re.compile(r"total\s+current\s+assets?\b", re.I),
         "Total Current Assets"),
        (re.compile(r"total\s+assets?\s*$", re.I),
         "TOTAL ASSETS"),
        (re.compile(r"equity\s+share\s+capital|^share\s+capital\b", re.I),
         "Share Capital"),
        (re.compile(r"other\s+equity|reserves?\s+(?:and|&)\s+surplus", re.I),
         "Other Equity / Reserves & Surplus"),
        (re.compile(r"total\s+equity\s+(?:attributable|of\s+owners|excl)", re.I),
         "Total Equity (Owners)"),
        (re.compile(r"non.controlling\s+interest|minority\s+interest", re.I),
         "Non-Controlling Interest"),
        (re.compile(r"total\s+equity\b(?!\s+and)", re.I),
         "Total Equity"),
        (re.compile(r"^\s*lease\s+liabilit", re.I),
         "Lease Liabilities (Non-Current)"),
        (re.compile(r"^\s*provisions?\s*$", re.I),
         "Non-Current Provisions"),
        (re.compile(r"other\s+financial\s+liabilit", re.I),
         "Other Financial Liabilities (Current)"),
        (re.compile(r"outstanding\s+dues\s+of|micro\s+(?:and|&)\s+small|\bmsme\b", re.I),
         "Trade Payables"),
        (re.compile(r"total\s+(?:equity\s+and\s+)?liabilit", re.I),
         "TOTAL EQUITY & LIABILITIES"),
    ],

    # ── Cash Flow Statement overrides ────────────────────────────────────────
    "CFS": [
        # FIX-7: Explicit overrides for CFO / CFI / CFF totals.
        # These are the most important CFS rows. Without explicit overrides they
        # were previously unmapped (fuzzy score alone was insufficient).
        (re.compile(
            r"net\s+cash\s+(?:generated|used|from|inflow|outflow|by).{0,40}operating",
            re.I),
         "Net Cash from Operating Activities (CFO)"),
        (re.compile(
            r"net\s+cash\s+(?:generated|used|from|inflow|outflow|by).{0,40}invest",
            re.I),
         "Net Cash from Investing Activities (CFI)"),
        (re.compile(
            r"net\s+cash\s+(?:generated|used|from|inflow|outflow|by).{0,40}financ",
            re.I),
         "Net Cash from Financing Activities (CFF)"),
        # FIX-8: Cash position overrides
        (re.compile(
            r"net\s+(?:increase|decrease|change).{0,30}cash\s+(?:and\s+cash\s+equiv)?",
            re.I),
         "Net Change in Cash"),
        (re.compile(
            r"cash\s+(?:and\s+cash\s+equiv)?.{0,30}"
            r"(?:beginning\s+of\s+(?:the\s+)?(?:year|period)|at\s+the\s+beginning|opening|commencement|start\s+of)",
            re.I),
         "Opening Cash Balance"),
        (re.compile(
            r"cash\s+(?:and\s+cash\s+equiv)?.{0,30}"
            r"(?:end\s+of\s+(?:the\s+)?(?:year|period)|at\s+the\s+end|closing|end\s+of)",
            re.I),
         "Closing Cash Balance"),
        # Working capital sub-items
        (re.compile(r"(?:increase|decrease).{0,30}trade\s+(?:and\s+other\s+)?receivable", re.I),
         "Changes in Working Capital — Trade Receivables"),
        (re.compile(r"trade\s+receivable", re.I),
         "Changes in Working Capital — Trade Receivables"),
        (re.compile(r"\binventor", re.I),
         "Changes in Working Capital — Inventories"),
        (re.compile(
            r"financial\s+assets.+current.+non.?current\s+assets?",
            re.I),
         "Changes in Working Capital — Financial Assets"),
        (re.compile(
            r"financial\s+liabilit.+current.+non.?current\s+liabilit",
            re.I),
         "Changes in Working Capital — Financial Liabilities"),
        (re.compile(r"current.+non.?current\s+provisions?", re.I),
         "Changes in Working Capital — Provisions"),
        (re.compile(r"cash\s+generated\s+from\s+operations", re.I),
         "Cash Generated from Operations"),
        (re.compile(r"operating\s+profit\s+before\s+working", re.I),
         "Operating Profit Before Working Capital Changes"),
        # FIX-8: CapEx — include "intangible assets" variant (Fortis uses this)
        (re.compile(
            r"payments?\s+for\s+property.+plant.+equipment"
            r"|purchase\s+of\s+property.+plant.+equipment"
            r"|purchase\s+of\s+(?:fixed\s+assets?|tangible\s+assets?)",
            re.I),
         "Capital Expenditure (CapEx)"),
        # FIX-8: Investments
        (re.compile(r"(?:investment|maturity)\s+in\s+bank\s+deposits?", re.I),
         "Investment in Bank Deposits"),
        (re.compile(r"investment\s+in\s+subsidiary", re.I),
         "Investment in Subsidiary"),
        # FIX-8: Borrowings
        (re.compile(
            r"proceeds?\s+from\s+(?:long.term|non.current)?\s*borrowings?"
            r"|proceeds?\s+from\s+(?:long.term|non.current)\s+loans?",
            re.I),
         "Proceeds from Borrowings"),
        (re.compile(
            r"repayments?\s+of\s+(?:long.term|non.current|short.term)?\s*borrowings?"
            r"|repayments?\s+of\s+(?:long.term|short.term)\s+loans?",
            re.I),
         "Repayment of Borrowings"),
        (re.compile(r"(net\s+)?movement.+(long\s+term|short\s+term)\s+borrow", re.I),
         "Net Movement in Borrowings"),
        # FIX-8: Interest and dividends
        (re.compile(r"interest\s+paid", re.I),
         "Interest Paid"),
        (re.compile(r"interest\s+(?:received|income)\b", re.I),
         "Interest & Dividend Received"),
        (re.compile(r"dividend\s+paid", re.I),
         "Dividends Paid"),
        (re.compile(r"(?:principal\s+)?(?:repayment\s+of|payment\s+(?:of|towards))\s+lease", re.I),
         "Lease Liability Repayments"),
        # Share issuance
        (re.compile(r"issue\s+of\s+share.+premium", re.I),
         "Issue of Share Capital / Premium"),
        # Business combination
        (re.compile(r"(add|on\s+account).+business\s+combination", re.I),
         "Add: Business Combination Cash"),
        # Cash reconciliation
        (re.compile(r"balance\s+with\s+banks?\s+in\s+current", re.I),
         "Cash — Bank Current Accounts"),
        (re.compile(r"cash\s+in\s+hand", re.I),
         "Cash — Cash in Hand"),
        (re.compile(r"bank\s+deposits?.+maturing.+(3|three)\s+months", re.I),
         "Cash — Bank Deposits (Short-term)"),
    ],
}


def _override_canonical(label: str, stmt: str) -> Optional[str]:
    """Return forced canonical if label matches a regex override, else None.
    First match wins — patterns ordered most-specific first within each group.
    """
    for pat, canon in _REGEX_OVERRIDES.get(stmt, []):
        if pat.search(label):
            return canon
    return None


# ── Fuzzy matching ─────────────────────────────────────────────────────────────

def _normalize(s: str) -> str:
    s = s.lower()
    s = re.sub(r"[^a-z0-9\s]", " ", s)
    for w in ("net", "total", "the", "a", "an", "of", "and", "from", "to", "in", "on", "for"):
        s = re.sub(rf"\b{w}\b", "", s)
    return re.sub(r"\s+", " ", s).strip()


def _similarity(a: str, b: str) -> float:
    return SequenceMatcher(None, _normalize(a), _normalize(b)).ratio()


def _best_canonical(label: str, stmt: str) -> tuple:
    canonicals = CANONICAL[stmt]
    best_label, best_score = None, 0.0
    for c in canonicals:
        score = _similarity(label, c)
        if score > best_score:
            best_score = score
            best_label = c
    return best_label, best_score


SIMILARITY_THRESHOLD = 0.52


# ── Trade Payables sub-item detector ─────────────────────────────────────────
# FIX-5: Only sum sub-items for the PRIMARY year (val_year_norm == year).
# Cross-PDF comparative sub-items are intentionally NOT summed to prevent
# the double-counting bug seen in Fortis FY2022/FY2023.
_TP_SUBITEM_RE = re.compile(
    r"outstanding\s+dues\s+of"
    r"|micro\s+(?:and|&)\s+small"
    r"|\bmsme\b"
    r"|dues\s+to\s+micro",
    re.I,
)


def reconcile_multi_year(raw_by_year: dict) -> dict:
    """
    Input:  { year: { "IS": {line_items:[...]}, "BS": {...}, "CFS": {...} } }
    Output: { "IS": { canonical_label: {FY2024: val, FY2023: val}, ... }, ... }
    """
    output = {"IS": {}, "BS": {}, "CFS": {}}

    for stmt in ["IS", "BS", "CFS"]:
        rows: dict[str, dict]    = defaultdict(dict)
        unmapped: dict[str, dict] = defaultdict(dict)

        # score_map: tracks best score per (canonical, year) — highest wins
        score_map: dict[tuple, float] = {}
        # FIX-9: Also track whether the winning value came from primary year
        primary_map: dict[tuple, bool] = {}
        # claim_count: handles duplicate raw labels (e.g. "Borrowings" × 2 in BS)
        canonical_claim_count: dict[str, int] = {}

        # Remap 2nd occurrence of same canonical to next logical canonical
        _DUPLICATE_REMAP = {
            "IS": {
                # FIX-4: P&L has two sets of attribution rows:
                #   Set 1 (after PAT):  Owners share of profit, NCI share of profit
                #   Set 2 (after OCI):  Owners share of TCI, NCI share of TCI
                "Non-Controlling Interest (Minority)": "NCI — Total Comprehensive Income",
                "Profit Attributable to Owners":       "Owners — Total Comprehensive Income",
            },
            "BS": {
                "Non-Current Borrowings":          "Current Borrowings / Short-Term Debt",
                "Lease Liabilities (Non-Current)": "Current Lease Liabilities",
                "Non-Current Provisions":          "Short-Term Provisions",
                # FIX-6: 2nd occurrence of "Other financial assets" = current section
                "Non-Current Financial Assets":    "Other Current Financial Assets",
            },
        }

        for year in sorted(raw_by_year.keys()):
            year_data  = raw_by_year[year]
            stmt_data  = year_data.get(stmt, {})
            line_items = stmt_data.get("line_items", [])

            for item in line_items:
                label  = (item.get("label") or "").strip()
                values = item.get("values", {})
                if not label or not values:
                    continue

                if _is_blocked(label, stmt):
                    continue

                # Regex override runs BEFORE fuzzy — more reliable for ambiguous labels
                override = _override_canonical(label, stmt)
                if override:
                    canonical, score = override, 1.0
                else:
                    canonical, score = _best_canonical(label, stmt)

                # Handle duplicate raw labels — remap 2nd occurrence
                if score >= SIMILARITY_THRESHOLD:
                    claim_key = f"{year}:{canonical}"
                    count = canonical_claim_count.get(claim_key, 0)
                    canonical_claim_count[claim_key] = count + 1
                    if count > 0:
                        remap = _DUPLICATE_REMAP.get(stmt, {}).get(canonical)
                        if remap:
                            canonical = remap
                            score = 0.9

                for val_year, val in values.items():
                    if val is None:
                        continue
                    yr_m = re.search(r"(20\d{2})", str(val_year))
                    val_year_norm = f"FY{yr_m.group(1)}" if yr_m else val_year

                    if score >= SIMILARITY_THRESHOLD:
                        key = (canonical, val_year_norm)
                        existing_score   = score_map.get(key, -1)
                        primary_match    = (val_year_norm == year)
                        existing_primary = primary_map.get(key, False)

                        # FIX-5: Trade Payables sub-item summing restricted to
                        # primary year only. Comparative-year sub-items fall
                        # through to score-wins logic, preventing double-counting.
                        is_tp_subitem = (
                            canonical == "Trade Payables"
                            and bool(_TP_SUBITEM_RE.search(label))
                            and val_year_norm == year   # ← KEY FIX
                        )

                        if is_tp_subitem:
                            # Sum MSME + Others only within same PDF's primary year
                            existing = rows[canonical].get(val_year_norm, 0) or 0
                            rows[canonical][val_year_norm] = round(existing + val, 2)
                            score_map[key] = score
                            primary_map[key] = True

                        elif (score > existing_score or
                              # FIX-9: Primary year preference at equal scores
                              (score == existing_score and primary_match and not existing_primary)):
                            rows[canonical][val_year_norm] = val
                            score_map[key] = score
                            primary_map[key] = primary_match
                    else:
                        unmapped[label][val_year_norm] = val

        output[stmt] = dict(rows)
        if unmapped:
            output[stmt]["_unmapped"] = dict(unmapped)

    # CFS: D&A and Finance Costs are add-backs — always positive
    for _lbl in ("Depreciation & Amortisation", "Finance Costs"):
        if _lbl in output.get("CFS", {}):
            output["CFS"][_lbl] = {
                yr: (abs(v) if isinstance(v, (int, float)) else v)
                for yr, v in output["CFS"][_lbl].items()
            }

    return output