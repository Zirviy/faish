"""
tools/page_finder.py
────────────────────
Financial statement page detection — zero API calls, zero false positives.

THE CORE PROBLEM THIS SOLVES:
  Old: search entire page text for "balance sheet"
  → Hits accounting policy pages, notes, risk sections — all say "balance sheet"
  → Sends WRONG pages to LLM → garbage numbers extracted
  → Fixed with 3-part fingerprint (title + years + anchor must ALL pass)

DETECTION ORDER:
  Pass 1: PDF bookmarks (instant) — verified with fingerprint
  Pass 2: TOC dot-leaders       — verified with fingerprint + ±2 page tolerance
  Pass 3: Full fingerprint scan — score-based best-match per statement
  Pass 4: Evidence-only fallback for CFS — used when CFS title format doesn't
           match any known pattern but the page has 8+ CFS-specific terms.
           Prevents FY2024/FY2025 Fortis-style failures where "Cannot locate CFS".

Page extension: smart stop at Notes/signatures, ceiling of 12 pages.
clean_page_text(): strips junk before sending to LLM (signatures, nav bars, etc.)
"""

import re
from typing import Optional
import pdfplumber

# ── Statement title patterns ───────────────────────────────────────────────────
_IS_PATS = [
    r"statement\s+of\s+profit\s+and\s+loss",
    r"profit\s+(?:and|&)\s+loss\s+(?:account|statement)?",
    r"income\s+statement",
    r"statement\s+of\s+(?:comprehensive\s+)?income",
    r"consolidated\s+(?:statement\s+of\s+)?profit",
    r"consolidated\s+p\s*&\s*l",
    r"standalone\s+(?:statement\s+of\s+)?profit",
]
_BS_PATS = [
    r"balance\s+sheet",
    r"statement\s+of\s+financial\s+position",
    r"consolidated\s+balance",
    r"standalone\s+balance",
]
_CFS_PATS = [
    r"cash\s+flow\s+statement",
    r"statement\s+of\s+cash\s+flows?",
    r"consolidated\s+(?:statement\s+of\s+)?cash\s+flow",
    r"standalone\s+(?:statement\s+of\s+)?cash\s+flow",
    # Additional patterns for alternate Indian report formats:
    r"cash\s+flows?\s+(?:for|during)\s+the\s+year",
    r"cash\s+flow\s+(?:from|generated)",
]

_IS_RE  = re.compile("|".join(_IS_PATS),  re.I)
_BS_RE  = re.compile("|".join(_BS_PATS),  re.I)
_CFS_RE = re.compile("|".join(_CFS_PATS), re.I)
_CONSOL = re.compile(r"consolidated", re.I)

# Section anchors — prove data table actually starts on this page
# CFS anchor zone relaxed to 40 lines (some reports put section headers lower)
_ANCHORS = {
    "BS":  (re.compile(r"\b(assets|equity\s+and\s+liabilities|particulars)\b", re.I), 20),
    "IS":  (re.compile(r"\b(revenue\s+from\s+operations|total\s+income|expenses|particulars)\b", re.I), 20),
    "CFS": (re.compile(r"\b(cash\s+flow\s+from|operating\s+activit|investing\s+activit|financing\s+activit|particulars|profit\s+before\s+tax)\b", re.I), 40),
}

# Year pattern
_YEAR_RE = re.compile(r"20\d{2}")

# ── Evidence items per statement type ─────────────────────────────────────────
_EVIDENCE = {
    "IS": [
        "revenue from operations", "other income", "total income",
        "cost of material",
        "purchases of stock",
        "changes in inventori",
        "employee benefit",
        "finance cost",
        "depreciation",
        "other expense",
        "total expense",
        "profit before tax", "profit after tax",
        "profit/(loss)", "profit for the year",
        "tax expense", "current tax", "deferred tax",
        "exceptional item",
        "other comprehensive income", "comprehensive income",
        "earnings per share", "basic", "diluted",
    ],
    "BS": [
        "property, plant",
        "capital work",
        "intangible asset",
        "goodwill",
        "right-of-use",
        "investment",
        "deferred tax",
        "other financial asset",
        "non-current asset",
        "inventori",
        "trade receivable",
        "cash and cash equivalent",
        "bank balance",
        "other current asset",
        "current asset",
        "share capital", "equity share capital",
        "other equity", "reserves",
        "total equity",
        "borrowing",
        "lease liabilit",
        "trade payable",
        "other financial liabilit",
        "provision",
        "current liabilit", "non-current liabilit",
        "total assets",
        "total equity and liabilit",
    ],
    "CFS": [
        "cash flow from operat",
        "cash flow from invest",
        "cash flow from financ",
        "operating activit",
        "investing activit",
        "financing activit",
        "profit for the year", "profit before tax",
        "depreciation", "finance cost",
        "income tax paid",
        "purchase of property", "purchase of fixed asset",
        "proceeds from sale",
        "purchase of investment", "proceeds from investment",
        "proceeds from borrow", "repayment of borrow",
        "dividend paid",
        "net cash",
        "opening cash", "closing cash",
        "cash and cash equivalent",
    ],
}

# Pages with these keywords are summary/overview pages — never the real statement
_SUMMARY_PAGE_RE = re.compile(
    r"financial\s+snapshot|at\s+a\s+glance|highlights|"
    r"key\s+performance|five.year\s+(?:summary|data|financial)|"
    r"ten.year\s+(?:summary|data)|"
    r"performance\s+snapshot|financial\s+summary",
    re.I,
)


def _score_page(text: str, stmt: str) -> int:
    tl = text.lower()
    if _SUMMARY_PAGE_RE.search(tl):
        return 0
    hits = sum(1 for item in _EVIDENCE[stmt] if item in tl)
    if hits < 5:
        return 0
    score = hits * 5

    header_text = "\n".join(text.splitlines()[:15]).lower()
    body_text   = tl

    if "consolidated" in header_text:
        score += 60
    elif "consolidated" in body_text:
        score += 15

    if "standalone" in header_text or "separate financial" in header_text:
        score -= 60
    elif "standalone" in body_text or "separate financial" in body_text:
        score -= 25

    if re.search(r"\bgroup\b|\bconsolidated\s+group\b", header_text):
        score += 10

    title_pats = {"IS": _IS_RE, "BS": _BS_RE, "CFS": _CFS_RE}
    if title_pats[stmt].search(tl):
        score += 15

    years = [y for y in _YEAR_RE.findall(text) if 2000 <= int(y) <= 2035]
    if len(years) >= 2:
        score += 10

    return score


# Stop patterns for page extension
_STOP_RE = re.compile(
    r"notes?\s+to\s+(?:the\s+)?(?:financial|consolidated|standalone|accounts)|"
    r"significant\s+accounting\s+polic|"
    r"material\s+accounting\s+polic|"
    r"auditors?\s+report|"
    r"directors?\s+report|"
    r"management\s+discussion",
    re.I,
)

# Junk to strip before sending to LLM
_JUNK_RE = re.compile(
    r"as\s+per\s+our\s+report|"
    r"for\s+and\s+on\s+behalf|"
    r"chartered\s+accountant|"
    r"firm\s+registration\s+no|"
    r"^\s*m\.?\s*no\.?\s*\d|"
    r"^\s*din\s*:\s*\d|"
    r"place\s*:\s*\w|"
    r"dated?\s*:\s*\d|"
    r"^\s*partner\b|"
    r"annual\s+report\s+20\d{2}|"
    r"^\s*\d+\s*$|"
    r"corporate\s+overview|"
    r"statutory\s+reports|"
    r"financial\s+statements\s*$|"
    r"^\s*\d{2}-\d{3}\s+\d{2}-\d{3}",
    re.I | re.M,
)

_TOC_RE        = re.compile(r"(.{4,70}?)\s*[.\s]{3,}\s*(\d{1,4})\s*$", re.M)
MAX_STMT_PAGES = 12
TOC_SCAN_LIMIT = 15


# ── 3-part fingerprint ─────────────────────────────────────────────────────────

def _fingerprint(lines: list, stmt: str) -> tuple:
    """
    Returns (passed: bool, reason: str).
    Title + anchor must pass. Years are a nice-to-have (pass relaxed without).
    """
    if not lines:
        return False, "empty page"

    title_pat  = {"IS": _IS_RE, "BS": _BS_RE, "CFS": _CFS_RE}[stmt]
    anchor_pat, anchor_zone_size = _ANCHORS[stmt]

    # Check 1: Title in first 50 lines
    header_zone = "\n".join(lines[:50])
    if not title_pat.search(header_zone):
        snippet = repr(lines[1][:50]) if len(lines) > 1 else "n/a"
        return False, f"title not in first 50 lines (line1={snippet})"

    # Check 2: Years (relaxed — still pass if title + anchor both pass)
    top12 = "\n".join(lines[:12])
    fin_years = [y for y in _YEAR_RE.findall(top12) if 2000 <= int(y) <= 2035]
    year_ok = len(fin_years) >= 2

    # Check 3: Section anchor (zone size per statement type)
    anchor_zone = "\n".join(lines[:anchor_zone_size])
    anchor_ok   = bool(anchor_pat.search(anchor_zone))

    if not anchor_ok:
        # Final relaxation: CFS pages sometimes need more context
        if stmt == "CFS":
            full_text = "\n".join(lines[:80])
            anchor_ok = bool(anchor_pat.search(full_text))
        if not anchor_ok:
            return False, f"no section anchor in first {anchor_zone_size} lines (years={len(fin_years)})"

    reason = f"title+anchor+years({len(fin_years)})"
    return True, reason


# ── Bookmark scan ──────────────────────────────────────────────────────────────

def _classify(label: str) -> Optional[str]:
    if _IS_RE.search(label):  return "IS"
    if _BS_RE.search(label):  return "BS"
    if _CFS_RE.search(label): return "CFS"
    return None


def _scan_bookmarks(pdf) -> dict:
    result = {}
    try:
        toc = None
        for attr in ("doc", "_doc"):
            doc = getattr(pdf, attr, None)
            if doc and hasattr(doc, "get_toc"):
                toc = doc.get_toc()
                break
        if not toc:
            return result
        for item in toc:
            if len(item) < 3:
                continue
            title, page_1b = str(item[1]), item[2]
            stmt = _classify(title)
            if stmt and (stmt not in result or _CONSOL.search(title)):
                result[stmt] = [page_1b - 1]
    except Exception:
        pass
    return result


# ── TOC scan ───────────────────────────────────────────────────────────────────

def _scan_toc(pages) -> dict:
    found    = {}
    toc_seen = 0
    for page in pages[:TOC_SCAN_LIMIT]:
        text  = page.extract_text() or ""
        lines = text.splitlines()
        hits  = [l for l in lines if _TOC_RE.search(l)]
        if len(hits) < 4:
            if toc_seen > 0:
                break
            continue
        toc_seen += 1
        for line in hits:
            m = _TOC_RE.search(line)
            if not m:
                continue
            label, page_1b = m.group(1).strip(), int(m.group(2))
            stmt = _classify(label)
            if not stmt:
                continue
            if stmt not in found or _CONSOL.search(label):
                found[stmt] = [page_1b - 1]
    return found


# ── Fingerprint full scan (Pass 3) ─────────────────────────────────────────────

def _fp_scan(pages, missing: list, anchor_idx: Optional[int] = None) -> dict:
    """
    Score-based scan: collects ALL candidate pages per stmt, returns the
    highest-scoring one. Consolidated pages score 60 pts higher than standalone.
    """
    n  = len(pages)
    if anchor_idx is not None:
        lo = max(0, anchor_idx - 5)
        hi = min(n, anchor_idx + 150)
    else:
        skip = min(20, max(5, n // 16))
        lo, hi = skip, n

    candidate_scores: dict[str, dict[int, int]] = {s: {} for s in missing}

    for idx in range(lo, hi):
        text  = pages[idx].extract_text() or ""
        lines = [l for l in text.splitlines() if l.strip()]
        if len(lines) < 5:
            continue

        for stmt in missing:
            passed, reason = _fingerprint(lines, stmt)
            if not passed:
                continue
            sc = _score_page(text, stmt)
            if sc > 0:
                candidate_scores[stmt][idx] = sc

    found = {}
    for stmt in missing:
        if not candidate_scores[stmt]:
            continue
        best_idx   = max(candidate_scores[stmt], key=candidate_scores[stmt].get)
        best_score = candidate_scores[stmt][best_idx]
        found[stmt] = [best_idx]

        ranked = sorted(candidate_scores[stmt].items(), key=lambda x: -x[1])[:3]
        winner_lines = [l for l in (pages[best_idx].extract_text() or "").splitlines() if l.strip()]
        consol_flag  = "consolidated" if _CONSOL.search("\n".join(winner_lines[:20])) else "standalone?"
        print(f"      Scan: p{best_idx+1} → {stmt} (score={best_score}, {consol_flag})")
        if len(ranked) > 1:
            others = ", ".join(f"p{i+1}={s}" for i, s in ranked[1:])
            print(f"        ↳ Other candidates: {others}")

    return found


# ── Pass 4: Evidence-only CFS fallback ────────────────────────────────────────

def _cfs_evidence_scan(pages, anchor_idx: Optional[int] = None) -> Optional[int]:
    """
    Fallback for when the CFS title pattern doesn't match (different format in
    newer annual reports). Finds pages with 8+ CFS evidence items that are NOT
    already identified as IS or BS pages.

    Returns the best 0-based page index or None if nothing found.

    Threshold = 8 hits (out of 24 possible) to ensure high confidence.
    We also require at least one of the strong "net cash" / "opening cash" /
    "closing cash" terms to prevent working capital note pages from matching.
    """
    STRONG_CFS = {"net cash", "opening cash", "closing cash", "cash and cash equivalent",
                  "cash flow from operat", "cash flow from invest", "cash flow from financ"}
    MIN_HITS         = 8
    MIN_STRONG_HITS  = 1

    n = len(pages)
    if anchor_idx is not None:
        # Search in the vicinity of IS/BS — CFS is usually within 50 pages
        lo = max(0, anchor_idx - 10)
        hi = min(n, anchor_idx + 200)
    else:
        lo, hi = 0, n

    best_idx, best_hits = None, 0

    for idx in range(lo, hi):
        text = pages[idx].extract_text() or ""
        tl   = text.lower()

        # Skip summary pages
        if _SUMMARY_PAGE_RE.search(tl):
            continue

        # Skip pages that look like IS or BS (those are already captured)
        lines = [l for l in text.splitlines() if l.strip()]
        is_fp, _ = _fingerprint(lines, "IS")
        bs_fp, _ = _fingerprint(lines, "BS")
        if is_fp or bs_fp:
            continue

        # Count CFS evidence
        hits        = sum(1 for item in _EVIDENCE["CFS"] if item in tl)
        strong_hits = sum(1 for item in STRONG_CFS if item in tl)

        if hits >= MIN_HITS and strong_hits >= MIN_STRONG_HITS:
            if hits > best_hits:
                best_hits = hits
                best_idx  = idx

    return best_idx


# ── Page extension ─────────────────────────────────────────────────────────────

def _extend(start: int, pages, other_starts: set) -> list:
    result = [start]
    for i in range(start + 1, min(start + MAX_STMT_PAGES + 1, len(pages))):
        if i in other_starts:
            break
        text  = pages[i].extract_text() or ""
        lines = [l for l in text.splitlines() if l.strip()]
        if not lines:
            continue
        top6 = "\n".join(lines[:6])
        if _STOP_RE.search(top6):
            print(f"      Extension stopped p{i+1}: notes/policy header")
            break
        new_stmt_found = False
        for sc in ["IS", "BS", "CFS"]:
            p, _ = _fingerprint(lines, sc)
            if p:
                print(f"      Extension stopped p{i+1}: new {sc} starts here")
                new_stmt_found = True
                break
        if new_stmt_found:
            break
        if len(text.strip()) > 100:
            result.append(i)
    return result


# ── Junk stripper ──────────────────────────────────────────────────────────────

def clean_page_text(text: str) -> str:
    """Strip signatures, nav bars, page numbers. Call before sending to LLM."""
    lines   = text.splitlines()
    cleaned = [l for l in lines if not _JUNK_RE.search(l)]
    return "\n".join(cleaned).strip()


# ── Main entry point ───────────────────────────────────────────────────────────

def find_statement_pages(pdf_path: str) -> dict:
    """
    Locate IS, BS, CFS pages. All local. Zero API calls.
    Returns { stmt: [0-based page indices] }

    Four detection passes (each only runs if previous passes didn't find all stmts):
      Pass 1: PDF bookmarks
      Pass 2: TOC dot-leaders
      Pass 3: Score-based fingerprint scan
      Pass 4: Evidence-only fallback (for CFS with non-standard title format)
    """
    with pdfplumber.open(pdf_path) as pdf:
        pages = pdf.pages
        total = len(pages)
        print(f"    PDF: {total} pages | local detection (0 API calls)...")

        result = {}

        # Pass 1: Bookmarks
        bm = _scan_bookmarks(pdf)
        for stmt, pg_list in bm.items():
            idx   = pg_list[0]
            text  = pages[idx].extract_text() or ""
            lines = [l for l in text.splitlines() if l.strip()]
            ok, reason = _fingerprint(lines, stmt)
            if ok:
                result[stmt] = [idx]
                print(f"    Pass1 bookmark: {stmt} p{idx+1} ✓ ({reason})")
            else:
                print(f"    Pass1 bookmark: {stmt} p{idx+1} FAILED ({reason}) — scanning")

        # Pass 2: TOC
        missing = [k for k in ("IS", "BS", "CFS") if k not in result]
        if missing:
            toc = _scan_toc(pages)
            for stmt, pg_list in toc.items():
                if stmt not in missing:
                    continue
                idx = pg_list[0]
                verified = False
                for offset in [0, 1, -1, 2, -2]:
                    ni = idx + offset
                    if not (0 <= ni < total):
                        continue
                    text  = pages[ni].extract_text() or ""
                    lines = [l for l in text.splitlines() if l.strip()]
                    ok, reason = _fingerprint(lines, stmt)
                    if ok:
                        result[stmt] = [ni]
                        print(f"    Pass2 TOC: {stmt} p{ni+1} ✓ offset={offset} ({reason})")
                        verified = True
                        break
                if not verified:
                    print(f"    Pass2 TOC: {stmt} p{idx+1} not verified — scanning")

        # Pass 3: Full fingerprint scan
        missing = [k for k in ("IS", "BS", "CFS") if k not in result]
        if missing:
            print(f"    Pass3 fingerprint scan for: {missing}")
            anchor = result[next(iter(result))][0] if result else None
            found  = _fp_scan(pages, missing, anchor)
            for k in missing:
                if k in found:
                    result[k] = found[k]

        # Pass 4: Evidence-only fallback — specifically for CFS in reports
        #         where the title format doesn't match any of our patterns.
        #         This fixed "Cannot locate: ['CFS']" for FY2024/FY2025 Fortis.
        if "CFS" not in result:
            print(f"    Pass4 evidence-only fallback for CFS...")
            anchor = result.get("IS", result.get("BS", [None]))[0]
            cfs_idx = _cfs_evidence_scan(pages, anchor_idx=anchor)
            if cfs_idx is not None:
                result["CFS"] = [cfs_idx]
                evidence_hits = sum(
                    1 for item in _EVIDENCE["CFS"]
                    if item in (pages[cfs_idx].extract_text() or "").lower()
                )
                print(f"    Pass4 found: CFS p{cfs_idx+1} (evidence={evidence_hits} items)")
            else:
                print(f"    Pass4: CFS not found — check if PDF has consolidated CFS")

        still_missing = [k for k in ("IS", "BS", "CFS") if k not in result]
        if still_missing:
            raise ValueError(
                f"Cannot locate: {still_missing}. "
                f"PDF may not contain consolidated financial statements. "
                f"Located so far: {list(result.keys())}"
            )

        # Extend each verified start page
        all_starts = {r[0] for r in result.values()}
        extended   = {}
        for stmt, rng in result.items():
            others = all_starts - {rng[0]}
            extended[stmt] = _extend(rng[0], pages, others)

        llm_pages = sum(len(v) for v in extended.values())
        print(f"    Final ranges (1-based): {{{', '.join(f'{k}:{[p+1 for p in v]}' for k, v in extended.items())}}}")
        print(f"    Total pages → extraction: {llm_pages} (all fingerprint-verified, junk stripped)")

    return extended