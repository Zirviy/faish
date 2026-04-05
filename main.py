"""
main.py — FAISH Financial Statement Extractor  v3
──────────────────────────────────────────────────
LLM: Gemini 1.5 Flash (free) primary  |  Claude Haiku fallback

SETUP
─────
  pip install google-generativeai anthropic pdfplumber openpyxl

  # Use Gemini (free tier)
  export GEMINI_API_KEY="AIza..."

  # OR use Claude
  export ANTHROPIC_API_KEY="sk-ant-..."

USAGE
─────
  # Auto-discover PDFs in reports/ folder
  python main.py --company "Apollo Hospitals"

  # Explicit PDFs
  python main.py --company "Apollo" \\
    --pdfs FY2024=reports/Apollo_FY2024.pdf FY2023=reports/Apollo_FY2023.pdf

  # Force re-run specific year
  python main.py --company "Apollo" --rerun FY2023

  # Start completely fresh (clear checkpoints)
  python main.py --company "Apollo" --fresh

WHAT'S FIXED IN v3
──────────────────
  ✓ Token efficiency: page detection is 100% local (0 API calls, 0 tokens)
  ✓ Currency normalization: INR Mn / Lakhs / Cr all normalized to INR Cr
  ✓ No cross-contamination: BS items cannot land in IS and vice versa
  ✓ All years extracted: comparative year in each PDF is captured
  ✓ Better deduplication: same item from 2 PDFs merges cleanly
  ✓ Sanity checks: BS/IS/CFS formulas validated with pass/warn/fail colors
  ✓ Incremental save: each year written to Excel immediately after extraction
"""

import os
import re
import sys
import argparse
from pathlib import Path


# ── API key configuration ──────────────────────────────────────────────────────
# Set via environment variables. The script checks both and uses what's available.
# Priority: GEMINI_API_KEY > ANTHROPIC_API_KEY

def _check_api_keys():
    gemini  = os.environ.get("GEMINI_API_KEY", "")
    claude  = os.environ.get("ANTHROPIC_API_KEY", "")
    if not gemini and not claude:
        print("ERROR: No API key found.")
        print("  For Gemini (free): export GEMINI_API_KEY='AIza...'")
        print("  For Claude:        export ANTHROPIC_API_KEY='sk-ant-...'")
        sys.exit(1)
    if gemini:
        print(f"  API: Gemini 1.5 Flash  (key: ...{gemini[-6:]})")
    else:
        print(f"  API: Claude Haiku      (key: ...{claude[-6:]})")


# ── PDF discovery ──────────────────────────────────────────────────────────────

def discover_pdfs(reports_dir: str) -> dict:
    """Auto-discover PDFs. Returns {FY20XX: path}."""
    pdf_map      = {}
    reports_path = Path(reports_dir)

    if not reports_path.exists():
        print(f"  ⚠  Directory not found: {reports_dir}")
        return {}

    for pdf_file in sorted(reports_path.glob("*.pdf")):
        stem = pdf_file.stem
        # Handle "2023-24" or "2022-23" or "2023-2024" style → take the END year
        m2 = re.search(r"(20\d{2})[-_](\d{2}|\d{4})", stem)
        if m2:
            end = m2.group(2)
            if len(end) == 2:
                # e.g. "23-24" end part is "24", base century from start year
                base = m2.group(1)[:2]  # "20"
                year = f"FY{base}{end}"
            else:
                year = f"FY{end}"
        else:
            m = re.search(r"(20\d{2})", stem)
            if not m:
                print(f"  ⚠  No year in filename: {pdf_file.name} — skipped")
                continue
            year = f"FY{m.group(1)}"
        pdf_map[year] = str(pdf_file.absolute())

    if pdf_map:
        print(f"  Found {len(pdf_map)} PDF(s):")
        for yr, path in sorted(pdf_map.items()):
            print(f"    {yr}: {path}")
    return pdf_map


def parse_pdf_args(pdf_args: list) -> dict:
    """Parse --pdfs FY2024=path/file.pdf into {year: path}."""
    pdf_map = {}
    for arg in pdf_args:
        if "=" not in arg:
            print(f"  ⚠  Malformed: '{arg}'  (expected YEAR=path)")
            continue
        year, path = arg.split("=", 1)
        if not os.path.exists(path):
            print(f"  ⚠  File not found: {path}")
            continue
        pdf_map[year] = path
    return pdf_map


# ── Main pipeline ──────────────────────────────────────────────────────────────

def run(company: str, pdf_map: dict, output_path: str, rerun: list = None, fresh: bool = False):
    if not pdf_map:
        print("ERROR: No PDFs to process.")
        sys.exit(1)

    print(f"\n{'═'*62}")
    print(f"  FAISH  Financial Statement Extractor  v3")
    print(f"  Company : {company}")
    print(f"  Years   : {', '.join(sorted(pdf_map.keys()))}")
    print(f"  Output  : {output_path}")
    print(f"{'═'*62}\n")

    from tools.extractor            import extract_year
    from tools.line_item_reconciler import reconcile_multi_year
    from tools.excel_writer         import init_workbook, write_year_raw_sheet, write_excel
    from tools.checkpoint           import Checkpoint

    checkpoint = Checkpoint(company)

    if fresh:
        print("  --fresh: clearing all checkpoints...")
        checkpoint.clear()
    if rerun:
        for yr in rerun:
            print(f"  --rerun: clearing {yr} checkpoint...")
            checkpoint.clear(yr)

    all_years = sorted(pdf_map.keys())
    pending   = checkpoint.pending_years(all_years)
    cached    = checkpoint.completed_years()

    print(f"  Cached    : {cached or 'none'}")
    print(f"  Pending   : {pending}\n")

    os.makedirs(os.path.dirname(output_path) or "output", exist_ok=True)
    init_workbook(output_path, company)

    # ── Per-year extraction ────────────────────────────────────────────────
    raw_by_year = dict(checkpoint.all_raw_data())

    for year in pending:
        print(f"\n{'─'*62}")
        print(f"  Processing {year}  ←  {Path(pdf_map[year]).name}")
        print(f"{'─'*62}")

        try:
            data = extract_year(pdf_map[year], year)

            # Write raw sheet IMMEDIATELY (crash-safe)
            write_year_raw_sheet(output_path, year, {
                s: data.get(s, {}) for s in ["IS","BS","CFS"]
            })

            raw_by_year[year] = data
            checkpoint.mark_done(year, data)
            print(f"\n  ✓  {year} done — saved to Excel\n")

        except Exception as e:
            import traceback
            checkpoint.mark_failed(year, traceback.format_exc())
            print(f"\n  ✗  {year} FAILED: {e}")
            print("     Continuing with remaining years...\n")
            continue

    if not raw_by_year:
        print("ERROR: No data extracted. Check your PDFs and API keys.")
        sys.exit(1)

    # ── Reconcile across years ────────────────────────────────────────────
    print(f"\n{'─'*62}")
    print(f"  Reconciling {len(raw_by_year)} year(s)...")
    reconciled = reconcile_multi_year(raw_by_year)

    for stmt in ["IS","BS","CFS"]:
        n = len([k for k in reconciled.get(stmt,{}) if k != "_unmapped"])
        u = len(reconciled.get(stmt,{}).get("_unmapped",{}))
        print(f"    {stmt}: {n} reconciled  |  {u} unmapped")

    # ── Write final Excel ─────────────────────────────────────────────────
    print(f"\n  Writing final reconciled output...")
    currency = next(iter(raw_by_year.values())).get("currency", "INR Cr")
    write_excel(reconciled, company, output_path, currency_unit=currency)

    print(f"\n{'═'*62}")
    print(f"  ✓  Complete!  Output → {output_path}")
    print(f"{'═'*62}\n")


# ── CLI ────────────────────────────────────────────────────────────────────────

def main():
    ap = argparse.ArgumentParser(description="FAISH Financial Extractor v3")
    ap.add_argument("--company",     required=True)
    ap.add_argument("--pdfs",        nargs="+",      help="FY2024=reports/file.pdf ...")
    ap.add_argument("--reports-dir", default="reports")
    ap.add_argument("--output",      default=None)
    ap.add_argument("--rerun",       nargs="+",      help="Force re-extract: --rerun FY2023")
    ap.add_argument("--fresh",       action="store_true", help="Clear all checkpoints")
    args = ap.parse_args()

    pdf_map = parse_pdf_args(args.pdfs) if args.pdfs else discover_pdfs(args.reports_dir)

    if args.output:
        output_path = args.output
    else:
        os.makedirs("output", exist_ok=True)
        safe = re.sub(r"[^a-zA-Z0-9_]", "_", args.company)
        output_path = f"output/{safe}_Financials.xlsx"

    _check_api_keys()
    run(args.company, pdf_map, output_path, rerun=args.rerun, fresh=args.fresh)


if __name__ == "__main__":
    main()