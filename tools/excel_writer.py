"""
tools/excel_writer.py
──────────────────────
Writes reconciled financial data to Excel.

Matches the reference formatting exactly:
  - Navy #1F3864 title bar
  - Blue #2E75B6 column headers
  - Alternating #EEF2FF / #FFFFFF data rows
  - Bold + blue subtotals, dark total rows
  - Yellow zone for unmapped items
  - ✓ Sanity Checks sheet with color-coded pass/warn/fail

FIX: Added "Other Current Financial Assets" to the Current Assets section
     of the BS layout. This is the 2nd occurrence of "Other financial assets"
     from the balance sheet — previously remapped by _DUPLICATE_REMAP in the
     reconciler — now correctly displayed in the output sheet.
"""

import os
from pathlib import Path
from typing import Any, Optional

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ── Palette ───────────────────────────────────────────────────────────────────
C_TITLE_BG   = "1F3864"
C_TITLE_FG   = "FFFFFF"
C_HDR_BG     = "2E75B6"
C_HDR_FG     = "FFFFFF"
C_UNIT_BG    = "D9E1F2"
C_ROW_ALT    = "EEF2FF"
C_ROW_PLAIN  = "FFFFFF"
C_SUBTOT_BG  = "BDD7EE"
C_TOTAL_BG   = "2E75B6"
C_TOTAL_FG   = "FFFFFF"
C_SECTION_BG = "D6E4F0"
C_SECTION_FG = "1F3864"
C_UNMAP_BG   = "FFF2CC"
C_UNMAP_FG   = "7B3F00"
C_OK_BG      = "70AD47"
C_WARN_BG    = "FFC000"
C_ERR_BG     = "FF0000"
C_NA         = "999999"


def _fill(h): return PatternFill("solid", fgColor=h)
def _font(bold=False, color="000000", size=10, italic=False):
    return Font(bold=bold, color=color, size=size, italic=italic, name="Calibri")
def _align(h="left", wrap=False): return Alignment(horizontal=h, vertical="center", wrap_text=wrap)


# ── Statement layout config ────────────────────────────────────────────────────

_SECTIONS = {
    "IS": [
        ("INCOME", ["Revenue from Operations", "Other Income", "Total Income"]),
        ("EXPENSES", [
            "Cost of Materials & Consumables",
            "Purchases of Stock-in-Trade",
            "Changes in Inventories",
            "Employee Benefit Expenses",
            "Finance Costs",
            "Depreciation & Amortisation",
            "Other Operating Expenses",
            "Total Expenses",
        ]),
        ("PROFITABILITY", [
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
        ]),
        ("PER SHARE", ["Basic EPS", "Diluted EPS"]),
    ],
    "BS": [
        ("NON-CURRENT ASSETS", [
            "Property, Plant & Equipment (Net)",
            "Capital Work-in-Progress",
            "Intangible Assets",
            "Goodwill",
            "Right-of-Use Assets",
            "§Financial Assets",
            "Non-Current Investments",
            "Non-Current Financial Assets",
            "Deferred Tax Assets (Net)",
            "Other Non-Current Assets",
            "Total Non-Current Assets",
        ]),
        ("CURRENT ASSETS", [
            "Inventories",
            "§Financial Assets",
            "Trade Receivables",
            "Cash & Cash Equivalents",
            "Bank Balances (Other)",
            "Short-Term Investments",
            "Other Current Financial Assets",   # FIX: 2nd "Other financial assets" = current
            "Current Tax Assets (Net)",
            "Other Current Assets",
            "Total Current Assets",
        ]),
        ("", ["TOTAL ASSETS"]),
        ("EQUITY", [
            "Share Capital",
            "Other Equity / Reserves & Surplus",
            "Total Equity (Owners)",
            "Non-Controlling Interest",
            "Total Equity",
        ]),
        ("NON-CURRENT LIABILITIES", [
            "§Financial Liabilities",
            "Non-Current Borrowings",
            "Lease Liabilities (Non-Current)",
            "Non-Current Provisions",
            "Deferred Tax Liabilities (Net)",
            "Other Non-Current Liabilities",
            "Total Non-Current Liabilities",
        ]),
        ("CURRENT LIABILITIES", [
            "§Financial Liabilities",
            "Current Borrowings / Short-Term Debt",
            "Current Lease Liabilities",
            "Trade Payables",
            "Other Financial Liabilities (Current)",
            "Other Current Liabilities",
            "Short-Term Provisions",
            "Total Current Liabilities",
        ]),
        ("", ["TOTAL EQUITY & LIABILITIES"]),
    ],
    "CFS": [
        ("OPERATING ACTIVITIES", [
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
        ]),
        ("INVESTING ACTIVITIES", [
            "Capital Expenditure (CapEx)",
            "Investment in Subsidiary",
            "Investment in Bank Deposits",
            "Proceeds from Sale of Assets",
            "Purchase of Investments",
            "Proceeds from Investments",
            "Interest & Dividend Received",
            "Other Investing Activities",
            "Net Cash from Investing Activities (CFI)",
        ]),
        ("FINANCING ACTIVITIES", [
            "Proceeds from Borrowings",
            "Repayment of Borrowings",
            "Issue of Share Capital / Premium",
            "Dividends Paid",
            "Interest Paid",
            "Lease Liability Repayments",
            "Other Financing Activities",
            "Net Cash from Financing Activities (CFF)",
        ]),
        ("CASH POSITION", [
            "Net Change in Cash",
            "Opening Cash Balance",
            "Add: Business Combination Cash",
            "Closing Cash Balance",
            "Cash & Cash Equivalents (End of Period)",
        ]),
    ],
}

_TITLES = {
    "IS":  "Consolidated Income Statement",
    "BS":  "Consolidated Balance Sheet",
    "CFS": "Consolidated Cash Flow Statement",
}

_SUBTOTALS = {
    "Total Income", "Total Expenses",
    "Total Non-Current Assets", "Total Current Assets",
    "Total Equity (Owners)", "Total Equity",
    "Total Non-Current Liabilities", "Total Current Liabilities",
    "Net Cash from Operating Activities (CFO)",
    "Net Cash from Investing Activities (CFI)",
    "Net Cash from Financing Activities (CFF)",
    "Profit Before Tax (PBT)", "Profit After Tax (PAT)",
    "Total Comprehensive Income",
    "Non-Current Provisions", "Short-Term Provisions",
    "Operating Profit Before Working Capital Changes",
    "Cash Generated from Operations",
}
_GRAND_TOTALS = {
    "TOTAL ASSETS", "TOTAL EQUITY & LIABILITIES",
}


def _col(n): return get_column_letter(n)


def init_workbook(output_path: str, company: str, currency: str = "INR Cr"):
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)

    if not os.path.exists(output_path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "README"
        ws["A1"] = f"{company} Financial Statement Extraction"
        ws["A2"] = f"Currency Unit: {currency}"
        ws["A4"] = "This workbook is auto-generated by FAISH."
        wb.save(output_path)


# ── Write raw verbatim sheet ──────────────────────────────────────────────────

def write_year_raw_sheet(output_path: str, year: str, stmt_data_dict: dict):
    if not os.path.exists(output_path):
        init_workbook(output_path, "")
    wb = openpyxl.load_workbook(output_path)
    sname = f"Raw_{year}"
    if sname in wb.sheetnames:
        del wb[sname]
    ws = wb.create_sheet(title=sname)

    row = 1
    for stmt_key, stmt_label in [
        ("IS", "INCOME STATEMENT"),
        ("BS", "BALANCE SHEET"),
        ("CFS", "CASH FLOW STATEMENT"),
    ]:
        stmt_data = stmt_data_dict.get(stmt_key, {})
        line_items = stmt_data.get("line_items", [])
        if not line_items:
            continue

        # Gather years from this stmt
        yr_set = set()
        for item in line_items:
            yr_set.update(item.get("values", {}).keys())
        years = sorted(yr_set, reverse=True)

        # Header row for this statement block
        ws.cell(row=row, column=1, value=f"  {stmt_label}  —  {year}").font = _font(bold=True, color=C_TITLE_FG, size=11)
        ws.cell(row=row, column=1).fill = _fill(C_TITLE_BG)
        ncols = 1 + len(years)
        ws.merge_cells(f"A{row}:{_col(ncols)}{row}")
        ws.row_dimensions[row].height = 20
        row += 1

        ws.cell(row=row, column=1, value="Line Item").font = _font(bold=True, color=C_HDR_FG)
        ws.cell(row=row, column=1).fill = _fill(C_HDR_BG)
        for ci, yr in enumerate(years, 2):
            c = ws.cell(row=row, column=ci, value=yr)
            c.font = _font(bold=True, color=C_HDR_FG)
            c.fill = _fill(C_HDR_BG)
            c.alignment = _align("center")
        row += 1

        for item in line_items:
            label = item.get("label", "")
            vals  = item.get("values", {})
            ws.cell(row=row, column=1, value=f"  {label}").font = _font()
            ws.cell(row=row, column=1).fill = _fill(C_ROW_ALT if row % 2 == 0 else C_ROW_PLAIN)
            for ci, yr in enumerate(years, 2):
                v  = vals.get(yr)
                cv = ws.cell(row=row, column=ci, value=v)
                cv.fill      = _fill(C_ROW_ALT if row % 2 == 0 else C_ROW_PLAIN)
                cv.alignment = _align("right")
                if isinstance(v, (int, float)):
                    cv.number_format = '#,##0.00'
            row += 1

        row += 1  # blank gap between statement blocks

    ws.column_dimensions["A"].width = 60
    for ci in range(2, 10):
        ws.column_dimensions[_col(ci)].width = 14
    ws.freeze_panes = "B3"
    ws.sheet_view.showGridLines = False

    wb.save(output_path)
    print(f"    → Incremental save: {sname} written to {output_path}")


# ── Statement sheet writer ────────────────────────────────────────────────────

def _write_stmt_sheet(wb, stmt: str, data: dict, years: list,
                      company: str, currency_unit: str):
    title_name = _TITLES[stmt]
    sname = title_name[:31]
    if sname in wb.sheetnames:
        del wb[sname]
    ws = wb.create_sheet(title=sname)

    ncols = 1 + len(years)

    # Title
    ws.cell(row=1, column=1,
            value=f"  {company}  |  {title_name}").font = _font(bold=True, color=C_TITLE_FG, size=12)
    ws.cell(row=1, column=1).fill = _fill(C_TITLE_BG)
    ws.merge_cells(f"A1:{_col(ncols)}1")
    ws.row_dimensions[1].height = 22

    # Currency line
    ws.cell(row=2, column=1,
            value=f"  All figures in {currency_unit}").font = _font(italic=True, size=9, color="444444")
    ws.cell(row=2, column=1).fill = _fill(C_UNIT_BG)
    ws.merge_cells(f"A2:{_col(ncols)}2")

    # Year headers
    ws.cell(row=3, column=1, value="Line Item").font = _font(bold=True, color=C_HDR_FG)
    ws.cell(row=3, column=1).fill = _fill(C_HDR_BG)
    for ci, yr in enumerate(years, 2):
        c = ws.cell(row=3, column=ci, value=yr)
        c.font      = _font(bold=True, color=C_HDR_FG)
        c.fill      = _fill(C_HDR_BG)
        c.alignment = _align("center")

    row = 4
    for section_name, items in _SECTIONS.get(stmt, []):
        # Section header
        if section_name:
            ws.cell(row=row, column=1,
                    value=f"  {section_name}").font = _font(bold=True, color=C_SECTION_FG, size=10)
            ws.cell(row=row, column=1).fill = _fill(C_SECTION_BG)
            ws.merge_cells(f"A{row}:{_col(ncols)}{row}")
            row += 1

        for item_label in items:
            # Sub-heading marker (§) — display-only, no data
            if item_label.startswith("§"):
                label_display = f"      {item_label[1:]}"
                ws.cell(row=row, column=1, value=label_display).font = _font(italic=True, color="555555", size=9)
                ws.cell(row=row, column=1).fill = _fill(C_ROW_PLAIN)
                ws.merge_cells(f"A{row}:{_col(ncols)}{row}")
                row += 1
                continue

            is_grand  = item_label in _GRAND_TOTALS
            is_sub    = item_label in _SUBTOTALS

            # Determine row style
            if is_grand:
                bg, fg_label, bold = C_TOTAL_BG, C_TOTAL_FG, True
            elif is_sub:
                bg, fg_label, bold = C_SUBTOT_BG, "000000", True
            else:
                bg = C_ROW_ALT if row % 2 == 0 else C_ROW_PLAIN
                fg_label, bold = "000000", False

            indent = "    " if not is_grand and not is_sub else "  "
            ws.cell(row=row, column=1,
                    value=f"{indent}{item_label}").font = _font(bold=bold, color=fg_label)
            ws.cell(row=row, column=1).fill = _fill(bg)

            val_dict = data.get(item_label, {})
            for ci, yr in enumerate(years, 2):
                v  = val_dict.get(yr)
                cv = ws.cell(row=row, column=ci, value=v)
                cv.fill = _fill(bg)
                if is_grand:
                    cv.font = _font(bold=True, color=C_TOTAL_FG)
                elif is_sub:
                    cv.font = _font(bold=True)
                cv.alignment = _align("right")
                if isinstance(v, (int, float)):
                    cv.number_format = '#,##0.00'
            row += 1

        row += 1  # blank row after section

    # Unmapped items
    unmapped = data.get("_unmapped", {})
    if unmapped:
        ws.cell(row=row, column=1,
                value="  ↓ Unreconciled Items (review manually)").font = _font(
                    bold=True, color=C_UNMAP_FG, italic=True, size=9)
        ws.cell(row=row, column=1).fill = _fill(C_UNMAP_BG)
        ws.merge_cells(f"A{row}:{_col(ncols)}{row}")
        row += 1
        for label, val_dict in unmapped.items():
            ws.cell(row=row, column=1, value=f"    {label}").font = _font(
                italic=True, color=C_UNMAP_FG, size=9)
            ws.cell(row=row, column=1).fill = _fill(C_UNMAP_BG)
            for ci, yr in enumerate(years, 2):
                v  = val_dict.get(yr)
                cv = ws.cell(row=row, column=ci, value=v)
                cv.fill      = _fill(C_UNMAP_BG)
                cv.font      = _font(italic=True, color=C_UNMAP_FG, size=9)
                cv.alignment = _align("right")
                if isinstance(v, (int, float)):
                    cv.number_format = '#,##0.00'
            row += 1

    ws.column_dimensions["A"].width = 44
    for ci in range(2, ncols + 1):
        ws.column_dimensions[_col(ci)].width = 14
    ws.freeze_panes = "B4"
    ws.sheet_view.showGridLines = False
    return ws


# ── Sanity check sheet ────────────────────────────────────────────────────────

def _v(data: dict, label: str, yr: str) -> Optional[float]:
    val = data.get(label, {}).get(yr)
    return float(val) if isinstance(val, (int, float)) else None

def _add(*args):
    vals = [float(v) for v in args if v is not None]
    return sum(vals) if vals else None

def _diff(a, b):
    return (float(a) - float(b)) if (a is not None and b is not None) else None


def _write_sanity_sheet(wb, reconciled: dict, years: list):
    sname = "Sanity Checks"
    if sname in wb.sheetnames:
        del wb[sname]
    ws = wb.create_sheet(title=sname)

    bs  = reconciled.get("BS",  {})
    is_ = reconciled.get("IS",  {})
    cfs = reconciled.get("CFS", {})

    checks = [
        (
            "Balance Sheet: Total Assets = Total Equity + Total Liabilities",
            "TOTAL ASSETS = TOTAL EQUITY & LIABILITIES",
            lambda yr: _diff(
                _v(bs, "TOTAL ASSETS", yr),
                _v(bs, "TOTAL EQUITY & LIABILITIES", yr),
            ),
        ),
        (
            "BS: Non-Current Assets + Current Assets = Total Assets",
            "NCA + CA = Total Assets",
            lambda yr: _diff(
                _add(_v(bs, "Total Non-Current Assets", yr), _v(bs, "Total Current Assets", yr)),
                _v(bs, "TOTAL ASSETS", yr),
            ),
        ),
        (
            "BS: Equity + NCL + CL = Total Equity & Liabilities",
            "Equity + NCL + CL = Total E&L",
            lambda yr: _diff(
                _add(
                    _v(bs, "Total Equity", yr),
                    _v(bs, "Total Non-Current Liabilities", yr),
                    _v(bs, "Total Current Liabilities", yr),
                ),
                _v(bs, "TOTAL EQUITY & LIABILITIES", yr),
            ),
        ),
        (
            "IS: Total Income - Total Expenses ≈ PBT",
            "Total Income - Total Expenses ≈ PBT",
            lambda yr: _diff(
                _add(
                    _v(is_, "Total Income", yr),
                    -(_v(is_, "Total Expenses", yr) or 0) if _v(is_, "Total Expenses", yr) else None,
                ),
                _v(is_, "Profit Before Tax (PBT)", yr),
            ),
        ),
        (
            "CFS: CFO + CFI + CFF = Net Change in Cash",
            "CFO + CFI + CFF = Net Change",
            lambda yr: _diff(
                _add(
                    _v(cfs, "Net Cash from Operating Activities (CFO)", yr),
                    _v(cfs, "Net Cash from Investing Activities (CFI)", yr),
                    _v(cfs, "Net Cash from Financing Activities (CFF)", yr),
                ),
                _v(cfs, "Net Change in Cash", yr),
            ),
        ),
        (
            "CFS: Opening Cash + Net Change = Closing Cash",
            "Opening + Net Change = Closing",
            lambda yr: _diff(
                _add(_v(cfs, "Opening Cash Balance", yr), _v(cfs, "Net Change in Cash", yr)),
                _v(cfs, "Closing Cash Balance", yr),
            ),
        ),
    ]

    ncols = 2 + len(years)

    ws.cell(row=1, column=1,
            value="  Financial Statement Sanity Checks").font = _font(
                bold=True, color=C_TITLE_FG, size=12)
    ws.cell(row=1, column=1).fill = _fill(C_TITLE_BG)
    ws.merge_cells(f"A1:{_col(ncols)}1")
    ws.row_dimensions[1].height = 22

    ws.cell(row=2, column=1,
            value="  Tolerance: ±5 INR Cr   |   ✓ Pass   ⚠ Within 100 Cr   ✗ Fail").font = _font(
                italic=True, size=9, color="444444")
    ws.cell(row=2, column=1).fill = _fill(C_UNIT_BG)
    ws.merge_cells(f"A2:{_col(ncols)}2")

    ws.cell(row=3, column=1, value="Check").font = _font(bold=True, color=C_HDR_FG)
    ws.cell(row=3, column=1).fill = _fill(C_HDR_BG)
    ws.cell(row=3, column=2, value="Formula").font = _font(bold=True, color=C_HDR_FG)
    ws.cell(row=3, column=2).fill = _fill(C_HDR_BG)
    for ci, yr in enumerate(years, 3):
        c = ws.cell(row=3, column=ci, value=yr)
        c.font      = _font(bold=True, color=C_HDR_FG)
        c.fill      = _fill(C_HDR_BG)
        c.alignment = _align("center")

    TOLERANCE = 5.0

    for ri, (name, formula, fn) in enumerate(checks, 4):
        ws.cell(row=ri, column=1, value=name).font   = _font(size=9)
        ws.cell(row=ri, column=2, value=formula).font = _font(italic=True, size=9, color="555555")
        ws.cell(row=ri, column=1).fill = _fill(C_ROW_ALT if ri % 2 == 0 else C_ROW_PLAIN)
        ws.cell(row=ri, column=2).fill = _fill(C_ROW_ALT if ri % 2 == 0 else C_ROW_PLAIN)

        for ci, yr in enumerate(years, 3):
            diff = fn(yr)
            cell = ws.cell(row=ri, column=ci)
            cell.alignment = _align("center")
            if diff is None:
                cell.value = "—"
                cell.font  = _font(color=C_NA, size=9)
            elif abs(diff) <= TOLERANCE:
                cell.value = f"✓  ({diff:+.1f})"
                cell.font  = _font(bold=True, color=C_TITLE_FG, size=9)
                cell.fill  = _fill(C_OK_BG)
            elif abs(diff) <= 100:
                cell.value = f"⚠  ({diff:+.1f})"
                cell.font  = _font(bold=True, color="000000", size=9)
                cell.fill  = _fill(C_WARN_BG)
            else:
                cell.value = f"✗  ({diff:+.1f})"
                cell.font  = _font(bold=True, color=C_TITLE_FG, size=9)
                cell.fill  = _fill(C_ERR_BG)

    ws.column_dimensions["A"].width = 52
    ws.column_dimensions["B"].width = 36
    for ci in range(3, ncols + 1):
        ws.column_dimensions[_col(ci)].width = 16
    ws.freeze_panes = "C4"
    ws.sheet_view.showGridLines = False


# ── Main entry point ──────────────────────────────────────────────────────────

def write_excel(reconciled: dict, company: str, output_path: str,
                currency_unit: str = "INR Cr"):
    """Write final reconciled Excel. Called after all years are processed."""
    wb = openpyxl.load_workbook(output_path)

    all_years: set = set()
    for stmt_data in reconciled.values():
        for label, val_dict in stmt_data.items():
            if label != "_unmapped" and isinstance(val_dict, dict):
                all_years.update(val_dict.keys())
    years = sorted(all_years)
    print(f"    Years in reconciled output: {years}")

    for stmt in ["IS", "BS", "CFS"]:
        _write_stmt_sheet(wb, stmt, reconciled.get(stmt, {}), years, company, currency_unit)
        print(f"    ✓ {_TITLES[stmt]}")

    _write_sanity_sheet(wb, reconciled, years)
    print(f"    ✓ Sanity Checks")

    ordered = (
        [t[:31] for t in _TITLES.values() if t[:31] in wb.sheetnames]
        + ["Sanity Checks"]
        + sorted(s for s in wb.sheetnames if s.startswith("Raw_"))
        + [s for s in wb.sheetnames if s == "README"]
    )
    for idx, name in enumerate(ordered):
        if name in wb.sheetnames:
            current_idx = wb.sheetnames.index(name)
            if current_idx != idx:
                wb.move_sheet(name, offset=idx - current_idx)

    wb.save(output_path)
    print(f"    Saved → {output_path}")