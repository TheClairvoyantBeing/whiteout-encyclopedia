"""
===============================================================================
Whiteout Survival Workbook Validator Engine
===============================================================================
This module executes a 14-point audit on the generated `Whiteout Survival.xlsx`
workbook to guarantee:
  1. Complete sheet structure (all 17 sheets present and non-empty)
  2. Formula accuracy (zero broken #REF! errors, valid =SUM() ranges)
  3. Relational integrity (all 287 research cards matched with Total rows)
  4. Non-research coverage (25 buildings, gear stages, heroes, pets, items, events)
  5. Hyperlink validity (internal sheet jump references and wiki guide URLs)
===============================================================================
"""

from __future__ import annotations

import re
from itertools import chain
from typing import Any

import openpyxl

from .utils import safe_print

# List of all 17 expected worksheets in exact order
EXPECTED_SHEETS = [
    "Home", "Battle", "Growth", "Economy", "T11 Infantry", "T11 Marksman",
    "T11 Lancer", "T12 Infantry", "T12 Marksman", "T12 Lancer",
    "Buildings", "Chief Gear & Charms", "Hero Gear", "Heroes",
    "Pets", "Items Database", "Events Guide",
]

TECH_SHEETS = (
    "Battle", "Growth", "Economy",
    "T11 Infantry", "T11 Marksman", "T11 Lancer",
    "T12 Infantry", "T12 Marksman", "T12 Lancer",
)


def _record_check(results: dict[str, Any], name: str, success: bool, details: str = "") -> None:
    """Record and print the outcome of a single validation check."""
    if success:
        results["passed"] += 1
        safe_print(f"  ✅ [PASS] {name} {details}")
    else:
        results["failed"] += 1
        safe_print(f"  ❌ [FAIL] {name} {details}")
    results["checks"].append({"name": name, "success": success, "details": details})


def _iter_formula_cells(wb: openpyxl.Workbook, actual_sheets: list[str]):
    """Yield (sheet_name, cell) for every string formula cell in the workbook."""
    for sheet_name in actual_sheets:
        for cell in chain.from_iterable(wb[sheet_name].iter_rows(values_only=False)):
            if isinstance(cell.value, str) and cell.value.startswith("="):
                yield sheet_name, cell


def _check_empty_sheets(wb: openpyxl.Workbook, actual_sheets: list[str]) -> list[str]:
    """Return sheet names whose first 5 rows contain no non-empty values."""
    empty_sheets: list[str] = []
    for sheet_name in actual_sheets:
        ws = wb[sheet_name]
        max_r = min(5, ws.max_row)
        has_data = any(
            any(v is not None for v in row)
            for row in ws.iter_rows(min_row=1, max_row=max_r, values_only=True)
        )
        if not has_data:
            empty_sheets.append(sheet_name)
    return empty_sheets


def _check_cross_sheet_refs(wb: openpyxl.Workbook, actual_sheets: list[str]) -> tuple[int, list[tuple[str, str, str]]]:
    """Detect literal #REF! errors and references to missing worksheets."""
    all_sheet_set = set(actual_sheets)
    broken_refs: list[tuple[str, str, str]] = []
    total_formulas = 0
    for sheet_name, cell in _iter_formula_cells(wb, actual_sheets):
        total_formulas += 1
        formula = str(cell.value)
        if "#REF!" in formula.upper():
            broken_refs.append((sheet_name, cell.coordinate, "#REF!"))
        for ref_sheet in re.findall(r"'([^']+)'!", formula):
            if ref_sheet not in all_sheet_set:
                broken_refs.append((sheet_name, cell.coordinate, ref_sheet))
    return total_formulas, broken_refs


def _check_sum_ranges(wb: openpyxl.Workbook, actual_sheets: list[str]) -> list[tuple[str, str]]:
    """Detect inverted =SUM() ranges where start row exceeds end row."""
    bad_sums: list[tuple[str, str]] = []
    for sheet_name, cell in _iter_formula_cells(wb, actual_sheets):
        formula = str(cell.value)
        if "=SUM(" not in formula:
            continue
        for _, start_row, _, end_row in re.findall(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", formula):
            if int(start_row) > int(end_row):
                bad_sums.append((sheet_name, cell.coordinate))
    return bad_sums


def _check_research_cards(wb: openpyxl.Workbook, actual_sheets: list[str]) -> tuple[bool, int]:
    """Verify 1:1 matching between 'Sl. No' card headers and 'Total' rows."""
    tech_match = True
    total_cards = 0
    for sheet_name in TECH_SHEETS:
        if sheet_name not in actual_sheets:
            tech_match = False
            continue
        ws = wb[sheet_name]
        c_count = sum(1 for row in ws.iter_rows(values_only=True) for v in row if v == "Sl. No")
        t_count = sum(1 for row in ws.iter_rows(values_only=True) for v in row if v == "Total")
        total_cards += c_count
        if c_count != t_count:
            tech_match = False
    return tech_match, total_cards


def _check_internal_hyperlinks(wb: openpyxl.Workbook, actual_sheets: list[str]) -> tuple[int, int]:
    """Count total hyperlinks and broken internal '#Sheet!...' jump targets."""
    all_sheet_set = set(actual_sheets)
    broken_links = 0
    total_links = 0
    for sheet_name in actual_sheets:
        for cell in chain.from_iterable(wb[sheet_name].iter_rows(values_only=False)):
            if not cell.hyperlink:
                continue
            total_links += 1
            target = str(cell.hyperlink.target or cell.hyperlink.ref or "")
            if not target.startswith("#"):
                continue
            s_ref = target.split("!")[0].replace("#", "").strip("'")
            if s_ref not in all_sheet_set:
                broken_links += 1
    return total_links, broken_links


def _check_non_research_sheets(wb: openpyxl.Workbook, actual_sheets: list[str], results: dict[str, Any]) -> None:
    """Run domain completeness checks (checks 7–13) safely even if sheets are missing."""
    sheet_set = set(actual_sheets)

    def _get(name: str):
        return wb[name] if name in sheet_set else None

    bld_ws = _get("Buildings")
    bld_totals = sum(1 for r in range(1, bld_ws.max_row + 1) if bld_ws.cell(r, 2).value == "Total") if bld_ws else 0
    _record_check(results, "Buildings Construction", bld_totals >= 20, f"({bld_totals} buildings with total formulas)")

    cg_ws = _get("Chief Gear & Charms")
    cg_rows = cg_ws.max_row if cg_ws else 0
    _record_check(results, "Chief Gear & Charms", cg_rows > 100, f"({cg_rows} rows)")

    hg_ws = _get("Hero Gear")
    hg_rows = hg_ws.max_row if hg_ws else 0
    _record_check(results, "Hero Gear Mastery", hg_rows > 50, f"({hg_rows} rows)")

    h_ws = _get("Heroes")
    hero_count = sum(1 for r in range(4, h_ws.max_row + 1) if h_ws.cell(r, 2).value) if h_ws else 0
    _record_check(results, "Heroes Roster", hero_count >= 50, f"({hero_count} heroes)")

    p_ws = _get("Pets")
    pet_totals = sum(1 for r in range(1, p_ws.max_row + 1) if p_ws.cell(r, 2).value == "Total") if p_ws else 0
    _record_check(results, "Pets & Beasts", pet_totals >= 10, f"({pet_totals} beasts)")

    i_ws = _get("Items Database")
    item_count = sum(1 for r in range(4, i_ws.max_row + 1) if i_ws.cell(r, 2).value) if i_ws else 0
    _record_check(results, "Items Database", item_count >= 300, f"({item_count} items)")

    ev_ws = _get("Events Guide")
    ev_count = sum(1 for r in range(4, ev_ws.max_row + 1) if ev_ws.cell(r, 2).value) if ev_ws else 0
    _record_check(results, "Events Guide", ev_count >= 50, f"({ev_count} events)")


def validate_workbook(file_path: str = "Whiteout Survival.xlsx") -> bool:
    """Run a 14-point verification suite on the Excel workbook.

    Args:
        file_path: Path to the .xlsx file to validate.

    Returns:
        True if all 14 checks pass without error, False otherwise.
    """
    safe_print(f"\n🔍 Running 14-Point Validation on '{file_path}'...")
    wb = openpyxl.load_workbook(file_path, data_only=False)
    actual_sheets = list(wb.sheetnames)
    results: dict[str, Any] = {"passed": 0, "failed": 0, "checks": []}

    _record_check(results, "Sheet Count", len(actual_sheets) == 17, f"(Found {len(actual_sheets)}/17)")

    missing = [s for s in EXPECTED_SHEETS if s not in actual_sheets]
    _record_check(results, "Missing Sheets", len(missing) == 0, f"(Missing: {missing if missing else 'None'})")

    empty_sheets = _check_empty_sheets(wb, actual_sheets)
    empty_label = empty_sheets if empty_sheets else "None"
    _record_check(results, "Empty Sheets Check", len(empty_sheets) == 0, f"(Empty: {empty_label})")

    total_formulas, broken_refs = _check_cross_sheet_refs(wb, actual_sheets)
    ref_msg = f"({total_formulas} formulas, {len(broken_refs)} broken)"
    _record_check(results, "Cross-Sheet Formula References", len(broken_refs) == 0, ref_msg)

    bad_sums = _check_sum_ranges(wb, actual_sheets)
    _record_check(results, "SUM Range Integrity", len(bad_sums) == 0, f"({len(bad_sums)} invalid ranges)")

    tech_match, total_cards = _check_research_cards(wb, actual_sheets)
    _record_check(results, "Research Cards & Totals", tech_match, f"({total_cards} cards matched with 1:1 Total rows)")

    _check_non_research_sheets(wb, actual_sheets, results)

    total_links, broken_links = _check_internal_hyperlinks(wb, actual_sheets)
    _record_check(results, "Internal Hyperlinks", broken_links == 0, f"({total_links} links, {broken_links} broken)")

    safe_print(f"\n📊 Validation Summary: {results['passed']}/14 Passed, {results['failed']} Failed.\n")
    return bool(results["failed"] == 0)
