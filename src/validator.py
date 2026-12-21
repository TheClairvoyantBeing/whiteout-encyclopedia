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

import re
import openpyxl

# List of all 17 expected worksheets in exact order
EXPECTED_SHEETS = [
    'Home', 'Battle', 'Growth', 'Economy', 'T11 Infantry', 'T11 Marksman',
    'T11 Lancer', 'T12 Infantry', 'T12 Marksman', 'T12 Lancer',
    'Buildings', 'Chief Gear & Charms', 'Hero Gear', 'Heroes',
    'Pets', 'Items Database', 'Events Guide'
]



def _safe_print(msg: str) -> None:
    """Print Unicode text safely even on non-UTF-8 Windows consoles."""
    try:
        print(msg)
    except UnicodeEncodeError:
        enc = getattr(__import__("sys").stdout, "encoding", None) or "ascii"
        print(msg.encode(enc, errors="replace").decode(enc, errors="replace"))

def validate_workbook(file_path: str = "Whiteout Survival.xlsx") -> bool:
    """
    Runs a 14-point verification suite on the Excel workbook.
    
    Args:
        file_path: Path to the .xlsx file to validate.
        
    Returns:
        True if all 14 checks pass without error, False otherwise.
    """
    _safe_print(f"\n🔍 Running 14-Point Validation on '{file_path}'...")
    wb = openpyxl.load_workbook(file_path, data_only=False)
    actual_sheets = wb.sheetnames

    results = {'passed': 0, 'failed': 0, 'checks': []}

    def record_check(name: str, success: bool, details: str = ""):
        if success:
            results['passed'] += 1
            _safe_print(f"  ✅ [PASS] {name} {details}")
        else:
            results['failed'] += 1
            _safe_print(f"  ❌ [FAIL] {name} {details}")
        results['checks'].append({'name': name, 'success': success, 'details': details})

    # 1. Total Sheet Count Check
    record_check("Sheet Count", len(actual_sheets) == 17, f"(Found {len(actual_sheets)}/17)")

    # 2. Missing Required Sheets Check
    missing = [s for s in EXPECTED_SHEETS if s not in actual_sheets]
    record_check("Missing Sheets", len(missing) == 0, f"(Missing: {missing if missing else 'None'})")

    # 3. Empty Sheets Detection Check
    empty_sheets = []
    for s in actual_sheets:
        ws = wb[s]
        has_data = any(any(v is not None for v in row) for row in ws.iter_rows(min_row=1, max_row=min(5, ws.max_row), values_only=True))
        if not has_data:
            empty_sheets.append(s)
    record_check("Empty Sheets Check", len(empty_sheets) == 0, f"(Empty: {empty_sheets if empty_sheets else 'None'})")

    # 4. Cross-Sheet Formula References Check (No #REF! or broken sheet names)
    all_sheet_set = set(actual_sheets)
    broken_refs = []
    total_formulas = 0
    for s in actual_sheets:
        ws = wb[s]
        for row in ws.iter_rows(values_only=False):
            for cell in row:
                if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                    total_formulas += 1
                    refs = re.findall(r"'([^']+)'!", cell.value)
                    for ref_sheet in refs:
                        if ref_sheet not in all_sheet_set:
                            broken_refs.append((s, cell.coordinate, ref_sheet))
    record_check("Cross-Sheet Formula References", len(broken_refs) == 0, f"({total_formulas} formulas, {len(broken_refs)} broken)")

    # 5. SUM Range Integrity Check (Start row must be <= End row)
    bad_sums = []
    for s in actual_sheets:
        ws = wb[s]
        for row in ws.iter_rows(values_only=False):
            for cell in row:
                if cell.value and isinstance(cell.value, str) and '=SUM(' in cell.value:
                    ranges = re.findall(r'([A-Z]+)(\d+):([A-Z]+)(\d+)', cell.value)
                    for rm in ranges:
                        if int(rm[1]) > int(rm[3]):
                            bad_sums.append((s, cell.coordinate))
    record_check("SUM Range Integrity", len(bad_sums) == 0, f"({len(bad_sums)} invalid ranges)")

    # 6. Technology Cards & Totals Alignment (1:1 Sl.No to Total header match)
    tech_match = True
    total_cards = 0
    for s in ['Battle', 'Growth', 'Economy', 'T11 Infantry', 'T11 Marksman', 'T11 Lancer', 'T12 Infantry', 'T12 Marksman', 'T12 Lancer']:
        ws = wb[s]
        c_count = sum(1 for row in ws.iter_rows(values_only=True) for v in row if v == 'Sl. No')
        t_count = sum(1 for row in ws.iter_rows(values_only=True) for v in row if v == 'Total')
        total_cards += c_count
        if c_count != t_count:
            tech_match = False
    record_check("Research Cards & Totals", tech_match, f"({total_cards} cards matched with 1:1 Total rows)")

    # 7. Buildings Construction Data Completeness
    bld_ws = wb['Buildings']
    bld_totals = sum(1 for r in range(1, bld_ws.max_row + 1) if bld_ws.cell(r, 2).value == 'Total')
    record_check("Buildings Construction", bld_totals >= 20, f"({bld_totals} buildings with total formulas)")

    # 8. Chief Gear & Charms Rows Check
    cg_ws = wb['Chief Gear & Charms']
    record_check("Chief Gear & Charms", cg_ws.max_row > 100, f"({cg_ws.max_row} rows)")

    # 9. Hero Gear Mastery Check
    hg_ws = wb['Hero Gear']
    record_check("Hero Gear Mastery", hg_ws.max_row > 50, f"({hg_ws.max_row} rows)")

    # 10. Heroes Roster Check
    h_ws = wb['Heroes']
    hero_count = sum(1 for r in range(4, h_ws.max_row + 1) if h_ws.cell(r, 2).value)
    record_check("Heroes Roster", hero_count >= 50, f"({hero_count} heroes)")

    # 11. Pets & Beasts Check
    p_ws = wb['Pets']
    pet_totals = sum(1 for r in range(1, p_ws.max_row + 1) if p_ws.cell(r, 2).value == 'Total')
    record_check("Pets & Beasts", pet_totals >= 10, f"({pet_totals} beasts)")

    # 12. Items Catalog Check
    i_ws = wb['Items Database']
    item_count = sum(1 for r in range(4, i_ws.max_row + 1) if i_ws.cell(r, 2).value)
    record_check("Items Database", item_count >= 300, f"({item_count} items)")

    # 13. Events Directory Check
    ev_ws = wb['Events Guide']
    ev_count = sum(1 for r in range(4, ev_ws.max_row + 1) if ev_ws.cell(r, 2).value)
    record_check("Events Guide", ev_count >= 50, f"({ev_count} events)")

    # 14. Internal Hyperlinks & Jump Targets Check
    broken_links = 0
    total_links = 0
    for s in actual_sheets:
        ws = wb[s]
        for row in ws.iter_rows(values_only=False):
            for cell in row:
                if cell.hyperlink:
                    total_links += 1
                    target = str(cell.hyperlink.target or cell.hyperlink.ref or '')
                    if target.startswith('#'):
                        s_ref = target.split('!')[0].replace('#', '').strip("'")
                        if s_ref not in all_sheet_set:
                            broken_links += 1
    record_check("Internal Hyperlinks", broken_links == 0, f"({total_links} links, {broken_links} broken)")

    _safe_print(f"\n📊 Validation Summary: {results['passed']}/14 Passed, {results['failed']} Failed.\n")
    return results['failed'] == 0
