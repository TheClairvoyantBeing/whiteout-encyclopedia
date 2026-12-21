"""
===============================================================================
Whiteout Survival Dataset Exporter
===============================================================================
This module extracts structured game data from `Whiteout Survival.xlsx` into:
  1. `data/game_data.json`: Comprehensive JSON encyclopedia for data pipelines.
  2. `dashboard/data.js`: Browser-ready JavaScript bundle that allows the
     Power BI web dashboard to function completely offline without CORS or API servers.
===============================================================================
"""

import json
import os

import openpyxl

TECH_SHEET_NAMES = (
    'Battle', 'Growth', 'Economy',
    'T11 Infantry', 'T11 Marksman', 'T11 Lancer',
    'T12 Infantry', 'T12 Marksman', 'T12 Lancer',
)
_BUILDING_META_HEADERS = frozenset({'Level', 'Prerequisites', 'Build Time', 'Building Power'})




def _safe_print(msg: str) -> None:
    """Print Unicode text safely even on non-UTF-8 Windows consoles."""
    try:
        print(msg)
    except UnicodeEncodeError:
        enc = getattr(__import__("sys").stdout, "encoding", None) or "ascii"
        print(msg.encode(enc, errors="replace").decode(enc, errors="replace"))

def _as_number(val):
    return val if isinstance(val, (int, float)) else 0


def _extract_card_block(ws, sname: str, current_tier: str, r: int, c: int) -> dict:
    """Extracts a single research card table starting at the 'Sl. No' cell (r, c)."""
    card_name = ws.cell(r - 1, c).value or f"Card at {c}"

    res_cols = []
    col_idx = c + 1
    while col_idx <= ws.max_column:
        h = ws.cell(r, col_idx).value
        if not h or h == "Sl. No":
            break
        res_cols.append((h, col_idx))
        col_idx += 1

    levels = []
    dr = r + 1
    while dr <= ws.max_row:
        lvl = ws.cell(dr, c).value
        if lvl == "Total" or lvl is None:
            break
        cost_dict = {rname: _as_number(ws.cell(dr, c_idx).value) for rname, c_idx in res_cols}
        levels.append({
            'level': int(lvl) if str(lvl).isdigit() else lvl,
            'costs': cost_dict,
        })
        dr += 1

    total_costs = {
        rname: sum(item['costs'].get(rname, 0) for item in levels)
        for rname, _ in res_cols
    }
    return {
        'id': f"{sname}_{current_tier}_{card_name}".replace(' ', '_').lower(),
        'tree': sname,
        'tier': current_tier,
        'name': card_name,
        'resources': [rc[0] for rc in res_cols],
        'max_level': len(levels),
        'levels': levels,
        'total_costs': total_costs,
    }


def _extract_research_trees(wb) -> tuple[list[dict], list[dict]]:
    """Extracts all research trees and flattened card records from the 9 tech sheets."""
    research_trees = []
    all_cards = []

    for sname in TECH_SHEET_NAMES:
        ws = wb[sname]
        current_tier = "Tier 1"
        sheet_cards = []

        for r in range(1, ws.max_row + 1):
            c2_val = ws.cell(r, 2).value
            if c2_val and str(c2_val).startswith("TIER "):
                current_tier = str(c2_val)

            for c in range(1, ws.max_column + 1):
                if ws.cell(r, c).value == "Sl. No":
                    card_obj = _extract_card_block(ws, sname, current_tier, r, c)
                    sheet_cards.append(card_obj)
                    all_cards.append(card_obj)

        research_trees.append({
            'name': sname,
            'card_count': len(sheet_cards),
            'cards': sheet_cards,
        })

    return research_trees, all_cards


def _extract_single_building(ws, header_row: int, title_val: str) -> dict:
    """Extracts one building block starting at its '🏛️ <NAME>' header row."""
    bname = str(title_val).replace("🏛️ ", "").title()
    hdr_row = header_row + 1

    headers = []
    c_idx = 2
    while c_idx <= ws.max_column:
        h = ws.cell(hdr_row, c_idx).value
        if not h:
            break
        headers.append((h, c_idx))
        c_idx += 1

    res_headers = [h for h in headers if h[0] not in _BUILDING_META_HEADERS]
    p_col = 3 + len(res_headers)
    t_col = p_col + 1
    pow_col = t_col + 1

    b_levels = []
    dr = header_row + 2
    while dr <= ws.max_row:
        lvl = ws.cell(dr, 2).value
        if lvl == "Total" or lvl is None:
            break
        costs = {rname: _as_number(ws.cell(dr, col_pos).value) for rname, col_pos in res_headers}
        b_levels.append({
            'level': str(lvl),
            'costs': costs,
            'prereq': str(ws.cell(dr, p_col).value or ''),
            'time': str(ws.cell(dr, t_col).value or ''),
            'power': _as_number(ws.cell(dr, pow_col).value),
        })
        dr += 1

    total_b_costs = {
        rname: sum(item['costs'].get(rname, 0) for item in b_levels)
        for rname, _ in res_headers
    }
    return {
        'id': f"bld_{bname}".replace(' ', '_').lower(),
        'name': bname,
        'resources': [h[0] for h in res_headers],
        'max_level': len(b_levels),
        'levels': b_levels,
        'total_costs': total_b_costs,
    }


def _extract_buildings(wb) -> list[dict]:
    """Extracts all construction buildings from the 'Buildings' sheet."""
    bld_ws = wb['Buildings']
    buildings = []
    for r in range(1, bld_ws.max_row + 1):
        c2 = bld_ws.cell(r, 2).value
        if c2 and str(c2).startswith("🏛️ "):
            buildings.append(_extract_single_building(bld_ws, r, c2))
    return buildings


def _extract_chief_gear_and_charms(wb) -> tuple[list[dict], list[dict]]:
    """Extracts Chief Gear and Chief Charms tables from 'Chief Gear & Charms'."""
    cg_ws = wb['Chief Gear & Charms']
    chief_gear = []
    chief_charms = []
    in_charms = False

    for r in range(1, cg_ws.max_row + 1):
        c2 = cg_ws.cell(r, 2).value
        if c2 and "2. CHIEF CHARMS" in str(c2):
            in_charms = True
            continue
        if not in_charms and r >= 5:
            if c2 and c2 != "Total":
                chief_gear.append({
                    'tier': str(c2),
                    'stars': str(cg_ws.cell(r, 3).value or ''),
                    'stage': str(cg_ws.cell(r, 4).value or ''),
                    'alloy': cg_ws.cell(r, 5).value or 0,
                    'cloth': cg_ws.cell(r, 6).value or 0,
                    'plans': cg_ws.cell(r, 7).value or 0,
                    'capacity': cg_ws.cell(r, 8).value or 0,
                    'stat': str(cg_ws.cell(r, 9).value or ''),
                    'power': cg_ws.cell(r, 10).value or 0,
                })
        elif in_charms and c2 and str(c2) not in ('Charm Level', 'Total'):
            chief_charms.append({
                'level': str(c2),
                'stage': str(cg_ws.cell(r, 3).value or ''),
                'guides': cg_ws.cell(r, 4).value or 0,
                'designs': cg_ws.cell(r, 5).value or 0,
                'stat': str(cg_ws.cell(r, 6).value or ''),
                'power': cg_ws.cell(r, 7).value or 0,
            })

    return chief_gear, chief_charms


def _extract_hero_mastery(wb) -> list[dict]:
    """Extracts Hero Gear Mastery levels from 'Hero Gear'."""
    hg_ws = wb['Hero Gear']
    hero_mastery = []
    for r in range(5, hg_ws.max_row + 1):
        lvl = hg_ws.cell(r, 2).value
        if lvl:
            hero_mastery.append({
                'level': str(lvl),
                'stage': str(hg_ws.cell(r, 3).value or ''),
                'stones': hg_ws.cell(r, 4).value or 0,
                'stat': str(hg_ws.cell(r, 5).value or ''),
            })
    return hero_mastery


def _extract_heroes(wb) -> list[dict]:
    """Extracts the Heroes roster from the 'Heroes' sheet."""
    h_ws = wb['Heroes']
    heroes = []
    for r in range(4, h_ws.max_row + 1):
        name = h_ws.cell(r, 2).value
        if name:
            heroes.append({
                'name': name,
                'rarity': h_ws.cell(r, 3).value or 'Rare',
                'troop_type': h_ws.cell(r, 4).value or 'General',
                'generation': h_ws.cell(r, 5).value or 'Gen 1',
                'url': h_ws.cell(r, 6).hyperlink.target if h_ws.cell(r, 6).hyperlink else '',
            })
    return heroes


def _extract_pets(wb) -> list[dict]:
    """Extracts all pets and their level milestones from the 'Pets' sheet."""
    p_ws = wb['Pets']
    pets = []
    for r in range(1, p_ws.max_row + 1):
        c2 = p_ws.cell(r, 2).value
        if not (c2 and str(c2).startswith("🦁 ")):
            continue
        pname = str(c2).replace("🦁 ", "").title()
        p_levels = []
        dr = r + 2
        while dr <= p_ws.max_row:
            lvl = p_ws.cell(dr, 2).value
            if lvl == "Total" or lvl is None:
                break
            p_levels.append({
                'level': int(lvl) if str(lvl).isdigit() else lvl,
                'food': p_ws.cell(dr, 3).value or 0,
                'stones': p_ws.cell(dr, 4).value or 0,
                'buff': str(p_ws.cell(dr, 5).value or ''),
                'power': p_ws.cell(dr, 6).value or 0,
            })
            dr += 1
        pets.append({
            'name': pname,
            'max_level': len(p_levels),
            'levels': p_levels,
            'total_food': sum(item['food'] for item in p_levels),
            'total_stones': sum(item['stones'] for item in p_levels),
        })
    return pets


def _extract_items(wb) -> list[dict]:
    """Extracts the items catalog from 'Items Database'."""
    i_ws = wb['Items Database']
    items = []
    for r in range(4, i_ws.max_row + 1):
        name = i_ws.cell(r, 2).value
        if name:
            items.append({
                'name': name,
                'category': i_ws.cell(r, 3).value or 'Material',
                'icon': i_ws.cell(r, 4).value or '',
            })
    return items


def _extract_events(wb) -> list[dict]:
    """Extracts the events directory from 'Events Guide'."""
    ev_ws = wb['Events Guide']
    events = []
    for r in range(4, ev_ws.max_row + 1):
        name = ev_ws.cell(r, 2).value
        if name:
            events.append({
                'name': name,
                'category': ev_ws.cell(r, 3).value or 'Regular',
                'url': ev_ws.cell(r, 4).hyperlink.target if ev_ws.cell(r, 4).hyperlink else '',
            })
    return events


def _save_dataset_bundles(dataset: dict, data_dir: str, dashboard_dir: str) -> tuple[str, str]:
    """Writes JSON encyclopedia and offline dashboard JS bundle."""
    json_path = os.path.join(data_dir, 'game_data.json')
    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(dataset, f, ensure_ascii=False, indent=2)
    print(f"  -> Saved JSON encyclopedia: '{json_path}'")

    js_path = os.path.join(dashboard_dir, 'data.js')
    with open(js_path, 'w', encoding='utf-8') as f:
        f.write(f"window.GAME_DATA = {json.dumps(dataset, ensure_ascii=False)};\n")
    print(f"  -> Saved Dashboard JavaScript bundle: '{js_path}'")
    return json_path, js_path


def export_dashboard_datasets(excel_path: str = "Whiteout Survival.xlsx", output_dir: str = None) -> tuple[str, str]:
    """
    Extracts all research cards, buildings, gears, heroes, pets, items, and events
    from the Excel workbook and saves JSON and JS dataset bundles.

    Args:
        excel_path: Path to the generated Excel workbook.
        output_dir: Optional root directory path (defaults to project root).

    Returns:
        tuple (json_path, js_path)
    """
    _safe_print(f"\n📦 Exporting Datasets for Web Dashboard from '{excel_path}'...")
    wb = openpyxl.load_workbook(excel_path, data_only=True)

    base_dir = os.path.dirname(os.path.dirname(__file__)) if output_dir is None else output_dir
    data_dir = os.path.join(base_dir, 'data')
    dashboard_dir = os.path.join(base_dir, 'dashboard')
    os.makedirs(data_dir, exist_ok=True)
    os.makedirs(dashboard_dir, exist_ok=True)

    research_trees, all_cards = _extract_research_trees(wb)
    chief_gear, chief_charms = _extract_chief_gear_and_charms(wb)

    dataset = {
        'trees': research_trees,
        'cards': all_cards,
        'buildings': _extract_buildings(wb),
        'chief_gear': chief_gear,
        'chief_charms': chief_charms,
        'hero_mastery': _extract_hero_mastery(wb),
        'heroes': _extract_heroes(wb),
        'pets': _extract_pets(wb),
        'items': _extract_items(wb),
        'events': _extract_events(wb),
    }

    return _save_dataset_bundles(dataset, data_dir, dashboard_dir)
