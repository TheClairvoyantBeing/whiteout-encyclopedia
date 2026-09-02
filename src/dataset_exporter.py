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

import os
import json
import openpyxl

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
    print(f"\n📦 Exporting Datasets for Web Dashboard from '{excel_path}'...")
    wb = openpyxl.load_workbook(excel_path, data_only=True)

    base_dir = os.path.dirname(os.path.dirname(__file__)) if output_dir is None else output_dir
    data_dir = os.path.join(base_dir, 'data')
    dashboard_dir = os.path.join(base_dir, 'dashboard')

    os.makedirs(data_dir, exist_ok=True)
    os.makedirs(dashboard_dir, exist_ok=True)

    # 1. Research Cards Extraction (287 Cards across 9 Trees)
    tech_sheet_names = ['Battle', 'Growth', 'Economy', 'T11 Infantry', 'T11 Marksman', 'T11 Lancer', 'T12 Infantry', 'T12 Marksman', 'T12 Lancer']
    research_trees = []
    all_cards = []

    for sname in tech_sheet_names:
        ws = wb[sname]
        current_tier = "Tier 1"
        sheet_cards = []

        for r in range(1, ws.max_row + 1):
            c2_val = ws.cell(r, 2).value
            if c2_val and str(c2_val).startswith("TIER "):
                current_tier = str(c2_val)

            for c in range(1, ws.max_column + 1):
                if ws.cell(r, c).value == "Sl. No":
                    card_header_row = r - 1
                    card_name = ws.cell(card_header_row, c).value or f"Card at {c}"

                    # Resource columns
                    res_cols = []
                    col_idx = c + 1
                    while col_idx <= ws.max_column:
                        h = ws.cell(r, col_idx).value
                        if not h or h == "Sl. No":
                            break
                        res_cols.append((h, col_idx))
                        col_idx += 1

                    # Level-by-level costs
                    levels = []
                    dr = r + 1
                    while dr <= ws.max_row:
                        lvl = ws.cell(dr, c).value
                        if lvl == "Total" or lvl is None:
                            break
                        cost_dict = {}
                        for rname, c_idx in res_cols:
                            v = ws.cell(dr, c_idx).value
                            cost_dict[rname] = v if isinstance(v, (int, float)) else 0
                        levels.append({
                            'level': int(lvl) if str(lvl).isdigit() else lvl,
                            'costs': cost_dict
                        })
                        dr += 1

                    # Aggregate total card costs
                    total_costs = {}
                    for rname, _ in res_cols:
                        total_costs[rname] = sum(l['costs'].get(rname, 0) for l in levels)

                    card_obj = {
                        'id': f"{sname}_{current_tier}_{card_name}".replace(' ', '_').lower(),
                        'tree': sname,
                        'tier': current_tier,
                        'name': card_name,
                        'resources': [rc[0] for rc in res_cols],
                        'max_level': len(levels),
                        'levels': levels,
                        'total_costs': total_costs
                    }
                    sheet_cards.append(card_obj)
                    all_cards.append(card_obj)

        research_trees.append({
            'name': sname,
            'card_count': len(sheet_cards),
            'cards': sheet_cards
        })

    # 2. Buildings Extraction (25 Structures)
    bld_ws = wb['Buildings']
    buildings = []
    for r in range(1, bld_ws.max_row + 1):
        c2 = bld_ws.cell(r, 2).value
        if c2 and str(c2).startswith("🏛️ "):
            bname = str(c2).replace("🏛️ ", "").title()
            hdr_row = r + 1
            headers = []
            c_idx = 2
            while c_idx <= bld_ws.max_column:
                h = bld_ws.cell(hdr_row, c_idx).value
                if not h:
                    break
                headers.append((h, c_idx))
                c_idx += 1

            res_headers = [h for h in headers if h[0] not in ['Level', 'Prerequisites', 'Build Time', 'Building Power']]
            b_levels = []
            dr = r + 2
            while dr <= bld_ws.max_row:
                lvl = bld_ws.cell(dr, 2).value
                if lvl == "Total" or lvl is None:
                    break
                costs = {}
                for rname, col_pos in res_headers:
                    val = bld_ws.cell(dr, col_pos).value
                    costs[rname] = val if isinstance(val, (int, float)) else 0

                p_col = 3 + len(res_headers)
                t_col = p_col + 1
                pow_col = t_col + 1

                b_levels.append({
                    'level': str(lvl),
                    'costs': costs,
                    'prereq': str(bld_ws.cell(dr, p_col).value or ''),
                    'time': str(bld_ws.cell(dr, t_col).value or ''),
                    'power': bld_ws.cell(dr, pow_col).value if isinstance(bld_ws.cell(dr, pow_col).value, (int, float)) else 0
                })
                dr += 1

            total_b_costs = {}
            for rname, _ in res_headers:
                total_b_costs[rname] = sum(l['costs'].get(rname, 0) for l in b_levels)

            buildings.append({
                'id': f"bld_{bname}".replace(' ', '_').lower(),
                'name': bname,
                'resources': [h[0] for h in res_headers],
                'max_level': len(b_levels),
                'levels': b_levels,
                'total_costs': total_b_costs
            })

    # 3. Chief Gear & Charms Extraction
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
            tier = cg_ws.cell(r, 2).value
            if tier and tier != "Total":
                chief_gear.append({
                    'tier': str(tier),
                    'stars': str(cg_ws.cell(r, 3).value or ''),
                    'stage': str(cg_ws.cell(r, 4).value or ''),
                    'alloy': cg_ws.cell(r, 5).value or 0,
                    'cloth': cg_ws.cell(r, 6).value or 0,
                    'plans': cg_ws.cell(r, 7).value or 0,
                    'capacity': cg_ws.cell(r, 8).value or 0,
                    'stat': str(cg_ws.cell(r, 9).value or ''),
                    'power': cg_ws.cell(r, 10).value or 0
                })
        elif in_charms:
            lvl = cg_ws.cell(r, 2).value
            if lvl and str(lvl) not in ['Charm Level', 'Total']:
                chief_charms.append({
                    'level': str(lvl),
                    'stage': str(cg_ws.cell(r, 3).value or ''),
                    'guides': cg_ws.cell(r, 4).value or 0,
                    'designs': cg_ws.cell(r, 5).value or 0,
                    'stat': str(cg_ws.cell(r, 6).value or ''),
                    'power': cg_ws.cell(r, 7).value or 0
                })

    # 4. Hero Gear Mastery Extraction
    hg_ws = wb['Hero Gear']
    hero_mastery = []
    for r in range(5, hg_ws.max_row + 1):
        lvl = hg_ws.cell(r, 2).value
        if lvl:
            hero_mastery.append({
                'level': str(lvl),
                'stage': str(hg_ws.cell(r, 3).value or ''),
                'stones': hg_ws.cell(r, 4).value or 0,
                'stat': str(hg_ws.cell(r, 5).value or '')
            })

    # 5. Heroes Roster Extraction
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
                'url': h_ws.cell(r, 6).hyperlink.target if h_ws.cell(r, 6).hyperlink else ''
            })

    # 6. Pets Extraction
    p_ws = wb['Pets']
    pets = []
    for r in range(1, p_ws.max_row + 1):
        c2 = p_ws.cell(r, 2).value
        if c2 and str(c2).startswith("🦁 "):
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
                    'power': p_ws.cell(dr, 6).value or 0
                })
                dr += 1
            pets.append({
                'name': pname,
                'max_level': len(p_levels),
                'levels': p_levels,
                'total_food': sum(l['food'] for l in p_levels),
                'total_stones': sum(l['stones'] for l in p_levels)
            })

    # 7. Items Database Extraction
    i_ws = wb['Items Database']
    items = []
    for r in range(4, i_ws.max_row + 1):
        name = i_ws.cell(r, 2).value
        if name:
            items.append({
                'name': name,
                'category': i_ws.cell(r, 3).value or 'Material',
                'icon': i_ws.cell(r, 4).value or ''
            })

    # 8. Events Guide Extraction
    ev_ws = wb['Events Guide']
    events = []
    for r in range(4, ev_ws.max_row + 1):
        name = ev_ws.cell(r, 2).value
        if name:
            events.append({
                'name': name,
                'category': ev_ws.cell(r, 3).value or 'Regular',
                'url': ev_ws.cell(r, 4).hyperlink.target if ev_ws.cell(r, 4).hyperlink else ''
            })

    dataset = {
        'trees': research_trees,
        'cards': all_cards,
        'buildings': buildings,
        'chief_gear': chief_gear,
        'chief_charms': chief_charms,
        'hero_mastery': hero_mastery,
        'heroes': heroes,
        'pets': pets,
        'items': items,
        'events': events
    }

    # Save to data/game_data.json
    json_path = os.path.join(data_dir, 'game_data.json')
    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(dataset, f, ensure_ascii=False, indent=2)
    print(f"  -> Saved JSON encyclopedia: '{json_path}'")

    # Save to dashboard/data.js
    js_path = os.path.join(dashboard_dir, 'data.js')
    with open(js_path, 'w', encoding='utf-8') as f:
        f.write(f"window.GAME_DATA = {json.dumps(dataset, ensure_ascii=False)};\n")
    print(f"  -> Saved Dashboard JavaScript bundle: '{js_path}'")

    return json_path, js_path
