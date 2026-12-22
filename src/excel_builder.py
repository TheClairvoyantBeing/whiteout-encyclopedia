"""
===============================================================================
Whiteout Survival Excel Builder Engine
===============================================================================
This module constructs the master `Whiteout Survival.xlsx` spreadsheet containing
17 complete worksheets, live `=SUM(...)` formulas, side-by-side table layouts,
and the Executive `Home` Resource Management Dashboard.

Worksheets Built:
  1. Home: Master Resource Dashboard (KPIs, Slicers, Progression tables)
  2-10. Battle, Growth, Economy, T11 (Inf/Mark/Lan), T12 (Inf/Mark/Lan)
  11. Buildings: 25+ City buildings with build times & prerequisites
  12. Chief Gear & Charms: Upgrades from Tier 1 to Solar & Charms 1-11+
  13. Hero Gear: Mastery Essence Stones & EXP leveling
  14. Heroes: Complete 74-hero roster with generations & rarities
  15. Pets: 14 Beasts with Pet Food & Advancement Stones
  16. Items Database: 459 Game items catalog
  17. Events Guide: 65 In-game events with wiki guide hyperlinks
===============================================================================
"""

import openpyxl
from openpyxl.utils import get_column_letter

from .config import (
    ALIGN_CENTER,
    ALIGN_LEFT,
    ALIGN_RIGHT,
    FONT_FAMILY,
    STANDARD_RESOURCES_ORDER,
    STYLE_BANNER_FILL,
    STYLE_BANNER_FONT,
    STYLE_CARD_HEADER_FILL,
    STYLE_CARD_HEADER_FONT,
    STYLE_GRAND_TOTAL_FILL,
    STYLE_GRAND_TOTAL_FONT,
    STYLE_NAV_BTN_FILL,
    STYLE_NAV_BTN_FONT,
    STYLE_REGULAR_BOLD_FONT,
    STYLE_REGULAR_FONT,
    STYLE_SECTION_FILL,
    STYLE_SECTION_FONT,
    STYLE_TABLE_HEADER_FILL,
    STYLE_TABLE_HEADER_FONT,
    STYLE_TOTAL_FILL,
    STYLE_TOTAL_FONT,
    TABLE_BORDER,
    TOTAL_BORDER,
)
from .utils import safe_print

TECH_SHEET_NAMES = (
    'Battle', 'Growth', 'Economy',
    'T11 Infantry', 'T11 Marksman', 'T11 Lancer',
    'T12 Infantry', 'T12 Marksman', 'T12 Lancer',
)
_RESEARCH_RES_ORDER = ('Refined Fire Crystal', 'Refined Fire Shards', 'Steel', 'Meat', 'Wood', 'Coal', 'Iron')
_BUILDING_RES_ORDER = ('Meat', 'Wood', 'Coal', 'Iron', 'Steel', 'Fire Crystal', 'Refined Fire Crystal')




def _style_banner(ws, end_col: int, title: str, row: int = 1):
    """Applies a merged banner row across columns 2..end_col."""
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=end_col)
    cell = ws.cell(row, 2, value=title)
    cell.font = STYLE_BANNER_FONT
    cell.fill = STYLE_BANNER_FILL
    cell.alignment = ALIGN_CENTER
    for c in range(2, end_col + 1):
        ws.cell(row, c).fill = STYLE_BANNER_FILL
    return cell


def _style_header_row(ws, row: int, headers, start_col: int = 2):
    """Writes styled table header labels across a row."""
    for c_i, label in enumerate(headers, start_col):
        cell = ws.cell(row, c_i, value=label)
        cell.font = STYLE_TABLE_HEADER_FONT
        cell.fill = STYLE_TABLE_HEADER_FILL
        cell.alignment = ALIGN_CENTER
        cell.border = TABLE_BORDER


def _autofit_sheet(ws, min_width: int = 14, col_a_width: int = 4, skip_formulas: bool = False):
    """Adjusts worksheet column widths based on cell value lengths."""
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value and (not skip_formulas or not str(cell.value).startswith('=')):
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max(max_len + 3, min_width)
    ws.column_dimensions['A'].width = col_a_width


def _order_resources(available, preferred_order) -> list:
    """Orders resources using a preferred sequence followed by any extras."""
    ordered = [r for r in preferred_order if r in available]
    for r in available:
        if r not in ordered:
            ordered.append(r)
    return ordered


def _collect_card_blocks(cards, parsed_cards: dict) -> tuple[list[dict], int]:
    """Builds layout block descriptors for research cards within one tier."""
    card_col_start = 2
    card_blocks = []
    for cname, href in cards:
        card_data = parsed_cards.get(href)
        if not card_data or not card_data['rows']:
            continue
        res_in_card = _order_resources(card_data['resources'], _RESEARCH_RES_ORDER)
        num_cols = 1 + len(res_in_card)
        card_blocks.append({
            'name': cname,
            'href': href,
            'data': card_data,
            'resources': res_in_card,
            'col_start': card_col_start,
            'col_count': num_cols,
        })
        card_col_start += num_cols + 1
    return card_blocks, card_col_start - 2


def _write_tech_card(ws, cat_name: str, block: dict, card_header_row: int) -> tuple[dict, int]:
    """Writes one side-by-side technology card table and returns its cell refs and row count."""
    col_header_row = card_header_row + 1
    data_start_row = card_header_row + 2
    c_start = block['col_start']
    c_end = c_start + block['col_count'] - 1
    cname = block['name']
    rows = block['data']['rows']
    resources = block['resources']

    name_cell = ws.cell(row=card_header_row, column=c_start, value=cname)
    name_cell.font = STYLE_CARD_HEADER_FONT
    name_cell.fill = STYLE_CARD_HEADER_FILL
    name_cell.alignment = ALIGN_CENTER
    if c_end > c_start:
        ws.merge_cells(start_row=card_header_row, start_column=c_start, end_row=card_header_row, end_column=c_end)
        for c_i in range(c_start, c_end + 1):
            ws.cell(row=card_header_row, column=c_i).fill = STYLE_CARD_HEADER_FILL

    _style_header_row(ws, col_header_row, ["Sl. No"] + resources, start_col=c_start)

    for r_idx, row_item in enumerate(rows):
        r_num = data_start_row + r_idx
        lvl_cell = ws.cell(row=r_num, column=c_start, value=row_item['level'])
        lvl_cell.font = STYLE_REGULAR_FONT
        lvl_cell.alignment = ALIGN_CENTER
        lvl_cell.border = TABLE_BORDER

        for r_i, rname in enumerate(resources):
            val = row_item['costs'].get(rname, 0)
            val_cell = ws.cell(row=r_num, column=c_start + 1 + r_i, value=val)
            val_cell.font = STYLE_REGULAR_FONT
            val_cell.border = TABLE_BORDER
            if isinstance(val, (int, float)):
                val_cell.number_format = "#,##0"
                val_cell.alignment = ALIGN_RIGHT
            else:
                val_cell.alignment = ALIGN_CENTER

    total_row_num = data_start_row + len(rows)
    total_label_cell = ws.cell(row=total_row_num, column=c_start, value="Total")
    total_label_cell.font = STYLE_TOTAL_FONT
    total_label_cell.fill = STYLE_TOTAL_FILL
    total_label_cell.alignment = ALIGN_CENTER
    total_label_cell.border = TOTAL_BORDER

    card_res_cells = {}
    for r_i, rname in enumerate(resources):
        r_col = c_start + 1 + r_i
        col_letter = get_column_letter(r_col)
        sum_formula = f"=SUM({col_letter}{data_start_row}:{col_letter}{total_row_num - 1})"
        tot_cell = ws.cell(row=total_row_num, column=r_col, value=sum_formula)
        tot_cell.font = STYLE_TOTAL_FONT
        tot_cell.fill = STYLE_TOTAL_FILL
        tot_cell.number_format = "#,##0"
        tot_cell.alignment = ALIGN_RIGHT
        tot_cell.border = TOTAL_BORDER
        card_res_cells[rname] = f"'{cat_name}'!{col_letter}{total_row_num}"

    return {'name': cname, 'res_cells': card_res_cells}, len(rows)


def _build_tier_section(ws, cat_name: str, tier: dict, parsed_cards: dict, current_row: int) -> tuple[dict | None, int]:
    """Renders one tier banner and all of its side-by-side research cards."""
    if not tier['cards']:
        return None, current_row
    card_blocks, max_col_tier = _collect_card_blocks(tier['cards'], parsed_cards)
    if not card_blocks:
        return None, current_row

    tier_title = tier['tier_title']
    tier_banner_cell = ws.cell(row=current_row, column=2, value=f"{tier_title.upper()}")
    tier_banner_cell.font = STYLE_SECTION_FONT
    tier_banner_cell.fill = STYLE_SECTION_FILL
    tier_banner_cell.alignment = ALIGN_CENTER

    cat_cell = ws.cell(row=current_row, column=1, value=cat_name)
    cat_cell.font = STYLE_SECTION_FONT
    cat_cell.alignment = ALIGN_LEFT

    if max_col_tier > 2:
        ws.merge_cells(start_row=current_row, start_column=2, end_row=current_row, end_column=max_col_tier)
        for col_idx in range(2, max_col_tier + 1):
            ws.cell(row=current_row, column=col_idx).fill = STYLE_SECTION_FILL

    card_header_row = current_row + 2
    max_rows_in_tier = 0
    tier_card_refs = []
    for block in card_blocks:
        card_ref, num_rows = _write_tech_card(ws, cat_name, block, card_header_row)
        tier_card_refs.append(card_ref)
        max_rows_in_tier = max(max_rows_in_tier, num_rows)

    next_row = (card_header_row + 2) + max_rows_in_tier + 3
    return {'tier_title': tier_title, 'cards': tier_card_refs}, next_row


def _build_tech_sheets(wb, res_structure: dict, parsed_cards: dict) -> dict[str, list[dict]]:
    """Builds the 9 technology research worksheets and returns tier cell references."""
    sheet_tier_data: dict[str, list[dict]] = {}
    for cat_name in TECH_SHEET_NAMES:
        ws = wb.create_sheet(title=cat_name[:31])
        ws.views.sheetView[0].showGridLines = True
        sheet_tier_data[cat_name] = []
        current_row = 1

        for tier in res_structure.get(cat_name, []):
            tier_entry, current_row = _build_tier_section(ws, cat_name, tier, parsed_cards, current_row)
            if tier_entry is not None:
                sheet_tier_data[cat_name].append(tier_entry)

        _autofit_sheet(ws, min_width=11, col_a_width=16, skip_formulas=True)
    return sheet_tier_data


def _write_building_row(ws, row_num: int, r_item: dict, res_list: list) -> None:
    """Write a single building upgrade level row."""
    _write_styled_cell(ws, row_num, 2, r_item["level"], align=ALIGN_CENTER)
    for res_i, rname in enumerate(res_list):
        _write_styled_cell(ws, row_num, 3 + res_i, r_item["costs"].get(rname, 0), align=ALIGN_RIGHT, num_format="#,##0")
    p_col = 3 + len(res_list)
    _write_styled_cell(ws, row_num, p_col, r_item["prereq"])
    _write_styled_cell(ws, row_num, p_col + 1, r_item["time"], align=ALIGN_CENTER)
    _write_styled_cell(ws, row_num, p_col + 2, r_item["power"], align=ALIGN_RIGHT, num_format="#,##0")


def _write_building_totals(ws, tot_r: int, data_s_row: int, res_count: int) -> None:
    """Write the Total formula row for a building block."""
    t_cell = ws.cell(tot_r, 2, value="Total")
    t_cell.font = STYLE_TOTAL_FONT
    t_cell.fill = STYLE_TOTAL_FILL
    t_cell.alignment = ALIGN_CENTER
    t_cell.border = TOTAL_BORDER

    for res_i in range(res_count):
        res_col = 3 + res_i
        c_let = get_column_letter(res_col)
        tot_val = ws.cell(tot_r, res_col, value=f"=SUM({c_let}{data_s_row}:{c_let}{tot_r - 1})")
        tot_val.font = STYLE_TOTAL_FONT
        tot_val.fill = STYLE_TOTAL_FILL
        tot_val.alignment = ALIGN_RIGHT
        tot_val.number_format = "#,##0"
        tot_val.border = TOTAL_BORDER

    for c in range(3 + res_count, 6 + res_count):
        ws.cell(tot_r, c).fill = STYLE_TOTAL_FILL
        ws.cell(tot_r, c).border = TOTAL_BORDER


def _write_building_block(ws, bld: dict, current_row: int) -> int:
    """Write one building section and return the next available row index."""
    res_list = _order_resources(bld["resources"], _BUILDING_RES_ORDER)
    num_cols = 1 + len(res_list) + 3

    ws.merge_cells(start_row=current_row, start_column=2, end_row=current_row, end_column=2 + num_cols - 1)
    b_hdr = ws.cell(current_row, 2, value=f"🏛️ {bld['name'].upper()}")
    b_hdr.font = STYLE_SECTION_FONT
    b_hdr.fill = STYLE_SECTION_FILL
    b_hdr.alignment = ALIGN_LEFT
    for c in range(2, 2 + num_cols):
        ws.cell(current_row, c).fill = STYLE_SECTION_FILL

    current_row += 1
    headers = ["Level"] + res_list + ["Prerequisites", "Build Time", "Building Power"]
    _style_header_row(ws, current_row, headers)

    current_row += 1
    data_s_row = current_row
    for r_item in bld["rows"]:
        _write_building_row(ws, current_row, r_item, res_list)
        current_row += 1

    _write_building_totals(ws, current_row, data_s_row, len(res_list))
    return current_row + 3


def _build_buildings_sheet(wb, buildings_data: list[dict]):
    """Builds the 'Buildings' worksheet."""
    bld_ws = wb.create_sheet(title="Buildings")
    bld_ws.views.sheetView[0].showGridLines = True
    _style_banner(bld_ws, 10, "🏰 WHITEOUT SURVIVAL — BUILDINGS & CONSTRUCTION COSTS")

    bld_current_row = 3
    for bld in buildings_data:
        bld_current_row = _write_building_block(bld_ws, bld, bld_current_row)

    _autofit_sheet(bld_ws, min_width=12, col_a_width=4, skip_formulas=True)


def _write_styled_cell(ws, row: int, col: int, value, align=None, num_format=None, font=STYLE_REGULAR_FONT):
    """Writes a bordered data cell with optional alignment and number format."""
    cell = ws.cell(row, col, value=value)
    cell.font = font
    cell.border = TABLE_BORDER
    if align is not None:
        cell.alignment = align
    if num_format is not None:
        cell.number_format = num_format
    return cell


def _build_chief_gear_sheet(wb, gears_data: dict):
    """Builds the 'Chief Gear & Charms' worksheet."""
    cg_ws = wb.create_sheet(title="Chief Gear & Charms")
    cg_ws.views.sheetView[0].showGridLines = True
    _style_banner(cg_ws, 9, "⚔️ CHIEF GEAR & CHARMS UPGRADES")

    cg_ws.cell(3, 2, value="1. CHIEF GEAR TIER UPGRADES").font = STYLE_SECTION_FONT
    cg_ws.cell(3, 2).fill = STYLE_SECTION_FILL
    cg_ws.merge_cells("B3:I3")
    for c in range(2, 10):
        cg_ws.cell(3, c).fill = STYLE_SECTION_FILL

    cg_headers = [
        "Tier", "Stars", "Stage", "Hardened Alloy", "Polishing Cloth",
        "Design Plans", "Troop Capacity", "Stat Total", "Power Total",
    ]
    _style_header_row(cg_ws, 4, cg_headers)

    cg_row = 5
    for item in gears_data['chief_gear']:
        _write_styled_cell(cg_ws, cg_row, 2, item['tier'])
        _write_styled_cell(cg_ws, cg_row, 3, item['stars'], align=ALIGN_CENTER)
        _write_styled_cell(cg_ws, cg_row, 4, item['stage'])
        _write_styled_cell(cg_ws, cg_row, 5, item['alloy'], align=ALIGN_RIGHT, num_format="#,##0")
        _write_styled_cell(cg_ws, cg_row, 6, item['cloth'], align=ALIGN_RIGHT, num_format="#,##0")
        _write_styled_cell(cg_ws, cg_row, 7, item['plans'], align=ALIGN_RIGHT, num_format="#,##0")
        _write_styled_cell(cg_ws, cg_row, 8, item['capacity'], align=ALIGN_CENTER)
        _write_styled_cell(cg_ws, cg_row, 9, item['stat'], align=ALIGN_CENTER)
        _write_styled_cell(cg_ws, cg_row, 10, item['power'], align=ALIGN_RIGHT, num_format="#,##0")
        cg_row += 1

    charm_s_row = cg_row + 2
    cg_ws.merge_cells(start_row=charm_s_row, start_column=2, end_row=charm_s_row, end_column=7)
    cg_ws.cell(charm_s_row, 2, value="2. CHIEF CHARMS UPGRADES").font = STYLE_SECTION_FONT
    for c in range(2, 8):
        cg_ws.cell(charm_s_row, c).fill = STYLE_SECTION_FILL

    charm_headers = ["Charm Level", "Stage", "Charm Guides", "Charm Designs", "Stat Total", "Power Total"]
    _style_header_row(cg_ws, charm_s_row + 1, charm_headers)

    ch_r = charm_s_row + 2
    for item in gears_data['chief_charms']:
        _write_styled_cell(cg_ws, ch_r, 2, item['level'], align=ALIGN_CENTER)
        _write_styled_cell(cg_ws, ch_r, 3, item['stage'])
        _write_styled_cell(cg_ws, ch_r, 4, item['guides'], align=ALIGN_RIGHT, num_format="#,##0")
        _write_styled_cell(cg_ws, ch_r, 5, item['designs'], align=ALIGN_RIGHT, num_format="#,##0")
        _write_styled_cell(cg_ws, ch_r, 6, item['stat'], align=ALIGN_CENTER)
        _write_styled_cell(cg_ws, ch_r, 7, item['power'], align=ALIGN_RIGHT, num_format="#,##0")
        ch_r += 1

    _autofit_sheet(cg_ws, min_width=14, col_a_width=4)


def _build_hero_gear_sheet(wb, gears_data: dict):
    """Builds the 'Hero Gear' worksheet."""
    hg_ws = wb.create_sheet(title="Hero Gear")
    hg_ws.views.sheetView[0].showGridLines = True
    _style_banner(hg_ws, 5, "🛡️ HERO GEAR MASTERY & UPGRADES")

    hg_ws.merge_cells("B3:E3")
    hg_ws.cell(3, 2, value="1. HERO GEAR MASTERY (ESSENCE STONES)").font = STYLE_SECTION_FONT
    for c in range(2, 6):
        hg_ws.cell(3, c).fill = STYLE_SECTION_FILL

    _style_header_row(hg_ws, 4, ["Mastery Level", "Stage", "Essence Stones", "Stats Boost"])
    for hg_r, item in enumerate(gears_data['hero_mastery'], 5):
        _write_styled_cell(hg_ws, hg_r, 2, item['level'], align=ALIGN_CENTER)
        _write_styled_cell(hg_ws, hg_r, 3, item['stage'])
        _write_styled_cell(hg_ws, hg_r, 4, item['essence_stones'], align=ALIGN_RIGHT, num_format="#,##0")
        _write_styled_cell(hg_ws, hg_r, 5, item['stats'], align=ALIGN_CENTER)

    _autofit_sheet(hg_ws, min_width=14, col_a_width=4)


def _build_heroes_sheet(wb, heroes_data: list[dict]):
    """Builds the 'Heroes' roster worksheet."""
    h_ws = wb.create_sheet(title="Heroes")
    h_ws.views.sheetView[0].showGridLines = True
    _style_banner(h_ws, 6, "👑 HEROES ROSTER & CLASSIFICATION")
    _style_header_row(h_ws, 3, ["Hero Name", "Rarity", "Troop Type", "Generation", "Wiki URL"])

    for hr_row, hero in enumerate(sorted(heroes_data, key=lambda x: (x['generation'], x['rarity'], x['name'])), 4):
        _write_styled_cell(h_ws, hr_row, 2, hero['name'], font=STYLE_REGULAR_BOLD_FONT)
        _write_styled_cell(h_ws, hr_row, 3, hero['rarity'], align=ALIGN_CENTER)
        _write_styled_cell(h_ws, hr_row, 4, hero['troop_type'], align=ALIGN_CENTER)
        _write_styled_cell(h_ws, hr_row, 5, hero['generation'], align=ALIGN_CENTER)
        l_c = _write_styled_cell(h_ws, hr_row, 6, "Wiki Link →", align=ALIGN_CENTER, font=STYLE_NAV_BTN_FONT)
        l_c.hyperlink = hero['url']

    _autofit_sheet(h_ws, min_width=16, col_a_width=4)


def _build_pets_sheet(wb, pets_data: list[dict]):
    """Builds the 'Pets' worksheet."""
    p_ws = wb.create_sheet(title="Pets")
    p_ws.views.sheetView[0].showGridLines = True
    _style_banner(p_ws, 7, "🐾 PETS & BEAST TAMING UPGRADES")

    p_row = 3
    pet_hdrs = ["Level", "Pet Food Required", "Advancement Stones", "Troop Buffs", "Troops Power"]
    for pet in pets_data:
        p_ws.merge_cells(start_row=p_row, start_column=2, end_row=p_row, end_column=6)
        p_ws.cell(p_row, 2, value=f"🦁 {pet['name'].upper()}").font = STYLE_SECTION_FONT
        for c in range(2, 7):
            p_ws.cell(p_row, c).fill = STYLE_SECTION_FILL

        p_row += 1
        _style_header_row(p_ws, p_row, pet_hdrs)
        p_row += 1
        p_data_start = p_row

        for r_item in pet['rows']:
            _write_styled_cell(p_ws, p_row, 2, r_item['level'], align=ALIGN_CENTER)
            _write_styled_cell(p_ws, p_row, 3, r_item['pet_food'], align=ALIGN_RIGHT, num_format="#,##0")
            _write_styled_cell(p_ws, p_row, 4, r_item['advancement'], align=ALIGN_RIGHT, num_format="#,##0")
            _write_styled_cell(p_ws, p_row, 5, r_item['buff'], align=ALIGN_CENTER)
            _write_styled_cell(p_ws, p_row, 6, r_item['power'], align=ALIGN_RIGHT, num_format="#,##0")
            p_row += 1

        lbl = p_ws.cell(p_row, 2, value="Total")
        lbl.font = STYLE_TOTAL_FONT
        lbl.fill = STYLE_TOTAL_FILL
        lbl.border = TOTAL_BORDER
        lbl.alignment = ALIGN_CENTER

        for col_idx, col_let in ((3, 'C'), (4, 'D')):
            tot = p_ws.cell(p_row, col_idx, value=f"=SUM({col_let}{p_data_start}:{col_let}{p_row-1})")
            tot.font = STYLE_TOTAL_FONT
            tot.fill = STYLE_TOTAL_FILL
            tot.border = TOTAL_BORDER
            tot.number_format = "#,##0"
            tot.alignment = ALIGN_RIGHT

        for col_idx in (5, 6):
            p_ws.cell(p_row, col_idx).fill = STYLE_TOTAL_FILL
            p_ws.cell(p_row, col_idx).border = TOTAL_BORDER
        p_row += 3

    _autofit_sheet(p_ws, min_width=14, col_a_width=4, skip_formulas=True)


def _build_items_sheet(wb, items_data: list[dict]):
    """Builds the 'Items Database' worksheet."""
    i_ws = wb.create_sheet(title="Items Database")
    i_ws.views.sheetView[0].showGridLines = True
    _style_banner(i_ws, 5, "📦 WHITEOUT SURVIVAL — ITEMS & RESOURCES DATABASE")
    _style_header_row(i_ws, 3, ["Item Name", "Category", "Icon Asset", "Notes / Function"])

    for i_row, itm in enumerate(sorted(items_data, key=lambda x: (x['category'], x['name'])), 4):
        _write_styled_cell(i_ws, i_row, 2, itm['name'], font=STYLE_REGULAR_BOLD_FONT)
        _write_styled_cell(i_ws, i_row, 3, itm['category'], align=ALIGN_CENTER)
        _write_styled_cell(i_ws, i_row, 4, itm['icon'])
        _write_styled_cell(i_ws, i_row, 5, "Official Game Item")

    _autofit_sheet(i_ws, min_width=16, col_a_width=4)


def _build_events_sheet(wb, events_data: list[dict]):
    """Builds the 'Events Guide' worksheet."""
    ev_ws = wb.create_sheet(title="Events Guide")
    ev_ws.views.sheetView[0].showGridLines = True
    _style_banner(ev_ws, 5, "🎉 WHITEOUT SURVIVAL — EVENTS & MILESTONES GUIDE")
    _style_header_row(ev_ws, 3, ["Event Name", "Event Category", "Wiki URL", "Details"])

    for ev_row, ev in enumerate(sorted(events_data, key=lambda x: (x['category'], x['name'])), 4):
        _write_styled_cell(ev_ws, ev_row, 2, ev['name'], font=STYLE_REGULAR_BOLD_FONT)
        _write_styled_cell(ev_ws, ev_row, 3, ev['category'], align=ALIGN_CENTER)
        l_c = _write_styled_cell(ev_ws, ev_row, 4, "View Event Guide →", align=ALIGN_CENTER, font=STYLE_NAV_BTN_FONT)
        l_c.hyperlink = ev['url']
        _write_styled_cell(ev_ws, ev_row, 5, "Major In-game Event")

    _autofit_sheet(ev_ws, min_width=16, col_a_width=4)


def _write_home_nav_bar(home_ws) -> None:
    """Write the Quick Jump navigation button bar on row 5 of the Home sheet."""
    home_ws.row_dimensions[5].height = 24
    nav_label_font = openpyxl.styles.Font(name=FONT_FAMILY, size=10, bold=True, color="102A43")
    home_ws.cell(5, 2, value="📍 Quick Jump:").font = nav_label_font

    all_sheet_tabs = [
        ("Buildings", "🏰 Buildings"),
        ("Chief Gear & Charms", "⚔️ Chief Gear"),
        ("Hero Gear", "🛡️ Hero Gear"),
        ("Heroes", "👑 Heroes"),
        ("Pets", "🐾 Pets"),
        ("Items Database", "📦 Items"),
        ("Events Guide", "🎉 Events"),
        ("Battle", "⚔️ Battle Tech"),
        ("Growth", "📈 Growth Tech"),
        ("Economy", "🌾 Economy Tech"),
        ("T11 Infantry", "🔥 T11 Inf"),
        ("T12 Infantry", "☀️ T12 Inf"),
    ]
    for idx_btn, (target_tab, btn_title) in enumerate(all_sheet_tabs):
        c_pos = 3 + idx_btn
        if c_pos > 14:
            continue
        btn = home_ws.cell(5, c_pos, value=btn_title)
        btn.font = STYLE_NAV_BTN_FONT
        btn.fill = STYLE_NAV_BTN_FILL
        btn.alignment = ALIGN_CENTER
        btn.border = TABLE_BORDER
        btn.hyperlink = f"#'{target_tab}'!A1"


def _write_home_kpi_cards(home_ws, data: dict, sheet_tier_data: dict) -> None:
    """Write the 6 executive KPI summary tiles on rows 7–8 of the Home sheet."""
    total_cards = sum(sum(len(t["cards"]) for t in tiers) for tiers in sheet_tier_data.values())
    kpis = [
        ("TECH TREES", f"{len(TECH_SHEET_NAMES)} Trees"),
        ("RESEARCH CARDS", f"{total_cards} Cards"),
        ("BUILDINGS", f"{len(data['buildings'])} Buildings"),
        ("HEROES ROSTER", f"{len(data['heroes'])} Heroes"),
        ("PETS & BEASTS", f"{len(data['pets'])} Beasts"),
        ("TOTAL ITEMS", f"{len(data['items'])} Items"),
    ]
    kpi_fill = openpyxl.styles.PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
    title_font = openpyxl.styles.Font(name=FONT_FAMILY, size=9, bold=True, color="486581")
    val_font = openpyxl.styles.Font(name=FONT_FAMILY, size=13, bold=True, color="102A43")

    for (k_title, k_val), c_start in zip(kpis, (2, 4, 6, 8, 10, 12), strict=False):
        c_end = c_start + 1
        home_ws.merge_cells(start_row=7, start_column=c_start, end_row=7, end_column=c_end)
        home_ws.merge_cells(start_row=8, start_column=c_start, end_row=8, end_column=c_end)
        t_cell = home_ws.cell(7, c_start, value=k_title)
        t_cell.font = title_font
        t_cell.alignment = ALIGN_CENTER
        v_cell = home_ws.cell(8, c_start, value=k_val)
        v_cell.font = val_font
        v_cell.alignment = ALIGN_CENTER
        for r_k in range(7, 9):
            for c_k in range(c_start, c_end + 1):
                home_ws.cell(r_k, c_k).fill = kpi_fill
                home_ws.cell(r_k, c_k).border = TABLE_BORDER


def _write_home_kpis(home_ws, data: dict, sheet_tier_data: dict) -> None:
    """Write navigation jump bar and KPI summary cards onto the Home sheet."""
    _write_home_nav_bar(home_ws)
    _write_home_kpi_cards(home_ws, data, sheet_tier_data)


def _write_home_section_banner(home_ws, row: int, text: str):
    """Writes a left-aligned merged section banner across columns 2..12."""
    home_ws.row_dimensions[row].height = 24
    home_ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=12)
    cell = home_ws.cell(row, 2, value=text)
    cell.font = STYLE_SECTION_FONT
    cell.fill = STYLE_SECTION_FILL
    cell.alignment = openpyxl.styles.Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(2, 13):
        home_ws.cell(row, c).fill = STYLE_SECTION_FILL


def _write_home_tech_summary(home_ws, sheet_tier_data: dict) -> int:
    """Writes Section 1 research summary table and grand total row, returning grand_row."""
    _write_home_section_banner(home_ws, 11, "1. RESEARCH & TECHNOLOGY RESOURCE REQUIREMENTS")
    master_headers = [
        "Technology Tree", "Tiers", "Cards", "Meat", "Wood", "Coal",
        "Iron", "Steel", "Refined Fire Crystal", "Refined Fire Shards", "Sheet Link",
    ]
    _style_header_row(home_ws, 12, master_headers)

    tech_row_start = 13
    for idx, sname in enumerate(TECH_SHEET_NAMES):
        r_num = tech_row_start + idx
        tiers = sheet_tier_data.get(sname, [])
        _write_styled_cell(home_ws, r_num, 2, sname, font=STYLE_REGULAR_BOLD_FONT)
        _write_styled_cell(home_ws, r_num, 3, len(tiers), align=ALIGN_CENTER)
        _write_styled_cell(home_ws, r_num, 4, sum(len(t['cards']) for t in tiers), align=ALIGN_CENTER)

        for res_i, res_name in enumerate(STANDARD_RESOURCES_ORDER):
            all_refs = [c['res_cells'][res_name] for t in tiers for c in t['cards'] if res_name in c['res_cells']]
            formula = f"=SUM({','.join(all_refs)})" if all_refs else 0
            _write_styled_cell(home_ws, r_num, 5 + res_i, formula, align=ALIGN_RIGHT, num_format="#,##0")

        lnk = _write_styled_cell(home_ws, r_num, 12, f"Go to {sname} →", align=ALIGN_CENTER, font=STYLE_NAV_BTN_FONT)
        lnk.hyperlink = f"#'{sname}'!A1"

    grand_row = tech_row_start + len(TECH_SHEET_NAMES)
    total_lbl = home_ws.cell(grand_row, 2, value="TOTAL (ALL RESEARCH)")
    total_lbl.font = STYLE_GRAND_TOTAL_FONT
    total_lbl.fill = STYLE_GRAND_TOTAL_FILL
    total_lbl.border = TOTAL_BORDER

    for col_idx, col_let in ((3, 'C'), (4, 'D')):
        tc = home_ws.cell(grand_row, col_idx, value=f"=SUM({col_let}13:{col_let}{grand_row-1})")
        tc.font = STYLE_GRAND_TOTAL_FONT
        tc.fill = STYLE_GRAND_TOTAL_FILL
        tc.border = TOTAL_BORDER
        tc.alignment = ALIGN_CENTER

    for res_i in range(len(STANDARD_RESOURCES_ORDER)):
        res_col = 5 + res_i
        col_let = get_column_letter(res_col)
        t_r = home_ws.cell(grand_row, res_col, value=f"=SUM({col_let}13:{col_let}{grand_row-1})")
        t_r.font = STYLE_GRAND_TOTAL_FONT
        t_r.fill = STYLE_GRAND_TOTAL_FILL
        t_r.alignment = ALIGN_RIGHT
        t_r.number_format = "#,##0"
        t_r.border = TOTAL_BORDER
    home_ws.cell(grand_row, 12).fill = STYLE_GRAND_TOTAL_FILL
    home_ws.cell(grand_row, 12).border = TOTAL_BORDER
    return grand_row


def _write_home_progression_summary(home_ws, start_row: int) -> int:
    """Writes Section 2 non-research progression materials summary table."""
    _write_home_section_banner(home_ws, start_row, "2. CHIEF GEAR, HERO GEAR, CHARMS & PETS PROGRESSION MATERIALS")
    g_hdr_row = start_row + 1
    gear_summary_headers = [
        "Progression System", "Slot / Scope", "Primary Material", "Secondary Material",
        "Special Material", "Total Upgrades", "Direct Link",
    ]
    _style_header_row(home_ws, g_hdr_row, gear_summary_headers)

    prog_rows = [
        (
            "Chief Gear Upgrades", "6 Slots (Tier 1 → Solar)", "Hardened Alloy",
            "Polishing Cloth", "Design Plans", "225+ Levels", "Chief Gear & Charms",
        ),
        (
            "Chief Charms Upgrades", "6 Charms (Lv 1 → 11+)", "Chief Charm Guides",
            "Chief Charm Designs", "Charm Secrets", "60+ Levels", "Chief Gear & Charms",
        ),
        (
            "Hero Gear Mastery", "Infantry / Lancer / Marksman", "Essence Stones",
            "Gear EXP", "Mastery Shards", "100+ Levels", "Hero Gear",
        ),
        (
            "Pets & Beast Taming", "14 Tamed Beasts", "Pet Food",
            "Advancement Stones", "Beast Seals", "100 Levels Each", "Pets",
        ),
        (
            "Buildings Construction", "25 City Buildings", "Meat / Wood / Coal / Iron",
            "Steel", "Fire Crystals", "Lv 1 → FC 10", "Buildings",
        ),
    ]
    curr_g_row = g_hdr_row + 1
    for p_name, p_scope, p_m1, p_m2, p_m3, p_up, p_link in prog_rows:
        _write_styled_cell(home_ws, curr_g_row, 2, p_name, font=STYLE_REGULAR_BOLD_FONT)
        _write_styled_cell(home_ws, curr_g_row, 3, p_scope)
        _write_styled_cell(home_ws, curr_g_row, 4, p_m1)
        _write_styled_cell(home_ws, curr_g_row, 5, p_m2)
        _write_styled_cell(home_ws, curr_g_row, 6, p_m3)
        _write_styled_cell(home_ws, curr_g_row, 7, p_up, align=ALIGN_CENTER)
        l_c = _write_styled_cell(
            home_ws, curr_g_row, 8, f"Open {p_link} →", align=ALIGN_CENTER, font=STYLE_NAV_BTN_FONT
        )
        l_c.hyperlink = f"#'{p_link}'!A1"
        curr_g_row += 1
    return curr_g_row


def _write_tier_planner_row(home_ws, row_num: int, sname: str, tier: dict, stripe_fill, striped: bool) -> None:
    """Write a single row in the Section 3 tier-by-tier planner table."""
    t_title = tier["tier_title"]
    t_cards = tier["cards"]
    _write_styled_cell(home_ws, row_num, 2, sname)
    _write_styled_cell(home_ws, row_num, 3, t_title, align=ALIGN_CENTER, font=STYLE_REGULAR_BOLD_FONT)
    _write_styled_cell(home_ws, row_num, 4, len(t_cards), align=ALIGN_CENTER)

    for res_i, res_name in enumerate(STANDARD_RESOURCES_ORDER):
        c_refs = [c["res_cells"][res_name] for c in t_cards if res_name in c["res_cells"]]
        val = f"=SUM({','.join(c_refs)})" if c_refs else 0
        _write_styled_cell(home_ws, row_num, 5 + res_i, val, align=ALIGN_RIGHT, num_format="#,##0")

    j_cell = _write_styled_cell(
        home_ws, row_num, 12, f"{sname} ({t_title}) →", align=ALIGN_CENTER, font=STYLE_NAV_BTN_FONT
    )
    j_cell.hyperlink = f"#'{sname}'!A1"
    if not striped:
        return
    for c_k in range(2, 13):
        if home_ws.cell(row_num, c_k).fill.fill_type is None:
            home_ws.cell(row_num, c_k).fill = stripe_fill


def _write_home_tier_planner(home_ws, start_row: int, sheet_tier_data: dict) -> None:
    """Write Section 3 tier-by-tier progression planner table."""
    _write_home_section_banner(home_ws, start_row, "3. TIER-BY-TIER PROGRESSION & TARGET PLANNER (ALL 59 TIERS)")
    tier_hdr_row = start_row + 1
    tier_headers = [
        "Technology", "Tier", "Cards Count", "Meat", "Wood", "Coal",
        "Iron", "Steel", "Refined Fire Crystal", "Refined Fire Shards", "Jump to Tier",
    ]
    _style_header_row(home_ws, tier_hdr_row, tier_headers)

    stripe_fill = openpyxl.styles.PatternFill(start_color="F7FAFC", end_color="F7FAFC", fill_type="solid")
    c_t_row = tier_hdr_row + 1
    for sname in TECH_SHEET_NAMES:
        for t_idx, tier in enumerate(sheet_tier_data.get(sname, []), 1):
            _write_tier_planner_row(home_ws, c_t_row, sname, tier, stripe_fill, t_idx % 2 == 0)
            c_t_row += 1


def _build_home_sheet(wb, data: dict, sheet_tier_data: dict):
    """Builds the executive 'Home' dashboard worksheet at index 0."""
    home_ws = wb.create_sheet(title="Home", index=0)
    home_ws.views.sheetView[0].showGridLines = True

    home_ws.row_dimensions[2].height = 36
    _style_banner(home_ws, 14, "❄️ WHITEOUT SURVIVAL — MASTER RESOURCE MANAGEMENT DASHBOARD", row=2)

    home_ws.merge_cells("B3:N3")
    sub_c = home_ws["B3"]
    sub_c.value = (
        "Comprehensive Resource Planner & Cross-System Overview "
        "(Research, Buildings, Chief Gear, Hero Gear, Heroes, Pets, Items, Events)"
    )
    sub_c.font = openpyxl.styles.Font(name=FONT_FAMILY, size=10, italic=True, color="627D98")
    sub_c.alignment = ALIGN_CENTER

    _write_home_kpis(home_ws, data, sheet_tier_data)
    grand_row = _write_home_tech_summary(home_ws, sheet_tier_data)
    curr_g_row = _write_home_progression_summary(home_ws, grand_row + 2)
    _write_home_tier_planner(home_ws, curr_g_row + 2, sheet_tier_data)

    widths = {
        'A': 4, 'B': 24, 'C': 14, 'D': 14, 'E': 18, 'F': 18,
        'G': 16, 'H': 16, 'I': 18, 'J': 22, 'K': 22, 'L': 24,
    }
    for col_let, width in widths.items():
        home_ws.column_dimensions[col_let].width = width


def build_excel_workbook(data: dict, output_path: str = "Whiteout Survival.xlsx") -> str:
    """
    Builds the complete 17-sheet Excel encyclopedia workbook.

    Args:
        data: Dictionary of scraped and normalized data from scraper.scrape_all().
        output_path: Target path for the output .xlsx file.

    Returns:
        output_path of the generated Excel workbook.
    """
    safe_print(f"\n📊 Building Excel Workbook: '{output_path}'...")
    wb = openpyxl.Workbook()
    default_sheet = wb.active

    sheet_tier_data = _build_tech_sheets(wb, data['research_structure'], data['parsed_cards'])
    _build_buildings_sheet(wb, data['buildings'])
    _build_chief_gear_sheet(wb, data['gears'])
    _build_hero_gear_sheet(wb, data['gears'])
    _build_heroes_sheet(wb, data['heroes'])
    _build_pets_sheet(wb, data['pets'])
    _build_items_sheet(wb, data['items'])
    _build_events_sheet(wb, data['events'])
    _build_home_sheet(wb, data, sheet_tier_data)

    if default_sheet in wb.worksheets and len(wb.worksheets) > 1:
        wb.remove(default_sheet)

    wb.save(output_path)
    safe_print(f"🎉 Complete Workbook saved to '{output_path}' ({len(wb.sheetnames)} sheets).")
    return output_path
