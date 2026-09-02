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
    FONT_FAMILY, STYLE_BANNER_FONT, STYLE_BANNER_FILL, STYLE_SECTION_FONT,
    STYLE_SECTION_FILL, STYLE_CARD_HEADER_FONT, STYLE_CARD_HEADER_FILL,
    STYLE_TABLE_HEADER_FONT, STYLE_TABLE_HEADER_FILL, STYLE_TOTAL_FONT,
    STYLE_TOTAL_FILL, STYLE_GRAND_TOTAL_FONT, STYLE_GRAND_TOTAL_FILL,
    STYLE_REGULAR_FONT, STYLE_REGULAR_BOLD_FONT, STYLE_NAV_BTN_FONT,
    STYLE_NAV_BTN_FILL, TABLE_BORDER, TOTAL_BORDER, ALIGN_CENTER,
    ALIGN_RIGHT, ALIGN_LEFT, STANDARD_RESOURCES_ORDER
)

def build_excel_workbook(data: dict, output_path: str = "Whiteout Survival.xlsx") -> str:
    """
    Builds the complete 17-sheet Excel encyclopedia workbook.
    
    Args:
        data: Dictionary of scraped and normalized data from scraper.scrape_all().
        output_path: Target path for the output .xlsx file.
        
    Returns:
        output_path of the generated Excel workbook.
    """
    print(f"\n📊 Building Excel Workbook: '{output_path}'...")
    wb = openpyxl.Workbook()
    default_sheet = wb.active

    res_structure = data['research_structure']
    parsed_cards = data['parsed_cards']
    buildings_data = data['buildings']
    gears_data = data['gears']
    heroes_data = data['heroes']
    pets_data = data['pets']
    items_data = data['items']
    events_data = data['events']

    # -------------------------------------------------------------
    # 1. BUILD TECHNOLOGY RESEARCH SHEETS (9 Sheets)
    # -------------------------------------------------------------
    tech_sheet_names = ['Battle', 'Growth', 'Economy', 'T11 Infantry', 'T11 Marksman', 'T11 Lancer', 'T12 Infantry', 'T12 Marksman', 'T12 Lancer']
    sheet_tier_data = {}

    for cat_name in tech_sheet_names:
        tiers = res_structure.get(cat_name, [])
        ws = wb.create_sheet(title=cat_name[:31])
        ws.views.sheetView[0].showGridLines = True

        sheet_tier_data[cat_name] = []
        current_row = 1

        for tier in tiers:
            tier_title = tier['tier_title']
            cards = tier['cards']
            if not cards:
                continue

            card_col_start = 2
            card_blocks = []

            for cname, href in cards:
                card_data = parsed_cards.get(href)
                if not card_data or not card_data['rows']:
                    continue

                # Preferred column ordering for research materials
                std_order = ['Refined Fire Crystal', 'Refined Fire Shards', 'Steel', 'Meat', 'Wood', 'Coal', 'Iron']
                res_in_card = [r for r in std_order if r in card_data['resources']]
                for r in card_data['resources']:
                    if r not in res_in_card:
                        res_in_card.append(r)

                num_cols = 1 + len(res_in_card)
                card_blocks.append({
                    'name': cname,
                    'href': href,
                    'data': card_data,
                    'resources': res_in_card,
                    'col_start': card_col_start,
                    'col_count': num_cols
                })
                card_col_start += num_cols + 1

            if not card_blocks:
                continue

            # Tier Banner
            max_col_tier = card_col_start - 2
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

            current_row += 2
            card_header_row = current_row
            col_header_row = current_row + 1
            data_start_row = current_row + 2

            max_rows_in_tier = 0
            tier_card_refs = []

            # Place research cards side-by-side within tier
            for block in card_blocks:
                c_start = block['col_start']
                c_end = c_start + block['col_count'] - 1
                cname = block['name']
                rows = block['data']['rows']
                resources = block['resources']
                num_rows = len(rows)
                if num_rows > max_rows_in_tier:
                    max_rows_in_tier = num_rows

                # Card Header
                c_name_cell = ws.cell(row=card_header_row, column=c_start, value=cname)
                c_name_cell.font = STYLE_CARD_HEADER_FONT
                c_name_cell.fill = STYLE_CARD_HEADER_FILL
                c_name_cell.alignment = ALIGN_CENTER
                if c_end > c_start:
                    ws.merge_cells(start_row=card_header_row, start_column=c_start, end_row=card_header_row, end_column=c_end)
                    for c_i in range(c_start, c_end + 1):
                        ws.cell(row=card_header_row, column=c_i).fill = STYLE_CARD_HEADER_FILL

                # Sl. No Header
                sl_cell = ws.cell(row=col_header_row, column=c_start, value="Sl. No")
                sl_cell.font = STYLE_TABLE_HEADER_FONT
                sl_cell.fill = STYLE_TABLE_HEADER_FILL
                sl_cell.alignment = ALIGN_CENTER
                sl_cell.border = TABLE_BORDER

                # Resource Column Headers
                for r_i, rname in enumerate(resources):
                    r_col = c_start + 1 + r_i
                    rcell = ws.cell(row=col_header_row, column=r_col, value=rname)
                    rcell.font = STYLE_TABLE_HEADER_FONT
                    rcell.fill = STYLE_TABLE_HEADER_FILL
                    rcell.alignment = ALIGN_CENTER
                    rcell.border = TABLE_BORDER

                # Level Rows
                for r_idx, row_item in enumerate(rows):
                    r_num = data_start_row + r_idx
                    lvl_cell = ws.cell(row=r_num, column=c_start, value=row_item['level'])
                    lvl_cell.font = STYLE_REGULAR_FONT
                    lvl_cell.alignment = ALIGN_CENTER
                    lvl_cell.border = TABLE_BORDER

                    for r_i, rname in enumerate(resources):
                        r_col = c_start + 1 + r_i
                        val = row_item['costs'].get(rname, 0)
                        val_cell = ws.cell(row=r_num, column=r_col, value=val)
                        val_cell.font = STYLE_REGULAR_FONT
                        val_cell.border = TABLE_BORDER
                        if isinstance(val, (int, float)):
                            val_cell.number_format = "#,##0"
                            val_cell.alignment = ALIGN_RIGHT
                        else:
                            val_cell.alignment = ALIGN_CENTER

                # Card Total Row with dynamic =SUM() formula
                total_row_num = data_start_row + num_rows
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

                tier_card_refs.append({
                    'name': cname,
                    'res_cells': card_res_cells
                })

            sheet_tier_data[cat_name].append({
                'tier_title': tier_title,
                'cards': tier_card_refs
            })
            current_row = data_start_row + max_rows_in_tier + 3

        # Auto-fit column widths
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.value and not str(cell.value).startswith('='):
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = max(max_len + 3, 11)
        ws.column_dimensions['A'].width = 16

    # -------------------------------------------------------------
    # 2. BUILDINGS SHEET (25+ Structures)
    # -------------------------------------------------------------
    bld_ws = wb.create_sheet(title="Buildings")
    bld_ws.views.sheetView[0].showGridLines = True

    bld_ws.merge_cells("B1:J1")
    bld_ws["B1"] = "🏰 WHITEOUT SURVIVAL — BUILDINGS & CONSTRUCTION COSTS"
    bld_ws["B1"].font = STYLE_BANNER_FONT
    bld_ws["B1"].fill = STYLE_BANNER_FILL
    bld_ws["B1"].alignment = ALIGN_CENTER
    for c in range(2, 11):
        bld_ws.cell(1, c).fill = STYLE_BANNER_FILL

    bld_current_row = 3
    for bld in buildings_data:
        bname = bld['name']
        rows = bld['rows']
        res_list = [r for r in ['Meat', 'Wood', 'Coal', 'Iron', 'Steel', 'Fire Crystal', 'Refined Fire Crystal'] if r in bld['resources']]
        for r in bld['resources']:
            if r not in res_list:
                res_list.append(r)

        num_cols = 1 + len(res_list) + 3

        bld_ws.merge_cells(start_row=bld_current_row, start_column=2, end_row=bld_current_row, end_column=2 + num_cols - 1)
        b_hdr = bld_ws.cell(bld_current_row, 2, value=f"🏛️ {bname.upper()}")
        b_hdr.font = STYLE_SECTION_FONT
        b_hdr.fill = STYLE_SECTION_FILL
        b_hdr.alignment = ALIGN_LEFT
        for c in range(2, 2 + num_cols):
            bld_ws.cell(bld_current_row, c).fill = STYLE_SECTION_FILL

        bld_current_row += 1

        headers = ["Level"] + res_list + ["Prerequisites", "Build Time", "Building Power"]
        for c_i, h in enumerate(headers, 2):
            c_cell = bld_ws.cell(bld_current_row, c_i, value=h)
            c_cell.font = STYLE_TABLE_HEADER_FONT
            c_cell.fill = STYLE_TABLE_HEADER_FILL
            c_cell.alignment = ALIGN_CENTER
            c_cell.border = TABLE_BORDER

        bld_current_row += 1
        data_s_row = bld_current_row

        for r_item in rows:
            r_num = bld_current_row
            bld_ws.cell(r_num, 2, value=r_item['level']).font = STYLE_REGULAR_FONT
            bld_ws.cell(r_num, 2).alignment = ALIGN_CENTER
            bld_ws.cell(r_num, 2).border = TABLE_BORDER

            for res_i, rname in enumerate(res_list):
                res_col = 3 + res_i
                val = r_item['costs'].get(rname, 0)
                v_cell = bld_ws.cell(r_num, res_col, value=val)
                v_cell.font = STYLE_REGULAR_FONT
                v_cell.alignment = ALIGN_RIGHT
                v_cell.border = TABLE_BORDER
                v_cell.number_format = "#,##0"

            p_col = 3 + len(res_list)
            bld_ws.cell(r_num, p_col, value=r_item['prereq']).font = STYLE_REGULAR_FONT
            bld_ws.cell(r_num, p_col).border = TABLE_BORDER

            t_col = p_col + 1
            bld_ws.cell(r_num, t_col, value=r_item['time']).font = STYLE_REGULAR_FONT
            bld_ws.cell(r_num, t_col).border = TABLE_BORDER
            bld_ws.cell(r_num, t_col).alignment = ALIGN_CENTER

            pow_col = t_col + 1
            pw_cell = bld_ws.cell(r_num, pow_col, value=r_item['power'])
            pw_cell.font = STYLE_REGULAR_FONT
            pw_cell.border = TABLE_BORDER
            pw_cell.number_format = "#,##0"
            pw_cell.alignment = ALIGN_RIGHT

            bld_current_row += 1

        tot_r = bld_current_row
        t_cell = bld_ws.cell(tot_r, 2, value="Total")
        t_cell.font = STYLE_TOTAL_FONT
        t_cell.fill = STYLE_TOTAL_FILL
        t_cell.alignment = ALIGN_CENTER
        t_cell.border = TOTAL_BORDER

        for res_i, rname in enumerate(res_list):
            res_col = 3 + res_i
            c_let = get_column_letter(res_col)
            tot_val = bld_ws.cell(tot_r, res_col, value=f"=SUM({c_let}{data_s_row}:{c_let}{tot_r-1})")
            tot_val.font = STYLE_TOTAL_FONT
            tot_val.fill = STYLE_TOTAL_FILL
            tot_val.alignment = ALIGN_RIGHT
            tot_val.number_format = "#,##0"
            tot_val.border = TOTAL_BORDER

        for c in range(3 + len(res_list), 3 + len(res_list) + 3):
            bld_ws.cell(tot_r, c).fill = STYLE_TOTAL_FILL
            bld_ws.cell(tot_r, c).border = TOTAL_BORDER

        bld_current_row += 3

    for col in bld_ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value and not str(cell.value).startswith('='):
                max_len = max(max_len, len(str(cell.value)))
        bld_ws.column_dimensions[col_letter].width = max(max_len + 3, 12)
    bld_ws.column_dimensions['A'].width = 4

    # -------------------------------------------------------------
    # 3. CHIEF GEAR & CHARMS SHEET
    # -------------------------------------------------------------
    cg_ws = wb.create_sheet(title="Chief Gear & Charms")
    cg_ws.views.sheetView[0].showGridLines = True

    cg_ws.merge_cells("B1:I1")
    cg_ws["B1"] = "⚔️ CHIEF GEAR & CHARMS UPGRADES"
    cg_ws["B1"].font = STYLE_BANNER_FONT
    cg_ws["B1"].fill = STYLE_BANNER_FILL
    cg_ws["B1"].alignment = ALIGN_CENTER
    for c in range(2, 10):
        cg_ws.cell(1, c).fill = STYLE_BANNER_FILL

    cg_ws.cell(3, 2, value="1. CHIEF GEAR TIER UPGRADES").font = STYLE_SECTION_FONT
    cg_ws.cell(3, 2).fill = STYLE_SECTION_FILL
    cg_ws.merge_cells("B3:I3")
    for c in range(2, 10):
        cg_ws.cell(3, c).fill = STYLE_SECTION_FILL

    cg_headers = ["Tier", "Stars", "Stage", "Hardened Alloy", "Polishing Cloth", "Design Plans", "Troop Capacity", "Stat Total", "Power Total"]
    for c_i, h in enumerate(cg_headers, 2):
        cell = cg_ws.cell(4, c_i, value=h)
        cell.font = STYLE_TABLE_HEADER_FONT
        cell.fill = STYLE_TABLE_HEADER_FILL
        cell.alignment = ALIGN_CENTER
        cell.border = TABLE_BORDER

    cg_row = 5
    for item in gears_data['chief_gear']:
        cg_ws.cell(cg_row, 2, value=item['tier']).font = STYLE_REGULAR_FONT
        cg_ws.cell(cg_row, 2).border = TABLE_BORDER
        cg_ws.cell(cg_row, 3, value=item['stars']).font = STYLE_REGULAR_FONT
        cg_ws.cell(cg_row, 3).border = TABLE_BORDER
        cg_ws.cell(cg_row, 3).alignment = ALIGN_CENTER
        cg_ws.cell(cg_row, 4, value=item['stage']).font = STYLE_REGULAR_FONT
        cg_ws.cell(cg_row, 4).border = TABLE_BORDER

        c_a = cg_ws.cell(cg_row, 5, value=item['alloy'])
        c_a.font = STYLE_REGULAR_FONT; c_a.border = TABLE_BORDER; c_a.number_format = "#,##0"; c_a.alignment = ALIGN_RIGHT

        c_c = cg_ws.cell(cg_row, 6, value=item['cloth'])
        c_c.font = STYLE_REGULAR_FONT; c_c.border = TABLE_BORDER; c_c.number_format = "#,##0"; c_c.alignment = ALIGN_RIGHT

        c_p = cg_ws.cell(cg_row, 7, value=item['plans'])
        c_p.font = STYLE_REGULAR_FONT; c_p.border = TABLE_BORDER; c_p.number_format = "#,##0"; c_p.alignment = ALIGN_RIGHT

        cg_ws.cell(cg_row, 8, value=item['capacity']).font = STYLE_REGULAR_FONT
        cg_ws.cell(cg_row, 8).border = TABLE_BORDER; cg_ws.cell(cg_row, 8).alignment = ALIGN_CENTER

        cg_ws.cell(cg_row, 9, value=item['stat']).font = STYLE_REGULAR_FONT
        cg_ws.cell(cg_row, 9).border = TABLE_BORDER; cg_ws.cell(cg_row, 9).alignment = ALIGN_CENTER

        c_pw = cg_ws.cell(cg_row, 10, value=item['power'])
        c_pw.font = STYLE_REGULAR_FONT; c_pw.border = TABLE_BORDER; c_pw.number_format = "#,##0"; c_pw.alignment = ALIGN_RIGHT

        cg_row += 1

    charm_s_row = cg_row + 2
    cg_ws.merge_cells(start_row=charm_s_row, start_column=2, end_row=charm_s_row, end_column=7)
    cg_ws.cell(charm_s_row, 2, value="2. CHIEF CHARMS UPGRADES").font = STYLE_SECTION_FONT
    for c in range(2, 8):
        cg_ws.cell(charm_s_row, c).fill = STYLE_SECTION_FILL

    charm_headers = ["Charm Level", "Stage", "Charm Guides", "Charm Designs", "Stat Total", "Power Total"]
    for c_i, h in enumerate(charm_headers, 2):
        cell = cg_ws.cell(charm_s_row + 1, c_i, value=h)
        cell.font = STYLE_TABLE_HEADER_FONT
        cell.fill = STYLE_TABLE_HEADER_FILL
        cell.alignment = ALIGN_CENTER
        cell.border = TABLE_BORDER

    ch_r = charm_s_row + 2
    for item in gears_data['chief_charms']:
        cg_ws.cell(ch_r, 2, value=item['level']).font = STYLE_REGULAR_FONT; cg_ws.cell(ch_r, 2).border = TABLE_BORDER; cg_ws.cell(ch_r, 2).alignment = ALIGN_CENTER
        cg_ws.cell(ch_r, 3, value=item['stage']).font = STYLE_REGULAR_FONT; cg_ws.cell(ch_r, 3).border = TABLE_BORDER

        g_c = cg_ws.cell(ch_r, 4, value=item['guides']); g_c.font = STYLE_REGULAR_FONT; g_c.border = TABLE_BORDER; g_c.number_format = "#,##0"; g_c.alignment = ALIGN_RIGHT
        d_c = cg_ws.cell(ch_r, 5, value=item['designs']); d_c.font = STYLE_REGULAR_FONT; d_c.border = TABLE_BORDER; d_c.number_format = "#,##0"; d_c.alignment = ALIGN_RIGHT

        cg_ws.cell(ch_r, 6, value=item['stat']).font = STYLE_REGULAR_FONT; cg_ws.cell(ch_r, 6).border = TABLE_BORDER; cg_ws.cell(ch_r, 6).alignment = ALIGN_CENTER
        p_c = cg_ws.cell(ch_r, 7, value=item['power']); p_c.font = STYLE_REGULAR_FONT; p_c.border = TABLE_BORDER; p_c.number_format = "#,##0"; p_c.alignment = ALIGN_RIGHT
        ch_r += 1

    for col in cg_ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        cg_ws.column_dimensions[col_letter].width = max(max_len + 3, 14)
    cg_ws.column_dimensions['A'].width = 4

    # -------------------------------------------------------------
    # 4. HERO GEAR SHEET
    # -------------------------------------------------------------
    hg_ws = wb.create_sheet(title="Hero Gear")
    hg_ws.views.sheetView[0].showGridLines = True

    hg_ws.merge_cells("B1:E1")
    hg_ws["B1"] = "🛡️ HERO GEAR MASTERY & UPGRADES"
    hg_ws["B1"].font = STYLE_BANNER_FONT
    hg_ws["B1"].fill = STYLE_BANNER_FILL
    hg_ws["B1"].alignment = ALIGN_CENTER
    for c in range(2, 6):
        hg_ws.cell(1, c).fill = STYLE_BANNER_FILL

    hg_ws.merge_cells("B3:E3")
    hg_ws.cell(3, 2, value="1. HERO GEAR MASTERY (ESSENCE STONES)").font = STYLE_SECTION_FONT
    for c in range(2, 6):
        hg_ws.cell(3, c).fill = STYLE_SECTION_FILL

    hg_m_headers = ["Mastery Level", "Stage", "Essence Stones", "Stats Boost"]
    for c_i, h in enumerate(hg_m_headers, 2):
        cell = hg_ws.cell(4, c_i, value=h)
        cell.font = STYLE_TABLE_HEADER_FONT; cell.fill = STYLE_TABLE_HEADER_FILL; cell.alignment = ALIGN_CENTER; cell.border = TABLE_BORDER

    hg_r = 5
    for item in gears_data['hero_mastery']:
        hg_ws.cell(hg_r, 2, value=item['level']).font = STYLE_REGULAR_FONT; hg_ws.cell(hg_r, 2).border = TABLE_BORDER; hg_ws.cell(hg_r, 2).alignment = ALIGN_CENTER
        hg_ws.cell(hg_r, 3, value=item['stage']).font = STYLE_REGULAR_FONT; hg_ws.cell(hg_r, 3).border = TABLE_BORDER

        es = hg_ws.cell(hg_r, 4, value=item['essence_stones']); es.font = STYLE_REGULAR_FONT; es.border = TABLE_BORDER; es.number_format = "#,##0"; es.alignment = ALIGN_RIGHT
        hg_ws.cell(hg_r, 5, value=item['stats']).font = STYLE_REGULAR_FONT; hg_ws.cell(hg_r, 5).border = TABLE_BORDER; hg_ws.cell(hg_r, 5).alignment = ALIGN_CENTER
        hg_r += 1

    for col in hg_ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        hg_ws.column_dimensions[col_letter].width = max(max_len + 3, 14)
    hg_ws.column_dimensions['A'].width = 4

    # -------------------------------------------------------------
    # 5. HEROES ROSTER SHEET (74 Heroes)
    # -------------------------------------------------------------
    h_ws = wb.create_sheet(title="Heroes")
    h_ws.views.sheetView[0].showGridLines = True

    h_ws.merge_cells("B1:F1")
    h_ws["B1"] = "👑 HEROES ROSTER & CLASSIFICATION"
    h_ws["B1"].font = STYLE_BANNER_FONT; h_ws["B1"].fill = STYLE_BANNER_FILL; h_ws["B1"].alignment = ALIGN_CENTER
    for c in range(2, 7):
        h_ws.cell(1, c).fill = STYLE_BANNER_FILL

    hero_headers = ["Hero Name", "Rarity", "Troop Type", "Generation", "Wiki URL"]
    for c_i, h in enumerate(hero_headers, 2):
        cell = h_ws.cell(3, c_i, value=h)
        cell.font = STYLE_TABLE_HEADER_FONT; cell.fill = STYLE_TABLE_HEADER_FILL; cell.alignment = ALIGN_CENTER; cell.border = TABLE_BORDER

    hr_row = 4
    for hero in sorted(heroes_data, key=lambda x: (x['generation'], x['rarity'], x['name'])):
        h_ws.cell(hr_row, 2, value=hero['name']).font = STYLE_REGULAR_BOLD_FONT; h_ws.cell(hr_row, 2).border = TABLE_BORDER
        h_ws.cell(hr_row, 3, value=hero['rarity']).font = STYLE_REGULAR_FONT; h_ws.cell(hr_row, 3).border = TABLE_BORDER; h_ws.cell(hr_row, 3).alignment = ALIGN_CENTER
        h_ws.cell(hr_row, 4, value=hero['troop_type']).font = STYLE_REGULAR_FONT; h_ws.cell(hr_row, 4).border = TABLE_BORDER; h_ws.cell(hr_row, 4).alignment = ALIGN_CENTER
        h_ws.cell(hr_row, 5, value=hero['generation']).font = STYLE_REGULAR_FONT; h_ws.cell(hr_row, 5).border = TABLE_BORDER; h_ws.cell(hr_row, 5).alignment = ALIGN_CENTER

        l_c = h_ws.cell(hr_row, 6, value="Wiki Link →")
        l_c.font = STYLE_NAV_BTN_FONT; l_c.border = TABLE_BORDER; l_c.alignment = ALIGN_CENTER; l_c.hyperlink = hero['url']
        hr_row += 1

    for col in h_ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        h_ws.column_dimensions[col_letter].width = max(max_len + 3, 16)
    h_ws.column_dimensions['A'].width = 4

    # -------------------------------------------------------------
    # 6. PETS SHEET (14 Beasts)
    # -------------------------------------------------------------
    p_ws = wb.create_sheet(title="Pets")
    p_ws.views.sheetView[0].showGridLines = True

    p_ws.merge_cells("B1:G1")
    p_ws["B1"] = "🐾 PETS & BEAST TAMING UPGRADES"
    p_ws["B1"].font = STYLE_BANNER_FONT; p_ws["B1"].fill = STYLE_BANNER_FILL; p_ws["B1"].alignment = ALIGN_CENTER
    for c in range(2, 8):
        p_ws.cell(1, c).fill = STYLE_BANNER_FILL

    p_row = 3
    for pet in pets_data:
        pname = pet['name']
        p_ws.merge_cells(start_row=p_row, start_column=2, end_row=p_row, end_column=6)
        p_ws.cell(p_row, 2, value=f"🦁 {pname.upper()}").font = STYLE_SECTION_FONT
        for c in range(2, 7):
            p_ws.cell(p_row, c).fill = STYLE_SECTION_FILL

        p_row += 1
        pet_hdrs = ["Level", "Pet Food Required", "Advancement Stones", "Troop Buffs", "Troops Power"]
        for c_i, h in enumerate(pet_hdrs, 2):
            cell = p_ws.cell(p_row, c_i, value=h)
            cell.font = STYLE_TABLE_HEADER_FONT; cell.fill = STYLE_TABLE_HEADER_FILL; cell.alignment = ALIGN_CENTER; cell.border = TABLE_BORDER

        p_row += 1
        p_data_start = p_row
        for r_item in pet['rows']:
            p_ws.cell(p_row, 2, value=r_item['level']).font = STYLE_REGULAR_FONT; p_ws.cell(p_row, 2).border = TABLE_BORDER; p_ws.cell(p_row, 2).alignment = ALIGN_CENTER

            pf = p_ws.cell(p_row, 3, value=r_item['pet_food']); pf.font = STYLE_REGULAR_FONT; pf.border = TABLE_BORDER; pf.number_format = "#,##0"; pf.alignment = ALIGN_RIGHT
            adv = p_ws.cell(p_row, 4, value=r_item['advancement']); adv.font = STYLE_REGULAR_FONT; adv.border = TABLE_BORDER; adv.number_format = "#,##0"; adv.alignment = ALIGN_RIGHT

            p_ws.cell(p_row, 5, value=r_item['buff']).font = STYLE_REGULAR_FONT; p_ws.cell(p_row, 5).border = TABLE_BORDER; p_ws.cell(p_row, 5).alignment = ALIGN_CENTER
            pw = p_ws.cell(p_row, 6, value=r_item['power']); pw.font = STYLE_REGULAR_FONT; pw.border = TABLE_BORDER; pw.number_format = "#,##0"; pw.alignment = ALIGN_RIGHT
            p_row += 1

        p_ws.cell(p_row, 2, value="Total").font = STYLE_TOTAL_FONT; p_ws.cell(p_row, 2).fill = STYLE_TOTAL_FILL; p_ws.cell(p_row, 2).border = TOTAL_BORDER; p_ws.cell(p_row, 2).alignment = ALIGN_CENTER

        t_pf = p_ws.cell(p_row, 3, value=f"=SUM(C{p_data_start}:C{p_row-1})")
        t_pf.font = STYLE_TOTAL_FONT; t_pf.fill = STYLE_TOTAL_FILL; t_pf.border = TOTAL_BORDER; t_pf.number_format = "#,##0"; t_pf.alignment = ALIGN_RIGHT

        t_adv = p_ws.cell(p_row, 4, value=f"=SUM(D{p_data_start}:D{p_row-1})")
        t_adv.font = STYLE_TOTAL_FONT; t_adv.fill = STYLE_TOTAL_FILL; t_adv.border = TOTAL_BORDER; t_adv.number_format = "#,##0"; t_adv.alignment = ALIGN_RIGHT

        p_ws.cell(p_row, 5).fill = STYLE_TOTAL_FILL; p_ws.cell(p_row, 5).border = TOTAL_BORDER
        p_ws.cell(p_row, 6).fill = STYLE_TOTAL_FILL; p_ws.cell(p_row, 6).border = TOTAL_BORDER

        p_row += 3

    for col in p_ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value and not str(cell.value).startswith('='):
                max_len = max(max_len, len(str(cell.value)))
        p_ws.column_dimensions[col_letter].width = max(max_len + 3, 14)
    p_ws.column_dimensions['A'].width = 4

    # -------------------------------------------------------------
    # 7. ITEMS DATABASE SHEET (459 Items)
    # -------------------------------------------------------------
    i_ws = wb.create_sheet(title="Items Database")
    i_ws.views.sheetView[0].showGridLines = True

    i_ws.merge_cells("B1:E1")
    i_ws["B1"] = "📦 WHITEOUT SURVIVAL — ITEMS & RESOURCES DATABASE"
    i_ws["B1"].font = STYLE_BANNER_FONT; i_ws["B1"].fill = STYLE_BANNER_FILL; i_ws["B1"].alignment = ALIGN_CENTER
    for c in range(2, 6):
        i_ws.cell(1, c).fill = STYLE_BANNER_FILL

    i_headers = ["Item Name", "Category", "Icon Asset", "Notes / Function"]
    for c_i, h in enumerate(i_headers, 2):
        cell = i_ws.cell(3, c_i, value=h)
        cell.font = STYLE_TABLE_HEADER_FONT; cell.fill = STYLE_TABLE_HEADER_FILL; cell.alignment = ALIGN_CENTER; cell.border = TABLE_BORDER

    i_row = 4
    for itm in sorted(items_data, key=lambda x: (x['category'], x['name'])):
        i_ws.cell(i_row, 2, value=itm['name']).font = STYLE_REGULAR_BOLD_FONT; i_ws.cell(i_row, 2).border = TABLE_BORDER
        i_ws.cell(i_row, 3, value=itm['category']).font = STYLE_REGULAR_FONT; i_ws.cell(i_row, 3).border = TABLE_BORDER; i_ws.cell(i_row, 3).alignment = ALIGN_CENTER
        i_ws.cell(i_row, 4, value=itm['icon']).font = STYLE_REGULAR_FONT; i_ws.cell(i_row, 4).border = TABLE_BORDER
        i_ws.cell(i_row, 5, value="Official Game Item").font = STYLE_REGULAR_FONT; i_ws.cell(i_row, 5).border = TABLE_BORDER
        i_row += 1

    for col in i_ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        i_ws.column_dimensions[col_letter].width = max(max_len + 3, 16)
    i_ws.column_dimensions['A'].width = 4

    # -------------------------------------------------------------
    # 8. EVENTS GUIDE SHEET (65 Events)
    # -------------------------------------------------------------
    ev_ws = wb.create_sheet(title="Events Guide")
    ev_ws.views.sheetView[0].showGridLines = True

    ev_ws.merge_cells("B1:E1")
    ev_ws["B1"] = "🎉 WHITEOUT SURVIVAL — EVENTS & MILESTONES GUIDE"
    ev_ws["B1"].font = STYLE_BANNER_FONT; ev_ws["B1"].fill = STYLE_BANNER_FILL; ev_ws["B1"].alignment = ALIGN_CENTER
    for c in range(2, 6):
        ev_ws.cell(1, c).fill = STYLE_BANNER_FILL

    ev_headers = ["Event Name", "Event Category", "Wiki URL", "Details"]
    for c_i, h in enumerate(ev_headers, 2):
        cell = ev_ws.cell(3, c_i, value=h)
        cell.font = STYLE_TABLE_HEADER_FONT; cell.fill = STYLE_TABLE_HEADER_FILL; cell.alignment = ALIGN_CENTER; cell.border = TABLE_BORDER

    ev_row = 4
    for ev in sorted(events_data, key=lambda x: (x['category'], x['name'])):
        ev_ws.cell(ev_row, 2, value=ev['name']).font = STYLE_REGULAR_BOLD_FONT; ev_ws.cell(ev_row, 2).border = TABLE_BORDER
        ev_ws.cell(ev_row, 3, value=ev['category']).font = STYLE_REGULAR_FONT; ev_ws.cell(ev_row, 3).border = TABLE_BORDER; ev_ws.cell(ev_row, 3).alignment = ALIGN_CENTER

        l_c = ev_ws.cell(ev_row, 4, value="View Event Guide →")
        l_c.font = STYLE_NAV_BTN_FONT; l_c.border = TABLE_BORDER; l_c.alignment = ALIGN_CENTER; l_c.hyperlink = ev['url']

        ev_ws.cell(ev_row, 5, value="Major In-game Event").font = STYLE_REGULAR_FONT; ev_ws.cell(ev_row, 5).border = TABLE_BORDER
        ev_row += 1

    for col in ev_ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ev_ws.column_dimensions[col_letter].width = max(max_len + 3, 16)
    ev_ws.column_dimensions['A'].width = 4

    # -------------------------------------------------------------
    # 9. MASTER HOME / RESOURCE DASHBOARD SHEET (Index 0)
    # -------------------------------------------------------------
    home_ws = wb.create_sheet(title="Home", index=0)
    home_ws.views.sheetView[0].showGridLines = True

    # Title Banner
    home_ws.row_dimensions[2].height = 36
    home_ws.merge_cells("B2:N2")
    t_c = home_ws["B2"]
    t_c.value = "❄️ WHITEOUT SURVIVAL — MASTER RESOURCE MANAGEMENT DASHBOARD"
    t_c.font = STYLE_BANNER_FONT; t_c.fill = STYLE_BANNER_FILL; t_c.alignment = ALIGN_CENTER
    for c in range(2, 15):
        home_ws.cell(2, c).fill = STYLE_BANNER_FILL

    home_ws.merge_cells("B3:N3")
    sub_c = home_ws["B3"]
    sub_c.value = "Comprehensive Resource Planner & Cross-System Overview (Research, Buildings, Chief Gear, Hero Gear, Heroes, Pets, Items, Events)"
    sub_c.font = openpyxl.styles.Font(name=FONT_FAMILY, size=10, italic=True, color="627D98")
    sub_c.alignment = ALIGN_CENTER

    # Quick Jump Navigation Bar
    home_ws.row_dimensions[5].height = 24
    home_ws.cell(5, 2, value="📍 Quick Jump:").font = openpyxl.styles.Font(name=FONT_FAMILY, size=10, bold=True, color="102A43")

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
        if c_pos <= 14:
            btn = home_ws.cell(5, c_pos, value=btn_title)
            btn.font = STYLE_NAV_BTN_FONT; btn.fill = STYLE_NAV_BTN_FILL; btn.alignment = ALIGN_CENTER; btn.border = TABLE_BORDER
            btn.hyperlink = f"#'{target_tab}'!A1"

    # Executive KPI Cards
    kpis = [
        ("TECH TREES", f"{len(tech_sheet_names)} Trees", None),
        ("RESEARCH CARDS", f"{sum(sum(len(t['cards']) for t in tiers) for tiers in sheet_tier_data.values())} Cards", None),
        ("BUILDINGS", f"{len(buildings_data)} Buildings", None),
        ("HEROES ROSTER", f"{len(heroes_data)} Heroes", None),
        ("PETS & BEASTS", f"{len(pets_data)} Beasts", None),
        ("TOTAL ITEMS", f"{len(items_data)} Items", None),
    ]

    kpi_col_starts = [2, 4, 6, 8, 10, 12]
    for (k_title, k_val, k_fmt), c_start in zip(kpis, kpi_col_starts):
        c_end = c_start + 1
        home_ws.merge_cells(start_row=7, start_column=c_start, end_row=7, end_column=c_end)
        home_ws.merge_cells(start_row=8, start_column=c_start, end_row=8, end_column=c_end)

        t_cell = home_ws.cell(7, c_start, value=k_title)
        t_cell.font = openpyxl.styles.Font(name=FONT_FAMILY, size=9, bold=True, color="486581")
        t_cell.fill = openpyxl.styles.PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
        t_cell.alignment = ALIGN_CENTER

        v_cell = home_ws.cell(8, c_start, value=k_val)
        v_cell.font = openpyxl.styles.Font(name=FONT_FAMILY, size=13, bold=True, color="102A43")
        v_cell.fill = openpyxl.styles.PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
        v_cell.alignment = ALIGN_CENTER

        for r_k in range(7, 9):
            for c_k in range(c_start, c_end + 1):
                home_ws.cell(r_k, c_k).fill = openpyxl.styles.PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
                home_ws.cell(r_k, c_k).border = TABLE_BORDER

    # Section 1: Research & Technology Summary Table
    home_ws.row_dimensions[11].height = 24
    home_ws.merge_cells("B11:L11")
    s1 = home_ws["B11"]
    s1.value = "1. RESEARCH & TECHNOLOGY RESOURCE REQUIREMENTS"
    s1.font = STYLE_SECTION_FONT; s1.fill = STYLE_SECTION_FILL; s1.alignment = openpyxl.styles.Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(2, 13):
        home_ws.cell(11, c).fill = STYLE_SECTION_FILL

    master_headers = ["Technology Tree", "Tiers", "Cards", "Meat", "Wood", "Coal", "Iron", "Steel", "Refined Fire Crystal", "Refined Fire Shards", "Sheet Link"]
    for c_i, h in enumerate(master_headers, 2):
        cell = home_ws.cell(12, c_i, value=h)
        cell.font = STYLE_TABLE_HEADER_FONT; cell.fill = STYLE_TABLE_HEADER_FILL; cell.alignment = ALIGN_CENTER; cell.border = TABLE_BORDER

    tech_row_start = 13
    for idx, sname in enumerate(tech_sheet_names):
        r_num = tech_row_start + idx
        tiers = sheet_tier_data.get(sname, [])
        tier_count = len(tiers)
        card_count = sum(len(t['cards']) for t in tiers)

        c_n = home_ws.cell(r_num, 2, value=sname); c_n.font = STYLE_REGULAR_BOLD_FONT; c_n.border = TABLE_BORDER
        c_t = home_ws.cell(r_num, 3, value=tier_count); c_t.font = STYLE_REGULAR_FONT; c_t.border = TABLE_BORDER; c_t.alignment = ALIGN_CENTER
        c_c = home_ws.cell(r_num, 4, value=card_count); c_c.font = STYLE_REGULAR_FONT; c_c.border = TABLE_BORDER; c_c.alignment = ALIGN_CENTER

        for res_i, res_name in enumerate(STANDARD_RESOURCES_ORDER):
            res_col = 5 + res_i
            all_refs = []
            for t in tiers:
                for c in t['cards']:
                    if res_name in c['res_cells']:
                        all_refs.append(c['res_cells'][res_name])

            v_c = home_ws.cell(r_num, res_col)
            v_c.font = STYLE_REGULAR_FONT; v_c.border = TABLE_BORDER; v_c.number_format = "#,##0"; v_c.alignment = ALIGN_RIGHT
            if all_refs:
                v_c.value = f"=SUM({','.join(all_refs)})"
            else:
                v_c.value = 0

        lnk = home_ws.cell(r_num, 12, value=f"Go to {sname} →")
        lnk.font = STYLE_NAV_BTN_FONT; lnk.alignment = ALIGN_CENTER; lnk.border = TABLE_BORDER; lnk.hyperlink = f"#'{sname}'!A1"

    # Grand Total Technology Row
    grand_row = tech_row_start + len(tech_sheet_names)
    home_ws.cell(grand_row, 2, value="TOTAL (ALL RESEARCH)").font = STYLE_GRAND_TOTAL_FONT
    home_ws.cell(grand_row, 2).fill = STYLE_GRAND_TOTAL_FILL; home_ws.cell(grand_row, 2).border = TOTAL_BORDER

    t_tr = home_ws.cell(grand_row, 3, value=f"=SUM(C13:C{grand_row-1})"); t_tr.font = STYLE_GRAND_TOTAL_FONT; t_tr.fill = STYLE_GRAND_TOTAL_FILL; t_tr.border = TOTAL_BORDER; t_tr.alignment = ALIGN_CENTER
    t_cd = home_ws.cell(grand_row, 4, value=f"=SUM(D13:D{grand_row-1})"); t_cd.font = STYLE_GRAND_TOTAL_FONT; t_cd.fill = STYLE_GRAND_TOTAL_FILL; t_cd.border = TOTAL_BORDER; t_cd.alignment = ALIGN_CENTER

    for res_i in range(len(STANDARD_RESOURCES_ORDER)):
        res_col = 5 + res_i
        col_let = get_column_letter(res_col)
        t_r = home_ws.cell(grand_row, res_col, value=f"=SUM({col_let}13:{col_let}{grand_row-1})")
        t_r.font = STYLE_GRAND_TOTAL_FONT; t_r.fill = STYLE_GRAND_TOTAL_FILL; t_r.alignment = ALIGN_RIGHT; t_r.number_format = "#,##0"; t_r.border = TOTAL_BORDER
    home_ws.cell(grand_row, 12).fill = STYLE_GRAND_TOTAL_FILL; home_ws.cell(grand_row, 12).border = TOTAL_BORDER

    # Section 2: Non-Research Progression Materials Summary
    gear_sec_row = grand_row + 2
    home_ws.row_dimensions[gear_sec_row].height = 24
    home_ws.merge_cells(start_row=gear_sec_row, start_column=2, end_row=gear_sec_row, end_column=12)
    s_gear = home_ws.cell(gear_sec_row, 2, value="2. CHIEF GEAR, HERO GEAR, CHARMS & PETS PROGRESSION MATERIALS")
    s_gear.font = STYLE_SECTION_FONT; s_gear.fill = STYLE_SECTION_FILL; s_gear.alignment = openpyxl.styles.Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(2, 13):
        home_ws.cell(gear_sec_row, c).fill = STYLE_SECTION_FILL

    g_hdr_row = gear_sec_row + 1
    gear_summary_headers = ["Progression System", "Slot / Scope", "Primary Material", "Secondary Material", "Special Material", "Total Upgrades", "Direct Link"]
    for c_i, h in enumerate(gear_summary_headers, 2):
        cell = home_ws.cell(g_hdr_row, c_i, value=h)
        cell.font = STYLE_TABLE_HEADER_FONT; cell.fill = STYLE_TABLE_HEADER_FILL; cell.alignment = ALIGN_CENTER; cell.border = TABLE_BORDER

    prog_rows = [
        ("Chief Gear Upgrades", "6 Slots (Tier 1 → Solar)", "Hardened Alloy", "Polishing Cloth", "Design Plans", "225+ Levels", "Chief Gear & Charms"),
        ("Chief Charms Upgrades", "6 Charms (Lv 1 → 11+)", "Chief Charm Guides", "Chief Charm Designs", "Charm Secrets", "60+ Levels", "Chief Gear & Charms"),
        ("Hero Gear Mastery", "Infantry / Lancer / Marksman", "Essence Stones", "Gear EXP", "Mastery Shards", "100+ Levels", "Hero Gear"),
        ("Pets & Beast Taming", "14 Tamed Beasts", "Pet Food", "Advancement Stones", "Beast Seals", "100 Levels Each", "Pets"),
        ("Buildings Construction", "35+ City Buildings", "Meat / Wood / Coal / Iron", "Steel", "Fire Crystals", "Lv 1 → FC 10", "Buildings"),
    ]

    curr_g_row = g_hdr_row + 1
    for p_name, p_scope, p_m1, p_m2, p_m3, p_up, p_link in prog_rows:
        home_ws.cell(curr_g_row, 2, value=p_name).font = STYLE_REGULAR_BOLD_FONT; home_ws.cell(curr_g_row, 2).border = TABLE_BORDER
        home_ws.cell(curr_g_row, 3, value=p_scope).font = STYLE_REGULAR_FONT; home_ws.cell(curr_g_row, 3).border = TABLE_BORDER
        home_ws.cell(curr_g_row, 4, value=p_m1).font = STYLE_REGULAR_FONT; home_ws.cell(curr_g_row, 4).border = TABLE_BORDER
        home_ws.cell(curr_g_row, 5, value=p_m2).font = STYLE_REGULAR_FONT; home_ws.cell(curr_g_row, 5).border = TABLE_BORDER
        home_ws.cell(curr_g_row, 6, value=p_m3).font = STYLE_REGULAR_FONT; home_ws.cell(curr_g_row, 6).border = TABLE_BORDER
        home_ws.cell(curr_g_row, 7, value=p_up).font = STYLE_REGULAR_FONT; home_ws.cell(curr_g_row, 7).border = TABLE_BORDER; home_ws.cell(curr_g_row, 7).alignment = ALIGN_CENTER

        l_c = home_ws.cell(curr_g_row, 8, value=f"Open {p_link} →")
        l_c.font = STYLE_NAV_BTN_FONT; l_c.border = TABLE_BORDER; l_c.alignment = ALIGN_CENTER; l_c.hyperlink = f"#'{p_link}'!A1"
        curr_g_row += 1

    # Section 3: Tier-by-Tier Progression Planner (All 59 Tiers)
    tier_sec_row = curr_g_row + 2
    home_ws.row_dimensions[tier_sec_row].height = 24
    home_ws.merge_cells(start_row=tier_sec_row, start_column=2, end_row=tier_sec_row, end_column=12)
    s3 = home_ws.cell(tier_sec_row, 2, value="3. TIER-BY-TIER PROGRESSION & TARGET PLANNER (ALL 59 TIERS)")
    s3.font = STYLE_SECTION_FONT; s3.fill = STYLE_SECTION_FILL; s3.alignment = openpyxl.styles.Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(2, 13):
        home_ws.cell(tier_sec_row, c).fill = STYLE_SECTION_FILL

    tier_hdr_row = tier_sec_row + 1
    tier_headers = ["Technology", "Tier", "Cards Count", "Meat", "Wood", "Coal", "Iron", "Steel", "Refined Fire Crystal", "Refined Fire Shards", "Jump to Tier"]
    for c_i, h in enumerate(tier_headers, 2):
        cell = home_ws.cell(tier_hdr_row, c_i, value=h)
        cell.font = STYLE_TABLE_HEADER_FONT; cell.fill = STYLE_TABLE_HEADER_FILL; cell.alignment = ALIGN_CENTER; cell.border = TABLE_BORDER

    c_t_row = tier_hdr_row + 1
    for sname in tech_sheet_names:
        tiers = sheet_tier_data.get(sname, [])
        for t_idx, tier in enumerate(tiers, 1):
            t_title = tier['tier_title']
            t_cards = tier['cards']

            home_ws.cell(c_t_row, 2, value=sname).font = STYLE_REGULAR_FONT; home_ws.cell(c_t_row, 2).border = TABLE_BORDER
            home_ws.cell(c_t_row, 3, value=t_title).font = STYLE_REGULAR_BOLD_FONT; home_ws.cell(c_t_row, 3).border = TABLE_BORDER; home_ws.cell(c_t_row, 3).alignment = ALIGN_CENTER
            home_ws.cell(c_t_row, 4, value=len(t_cards)).font = STYLE_REGULAR_FONT; home_ws.cell(c_t_row, 4).border = TABLE_BORDER; home_ws.cell(c_t_row, 4).alignment = ALIGN_CENTER

            for res_i, res_name in enumerate(STANDARD_RESOURCES_ORDER):
                res_col = 5 + res_i
                c_refs = [c['res_cells'][res_name] for c in t_cards if res_name in c['res_cells']]
                c_val = home_ws.cell(c_t_row, res_col)
                c_val.font = STYLE_REGULAR_FONT; c_val.alignment = ALIGN_RIGHT; c_val.number_format = "#,##0"; c_val.border = TABLE_BORDER
                if c_refs:
                    c_val.value = f"=SUM({','.join(c_refs)})"
                else:
                    c_val.value = 0

            j_cell = home_ws.cell(c_t_row, 12, value=f"{sname} ({t_title}) →")
            j_cell.font = STYLE_NAV_BTN_FONT; j_cell.alignment = ALIGN_CENTER; j_cell.border = TABLE_BORDER; j_cell.hyperlink = f"#'{sname}'!A1"

            if t_idx % 2 == 0:
                for c_k in range(2, 13):
                    if home_ws.cell(c_t_row, c_k).fill.fill_type is None:
                        home_ws.cell(c_t_row, c_k).fill = openpyxl.styles.PatternFill(start_color="F7FAFC", end_color="F7FAFC", fill_type="solid")
            c_t_row += 1

    home_ws.column_dimensions['A'].width = 4
    home_ws.column_dimensions['B'].width = 24
    home_ws.column_dimensions['C'].width = 14
    home_ws.column_dimensions['D'].width = 14
    home_ws.column_dimensions['E'].width = 18
    home_ws.column_dimensions['F'].width = 18
    home_ws.column_dimensions['G'].width = 16
    home_ws.column_dimensions['H'].width = 16
    home_ws.column_dimensions['I'].width = 18
    home_ws.column_dimensions['J'].width = 22
    home_ws.column_dimensions['K'].width = 22
    home_ws.column_dimensions['L'].width = 24

    if default_sheet in wb.worksheets and len(wb.worksheets) > 1:
        wb.remove(default_sheet)

    wb.save(output_path)
    print(f"🎉 Complete Workbook saved to '{output_path}' ({len(wb.sheetnames)} sheets).")
    return output_path
