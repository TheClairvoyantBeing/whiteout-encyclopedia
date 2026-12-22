"""
===============================================================================
Whiteout Survival Encyclopedia & Dashboard Configuration Module
===============================================================================
This module defines centralized constants, Wiki endpoint URLs, resource icon
mappings, and openpyxl styling tokens (fonts, fills, borders, alignments)
used across the entire workbook generation pipeline.

All color codes follow the modern Slate & Frost Blue theme to ensure a
premium look and feel across both Excel and the Power BI web dashboard.
===============================================================================
"""

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# =============================================================================
# 1. Network Headers & Wiki Endpoints
# =============================================================================

# Standard browser User-Agent header to prevent request blocking or rate limits
HEADERS = {
    'User-Agent': (
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
        'AppleWebKit/537.36 (KHTML, like Gecko) '
        'Chrome/120.0.0.0 Safari/537.36'
    )
}

# Base Wiki domain
WIKI_BASE_URL = "https://www.whiteoutsurvival.wiki"

# Technology research categories mapping (all 9 disciplines)
RESEARCH_CATEGORIES = {
    'Battle': f"{WIKI_BASE_URL}/research/battle/",
    'Growth': f"{WIKI_BASE_URL}/research/growth/",
    'Economy': f"{WIKI_BASE_URL}/research/economy/",
    'T11 Infantry': f"{WIKI_BASE_URL}/research/t11-infantry/",
    'T11 Marksman': f"{WIKI_BASE_URL}/research/t11-marksman/",
    'T11 Lancer': f"{WIKI_BASE_URL}/research/t11-lancer/",
    'T12 Infantry': f"{WIKI_BASE_URL}/research/t12-infantry/",
    'T12 Marksman': f"{WIKI_BASE_URL}/research/t12-marksman/",
    'T12 Lancer': f"{WIKI_BASE_URL}/research/t12-lancer/",
}

# Main Wiki Section URLs for non-research systems
SECTION_URLS = {
    'research': f"{WIKI_BASE_URL}/research/",
    'buildings': f"{WIKI_BASE_URL}/buildings/",
    'chief_gear': f"{WIKI_BASE_URL}/chief-gear/chief-gear/",
    'hero_gear': f"{WIKI_BASE_URL}/hero-gears/hero-gear/",
    'heroes': f"{WIKI_BASE_URL}/heroes/",
    'pets': f"{WIKI_BASE_URL}/pets/",
    'items': f"{WIKI_BASE_URL}/items/",
    'events': f"{WIKI_BASE_URL}/events/",
}

# =============================================================================
# 2. Resource Icon & Name Mapping
# =============================================================================
# Maps icon filenames from the game wiki HTML assets to standard in-game resource names.
ICON_MAP = {
    # Basic Resources
    'item_icon_102': 'Meat', 'Meat': 'Meat',
    'item_icon_103': 'Wood', 'Wood': 'Wood',
    'item_icon_104': 'Coal', 'Coal': 'Coal',
    'item_icon_105': 'Iron', 'Iron': 'Iron',
    'item_icon_106': 'Steel', '20250617-144040': 'Steel',
    
    # Fire Crystals (T11 & Buildings)
    'item_icon_100081': 'Fire Crystal', 'Fire_Crystal': 'Fire Crystal',
    
    # Refined Fire Crystals & Shards (T12)
    'item_icon_100082': 'Refined Fire Crystal',
    'item_icon_100083': 'Refined Fire Shards',
    
    # Chief Gear & Charms Materials
    'item_icon_620101': 'Hardened Alloy',
    'item_icon_620102': 'Polishing Cloth',
    'item_icon_620103': 'Design Plan',
    'item_icon_620104': 'Chief Charm Guide',
    'item_icon_620105': 'Chief Charm Design',
    
    # Hero Gear Mastery Stones
    'item_icon_620106': 'Essence Stone',
    
    # Pet Taming & Advancement
    'item_icon_620108': 'Pet Food',
    'item_icon_620109': 'Refinement Stone',
}

# Standard column ordering for resource summaries
STANDARD_RESOURCES_ORDER = [
    'Meat', 'Wood', 'Coal', 'Iron', 'Steel', 'Refined Fire Crystal', 'Refined Fire Shards'
]

# =============================================================================
# 3. Excel Typography, Palette & Styling Tokens
# =============================================================================
FONT_FAMILY = "Segoe UI"

# Top Banner Header Style (Dark Navy #102A43)
STYLE_BANNER_FONT = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
STYLE_BANNER_FILL = PatternFill(start_color="102A43", end_color="102A43", fill_type="solid")

# Section Header Style (Deep Blue #1F4E79)
STYLE_SECTION_FONT = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
STYLE_SECTION_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")

# Card Header Style (Medium Blue #2F5597)
STYLE_CARD_HEADER_FONT = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
STYLE_CARD_HEADER_FILL = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")

# Column / Table Header Style (Ice Blue Accent #D9E1F2)
STYLE_TABLE_HEADER_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
STYLE_TABLE_HEADER_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

# Total Row Style (Subtle Slate #E9EEF4)
STYLE_TOTAL_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
STYLE_TOTAL_FILL = PatternFill(start_color="E9EEF4", end_color="E9EEF4", fill_type="solid")

# Grand Total Row Style (Accent Blue #B4C6E7)
STYLE_GRAND_TOTAL_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
STYLE_GRAND_TOTAL_FILL = PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid")

# Regular Data Cells
STYLE_REGULAR_FONT = Font(name=FONT_FAMILY, size=10)
STYLE_REGULAR_BOLD_FONT = Font(name=FONT_FAMILY, size=10, bold=True)

# Interactive Navigation Link Button Style
STYLE_NAV_BTN_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="186FAF", underline="single")
STYLE_NAV_BTN_FILL = PatternFill(start_color="E0F2FE", end_color="E0F2FE", fill_type="solid")

# Borders
THIN_BORDER_SIDE = Side(border_style="thin", color="D3D3D3")
TABLE_BORDER = Border(left=THIN_BORDER_SIDE, right=THIN_BORDER_SIDE, top=THIN_BORDER_SIDE, bottom=THIN_BORDER_SIDE)

TOP_THICK_SIDE = Side(border_style="thin", color="000000")
DOUBLE_BOTTOM_SIDE = Side(border_style="double", color="000000")
TOTAL_BORDER = Border(left=THIN_BORDER_SIDE, right=THIN_BORDER_SIDE, top=TOP_THICK_SIDE, bottom=DOUBLE_BOTTOM_SIDE)

# Alignments
ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
