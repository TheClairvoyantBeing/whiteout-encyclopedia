"""
===============================================================================
Whiteout Survival Dynamic Multi-Threaded Scraper Engine
===============================================================================
This module extracts, parses, and normalizes game encyclopedia data from the
official community wiki (https://www.whiteoutsurvival.wiki/).

Dynamic & Future-Proof Design:
1. Zero Hardcoded Counts: Automatically discovers all research cards, buildings,
   heroes, pets, items, and events regardless of game updates.
2. Dynamic Tree & Tier Classifier: Analyzes card names, Roman numerals (I–X),
   and keywords to assign cards to their respective technology trees and tiers.
3. Smart Caching: Saves fetched HTML in `data/cache/` using MD5 URL hashes to
   prevent redundant network requests and avoid hammering wiki servers.
4. Parallel Concurrency: Uses ThreadPoolExecutor for high-speed scraping.
===============================================================================
"""

import os
import re
import sys
import hashlib
import logging
import requests
from bs4 import BeautifulSoup
from concurrent.futures import ThreadPoolExecutor, as_completed
from .config import HEADERS, WIKI_BASE_URL, SECTION_URLS, ICON_MAP

logger = logging.getLogger(__name__)

# Local cache directory path
CACHE_DIR = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'data', 'cache')



def _safe_print(msg: str) -> None:
    """Print Unicode text safely even on non-UTF-8 Windows consoles."""
    try:
        print(msg)
    except UnicodeEncodeError:
        enc = getattr(__import__("sys").stdout, "encoding", None) or "ascii"
        print(msg.encode(enc, errors="replace").decode(enc, errors="replace"))

def get_cache_path(url: str) -> str:
    """Generates an MD5 hashed filename path for a given URL in the cache directory."""
    os.makedirs(CACHE_DIR, exist_ok=True)
    url_hash = hashlib.md5(url.encode('utf-8')).hexdigest()
    return os.path.join(CACHE_DIR, f"{url_hash}.html")

def fetch_url(url: str, use_cache: bool = True) -> tuple[str, str]:
    """
    Fetches raw HTML from a given URL with local disk caching.
    
    Args:
        url: The web URL to fetch.
        use_cache: If True, reads from local cache if present.
        
    Returns:
        tuple (url, html_string)
    """
    cache_file = get_cache_path(url)
    
    # 1. Read from local cache if available
    if use_cache and os.path.exists(cache_file):
        try:
            with open(cache_file, 'r', encoding='utf-8') as f:
                return url, f.read()
        except OSError as exc:
            logger.warning("Failed to read cache file %s for %s: %s", cache_file, url, exc)

    # 2. Otherwise, fetch live via HTTP request
    try:
        resp = requests.get(url, headers=HEADERS, timeout=25)
        if resp.status_code == 200:
            html = resp.text
            with open(cache_file, 'w', encoding='utf-8') as f:
                f.write(html)
            return url, html
    except Exception as e:
        print(f"Warning: Failed to fetch {url}: {e}")
    return url, ""

def clean_num(s) -> int | float:
    """Cleans numeric strings (removes commas, %, spaces, +) and converts to int or float."""
    if not s:
        return 0
    s_clean = str(s).replace(',', '').replace('\xa0', '').replace('+', '').replace('%', '').strip()
    try:
        return int(s_clean)
    except ValueError:
        try:
            return float(s_clean)
        except ValueError:
            return 0

def identify_resource(img_tag) -> str | None:
    """Maps an <img> tag's source URL to the standard in-game resource name."""
    if not img_tag:
        return None
    src = img_tag.get('src', '') or img_tag.get('data-src', '') or ''
    basename = src.split('/')[-1].split('.')[0]
    for key, name in ICON_MAP.items():
        if key in basename:
            return name
    return None

def extract_tier_from_card_name(name: str) -> str:
    """
    Extracts the Tier (e.g. 'Tier 1', 'Tier 2') dynamically from Roman numerals or keywords.
    Handles standard ASCII Roman numerals (I, II, III, IV, V, VI, VII, VIII) and Unicode (Ⅰ, Ⅱ, Ⅲ).
    """
    roman_map = {
        'VIII': 'Tier 8', 'VII': 'Tier 7', 'VI': 'Tier 6', 'V': 'Tier 5',
        'IV': 'Tier 4', 'III': 'Tier 3', 'II': 'Tier 2', 'I': 'Tier 1',
        'Ⅷ': 'Tier 8', 'Ⅶ': 'Tier 7', 'Ⅵ': 'Tier 6', 'Ⅴ': 'Tier 5',
        'Ⅳ': 'Tier 4', 'Ⅲ': 'Tier 3', 'Ⅱ': 'Tier 2', 'Ⅰ': 'Tier 1',
    }
    
    # Check for Roman numeral suffixes or standalone numerals
    tokens = name.strip().split()
    if tokens:
        last_token = tokens[-1].upper()
        if last_token in roman_map:
            return roman_map[last_token]
            
    # Check regex for Roman numerals inside the name
    m = re.search(r'\b(VIII|VII|VI|V|IV|III|II|I|Ⅷ|Ⅶ|Ⅵ|Ⅴ|Ⅳ|Ⅲ|Ⅱ|Ⅰ)\b', name, re.IGNORECASE)
    if m:
        return roman_map.get(m.group(1).upper(), 'Tier 1')
        
    return 'Tier 1'

def classify_research_tree(name: str, href: str) -> str:
    """
    Dynamically classifies a research card into one of the 9 technology trees
    based on card names, troop keywords, and material requirements.
    """
    name_low = name.lower()
    href_low = href.lower()

    # T12 Exalted / Molten Troops
    if any(k in name_low or k in href_low for k in ['exalted', 'molten', 'starfire', 'dawnbreak', 'daybreak']):
        if any(k in name_low for k in ['blunderbuss', 'cadence', 'war garb', 'mantle', 'veil', 'grips', 'scales', 'sharpshooting', 'shot', 'starfire']) or 'marksman' in name_low:
            # Check Marksman vs Infantry vs Lancer in T12
            if any(k in name_low for k in ['armament', 'trek', 'bastion', 'aegis', 'visor', 'core', 'ingot', 'blades', 'dawnbreak']) or 'marksman' in name_low:
                return 'T12 Marksman'
            elif any(k in name_low for k in ['pike', 'steed', 'crest', 'hauberk', 'cuirass', 'hooves', 'lance', 'daybreak']) or 'lancer' in name_low:
                return 'T12 Lancer'
            return 'T12 Infantry'
        elif any(k in name_low for k in ['armament', 'trek', 'bastion', 'aegis', 'visor', 'core', 'ingot', 'blades', 'dawnbreak']):
            return 'T12 Marksman'
        elif any(k in name_low for k in ['pike', 'steed', 'crest', 'hauberk', 'cuirass', 'hooves', 'lance', 'daybreak']):
            return 'T12 Lancer'
        return 'T12 Infantry'

    # T11 Helios Troops
    if any(k in name_low or k in href_low for k in ['helios', 'flame', 'crystal', 'blazing']):
        if any(k in name_low for k in ['vision', 'crystal armor', 'crystal protection', 'arrow']) or 'marksman' in name_low:
            return 'T11 Marksman'
        elif any(k in name_low for k in ['charge', 'blazing armor', 'guardian', 'lance']) or 'lancer' in name_low:
            return 'T11 Lancer'
        return 'T11 Infantry'

    # Growth Technologies
    if any(k in name_low for k in ['command tactics', 'trainer tools', 'bandaging', 'tool enhancement', 'camp expansion', 'ward expansion', 'tooling up']):
        return 'Growth'

    # Economy Technologies
    if any(k in name_low for k in ['mining', 'output', 'gathering', 'wood gathering', 'food gathering', 'meat output', 'wood output', 'coal', 'iron']):
        return 'Economy'

    # Default to Battle
    return 'Battle'

# =============================================================================
# 1. Research & Technologies Scraper (Dynamically Discovered Cards)
# =============================================================================
def scrape_research(use_cache: bool = True) -> tuple[dict, dict]:
    """
    Dynamically discovers and scrapes all Research Technology Cards from the wiki.
    Does not assume a fixed card count or static tree size.
    """
    print("  -> Scraping Technology Trees & Cards (Dynamic Discovery)...")
    _, research_html = fetch_url(SECTION_URLS['research'], use_cache=use_cache)
    soup = BeautifulSoup(research_html, 'html.parser')

    # Step 1: Discover all unique research card URLs on the page
    discovered_cards = []
    for a in soup.find_all('a', href=True):
        href = a['href']
        if '/research/' in href and href != SECTION_URLS['research'] and not href.endswith('/research/'):
            name = a.get_text(strip=True)
            if name and len(name) < 60 and (name, href) not in discovered_cards:
                discovered_cards.append((name, href))

    print(f"     Discovered {len(discovered_cards)} total research card links dynamically.")

    # Step 2: Fetch all card page HTMLs in parallel using threads
    unique_urls = list(set([c[1] for c in discovered_cards]))
    card_htmls = {}
    with ThreadPoolExecutor(max_workers=25) as executor:
        futures = {executor.submit(fetch_url, url, use_cache): url for url in unique_urls}
        for f in as_completed(futures):
            url, html = f.result()
            card_htmls[url] = html

    # Step 3: Parse cost tables for each card
    parsed_cards = {}
    for url, html in card_htmls.items():
        if not html:
            continue
        c_soup = BeautifulSoup(html, 'html.parser')
        table = c_soup.find('table')
        if not table:
            continue

        header_row = table.find('tr')
        if not header_row:
            continue

        # Identify required resources from header column icons
        resources = []
        for cell in header_row.find_all(['th', 'td']):
            for img in cell.find_all('img'):
                rname = identify_resource(img)
                if rname and rname not in resources:
                    resources.append(rname)

        # Parse data rows (level by level)
        rows = []
        for tr in table.find_all('tr')[1:]:
            tds = tr.find_all(['td', 'th'])
            if len(tds) < 2:
                continue
            level = clean_num(tds[0].get_text(strip=True))

            cost_cell = None
            for td in tds[1:]:
                if td.find('img'):
                    cost_cell = td
                    break

            costs = {}
            if cost_cell:
                spans = cost_cell.find_all('span')
                span_vals = [clean_num(s.get_text(strip=True)) for s in spans if s.get_text(strip=True)]
                for i, rname in enumerate(resources):
                    if i < len(span_vals):
                        costs[rname] = span_vals[i]

            rows.append({'level': level, 'costs': costs})

        parsed_cards[url] = {'resources': resources, 'rows': rows}

    # Step 4: Dynamically group cards into Trees and Tiers
    structure = {
        'Battle': [],
        'Growth': [],
        'Economy': [],
        'T11 Infantry': [],
        'T11 Marksman': [],
        'T11 Lancer': [],
        'T12 Infantry': [],
        'T12 Marksman': [],
        'T12 Lancer': []
    }

    # Group cards by classified tree
    tree_buckets = {k: [] for k in structure.keys()}
    for name, href in discovered_cards:
        if href in parsed_cards:
            tree_name = classify_research_tree(name, href)
            tier_name = extract_tier_from_card_name(name)
            tree_buckets[tree_name].append((name, href, tier_name))

    # Build structured tier groups per tree
    for tree_name, cards in tree_buckets.items():
        tier_dict = {}
        for cname, chref, ctier in cards:
            if ctier not in tier_dict:
                tier_dict[ctier] = []
            tier_dict[ctier].append((cname, chref))

        # Sort tiers numerically (Tier 1, Tier 2, etc.)
        sorted_tiers = sorted(tier_dict.keys(), key=lambda t: int(re.search(r'\d+', t).group(0)) if re.search(r'\d+', t) else 99)
        for t in sorted_tiers:
            structure[tree_name].append({
                'tier_title': t,
                'cards': tier_dict[t]
            })

    return structure, parsed_cards

# =============================================================================
# 2. Buildings & City Construction Scraper (Dynamic Discovery)
# =============================================================================
def scrape_buildings(use_cache: bool = True) -> list[dict]:
    """Dynamically discovers and scrapes all building construction tables."""
    print("  -> Scraping Buildings & City Construction Data (Dynamic Discovery)...")
    _, html = fetch_url(SECTION_URLS['buildings'], use_cache=use_cache)
    soup = BeautifulSoup(html, 'html.parser')

    building_links = []
    for a in soup.find_all('a', href=True):
        if '/buildings/' in a['href'] and a['href'] != SECTION_URLS['buildings'] and not a['href'].endswith('/buildings/'):
            bname = a.get_text(strip=True)
            if bname and len(bname) < 50 and (bname, a['href']) not in building_links:
                building_links.append((bname, a['href']))

    print(f"     Discovered {len(building_links)} building pages dynamically.")

    bld_htmls = {}
    with ThreadPoolExecutor(max_workers=15) as executor:
        futures = {executor.submit(fetch_url, u, use_cache): u for bname, u in building_links}
        for f in as_completed(futures):
            u, h = f.result()
            bld_htmls[u] = h

    buildings_data = []
    for bname, u in building_links:
        h = bld_htmls.get(u)
        if not h:
            continue
        b_soup = BeautifulSoup(h, 'html.parser')
        table = b_soup.find('table')
        if not table:
            continue

        header_row = table.find('tr')
        if not header_row:
            continue

        resources = []
        for cell in header_row.find_all(['th', 'td']):
            for img in cell.find_all('img'):
                rname = identify_resource(img)
                if rname and rname not in resources:
                    resources.append(rname)

        rows = []
        for tr in table.find_all('tr')[1:]:
            tds = [td.get_text(strip=True) for td in tr.find_all(['td', 'th'])]
            if len(tds) >= 4:
                cost_td = tr.find_all(['td', 'th'])[2]
                spans = [clean_num(s.get_text(strip=True)) for s in cost_td.find_all('span')] if cost_td else []
                costs = {}
                for i, rname in enumerate(resources):
                    if i < len(spans):
                        costs[rname] = spans[i]

                rows.append({
                    'level': tds[0],
                    'prereq': tds[1],
                    'costs': costs,
                    'time': tds[3] if len(tds) > 3 else '',
                    'power': clean_num(tds[4] if len(tds) > 4 else 0)
                })

        if rows:
            buildings_data.append({
                'name': bname,
                'url': u,
                'resources': resources,
                'rows': rows
            })

    return buildings_data

# =============================================================================
# 3. Chief Gear, Chief Charms & Hero Gear Scraper
# =============================================================================
def scrape_gears(use_cache: bool = True) -> dict:
    """Scrapes Chief Gear tiers, Chief Charms upgrades, and Hero Gear Mastery requirements."""
    print("  -> Scraping Chief Gear, Charms & Hero Gear...")
    _, cg_html = fetch_url(SECTION_URLS['chief_gear'], use_cache=use_cache)
    cg_soup = BeautifulSoup(cg_html, 'html.parser')
    cg_tables = cg_soup.find_all('table')

    # Chief Gear Upgrades Table
    chief_gear_rows = []
    if len(cg_tables) >= 1:
        for tr in cg_tables[0].find_all('tr')[1:]:
            tds = [td.get_text(strip=True) for td in tr.find_all(['td', 'th'])]
            if len(tds) >= 6:
                m_td = tr.find_all(['td', 'th'])[3] if len(tr.find_all(['td', 'th'])) > 3 else None
                spans = [clean_num(s.get_text(strip=True)) for s in m_td.find_all('span')] if m_td else []
                chief_gear_rows.append({
                    'tier': tds[0],
                    'stars': tds[1],
                    'stage': tds[2],
                    'alloy': spans[0] if len(spans) > 0 else 0,
                    'cloth': spans[1] if len(spans) > 1 else 0,
                    'plans': spans[2] if len(spans) > 2 else 0,
                    'capacity': clean_num(tds[4]),
                    'stat': tds[5],
                    'power': clean_num(tds[6] if len(tds) > 6 else 0)
                })

    # Chief Charms Upgrades Table
    chief_charms_rows = []
    if len(cg_tables) >= 2:
        for tr in cg_tables[1].find_all('tr')[1:]:
            tds = [td.get_text(strip=True) for td in tr.find_all(['td', 'th'])]
            if len(tds) >= 5:
                m_td = tr.find_all(['td', 'th'])[2]
                spans = [clean_num(s.get_text(strip=True)) for s in m_td.find_all('span')] if m_td else []
                chief_charms_rows.append({
                    'level': tds[0],
                    'stage': tds[1],
                    'guides': spans[0] if len(spans) > 0 else 0,
                    'designs': spans[1] if len(spans) > 1 else 0,
                    'stat': tds[3],
                    'power': clean_num(tds[4])
                })

    # Hero Gear Mastery Table
    _, hg_html = fetch_url(SECTION_URLS['hero_gear'], use_cache=use_cache)
    hg_soup = BeautifulSoup(hg_html, 'html.parser')
    hg_tables = hg_soup.find_all('table')

    hero_mastery_rows = []
    if len(hg_tables) >= 1:
        for tr in hg_tables[0].find_all('tr')[1:]:
            tds = [td.get_text(strip=True) for td in tr.find_all(['td', 'th'])]
            if len(tds) >= 4:
                hero_mastery_rows.append({
                    'level': tds[0],
                    'stage': tds[1],
                    'essence_stones': clean_num(tds[2]),
                    'stats': tds[3]
                })

    return {
        'chief_gear': chief_gear_rows,
        'chief_charms': chief_charms_rows,
        'hero_mastery': hero_mastery_rows
    }

# =============================================================================
# 4. Heroes Roster Scraper (Dynamic Discovery)
# =============================================================================
def scrape_heroes(use_cache: bool = True) -> list[dict]:
    """Dynamically discovers and scrapes all available heroes."""
    print("  -> Scraping Heroes Roster (Dynamic Discovery)...")
    _, html = fetch_url(SECTION_URLS['heroes'], use_cache=use_cache)
    soup = BeautifulSoup(html, 'html.parser')

    hero_links = []
    for a in soup.find_all('a', href=True):
        if '/heroes/' in a['href'] and a['href'] != SECTION_URLS['heroes'] and not a['href'].endswith('/heroes/'):
            name = a.get_text(strip=True)
            if name and (name, a['href']) not in hero_links:
                hero_links.append((name, a['href']))

    print(f"     Discovered {len(hero_links)} heroes dynamically.")

    hero_htmls = {}
    with ThreadPoolExecutor(max_workers=15) as executor:
        futures = {executor.submit(fetch_url, u, use_cache): u for name, u in hero_links}
        for f in as_completed(futures):
            u, h = f.result()
            hero_htmls[u] = h

    heroes = []
    for name, u in hero_links:
        h = hero_htmls.get(u)
        if not h:
            continue
        sp = BeautifulSoup(h, 'html.parser')
        full_text = sp.get_text(' ', strip=True)
        rarity = 'SSR' if 'SSR' in full_text or 'Mythic' in full_text else ('SR' if 'Epic' in full_text or 'SR' in full_text else 'Rare')
        troop_type = 'Infantry' if 'Infantry' in full_text else ('Lancer' if 'Lancer' in full_text else ('Marksman' if 'Marksman' in full_text else 'General'))
        gen_m = re.search(r'Generation\s*(\d+)', full_text, re.IGNORECASE)
        gen = f"Gen {gen_m.group(1)}" if gen_m else ("Gen 1" if rarity == 'SSR' else 'Base')

        heroes.append({
            'name': name,
            'rarity': rarity,
            'troop_type': troop_type,
            'generation': gen,
            'url': u
        })
    return heroes

# =============================================================================
# 5. Pets & Beasts Scraper (Dynamic Discovery)
# =============================================================================
def scrape_pets(use_cache: bool = True) -> list[dict]:
    """Dynamically discovers and scrapes all beasts and pets."""
    print("  -> Scraping Pets & Beasts Data (Dynamic Discovery)...")
    _, html = fetch_url(SECTION_URLS['pets'], use_cache=use_cache)
    soup = BeautifulSoup(html, 'html.parser')

    pet_links = []
    for a in soup.find_all('a', href=True):
        if '/pets/' in a['href'] and a['href'] != SECTION_URLS['pets'] and not a['href'].endswith('/pets/'):
            pname = a.get_text(strip=True)
            if pname and (pname, a['href']) not in pet_links:
                pet_links.append((pname, a['href']))

    print(f"     Discovered {len(pet_links)} beasts dynamically.")

    pet_htmls = {}
    with ThreadPoolExecutor(max_workers=10) as executor:
        futures = {executor.submit(fetch_url, u, use_cache): u for pname, u in pet_links}
        for f in as_completed(futures):
            u, h = f.result()
            pet_htmls[u] = h

    pets_data = []
    for pname, u in pet_links:
        h = pet_htmls.get(u)
        if not h:
            continue
        p_soup = BeautifulSoup(h, 'html.parser')
        table = p_soup.find('table')
        if not table:
            continue
        rows = []
        for tr in table.find_all('tr')[1:]:
            tds = [td.get_text(strip=True) for td in tr.find_all(['td', 'th'])]
            if len(tds) >= 4:
                rows.append({
                    'level': clean_num(tds[0]),
                    'pet_food': clean_num(tds[1]),
                    'advancement': clean_num(tds[2] if len(tds) > 2 else 0),
                    'buff': tds[3] if len(tds) > 3 else '',
                    'power': clean_num(tds[4] if len(tds) > 4 else 0)
                })
        if rows:
            pets_data.append({
                'name': pname,
                'url': u,
                'rows': rows
            })
    return pets_data

# =============================================================================
# 6. Items Catalog & Events Directory Scraper (Dynamic Discovery)
# =============================================================================
def scrape_items(use_cache: bool = True) -> list[dict]:
    """Dynamically discovers all game items from the items catalog."""
    print("  -> Scraping Game Items Catalog (Dynamic Discovery)...")
    _, html = fetch_url(SECTION_URLS['items'], use_cache=use_cache)
    soup = BeautifulSoup(html, 'html.parser')
    items = []
    for item_div in soup.find_all(['div', 'tr', 'li'], class_=lambda c: c and 'item' in str(c).lower()):
        name = item_div.get_text(strip=True)
        img = item_div.find('img')
        img_src = img.get('src', '').split('/')[-1] if img else ''
        if name and len(name) < 60 and name not in [i['name'] for i in items]:
            cat = "Material"
            n_low = name.lower()
            if any(k in n_low for k in ['meat', 'wood', 'coal', 'iron', 'steel', 'crystal']):
                cat = "Resource"
            elif any(k in n_low for k in ['speed', 'hour', 'minute']):
                cat = "Speedup"
            elif any(k in n_low for k in ['teleport', 'pass']):
                cat = "Travel"
            elif any(k in n_low for k in ['token', 'badge', 'coin', 'mark']):
                cat = "Currency & Token"
            elif any(k in n_low for k in ['chest', 'pack', 'voucher']):
                cat = "Chest & Pack"

            items.append({
                'name': name,
                'category': cat,
                'icon': img_src
            })
    return items

def scrape_events(use_cache: bool = True) -> list[dict]:
    """Dynamically discovers all in-game events from the events directory."""
    print("  -> Scraping Game Events Directory (Dynamic Discovery)...")
    _, html = fetch_url(SECTION_URLS['events'], use_cache=use_cache)
    soup = BeautifulSoup(html, 'html.parser')
    events = []
    for a in soup.find_all('a', href=True):
        if '/events/' in a['href'] and a['href'] != SECTION_URLS['events'] and not a['href'].endswith('/events/'):
            ename = a.get_text(strip=True)
            if ename and ename not in [e['name'] for e in events] and len(ename) < 60:
                cat = "Castle & PvP" if any(k in ename.lower() for k in ['sunfire', 'foundry', 'canyon', 'castle', 'power']) else ("Alliance" if 'alliance' in ename.lower() else "Regular / Milestone")
                events.append({
                    'name': ename,
                    'category': cat,
                    'url': a['href']
                })
    return events

# =============================================================================
# Master Dynamic Extraction Entry Point
# =============================================================================
def scrape_all(use_cache: bool = True) -> dict:
    """Executes full dynamic parallel extraction across all game systems."""
    _safe_print("\n🌐 Starting Full Dynamic Whiteout Survival Wiki Extraction...")
    res_structure, parsed_cards = scrape_research(use_cache=use_cache)
    buildings = scrape_buildings(use_cache=use_cache)
    gears = scrape_gears(use_cache=use_cache)
    heroes = scrape_heroes(use_cache=use_cache)
    pets = scrape_pets(use_cache=use_cache)
    items = scrape_items(use_cache=use_cache)
    events = scrape_events(use_cache=use_cache)

    _safe_print("✅ Dynamic Wiki Scraping Completed Successfully!\n")
    return {
        'research_structure': res_structure,
        'parsed_cards': parsed_cards,
        'buildings': buildings,
        'gears': gears,
        'heroes': heroes,
        'pets': pets,
        'items': items,
        'events': events
    }
