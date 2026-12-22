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

from __future__ import annotations

import hashlib
import logging
import os
import re
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Any

import requests
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

from .config import HEADERS, ICON_MAP, SECTION_URLS
from .utils import safe_print

logger = logging.getLogger(__name__)

# Local cache directory path
CACHE_DIR = os.path.join(os.path.dirname(os.path.dirname(__file__)), "data", "cache")

_ROMAN_MAP = {
    "VIII": "Tier 8", "VII": "Tier 7", "VI": "Tier 6", "V": "Tier 5",
    "IV": "Tier 4", "III": "Tier 3", "II": "Tier 2", "I": "Tier 1",
    "Ⅷ": "Tier 8", "Ⅶ": "Tier 7", "Ⅵ": "Tier 6", "Ⅴ": "Tier 5",
    "Ⅳ": "Tier 4", "Ⅲ": "Tier 3", "Ⅱ": "Tier 2", "Ⅰ": "Tier 1",
}
_TREE_NAMES = (
    "Battle", "Growth", "Economy",
    "T11 Infantry", "T11 Marksman", "T11 Lancer",
    "T12 Infantry", "T12 Marksman", "T12 Lancer",
)
_ITEM_CATEGORY_RULES: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("Resource", ("meat", "wood", "coal", "iron", "steel", "crystal")),
    ("Speedup", ("speed", "hour", "minute")),
    ("Travel", ("teleport", "pass")),
    ("Currency & Token", ("token", "badge", "coin", "mark")),
    ("Chest & Pack", ("chest", "pack", "voucher")),
)


def _build_session() -> requests.Session:
    """Create a requests Session configured with bounded HTTP retries."""
    retry = Retry(
        total=3,
        backoff_factor=0.5,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=("GET",),
    )
    adapter = HTTPAdapter(max_retries=retry)
    session = requests.Session()
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    return session


def get_cache_path(url: str) -> str:
    """Generate an MD5 hashed filename path for a given URL in the cache directory."""
    os.makedirs(CACHE_DIR, exist_ok=True)
    url_hash = hashlib.md5(url.encode("utf-8")).hexdigest()
    return os.path.join(CACHE_DIR, f"{url_hash}.html")


def _read_cache_file(cache_file: str, url: str) -> str | None:
    """Read cached HTML if present, logging OSError failures without aborting."""
    if not os.path.exists(cache_file):
        return None
    try:
        with open(cache_file, encoding="utf-8") as f:
            return f.read()
    except OSError as exc:
        logger.warning("Failed to read cache file %s for %s: %s", cache_file, url, exc)
        return None


def _write_cache_file(cache_file: str, url: str, html: str) -> None:
    """Persist fetched HTML to disk cache, warning on filesystem errors."""
    try:
        with open(cache_file, "w", encoding="utf-8") as f:
            f.write(html)
    except OSError as exc:
        logger.warning("Failed to write cache file %s for %s: %s", cache_file, url, exc)


def fetch_url(
    url: str,
    use_cache: bool = True,
    session: requests.Session | None = None,
) -> tuple[str, str]:
    """Fetch raw HTML from a given URL with local disk caching and retries.

    Args:
        url: The web URL to fetch.
        use_cache: If True, reads from local cache if present.
        session: Optional requests.Session instance.

    Returns:
        tuple (url, html_string)
    """
    cache_file = get_cache_path(url)
    if use_cache:
        cached_html = _read_cache_file(cache_file, url)
        if cached_html is not None:
            return url, cached_html

    try:
        if session is not None:
            resp = session.get(url, headers=HEADERS, timeout=25)
        else:
            with _build_session() as active_session:
                resp = active_session.get(url, headers=HEADERS, timeout=25)
        resp.raise_for_status()
        html = resp.text
    except requests.RequestException as exc:
        logger.warning("Failed to fetch %s: %s", url, exc)
        return url, ""

    _write_cache_file(cache_file, url, html)
    return url, html


def clean_num(s: Any) -> int | float:
    """Clean numeric strings (removes commas, %, spaces, +) into int or float."""
    if not s:
        return 0
    s_clean = str(s).replace(",", "").replace("\xa0", "").replace("+", "").replace("%", "").strip()
    try:
        return int(s_clean)
    except ValueError:
        pass
    try:
        return float(s_clean)
    except ValueError:
        return 0


def identify_resource(img_tag) -> str | None:
    """Map an <img> tag's source URL to the standard in-game resource name."""
    if not img_tag:
        return None
    src = img_tag.get("src", "") or img_tag.get("data-src", "") or ""
    basename = src.split("/")[-1].split(".")[0]
    for key, name in ICON_MAP.items():
        if key in basename:
            return name
    return None


def extract_tier_from_card_name(name: str) -> str:
    """Extract the Tier (e.g. 'Tier 1', 'Tier 2') from Roman numerals in card names."""
    tokens = name.strip().split()
    if tokens and tokens[-1].upper() in _ROMAN_MAP:
        return _ROMAN_MAP[tokens[-1].upper()]
    match = re.search(r"\b(VIII|VII|VI|V|IV|III|II|I|Ⅷ|Ⅶ|Ⅵ|Ⅴ|Ⅳ|Ⅲ|Ⅱ|Ⅰ)\b", name, re.IGNORECASE)
    if match:
        return _ROMAN_MAP.get(match.group(1).upper(), "Tier 1")
    return "Tier 1"


def _classify_t12(name_low: str) -> str:
    """Classify a T12 Exalted/Molten research card into Infantry, Marksman, or Lancer."""
    marksman_kw = ("armament", "trek", "bastion", "aegis", "visor", "core", "ingot", "blades", "dawnbreak")
    lancer_kw = ("pike", "steed", "crest", "hauberk", "cuirass", "hooves", "lance", "daybreak")
    if any(k in name_low for k in marksman_kw) or "marksman" in name_low:
        return "T12 Marksman"
    if any(k in name_low for k in lancer_kw) or "lancer" in name_low:
        return "T12 Lancer"
    return "T12 Infantry"


def _classify_t11(name_low: str) -> str:
    """Classify a T11 Helios research card into Infantry, Marksman, or Lancer."""
    marksman_kw = ("vision", "crystal armor", "crystal protection", "arrow")
    lancer_kw = ("charge", "blazing armor", "guardian", "lance")
    if any(k in name_low for k in marksman_kw) or "marksman" in name_low:
        return "T11 Marksman"
    if any(k in name_low for k in lancer_kw) or "lancer" in name_low:
        return "T11 Lancer"
    return "T11 Infantry"


def classify_research_tree(name: str, href: str) -> str:
    """Classify a research card into one of the 9 technology trees."""
    name_low = name.lower()
    href_low = href.lower()

    if any(k in name_low or k in href_low for k in ("exalted", "molten", "starfire", "dawnbreak", "daybreak")):
        return _classify_t12(name_low)
    if any(k in name_low or k in href_low for k in ("helios", "flame", "crystal", "blazing")):
        return _classify_t11(name_low)
    growth_kw = (
        "command tactics", "trainer tools", "bandaging",
        "tool enhancement", "camp expansion", "ward expansion", "tooling up",
    )
    if any(k in name_low for k in growth_kw):
        return "Growth"
    economy_kw = ("mining", "output", "gathering", "coal", "iron")
    if any(k in name_low for k in economy_kw):
        return "Economy"
    return "Battle"


def _discover_section_links(
    soup: BeautifulSoup,
    path_segment: str,
    section_url: str,
    max_len: int | None = None,
) -> list[tuple[str, str]]:
    """Collect unique (label, href) links belonging to a wiki section path."""
    links: list[tuple[str, str]] = []
    for anchor in soup.find_all("a", href=True):
        raw_href = anchor.get("href")
        if not isinstance(raw_href, str):
            continue
        href = raw_href
        if path_segment not in href or href == section_url or href.endswith(path_segment):
            continue
        label = anchor.get_text(strip=True)
        if not label or (max_len is not None and len(label) >= max_len):
            continue
        pair = (label, href)
        if pair not in links:
            links.append(pair)
    return links


def _fetch_pages_parallel(urls: list[str], use_cache: bool, max_workers: int) -> dict[str, str]:
    """Fetch a collection of URLs concurrently and map url -> html."""
    results: dict[str, str] = {}
    unique_urls = list(dict.fromkeys(urls))
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        futures = {executor.submit(fetch_url, u, use_cache): u for u in unique_urls}
        for future in as_completed(futures):
            url, html = future.result()
            results[url] = html
    return results


def _extract_header_resources(header_row) -> list[str]:
    """Extract ordered resource names from icon images inside a table header row."""
    resources: list[str] = []
    for cell in header_row.find_all(["th", "td"]):
        for img in cell.find_all("img"):
            rname = identify_resource(img)
            if rname and rname not in resources:
                resources.append(rname)
    return resources


def _parse_research_row(tr, resources: list[str]) -> dict[str, Any] | None:
    """Parse one research level cost row from a card HTML table."""
    tds = tr.find_all(["td", "th"])
    if len(tds) < 2:
        return None
    level = clean_num(tds[0].get_text(strip=True))
    cost_cell = next((td for td in tds[1:] if td.find("img")), None)
    costs: dict[str, int | float] = {}
    if cost_cell:
        span_vals = [clean_num(s.get_text(strip=True)) for s in cost_cell.find_all("span") if s.get_text(strip=True)]
        costs = {rname: span_vals[i] for i, rname in enumerate(resources) if i < len(span_vals)}
    return {"level": level, "costs": costs}


def _parse_research_card_html(html: str) -> dict[str, Any] | None:
    """Parse a research card page's first table into resources and level rows."""
    if not html:
        return None
    table = BeautifulSoup(html, "html.parser").find("table")
    if not table:
        return None
    header_row = table.find("tr")
    if not header_row:
        return None
    resources = _extract_header_resources(header_row)
    rows = [
        parsed
        for tr in table.find_all("tr")[1:]
        if (parsed := _parse_research_row(tr, resources)) is not None
    ]
    return {"resources": resources, "rows": rows}


def _tier_sort_key(tier_label: str) -> int:
    match = re.search(r"\d+", tier_label)
    return int(match.group(0)) if match else 99


def _group_research_structure(
    discovered_cards: list[tuple[str, str]],
    parsed_cards: dict[str, dict[str, Any]],
) -> dict[str, list[dict[str, Any]]]:
    """Group parsed research cards into ordered trees and tiers."""
    structure: dict[str, list[dict[str, Any]]] = {name: [] for name in _TREE_NAMES}
    tree_buckets: dict[str, list[tuple[str, str, str]]] = {name: [] for name in _TREE_NAMES}
    for name, href in discovered_cards:
        if href in parsed_cards:
            tree_name = classify_research_tree(name, href)
            tier_name = extract_tier_from_card_name(name)
            tree_buckets[tree_name].append((name, href, tier_name))

    for tree_name, cards in tree_buckets.items():
        tier_dict: dict[str, list[tuple[str, str]]] = {}
        for cname, chref, ctier in cards:
            tier_dict.setdefault(ctier, []).append((cname, chref))
        for tier_title in sorted(tier_dict, key=_tier_sort_key):
            structure[tree_name].append({"tier_title": tier_title, "cards": tier_dict[tier_title]})
    return structure


def scrape_research(use_cache: bool = True) -> tuple[dict[str, list[dict[str, Any]]], dict[str, dict[str, Any]]]:
    """Dynamically discover and scrape all Research Technology Cards from the wiki."""
    print("  -> Scraping Technology Trees & Cards (Dynamic Discovery)...")
    _, research_html = fetch_url(SECTION_URLS["research"], use_cache=use_cache)
    soup = BeautifulSoup(research_html, "html.parser")

    discovered_cards = _discover_section_links(soup, "/research/", SECTION_URLS["research"], max_len=60)
    print(f"     Discovered {len(discovered_cards)} total research card links dynamically.")

    card_htmls = _fetch_pages_parallel([c[1] for c in discovered_cards], use_cache, max_workers=25)
    parsed_cards = {
        url: parsed
        for url, html in card_htmls.items()
        if (parsed := _parse_research_card_html(html)) is not None
    }
    structure = _group_research_structure(discovered_cards, parsed_cards)
    return structure, parsed_cards


def _parse_building_row(tr, resources: list[str]) -> dict[str, Any] | None:
    """Parse one building level row from a building HTML table."""
    cells = tr.find_all(["td", "th"])
    tds = [td.get_text(strip=True) for td in cells]
    if len(tds) < 4:
        return None
    cost_td = cells[2]
    spans = [clean_num(s.get_text(strip=True)) for s in cost_td.find_all("span")]
    costs = {rname: spans[i] for i, rname in enumerate(resources) if i < len(spans)}
    return {
        "level": tds[0],
        "prereq": tds[1],
        "costs": costs,
        "time": tds[3],
        "power": clean_num(tds[4] if len(tds) > 4 else 0),
    }


def _parse_building_html(bname: str, url: str, html: str | None) -> dict[str, Any] | None:
    """Parse one building page HTML into structured upgrade rows."""
    if not html:
        return None
    table = BeautifulSoup(html, "html.parser").find("table")
    if not table:
        return None
    header_row = table.find("tr")
    if not header_row:
        return None
    resources = _extract_header_resources(header_row)
    rows = [
        parsed
        for tr in table.find_all("tr")[1:]
        if (parsed := _parse_building_row(tr, resources)) is not None
    ]
    if not rows:
        return None
    return {"name": bname, "url": url, "resources": resources, "rows": rows}


def scrape_buildings(use_cache: bool = True) -> list[dict[str, Any]]:
    """Dynamically discover and scrape all building construction tables."""
    print("  -> Scraping Buildings & City Construction Data (Dynamic Discovery)...")
    _, html = fetch_url(SECTION_URLS["buildings"], use_cache=use_cache)
    soup = BeautifulSoup(html, "html.parser")

    building_links = _discover_section_links(soup, "/buildings/", SECTION_URLS["buildings"], max_len=50)
    print(f"     Discovered {len(building_links)} building pages dynamically.")

    bld_htmls = _fetch_pages_parallel([u for _, u in building_links], use_cache, max_workers=15)
    buildings_data = [
        parsed
        for bname, url in building_links
        if (parsed := _parse_building_html(bname, url, bld_htmls.get(url))) is not None
    ]
    return buildings_data


def _parse_chief_gear_table(table) -> list[dict[str, Any]]:
    """Parse Chief Gear upgrade rows from the first Chief Gear table."""
    rows: list[dict[str, Any]] = []
    for tr in table.find_all("tr")[1:]:
        cells = tr.find_all(["td", "th"])
        tds = [td.get_text(strip=True) for td in cells]
        if len(tds) < 6:
            continue
        spans = [clean_num(s.get_text(strip=True)) for s in cells[3].find_all("span")]
        rows.append({
            "tier": tds[0],
            "stars": tds[1],
            "stage": tds[2],
            "alloy": spans[0] if len(spans) > 0 else 0,
            "cloth": spans[1] if len(spans) > 1 else 0,
            "plans": spans[2] if len(spans) > 2 else 0,
            "capacity": clean_num(tds[4]),
            "stat": tds[5],
            "power": clean_num(tds[6] if len(tds) > 6 else 0),
        })
    return rows


def _parse_chief_charms_table(table) -> list[dict[str, Any]]:
    """Parse Chief Charms upgrade rows from the second Chief Gear table."""
    rows: list[dict[str, Any]] = []
    for tr in table.find_all("tr")[1:]:
        cells = tr.find_all(["td", "th"])
        tds = [td.get_text(strip=True) for td in cells]
        if len(tds) < 5:
            continue
        spans = [clean_num(s.get_text(strip=True)) for s in cells[2].find_all("span")]
        rows.append({
            "level": tds[0],
            "stage": tds[1],
            "guides": spans[0] if len(spans) > 0 else 0,
            "designs": spans[1] if len(spans) > 1 else 0,
            "stat": tds[3],
            "power": clean_num(tds[4]),
        })
    return rows


def _parse_hero_mastery_table(table) -> list[dict[str, Any]]:
    """Parse Hero Gear Mastery upgrade rows from the Hero Gear page table."""
    rows: list[dict[str, Any]] = []
    for tr in table.find_all("tr")[1:]:
        tds = [td.get_text(strip=True) for td in tr.find_all(["td", "th"])]
        if len(tds) < 4:
            continue
        rows.append({
            "level": tds[0],
            "stage": tds[1],
            "essence_stones": clean_num(tds[2]),
            "stats": tds[3],
        })
    return rows


def scrape_gears(use_cache: bool = True) -> dict[str, list[dict[str, Any]]]:
    """Scrape Chief Gear tiers, Chief Charms upgrades, and Hero Gear Mastery requirements."""
    print("  -> Scraping Chief Gear, Charms & Hero Gear...")
    _, cg_html = fetch_url(SECTION_URLS["chief_gear"], use_cache=use_cache)
    cg_tables = BeautifulSoup(cg_html, "html.parser").find_all("table")
    chief_gear_rows = _parse_chief_gear_table(cg_tables[0]) if len(cg_tables) >= 1 else []
    chief_charms_rows = _parse_chief_charms_table(cg_tables[1]) if len(cg_tables) >= 2 else []

    _, hg_html = fetch_url(SECTION_URLS["hero_gear"], use_cache=use_cache)
    hg_tables = BeautifulSoup(hg_html, "html.parser").find_all("table")
    hero_mastery_rows = _parse_hero_mastery_table(hg_tables[0]) if len(hg_tables) >= 1 else []

    return {
        "chief_gear": chief_gear_rows,
        "chief_charms": chief_charms_rows,
        "hero_mastery": hero_mastery_rows,
    }


def _parse_hero_page(name: str, url: str, html: str | None) -> dict[str, str] | None:
    """Parse hero rarity, troop type, and generation from a hero wiki page."""
    if not html:
        return None
    full_text = BeautifulSoup(html, "html.parser").get_text(" ", strip=True)
    if "SSR" in full_text or "Mythic" in full_text:
        rarity = "SSR"
    elif "Epic" in full_text or "SR" in full_text:
        rarity = "SR"
    else:
        rarity = "Rare"

    if "Infantry" in full_text:
        troop_type = "Infantry"
    elif "Lancer" in full_text:
        troop_type = "Lancer"
    elif "Marksman" in full_text:
        troop_type = "Marksman"
    else:
        troop_type = "General"

    gen_match = re.search(r"Generation\s*(\d+)", full_text, re.IGNORECASE)
    gen = f"Gen {gen_match.group(1)}" if gen_match else ("Gen 1" if rarity == "SSR" else "Base")
    return {"name": name, "rarity": rarity, "troop_type": troop_type, "generation": gen, "url": url}


def scrape_heroes(use_cache: bool = True) -> list[dict[str, str]]:
    """Dynamically discover and scrape all available heroes."""
    print("  -> Scraping Heroes Roster (Dynamic Discovery)...")
    _, html = fetch_url(SECTION_URLS["heroes"], use_cache=use_cache)
    hero_links = _discover_section_links(BeautifulSoup(html, "html.parser"), "/heroes/", SECTION_URLS["heroes"])
    print(f"     Discovered {len(hero_links)} heroes dynamically.")

    hero_htmls = _fetch_pages_parallel([u for _, u in hero_links], use_cache, max_workers=15)
    return [
        parsed
        for name, url in hero_links
        if (parsed := _parse_hero_page(name, url, hero_htmls.get(url))) is not None
    ]


def _parse_pet_html(pname: str, url: str, html: str | None) -> dict[str, Any] | None:
    """Parse one pet/beast upgrade table from its wiki page."""
    if not html:
        return None
    table = BeautifulSoup(html, "html.parser").find("table")
    if not table:
        return None
    rows: list[dict[str, Any]] = []
    for tr in table.find_all("tr")[1:]:
        tds = [td.get_text(strip=True) for td in tr.find_all(["td", "th"])]
        if len(tds) < 4:
            continue
        rows.append({
            "level": clean_num(tds[0]),
            "pet_food": clean_num(tds[1]),
            "advancement": clean_num(tds[2]),
            "buff": tds[3],
            "power": clean_num(tds[4] if len(tds) > 4 else 0),
        })
    return {"name": pname, "url": url, "rows": rows} if rows else None


def scrape_pets(use_cache: bool = True) -> list[dict[str, Any]]:
    """Dynamically discover and scrape all beasts and pets."""
    print("  -> Scraping Pets & Beasts Data (Dynamic Discovery)...")
    _, html = fetch_url(SECTION_URLS["pets"], use_cache=use_cache)
    pet_links = _discover_section_links(BeautifulSoup(html, "html.parser"), "/pets/", SECTION_URLS["pets"])
    print(f"     Discovered {len(pet_links)} beasts dynamically.")

    pet_htmls = _fetch_pages_parallel([u for _, u in pet_links], use_cache, max_workers=10)
    return [
        parsed
        for pname, url in pet_links
        if (parsed := _parse_pet_html(pname, url, pet_htmls.get(url))) is not None
    ]


def _classify_item_category(name_low: str) -> str:
    """Assign an item category using keyword rules."""
    for category, keywords in _ITEM_CATEGORY_RULES:
        if any(k in name_low for k in keywords):
            return category
    return "Material"


def _parse_item_element(item_div, seen_names: set[str]) -> dict[str, str] | None:
    """Parse one item DOM element into a normalized item dictionary."""
    name = item_div.get_text(strip=True)
    if not name or len(name) >= 60 or name in seen_names:
        return None
    seen_names.add(name)
    img = item_div.find("img")
    img_src = img.get("src", "").split("/")[-1] if img else ""
    return {
        "name": name,
        "category": _classify_item_category(name.lower()),
        "icon": img_src,
    }


def scrape_items(use_cache: bool = True) -> list[dict[str, str]]:
    """Dynamically discover all game items from the items catalog."""
    print("  -> Scraping Game Items Catalog (Dynamic Discovery)...")
    _, html = fetch_url(SECTION_URLS["items"], use_cache=use_cache)
    soup = BeautifulSoup(html, "html.parser")
    seen_names: set[str] = set()
    elements = soup.find_all(["div", "tr", "li"], class_=lambda c: c and "item" in str(c).lower())
    return [
        item
        for el in elements
        if (item := _parse_item_element(el, seen_names)) is not None
    ]


def _classify_event_category(name_low: str) -> str:
    """Assign an event category from its lowercase display name."""
    if any(k in name_low for k in ("sunfire", "foundry", "canyon", "castle", "power")):
        return "Castle & PvP"
    if "alliance" in name_low:
        return "Alliance"
    return "Regular / Milestone"


def scrape_events(use_cache: bool = True) -> list[dict[str, str]]:
    """Dynamically discover all in-game events from the events directory."""
    print("  -> Scraping Game Events Directory (Dynamic Discovery)...")
    _, html = fetch_url(SECTION_URLS["events"], use_cache=use_cache)
    event_links = _discover_section_links(BeautifulSoup(html, "html.parser"), "/events/", SECTION_URLS["events"], 60)
    seen_names: set[str] = set()
    events: list[dict[str, str]] = []
    for ename, url in event_links:
        if ename in seen_names:
            continue
        seen_names.add(ename)
        events.append({"name": ename, "category": _classify_event_category(ename.lower()), "url": url})
    return events


def scrape_all(use_cache: bool = True) -> dict[str, Any]:
    """Execute full dynamic parallel extraction across all game systems."""
    safe_print("\n🌐 Starting Full Dynamic Whiteout Survival Wiki Extraction...")
    res_structure, parsed_cards = scrape_research(use_cache=use_cache)
    buildings = scrape_buildings(use_cache=use_cache)
    gears = scrape_gears(use_cache=use_cache)
    heroes = scrape_heroes(use_cache=use_cache)
    pets = scrape_pets(use_cache=use_cache)
    items = scrape_items(use_cache=use_cache)
    events = scrape_events(use_cache=use_cache)

    safe_print("✅ Dynamic Wiki Scraping Completed Successfully!\n")
    return {
        "research_structure": res_structure,
        "parsed_cards": parsed_cards,
        "buildings": buildings,
        "gears": gears,
        "heroes": heroes,
        "pets": pets,
        "items": items,
        "events": events,
    }
