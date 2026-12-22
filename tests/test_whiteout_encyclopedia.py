"""Automated Test Suite for Whiteout Survival Encyclopedia.

Verifies Excel workbook package structure, 17-sheet schema integrity,
master game dataset JSON/JS synchronization, negative validator checks,
offline HTML fixture scraping, scan-bound overflow guards, and console safety.
"""

from __future__ import annotations

import io
import json
import os
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from unittest import mock

import openpyxl
import requests

REPO_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
if REPO_ROOT not in sys.path:
    sys.path.insert(0, REPO_ROOT)

from src import config as src_config  # noqa: E402
from src import dataset_exporter, excel_builder, scraper, validator  # noqa: E402
from src.utils import safe_print  # noqa: E402

EXPECTED_SHEETS = [
    "Home", "Battle", "Growth", "Economy", "T11 Infantry", "T11 Marksman",
    "T11 Lancer", "T12 Infantry", "T12 Marksman", "T12 Lancer",
    "Buildings", "Chief Gear & Charms", "Hero Gear", "Heroes",
    "Pets", "Items Database", "Events Guide",
]


def _make_sample_scraped_data() -> dict:
    """Build deterministic minimal synthetic scraped data for roundtrip tests."""
    return {
        "research_structure": {
            name: [{
                "tier_title": "Tier 1",
                "cards": [(f"{name} Card", f"/card/{name.lower()}")],
            }]
            for name in excel_builder.TECH_SHEET_NAMES
        },
        "parsed_cards": {
            f"/card/{name.lower()}": {
                "resources": ["Meat", "Wood"],
                "rows": [
                    {"level": 1, "costs": {"Meat": 100, "Wood": 50}},
                    {"level": 2, "costs": {"Meat": 200, "Wood": 100}},
                ],
            }
            for name in excel_builder.TECH_SHEET_NAMES
        },
        "buildings": [{
            "name": "Furnace",
            "resources": ["Meat", "Wood"],
            "rows": [
                {"level": "1", "costs": {"Meat": 500, "Wood": 300}, "prereq": "", "time": "1m", "power": 10},
            ],
        }],
        "gears": {
            "chief_gear": [{
                "tier": "Green", "stars": "1", "stage": "1",
                "alloy": 10, "cloth": 20, "plans": 0, "capacity": 100, "stat": "+1%", "power": 50,
            }],
            "chief_charms": [{
                "level": "1", "stage": "1", "guides": 5, "designs": 2, "stat": "+1%", "power": 25,
            }],
            "hero_mastery": [{
                "level": "1", "stage": "1", "essence_stones": 10, "stats": "+10%",
            }],
        },
        "heroes": [{
            "name": "Molly", "rarity": "SSR", "troop_type": "Lancer",
            "generation": "Gen 1", "url": "https://example.com/molly",
        }],
        "pets": [{
            "name": "Cave Hyena",
            "rows": [{"level": 1, "pet_food": 100, "advancement": 0, "buff": "+1%", "power": 20}],
        }],
        "items": [{"name": "Meat Crate", "category": "Resource", "icon": "meat.png"}],
        "events": [{"name": "Bear Hunt", "category": "Alliance", "url": "https://example.com/bear"}],
    }


class TestWhiteoutEncyclopedia(unittest.TestCase):
    """Tests the integrity of the encyclopedia assets, datasets, and sheets."""

    def test_excel_workbook_structure_and_sheets(self):
        """Verify Whiteout Survival.xlsx contains all 17 expected sheets in order."""
        xlsx_path = os.path.join(REPO_ROOT, "Whiteout Survival.xlsx")
        self.assertTrue(os.path.exists(xlsx_path), "Whiteout Survival.xlsx must exist")

        with zipfile.ZipFile(xlsx_path, "r") as z:
            self.assertIn("xl/workbook.xml", z.namelist())
            root = ET.fromstring(z.read("xl/workbook.xml"))
            ns = {"ns": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            sheets_elem = root.find("ns:sheets", ns)
            self.assertIsNotNone(sheets_elem)
            actual_sheets = [s.attrib["name"] for s in sheets_elem]
            self.assertEqual(len(actual_sheets), 17)
            self.assertEqual(actual_sheets, EXPECTED_SHEETS)

    def test_game_data_json_integrity(self):
        """Verify data/game_data.json loads valid JSON with expected game entities."""
        json_path = os.path.join(REPO_ROOT, "data", "game_data.json")
        self.assertTrue(os.path.exists(json_path), "game_data.json must exist")
        with open(json_path, encoding="utf-8") as f:
            data = json.load(f)
        self.assertIsInstance(data, dict)
        for key in ("trees", "cards", "heroes", "buildings", "items", "events"):
            self.assertIn(key, data)
            self.assertGreater(len(data[key]), 0, f"Domain {key} should have items")

    def test_game_data_json_and_dashboard_js_in_sync(self):
        """Verify data/game_data.json and dashboard/data.js hold identical datasets."""
        json_path = os.path.join(REPO_ROOT, "data", "game_data.json")
        js_path = os.path.join(REPO_ROOT, "dashboard", "data.js")
        with open(json_path, encoding="utf-8") as jf:
            json_data = json.load(jf)
        with open(js_path, encoding="utf-8") as jsf:
            js_text = jsf.read().strip()

        prefix = "window.GAME_DATA = "
        self.assertTrue(js_text.startswith(prefix), "dashboard/data.js must assign window.GAME_DATA")
        self.assertTrue(js_text.endswith(";"), "dashboard/data.js must end with semicolon")
        js_data = json.loads(js_text[len(prefix):-1])
        self.assertEqual(json_data, js_data)

    def test_dashboard_web_assets(self):
        """Verify web dashboard HTML, JS, CSS, and data.js assets are present."""
        dashboard_dir = os.path.join(REPO_ROOT, "dashboard")
        for filename in ("index.html", "app.js", "style.css", "data.js"):
            filepath = os.path.join(dashboard_dir, filename)
            self.assertTrue(os.path.exists(filepath), f"Missing {filename}")
            self.assertGreater(os.path.getsize(filepath), 100)

    def test_dashboard_html_structure_and_a11y(self):
        """Verify dashboard index.html includes meta tags and aria-label chart summaries."""
        html_path = os.path.join(REPO_ROOT, "dashboard", "index.html")
        with open(html_path, encoding="utf-8") as f:
            content = f.read()
        self.assertIn("<!DOCTYPE html>", content)
        self.assertIn("viewport", content)
        self.assertIn("data.js", content)
        self.assertIn("app.js", content)
        self.assertIn('id="resourceDonutChart" role="img" aria-label="', content)
        self.assertIn('id="treeBarChart" role="img" aria-label="', content)

    def test_scraper_configuration_module(self):
        """Verify src.config exposes expected endpoints and categories."""
        self.assertTrue(hasattr(src_config, "WIKI_BASE_URL"))
        self.assertTrue(hasattr(src_config, "SECTION_URLS"))
        self.assertTrue(src_config.WIKI_BASE_URL.startswith("https://"))

    def test_scraper_helpers_offline(self):
        """Verify src.scraper pure parsing helpers work without network calls."""
        self.assertEqual(scraper.clean_num("1,250+"), 1250)
        self.assertEqual(scraper.clean_num("12.5%"), 12.5)
        self.assertEqual(scraper.clean_num("invalid"), 0)
        self.assertEqual(scraper.clean_num(""), 0)
        self.assertEqual(scraper.extract_tier_from_card_name("Battle Tactics III"), "Tier 3")
        self.assertEqual(scraper.classify_research_tree("Exalted Pike", "/research/t12"), "T12 Lancer")
        self.assertEqual(scraper.classify_research_tree("Helios Vision", "/research/t11"), "T11 Marksman")
        self.assertEqual(scraper.classify_research_tree("Command Tactics I", "/research/g"), "Growth")

    def test_scraper_fetch_url_http_error_logs_warning(self):
        """Verify fetch_url handles requests.RequestException and logs a warning."""
        with tempfile.TemporaryDirectory() as tmpdir, mock.patch.object(scraper, "CACHE_DIR", tmpdir):
            mock_session = mock.MagicMock()
            mock_resp = mock.MagicMock()
            mock_resp.raise_for_status.side_effect = requests.HTTPError("500 Server Error")
            mock_session.get.return_value = mock_resp

            with self.assertLogs("src.scraper", level="WARNING") as logs:
                url, html = scraper.fetch_url("https://example.com/fail", use_cache=False, session=mock_session)
            self.assertEqual(url, "https://example.com/fail")
            self.assertEqual(html, "")
            self.assertTrue(any("Failed to fetch" in msg for msg in logs.output))

    def test_scraper_offline_html_fixtures(self):
        """Verify scrape_research, scrape_buildings, scrape_gears, and scrape_items parse HTML fixtures."""
        pages = {
            src_config.SECTION_URLS["research"]: (
                '<a href="/research/battle-tactics-ii/">Battle Tactics II</a>'
            ),
            "/research/battle-tactics-ii/": (
                "<table>"
                '<tr><th>Lv</th><th><img src="item_icon_102.png"></th></tr>'
                '<tr><td>1</td><td><img src="item_icon_102.png"><span>1,000</span></td></tr>'
                "</table>"
            ),
            src_config.SECTION_URLS["buildings"]: '<a href="/buildings/furnace/">Furnace</a>',
            "/buildings/furnace/": (
                "<table>"
                '<tr><th>Lv</th><th>Prereq</th><th><img src="item_icon_103.png"></th><th>Time</th><th>Power</th></tr>'
                "<tr><td>1</td><td>None</td><td><span>250</span></td><td>1m</td><td>100</td></tr>"
                "</table>"
            ),
            src_config.SECTION_URLS["chief_gear"]: (
                "<table><tr><th>T</th></tr>"
                "<tr><td>Green</td><td>1</td><td>1</td><td><span>10</span><span>20</span><span>30</span></td>"
                "<td>100</td><td>+1%</td><td>500</td></tr></table>"
                "<table><tr><th>L</th></tr>"
                "<tr><td>1</td><td>1</td><td><span>5</span><span>2</span></td><td>+2%</td><td>250</td></tr></table>"
            ),
            src_config.SECTION_URLS["hero_gear"]: (
                "<table><tr><th>L</th></tr><tr><td>1</td><td>1</td><td>15</td><td>+10%</td></tr></table>"
            ),
            src_config.SECTION_URLS["items"]: (
                '<div class="item-card"><img src="speed.png">1h Speedup</div>'
                '<div class="item-card"><img src="meat.png">Meat Crate</div>'
            ),
        }

        def fake_fetch(url, use_cache=True, session=None):
            return url, pages.get(url, "")

        with mock.patch.object(scraper, "fetch_url", side_effect=fake_fetch):
            structure, parsed_cards = scraper.scrape_research(use_cache=False)
            self.assertIn("/research/battle-tactics-ii/", parsed_cards)
            self.assertEqual(parsed_cards["/research/battle-tactics-ii/"]["rows"][0]["costs"]["Meat"], 1000)
            self.assertEqual(structure["Battle"][0]["tier_title"], "Tier 2")

            buildings = scraper.scrape_buildings(use_cache=False)
            self.assertEqual(len(buildings), 1)
            self.assertEqual(buildings[0]["rows"][0]["costs"]["Wood"], 250)

            gears = scraper.scrape_gears(use_cache=False)
            self.assertEqual(gears["chief_gear"][0]["plans"], 30)
            self.assertEqual(gears["chief_charms"][0]["designs"], 2)
            self.assertEqual(gears["hero_mastery"][0]["essence_stones"], 15)

            items = scraper.scrape_items(use_cache=False)
            self.assertEqual(len(items), 2)
            self.assertEqual(items[0]["category"], "Speedup")
            self.assertEqual(items[1]["category"], "Resource")

    def test_validator_rejects_ref_error_and_missing_sheet(self):
        """Verify validate_workbook returns False on #REF! formulas and missing sheets."""
        with tempfile.TemporaryDirectory() as tmpdir:
            bad_path = os.path.join(tmpdir, "bad_ref.xlsx")
            wb = openpyxl.load_workbook(os.path.join(REPO_ROOT, "Whiteout Survival.xlsx"))
            wb["Home"]["E13"] = "=#REF!+1"
            wb.save(bad_path)
            self.assertFalse(validator.validate_workbook(bad_path))

            missing_path = os.path.join(tmpdir, "missing_sheet.xlsx")
            wb2 = openpyxl.load_workbook(os.path.join(REPO_ROOT, "Whiteout Survival.xlsx"))
            del wb2["Events Guide"]
            wb2.save(missing_path)
            self.assertFalse(validator.validate_workbook(missing_path))

            broken_sheet_ref = os.path.join(tmpdir, "broken_ref.xlsx")
            wb3 = openpyxl.load_workbook(os.path.join(REPO_ROOT, "Whiteout Survival.xlsx"))
            wb3["Home"]["E13"] = "=SUM('NoSuchSheet'!A1:A5)"
            wb3.save(broken_sheet_ref)
            self.assertFalse(validator.validate_workbook(broken_sheet_ref))

    def test_dataset_exporter_max_scan_guards(self):
        """Verify MAX_SCAN_ROWS and MAX_SCAN_COLS raise ValueError on runaway loops."""
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Battle"
        ws.cell(1, 2, "Runaway Card")
        ws.cell(2, 2, "Sl. No")
        for col in range(3, 12):
            ws.cell(2, col, f"Res{col}")
        for row in range(3, 15):
            ws.cell(row, 2, row - 2)

        with mock.patch.object(dataset_exporter, "MAX_SCAN_COLS", 4):
            with self.assertRaises(ValueError):
                dataset_exporter._extract_card_block(ws, "Battle", "Tier 1", 2, 2)

        ws_rows = wb.create_sheet("RowsOnly")
        ws_rows.cell(1, 2, "Many Rows Card")
        ws_rows.cell(2, 2, "Sl. No")
        ws_rows.cell(2, 3, "Meat")
        for row in range(3, 25):
            ws_rows.cell(row, 2, row - 2)
            ws_rows.cell(row, 3, 10)

        with mock.patch.object(dataset_exporter, "MAX_SCAN_ROWS", 5):
            with self.assertRaises(ValueError):
                dataset_exporter._extract_card_block(ws_rows, "RowsOnly", "Tier 1", 2, 2)

    def test_safe_print_cp1252_fallback(self):
        """Verify safe_print handles unencodable emoji on cp1252 stdout without raising."""
        buf = io.BytesIO()
        cp1252_stream = io.TextIOWrapper(buf, encoding="cp1252", errors="strict")
        with mock.patch.object(sys, "stdout", cp1252_stream):
            safe_print("Status: \u2744\ufe0f ok")
        cp1252_stream.flush()
        output = buf.getvalue().decode("cp1252")
        self.assertIn("Status:", output)
        self.assertIn("ok", output)

    def test_excel_builder_and_dataset_exporter_roundtrip(self):
        """Verify build_excel_workbook and export_dashboard_datasets work end-to-end on synthetic data."""
        sample_data = _make_sample_scraped_data()
        with tempfile.TemporaryDirectory() as tmpdir:
            xlsx_out = os.path.join(tmpdir, "test_out.xlsx")
            self.assertEqual(excel_builder.build_excel_workbook(sample_data, xlsx_out), xlsx_out)
            self.assertTrue(os.path.exists(xlsx_out))

            with zipfile.ZipFile(xlsx_out, "r") as zf:
                root = ET.fromstring(zf.read("xl/workbook.xml"))
                ns = {"ns": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                sheets = [s.attrib["name"] for s in root.find("ns:sheets", ns)]
                self.assertEqual(sheets, EXPECTED_SHEETS)

            self.assertTrue(validator.validate_workbook(os.path.join(REPO_ROOT, "Whiteout Survival.xlsx")))

            json_path, js_path = dataset_exporter.export_dashboard_datasets(xlsx_out, output_dir=tmpdir)
            with open(json_path, encoding="utf-8") as jf:
                exported = json.load(jf)
            self.assertEqual(len(exported["trees"]), 9)
            self.assertEqual(len(exported["buildings"]), 1)
            self.assertEqual(len(exported["heroes"]), 1)
            self.assertTrue(os.path.exists(js_path))


if __name__ == "__main__":
    unittest.main()
