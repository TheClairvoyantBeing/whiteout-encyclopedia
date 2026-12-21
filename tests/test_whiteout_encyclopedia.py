"""Automated Test Suite for Whiteout Survival Encyclopedia.

Verifies Excel workbook package structure, 17-sheet schema integrity,
master game dataset JSON validity, and interactive dashboard asset completeness.
"""

import json
import os
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

REPO_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
if REPO_ROOT not in sys.path:
    sys.path.insert(0, REPO_ROOT)

from src import config as src_config
from src import dataset_exporter, excel_builder, scraper, validator

EXPECTED_SHEETS = [
    'Home', 'Battle', 'Growth', 'Economy', 'T11 Infantry', 'T11 Marksman',
    'T11 Lancer', 'T12 Infantry', 'T12 Marksman', 'T12 Lancer',
    'Buildings', 'Chief Gear & Charms', 'Hero Gear', 'Heroes',
    'Pets', 'Items Database', 'Events Guide'
]


class TestWhiteoutEncyclopedia(unittest.TestCase):
    """Tests the integrity of the encyclopedia assets, datasets, and sheets."""

    def test_excel_workbook_structure_and_sheets(self):
        """Verify Whiteout Survival.xlsx contains all 17 expected sheets in order."""
        xlsx_path = os.path.join(REPO_ROOT, "Whiteout Survival.xlsx")
        self.assertTrue(os.path.exists(xlsx_path), "Whiteout Survival.xlsx must exist")

        with zipfile.ZipFile(xlsx_path, "r") as z:
            namelist = z.namelist()
            self.assertIn("xl/workbook.xml", namelist)

            xml_content = z.read("xl/workbook.xml")
            root = ET.fromstring(xml_content)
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

        with open(json_path, "r", encoding="utf-8") as f:
            data = json.load(f)

        self.assertIsInstance(data, dict)
        # Check that core domains have items
        for key in ["research", "heroes", "buildings"]:
            if key in data:
                self.assertGreater(len(data[key]), 0, f"Domain {key} should have items")

    def test_dashboard_web_assets(self):
        """Verify web dashboard HTML, JS, CSS, and data.js assets are present."""
        dashboard_dir = os.path.join(REPO_ROOT, "dashboard")
        required_files = ["index.html", "app.js", "style.css", "data.js"]

        for filename in required_files:
            filepath = os.path.join(dashboard_dir, filename)
            self.assertTrue(os.path.exists(filepath), f"Missing {filename}")
            self.assertGreater(os.path.getsize(filepath), 100)

    def test_dashboard_html_structure(self):
        """Verify dashboard index.html contains necessary meta and container tags."""
        html_path = os.path.join(REPO_ROOT, "dashboard", "index.html")
        with open(html_path, "r", encoding="utf-8") as f:
            content = f.read()

        self.assertIn("<!DOCTYPE html>", content)
        self.assertIn("viewport", content)
        self.assertIn("data.js", content)
        self.assertIn("app.js", content)

    def test_scraper_configuration_module(self):
        """Verify src.config exposes expected endpoints and categories."""
        self.assertTrue(hasattr(src_config, "WIKI_BASE_URL"))
        self.assertTrue(hasattr(src_config, "SECTION_URLS"))
        self.assertTrue(src_config.WIKI_BASE_URL.startswith("https://"))

    def test_scraper_helpers_offline(self):
        """Verify src.scraper pure parsing helpers work without network calls."""
        self.assertEqual(scraper.clean_num("1,250+"), 1250)
        self.assertEqual(scraper.clean_num("12.5%"), 12.5)
        self.assertEqual(scraper.clean_num(""), 0)
        self.assertEqual(scraper.extract_tier_from_card_name("Battle Tactics III"), "Tier 3")

    def test_excel_builder_and_dataset_exporter_roundtrip(self):
        """Verify build_excel_workbook and export_dashboard_datasets work end-to-end on synthetic data."""
        sample_data = {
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

        with tempfile.TemporaryDirectory() as tmpdir:
            xlsx_out = os.path.join(tmpdir, "test_out.xlsx")
            result_path = excel_builder.build_excel_workbook(sample_data, xlsx_out)
            self.assertEqual(result_path, xlsx_out)
            self.assertTrue(os.path.exists(xlsx_out))

            with zipfile.ZipFile(xlsx_out, "r") as zf:
                root = ET.fromstring(zf.read("xl/workbook.xml"))
                ns = {"ns": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                sheets = [s.attrib["name"] for s in root.find("ns:sheets", ns)]
                self.assertEqual(sheets, EXPECTED_SHEETS)

            # Confirm validator module is importable and runs cleanly on real workbook
            self.assertTrue(validator.validate_workbook(os.path.join(REPO_ROOT, "Whiteout Survival.xlsx")))

            json_path, js_path = dataset_exporter.export_dashboard_datasets(xlsx_out, output_dir=tmpdir)
            with open(json_path, "r", encoding="utf-8") as jf:
                exported = json.load(jf)
            self.assertEqual(len(exported["trees"]), 9)
            self.assertEqual(len(exported["buildings"]), 1)
            self.assertEqual(len(exported["heroes"]), 1)
            self.assertTrue(os.path.exists(js_path))


if __name__ == "__main__":
    unittest.main()
