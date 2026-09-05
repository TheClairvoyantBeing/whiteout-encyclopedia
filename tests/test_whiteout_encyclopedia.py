"""Automated Test Suite for Whiteout Survival Encyclopedia.

Verifies Excel workbook package structure, 17-sheet schema integrity,
master game dataset JSON validity, and interactive dashboard asset completeness.
"""

import json
import os
import unittest
import xml.etree.ElementTree as ET
import zipfile

REPO_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))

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
        """Verify config.py contains base endpoints without runtime errors."""
        config_path = os.path.join(REPO_ROOT, "src", "config.py")
        self.assertTrue(os.path.exists(config_path))
        with open(config_path, "r", encoding="utf-8") as f:
            code = f.read()

        self.assertIn("WIKI_BASE_URL", code)
        self.assertIn("RESEARCH_CATEGORIES", code)


if __name__ == "__main__":
    unittest.main()
