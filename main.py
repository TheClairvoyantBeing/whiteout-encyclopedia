"""
===============================================================================
Whiteout Survival Master Automation Pipeline CLI
===============================================================================
This is the primary entry point for the Whiteout Survival automation project.
It coordinates the scraping of game data, creation of the 17-sheet Excel workbook,
14-point integrity validation, JSON/JS dataset export, and launches the
Power BI style interactive web dashboard.

Usage:
  python main.py                # Run full pipeline (Scrape -> Excel -> Validate -> Export)
  python main.py --all          # Explicit full pipeline run
  python main.py --excel        # Generate Excel workbook only
  python main.py --validate     # Run 14-point validation on existing workbook
  python main.py --export       # Re-export JSON and JS dashboard bundles
  python main.py --dashboard    # Launch local web dashboard (http://localhost:8080)
  python main.py --clean-cache  # Clear cache to force fresh web scrape
  python main.py --clean-all    # Clean all generated files and reset repository
===============================================================================
"""

import os
import sys
import time
import shutil
import argparse
import http.server
import socketserver
import webbrowser

# Configure standard output to use UTF-8 on Windows command lines
sys.stdout.reconfigure(encoding='utf-8')

# Ensure src/ is importable
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from src.scraper import scrape_all
from src.excel_builder import build_excel_workbook
from src.validator import validate_workbook
from src.dataset_exporter import export_dashboard_datasets



def _safe_print(msg: str) -> None:
    """Print Unicode text safely even on non-UTF-8 Windows consoles."""
    try:
        print(msg)
    except UnicodeEncodeError:
        enc = getattr(__import__("sys").stdout, "encoding", None) or "ascii"
        print(msg.encode(enc, errors="replace").decode(enc, errors="replace"))

def run_full_pipeline(output_file: str = "Whiteout Survival.xlsx", use_cache: bool = True):
    """
    Executes the complete end-to-end automation workflow with timing diagnostics.
    
    Stages:
      1. Web Scraping & Normalization (uses cached HTML if present)
      2. Excel Generation (17 worksheets, side-by-side tables, formulas)
      3. 14-Point Validation (formula integrity, range check, broken links)
      4. Dataset Export (data/game_data.json and dashboard/data.js)
    """
    total_start_time = time.time()

    print("=" * 80)
    _safe_print("❄️  WHITEOUT SURVIVAL — MASTER ENCYCLOPEDIA & DASHBOARD GENERATOR")
    print("=" * 80)
    _safe_print("⏱️  Estimated Time: ~15-25s on first scrape (uncached), ~3-5s on cached run.")

    # ---------------------------------------------------------
    # STEP 1: Scrape Wiki Data
    # ---------------------------------------------------------
    t0 = time.time()
    print("\n[STEP 1/4] Web Scraping All Game Systems...")
    scraped_data = scrape_all(use_cache=use_cache)
    scrape_duration = time.time() - t0
    _safe_print(f"⏱️  Scraping completed in: {scrape_duration:.2f} seconds.")

    # ---------------------------------------------------------
    # STEP 2: Build Master Excel Workbook (17 Sheets)
    # ---------------------------------------------------------
    t0 = time.time()
    print("\n[STEP 2/4] Generating Excel Workbook (17 Sheets with Dynamic Formulas)...")
    excel_path = build_excel_workbook(scraped_data, output_file)
    excel_duration = time.time() - t0
    _safe_print(f"⏱️  Excel Generation completed in: {excel_duration:.2f} seconds.")

    # ---------------------------------------------------------
    # STEP 3: Run 14-Point Integrity Validation
    # ---------------------------------------------------------
    t0 = time.time()
    print("\n[STEP 3/4] Validating Formulas, Cross-References & Integrity...")
    is_valid = validate_workbook(excel_path)
    val_duration = time.time() - t0
    _safe_print(f"⏱️  Validation completed in: {val_duration:.2f} seconds.")

    if not is_valid:
        _safe_print("⚠️ Warning: Validation detected some issues. Please review output above.")

    # ---------------------------------------------------------
    # STEP 4: Export Datasets for Web Dashboard
    # ---------------------------------------------------------
    t0 = time.time()
    print("\n[STEP 4/4] Exporting Datasets for Interactive Web Dashboard...")
    export_dashboard_datasets(excel_path)
    export_duration = time.time() - t0
    _safe_print(f"⏱️  Dataset Export completed in: {export_duration:.2f} seconds.")

    total_duration = time.time() - total_start_time

    # ---------------------------------------------------------
    # Final Completion Summary
    # ---------------------------------------------------------
    print("\n" + "=" * 80)
    _safe_print(f"🎉 ALL STEPS COMPLETED IN {total_duration:.2f} SECONDS!")
    _safe_print(f"  📁 Excel Encyclopedia : '{excel_path}'")
    _safe_print(f"  🌐 Web Dashboard      : 'dashboard/index.html'")
    _safe_print(f"  📦 JSON Data Store    : 'data/game_data.json'")
    print("=" * 80)
    _safe_print("\n💡 TIP: Run 'python main.py --dashboard' to open the interactive UI in your browser.")

def serve_dashboard(port: int = 8080):
    """Launches a local HTTP static server to view the Power BI style dashboard."""
    dashboard_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'dashboard')
    if not os.path.exists(dashboard_dir):
        print("Error: 'dashboard' directory not found! Run 'python main.py --export' first.")
        return

    os.chdir(dashboard_dir)
    handler = http.server.SimpleHTTPRequestHandler
    with socketserver.TCPServer(("", port), handler) as httpd:
        url = f"http://localhost:{port}"
        _safe_print(f"\n🚀 Power BI Dashboard running at: {url}")
        print("Press Ctrl+C to stop the server.\n")
        webbrowser.open(url)
        try:
            httpd.serve_forever()
        except KeyboardInterrupt:
            _safe_print("\n🛑 Server stopped.")

def clear_cache():
    """Clears local HTML cache files to force a completely fresh scrape."""
    cache_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'data', 'cache')
    if os.path.exists(cache_dir):
        shutil.rmtree(cache_dir)
        _safe_print(f"🧹 Cache cleared: '{cache_dir}'")
    else:
        print("Cache is already empty.")

def clean_all_generated(excel_path="Whiteout Survival.xlsx"):
    """Deletes all generated spreadsheets, JSON stores, and caches to reset to clean state."""
    _safe_print("🧹 Cleaning all generated files and caches...")
    files_to_remove = [
        excel_path,
        os.path.join('data', 'game_data.json'),
        os.path.join('dashboard', 'data.js')
    ]
    dirs_to_remove = [
        os.path.join('data', 'cache'),
        '__pycache__',
        os.path.join('src', '__pycache__')
    ]

    for f in files_to_remove:
        if os.path.exists(f):
            os.remove(f)
            print(f"  -> Removed: {f}")

    for d in dirs_to_remove:
        if os.path.exists(d):
            shutil.rmtree(d)
            print(f"  -> Removed directory: {d}")

    _safe_print("✅ Repository reset to clean initial state.")

def main():
    parser = argparse.ArgumentParser(
        description="Whiteout Survival Master Automation & Encyclopedia Pipeline",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python main.py                # Run full end-to-end pipeline
  python main.py --excel        # Generate Excel spreadsheet only
  python main.py --validate     # Audit formula and sheet integrity
  python main.py --dashboard    # Start live web dashboard
  python main.py --clean-cache  # Clear cache and force re-scrape
  python main.py --clean-all    # Clean all generated artifacts & reset
        """
    )
    parser.add_argument('--all', action='store_true', help="Run full pipeline (Scrape -> Excel -> Validate -> Export)")
    parser.add_argument('--excel', action='store_true', help="Scrape and generate Whiteout Survival.xlsx only")
    parser.add_argument('--validate', action='store_true', help="Validate existing Whiteout Survival.xlsx")
    parser.add_argument('--export', action='store_true', help="Export JSON/JS dashboard data from Excel")
    parser.add_argument('--dashboard', action='store_true', help="Launch local web server for interactive dashboard")
    parser.add_argument('--port', type=int, default=8080, help="Port for dashboard server (default: 8080)")
    parser.add_argument('--clean-cache', action='store_true', help="Clear local scraper cache")
    parser.add_argument('--clean-all', '--clean', action='store_true', help="Clean all generated Excel, JSON, and cache files")
    parser.add_argument('--output', type=str, default="Whiteout Survival.xlsx", help="Output Excel file name")

    args = parser.parse_args()

    if args.clean_all:
        clean_all_generated(args.output)
        return

    if args.clean_cache:
        clear_cache()
        return

    if args.dashboard:
        serve_dashboard(args.port)
        return

    if args.validate:
        validate_workbook(args.output)
        return

    if args.export:
        export_dashboard_datasets(args.output)
        return

    if args.excel:
        scraped_data = scrape_all()
        build_excel_workbook(scraped_data, args.output)
        validate_workbook(args.output)
        return

    # Default action: run full automated pipeline
    run_full_pipeline(args.output)

if __name__ == "__main__":
    main()
