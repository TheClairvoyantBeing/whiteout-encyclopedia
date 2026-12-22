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

from __future__ import annotations

import argparse
import http.server
import os
import shutil
import socketserver
import sys
import time
import webbrowser
from collections.abc import Callable
from typing import Any

# Ensure src/ is importable
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from src.dataset_exporter import export_dashboard_datasets  # noqa: E402
from src.excel_builder import build_excel_workbook  # noqa: E402
from src.scraper import scrape_all  # noqa: E402
from src.utils import safe_print  # noqa: E402
from src.validator import validate_workbook  # noqa: E402


def _run_stage(step_label: str, stage_name: str, fn: Callable[..., Any], *args: Any, **kwargs: Any) -> Any:
    """Execute one timed pipeline stage and return its result."""
    t0 = time.time()
    print(f"\n[{step_label}] {stage_name}...")
    result = fn(*args, **kwargs)
    duration = time.time() - t0
    safe_print(f"⏱️  {stage_name} completed in: {duration:.2f} seconds.")
    return result


def run_full_pipeline(output_file: str = "Whiteout Survival.xlsx", use_cache: bool = True) -> None:
    """Execute the complete end-to-end automation workflow with timing diagnostics.

    Stages:
      1. Web Scraping & Normalization (uses cached HTML if present)
      2. Excel Generation (17 worksheets, side-by-side tables, formulas)
      3. 14-Point Validation (formula integrity, range check, broken links)
      4. Dataset Export (data/game_data.json and dashboard/data.js)
    """
    total_start_time = time.time()

    print("=" * 80)
    safe_print("❄️  WHITEOUT SURVIVAL — MASTER ENCYCLOPEDIA & DASHBOARD GENERATOR")
    print("=" * 80)
    safe_print("⏱️  Estimated Time: ~15-25s on first scrape (uncached), ~3-5s on cached run.")

    scraped_data = _run_stage("STEP 1/4", "Web Scraping", scrape_all, use_cache=use_cache)
    excel_path = _run_stage("STEP 2/4", "Excel Generation", build_excel_workbook, scraped_data, output_file)
    is_valid = _run_stage("STEP 3/4", "Validation", validate_workbook, excel_path)
    if not is_valid:
        safe_print("⚠️ Warning: Validation detected some issues. Please review output above.")
    _run_stage("STEP 4/4", "Dataset Export", export_dashboard_datasets, excel_path)

    total_duration = time.time() - total_start_time
    print("\n" + "=" * 80)
    safe_print(f"🎉 ALL STEPS COMPLETED IN {total_duration:.2f} SECONDS!")
    safe_print(f"  📁 Excel Encyclopedia : '{excel_path}'")
    safe_print("  🌐 Web Dashboard      : 'dashboard/index.html'")
    safe_print("  📦 JSON Data Store    : 'data/game_data.json'")
    print("=" * 80)
    safe_print("\n💡 TIP: Run 'python main.py --dashboard' to open the interactive UI in your browser.")


def serve_dashboard(port: int = 8080) -> None:
    """Launch a local HTTP static server to view the Power BI style dashboard."""
    dashboard_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "dashboard")
    if not os.path.exists(dashboard_dir):
        print("Error: 'dashboard' directory not found! Run 'python main.py --export' first.")
        return

    os.chdir(dashboard_dir)
    handler = http.server.SimpleHTTPRequestHandler
    with socketserver.TCPServer(("", port), handler) as httpd:
        url = f"http://localhost:{port}"
        safe_print(f"\n🚀 Power BI Dashboard running at: {url}")
        print("Press Ctrl+C to stop the server.\n")
        webbrowser.open(url)
        try:
            httpd.serve_forever()
        except KeyboardInterrupt:
            safe_print("\n🛑 Server stopped.")


def clear_cache() -> None:
    """Clear local HTML cache files to force a completely fresh scrape."""
    cache_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "cache")
    if os.path.exists(cache_dir):
        shutil.rmtree(cache_dir)
        safe_print(f"🧹 Cache cleared: '{cache_dir}'")
    else:
        print("Cache is already empty.")


def clean_all_generated(excel_path: str = "Whiteout Survival.xlsx") -> None:
    """Delete all generated spreadsheets, JSON stores, and caches to reset to clean state."""
    safe_print("🧹 Cleaning all generated files and caches...")
    files_to_remove = [
        excel_path,
        os.path.join("data", "game_data.json"),
        os.path.join("dashboard", "data.js"),
    ]
    dirs_to_remove = [
        os.path.join("data", "cache"),
        "__pycache__",
        os.path.join("src", "__pycache__"),
    ]

    for filepath in files_to_remove:
        if os.path.exists(filepath):
            os.remove(filepath)
            print(f"  -> Removed: {filepath}")

    for dirpath in dirs_to_remove:
        if os.path.exists(dirpath):
            shutil.rmtree(dirpath)
            print(f"  -> Removed directory: {dirpath}")

    safe_print("✅ Repository reset to clean initial state.")


def _build_parser() -> argparse.ArgumentParser:
    """Build the CLI argument parser."""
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
        """,
    )
    parser.add_argument("--all", action="store_true", help="Run full pipeline (Scrape -> Excel -> Validate -> Export)")
    parser.add_argument("--excel", action="store_true", help="Scrape and generate Whiteout Survival.xlsx only")
    parser.add_argument("--validate", action="store_true", help="Validate existing Whiteout Survival.xlsx")
    parser.add_argument("--export", action="store_true", help="Export JSON/JS dashboard data from Excel")
    parser.add_argument("--dashboard", action="store_true", help="Launch local web server for interactive dashboard")
    parser.add_argument("--port", type=int, default=8080, help="Port for dashboard server (default: 8080)")
    parser.add_argument("--clean-cache", action="store_true", help="Clear local scraper cache")
    parser.add_argument(
        "--clean-all",
        "--clean",
        action="store_true",
        help="Clean all generated Excel, JSON, and cache files",
    )
    parser.add_argument("--output", type=str, default="Whiteout Survival.xlsx", help="Output Excel file name")
    return parser


def main() -> None:
    """Parse CLI arguments and dispatch the requested pipeline action."""
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    args = _build_parser().parse_args()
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
    run_full_pipeline(args.output)


if __name__ == "__main__":
    main()
