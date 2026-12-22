# Changelog

All notable changes to `whiteout-encyclopedia` are documented here.

## [1.1.0] - 2026-12-22
### Added
- Shared `safe_print` helper in `src/utils.py` using standard `import sys` for non-UTF-8 console compatibility.
- Bounded scan iteration guards (`MAX_SCAN_COLS = 200`, `MAX_SCAN_ROWS = 2000`) raising `ValueError` across all 5 worksheet scanning `while` loops in `src/dataset_exporter.py`.
- `requests.Session` retry adapter (`urllib3.util.retry.Retry`), HTTP status validation (`raise_for_status()`), and `requests.RequestException` handling in `src/scraper.py`.
- `[build-system]` (`setuptools`), broadened `[tool.ruff.lint]` (`E`, `F`, `I`, `UP`, `B`, `S110`), and `mypy` type checking in `pyproject.toml` and `.github/workflows/ci.yml`.
- `aria-label` accessibility summaries and `role="img"` attributes on Chart.js `<canvas>` elements in `dashboard/index.html`.
- Expanded tests in `tests/test_whiteout_encyclopedia.py` covering `#REF!` / missing-sheet validator failures, offline HTML fixture scraping, `fetch_url` retry/error handling, `data/game_data.json` ↔ `dashboard/data.js` sync, `MAX_SCAN_ROWS`/`MAX_SCAN_COLS` overflow guards, and `cp1252` `safe_print` output.

### Changed
- Removed all 5 duplicated `__import__("sys")` `_safe_print` definitions across `main.py`, `src/excel_builder.py`, `src/validator.py`, `src/dataset_exporter.py`, and `src/scraper.py`.
- Decomposed all functions exceeding 60 lines or nesting depth 3 (`validate_workbook`, `scrape_research`, `scrape_buildings`, `scrape_gears`, `scrape_items`, `clean_num`, `classify_research_tree`, `_extract_research_trees`, `_write_building_block`, `_write_home_kpis`, `_write_home_tier_planner`, and `run_full_pipeline`).
- Fixed `src/validator.py` cross-sheet reference audit to explicitly catch literal `#REF!` formula errors and handle missing sheets without crashing.
- Bumped package version to `1.1.0` (`pyproject.toml`, `src/__init__.py`) and SHA-pinned GitHub Actions in `.github/workflows/ci.yml`.

## [1.0.0] - 2026-12-21
### Added
- Unit tests importing `src.config`, `src.scraper`, `src.excel_builder`, `src.validator`, and `src.dataset_exporter` (`tests/test_whiteout_encyclopedia.py`).
- `.pre-commit-config.yaml` (`pre-commit 4.7.0`, `ruff 0.17.7`).
- `SECURITY.md` with local scraping and offline dashboard notes.

### Changed
- Refactored `src/excel_builder.py` and `src/dataset_exporter.py` into smaller cohesive helpers with byte-identical export parity.
- Replaced silent `except Exception: pass` in `src/scraper.py` with `logger.warning`.
- Upgraded `.github/workflows/ci.yml` with `permissions: contents: read`, dependency installation, `ruff==0.17.7`, and real `src/` unit tests.

### Fixed
- Fixed broken 404 `git clone` URL and repository directory label in `README.md`.
