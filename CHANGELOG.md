# Changelog

All notable changes to `whiteout-encyclopedia` are documented here.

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
