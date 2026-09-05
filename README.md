# ❄️ Whiteout Survival — Encyclopedia Automation & Interactive Dashboard

[![Python Version](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Excel](https://img.shields.io/badge/Excel-17%20Sheets%20%7C%20Dynamic%20Formulas-217346.svg)](Whiteout%20Survival.xlsx)
[![Dashboard](https://img.shields.io/badge/Dashboard-Power%20BI%20Interactive-0284c7.svg)](dashboard/index.html)

A modular, production-ready data scraping engine, Excel workbook builder, and interactive Power BI style web dashboard for **[Whiteout Survival](https://www.whiteoutsurvival.wiki/)**.

---

## 🌟 Key Features

1. **Complete 17-Sheet Excel Encyclopedia (`Whiteout Survival.xlsx`)**:
   - Master **`Home` Resource Management Dashboard** with KPI tiles and navigation buttons.
   - **287 Research Technology Cards** across 9 trees with side-by-side tier tables and live `=SUM(...)` formulas.
   - **25+ Buildings & Construction** requirements with prerequisites and build times.
   - **Chief Gear & Charms** (Hardened Alloy, Polishing Cloth, Design Plans, Charm Guides).
   - **Hero Gear Mastery** (Essence Stones progression).
   - **74 Heroes Roster** (Generations 1–12+, SSR/SR/Rare, Infantry/Lancer/Marksman).
   - **14 Pets & Beast Taming** (Pet Food and Advancement Stone milestones).
   - **459 Items Catalog** & **65 Events Directory**.
2. **Interactive Power BI Style Web Dashboard (`dashboard/index.html`)**:
   - Live **Level Range Sliders** (e.g. from Level 3 $\rightarrow$ Level 10) for instant incremental cost calculation.
   - Multi-select **Technology Tree & Tier Slicers** with real-time KPI card updates.
   - Interactive **Resource Consumption Donut Charts** and **Volume Bar Charts** (Chart.js).
   - **Custom Target Goal Cart**: Build upgrade roadmaps across multiple systems and export to CSV.
   - **Offline Ready**: Bundled with `data.js` — zero server dependencies required.
3. **Smart Network Caching**:
   - Saves parsed HTML in `data/cache/` using MD5 hashes.
   - Avoids hammering the wiki servers on repeat runs.
4. **14-Point Automated Verification Suite**:
   - Validates all formulas, range bounds, sheet integrity, card-to-total row matching, and internal hyperlinks.

---

## ⏱️ Performance Benchmarks & Estimated Run Time

| Execution Mode | Estimated Time | Description |
| :--- | :---: | :--- |
| **First Run (Cold / Fresh Scrape)** | **~15 – 25 seconds** | Concurrently scrapes all 287 cards, buildings, gears, and pets across 25 parallel worker threads and builds the cache. |
| **Subsequent Runs (Warm / Cached)** | **~3 – 5 seconds** | Reads from local disk cache (`data/cache/`), constructs all 17 Excel sheets, runs 14 validation audits, and exports dashboard data. |

---

## 📁 Repository Architecture

```text
Whiteout_Survival/
├── main.py                     # Master CLI Automation Pipeline Runner
├── run.bat                     # 1-Click Windows Batch Launcher Menu
├── requirements.txt            # Python Dependencies (openpyxl, requests, bs4)
├── .gitignore                  # Git Ignore Rules
├── LICENSE                     # MIT Open-Source License
├── README.md                   # Project Documentation
├── Whiteout Survival.xlsx      # Generated Master Excel Workbook (17 sheets)
│
├── src/                        # Modular Core Engine
│   ├── __init__.py             # Package init
│   ├── config.py               # URLs, resource mappings, color tokens & openpyxl styles
│   ├── scraper.py              # Multithreaded wiki scrapers with local caching
│   ├── excel_builder.py        # 17-Sheet Excel builder with dynamic =SUM() formulas
│   ├── validator.py            # 14-Point integrity and formula validation engine
│   └── dataset_exporter.py     # JSON and JS data exporter for web dashboard
│
├── dashboard/                  # Interactive Power BI Web Dashboard
│   ├── index.html              # Modern dashboard UI
│   ├── style.css               # Glassmorphism dark-mode stylesheet
│   ├── app.js                  # Reactive state, sliders & Chart.js analytics
│   └── data.js                 # Standalone offline game database
│
└── data/                       # Data Store & Cache
    ├── game_data.json          # Complete JSON encyclopedia
    └── cache/                  # Local HTML cache for ultra-fast rebuilds
```

---

## 🚀 Getting Started (Run from Scratch)

Anyone can clone and run this repository from scratch on **Windows, macOS, or Linux**!

### 1. Prerequisites
- **Python 3.10** or higher ([Download Python](https://www.python.org/downloads/))
- Git ([Download Git](https://git-scm.com/))

### 2. Clone the Repository
```bash
git clone https://github.com/TheClairvoyantBeing/whiteout-survival-encyclopedia.git
cd whiteout-survival-encyclopedia
```

### 3. Create & Activate a Virtual Environment (Recommended)
```bash
# Windows (PowerShell)
python -m venv venv
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope Process  # Required if scripts are restricted
.\venv\Scripts\Activate.ps1

# Windows (Command Prompt - CMD)
python -m venv venv
venv\Scripts\activate.bat

# macOS / Linux
python3 -m venv venv
source venv/bin/activate
```

> [!TIP]
> **Windows PowerShell Note**: If PowerShell shows `running scripts is disabled on this system`, run `Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope Process` first, or simply use `.\venv\Scripts\python.exe main.py` directly without activating. You can also double-click **`run.bat`**!

### 4. Install Dependencies
```bash
pip install -r requirements.txt
```

---

## 💻 How to Run

### Method A: 1-Click Launcher (Windows)
Double-click **`run.bat`** in the project folder to open the interactive menu:
```text
====================================================================
     WHITEOUT SURVIVAL ENCYCLOPEDIA & DASHBOARD AUTOMATION
====================================================================

Select an option:
  [1] Generate Complete Excel Workbook (.xlsx) & Export Data
  [2] Launch Interactive Power BI Web Dashboard (Localhost:8080)
  [3] Validate Existing Excel Workbook
  [4] Refresh All Web Data (Clear Cache & Re-scrape)
  [5] Exit
```

### Method B: Command Line Interface (`main.py`)
```bash
# 1. Full automated pipeline (Scrape -> Build Excel -> 14-Point Audit -> Export Dashboard)
python main.py

# 2. Build Excel workbook only
python main.py --excel

# 3. Audit existing Excel formulas and sheet integrity
python main.py --validate

# 4. Launch the local interactive web dashboard
python main.py --dashboard --port 8080

# 5. Clear cache and force a fresh re-scrape from the wiki
python main.py --clean-cache
```

---

## 🔬 How Each Core Module Works

### 1. `src/config.py` — Central Configuration
- Houses all wiki endpoints, resource icon mappings, and styling tokens.
- Defines color schemes (Dark Navy, Ice Blue, Accent Gold) and borders for Excel output.

### 2. `src/scraper.py` — Multithreaded Scraper & Cache Engine
- `fetch_url(url, use_cache=True)`: Hashes the URL using MD5 and checks `data/cache/` before making HTTP requests.
- Concurrently fetches all 287 research cards using `ThreadPoolExecutor(max_workers=25)`.
- Parses cost tables, extracts level numbers, and maps resource icons.

### 3. `src/excel_builder.py` — 17-Sheet Workbook Builder
- Builds side-by-side technology card tables with merged headers and alternating row styles.
- Dynamically injects `=SUM(C5:C14)` formulas for every card and cross-sheet summary formulas for the `Home` dashboard.
- Auto-fits column widths and adds clickable jump navigation hyperlinks.

### 4. `src/validator.py` — 14-Point Automated Audit Suite
- Verifies that all 17 sheets exist and have data.
- Audits every formula to ensure zero `#REF!` broken cross-references.
- Confirms 1:1 matching between `Sl. No` headers and `Total` formula rows.

### 5. `src/dataset_exporter.py` — Data Pipeline Exporter
- Reads the validated Excel file and extracts clean JSON objects into `data/game_data.json`.
- Packages `dashboard/data.js` as an offline JavaScript global object (`window.GAME_DATA`).

---

## 📊 Excel Sheet Roster (17 Worksheets)

| Sheet Name | System | Contents |
| :--- | :--- | :--- |
| **`Home`** | Master Dashboard | Executive KPIs, cross-tree resource matrix, 59-tier planner, quick navigation. |
| **`Battle`** | Technology (102 Cards) | 6 Tiers of attack, defense, and march size technologies. |
| **`Growth`** | Technology (45 Cards) | 7 Tiers of build speed, training capacity, and infirmary upgrades. |
| **`Economy`** | Technology (44 Cards) | 6 Tiers of Meat, Wood, Coal, and Iron production boosters. |
| **`T11 Infantry`** | Technology (10 Cards) | 7 Tiers of Helios Infantry Fire Crystal research. |
| **`T11 Marksman`** | Technology (10 Cards) | 7 Tiers of Helios Marksman Fire Crystal research. |
| **`T11 Lancer`** | Technology (10 Cards) | 7 Tiers of Helios Lancer Fire Crystal research. |
| **`T12 Infantry`** | Technology (22 Cards) | 8 Tiers of Exalted Infantry Refined Fire Crystal research. |
| **`T12 Marksman`** | Technology (22 Cards) | 8 Tiers of Exalted Marksman Refined Fire Crystal research. |
| **`T12 Lancer`** | Technology (22 Cards) | 8 Tiers of Exalted Lancer Refined Fire Crystal research. |
| **`Buildings`** | City Construction | 25+ Buildings with level-by-level costs and build times. |
| **`Chief Gear & Charms`** | Equipment | Hardened Alloy, Polishing Cloth, Plans, and Charm Guides. |
| **`Hero Gear`** | Hero Equipment | Essence Stone mastery leveling tables. |
| **`Heroes`** | Hero Roster | 74 Heroes classified by Generation (1–12+), Rarity, and Troop Type. |
| **`Pets`** | Beast Taming | 14 Beasts with Pet Food and Advancement Stone milestones. |
| **`Items Database`** | Items Catalog | 459 In-game items categorized by function. |
| **`Events Guide`** | In-game Events | 65 Events with guide URLs. |

---

## 🤝 Contributing & Open Source Best Practices

Contributions, issues, and feature requests are welcome!
1. Fork the Project.
2. Create your Feature Branch (`git checkout -b feature/AmazingFeature`).
3. Commit your Changes (`git commit -m 'Add some AmazingFeature'`).
4. Push to the Branch (`git push origin feature/AmazingFeature`).
5. Open a Pull Request.

---

## 📜 License

Distributed under the MIT License. See [LICENSE](LICENSE) for more information.

## Repository Standardization

This repository was standardized on 2026-09-05 under the ownership of [TheClairvoyantBeing](https://github.com/TheClairvoyantBeing).

### Changes applied

- Added a consistent `.gitignore` hygiene section covering IDE metadata (`.idea/`, `.vscode/`), Python caches, Node dependencies, build output, virtual environments, coverage output, `.env` files, and `reviews.md`.
- Ensured `requirements.txt` exists. Existing dependency declarations were preserved; repositories without detected Python dependencies contain a clearly marked placeholder.
- Standardized the repository license to the GNU Affero General Public License v3 (AGPLv3), with TheClairvoyantBeing as the copyright holder. AGPLv3 requires corresponding source to remain available when covered software is distributed or provided as a network service.
- This section records the repository-level maintenance changes; existing project-specific setup, usage, architecture, and development documentation remains above.
