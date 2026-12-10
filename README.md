# fred-macro-monitor

This pipeline downloads the full historical CSV series for `UNRATE`, `CPIAUCSL`, and `FEDFUNDS` directly from FRED, calculates year-over-year CPI inflation using an exact 12-month calendar lag, and outer-merges all observations from `2000-01-01` through the latest available month. Each run outputs a formatted Excel workbook (`output/macro_tracker.xlsx`), a static comparison chart (`output/macro_chart.png`), a self-contained interactive dashboard (`output/dashboard.html`), and a missing-value verification log (`output/audit_log.txt`).

**Live Interactive Dashboard:** [https://neeziv.github.io/fred-macro-monitor/output/dashboard.html](https://neeziv.github.io/fred-macro-monitor/output/dashboard.html)

## Repository Structure

```text
fred-macro-monitor/
├── .agents/
│   └── skills/
│       └── fred-pipeline-auditor/
│           └── SKILL.md           # Pipeline governance and auditing rules
├── scripts/
│   └── build_macro_report.py      # Full-refresh ingestion, calculation, and report builder
├── data/
│   └── raw/                       # Overwritten full-history CSV snapshots from FRED
│       ├── UNRATE.csv
│       ├── CPIAUCSL.csv
│       └── FEDFUNDS.csv
├── output/
│   ├── macro_tracker.xlsx         # Formatted workbook (Merged_Data, Summary_Stats, Metadata)
│   ├── macro_chart.png            # 300 DPI static time-series plot
│   ├── dashboard.html             # Self-contained split-screen dashboard (embedded JSON + Plotly)
│   └── audit_log.txt              # Raw/merged missing-value audit and compliance log
├── run_report.bat                 # Windows launcher (runs pipeline and opens dashboard)
├── .gitignore
└── README.md
```

## Pipeline Governance Rules

All pipeline behavior is governed by `.agents/skills/fred-pipeline-auditor/SKILL.md`:

1. **Direct Raw CSV Ingestion**: Downloads series directly from `https://fred.stlouisfed.org/graph/fredgraph.csv?id=<SERIES_ID>` and validates HTTP 200 status and expected columns.
2. **Explicit Missing-Value Auditing**: Never silently drops, filters, or imputes missing observations (including FRED's `.` sentinel); logs exact missing counts and affected observation dates in `output/audit_log.txt`.
3. **Full Historical Refresh**: Downloads and overwrites the entire historical series on every run—no incremental caching or date truncation—so upstream BLS/FRED statistical revisions are captured.
4. **Four-Decimal Summary Rounding**: Retains full floating-point precision for intermediate calculations and rounds all emitted summary statistics to 4 decimal places (`0.0000`).

## Data Integrity & Verification

Because `build_macro_report.py` outer-joins on `observation_date` and computes YoY CPI inflation via exact `DateOffset(months=12)` lookup (never shifting across missing months), all missing observations are preserved as `NaN`, flagged in `output/dashboard.html`, and logged in `output/audit_log.txt`. In the `2000-01-01` to `2026-11-01` window, three rows are flagged:

- **`2025-10-01` (BLS shutdown gap)**: `UNRATE`, `CPIAUCSL`, and `CPI_YoY_Inflation_Pct` are `NaN`.
- **`2026-10-01` (YoY lag gap)**: `CPI_YoY_Inflation_Pct` is `NaN` because the 12-month prior observation (`2025-10-01`) is missing.
- **`2026-11-01` (unreleased CPI lag)**: `CPIAUCSL` and `CPI_YoY_Inflation_Pct` are `NaN` because November CPI is not yet published while `UNRATE` and `FEDFUNDS` are available.

## Quick Start

Requires Python 3 with `pandas`, `openpyxl`, and `matplotlib`. Close `output/macro_tracker.xlsx` in Excel before running on Windows.

**Windows (run pipeline and open dashboard):**
```bat
run_report.bat
```

**CLI (run pipeline only):**
```bash
python scripts/build_macro_report.py
```
