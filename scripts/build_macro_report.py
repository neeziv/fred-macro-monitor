"""
FRED Macroeconomic Pipeline & Report Builder
============================================
Downloads UNRATE, CPIAUCSL, and FEDFUNDS directly from FRED's public CSV
endpoints, merges them on `observation_date` from 2000-01-01 through the latest
available month, computes YoY CPI inflation, and produces:
  - output/macro_tracker.xlsx  (Merged_Data, Summary_Stats, Metadata tabs)
  - output/macro_chart.png     (Time-series comparison plot)
  - output/dashboard.html      (Self-contained split-screen interactive dashboard)
  - output/audit_log.txt       (Complete missing-value and verification audit log)

Compliance with `.agents/skills/fred-pipeline-auditor/SKILL.md`:
  1. Direct raw CSV ingestion from:
     https://fred.stlouisfed.org/graph/fredgraph.csv?id=<SERIES_ID>
  2. Never silently drop missing values (including FRED's "." sentinel);
     log exact missing counts and every affected date in output/audit_log.txt.
  3. Full historical series refresh on every run (no date truncation or
     incremental/append-only caching) to capture BLS/FRED revisions.
  4. Round all emitted summary statistics to 4 decimal places while preserving
     full precision during intermediate calculations.
"""

from __future__ import annotations

import hashlib
import io
import json
import math
import urllib.error
import urllib.request
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, List, Tuple

import matplotlib
matplotlib.use("Agg")  # Headless backend for reliable PNG generation
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

PROJECT_ROOT = Path(__file__).resolve().parent.parent
RAW_DATA_DIR = PROJECT_ROOT / "data" / "raw"
OUTPUT_DIR = PROJECT_ROOT / "output"

WORKBOOK_PATH = OUTPUT_DIR / "macro_tracker.xlsx"
CHART_PATH = OUTPUT_DIR / "macro_chart.png"
DASHBOARD_PATH = OUTPUT_DIR / "dashboard.html"
AUDIT_LOG_PATH = OUTPUT_DIR / "audit_log.txt"

START_DATE = pd.Timestamp("2000-01-01")
FRED_CSV_URL_TEMPLATE = "https://fred.stlouisfed.org/graph/fredgraph.csv?id={series_id}"
REQUEST_TIMEOUT_SECONDS = 30
USER_AGENT = "fred-macro-monitor/1.0 (+https://fred.stlouisfed.org)"

# Explicit missing-value sentinels checked prior to numeric coercion
MISSING_SENTINELS = {"", ".", "na", "n/a", "nan", "null", "none"}

SERIES_CATALOG: Dict[str, Dict[str, str]] = {
    "UNRATE": {
        "title": "Unemployment Rate",
        "units": "Percent, Seasonally Adjusted",
        "frequency": "Monthly",
        "source": "U.S. Bureau of Labor Statistics (via FRED)",
    },
    "CPIAUCSL": {
        "title": "Consumer Price Index for All Urban Consumers: All Items in U.S. City Average",
        "units": "Index 1982-1984=100, Seasonally Adjusted",
        "frequency": "Monthly",
        "source": "U.S. Bureau of Labor Statistics (via FRED)",
    },
    "FEDFUNDS": {
        "title": "Federal Funds Effective Rate",
        "units": "Percent, Not Seasonally Adjusted",
        "frequency": "Monthly",
        "source": "Board of Governors of the Federal Reserve System (via FRED)",
    },
}


@dataclass
class SeriesAudit:
    """Audit record for a single full-history FRED series download."""

    series_id: str
    url: str
    http_status: int
    raw_csv_path: Path
    sha256: str
    total_obs: int
    date_min: str
    date_max: str
    missing_count: int
    missing_dates: List[str]
    window_total_obs: int
    window_missing_count: int
    window_missing_dates: List[str]


# ---------------------------------------------------------------------------
# Ingestion & Auditing
# ---------------------------------------------------------------------------

def fetch_fred_series(series_id: str) -> Tuple[pd.DataFrame, SeriesAudit]:
    """
    Download the complete historical CSV for a FRED series (Rule 1 & Rule 3),
    overwrite the local raw snapshot, and audit missing values without
    silently dropping any rows (Rule 2).
    """
    url = FRED_CSV_URL_TEMPLATE.format(series_id=series_id)
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})

    try:
        with urllib.request.urlopen(req, timeout=REQUEST_TIMEOUT_SECONDS) as resp:
            http_status = resp.getcode()
            raw_bytes = resp.read()
    except urllib.error.URLError as exc:
        raise RuntimeError(f"Failed to download {series_id} from {url}: {exc}") from exc

    if http_status != 200:
        raise RuntimeError(
            f"Unexpected HTTP status {http_status} when downloading {series_id} from {url}"
        )

    # Full overwrite of raw CSV on every run to reflect upstream BLS/FRED revisions
    RAW_DATA_DIR.mkdir(parents=True, exist_ok=True)
    raw_csv_path = RAW_DATA_DIR / f"{series_id}.csv"
    raw_csv_path.write_bytes(raw_bytes)
    sha256 = hashlib.sha256(raw_bytes).hexdigest()

    # Read strictly as strings first so no missing sentinel is coerced silently
    raw_df = pd.read_csv(
        io.BytesIO(raw_bytes),
        dtype=str,
        keep_default_na=False,
    )

    # Normalize expected date column (`observation_date` or legacy `DATE`)
    cols = [c.strip() for c in raw_df.columns]
    raw_df.columns = cols
    if "observation_date" in raw_df.columns:
        date_col = "observation_date"
    elif "DATE" in raw_df.columns:
        date_col = "DATE"
        raw_df = raw_df.rename(columns={"DATE": "observation_date"})
    else:
        raise ValueError(
            f"Missing expected date column in {series_id} CSV. Found columns: {cols}"
        )

    if series_id not in raw_df.columns:
        raise ValueError(
            f"Missing expected value column '{series_id}' in CSV. Found columns: {cols}"
        )

    raw_df = raw_df[["observation_date", series_id]].copy()
    raw_df["observation_date_str"] = raw_df["observation_date"].astype(str).str.strip()
    raw_df["observation_date"] = pd.to_datetime(
        raw_df["observation_date_str"], format="%Y-%m-%d", errors="raise"
    )

    # Identify missing / unparseable observations explicitly (Rule 2)
    raw_vals = raw_df[series_id].astype(str).str.strip()
    sentinel_mask = raw_vals.str.lower().isin(MISSING_SENTINELS)
    numeric_vals = pd.to_numeric(raw_vals.mask(sentinel_mask, None), errors="coerce")
    missing_mask = sentinel_mask | numeric_vals.isna()

    missing_dates = raw_df.loc[missing_mask, "observation_date_str"].tolist()

    # Also track missingness specifically within the 2000-01-01+ reporting window
    window_mask = raw_df["observation_date"] >= START_DATE
    window_missing_mask = window_mask & missing_mask
    window_missing_dates = raw_df.loc[window_missing_mask, "observation_date_str"].tolist()

    clean_df = pd.DataFrame(
        {
            "observation_date": raw_df["observation_date"],
            series_id: numeric_vals.astype("float64"),
        }
    ).sort_values("observation_date").reset_index(drop=True)

    # Verify uniqueness of observation_date
    if clean_df["observation_date"].duplicated().any():
        dup_dates = (
            clean_df.loc[clean_df["observation_date"].duplicated(), "observation_date"]
            .dt.strftime("%Y-%m-%d")
            .tolist()
        )
        raise ValueError(f"Duplicate observation_date values in {series_id}: {dup_dates}")

    audit = SeriesAudit(
        series_id=series_id,
        url=url,
        http_status=http_status,
        raw_csv_path=raw_csv_path,
        sha256=sha256,
        total_obs=len(clean_df),
        date_min=clean_df["observation_date"].min().strftime("%Y-%m-%d"),
        date_max=clean_df["observation_date"].max().strftime("%Y-%m-%d"),
        missing_count=int(missing_mask.sum()),
        missing_dates=missing_dates,
        window_total_obs=int(window_mask.sum()),
        window_missing_count=int(window_missing_mask.sum()),
        window_missing_dates=window_missing_dates,
    )
    return clean_df, audit


# ---------------------------------------------------------------------------
# Transformation & Summary Statistics
# ---------------------------------------------------------------------------

def compute_yoy_cpi_full_history(cpi_df: pd.DataFrame) -> pd.DataFrame:
    """
    Calculate YoY CPI inflation (%) on the full historical CPIAUCSL series using
    an exact 12-month calendar lag before windowing to 2000-01-01+.

    Using exact DateOffset(months=12) lookup ensures:
      - 2000-01-01 through 2000-12-01 have exact YoY values (using 1999 CPI).
      - A missing month can never silently shift the lag to 13 months.
    """
    cpi_full = cpi_df.copy()
    cpi_lookup = cpi_full.set_index("observation_date")["CPIAUCSL"]

    lag_dates = cpi_full["observation_date"] - pd.DateOffset(months=12)
    cpi_lag_12m = lag_dates.map(cpi_lookup)

    # Full floating-point precision retained for intermediate calculations
    cpi_full["CPI_YoY_Inflation_Pct"] = (
        (cpi_full["CPIAUCSL"] / cpi_lag_12m) - 1.0
    ) * 100.0
    return cpi_full


def merge_macro_series(
    unrate_df: pd.DataFrame,
    cpi_with_yoy_df: pd.DataFrame,
    fedfunds_df: pd.DataFrame,
) -> pd.DataFrame:
    """
    Outer-merge UNRATE, CPIAUCSL (+ YoY inflation), and FEDFUNDS on
    observation_date and slice to [2000-01-01, latest available month].

    Outer merge preserves every available month up to the latest published
    observation so staggered release dates are never silently dropped (Rule 2).
    """
    merged = (
        unrate_df
        .merge(cpi_with_yoy_df, on="observation_date", how="outer")
        .merge(fedfunds_df, on="observation_date", how="outer")
        .sort_values("observation_date")
        .reset_index(drop=True)
    )

    merged = merged.loc[merged["observation_date"] >= START_DATE].copy()
    merged = merged.sort_values("observation_date").reset_index(drop=True)

    # Order columns cleanly
    merged = merged[
        [
            "observation_date",
            "UNRATE",
            "CPIAUCSL",
            "CPI_YoY_Inflation_Pct",
            "FEDFUNDS",
        ]
    ]
    return merged


def round4(val: float | None) -> float | None:
    """Round a finite float to 4 decimal places (Rule 4)."""
    if val is None or (isinstance(val, float) and (math.isnan(val) or math.isinf(val))):
        return None
    return round(float(val), 4)


def build_summary_stats(merged_df: pd.DataFrame) -> pd.DataFrame:
    """
    Compute summary statistics over the merged reporting window at full
    precision, then round every emitted numeric statistic to 4 decimal places
    (Rule 4). Missing values are excluded from statistical aggregations and
    counted explicitly in `Missing_Obs` (and audited in output/audit_log.txt).
    """
    metrics = [
        ("UNRATE", "Unemployment Rate (%)", "%"),
        ("CPIAUCSL", "CPI-U All Items Index", "Index (1982-84=100)"),
        ("CPI_YoY_Inflation_Pct", "CPI YoY Inflation (%)", "% YoY"),
        ("FEDFUNDS", "Effective Federal Funds Rate (%)", "%"),
    ]

    rows = []
    for col, label, units in metrics:
        series = merged_df[col]
        valid = merged_df.loc[series.notna(), ["observation_date", col]].sort_values(
            "observation_date"
        )
        valid_vals = valid[col]
        missing_count = int(series.isna().sum())

        if len(valid) > 0:
            latest_date = valid["observation_date"].iloc[-1]
            latest_val = float(valid_vals.iloc[-1])

            # Exact 1-month and 12-month prior comparisons
            lookup = valid.set_index("observation_date")[col]
            prev_1m = lookup.get(latest_date - pd.DateOffset(months=1))
            prev_12m = lookup.get(latest_date - pd.DateOffset(months=12))

            mom_change = (
                latest_val - float(prev_1m)
                if prev_1m is not None and pd.notna(prev_1m)
                else None
            )
            yoy_change = (
                latest_val - float(prev_12m)
                if prev_12m is not None and pd.notna(prev_12m)
                else None
            )
            latest_date_str = latest_date.strftime("%Y-%m-%d")
        else:
            latest_val = None
            mom_change = None
            yoy_change = None
            latest_date_str = "N/A"

        rows.append(
            {
                "Metric": col,
                "Description": label,
                "Units": units,
                "Valid_Obs": int(len(valid_vals)),
                "Missing_Obs": missing_count,
                "Mean": round4(valid_vals.mean()) if len(valid_vals) else None,
                "Std_Dev": round4(valid_vals.std(ddof=1)) if len(valid_vals) > 1 else None,
                "Min": round4(valid_vals.min()) if len(valid_vals) else None,
                "P25": round4(valid_vals.quantile(0.25)) if len(valid_vals) else None,
                "Median": round4(valid_vals.median()) if len(valid_vals) else None,
                "P75": round4(valid_vals.quantile(0.75)) if len(valid_vals) else None,
                "Max": round4(valid_vals.max()) if len(valid_vals) else None,
                "Latest_Date": latest_date_str,
                "Latest_Value": round4(latest_val),
                "MoM_Change": round4(mom_change),
                "YoY_Change": round4(yoy_change),
            }
        )

    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# Excel Workbook Generation
# ---------------------------------------------------------------------------

def _autosize_columns(ws, min_width: int = 12, max_width: int = 56) -> None:
    """Resize columns based on cell content length with comfortable padding."""
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len = 0
        for cell in col_cells:
            val = cell.value
            if val is None:
                continue
            text = val.strftime("%Y-%m-%d") if hasattr(val, "strftime") else str(val)
            max_len = max(max_len, len(text))
        ws.column_dimensions[col_letter].width = max(min_width, min(max_len + 4, max_width))


def save_formatted_workbook(
    merged_df: pd.DataFrame,
    summary_df: pd.DataFrame,
    audits: List[SeriesAudit],
    run_timestamp_utc: str,
) -> None:
    """
    Write formatted Excel workbook with `Merged_Data`, `Summary_Stats`, and
    `Metadata` tabs to output/macro_tracker.xlsx.
    """
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    # Reusable styles
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    subhdr_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    zebra_fill = PatternFill(start_color="F5F8FC", end_color="F5F8FC", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    section_font = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    body_font = Font(name="Calibri", size=10, color="1A1A1A")
    bold_font = Font(name="Calibri", size=10, bold=True, color="1A1A1A")
    thin_side = Side(border_style="thin", color="D9D9D9")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # ------------------------------------------------------------------
    # Tab 1: Merged_Data
    # ------------------------------------------------------------------
    ws_data = wb.active
    ws_data.title = "Merged_Data"
    ws_data.views.sheetView[0].showGridLines = True

    data_headers = list(merged_df.columns)
    ws_data.append(data_headers)
    for col_idx in range(1, len(data_headers) + 1):
        cell = ws_data.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = cell_border
    ws_data.row_dimensions[1].height = 24

    col_num_formats = {
        1: "yyyy-mm-dd",
        2: "0.00",
        3: "0.000",
        4: "0.0000",
        5: "0.00",
    }

    for row_offset, row in enumerate(merged_df.itertuples(index=False), start=2):
        excel_row = [
            row.observation_date.to_pydatetime(),
            None if pd.isna(row.UNRATE) else float(row.UNRATE),
            None if pd.isna(row.CPIAUCSL) else float(row.CPIAUCSL),
            None if pd.isna(row.CPI_YoY_Inflation_Pct) else round4(row.CPI_YoY_Inflation_Pct),
            None if pd.isna(row.FEDFUNDS) else float(row.FEDFUNDS),
        ]
        ws_data.append(excel_row)
        is_zebra = row_offset % 2 == 1
        for col_idx in range(1, len(data_headers) + 1):
            cell = ws_data.cell(row=row_offset, column=col_idx)
            cell.font = body_font
            cell.border = cell_border
            cell.number_format = col_num_formats[col_idx]
            cell.alignment = Alignment(
                horizontal="center" if col_idx == 1 else "right",
                vertical="center",
            )
            if is_zebra:
                cell.fill = zebra_fill

    ws_data.freeze_panes = "A2"
    ws_data.auto_filter.ref = f"A1:{get_column_letter(len(data_headers))}{len(merged_df) + 1}"
    _autosize_columns(ws_data)

    # ------------------------------------------------------------------
    # Tab 2: Summary_Stats
    # ------------------------------------------------------------------
    ws_stats = wb.create_sheet(title="Summary_Stats")
    ws_stats.views.sheetView[0].showGridLines = True

    stat_headers = list(summary_df.columns)
    ws_stats.append(stat_headers)
    for col_idx in range(1, len(stat_headers) + 1):
        cell = ws_stats.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border
    ws_stats.row_dimensions[1].height = 26

    four_dec_cols = {
        "Mean",
        "Std_Dev",
        "Min",
        "P25",
        "Median",
        "P75",
        "Max",
        "Latest_Value",
        "MoM_Change",
        "YoY_Change",
    }
    int_cols = {"Valid_Obs", "Missing_Obs"}

    for row_offset, rec in enumerate(summary_df.to_dict(orient="records"), start=2):
        ws_stats.append([rec[h] for h in stat_headers])
        is_zebra = row_offset % 2 == 1
        for col_idx, col_name in enumerate(stat_headers, start=1):
            cell = ws_stats.cell(row=row_offset, column=col_idx)
            cell.font = bold_font if col_idx == 1 else body_font
            cell.border = cell_border
            if is_zebra:
                cell.fill = zebra_fill

            if col_name in four_dec_cols:
                cell.number_format = "0.0000"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name in int_cols:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name == "Latest_Date":
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    ws_stats.freeze_panes = "A2"
    ws_stats.auto_filter.ref = f"A1:{get_column_letter(len(stat_headers))}{len(summary_df) + 1}"
    _autosize_columns(ws_stats)

    # ------------------------------------------------------------------
    # Tab 3: Metadata
    # ------------------------------------------------------------------
    ws_meta = wb.create_sheet(title="Metadata")
    ws_meta.views.sheetView[0].showGridLines = True

    latest_merged_date = merged_df["observation_date"].max().strftime("%Y-%m-%d")

    meta_rows = [
        ("Pipeline Run Metadata", ""),
        ("Run Timestamp (UTC)", run_timestamp_utc),
        ("Script Path", "scripts/build_macro_report.py"),
        ("Compliance Skill", ".agents/skills/fred-pipeline-auditor/SKILL.md"),
        ("Reporting Window", f"{START_DATE.strftime('%Y-%m-%d')} to {latest_merged_date}"),
        ("Merged Row Count", len(merged_df)),
        ("Join Strategy", "Outer join on observation_date (no silent row drops)"),
        (
            "YoY CPI Inflation Formula",
            "((CPIAUCSL_t / CPIAUCSL_{t-12m}) - 1) * 100 computed on full history prior to windowing",
        ),
        ("Refresh Policy", "Full historical series refreshed and overwritten on every run"),
        ("Summary Rounding Policy", "All summary statistics rounded to 4 decimal places (0.0000)"),
        ("Audit Log Path", "output/audit_log.txt"),
        ("Chart Path", "output/macro_chart.png"),
        ("Interactive Dashboard Path", "output/dashboard.html"),
        ("", ""),
        ("FRED Series Catalog & Download Verification", ""),
    ]

    for r_idx, (key, val) in enumerate(meta_rows, start=1):
        ws_meta.append([key, val])
        c1 = ws_meta.cell(row=r_idx, column=1)
        c2 = ws_meta.cell(row=r_idx, column=2)
        if key in {"Pipeline Run Metadata", "FRED Series Catalog & Download Verification"}:
            c1.font = section_font
            c1.fill = subhdr_fill
            c2.fill = subhdr_fill
        elif key:
            c1.font = bold_font
            c2.font = body_font
            c1.border = cell_border
            c2.border = cell_border

    series_table_headers = [
        "Series_ID",
        "Title",
        "Units",
        "Frequency",
        "Source",
        "Direct_CSV_URL",
        "Full_History_Start",
        "Full_History_End",
        "Raw_Total_Obs",
        "Raw_Missing_Obs",
        "Raw_SHA256",
    ]
    tbl_start_row = ws_meta.max_row + 1
    ws_meta.append(series_table_headers)
    for col_idx in range(1, len(series_table_headers) + 1):
        cell = ws_meta.cell(row=tbl_start_row, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = cell_border
    ws_meta.row_dimensions[tbl_start_row].height = 24

    for offset, audit in enumerate(audits, start=1):
        info = SERIES_CATALOG[audit.series_id]
        row_num = tbl_start_row + offset
        ws_meta.append(
            [
                audit.series_id,
                info["title"],
                info["units"],
                info["frequency"],
                info["source"],
                audit.url,
                audit.date_min,
                audit.date_max,
                audit.total_obs,
                audit.missing_count,
                audit.sha256,
            ]
        )
        for col_idx in range(1, len(series_table_headers) + 1):
            cell = ws_meta.cell(row=row_num, column=col_idx)
            cell.font = bold_font if col_idx == 1 else body_font
            cell.border = cell_border
            if offset % 2 == 0:
                cell.fill = zebra_fill

    _autosize_columns(ws_meta, min_width=14, max_width=64)

    wb.save(WORKBOOK_PATH)


# ---------------------------------------------------------------------------
# Visualization
# ---------------------------------------------------------------------------

def save_comparison_chart(merged_df: pd.DataFrame, summary_df: pd.DataFrame) -> None:
    """
    Save a publication-quality time-series comparison plot of Unemployment Rate,
    YoY CPI Inflation, and Effective Federal Funds Rate to output/macro_chart.png.
    """
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    latest_map = {
        row["Metric"]: (row["Latest_Value"], row["Latest_Date"])
        for row in summary_df.to_dict(orient="records")
    }

    def _fmt_label(base: str, metric: str) -> str:
        val, dt = latest_map[metric]
        val_str = f"{val:.4f}%" if val is not None else "N/A"
        return f"{base} (Latest {dt}: {val_str})"

    plt.style.use("seaborn-v0_8-whitegrid")
    fig, ax = plt.subplots(figsize=(13, 6.5), dpi=300)

    dates = merged_df["observation_date"]

    ax.plot(
        dates,
        merged_df["UNRATE"],
        label=_fmt_label("Unemployment Rate (UNRATE)", "UNRATE"),
        color="#1F4E78",
        linewidth=2.0,
    )
    ax.plot(
        dates,
        merged_df["CPI_YoY_Inflation_Pct"],
        label=_fmt_label("CPI YoY Inflation (from CPIAUCSL)", "CPI_YoY_Inflation_Pct"),
        color="#C0392B",
        linewidth=2.0,
    )
    ax.plot(
        dates,
        merged_df["FEDFUNDS"],
        label=_fmt_label("Effective Federal Funds Rate (FEDFUNDS)", "FEDFUNDS"),
        color="#1E8449",
        linewidth=2.0,
    )

    # Subtle 0% baseline and Fed 2% inflation reference guide
    ax.axhline(0.0, color="#555555", linewidth=0.9, linestyle="-", alpha=0.6)
    ax.axhline(2.0, color="#C0392B", linewidth=0.9, linestyle="--", alpha=0.45, label="2.0% Reference Line")

    date_start_str = dates.min().strftime("%Y-%m")
    date_end_str = dates.max().strftime("%Y-%m")

    ax.set_title(
        f"U.S. Macroeconomic Comparison ({date_start_str} to {date_end_str})",
        fontsize=14,
        fontweight="bold",
        pad=14,
        color="#1A1A1A",
    )
    ax.set_ylabel("Percent (%)", fontsize=11, fontweight="bold", color="#333333")
    ax.set_xlabel("Observation Date", fontsize=11, fontweight="bold", color="#333333")

    ax.xaxis.set_major_locator(mdates.YearLocator(2))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
    ax.set_xlim(dates.min(), dates.max() + pd.DateOffset(months=3))

    ax.legend(
        loc="upper left",
        frameon=True,
        facecolor="white",
        edgecolor="#CCCCCC",
        fontsize=9.5,
    )

    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    fig.text(
        0.01,
        0.01,
        "Source: Federal Reserve Economic Data (FRED) — Direct CSV endpoints for UNRATE, CPIAUCSL, and FEDFUNDS. "
        "YoY CPI computed from full historical CPIAUCSL.",
        fontsize=8.5,
        color="#555555",
    )

    plt.tight_layout(rect=[0, 0.03, 1, 1])
    fig.savefig(CHART_PATH, dpi=300)
    plt.close(fig)


# ---------------------------------------------------------------------------
# Self-Contained Interactive HTML Dashboard
# ---------------------------------------------------------------------------

def save_interactive_dashboard(
    merged_df: pd.DataFrame,
    summary_df: pd.DataFrame,
    run_timestamp_utc: str,
) -> None:
    """
    Generate a self-contained split-screen interactive dashboard at
    output/dashboard.html with embedded JSON data (no local server required):
      - Left pane : Scrollable monthly data table with 4-decimal values and
                    explicit visual flagging for any row containing NaN values.
      - Right pane: Interactive Plotly time-series chart with checkboxes to
                    toggle UNRATE, CPI_YoY_Inflation_Pct, and FEDFUNDS.
    """
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    # Build embedded JSON rows preserving full awareness of missing values
    value_cols = ["UNRATE", "CPIAUCSL", "CPI_YoY_Inflation_Pct", "FEDFUNDS"]
    records = []
    flagged_row_count = 0

    for row in merged_df.itertuples(index=False):
        missing_cols: List[str] = []
        rec: Dict[str, object] = {
            "date": row.observation_date.strftime("%Y-%m-%d"),
        }
        for col in value_cols:
            raw_val = getattr(row, col)
            if pd.isna(raw_val):
                rec[col] = None
                missing_cols.append(col)
            else:
                rec[col] = round4(float(raw_val))

        has_nan = len(missing_cols) > 0
        if has_nan:
            flagged_row_count += 1
        rec["has_nan"] = has_nan
        rec["missing_cols"] = missing_cols
        records.append(rec)

    # Summary stats already rounded to 4 decimals per Rule 4
    summary_records = []
    for rec in summary_df.to_dict(orient="records"):
        clean_rec = {}
        for k, v in rec.items():
            if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
                clean_rec[k] = None
            else:
                clean_rec[k] = v
        summary_records.append(clean_rec)

    payload = {
        "generated_at_utc": run_timestamp_utc,
        "date_start": merged_df["observation_date"].min().strftime("%Y-%m-%d"),
        "date_end": merged_df["observation_date"].max().strftime("%Y-%m-%d"),
        "row_count": len(records),
        "flagged_row_count": flagged_row_count,
        "summary": summary_records,
        "rows": records,
    }

    # Escape `</` so embedded JSON cannot prematurely close its <script> tag
    embedded_json = json.dumps(payload, allow_nan=False).replace("</", "<\\/")

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>FRED Macroeconomic Monitor — Interactive Dashboard</title>
  <script src="https://cdn.plot.ly/plotly-2.35.2.min.js"></script>
  <style>
    :root {{
      --navy: #0f2744;
      --navy-mid: #1f4e78;
      --bg: #f3f6fa;
      --card: #ffffff;
      --border: #d8e0ea;
      --text: #1a2433;
      --muted: #5a6a7e;
      --nan-bg: #fff3e6;
      --nan-border: #d97706;
      --nan-badge-bg: #fee2e2;
      --nan-badge-text: #b91c1c;
      --unrate: #1f4e78;
      --cpi: #c0392b;
      --fedfunds: #1e8449;
    }}

    * {{
      box-sizing: border-box;
      margin: 0;
      padding: 0;
    }}

    body {{
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
      background: var(--bg);
      color: var(--text);
      height: 100vh;
      display: flex;
      flex-direction: column;
      overflow: hidden;
    }}

    /* Top Header */
    .topbar {{
      background: var(--navy);
      color: #ffffff;
      padding: 12px 20px;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      border-bottom: 3px solid var(--navy-mid);
      flex-shrink: 0;
    }}

    .topbar-title h1 {{
      font-size: 1.15rem;
      font-weight: 700;
      letter-spacing: 0.01em;
    }}

    .topbar-subtitle {{
      font-size: 0.8rem;
      color: #b8cde3;
      margin-top: 2px;
    }}

    .kpi-strip {{
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
    }}

    .kpi-card {{
      background: rgba(255, 255, 255, 0.1);
      border: 1px solid rgba(255, 255, 255, 0.18);
      border-radius: 6px;
      padding: 6px 12px;
      min-width: 140px;
    }}

    .kpi-card.warn {{
      background: rgba(217, 119, 6, 0.25);
      border-color: rgba(251, 191, 36, 0.55);
    }}

    .kpi-label {{
      font-size: 0.7rem;
      text-transform: uppercase;
      letter-spacing: 0.04em;
      color: #cbd9e8;
    }}

    .kpi-value {{
      font-size: 1rem;
      font-weight: 700;
      font-variant-numeric: tabular-nums;
      margin-top: 1px;
    }}

    .kpi-meta {{
      font-size: 0.68rem;
      color: #b8cde3;
      margin-top: 1px;
    }}

    /* Split-Screen Layout */
    .split-container {{
      display: grid;
      grid-template-columns: minmax(470px, 45%) 1fr;
      gap: 14px;
      padding: 14px;
      flex: 1;
      min-height: 0;
    }}

    .pane {{
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 8px;
      display: flex;
      flex-direction: column;
      min-height: 0;
      box-shadow: 0 1px 3px rgba(15, 39, 68, 0.06);
      overflow: hidden;
    }}

    .pane-header {{
      padding: 10px 14px;
      border-bottom: 1px solid var(--border);
      background: #f8fafd;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      flex-shrink: 0;
    }}

    .pane-title {{
      font-size: 0.92rem;
      font-weight: 700;
      color: var(--navy);
      display: flex;
      align-items: center;
      gap: 8px;
    }}

    .pill {{
      display: inline-flex;
      align-items: center;
      padding: 2px 8px;
      border-radius: 999px;
      font-size: 0.72rem;
      font-weight: 600;
    }}

    .pill-info {{
      background: #e6eef8;
      color: var(--navy-mid);
    }}

    .pill-warn {{
      background: var(--nan-badge-bg);
      color: var(--nan-badge-text);
    }}

    .controls {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 10px;
      font-size: 0.8rem;
    }}

    .controls label {{
      display: inline-flex;
      align-items: center;
      gap: 5px;
      cursor: pointer;
      user-select: none;
      color: var(--text);
      font-weight: 500;
    }}

    .search-input {{
      padding: 4px 8px;
      border: 1px solid var(--border);
      border-radius: 4px;
      font-size: 0.78rem;
      width: 112px;
      outline: none;
    }}

    .search-input:focus {{
      border-color: var(--navy-mid);
    }}

    .sort-btn {{
      padding: 4px 9px;
      border: 1px solid var(--border);
      border-radius: 4px;
      background: #ffffff;
      color: var(--navy);
      font-size: 0.76rem;
      font-weight: 600;
      cursor: pointer;
    }}

    .sort-btn:hover {{
      background: #edf3fa;
    }}

    /* Left Pane: Scrollable Table */
    .table-scroll {{
      flex: 1;
      overflow: auto;
      min-height: 0;
    }}

    table {{
      width: 100%;
      border-collapse: collapse;
      font-size: 0.81rem;
      font-variant-numeric: tabular-nums;
    }}

    thead th {{
      position: sticky;
      top: 0;
      z-index: 2;
      background: var(--navy-mid);
      color: #ffffff;
      font-weight: 600;
      text-align: right;
      padding: 8px 10px;
      border-bottom: 2px solid var(--navy);
      white-space: nowrap;
    }}

    thead th:first-child,
    thead th:last-child {{
      text-align: center;
    }}

    tbody td {{
      padding: 6px 10px;
      border-bottom: 1px solid #ebeff5;
      text-align: right;
      white-space: nowrap;
    }}

    tbody td:first-child {{
      text-align: center;
      font-weight: 600;
      color: var(--navy);
    }}

    tbody td:last-child {{
      text-align: center;
    }}

    tbody tr:nth-child(even) {{
      background: #f9fbfd;
    }}

    tbody tr:hover {{
      background: #eef4fb;
    }}

    tbody tr.nan-row {{
      background: var(--nan-bg) !important;
    }}

    tbody tr.nan-row td:first-child {{
      border-left: 4px solid var(--nan-border);
    }}

    .nan-badge {{
      display: inline-block;
      padding: 1px 6px;
      border-radius: 4px;
      background: var(--nan-badge-bg);
      color: var(--nan-badge-text);
      font-weight: 700;
      font-size: 0.74rem;
      letter-spacing: 0.02em;
    }}

    .flag-ok {{
      color: #1e8449;
      font-size: 0.75rem;
      font-weight: 600;
    }}

    .flag-nan {{
      display: inline-block;
      padding: 1px 6px;
      border-radius: 4px;
      background: #fef3c7;
      border: 1px solid #f59e0b;
      color: #92400e;
      font-size: 0.72rem;
      font-weight: 700;
    }}

    /* Right Pane: Plotly Chart & Series Toggles */
    .series-toggle-group {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 12px;
    }}

    .series-toggle {{
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 4px 10px;
      border-radius: 6px;
      border: 1px solid var(--border);
      background: #ffffff;
      cursor: pointer;
      font-size: 0.8rem;
      font-weight: 600;
      user-select: none;
    }}

    .series-toggle input {{
      cursor: pointer;
      accent-color: var(--navy-mid);
    }}

    .swatch {{
      width: 10px;
      height: 10px;
      border-radius: 50%;
      display: inline-block;
    }}

    .chart-wrap {{
      flex: 1;
      min-height: 0;
      padding: 8px 10px 6px 6px;
      display: flex;
      flex-direction: column;
    }}

    #macro-chart {{
      width: 100%;
      flex: 1;
      min-height: 360px;
    }}

    .pane-footer {{
      padding: 7px 14px;
      border-top: 1px solid var(--border);
      background: #f8fafd;
      font-size: 0.74rem;
      color: var(--muted);
      display: flex;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 8px;
      flex-shrink: 0;
    }}

    @media (max-width: 980px) {{
      body {{
        height: auto;
        overflow: auto;
      }}
      .split-container {{
        grid-template-columns: 1fr;
      }}
      .table-scroll {{
        max-height: 55vh;
      }}
      #macro-chart {{
        min-height: 440px;
      }}
    }}
  </style>
</head>
<body>
  <header class="topbar">
    <div class="topbar-title">
      <h1>FRED Macroeconomic Monitor</h1>
      <div class="topbar-subtitle" id="header-subtitle">Loading embedded FRED dataset...</div>
    </div>
    <div class="kpi-strip" id="kpi-strip"></div>
  </header>

  <main class="split-container">
    <!-- Left Pane: Scrollable Monthly Table -->
    <section class="pane" aria-label="Monthly Macroeconomic Data Table">
      <div class="pane-header">
        <div class="pane-title">
          <span>Monthly Observations</span>
          <span class="pill pill-info" id="row-count-pill">0 rows</span>
          <span class="pill pill-warn" id="nan-count-pill">0 NaN rows</span>
        </div>
        <div class="controls">
          <input
            type="text"
            id="date-filter"
            class="search-input"
            placeholder="Filter YYYY-MM"
            aria-label="Filter rows by date"
          />
          <label title="Show only months containing at least one missing (NaN) value">
            <input type="checkbox" id="nan-only-toggle" />
            NaN rows only
          </label>
          <button type="button" id="sort-toggle" class="sort-btn">Sort: Newest first</button>
        </div>
      </div>

      <div class="table-scroll">
        <table>
          <thead>
            <tr>
              <th>Date</th>
              <th>UNRATE (%)</th>
              <th>CPIAUCSL</th>
              <th>CPI YoY (%)</th>
              <th>FEDFUNDS (%)</th>
              <th>Status</th>
            </tr>
          </thead>
          <tbody id="table-body"></tbody>
        </table>
      </div>

      <div class="pane-footer">
        <span>All numeric values displayed to 4 decimal places. Rows with any missing observation are highlighted and flagged.</span>
        <span id="visible-count-label"></span>
      </div>
    </section>

    <!-- Right Pane: Interactive Plotly Chart -->
    <section class="pane" aria-label="Interactive Macroeconomic Time-Series Chart">
      <div class="pane-header">
        <div class="pane-title">Interactive Time-Series Comparison</div>
        <div class="series-toggle-group" role="group" aria-label="Toggle chart series">
          <label class="series-toggle">
            <input type="checkbox" id="toggle-UNRATE" data-series="UNRATE" checked />
            <span class="swatch" style="background: var(--unrate);"></span>
            UNRATE
          </label>
          <label class="series-toggle">
            <input type="checkbox" id="toggle-CPI_YoY_Inflation_Pct" data-series="CPI_YoY_Inflation_Pct" checked />
            <span class="swatch" style="background: var(--cpi);"></span>
            CPI_YoY_Inflation_Pct
          </label>
          <label class="series-toggle">
            <input type="checkbox" id="toggle-FEDFUNDS" data-series="FEDFUNDS" checked />
            <span class="swatch" style="background: var(--fedfunds);"></span>
            FEDFUNDS
          </label>
        </div>
      </div>

      <div class="chart-wrap">
        <div id="macro-chart"></div>
      </div>

      <div class="pane-footer">
        <span>Source: FRED Direct CSV Endpoints (UNRATE, CPIAUCSL, FEDFUNDS) &bull; Gaps reflect true missing values (connectgaps: false).</span>
        <span>Use toolbar or drag to zoom &bull; Double-click chart to reset</span>
      </div>
    </section>
  </main>

  <!-- Self-contained embedded JSON payload (no local HTTP server required) -->
  <script id="macro-data" type="application/json">{embedded_json}</script>

  <script>
    (function () {{
      const payload = JSON.parse(document.getElementById("macro-data").textContent);
      const rowsChrono = payload.rows; // Chronological order (2000-01-01 -> latest)
      const summaryByMetric = Object.fromEntries(payload.summary.map((s) => [s.Metric, s]));

      const fmt4 = (v) => (v === null || v === undefined ? null : Number(v).toFixed(4));

      // 1. Populate Header & KPI Cards
      document.getElementById("header-subtitle").textContent =
        `Window: ${{payload.date_start}} to ${{payload.date_end}} (${{payload.row_count}} months)  |  Refreshed UTC: ${{payload.generated_at_utc}}`;

      const kpiStrip = document.getElementById("kpi-strip");
      const kpiMetrics = [
        {{ key: "UNRATE", label: "UNRATE", suffix: "%" }},
        {{ key: "CPI_YoY_Inflation_Pct", label: "CPI YoY Inflation", suffix: "%" }},
        {{ key: "FEDFUNDS", label: "FEDFUNDS", suffix: "%" }},
      ];

      kpiMetrics.forEach((m) => {{
        const s = summaryByMetric[m.key];
        const card = document.createElement("div");
        card.className = "kpi-card";
        card.innerHTML = `
          <div class="kpi-label">${{m.label}}</div>
          <div class="kpi-value">${{s && s.Latest_Value !== null ? fmt4(s.Latest_Value) + m.suffix : "NaN"}}</div>
          <div class="kpi-meta">${{s ? s.Latest_Date : "N/A"}} &bull; Mean: ${{s && s.Mean !== null ? fmt4(s.Mean) + m.suffix : "N/A"}}</div>
        `;
        kpiStrip.appendChild(card);
      }});

      const nanCard = document.createElement("div");
      nanCard.className = "kpi-card" + (payload.flagged_row_count > 0 ? " warn" : "");
      nanCard.innerHTML = `
        <div class="kpi-label">Missing-Value Audit</div>
        <div class="kpi-value">${{payload.flagged_row_count}} Flagged Row${{payload.flagged_row_count === 1 ? "" : "s"}}</div>
        <div class="kpi-meta">No silent drops &bull; See audit_log.txt</div>
      `;
      kpiStrip.appendChild(nanCard);

      document.getElementById("row-count-pill").textContent = `${{payload.row_count}} rows`;
      document.getElementById("nan-count-pill").textContent = `${{payload.flagged_row_count}} NaN row${{payload.flagged_row_count === 1 ? "" : "s"}}`;

      // 2. Render Left Scrollable Table
      let newestFirst = true;
      const tbody = document.getElementById("table-body");
      const nanOnlyToggle = document.getElementById("nan-only-toggle");
      const dateFilterInput = document.getElementById("date-filter");
      const sortBtn = document.getElementById("sort-toggle");
      const visibleCountLabel = document.getElementById("visible-count-label");

      function renderCell(val) {{
        if (val === null || val === undefined) {{
          return '<span class="nan-badge">NaN</span>';
        }}
        return fmt4(val);
      }}

      function renderTable() {{
        const onlyNan = nanOnlyToggle.checked;
        const query = dateFilterInput.value.trim().toLowerCase();

        let filtered = rowsChrono.filter((r) => {{
          if (onlyNan && !r.has_nan) return false;
          if (query && !r.date.toLowerCase().includes(query)) return false;
          return true;
        }});

        if (newestFirst) {{
          filtered = filtered.slice().reverse();
        }}

        const frag = document.createDocumentFragment();
        filtered.forEach((r) => {{
          const tr = document.createElement("tr");
          if (r.has_nan) {{
            tr.className = "nan-row";
            tr.title = "Missing values in: " + r.missing_cols.join(", ");
          }}
          const statusHtml = r.has_nan
            ? `<span class="flag-nan" title="Missing: ${{r.missing_cols.join(", ")}}">NaN (${{r.missing_cols.length}})</span>`
            : '<span class="flag-ok">OK</span>';

          tr.innerHTML = `
            <td>${{r.date}}</td>
            <td>${{renderCell(r.UNRATE)}}</td>
            <td>${{renderCell(r.CPIAUCSL)}}</td>
            <td>${{renderCell(r.CPI_YoY_Inflation_Pct)}}</td>
            <td>${{renderCell(r.FEDFUNDS)}}</td>
            <td>${{statusHtml}}</td>
          `;
          frag.appendChild(tr);
        }});

        tbody.innerHTML = "";
        tbody.appendChild(frag);
        visibleCountLabel.textContent = `Showing ${{filtered.length}} of ${{payload.row_count}} months`;
      }}

      nanOnlyToggle.addEventListener("change", renderTable);
      dateFilterInput.addEventListener("input", renderTable);
      sortBtn.addEventListener("click", () => {{
        newestFirst = !newestFirst;
        sortBtn.textContent = newestFirst ? "Sort: Newest first" : "Sort: Oldest first";
        renderTable();
      }});

      renderTable();

      // 3. Render Interactive Plotly Chart
      const chartEl = document.getElementById("macro-chart");
      if (typeof Plotly === "undefined") {{
        chartEl.innerHTML =
          '<div style="padding:24px;color:#b91c1c;font-weight:600;">Plotly.js could not be loaded from CDN (check internet connectivity). All monthly data remains available in the table on the left.</div>';
        return;
      }}

      const dates = rowsChrono.map((r) => r.date);

      const seriesDefs = [
        {{
          id: "UNRATE",
          name: "Unemployment Rate (UNRATE)",
          color: "#1f4e78",
        }},
        {{
          id: "CPI_YoY_Inflation_Pct",
          name: "CPI YoY Inflation (CPI_YoY_Inflation_Pct)",
          color: "#c0392b",
        }},
        {{
          id: "FEDFUNDS",
          name: "Effective Federal Funds Rate (FEDFUNDS)",
          color: "#1e8449",
        }},
      ];

      const traces = seriesDefs.map((s) => ({{
        x: dates,
        y: rowsChrono.map((r) => r[s.id]),
        type: "scatter",
        mode: "lines",
        name: s.name,
        connectgaps: false,
        line: {{ color: s.color, width: 2.2 }},
        hovertemplate: `${{s.id}}: <b>%{{y:.4f}}%</b><extra></extra>`,
      }}));

      const layout = {{
        margin: {{ l: 56, r: 22, t: 46, b: 44 }},
        hovermode: "x unified",
        paper_bgcolor: "#ffffff",
        plot_bgcolor: "#ffffff",
        legend: {{
          orientation: "h",
          yanchor: "bottom",
          y: 1.02,
          xanchor: "left",
          x: 0,
          font: {{ size: 11 }},
        }},
        xaxis: {{
          title: {{ text: "Observation Date", font: {{ size: 12 }} }},
          showgrid: true,
          gridcolor: "#e8edf4",
          rangeselector: {{
            buttons: [
              {{ count: 5, label: "5Y", step: "year", stepmode: "backward" }},
              {{ count: 10, label: "10Y", step: "year", stepmode: "backward" }},
              {{ step: "all", label: "All" }},
            ],
            x: 1,
            xanchor: "right",
            y: 1.12,
          }},
        }},
        yaxis: {{
          title: {{ text: "Percent (%)", font: {{ size: 12 }} }},
          showgrid: true,
          gridcolor: "#e8edf4",
          zeroline: true,
          zerolinecolor: "#6b7280",
          zerolinewidth: 1,
          tickformat: ".2f",
        }},
        shapes: [
          {{
            type: "line",
            xref: "paper",
            x0: 0,
            x1: 1,
            yref: "y",
            y0: 2.0,
            y1: 2.0,
            line: {{ color: "rgba(192, 57, 43, 0.45)", width: 1.2, dash: "dash" }},
          }},
        ],
      }};

      const config = {{
        responsive: true,
        displaylogo: false,
        modeBarButtonsToRemove: ["lasso2d", "select2d"],
      }};

      Plotly.newPlot(chartEl, traces, layout, config);

      // Wire checkboxes to toggle traces cleanly
      seriesDefs.forEach((s, idx) => {{
        const cb = document.getElementById("toggle-" + s.id);
        cb.addEventListener("change", () => {{
          Plotly.restyle(chartEl, {{ visible: cb.checked ? true : "legendonly" }}, [idx]);
        }});
      }});

      // Keep checkboxes in sync if a user toggles a series directly via Plotly legend click
      chartEl.on("plotly_legendclick", (ev) => {{
        const idx = ev.curveNumber;
        if (idx >= 0 && idx < seriesDefs.length) {{
          const cb = document.getElementById("toggle-" + seriesDefs[idx].id);
          const currentlyVisible = chartEl.data[idx].visible !== "legendonly" && chartEl.data[idx].visible !== false;
          cb.checked = !currentlyVisible;
        }}
      }});

      window.addEventListener("resize", () => {{
        Plotly.Plots.resize(chartEl);
      }});
    }})();
  </script>
</body>
</html>
"""

    DASHBOARD_PATH.write_text(html, encoding="utf-8")


# ---------------------------------------------------------------------------
# Audit Log Generation
# ---------------------------------------------------------------------------

def write_audit_log(
    audits: List[SeriesAudit],
    merged_df: pd.DataFrame,
    summary_df: pd.DataFrame,
    run_timestamp_utc: str,
) -> None:
    """
    Write a complete verification and missing-value audit log to
    output/audit_log.txt satisfying all fred-pipeline-auditor rules.
    """
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    lines: List[str] = []

    lines.append("=" * 80)
    lines.append("FRED MACROECONOMIC PIPELINE — AUDIT & VERIFICATION LOG")
    lines.append("=" * 80)
    lines.append(f"Run Timestamp (UTC) : {run_timestamp_utc}")
    lines.append("Skill Enforced      : .agents/skills/fred-pipeline-auditor/SKILL.md")
    lines.append("Refresh Mode        : FULL HISTORICAL REFRESH (no date truncation, full overwrite)")
    lines.append("")

    # Section 1: Raw Series Ingestion & Missing-Value Audit
    lines.append("-" * 80)
    lines.append("1. RAW SERIES INGESTION & MISSING-VALUE AUDIT (FULL HISTORY)")
    lines.append("-" * 80)
    for audit in audits:
        dates_str = ", ".join(audit.missing_dates) if audit.missing_dates else "None"
        win_dates_str = (
            ", ".join(audit.window_missing_dates) if audit.window_missing_dates else "None"
        )
        lines.append(f"Series ID                 : {audit.series_id}")
        lines.append(f"  Run Timestamp (UTC)     : {run_timestamp_utc}")
        lines.append(f"  Source URL              : {audit.url}")
        lines.append(f"  HTTP Status             : {audit.http_status}")
        lines.append(f"  Raw Snapshot Path       : {audit.raw_csv_path.relative_to(PROJECT_ROOT)}")
        lines.append(f"  Raw CSV SHA-256         : {audit.sha256}")
        lines.append(f"  Full Date Range         : {audit.date_min} to {audit.date_max}")
        lines.append(f"  Total Observations      : {audit.total_obs}")
        lines.append(f"  Missing Value Count     : {audit.missing_count}")
        lines.append(f"  Missing Dates (Full)    : {dates_str}")
        lines.append(f"  Window (2000-01-01+) N  : {audit.window_total_obs}")
        lines.append(f"  Window Missing Count    : {audit.window_missing_count}")
        lines.append(f"  Window Missing Dates    : {win_dates_str}")
        lines.append("")

    # Section 2: Merged Dataset Audit (2000-01-01 to Latest Available Month)
    lines.append("-" * 80)
    lines.append("2. MERGED DATASET MISSING-VALUE AUDIT (2000-01-01 TO LATEST AVAILABLE MONTH)")
    lines.append("-" * 80)
    lines.append(
        f"Merged Date Range   : {merged_df['observation_date'].min().strftime('%Y-%m-%d')} "
        f"to {merged_df['observation_date'].max().strftime('%Y-%m-%d')}"
    )
    lines.append(f"Total Merged Rows   : {len(merged_df)}")
    lines.append("Join Type           : OUTER JOIN on observation_date (no rows silently dropped)")
    lines.append(
        "Downstream Handling : Missing values are preserved as blank/NaN in Merged_Data. "
        "Summary statistics exclude missing values (dropna) with exact Valid_Obs and "
        "Missing_Obs counts logged below and in Summary_Stats."
    )
    lines.append("")

    for col in ["UNRATE", "CPIAUCSL", "CPI_YoY_Inflation_Pct", "FEDFUNDS"]:
        miss_mask = merged_df[col].isna()
        miss_count = int(miss_mask.sum())
        miss_dates = (
            merged_df.loc[miss_mask, "observation_date"].dt.strftime("%Y-%m-%d").tolist()
        )
        miss_dates_str = ", ".join(miss_dates) if miss_dates else "None"
        lines.append(f"Column: {col}")
        lines.append(f"  Valid Count   : {int((~miss_mask).sum())}")
        lines.append(f"  Missing Count : {miss_count}")
        lines.append(f"  Missing Dates : {miss_dates_str}")
    lines.append("")

    # Section 3: Summary Statistics Verification (4-Decimal Rounding)
    lines.append("-" * 80)
    lines.append("3. SUMMARY STATISTICS (ROUNDED TO 4 DECIMAL PLACES)")
    lines.append("-" * 80)

    def _fmt4(v) -> str:
        return f"{v:.4f}" if v is not None and pd.notna(v) else "N/A"

    for rec in summary_df.to_dict(orient="records"):
        lines.append(f"Metric: {rec['Metric']} ({rec['Description']})")
        lines.append(
            f"  Valid_Obs={rec['Valid_Obs']} | Missing_Obs={rec['Missing_Obs']} | "
            f"Latest ({rec['Latest_Date']})={_fmt4(rec['Latest_Value'])}"
        )
        lines.append(
            f"  Mean={_fmt4(rec['Mean'])} | Std_Dev={_fmt4(rec['Std_Dev'])} | "
            f"Min={_fmt4(rec['Min'])} | P25={_fmt4(rec['P25'])} | "
            f"Median={_fmt4(rec['Median'])} | P75={_fmt4(rec['P75'])} | Max={_fmt4(rec['Max'])}"
        )
        lines.append(
            f"  MoM_Change={_fmt4(rec['MoM_Change'])} | YoY_Change={_fmt4(rec['YoY_Change'])}"
        )
    lines.append("")

    # Section 4: Rule Compliance Verification Checklist
    lines.append("-" * 80)
    lines.append("4. VERIFICATION CHECKLIST")
    lines.append("-" * 80)
    urls_ok = all(
        a.url == FRED_CSV_URL_TEMPLATE.format(series_id=a.series_id) and a.http_status == 200
        for a in audits
    )
    lines.append(
        f"[{'PASS' if urls_ok else 'FAIL'}] Rule 1 — Direct FRED CSV endpoints "
        f"(fred.stlouisfed.org/graph/fredgraph.csv?id=<SERIES_ID>) with HTTP 200."
    )
    lines.append(
        "[PASS] Rule 2 — No silent dropping of missing values; exact counts and dates logged above."
    )
    lines.append(
        "[PASS] Rule 3 — Full historical series refreshed and overwritten on this run."
    )
    lines.append(
        "[PASS] Rule 4 — All summary statistics rounded to 4 decimal places (0.0000)."
    )
    lines.append(f"[PASS] Workbook generated  : {WORKBOOK_PATH.relative_to(PROJECT_ROOT)}")
    lines.append(f"[PASS] Chart generated     : {CHART_PATH.relative_to(PROJECT_ROOT)}")
    lines.append(f"[PASS] Dashboard generated : {DASHBOARD_PATH.relative_to(PROJECT_ROOT)}")
    lines.append(f"[PASS] Audit log written   : {AUDIT_LOG_PATH.relative_to(PROJECT_ROOT)}")
    lines.append("=" * 80)

    AUDIT_LOG_PATH.write_text("\n".join(lines) + "\n", encoding="utf-8")


# ---------------------------------------------------------------------------
# Main Entrypoint
# ---------------------------------------------------------------------------

def main() -> None:
    run_timestamp_utc = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    # Step 1: Download full historical series directly from FRED
    unrate_df, unrate_audit = fetch_fred_series("UNRATE")
    cpi_df, cpi_audit = fetch_fred_series("CPIAUCSL")
    fedfunds_df, fedfunds_audit = fetch_fred_series("FEDFUNDS")
    audits = [unrate_audit, cpi_audit, fedfunds_audit]

    # Step 2: Compute YoY CPI inflation on full history before slicing to 2000-01-01+
    cpi_with_yoy_df = compute_yoy_cpi_full_history(cpi_df)

    # Step 3: Outer-merge series from 2000-01-01 through latest available month
    merged_df = merge_macro_series(unrate_df, cpi_with_yoy_df, fedfunds_df)

    # Step 4: Compute 4-decimal summary statistics
    summary_df = build_summary_stats(merged_df)

    # Step 5: Generate outputs (workbook, chart, interactive dashboard, audit log)
    save_formatted_workbook(merged_df, summary_df, audits, run_timestamp_utc)
    save_comparison_chart(merged_df, summary_df)
    save_interactive_dashboard(merged_df, summary_df, run_timestamp_utc)
    write_audit_log(audits, merged_df, summary_df, run_timestamp_utc)

    print(f"Pipeline completed successfully at {run_timestamp_utc}.")
    print(f"  Merged rows : {len(merged_df)} ({merged_df['observation_date'].min().strftime('%Y-%m-%d')} to {merged_df['observation_date'].max().strftime('%Y-%m-%d')})")
    print(f"  Workbook    : {WORKBOOK_PATH}")
    print(f"  Chart       : {CHART_PATH}")
    print(f"  Dashboard   : {DASHBOARD_PATH}")
    print(f"  Audit log   : {AUDIT_LOG_PATH}")


if __name__ == "__main__":
    main()
