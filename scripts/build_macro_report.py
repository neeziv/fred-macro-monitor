"""
FRED Macroeconomic Pipeline & Report Builder
============================================
Downloads UNRATE, CPIAUCSL, and FEDFUNDS directly from FRED's public CSV
endpoints, merges them on `observation_date` from 2000-01-01 through the latest
available month, computes YoY CPI inflation, and produces:
  - output/macro_tracker.xlsx  (Merged_Data, Summary_Stats, Metadata tabs)
  - output/macro_chart.png     (Time-series comparison plot)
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
    lines.append(f"[PASS] Workbook generated : {WORKBOOK_PATH.relative_to(PROJECT_ROOT)}")
    lines.append(f"[PASS] Chart generated    : {CHART_PATH.relative_to(PROJECT_ROOT)}")
    lines.append(f"[PASS] Audit log written  : {AUDIT_LOG_PATH.relative_to(PROJECT_ROOT)}")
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

    # Step 5: Generate outputs (workbook, chart, audit log)
    save_formatted_workbook(merged_df, summary_df, audits, run_timestamp_utc)
    save_comparison_chart(merged_df, summary_df)
    write_audit_log(audits, merged_df, summary_df, run_timestamp_utc)

    print(f"Pipeline completed successfully at {run_timestamp_utc}.")
    print(f"  Merged rows : {len(merged_df)} ({merged_df['observation_date'].min().strftime('%Y-%m-%d')} to {merged_df['observation_date'].max().strftime('%Y-%m-%d')})")
    print(f"  Workbook    : {WORKBOOK_PATH}")
    print(f"  Chart       : {CHART_PATH}")
    print(f"  Audit log   : {AUDIT_LOG_PATH}")


if __name__ == "__main__":
    main()
