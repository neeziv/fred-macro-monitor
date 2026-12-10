---
name: fred-pipeline-auditor
description: >-
  Defines mandatory data-engineering and auditing rules for building, updating,
  or reviewing FRED macroeconomic data pipelines. Use this skill whenever the
  user asks to create, modify, run, or audit a FRED data ingestion, processing,
  or reporting pipeline.
---

# FRED Pipeline Auditor

Follow these four mandatory rules whenever building, modifying, or auditing any FRED macroeconomic data pipeline in this repository.

## Mandatory Pipeline Rules

### 1. Direct Raw CSV Ingestion
- Fetch raw series CSVs directly from:
  ```text
  https://fred.stlouisfed.org/graph/fredgraph.csv?id=<SERIES_ID>
  ```
- Do not use third-party mirrors, scraped HTML endpoints, or unofficial proxies.
- Validate the response (HTTP 200 and expected date + `<SERIES_ID>` columns) before downstream processing.

### 2. Audit Missing Values — Never Silently Drop
- Never silently drop, filter out, or impute missing observations—including FRED's literal `.` placeholder, empty strings, `NaN`, or `null`.
- Record an audit entry for every processed series in `output/audit_log.txt` (create the `output/` directory if it does not exist).
- Each audit entry must include:
  - Run timestamp (UTC ISO-8601) and `<SERIES_ID>`
  - Total observation count
  - Exact count of missing values
  - Complete list of affected observation dates (or `None` when missing count is `0`)
- If downstream calculations exclude missing values (e.g., computing summary statistics), log that handling explicitly alongside the missing counts and dates in `output/audit_log.txt`.

### 3. Full Historical Refresh on Every Run
- Fetch and replace the **entire** historical series on every pipeline execution.
- Never perform incremental/append-only fetches, date-windowed deltas (`cosd`/`coed` truncation), or stale local caching that skips historical dates.
- Full refreshes ensure upstream BLS, BEA, and FRED statistical revisions and benchmark restatements are faithfully captured.

### 4. Round Summary Statistics to Four Decimal Places
- Perform intermediate calculations at full floating-point (or `Decimal`) precision.
- Round all emitted summary statistics (e.g., mean, median, std, min, max, latest value, MoM/YoY changes, percentiles) to **4 decimal places** (`0.0000`) in saved outputs, tables, and reports.

## Verification Checklist

Before completing any pipeline task, verify:
1. All download URLs match `https://fred.stlouisfed.org/graph/fredgraph.csv?id=<SERIES_ID>` with no date-range truncation.
2. Re-running the pipeline performs a full historical overwrite rather than appending to prior downloads.
3. `output/audit_log.txt` exists after a run and contains exact missing-value counts and every missing observation date for each series.
4. All summary statistics in generated outputs are rounded to exactly 4 decimal places.
