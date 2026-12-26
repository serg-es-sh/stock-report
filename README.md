# Stock Report — What to Reorder and What to Liquidate in One Command

> [Leer en español](README.es.md)

Lightweight Python automation that turns ~2 hours of weekly manual ERP spreadsheet wrangling into an actionable inventory report in **~2 seconds**. ABC/XYZ runs under the hood; the business owner gets clear action sheets: **Reorder Now**, **Liquidate**, and **Data Quality**.

> *Note: Sample datasets represent the fictional distributor "Suministros Atlántico" and are deterministically generated via `generate_data.py`.*

## Before & After

| Dirty ERP Exports (`data/`) | Executive Summary (`out/`) |
| --- | --- |
| ![Before](docs/antes.png) | ![After](docs/despues.png) |

*(Place your screenshots in `docs/antes.png` and `docs/despues.png`; you can copy `out/stock_summary_2026-12-20.png` to `docs/despues.png`.)*

## Pipeline Overview

1. **Ingestion & Cleaning (`loader.py`, `quality.py`):** reads dirty sales CSVs (`;`, decimal commas, `latin-1`), warehouse stock XLSX (offset headers, merged cells, text units like `"12 uds"`, multi-location SKUs), and multi-sheet supplier tariffs (currency strings, duplicate SKUs keeping last row, inconsistent accents).
2. **Transparent Audit:** every corrected or discarded row is logged on the **Data Quality** sheet.
3. **Analytics (`analytics.py`):** ABC/XYZ classification, gross margin, 90-day coverage, reorder point with XYZ-based safety stock, suggested order quantity, dead stock, and overstock alerts.
4. **Output (`excel_builder.py`, `notifier.py`):** builds a 5-sheet formatted `.xlsx` (formula-free for full Excel/LibreOffice compatibility), a PNG executive dashboard, and optional Telegram or SMTP delivery.

## Quick Start

```bash
python -m venv .venv
# Linux / macOS:
source .venv/bin/activate
# Windows (PowerShell):
.\.venv\Scripts\Activate.ps1

pip install -r requirements.txt
python generate_data.py
python -m stock_report
```

CLI options:

```bash
python -m stock_report --locale en
python -m stock_report --input data/ --out out/ --date 2026-12-20
python -m stock_report --send telegram   # or email / both (requires .env)
```

Run tests:

```bash
python -m pytest
```

## Performance & Reproducibility

- **2 manual hours → ~2 seconds** (~20,000 sales rows and 300 SKUs processed in **1.72 s**).
- Fully deterministic output for the same `seed` in `config/generator.yaml`.

## Configuration & Localization

- `config/settings.yaml`: default locale (`es` or `en`), ABC/XYZ cutoffs, safety stock days, dead-stock and overstock thresholds.
- `config/mapping.yaml`: source filenames, column names, delimiters, encodings, and supplier sheet names.
- `locales/es.yaml` & `locales/en.yaml`: all UI labels, Excel sheet names, headers, and notification templates.
- `.env`: copy `.env.example` to `.env` for Telegram Bot API or SMTP credentials. Never commit `.env`.

## Scheduled Execution

**Linux / macOS (`cron`, Mondays at 07:30):**

```cron
30 7 * * 1 cd /path/to/stock-report && /path/to/stock-report/.venv/bin/python -m stock_report --send telegram >> /path/to/stock-report/cron.log 2>&1
```

**Windows (Task Scheduler):**

1. Create a weekly task (Monday, 07:30).
2. Action: **Start a program**.
3. Program/script: `D:\path\to\stock-report\.venv\Scripts\python.exe`
4. Arguments: `-m stock_report --send telegram`
5. Start in: `D:\path\to\stock-report`

## Adapting to Your ERP

1. Drop your sales, warehouse stock, and supplier tariff exports into `data/`.
2. Update column names, delimiters, encoding, and header row in `config/mapping.yaml` (no code changes required).
3. Tune coverage, safety stock, and dead-stock rules in `config/settings.yaml`.
4. Set `sku.pad_length: null` if your ERP uses alphanumeric SKUs without leading-zero padding.
5. Need direct ERP API/SQL connectors or supplier MOQ rounding? Extend `loader.py` and `analytics.py` cleanly without changing the output layer.
