# Automated ETL Pipeline & Financial Anomaly Detection Engine

An end-to-end data engineering and analytics pipeline built in Python. It automates the ingestion of messy multi-source spreadsheets (CSV/Excel), normalizes and stores historical records in a relational SQLite warehouse using idempotent upserts, applies Z-Score statistical modeling to flag anomalous expenses, and exports an executive-ready Excel report.

## Key Features
* **Multi-Source Schema Validation & Cleaning:** Consolidates CSV and Excel files, strips currency formatting via regex, handles missing values, and removes duplicate transaction IDs.
* **Idempotent Data Warehousing:** Uses SQLite `ON CONFLICT DO UPDATE` (upserts) so re-running the pipeline never duplicates historical records.
* **Statistical Outlier Detection:** Computes category-level mean and standard deviation using `NumPy` and `Pandas` to flag transactions exceeding a configurable Z-Score threshold.
* **Automated Executive Reporting:** Generates a multi-tab Excel workbook (`Executive_Summary`, `Anomaly_Alerts`, `Consolidated_Ledger`) with currency formatting and conditional highlighting.

## Tech Stack
* **Language:** Python 3.10+
* **Data Manipulation & Math:** Pandas, NumPy
* **Database:** SQLite3
* **Reporting:** XlsxWriter, OpenPyXL
