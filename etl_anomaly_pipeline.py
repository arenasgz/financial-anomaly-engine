import logging
import sqlite3
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import List, Tuple

import numpy as np
import pandas as pd

# Configure execution logging
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-8s | %(message)s",
)


# Centralized configuration for file paths and statistical threshold
@dataclass
class PipelineConfig:
    input_dir: Path
    db_path: Path
    output_report: Path
    zscore_threshold: float = 2.5


class DataIngestor:
    """Consolidates, cleans, and standardizes multiple CSV and Excel files."""

    REQUIRED_COLUMNS = {"transaction_id", "date", "category", "vendor", "amount"}

    # Scan input directory and validate schemas across CSV/Excel files
    @classmethod
    def process_files(cls, directory: Path) -> pd.DataFrame:
        files = list(directory.glob("*.csv")) + list(directory.glob("*.xlsx"))
        if not files:
            logging.warning(f"No input files found in {directory}")
            return pd.DataFrame()

        dataframes: List[pd.DataFrame] = []
        for file_path in files:
            try:
                df = (
                    pd.read_csv(file_path)
                    if file_path.suffix.lower() == ".csv"
                    else pd.read_excel(file_path)
                )
                df.columns = [col.strip().lower().replace(" ", "_") for col in df.columns]

                if not cls.REQUIRED_COLUMNS.issubset(df.columns):
                    logging.warning(f"Skipped file due to invalid schema: {file_path.name}")
                    continue

                df["source_file"] = file_path.name
                dataframes.append(df)
            except Exception as exc:
                logging.error(f"Failed to read {file_path.name}: {exc}")

        if not dataframes:
            return pd.DataFrame()

        consolidated_df = pd.concat(dataframes, ignore_index=True)
        return cls._clean_data(consolidated_df)

    # Remove duplicates, strip currency symbols, and standardize dates/strings
    @staticmethod
    def _clean_data(df: pd.DataFrame) -> pd.DataFrame:
        df = df.drop_duplicates(subset=["transaction_id"]).copy()

        df["amount"] = (
            df["amount"]
            .astype(str)
            .str.replace(r"[$,\s]", "", regex=True)
            .pipe(pd.to_numeric, errors="coerce")
        )

        df["date"] = pd.to_datetime(df["date"], errors="coerce")
        df["category"] = df["category"].fillna("UNCATEGORIZED").str.strip().str.upper()
        df["vendor"] = df["vendor"].fillna("UNKNOWN").str.strip().str.upper()

        clean_df = df.dropna(subset=["date", "amount"]).copy()
        clean_df["date_str"] = clean_df["date"].dt.strftime("%Y-%m-%d")
        clean_df["month"] = clean_df["date"].dt.to_period("M").astype(str)

        logging.info(f"Clean records ready for warehouse ingestion: {len(clean_df)}")
        return clean_df


class WarehouseManager:
    """Manages historical storage in SQLite with idempotent upsert operations."""

    def __init__(self, db_path: Path):
        self.db_path = db_path
        self._initialize_schema()

    # Create transactions table if it does not exist
    def _initialize_schema(self) -> None:
        with sqlite3.connect(self.db_path) as conn:
            conn.execute("""
                CREATE TABLE IF NOT EXISTS transactions (
                    transaction_id TEXT PRIMARY KEY,
                    date TEXT NOT NULL,
                    month TEXT NOT NULL,
                    category TEXT NOT NULL,
                    vendor TEXT NOT NULL,
                    amount REAL NOT NULL,
                    source_file TEXT,
                    ingested_at TEXT NOT NULL
                )
            """)

    # Insert new records or update existing ones on primary key conflict
    def upsert_transactions(self, df: pd.DataFrame) -> int:
        if df.empty:
            return 0

        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        records = [
            (
                str(row.transaction_id),
                row.date_str,
                row.month,
                row.category,
                row.vendor,
                float(row.amount),
                row.source_file,
                timestamp,
            )
            for row in df.itertuples()
        ]

        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.executemany("""
                INSERT INTO transactions (
                    transaction_id, date, month, category, vendor, amount, source_file, ingested_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(transaction_id) DO UPDATE SET
                    amount = excluded.amount,
                    category = excluded.category,
                    vendor = excluded.vendor,
                    ingested_at = excluded.ingested_at
            """, records)
            return cursor.rowcount

    # Retrieve full historical ledger for statistical modeling
    def fetch_historical_data(self) -> pd.DataFrame:
        with sqlite3.connect(self.db_path) as conn:
            return pd.read_sql_query("SELECT * FROM transactions", conn)


class AnomalyDetector:
    """Identifies statistical outliers per category using Z-Score analysis."""

    # Compute category mean/std, flag outliers, and aggregate monthly KPIs
    @staticmethod
    def analyze(df: pd.DataFrame, z_threshold: float) -> Tuple[pd.DataFrame, pd.DataFrame]:
        if df.empty:
            return df, pd.DataFrame()

        category_stats = df.groupby("category")["amount"].agg(["mean", "std", "count"]).reset_index()
        analyzed_df = df.merge(category_stats, on="category", how="left")

        # Calculate Z-Score while preventing division by zero
        analyzed_df["z_score"] = np.where(
            analyzed_df["std"] > 0,
            (analyzed_df["amount"] - analyzed_df["mean"]) / analyzed_df["std"],
            0.0,
        ).round(2)

        analyzed_df["is_anomaly"] = analyzed_df["z_score"].abs() >= z_threshold
        analyzed_df["alert_reason"] = np.where(
            analyzed_df["is_anomaly"],
            "Significant statistical deviation vs. category mean",
            "Normal",
        )

        # Build executive summary grouped by month and category
        kpi_summary = (
            analyzed_df.groupby(["month", "category"])
            .agg(
                total_transactions=("transaction_id", "count"),
                total_spend=("amount", "sum"),
                avg_ticket=("amount", "mean"),
                anomalies_flagged=("is_anomaly", "sum"),
            )
            .reset_index()
            .round(2)
        )

        return analyzed_df, kpi_summary


class ExecutiveReporter:
    """Exports a multi-sheet executive Excel workbook with visual anomaly alerts."""

    # Write KPI summary, flagged anomalies, and full ledger with conditional formatting
    @staticmethod
    def export(detail_df: pd.DataFrame, kpi_df: pd.DataFrame, output_path: Path) -> None:
        anomalies_df = detail_df[detail_df["is_anomaly"]].sort_values(by="z_score", ascending=False)

        with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
            kpi_df.to_excel(writer, sheet_name="Executive_Summary", index=False)
            anomalies_df.to_excel(writer, sheet_name="Anomaly_Alerts", index=False)
            detail_df.to_excel(writer, sheet_name="Consolidated_Ledger", index=False)

            workbook = writer.book
            alert_format = workbook.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006"})
            currency_format = workbook.add_format({"num_format": "$#,##0.00"})

            # Highlight flagged rows and format currency column
            ws_alerts = writer.sheets["Anomaly_Alerts"]
            ws_alerts.set_column("F:F", 15, currency_format)
            if len(anomalies_df) > 0:
                ws_alerts.conditional_format(
                    1,
                    0,
                    len(anomalies_df),
                    len(anomalies_df.columns) - 1,
                    {"type": "no_blanks", "format": alert_format},
                )

        logging.info(f"Executive report generated at: {output_path}")


# Orchestrate the end-to-end ETL and reporting pipeline
def main() -> None:
    config = PipelineConfig(
        input_dir=Path("./raw_data"),
        db_path=Path("./operational_warehouse.db"),
        output_report=Path("./Executive_Anomaly_Report.xlsx"),
        zscore_threshold=2.5,
    )

    new_records_df = DataIngestor.process_files(config.input_dir)
    warehouse = WarehouseManager(config.db_path)
    synced_rows = warehouse.upsert_transactions(new_records_df)
    logging.info(f"Database synchronized ({synced_rows} records upserted).")

    historical_df = warehouse.fetch_historical_data()
    analyzed_df, kpi_df = AnomalyDetector.analyze(historical_df, config.zscore_threshold)
    ExecutiveReporter.export(analyzed_df, kpi_df, config.output_report)


if __name__ == "__main__":
    main()