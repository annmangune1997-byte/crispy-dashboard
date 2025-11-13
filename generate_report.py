#!/usr/bin/env python3
"""
generate_report.py
Usage:
  python generate_report.py /path/to/cleaned_data.xlsx
Produces:
  ./auto_reports/branch_monthly_summary_YYYYMMDD_HHMMSS.csv / .xlsx
Requirements:
  pip install polars pandas openpyxl xlsxwriter
"""
import sys, os, glob
from pathlib import Path
from datetime import datetime
import logging

try:
    import polars as pl
    HAS_POLARS = True
except Exception:
    HAS_POLARS = False

import pandas as pd

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
OUT_DIR = Path("./auto_reports")
OUT_DIR.mkdir(parents=True, exist_ok=True)

def read_table(path):
    path = Path(path)
    logging.info(f"Reading {path}")
    if path.suffix.lower() in [".csv"]:
        if HAS_POLARS:
            return pl.read_csv(str(path))
        else:
            return pl.from_pandas(pd.read_csv(path))
    elif path.suffix.lower() in [".xlsx", ".xls"]:
        df = pd.read_excel(path, engine="openpyxl")
        if HAS_POLARS:
            return pl.from_pandas(df)
        else:
            return pl.from_pandas(df)
    else:
        raise ValueError("Unsupported file type: " + str(path))

def load_all(input_path):
    p = Path(input_path)
    if p.is_file():
        dfs = [read_table(p)]
    elif p.is_dir():
        files = sorted(glob.glob(str(p / "*.csv")) + glob.glob(str(p / "*.xlsx")) + glob.glob(str(p / "*.xls")))
        if not files:
            raise FileNotFoundError("No CSV/XLSX files found in folder: " + str(p))
        dfs = [read_table(f) for f in files]
    else:
        raise FileNotFoundError("Path not found: " + str(p))
    df = pl.concat(dfs, how="vertical", rechunk=True)
    return df

def standardize_and_clean(df):
    cols = [c.lower().strip().replace(" ", "_") for c in df.columns]
    df.columns = cols
    expected = ["month","year","branch","channel","sales","orders","average_order_value"]
    for col in expected:
        if col not in df.columns:
            df = df.with_column(pl.lit(None).alias(col))
    df = df.with_columns([
        pl.col("month").cast(pl.Utf8),
        pl.col("year").cast(pl.Int64),
        pl.col("branch").cast(pl.Utf8),
        pl.col("channel").cast(pl.Utf8),
        pl.col("sales").cast(pl.Float64).fill_null(0.0),
        pl.col("orders").cast(pl.Int64).fill_null(0),
        pl.col("average_order_value").cast(pl.Float64)
    ])
    df = df.with_column(
        pl.when(pl.col("average_order_value").is_null() & (pl.col("orders") > 0))
          .then((pl.col("sales") / pl.col("orders")).round(2))
          .otherwise(pl.col("average_order_value"))
          .alias("average_order_value")
    )
    df = df.with_column(pl.col("average_order_value").fill_null(0.0))
    month_map = {'jan':1,'feb':2,'mar':3,'apr':4,'may':5,'jun':6,'jul':7,'aug':8,'sep':9,'oct':10,'nov':11,'dec':12}
    df = df.with_column(pl.col("month").str.slice(0,3).str.to_lowercase().alias("month_3"))
    df = df.with_column(pl.col("month_3").apply(lambda s: month_map.get(s, 0)).alias("month_number"))
    df = df.with_column((pl.col("year").cast(pl.Utf8) + "-" + pl.col("month_number").cast(pl.Utf8).str.zfill(2)).alias("year_month"))
    df = df.with_columns([pl.col("branch").str.strip().alias("branch"), pl.col("channel").str.strip().alias("channel")])
    return df

def summarize_monthly(df):
    grp = df.groupby(["branch","channel","year","month_number","month","year_month"], maintain_order=True).agg([
        pl.sum("sales").alias("total_sales"),
        pl.sum("orders").alias("total_orders"),
        pl.mean("average_order_value").round(2).alias("avg_order_value")
    ])
    grp = grp.sort(["branch","channel","month_number","year"])
    try:
        grp = grp.with_column((pl.col("total_sales").pct_change().over(["branch","channel","month_number"]).alias("yoy_percent_change")))
    except Exception:
        grp = grp.with_column(pl.lit(None).alias("yoy_percent_change"))
    return grp

def save_outputs(grp, raw_df):
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    base = f"branch_monthly_summary_{ts}"
    csv_path = OUT_DIR / (base + ".csv")
    xlsx_path = OUT_DIR / (base + ".xlsx")
    grp.write_csv(str(csv_path))
    pd_grp = grp.to_pandas(); pd_raw = raw_df.to_pandas()
    with pd.ExcelWriter(str(xlsx_path), engine="xlsxwriter") as writer:
        pd_raw.to_excel(writer, sheet_name="raw_data", index=False)
        pd_grp.to_excel(writer, sheet_name="monthly_summary", index=False)
    return csv_path, xlsx_path

def main(path_in):
    df = load_all(path_in)
    logging.info(f"Initial rows: {df.shape[0]}")
    df_clean = standardize_and_clean(df)
    summary = summarize_monthly(df_clean)
    summary = summary.with_column(pl.col("yoy_percent_change").cast(pl.Float64).round(4))
    csv_path, xlsx_path = save_outputs(summary, df_clean)
    print("Outputs:", csv_path, xlsx_path)

if __name__=="__main__":
    if len(sys.argv) < 2:
        print("Usage: python generate_report.py /path/to/cleaned_data.xlsx")
        sys.exit(1)
    main(sys.argv[1])
