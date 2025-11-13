#!/usr/bin/env python3
"""
extended_reports.py
Creates master Excel with sheets and per-branch files + JSON from cleaned_data.xlsx
"""
import pandas as pd
from pathlib import Path
from datetime import datetime
import json

INFILE = "samples/cleaned_data.xlsx"
OUTDIR = Path("auto_reports_extended")
OUTDIR.mkdir(parents=True, exist_ok=True)

xls = pd.ExcelFile(INFILE)
df = pd.concat([pd.read_excel(INFILE, sheet_name=sh) for sh in xls.sheet_names], ignore_index=True)
df.columns = [str(c).strip().lower().replace(" ", "_") for c in df.columns]
for col in ["month","year","branch","channel","sales","orders","average_order_value"]:
    if col not in df.columns:
        df[col] = pd.NA
df["sales"] = pd.to_numeric(df["sales"], errors="coerce").fillna(0.0)
df["orders"] = pd.to_numeric(df["orders"], errors="coerce").fillna(0).astype(int)
df["average_order_value"] = pd.to_numeric(df.get("average_order_value"), errors="coerce")
mask = df["average_order_value"].isna() & (df["orders"]>0)
df.loc[mask, "average_order_value"] = (df.loc[mask, "sales"] / df.loc[mask, "orders"]).round(2)
df["average_order_value"] = df["average_order_value"].fillna(0.0)
month_map = {'jan':1,'feb':2,'mar':3,'apr':4,'may':5,'jun':6,'jul':7,'aug':8,'sep':9,'oct':10,'nov':11,'dec':12}
df["month_3"] = df["month"].str[:3].str.lower()
df["month_number"] = df["month_3"].map(month_map).fillna(0).astype(int)
df["year_month"] = df["year"].astype(str) + "-" + df["month_number"].apply(lambda x: f"{x:02d}")

summary = df.groupby(["branch","channel","year","month_number","month","year_month"], dropna=False).agg({
    "sales":"sum","orders":"sum","average_order_value":"mean"
}).reset_index().rename(columns={"sales":"total_sales","orders":"total_orders","average_order_value":"avg_order_value"})
summary["total_sales"] = summary["total_sales"].round(2)
summary["avg_order_value"] = summary["avg_order_value"].round(2)
summary = summary.sort_values(["branch","channel","month_number","year"])
summary["yoy_percent_change"] = pd.NA
for (branch, channel, month_num), grp in summary.groupby(["branch","channel","month_number"]):
    grp = grp.sort_values("year")
    grp["yoy_percent_change"] = grp["total_sales"].pct_change().replace([pd.NA, pd.NaT], pd.NA)
    summary.loc[grp.index, "yoy_percent_change"] = grp["yoy_percent_change"]
summary["yoy_percent_change"] = pd.to_numeric(summary["yoy_percent_change"], errors="coerce").round(4)

ts = datetime.now().strftime("%Y%m%d_%H%M%S")
master_xlsx = OUTDIR / f"master_report_{ts}.xlsx"
with pd.ExcelWriter(master_xlsx, engine="xlsxwriter") as writer:
    df.to_excel(writer, sheet_name="raw_data", index=False)
    summary.to_excel(writer, sheet_name="monthly_summary", index=False)
    pivot = summary.pivot_table(index=["branch","channel"], columns="year_month", values="total_sales", aggfunc="sum", fill_value=0)
    pivot.reset_index().to_excel(writer, sheet_name="pivot_by_branch", index=False)
# per-branch files
for branch, grp in summary.groupby("branch"):
    safe_name = "".join(c if c.isalnum() or c in " _-" else "_" for c in branch)[:50].strip() or "branch"
    grp.to_csv(OUTDIR / f"{safe_name}_{ts}.csv", index=False)
    with pd.ExcelWriter(OUTDIR / f"{safe_name}_{ts}.xlsx", engine="xlsxwriter") as writer:
        grp.to_excel(writer, sheet_name="monthly_summary", index=False)
        df[df["branch"]==branch].to_excel(writer, sheet_name="raw_data", index=False)
# consolidated json
summary.to_json(OUTDIR / f"summary_all_branches_{ts}.json", orient="records", date_format="iso")
print("Saved outputs to", OUTDIR)
