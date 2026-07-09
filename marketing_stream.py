#!/usr/bin/env python3
"""
Amazon Marketing Stream -> REAL hourly ad performance (the validation layer).

Marketing Stream PUSHES near-real-time hourly ad metrics to YOUR OWN AWS account
(Amazon Kinesis Data Firehose -> S3). This script reads those delivered JSON
records from a local folder and builds an hourly ad-performance table:
impressions, clicks, cost, and attributed sales by hour of day -- the real signal
to confirm the free Google-Trends dayparting guide before you move ad budget.

It stays dormant until data is flowing. Point STREAM_DIR at the folder your S3
bucket syncs to (e.g. `aws s3 sync s3://your-bucket ./stream_data`).

One-time setup: see AMAZON_MARKETING_STREAM_SETUP.md
"""
import glob
import json
import os
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent
STREAM_DIR = Path(os.environ.get("STREAM_DIR", str(HERE / "stream_data")))
OUT = Path("/Users/nilaypandya/Library/CloudStorage/OneDrive-KHUSPALHOMETEXTILELLP/amazon-traffic-reports")

# Hourly timestamp field name varies slightly across Marketing Stream datasets.
TIME_FIELDS = ["time_window_start", "timeWindowStart", "time_window", "hour_start"]
SUM_FIELDS = ["impressions", "clicks", "cost", "spend",
              "attributedSales1d", "attributedSales7d", "attributedSales14d",
              "attributedConversions14d"]


def load_records():
    recs = []
    for fp in glob.glob(str(STREAM_DIR / "**" / "*.json"), recursive=True):
        try:
            for line in Path(fp).read_text().splitlines():
                line = line.strip()
                if line:
                    recs.append(json.loads(line))
        except Exception as e:
            print(f"  skip {fp}: {e}")
    return recs


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    if not STREAM_DIR.exists() or not any(STREAM_DIR.rglob("*.json")):
        print("Marketing Stream is not flowing yet (dormant).")
        print(f"  Expecting JSON records under: {STREAM_DIR}")
        print("  1. Do the one-time setup in AMAZON_MARKETING_STREAM_SETUP.md")
        print("  2. Sync your S3 bucket locally, e.g.:")
        print("       aws s3 sync s3://YOUR-BUCKET " + str(STREAM_DIR))
        print("  3. Re-run this script -- it will build real_hourly_ad_performance.xlsx")
        return

    records = load_records()
    df = pd.json_normalize(records)
    tcol = next((c for c in TIME_FIELDS if c in df.columns), None)
    if not tcol:
        # Unknown shape: save a sample so the exact fields can be mapped.
        df.head(50).to_json(OUT / "marketing_stream_sample.json", orient="records", indent=2)
        print("Records found but no known time field. Columns:", list(df.columns)[:25])
        print("Saved a sample to marketing_stream_sample.json so the mapping can be finalized.")
        return

    df["hour"] = pd.to_datetime(df[tcol]).dt.hour
    agg = {c: "sum" for c in SUM_FIELDS if c in df.columns}
    hourly = df.groupby("hour").agg(agg)
    sales = next((c for c in ["attributedSales14d", "attributedSales7d", "attributedSales1d"] if c in hourly), None)
    cost = "cost" if "cost" in hourly else ("spend" if "spend" in hourly else None)
    if "clicks" in hourly and "impressions" in hourly:
        hourly["ctr_%"] = (hourly["clicks"] / hourly["impressions"] * 100).round(2)
    if sales and cost:
        hourly["acos_%"] = (hourly[cost] / hourly[sales] * 100).round(1)  # lower = better
    hourly.to_excel(OUT / "real_hourly_ad_performance.xlsx")
    print("Real hourly ad performance written to real_hourly_ad_performance.xlsx:")
    print(hourly)


if __name__ == "__main__":
    main()
