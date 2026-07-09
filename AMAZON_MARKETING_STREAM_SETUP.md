# Real hourly ad data — two paths

Goal: know your *actual* hourly ad performance on Amazon (clicks, spend, sales by
hour) so you can raise bids in the hours that truly convert — and confirm the free
Google-Trends dayparting guide before moving real budget.

There are two ways to get it. Start with Path A; do Path B only if you want it
piped into your dashboard automatically.

---

## Path A — No-code, today (recommended first step)

Amazon Ads already exposes hourly performance and can act on it without any code:

1. In the Amazon Ads console, open a campaign → look at the **hourly / time-of-day**
   performance view (Sponsored Products reports show day-part performance).
2. Use **budget rules / dayparting rules** to automatically raise or lower bids in
   specific hours — set them to the hours your data says convert best.
3. Cross-check those hours against the free guide in `ad_spend_guide.txt`.

This gets you acting on real hourly data immediately, with zero setup. Use it to
sanity-check the morning-peak hypothesis before committing spend.

---

## Path B — Automated pipeline (Marketing Stream → your dashboard)

This delivers your real hourly metrics as data files we can chart next to the
Trends guide. It is the most powerful option and also the most involved — it needs
Amazon Ads API access plus a small amount of AWS. Realistic setup: a few hours of
work spread over a few days (Ads API approval is the slow part).

### What you need
- An Amazon Ads account with active campaigns
- Amazon Ads API access (developer registration + approval)
- A small AWS account (free tier is fine)

### Steps
1. **Amazon Ads API access** — register as an Amazon Ads API developer and create a
   Login-with-Amazon (LWA) security profile. You'll get a client ID + secret.
   Approval can take a few business days.
2. **Authorize** your Ads account to that app and generate a **refresh token**
   (OAuth). This lets the API act on your account.
3. **AWS destination** — create an **Amazon Kinesis Data Firehose** stream that
   writes to an **S3 bucket**, and grant Amazon permission to write to it
   (an IAM role Marketing Stream can assume).
4. **Subscribe** to the Marketing Stream datasets you want — `sp-traffic`
   (impressions, clicks, cost by hour) and `sp-conversion` (sales/conversions) —
   via the Ads API subscriptions endpoint, pointing at your Firehose ARN.
5. Data starts landing in S3, **hour by hour**. Sync it locally:
   ```
   aws s3 sync s3://YOUR-BUCKET /Users/nilaypandya/amazon-traffic-tracker/stream_data
   ```
6. Run the collector:
   ```
   ./.venv/bin/python marketing_stream.py
   ```
   It writes `real_hourly_ad_performance.xlsx` (clicks/spend/sales + CTR + ACOS by
   hour). The first run saves a sample if any field names differ, so the mapping
   can be locked in.

### Don't want to build the pipeline?
Several PPC tools (e.g. dayparting-focused ad managers) already ingest Marketing
Stream and show hourly performance + automated dayparting — paid, but no AWS. That
is a valid shortcut to the same outcome.

---

## What I need from you to help with Path B
- Confirmation you have (or will request) Amazon Ads API access
- Whether you'd rather DIY the AWS Firehose or use a paid tool that already does it

Tell me where you are and I'll walk you through the exact clicks for your situation.
