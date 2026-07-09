# Amazon USA Market Traffic Tracker

Tracks **hourly US search-demand** for Amazon and its competitors (Walmart,
Temu, eBay, Target) plus your own product categories (bed pillow, comforter,
bed sheets, mattress topper, duvet). Turns the raw numbers into a single
Excel workbook with charts, an ad-spend timing guide, and a demand forecast —
regenerated automatically every hour and pushed to OneDrive.

This is a **demand proxy**, not Amazon's real internal traffic count (that
number is private to Amazon and not published anywhere). The *shape* of the
data — when demand rises and falls — is reliable. The absolute numbers are
relative (0–100), not visitor counts.

---

## 1. What this project actually is

| Piece | What it does |
|---|---|
| `tracker.py` | Main script. Pulls data, updates the database, builds the Excel workbook. |
| `workbook.py` | Builds the actual `.xlsx` file (tabs, charts, formatting) from the database. |
| `history.db` | SQLite database — every hourly reading ever collected, permanent. |
| `config.json` | Settings: which terms to track, where to save the output. |
| `.env` | Secret Cloudflare API token (never share this file). |
| `com.homespun.amazontraffic.plist` | macOS automation file — makes the Mac run `tracker.py` every hour by itself. |
| `reports/` | Local backup copies of everything (recommendations, dashboard, legacy xlsx). |

## 2. Where the data comes from

| Source | What it gives you | How often | Cost |
|---|---|---|---|
| **Google Trends** | US search-demand index (0–100) for each tracked term | hourly | Free |
| **Cloudflare Radar** | amazon.com's global popularity rank | daily | Free (needs a token) |
| **SimilarWeb** | Monthly total visits, traffic sources, device split | monthly (manual entry — SimilarWeb blocks all scraping) | Free (public data) |

All values land in `history.db` and are **never overwritten** once stored —
even if Google Trends later "renormalizes" its own numbers, your history
stays locked in.

## 3. What you get (the Excel file)

Final file: **`Amazon_USA_Market_Tracker.xlsx`**, saved directly into your
OneDrive folder:
```
OneDrive-KHUSPALHOMETEXTILELLP/Amazon_USA_Market_Tracker.xlsx
```

Tabs inside it:
- **Dashboard** — current demand snapshot, competitor comparison, ad-spend
  raise/hold/cut guide, next-24-hour forecast
- **[Month Year]** tabs — one per calendar month (June 2026, July 2026, ...);
  old months are never deleted when a new month starts
- **Hourly grid [Month] (IST)** — 24-hour × 31-day grid in Indian time
- **Hourly grid [Month] (PT)** — the same grid in US Pacific time
- **Hourly log / Hourly / Rhythm / Daily / Categories** — raw and summarized data tables
- **SW Estimates** — SimilarWeb's monthly traffic figures + daily/hourly breakdown
- **Methodology** — plain-English explanation of every number and its limits

## 4. It already updates itself — you don't need to do anything

A macOS background job (`launchd`) runs `tracker.py` automatically **every
hour at :05 past the hour**, all day, every day. It:
1. Pulls fresh Google Trends + Cloudflare data
2. Saves it permanently to `history.db`
3. Rebuilds the Excel file
4. Pushes it straight to your OneDrive folder

You can check it's alive any time:
```bash
launchctl list | grep homespun
```
If you see a line with `com.homespun.amazontraffic`, it's running.

---

## 5. How to update the sheet YOURSELF (manual run)

Only do this if you want data **right now** instead of waiting for the next
`:05` automatic run — e.g. you just changed a tracked term, or want to force
a refresh before a meeting.

**Step 1 — Open Terminal**
(Press `Cmd + Space`, type `Terminal`, hit Enter)

**Step 2 — Go to the project folder**
```bash
cd ~/amazon-traffic-tracker
```
> Use `~/amazon-traffic-tracker` (the live, automated copy) — not the Desktop
> copy. The Desktop copy is a backup/reference snapshot only; it is not wired
> to OneDrive or the hourly automation.

**Step 3 — Run the tracker**
```bash
.venv/bin/python tracker.py
```

**Step 4 — Read the output**
You'll see lines like:
```
[trends] group 'marketplaces': 169 hours x 5 terms stored
[trends] group 'your_categories': 169 hours x 5 terms stored
[workbook] wrote Amazon_USA_Market_Tracker.xlsx (380 hourly rows, 100 daily rows)
[onedrive] ✅ written directly to OneDrive
```
If the last line says `✅ written directly to OneDrive` or
`✅ pushed via osascript`, the sheet is updated. Open OneDrive and check the
file's "last modified" time to confirm.

**Step 5 — Open the file**
Go to your OneDrive folder → `Amazon_USA_Market_Tracker.xlsx` → open it in
Excel. It should show the latest hour's data on the Dashboard tab.

### If something goes wrong
- **"429" or "Google returned a response with code 429"** — Google is
  temporarily rate-limiting requests. This is normal and expected; the script
  automatically waits and retries once. If it still fails, just wait 15–20
  minutes and run Step 3 again — no data is lost.
- **"PermissionError" mentioning OneDrive** — macOS blocked the write. The
  script automatically falls back to a local copy + a silent AppleScript push
  to OneDrive, so the file still updates; you'll see
  `[onedrive] ✅ pushed via osascript` instead of `written directly`.
- **Nothing happens / script hangs** — check your internet connection; Google
  Trends and Cloudflare both need it.

---

## 6. Re-installing automation (only needed if you move the project or reinstall macOS)

```bash
cp ~/amazon-traffic-tracker/com.homespun.amazontraffic.plist ~/Library/LaunchAgents/
launchctl load ~/Library/LaunchAgents/com.homespun.amazontraffic.plist
```
To stop the automatic hourly updates:
```bash
launchctl unload ~/Library/LaunchAgents/com.homespun.amazontraffic.plist
```

## 7. Changing what's tracked

Edit `config.json` in the live project folder (`~/amazon-traffic-tracker/config.json`):
- `groups` → the terms compared together (max 5 per group; keep your brand/
  marketplace comparisons and your product-category comparisons in separate
  groups so each stays on its own comparable 0–100 scale)
- `primary_term` → the term used for the headline chart and spike alerts (default: `"Amazon"`)
- `output_dir` → where the Excel file is saved (currently your OneDrive folder)

After editing, run Step 3 above once to apply the change immediately, or just
wait for the next automatic `:05` run.

## 8. Honest limits of this data

- Google Trends values are **relative** (0–100 within its own 7-day window),
  not literal visitor counts. Trust the pattern, not the absolute number.
- Cloudflare gives a **daily** popularity rank, not hourly volume, and can't
  see traffic that never touches Cloudflare's network.
- SimilarWeb blocks all automated access — its monthly figures in the "SW
  Estimates" tab are entered from their public website by hand and are
  themselves estimates, not Amazon's real numbers.
- None of these sources can see your **actual Amazon sales**. For that,
  cross-check against Amazon's own Marketing Stream / Seller Central reports
  — see `AMAZON_MARKETING_STREAM_SETUP.md`.

## 9. Security note

`.env` contains a private Cloudflare API token. Do not upload this folder to
GitHub, email it, or share it outside this Mac. If you ever need to share the
project (e.g. with a developer), delete or blank out `.env` first.
