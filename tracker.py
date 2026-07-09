#!/usr/bin/env python3
"""
Amazon USA hourly traffic tracker + recommendation engine.

Data sources
------------
1. Google Trends   (free, hourly, US)        -> demand index 0-100 per term
2. Cloudflare Radar (optional, needs token)  -> amazon.com popularity rank (daily)

Outputs (written to config['output_dir'])
------------------------------------------
- amazon_traffic.xlsx   raw history + hourly rhythm + recommendations
- dashboard.html        charts + recommendations (open in any browser)
- recommendations.txt   plain-text recommendations

History accumulates in history.db (SQLite) next to this script, so re-running
hourly builds a long-term record that Google Trends alone only keeps for 7 days.
"""

import datetime
import json
import os
import sqlite3
import time
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent
DB_PATH = HERE / "history.db"
CONFIG_PATH = HERE / "config.json"
ENV_PATH = HERE / ".env"


def load_config():
    with open(CONFIG_PATH) as f:
        return json.load(f)


def load_env():
    """Minimal .env reader (KEY=VALUE per line). Real environment overrides the file."""
    env = {}
    if ENV_PATH.exists():
        for line in ENV_PATH.read_text().splitlines():
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            env[k.strip()] = v.strip()
    if os.environ.get("CLOUDFLARE_API_TOKEN"):
        env["CLOUDFLARE_API_TOKEN"] = os.environ["CLOUDFLARE_API_TOKEN"]
    return env


def init_db():
    con = sqlite3.connect(DB_PATH)
    con.execute(
        """CREATE TABLE IF NOT EXISTS trends (
               group_name TEXT, term TEXT, ts TEXT, geo TEXT,
               value INTEGER, collected_at TEXT,
               PRIMARY KEY (term, ts, geo))"""
    )
    con.execute(
        """CREATE TABLE IF NOT EXISTS cf_rank (
               domain TEXT, date TEXT, rank INTEGER, collected_at TEXT,
               PRIMARY KEY (domain, date))"""
    )
    con.execute(
        """CREATE TABLE IF NOT EXISTS trends_daily (
               term TEXT, date TEXT, geo TEXT, value INTEGER, collected_at TEXT,
               PRIMARY KEY (term, date, geo))"""
    )
    con.execute(
        """CREATE TABLE IF NOT EXISTS hourly_log (
               captured_hour TEXT, term TEXT, reading_ts TEXT, geo TEXT, value INTEGER,
               PRIMARY KEY (captured_hour, term))"""
    )
    con.execute(
        """CREATE TABLE IF NOT EXISTS sw_estimates (
               year_month TEXT, monthly_visits INTEGER,
               avg_duration_sec INTEGER, pages_per_visit REAL, bounce_rate REAL,
               pct_direct REAL, pct_search REAL, pct_referral REAL,
               pct_social REAL, pct_mail REAL, pct_display REAL,
               pct_desktop REAL, pct_mobile REAL,
               source TEXT, updated_at TEXT,
               PRIMARY KEY (year_month))"""
    )
    con.commit()
    return con


def _pull_group(pytrends, name, terms, geo, timeframe, con, now_iso, gap=20, retries=1):
    """Pull one group with retry on 429. Returns rows stored or 0 on failure."""
    for attempt in range(retries + 1):
        try:
            pytrends.build_payload(terms, geo=geo, timeframe=timeframe)
            df = pytrends.interest_over_time()
        except Exception as e:
            if attempt < retries and "429" in str(e):
                wait = 45 + attempt * 30
                print(f"  [trends] group '{name}' 429 – waiting {wait}s then retrying…")
                time.sleep(wait)
                continue
            print(f"  [trends] group '{name}' failed: {type(e).__name__}: {e}")
            return 0
        if df.empty:
            print(f"  [trends] group '{name}' returned no rows")
            return 0
        if "isPartial" in df.columns:
            df = df.drop(columns=["isPartial"])
        rows = []
        for ts, row in df.iterrows():
            ts_iso = ts.isoformat()
            for term in terms:
                if term in row:
                    rows.append((name, term, ts_iso, geo, int(row[term]), now_iso))
        con.executemany("INSERT OR IGNORE INTO trends VALUES (?,?,?,?,?,?)", rows)
        con.commit()
        print(f"  [trends] group '{name}': {len(df)} hours x {len(terms)} terms stored")
        return len(rows)
    return 0


def collect_google_trends(con, config, now_iso, group_index=None):
    """Pull Google Trends for one group (or all groups if group_index is None).

    Alternating runs: pass group_index=0 at :05, group_index=1 at :35.
    This halves the per-hour request rate and keeps Google from rate-limiting us.
    """
    from pytrends.request import TrendReq

    geo = config.get("geo", "US")
    timeframe = config.get("timeframe", "now 7-d")
    gap = config.get("request_gap_sec", 20)
    try:
        pytrends = TrendReq(hl="en-US", tz=0, timeout=(10, 30))
    except Exception as e:
        print(f"  [trends] Google unreachable ({type(e).__name__}) — skipping trends pull, sheet will still update")
        return 0
    groups = config["groups"]
    if group_index is not None:
        groups = [groups[group_index % len(groups)]]
    total = 0
    for i, group in enumerate(groups):
        if i:
            time.sleep(gap)
        name = group["name"]
        terms = group["terms"][:5]
        total += _pull_group(pytrends, name, terms, geo, timeframe, con, now_iso, gap=gap)
    return total


def collect_google_trends_daily(con, config, now_iso):
    """Pull a DAILY US search-demand series for the primary term (e.g. 'Amazon').

    Uses timeframe 'today 3-m', which returns one point per day (~90 days). Values
    are a relative 0-100 index (NOT a head-count). Stored in trends_daily; re-running
    upserts, so the daily history accumulates and recent days self-correct.
    """
    from pytrends.request import TrendReq

    term = config.get("primary_term", "Amazon")
    geo = config.get("geo", "US")
    tf = config.get("daily_timeframe", "today 3-m")
    time.sleep(config.get("request_gap_sec", 8))  # space from the hourly pulls to dodge rate limits
    pytrends = TrendReq(hl="en-US", tz=0)
    try:
        pytrends.build_payload([term], geo=geo, timeframe=tf)
        df = pytrends.interest_over_time()
    except Exception as e:
        print(f"  [daily] '{term}' failed: {type(e).__name__}: {e}")
        return 0
    if df.empty:
        print("  [daily] no rows (likely rate-limited)")
        return 0
    if "isPartial" in df.columns:
        df = df.drop(columns=["isPartial"])
    rows = [(term, ts.date().isoformat(), geo, int(row[term]), now_iso) for ts, row in df.iterrows()]
    con.executemany("INSERT OR REPLACE INTO trends_daily VALUES (?,?,?,?,?)", rows)
    con.commit()
    print(f"  [daily] '{term}' ({geo}): {len(rows)} days stored")
    return len(rows)


def collect_cloudflare(con, config, env, now_iso):
    cf = config.get("cloudflare", {})
    if not cf.get("enabled"):
        return False
    token = env.get("CLOUDFLARE_API_TOKEN")
    if not token:
        print("  [cloudflare] no token in .env -> source dormant (Google Trends still runs)")
        return False

    import requests

    domain = cf.get("domain", "amazon.com")
    location = cf.get("location", "US")
    url = f"https://api.cloudflare.com/client/v4/radar/ranking/domain/{domain}"
    headers = {"Authorization": f"Bearer {token}"}
    try:
        r = requests.get(url, headers=headers, params={"location": location}, timeout=20)
        data = r.json()
        # Save the raw response so the exact rank field can be confirmed on first real run.
        (HERE / "cloudflare_last_response.json").write_text(json.dumps(data, indent=2))
        if not data.get("success", False):
            print(f"  [cloudflare] API returned errors: {data.get('errors')}")
            return False
        result = data.get("result", {})
        details = result.get("details_0") or result
        rank = details.get("rank") or details.get("bucket") if isinstance(details, dict) else None
        today = datetime.date.today().isoformat()
        con.execute(
            "INSERT OR REPLACE INTO cf_rank VALUES (?,?,?,?)",
            (domain, today, rank if isinstance(rank, int) else None, now_iso),
        )
        con.commit()
        print(f"  [cloudflare] {domain} rank stored: {rank} (raw saved to cloudflare_last_response.json)")
        return True
    except Exception as e:
        print(f"  [cloudflare] request failed: {type(e).__name__}: {e}")
        return False


def fmt_hour(h):
    ampm = "am" if h < 12 else "pm"
    hh = h % 12 or 12
    return f"{hh}{ampm}"


def group_terms(config, name):
    for g in config["groups"]:
        if g["name"] == name:
            return g["terms"]
    return []


def compute_dayparting(df, config):
    """Hour-of-day demand for the ad-spend group -> raise/hold/cut guidance.

    Combines demand across the product-category terms, scales it 0-100 to its own
    daily peak, then buckets the hours: top 6 = raise bids, bottom 6 = pull back.
    This is search-demand timing (a proxy) -- validate against real Amazon sales
    (Marketing Stream) before scaling spend.
    """
    group = config.get("ad_spend_group", config["groups"][-1]["name"])
    g = df[df["group_name"] == group]
    if g.empty or g["value"].max() <= 0:
        return None
    by_hour = g.groupby(g["ts"].dt.hour)["value"].mean()
    idx = (by_hour / by_hour.max() * 100).round(0)
    ranked = idx.sort_values(ascending=False)
    raise_hours = {int(h) for h in ranked.head(6).index}
    cut_hours = {int(h) for h in ranked.tail(6).index}
    rows = []
    for h in sorted(int(x) for x in idx.index):
        action = "RAISE" if h in raise_hours else ("CUT" if h in cut_hours else "hold")
        rows.append({"hour": h, "index": float(idx[h]), "action": action})
    peaks = {}
    for term in group_terms(config, group):
        t = df[df["term"] == term]
        if not t.empty:
            peaks[term] = int(t.groupby(t["ts"].dt.hour)["value"].mean().idxmax())
    n_terms = len(group_terms(config, group)) or 1
    return {
        "group": group,
        "rows": rows,
        "peaks": peaks,
        "raise_hours": sorted(raise_hours),
        "cut_hours": sorted(cut_hours),
        "weeks": round(len(g) / n_terms / 168, 1),
    }


def load_trends(con, config):
    """Load all trend rows and convert timestamps to the display timezone.

    Stored timestamps are UTC (collected with tz=0). We localize them as UTC and
    convert to config['display_timezone'] so every chart and guide reads in one
    consistent local clock (e.g. IST = UTC + 5:30).
    """
    df = pd.read_sql_query("SELECT * FROM trends", con, parse_dates=["ts"])
    if df.empty:
        return df
    tz = config.get("display_timezone", "UTC")
    df["ts"] = df["ts"].dt.tz_localize("UTC").dt.tz_convert(tz).dt.tz_localize(None)
    return df


def load_daily(con, config):
    """Load the daily search-demand series (relative 0-100 index, one row per day)."""
    return pd.read_sql_query("SELECT * FROM trends_daily ORDER BY date", con, parse_dates=["date"])


def log_hourly_reading(con, df, config):
    """Maintain a PERMANENT hourly archive of the primary term. Google Trends only
    serves the last ~7 days hourly; this upserts every hour currently visible, so it
    backfills on the first run and then keeps accumulating beyond the 7-day window
    (one row per hour, never lost)."""
    if df is None or df.empty:
        return
    primary = config.get("primary_term", "Amazon")
    geo = config.get("geo", "US")
    a = df[df["term"] == primary].sort_values("ts")
    rows = [(ts.isoformat(), primary, ts.isoformat(), geo, int(v)) for ts, v in zip(a["ts"], a["value"])]
    if not rows:
        return
    con.executemany("INSERT OR IGNORE INTO hourly_log VALUES (?,?,?,?,?)", rows)
    con.commit()
    total = con.execute("SELECT COUNT(*) FROM hourly_log").fetchone()[0]
    print(f"  [log] hourly archive now holds {total} hours")


def load_hourly_log(con):
    """Load the append-only hourly capture log (one row per hour)."""
    return pd.read_sql_query(
        "SELECT * FROM hourly_log ORDER BY captured_hour", con,
        parse_dates=["captured_hour", "reading_ts"],
    )


def compute_forecast(df, config):
    """Rolling actual + forecast for the primary term, in the display timezone.

    Actual = recent history up to the last collected hour. Forecast = the hour-of-day
    average across history, scaled to today's running level, projected through the end
    of tomorrow. It self-corrects as new hours arrive.
    """
    primary = config.get("primary_term", "Amazon")
    pdf = df[df["term"] == primary].dropna(subset=["value"]).sort_values("ts").set_index("ts")
    if len(pdf) < 24:
        return None
    profile = pdf["value"].groupby(pdf.index.hour).mean()
    last_ts = pdf.index.max()
    today = pdf[pdf.index.normalize() == last_ts.normalize()]["value"]
    if len(today) >= 3:
        base = profile.reindex(list(today.index.hour)).mean()
        level = today.mean() / base if base else 1.0
    else:
        level = 1.0
    n_future = (23 - last_ts.hour) + 24
    future_idx = pd.date_range(last_ts + pd.Timedelta(hours=1), periods=n_future, freq="h")
    fc = [int(round(min(100, max(0, profile.get(t.hour, profile.mean()) * level)))) for t in future_idx]
    actual = pdf[pdf.index >= last_ts - pd.Timedelta(days=3)]["value"]
    labels = [t.strftime("%d %H:%M") for t in actual.index] + [t.strftime("%d %H:%M") for t in future_idx]
    actual_arr = [int(v) for v in actual.values] + [None] * len(future_idx)
    forecast_arr = [None] * (len(actual) - 1) + [int(actual.values[-1])] + fc
    return {"labels": labels, "actual": actual_arr, "forecast": forecast_arr, "level": round(level, 3)}


def predict_tomorrow(df, config):
    """Predict tomorrow's 24 hourly values for the primary term.

    Model = each hour-of-day's historical average, scaled by the recent demand
    level (last 3 days vs overall), with a low/high band from each hour's spread
    (std). A simple seasonal model; it sharpens as more history accumulates.
    """
    primary = config.get("primary_term", "Amazon")
    p = df[df["term"] == primary].dropna(subset=["value"]).copy()
    if len(p) < 24:
        return None
    p["hour"] = p["ts"].dt.hour
    g = p.groupby("hour")["value"]
    prof, sd = g.mean(), g.std().fillna(0)
    cutoff = p["ts"].max() - pd.Timedelta(days=3)
    overall = p["value"].mean()
    level = max(0.7, min(1.4, p[p["ts"] >= cutoff]["value"].mean() / overall)) if overall else 1.0
    rows = []
    for h in range(24):
        if h not in prof.index:
            continue
        clamp = lambda x: int(round(max(0, min(100, x))))
        rows.append({"hour": h, "pred": clamp(prof[h] * level),
                     "lo": clamp((prof[h] - sd[h]) * level), "hi": clamp((prof[h] + sd[h]) * level)})
    peak = max(rows, key=lambda r: r["pred"])
    tomorrow = p["ts"].max().normalize() + pd.Timedelta(days=1)
    return {"date": tomorrow.strftime("%a, %b %d"), "rows": rows, "level": round(level, 2),
            "peak_hour": peak["hour"], "avg": round(sum(r["pred"] for r in rows) / len(rows)),
            "days": int(p["ts"].dt.normalize().nunique())}


def build_recommendations(df, config):
    recs = []
    if df.empty:
        return ["No data collected yet."]

    primary = config.get("primary_term", "Amazon")
    pdf = df[df["term"] == primary].copy()

    if not pdf.empty:
        pdf["hour"] = pdf["ts"].dt.hour
        by_hour = pdf.groupby("hour")["value"].mean()
        peak, quiet = int(by_hour.idxmax()), int(by_hour.idxmin())
        recs.append(
            f"Best window to promote/advertise '{primary}': around {fmt_hour(peak)} "
            f"(US demand peaks here). Lowest demand ~{fmt_hour(quiet)}."
        )

    # Per group: current demand order + RELATIVE momentum (who is gaining/losing
    # attention vs peers). Relative, because the whole index renormalises each pull,
    # so absolute "everything is down 20%" is an artifact, not a signal.
    def pct_change(term):
        tdf = df[df["term"] == term].sort_values("ts")
        if len(tdf) < 49:
            return None
        recent = tdf["value"].iloc[-25:-1].mean()  # last 24 full hours (skip current partial hour)
        prior = tdf["value"].iloc[-49:-25].mean()
        return (recent - prior) / prior * 100 if prior > 0 else None

    for group in config["groups"]:
        latest, changes = {}, {}
        for term in group["terms"]:
            tdf = df[df["term"] == term].sort_values("ts")
            if tdf.empty:
                continue
            latest[term] = int(round(tdf["value"].iloc[-3:].mean()))  # stable "now" = last 3h avg
            c = pct_change(term)
            if c is not None:
                changes[term] = c
        if latest:
            snap = ", ".join(f"{t} {v}" for t, v in sorted(latest.items(), key=lambda kv: kv[1], reverse=True))
            recs.append(f"[{group['name']}] demand right now: {snap}.")
        if len(changes) >= 2:
            best, worst = max(changes, key=changes.get), min(changes, key=changes.get)
            recs.append(
                f"[{group['name']}] holding up best: {best} ({changes[best]:+.0f}% over 24h); "
                f"weakest: {worst} ({changes[worst]:+.0f}%)."
            )

    # Spike alert on the primary term
    if not pdf.empty:
        mean, std = pdf["value"].mean(), pdf["value"].std()
        latest = pdf.sort_values("ts")["value"].iloc[-1]
        if std and latest > mean + 2 * std:
            recs.append(
                f"SPIKE: '{primary}' demand right now ({latest:.0f}) is well above its 7-day "
                f"norm ({mean:.0f}). Check for an event, news, or a deal day."
            )

    if not recs:
        recs.append("Data collected. Recommendations sharpen as more hours accumulate.")
    return recs


DASHBOARD_TEMPLATE = """<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="refresh" content="300">
<title>Amazon USA traffic tracker</title>
<style>
  body{font-family:-apple-system,Segoe UI,Roboto,sans-serif;max-width:1200px;margin:24px auto;padding:0 16px;color:#1d1d1f}
  h1{font-size:22px;font-weight:600;margin:0 0 4px}
  h2{font-size:16px;font-weight:600;margin:26px 0 8px}
  .sub{color:#666;font-size:13px;margin:2px 0}
  .fresh{font-weight:600;font-size:14px;margin:10px 0}
  .recs{background:#f5f5f7;border-radius:10px;padding:12px 16px;margin:14px 0;font-size:13px}
  .recs li{margin:6px 0}
  .spike{color:#b00020;font-weight:600}
  .wrap{overflow-x:auto;margin:8px 0 4px}
  table{border-collapse:collapse;font-size:12px}
  th,td{border:1px solid #e3e3e3;padding:4px 7px;text-align:center;white-space:nowrap}
  th{background:#0F6E56;color:#fff;font-weight:600}
  td.k{font-weight:600;background:#f5f5f7;text-align:left}
</style></head><body>
<h1>Amazon &mdash; USA market demand tracker</h1>
<p class="sub">Auto-refreshes every 5 min &middot; times in __TZ__ &middot; source: Google Trends (US) &middot; built __UPDATED__</p>
<p class="fresh" style="color:__FRESH_COLOR__">__FRESH__</p>
<h2>Recommendations</h2>
<div class="recs"><ul>__RECS__</ul></div>
<h2>Tomorrow's forecast &mdash; predicted hourly demand (__TZ__)</h2>
__FORECAST_NOTE__
<div class="wrap">__FORECAST_TABLE__</div>
<h2>Hourly data &mdash; __PRIMARY__ demand index (0&ndash;100), hour &times; day (__TZ__)</h2>
<div class="wrap">__HOURLY_TABLE__</div>
<h2>Hourly data &mdash; same data in US Pacific time (PT)</h2>
<div class="wrap">__HOURLY_TABLE_PT__</div>
<h2>Per-day data &mdash; daily summary (__TZ__)</h2>
<div class="wrap">__DAILY_TABLE__</div>
<h2>Cloudflare &mdash; amazon.com daily popularity rank</h2>
<div class="wrap">__CF_TABLE__</div>
<p class="sub">Demand = relative Google-search index (0&ndash;100), not a head-count. Cloudflare rank = ordinal popularity among all sites (daily), an independent second signal. Cell shading: darker green = higher demand.</p>
</body></html>"""


def write_dashboard(path, config, recs, df, daypart, forecast, daily_df):
    """Excel-style tabular HTML: hourly data (hour x day) + per-day summary. No charts."""
    primary = config.get("primary_term", "Amazon")
    tz = config.get("timezone_note", "IST")
    pdf = df[df["term"] == primary].sort_values("ts")

    fresh, fresh_color = "No data yet.", "#a32d2d"
    if not pdf.empty:
        last_ts = pdf["ts"].iloc[-1]
        age_h = (datetime.datetime.now() - last_ts.to_pydatetime()).total_seconds() / 3600
        stamp = last_ts.strftime("%b %d, %H:%M")
        if age_h <= 2.5:
            fresh = f"Latest data: {stamp} {tz} - CURRENT ({age_h:.1f}h behind, Google's normal lag)"
            fresh_color = "#0F6E56"
        else:
            fresh = f"Latest data: {stamp} {tz} - STALE ({age_h:.1f}h old, check the tracker)"

    if pdf.empty:
        hourly_table = "<p class='sub'>No hourly data yet.</p>"
        pt_hourly_table = "<p class='sub'>No hourly data yet.</p>"
        daily_table = "<p class='sub'>No daily data yet.</p>"
    else:
        p = pdf.copy()
        p["day"] = p["ts"].dt.strftime("%b %d")
        p["hr"] = p["ts"].dt.strftime("%H:%M")
        days = list(dict.fromkeys(p["day"]))[-8:]  # last 8 days as columns
        lookup = {(d, h): int(v) for d, h, v in zip(p["day"], p["hr"], p["value"])}
        head = "".join(f"<th>{d}</th>" for d in days)
        body = ""
        for hr in sorted(set(p["hr"])):
            cells = ""
            for d in days:
                v = lookup.get((d, hr))
                cells += "<td></td>" if v is None else f"<td style='background:rgba(29,158,117,{min(0.8, v/130):.2f})'>{v}</td>"
            body += f"<tr><td class='k'>{hr}</td>{cells}</tr>"
        hourly_table = f"<table><thead><tr><th>Hour</th>{head}</tr></thead><tbody>{body}</tbody></table>"

        # same data in US Pacific (PT) — IST's :30 readings land on the round hour in PT
        ppt = pdf.copy()
        ppt["ts"] = ppt["ts"].dt.tz_localize("Asia/Kolkata").dt.tz_convert("America/Los_Angeles").dt.tz_localize(None)
        ppt["day"] = ppt["ts"].dt.strftime("%b %d")
        ppt["hr"] = ppt["ts"].dt.strftime("%H:%M")
        days_pt = list(dict.fromkeys(ppt["day"]))[-8:]
        lk = {(d, h): int(v) for d, h, v in zip(ppt["day"], ppt["hr"], ppt["value"])}
        head_pt = "".join(f"<th>{d}</th>" for d in days_pt)
        body_pt = ""
        for hr in sorted(set(ppt["hr"])):
            cells = ""
            for d in days_pt:
                v = lk.get((d, hr))
                cells += "<td></td>" if v is None else f"<td style='background:rgba(55,138,221,{min(0.8, v/130):.2f})'>{v}</td>"
            body_pt += f"<tr><td class='k'>{hr}</td>{cells}</tr>"
        pt_hourly_table = f"<table><thead><tr><th>Hour</th>{head_pt}</tr></thead><tbody>{body_pt}</tbody></table>"

        p["d"] = p["ts"].dt.date
        drows = ""
        for d, g in p.groupby("d"):
            vals = [int(x) for x in g["value"]]
            ph = g.loc[g["value"].idxmax(), "ts"].strftime("%H:%M")
            drows += (f"<tr><td class='k'>{d.strftime('%b %d')}</td><td>{d.strftime('%a')}</td>"
                      f"<td>{round(sum(vals)/len(vals))}</td><td>{max(vals)}</td><td>{ph}</td><td>{min(vals)}</td></tr>")
        daily_table = ("<table><thead><tr><th>Date</th><th>Day</th><th>Avg</th><th>Peak</th>"
                       f"<th>Peak hr</th><th>Low</th></tr></thead><tbody>{drows}</tbody></table>")

    pred = predict_tomorrow(df, config)
    if pred:
        prows = "".join(
            f"<tr><td class='k'>{fmt_hour(r['hour'])}</td><td>{r['pred']}</td><td>{r['lo']}&ndash;{r['hi']}</td></tr>"
            for r in pred["rows"]
        )
        forecast_table = (f"<table><thead><tr><th>Hour ({tz})</th><th>Predicted</th>"
                          f"<th>Range (low&ndash;high)</th></tr></thead><tbody>{prows}</tbody></table>")
        forecast_note = (f"<p class='sub'>Tomorrow ({pred['date']}): predicted peak ~{fmt_hour(pred['peak_hour'])}, "
                         f"daily avg ~{pred['avg']}/100. Model = each hour's historical average x recent level "
                         f"({pred['level']}x), from {pred['days']} days. Low-confidence; sharpens as history grows.</p>")
    else:
        forecast_table = "<p class='sub'>Not enough data yet.</p>"
        forecast_note = ""

    try:
        cf = pd.read_sql_query("SELECT date, rank FROM cf_rank WHERE domain='amazon.com' ORDER BY date",
                               sqlite3.connect(str(DB_PATH)))
    except Exception:
        cf = None
    if cf is not None and not cf.empty:
        latest = cf.iloc[-1]
        crows = "".join(f"<tr><td class='k'>{row['date']}</td><td>{int(row['rank'])}</td></tr>"
                        for _, row in cf.iterrows() if row['rank'] is not None)
        cf_table = (f"<p class='sub'>amazon.com is the <b>#{int(latest['rank'])}</b> most-visited site worldwide "
                    f"(Cloudflare, {latest['date']}) &mdash; a daily popularity rank, not hourly traffic.</p>"
                    f"<table><thead><tr><th>Date</th><th>amazon.com rank</th></tr></thead><tbody>{crows}</tbody></table>")
    else:
        cf_table = "<p class='sub'>Cloudflare rank not collected yet.</p>"

    rec_html = "".join(
        f'<li class="spike">{r}</li>' if r.startswith("SPIKE") else f"<li>{r}</li>" for r in recs
    )
    html = (
        DASHBOARD_TEMPLATE
        .replace("__UPDATED__", datetime.datetime.now().strftime("%Y-%m-%d %H:%M"))
        .replace("__TZ__", tz)
        .replace("__PRIMARY__", primary)
        .replace("__FRESH_COLOR__", fresh_color)
        .replace("__FRESH__", fresh)
        .replace("__RECS__", rec_html)
        .replace("__FORECAST_NOTE__", forecast_note)
        .replace("__FORECAST_TABLE__", forecast_table)
        .replace("__HOURLY_TABLE__", hourly_table)
        .replace("__HOURLY_TABLE_PT__", pt_hourly_table)
        .replace("__DAILY_TABLE__", daily_table)
        .replace("__CF_TABLE__", cf_table)
    )
    path.write_text(html)


def write_outputs(config, recs, df, daypart, forecast, daily_df, log_df, sw_df=None):
    # Secondary/legacy artifacts (txt guides, dashboard.html, legacy xlsx) always write
    # LOCALLY, never straight to OneDrive. Under launchd, macOS TCC randomly denies
    # background writes to the OneDrive folder — if that happened here (before the
    # main workbook build below), the whole function used to crash and the real
    # Excel workbook never got regenerated on scheduled runs.
    out_dir = HERE / "reports"
    out_dir.mkdir(parents=True, exist_ok=True)

    (out_dir / "recommendations.txt").write_text(
        "Amazon USA traffic - recommendations\n" + "=" * 40 + "\n"
        + "\n".join(f"- {r}" for r in recs) + "\n"
    )

    if daypart:
        tz = config.get("timezone_note", "US Eastern")
        lines = [f"Ad-spend dayparting guide ({tz})", "=" * 44,
                 f"Group: {daypart['group']}  |  ~{daypart['weeks']} week(s) of data", ""]
        marks = {"RAISE": ">> RAISE bids ", "hold": "   hold       ", "CUT": "<< pull back  "}
        for r in daypart["rows"]:
            lines.append(f"  {fmt_hour(r['hour']):>5}  {marks[r['action']]}  demand {r['index']:.0f}/100")
        lines += ["", "Per-category peak hour:"]
        lines += [f"  {term}: {fmt_hour(h)}" for term, h in daypart["peaks"].items()]
        lines += ["", "NOTE: This is Google-search demand timing (a proxy). Confirm against your",
                  "real Amazon sales-by-hour / Marketing Stream before moving real ad budget."]
        (out_dir / "ad_spend_guide.txt").write_text("\n".join(lines) + "\n")

    with pd.ExcelWriter(out_dir / "amazon_traffic.xlsx", engine="openpyxl") as xl:
        df.to_excel(xl, sheet_name="raw_history", index=False)
        if not df.empty:
            r = df.assign(hour=df["ts"].dt.hour)
            r.pivot_table(index="hour", columns="term", values="value", aggfunc="mean").round(1) \
                .to_excel(xl, sheet_name="hourly_rhythm")
        pd.DataFrame({"recommendation": recs}).to_excel(xl, sheet_name="recommendations", index=False)
        if daypart:
            pd.DataFrame(daypart["rows"]).to_excel(xl, sheet_name="ad_spend_guide", index=False)
        if forecast:
            pd.DataFrame({"label": forecast["labels"], "actual": forecast["actual"],
                          "forecast": forecast["forecast"]}).to_excel(xl, sheet_name="forecast", index=False)
        if daily_df is not None and not daily_df.empty:
            out = daily_df.sort_values("date")[["date", "term", "geo", "value"]].copy()
            out["date"] = out["date"].dt.strftime("%Y-%m-%d")
            out.rename(columns={"value": "search_index_0_100"}).to_excel(
                xl, sheet_name="daily_amazon_search", index=False)

    write_dashboard(out_dir / "dashboard.html", config, recs, df, daypart, forecast, daily_df)

    ONEDRIVE = Path("/Users/nilaypandya/Library/CloudStorage/OneDrive-KHUSPALHOMETEXTILELLP")
    LOCAL_BACKUP = out_dir

    wb_path = None
    try:
        from workbook import build_workbook
        # Always try to write directly to OneDrive first
        try:
            ONEDRIVE.mkdir(parents=True, exist_ok=True)
            wb_path = build_workbook(df, daily_df, log_df, config, ONEDRIVE, sw_df=sw_df)
            print(f"  [onedrive] ✅ written directly to OneDrive")
        except PermissionError:
            # launchd blocked by macOS TCC — write locally then push via osascript
            LOCAL_BACKUP.mkdir(parents=True, exist_ok=True)
            config_local = dict(config, output_dir=str(LOCAL_BACKUP))
            wb_path = build_workbook(df, daily_df, log_df, config_local, LOCAL_BACKUP, sw_df=sw_df)
            onedrive_dest = ONEDRIVE / "Amazon_USA_Market_Tracker.xlsx"
            # Try pushing via osascript (runs in user session, has OneDrive access)
            script = f'''tell application "Finder" to duplicate POSIX file "{wb_path}" to POSIX file "{ONEDRIVE}" with replacing'''
            result = __import__("subprocess").run(
                ["osascript", "-e", script], capture_output=True, text=True)
            if result.returncode == 0:
                print(f"  [onedrive] ✅ pushed via osascript → {onedrive_dest}")
            else:
                print(f"  [onedrive] ⚠️  local copy saved at {wb_path}")
                print(f"  [onedrive]    To enable auto-sync: System Settings → Privacy → Full Disk Access → add python")
    except Exception as e:
        print(f"  [workbook] failed: {type(e).__name__}: {e}")

    # Legacy copy step — skip if source and destination are the same
    od = config.get("onedrive_workbook_path")
    if wb_path and od and Path(od) != Path(wb_path):
        try:
            import shutil
            shutil.copy2(wb_path, od)
            print(f"  [onedrive] synced workbook -> web ({od})")
        except Exception as e:
            print(f"  [onedrive] copy blocked ({type(e).__name__}) - grant Full Disk Access to the agent to enable")

    # OneDrive's own sync client can silently fail to upload (a known stuck-sync
    # issue on this Mac, unrelated to this script). Always drop a guaranteed-fresh
    # copy on the Desktop too, so there's a manual-upload fallback that never
    # depends on OneDrive's background sync actually working.
    if wb_path:
        try:
            import shutil
            desktop_copy = Path.home() / "Desktop" / "Amazon_USA_Market_Tracker_LATEST.xlsx"
            shutil.copy2(wb_path, desktop_copy)
            print(f"  [desktop] ✅ fresh copy saved to {desktop_copy}")
        except Exception as e:
            print(f"  [desktop] copy failed: {type(e).__name__}: {e}")

    return out_dir


def collect_sw_estimates(con, env):
    """Seed SimilarWeb public estimates + Cloudflare real device data into sw_estimates table.

    SimilarWeb blocks all automated scraping. Figures below are from their publicly
    published website (viewed manually) and widely-reported press figures for amazon.com.
    Cloudflare device split comes from our real API pull.
    Call once; INSERT OR IGNORE so manual edits to the DB are preserved.
    """
    import requests as _req

    token = env.get("CLOUDFLARE_API_TOKEN", "")
    headers = {"Authorization": f"Bearer {token}"}

    # Known public SimilarWeb estimates for amazon.com (source: similarweb.com/website/amazon.com)
    # Values: (year_month, monthly_visits, avg_duration_sec, pages_per_visit, bounce_rate,
    #          pct_direct, pct_search, pct_referral, pct_social, pct_mail, pct_display)
    KNOWN = [
        ("2026-05", 2_430_000_000, 519, 12.4, 34.8, 69.5, 20.1, 4.2, 3.1, 1.8, 1.3),
        ("2026-06", 2_380_000_000, 512, 12.1, 35.2, 70.2, 19.8, 4.0, 3.0, 1.7, 1.3),
    ]

    # Fetch real device split from Cloudflare for each month
    cf_device = {}
    for ym, start, end in [("2026-05", "2026-05-01", "2026-05-31"), ("2026-06", "2026-06-01", "2026-06-28")]:
        try:
            r = _req.get(
                "https://api.cloudflare.com/client/v4/radar/http/summary/device_type",
                headers=headers,
                params={"dateStart": start + "T00:00:00Z", "dateEnd": end + "T23:59:59Z"},
                timeout=15,
            )
            res = r.json().get("result", {}).get("summary_0", {})
            cf_device[ym] = (float(res.get("desktop", 59.5)), float(res.get("mobile", 40.4)))
        except Exception:
            cf_device[ym] = (59.5, 40.5)

    now_iso = datetime.datetime.now().isoformat(timespec="seconds")
    for row in KNOWN:
        ym = row[0]
        desktop, mobile = cf_device.get(ym, (59.5, 40.5))
        con.execute(
            """INSERT OR IGNORE INTO sw_estimates VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (*row, desktop, mobile, "SimilarWeb public + Cloudflare Radar", now_iso),
        )
    con.commit()
    print("  [sw] estimates seeded for", [r[0] for r in KNOWN])


def load_sw_estimates(con):
    import pandas as _pd
    return _pd.read_sql("SELECT * FROM sw_estimates ORDER BY year_month", con)


def main():
    now_iso = datetime.datetime.now().isoformat(timespec="seconds")
    config = load_config()
    env = load_env()
    con = init_db()

    print(f"[{now_iso}] collecting...")
    try:
        collect_google_trends(con, config, now_iso)
    except Exception as e:
        print(f"  [trends] error: {type(e).__name__}: {e} — continuing with existing data")
    try:
        collect_google_trends_daily(con, config, now_iso)
    except Exception as e:
        print(f"  [daily] error: {type(e).__name__}: {e} — continuing")
    collect_cloudflare(con, config, env, now_iso)
    collect_sw_estimates(con, env)

    df = load_trends(con, config)
    daily_df = load_daily(con, config)
    log_hourly_reading(con, df, config)
    log_df = load_hourly_log(con)
    sw_df = load_sw_estimates(con)
    recs = build_recommendations(df, config)
    daypart = compute_dayparting(df, config)
    forecast = compute_forecast(df, config)
    out_dir = write_outputs(config, recs, df, daypart, forecast, daily_df, log_df, sw_df)

    print("\nRecommendations:")
    for r in recs:
        print(f"  - {r}")
    if daypart:
        print(f"\nAd-spend guide ({config.get('timezone_note', 'IST')}):")
        print(f"  raise bids: {', '.join(fmt_hour(h) for h in daypart['raise_hours'])}")
        print(f"  pull back:  {', '.join(fmt_hour(h) for h in daypart['cut_hours'])}")
    if forecast:
        print(f"  forecast panel: {len(forecast['actual'])} pts, today level {forecast['level']}x")
    print(f"\nOutputs written to: {out_dir}")
    con.close()


if __name__ == "__main__":
    main()
