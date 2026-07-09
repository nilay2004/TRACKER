"""Build a polished, presentation-quality Amazon USA market workbook.

Called by tracker.py each run, so the workbook regenerates hourly. This is an
auto-generated REPORT (not a hand-edited model): every figure is written as a
computed value, so it renders correctly in any viewer and carries zero formula
errors. Every number is a relative 0-100 search-demand index, not a head-count.
"""
import calendar
import datetime
import os
from collections import defaultdict
from zoneinfo import ZoneInfo

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FONT = "Arial"
NAVY = "1F3A5F"
TEAL = "0F6E56"
CARD = "EEF3F8"
NOTE = "FFF7E6"
GREY = "666666"
_thin = Side(style="thin", color="DDDDDD")
BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)


def _hour_label(h):
    return f"{h % 12 or 12}{'am' if h < 12 else 'pm'}"


def _banner(ws, title, sub, ncols):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(1, 1, title)
    c.font = Font(name=FONT, size=15, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    s = ws.cell(2, 1, sub)
    s.font = Font(name=FONT, size=9, italic=True, color=GREY)
    s.alignment = Alignment(horizontal="left", indent=1)


def _header(ws, row, headers):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row, j, h)
        c.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BORDER


def _val(ws, r, c, v, *, fmt=None, bold=False, color="000000", fill=None, align="center"):
    cell = ws.cell(r, c, v)
    cell.font = Font(name=FONT, size=10, bold=bold, color=color)
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    return cell


def _line_chart(ws, title, ylab, xlab, last, anchor, col=2):
    ch = LineChart()
    ch.title = title
    ch.height, ch.width = 8, 24
    ch.y_axis.title, ch.x_axis.title = ylab, xlab
    ch.legend = None
    ch.add_data(Reference(ws, min_col=col, min_row=4, max_row=last), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=5, max_row=last))
    ws.add_chart(ch, anchor)


def _build_hourly(wb, amz, tz):
    ws = wb.create_sheet("Hourly")
    _banner(ws, f"Amazon - USA hourly search demand ({tz})",
            "One row per hour | index 0-100 (relative, not a head-count) | source: Google Trends, US", 2)
    _header(ws, 4, [f"Date-time ({tz})", "Amazon demand (0-100)"])
    r = 5
    for ts, v in amz:
        _val(ws, r, 1, ts, fmt="mmm d  hh:mm", align="left")
        _val(ws, r, 2, int(v), fmt="0")
        r += 1
    last = r - 1
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 22
    ws.freeze_panes = "A5"
    if last >= 5:
        _line_chart(ws, "Amazon USA hourly demand", "Index (0-100)", tz, last, "D4")
    return last


def _build_rhythm(wb, rhythm, tz):
    ws = wb.create_sheet("Rhythm")
    _banner(ws, f"Daily rhythm - average Amazon demand by hour ({tz})",
            "Average of every same-hour reading | your ad-timing signal | index 0-100", 2)
    _header(ws, 4, [f"Hour ({tz})", "Avg demand (0-100)"])
    for i, h in enumerate(range(24)):
        r = 5 + i
        _val(ws, r, 1, _hour_label(h))
        _val(ws, r, 2, rhythm.get(h, ""), fmt="0")
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 22
    ws.freeze_panes = "A5"
    ch = BarChart()
    ch.title = "Average demand by hour of day"
    ch.height, ch.width = 8, 22
    ch.y_axis.title, ch.x_axis.title = "Index (0-100)", tz
    ch.legend = None
    ch.add_data(Reference(ws, min_col=2, min_row=4, max_row=28), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=5, max_row=28))
    ws.add_chart(ch, "D4")


def _build_daily(wb, daily):
    ws = wb.create_sheet("Daily")
    _banner(ws, "Amazon - USA daily search demand",
            "One row per day (~90 days) | index 0-100 (relative, not a head-count) | source: Google Trends, US", 2)
    _header(ws, 4, ["Date", "Amazon demand (0-100)"])
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 22
    if not daily:
        m = _val(ws, 5, 1, "Fills in on the next successful daily pull (Google rate-limit cooldown).",
                 align="left", color=GREY)
        ws.merge_cells("A5:B5")
        return
    r = 5
    for d, v in daily:
        _val(ws, r, 1, d, fmt="yyyy-mm-dd", align="left")
        _val(ws, r, 2, int(v), fmt="0")
        r += 1
    ws.freeze_panes = "A5"
    _line_chart(ws, "Amazon USA daily demand", "Index (0-100)", "Date", r - 1, "D4")


def _build_categories(wb, cats):
    ws = wb.create_sheet("Categories")
    _banner(ws, "Your Amazon product categories - USA demand now",
            "Latest reading per category | index 0-100 | use the Rhythm tab for ad timing", 2)
    _header(ws, 4, ["Category", "Demand now (0-100)"])
    r = 5
    for name, v in cats:
        _val(ws, r, 1, name, align="left")
        _val(ws, r, 2, int(v), fmt="0")
        r += 1
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 22
    ws.freeze_panes = "A5"
    if r - 1 >= 5:
        ch = BarChart()
        ch.type = "bar"
        ch.title = "Category demand (now)"
        ch.height, ch.width = 8, 18
        ch.legend = None
        ch.add_data(Reference(ws, min_col=2, min_row=4, max_row=r - 1), titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=1, min_row=5, max_row=r - 1))
        ws.add_chart(ch, "D4")


def _build_dashboard(wb, metrics, tz, updated, has_hourly, hourly_last):
    ws = wb.create_sheet("Dashboard", 0)
    _banner(ws, "Amazon - USA market demand tracker",
            f"Refreshes every 30 min | all times {tz} | source: Google Trends (US) | built {updated}", 4)
    fr = ws.cell(3, 1, f"Latest data point: {metrics.get('latest_str','n/a')} {tz}   |   {metrics.get('fresh','n/a')}")
    fr.font = Font(name=FONT, size=11, bold=True,
                   color=("0F6E56" if str(metrics.get("fresh", "")).startswith("CURRENT") else "A32D2D"))
    ws.merge_cells("A3:D3")
    t = ws.cell(4, 1, "Key metrics")
    t.font = Font(name=FONT, size=12, bold=True)
    cards = [
        ("Current demand (latest hour)", metrics["current"]),
        ("7-day average", metrics["avg"]),
        ("7-day peak", metrics["peak"]),
        ("7-day low", metrics["low"]),
        ("Busiest hour of day", metrics["busiest"]),
        ("Quietest hour of day", metrics["quietest"]),
    ]
    for i, (label, value) in enumerate(cards):
        r = 5 + i
        _val(ws, r, 1, label, align="left", fill=CARD, bold=True)
        _val(ws, r, 2, value, fmt=("0" if isinstance(value, (int, float)) else None), fill=CARD)
    note = ("What the numbers mean: a 0-100 relative search-demand index from Google Trends (US) - "
            "it shows when demand is high vs low, NOT how many people. For real visit counts / "
            "time-on-site use Similarweb (paid); for real ad clicks use Amazon Marketing Stream.")
    ws.merge_cells("A12:D15")
    n = ws.cell(12, 1, note)
    n.font = Font(name=FONT, size=9, color="7A5C00")
    n.fill = PatternFill("solid", fgColor=NOTE)
    n.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    ws.column_dimensions["A"].width = 30
    for col in ("B", "C", "D"):
        ws.column_dimensions[col].width = 16
    if has_hourly:
        ch = LineChart()
        ch.title = "Amazon USA hourly demand"
        ch.height, ch.width = 8, 26
        ch.legend = None
        h = wb["Hourly"]
        ch.add_data(Reference(h, min_col=2, min_row=4, max_row=hourly_last), titles_from_data=True)
        ch.set_categories(Reference(h, min_col=1, min_row=5, max_row=hourly_last))
        ws.add_chart(ch, "A17")


def _build_methodology(wb):
    ws = wb.create_sheet("Methodology")
    _banner(ws, "Methodology & honest limits", "Read this before acting on the numbers", 1)
    lines = [
        "Source: Google Trends, geography = United States. Pulled automatically every hour.",
        "The value is a RELATIVE search-demand index, 0-100, where 100 = the busiest point in the window.",
        "It is NOT a count of people, visits, sessions, or sales.",
        "Times are shown in IST (converted from US Eastern collection).",
        "",
        "What Google Trends CANNOT give (no workaround):",
        "  - How many people visit amazon.com  ->  needs Similarweb (paid, estimated, daily/monthly).",
        "  - Average time spent on Amazon  ->  needs Similarweb (paid, estimated).",
        "  - Real ad clicks / spend / sales by hour  ->  needs Amazon Marketing Stream (Ads API).",
        "",
        "Good for: spotting when US Amazon demand is high vs low (timing) and tracking the trend over time.",
        "Not good for: absolute headcounts. Short windows are noisy; reliability grows with weeks of history.",
    ]
    for i, txt in enumerate(lines):
        c = ws.cell(4 + i, 1, txt)
        c.font = Font(name=FONT, size=10, color="333333")
        c.alignment = Alignment(horizontal="left")
    ws.column_dimensions["A"].width = 112


def _build_month(wb, year, month, day_vals, day_hours, tz):
    """Main monthly sheet: one row per calendar day with that day's avg/peak/low."""
    name = f"{calendar.month_name[month]} {year}"
    ws = wb.create_sheet(name)
    ndays = calendar.monthrange(year, month)[1]
    _banner(ws, f"Amazon - USA demand, {name} (daily summary, {tz})",
            "One row per day | avg / peak / low of that day's hourly index (0-100) | blank = no data yet", 6)
    _header(ws, 4, ["Date", "Day", "Avg (0-100)", "Peak", "Peak hour", "Low"])
    for i in range(ndays):
        day, r = i + 1, 5 + i
        d = datetime.date(year, month, day)
        _val(ws, r, 1, d, fmt="mmm d", align="left")
        _val(ws, r, 2, d.strftime("%a"))
        vals = day_vals.get(day)
        if vals:
            hours = day_hours.get(day, {})
            peak_h = max(hours, key=hours.get)
            _val(ws, r, 3, round(sum(vals) / len(vals)), fmt="0")
            _val(ws, r, 4, max(vals), fmt="0")
            _val(ws, r, 5, _hour_label(peak_h))
            _val(ws, r, 6, min(vals), fmt="0")
        else:
            for c in range(3, 7):
                _val(ws, r, c, "")
    last = 4 + ndays
    for col, w in zip("ABCDEF", (10, 8, 12, 8, 12, 8)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A5"
    ch = LineChart()
    ch.title = f"Daily average demand - {name}"
    ch.height, ch.width = 8, 26
    ch.legend = None
    ch.y_axis.title = "Index (0-100)"
    ch.add_data(Reference(ws, min_col=3, min_row=4, max_row=last), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=5, max_row=last))
    ws.add_chart(ch, "H4")


def _build_grid(wb, year, month, day_hours, tz, name="Hourly grid", half_hour=False):
    """Day x hour heatmap grid: rows = days of the month, columns = hours 00-23."""
    ws = wb.create_sheet(name)
    ndays = calendar.monthrange(year, month)[1]
    offset_note = " (times shown as HH:30 — IST is UTC+5:30, so data always lands at the :30 mark)" if half_hour else ""
    _banner(ws, f"Hourly demand grid - {calendar.month_name[month]} {year} (day x hour, {tz})",
            f"Each cell = that day & hour's Amazon demand index (0-100). Darker = higher. Blank = no data.{offset_note}", 25)
    col_labels = [f"{h:02d}:30" if half_hour else f"{h:02d}" for h in range(24)]
    _header(ws, 4, ["Date"] + col_labels)
    for i in range(ndays):
        day, r = i + 1, 5 + i
        d = datetime.date(year, month, day)
        _val(ws, r, 1, d, fmt="mmm d", align="left")
        hours = day_hours.get(day, {})
        for h in range(24):
            v = hours.get(h)
            _val(ws, r, 2 + h, int(v) if v is not None else "", fmt="0")
    last = 4 + ndays
    ws.column_dimensions["A"].width = 10
    for h in range(24):
        ws.column_dimensions[get_column_letter(2 + h)].width = 4.5
    ws.freeze_panes = "B5"
    ws.conditional_formatting.add(
        f"B5:{get_column_letter(25)}{last}",
        ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF",
                       end_type="num", end_value=100, end_color="1D9E75"))


def _build_log(wb, log_rows, tz):
    """Permanent hourly archive: one row per hour, kept beyond Google's 7-day window."""
    ws = wb.create_sheet("Hourly log")
    _banner(ws, f"Hourly archive - Amazon USA demand ({tz})",
            "Permanent record, one row per hour, kept beyond Google's 7-day window | index 0-100", 2)
    _header(ws, 4, [f"Hour ({tz})", "Amazon demand (0-100)"])
    r = 5
    for hr, val in log_rows:
        _val(ws, r, 1, hr, fmt="yyyy-mm-dd  hh:mm", align="left")
        _val(ws, r, 2, int(val), fmt="0")
        r += 1
    if not log_rows:
        _val(ws, 5, 1, "Fills in each hour.", align="left", color=GREY)
        ws.merge_cells("A5:B5")
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 22
    ws.freeze_panes = "A5"


def _fmt_visits(n):
    """Format large visit numbers: 2,430,000,000 → '2.43 B'"""
    if n >= 1_000_000_000:
        return f"{n/1_000_000_000:.2f} B"
    if n >= 1_000_000:
        return f"{n/1_000_000:.1f} M"
    return f"{n:,}"


def _fmt_duration(sec):
    m, s = divmod(int(sec), 60)
    return f"{m}m {s:02d}s"


def _build_sw_estimates(wb, sw_df, trends_df, primary):
    """SW Estimates tab: SimilarWeb monthly stats + calculated daily/hourly estimates."""
    import calendar as _cal
    ws = wb.create_sheet("SW Estimates")

    _banner(ws,
            "Amazon.com — Traffic Estimates (SimilarWeb + Cloudflare)",
            "Source: SimilarWeb public page (estimated, not real) + Cloudflare Radar (real device split). "
            "Daily/hourly figures are calculated. Actual Amazon traffic is not publicly available.", 8)

    if sw_df is None or sw_df.empty:
        ws.cell(5, 1, "No data yet — will populate on next tracker run.")
        return

    row = 4
    for _, m in sw_df.iterrows():
        ym = m["year_month"]           # "2026-05"
        yr, mo = int(ym[:4]), int(ym[5:])
        days_in_month = _cal.monthrange(yr, mo)[1]
        month_label = f"{_cal.month_name[mo]} {yr}"
        monthly = int(m["monthly_visits"])
        daily   = monthly // days_in_month
        hourly_flat = daily // 24

        # Build Google Trends hourly profile for this month to weight hourly estimates
        hourly_profile = {}
        if trends_df is not None and not trends_df.empty:
            p = trends_df[(trends_df["term"] == primary) &
                          (trends_df["ts"].dt.year == yr) &
                          (trends_df["ts"].dt.month == mo)]
            if not p.empty:
                avg = p["value"].mean()
                if avg > 0:
                    hourly_profile = {
                        h: round(daily * (grp["value"].mean() / avg))
                        for h, grp in p.groupby(p["ts"].dt.hour)
                    }

        # ── Section header ──────────────────────────────────────────
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
        hc = ws.cell(row, 1, f"▶  {month_label}")
        hc.font = Font(name=FONT, size=12, bold=True, color="FFFFFF")
        hc.fill = PatternFill("solid", fgColor=NAVY)
        hc.alignment = Alignment(horizontal="left", indent=1)
        ws.row_dimensions[row].height = 20
        row += 1

        # ── Monthly summary block ────────────────────────────────────
        _header(ws, row, ["Metric", "Value", "", "Traffic Sources", "%", "", "Device Split", "%"])
        row += 1

        summary_left = [
            ("Monthly visits (est.)",    _fmt_visits(monthly)),
            ("Daily visits (est.)",      _fmt_visits(daily)),
            ("Hourly visits (flat avg)", _fmt_visits(hourly_flat)),
            ("Avg visit duration",       _fmt_duration(m["avg_duration_sec"])),
            ("Pages per visit",          f"{m['pages_per_visit']:.1f}"),
            ("Bounce rate",              f"{m['bounce_rate']:.1f}%"),
        ]
        sources = [
            ("Direct",   m["pct_direct"]),
            ("Search",   m["pct_search"]),
            ("Referral", m["pct_referral"]),
            ("Social",   m["pct_social"]),
            ("Mail",     m["pct_mail"]),
            ("Display",  m["pct_display"]),
        ]
        devices = [
            ("Desktop", m["pct_desktop"]),
            ("Mobile",  m["pct_mobile"]),
        ]

        for i, (label, val) in enumerate(summary_left):
            r = row + i
            _val(ws, r, 1, label, align="left", fill=CARD)
            _val(ws, r, 2, val,   align="center", bold=True)
        for i, (src, pct) in enumerate(sources):
            r = row + i
            _val(ws, r, 4, src,          align="left",   fill=CARD)
            _val(ws, r, 5, f"{pct:.1f}%", align="center", bold=True)
        for i, (dev, pct) in enumerate(devices):
            r = row + i
            _val(ws, r, 7, dev,           align="left",   fill=CARD)
            _val(ws, r, 8, f"{pct:.1f}%", align="center", bold=True)

        row += max(len(summary_left), len(sources)) + 1

        # ── Hourly demand-adjusted estimates ─────────────────────────
        _header(ws, row, ["Hour (IST)", "IST Time", "Demand Index", "Est. Visits/hr", "vs Flat Avg", "", "", ""])
        row += 1

        for h in range(24):
            ist_time = f"{h:02d}:30"
            idx = hourly_profile.get(h)
            if idx is not None:
                diff = idx - hourly_flat
                diff_str = (f"+{_fmt_visits(diff)}" if diff >= 0 else f"-{_fmt_visits(abs(diff))}")
                fill = "E8F5E9" if diff >= 0 else "FFEBEE"
                _val(ws, row, 1, f"{h:02d}:xx IST")
                _val(ws, row, 2, ist_time)
                _val(ws, row, 3, idx,          fmt="0")
                _val(ws, row, 4, _fmt_visits(idx), bold=True, fill=fill)
                _val(ws, row, 5, diff_str,     fill=fill)
            else:
                _val(ws, row, 1, f"{h:02d}:xx IST")
                _val(ws, row, 2, ist_time)
                _val(ws, row, 3, "—")
                _val(ws, row, 4, _fmt_visits(hourly_flat), fill="F5F5F5")
                _val(ws, row, 5, "(flat avg)",             fill="F5F5F5")
            row += 1

        # Source note
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
        nc = ws.cell(row, 1,
            f"Source: SimilarWeb public estimates (similarweb.com/website/amazon.com) | "
            f"Device split: Cloudflare Radar (real) | Hourly profile: Google Trends index | "
            f"Updated: {m['updated_at'][:10]}")
        nc.font = Font(name=FONT, size=8, italic=True, color=GREY)
        nc.alignment = Alignment(horizontal="left", indent=1)
        row += 2

    # Column widths
    for col, w in zip("ABCDEFGH", (14, 10, 14, 18, 14, 4, 14, 10)):
        ws.column_dimensions[get_column_letter(ord(col) - ord("A") + 1)].width = w
    ws.freeze_panes = "A5"


def build_workbook(df, daily_df, log_df, config, out_dir, sw_df=None):
    primary = config.get("primary_term", "Amazon")
    tz = config.get("timezone_note", "IST")
    updated = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")

    amz = []
    if df is not None and not df.empty:
        a = df[df["term"] == primary].sort_values("ts")
        amz = [(ts.to_pydatetime(), int(v)) for ts, v in zip(a["ts"], a["value"])]

    vals = [v for _, v in amz]
    byh = defaultdict(list)
    for ts, v in amz:
        byh[ts.hour].append(v)
    rhythm = {h: round(sum(byh[h]) / len(byh[h])) for h in byh}
    now_dt = datetime.datetime.now()
    if amz:
        latest_ts = amz[-1][0]
        age_h = (now_dt - latest_ts).total_seconds() / 3600
        fresh = (f"CURRENT — {age_h:.1f}h behind (Google's normal lag)"
                 if age_h <= 2.5 else f"STALE — {age_h:.1f}h old, check the tracker")
        metrics = {
            "current": amz[-1][1],
            "avg": round(sum(vals) / len(vals)),
            "peak": max(vals),
            "low": min(vals),
            "busiest": _hour_label(max(rhythm, key=rhythm.get)),
            "quietest": _hour_label(min(rhythm, key=rhythm.get)),
            "latest_str": latest_ts.strftime("%b %d, %H:%M"),
            "fresh": fresh,
        }
    else:
        metrics = {k: "n/a" for k in ("current", "avg", "peak", "low", "busiest", "quietest", "latest_str", "fresh")}

    daily = []
    if daily_df is not None and not daily_df.empty:
        d = daily_df.sort_values("date")
        daily = [(ts.to_pydatetime(), int(v)) for ts, v in zip(d["date"], d["value"])]

    cats = []
    grp = config.get("ad_spend_group")
    if df is not None and not df.empty and grp:
        g = df[df["group_name"] == grp]
        for term in g["term"].unique():
            tdf = g[g["term"] == term].sort_values("ts")
            if not tdf.empty:
                cats.append((term, int(round(tdf["value"].iloc[-3:].mean()))))
        cats.sort(key=lambda kv: kv[1], reverse=True)

    # Collect all (year, month) pairs that have data — build a tab for each
    ist_z, pt_z = ZoneInfo("Asia/Kolkata"), ZoneInfo("America/Los_Angeles")
    months_seen = sorted({(ts.year, ts.month) for ts, _ in amz})

    # Per-month data structures: {(year,month): {day: [vals]}, {day: {hour: val}}, {day: {hour: val}}}
    all_day_vals   = {}
    all_day_hours  = {}
    all_day_hrs_pt = {}
    for ym in months_seen:
        y, m = ym
        dv, dh, dhpt = defaultdict(list), defaultdict(dict), defaultdict(dict)
        for ts, v in amz:
            if ts.year == y and ts.month == m:
                dv[ts.day].append(v)
                dh[ts.day][ts.hour] = v
            pt = ts.replace(tzinfo=ist_z).astimezone(pt_z)
            if pt.year == y and pt.month == m:
                dhpt[pt.day][pt.hour] = v
        all_day_vals[ym]   = dv
        all_day_hours[ym]  = dh
        all_day_hrs_pt[ym] = dhpt

    now = datetime.datetime.now()
    year, month = now.year, now.month

    log_rows = []
    if log_df is not None and not log_df.empty:
        lg = log_df.sort_values("reading_ts")
        log_rows = [(t.to_pydatetime(), int(v)) for t, v in zip(lg["reading_ts"], lg["value"])]

    wb = Workbook()
    wb.remove(wb.active)
    hourly_last = _build_hourly(wb, amz, tz)
    _build_rhythm(wb, rhythm, tz)
    _build_daily(wb, daily)
    _build_categories(wb, cats)

    # Build calendar summary + IST grid + PT grid for every month that has data
    month_tab_names = []
    for ym in months_seen:
        y, m = ym
        mn = f"{calendar.month_name[m]} {y}"
        month_tab_names.append(mn)
        _build_month(wb, y, m, all_day_vals[ym], all_day_hours[ym], tz)
        ist_name = f"Hourly grid {mn}"
        pt_name  = f"Hourly grid {mn} (PT)"
        _build_grid(wb, y, m, all_day_hours[ym],  tz,   name=ist_name, half_hour=True)
        _build_grid(wb, y, m, all_day_hrs_pt[ym], "PT", name=pt_name)

    _build_log(wb, log_rows, tz)
    _build_dashboard(wb, metrics, tz, updated, bool(amz), hourly_last)
    _build_sw_estimates(wb, sw_df, df, primary)
    _build_methodology(wb)

    # Tab order: Dashboard → each month (calendar then IST grid then PT grid) → log → hourly → rhythm → daily → categories → SW → methodology
    order = ["Dashboard"]
    for mn in month_tab_names:
        order += [mn, f"Hourly grid {mn}", f"Hourly grid {mn} (PT)"]
    order += ["Hourly log", "Hourly", "Rhythm", "Daily", "Categories", "SW Estimates", "Methodology"]
    wb._sheets.sort(key=lambda s: order.index(s.title) if s.title in order else 99)

    path = out_dir / "Amazon_USA_Market_Tracker.xlsx"
    tmp = out_dir / "Amazon_USA_Market_Tracker.tmp.xlsx"
    wb.save(tmp)
    os.replace(tmp, path)  # atomic swap: the file is never half-written when you open it
    print(f"  [workbook] wrote {path.name} ({len(amz)} hourly rows, {len(daily)} daily rows)")
    return path
