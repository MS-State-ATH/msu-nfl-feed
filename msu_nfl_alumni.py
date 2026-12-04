#!/usr/bin/env python3
"""
MSU NFL Alumni puller
---------------------
Pulls current NFL rosters and contract data from nflverse (free, open data on
GitHub), keeps every player whose college history includes Mississippi State,
and writes a clean sheet (CSV + XLSX) for checking against Spotrac.

Sources
  Rosters   : nflverse-data release "rosters"   (NFL.com / Sleeper based)
  Contracts : nflverse-data release "contracts" (sourced from OverTheCap.com)

Usage
  pip install pandas pyarrow openpyxl
  python msu_nfl_alumni.py                 # current season, writes ./output
  python msu_nfl_alumni.py --season 2026 --out ./output
  python msu_nfl_alumni.py --include-cut   # also keep players currently cut/released
  python msu_nfl_alumni.py --rss           # also write output/feed.xml (RSS 2.0)
  python msu_nfl_alumni.py --rss --exclude-transfers --feed-url https://example.com/feed.xml

Notes
  * Career earnings = sum of OTC "cash_paid" by season. "incl. <season>" counts the
    full scheduled cash for the current season, even mid-season.
  * Projected Career Earnings = earnings incl. current season + all cash scheduled
    in future seasons of the current contract. Future cash is NOT guaranteed: a
    release, trade, restructure or extension changes it. "Paid Through" is the last
    season with scheduled cash (void years with $0 are ignored).
  * Dollar figures from OTC are converted from millions to whole dollars.
  * "Active" = on a 53-man roster (ACT), practice squad (DEV), reserve/IR (RES),
    or inactive list (INA). Cut, retired and traded-away rows are dropped unless
    --include-cut is passed.
  * Transfers: nflverse rosters list every college a player attended
    ("USC; Mississippi State"). OTC (and usually Spotrac) list one college.
    The sheet flags these so you can decide whether to count them.
"""
import argparse
import datetime as dt
import io
import os
import sys
import urllib.request
from email.utils import format_datetime
from xml.sax.saxutils import escape

import pandas as pd

BASE = "https://github.com/nflverse/nflverse-data/releases/download"
SCHOOL = "Mississippi State"
ACTIVE_STATUSES = {"ACT", "DEV", "RES", "INA"}
# Manual corrections from confirmed sources, used to fill or replace a season's
# cash paid. Format: gsis_id: {season: dollars_paid}
MANUAL_CASH = {
    "00-0035643": {2020: 1_070_625},  # Jeffery Simmons - 2020 missing in OTC data
}# Players to always leave out, e.g. wrongly tagged as MSU in OTC data. gsis_id: reason
EXCLUDE_IDS = {
    "00-0040067": "Jacardia Wright - not an MSU player (OTC error)",
}

TEAM_NAMES = {
    "ARI": "Cardinals", "ATL": "Falcons", "BAL": "Ravens", "BUF": "Bills", "CAR": "Panthers",
    "CHI": "Bears", "CIN": "Bengals", "CLE": "Browns", "DAL": "Cowboys", "DEN": "Broncos",
    "DET": "Lions", "GB": "Packers", "HOU": "Texans", "IND": "Colts", "JAX": "Jaguars",
    "KC": "Chiefs", "LA": "Rams", "LAR": "Rams", "LAC": "Chargers", "LV": "Raiders",
    "MIA": "Dolphins", "MIN": "Vikings", "NE": "Patriots", "NO": "Saints", "NYG": "Giants",
    "NYJ": "Jets", "PHI": "Eagles", "PIT": "Steelers", "SEA": "Seahawks", "SF": "49ers",
    "TB": "Buccaneers", "TEN": "Titans", "WAS": "Commanders",
}

STATUS_LABELS = {
    "ACT": "Active roster", "DEV": "Practice squad", "RES": "Reserve / IR",
    "INA": "Inactive", "CUT": "Released", "RET": "Retired", "TRD": "Traded",
}


def fetch(url: str) -> bytes:
    print(f"  downloading {url}")
    with urllib.request.urlopen(url, timeout=120) as r:
        return r.read()


def has_msu(colleges) -> bool:
    if not isinstance(colleges, str):
        return False
    return any(c.strip() == SCHOOL for c in colleges.split(";"))


def cap_for_year(season_history, year: int):
    """Pull cap number / base salary for one season from OTC season_history."""
    if season_history is None:
        return None, None
    for row in season_history:
        if str(row.get("year")) == str(year):
            return row.get("cap_number"), row.get("base_salary")
    return None, None


def career_cash(season_history, season: int, overrides=None):
    """Sum OTC cash_paid by season. Returns (thru prior season, incl. current season, gap years)."""
    if season_history is None:
        return None, None, [], None, None
    by_year = {}
    for row in season_history:
        y = str(row.get("year"))
        if y.isdigit():
            by_year[int(y)] = by_year.get(int(y), 0) + float(row.get("cash_paid") or 0)
    for y, dollars in (overrides or {}).items():
        by_year[int(y)] = dollars / 1_000_000  # OTC data is in millions
    if not by_year:
        return None, None, [], None, None
    prior = sum(v for y, v in by_year.items() if y < season)
    incl = prior + by_year.get(season, 0)
    future = sum(v for y, v in by_year.items() if y > season)
    paid_years = [y for y, v in by_year.items() if v > 0]
    through = max(paid_years) if paid_years else None
    first = min(by_year)
    gaps = [y for y in range(first, season) if y not in by_year]
    return prior, incl, gaps, future, through


def short_money(v):
    """$335.4M / $586K style, for the ticker."""
    if v is None or pd.isna(v):
        return None
    v = float(v)
    if v >= 1e9:
        return f"${v / 1e9:.2f}B"
    if v >= 1e6:
        return f"${v / 1e6:.1f}M"
    return f"${v / 1e3:.0f}K"


def write_rss(df, path, season, feed_url, exclude_transfers):
    """One <item> per player, plus a lead item with group totals. Ticker-friendly titles."""
    d = df.copy()
    if exclude_transfers:
        d = d[d["Colleges (nflverse)"].fillna("").str.strip().isin(["", SCHOOL])]
        d = d[~d["Flags"].fillna("").str.contains("likely OTC error")]
    now = format_datetime(dt.datetime.now(dt.timezone.utc))
    proj_col, incl_col = "Projected Career Earnings", f"Career Earnings incl. {season}"
    # same number the ticker shows: career earnings, or rookie contract value if none yet
    d["_sort"] = d[incl_col].fillna(d["Contract Value"])
    d = d.sort_values("_sort", ascending=False, na_position="last")
    items = []

    total_incl, total_proj = d[incl_col].sum(), d[proj_col].sum()
    lead = (f"Active Bulldogs in the NFL  |  {short_money(total_incl)} career earnings  |  "
            f"{short_money(total_proj)} projected under contract")
    items.append((lead, lead, "msu-nfl-totals"))

    for _, row in d.iterrows():
        team = TEAM_NAMES.get(str(row["Team"]), str(row["Team"]))
        parts = [str(row["Player"]).upper(), f"{row['Pos']}  {team}"]
        if short_money(row[incl_col]):
            parts.append(f"{short_money(row[incl_col])} career earnings")
        elif short_money(row["Contract Value"]):
            parts.append(f"{short_money(row['Contract Value'])} rookie contract")
        title = "  |  ".join(parts)
        desc = "; ".join(
            f"{k}: {short_money(row[k])}" for k in
            ["APY", incl_col, proj_col] if short_money(row[k])
        ) + f"; Status: {row['Roster Status']}"
        items.append((title, desc, f"msu-nfl-{row['gsis_id']}"))

    xml_items = "\n".join(
        f"""    <item>
      <title>{escape(t)}</title>
      <description>{escape(desc)}</description>
      <guid isPermaLink="false">{escape(g)}</guid>
      <pubDate>{now}</pubDate>
    </item>""" for t, desc, g in items)
    link = escape(feed_url or "https://github.com/nflverse/nflverse-data")
    self_link = f'\n    <atom:link href="{escape(feed_url)}" rel="self" type="application/rss+xml"/>' if feed_url else ""
    xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<rss version="2.0" xmlns:atom="http://www.w3.org/2005/Atom">
  <channel>
    <title>Mississippi State in the NFL</title>
    <link>{link}</link>{self_link}
    <description>Active NFL players from Mississippi State with career earnings ({season} season). Data: nflverse / OverTheCap.</description>
    <language>en-us</language>
    <lastBuildDate>{now}</lastBuildDate>
    <ttl>360</ttl>
{xml_items}
  </channel>
</rss>
"""
    with open(path, "w", encoding="utf-8") as f:
        f.write(xml)
    return len(items)


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--season", type=int, default=None,
                   help="NFL season (defaults to current: Sep-Dec = this year, Jan-Aug = last year)")
    p.add_argument("--out", default="output")
    p.add_argument("--include-cut", action="store_true")
    p.add_argument("--rss", action="store_true", help="also write <out>/feed.xml")
    p.add_argument("--feed-url", default="", help="public URL where feed.xml will live")
    p.add_argument("--exclude-transfers", action="store_true",
                   help="RSS only: leave out players who also attended another college")
    a = p.parse_args()

    today = dt.date.today()
    season = a.season or (today.year if today.month >= 9 else today.year - 1)
    os.makedirs(a.out, exist_ok=True)

    print(f"Season {season}")
    roster = pd.read_csv(io.BytesIO(fetch(f"{BASE}/rosters/roster_{season}.csv")), dtype=str)
    contracts = pd.read_parquet(io.BytesIO(fetch(f"{BASE}/contracts/historical_contracts.parquet")))

    # ---- Roster side: anyone with MSU anywhere in their college history ----
    roster["msu_listed"] = roster["college"].apply(has_msu)
    roster["msu_only_college"] = roster["college"].fillna("").str.strip() == SCHOOL
    r = roster[roster["msu_listed"]].copy()

    # ---- Contract side: active OTC contracts where OTC's college is MSU ----
    c_all = contracts[contracts["is_active"] == True].copy()  # noqa: E712
    c_all = c_all.sort_values("year_signed").drop_duplicates("gsis_id", keep="last")
    c_msu_ids = set(c_all.loc[c_all["college"] == SCHOOL, "gsis_id"].dropna())

    ids = set(r["gsis_id"].dropna()) | c_msu_ids
    c = c_all[c_all["gsis_id"].isin(ids)].set_index("gsis_id")
    # look up every candidate on the full roster, so OTC-only players still get team/status
    r = roster[roster["gsis_id"].isin(ids)].set_index("gsis_id")

    rows = []
    for gid in sorted(ids):
        if gid in EXCLUDE_IDS:
            continue
        rr = r.loc[gid] if gid in r.index else None
        cc = c.loc[gid] if gid in c.index else None
        status = rr["status"] if rr is not None else ""
        if not a.include_cut and rr is not None and status not in ACTIVE_STATUSES:
            continue
        cap, base = cap_for_year(cc["season_history"], season) if cc is not None else (None, None)
        earn_prior, earn_incl, gaps, future, through = (
            career_cash(cc["season_history"], season, MANUAL_CASH.get(gid)) if cc is not None else (None, None, [], None, None))
        projected = earn_incl + future if earn_incl is not None else None
        projected_from_value = False
        if projected is None and cc is not None and pd.notna(cc["value"]):
            # no year-by-year data (usually this year's rookies): first contract = whole career so far
            projected, projected_from_value = cc["value"], True

        def money(v):
            return round(float(v) * 1_000_000) if v is not None and pd.notna(v) else None

        flags = []
        if rr is None:
            flags.append("Not on current nflverse roster (OTC only)")
        elif not rr["msu_listed"]:
            flags.append(f"Roster lists college as {rr['college']} - likely OTC error")
        elif not rr["msu_only_college"]:
            flags.append("Transfer / multiple colleges")
        if gid in MANUAL_CASH:
            flags.append("Manual correction: " + ", ".join(
                f"{y} cash ${v:,.0f}" for y, v in MANUAL_CASH[gid].items()))
        if gaps:
            flags.append(f"Earnings missing season(s): {', '.join(map(str, gaps))}")
        if cc is not None and earn_incl is None:
            flags.append("No season-by-season pay data (career earnings blank)")
        if projected_from_value:
            flags.append("Projected = total contract value")
        if cc is None:
            flags.append("No active OTC contract")
        elif cc["college"] != SCHOOL:
            flags.append(f"OTC lists college as {cc['college']}")

        rows.append({
            "Player": rr["full_name"] if rr is not None else cc["player"],
            "Pos": rr["position"] if rr is not None else cc["position"],
            "Team": rr["team"] if rr is not None else cc["team"],
            "Roster Status": STATUS_LABELS.get(status, status or "Unknown"),
            "Colleges (nflverse)": rr["college"] if rr is not None else "",
            "College (OTC)": cc["college"] if cc is not None else "",
            "Yrs Exp": int(rr["years_exp"]) if rr is not None and pd.notna(rr["years_exp"]) else None,
            "Draft Year": int(cc["draft_year"]) if cc is not None and pd.notna(cc["draft_year"]) else None,
            "Draft Rd": int(cc["draft_round"]) if cc is not None and pd.notna(cc["draft_round"]) else None,
            "Draft Pick": int(cc["draft_overall"]) if cc is not None and pd.notna(cc["draft_overall"]) else None,
            "Contract Signed": int(cc["year_signed"]) if cc is not None and pd.notna(cc["year_signed"]) else None,
            "Contract Years": int(cc["years"]) if cc is not None and pd.notna(cc["years"]) else None,
            "Contract Value": money(cc["value"]) if cc is not None else None,
            "APY": money(cc["apy"]) if cc is not None else None,
            "Guaranteed": money(cc["guaranteed"]) if cc is not None else None,
            f"{season} Cap Hit": money(cap),
            f"{season} Base Salary": money(base),
            f"Career Earnings thru {season - 1}": money(earn_prior),
            f"Career Earnings incl. {season}": money(earn_incl),
            f"Remaining Cash after {season}": money(future),
            "Paid Through": through,
            "Projected Career Earnings": money(projected),
            "Flags": "; ".join(flags),
            "Spotrac Check": "",  # blank column for your manual comparison
            "OTC Page": cc["player_page"] if cc is not None else "",
            "Headshot URL": rr["headshot_url"] if rr is not None else "",
            "gsis_id": gid,
        })

    df = pd.DataFrame(rows).sort_values("APY", ascending=False, na_position="last")
    stamp = today.isoformat()
    csv_path = os.path.join(a.out, f"MSU_NFL_Alumni_{season}_{stamp}.csv")
    xlsx_path = os.path.join(a.out, f"MSU_NFL_Alumni_{season}_{stamp}.xlsx")
    money_cols = {"Contract Value", "APY", "Guaranteed", f"{season} Cap Hit", f"{season} Base Salary",
                  f"Career Earnings thru {season - 1}", f"Career Earnings incl. {season}",
                  f"Remaining Cash after {season}", "Projected Career Earnings"}
    totals = {col: (df[col].sum() if col in money_cols else "") for col in df.columns}
    totals["Player"], totals["Pos"] = "TOTAL", f"{len(df)} players"
    pd.concat([df, pd.DataFrame([totals])]).to_csv(csv_path, index=False)

    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as xw:
        df.to_excel(xw, index=False, sheet_name="MSU NFL Alumni")
        ws = xw.sheets["MSU NFL Alumni"]
        money_cols = {"Contract Value", "APY", "Guaranteed", f"{season} Cap Hit", f"{season} Base Salary",
                  f"Career Earnings thru {season - 1}", f"Career Earnings incl. {season}",
                  f"Remaining Cash after {season}", "Projected Career Earnings"}
        for i, col in enumerate(df.columns, start=1):
            letter = ws.cell(row=1, column=i).column_letter
            width = max(len(col), *(len(str(v)) for v in df[col].fillna(""))) + 2
            ws.column_dimensions[letter].width = min(width, 45)
            if col in money_cols:
                for cell in ws[letter][1:]:
                    cell.number_format = '"$"#,##0'
        # ---- Totals row: SUBTOTAL so totals follow any filter you apply ----
        from openpyxl.styles import Border, Font, PatternFill, Side
        last = len(df) + 1
        tot = last + 1
        bold = Font(bold=True)
        fill = PatternFill("solid", fgColor="E7E6E6")
        top = Border(top=Side(style="thin"))
        for i, col in enumerate(df.columns, start=1):
            cell = ws.cell(row=tot, column=i)
            letter = cell.column_letter
            if i == 1:
                cell.value = "TOTAL"
            elif col == "Pos":
                cell.value = f'=SUBTOTAL(103,A2:A{last})&" players"'
            elif col in money_cols:
                cell.value = f"=SUBTOTAL(109,{letter}2:{letter}{last})"
                cell.number_format = '"$"#,##0'
            cell.font, cell.fill, cell.border = bold, fill, top

        ws.freeze_panes = "B2"
        ws.auto_filter.ref = f"A1:{ws.cell(row=last, column=len(df.columns)).coordinate}"

    print(f"\n{len(df)} players  ->  {csv_path}\n{' ' * (len(str(len(df))) + 13)}->  {xlsx_path}")
    if a.rss:
        rss_path = os.path.join(a.out, "feed.xml")
        n = write_rss(df, rss_path, season, a.feed_url, a.exclude_transfers)
        print(f"RSS: {n} items -> {rss_path}")
    flagged = df[df["Flags"] != ""]
    if len(flagged):
        print(f"{len(flagged)} flagged for review (transfers / data mismatches) - see Flags column.")


if __name__ == "__main__":
    sys.exit(main())
