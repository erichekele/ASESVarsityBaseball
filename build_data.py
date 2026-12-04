"""
ASES Varsity Baseball Dashboard - Data Builder
==============================================
Reads iScore Baseball "Team Stats" exports (season-to-date, one file per
game series) and writes data/season.json for the web dashboard.

FOLDER STRUCTURE (one subfolder per season; name must match ERAS exactly):

    data/raw_season/
        2027/
            Season - 2027-02-21.xlsx     <- iScore export after each series
            Season - 2027-02-28.xlsx
            ...

    data/raw_games/
        2027/
            Record.csv    <- optional, season record AS OF each export date
                             (use it for ties, which iScore doesn't export):
                             Date,W,L,T
                             2027-02-21,2,1,0
            Games.csv     <- optional, one row per game:
                             Date,Opponent,Location,ASES,Opp,Result,Type
                             2027-02-20,Trinity Valley,Home,5,3,W,Non-District

Each iScore export must keep its three tabs (Batting, Pitching, Fielding),
each with a header row starting "#, Name" and a TOTALS row.

Each export is cumulative. The builder subtracts consecutive snapshots to
get stats for each series on its own (the "By Series" view). The season
record comes from Record.csv when it has a row for that export date,
otherwise from the Pitching TOTALS W/L. Per-series records come from
Games.csv when it has games in that window, otherwise from the
difference between consecutive season records.

USAGE:
    python3 build_data.py

To add a season: add its name to ERAS, create the matching subfolders,
drop in the exports, and re-run.
"""

import glob
import json
import os
import re

import pandas as pd

# Ordered oldest -> newest. Controls the season dropdown.
ERAS = [
    "2025",
    "2026",
    "2027",
]

SEASON_RAW_DIR = os.path.join("data", "raw_season")
GAMES_RAW_DIR = os.path.join("data", "raw_games")
OUT_FILE = os.path.join("data", "season.json")

SEASON_FNAME_RE = re.compile(r"Season[ _]-[ _](\d{4}-\d{2}-\d{2})\.xlsx$", re.IGNORECASE)

# Raw counting stats kept per player / team. Everything on the dashboard
# is recalculated from these, so series deltas stay exact.
BAT_COUNTS = ["PA", "AB", "H", "BB", "HBP", "SF", "SO", "Kc", "AB/RSP", "H/RSP", "QAB1", "R", "RBI", "HR", "SB"]
PIT_COUNTS = ["OUTS", "BF", "Str", "PIT", "FPS", "FPB", "H_A", "BB_A", "K", "ER", "W", "L", "SV"]
FLD_COUNTS = ["PO", "A", "ERR"]
ALL_COUNTS = BAT_COUNTS + PIT_COUNTS + FLD_COUNTS


def num(v):
    if v is None:
        return 0.0
    try:
        f = float(v)
    except (TypeError, ValueError):
        return 0.0
    return 0.0 if pd.isna(f) else f


def div(a, b, scale=1.0):
    if not b:
        return None
    return round(a / b * scale, 4)


def read_sheet(path, sheet):
    """Return (header_list, list_of_row_dicts) for one iScore tab."""
    raw = pd.read_excel(path, sheet_name=sheet, header=None)
    hdr_idx = None
    for i, row in raw.iterrows():
        if str(row.iloc[0]).strip() == "#" and str(row.iloc[1]).strip() == "Name":
            hdr_idx = i
            break
    if hdr_idx is None:
        raise ValueError(f"no '#, Name' header row in {sheet}")
    header = []
    for j, c in enumerate(raw.iloc[hdr_idx]):
        c = "" if pd.isna(c) else str(c).strip()
        header.append(c or f"_col{j}")
    rows = []
    for _, r in raw.iloc[hdr_idx + 1:].iterrows():
        name = r.iloc[1]
        if pd.isna(name) or not str(name).strip():
            continue
        d = {}
        for h, v in zip(header, r.tolist()):
            if h not in d:  # keep the first column when names repeat
                d[h] = v
        d["Name"] = str(name).strip()
        rows.append(d)
    return rows


def batting_counts(r):
    pa = num(r.get("PA"))
    return {
        "PA": pa, "AB": num(r.get("AB")), "H": num(r.get("H")), "BB": num(r.get("BB")),
        "HBP": num(r.get("HBP")), "SF": num(r.get("SF")), "SO": num(r.get("SO")),
        "Kc": num(r.get("Kc")), "AB/RSP": num(r.get("AB/RSP")), "H/RSP": num(r.get("H/RSP")),
        # iScore only exports QAB1% (of PA); rebuild the count from it.
        "QAB1": round(num(r.get("QAB1%")) * pa / 100.0, 2),
        "R": num(r.get("R")), "RBI": num(r.get("RBI")), "HR": num(r.get("HR")), "SB": num(r.get("SB")),
    }


def pitching_counts(r):
    return {
        # iScore IP is decimal innings (9.33 = 9 1/3); store whole outs.
        "OUTS": round(num(r.get("IP")) * 3), "BF": num(r.get("BF")),
        "Str": num(r.get("Str")), "PIT": num(r.get("PIT")),
        "FPS": num(r.get("FPS")), "FPB": num(r.get("FPB")),
        "H_A": num(r.get("H")), "BB_A": num(r.get("BB")), "K": num(r.get("K")),
        "ER": num(r.get("ER")), "W": num(r.get("W")), "L": num(r.get("L")), "SV": num(r.get("SV")),
    }


def fielding_counts(r):
    return {"PO": num(r.get("PO")), "A": num(r.get("A")), "ERR": num(r.get("ERR"))}


def rates(c):
    """Dashboard metrics from a counts dict."""
    ip = c["OUTS"] / 3.0
    obp_den = c["AB"] + c["BB"] + c["HBP"] + c["SF"]
    tc = c["PO"] + c["A"] + c["ERR"]
    return {
        # Hitting
        "AVG": div(c["H"], c["AB"]),
        "OBP": div(c["H"] + c["BB"] + c["HBP"], obp_den),
        "QAB%": div(c["QAB1"], c["PA"], 100),
        "CT%": div(c["AB"] - c["SO"], c["AB"], 100),
        "BA/RISP": div(c["H/RSP"], c["AB/RSP"]),
        "K-L%": div(c["Kc"], c["AB"], 100),
        # Pitching
        "IP": round(ip, 4),
        "S%": div(c["Str"], c["PIT"], 100),
        "FPS%": div(c["FPS"], c["FPS"] + c["FPB"], 100),
        "WHIP": div(c["H_A"] + c["BB_A"], ip),
        "K/BB": div(c["K"], c["BB_A"]),
        "K%": div(c["K"], c["BF"], 100),
        "BB/7": div(c["BB_A"] * 7, ip),
        "ERA": div(c["ER"] * 7, ip),
        # Fielding
        "TC": tc,
        "FLD%": div(c["PO"] + c["A"], tc),
    }


def entry(name, counts):
    e = {"name": name, "counts": counts}
    e.update(rates(counts))
    return e


def parse_export(path):
    players = {}
    team = {k: 0.0 for k in ALL_COUNTS}
    for sheet, fn in (("Batting", batting_counts), ("Pitching", pitching_counts), ("Fielding", fielding_counts)):
        for r in read_sheet(path, sheet):
            vals = fn(r)
            if r["Name"].upper() == "TOTALS":
                team.update(vals)
                continue
            p = players.setdefault(r["Name"], {k: 0.0 for k in ALL_COUNTS})
            p.update(vals)
    return team, players


def diff_counts(cur, prev):
    if prev is None:
        return dict(cur)
    return {k: round(cur.get(k, 0) - prev.get(k, 0), 4) for k in ALL_COUNTS}


def is_active(c):
    return c["PA"] > 0 or c["OUTS"] > 0 or (c["PO"] + c["A"] + c["ERR"]) > 0


def load_games(era):
    path = os.path.join(GAMES_RAW_DIR, era, "Games.csv")
    if not os.path.isfile(path):
        return []
    df = pd.read_csv(path)
    df.columns = [str(c).strip() for c in df.columns]
    games = []
    for _, r in df.iterrows():
        if pd.isna(r.get("Date")):
            continue
        games.append({
            "date": pd.to_datetime(r["Date"]).strftime("%Y-%m-%d"),
            "opponent": str(r.get("Opponent", "")).strip(),
            "location": "" if pd.isna(r.get("Location")) else str(r.get("Location")).strip(),
            "ases": None if pd.isna(r.get("ASES")) else int(r.get("ASES")),
            "opp": None if pd.isna(r.get("Opp")) else int(r.get("Opp")),
            "result": str(r.get("Result", "")).strip().upper(),
            "type": "" if pd.isna(r.get("Type")) else str(r.get("Type")).strip(),
        })
    games.sort(key=lambda g: g["date"])
    print(f"Parsed games [{era}]: {len(games)}")
    return games


def load_records(era):
    """Optional Record.csv: season W-L-T as of each export date."""
    path = os.path.join(GAMES_RAW_DIR, era, "Record.csv")
    if not os.path.isfile(path):
        return {}
    df = pd.read_csv(path)
    df.columns = [str(c).strip() for c in df.columns]
    out = {}
    for _, r in df.iterrows():
        if pd.isna(r.get("Date")):
            continue
        d = pd.to_datetime(r["Date"]).strftime("%Y-%m-%d")
        out[d] = {k: int(num(r.get(k))) for k in ("W", "L", "T")}
    return out


def build():
    snapshots, series = [], []
    for era in ERAS:
        era_dir = os.path.join(SEASON_RAW_DIR, era)
        if not os.path.isdir(era_dir):
            print(f"No folder yet for '{era}', skipping")
            continue
        era_snaps = []
        for path in sorted(glob.glob(os.path.join(era_dir, "*.xlsx"))):
            fname = os.path.basename(path)
            m = SEASON_FNAME_RE.match(fname)
            if not m:
                print(f"Skipping (name doesn't match 'Season - YYYY-MM-DD.xlsx'): {era}/{fname}")
                continue
            try:
                team, players = parse_export(path)
            except Exception as e:
                print(f"Error parsing {era}/{fname}: {e}")
                continue
            era_snaps.append({"date": m.group(1), "team": team, "players": players})
            print(f"Parsed snapshot [{era}] {m.group(1)}: {len(players)} players")
        era_snaps.sort(key=lambda s: s["date"])
        games = load_games(era)
        records = load_records(era)

        prev = None
        prev_rec = {"W": 0, "L": 0, "T": 0}
        for i, s in enumerate(era_snaps):
            t = s["team"]
            rec = records.get(s["date"], {"W": int(t["W"]), "L": int(t["L"]), "T": 0})
            snapshots.append({
                "era": era, "date": s["date"],
                "record": rec,
                "team": entry("TOTALS", t),
                "players": [entry(n, c) for n, c in sorted(s["players"].items()) if is_active(c)],
            })
            # Series = this snapshot minus the previous one
            prev_team = prev["team"] if prev else None
            d_team = diff_counts(t, prev_team)
            d_players = []
            for n, c in sorted(s["players"].items()):
                pc = prev["players"].get(n) if prev else None
                dc = diff_counts(c, pc)
                if is_active(dc):
                    d_players.append(entry(n, dc))
            start = prev["date"] if prev else None
            s_games = [g for g in games if (start is None or g["date"] > start) and g["date"] <= s["date"]]
            if s_games:
                w = sum(g["result"] == "W" for g in s_games)
                l = sum(g["result"] == "L" for g in s_games)
                tie = sum(g["result"] == "T" for g in s_games)
            else:
                w, l, tie = (rec[k] - prev_rec[k] for k in ("W", "L", "T"))
            opps = []
            for g in s_games:
                if g["opponent"] and g["opponent"] not in opps:
                    opps.append(g["opponent"])
            series.append({
                "era": era, "index": i + 1, "start_after": start, "date": s["date"],
                "label": f"Series {i + 1}" + (f" vs {', '.join(opps)}" if opps else "") + f" ({s['date']})",
                "record": {"W": w, "L": l, "T": tie},
                "games": s_games,
                "team": entry("TOTALS", d_team),
                "players": d_players,
            })
            prev = s
            prev_rec = rec

    os.makedirs("data", exist_ok=True)
    with open(OUT_FILE, "w", encoding="utf-8") as f:
        json.dump({"eras": ERAS, "snapshots": snapshots, "series": series}, f, indent=1)
    print(f"Wrote {OUT_FILE}: {len(snapshots)} snapshots, {len(series)} series")


if __name__ == "__main__":
    build()
