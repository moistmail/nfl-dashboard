#!/usr/bin/env python3
"""
NFL Prediction Model — Enhanced Weekly Python Pipeline (Power Ratings + EPA + QB)
=================================================================================
100% parity with pipeline/update_nfl_model.ps1, designed for both local Python 3
and unattended GitHub Actions + GitHub Pages deployment.

Fetches:
  - nflverse games.csv
  - starting-QB adjustments (qb_adjust.csv from moistmail/nfl-dashboard)
  - nflverse weekly team EPA stats (stats_team_week_YYYY.csv, cached per year)
  - optional live US consensus odds from The Odds API (--fetch-odds + ODDS_API_KEY)

Outputs:
  - data/dashboard_data.json
  - data/dashboard_data.js  (offline & GitHub Pages dashboard payload)
  - data/predictions_current_week.csv
  - data/power_ratings.csv
  - data/snapshots/week_<N>_<YYYYMMDD_HHMM>.json

Usage:
    python pipeline/nfl_pipeline.py
    python pipeline/nfl_pipeline.py --fetch-odds
    python pipeline/nfl_pipeline.py --backtest
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import math
import os
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import requests

GAMES_URL = "https://raw.githubusercontent.com/nflverse/nfldata/master/data/games.csv"
QB_URL = "https://raw.githubusercontent.com/moistmail/nfl-dashboard/main/qb_adjust.csv"
TEAM_STATS_URL = "https://github.com/nflverse/nflverse-data/releases/download/stats_team/stats_team_week_{season}.csv"
ODDS_API_URL = "https://api.the-odds-api.com/v4/sports/americanfootball_nfl/odds/"

TEAM_ALIAS = {"STL": "LA", "LAR": "LA", "SD": "LAC", "OAK": "LV", "LAS": "LV", "HST": "HOU", "AZ": "ARI"}
DOME_TEAMS = {"ARI", "ATL", "DAL", "DET", "HOU", "IND", "LA", "LAC", "LV", "MIN", "NO"}
OUTDOOR_STADIUMS = {
    "BAL": (39.2780, -76.6227), "BUF": (42.7738, -78.7870), "CAR": (35.2258, -80.8528),
    "CHI": (41.8623, -87.6167), "CIN": (39.0954, -84.5160), "CLE": (41.5061, -81.6995),
    "DEN": (39.7439, -105.0201), "GB": (44.5013, -88.0622), "JAX": (30.3239, -81.6373),
    "KC": (39.0489, -94.4839), "MIA": (25.9580, -80.2389), "NE": (42.0909, -71.2643),
    "NYG": (40.8135, -74.0745), "NYJ": (40.8135, -74.0745), "PHI": (39.9008, -75.1675),
    "PIT": (40.4468, -80.0158), "SEA": (47.5952, -122.3316), "SF": (37.4032, -121.9698),
    "TB": (27.9759, -82.5033), "TEN": (36.1665, -86.7713), "WAS": (38.9076, -76.8645),
}
WIND_COEF = -0.25
WIND_THRESH = 8.0
FULL_TO_ABBR = {
    "Arizona Cardinals": "ARI", "Atlanta Falcons": "ATL", "Baltimore Ravens": "BAL",
    "Buffalo Bills": "BUF", "Carolina Panthers": "CAR", "Chicago Bears": "CHI",
    "Cincinnati Bengals": "CIN", "Cleveland Browns": "CLE", "Dallas Cowboys": "DAL",
    "Denver Broncos": "DEN", "Detroit Lions": "DET", "Green Bay Packers": "GB",
    "Houston Texans": "HOU", "Indianapolis Colts": "IND", "Jacksonville Jaguars": "JAX",
    "Kansas City Chiefs": "KC", "Los Angeles Rams": "LA", "Los Angeles Chargers": "LAC",
    "Las Vegas Raiders": "LV", "Miami Dolphins": "MIA", "Minnesota Vikings": "MIN",
    "New England Patriots": "NE", "New Orleans Saints": "NO", "New York Giants": "NYG",
    "New York Jets": "NYJ", "Philadelphia Eagles": "PHI", "Pittsburgh Steelers": "PIT",
    "Seattle Seahawks": "SEA", "San Francisco 49ers": "SF", "Tampa Bay Buccaneers": "TB",
    "Tennessee Titans": "TEN", "Washington Commanders": "WAS",
}


def norm_team(val: Any) -> str | None:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None
    s = str(val).strip()
    if not s:
        return None
    if s in FULL_TO_ABBR:
        return FULL_TO_ABBR[s]
    u = s.upper()
    return TEAM_ALIAS.get(u, u)


def norm_cdf(z: float) -> float:
    return 0.5 * (1.0 + math.erf(z / math.sqrt(2.0)))


def implied_prob(ml: float | None) -> float | None:
    if ml is None or (isinstance(ml, float) and math.isnan(ml)):
        return None
    return (-ml / (-ml + 100.0)) if ml < 0 else (100.0 / (ml + 100.0))


def clean_num(val: Any) -> float | None:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None
    return float(val)


def rate_teams(
    games_df: pd.DataFrame, teams: list[str],
    mP: np.ndarray, mO: np.ndarray, mD: np.ndarray, lg_default: float,
    hfa: float = 1.5, k: float = 12.0, sos: int = 1, iters: int = 25,
) -> dict[str, Any]:
    idx = {t: i for i, t in enumerate(teams)}
    nt = len(teams)
    done = games_df[games_df["hs"].notna() & games_df["as"].notna()]
    n = len(done)
    lg = lg_default if n == 0 else float((done["hs"] + done["as"]).sum() / (2 * n))

    gp, adj, pf, pa = np.zeros(nt), np.zeros(nt), np.zeros(nt), np.zeros(nt)
    w, l, t_cnt = np.zeros(nt, dtype=int), np.zeros(nt, dtype=int), np.zeros(nt, dtype=int)
    M = np.zeros((nt, nt))

    if n > 0:
        hi = done["home"].map(idx).to_numpy()
        ai = done["away"].map(idx).to_numpy()
        hs, as_ = done["hs"].to_numpy(float), done["as"].to_numpy(float)
        hf = (done["loc"] == "Home").to_numpy(float)
        np.add.at(gp, hi, 1); np.add.at(gp, ai, 1)
        np.add.at(adj, hi, hs - as_ - hfa * hf); np.add.at(adj, ai, as_ - hs + hfa * hf)
        np.add.at(pf, hi, hs - lg); np.add.at(pf, ai, as_ - lg)
        np.add.at(pa, hi, as_ - lg); np.add.at(pa, ai, hs - lg)
        np.add.at(M, (hi, ai), 1); np.add.at(M, (ai, hi), 1)
        margin = hs - as_
        np.add.at(w, hi, (margin > 0).astype(int)); np.add.at(l, ai, (margin > 0).astype(int))
        np.add.at(w, ai, (margin < 0).astype(int)); np.add.at(l, hi, (margin < 0).astype(int))
        np.add.at(t_cnt, hi, (margin == 0).astype(int)); np.add.at(t_cnt, ai, (margin == 0).astype(int))

    den = gp + k
    safe_den = np.where(den == 0, 1.0, den)
    R, O, D = mP.astype(float).copy(), mO.astype(float).copy(), mD.astype(float).copy()
    for _ in range(iters):
        R2 = np.where(den == 0, 0.0, (adj + sos * (M @ R) + k * mP) / safe_den)
        O2 = np.where(den == 0, 0.0, (pf - sos * (M @ D) + k * mO) / safe_den)
        D2 = np.where(den == 0, 0.0, (pa - sos * (M @ O) + k * mD) / safe_den)
        R, O, D = R2, O2, D2
    return dict(R=R, O=O, D=D, lg=lg, GP=gp, W=w, L=l, T=t_cnt, idx=idx)


def compute_season_priors(
    df: pd.DataFrame, season: int, teams: list[str],
    hfa: float, k: float, carry: float, sos: int, pull: float,
) -> tuple[np.ndarray, np.ndarray, np.ndarray, float]:
    z = np.zeros(len(teams))
    pr = rate_teams(df[df["season"] == season - 1], teams, z, z, z, 22.0, hfa, k, sos)
    mP, mO, mD = carry * pr["R"], carry * pr["O"], carry * pr["D"]
    if pull > 0:
        ix0 = {t: i for i, t in enumerate(teams)}
        cur = df[df["season"] == season]
        if len(cur):
            w1 = cur["week"].min()
            for row in cur[(cur["week"] == w1) & cur["sl"].notna()].itertuples():
                h, a = ix0[row.home], ix0[row.away]
                hf = 1.0 if row.loc == "Home" else 0.0
                e = (row.sl - hfa * hf) - (mP[h] - mP[a])
                mP[h] += pull * e / 2.0; mP[a] -= pull * e / 2.0
                if pd.notna(row.tl):
                    f = row.tl - (2 * pr["lg"] + mO[h] + mO[a] + mD[h] + mD[a])
                    mO[h] += pull * f / 4.0; mO[a] += pull * f / 4.0
                    mD[h] += pull * f / 4.0; mD[a] += pull * f / 4.0
    return mP, mO, mD, pr["lg"]


def load_qb_adjust(cache_dir: Path, local_qb_path: Path | None = None) -> dict[str, dict[str, Any]]:
    qb_map: dict[str, dict[str, Any]] = {}
    qb_path = cache_dir / "qb_adjust.csv"
    if local_qb_path and local_qb_path.exists():
        df_q = pd.read_csv(local_qb_path)
    else:
        try:
            rq = requests.get(QB_URL, timeout=20)
            if rq.ok:
                qb_path.write_bytes(rq.content)
        except Exception:
            pass
        if not qb_path.exists():
            return qb_map
        df_q = pd.read_csv(qb_path)
    for row in df_q.itertuples():
        gid = str(getattr(row, "game_id", "") or "").strip()
        if not gid:
            continue
        qb_map[gid] = {
            "s": float(getattr(row, "adj_spread", 0) or 0),
            "t": float(getattr(row, "adj_total", 0) or 0),
            "hq": str(getattr(row, "home_qb", "") or ""),
            "aq": str(getattr(row, "away_qb", "") or ""),
            "hd": float(getattr(row, "home_delta", 0) or 0),
            "ad": float(getattr(row, "away_delta", 0) or 0),
        }
    return qb_map


def load_team_epa(cache_dir: Path, seasons: list[int], current_season: int) -> pd.DataFrame:
    frames = []
    for yr in seasons:
        p = cache_dir / f"stats_team_week_{yr}.csv"
        if yr == current_season or not p.exists():
            try:
                r = requests.get(TEAM_STATS_URL.format(season=yr), timeout=25)
                if r.ok:
                    p.write_bytes(r.content)
            except Exception as exc:
                print(f"Warning: could not fetch team stats for {yr}: {exc}")
        if p.exists():
            t = pd.read_csv(p)
            t = t[t["season_type"] == "REG"].copy()
            t["tm"] = t["team"].map(norm_team)
            t["op"] = t["opponent_team"].map(norm_team)
            p_plays = t["attempts"].fillna(0) + t["sacks_suffered"].fillna(0)
            tot_plays = p_plays + t["carries"].fillna(0)
            t = t[tot_plays > 0].copy()
            t["pepp"] = np.where(
                p_plays.loc[t.index] > 0,
                t["passing_epa"].fillna(0) / p_plays.loc[t.index].clip(lower=1),
                0.0,
            )
            t["epp"] = (t["passing_epa"].fillna(0) + t["rushing_epa"].fillna(0)) / tot_plays.loc[t.index]
            frames.append(t[["season", "week", "tm", "op", "pepp", "epp"]])
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()


def compute_pit_epa(
    df: pd.DataFrame, epa_df: pd.DataFrame, first_season: int, current_season: int,
    ke: float = 6.0, carry: float = 0.5, coef_pass: float = 7.85, coef_tot: float = 0.0,
) -> tuple[pd.DataFrame, dict[str, dict[str, float]]]:
    df = df.copy()
    df["epa_s"] = 0.0
    df["epa_t"] = 0.0
    latest_team_epa: dict[str, dict[str, float]] = {}
    if epa_df.empty:
        return df, latest_team_epa

    lg = epa_df.groupby("season")[["epp", "pepp"]].mean()
    prior_o, prior_d = {}, {}
    for yr, grp in epa_df.groupby("season"):
        prior_o[yr] = grp.groupby("tm")[["epp", "pepp"]].mean() - lg.loc[yr]
        prior_d[yr] = grp.groupby("op")[["epp", "pepp"]].mean() - lg.loc[yr]

    for yr in sorted(df["season"].unique()):
        if yr < first_season:
            continue
        cur_e = epa_df[epa_df["season"] == yr]
        po = prior_o.get(yr - 1, pd.DataFrame(columns=["epp", "pepp"]))
        pd_ = prior_d.get(yr - 1, pd.DataFrame(columns=["epp", "pepp"]))
        base_lg = lg.loc[yr - 1] if (yr - 1) in lg.index else pd.Series({"epp": 0.0, "pepp": 0.0})
        teams = sorted(set(df.loc[df["season"] == yr, "home"]).union(set(df.loc[df["season"] == yr, "away"])))
        weeks = sorted(df.loc[df["season"] == yr, "week"].unique())

        for wk in list(weeks) + [99]:
            past = cur_e[cur_e["week"] < wk]
            b = past[["epp", "pepp"]].mean() if len(past) else base_lg
            o_raw, d_raw, opps = {}, {}, {}
            for tm in teams:
                orows = past[past["tm"] == tm]
                drows = past[past["op"] == tm]
                p_o = po.loc[tm] if tm in po.index else pd.Series({"epp": 0.0, "pepp": 0.0})
                p_d = pd_.loc[tm] if tm in pd_.index else pd.Series({"epp": 0.0, "pepp": 0.0})
                o_raw[tm] = ((orows[["epp", "pepp"]] - b).sum() + ke * carry * p_o) / (len(orows) + ke)
                d_raw[tm] = ((drows[["epp", "pepp"]] - b).sum() + ke * carry * p_d) / (len(drows) + ke)
                opps[tm] = list(orows["op"])
            adj = {}
            for tm in teams:
                ol = opps[tm]
                opp_d = float(np.mean([d_raw[o]["epp"] for o in ol if o in d_raw])) if ol else 0.0
                opp_dp = float(np.mean([d_raw[o]["pepp"] for o in ol if o in d_raw])) if ol else 0.0
                opp_o = float(np.mean([o_raw[o]["epp"] for o in ol if o in o_raw])) if ol else 0.0
                o_adj = float(o_raw[tm]["epp"]) - opp_d
                d_adj = float(d_raw[tm]["epp"]) - opp_o
                o_padj = float(o_raw[tm]["pepp"]) - opp_dp
                adj[tm] = {
                    "o_adj": round(o_adj, 4),
                    "d_adj": round(d_adj, 4),
                    "o_padj": round(o_padj, 4),
                    "net": round(o_adj - d_adj, 4),
                }
            if wk == 99:
                if yr == current_season:
                    latest_team_epa = adj
            else:
                mask = (df["season"] == yr) & (df["week"] == wk)
                for idx_row, g in df[mask].iterrows():
                    h_e, a_e = adj[g["home"]], adj[g["away"]]
                    pass_diff = (h_e["o_padj"] - a_e["d_adj"]) - (a_e["o_padj"] - h_e["d_adj"])
                    epa_tot = h_e["o_adj"] + a_e["o_adj"] + h_e["d_adj"] + a_e["d_adj"]
                    df.at[idx_row, "epa_s"] = round(coef_pass * pass_diff, 3)
                    df.at[idx_row, "epa_t"] = round(coef_tot * epa_tot, 3)
    return df, latest_team_epa


def apply_live_weather(df: pd.DataFrame, current_season: int) -> int:
    """Fetch free Open-Meteo kickoff forecasts for upcoming outdoor NFL games (next 14 days)."""
    today = dt.date.today()
    horizon = today + dt.timedelta(days=14)
    fetched = 0
    mask = (df["season"] == current_season) & df["hs"].isna()
    for i in df[mask].index:
        home = df.at[i, "home"]
        loc = df.at[i, "loc"]
        roof = str(df.at[i, "roof"] or "").strip().lower()
        if not roof:
            roof = "dome" if home in DOME_TEAMS else "outdoors"
            df.at[i, "roof"] = roof
        if loc == "Neutral" or roof in ("dome", "closed") or home not in OUTDOOR_STADIUMS:
            continue
        day_s = str(df.at[i, "day"] or "")[:10]
        try:
            gd = dt.date.fromisoformat(day_s)
        except ValueError:
            continue
        if gd < today or gd > horizon:
            continue
        lat, lon = OUTDOOR_STADIUMS[home]
        tm_s = str(df.at[i, "time"] or "13:00").strip()
        hr = tm_s.split(":")[0].zfill(2) if ":" in tm_s else "13"
        target_ts = f"{day_s}T{hr}:00"
        try:
            r = requests.get(
                "https://api.open-meteo.com/v1/forecast",
                params={
                    "latitude": lat, "longitude": lon,
                    "hourly": "temperature_2m,wind_speed_10m",
                    "temperature_unit": "fahrenheit", "wind_speed_unit": "mph",
                    "timezone": "America/New_York",
                    "start_date": day_s, "end_date": day_s,
                },
                timeout=12,
            )
            if not r.ok:
                continue
            h_data = r.json().get("hourly", {})
            times = h_data.get("time", [])
            if target_ts in times:
                idx = times.index(target_ts)
                df.at[i, "temp"] = round(float(h_data["temperature_2m"][idx]), 1)
                df.at[i, "wind"] = round(float(h_data["wind_speed_10m"][idx]), 1)
                df.at[i, "wx_source"] = "forecast"
                fetched += 1
        except Exception:
            continue
    return fetched


def calc_wind_total_adj(roof: Any, wind: Any) -> float:
    r = str(roof or "").strip().lower()
    w = clean_num(wind)
    if w is None or r not in ("outdoors", "open"):
        return 0.0
    return round(WIND_COEF * max(0.0, w - WIND_THRESH), 2)


def apply_live_odds(df: pd.DataFrame, current_season: int, api_key: str) -> dict[str, Any]:
    meta: dict[str, Any] = {"fetched": False, "retrieved_at": None, "credits_remaining": None, "matched": 0}
    if not api_key:
        print("No ODDS_API_KEY provided; skipping live odds pull.")
        return meta
    try:
        resp = requests.get(
            ODDS_API_URL,
            params={"apiKey": api_key, "regions": "us", "markets": "h2h,spreads,totals", "oddsFormat": "american"},
            timeout=25,
        )
        resp.raise_for_status()
        odds_data = resp.json()
        rem = resp.headers.get("x-requests-remaining")
        meta["fetched"] = True
        meta["retrieved_at"] = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
        meta["credits_remaining"] = int(rem) if rem and rem.isdigit() else None

        cur_idx = df[df["season"] == current_season].index
        matched = 0
        for og in odds_data:
            ha, aa = norm_team(og.get("home_team")), norm_team(og.get("away_team"))
            ko = dt.datetime.fromisoformat(og["commence_time"].replace("Z", "+00:00")).date()
            hit = None
            for i in cur_idx:
                g = df.loc[i]
                gd = dt.date.fromisoformat(str(g["day"])[:10])
                if abs((gd - ko).days) <= 1 and (
                    (g["home"] == ha and g["away"] == aa) or (g["home"] == aa and g["away"] == ha)
                ):
                    hit = i
                    break
            if hit is None:
                continue
            flipped = df.at[hit, "home"] == aa
            spreads, totals, hprobs = [], [], []
            for bk in og.get("bookmakers", []):
                mkts = {m["key"]: m["outcomes"] for m in bk.get("markets", [])}
                if "spreads" in mkts:
                    for o in mkts["spreads"]:
                        if o["name"] == og["home_team"] and o.get("point") is not None:
                            mgn = -float(o["point"])
                            spreads.append(-mgn if flipped else mgn)
                if "totals" in mkts:
                    for o in mkts["totals"]:
                        if o["name"] == "Over" and o.get("point") is not None:
                            totals.append(float(o["point"]))
                if "h2h" in mkts:
                    hm = next((o["price"] for o in mkts["h2h"] if o["name"] == og["home_team"]), None)
                    am = next((o["price"] for o in mkts["h2h"] if o["name"] == og["away_team"]), None)
                    ph, pa = implied_prob(hm), implied_prob(am)
                    if ph and pa:
                        hp = ph / (ph + pa)
                        hprobs.append(1.0 - hp if flipped else hp)
            if pd.isna(df.at[hit, "hs"]):
                if spreads:
                    df.at[hit, "sl"] = round(float(np.mean(spreads)), 2)
                if totals:
                    df.at[hit, "tl"] = round(float(np.mean(totals)), 2)
                if hprobs:
                    df.at[hit, "live_hwp"] = round(float(np.mean(hprobs)), 4)
                df.at[hit, "odds_source"] = f"The Odds API ({len(og.get('bookmakers', []))} books)"
            matched += 1
        meta["matched"] = matched
        print(f"Matched live consensus odds for {matched} games (credits remaining: {meta['credits_remaining']}).")
    except Exception as exc:
        print(f"Warning: The Odds API pull failed ({exc}); using nflverse lines.")
    return meta


def main() -> None:
    ap = argparse.ArgumentParser(description="Enhanced NFL Prediction Model Python Pipeline")
    ap.add_argument("--fetch-odds", action="store_true", help="Pull live consensus odds from The Odds API")
    ap.add_argument("--backtest", action="store_true", help="Print multi-season backtest summary")
    ap.add_argument("--first-season", type=int, default=2016)
    ap.add_argument("--hfa", type=float, default=1.5)
    ap.add_argument("--k", type=float, default=12.0)
    ap.add_argument("--carry", type=float, default=0.60)
    ap.add_argument("--pull", type=float, default=0.75)
    ap.add_argument("--sd", type=float, default=10.0)
    args = ap.parse_args()

    root = Path(__file__).resolve().parent.parent
    data_dir = root / "data"
    cache_dir = data_dir / "cache"
    snap_dir = data_dir / "snapshots"
    for d in (data_dir, cache_dir, snap_dir):
        d.mkdir(parents=True, exist_ok=True)

    # 1. Fetch games.csv & qb_adjust.csv
    games_path = cache_dir / "games.csv"
    r = requests.get(GAMES_URL, timeout=30)
    r.raise_for_status()
    games_path.write_bytes(r.content)
    local_qb = root / "qb_adjust.csv"
    qb_map = load_qb_adjust(cache_dir, local_qb if local_qb.exists() else None)

    raw = pd.read_csv(games_path)
    season = int(raw.loc[raw["home_score"].notna(), "season"].max())
    if ((raw["season"] == season + 1) & (raw["gameday"] <= dt.date.today().isoformat())).any():
        season += 1

    raw = raw[(raw["season"] >= args.first_season - 1) & (raw["season"] <= season)].copy()
    df = pd.DataFrame({
        "id": raw["game_id"],
        "season": raw["season"].astype(int),
        "week": raw["week"].astype(int),
        "type": raw["game_type"],
        "day": raw["gameday"],
        "time": raw["gametime"].fillna(""),
        "away": raw["away_team"].map(norm_team),
        "home": raw["home_team"].map(norm_team),
        "as": pd.to_numeric(raw["away_score"], errors="coerce"),
        "hs": pd.to_numeric(raw["home_score"], errors="coerce"),
        "loc": raw["location"],
        "sl": pd.to_numeric(raw["spread_line"], errors="coerce"),
        "tl": pd.to_numeric(raw["total_line"], errors="coerce"),
        "aml": pd.to_numeric(raw["away_moneyline"], errors="coerce"),
        "hml": pd.to_numeric(raw["home_moneyline"], errors="coerce"),
        "roof": raw.get("roof", pd.Series("", index=raw.index)).fillna(""),
        "temp": pd.to_numeric(raw.get("temp"), errors="coerce"),
        "wind": pd.to_numeric(raw.get("wind"), errors="coerce"),
    })
    df["live_hwp"] = np.nan
    df["odds_source"] = np.where(df["sl"].notna(), "nflverse", "none")
    df["wx_source"] = np.where(df["wind"].notna(), "nflverse", "")

    # 2. Point-in-time EPA (Pass EPA for spreads; Total EPA disabled per Dec 2026 audit) + Live Stadium Weather
    epa_df = load_team_epa(cache_dir, list(range(args.first_season - 1, season + 1)), season)
    df, latest_team_epa = compute_pit_epa(df, epa_df, args.first_season, season)
    wx_cnt = apply_live_weather(df, season)
    df["wind_t"] = [calc_wind_total_adj(r, w) for r, w in zip(df["roof"], df["wind"])]
    print(f"Loaded {len(df)} games, {len(qb_map)} QB adj, {len(epa_df)} EPA rows, {wx_cnt} live outdoor weather forecasts ({args.first_season}-{season}).")

    # 3. Optional Live Odds
    odds_meta = {"fetched": False, "retrieved_at": None, "credits_remaining": None, "matched": 0}
    if args.fetch_odds:
        api_key = os.environ.get("ODDS_API_KEY", "").strip()
        if not api_key and (root / "pipeline" / "config.local.json").exists():
            try:
                api_key = json.loads((root / "pipeline" / "config.local.json").read_text()).get("odds_api_key", "").strip()
            except Exception:
                pass
        odds_meta = apply_live_odds(df, season, api_key)

    # 4. Current-season ratings & exports
    cur = df[df["season"] == season]
    teams = sorted(set(cur["home"]).union(set(cur["away"])))
    mP, mO, mD, prior_lg = compute_season_priors(df, season, teams, args.hfa, args.k, args.carry, 1, args.pull)
    open_wks = cur.loc[cur["hs"].isna(), "week"]
    next_wk = int(open_wks.min()) if len(open_wks) else int(cur["week"].max())

    next_rtg = rate_teams(cur[cur["week"] < next_wk], teams, mP, mO, mD, prior_lg, args.hfa, args.k, 1)
    latest_rtg = rate_teams(cur, teams, mP, mO, mD, prior_lg, args.hfa, args.k, 1)

    rtg_rows = []
    for i, tm in enumerate(teams):
        te = latest_team_epa.get(tm, {})
        rtg_rows.append({
            "Team": tm, "W": int(latest_rtg["W"][i]), "L": int(latest_rtg["L"][i]), "T": int(latest_rtg["T"][i]),
            "GP": int(latest_rtg["GP"][i]), "Power": round(float(latest_rtg["R"][i]), 2),
            "Off": round(float(latest_rtg["O"][i]), 2), "Def": round(float(latest_rtg["D"][i]), 2),
            "PassEPA": round(float(te.get("o_padj", 0.0)), 3), "NetEPA": round(float(te.get("net", 0.0)), 3),
        })
    rtg_df = pd.DataFrame(rtg_rows).sort_values("Power", ascending=False).reset_index(drop=True)
    rtg_df.insert(0, "Rank", np.arange(1, len(rtg_df) + 1))
    rtg_df.to_csv(data_dir / "power_ratings.csv", index=False)

    pred_rows = []
    for g in cur[cur["week"] == next_wk].to_dict(orient="records"):
        hi, ai = next_rtg["idx"][g["home"]], next_rtg["idx"][g["away"]]
        hf = 1.0 if g["loc"] == "Home" else 0.0
        base_m = float(next_rtg["R"][hi] - next_rtg["R"][ai] + args.hfa * hf)
        base_t = float(2.0 * next_rtg["lg"] + next_rtg["O"][hi] + next_rtg["O"][ai] + next_rtg["D"][hi] + next_rtg["D"][ai])
        qa = qb_map.get(g["id"])
        qb_s, qb_t = (qa["s"], qa["t"]) if qa else (0.0, 0.0)
        mm = base_m + qb_s + float(g["epa_s"])
        mt = base_t + qb_t + float(g["epa_t"]) + float(g["wind_t"])
        sl_v, tl_v = clean_num(g["sl"]), clean_num(g["tl"])
        sg = round(mm - sl_v, 2) if sl_v is not None else None
        tg = round(mt - tl_v, 2) if tl_v is not None else None
        pred_rows.append({
            "GameID": g["id"], "Week": int(g["week"]), "Date": g["day"], "TimeET": g["time"],
            "Away": g["away"], "Home": g["home"], "Location": g["loc"],
            "ModelHomeMgn": round(mm, 2), "MarketHomeMgn": sl_v, "SpreadGap": sg,
            "ModelTotal": round(mt, 2), "MarketTotal": tl_v, "TotalGap": tg,
            "ModelHomeWin": round(norm_cdf(mm / args.sd) * 100.0, 1),
            "EpaAdjSpread": round(float(g["epa_s"]), 2), "WindAdjTotal": round(float(g["wind_t"]), 2),
            "QBAdjSpread": round(qb_s, 2), "QBAdjTotal": round(qb_t, 2),
            "Flag3Pt": "YES" if ((sg is not None and abs(sg) >= 3) or (tg is not None and abs(tg) >= 3)) else "",
            "OddsSource": g["odds_source"],
            "AwayScore": clean_num(g["as"]),
            "HomeScore": clean_num(g["hs"]),
        })
    pd.DataFrame(pred_rows).to_csv(data_dir / "predictions_current_week.csv", index=False)

    # 5. Export dashboard_data.json + dashboard_data.js + snapshot
    games_payload = []
    for rec in df.to_dict(orient="records"):
        games_payload.append({
            "id": rec["id"], "season": int(rec["season"]), "week": int(rec["week"]),
            "type": rec["type"], "day": rec["day"], "time": rec["time"],
            "away": rec["away"], "home": rec["home"],
            "as": clean_num(rec["as"]), "hs": clean_num(rec["hs"]), "loc": rec["loc"],
            "sl": clean_num(rec["sl"]), "tl": clean_num(rec["tl"]),
            "aml": clean_num(rec["aml"]), "hml": clean_num(rec["hml"]),
            "roof": rec["roof"], "temp": clean_num(rec["temp"]), "wind": clean_num(rec["wind"]),
            "wx_source": rec["wx_source"], "wind_t": round(float(rec["wind_t"]), 2),
            "live_hwp": clean_num(rec["live_hwp"]), "odds_source": rec["odds_source"],
            "epa_s": round(float(rec["epa_s"]), 3), "epa_t": round(float(rec["epa_t"]), 3),
        })

    now_utc = dt.datetime.now(dt.timezone.utc)
    payload = {
        "generated_at": now_utc.strftime("%Y-%m-%dT%H:%M:%SZ"),
        "updated": now_utc.strftime("%b %d, %H:%M UTC"),
        "season": season,
        "first_season": args.first_season,
        "next_week": next_wk,
        "defaults": {
            "hfa": args.hfa, "k": args.k, "carry": int(args.carry * 100), "sos": 1,
            "pull": int(args.pull * 100), "epa": 1, "wsp": 10, "wtot": 0, "wwin": 0, "sd": args.sd,
        },
        "odds_meta": odds_meta,
        "qb": qb_map,
        "team_epa": latest_team_epa,
        "games": games_payload,
    }
    json_text = json.dumps(payload, separators=(",", ":"), allow_nan=False)
    (data_dir / "dashboard_data.json").write_text(json_text, encoding="utf-8")
    (data_dir / "dashboard_data.js").write_text("window.__NFL_DATA__ = " + json_text + ";", encoding="utf-8")

    snap_file = snap_dir / f"week_{next_wk}_{now_utc.strftime('%Y%m%d_%H%M')}.json"
    snap_file.write_text(
        json.dumps({"timestamp": payload["generated_at"], "season": season, "week": next_wk, "odds_meta": odds_meta, "predictions": pred_rows}, indent=2),
        encoding="utf-8",
    )
    print(f"Wrote Week {next_wk} predictions ({len(pred_rows)} games), dashboard_data.js, and {snap_file.name}.")

    if args.backtest:
        bt_rows = []
        for yr in range(args.first_season, season + 1):
            c_yr = df[df["season"] == yr]
            t_yr = sorted(set(c_yr["home"]).union(set(c_yr["away"])))
            pP, pO, pD, p_lg = compute_season_priors(df, yr, t_yr, args.hfa, args.k, args.carry, 1, args.pull)
            for wk in sorted(c_yr["week"].unique()):
                rtg = rate_teams(c_yr[c_yr["week"] < wk], t_yr, pP, pO, pD, p_lg, args.hfa, args.k, 1)
                for g in c_yr[c_yr["week"] == wk].to_dict(orient="records"):
                    if pd.isna(g["hs"]) or pd.isna(g["as"]) or pd.isna(g["sl"]) or pd.isna(g["tl"]):
                        continue
                    h, a = rtg["idx"][g["home"]], rtg["idx"][g["away"]]
                    hf = 1.0 if g["loc"] == "Home" else 0.0
                    bm = rtg["R"][h] - rtg["R"][a] + args.hfa * hf
                    bt = 2 * rtg["lg"] + rtg["O"][h] + rtg["O"][a] + rtg["D"][h] + rtg["D"][a]
                    bt_rows.append((g["hs"] - g["as"], g["hs"] + g["as"], g["sl"], g["tl"], bm, bt, bm + g["epa_s"], bt + g["epa_t"]))
        bt_df = pd.DataFrame(bt_rows, columns=["am", "at", "sl", "tl", "bm", "bt", "em", "et"])
        print(f"Backtest ({args.first_season}-{season}, n={len(bt_df)}):")
        print(f"  Spread MAE -> Baseline: {(bt_df.am-bt_df.bm).abs().mean():.3f} | Enhanced (+EPA): {(bt_df.am-bt_df.em).abs().mean():.3f} | Market: {(bt_df.am-bt_df.sl).abs().mean():.3f}")
        print(f"  Total  MAE -> Baseline: {(bt_df.at-bt_df.bt).abs().mean():.3f} | Enhanced (+EPA): {(bt_df.at-bt_df.et).abs().mean():.3f} | Market: {(bt_df.at-bt_df.tl).abs().mean():.3f}")


if __name__ == "__main__":
    main()
