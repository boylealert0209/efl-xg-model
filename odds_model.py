"""
odds_model.py

Purpose
-------
Build OUR OWN odds for every match - 1X2, correct score (Poisson / Dixon-Coles),
Over 0.5 / 1.5 / 2.5 / 3.5, Under, BTTS - and test them honestly with a
chronological walk-forward backtest.

How the odds are built
----------------------
1. MARKET BASE. The consensus view: the AVERAGE of every bookmaker's opening
   1X2 and Over/Under 2.5 odds (football-data.co.uk "Avg" columns), de-vigged and
   turned into home/away expected goals (see derive_prematch_xg.py).

2. TEAM BOOSTS (the part the market under-reacts to, if anything):
     * attack boost  - how far a team's shot-based xG FOR runs above what the
                       market expected, recency-weighted, blended home/away
                       split, shrunk towards the league mean (small samples get
                       pulled in harder).
     * defence boost - the same for xG AGAINST (conceding less than expected).
     * consistency   - how OFTEN (share of games) a team over-performs, not just
                       by how much.
   A team that keeps over-performing gets its expected goals nudged UP and its
   opponent's nudged DOWN (and vice-versa).

3. TIER EFFECT. Teams are ranked on points-per-game using only games played
   before the match (top 6 / middle / bottom 6). For each tier pairing (e.g.
   top-6 at home v bottom-6) we measure how the results actually compare with
   what the market implied, and nudge the match towards that (shrunk heavily
   when the pairing has few games).

4. SCORELINES. The adjusted home/away expected goals go through a
   Dixon-Coles-corrected Poisson grid -> every correct score, Over/Under lines,
   BTTS and 1X2. Fair odds = 1 / probability.

5. BACKTEST. Everything above has a handful of dials (boost strengths, shrinkage
   strength, tier strength). They are NOT guessed: they are chosen by walk-forward
   backtesting - for each 14-day block, dials are fitted using ONLY matches played
   before the block and then used to predict the block. Features themselves only
   ever use matches before each fixture. The reported out-of-sample numbers
   (log loss, Brier, value-bet ROI, closing-line value, drawdown) come from those
   untouched predictions and are compared against the opening and closing market.

Outputs: data/model_<league>.json  (read by build_team_workbook.py)
"""

import argparse
import itertools
import json
import math
from pathlib import Path

import numpy as np
import pandas as pd
from scipy.special import gammaln

from build_deltas import TEAM_NAME_MAP, normalise_name
from leagues import get_league, league_choices

G = 10                      # scoreline grid 0..G
K_GRID = np.arange(G + 1)
I_IDX, J_IDX = np.indices((G + 1, G + 1))
HOME_MASK, DRAW_MASK, AWAY_MASK = I_IDX > J_IDX, I_IDX == J_IDX, I_IDX < J_IDX
TOTAL = I_IDX + J_IDX
BTTS_MASK = (I_IDX > 0) & (J_IDX > 0)

FORM_WINDOW_ALL, FORM_WINDOW_VENUE, DECAY = 10, 6, 0.85
VENUE_BLEND = 0.4           # weight on the home-only / away-only record
TIER_K = 15.0               # shrinkage strength for the tier-pairing effect
MIN_GAMES = 3               # both teams need this many prior xG games to be "eligible"
BLOCK_DAYS = 14
MIN_TRAIN = 150
ALL_LEAGUES = ["championship", "league-one", "league-two", "premier-league", "spl"]

GRID = {
    "ga": [0.0, 0.2, 0.4, 0.6],        # attack-boost strength
    "gd": [0.0, 0.2, 0.4, 0.6],        # defence-boost strength
    "gh": [0.0, 0.3],                   # consistency (hit-rate) strength
    "st": [0.0, 0.5, 1.0],             # tier-effect strength
    "K": [4.0, 8.0],                    # shrinkage (pseudo-matches)
}
REG = 0.004                              # tiny penalty so ties go to the simpler model


# --------------------------------------------------------------------------- scorelines
def _pmf(lam):
    lam = np.clip(np.asarray(lam, dtype=float), 1e-6, None)[:, None]
    return np.exp(-lam + K_GRID[None, :] * np.log(lam) - gammaln(K_GRID + 1)[None, :])


def dc_tau(lh, la, rho):
    """Dixon-Coles factors for the 0-0, 0-1, 1-0, 1-1 cells."""
    return (np.clip(1 - lh * la * rho, 0.01, None), np.clip(1 + lh * rho, 0.01, None),
            np.clip(1 + la * rho, 0.01, None), np.clip(1 - rho, 0.01, None))


def score_matrices(lh, la, rho):
    """(N, G+1, G+1) Dixon-Coles adjusted scoreline probabilities."""
    lh, la = np.asarray(lh, float), np.asarray(la, float)
    rho = np.broadcast_to(np.asarray(rho, float), lh.shape)
    m = _pmf(lh)[:, :, None] * _pmf(la)[:, None, :]
    t00, t01, t10, t11 = dc_tau(lh, la, rho)
    m[:, 0, 0] *= t00
    m[:, 0, 1] *= t01
    m[:, 1, 0] *= t10
    m[:, 1, 1] *= t11
    return m / m.sum(axis=(1, 2))[:, None, None]


def markets_from_matrices(m):
    return {
        "pH": m[:, HOME_MASK].sum(1), "pD": m[:, DRAW_MASK].sum(1), "pA": m[:, AWAY_MASK].sum(1),
        "o05": m[:, TOTAL > 0.5].sum(1), "o15": m[:, TOTAL > 1.5].sum(1),
        "o25": m[:, TOTAL > 2.5].sum(1), "o35": m[:, TOTAL > 3.5].sum(1),
        "btts": m[:, BTTS_MASK].sum(1),
    }


def devig(odds):
    """Proportional de-vig of an (N, k) odds array."""
    inv = 1.0 / np.asarray(odds, float)
    return inv / inv.sum(axis=1, keepdims=True)


def fair(p):
    p = np.asarray(p, float)
    return np.where(p > 0, 1.0 / np.clip(p, 1e-9, None), np.nan)


# --------------------------------------------------------------------------- loading
def _col(df, names):
    """First column from `names` that exists, filled from later ones where NaN."""
    out = pd.Series(np.nan, index=df.index, dtype=float)
    for n in names:
        if n in df.columns:
            out = out.fillna(pd.to_numeric(df[n], errors="coerce"))
    return out


def _odds_block(df):
    d = pd.DataFrame(index=df.index)
    for tag, cols in {
        "oH": ["AvgH", "B365H"], "oD": ["AvgD", "B365D"], "oA": ["AvgA", "B365A"],
        "oOver": ["Avg>2.5", "B365>2.5"], "oUnder": ["Avg<2.5", "B365<2.5"],
        "cH": ["AvgCH", "AvgH", "B365H"], "cD": ["AvgCD", "AvgD", "B365D"], "cA": ["AvgCA", "AvgA", "B365A"],
        "cOver": ["AvgC>2.5", "Avg>2.5", "B365>2.5"], "cUnder": ["AvgC<2.5", "Avg<2.5", "B365<2.5"],
        "mH": ["MaxH", "AvgH"], "mD": ["MaxD", "AvgD"], "mA": ["MaxA", "AvgA"],
        "mOver": ["Max>2.5", "Avg>2.5"], "mUnder": ["Max<2.5", "Avg<2.5"],
    }.items():
        d[tag] = _col(df, cols)
    return d


def load_league(league_key, data_dir="data"):
    lg = get_league(league_key)
    dd = Path(data_dir)
    res_path = dd / f"{lg['fd_code']}.csv"
    pre_path = dd / f"prematch_xg_{league_key}.csv"
    delta_path = dd / f"team_match_deltas_{league_key}.csv"
    if not (res_path.exists() and pre_path.exists() and delta_path.exists()):
        return None
    res = pd.read_csv(res_path, encoding="utf-8-sig").dropna(subset=["FTHG", "FTAG"])
    res["date"] = pd.to_datetime(res["Date"], dayfirst=True).dt.strftime("%Y-%m-%d")
    pre = pd.read_csv(pre_path)
    base = res.merge(pre[["date", "home_team", "away_team", "xg_pre_market_home", "xg_pre_market_away"]],
                     left_on=["date", "HomeTeam", "AwayTeam"], right_on=["date", "home_team", "away_team"], how="inner")
    out = pd.concat([pd.DataFrame({
        "league": league_key,
        "date": pd.to_datetime(base["date"]),
        "home": base["HomeTeam"].map(lambda n: normalise_name(n, TEAM_NAME_MAP)),
        "away": base["AwayTeam"].map(lambda n: normalise_name(n, TEAM_NAME_MAP)),
        "hg": base["FTHG"].astype(int), "ag": base["FTAG"].astype(int),
        "lh_m": base["xg_pre_market_home"], "la_m": base["xg_pre_market_away"]}), _odds_block(base)], axis=1)
    deltas = pd.read_csv(delta_path)
    deltas["date"] = pd.to_datetime(deltas["date"], format="mixed", utc=True).dt.tz_localize(None).dt.normalize()
    return {"key": league_key, "matches": out.sort_values("date").reset_index(drop=True), "deltas": deltas}


def load_fixtures(league_key, data_dir="data"):
    dd = Path(data_dir)
    raw_p, pre_p = dd / f"fixtures_{league_key}.csv", dd / f"prematch_xg_fixtures_{league_key}.csv"
    if not (raw_p.exists() and pre_p.exists()):
        return pd.DataFrame()
    raw = pd.read_csv(raw_p, encoding="utf-8-sig")
    pre = pd.read_csv(pre_p)
    if raw.empty or pre.empty:
        return pd.DataFrame()
    raw["date"] = pd.to_datetime(raw["Date"], dayfirst=True).dt.strftime("%Y-%m-%d")
    base = raw.merge(pre[["date", "home_team", "away_team", "xg_pre_market_home", "xg_pre_market_away"]],
                     left_on=["date", "HomeTeam", "AwayTeam"], right_on=["date", "home_team", "away_team"], how="inner")
    out = pd.concat([pd.DataFrame({
        "league": league_key, "date": pd.to_datetime(base["date"]),
        "time": base["Time"] if "Time" in base.columns else "",
        "home": base["HomeTeam"].map(lambda n: normalise_name(n, TEAM_NAME_MAP)),
        "away": base["AwayTeam"].map(lambda n: normalise_name(n, TEAM_NAME_MAP)),
        "lh_m": base["xg_pre_market_home"], "la_m": base["xg_pre_market_away"]}), _odds_block(base)], axis=1)
    # Defensive second filter: stale fixture feeds must not leak completed
    # dates into live predictions, even if download_fixtures was not rerun.
    now = pd.Timestamp.now()
    if "time" in out.columns:
        kickoff = pd.to_datetime(out["date"].dt.strftime("%Y-%m-%d") + " " + out["time"].fillna("00:00").astype(str), errors="coerce")
        keep = kickoff > now
        keep = keep | (kickoff.isna() & (out["date"].dt.normalize() > now.normalize()))
    else:
        keep = out["date"].dt.normalize() >= now.normalize()
    out = out.loc[keep]
    return out.sort_values("date").reset_index(drop=True)


# --------------------------------------------------------------------------- features
class TeamHistory:
    """Per-team chronological xG-vs-market deltas, so features for a match on
    date D can be built from matches strictly before D."""

    def __init__(self, deltas):
        self.t = {}
        for team, g in deltas.sort_values("date").groupby("team"):
            self.t[team] = (g["date"].to_numpy(), (g["venue"].str.lower() == "home").to_numpy(),
                            g["xg_delta_for"].to_numpy(float), g["xg_delta_against"].to_numpy(float))
        d = deltas.sort_values("date")
        self.l_dates = d["date"].to_numpy()
        self.l_cum_f = np.concatenate([[0.0], d["xg_delta_for"].cumsum().to_numpy()])
        self.l_cum_a = np.concatenate([[0.0], d["xg_delta_against"].cumsum().to_numpy()])

    def league_mean(self, date):
        n = int(np.searchsorted(self.l_dates, np.datetime64(date), side="left"))
        return (self.l_cum_f[n] / n, self.l_cum_a[n] / n) if n else (0.0, 0.0)

    def feats(self, team, date, venue, mu_f, mu_a):
        """Recency-weighted sums for one team, all games and this-venue games."""
        out = {"n": 0}
        for tag in ("all", "ven"):
            out.update({f"{k}_{tag}": 0.0 for k in ("Sf", "Sa", "W", "Hf", "Ha")})
        if team not in self.t:
            return out
        dates, is_home, df_, da_ = self.t[team]
        n = int(np.searchsorted(dates, np.datetime64(date), side="left"))
        out["n"] = n
        if n == 0:
            return out
        sel = {"all": np.arange(n)[-FORM_WINDOW_ALL:][::-1]}
        vi = np.where(is_home[:n] == (venue == "home"))[0]
        sel["ven"] = vi[-FORM_WINDOW_VENUE:][::-1]
        for tag, idx in sel.items():
            if len(idx) == 0:
                continue
            w = DECAY ** np.arange(len(idx))
            out[f"Sf_{tag}"] = float((w * df_[idx]).sum())
            out[f"Sa_{tag}"] = float((w * da_[idx]).sum())
            out[f"W_{tag}"] = float(w.sum())
            out[f"Hf_{tag}"] = float((w * (df_[idx] > mu_f)).sum())
            out[f"Ha_{tag}"] = float((w * (da_[idx] > mu_a)).sum())
        return out


def build_tiers(all_matches):
    """Prior-only tier (T=top 6, M=middle, B=bottom 6) of each side for every match,
    by points-per-game from earlier dates. Returns two lists aligned with the rows
    plus the final table state per league."""
    tier_h = np.array(["M"] * len(all_matches), dtype=object)
    tier_a = tier_h.copy()
    state = {}
    for lg, grp in all_matches.groupby("league"):
        teams = sorted(set(grp["home"]) | set(grp["away"]))
        state[lg] = {"teams": teams, "pts": dict.fromkeys(teams, 0), "gp": dict.fromkeys(teams, 0),
                     "gd": dict.fromkeys(teams, 0)}
    for date, day in all_matches.groupby("date", sort=True):
        for pos, row in day.iterrows():
            st = state[row["league"]]
            tier_h[pos], tier_a[pos] = tier_lookup(st, row["home"]), tier_lookup(st, row["away"])
        for _, row in day.iterrows():
            st = state[row["league"]]
            h, a = row["home"], row["away"]
            ph, pa = (3, 0) if row["hg"] > row["ag"] else ((1, 1) if row["hg"] == row["ag"] else (0, 3))
            st["pts"][h] += ph; st["pts"][a] += pa
            st["gp"][h] += 1; st["gp"][a] += 1
            st["gd"][h] += row["hg"] - row["ag"]; st["gd"][a] += row["ag"] - row["hg"]
    return tier_h, tier_a, state


def tier_lookup(st, team):
    if st["gp"].get(team, 0) < 4:
        return "M"
    rated = [t for t in st["teams"] if st["gp"][t] >= 4]
    rated.sort(key=lambda t: (-st["pts"][t] / st["gp"][t], -st["gd"][t] / st["gp"][t]))
    k = min(6, len(rated) // 2)
    pos = rated.index(team)
    return "T" if pos < k else ("B" if pos >= len(rated) - k else "M")


def tier_adjustments(all_matches, tier_h, tier_a):
    """Prior-only, shrunk average (actual - market) goal-difference and total-goals
    residual for the match's tier pairing."""
    gd_res = (all_matches["hg"] - all_matches["ag"] - (all_matches["lh_m"] - all_matches["la_m"])).to_numpy()
    tot_res = (all_matches["hg"] + all_matches["ag"] - (all_matches["lh_m"] + all_matches["la_m"])).to_numpy()
    adj_gd, adj_tot = np.zeros(len(all_matches)), np.zeros(len(all_matches))
    cells = {}
    for date in sorted(all_matches["date"].unique()):
        pos = np.where(all_matches["date"].to_numpy() == date)[0]
        for p in pos:
            n, sg, st_ = cells.get((tier_h[p], tier_a[p]), (0, 0.0, 0.0))
            adj_gd[p], adj_tot[p] = sg / (n + TIER_K), st_ / (n + TIER_K)
        for p in pos:
            n, sg, st_ = cells.get((tier_h[p], tier_a[p]), (0, 0.0, 0.0))
            cells[(tier_h[p], tier_a[p])] = (n + 1, sg + gd_res[p], st_ + tot_res[p])
    return adj_gd, adj_tot, cells


def cell_adj(cells, th, ta):
    n, sg, st_ = cells.get((th, ta), (0, 0.0, 0.0))
    return sg / (n + TIER_K), st_ / (n + TIER_K)


FEATURE_KEYS = ["n", "Sf_all", "Sa_all", "W_all", "Hf_all", "Ha_all", "Sf_ven", "Sa_ven", "W_ven", "Hf_ven", "Ha_ven"]


def attach_features(matches, hists, tier_h, tier_a, adj_gd, adj_tot):
    """Add prior-only feature columns for the home ('h_') and away ('a_') side."""
    rows = []
    for i, r in matches.iterrows():
        h = hists[r["league"]]
        mu_f, mu_a = h.league_mean(r["date"])
        fh = h.feats(r["home"], r["date"], "home", mu_f, mu_a)
        fa = h.feats(r["away"], r["date"], "away", mu_f, mu_a)
        row = {"mu_f": mu_f, "mu_a": mu_a, "tier_h": tier_h[i], "tier_a": tier_a[i],
               "t_gd": adj_gd[i], "t_tot": adj_tot[i]}
        row.update({f"h_{k}": fh[k] for k in FEATURE_KEYS})
        row.update({f"a_{k}": fa[k] for k in FEATURE_KEYS})
        rows.append(row)
    return pd.concat([matches.reset_index(drop=True), pd.DataFrame(rows)], axis=1)


# --------------------------------------------------------------------------- the model
def _sig(S, W, mu, K):
    return (S - mu * W) / (W + K)


def _hit(H, W, K):
    return (H + 0.5 * K) / (W + K)


def side_signals(df, p, side):
    """Shrunk attack / conceding signals and hit-rates for the home ('h') or away ('a') team."""
    K, vb = p["K"], VENUE_BLEND
    g = lambda k: df[f"{side}_{k}"].to_numpy(float)
    mu_f, mu_a = df["mu_f"].to_numpy(float), df["mu_a"].to_numpy(float)
    att = (1 - vb) * _sig(g("Sf_all"), g("W_all"), mu_f, K) + vb * _sig(g("Sf_ven"), g("W_ven"), mu_f, K)
    conc = (1 - vb) * _sig(g("Sa_all"), g("W_all"), mu_a, K) + vb * _sig(g("Sa_ven"), g("W_ven"), mu_a, K)
    hit_att = (1 - vb) * _hit(g("Hf_all"), g("W_all"), K) + vb * _hit(g("Hf_ven"), g("W_ven"), K)
    hit_conc = (1 - vb) * _hit(g("Ha_all"), g("W_all"), K) + vb * _hit(g("Ha_ven"), g("W_ven"), K)
    return att, conc, hit_att, hit_conc


def model_lambdas(df, p):
    ah, ch, hah, hch = side_signals(df, p, "h")
    aa, ca, haa, hca = side_signals(df, p, "a")
    t_gd, t_tot = df["t_gd"].to_numpy(float), df["t_tot"].to_numpy(float)
    lh = (df["lh_m"].to_numpy(float) + p["ga"] * ah + p["gd"] * ca
          + p["gh"] * ((hah - 0.5) + (hca - 0.5)) + p["st"] * 0.5 * (t_gd + t_tot))
    la = (df["la_m"].to_numpy(float) + p["ga"] * aa + p["gd"] * ch
          + p["gh"] * ((haa - 0.5) + (hch - 0.5)) + p["st"] * 0.5 * (-t_gd + t_tot))
    return np.clip(lh, 0.05, None), np.clip(la, 0.05, None)


def outcome_arrays(df):
    hg, ag = df["hg"].to_numpy(), df["ag"].to_numpy()
    res = np.where(hg > ag, 0, np.where(hg == ag, 1, 2))
    return res, ((hg + ag) > 2.5).astype(float)


def losses(P, p_over, res, over):
    eps = 1e-9
    ll = -np.mean(np.log(np.clip(P[np.arange(len(res)), res], eps, 1)))
    llo = -np.mean(over * np.log(np.clip(p_over, eps, 1)) + (1 - over) * np.log(np.clip(1 - p_over, eps, 1)))
    onehot = np.eye(3)[res]
    return ll, llo, float(np.mean(((P - onehot) ** 2).sum(1)))


def fit_rho(df, shrink_n=150.0):
    """Dixon-Coles rho: pooled MLE on the market expectations, then per-league
    estimates shrunk towards the pooled value. Returns {league: rho, '_pooled': rho}."""
    grid = np.linspace(-0.30, 0.10, 17)

    def best(sub):
        if len(sub) < 30:
            return None, 0
        ll = []
        for rho in grid:
            m = score_matrices(sub["lh_m"].to_numpy(), sub["la_m"].to_numpy(), rho)
            ll.append(np.log(np.clip(m[np.arange(len(sub)), sub["hg"].clip(upper=G), sub["ag"].clip(upper=G)], 1e-12, 1)).sum())
        return float(grid[int(np.argmax(ll))]), len(sub)

    pooled, _ = best(df)
    pooled = -0.1 if pooled is None else pooled
    out = {"_pooled": pooled}
    for lg, sub in df.groupby("league"):
        r, n = best(sub)
        out[lg] = pooled if r is None else (n * r + shrink_n * pooled) / (n + shrink_n)
    return out


def probs_for(df, p, rho_map):
    lh, la = model_lambdas(df, p)
    rho = df["league"].map(rho_map).fillna(rho_map["_pooled"]).to_numpy(float)
    m = score_matrices(lh, la, rho)
    return lh, la, rho, m, markets_from_matrices(m)


def fit_params(train):
    """Grid-search the dials on a training set (chronologically earlier matches only)."""
    res, over = outcome_arrays(train)
    rho_map = fit_rho(train)
    best, best_loss = None, np.inf
    for ga, gd, gh, st, K in itertools.product(GRID["ga"], GRID["gd"], GRID["gh"], GRID["st"], GRID["K"]):
        if ga == 0 and gd == 0 and gh == 0 and K != GRID["K"][0]:
            continue
        p = {"ga": ga, "gd": gd, "gh": gh, "st": st, "K": K}
        _, _, _, _, mk = probs_for(train, p, rho_map)
        P = np.column_stack([mk["pH"], mk["pD"], mk["pA"]])
        ll, llo, _ = losses(P, mk["o25"], res, over)
        obj = ll + llo + REG * (ga ** 2 + gd ** 2 + gh ** 2 + st ** 2) * 10
        if obj < best_loss:
            best, best_loss = p, obj
    return best, rho_map


# --------------------------------------------------------------------------- backtest
def market_probs(df, prefix):
    P = devig(df[[f"{prefix}H", f"{prefix}D", f"{prefix}A"]].to_numpy(float))
    ou = devig(df[[f"{prefix}Over", f"{prefix}Under"]].to_numpy(float))[:, 0]
    return P, ou


def walk_forward(feat):
    """Out-of-sample model predictions for every eligible match after the burn-in."""
    elig = feat[(feat["h_n"] >= MIN_GAMES) & (feat["a_n"] >= MIN_GAMES)].dropna(subset=["lh_m", "la_m", "oH", "oOver"]).copy()
    elig = elig.sort_values("date").reset_index(drop=True)
    start = elig["date"].min()
    elig["block"] = ((elig["date"] - start).dt.days // BLOCK_DAYS).astype(int)
    parts, history = [], []
    for b in sorted(elig["block"].unique()):
        blk = elig[elig["block"] == b]
        train = elig[elig["date"] < blk["date"].min()]
        if len(train) < MIN_TRAIN:
            continue
        p, rho_map = fit_params(train)
        lh, la, rho, m, mk = probs_for(blk, p, rho_map)
        out = blk.copy()
        out["lh"], out["la"] = lh, la
        for k, v in mk.items():
            out[f"m_{k}"] = v
        parts.append(out)
        history.append({"block_start": str(blk["date"].min().date()), "train_matches": len(train), **p})
    return (pd.concat(parts, ignore_index=True) if parts else pd.DataFrame()), history


def summarise_backtest(oos):
    if oos.empty:
        return {}
    res, over = outcome_arrays(oos)
    Pm = np.column_stack([oos["m_pH"], oos["m_pD"], oos["m_pA"]])
    Po, oo = market_probs(oos, "o")
    Pc, oc = market_probs(oos, "c")
    metrics = []
    for name, P, ov in (("Our model", Pm, oos["m_o25"].to_numpy()), ("Market - opening average", Po, oo),
                        ("Market - closing average", Pc, oc)):
        ll, llo, br = losses(P, ov, res, over)
        metrics.append({"name": name, "log_loss_1x2": ll, "brier_1x2": br, "log_loss_over25": llo})
    league_rows = []
    for lg, idx in oos.groupby("league").groups.items():
        ix = oos.index.get_indexer(idx)
        l1 = losses(Pm[ix], oos["m_o25"].to_numpy()[ix], res[ix], over[ix])
        l2 = losses(Po[ix], oo[ix], res[ix], over[ix])
        league_rows.append({"league": lg, "matches": len(ix), "model_ll": l1[0], "market_ll": l2[0],
                            "edge": l2[0] - l1[0]})
    # calibration: all three 1X2 outcomes pooled, 10 bins
    pool_p = np.concatenate([Pm[:, i] for i in range(3)])
    pool_y = np.concatenate([(res == i).astype(float) for i in range(3)])
    pool_mp = np.concatenate([Po[:, i] for i in range(3)])
    bins = np.linspace(0, 1, 11)
    cal = []
    for lo, hi in zip(bins[:-1], bins[1:]):
        sel = (pool_p >= lo) & (pool_p < hi + (1e-9 if hi == 1 else 0))
        if sel.sum():
            cal.append({"bin": f"{lo:.0%}-{hi:.0%}", "n": int(sel.sum()), "model_avg": float(pool_p[sel].mean()),
                        "market_avg": float(pool_mp[sel].mean()), "actual": float(pool_y[sel].mean())})
    totals = []
    tot = (oos["hg"] + oos["ag"]).to_numpy()
    for label, line, key in (("Over 0.5", 0.5, "m_o05"), ("Over 1.5", 1.5, "m_o15"), ("Over 2.5", 2.5, "m_o25"),
                             ("Over 3.5", 3.5, "m_o35")):
        y = (tot > line).astype(float)
        p = oos[key].to_numpy()
        totals.append({"line": label, "predicted": float(p.mean()), "actual": float(y.mean()),
                       "log_loss": float(-np.mean(y * np.log(np.clip(p, 1e-9, 1)) + (1 - y) * np.log(np.clip(1 - p, 1e-9, 1))))})
    btts_y = ((oos["hg"] > 0) & (oos["ag"] > 0)).astype(float).to_numpy()
    totals.append({"line": "BTTS", "predicted": float(oos["m_btts"].mean()), "actual": float(btts_y.mean()),
                   "log_loss": float(-np.mean(btts_y * np.log(np.clip(oos["m_btts"], 1e-9, 1)) + (1 - btts_y) * np.log(np.clip(1 - oos["m_btts"], 1e-9, 1))))})
    return {"matches": len(oos), "first_date": str(oos["date"].min().date()), "last_date": str(oos["date"].max().date()),
            "metrics": metrics, "by_league": league_rows, "calibration": cal, "totals": totals,
            "beats_market": bool(metrics[0]["log_loss_1x2"] < metrics[1]["log_loss_1x2"])}


def value_bets(oos, thresholds=(0.0, 0.03, 0.05, 0.10)):
    """Flat 1-unit bets on every selection whose model EV beats the threshold, priced at
    the opening AVERAGE odds (and at the best available odds as a sensitivity), with
    closing-line value measured against the de-vigged closing average."""
    if oos.empty:
        return []
    res, over = outcome_arrays(oos)
    Pc, oc = market_probs(oos, "c")
    sels = [  # name, model p, open avg odds, best odds, closing fair p, outcome
        ("Home", oos["m_pH"], oos["oH"], oos["mH"], Pc[:, 0], (res == 0)),
        ("Draw", oos["m_pD"], oos["oD"], oos["mD"], Pc[:, 1], (res == 1)),
        ("Away", oos["m_pA"], oos["oA"], oos["mA"], Pc[:, 2], (res == 2)),
        ("Over 2.5", oos["m_o25"], oos["oOver"], oos["mOver"], oc, (over == 1)),
        ("Under 2.5", 1 - oos["m_o25"], oos["oUnder"], oos["mUnder"], 1 - oc, (over == 0)),
    ]
    rows = []
    for name, p, odds, best, pc, won in sels:
        rows.append(pd.DataFrame({"date": oos["date"], "sel": name, "p": np.asarray(p, float),
                                  "odds": np.asarray(odds, float), "best": np.asarray(best, float),
                                  "pc": np.asarray(pc, float), "won": np.asarray(won, bool)}))
    allb = pd.concat(rows, ignore_index=True).dropna(subset=["odds", "p"]).sort_values("date")
    out = []
    for basis, ocol in (("Opening average odds", "odds"), ("Best available odds", "best")):
        for thr in (None,) + tuple(thresholds):
            sub = allb if thr is None else allb[allb["p"] * allb[ocol] - 1 > thr]
            if sub.empty:
                continue
            pnl = np.where(sub["won"], sub[ocol] - 1, -1.0)
            cum = np.cumsum(pnl)
            dd = float((np.maximum.accumulate(np.concatenate([[0], cum])) - np.concatenate([[0], cum])).max())
            out.append({"basis": basis, "rule": "Every selection (no model)" if thr is None else f"EV > {thr:.0%}",
                        "bets": int(len(sub)), "win_pct": float(sub["won"].mean()), "profit": float(pnl.sum()),
                        "roi": float(pnl.mean()), "clv": float((sub[ocol] * sub["pc"] - 1).mean()),
                        "max_drawdown": dd})
    return out


def tier_table(feat):
    """How often each tier pairing actually produced a home win / draw / away win versus
    what the (opening average) market implied. Uses ALL played matches in the data."""
    d = feat.dropna(subset=["oH"]).copy()
    P, _ = market_probs(d, "o")
    res, _ = outcome_arrays(d)
    names = {"T": "Top 6", "M": "Middle", "B": "Bottom 6"}
    rows = []
    for th, ta in itertools.product("TMB", "TMB"):
        sel = ((d["tier_h"] == th) & (d["tier_a"] == ta)).to_numpy()
        n = int(sel.sum())
        if not n:
            continue
        rows.append({"home": names[th], "away": names[ta], "n": n,
                     "home_win": float((res[sel] == 0).mean()), "draw": float((res[sel] == 1).mean()),
                     "away_win": float((res[sel] == 2).mean()), "mkt_home": float(P[sel, 0].mean()),
                     "mkt_draw": float(P[sel, 1].mean()), "mkt_away": float(P[sel, 2].mean()),
                     "avg_goals": float((d["hg"] + d["ag"]).to_numpy()[sel].mean())})
    return rows


# --------------------------------------------------------------------------- live predictions
def market_ratings(matches, ridge=2.0):
    """Market-consensus attack/defence ratings from the market's own expected goals, so
    ANY pairing (not just scheduled fixtures) gets a base expectation."""
    teams = sorted(set(matches["home"]) | set(matches["away"]))
    ix = {t: i for i, t in enumerate(teams)}
    n = len(teams)
    X, y = [], []
    for _, r in matches.iterrows():
        a = np.zeros(1 + 2 * n)
        a[0] = 1; a[1 + ix[r["home"]]] = 1; a[1 + n + ix[r["away"]]] = 1
        X.append(a); y.append(math.log(max(r["lh_m"], 0.05)))
        b = np.zeros(1 + 2 * n)
        b[1 + ix[r["away"]]] = 1; b[1 + n + ix[r["home"]]] = 1
        X.append(b); y.append(math.log(max(r["la_m"], 0.05)))
    X, y = np.array(X), np.array(y)
    reg = np.sqrt(ridge) * np.eye(1 + 2 * n)[1:]
    coef, *_ = np.linalg.lstsq(np.vstack([X, reg]), np.concatenate([y, np.zeros(2 * n)]), rcond=None)
    # intercept column is unpenalised only via the first row of identity removed
    intercept, att, dfn = coef[0], coef[1:1 + n], coef[1 + n:]
    return teams, intercept, att, dfn


def predict_frame(frame, hist, tier_state, cells, params, rho_map, league_key):
    """Model outputs for a frame of (home, away, date, lh_m, la_m) using all data to date."""
    h = hist
    tiers_h = [tier_lookup(tier_state, t) for t in frame["home"]]
    tiers_a = [tier_lookup(tier_state, t) for t in frame["away"]]
    rows = []
    for i, r in frame.reset_index(drop=True).iterrows():
        mu_f, mu_a = h.league_mean(r["date"])
        fh, fa = h.feats(r["home"], r["date"], "home", mu_f, mu_a), h.feats(r["away"], r["date"], "away", mu_f, mu_a)
        tg, tt = cell_adj(cells, tiers_h[i], tiers_a[i])
        row = {"mu_f": mu_f, "mu_a": mu_a, "tier_h": tiers_h[i], "tier_a": tiers_a[i], "t_gd": tg, "t_tot": tt}
        row.update({f"h_{k}": fh[k] for k in FEATURE_KEYS})
        row.update({f"a_{k}": fa[k] for k in FEATURE_KEYS})
        rows.append(row)
    feat = pd.concat([frame.reset_index(drop=True), pd.DataFrame(rows)], axis=1)
    feat["league"] = league_key
    lh, la, rho, m, mk = probs_for(feat, params, rho_map)
    return feat, lh, la, rho, m, mk


def _round(v, n=4):
    return None if v is None or (isinstance(v, float) and (math.isnan(v) or math.isinf(v))) else round(float(v), n)


def run(league_key, data_dir="data", output=None):
    # ---- pool every league available in data/ for a bigger backtest sample
    loaded = {}
    for lk in ALL_LEAGUES:
        ld = load_league(lk, data_dir)
        if ld is not None and len(ld["matches"]):
            loaded[lk] = ld
    if league_key not in loaded:
        raise SystemExit(f"No usable data for {league_key} in {data_dir}/ - run the pipeline first.")
    all_m = pd.concat([ld["matches"] for ld in loaded.values()], ignore_index=True).sort_values("date").reset_index(drop=True)
    hists = {lk: TeamHistory(ld["deltas"]) for lk, ld in loaded.items()}
    tier_h, tier_a, tier_state = build_tiers(all_m)
    adj_gd, adj_tot, cells = tier_adjustments(all_m, tier_h, tier_a)
    feat = attach_features(all_m, hists, tier_h, tier_a, adj_gd, adj_tot)

    print(f"Backtest pool: {len(feat)} matches across {len(loaded)} leagues")
    oos, history = walk_forward(feat)
    summary = summarise_backtest(oos)
    bets = value_bets(oos)
    tiers = tier_table(feat)
    if summary:
        mm = summary["metrics"]
        print(f"Out-of-sample matches: {summary['matches']}  "
              f"log-loss model {mm[0]['log_loss_1x2']:.4f} | open mkt {mm[1]['log_loss_1x2']:.4f} | "
              f"close mkt {mm[2]['log_loss_1x2']:.4f}")

    # ---- final dials: fit on every eligible match, used for live predictions
    elig = feat[(feat["h_n"] >= MIN_GAMES) & (feat["a_n"] >= MIN_GAMES)].dropna(subset=["lh_m", "la_m", "oH", "oOver"])
    params, rho_map = fit_params(elig)
    print(f"Live dials: {params}  rho(pooled)={rho_map['_pooled']:.3f}")

    ld = loaded[league_key]
    matches = ld["matches"]
    hist = hists[league_key]
    # tier state "now" for this league uses all played games (already in tier_state after build)
    st_now = tier_state[league_key]
    last_date = matches["date"].max()
    today = last_date + pd.Timedelta(days=1)

    # ---- upcoming fixtures
    fx = load_fixtures(league_key, data_dir)
    fixtures_out = []
    if len(fx):
        feat_f, lh, la, rho, m, mk = predict_frame(fx, hist, st_now, cells, params, rho_map, league_key)
        mkt_open, mkt_ou = market_probs(fx, "o")
        top_idx = np.argsort(-m.reshape(len(fx), -1), axis=1)[:, :3]
        for i, r in fx.reset_index(drop=True).iterrows():
            gmin = int(min(feat_f.loc[i, "h_n"], feat_f.loc[i, "a_n"]))
            sels = {"Home": (mk["pH"][i], r["oH"], mkt_open[i, 0]), "Draw": (mk["pD"][i], r["oD"], mkt_open[i, 1]),
                    "Away": (mk["pA"][i], r["oA"], mkt_open[i, 2]),
                    "Over 2.5": (mk["o25"][i], r["oOver"], mkt_ou[i]),
                    "Under 2.5": (1 - mk["o25"][i], r["oUnder"], 1 - mkt_ou[i])}
            grid_fair = [[_round(float(fair(m[i, a, b])), 2) for b in range(6)] for a in range(6)]
            other = 1 - float(m[i, :6, :6].sum())
            fixtures_out.append({
                "date": str(r["date"].date()), "time": str(r.get("time", "") or ""), "home": r["home"], "away": r["away"],
                "lh_m": _round(r["lh_m"], 3), "la_m": _round(r["la_m"], 3), "lh": _round(lh[i], 3), "la": _round(la[i], 3),
                "rho": _round(rho[i], 3), "tier_h": feat_f.loc[i, "tier_h"], "tier_a": feat_f.loc[i, "tier_a"],
                "games_min": gmin, "probs": {k: _round(v[i], 4) for k, v in mk.items()},
                "selections": {k: {"p": _round(p, 4), "odds": _round(o, 3), "mkt_p": _round(mp, 4),
                                   "fair": _round(float(fair(p)), 3),
                                   "ev": _round(p * o - 1, 4) if o and not math.isnan(o) else None}
                               for k, (p, o, mp) in sels.items()},
                "top_scores": [{"score": f"{int(t // (G + 1))}-{int(t % (G + 1))}", "p": _round(m[i].reshape(-1)[t], 4),
                                "fair": _round(float(fair(m[i].reshape(-1)[t])), 2)} for t in top_idx[i]],
                "score_fair": grid_fair, "other_fair": _round(float(fair(other)), 2) if other > 0 else None,
            })

    # ---- every possible pairing (for the Match Predictor drop-downs)
    teams = sorted(set(matches["home"]) | set(matches["away"]) | ({*fx["home"], *fx["away"]} if len(fx) else set()))
    r_teams, icpt, att, dfn = market_ratings(matches)
    ri = {t: i for i, t in enumerate(r_teams)}
    avg_lh = float(matches["lh_m"].mean()); avg_la = float(matches["la_m"].mean())
    fx_lookup = {(r["home"], r["away"]): r for _, r in fx.iterrows()} if len(fx) else {}
    pairs = []
    for h_, a_ in itertools.permutations(teams, 2):
        if (h_, a_) in fx_lookup:
            lm, am, src = fx_lookup[(h_, a_)]["lh_m"], fx_lookup[(h_, a_)]["la_m"], "market odds"
        elif h_ in ri and a_ in ri:
            lm = math.exp(icpt + att[ri[h_]] + dfn[ri[a_]])
            am = math.exp(att[ri[a_]] + dfn[ri[h_]])
            src = "ratings"
        else:
            lm, am, src = avg_lh, avg_la, "league average"
        pairs.append({"home": h_, "away": a_, "date": today, "lh_m": lm, "la_m": am, "src": src})
    pf = pd.DataFrame(pairs)
    pfeat, plh, pla, prho, pm, pmk = predict_frame(pf, hist, st_now, cells, params, rho_map, league_key)
    z_pairs = []
    for i, r in pf.iterrows():
        unnorm_scale = 1.0
        z_pairs.append({"home": r["home"], "away": r["away"], "src": r["src"], "lh": _round(plh[i], 4), "la": _round(pla[i], 4),
                        "rho": _round(prho[i], 4),
                        **{k: _round(v[i], 5) for k, v in pmk.items()}})
        # Z so that sheet formulas (unnormalised Poisson x tau) / Z reproduce the grid exactly
        lh_, la_, rho_ = plh[i], pla[i], prho[i]
        base = _pmf(np.array([lh_]))[0][:, None] * _pmf(np.array([la_]))[0][None, :]
        t00, t01, t10, t11 = (float(x[0]) for x in dc_tau(np.array([lh_]), np.array([la_]), np.array([rho_])))
        base[0, 0] *= t00; base[0, 1] *= t01; base[1, 0] *= t10; base[1, 1] *= t11
        z_pairs[-1]["Z"] = _round(float(base.sum()), 8)

    # ---- team boost table (as of now)
    team_rows = []
    tf = pd.DataFrame({"home": teams, "away": teams, "date": today, "lh_m": avg_lh, "la_m": avg_la})
    tfeat, *_ = predict_frame(tf, hist, st_now, cells, params, rho_map, league_key)
    for side, label in (("h", "home"), ("a", "away")):
        pass
    att_h, conc_h, hit_a_h, hit_c_h = side_signals(tfeat, params, "h")
    att_a, conc_a, hit_a_a, hit_c_a = side_signals(tfeat, params, "a")
    # split displays: home-only / away-only signals (venue weight 1)
    p_home_only = dict(params)
    for i, t in enumerate(teams):
        n = int(tfeat.loc[i, "h_n"])
        # blended view uses the team's home-venue record when playing at home, away record when away
        atk_boost_h = params["ga"] * att_h[i] + params["gh"] * (hit_a_h[i] - 0.5)
        def_boost_h = -(params["gd"] * conc_h[i] + params["gh"] * (hit_c_h[i] - 0.5))
        atk_boost_a = params["ga"] * att_a[i] + params["gh"] * (hit_a_a[i] - 0.5)
        def_boost_a = -(params["gd"] * conc_a[i] + params["gh"] * (hit_c_a[i] - 0.5))
        team_rows.append({"team": t, "games": n, "tier": tfeat.loc[i, "tier_h"],
                          "att_signal_home": _round(att_h[i]), "att_signal_away": _round(att_a[i]),
                          "def_signal_home": _round(-conc_h[i]), "def_signal_away": _round(-conc_a[i]),
                          "att_hit_rate": _round((hit_a_h[i] + hit_a_a[i]) / 2), "def_hit_rate": _round(1 - (hit_c_h[i] + hit_c_a[i]) / 2),
                          "att_boost_home": _round(atk_boost_h), "att_boost_away": _round(atk_boost_a),
                          "def_boost_home": _round(def_boost_h), "def_boost_away": _round(def_boost_a)})

    # ---- tier table + this league's slice
    summary_out = {
        "league": league_key, "generated_through": str(last_date.date()),
        "params": params, "rho": {k: _round(v) for k, v in rho_map.items()},
        "pool_matches": int(len(feat)), "pool_leagues": list(loaded),
        "backtest": summary, "bets": [{k: (_round(v) if isinstance(v, float) else v) for k, v in b.items()} for b in bets],
        "param_history": history, "tiers": tiers,
        "tier_cells": {f"{k[0]}|{k[1]}": {"n": v[0], "gd_adj": _round(v[1] / (v[0] + TIER_K)), "tot_adj": _round(v[2] / (v[0] + TIER_K))}
                       for k, v in cells.items()},
        "fixtures": fixtures_out, "pairs": z_pairs, "teams": team_rows,
        "teams_list": teams,
    }
    def clean(o):
        if isinstance(o, dict):
            return {k: clean(v) for k, v in o.items()}
        if isinstance(o, list):
            return [clean(v) for v in o]
        if isinstance(o, (np.floating, float)):
            return None if (math.isnan(o) or math.isinf(o)) else float(o)
        if isinstance(o, (np.integer,)):
            return int(o)
        return o
    out_path = output or f"{data_dir}/model_{league_key}.json"
    with open(out_path, "w") as f:
        json.dump(clean(summary_out), f)
    print(f"Wrote {out_path}: {len(fixtures_out)} fixture predictions, {len(z_pairs)} pairings, "
          f"{len(team_rows)} team boost rows")
    return summary_out


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--league", default="championship", choices=league_choices())
    ap.add_argument("--data-dir", default="data")
    ap.add_argument("--output", default=None)
    a = ap.parse_args()
    run(a.league, a.data_dir, a.output)
