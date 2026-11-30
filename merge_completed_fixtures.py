"""Recover newly completed matches from the previous refresh's fixture snapshot.

football-data.co.uk's season results CSV can lag its separate fixtures.csv feed.
The previous refresh may therefore have stored pre-match odds for a fixture that
has since been played, while the current refresh's fixtures.csv no longer lists
it. This script joins that saved odds snapshot to FotMob's finished-match scores
and appends the completed match to the historical results and market-xG files.
"""

import argparse
from pathlib import Path

import pandas as pd

from build_deltas import TEAM_NAME_MAP, normalise_name


def date_key(value):
    return pd.to_datetime(value, format="mixed", dayfirst=True, utc=True).tz_localize(None).normalize()


def key(date, home, away):
    return (date_key(date), normalise_name(str(home), TEAM_NAME_MAP), normalise_name(str(away), TEAM_NAME_MAP))


def main(results_path, prematch_path, previous_fixtures, previous_fixture_xg, postmatch_path,
         previous_results=None, previous_prematch=None):
    paths = [Path(p) if p else None for p in
             (results_path, prematch_path, previous_fixtures, previous_fixture_xg, postmatch_path,
              previous_results, previous_prematch)]
    results_p, prematch_p, old_fx_p, old_pre_p, post_p, old_results_p, old_hist_pre_p = paths

    results = pd.read_csv(results_p, encoding="utf-8-sig")
    prematch = pd.read_csv(prematch_p)
    post = pd.read_csv(post_p)
    if post.empty:
        print("FotMob results are empty; no completed matches can be recovered.")
        return

    post_lookup = {}
    for _, row in post.iterrows():
        try:
            k = key(row["date"], row["home_team"], row["away_team"])
            if pd.notna(row.get("home_goals")) and pd.notna(row.get("away_goals")):
                post_lookup[k] = (int(row["home_goals"]), int(row["away_goals"]))
        except (KeyError, ValueError, TypeError):
            continue

    existing_keys = set()
    completed_results = results.dropna(subset=["FTHG", "FTAG", "Date", "HomeTeam", "AwayTeam"])
    for _, row in completed_results.iterrows():
        try:
            existing_keys.add(key(row["Date"], row["HomeTeam"], row["AwayTeam"]))
        except Exception:
            pass

    # First restore previously recovered/official historical results. This is
    # essential because the upstream season CSV can lag and overwrite them on
    # every refresh. Only restore matches that FotMob confirms are finished.
    raw_candidates = []
    if old_results_p and old_results_p.exists():
        old_results = pd.read_csv(old_results_p, encoding="utf-8-sig")
        for _, row in old_results.iterrows():
            try:
                k = key(row["Date"], row["HomeTeam"], row["AwayTeam"])
                if k in post_lookup and k not in existing_keys and pd.notna(row.get("FTHG")) and pd.notna(row.get("FTAG")):
                    raw_candidates.append(row.to_dict())
                    existing_keys.add(k)
            except Exception:
                continue

    # Then recover newly finished fixtures using the previous refresh's
    # bookmaker odds plus FotMob's final score.
    if old_fx_p and old_fx_p.exists():
        old_fx = pd.read_csv(old_fx_p, encoding="utf-8-sig")
        for _, row in old_fx.iterrows():
            try:
                k = key(row["Date"], row["HomeTeam"], row["AwayTeam"])
            except Exception:
                continue
            score = post_lookup.get(k)
            if score is None or k in existing_keys:
                continue
            new_row = row.to_dict()
            hg, ag = score
            new_row["FTHG"], new_row["FTAG"] = hg, ag
            new_row["FTR"] = "H" if hg > ag else ("D" if hg == ag else "A")
            raw_candidates.append(new_row)
            existing_keys.add(k)

    if raw_candidates:
        recovered_keys = {key(r["Date"], r["HomeTeam"], r["AwayTeam"]) for r in raw_candidates}
        keep_mask = []
        for _, row in results.iterrows():
            try:
                row_key = key(row["Date"], row["HomeTeam"], row["AwayTeam"])
                is_unplayed = pd.isna(row.get("FTHG")) or pd.isna(row.get("FTAG"))
                keep_mask.append(not (row_key in recovered_keys and is_unplayed))
            except Exception:
                keep_mask.append(True)
        results = results.loc[keep_mask].copy()
        add = pd.DataFrame(raw_candidates)
        for col in results.columns:
            if col not in add.columns:
                add[col] = pd.NA
        for col in add.columns:
            if col not in results.columns:
                results[col] = pd.NA
        results = pd.concat([results, add[results.columns]], ignore_index=True)
        results = results.drop_duplicates(subset=["Date", "HomeTeam", "AwayTeam"], keep="last")
        results.to_csv(results_p, index=False)
        print(f"Restored/recovered {len(raw_candidates)} finished match(es) into {results_p}.")
    else:
        print("No additional completed results to restore or recover.")

    # Preserve historical pre-match xG rows too. The source may replace the
    # historical results CSV before this step, so rebuild from the prior
    # refresh's history plus its previous fixture odds snapshot.
    current_pre_keys = set()
    for _, row in prematch.iterrows():
        try:
            current_pre_keys.add(key(row["date"], row["home_team"], row["away_team"]))
        except Exception:
            pass
    pre_candidates = []
    for source in (old_hist_pre_p, old_pre_p):
        if not source or not source.exists():
            continue
        old_pre = pd.read_csv(source)
        for _, row in old_pre.iterrows():
            try:
                k = key(row["date"], row["home_team"], row["away_team"])
            except Exception:
                continue
            if k in post_lookup and k not in current_pre_keys:
                pre_candidates.append(row.to_dict())
                current_pre_keys.add(k)

    if pre_candidates:
        add = pd.DataFrame(pre_candidates)
        for col in prematch.columns:
            if col not in add.columns:
                add[col] = pd.NA
        for col in add.columns:
            if col not in prematch.columns:
                prematch[col] = pd.NA
        prematch = pd.concat([prematch, add[prematch.columns]], ignore_index=True)
        prematch = prematch.drop_duplicates(subset=["date", "home_team", "away_team"], keep="last")
        prematch.to_csv(prematch_p, index=False)
        print(f"Restored {len(pre_candidates)} completed match market-xG row(s) into {prematch_p}.")
    else:
        print("No additional completed market-xG rows to restore.")


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--results", required=True)
    p.add_argument("--prematch", required=True)
    p.add_argument("--previous-fixtures", default=None)
    p.add_argument("--previous-fixture-xg", default=None)
    p.add_argument("--postmatch", required=True)
    p.add_argument("--previous-results", default=None)
    p.add_argument("--previous-prematch", default=None)
    a = p.parse_args()
    main(a.results, a.prematch, a.previous_fixtures, a.previous_fixture_xg, a.postmatch,
         a.previous_results, a.previous_prematch)
