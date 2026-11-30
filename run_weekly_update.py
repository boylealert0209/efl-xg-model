"""
run_weekly_update.py

Purpose
-------
Run the whole weekly refresh, for one league, in one command:

    1. download_results.py   -> data/<fd_code>.csv                    (odds + results)
    2. derive_prematch_xg.py -> data/prematch_xg_<league>.csv          (market-implied xG)
    3. scrape_fotmob.py      -> data/fotmob_<league>_xg.csv            (shot-based xG, incremental)
    4. download_fixtures.py  -> data/fixtures_<league>.csv             (upcoming fixtures + odds)
    5. derive_prematch_xg.py -> data/prematch_xg_fixtures_<league>.csv (market-implied xG for #4)
    6. merge_completed_fixtures.py -> recover finished fixtures from the prior odds snapshot
    7. build_deltas.py       -> data/team_match_deltas_<league>.csv
    8. odds_model.py         -> data/model_<league>.json
    9. build_team_workbook.py -> data/<league>_xg_report.xlsx          (including Odds Model sheet)

Pick the league with --league (see leagues.py for the full list - run
`python run_weekly_update.py --help` to see it) — everything downstream
(filenames, football-data.co.uk code, FotMob league id) follows from that
one flag:

    python run_weekly_update.py --league league-one
    python run_weekly_update.py --league premier-league
    python run_weekly_update.py --league spl
    python run_weekly_update.py --league national-league
    python run_weekly_update.py                        # defaults to championship

This is what the scheduled GitHub Actions workflows in .github/workflows/
run (one workflow file per league, each calling this with its own
--league) — running it by hand is exactly the same command.

Each step is a subprocess call to the existing script, so this file
doesn't duplicate any pipeline logic — it just sequences it and stops
with a clear error if a step fails, rather than silently producing a
stale/partial report.
"""

import argparse
import subprocess
import sys
import shutil
import tempfile
from pathlib import Path

from leagues import get_league, league_choices

ROLLING_WINDOW = 6


def build_steps(league_key: str, league: dict) -> list:
    fotmob_xg_path = f"data/fotmob_{league_key}_xg.csv"
    results_path = f"data/{league['fd_code']}.csv"
    prematch_path = f"data/prematch_xg_{league_key}.csv"
    fixtures_path = f"data/fixtures_{league_key}.csv"
    fixtures_prematch_path = f"data/prematch_xg_fixtures_{league_key}.csv"
    deltas_path = f"data/team_match_deltas_{league_key}.csv"
    report_path = f"data/{league_key}_xg_report.xlsx"
    model_path = f"data/model_{league_key}.json"

    return [
        ("Downloading latest results/odds",
         [sys.executable, "download_results.py",
          "--league", league_key, "--output", results_path]),
        ("Deriving pre-match market-implied xG",
         [sys.executable, "derive_prematch_xg.py",
          "--league", league_key,
          "--input", results_path, "--output", prematch_path]),
        ("Scraping post-match shot-based xG from FotMob (incremental)",
         [sys.executable, "scrape_fotmob.py",
          "--league", league_key,
          "--output", fotmob_xg_path, "--since", "AUTO"]),
        ("Downloading upcoming fixtures/odds (for the Upcoming Fixtures sheet)",
         [sys.executable, "download_fixtures.py",
          "--league", league_key, "--output", fixtures_path]),
        ("Deriving pre-match market-implied xG for upcoming fixtures",
         [sys.executable, "derive_prematch_xg.py",
          "--league", league_key,
          "--input", fixtures_path, "--output", fixtures_prematch_path]),
        ("Recovering newly completed matches from the previous fixture snapshot",
         [sys.executable, "merge_completed_fixtures.py",
          "--results", results_path, "--prematch", prematch_path,
          "--previous-fixtures", "__PREVIOUS_FIXTURES__",
          "--previous-fixture-xg", "__PREVIOUS_FIXTURE_XG__",
          "--previous-results", "__PREVIOUS_RESULTS__",
          "--previous-prematch", "__PREVIOUS_PREMATCH__",
          "--postmatch", fotmob_xg_path]),
        ("Building per-team-per-match form deltas",
         [sys.executable, "build_deltas.py",
          "--prematch", prematch_path,
          "--postmatch", fotmob_xg_path,
          "--output", deltas_path,
          "--rolling-window", str(ROLLING_WINDOW)]),
        ("Building the new odds model and fair-odds predictions",
         [sys.executable, "odds_model.py", "--league", league_key, "--data-dir", "data"]),
        ("Building the Excel workbook with integrated odds-model outputs",
         [sys.executable, "build_team_workbook.py",
          "--input", deltas_path,
          "--results", results_path,
          "--fixtures", fixtures_prematch_path,
          "--model", model_path,
          "--output", report_path,
          "--rolling-window", str(ROLLING_WINDOW)]),
    ], fotmob_xg_path, report_path


def resolve_since_date(fotmob_xg_path: str) -> str:
    """Pick a --since date for the FotMob scrape: a week before the latest
    date already in the league's fotmob xG file, so a rerun re-checks the
    most recent gameweek (in case xG wasn't posted yet last time) without
    re-scraping the whole season. Falls back to fetching everything on the
    very first run."""
    import pandas as pd

    path = Path(fotmob_xg_path)
    if not path.exists():
        return None
    df = pd.read_csv(path)
    if df.empty or "date" not in df.columns:
        return None
    latest = pd.to_datetime(df["date"], format="mixed", utc=True).max()
    since = (latest - pd.Timedelta(days=7)).date().isoformat()
    return since


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--league", default="championship",
                         choices=league_choices())
    args = parser.parse_args()

    league = get_league(args.league)
    steps, fotmob_xg_path, report_path = build_steps(args.league, league)
    since = resolve_since_date(fotmob_xg_path)
    # Preserve the previous refresh's fixture odds before download_fixtures.py
    # replaces the file with the next set of upcoming fixtures. Those odds are
    # needed to score matches that finished since the last refresh.
    with tempfile.TemporaryDirectory(prefix="efl-refresh-") as snapshot_dir:
        snapshot_dir = Path(snapshot_dir)
        previous_fixtures = Path(f"data/fixtures_{args.league}.csv")
        previous_fixture_xg = Path(f"data/prematch_xg_fixtures_{args.league}.csv")
        previous_results = Path(f"data/{league['fd_code']}.csv")
        previous_prematch = Path(f"data/prematch_xg_{args.league}.csv")
        saved_fixtures = snapshot_dir / "previous_fixtures.csv"
        saved_fixture_xg = snapshot_dir / "previous_fixture_xg.csv"
        saved_results = snapshot_dir / "previous_results.csv"
        saved_prematch = snapshot_dir / "previous_prematch.csv"
        for source, target in ((previous_fixtures, saved_fixtures), (previous_fixture_xg, saved_fixture_xg),
                               (previous_results, saved_results), (previous_prematch, saved_prematch)):
            if source.exists():
                shutil.copy2(source, target)

        print(f"=== League: {league['label']} ===")
        for label, cmd in steps:
            if "AUTO" in cmd:
                idx = cmd.index("AUTO")
                if since:
                    cmd[idx] = since
                else:
                    del cmd[idx - 1:idx + 1]
            cmd = [str(saved_fixtures) if x == "__PREVIOUS_FIXTURES__" and saved_fixtures.exists() else
                   (str(saved_fixture_xg) if x == "__PREVIOUS_FIXTURE_XG__" and saved_fixture_xg.exists() else
                    (str(saved_results) if x == "__PREVIOUS_RESULTS__" and saved_results.exists() else
                     (str(saved_prematch) if x == "__PREVIOUS_PREMATCH__" and saved_prematch.exists() else
                      ("" if x in ("__PREVIOUS_FIXTURES__", "__PREVIOUS_FIXTURE_XG__", "__PREVIOUS_RESULTS__", "__PREVIOUS_PREMATCH__") else x)))) for x in cmd]
            # argparse accepts an empty optional path as a missing snapshot.
            print(f"\n=== {label} ===")
            print(" ".join(cmd))
            result = subprocess.run(cmd)
            if result.returncode != 0:
                print(f"\nStep failed: {label} (exit code {result.returncode}). Stopping.")
                sys.exit(result.returncode)

    print(f"\nWeekly update complete. Report: {report_path} and data/model_{args.league}.json")


if __name__ == "__main__":
    main()
