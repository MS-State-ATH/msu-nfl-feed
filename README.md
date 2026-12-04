# MSU in the NFL - automated RSS feed

Rebuilds every day from nflverse data (rosters + OverTheCap contracts) and publishes:

- `feed.xml` - RSS 2.0, one item per player plus a totals item (for the ticker / signage)
- `MSU_NFL_Alumni_latest.xlsx` / `.csv` - the full review sheet

## One-time setup (about 10 minutes)

1. Create a new GitHub repository (it can be private on paid plans; public works on any plan),
   e.g. `msu-nfl-feed`.
2. Upload everything in this folder, keeping the `.github/workflows` folder structure.
3. In the repo: **Settings > Pages > Build and deployment > Source: GitHub Actions**.
4. Go to **Actions > Update MSU NFL feed > Run workflow** to build it the first time.
5. Your feed will be at:
   `https://<your-github-username>.github.io/msu-nfl-feed/feed.xml`

After that it updates itself daily. Use **Run workflow** any time you want an immediate refresh.

## Options

Edit the `python msu_nfl_alumni.py ...` line in `.github/workflows/update-feed.yml`:

- add `--exclude-transfers` to leave out players who also attended another college
- add `--include-cut` to keep released players

## Manual corrections

Add confirmed figures to `MANUAL_CASH` near the top of `msu_nfl_alumni.py`
(gsis_id: {season: dollars}). They apply on every run and are noted in the sheet's Flags column.

## Data note

Contract and earnings figures originate with OverTheCap.com (via nflverse).
Review their terms before permanent public display, or license a source for production use.
