# ASES Varsity Baseball Dashboard

Static stats dashboard for All Saints Episcopal Varsity Baseball, built from iScore Baseball exports and served with GitHub Pages.

## Updating after each series
1. In iScore, export Team Stats (season to date) as .xlsx.
2. Save it as `data/raw_season/<Year>/Season - YYYY-MM-DD.xlsx` (date = last game of the series).
3. Optional: update `data/raw_games/<Year>/Record.csv` (Date,W,L,T as of that export, needed for ties) and add the series' games to `data/raw_games/<Season>/Games.csv`
   (`Date,Opponent,Location,ASES,Opp,Result,Type`, Result is W/L/T).
4. Run `python3 build_data.py` (needs pandas + openpyxl) and commit.

Goals and stretch targets are in `METRIC_CONFIG` near the top of the script in `index.html`.
To add a season, add its name to `ERAS` in `build_data.py`.
