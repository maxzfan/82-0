# NBA Roster Solver

Builds a formatted Excel workbook of NBA players with per-player **Strength Ratings (SR)** from `players.json`.

## Setup

```bash
pip install -r requirements.txt
```

Requires Python 3.9+.

## Usage

```bash
python parser.py                          # -> players.xlsx
python parser.py players.json --out out.xlsx
python parser.py --team ATL --era 1960s     # filter
python parser.py --sort                     # rank by SR, descending
```

## Output

`players.xlsx` has two sheets:

- **Players** — name, team, era, position, stats (PPG/RPG/APG/SPG/BPG), Strength Rating
- **Model** — SR weights and divisors used in the calculation

## Scoring

Classic strength rating (matches the 82-0 game formula):

```
SR = 100 × (ppg/133.4×0.46 + rpg/39.7×0.25 + apg/29.3×0.18 + spg/6.1×0.07 + bpg/3.2×0.04)
```

- **Null spg/bpg** (pre-1973): STL/BLK weights redistribute to PPG/RPG/APG
- **0.0 spg/bpg**: treated as a real stat, not missing data
- **1950s players**: excluded (steals/blocks not tracked)

Logic lives in `formulas.py`; `parser.py` handles JSON loading and Excel export.

## Files

| File | Purpose |
|------|---------|
| `players.json` | Player records (input) |
| `parser.py` | CLI + Excel export |
| `formulas.py` | SR calculation |
| `players.xlsx` | Generated output |
