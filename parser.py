#!/usr/bin/env python3
"""
Per-player Strength Rating (SR) -> players.xlsx

Parses each player record individually (no team/era grouping) and writes a
formatted Excel workbook. Strength Ratings use the CLASSIC formula from
scorer.py, including weight redistribution when spg/bpg are missing (null).

    SR = 100 * ( ppg/133.4 * w_pts
               + rpg/39.7  * w_reb
               + apg/29.3  * w_ast
               + spg/6.1   * w_stl   (w_stl -> 0 if spg is null)
               + bpg/3.2   * w_blk ) (w_blk -> 0 if bpg is null)

When spg and/or bpg are null, their weights redistribute to ppg/rpg/apg.
A recorded 0.0 is treated as a real stat, not missing data.

1950s players are excluded by default (steals/blocks were not tracked and
the era's stat profile is not comparable).

Usage:
    python player_sr.py players.json                 # -> players.xlsx
    python player_sr.py players.json --out teams.xlsx
    python player_sr.py players.json --sort          # rank by SR, desc
    python player_sr.py players.json --team ATL --era 1960s
"""

import argparse
import json

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from formulas import ASSUMPTIONS, classic_strength_rating

FONT = "Arial"

# Player-sheet columns: (header, record key, number format)
COLUMNS = [
    ("Player", "player", None),
    ("Team", "team", None),
    ("Era", "era", None),
    ("Pos", "pos", None),
    ("PPG", "ppg", "0.0"),
    ("RPG", "rpg", "0.0"),
    ("APG", "apg", "0.0"),
    ("SPG", "spg", "0.0"),
    ("BPG", "bpg", "0.0"),
    ("Strength Rating", None, "0.00"),  # computed in Python at export time
]

HEADER_FILL = PatternFill("solid", start_color="1F3864")
HEADER_FONT = Font(name=FONT, bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name=FONT, bold=True, size=12)
BODY_FONT = Font(name=FONT, size=11)
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def load_records(path, team=None, era=None):
    with open(path, encoding="utf-8") as f:
        raw = f.read()
    if not raw.strip():
        raise SystemExit(
            f"Error: {path} is empty. Open that file in Cursor and save it "
            f"(Cmd+S) before running parser.py.")
    records = json.loads(raw)
    records = [r for r in records if r.get("era") != "1950s"]
    if team:
        records = [r for r in records if r.get("team") == team]
    if era:
        records = [r for r in records if r.get("era") == era]
    return records


def build_model_sheet(wb):
    """Assumptions block. Returns a dict of stat -> (denom_cell, weight_cell)."""
    ws = wb.create_sheet("Model")
    ws["A1"] = "Strength Rating assumptions"
    ws["A1"].font = TITLE_FONT
    headers = ["Stat", "Denominator", "Weight"]
    for col, text in enumerate(headers, start=1):
        c = ws.cell(row=2, column=col, value=text)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center")
    refs = {}
    for i, (label, denom, weight) in enumerate(ASSUMPTIONS):
        row = 3 + i
        ws.cell(row=row, column=1, value=label).font = BODY_FONT
        d = ws.cell(row=row, column=2, value=denom)
        w = ws.cell(row=row, column=3, value=weight)
        d.font = w.font = BODY_FONT
        d.number_format = "0.0"
        w.number_format = "0.00"
        refs[label] = (f"$B${row}", f"$C${row}")
    ws["A9"] = (
        "SR = 100 * sum( stat / denominator * weight ); "
        "null spg/bpg weights -> PTS/REB/AST"
    )
    ws["A9"].font = Font(name=FONT, italic=True, size=10)
    for col, width in {"A": 14, "B": 13, "C": 10}.items():
        ws.column_dimensions[col].width = width
    return refs


def build_players_sheet(ws, records):
    # Header row
    for col, (header, _, _) in enumerate(COLUMNS, start=1):
        c = ws.cell(row=1, column=col, value=header)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BORDER

    # Data rows
    for i, rec in enumerate(records):
        row = 2 + i
        for col, (_, key, fmt) in enumerate(COLUMNS, start=1):
            if key is None:  # Strength Rating column
                cell = ws.cell(row=row, column=col, value=classic_strength_rating(rec))
            else:
                cell = ws.cell(row=row, column=col, value=rec.get(key))
            cell.font = BODY_FONT
            cell.border = BORDER
            if fmt:
                cell.number_format = fmt
            if col >= 5:
                cell.alignment = Alignment(horizontal="center")

    # Widths, freeze, filter
    widths = [24, 7, 8, 6, 7, 7, 7, 7, 7, 16]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    last_col = get_column_letter(len(COLUMNS))
    ws.auto_filter.ref = f"A1:{last_col}{len(records) + 1}"
    return ws


def main(argv=None):
    ap = argparse.ArgumentParser(
        description="Compute each player's Strength Rating and write players.xlsx.")
    ap.add_argument("data", nargs="?", default="players.json",
                    help="Path to the players JSON file (default: players.json)")
    ap.add_argument("--out", default="players.xlsx", help="Output .xlsx path")
    ap.add_argument("--team", help="Only include players on this team (e.g. ATL)")
    ap.add_argument("--era", help="Only include players from this era (e.g. 1960s)")
    ap.add_argument("--sort", action="store_true",
                    help="Sort rows by Strength Rating, descending")
    args = ap.parse_args(argv)

    records = load_records(args.data, team=args.team, era=args.era)

    if args.sort:
        records = sorted(records, key=classic_strength_rating, reverse=True)

    wb = Workbook()
    ws_players = wb.active
    ws_players.title = "Players"
    build_model_sheet(wb)
    build_players_sheet(ws_players, records)
    wb.move_sheet("Players", 0)

    wb.save(args.out)
    print(f"Wrote {len(records)} players to {args.out}")


if __name__ == "__main__":
    main()
