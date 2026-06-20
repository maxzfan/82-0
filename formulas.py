"""
Per-player CLASSIC Strength Rating for the players.xlsx export.

When spg/bpg are null, STL/BLK weights redistribute to ppg/rpg/apg so
pre-1973 players aren't penalized for untracked stats. A literal 0.0 is kept.
"""

from __future__ import annotations

import math
from typing import Any

STAT_KEYS = ["ppg", "rpg", "apg", "spg", "bpg"]

W_PTS, W_REB, W_AST, W_STL, W_BLK = 0.46, 0.25, 0.18, 0.07, 0.04
PTS_DIV, REB_DIV, AST_DIV, STL_DIV, BLK_DIV = 133.4, 39.7, 29.3, 6.1, 3.2

ASSUMPTIONS = [
    ("PTS", PTS_DIV, W_PTS),
    ("REB", REB_DIV, W_REB),
    ("AST", AST_DIV, W_AST),
    ("STL", STL_DIV, W_STL),
    ("BLK", BLK_DIV, W_BLK),
]

DIVISORS = {"ppg": PTS_DIV, "rpg": REB_DIV, "apg": AST_DIV, "spg": STL_DIV, "bpg": BLK_DIV}
DEFAULT_WEIGHTS = {"ppg": W_PTS, "rpg": W_REB, "apg": W_AST, "spg": W_STL, "bpg": W_BLK}


def is_missing(value: Any) -> bool:
    return value is None or (isinstance(value, float) and math.isnan(value))


def redistribute_missing_defensive_weights(
    weights: dict[str, float], player: dict[str, Any]
) -> dict[str, float]:
    """Zero missing spg/bpg weights and renormalize ppg/rpg/apg to their prior sum."""
    w = dict(weights)
    missing = [k for k in ("spg", "bpg") if is_missing(player.get(k))]
    if not missing:
        return w

    kept_weight = sum(w[k] for k in STAT_KEYS if k not in missing)
    factor = 1 / kept_weight if kept_weight > 0 else 1
    for k in ("ppg", "rpg", "apg"):
        w[k] *= factor
    for k in missing:
        w[k] = 0
    return w


def classic_strength_rating(player: dict[str, Any]) -> float:
    """SR = 100 * sum( weight * stat / divisor ), with null spg/bpg redistribution."""
    w = redistribute_missing_defensive_weights(DEFAULT_WEIGHTS, player)
    total = 0.0
    for key in STAT_KEYS:
        value = player.get(key)
        if is_missing(value):
            continue
        total += w[key] * float(value) / DIVISORS[key]
    return 100 * total
