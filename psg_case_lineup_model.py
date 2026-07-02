"""
PSG 4-3-3 baseline lineup planning MIP.

Input files:
    psg_433_case_study_clean.xlsx
        - Fmp: F(m,p) and listed positions for E(m,p)
        - Hexagon Attributes: A(m,s) and reference lineup totals for skill requirements
    psg_2025_26_formal_matches.xlsx
        - PSG Formal Matches: games and match types

Baseline model only:
    maximize weighted player-position suitability
    subject to formation coverage, player assignment, eligibility,
    availability, and minimum aggregate attribute requirements.

Python dependency:
    pip install pulp
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import re
import sys

from openpyxl import load_workbook

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

LOCAL_DEPS = Path(__file__).resolve().parent / ".python_deps"
if LOCAL_DEPS.exists():
    sys.path.insert(0, str(LOCAL_DEPS))


BASE_DIR = Path(__file__).resolve().parent
CASE_WORKBOOK = BASE_DIR / "psg_433_case_study_clean.xlsx"
MATCH_WORKBOOK = BASE_DIR / "psg_2025_26_formal_matches.xlsx"

POSITIONS = ["GK", "LB", "LCB", "RCB", "RB", "CDM", "LCM", "RCM", "LW", "RW", "ST"]
SKILLS = ["Pace", "Shooting", "Passing", "Dribbling", "Defending", "Physicality"]


@dataclass(frozen=True)
class PSGData:
    games: list[str]
    game_info: dict[str, dict[str, str | float]]
    players: list[str]
    player_info: dict[str, dict[str, str | int | float]]
    q: dict[str, int]
    weights: dict[str, float]
    suitability: dict[tuple[str, str], float]
    eligibility: dict[tuple[str, str], int]
    attributes: dict[tuple[str, str], float]
    min_skill: dict[tuple[str, str], float]
    availability: dict[tuple[str, str], int]
    consecutive_game_limit: int


def normalize_name(value: str) -> str:
    return re.sub(r"\s+", " ", str(value).strip())


def position_eligible(listed_positions: str, slot: str) -> int:
    listed = set(str(listed_positions or "").replace(",", " ").split())
    if slot == "GK":
        return int("GK" in listed)
    if slot == "LB":
        return int(bool(listed & {"LB", "LWB"}))
    if slot in {"LCB", "RCB"}:
        return int(bool(listed & {"CB"}))
    if slot == "RB":
        return int(bool(listed & {"RB", "RWB"}))
    if slot == "CDM":
        return int(bool(listed & {"CDM"}))
    if slot in {"LCM", "RCM"}:
        return int(bool(listed & {"CM", "CAM", "CDM"}))
    if slot == "LW":
        return int(bool(listed & {"LW", "LM"}))
    if slot == "RW":
        return int(bool(listed & {"RW", "RM"}))
    if slot == "ST":
        return int(bool(listed & {"ST", "CF"}))
    return 0


def header_map(ws, row: int) -> dict[str, int]:
    return {str(ws.cell(row, c).value).strip(): c for c in range(1, ws.max_column + 1) if ws.cell(row, c).value}


def load_psg_data() -> PSGData:
    case_wb = load_workbook(CASE_WORKBOOK, data_only=True)

    rating_ws = case_wb["Fmp"]
    rating_headers = header_map(rating_ws, 1)

    players: list[str] = []
    player_info: dict[str, dict[str, str | int | float]] = {}
    suitability: dict[tuple[str, str], float] = {}
    eligibility: dict[tuple[str, str], int] = {}

    for row in range(2, rating_ws.max_row + 1):
        short_name = rating_ws.cell(row, rating_headers["Short Name"]).value
        if not short_name:
            continue
        player = normalize_name(short_name)
        players.append(player)

        listed_positions = str(rating_ws.cell(row, rating_headers["Listed Positions"]).value or "")
        player_info[player] = {
            "full_name": rating_ws.cell(row, rating_headers["Full Name"]).value or player,
            "listed_positions": listed_positions,
            "overall_rating": rating_ws.cell(row, rating_headers["Overall Rating"]).value,
        }

        for position in POSITIONS:
            rating_column = "CM" if position == "CDM" else position
            suitability[player, position] = float(rating_ws.cell(row, rating_headers[rating_column]).value)
            eligibility[player, position] = position_eligible(listed_positions, position)

    hex_ws = case_wb["Hexagon Attributes"]
    hex_headers = header_map(hex_ws, 4)

    attributes: dict[tuple[str, str], float] = {}
    for row in range(5, hex_ws.max_row + 1):
        short_name = hex_ws.cell(row, hex_headers["Short Name"]).value
        if not short_name:
            continue
        player = normalize_name(short_name)
        if player not in players:
            continue
        for skill in SKILLS:
            attributes[player, skill] = float(hex_ws.cell(row, hex_headers[skill]).value)

    reference_row = 42
    base_level_reduction = 75.0
    min_skill_values = {
        skill: float(hex_ws.cell(reference_row, hex_headers[skill]).value) - base_level_reduction
        for skill in SKILLS
    }

    match_wb = load_workbook(MATCH_WORKBOOK, data_only=True)
    match_ws = match_wb["PSG Formal Matches"]
    match_headers = header_map(match_ws, 4)

    games: list[str] = []
    game_info: dict[str, dict[str, str | float]] = {}
    weights: dict[str, float] = {}

    for row in range(5, match_ws.max_row + 1):
        date = match_ws.cell(row, match_headers["Date"]).value
        opponent = match_ws.cell(row, match_headers["Opponent"]).value
        match_type = match_ws.cell(row, match_headers["Type"]).value
        if not date or not opponent:
            continue

        game = f"g{len(games) + 1}"
        games.append(game)
        weights[game] = 2.0 if str(match_type).strip() == "UEFA" else 1.0
        game_info[game] = {
            "date": str(date),
            "opponent": str(opponent),
            "home_away": str(match_ws.cell(row, match_headers["Home/Away"]).value),
            "type": str(match_type),
            "competition": str(match_ws.cell(row, match_headers["Competition"]).value),
            "weight": weights[game],
        }

    q = {position: 1 for position in POSITIONS}
    min_skill = {(game, skill): min_skill_values[skill] for game in games for skill in SKILLS}
    availability = {(game, player): 1 for game in games for player in players}
    consecutive_game_limit = 3

    missing_attributes = [
        (player, skill)
        for player in players
        for skill in SKILLS
        if (player, skill) not in attributes
    ]
    if missing_attributes:
        raise ValueError(f"Missing hexagon attributes: {missing_attributes[:10]}")

    return PSGData(
        games=games,
        game_info=game_info,
        players=players,
        player_info=player_info,
        q=q,
        weights=weights,
        suitability=suitability,
        eligibility=eligibility,
        attributes=attributes,
        min_skill=min_skill,
        availability=availability,
        consecutive_game_limit=consecutive_game_limit,
    )


def solve_psg_case(data: PSGData) -> None:
    try:
        import pulp as pl
    except ImportError as exc:
        raise SystemExit("PuLP is required. Install it with: pip install pulp") from exc

    model = pl.LpProblem("PSG_433_Baseline_Lineup_Planning", pl.LpMaximize)

    eligible_triples = [
        (g, m, p)
        for g in data.games
        for m in data.players
        for p in POSITIONS
        if data.eligibility[m, p] == 1
    ]

    x = pl.LpVariable.dicts("x", eligible_triples, lowBound=0, upBound=1, cat=pl.LpBinary)
    y = pl.LpVariable.dicts(
        "y",
        ((g, m) for g in data.games for m in data.players),
        lowBound=0,
        upBound=1,
        cat=pl.LpBinary,
    )

    model += pl.lpSum(
        data.weights[g] * data.suitability[m, p] * x[g, m, p]
        for (g, m, p) in eligible_triples
    )

    for g in data.games:
        for p in POSITIONS:
            model += (
                pl.lpSum(x[g, m, p] for m in data.players if (g, m, p) in x) == data.q[p],
                f"fill_{g}_{p}",
            )

    for g in data.games:
        for m in data.players:
            model += (
                pl.lpSum(x[g, m, p] for p in POSITIONS if (g, m, p) in x) == y[g, m],
                f"link_{g}_{m}",
            )
            model += (y[g, m] <= data.availability[g, m], f"available_{g}_{m}")

    for g in data.games:
        for s in SKILLS:
            model += (
                pl.lpSum(data.attributes[m, s] * y[g, m] for m in data.players)
                >= data.min_skill[g, s],
                f"min_{g}_{s}",
            )

    # General rolling-window rest constraint:
    # in any c consecutive games, a player can appear in at most c - 1 games.
    c = data.consecutive_game_limit
    for first in range(len(data.games) - c + 1):
        window = data.games[first : first + c]
        for m in data.players:
            model += (
                pl.lpSum(y[g, m] for g in window) <= c - 1,
                f"rest_{window[0]}_{m}",
            )

    solver = pl.PULP_CBC_CMD(msg=True, timeLimit=120)
    model.solve(solver)

    print(f"Games: {len(data.games)}")
    print(f"Players: {len(data.players)}")
    print(f"Solver status: {pl.LpStatus[model.status]}")
    if model.status != pl.LpStatusOptimal:
        return

    print(f"Optimal weighted suitability score: {pl.value(model.objective):.2f}")
    print()

    for g in data.games:
        info = data.game_info[g]
        print(f"{g}: {info['date']} vs {info['opponent']} ({info['type']}, w={info['weight']})")
        for p in POSITIONS:
            assigned = [
                m
                for m in data.players
                if (g, m, p) in x and pl.value(x[g, m, p]) is not None and pl.value(x[g, m, p]) > 0.5
            ]
            print(f"  {p:>3}: {assigned[0]}")
        print()


if __name__ == "__main__":
    psg_data = load_psg_data()
    solve_psg_case(psg_data)
