# core/knockout.py

import pandas as pd
from core.constants import POINT_SYSTEMS


def _resolve_placeholder_code(code, group_map, result_lookup):
    """
    Turn placeholders like A1, B2, Winner QF1, Loser SF2 into real team names
    if information is available. Otherwise return the code itself.
    """
    if code is None:
        return None
    if not isinstance(code, str):
        code = str(code)
    code = code.strip()
    if not code:
        return None

    # Group position: A1, B2, C3 ...
    if len(code) >= 2 and code[0].isalpha() and code[1:].isdigit():
        group_letter = code[0].upper()
        pos_str = code[1:]
        if pos_str.isdigit():
            key = f"{group_letter}{int(pos_str)}"
            if key in group_map:
                return group_map[key]
        return code

    # Winner / Loser X
    if code.startswith("Winner "):
        mid = code.split(" ", 1)[1]
        res = result_lookup.get(mid)
        if res:
            return res["winner"]
        return code
    if code.startswith("Loser "):
        mid = code.split(" ", 1)[1]
        res = result_lookup.get(mid)
        if res:
            return res["loser"]
        return code

    # Otherwise, assume it's already a team name
    return code


def resolve_knockout_bracket(df, standings_by_group, scoring_mode, sport_preset):
    """
    Given full fixtures df and final group standings, resolve KO placeholders
    into real team names based on standings and KO results.
    """
    df = df.copy()
    if standings_by_group is None or not standings_by_group:
        return df

    ko_mask = df["Stage"] == "Knockout"
    if not ko_mask.any():
        return df

    # Build map like "A1" -> "Team Name"
    group_map = {}
    for group, stand_df in standings_by_group.items():
        for pos, (_, row) in enumerate(stand_df.iterrows(), start=1):
            key = f"{group}{pos}"
            group_map[key] = row["Team"]

    # Ensure we have HomeCode/AwayCode for KO rows
    if "HomeCode" not in df.columns:
        df["HomeCode"] = pd.NA
    if "AwayCode" not in df.columns:
        df["AwayCode"] = pd.NA
    df.loc[ko_mask & df["HomeCode"].isna(), "HomeCode"] = df.loc[ko_mask & df["HomeCode"].isna(), "Home"]
    df.loc[ko_mask & df["AwayCode"].isna(), "AwayCode"] = df.loc[ko_mask & df["AwayCode"].isna(), "Away"]

    ko_df = df[ko_mask].copy().sort_values(by=["Match DateTime", "Round", "MatchId"])

    ps = POINT_SYSTEMS.get(sport_preset, POINT_SYSTEMS["Custom / Other"])
    allow_draw = ps["allow_draw"]

    # Map MatchId -> winner/loser (team names)
    result_lookup = {}

    for idx in ko_df.index:
        row = ko_df.loc[idx]
        home_code = row["HomeCode"]
        away_code = row["AwayCode"]

        home_team = _resolve_placeholder_code(home_code, group_map, result_lookup)
        away_team = _resolve_placeholder_code(away_code, group_map, result_lookup)

        # Update visible names
        df.at[idx, "Home"] = home_team
        df.at[idx, "Away"] = away_team

        # Determine winner/loser if result exists
        if scoring_mode == "points":
            hs = row["HomeScore"]
            as_ = row["AwayScore"]
        else:
            hs = row["HomeSets"]
            as_ = row["AwaySets"]

        if pd.isna(hs) or pd.isna(as_):
            continue
        if hs == as_ and not allow_draw:
            continue
        if not home_team or not away_team:
            continue

        if hs > as_:
            winner = home_team
            loser = away_team
        elif hs < as_:
            winner = away_team
            loser = home_team
        else:
            continue

        match_id = row.get("MatchId")
        if match_id:
            result_lookup[match_id] = {"winner": winner, "loser": loser}

    return df
