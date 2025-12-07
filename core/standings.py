# core/standings.py

import pandas as pd
from core.constants import POINT_SYSTEMS


def compute_standings(df, sport_preset, scoring_mode, tiebreak_mode="Goal Difference",
                      upto_round=None):
    """
    Compute standings per group from fixtures DataFrame.
    scoring_mode: "points" or "sets"
    tiebreak_mode: "Goal Difference" or "Head-to-Head then Goal Difference"
    Uses sport-specific POINT_SYSTEMS.
    """
    group_df = df[df["Stage"] == "Group"].copy()

    if scoring_mode == "points":
        mask = group_df["HomeScore"].notna() & group_df["AwayScore"].notna()
    else:
        mask = group_df["HomeSets"].notna() & group_df["AwaySets"].notna()

    if upto_round is not None:
        mask &= (group_df["Round"] <= upto_round)

    matches = group_df[mask]

    ps = POINT_SYSTEMS.get(sport_preset, POINT_SYSTEMS["Custom / Other"])
    win_points = ps["win"]
    draw_points = ps["draw"]
    loss_points = ps["loss"]
    allow_draw = ps["allow_draw"]

    special_volley = (sport_preset == "Volleyball" and scoring_mode == "sets")

    standings = {}  # group -> team -> stats

    for _, row in matches.iterrows():
        group = row["Group"]
        home = row["Home"]
        away = row["Away"]

        if scoring_mode == "points":
            try:
                hs = int(row["HomeScore"])
                as_ = int(row["AwayScore"])
            except (ValueError, TypeError):
                continue
        else:
            try:
                hs = int(row["HomeSets"])
                as_ = int(row["AwaySets"])
            except (ValueError, TypeError):
                continue

        if group not in standings:
            standings[group] = {}

        for team in (home, away):
            if team not in standings[group]:
                standings[group][team] = {
                    "Team": team,
                    "Played": 0,
                    "Won": 0,
                    "Drawn": 0,
                    "Lost": 0,
                    "GF": 0,
                    "GA": 0,
                    "GD": 0,
                    "Points": 0,
                }

        standings[group][home]["Played"] += 1
        standings[group][away]["Played"] += 1
        standings[group][home]["GF"] += hs
        standings[group][home]["GA"] += as_
        standings[group][away]["GF"] += as_
        standings[group][away]["GA"] += hs

        # Special volleyball scoring: 3–0/3–1 winner 3 pts, loser 0; 3–2 winner 2 pts, loser 1
        if special_volley:
            if hs == as_:
                continue  # no draws
            if hs > as_:
                winner = home
                loser = away
                w_sets, l_sets = hs, as_
            else:
                winner = away
                loser = home
                w_sets, l_sets = as_, hs

            standings[group][winner]["Won"] += 1
            standings[group][loser]["Lost"] += 1

            if w_sets == 3 and l_sets in (0, 1):
                standings[group][winner]["Points"] += 3
                standings[group][loser]["Points"] += 0
            elif w_sets == 3 and l_sets == 2:
                standings[group][winner]["Points"] += 2
                standings[group][loser]["Points"] += 1
            else:
                standings[group][winner]["Points"] += win_points
                standings[group][loser]["Points"] += loss_points
            continue

        # Generic scoring
        if hs == as_ and not allow_draw:
            continue

        if hs > as_:
            standings[group][home]["Won"] += 1
            standings[group][away]["Lost"] += 1
            standings[group][home]["Points"] += win_points
            standings[group][away]["Points"] += loss_points
        elif hs < as_:
            standings[group][away]["Won"] += 1
            standings[group][home]["Lost"] += 1
            standings[group][away]["Points"] += win_points
            standings[group][home]["Points"] += loss_points
        else:
            standings[group][home]["Drawn"] += 1
            standings[group][away]["Drawn"] += 1
            standings[group][home]["Points"] += draw_points
            standings[group][away]["Points"] += draw_points

    standings_dfs = {}
    for group, teams_dict in standings.items():
        df_group = pd.DataFrame(list(teams_dict.values()))
        df_group["GD"] = df_group["GF"] - df_group["GA"]

        if tiebreak_mode == "Goal Difference":
            df_group = df_group.sort_values(
                by=["Points", "GD", "GF", "Team"],
                ascending=[False, False, False, True]
            ).reset_index(drop=True)
            standings_dfs[group] = df_group
        else:
            matches_g = matches[matches["Group"] == group]
            df_group = apply_head_to_head_tiebreak(df_group, matches_g, scoring_mode, sport_preset)
            standings_dfs[group] = df_group

    return standings_dfs


def apply_head_to_head_tiebreak(df_group, matches_g, scoring_mode, sport_preset):
    """
    Apply head-to-head tiebreak within a single group standings DataFrame.
    df_group: columns include Team, Points, GD, GF
    matches_g: group-level matches DataFrame
    """
    df_group = df_group.copy()
    df_group = df_group.sort_values(
        by=["Points", "GD", "GF", "Team"],
        ascending=[False, False, False, True]
    ).reset_index(drop=True)

    unique_points = sorted(df_group["Points"].unique(), reverse=True)

    ps = POINT_SYSTEMS.get(sport_preset, POINT_SYSTEMS["Custom / Other"])
    win_points = ps["win"]
    draw_points = ps["draw"]
    allow_draw = ps["allow_draw"]

    special_volley = (sport_preset == "Volleyball" and scoring_mode == "sets")

    for pts in unique_points:
        cluster_idx = df_group.index[df_group["Points"] == pts].tolist()
        if len(cluster_idx) <= 1:
            continue

        cluster_teams = df_group.loc[cluster_idx, "Team"].tolist()

        h2h_stats = {
            team: {
                "Team": team,
                "h2hPoints": 0,
                "h2hGF": 0,
                "h2hGA": 0,
                "h2hGD": 0,
            }
            for team in cluster_teams
        }

        for _, m in matches_g.iterrows():
            home = m["Home"]
            away = m["Away"]
            if home not in cluster_teams or away not in cluster_teams:
                continue

            if scoring_mode == "points":
                try:
                    hs = int(m["HomeScore"])
                    as_ = int(m["AwayScore"])
                except (ValueError, TypeError):
                    continue
            else:
                try:
                    hs = int(m["HomeSets"])
                    as_ = int(m["AwaySets"])
                except (ValueError, TypeError):
                    continue

            # Update H2H goals/sets
            h2h_stats[home]["h2hGF"] += hs
            h2h_stats[home]["h2hGA"] += as_
            h2h_stats[away]["h2hGF"] += as_
            h2h_stats[away]["h2hGA"] += hs

            if special_volley:
                if hs == as_:
                    continue
                if hs > as_:
                    w_team, l_team = home, away
                    w_sets, l_sets = hs, as_
                else:
                    w_team, l_team = away, home
                    w_sets, l_sets = as_, hs

                if w_sets == 3 and l_sets in (0, 1):
                    h2h_stats[w_team]["h2hPoints"] += 3
                elif w_sets == 3 and l_sets == 2:
                    h2h_stats[w_team]["h2hPoints"] += 2
                    h2h_stats[l_team]["h2hPoints"] += 1
                else:
                    h2h_stats[w_team]["h2hPoints"] += win_points
                continue

            if hs == as_ and not allow_draw:
                continue

            if hs > as_:
                h2h_stats[home]["h2hPoints"] += win_points
            elif hs < as_:
                h2h_stats[away]["h2hPoints"] += win_points
            else:
                h2h_stats[home]["h2hPoints"] += draw_points
                h2h_stats[away]["h2hPoints"] += draw_points

        for team in cluster_teams:
            h2h_stats[team]["h2hGD"] = h2h_stats[team]["h2hGF"] - h2h_stats[team]["h2hGA"]

        cluster_df = df_group.loc[cluster_idx].copy()
        cluster_df = cluster_df.merge(
            pd.DataFrame(h2h_stats.values()),
            on="Team",
            how="left"
        )

        cluster_df = cluster_df.sort_values(
            by=[
                "h2hPoints",
                "h2hGD",
                "h2hGF",
                "GD",
                "GF",
                "Team",
            ],
            ascending=[False, False, False, False, False, True]
        ).reset_index(drop=True)

        for i, idx in enumerate(cluster_idx):
            df_group.loc[idx] = cluster_df.loc[i, df_group.columns]

    df_group = df_group.sort_values(
        by=["Points", "GD", "GF", "Team"],
        ascending=[False, False, False, True]
    ).reset_index(drop=True)

    return df_group
