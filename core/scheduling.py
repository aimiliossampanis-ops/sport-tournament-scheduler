# core/scheduling.py

from datetime import datetime, date, time, timedelta
import pandas as pd

def split_teams_into_groups(teams, num_groups, seeded_teams=None):
    """
    Distribute teams into num_groups.
    If seeded_teams is provided, they are placed first, spread across groups.
    """
    if num_groups == 1:
        return [teams[:]]

    groups = [[] for _ in range(num_groups)]

    seeded_teams = seeded_teams or []
    seen = set()
    valid_seeded = []
    for t in seeded_teams:
        if t in teams and t not in seen:
            valid_seeded.append(t)
            seen.add(t)

    non_seeded = [t for t in teams if t not in seen]

    # 1) Place seeded teams, round-robin across groups
    for idx, team in enumerate(valid_seeded):
        group_index = idx % num_groups
        groups[group_index].append(team)

    # 2) Fill with non-seeded teams, round-robin
    start_index = 0
    for idx, team in enumerate(non_seeded):
        group_index = (start_index + idx) % num_groups
        groups[group_index].append(team)

    return groups


def generate_round_robin_fixtures(teams):
    """
    Standard round-robin (circle method).
    Returns a list of rounds; each round is list of (home, away) tuples.
    """
    num_teams = len(teams)

    if num_teams % 2 == 1:
        teams = teams + ["BYE"]
        num_teams += 1

    num_rounds = num_teams - 1
    half = num_teams // 2

    team_list = list(teams)
    rounds = []

    for _ in range(num_rounds):
        round_matches = []
        for i in range(half):
            home = team_list[i]
            away = team_list[num_teams - 1 - i]
            if home != "BYE" and away != "BYE":
                round_matches.append((home, away))
        rounds.append(round_matches)

        fixed = team_list[0]
        rest = team_list[1:]
        rest = [rest[-1]] + rest[:-1]
        team_list = [fixed] + rest

    return rounds


def next_slot_within_window(current_dt, match_duration_minutes, break_minutes,
                            day_start_time, day_end_time):
    """
    Given a current datetime, compute the next match's start within the daily window.
    If the next start goes beyond the daily end time, roll to the next day at day_start_time.
    """
    delta_minutes = match_duration_minutes + break_minutes
    next_dt = current_dt + timedelta(minutes=delta_minutes)

    next_date = next_dt.date()
    next_time = next_dt.time()

    if next_time < day_start_time:
        return datetime.combine(next_date, day_start_time)

    if next_time > day_end_time:
        next_date = next_date + timedelta(days=1)
        return datetime.combine(next_date, day_start_time)

    return next_dt


def schedule_all_matches(matches, first_match_time, num_courts,
                         match_duration_minutes=40,
                         break_between_matches_minutes=10,
                         day_start_time=None,
                         day_end_time=None):
    """
    Schedule group-stage matches across multiple courts within a daily time window.
    """
    if day_start_time is None:
        day_start_time = first_match_time.time()
    if day_end_time is None:
        day_end_time = (datetime.combine(date.today(), day_start_time)
                        + timedelta(hours=14)).time()

    if first_match_time.time() < day_start_time:
        first_match_time = datetime.combine(first_match_time.date(), day_start_time)
    if first_match_time.time() > day_end_time:
        first_match_time = datetime.combine(first_match_time.date() + timedelta(days=1),
                                            day_start_time)

    current_time = first_match_time
    court_index = 0

    scheduled = []
    for m in matches:
        court_name = f"Court {court_index + 1}"

        scheduled.append({
            **m,
            "MatchDateTime": current_time,
            "Court": court_name,
        })

        court_index += 1
        if court_index >= num_courts:
            court_index = 0
            current_time = next_slot_within_window(
                current_time,
                match_duration_minutes,
                break_between_matches_minutes,
                day_start_time,
                day_end_time
            )

    return scheduled


def build_knockout_structure(num_groups, include_third_place):
    """
    Build logical KO structure with placeholders (A1, Winner SF1, etc.).
    """
    matches = []

    if num_groups in (1, 2):
        if num_groups == 1:
            pairs = [("A1", "A4"), ("A2", "A3")]
        else:
            pairs = [("A1", "B2"), ("B1", "A2")]

        for idx, (home, away) in enumerate(pairs, start=1):
            matches.append({
                "StageOrder": 1,
                "KORound": "Semifinal",
                "Home": home,
                "Away": away,
                "MatchId": f"SF{idx}",
            })

        matches.append({
            "StageOrder": 2,
            "KORound": "Final",
            "Home": "Winner SF1",
            "Away": "Winner SF2",
            "MatchId": "F1",
        })

        if include_third_place:
            matches.append({
                "StageOrder": 2,
                "KORound": "3rd Place",
                "Home": "Loser SF1",
                "Away": "Loser SF2",
                "MatchId": "3P1",
            })

    elif num_groups == 4:
        qf_pairs = [("A1", "B2"), ("B1", "A2"), ("C1", "D2"), ("D1", "C2")]
        for idx, (home, away) in enumerate(qf_pairs, start=1):
            matches.append({
                "StageOrder": 1,
                "KORound": "Quarterfinal",
                "Home": home,
                "Away": away,
                "MatchId": f"QF{idx}",
            })

        matches.append({
            "StageOrder": 2,
            "KORound": "Semifinal",
            "Home": "Winner QF1",
            "Away": "Winner QF3",
            "MatchId": "SF1",
        })
        matches.append({
            "StageOrder": 2,
            "KORound": "Semifinal",
            "Home": "Winner QF2",
            "Away": "Winner QF4",
            "MatchId": "SF2",
        })

        matches.append({
            "StageOrder": 3,
            "KORound": "Final",
            "Home": "Winner SF1",
            "Away": "Winner SF2",
            "MatchId": "F1",
        })

        if include_third_place:
            matches.append({
                "StageOrder": 3,
                "KORound": "3rd Place",
                "Home": "Loser SF1",
                "Away": "Loser SF2",
                "MatchId": "3P1",
            })

    elif num_groups == 8:
        r16_pairs = [
            ("A1", "B2"), ("B1", "A2"),
            ("C1", "D2"), ("D1", "C2"),
            ("E1", "F2"), ("F1", "E2"),
            ("G1", "H2"), ("H1", "G2"),
        ]
        for idx, (home, away) in enumerate(r16_pairs, start=1):
            matches.append({
                "StageOrder": 1,
                "KORound": "Round of 16",
                "Home": home,
                "Away": away,
                "MatchId": f"R16-{idx}",
            })

        matches.append({
            "StageOrder": 2,
            "KORound": "Quarterfinal",
            "Home": "Winner R16-1",
            "Away": "Winner R16-3",
            "MatchId": "QF1",
        })
        matches.append({
            "StageOrder": 2,
            "KORound": "Quarterfinal",
            "Home": "Winner R16-2",
            "Away": "Winner R16-4",
            "MatchId": "QF2",
        })
        matches.append({
            "StageOrder": 2,
            "KORound": "Quarterfinal",
            "Home": "Winner R16-5",
            "Away": "Winner R16-7",
            "MatchId": "QF3",
        })
        matches.append({
            "StageOrder": 2,
            "KORound": "Quarterfinal",
            "Home": "Winner R16-6",
            "Away": "Winner R16-8",
            "MatchId": "QF4",
        })

        matches.append({
            "StageOrder": 3,
            "KORound": "Semifinal",
            "Home": "Winner QF1",
            "Away": "Winner QF3",
            "MatchId": "SF1",
        })
        matches.append({
            "StageOrder": 3,
            "KORound": "Semifinal",
            "Home": "Winner QF2",
            "Away": "Winner QF4",
            "MatchId": "SF2",
        })

        matches.append({
            "StageOrder": 4,
            "KORound": "Final",
            "Home": "Winner SF1",
            "Away": "Winner SF2",
            "MatchId": "F1",
        })

        if include_third_place:
            matches.append({
                "StageOrder": 4,
                "KORound": "3rd Place",
                "Home": "Loser SF1",
                "Away": "Loser SF2",
                "MatchId": "3P1",
            })

    return matches


def schedule_knockout(matches, first_match_time, num_courts,
                      match_duration_minutes=40,
                      break_between_matches_minutes=10,
                      day_start_time=None,
                      day_end_time=None):
    """
    Schedule knockout matches across multiple courts within a daily time window.
    (Final & 3rd-place can be handled separately by the caller.)
    """
    if day_start_time is None:
        day_start_time = first_match_time.time()
    if day_end_time is None:
        day_end_time = (datetime.combine(date.today(), day_start_time)
                        + timedelta(hours=14)).time()

    if first_match_time.time() < day_start_time:
        first_match_time = datetime.combine(first_match_time.date(), day_start_time)
    if first_match_time.time() > day_end_time:
        first_match_time = datetime.combine(first_match_time.date() + timedelta(days=1),
                                            day_start_time)

    matches_sorted = sorted(matches, key=lambda m: m["StageOrder"])

    current_time = first_match_time
    court_index = 0
    scheduled = []

    for m in matches_sorted:
        court_name = f"Court {court_index + 1}"
        d = dict(m)
        d["MatchDateTime"] = current_time
        d["Court"] = court_name
        scheduled.append(d)

        court_index += 1
        if court_index >= num_courts:
            court_index = 0
            current_time = next_slot_within_window(
                current_time,
                match_duration_minutes,
                break_between_matches_minutes,
                day_start_time,
                day_end_time
            )

    return scheduled


def build_fixtures(
    tournament_name,
    start_date_value,
    day_start_time,
    day_end_time,
    num_groups,
    num_courts,
    teams,
    match_duration,
    break_between,
    seeded_teams,
    generate_knockout,
    include_third_place,
    preset_team_groups=None,
):
    """
    Orchestrates group stage + optional knockout.
    Returns a pandas DataFrame with all fixtures (group + knockout).

    If preset_team_groups is provided (list of lists of teams per group),
    it overrides the automatic split logic.
    """
    first_match_datetime = datetime.combine(start_date_value, day_start_time)

    # GROUP STAGE TEAM GROUPING
    if preset_team_groups is not None:
        team_groups = preset_team_groups
    else:
        team_groups = split_teams_into_groups(teams, num_groups, seeded_teams)

    unscheduled_group = []
    for i, group_teams in enumerate(team_groups):
        group_name = chr(ord("A") + i)
        rounds = generate_round_robin_fixtures(group_teams)
        for round_index, round_matches in enumerate(rounds, start=1):
            for home, away in round_matches:
                unscheduled_group.append({
                    "Group": group_name,
                    "Round": round_index,
                    "Home": home,
                    "Away": away,
                })

    scheduled_group = schedule_all_matches(
        unscheduled_group,
        first_match_time=first_match_datetime,
        num_courts=num_courts,
        match_duration_minutes=match_duration,
        break_between_matches_minutes=break_between,
        day_start_time=day_start_time,
        day_end_time=day_end_time,
    )

    rows = []
    for m in scheduled_group:
        dt = m["MatchDateTime"]
        rows.append({
            "Stage": "Group",
            "KORound": "",
            "MatchId": "",
            "Tournament": tournament_name,
            "Group": m["Group"],
            "Round": m["Round"],
            "Date": dt.strftime("%d/%m/%Y"),
            "Time": dt.strftime("%H:%M"),
            "Match DateTime": dt,
            "Court": m["Court"],
            "Home": m["Home"],
            "Away": m["Away"],
        })

    # KNOCKOUT STAGE
    if generate_knockout:
        last_dt = max(m["MatchDateTime"] for m in scheduled_group)
        ko_start_date = last_dt.date() + timedelta(days=1)
        ko_start = datetime.combine(ko_start_date, day_start_time)

        ko_struct = build_knockout_structure(num_groups, include_third_place)

        if ko_struct:
            early_matches = [m for m in ko_struct if m.get("KORound") not in ("Final", "3rd Place")]
            third_matches = [m for m in ko_struct if m.get("KORound") == "3rd Place"]
            final_matches = [m for m in ko_struct if m.get("KORound") == "Final"]

            scheduled_ko = []

            if early_matches:
                scheduled_ko = schedule_knockout(
                    early_matches,
                    first_match_time=ko_start,
                    num_courts=num_courts,
                    match_duration_minutes=match_duration,
                    break_between_matches_minutes=break_between,
                    day_start_time=day_start_time,
                    day_end_time=day_end_time,
                )

            if scheduled_ko:
                current_last_dt = max(m["MatchDateTime"] for m in scheduled_ko)
            else:
                current_last_dt = ko_start

            if third_matches:
                third = third_matches[0].copy()
                if scheduled_ko:
                    from_dt = current_last_dt
                else:
                    from_dt = ko_start
                third_start = next_slot_within_window(
                    from_dt,
                    match_duration,
                    break_between,
                    day_start_time,
                    day_end_time
                )
                third["MatchDateTime"] = third_start
                third["Court"] = "Court 1"
                scheduled_ko.append(third)
                current_last_dt = third_start

            if final_matches:
                final = final_matches[0].copy()
                if scheduled_ko or third_matches:
                    from_dt = current_last_dt
                else:
                    from_dt = ko_start
                final_start = next_slot_within_window(
                    from_dt,
                    match_duration,
                    break_between,
                    day_start_time,
                    day_end_time
                )
                final["MatchDateTime"] = final_start
                final["Court"] = "Court 1"
                scheduled_ko.append(final)

            for m in scheduled_ko:
                dt = m["MatchDateTime"]
                rows.append({
                    "Stage": "Knockout",
                    "KORound": m.get("KORound", ""),
                    "MatchId": m.get("MatchId", ""),
                    "Tournament": tournament_name,
                    "Group": "KO",
                    "Round": m["StageOrder"],
                    "Date": dt.strftime("%d/%m/%Y"),
                    "Time": dt.strftime("%H:%M"),
                    "Match DateTime": dt,
                    "Court": m["Court"],
                    "Home": m["Home"],
                    "Away": m["Away"],
                })

    df = pd.DataFrame(rows)
    df = df.sort_values(by=["Match DateTime", "Stage"]).reset_index(drop=True)

    # Ensure helper columns exist
    for col, default in [
        ("HomeScore", pd.NA),
        ("AwayScore", pd.NA),
        ("HomeSets", pd.NA),
        ("AwaySets", pd.NA),
        ("SetDetails", ""),
        ("HomeCode", pd.NA),
        ("AwayCode", pd.NA),
    ]:
        if col not in df.columns:
            df[col] = default

    ko_mask = df["Stage"] == "Knockout"
    df.loc[ko_mask, "HomeCode"] = df.loc[ko_mask, "Home"]
    df.loc[ko_mask, "AwayCode"] = df.loc[ko_mask, "Away"]

    return df
