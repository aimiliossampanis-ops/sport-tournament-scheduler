# core/constants.py

# Score caps for points-based sports
SCORE_CAPS = {
    "Basketball": 120,
    "Basketball 3x3": 25,
    "Football 7v7": 21,
    "Custom / Other": 50,
}

# Scoring mode per sport
SPORT_SCORING_MODE = {
    "Basketball": "points",
    "Basketball 3x3": "points",
    "Football 7v7": "points",
    "Tennis": "sets",
    "Badminton": "sets",
    "Volleyball": "sets",
    "Custom / Other": "points",
}

# Points for win/draw/loss & whether draws are allowed
POINT_SYSTEMS = {
    "Basketball":       {"win": 2, "draw": 0, "loss": 1, "allow_draw": False},
    "Basketball 3x3":   {"win": 2, "draw": 0, "loss": 1, "allow_draw": False},
    "Football 7v7":     {"win": 3, "draw": 1, "loss": 0, "allow_draw": True},
    "Tennis":           {"win": 1, "draw": 0, "loss": 0, "allow_draw": False},
    "Badminton":        {"win": 1, "draw": 0, "loss": 0, "allow_draw": False},
    # Volleyball is special: 3–0/3–1 -> 3 points; 3–2 -> 2+1 points
    "Volleyball":       {"win": 2, "draw": 0, "loss": 0, "allow_draw": False},
    "Custom / Other":   {"win": 3, "draw": 1, "loss": 0, "allow_draw": True},
}

# Available tiebreak options
TIEBREAK_OPTIONS = [
    "Goal Difference",
    "Head-to-Head then Goal Difference"
]
