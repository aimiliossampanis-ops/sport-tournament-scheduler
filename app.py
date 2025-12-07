import streamlit as st
import pandas as pd
from datetime import datetime, date, time, timedelta
from io import BytesIO
import json
import base64

from openpyxl.drawing.image import Image as XLImage  # for logo in Excel

# ---- SIMPLE ADMIN AUTH (change this) ----
ADMIN_PASSWORD = "admin"  # TODO: change to your real password


# ---- IMPORTS FROM core/ ----
from core.constants import (
    SCORE_CAPS,
    SPORT_SCORING_MODE,
    POINT_SYSTEMS,
    TIEBREAK_OPTIONS,
)
from core.scheduling import (
    split_teams_into_groups,
    generate_round_robin_fixtures,
    next_slot_within_window,
    schedule_all_matches,
    build_knockout_structure,
    schedule_knockout,
    build_fixtures,
)
from core.standings import compute_standings
from core.knockout import resolve_knockout_bracket


# -------------------------
# Excel & bracket HTML (with logo and tournament header)
# -------------------------

def create_excel_file(df, standings_by_group, tournament_name, category_name, logo_bytes=None):
    """
    Excel:
      - All Fixtures
      - Group Stage
      - Group A/B/... sheets
      - Knockout
      - Standings Group X
      - Tournament header row on each sheet
      - Logo on all sheets (under header)
    """
    df_export = df.drop(columns=["Match DateTime", "Tournament", "HomeCode", "AwayCode"], errors="ignore")

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        # All fixtures
        df_export.to_excel(writer, index=False, sheet_name="All Fixtures")

        # Group stage
        group_df = df_export[df_export["Stage"] == "Group"]
        if not group_df.empty:
            group_df = group_df.sort_values(by=["Date", "Time"])
            group_df.to_excel(writer, index=False, sheet_name="Group Stage")
            for group in sorted(group_df["Group"].unique()):
                sheet_name = f"Group {group}"
                df_group = group_df[group_df["Group"] == group]
                df_group.to_excel(writer, index=False, sheet_name=sheet_name)

        # Knockout
        ko_df = df_export[df_export["Stage"] == "Knockout"]
        if not ko_df.empty:
            ko_df = ko_df.sort_values(by=["Date", "Time"])
            ko_df.to_excel(writer, index=False, sheet_name="Knockout")

        # Standings
        if standings_by_group:
            for group, df_stand in standings_by_group.items():
                sheet_name = f"Standings {group}"
                df_stand.to_excel(writer, index=False, sheet_name=sheet_name)

        # Add tournament header + logo on each sheet
        workbook = writer.book

        def make_header_text(base_sheet_name: str) -> str:
            # Tournament first, then category, then context, plus signature
            base = tournament_name
            if category_name:
                base = f"{tournament_name} – {category_name}"
            header = f"{base} – {base_sheet_name}"
            return f"{header} | Made by Sampanis Sport Consulting"

        for sheet_name in workbook.sheetnames:
            ws = workbook[sheet_name]
            max_col = ws.max_column
            if max_col < 1:
                continue
            # Insert header row above column headers
            ws.insert_rows(1)
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
            ws.cell(row=1, column=1).value = make_header_text(sheet_name)

        if logo_bytes is not None:
            for sheet_name in workbook.sheetnames:
                ws = workbook[sheet_name]
                img_stream = BytesIO(logo_bytes)
                img = XLImage(img_stream)
                # Place logo just under the header (row 2)
                img.anchor = "A2"
                ws.add_image(img)

    output.seek(0)
    return output


def create_bracket_html(ko_df, tournament_name, category_name, logo_bytes=None):
    if ko_df.empty:
        return None

    stage_order = ["Round of 16", "Quarterfinal", "Semifinal", "Final"]
    stages_present = [s for s in stage_order if s in ko_df["KORound"].unique()]
    has_3p = "3rd Place" in ko_df["KORound"].unique()
    if has_3p:
        stages_present.append("3rd Place")

    logo_html = ""
    if logo_bytes is not None:
        b64 = base64.b64encode(logo_bytes).decode("utf-8")
        logo_html = (
            f'<img src="data:image/png;base64,{b64}" '
            f'style="max-height:80px; display:block; margin:0 auto 10px auto;" />'
        )

    # Tournament first, then category
    full_title = tournament_name
    if category_name:
        full_title = f"{tournament_name} – {category_name}"

    html = [
        "<!DOCTYPE html>",
        "<html>",
        "<head>",
        '<meta charset="utf-8" />',
        f"<title>{full_title} - Knockout Bracket</title>",
        "<style>",
        "body { font-family: Arial, sans-serif; background: #f4f4f4; padding: 20px; }",
        ".bracket-title { text-align: center; font-size: 24px; margin-bottom: 10px; }",
        ".bracket-sub { text-align: center; font-size: 13px; color: #555; margin-bottom: 24px; }",
        ".bracket { display: flex; gap: 20px; justify-content: center; }",
        ".stage-column { background: #ffffff; border-radius: 10px; padding: 10px; min-width: 180px; "
        "box-shadow: 0 2px 6px rgba(0,0,0,0.1); }",
        ".stage-title { text-align: center; font-weight: bold; margin-bottom: 10px; }",
        ".match-card { border: 1px solid #ddd; border-radius: 8px; padding: 8px; margin-bottom: 10px; "
        "background:#fafafa; }",
        ".match-id { font-size: 12px; color: #999; text-align: right; }",
        ".teams { font-size: 14px; margin: 4px 0; }",
        ".meta { font-size: 11px; color: #555; }",
        ".footer { text-align:center; font-size:11px; color:#9ca3af; margin-top:28px; }",
        "</style>",
        "</head>",
        "<body>",
        logo_html,
        f'<div class="bracket-title">{full_title} - Knockout Bracket</div>',
        '<div class="bracket-sub">Automatically generated bracket view · Made by Sampanis Sport Consulting</div>',
        '<div class="bracket">',
    ]

    for stage in stages_present:
        stage_df = ko_df[ko_df["KORound"] == stage].sort_values("Match DateTime")
        if stage_df.empty:
            continue

        html.append('<div class="stage-column">')
        html.append(f'<div class="stage-title">{stage}</div>')

        for _, row in stage_df.iterrows():
            match_id = row.get("MatchId", "")
            home = row["Home"]
            away = row["Away"]
            date_str = row["Date"]
            time_str = row["Time"]
            court = row["Court"]

            html.append('<div class="match-card">')
            if match_id:
                html.append(f'<div class="match-id">{match_id}</div>')
            html.append(f'<div class="teams">{home} vs {away}</div>')
            html.append(f'<div class="meta">{date_str} • {time_str} • {court}</div>')
            html.append("</div>")

        html.append("</div>")

    html.append("</div>")
    html.append('<div class="footer">Made by Sampanis Sport Consulting</div>')
    html.append("</body>")
    html.append("</html>")
    data = "\n".join(html).encode("utf-8")
    return data


# -------------------------
# Sport presets
# -------------------------

def apply_sport_preset(preset: str):
    if "match_duration" not in st.session_state:
        st.session_state["match_duration"] = 40
    if "break_between" not in st.session_state:
        st.session_state["break_between"] = 10
    if "num_courts" not in st.session_state:
        st.session_state["num_courts"] = 1
    if "generate_knockout" not in st.session_state:
        st.session_state["generate_knockout"] = False

    last = st.session_state.get("last_preset", None)
    if preset == last:
        return

    if preset == "Basketball":
        st.session_state["match_duration"] = 40
        st.session_state["break_between"] = 10
        st.session_state["num_courts"] = 2
        st.session_state["generate_knockout"] = True
    elif preset == "Basketball 3x3":
        st.session_state["match_duration"] = 20
        st.session_state["break_between"] = 10
        st.session_state["num_courts"] = 2
        st.session_state["generate_knockout"] = True
    elif preset == "Football 7v7":
        st.session_state["match_duration"] = 30
        st.session_state["break_between"] = 5
        st.session_state["num_courts"] = 1
        st.session_state["generate_knockout"] = False
    elif preset == "Tennis":
        st.session_state["match_duration"] = 45
        st.session_state["break_between"] = 5
        st.session_state["num_courts"] = 4
        st.session_state["generate_knockout"] = False
    elif preset == "Badminton":
        st.session_state["match_duration"] = 10
        st.session_state["break_between"] = 2
        st.session_state["num_courts"] = 6
        st.session_state["generate_knockout"] = False
    elif preset == "Volleyball":
        st.session_state["match_duration"] = 60
        st.session_state["break_between"] = 10
        st.session_state["num_courts"] = 2
        st.session_state["generate_knockout"] = True

    st.session_state["last_preset"] = preset


# -------------------------
# Category helpers
# -------------------------

def ensure_categories():
    if "categories" not in st.session_state:
        st.session_state["categories"] = {}
    return st.session_state["categories"]


def get_active_category():
    cats = ensure_categories()
    active = st.session_state.get("active_category")
    if not cats:
        return None, None
    if active not in cats:
        active = sorted(cats.keys())[0]
        st.session_state["active_category"] = active
    return active, cats[active]


def set_category_config(name, config):
    cats = ensure_categories()
    cats[name] = config
    st.session_state["categories"] = cats


# -------------------------
# Streamlit UI
# -------------------------

def main():
    st.set_page_config(
        page_title="Sport Tournament Scheduler",
        page_icon="🏆",
        layout="wide"
    )

    # Global CSS for stronger visual look + dashboard font colours
    st.markdown(
        """
        <style>
        :root {
            --primary: #2563eb;
            --primary-soft: #eff6ff;
            --accent: #22c55e;
            --slate-900: #0f172a;
            --slate-700: #334155;
            --slate-100: #e2e8f0;
            --radius-lg: 1rem;
        }
        body {
            background: radial-gradient(circle at top left, #e0f2fe 0%, #eef2ff 45%, #f9fafb 100%);
        }
        [data-testid="stAppViewContainer"] {
            background: transparent;
        }
        .block-container {
            padding-top: 1.5rem;
            padding-bottom: 2rem;
            max-width: 1200px;
            margin: auto;
        }
        .stMetric {
            border-radius: 0.9rem !important;
            padding: 0.5rem !important;
            background: white !important;
            border: 1px solid rgba(148, 163, 184, 0.35) !important;
            box-shadow: 0 6px 18px rgba(15, 23, 42, 0.08) !important;
        }
        [data-testid="stMetricLabel"] {
            color: #6b7280 !important;
            font-weight: 500 !important;
        }
        [data-testid="stMetricValue"] {
            color: #0f172a !important;
            font-size: 1.35rem !important;
            font-weight: 650 !important;
        }
        .stDataFrame {
            border-radius: 0.9rem !important;
            overflow: hidden !important;
            box-shadow: 0 4px 12px rgba(15, 23, 42, 0.06);
        }
        h2, h3 {
            margin-top: 1.5rem;
            margin-bottom: 0.5rem;
            color: #0f172a;
        }
        /* Tabs */
        .stTabs [data-baseweb="tab-list"] {
            gap: 0.5rem;
        }
        .stTabs [data-baseweb="tab"] {
            padding: 0.35rem 0.9rem;
            border-radius: 999px;
            background-color: rgba(15, 23, 42, 0.03);
            color: #475569;
            font-weight: 500;
            border: 1px solid transparent;
        }
        .stTabs [data-baseweb="tab"] span {
            font-size: 0.9rem;
        }
        .stTabs [aria-selected="true"] {
            background-color: var(--primary) !important;
            color: #ffffff !important;
            border-color: rgba(37, 99, 235, 0.7) !important;
        }
        /* Buttons */
        .stButton>button, .stDownloadButton>button {
            border-radius: 999px !important;
            padding: 0.4rem 1.6rem !important;
            font-weight: 600 !important;
            border: 1px solid rgba(148, 163, 184, 0.6) !important;
            box-shadow: 0 4px 10px rgba(15, 23, 42, 0.12) !important;
        }
        .stButton>button:hover:enabled, .stDownloadButton>button:hover:enabled {
            box-shadow: 0 8px 20px rgba(15, 23, 42, 0.18) !important;
        }
        .stButton>button:disabled {
            opacity: 0.5 !important;
            cursor: not-allowed !important;
            box-shadow: none !important;
        }
        /* Hero card */
        .hero-card {
            padding: 1rem 1.25rem;
            border-radius: 1.25rem;
            background: linear-gradient(135deg, #1d4ed8, #22c55e);
            color: #f9fafb;
            margin: 0.5rem 0 1rem 0;
            box-shadow: 0 14px 35px rgba(15, 23, 42, 0.45);
        }
        .hero-title {
            font-size: 1.3rem;
            font-weight: 650;
        }
        .hero-subtitle {
            font-size: 0.9rem;
            opacity: 0.9;
        }
        .hero-badges {
            display:flex;
            gap:0.4rem;
            flex-wrap:wrap;
        }
        .hero-pill {
            font-size:0.78rem;
            padding:0.3rem 0.7rem;
            border-radius:999px;
            border:1px solid rgba(241,245,249,0.9);
            background:rgba(15,23,42,0.14);
            backdrop-filter: blur(4px);
        }
        .hero-pill--secondary {
            background:rgba(15,23,42,0.08);
        }
        .hero-pill--mode-admin {
            background:rgba(22,163,74,0.18);
            border-color:rgba(22,163,74,0.9);
        }
        .hero-pill--mode-viewer {
            background:rgba(15,23,42,0.09);
            border-color:rgba(148,163,184,0.8);
        }
        /* Winner cards */
        .winner-card {
            margin-top:0.5rem;
            margin-bottom:0.75rem;
            padding:0.75rem 1rem;
            border-radius:1rem;
            border:1px solid transparent;
            box-shadow:0 8px 20px rgba(15,23,42,0.1);
        }
        .winner-card--gold {
            background:#fef3c7;
            border-color:#facc15;
        }
        .winner-card--green {
            background:#dcfce7;
            border-color:#22c55e;
        }
        .winner-title {
            font-size:0.85rem;
            text-transform:uppercase;
            letter-spacing:0.08em;
            color:#92400e;
            margin-bottom:0.15rem;
        }
        .winner-name {
            font-size:1rem;
            font-weight:650;
            color:#78350f;
        }
        .winner-sub {
            font-size:0.85rem;
            color:#4b5563;
        }
        .winner-title--green {
            color:#166534;
        }
        .winner-name--green {
            color:#14532d;
        }
        .soft-caption {
            font-size:0.8rem;
            color:#64748b;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    # Initialise admin state
    if "is_admin" not in st.session_state:
        st.session_state["is_admin"] = False
    admin_mode = st.session_state["is_admin"]

    # Admin access in sidebar
    with st.sidebar:
        st.markdown("### Admin access")
        if not admin_mode:
            pwd = st.text_input("Admin password", type="password")
            unlock_btn = st.button("Unlock admin")
            if unlock_btn:
                if pwd == ADMIN_PASSWORD:
                    st.session_state["is_admin"] = True
                    st.success("Admin mode enabled for this session.")
                else:
                    st.error("Incorrect password.")
            st.caption("In viewer mode you can see everything, but cannot change data.")
        else:
            st.success("Admin mode active")
            if st.button("Lock admin"):
                st.session_state["is_admin"] = False

    st.title("🏆 Sport Tournament Scheduler")
    st.caption("Made by Sampanis Sport Consulting")

    st.write(
        "Multi-category tournament engine: fixtures, daily playing window, "
        "seeding with manual group assignment, sport-specific scoring, "
        "standings with tie-breakers, knockout bracket, branding, and save/load."
    )

    ensure_categories()

    # Global tournament name (FIRST input)
    if "tournament_name_global" not in st.session_state:
        st.session_state["tournament_name_global"] = "My Tournament"

    tournament_name_global = st.text_input(
        "Tournament name",
        value=st.session_state["tournament_name_global"],
    )
    st.session_state["tournament_name_global"] = tournament_name_global

    # Global sport selection (with small logos)
    st.markdown("### Sport")
    sport_display = {
        "Basketball": "🏀 Basketball",
        "Basketball 3x3": "🏀 3x3 Basketball",
        "Football 7v7": "⚽ Football 7v7",
        "Tennis": "🎾 Tennis",
        "Badminton": "🏸 Badminton",
        "Volleyball": "🏐 Volleyball",
        "Custom / Other": "✨ Custom / Other",
    }
    global_default = st.session_state.get("sport_preset_global", "Custom / Other")
    global_sport = st.radio(
        "Select sport (used as default preset; you can override per category):",
        options=list(sport_display.keys()),
        index=list(sport_display.keys()).index(global_default),
        format_func=lambda k: sport_display[k],
        horizontal=True,
    )
    st.session_state["sport_preset_global"] = global_sport

    st.markdown("---")

    # LOAD SAVED EVENT (admin only)
    st.markdown("#### Load saved event (all categories)")
    loaded_file = st.file_uploader(
        "Load saved event (.json)",
        type=["json"],
        help="Loads categories, fixtures, scores, and logo from a previous event.",
        disabled=not admin_mode,
    )
    if loaded_file is not None and admin_mode:
        try:
            # handle BOM if present
            content = loaded_file.read().decode("utf-8-sig")
            data = json.loads(content)

            logo_b64 = data.get("logo_b64")
            if logo_b64:
                st.session_state["logo_bytes"] = base64.b64decode(logo_b64)

            cats_data = data.get("categories")
            categories = {}

            if cats_data:
                for cat_name, cfg in cats_data.items():
                    meta = cfg.get("meta", {})
                    teams = cfg.get("teams", [])
                    seeds = cfg.get("seeds", [])
                    fixtures_records = cfg.get("fixtures", [])
                    if fixtures_records:
                        df_loaded = pd.DataFrame(fixtures_records)
                        if "Match DateTime" in df_loaded.columns:
                            df_loaded["Match DateTime"] = pd.to_datetime(
                                df_loaded["Match DateTime"], errors="coerce"
                            )
                    else:
                        df_loaded = pd.DataFrame()
                    categories[cat_name] = {
                        "meta": meta,
                        "teams": teams,
                        "seeds": seeds,
                        "fixtures": df_loaded
                    }
            else:
                meta = data.get("meta", {})
                teams = data.get("teams", [])
                seeds = data.get("seeds", [])
                fixtures_records = data.get("fixtures", [])
                cat_name = meta.get("category_name", "Category 1")
                if fixtures_records:
                    df_loaded = pd.DataFrame(fixtures_records)
                    if "Match DateTime" in df_loaded.columns:
                        df_loaded["Match DateTime"] = pd.to_datetime(
                            df_loaded["Match DateTime"], errors="coerce"
                        )
                else:
                    df_loaded = pd.DataFrame()
                categories[cat_name] = {
                    "meta": meta,
                    "teams": teams,
                    "seeds": seeds,
                    "fixtures": df_loaded
                }

            st.session_state["categories"] = categories
            if categories:
                st.session_state["active_category"] = sorted(categories.keys())[0]
                # Set global tournament name and sport from first category meta if present
                first_meta = list(categories.values())[0].get("meta", {})
                tn = first_meta.get("tournament_name")
                if tn:
                    st.session_state["tournament_name_global"] = tn
                sp = first_meta.get("sport_preset")
                if sp:
                    st.session_state["sport_preset_global"] = sp

            st.success("Event loaded successfully with categories.")
        except Exception as e:
            st.error(f"Error loading event: {e}")
    elif not admin_mode:
        st.caption("Admin login required to load or overwrite events.")

    st.markdown("---")

    # CATEGORY MANAGEMENT
    st.subheader("Categories")
    cats = ensure_categories()

    col_cat1, col_cat2 = st.columns([2, 1])
    with col_cat1:
        new_cat_name = st.text_input(
            "New category",
            placeholder="e.g. U12 Boys, U14 Girls",
            disabled=not admin_mode,
        )
    with col_cat2:
        if st.button("Add category", disabled=not admin_mode):
            if not new_cat_name.strip():
                st.warning("Please enter a category name.")
            elif new_cat_name in cats:
                st.warning("This category already exists.")
            elif len(cats) >= 8:
                st.warning("Maximum of 8 categories reached.")
            else:
                set_category_config(new_cat_name, {
                    "meta": {},
                    "teams": [],
                    "seeds": [],
                    "fixtures": pd.DataFrame()
                })
                st.session_state["active_category"] = new_cat_name
                st.success(f"Category '{new_cat_name}' added.")

    if cats:
        active_name_default = st.session_state.get("active_category", sorted(cats.keys())[0])
        active_name = st.selectbox(
            "Active category",
            options=sorted(cats.keys()),
            index=sorted(cats.keys()).index(active_name_default)
        )
        st.session_state["active_category"] = active_name

        # ---- Clone category button (admin only) ----
        if st.button("Clone active category", disabled=not admin_mode):
            src_name = st.session_state.get("active_category")
            cats_local = ensure_categories()
            if not src_name or src_name not in cats_local:
                st.warning("No active category to clone.")
            else:
                base_name = src_name
                i = 2
                new_name = f"{base_name} ({i})"
                while new_name in cats_local:
                    i += 1
                    new_name = f"{base_name} ({i})"
                src_cfg = cats_local[src_name]
                new_meta = dict(src_cfg.get("meta", {}))
                new_meta["category_name"] = new_name
                new_teams = list(src_cfg.get("teams", []))
                new_seeds = list(src_cfg.get("seeds", []))
                fixtures = src_cfg.get("fixtures", pd.DataFrame())
                new_fixtures = fixtures.copy() if isinstance(fixtures, pd.DataFrame) else pd.DataFrame()
                set_category_config(new_name, {
                    "meta": new_meta,
                    "teams": new_teams,
                    "seeds": new_seeds,
                    "fixtures": new_fixtures,
                })
                st.session_state["active_category"] = new_name
                st.success(f"Category cloned as '{new_name}'.")
    else:
        st.info("No categories yet. Add one to start.")
        return

    active_name, active_cfg = get_active_category()
    if active_cfg is None:
        st.info("No active category.")
        return

    meta = active_cfg.get("meta", {})
    teams_saved = active_cfg.get("teams", [])
    seeds_saved = active_cfg.get("seeds", [])
    df_fixtures = active_cfg.get("fixtures", pd.DataFrame())

    # HERO CARD – always visible
    tournament_name = st.session_state.get("tournament_name_global", "My Tournament")
    sport_label = meta.get("sport_preset", st.session_state.get("sport_preset_global", "Custom / Other"))
    start_date_meta = meta.get("start_date", "Not set")
    mode_label = "Admin" if admin_mode else "Viewer"
    mode_class = "hero-pill--mode-admin" if admin_mode else "hero-pill--mode-viewer"

    st.markdown(
        f"""
        <div class="hero-card">
            <div style="display:flex;flex-wrap:wrap;align-items:flex-start;justify-content:space-between;gap:0.85rem;">
                <div>
                    <div class="hero-title">
                        {tournament_name}
                    </div>
                    <div class="hero-subtitle" style="margin-top:0.2rem;">
                        Active category: <strong>{active_name}</strong> · Sport: <strong>{sport_label}</strong><br/>
                        <span style="font-size:0.8rem;opacity:0.9;">Made by Sampanis Sport Consulting</span>
                    </div>
                    <div class="hero-badges" style="margin-top:0.4rem;">
                        <span class="hero-pill">Start date: {start_date_meta}</span>
                        <span class="hero-pill hero-pill--secondary">Categories: {len(cats)}</span>
                        <span class="hero-pill {mode_class}">Mode: {mode_label}</span>
                    </div>
                </div>
                <div style="text-align:right;font-size:0.8rem;opacity:0.9;max-width:240px;">
                    <div>Designed for clubs & academies.</div>
                    <div>Build draws, control schedules, and export pro-level outputs.</div>
                </div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # LOGO
    st.subheader("Tournament logo")
    logo_file = st.file_uploader(
        "Upload logo (PNG or JPG)",
        type=["png", "jpg", "jpeg"],
        disabled=not admin_mode,
    )
    if logo_file is not None and admin_mode:
        st.session_state["logo_bytes"] = logo_file.read()
    logo_bytes = st.session_state.get("logo_bytes", None)
    if logo_bytes:
        st.image(logo_bytes, caption="Logo preview", width=160)

    st.markdown("---")

    # SIDEBAR SETTINGS (for active category)
    st.sidebar.header(f"Settings – {active_name}")

    tournament_name = st.session_state.get("tournament_name_global", "My Tournament")

    default_start_date = date.today()
    if "start_date" in meta:
        try:
            default_start_date = datetime.strptime(meta["start_date"], "%d/%m/%Y").date()
        except Exception:
            pass

    start_date_value = st.sidebar.date_input(
        "Start date",
        value=default_start_date
    )

    default_day_start = time(hour=9, minute=0)
    default_day_end = time(hour=21, minute=0)
    if "day_start_time" in meta:
        try:
            default_day_start = datetime.strptime(meta["day_start_time"], "%H:%M").time()
        except Exception:
            pass
    if "day_end_time" in meta:
        try:
            default_day_end = datetime.strptime(meta["day_end_time"], "%H:%M").time()
        except Exception:
            pass

    day_start_time = st.sidebar.time_input(
        "Daily playing start",
        value=default_day_start
    )
    day_end_time = st.sidebar.time_input(
        "Daily playing end",
        value=default_day_end
    )

    default_preset = meta.get("sport_preset", st.session_state.get("sport_preset_global", "Custom / Other"))
    preset_options = ["Custom / Other", "Basketball", "Basketball 3x3", "Football 7v7", "Tennis", "Badminton", "Volleyball"]
    sport_preset = st.sidebar.selectbox(
        "Sport preset (category)",
        options=preset_options,
        index=preset_options.index(default_preset) if default_preset in preset_options else 0,
        help="Defaults from global selection; can be overridden per category."
    )
    apply_sport_preset(sport_preset)
    scoring_mode = SPORT_SCORING_MODE.get(sport_preset, "points")

    num_groups = st.sidebar.selectbox(
        "Number of groups",
        options=[1, 2, 4, 8],
        index=[1, 2, 4, 8].index(meta.get("num_groups", 2))
        if meta.get("num_groups", 2) in [1, 2, 4, 8]
        else 1
    )

    num_courts = st.sidebar.number_input(
        "Number of courts",
        min_value=1,
        max_value=16,
        value=meta.get("num_courts", st.session_state.get("num_courts", 1)),
        step=1
    )

    match_duration = st.sidebar.number_input(
        "Match duration (minutes)",
        min_value=10,
        max_value=180,
        value=meta.get("match_duration", st.session_state.get("match_duration", 40)),
        step=5
    )

    break_between = st.sidebar.number_input(
        "Break between matches (minutes)",
        min_value=0,
        max_value=60,
        value=meta.get("break_between", st.session_state.get("break_between", 10)),
        step=5
    )

    st.sidebar.markdown("---")

    generate_knockout = st.sidebar.checkbox(
        "Add knockout stage",
        value=meta.get("generate_knockout", st.session_state.get("generate_knockout", False))
    )
    include_third_place = False
    if generate_knockout:
        include_third_place = st.sidebar.checkbox(
            "Include 3rd-place match",
            value=meta.get("include_third_place", True)
        )

    tiebreak_mode = st.sidebar.selectbox(
        "Tiebreak rule",
        options=TIEBREAK_OPTIONS,
        index=TIEBREAK_OPTIONS.index(meta.get("tiebreak_mode", "Goal Difference"))
        if meta.get("tiebreak_mode", "Goal Difference") in TIEBREAK_OPTIONS
        else 0
    )

    st.sidebar.caption(
        "Advanced:\n"
        "• Daily window limits play time (e.g. 09:00–21:00, then next day).\n"
        "• Tiebreaks: Goal Difference or Head-to-Head then GD."
    )

    # -------------------------
    # TABS
    # -------------------------
    tab_teams, tab_matches, tab_downloads = st.tabs(
        ["👥 Teams & Draw", "📅 Matches & Scores", "📥 Exports"]
    )

    # -------------------------
    # TEAMS & DRAW TAB
    # -------------------------
    with tab_teams:
        if not admin_mode:
            st.info("Admin-only area. Unlock admin from the sidebar to edit categories, teams and draws.")
            st.caption("You can still view fixtures and standings in the 'Matches & Scores' and 'Exports' tabs.")
        else:
            is_individual = sport_preset in ["Tennis", "Badminton"]
            entity_label = "Player" if is_individual else "Team"
            entity_plural = "Players" if is_individual else "Teams"
            entity_plural_lower = entity_plural.lower()

            st.subheader(f"{entity_plural} – {active_name}")
            st.caption(f"Select number of {entity_plural_lower} and enter one name per line.")

            # Number of teams/players
            default_num_teams = meta.get("num_teams", len(teams_saved) if teams_saved else 4)
            num_teams = st.number_input(
                f"Number of {entity_plural_lower}",
                min_value=2,
                max_value=64,
                value=default_num_teams,
                step=1
            )

            # Per-team text inputs with placeholders
            team_names_key = f"team_names_{active_name}"

            if team_names_key not in st.session_state:
                if teams_saved and len(teams_saved) == num_teams:
                    st.session_state[team_names_key] = teams_saved
                else:
                    base_names = list(teams_saved)
                    while len(base_names) < num_teams:
                        base_names.append(f"{entity_label} {len(base_names) + 1}")
                    st.session_state[team_names_key] = base_names[:num_teams]

            current_names = st.session_state[team_names_key]

            # Adjust list length if num_teams changed
            if len(current_names) < num_teams:
                current_names.extend(
                    [f"{entity_label} {i+1}" for i in range(len(current_names), num_teams)]
                )
            elif len(current_names) > num_teams:
                current_names = current_names[:num_teams]

            st.session_state[team_names_key] = current_names

            teams = []
            for i in range(num_teams):
                default_val = current_names[i]
                name = st.text_input(
                    f"{entity_label} {i + 1}",
                    value=default_val,
                    key=f"{team_names_key}_{i}"
                )
                teams.append(name.strip() if name.strip() else f"{entity_label} {i + 1}")

            st.session_state[team_names_key] = teams

            st.subheader("Seeding")
            st.caption(f"Seeded {entity_plural_lower} (one per line). Names must match the list above. Top line = Seed 1.")

            default_seeds_text = "\n".join(seeds_saved) if seeds_saved else ""
            seeds_text = st.text_area(
                f"Seeded {entity_plural}",
                value=default_seeds_text,
                height=120,
                placeholder=f"{entity_label} 1\n{entity_label} 4\n{entity_label} 6"
            )
            seeded_teams = [t.strip() for t in seeds_text.splitlines() if t.strip()]

            # Manual group assignment (after auto-draw)
            st.subheader("Group assignment")
            st.caption(
                f"Groups are auto-created from seeding. You can manually change each {entity_label.lower()}'s group (A, B, C...)."
            )

            group_assign_key = f"group_assign_{active_name}"
            group_letters = [chr(ord("A") + i) for i in range(num_groups)]

            # Rebuild default assignment if teams or num_groups changed
            current_signature = (tuple(teams), num_groups, tuple(sorted(seeded_teams)))
            old_signature = st.session_state.get(f"group_assign_sig_{active_name}")

            if (
                group_assign_key not in st.session_state
                or old_signature != current_signature
            ) and teams:
                auto_groups = split_teams_into_groups(teams, num_groups, seeded_teams)
                records = []
                for i, g_teams in enumerate(auto_groups):
                    g_letter = chr(ord("A") + i)
                    for team in g_teams:
                        records.append({"Team": team, "Group": g_letter})
                st.session_state[group_assign_key] = records
                st.session_state[f"group_assign_sig_{active_name}"] = current_signature

            if teams:
                assign_records = st.session_state.get(group_assign_key, [])
                assign_df = pd.DataFrame(assign_records) if assign_records else pd.DataFrame(columns=["Team", "Group"])
                if not assign_df.empty:
                    existing_teams = set(assign_df["Team"].tolist())
                    for t in teams:
                        if t not in existing_teams:
                            assign_df = pd.concat(
                                [assign_df, pd.DataFrame([{"Team": t, "Group": group_letters[0]}])],
                                ignore_index=True
                            )

                    assign_df = assign_df[["Team", "Group"]]

                    edited_assign_df = st.data_editor(
                        assign_df,
                        num_rows="fixed",
                        use_container_width=True,
                        column_config={
                            "Team": st.column_config.TextColumn(entity_label, disabled=True),
                            "Group": st.column_config.SelectboxColumn(
                                "Group",
                                options=group_letters,
                                required=True
                            ),
                        },
                        key=f"group_assignment_editor_{active_name}",
                    )
                    st.session_state[group_assign_key] = edited_assign_df.to_dict(orient="records")
                else:
                    st.info(f"Enter {entity_plural_lower} above to see group assignment.")
            else:
                st.info(f"Enter {entity_plural_lower} above to see and adjust group assignment.")

            st.markdown("---")

            if st.button("Generate fixtures for this category"):
                if len(teams) < 2:
                    st.error(f"You need at least 2 {entity_plural_lower}.")
                elif num_groups > 1 and len(teams) < num_groups:
                    st.error(f"You selected {num_groups} groups but only entered {len(teams)} {entity_plural_lower}.")
                elif generate_knockout and num_groups == 1 and len(teams) < 4:
                    st.error(
                        "Knockout stage with 1 group requires at least 4 entries "
                        "(positions A1–A4). Either add more participants or disable knockout."
                    )
                elif day_end_time <= day_start_time:
                    st.error("Daily end time must be after the start time.")
                else:
                    invalid_seeds = [s for s in seeded_teams if s not in teams]
                    if invalid_seeds:
                        st.warning(
                            "The following seeded names are not in the list and will be ignored: "
                            + ", ".join(invalid_seeds)
                        )

                    assign_records = st.session_state.get(group_assign_key, [])
                    if not assign_records:
                        st.error(f"No group assignment data found. Check {entity_plural_lower} and group assignment.")
                    else:
                        group_map_manual = {g: [] for g in group_letters}
                        for rec in assign_records:
                            team = rec.get("Team")
                            grp = rec.get("Group")
                            if team in teams and grp in group_map_manual:
                                group_map_manual[grp].append(team)

                        assigned_teams = set()
                        for lst in group_map_manual.values():
                            assigned_teams.update(lst)
                        missing_teams = [t for t in teams if t not in assigned_teams]
                        if missing_teams:
                            st.error(
                                f"Some {entity_plural_lower} are not assigned to any group. "
                                "Fix the group assignment before generating fixtures.\n\n"
                                f"Missing: {', '.join(missing_teams)}"
                            )
                        else:
                            manual_team_groups = [group_map_manual[g] for g in group_letters]
                            with st.spinner("Generating fixtures..."):
                                df_new = build_fixtures(
                                    tournament_name=tournament_name,
                                    start_date_value=start_date_value,
                                    day_start_time=day_start_time,
                                    day_end_time=day_end_time,
                                    num_groups=num_groups,
                                    num_courts=num_courts,
                                    teams=teams,
                                    match_duration=match_duration,
                                    break_between=break_between,
                                    seeded_teams=seeded_teams,
                                    generate_knockout=generate_knockout,
                                    include_third_place=include_third_place,
                                    preset_team_groups=manual_team_groups,
                                )

                            meta_new = {
                                "tournament_name": tournament_name,
                                "category_name": active_name,
                                "start_date": start_date_value.strftime("%d/%m/%Y"),
                                "day_start_time": day_start_time.strftime("%H:%M"),
                                "day_end_time": day_end_time.strftime("%H:%M"),
                                "sport_preset": sport_preset,
                                "num_groups": num_groups,
                                "num_courts": num_courts,
                                "match_duration": match_duration,
                                "break_between": break_between,
                                "generate_knockout": generate_knockout,
                                "include_third_place": include_third_place,
                                "tiebreak_mode": tiebreak_mode,
                                "num_teams": len(teams),
                            }

                            set_category_config(active_name, {
                                "meta": meta_new,
                                "teams": teams,
                                "seeds": seeded_teams,
                                "fixtures": df_new
                            })

                            st.success(
                                f"Fixtures generated for category '{active_name}'. "
                                "Open the '📅 Matches & Scores' tab to see them."
                            )

                            # refresh local refs
                            active_name, active_cfg = get_active_category()
                            meta = active_cfg["meta"]
                            teams_saved = active_cfg["teams"]
                            seeds_saved = active_cfg["seeds"]
                            df_fixtures = active_cfg["fixtures"]

    # -------------------------
    # MATCHES & SCORES TAB
    # -------------------------
    with tab_matches:
        if df_fixtures is None or df_fixtures.empty:
            st.info("No fixtures yet. Use the '👥 Teams & Draw' tab to generate fixtures (admin only).")
        else:
            meta = active_cfg["meta"]
            tournament_name = meta.get("tournament_name", tournament_name)
            category_name = meta.get("category_name", active_name)
            header_start_date = meta.get("start_date", start_date_value.strftime("%d/%m/%Y"))
            header_day_start = meta.get("day_start_time", day_start_time.strftime("%H:%M"))
            header_day_end = meta.get("day_end_time", day_end_time.strftime("%H:%M"))
            header_preset = meta.get("sport_preset", sport_preset)
            header_groups = meta.get("num_groups", num_groups)
            header_courts = meta.get("num_courts", num_courts)
            header_tiebreak = meta.get("tiebreak_mode", tiebreak_mode)

            full_title = tournament_name
            if category_name:
                full_title = f"{tournament_name} – {category_name}"

            st.subheader("Tournament dashboard")

            if seeds_saved:
                st.caption("Seeded: " + ", ".join(seeds_saved))

            # Tournament dashboard
            df_all = df_fixtures.sort_values(by=["Match DateTime"])
            total_matches = len(df_all)
            group_matches = (df_all["Stage"] == "Group").sum()
            ko_matches = (df_all["Stage"] == "Knockout").sum()

            group_df_all = df_all[df_all["Stage"] == "Group"]
            teams_group = sorted(
                set(group_df_all["Home"].dropna().tolist()) |
                set(group_df_all["Away"].dropna().tolist())
            )

            scoring_mode_cat = SPORT_SCORING_MODE.get(meta.get("sport_preset", header_preset), "points")
            if scoring_mode_cat == "points":
                completed_mask = group_df_all["HomeScore"].notna() & group_df_all["AwayScore"].notna()
            else:
                completed_mask = group_df_all["HomeSets"].notna() & group_df_all["AwaySets"].notna()
            completed_group_matches = completed_mask.sum()

            first_dt = df_all["Match DateTime"].min()
            last_dt = df_all["Match DateTime"].max()
            num_days = (last_dt.date() - first_dt.date()).days + 1

            is_individual_cat = meta.get("sport_preset", header_preset) in ["Tennis", "Badminton"]
            entity_plural_cat = "Players" if is_individual_cat else "Teams"
            entity_label_cat = "Player" if is_individual_cat else "Team"

            col_d1, col_d2, col_d3 = st.columns(3)
            with col_d1:
                st.metric(entity_plural_cat, len(teams_group))
                st.metric("Courts", header_courts)
            with col_d2:
                st.metric("Total matches", total_matches)
                st.metric("Group / KO", f"{group_matches} / {ko_matches}")
            with col_d3:
                st.metric("Group matches completed", f"{completed_group_matches} / {group_matches}")
                st.metric("Tournament days", num_days)

            st.caption(
                f"From **{first_dt.strftime('%d/%m/%Y %H:%M')}** "
                f"to **{last_dt.strftime('%d/%m/%Y %H:%M')}** · "
                f"Daily window: {header_day_start}–{header_day_end} · "
                f"Tiebreak: {header_tiebreak}"
            )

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
                if col not in df_fixtures.columns:
                    df_fixtures[col] = default

            # GROUP STAGE – SCORE ENTRY (with explicit Save button)
            group_df = df_fixtures[df_fixtures["Stage"] == "Group"].copy()
            group_df = group_df.sort_values(by=["Match DateTime"])
            group_df["orig_index"] = group_df.index

            st.subheader("Group fixtures & scores")

            group_editor_key = f"group_scores_editor_{active_name}"

            if scoring_mode_cat == "points":
                max_score = SCORE_CAPS.get(meta.get("sport_preset", header_preset), 50)
                st.caption(
                    f"Scoring mode: points (0–{max_score}). "
                    + ("Edit freely, then click **Save group scores**." if admin_mode else "View-only. Unlock admin to edit scores.")
                )

                editable_cols = [
                    "orig_index", "Group", "Round", "Date", "Time", "Court",
                    "Home", "Away", "HomeScore", "AwayScore"
                ]

                editor_df = group_df[editable_cols].copy()

                edited_group = st.data_editor(
                    editor_df,
                    key=group_editor_key,
                    num_rows="fixed",
                    use_container_width=True,
                    disabled=not admin_mode,
                    column_config={
                        "HomeScore": st.column_config.NumberColumn(
                            "Home",
                            min_value=0,
                            max_value=max_score,
                            step=1,
                            required=False,
                        ),
                        "AwayScore": st.column_config.NumberColumn(
                            "Away",
                            min_value=0,
                            max_value=max_score,
                            step=1,
                            required=False,
                        ),
                        "orig_index": st.column_config.NumberColumn(
                            "orig_index", disabled=True, width="small"
                        ),
                    }
                )

                save_group_btn = st.button("💾 Save group scores", disabled=not admin_mode)
                if admin_mode and save_group_btn:
                    for _, row in edited_group.iterrows():
                        orig = int(row["orig_index"])
                        df_fixtures.loc[orig, "HomeScore"] = row["HomeScore"]
                        df_fixtures.loc[orig, "AwayScore"] = row["AwayScore"]

                    active_cfg["fixtures"] = df_fixtures
                    set_category_config(active_name, active_cfg)
                    st.success("Group scores saved.")
                elif not admin_mode:
                    st.caption("Admin login required to save score changes.")
            else:
                st.caption(
                    "Scoring mode: sets/games – enter sets/games and optional details "
                    "(e.g. 6-4 3-6 10-8 or 21-17 18-21 21-19). "
                    + ("Edit, then click **Save group scores**." if admin_mode else "View-only. Unlock admin to edit scores.")
                )
                editable_cols = [
                    "orig_index", "Group", "Round", "Date", "Time", "Court",
                    "Home", "Away", "HomeSets", "AwaySets", "SetDetails"
                ]

                sport_for_sets = meta.get("sport_preset", header_preset)
                if sport_for_sets == "Volleyball":
                    max_sets = 5
                elif sport_for_sets in ("Tennis", "Badminton"):
                    max_sets = 3
                else:
                    max_sets = 5
                set_options = list(range(0, max_sets + 1))

                editor_df = group_df[editable_cols].copy()

                edited_group = st.data_editor(
                    editor_df,
                    key=group_editor_key,
                    num_rows="fixed",
                    use_container_width=True,
                    disabled=not admin_mode,
                    column_config={
                        "HomeSets": st.column_config.SelectboxColumn(
                            "Home sets/games", options=set_options, required=False
                        ),
                        "AwaySets": st.column_config.SelectboxColumn(
                            "Away sets/games", options=set_options, required=False
                        ),
                        "SetDetails": st.column_config.TextColumn(
                            "Details",
                            help="e.g. 6-4 3-6 10-8 or 21-17 18-21 21-19"
                        ),
                        "orig_index": st.column_config.NumberColumn(
                            "orig_index", disabled=True, width="small"
                        ),
                    }
                )

                save_group_btn = st.button("💾 Save group scores", disabled=not admin_mode)
                if admin_mode and save_group_btn:
                    for _, row in edited_group.iterrows():
                        orig = int(row["orig_index"])
                        df_fixtures.loc[orig, "HomeSets"] = row["HomeSets"]
                        df_fixtures.loc[orig, "AwaySets"] = row["AwaySets"]
                        df_fixtures.loc[orig, "SetDetails"] = row["SetDetails"] or ""

                    active_cfg["fixtures"] = df_fixtures
                    set_category_config(active_name, active_cfg)
                    st.success("Group scores saved.")
                elif not admin_mode:
                    st.caption("Admin login required to save score changes.")

            # Refresh from saved fixtures
            active_name, active_cfg = get_active_category()
            df_fixtures = active_cfg["fixtures"]
            group_df = df_fixtures[df_fixtures["Stage"] == "Group"].copy()
            group_df = group_df.sort_values(by=["Match DateTime"])

            # UPCOMING FIXTURES
            st.subheader("Upcoming fixtures (no result yet)")
            if scoring_mode_cat == "points":
                upcoming_mask = group_df["HomeScore"].isna() | group_df["AwayScore"].isna()
            else:
                upcoming_mask = group_df["HomeSets"].isna() | group_df["AwaySets"].isna()

            upcoming = group_df[upcoming_mask]
            if upcoming.empty:
                st.write("✅ All group-stage matches have results entered.")
            else:
                st.dataframe(
                    upcoming[["Group", "Round", "Date", "Time", "Court", "Home", "Away"]]
                    .reset_index(drop=True),
                    use_container_width=True
                )

            # CURRENT STANDINGS
            st.subheader("Current standings")
            standings_now = compute_standings(
                df_fixtures,
                sport_preset=meta.get("sport_preset", header_preset),
                scoring_mode=scoring_mode_cat,
                tiebreak_mode=meta.get("tiebreak_mode", "Goal Difference")
            )

            # CATEGORY WINNER / GROUP WINNERS
            winner_card_shown = False
            meta_generate_ko = meta.get("generate_knockout", False)

            if meta_generate_ko:
                final_rows = df_fixtures[
                    (df_fixtures["Stage"] == "Knockout") &
                    (df_fixtures["KORound"] == "Final")
                ].copy()
                if not final_rows.empty:
                    final_row = final_rows.sort_values("Match DateTime").iloc[-1]
                    if scoring_mode_cat == "points":
                        hs = final_row["HomeScore"]
                        as_ = final_row["AwayScore"]
                    else:
                        hs = final_row["HomeSets"]
                        as_ = final_row["AwaySets"]
                    if pd.notna(hs) and pd.notna(as_) and hs != as_:
                        if hs > as_:
                            winner = final_row["Home"]
                            runner = final_row["Away"]
                        else:
                            winner = final_row["Away"]
                            runner = final_row["Home"]
                        st.markdown(
                            f"""
                            <div class="winner-card winner-card--gold">
                                <div class="winner-title">🏆 Category winner</div>
                                <div class="winner-name">{winner}</div>
                                <div class="winner-sub">🥈 Runner-up: {runner}</div>
                            </div>
                            """,
                            unsafe_allow_html=True,
                        )
                        winner_card_shown = True
            else:
                # No knockout: if all group matches done and standings exist, show group winners
                group_df_all = df_fixtures[df_fixtures["Stage"] == "Group"].copy()
                if scoring_mode_cat == "points":
                    cmask = group_df_all["HomeScore"].notna() & group_df_all["AwayScore"].notna()
                else:
                    cmask = group_df_all["HomeSets"].notna() & group_df_all["AwaySets"].notna()
                completed_group_matches = cmask.sum()
                group_matches = len(group_df_all)

                if group_matches > 0 and completed_group_matches == group_matches and standings_now:
                    lines = []
                    for g in sorted(standings_now.keys()):
                        top_team = standings_now[g].iloc[0]["Team"]
                        lines.append(f"Group {g}: <strong>{top_team}</strong>")
                    if lines:
                        st.markdown(
                            """
                            <div class="winner-card winner-card--green">
                                <div class="winner-title winner-title--green">
                                    ✅ Category complete – group winners
                                </div>
                                <div class="winner-name winner-name--green">
                            """ + "<br/>".join(lines) + "</div></div>",
                            unsafe_allow_html=True,
                        )
                        winner_card_shown = True

            if not winner_card_shown:
                st.caption(
                    "Winners will appear here once decisive matches are completed "
                    "(final result or all group matches)."
                )

            if not standings_now:
                st.info("No standings yet. Enter and save results above (admin only).")
            else:
                for g in sorted(standings_now.keys()):
                    st.markdown(f"#### Group {g}")
                    st.dataframe(standings_now[g], use_container_width=True)

            # STANDINGS BY ROUND
            if not group_df.empty:
                st.subheader("Standings after each round")
                rounds = sorted(group_df["Round"].unique())
                for r in rounds:
                    with st.expander(f"After round {int(r)}"):
                        standings_r = compute_standings(
                            df_fixtures,
                            sport_preset=meta.get("sport_preset", header_preset),
                            scoring_mode=scoring_mode_cat,
                            tiebreak_mode=meta.get("tiebreak_mode", "Goal Difference"),
                            upto_round=int(r)
                        )
                        if not standings_r:
                            st.write("No completed matches up to this round yet.")
                        else:
                            for g in sorted(standings_r.keys()):
                                st.markdown(f"**Group {g}**")
                                st.dataframe(standings_r[g], use_container_width=True)

            # DAILY SCHEDULE VIEW
            st.subheader("Daily schedule")

            df_all = df_fixtures.sort_values(by=["Match DateTime"])
            schedule_dates = sorted(df_all["Date"].unique())
            if not schedule_dates:
                st.write("No fixtures to show.")
            else:
                col_sd1, col_sd2 = st.columns(2)
                with col_sd1:
                    selected_date = st.selectbox(
                        "Select date",
                        options=schedule_dates
                    )
                day_df = df_all[df_all["Date"] == selected_date]
                courts_for_day = sorted(day_df["Court"].dropna().unique().tolist())
                with col_sd2:
                    court_choice = st.selectbox(
                        "Court",
                        options=["All courts"] + courts_for_day
                    )

                stage_filter = st.radio(
                    "Stage filter",
                    options=["All matches", "Group only", "Knockout only"],
                    horizontal=True
                )

                mask = df_all["Date"] == selected_date
                if court_choice != "All courts":
                    mask &= (df_all["Court"] == court_choice)
                if stage_filter == "Group only":
                    mask &= (df_all["Stage"] == "Group")
                elif stage_filter == "Knockout only":
                    mask &= (df_all["Stage"] == "Knockout")

                schedule_df = df_all[mask].sort_values(by=["Time", "Court"])
                if schedule_df.empty:
                    st.write("No matches scheduled for this selection.")
                else:
                    schedule_view = schedule_df[[
                        "Time", "Court", "Stage", "Group", "KORound", "Home", "Away",
                        "HomeScore", "AwayScore", "HomeSets", "AwaySets"
                    ]]
                    st.dataframe(schedule_view.reset_index(drop=True), use_container_width=True)

            # PER-TEAM / PLAYER FIXTURE LIST
            st.subheader(f"{entity_plural_cat} fixtures")
            df_all = df_fixtures.sort_values(by=["Match DateTime"])
            team_list = sorted(
                set(df_all["Home"].dropna().tolist()) |
                set(df_all["Away"].dropna().tolist())
            )
            team_choice = st.selectbox(
                f"Select {entity_label_cat.lower()} to view all matches",
                options=["All"] + team_list
            )
            if team_choice == "All":
                team_df = df_all
            else:
                team_df = df_all[
                    (df_all["Home"] == team_choice) |
                    (df_all["Away"] == team_choice)
                ]

            if team_df.empty:
                st.write("No matches for this selection.")
            else:
                team_view = team_df.sort_values(by=["Match DateTime"])[[
                    "Date", "Time", "Court", "Stage", "Group", "KORound",
                    "Home", "Away", "HomeScore", "AwayScore", "HomeSets", "AwaySets"
                ]]
                st.dataframe(team_view.reset_index(drop=True), use_container_width=True)

            # SCHEDULE EDITOR (manual adjustments)
            st.subheader("Schedule editor (manual adjustments)")
            st.caption(
                ("Change date, time, or court for any match (group or knockout). "
                 "Then click **Save schedule changes**.")
                if admin_mode
                else "Read-only. Unlock admin to edit the schedule."
            )

            df_all_edit = df_fixtures.sort_values(by=["Match DateTime"]).copy()
            df_all_edit["orig_index"] = df_all_edit.index

            sched_cols = ["orig_index", "Stage", "Group", "KORound", "MatchId", "Home", "Away", "Date", "Time", "Court"]
            editor_sched = df_all_edit[sched_cols].copy()

            edited_sched = st.data_editor(
                editor_sched,
                key=f"schedule_editor_{active_name}",
                num_rows="fixed",
                use_container_width=True,
                disabled=not admin_mode,
                column_config={
                    "orig_index": st.column_config.NumberColumn("orig_index", disabled=True, width="small"),
                    "Stage": st.column_config.TextColumn("Stage", disabled=True),
                    "Group": st.column_config.TextColumn("Group", disabled=True),
                    "KORound": st.column_config.TextColumn("KO Round", disabled=True),
                    "MatchId": st.column_config.TextColumn("Match ID", disabled=True),
                    "Home": st.column_config.TextColumn("Home", disabled=True),
                    "Away": st.column_config.TextColumn("Away", disabled=True),
                }
            )

            save_sched_btn = st.button("💾 Save schedule changes", disabled=not admin_mode)
            if admin_mode and save_sched_btn:
                errors = []
                for _, row in edited_sched.iterrows():
                    orig = int(row["orig_index"])
                    date_str = str(row["Date"]).strip()
                    time_str = str(row["Time"]).strip()
                    court_val = row["Court"]
                    try:
                        dt = datetime.strptime(f"{date_str} {time_str}", "%d/%m/%Y %H:%M")
                    except Exception:
                        errors.append(
                            f"{row['Stage']} {row['Group']} {row['KORound']} "
                            f"{row['Home']} vs {row['Away']}"
                        )
                        continue
                    df_fixtures.loc[orig, "Date"] = date_str
                    df_fixtures.loc[orig, "Time"] = time_str
                    df_fixtures.loc[orig, "Match DateTime"] = dt
                    df_fixtures.loc[orig, "Court"] = court_val

                if errors:
                    st.error(
                        "Some rows had invalid Date/Time format (expected DD/MM/YYYY and HH:MM). "
                        "Please fix them and try again.\n\n"
                        "Affected matches:\n- " + "\n- ".join(errors)
                    )
                else:
                    active_cfg["fixtures"] = df_fixtures
                    set_category_config(active_name, active_cfg)
                    st.success("Schedule changes saved.")
            elif not admin_mode:
                st.caption("Admin login required to save schedule changes.")

            # SWAP TWO MATCHES HELPER
            st.subheader("Swap two matches")
            st.caption(
                "Quickly swap the date, time and court of two matches without editing multiple cells."
                if admin_mode
                else "Read-only. Unlock admin to swap matches."
            )

            df_all_for_swap = df_fixtures.sort_values(by=["Match DateTime"]).copy()
            if df_all_for_swap.empty or len(df_all_for_swap) < 2:
                st.caption("You need at least two matches to use the swap tool.")
            else:
                df_all_for_swap["orig_index"] = df_all_for_swap.index

                def make_match_label(row):
                    return (
                        f"{row['Date']} {row['Time']} | {row['Court']} | "
                        f"{row['Stage']} {row['Group']} {row['KORound']} | "
                        f"{row['Home']} vs {row['Away']}"
                    )

                df_all_for_swap["label"] = df_all_for_swap.apply(make_match_label, axis=1)

                options_labels = df_all_for_swap["label"].tolist()
                match_map = dict(zip(df_all_for_swap["label"], df_all_for_swap["orig_index"]))

                col_sw1, col_sw2 = st.columns(2)
                with col_sw1:
                    sel_a = st.selectbox(
                        "Match A",
                        options=options_labels,
                        key=f"swap_match_a_{active_name}"
                    )
                with col_sw2:
                    sel_b = st.selectbox(
                        "Match B",
                        options=options_labels,
                        key=f"swap_match_b_{active_name}"
                    )

                swap_btn = st.button("🔁 Swap matches A & B", disabled=not admin_mode)
                if admin_mode and swap_btn:
                    if sel_a == sel_b:
                        st.warning("Please select two different matches.")
                    else:
                        idx_a = match_map[sel_a]
                        idx_b = match_map[sel_b]
                        cols_swap = ["Date", "Time", "Match DateTime", "Court"]
                        for col in cols_swap:
                            temp = df_fixtures.at[idx_a, col]
                            df_fixtures.at[idx_a, col] = df_fixtures.at[idx_b, col]
                            df_fixtures.at[idx_b, col] = temp
                        active_cfg["fixtures"] = df_fixtures
                        set_category_config(active_name, active_cfg)
                        st.success("Matches swapped successfully.")
                elif not admin_mode:
                    st.caption("Admin login required to apply swaps.")

            # KNOCKOUT – SCORE ENTRY & BRACKET
            ko_df = df_fixtures[df_fixtures["Stage"] == "Knockout"].copy()

            if not ko_df.empty:
                st.subheader("Knockout stage – fixtures & results")

                ko_mask = df_fixtures["Stage"] == "Knockout"
                df_fixtures.loc[ko_mask & df_fixtures["HomeCode"].isna(), "HomeCode"] = df_fixtures.loc[ko_mask & df_fixtures["HomeCode"].isna(), "Home"]
                df_fixtures.loc[ko_mask & df_fixtures["AwayCode"].isna(), "AwayCode"] = df_fixtures.loc[ko_mask & df_fixtures["AwayCode"].isna(), "Away"]

                ko_df = df_fixtures[ko_mask].copy()
                ko_df = ko_df.sort_values(by=["Match DateTime"])
                ko_df["orig_index"] = ko_df.index

                ko_editor_key = f"ko_scores_editor_{active_name}"

                if scoring_mode_cat == "points":
                    max_score = SCORE_CAPS.get(meta.get("sport_preset", header_preset), 50)

                    editable_cols_ko = [
                        "orig_index", "KORound", "MatchId", "Date", "Time", "Court",
                        "Home", "Away", "HomeScore", "AwayScore"
                    ]

                    editor_df_ko = ko_df[editable_cols_ko].copy()

                    edited_ko = st.data_editor(
                        editor_df_ko,
                        key=ko_editor_key,
                        num_rows="fixed",
                        use_container_width=True,
                        disabled=not admin_mode,
                        column_config={
                            "HomeScore": st.column_config.NumberColumn(
                                "Home",
                                min_value=0,
                                max_value=max_score,
                                step=1,
                                required=False,
                            ),
                            "AwayScore": st.column_config.NumberColumn(
                                "Away",
                                min_value=0,
                                max_value=max_score,
                                step=1,
                                required=False,
                            ),
                            "orig_index": st.column_config.NumberColumn(
                                "orig_index", disabled=True, width="small"
                            ),
                        }
                    )

                    save_ko_btn = st.button("💾 Save knockout scores", disabled=not admin_mode)
                    if admin_mode and save_ko_btn:
                        for _, row in edited_ko.iterrows():
                            orig = int(row["orig_index"])
                            df_fixtures.loc[orig, "HomeScore"] = row["HomeScore"]
                            df_fixtures.loc[orig, "AwayScore"] = row["AwayScore"]

                        # Resolve bracket after saving
                        df_fixtures = resolve_knockout_bracket(
                            df_fixtures,
                            standings_now,
                            scoring_mode_cat,
                            sport_preset=meta.get("sport_preset", header_preset)
                        )
                        active_cfg["fixtures"] = df_fixtures
                        set_category_config(active_name, active_cfg)
                        st.success("Knockout scores saved and bracket updated.")
                    elif not admin_mode:
                        st.caption("Admin login required to save knockout scores.")
                else:
                    sport_for_sets = meta.get("sport_preset", header_preset)
                    if sport_for_sets == "Volleyball":
                        max_sets = 5
                    elif sport_for_sets in ("Tennis", "Badminton"):
                        max_sets = 3
                    else:
                        max_sets = 5
                    set_options = list(range(0, max_sets + 1))

                    editable_cols_ko = [
                        "orig_index", "KORound", "MatchId", "Date", "Time", "Court",
                        "Home", "Away", "HomeSets", "AwaySets", "SetDetails"
                    ]
                    editor_df_ko = ko_df[editable_cols_ko].copy()

                    edited_ko = st.data_editor(
                        editor_df_ko,
                        key=ko_editor_key,
                        num_rows="fixed",
                        use_container_width=True,
                        disabled=not admin_mode,
                        column_config={
                            "HomeSets": st.column_config.SelectboxColumn(
                                "Home sets/games", options=set_options, required=False
                            ),
                            "AwaySets": st.column_config.SelectboxColumn(
                                "Away sets/games", options=set_options, required=False
                            ),
                            "SetDetails": st.column_config.TextColumn(
                                "Details",
                                help="e.g. 6-4 3-6 10-8 or 21-17 18-21 21-19"
                            ),
                            "orig_index": st.column_config.NumberColumn(
                                "orig_index", disabled=True, width="small"
                            ),
                        }
                    )

                    save_ko_btn = st.button("💾 Save knockout scores", disabled=not admin_mode)
                    if admin_mode and save_ko_btn:
                        for _, row in edited_ko.iterrows():
                            orig = int(row["orig_index"])
                            df_fixtures.loc[orig, "HomeSets"] = row["HomeSets"]
                            df_fixtures.loc[orig, "AwaySets"] = row["AwaySets"]
                            df_fixtures.loc[orig, "SetDetails"] = row["SetDetails"] or ""

                        df_fixtures = resolve_knockout_bracket(
                            df_fixtures,
                            standings_now,
                            scoring_mode_cat,
                            sport_preset=meta.get("sport_preset", header_preset)
                        )
                        active_cfg["fixtures"] = df_fixtures
                        set_category_config(active_name, active_cfg)
                        st.success("Knockout scores saved and bracket updated.")
                    elif not admin_mode:
                        st.caption("Admin login required to save knockout scores.")

                # Refresh KO view
                active_name, active_cfg = get_active_category()
                df_fixtures = active_cfg["fixtures"]
                ko_df = df_fixtures[df_fixtures["Stage"] == "Knockout"].copy()
                ko_df = ko_df.sort_values(by=["Match DateTime"])

                st.markdown("#### Knockout fixtures (resolved)")
                display_cols_ko_view = ["KORound", "MatchId", "Date", "Time", "Court", "Home", "Away"]
                st.dataframe(ko_df[display_cols_ko_view].reset_index(drop=True), use_container_width=True)

                # Bracket view
                st.subheader("Knockout bracket")
                stage_order = ["Round of 16", "Quarterfinal", "Semifinal", "Final"]
                stages_present = [s for s in stage_order if s in ko_df["KORound"].unique()]
                has_3p = "3rd Place" in ko_df["KORound"].unique()
                if has_3p:
                    stages_present.append("3rd Place")

                cols = st.columns(len(stages_present)) if stages_present else []
                for col, stage in zip(cols, stages_present):
                    with col:
                        st.markdown(f"**{stage}**")
                        stage_df = ko_df[ko_df["KORound"] == stage].sort_values("Match DateTime")
                        for _, row in stage_df.iterrows():
                            match_id = row.get("MatchId", "")
                            home = row["Home"]
                            away = row["Away"]
                            date_str = row["Date"]
                            time_str = row["Time"]
                            court = row["Court"]
                            st.markdown(
                                f"> **{match_id or stage}**  \n"
                                f"> {home} vs {away}  \n"
                                f"> _{date_str} • {time_str} • {court}_"
                            )

    # -------------------------
    # EXPORTS TAB
    # -------------------------
    with tab_downloads:
        st.subheader("Category exports")

        cats = ensure_categories()
        active_name, active_cfg = get_active_category()
        df_fixtures = active_cfg.get("fixtures", pd.DataFrame()) if active_cfg else pd.DataFrame()
        meta = active_cfg.get("meta", {}) if active_cfg else {}

        if df_fixtures is None or df_fixtures.empty:
            st.info("No fixtures for this category yet. Generate fixtures first (admin only).")
        else:
            tournament_name = meta.get("tournament_name", st.session_state.get("tournament_name_global", "My Tournament"))
            category_name = meta.get("category_name", active_name)
            standings_now = compute_standings(
                df_fixtures,
                sport_preset=meta.get("sport_preset", "Custom / Other"),
                scoring_mode=SPORT_SCORING_MODE.get(meta.get("sport_preset", "Custom / Other"), "points"),
                tiebreak_mode=meta.get("tiebreak_mode", "Goal Difference")
            )

            df_export = df_fixtures.drop(columns=["Match DateTime", "Tournament", "HomeCode", "AwayCode"], errors="ignore")
            csv_data = df_export.to_csv(index=False).encode("utf-8")
            excel_data = create_excel_file(
                df_fixtures,
                standings_now,
                tournament_name,
                category_name,
                st.session_state.get("logo_bytes", None)
            )

            bracket_html_data = None
            ko_df = df_fixtures[df_fixtures["Stage"] == "Knockout"].copy()
            if not ko_df.empty:
                bracket_html_data = create_bracket_html(
                    ko_df,
                    tournament_name,
                    category_name,
                    st.session_state.get("logo_bytes", None)
                )

            col_d1, col_d2, col_d3 = st.columns(3)
            with col_d1:
                st.download_button(
                    label="⬇️ Fixtures & results (CSV)",
                    data=csv_data,
                    file_name=f"{tournament_name.replace(' ', '_')}_{category_name.replace(' ', '_')}_fixtures.csv",
                    mime="text/csv"
                )
            with col_d2:
                st.download_button(
                    label="📥 Fixtures & standings (Excel)",
                    data=excel_data,
                    file_name=f"{tournament_name.replace(' ', '_')}_{category_name.replace(' ', '_')}_fixtures_standings.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            with col_d3:
                if bracket_html_data is not None:
                    st.download_button(
                        label="🧾 Bracket (HTML)",
                        data=bracket_html_data,
                        file_name=f"{tournament_name.replace(' ', '_')}_{category_name.replace(' ', '_')}_bracket.html",
                        mime="text/html"
                    )
                else:
                    st.caption("Bracket HTML available when knockout stage is enabled.")

        st.markdown("---")
        st.subheader("Backup / transfer (all categories)")

        cats = ensure_categories()
        cats_payload = {}
        for cat_name, cfg in cats.items():
            meta = cfg.get("meta", {})
            teams = cfg.get("teams", [])
            seeds = cfg.get("seeds", [])
            fixtures = cfg.get("fixtures", pd.DataFrame())

            if not fixtures.empty:
                fixtures_to_save = fixtures.copy()
                for col in fixtures_to_save.columns:
                    if pd.api.types.is_datetime64_any_dtype(fixtures_to_save[col]):
                        fixtures_to_save[col] = fixtures_to_save[col].astype(str)
            else:
                fixtures_to_save = fixtures

            cats_payload[cat_name] = {
                "meta": meta,
                "teams": teams,
                "seeds": seeds,
                "fixtures": (
                    fixtures_to_save.to_dict(orient="records")
                    if not fixtures_to_save.empty
                    else []
                ),
            }

        logo_bytes = st.session_state.get("logo_bytes", None)
        logo_b64 = base64.b64encode(logo_bytes).decode("utf-8") if logo_bytes else None

        event_config = {
            "categories": cats_payload,
            "logo_b64": logo_b64,
            "generated_by": "Sampanis Sport Consulting",
        }

        json_data = json.dumps(event_config, ensure_ascii=False, indent=2).encode("utf-8")

        st.download_button(
            label="💾 Download event (all categories) as .json",
            data=json_data,
            file_name="tournament_event_all_categories.json",
            mime="application/json"
        )

    # Global footer signature
    st.markdown(
        "<div style='text-align:center;font-size:0.75rem;color:#94a3b8;margin-top:2rem;'>"
        "Made by Sampanis Sport Consulting"
        "</div>",
        unsafe_allow_html=True,
    )


if __name__ == "__main__":
    main()
