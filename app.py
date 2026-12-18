"""
Singles Training & Classica Tracker - Streamlit Edition
-------------------------------------------------------
Single-file Streamlit web app optimized for mobile & desktop.
Stores all players, Training matches, and Classica matches in `darts_data.xlsx`.

Local setup (VSCode):
    pip install streamlit pandas openpyxl plotly
    streamlit run app.py

Streamlit Community Cloud:
    Push `app.py` and a `requirements.txt` containing:
        streamlit
        pandas
        openpyxl
        plotly
    Note: On Streamlit Community Cloud, the local filesystem is ephemeral on restarts.
    Use the "Scarica Excel (.xlsx)" / "Importa Excel (.xlsx)" buttons in Statistiche
    to keep permanent backups!
"""

import io
import json
import math
import os
import random
import uuid
from datetime import datetime
from typing import Dict, List, Optional, Tuple

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

# ==============================================================================
# CONFIG & CONSTANTS
# ==============================================================================
EXCEL_FILE = "darts_data.xlsx"
DARTBOARD_NUMBERS = [20, 1, 18, 4, 13, 6, 10, 15, 2, 17, 3, 19, 7, 16, 8, 11, 14, 9, 12, 5]

BOT_LEVELS = {
    "Principiante": {"avg": 38, "co": 12},
    "Intermedio": {"avg": 55, "co": 22},
    "Avanzato": {"avg": 82, "co": 48},
}

# Standard Double-Out checkout hints (<= 170)
CHECKOUT_MAP = {
    170: "T20 T20 BULL", 167: "T20 T19 BULL", 164: "T20 T18 BULL", 161: "T20 T17 BULL",
    160: "T20 T20 D20", 158: "T20 T20 D19", 157: "T20 T19 D20", 156: "T20 T20 D18",
    155: "T20 T19 D19", 154: "T20 T18 D20", 153: "T20 T19 D18", 152: "T20 T20 D16",
    151: "T20 T17 D20", 150: "T20 T18 D18", 149: "T20 T19 D16", 148: "T20 T16 D20",
    147: "T20 T17 D18", 146: "T20 T18 D16", 145: "T20 T15 D20", 144: "T20 T20 D12",
    143: "T20 T17 D16", 142: "T20 T14 D20", 141: "T20 T19 D12", 140: "T20 T20 D10",
    139: "T19 T14 D20", 138: "T20 T18 D12", 137: "T19 T16 D16", 136: "T20 T20 D8",
    135: "T20 T17 D12", 134: "T20 T14 D16", 133: "T20 T19 D8", 132: "T20 T16 D12",
    131: "T20 T13 D16", 130: "T20 T20 D5", 129: "T19 T16 D12", 128: "T18 T14 D16",
    127: "T20 T17 D8", 126: "T19 T19 D6", 125: "T18 T13 D16", 124: "T20 T16 D8",
    123: "T19 T16 D9", 122: "T18 T20 D4", 121: "T20 T11 D14", 120: "T20 S20 D20",
    119: "T19 T12 D13", 118: "T20 S18 D20", 117: "T20 S17 D20", 116: "T20 S16 D20",
    115: "T20 S15 D20", 114: "T20 S14 D20", 113: "T20 S13 D20", 112: "T20 S12 D20",
    111: "T20 S19 D16", 110: "T20 S18 D16", 109: "T20 S17 D16", 108: "T20 S16 D16",
    107: "T19 S18 D16", 106: "T20 S14 D16", 105: "T20 S13 D16", 104: "T18 S18 D16",
    103: "T20 S11 D16", 102: "T20 S10 D16", 101: "T17 S18 D16", 100: "T20 D20",
    99: "T19 S10 D16", 98: "T20 D19", 97: "T19 D20", 96: "T20 D18", 95: "T19 D19",
    94: "T18 D20", 93: "T19 D18", 92: "T20 D16", 91: "T17 D20", 90: "T18 D18",
    89: "T19 D16", 88: "T16 D20", 87: "T17 D18", 86: "T18 D16", 85: "T15 D20",
    84: "T20 D12", 83: "T17 D16", 82: "T14 D20", 81: "T19 D12", 80: "T20 D10",
    79: "T19 D11", 78: "T18 D12", 77: "T19 D10", 76: "T20 D8", 75: "T17 D12",
    74: "T14 D16", 73: "T19 D8", 72: "T16 D12", 71: "T13 D16", 70: "T18 D8",
    69: "T19 D6", 68: "T20 D4", 67: "T17 D8", 66: "T10 D18", 65: "T19 D4",
    64: "T16 D8", 63: "T13 D12", 62: "T10 D16", 61: "T15 D8", 60: "S20 D20",
    59: "S19 D20", 58: "S18 D20", 57: "S17 D20", 56: "S16 D20", 55: "S15 D20",
    54: "S14 D20", 53: "S13 D20", 52: "S20 D16", 51: "S19 D16", 50: "BULL",
    49: "S17 D16", 48: "S16 D16", 47: "S15 D16", 46: "S14 D16", 45: "S13 D16",
    44: "S12 D16", 43: "S11 D16", 42: "S10 D16", 41: "S9 D16", 40: "D20",
    39: "S7 D16", 38: "D19", 37: "S5 D16", 36: "D18", 35: "S3 D16", 34: "D17",
    33: "S1 D16", 32: "D16", 31: "S15 D8", 30: "D15", 29: "S13 D8", 28: "D14",
    27: "S11 D8", 26: "D13", 25: "S9 D8", 24: "D12", 23: "S7 D8", 22: "D11",
    21: "S5 D8", 20: "D10", 19: "S3 D8", 18: "D9", 17: "S1 D8", 16: "D8",
    15: "S7 D4", 14: "D7", 13: "S5 D4", 12: "D6", 11: "S3 D4", 10: "D5",
    9: "S1 D4", 8: "D4", 7: "S3 D2", 6: "D3", 5: "S1 D2", 4: "D2", 3: "S1 D1", 2: "D1",
}

# ==============================================================================
# EXCEL STORAGE LAYER (.xlsx)
# ==============================================================================
def ensure_excel_exists() -> None:
    """Create the Excel workbook with default sheets if it does not exist."""
    if not os.path.exists(EXCEL_FILE):
        default_player = [{"id": str(uuid.uuid4())[:8], "name": "Giocatore 1", "created_at": datetime.now().isoformat()}]
        save_all_data(default_player, [], [])


def load_all_data() -> Tuple[List[Dict], List[Dict], List[Dict]]:
    """Load players, training games, and classic games from the Excel workbook."""
    ensure_excel_exists()
    try:
        xls = pd.ExcelFile(EXCEL_FILE, engine="openpyxl")
        players_df = pd.read_excel(xls, sheet_name="players") if "players" in xls.sheet_names else pd.DataFrame()
        training_df = pd.read_excel(xls, sheet_name="training_games") if "training_games" in xls.sheet_names else pd.DataFrame()
        classic_df = pd.read_excel(xls, sheet_name="classic_games") if "classic_games" in xls.sheet_names else pd.DataFrame()

        players = players_df.to_dict(orient="records") if not players_df.empty else []
        training_games = []
        if not training_df.empty:
            for row in training_df.to_dict(orient="records"):
                row["rounds"] = json.loads(row["rounds_json"]) if isinstance(row.get("rounds_json"), str) else []
                training_games.append(row)

        classic_games = []
        if not classic_df.empty:
            for row in classic_df.to_dict(orient="records"):
                row["stats"] = json.loads(row["stats_json"]) if isinstance(row.get("stats_json"), str) else {}
                classic_games.append(row)

        if not players:
            players = [{"id": str(uuid.uuid4())[:8], "name": "Giocatore 1", "created_at": datetime.now().isoformat()}]
            save_all_data(players, training_games, classic_games)

        return players, training_games, classic_games
    except Exception:
        default_player = [{"id": str(uuid.uuid4())[:8], "name": "Giocatore 1", "created_at": datetime.now().isoformat()}]
        return default_player, [], []


def save_all_data(players: List[Dict], training_games: List[Dict], classic_games: List[Dict]) -> None:
    """Persist all datasets cleanly into separate sheets of `darts_data.xlsx`."""
    players_df = pd.DataFrame(players) if players else pd.DataFrame(columns=["id", "name", "created_at"])

    training_rows = []
    for g in training_games:
        training_rows.append({
            "id": g["id"],
            "player_id": g["player_id"],
            "date": g["date"],
            "total_score": g["total_score"],
            "total_misses": g["total_misses"],
            "total_darts": g["total_darts"],
            "rounds_json": json.dumps(g.get("rounds", [])),
        })
    training_df = pd.DataFrame(training_rows) if training_rows else pd.DataFrame(
        columns=["id", "player_id", "date", "total_score", "total_misses", "total_darts", "rounds_json"]
    )

    classic_rows = []
    for g in classic_games:
        classic_rows.append({
            "id": g["id"],
            "player_id": g["player_id"],
            "opponent_name": g["opponent_name"],
            "winner": g["winner"],
            "date": g["date"],
            "game_type": g["game_type"],
            "variant": g["variant"],
            "stats_json": json.dumps(g.get("stats", {})),
        })
    classic_df = pd.DataFrame(classic_rows) if classic_rows else pd.DataFrame(
        columns=["id", "player_id", "opponent_name", "winner", "date", "game_type", "variant", "stats_json"]
    )

    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        players_df.to_excel(writer, sheet_name="players", index=False)
        training_df.to_excel(writer, sheet_name="training_games", index=False)
        classic_df.to_excel(writer, sheet_name="classic_games", index=False)


# ==============================================================================
# HELPER FUNCTIONS (CHECKOUT, BOT, SVG DARTBOARD)
# ==============================================================================
def get_checkout_hint(remaining: int, variant: str) -> Optional[str]:
    if variant not in ("Double Out", "D. In / D. Out"):
        return None
    if remaining < 2 or remaining > 170:
        return None
    return CHECKOUT_MAP.get(remaining)


def is_valid_double_out_score(remaining: int, thrown: int) -> bool:
    """Basic validity check for checkout remaining scores."""
    return thrown == remaining and remaining in CHECKOUT_MAP


def simulate_bot_visit(remaining: int, avg: int, co_pct: int, variant: str) -> Tuple[int, int, int, bool]:
    """Simulate a single 3-dart Bot visit. Returns (points_scored, darts_used, co_attempts, won)."""
    # Checkout chance if on a finish
    co_attempts = 0
    if remaining <= 170 and (variant == "Direct" or remaining in CHECKOUT_MAP):
        co_attempts = 1
        if random.randint(1, 100) <= co_pct:
            return remaining, random.choice([1, 2, 3]), co_attempts, True

    # Normal scoring visit centered around bot average
    score = int(random.gauss(avg, max(8, avg * 0.25)))
    score = max(0, min(180, score))
    if score > remaining:
        return 0, 3, co_attempts, False
    if variant in ("Double Out", "D. In / D. Out") and (remaining - score) == 1:
        return 0, 3, co_attempts, False
    if score == remaining and variant == "Direct":
        return score, 3, co_attempts, True
    if score == remaining and variant != "Direct":
        return 0, 3, co_attempts, False
    return score, 3, co_attempts, False


def color_for_training_avg(val: Optional[float]) -> str:
    """Red < 3, Yellow 3-6, Green > 6 (bright modern palette)."""
    if val is None:
        return "#1e293b"
    if val < 3.0:
        return "#ef4444"  # Bright red
    if val <= 6.0:
        return "#facc15"  # Bright yellow
    return "#22c55e"      # Bright green


def build_dartboard_svg(target_avgs: Dict[str, Optional[float]]) -> str:
    """Generate a high-contrast SVG dartboard with double/triple rings colored by each number's combined average."""
    cx, cy = 170, 170
    r_num = 154
    r_d_out, r_d_in = 136, 124
    r_s_out, r_s_in = 124, 82
    r_t_out, r_t_in = 82, 70
    r_si_out, r_si_in = 70, 24
    r_obull, r_bull = 24, 11

    svg_parts = [
        '<svg viewBox="0 0 340 340" style="width:100%;max-width:340px;margin:auto;display:block;">',
        f'<circle cx="{cx}" cy="{cy}" r="165" fill="#0b1120" stroke="#334155" stroke-width="2"/>',
    ]

    def ring_slice(r_out: float, r_in: float, a1: float, a2: float, fill: str, title: str) -> str:
        x1, y1 = cx + r_out * math.cos(a1), cy + r_out * math.sin(a1)
        x2, y2 = cx + r_out * math.cos(a2), cy + r_out * math.sin(a2)
        ix1, iy1 = cx + r_in * math.cos(a1), cy + r_in * math.sin(a1)
        ix2, iy2 = cx + r_in * math.cos(a2), cy + r_in * math.sin(a2)
        path = (
            f'M {ix1:.2f} {iy1:.2f} L {x1:.2f} {y1:.2f} '
            f'A {r_out} {r_out} 0 0 1 {x2:.2f} {y2:.2f} '
            f'L {ix2:.2f} {iy2:.2f} '
            f'A {r_in} {r_in} 0 0 0 {ix1:.2f} {iy1:.2f} Z'
        )
        return f'<path d="{path}" fill="{fill}" stroke="#0b1120" stroke-width="1.4"><title>{title}</title></path>'

    for i, num in enumerate(DARTBOARD_NUMBERS):
        start_deg = -90 - 9 + i * 18
        end_deg = start_deg + 18
        a1 = math.radians(start_deg)
        a2 = math.radians(end_deg)
        avg = target_avgs.get(str(num))
        fill = color_for_training_avg(avg)
        label = f"{num}: {avg:.2f}" if avg is not None else f"{num}: -"

        # Draw Double, Outer Single, Triple, Inner Single rings with the number's combined average color
        svg_parts.append(ring_slice(r_d_out, r_d_in, a1, a2, fill, label))
        svg_parts.append(ring_slice(r_s_out, r_s_in, a1, a2, fill, label))
        svg_parts.append(ring_slice(r_t_out, r_t_in, a1, a2, fill, label))
        svg_parts.append(ring_slice(r_si_out, r_si_in, a1, a2, fill, label))

        mid_a = math.radians(start_deg + 9)
        tx = cx + r_num * math.cos(mid_a)
        ty = cy + r_num * math.sin(mid_a) + 4
        svg_parts.append(
            f'<text x="{tx:.1f}" y="{ty:.1f}" fill="#f8fafc" font-size="11" '
            f'font-weight="700" text-anchor="middle">{num}</text>'
        )

    bull_avg = target_avgs.get("BULL")
    bull_fill = color_for_training_avg(bull_avg)
    bull_title = f"BULL: {bull_avg:.2f}" if bull_avg is not None else "BULL: -"
    svg_parts.append(
        f'<circle cx="{cx}" cy="{cy}" r="{r_obull}" fill="{bull_fill}" stroke="#0b1120" stroke-width="1.6">'
        f'<title>{bull_title}</title></circle>'
    )
    svg_parts.append(
        f'<circle cx="{cx}" cy="{cy}" r="{r_bull}" fill="{bull_fill}" stroke="#0b1120" stroke-width="1.6">'
        f'<title>{bull_title}</title></circle>'
    )
    svg_parts.append("</svg>")
    return "\n".join(svg_parts)


def render_comparison_bar(label: str, left_val: str, right_val: str, left_num: float, right_num: float) -> str:
    """Render a white vs sky-blue comparison row matching the victory summary screenshot."""
    total = left_num + right_num
    l_pct = (left_num / total * 100) if total > 0 else 0.0
    r_pct = (right_num / total * 100) if total > 0 else 0.0
    return f"""
    <div style="margin-bottom:14px;">
      <div style="display:flex;justify-content:space-between;align-items:center;font-size:13px;font-weight:700;margin-bottom:5px;">
        <span style="color:#ffffff;">{left_val}</span>
        <span style="color:#cbd5e1;font-weight:600;font-size:12px;">{label}</span>
        <span style="color:#38bdf8;">{right_val}</span>
      </div>
      <div style="display:flex;gap:8px;align-items:center;">
        <div style="flex:1;height:5px;background:#1e293b;border-radius:99px;overflow:hidden;display:flex;justify-content:flex-end;">
          <div style="width:{l_pct:.1f}%;height:100%;background:#ffffff;border-radius:99px;"></div>
        </div>
        <div style="flex:1;height:5px;background:#1e293b;border-radius:99px;overflow:hidden;">
          <div style="width:{r_pct:.1f}%;height:100%;background:#0ea5e9;border-radius:99px;"></div>
        </div>
      </div>
    </div>
    """


def format_dart_label(mult: int, base: int) -> str:
    if base == 0:
        return "0"
    if base == 25:
        return "25"
    if base == 50:
        return "50"
    if mult == 2:
        return f"D{base}"
    if mult == 3:
        return f"T{base}"
    return str(base)


# ==============================================================================
# STREAMLIT PAGE CONFIG & CUSTOM CSS (Exact Dark Emerald Theme)
# ==============================================================================
st.set_page_config(
    page_title="Darts Tracker",
    page_icon="🎯",
    layout="centered",
    initial_sidebar_state="collapsed",
)

st.markdown("""
<style>
    .stApp { background-color: #0b1120; color: #f8fafc; font-family: 'Inter', sans-serif; }
    .block-container { padding-top: 1rem; padding-bottom: 3rem; max-width: 500px; }

    /* Cards & Pills */
    .dc-card {
        background: #131c2e; border: 1px solid #1e293b; border-radius: 18px; padding: 16px; margin-bottom: 12px;
    }
    .dc-badge {
        display:inline-block; padding:4px 12px; border-radius:999px; font-size:12px; font-weight:700;
        background:#0f172a; border:1px solid #1e293b; color:#10b981;
    }
    .dc-score-box {
        background:#131c2e; border:1.5px solid #1e293b; border-radius:16px; padding:14px 12px; text-align:center;
    }
    .dc-score-box.active {
        border-color:#10b981; box-shadow:0 0 18px rgba(16,185,129,0.2);
    }
    .dc-slot {
        background:#0d1526; border:1.5px dashed #334155; border-radius:12px; padding:10px 6px;
        text-align:center; font-size:14px; font-weight:700; color:#64748b;
    }
    .dc-slot.filled {
        background:rgba(16,185,129,0.12); border:1.5px solid #10b981; color:#6ee7b7;
    }
    .dc-checkout {
        background:rgba(245,158,11,0.12); border:1px solid rgba(245,158,11,0.5);
        color:#fbbf24; border-radius:12px; padding:9px 12px; font-size:13px; font-weight:700; text-align:center;
        margin-top:10px;
    }
    .dc-kpi {
        background:#131c2e; border:1px solid #1e293b; border-radius:14px; padding:14px; height:100%;
    }
    .dc-kpi-label {
        font-size:10px; font-weight:700; color:#94a3b8; letter-spacing:0.06em; text-transform:uppercase;
    }
    .dc-kpi-val {
        font-size:24px; font-weight:900; margin-top:4px; line-height:1.1;
    }
    .dc-kpi-sub {
        font-size:11px; color:#10b981; font-weight:600; margin-top:4px;
    }

    /* Streamlit Button Styling */
    .stButton > button {
        border-radius: 12px !important; font-weight: 700 !important;
        border: 1px solid #263349 !important; background-color: #162033 !important; color: #f8fafc !important;
        padding: 0.45rem 0.25rem !important; min-height: 44px !important;
    }
    .stButton > button:hover { border-color: #10b981 !important; color: #10b981 !important; }
    .stButton > button[kind="primary"] {
        background-color: #10b981 !important; border-color: #10b981 !important; color: #052e16 !important;
    }
    .stButton > button[kind="primary"]:hover {
        background-color: #34d399 !important; border-color: #34d399 !important; color: #052e16 !important;
    }
</style>
""", unsafe_allow_html=True)

# ==============================================================================
# SESSION STATE BOOTSTRAP
# ==============================================================================
if "data_loaded" not in st.session_state:
    players, t_games, c_games = load_all_data()
    st.session_state.players = players
    st.session_state.training_games = t_games
    st.session_state.classic_games = c_games
    st.session_state.active_player_id = players[0]["id"]
    st.session_state.training_active = None
    st.session_state.classic_active = None
    st.session_state.classic_summary = None
    st.session_state.classic_mult = 1
    st.session_state.classic_visit_darts = []
    st.session_state.data_loaded = True


def get_player_name(pid: str) -> str:
    for p in st.session_state.players:
        if p["id"] == pid:
            return p["name"]
    return "Giocatore"


def get_player_counts(pid: str) -> Tuple[int, int]:
    t_cnt = sum(1 for g in st.session_state.training_games if g["player_id"] == pid)
    c_cnt = sum(1 for g in st.session_state.classic_games if g["player_id"] == pid)
    return t_cnt, c_cnt


def persist():
    save_all_data(st.session_state.players, st.session_state.training_games, st.session_state.classic_games)


# ==============================================================================
# MAIN TABS: GIOCA / STORICO / STATISTICHE
# ==============================================================================
tab_play, tab_history, tab_stats = st.tabs(["🎯 Gioca", "🕘 Storico", "📊 Statistiche"])

# ------------------------------------------------------------------------------
# TAB 1: GIOCA
# ------------------------------------------------------------------------------
with tab_play:
    # Show Victory Summary Screen right after a Classic match finishes
    if st.session_state.classic_summary is not None:
        sm = st.session_state.classic_summary
        p0, p1 = sm["p0"], sm["p1"]
        rows_html = "".join([
            render_comparison_bar("Three-Dart Average", f"{p0['avg']:.2f}", f"{p1['avg']:.2f}", p0["avg"], p1["avg"]),
            render_comparison_bar("First Nine Average", f"{p0['first9']:.2f}", f"{p1['first9']:.2f}", p0["first9"], p1["first9"]),
            render_comparison_bar("180s", str(p0["s180"]), str(p1["s180"]), p0["s180"], p1["s180"]),
            render_comparison_bar("140+", str(p0["s140"]), str(p1["s140"]), p0["s140"], p1["s140"]),
            render_comparison_bar("100+", str(p0["s100"]), str(p1["s100"]), p0["s100"], p1["s100"]),
            render_comparison_bar("Checkout Attempts", f"{p0['co_hit']}/{p0['co_attempts']}", f"{p1['co_hit']}/{p1['co_attempts']}", p0["co_attempts"], p1["co_attempts"]),
            render_comparison_bar("Checkout Success", f"{p0['co_pct']:.0f}%", f"{p1['co_pct']:.0f}%", p0["co_pct"], p1["co_pct"]),
            render_comparison_bar("Highest Checkout", str(p0["high_co"]), str(p1["high_co"]), p0["high_co"], p1["high_co"]),
        ])
        st.markdown(f"""
        <div class="dc-card" style="text-align:center;padding:24px 18px;">
          <div style="width:52px;height:52px;margin:0 auto 12px;border-radius:14px;background:rgba(245,158,11,0.14);border:1px solid rgba(245,158,11,0.4);display:flex;align-items:center;justify-content:center;font-size:24px;">🏆</div>
          <div style="font-size:24px;font-weight:900;color:#ffffff;">Vince {sm['winner']}!</div>
          <div style="font-size:13px;color:#94a3b8;margin-bottom:18px;">{sm['game_type']} • {sm['variant']}</div>
          <div style="background:#0d1526;border:1px solid #1e293b;border-radius:14px;padding:16px;text-align:left;">
            <div style="display:flex;justify-content:space-between;font-size:11px;font-weight:800;letter-spacing:0.06em;border-bottom:1px solid #1e293b;padding-bottom:8px;margin-bottom:14px;">
              <span style="color:#ffffff;">{p0['name'].upper()}</span>
              <span style="color:#38bdf8;">{p1['name'].upper()}</span>
            </div>
            {rows_html}
          </div>
        </div>
        """, unsafe_allow_html=True)

        if st.button("Nuova Partita", use_container_width=True, type="primary"):
            st.session_state.classic_summary = None
            st.rerun()
        if st.button("Vedi Statistiche", use_container_width=True):
            st.session_state.classic_summary = None
            st.info("Apri la scheda **📊 Statistiche** qui sopra.")
            st.rerun()

    # Active Training Game Screen
    elif st.session_state.training_active is not None:
        tg = st.session_state.training_active
        idx = tg["idx"]
        target = tg["targets"][idx]
        is_bull = target == "BULL"
        total_so_far = sum(r["score"] for r in tg["rounds"]) + sum(tg["current_darts"])

        c_top1, c_top2 = st.columns([2, 1])
        c_top1.markdown(f"<span style='font-size:13px;color:#cbd5e1;font-weight:600;'>Round {idx + 1} / 21</span>", unsafe_allow_html=True)
        c_top2.markdown(f"<div style='text-align:right;font-size:13px;color:#10b981;font-weight:700;'>Punteggio: {total_so_far}</div>", unsafe_allow_html=True)
        st.progress(idx / 21.0)

        slots_html = ""
        for s_i in range(3):
            if s_i < len(tg["current_darts"]):
                val = tg["current_darts"][s_i]
                slots_html += f'<div class="dc-slot filled">{val} pt</div>'
            else:
                slots_html += f'<div class="dc-slot">{s_i + 1}ª</div>'

        max_pts = "max 6 punti" if is_bull else "max 9 punti"
        st.markdown(f"""
        <div class="dc-card" style="text-align:center;padding:22px 16px;">
          <div style="font-size:11px;font-weight:700;color:#94a3b8;letter-spacing:0.08em;">BERSAGLIO ATTUALE</div>
          <div style="font-size:58px;font-weight:900;color:#ffffff;line-height:1.1;margin:8px 0;">{target}</div>
          <div style="font-size:13px;color:#10b981;font-weight:600;margin-bottom:16px;">Colpisci il numero {target} ({max_pts})</div>
          <div style="display:grid;grid-template-columns:repeat(3,1fr);gap:10px;">
            {slots_html}
          </div>
        </div>
        """, unsafe_allow_html=True)

        def add_training_dart(pts: int):
            tg["current_darts"].append(pts)
            if len(tg["current_darts"]) == 3:
                tg["rounds"].append({"target": target, "darts": list(tg["current_darts"]), "score": sum(tg["current_darts"])})
                tg["current_darts"] = []
                tg["idx"] += 1
                if tg["idx"] >= len(tg["targets"]):
                    total_score = sum(r["score"] for r in tg["rounds"])
                    total_misses = sum(1 for r in tg["rounds"] for d in r["darts"] if d == 0)
                    game = {
                        "id": str(uuid.uuid4())[:8],
                        "player_id": st.session_state.active_player_id,
                        "date": datetime.now().strftime("%Y-%m-%d %H:%M"),
                        "total_score": total_score,
                        "total_misses": total_misses,
                        "total_darts": 63,
                        "rounds": tg["rounds"],
                    }
                    st.session_state.training_games.insert(0, game)
                    st.session_state.training_active = None
                    persist()
                    st.success(f"Partita completata! Punteggio finale: **{total_score}**")

        if is_bull:
            c1, c2, c3 = st.columns(3)
            if c1.button("Miss\n0 pt", use_container_width=True): add_training_dart(0); st.rerun()
            if c2.button("Bull\n+1 pt", use_container_width=True, type="primary"): add_training_dart(1); st.rerun()
            if c3.button("Bullseye\n+2 pt", use_container_width=True): add_training_dart(2); st.rerun()
        else:
            r1_c1, r1_c2 = st.columns(2)
            if r1_c1.button("Miss (0 pt)", use_container_width=True): add_training_dart(0); st.rerun()
            if r1_c2.button("Singola (+1 pt)", use_container_width=True, type="primary"): add_training_dart(1); st.rerun()
            r2_c1, r2_c2 = st.columns(2)
            if r2_c1.button("Doppia (+2 pt)", use_container_width=True): add_training_dart(2); st.rerun()
            if r2_c2.button("Tripla (+3 pt)", use_container_width=True): add_training_dart(3); st.rerun()

        b1, b2 = st.columns([3, 1])
        if b1.button("Annulla freccia", use_container_width=True):
            if tg["current_darts"]:
                tg["current_darts"].pop()
            elif tg["rounds"]:
                last_r = tg["rounds"].pop()
                tg["idx"] -= 1
                tg["current_darts"] = last_r["darts"][:-1]
            st.rerun()
        if b2.button("Esci", use_container_width=True):
            st.session_state.training_active = None
            st.rerun()

    # Active Classic Game Screen (Exact Scoreboard + 3-Slot Visit + 1-20 Keypad)
    elif st.session_state.classic_active is not None:
        cg = st.session_state.classic_active
        p0, p1 = cg["players"]
        turn = cg["turn"]
        active_p = cg["players"][turn]
        v_darts = st.session_state.classic_visit_darts
        visit_pts = sum(d["pts"] for d in v_darts)
        live_rem = max(0, active_p["remaining"] - visit_pts)

        # Header badge + Esci
        h1, h2 = st.columns([3, 1])
        h1.markdown(f"<span class='dc-badge'>{cg['game_type']} • {cg['variant']}</span>", unsafe_allow_html=True)
        if h2.button("Esci", use_container_width=True):
            st.session_state.classic_active = None
            st.session_state.classic_visit_darts = []
            st.rerun()

        # Two-player Scoreboards
        def p_avg(pl):
            return (sum(pl["visits"]) / max(1, pl["darts"])) * 3 if pl["darts"] > 0 else 0.0

        sc1, sc2 = st.columns(2)
        with sc1:
            rem0 = live_rem if turn == 0 else p0["remaining"]
            cls0 = "dc-score-box active" if turn == 0 else "dc-score-box"
            st.markdown(f"""
            <div class="{cls0}">
              <div style="font-size:12px;font-weight:700;color:#ffffff;text-align:left;">{p0['name']}</div>
              <div style="font-size:38px;font-weight:900;color:{'#ffffff' if turn == 0 else '#cbd5e1'};margin:4px 0;">{rem0}</div>
              <div style="display:flex;justify-content:space-between;font-size:11px;color:#94a3b8;">
                <span>Avg: {p_avg(p0):.1f}</span><span>{p0['darts'] + (len(v_darts) if turn == 0 else 0)} fr.</span>
              </div>
            </div>
            """, unsafe_allow_html=True)
        with sc2:
            rem1 = live_rem if turn == 1 else p1["remaining"]
            cls1 = "dc-score-box active" if turn == 1 else "dc-score-box"
            st.markdown(f"""
            <div class="{cls1}">
              <div style="font-size:12px;font-weight:700;color:#cbd5e1;text-align:left;">{p1['name']}</div>
              <div style="font-size:38px;font-weight:900;color:{'#ffffff' if turn == 1 else '#cbd5e1'};margin:4px 0;">{rem1}</div>
              <div style="display:flex;justify-content:space-between;font-size:11px;color:#94a3b8;">
                <span>Avg: {p_avg(p1):.1f}</span><span>{p1['darts'] + (len(v_darts) if turn == 1 else 0)} fr.</span>
              </div>
            </div>
            """, unsafe_allow_html=True)

        # Current Visit 3 Slots + Checkout Hint
        slot_html = ""
        for i in range(3):
            if i < len(v_darts):
                slot_html += f'<div class="dc-slot filled">{v_darts[i]["label"]}</div>'
            else:
                slot_html += '<div class="dc-slot">-</div>'

        hint = get_checkout_hint(live_rem, cg["variant"])
        hint_html = f'<div class="dc-checkout">Chiusura consigliata ({live_rem}): {hint}</div>' if hint else ""

        st.markdown(f"""
        <div class="dc-card" style="margin-top:10px;padding:12px 14px;">
          <div style="display:flex;justify-content:space-between;font-size:12px;font-weight:700;margin-bottom:8px;">
            <span style="color:#10b981;">Turno di {active_p['name']}</span>
            <span style="color:#fbbf24;">Visita: {visit_pts} pt</span>
          </div>
          <div style="display:grid;grid-template-columns:repeat(3,1fr);gap:8px;">
            {slot_html}
          </div>
          {hint_html}
        </div>
        """, unsafe_allow_html=True)

        def build_player_summary(pl):
            avg = (sum(pl["visits"]) / max(1, pl["darts"])) * 3 if pl["darts"] > 0 else 0.0
            first9_darts = min(9, pl["darts"])
            first9_pts = sum(pl["visits"][:3])
            first9 = (first9_pts / max(1, first9_darts)) * 3 if first9_darts > 0 else 0.0
            co_pct = (pl["co_hit"] / pl["co_attempts"] * 100) if pl["co_attempts"] > 0 else 0.0
            return {
                "name": pl["name"], "avg": round(avg, 2), "first9": round(first9, 2),
                "s180": pl["s180"], "s140": pl["s140"], "s100": pl["s100"],
                "co_attempts": pl["co_attempts"], "co_hit": pl["co_hit"],
                "co_pct": round(co_pct, 1), "high_co": pl["high_co"],
            }

        def finish_classic(winner_idx: int):
            winner = cg["players"][winner_idx]
            s0 = build_player_summary(p0)
            s1 = build_player_summary(p1)
            st.session_state.classic_games.insert(0, {
                "id": str(uuid.uuid4())[:8],
                "player_id": st.session_state.active_player_id,
                "opponent_name": p1["name"],
                "winner": winner["name"],
                "date": datetime.now().strftime("%Y-%m-%d %H:%M"),
                "game_type": cg["game_type"],
                "variant": cg["variant"],
                "stats": {**s0, "darts": p0["darts"]},
            })
            st.session_state.classic_summary = {
                "winner": winner["name"], "game_type": cg["game_type"], "variant": cg["variant"], "p0": s0, "p1": s1,
            }
            st.session_state.classic_active = None
            st.session_state.classic_visit_darts = []
            st.session_state.classic_mult = 1
            persist()

        def commit_classic_visit(darts_list: List[Dict], won: bool = False):
            pts = sum(d["pts"] for d in darts_list)
            darts_used = len(darts_list)
            if active_p["remaining"] <= 170 and cg["variant"] != "Direct":
                active_p["co_attempts"] += 1
            # Bust check
            bust = False
            if pts > active_p["remaining"]:
                bust = True
            elif cg["variant"] != "Direct" and (active_p["remaining"] - pts) == 1:
                bust = True
            elif pts == active_p["remaining"] and cg["variant"] != "Direct" and not won:
                # Last dart must be double/50
                last = darts_list[-1]
                if not (last["mult"] == 2 or last["base"] == 50):
                    bust = True

            actual_pts = 0 if bust else pts
            active_p["visits"].append(actual_pts)
            active_p["darts"] += darts_used
            active_p["remaining"] -= actual_pts
            if actual_pts == 180: active_p["s180"] += 1
            elif actual_pts >= 140: active_p["s140"] += 1
            elif actual_pts >= 100: active_p["s100"] += 1

            st.session_state.classic_visit_darts = []
            st.session_state.classic_mult = 1

            if active_p["remaining"] == 0:
                active_p["co_hit"] += 1
                active_p["high_co"] = max(active_p["high_co"], actual_pts)
                finish_classic(turn)
                return

            cg["turn"] = 1 - turn
            if cg["players"][cg["turn"]]["is_bot"]:
                bot = cg["players"][cg["turn"]]
                b_pts, b_darts, b_att, b_won = simulate_bot_visit(
                    bot["remaining"], cg["bot_cfg"]["avg"], cg["bot_cfg"]["co"], cg["variant"]
                )
                bot["visits"].append(b_pts)
                bot["darts"] += b_darts
                bot["co_attempts"] += b_att
                bot["remaining"] -= b_pts
                if b_pts == 180: bot["s180"] += 1
                elif b_pts >= 140: bot["s140"] += 1
                elif b_pts >= 100: bot["s100"] += 1
                if b_won:
                    bot["co_hit"] += 1
                    bot["high_co"] = max(bot["high_co"], b_pts)
                    finish_classic(cg["turn"])
                    return
                cg["turn"] = 1 - cg["turn"]

        def throw_classic_dart(base: int):
            mult = 1 if base in (0, 25, 50) else st.session_state.classic_mult
            pts = base * mult
            label = format_dart_label(mult, base)
            st.session_state.classic_visit_darts.append({"base": base, "mult": mult, "pts": pts, "label": label})
            st.session_state.classic_mult = 1
            new_total = sum(d["pts"] for d in st.session_state.classic_visit_darts)
            rem = active_p["remaining"] - new_total
            # Immediate finish / bust / 3 darts check
            if rem == 0:
                is_double_finish = (mult == 2 or base == 50) if cg["variant"] != "Direct" else True
                commit_classic_visit(st.session_state.classic_visit_darts, won=is_double_finish)
            elif rem < 0 or (cg["variant"] != "Direct" and rem == 1):
                commit_classic_visit(st.session_state.classic_visit_darts, won=False)
            elif len(st.session_state.classic_visit_darts) == 3:
                commit_classic_visit(st.session_state.classic_visit_darts, won=False)

        # Multiplier toggle bar
        m1, m2, m3 = st.columns(3)
        if m1.button("Singolo (x1)", use_container_width=True, type="primary" if st.session_state.classic_mult == 1 else "secondary"):
            st.session_state.classic_mult = 1; st.rerun()
        if m2.button("Doppio (x2)", use_container_width=True, type="primary" if st.session_state.classic_mult == 2 else "secondary"):
            st.session_state.classic_mult = 2; st.rerun()
        if m3.button("Triplo (x3)", use_container_width=True, type="primary" if st.session_state.classic_mult == 3 else "secondary"):
            st.session_state.classic_mult = 3; st.rerun()

        # 1-20 Keypad (4 rows x 5 columns)
        for row_start in (1, 6, 11, 16):
            cols = st.columns(5)
            for idx_c, num in enumerate(range(row_start, row_start + 5)):
                if cols[idx_c].button(str(num), key=f"kp_{num}", use_container_width=True):
                    throw_classic_dart(num)
                    st.rerun()

        # Bottom row: Miss / 25 / 50 / Annulla
        bc1, bc2, bc3, bc4 = st.columns(4)
        if bc1.button("Miss (0)", use_container_width=True): throw_classic_dart(0); st.rerun()
        if bc2.button("25", use_container_width=True, type="primary"): throw_classic_dart(25); st.rerun()
        if bc3.button("50", use_container_width=True): throw_classic_dart(50); st.rerun()
        if bc4.button("Annulla", use_container_width=True):
            if st.session_state.classic_visit_darts:
                st.session_state.classic_visit_darts.pop()
            st.rerun()

    # Setup Screen (Training / Classica)
    else:
        st.markdown("<div class='dc-card' style='padding:12px 14px;'>", unsafe_allow_html=True)
        mode = st.radio("Modalità", ["Training", "Classica"], horizontal=True, label_visibility="collapsed")

        p_ids = [p["id"] for p in st.session_state.players]
        if st.session_state.active_player_id not in p_ids:
            st.session_state.active_player_id = p_ids[0]
        active_name = get_player_name(st.session_state.active_player_id)
        t_cnt, c_cnt = get_player_counts(st.session_state.active_player_id)

        badge_txt = "1 → 20 → Bull" if mode == "Training" else "501 • Double Out"
        st.markdown(f"""
        <div style="display:flex;justify-content:space-between;align-items:center;margin:8px 0 6px;">
          <span style="font-size:11px;font-weight:700;color:#94a3b8;letter-spacing:0.06em;">GIOCATORE ATTIVO</span>
          <span class="dc-badge">{badge_txt}</span>
        </div>
        <div style="background:rgba(16,185,129,0.08);border:1.5px solid #10b981;border-radius:14px;padding:12px 14px;margin-bottom:10px;">
          <div style="font-size:15px;font-weight:800;color:#ffffff;">🟢 {active_name}</div>
          <div style="font-size:11px;color:#94a3b8;margin-top:2px;">{t_cnt} singole • {c_cnt} classiche</div>
        </div>
        """, unsafe_allow_html=True)

        cp1, cp2 = st.columns([3, 1])
        new_p_name = cp1.text_input("Nuovo giocatore", placeholder="Nome nuovo giocatore...", label_visibility="collapsed")
        if cp2.button("+ Aggiungi", use_container_width=True):
            if new_p_name.strip():
                np = {"id": str(uuid.uuid4())[:8], "name": new_p_name.strip(), "created_at": datetime.now().isoformat()}
                st.session_state.players.append(np)
                st.session_state.active_player_id = np["id"]
                persist()
                st.rerun()

        if len(st.session_state.players) > 1:
            sel_pid = st.selectbox(
                "Cambia profilo attivo",
                options=p_ids,
                index=p_ids.index(st.session_state.active_player_id),
                format_func=get_player_name,
                label_visibility="collapsed",
            )
            if sel_pid != st.session_state.active_player_id:
                st.session_state.active_player_id = sel_pid
                st.rerun()

        if mode == "Training":
            if st.button("▶ Inizia Partita", use_container_width=True, type="primary"):
                targets = [str(i) for i in range(1, 21)] + ["BULL"]
                st.session_state.training_active = {"targets": targets, "idx": 0, "current_darts": [], "rounds": []}
                st.rerun()
        else:
            st.markdown("<div style='font-size:11px;font-weight:700;color:#94a3b8;letter-spacing:0.06em;margin-top:10px;'>PUNTEGGIO INIZIALE</div>", unsafe_allow_html=True)
            g_type = st.radio("Punteggio iniziale", [301, 501], index=1, horizontal=True, label_visibility="collapsed")

            st.markdown("<div style='font-size:11px;font-weight:700;color:#94a3b8;letter-spacing:0.06em;margin-top:6px;'>VARIANTE REGOLE</div>", unsafe_allow_html=True)
            variant = st.radio("Variante", ["Direct", "Double Out", "D. In / D. Out"], index=1, horizontal=True, label_visibility="collapsed")

            st.markdown("<div style='font-size:11px;font-weight:700;color:#94a3b8;letter-spacing:0.06em;margin-top:6px;'>AVVERSARIO</div>", unsafe_allow_html=True)
            opp_type = st.radio("Avversario", ["Locale (vs Profilo)", "vs Bot"], index=1, horizontal=True, label_visibility="collapsed")

            if opp_type == "vs Bot":
                bot_lvl = st.select_slider("Livello Bot", options=list(BOT_LEVELS.keys()), value="Intermedio", label_visibility="collapsed")
                defaults = BOT_LEVELS[bot_lvl]
                bot_avg = st.slider("Media (3 frecce)", min_value=20, max_value=110, value=defaults["avg"])
                bot_co = st.slider("Checkout %", min_value=5, max_value=80, value=defaults["co"])
                bot_cfg = {"avg": bot_avg, "co": bot_co}
                opp_name = f"Bot ({bot_lvl})"
                opp_is_bot = True
            else:
                other_players = [p for p in st.session_state.players if p["id"] != st.session_state.active_player_id]
                opp_name = st.selectbox("Seleziona avversario", [p["name"] for p in other_players]) if other_players else "Ospite"
                bot_cfg = None
                opp_is_bot = False

            if st.button("▶ Inizia Partita", use_container_width=True, type="primary"):
                def init_p(name, is_bot=False):
                    return {
                        "name": name, "is_bot": is_bot, "remaining": g_type,
                        "visits": [], "darts": 0, "co_attempts": 0, "co_hit": 0, "high_co": 0,
                        "s180": 0, "s140": 0, "s100": 0,
                    }
                st.session_state.classic_active = {
                    "game_type": g_type, "variant": variant, "bot_cfg": bot_cfg, "turn": 0,
                    "players": [init_p(active_name), init_p(opp_name, opp_is_bot)],
                }
                st.session_state.classic_visit_darts = []
                st.session_state.classic_mult = 1
                st.rerun()

        st.markdown("</div>", unsafe_allow_html=True)

# ------------------------------------------------------------------------------
# TAB 2: STORICO
# ------------------------------------------------------------------------------
with tab_history:
    h_mode = st.radio("Mostra storico", ["Training", "Classica"], horizontal=True, label_visibility="collapsed")
    pid = st.session_state.active_player_id

    if h_mode == "Training":
        games = [g for g in st.session_state.training_games if g["player_id"] == pid]
        if not games:
            st.info("Nessuna partita Training registrata per questo profilo.")
        for g in games:
            miss_pct = round((g["total_misses"] / max(1, g["total_darts"])) * 100)
            with st.expander(f"📅 {g['date']}  •  Punti: {g['total_score']}  •  Miss: {miss_pct}%"):
                # Always order targets numerically: 1..20, BULL
                rounds = sorted(
                    g.get("rounds", []),
                    key=lambda r: 21 if str(r["target"]).upper() == "BULL" else int(r["target"]),
                )
                df_r = pd.DataFrame([{"Bersaglio": r["target"], "Frecce": str(r["darts"]), "Totale": r["score"]} for r in rounds])
                st.dataframe(df_r, use_container_width=True, hide_index=True)
                if st.button("Elimina partita", key=f"del_t_{g['id']}"):
                    st.session_state.training_games = [x for x in st.session_state.training_games if x["id"] != g["id"]]
                    persist()
                    st.rerun()
    else:
        games = [g for g in st.session_state.classic_games if g["player_id"] == pid]
        if not games:
            st.info("Nessuna partita Classica registrata per questo profilo.")
        for g in games:
            s = g.get("stats", {})
            with st.expander(f"📅 {g['date']}  •  {g['game_type']} ({g['variant']})  •  Vince: {g['winner']}"):
                st.write(f"**Avversario:** {g['opponent_name']}  •  **Media 3 frecce:** {s.get('avg', 0)}  •  **180s:** {s.get('s180', 0)}")
                if st.button("Elimina partita", key=f"del_c_{g['id']}"):
                    st.session_state.classic_games = [x for x in st.session_state.classic_games if x["id"] != g["id"]]
                    persist()
                    st.rerun()

# ------------------------------------------------------------------------------
# TAB 3: STATISTICHE
# ------------------------------------------------------------------------------
with tab_stats:
    s_mode = st.radio("Statistiche", ["Classica", "Training"], horizontal=True, label_visibility="collapsed")
    pid = st.session_state.active_player_id
    p_name = get_player_name(pid)

    if s_mode == "Training":
        games = [g for g in st.session_state.training_games if g["player_id"] == pid]
        if not games:
            st.info("Gioca almeno una partita Training per vedere le statistiche.")
        else:
            n_games = len(games)
            best_score = max(g["total_score"] for g in games)
            avg_score = sum(g["total_score"] for g in games) / n_games
            avg_prec = 100 - (sum((g["total_misses"] / max(1, g["total_darts"])) * 100 for g in games) / n_games)

            k1, k2 = st.columns(2)
            k1.markdown(f'<div class="dc-kpi"><div class="dc-kpi-label">PARTITE GIOCATE</div><div class="dc-kpi-val" style="color:#fff;">{n_games}</div></div>', unsafe_allow_html=True)
            k2.markdown(f'<div class="dc-kpi"><div class="dc-kpi-label">MIGLIOR PUNTEGGIO</div><div class="dc-kpi-val" style="color:#10b981;">{best_score}</div></div>', unsafe_allow_html=True)
            st.write("")
            k3, k4 = st.columns(2)
            k3.markdown(f'<div class="dc-kpi"><div class="dc-kpi-label">MEDIA PUNTEGGIO</div><div class="dc-kpi-val" style="color:#fbbf24;">{avg_score:.1f}</div></div>', unsafe_allow_html=True)
            k4.markdown(f'<div class="dc-kpi"><div class="dc-kpi-label">PRECISIONE MEDIA</div><div class="dc-kpi-val" style="color:#38bdf8;">{avg_prec:.0f}%</div></div>', unsafe_allow_html=True)
            st.write("")

            # Line chart scaled 0 -> 125
            ordered = list(reversed(games))
            fig = go.Figure()
            fig.add_trace(go.Scatter(
                x=[g["date"][5:10] for g in ordered],
                y=[g["total_score"] for g in ordered],
                mode="lines+markers",
                line=dict(color="#10b981", width=3),
                marker=dict(size=8, color="#10b981"),
            ))
            fig.update_layout(
                title=dict(text="Andamento punteggi", font=dict(size=14, color="#fff")),
                yaxis=dict(range=[0, 125], dtick=20, gridcolor="#1e293b", zeroline=False),
                xaxis=dict(gridcolor="rgba(0,0,0,0)"),
                paper_bgcolor="#131c2e",
                plot_bgcolor="#131c2e",
                font=dict(color="#94a3b8", size=11),
                height=250,
                margin=dict(l=30, r=16, t=42, b=28),
            )
            st.plotly_chart(fig, use_container_width=True)

            # Combined 21-target average SVG dartboard
            target_totals: Dict[str, List[int]] = {str(i): [] for i in range(1, 21)}
            target_totals["BULL"] = []
            for g in games:
                for r in g.get("rounds", []):
                    key = str(r["target"]).upper()
                    if key in target_totals:
                        target_totals[key].append(int(r["score"]))
            target_avgs = {k: (sum(v) / len(v) if v else None) for k, v in target_totals.items()}

            st.markdown(f"""
            <div class="dc-card">
              <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;">
                <span style="font-size:14px;font-weight:800;color:#fff;">Mappa bersagli</span>
                <span style="font-size:11px;color:#94a3b8;">Tocca un settore</span>
              </div>
              {build_dartboard_svg(target_avgs)}
              <div style="text-align:center;font-size:11px;color:#cbd5e1;margin-top:8px;">
                🔴 &lt; 3 &nbsp;•&nbsp; 🟡 3 – 6 &nbsp;•&nbsp; 🟢 &gt; 6
              </div>
            </div>
            """, unsafe_allow_html=True)

    else:
        games = [g for g in st.session_state.classic_games if g["player_id"] == pid]
        if not games:
            st.info("Gioca almeno una partita Classica per vedere le statistiche.")
        else:
            n_games = len(games)
            wins = sum(1 for g in games if g["winner"] == p_name)
            win_pct = round(wins / n_games * 100)
            darts_list = [g["stats"].get("darts", 0) for g in games if g["winner"] == p_name and g["stats"].get("darts", 0) > 0]
            best_leg = f"{min(darts_list)} fr." if darts_list else "-"

            avg_3d = sum(g["stats"].get("avg", 0) for g in games) / n_games
            avg_f9 = sum(g["stats"].get("first9", 0) for g in games) / n_games
            s180 = sum(g["stats"].get("s180", 0) for g in games)
            s140 = sum(g["stats"].get("s140", 0) for g in games)
            s100 = sum(g["stats"].get("s100", 0) for g in games)
            co_att = sum(g["stats"].get("co_attempts", 0) for g in games)
            co_hit = sum(g["stats"].get("co_hit", 0) for g in games)
            high_co = max(g["stats"].get("high_co", 0) for g in games)
            co_pct = round(co_hit / co_att * 100) if co_att > 0 else 0

            # Top Row: Vinte/Giocate & Best Leg
            t1, t2 = st.columns(2)
            t1.markdown(f'<div class="dc-kpi"><div class="dc-kpi-label">VINTE / GIOCATE</div><div class="dc-kpi-val" style="color:#fff;">{wins} / {n_games}</div><div class="dc-kpi-sub">{win_pct}% vittorie</div></div>', unsafe_allow_html=True)
            t2.markdown(f'<div class="dc-kpi"><div class="dc-kpi-label">BEST LEG</div><div class="dc-kpi-val" style="color:#38bdf8;">{best_leg}</div><div class="dc-kpi-sub" style="color:#94a3b8;">Min frecce</div></div>', unsafe_allow_html=True)

            # Personal Stats Grid (No opponent comparison)
            st.markdown(f"""
            <div class="dc-card" style="margin-top:12px;">
              <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:12px;">
                <span style="font-size:11px;font-weight:800;color:#fff;letter-spacing:0.06em;">STATISTICHE PERSONALI</span>
                <span style="font-size:11px;font-weight:800;color:#10b981;">{p_name.upper()}</span>
              </div>
              <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
                <div class="dc-kpi"><div class="dc-kpi-label">THREE-DART AVG</div><div class="dc-kpi-val" style="color:#fff;">{avg_3d:.2f}</div></div>
                <div class="dc-kpi"><div class="dc-kpi-label">FIRST NINE AVG</div><div class="dc-kpi-val" style="color:#38bdf8;">{avg_f9:.2f}</div></div>
                <div class="dc-kpi"><div class="dc-kpi-label">180S</div><div class="dc-kpi-val" style="color:#fbbf24;">{s180}</div></div>
                <div class="dc-kpi"><div class="dc-kpi-label">140+</div><div class="dc-kpi-val" style="color:#10b981;">{s140}</div></div>
                <div class="dc-kpi"><div class="dc-kpi-label">100+</div><div class="dc-kpi-val" style="color:#10b981;">{s100}</div></div>
                <div class="dc-kpi"><div class="dc-kpi-label">CHECKOUT TENTATIVI</div><div class="dc-kpi-val" style="color:#fff;">{co_hit}/{co_att}</div></div>
                <div class="dc-kpi"><div class="dc-kpi-label">CHECKOUT %</div><div class="dc-kpi-val" style="color:#10b981;">{co_pct}%</div></div>
                <div class="dc-kpi"><div class="dc-kpi-label">HIGHEST CHECKOUT</div><div class="dc-kpi-val" style="color:#fbbf24;">{high_co}</div></div>
              </div>
            </div>
            """, unsafe_allow_html=True)

            # Andamento Media 3 Frecce Chart
            ordered = list(reversed(games))
            fig_c = go.Figure()
            fig_c.add_trace(go.Scatter(
                x=[g["date"][5:10] for g in ordered],
                y=[g["stats"].get("avg", 0) for g in ordered],
                mode="lines+markers",
                line=dict(color="#0ea5e9", width=3),
                marker=dict(size=9, color="#0ea5e9"),
            ))
            fig_c.update_layout(
                title=dict(text="Andamento Media 3 Frecce", font=dict(size=14, color="#fff")),
                yaxis=dict(range=[0, max(90, max(g["stats"].get("avg", 0) for g in ordered) + 10)], dtick=10, gridcolor="#1e293b", zeroline=False),
                xaxis=dict(gridcolor="rgba(0,0,0,0)"),
                paper_bgcolor="#131c2e",
                plot_bgcolor="#131c2e",
                font=dict(color="#94a3b8", size=11),
                height=250,
                margin=dict(l=30, r=16, t=42, b=28),
            )
            st.plotly_chart(fig_c, use_container_width=True)

    # Excel Backup / Restore
    st.divider()
    st.markdown("#### 💾 Backup Excel (`darts_data.xlsx`)")
    if os.path.exists(EXCEL_FILE):
        with open(EXCEL_FILE, "rb") as f:
            st.download_button(
                "📥 Scarica Excel (.xlsx)",
                data=f.read(),
                file_name="darts_data.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
    uploaded = st.file_uploader("Importa backup Excel (.xlsx)", type=["xlsx"])
    if uploaded is not None:
        with open(EXCEL_FILE, "wb") as f:
            f.write(uploaded.getvalue())
        players, t_games, c_games = load_all_data()
        st.session_state.players = players
        st.session_state.training_games = t_games
        st.session_state.classic_games = c_games
        st.success("Backup Excel importato con successo!")
        st.rerun()