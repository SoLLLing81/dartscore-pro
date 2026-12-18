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
    "Intermedio": {"avg": 58, "co": 28},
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
    """Generate an interactive-style SVG dartboard where each number 1-20 & Bull uses its combined average."""
    cx, cy = 170, 170
    r_num = 152
    r_outer = 132
    r_bull = 26

    svg_parts = [
        '<svg viewBox="0 0 340 340" style="width:100%;max-width:340px;margin:auto;display:block;">',
        f'<circle cx="{cx}" cy="{cy}" r="165" fill="#0f172a" stroke="#334155" stroke-width="2"/>',
    ]

    for i, num in enumerate(DARTBOARD_NUMBERS):
        start_deg = -90 - 9 + i * 18
        end_deg = start_deg + 18
        a1 = math.radians(start_deg)
        a2 = math.radians(end_deg)
        x1, y1 = cx + r_outer * math.cos(a1), cy + r_outer * math.sin(a1)
        x2, y2 = cx + r_outer * math.cos(a2), cy + r_outer * math.sin(a2)
        ix1, iy1 = cx + r_bull * math.cos(a1), cy + r_bull * math.sin(a1)
        ix2, iy2 = cx + r_bull * math.cos(a2), cy + r_bull * math.sin(a2)

        avg = target_avgs.get(str(num))
        fill = color_for_training_avg(avg)
        label = f"{num}: {avg:.2f}" if avg is not None else f"{num}: -"

        path = (
            f'M {ix1:.2f} {iy1:.2f} L {x1:.2f} {y1:.2f} '
            f'A {r_outer} {r_outer} 0 0 1 {x2:.2f} {y2:.2f} '
            f'L {ix2:.2f} {iy2:.2f} '
            f'A {r_bull} {r_bull} 0 0 0 {ix1:.2f} {iy1:.2f} Z'
        )
        svg_parts.append(
            f'<path d="{path}" fill="{fill}" stroke="#0f172a" stroke-width="1.5">'
            f'<title>{label}</title></path>'
        )

        # Number label outside ring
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
        f'<circle cx="{cx}" cy="{cy}" r="{r_bull}" fill="{bull_fill}" stroke="#0f172a" stroke-width="2">'
        f'<title>{bull_title}</title></circle>'
    )
    svg_parts.append(
        f'<text x="{cx}" y="{cy + 4}" fill="#0f172a" font-size="10" font-weight="800" text-anchor="middle">B</text>'
    )
    svg_parts.append("</svg>")
    return "\n".join(svg_parts)


# ==============================================================================
# STREAMLIT PAGE CONFIG & CUSTOM CSS (Dark Emerald Theme)
# ==============================================================================
st.set_page_config(
    page_title="Darts Tracker",
    page_icon="🎯",
    layout="centered",
    initial_sidebar_state="collapsed",
)

st.markdown("""
<style>
    .stApp { background-color: #0b1120; color: #f8fafc; }
    .block-container { padding-top: 1.2rem; padding-bottom: 3rem; max-width: 560px; }
    div[data-testid="stMetric"] {
        background: #131c31; border: 1px solid #1e293b; border-radius: 14px; padding: 12px 14px;
    }
    .dart-card {
        background: #131c31; border: 1px solid #1e293b; border-radius: 16px; padding: 14px; margin-bottom: 12px;
    }
    .checkout-pill {
        background: rgba(16, 185, 129, 0.14); border: 1px solid #10b981;
        color: #6ee7b7; border-radius: 12px; padding: 8px 12px; font-weight: 700; text-align: center;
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
    st.session_state.data_loaded = True


def get_player_name(pid: str) -> str:
    for p in st.session_state.players:
        if p["id"] == pid:
            return p["name"]
    return "Giocatore"


def persist():
    save_all_data(st.session_state.players, st.session_state.training_games, st.session_state.classic_games)


# ==============================================================================
# HEADER & PROFILE BAR
# ==============================================================================
st.markdown("### 🎯 Darts Tracker")

p_ids = [p["id"] for p in st.session_state.players]
if st.session_state.active_player_id not in p_ids:
    st.session_state.active_player_id = p_ids[0]

col_p1, col_p2 = st.columns([3, 1])
with col_p1:
    selected_pid = st.selectbox(
        "Profilo attivo",
        options=p_ids,
        index=p_ids.index(st.session_state.active_player_id),
        format_func=get_player_name,
        label_visibility="collapsed",
    )
    st.session_state.active_player_id = selected_pid

with col_p2:
    with st.popover("👤 Profili"):
        new_name = st.text_input("Nuovo profilo", placeholder="Es. Marco")
        if st.button("Aggiungi", use_container_width=True, type="primary"):
            if new_name.strip():
                np = {"id": str(uuid.uuid4())[:8], "name": new_name.strip(), "created_at": datetime.now().isoformat()}
                st.session_state.players.append(np)
                st.session_state.active_player_id = np["id"]
                persist()
                st.rerun()
        if len(st.session_state.players) > 1:
            if st.button("Elimina attivo", use_container_width=True):
                st.session_state.players = [p for p in st.session_state.players if p["id"] != selected_pid]
                st.session_state.active_player_id = st.session_state.players[0]["id"]
                persist()
                st.rerun()

# ==============================================================================
# MAIN TABS: GIOCA / STORICO / STATISTICHE
# ==============================================================================
tab_play, tab_history, tab_stats = st.tabs(["🎯 Gioca", "🕘 Storico", "📊 Statistiche"])

# ------------------------------------------------------------------------------
# TAB 1: GIOCA
# ------------------------------------------------------------------------------
with tab_play:
    mode = st.radio("Modalità", ["Training", "Classica"], horizontal=True, label_visibility="collapsed")

    # ================= TRAINING MODE (1 -> 20 -> BULL) =================
    if mode == "Training":
        if st.session_state.training_active is None:
            st.markdown("<div class='dart-card' style='text-align:center;'>Ordine fisso: <b>1 → 20 → BULL</b></div>", unsafe_allow_html=True)
            if st.button("▶ Inizia Training", use_container_width=True, type="primary"):
                targets = [str(i) for i in range(1, 21)] + ["BULL"]
                st.session_state.training_active = {
                    "targets": targets,
                    "idx": 0,
                    "current_darts": [],
                    "rounds": [],
                }
                st.rerun()
        else:
            tg = st.session_state.training_active
            idx = tg["idx"]
            target = tg["targets"][idx]
            is_bull = target == "BULL"

            st.progress(idx / 21.0, text=f"Bersaglio {idx + 1}/21")
            st.markdown(
                f"<div class='dart-card' style='text-align:center;'>"
                f"<span style='font-size:13px;color:#94a3b8;'>BERSAGLIO ATTUALE</span><br>"
                f"<span style='font-size:48px;font-weight:900;color:#10b981;'>{target}</span><br>"
                f"<span style='font-size:13px;color:#cbd5e1;'>Frecce tirate: {len(tg['current_darts'])}/3</span>"
                f"</div>",
                unsafe_allow_html=True,
            )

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
                if c1.button("Miss (0)", use_container_width=True): add_training_dart(0); st.rerun()
                if c2.button("Bull (1)", use_container_width=True): add_training_dart(1); st.rerun()
                if c3.button("Bullseye (2)", use_container_width=True): add_training_dart(2); st.rerun()
            else:
                c1, c2, c3, c4 = st.columns(4)
                if c1.button("Miss", use_container_width=True): add_training_dart(0); st.rerun()
                if c2.button("Singola (1)", use_container_width=True): add_training_dart(1); st.rerun()
                if c3.button("Doppia (2)", use_container_width=True): add_training_dart(2); st.rerun()
                if c4.button("Tripla (3)", use_container_width=True): add_training_dart(3); st.rerun()

            b1, b2 = st.columns(2)
            if b1.button("↩ Annulla freccia", use_container_width=True):
                if tg["current_darts"]:
                    tg["current_darts"].pop()
                elif tg["rounds"]:
                    last_r = tg["rounds"].pop()
                    tg["idx"] -= 1
                    tg["current_darts"] = last_r["darts"][:-1]
                st.rerun()
            if b2.button("✖ Termina", use_container_width=True):
                st.session_state.training_active = None
                st.rerun()

    # ================= CLASSICA MODE (301 / 501) =================
    else:
        if st.session_state.classic_active is None:
            c1, c2 = st.columns(2)
            g_type = c1.selectbox("Punteggio iniziale", [301, 501], index=1)
            variant = c2.selectbox("Variante", ["Direct", "Double Out", "D. In / D. Out"])

            opp_type = st.radio("Avversario", ["Bot", "Giocatore locale"], horizontal=True)
            if opp_type == "Bot":
                bot_lvl = st.select_slider("Livello Bot", options=list(BOT_LEVELS.keys()), value="Intermedio")
                bot_cfg = BOT_LEVELS[bot_lvl]
                st.caption(f"Media 3 frecce: **{bot_cfg['avg']}** • Checkout: **{bot_cfg['co']}%**")
                opp_name = f"Bot {bot_lvl}"
                opp_is_bot = True
            else:
                other_players = [p for p in st.session_state.players if p["id"] != st.session_state.active_player_id]
                opp_name = st.selectbox("Seleziona avversario", [p["name"] for p in other_players]) if other_players else "Ospite"
                bot_cfg = None
                opp_is_bot = False

            if st.button("▶ Inizia Classica", use_container_width=True, type="primary"):
                def init_p(name, is_bot=False):
                    return {
                        "name": name, "is_bot": is_bot, "remaining": g_type,
                        "visits": [], "darts": 0, "co_attempts": 0, "co_hit": 0, "high_co": 0,
                        "s180": 0, "s140": 0, "s100": 0,
                    }
                st.session_state.classic_active = {
                    "game_type": g_type,
                    "variant": variant,
                    "bot_cfg": bot_cfg,
                    "turn": 0,
                    "players": [init_p(get_player_name(st.session_state.active_player_id)), init_p(opp_name, opp_is_bot)],
                }
                st.rerun()
        else:
            cg = st.session_state.classic_active
            p0, p1 = cg["players"]
            active_p = cg["players"][cg["turn"]]

            col_a, col_b = st.columns(2)
            col_a.metric(p0["name"], p0["remaining"])
            col_b.metric(p1["name"], p1["remaining"])

            hint = get_checkout_hint(active_p["remaining"], cg["variant"])
            if hint:
                st.markdown(f"<div class='checkout-pill'>🎯 Checkout ({active_p['remaining']}): {hint}</div>", unsafe_allow_html=True)

            st.caption(f"Turno di: **{active_p['name']}** • {cg['game_type']} ({cg['variant']})")

            def finish_classic(winner_idx: int):
                winner = cg["players"][winner_idx]
                stats_p0 = {
                    "avg": round((sum(p0["visits"]) / max(1, p0["darts"])) * 3, 2),
                    "first9": round((sum(p0["visits"][:3]) / max(1, min(9, p0["darts"]))) * 3, 2),
                    "s180": p0["s180"], "s140": p0["s140"], "s100": p0["s100"],
                    "co_attempts": p0["co_attempts"], "co_hit": p0["co_hit"], "high_co": p0["high_co"],
                }
                st.session_state.classic_games.insert(0, {
                    "id": str(uuid.uuid4())[:8],
                    "player_id": st.session_state.active_player_id,
                    "opponent_name": p1["name"],
                    "winner": winner["name"],
                    "date": datetime.now().strftime("%Y-%m-%d %H:%M"),
                    "game_type": cg["game_type"],
                    "variant": cg["variant"],
                    "stats": stats_p0,
                })
                st.session_state.classic_active = None
                persist()
                st.success(f"🏆 Vince **{winner['name']}**!")

            with st.form("classic_visit_form", clear_on_submit=True):
                score = st.number_input("Punti visite (3 frecce)", min_value=0, max_value=180, value=0, step=1)
                co_att = st.checkbox("Hai tentato la chiusura in questo turno?") if cg["variant"] != "Direct" and active_p["remaining"] <= 170 else False
                submit = st.form_submit_button("Registra punteggio", use_container_width=True, type="primary")
                if submit:
                    if co_att:
                        active_p["co_attempts"] += 1
                    valid = True
                    if score > active_p["remaining"]:
                        valid = False
                    elif cg["variant"] != "Direct" and (active_p["remaining"] - score) == 1:
                        valid = False
                    if not valid:
                        score = 0
                    active_p["visits"].append(score)
                    active_p["darts"] += 3
                    active_p["remaining"] -= score
                    if score == 180: active_p["s180"] += 1
                    elif score >= 140: active_p["s140"] += 1
                    elif score >= 100: active_p["s100"] += 1

                    if active_p["remaining"] == 0:
                        active_p["co_hit"] += 1
                        active_p["high_co"] = max(active_p["high_co"], score)
                        finish_classic(cg["turn"])
                        st.rerun()
                    else:
                        cg["turn"] = 1 - cg["turn"]
                        # If next player is Bot, simulate immediately
                        if cg["players"][cg["turn"]]["is_bot"]:
                            bot = cg["players"][cg["turn"]]
                            b_pts, b_darts, b_att, b_won = simulate_bot_visit(
                                bot["remaining"], cg["bot_cfg"]["avg"], cg["bot_cfg"]["co"], cg["variant"]
                            )
                            bot["visits"].append(b_pts)
                            bot["darts"] += b_darts
                            bot["co_attempts"] += b_att
                            bot["remaining"] -= b_pts
                            if b_won:
                                bot["co_hit"] += 1
                                finish_classic(cg["turn"])
                            else:
                                cg["turn"] = 1 - cg["turn"]
                        st.rerun()

            if st.button("✖ Termina partita", use_container_width=True):
                st.session_state.classic_active = None
                st.rerun()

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
    s_mode = st.radio("Statistiche", ["Training", "Classica"], horizontal=True, label_visibility="collapsed")
    pid = st.session_state.active_player_id

    if s_mode == "Training":
        games = [g for g in st.session_state.training_games if g["player_id"] == pid]
        if not games:
            st.info("Gioca almeno una partita Training per vedere le statistiche.")
        else:
            avg_score = sum(g["total_score"] for g in games) / len(games)
            best_score = max(g["total_score"] for g in games)
            avg_miss_pct = sum((g["total_misses"] / max(1, g["total_darts"])) * 100 for g in games) / len(games)
            c1, c2, c3 = st.columns(3)
            c1.metric("Media", f"{avg_score:.1f}")
            c2.metric("Record", f"{best_score}")
            c3.metric("Miss %", f"{avg_miss_pct:.0f}%")

            # Line chart scaled 0 -> 125
            ordered = list(reversed(games))
            fig = go.Figure()
            fig.add_trace(go.Scatter(
                x=[g["date"] for g in ordered],
                y=[g["total_score"] for g in ordered],
                mode="lines+markers",
                line=dict(color="#10b981", width=3),
            ))
            fig.update_layout(
                title="Andamento punteggi Training",
                yaxis=dict(range=[0, 125], gridcolor="#1e293b"),
                xaxis=dict(gridcolor="#1e293b"),
                paper_bgcolor="#131c31",
                plot_bgcolor="#131c31",
                font=dict(color="#f8fafc"),
                height=260,
                margin=dict(l=20, r=20, t=40, b=20),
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

            st.markdown("#### Mappa Bersagli (Media per numero)")
            st.markdown(build_dartboard_svg(target_avgs), unsafe_allow_html=True)
            st.caption("🔴 < 3  •  🟡 3 – 6  •  🟢 > 6")

    else:
        games = [g for g in st.session_state.classic_games if g["player_id"] == pid]
        if not games:
            st.info("Gioca almeno una partita Classica per vedere le statistiche.")
        else:
            avg_3d = sum(g["stats"].get("avg", 0) for g in games) / len(games)
            avg_f9 = sum(g["stats"].get("first9", 0) for g in games) / len(games)
            s180 = sum(g["stats"].get("s180", 0) for g in games)
            s140 = sum(g["stats"].get("s140", 0) for g in games)
            s100 = sum(g["stats"].get("s100", 0) for g in games)
            co_att = sum(g["stats"].get("co_attempts", 0) for g in games)
            co_hit = sum(g["stats"].get("co_hit", 0) for g in games)
            high_co = max(g["stats"].get("high_co", 0) for g in games)
            co_pct = (co_hit / co_att * 100) if co_att > 0 else 0.0

            st.markdown("#### Statistiche Personali (Classica)")
            r1 = st.columns(2)
            r1[0].metric("Three-Dart Average", f"{avg_3d:.2f}")
            r1[1].metric("First Nine Average", f"{avg_f9:.2f}")
            r2 = st.columns(3)
            r2[0].metric("180s", s180)
            r2[1].metric("140+", s140)
            r2[2].metric("100+", s100)
            r3 = st.columns(3)
            r3[0].metric("Checkout Attempts", f"{co_hit}/{co_att}")
            r3[1].metric("Checkout Success", f"{co_pct:.1f}%")
            r3[2].metric("Highest Checkout", high_co)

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