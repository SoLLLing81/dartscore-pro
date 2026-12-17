from datetime import datetime
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from game_logic import (
    compute_live_stats,
    get_checkout_suggestion,
    init_match_state,
    play_bot_turn,
    throw_dart,
    undo_last_action,
)
from storage import (
    create_profile,
    delete_profile,
    load_all_data,
    record_match_results,
)

st.set_page_config(
    page_title="DartScore PRO",
    page_icon="🎯",
    layout="centered",
    initial_sidebar_state="collapsed",
)

CUSTOM_CSS = """
<style>
.block-container {
    padding-top: 1.2rem;
    padding-bottom: 3rem;
    max-width: 540px;
}
.top-header {
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding-bottom: 0.6rem;
    border-bottom: 1px solid #1F2937;
    margin-bottom: 1rem;
}
.brand-title {
    font-size: 1.35rem;
    font-weight: 800;
    letter-spacing: -0.02em;
    color: #F9FAFB;
}
.brand-pro {
    color: #10B981;
}
.brand-sub {
    font-size: 0.78rem;
    color: #9CA3AF;
}
.section-card {
    background-color: #111827;
    border: 1px solid #1F2937;
    border-radius: 16px;
    padding: 1rem 1.1rem;
    margin-bottom: 1rem;
}
.bot-card {
    background-color: #111827;
    border: 1px solid #D97706;
    border-radius: 16px;
    padding: 1rem 1.1rem;
    margin-bottom: 1rem;
}
.match-meta {
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-size: 0.85rem;
    color: #9CA3AF;
    margin-bottom: 0.75rem;
}
.player-box {
    background-color: #111827;
    border: 1px solid #1F2937;
    border-radius: 14px;
    padding: 0.75rem;
    margin-bottom: 0.5rem;
}
.player-box-active {
    background-color: #0F241D;
    border: 1.5px solid #10B981;
    border-radius: 14px;
    padding: 0.75rem;
    margin-bottom: 0.5rem;
}
.score-big {
    font-size: 2.3rem;
    font-weight: 800;
    line-height: 1.1;
    color: #F9FAFB;
    margin: 0.2rem 0;
}
.score-muted {
    color: #9CA3AF;
}
.pill-badge {
    display: inline-block;
    background-color: #1F2937;
    color: #D1D5DB;
    font-size: 0.72rem;
    font-weight: 700;
    padding: 0.12rem 0.45rem;
    border-radius: 6px;
    margin-right: 0.25rem;
}
.pill-green {
    background-color: #064E3B;
    color: #34D399;
}
.checkout-bar {
    background-color: #111827;
    border: 1px solid #1F2937;
    border-radius: 14px;
    padding: 0.7rem 0.9rem;
    margin: 0.6rem 0 0.8rem 0;
}
.stat-row {
    background-color: #111827;
    border: 1px solid #1F2937;
    border-radius: 12px;
    padding: 0.7rem 0.9rem;
    margin-bottom: 0.55rem;
}
.stat-header {
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-weight: 700;
    font-size: 0.95rem;
}
.stat-val-main {
    color: #10B981;
    font-size: 1.05rem;
    font-weight: 800;
}
div.stButton > button {
    border-radius: 10px;
    font-weight: 700;
    min-height: 44px;
}
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)


def _init_session():
    if "profiles_df" not in st.session_state or "matches_df" not in st.session_state:
        p_df, m_df, source_label = load_all_data()
        st.session_state["profiles_df"] = p_df
        st.session_state["matches_df"] = m_df
        st.session_state["storage_status"] = source_label

    st.session_state.setdefault("view", "setup")  # "setup" | "match" | "stats"
    st.session_state.setdefault("stats_tab", "Andamento")
    st.session_state.setdefault("start_score", 501)
    st.session_state.setdefault("out_mode", "Double Out")
    st.session_state.setdefault("match_format", "First to (Legs)")
    st.session_state.setdefault("legs_to_win", 3)
    st.session_state.setdefault("challenge_mode", "Giocatori Locali")  # "Giocatori Locali" | "Sfida Bot (AI)"
    st.session_state.setdefault("selected_local_ids", [])
    st.session_state.setdefault("bot_avg", 40)
    st.session_state.setdefault("starter_choice", "Tu")
    st.session_state.setdefault("multiplier_mode", "Single")
    st.session_state.setdefault("match_state", None)
    st.session_state.setdefault("match_saved", False)


def _render_top_bar(subtitle: str, right_btn_label: str, right_target_view: str):
    c1, c2 = st.columns([2.2, 1.3])
    with c1:
        st.markdown(
            f"""
            <div class="top-header" style="border:none;margin:0;padding:0;">
                <div>
                    <div class="brand-title">DartScore <span class="brand-pro">PRO</span></div>
                    <div class="brand-sub">{subtitle}</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c2:
        if st.button(right_btn_label, key=f"nav_{right_target_view}_{subtitle}", use_container_width=True):
            st.session_state["view"] = right_target_view
            st.rerun()
    st.markdown("<hr style='margin:0.6rem 0 1rem 0;border-color:#1F2937;'>", unsafe_allow_html=True)


def _get_bot_level_label(avg: int) -> str:
    if avg <= 38:
        return "Principiante"
    if avg <= 58:
        return "Livello 2"
    if avg <= 72:
        return "Club"
    if avg <= 88:
        return "Livello 4"
    return "Pro PDC"


def _render_setup():
    _render_top_bar("Sync GitHub • Scoreboard", "📊 Storico & Stats", "stats")
    profiles_df = st.session_state["profiles_df"]

    # 1. Punteggio di partenza & modalità chiusura
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown("**1. PUNTEGGIO DI PARTENZA**")
    s_cols = st.columns(3)
    for idx, val in enumerate([301, 501, 701]):
        with s_cols[idx]:
            btn_type = "primary" if st.session_state["start_score"] == val else "secondary"
            if st.button(str(val), key=f"start_{val}", type=btn_type, use_container_width=True):
                st.session_state["start_score"] = val
                st.rerun()

    st.markdown("**MODALITÀ CHIUSURA**", unsafe_allow_html=True)
    o_cols = st.columns(2)
    for idx, mode in enumerate(["Double Out", "Straight Out"]):
        with o_cols[idx]:
            btn_type = "primary" if st.session_state["out_mode"] == mode else "secondary"
            if st.button(mode, key=f"out_{mode}", type=btn_type, use_container_width=True):
                st.session_state["out_mode"] = mode
                st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)

    # 2. Formato partita
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown("**2. FORMATO PARTITA**")
    f_cols = st.columns(2)
    for idx, fmt in enumerate(["First to (Legs)", "Best of (Legs)"]):
        with f_cols[idx]:
            btn_type = "primary" if st.session_state["match_format"] == fmt else "secondary"
            if st.button(fmt, key=f"fmt_{fmt}", type=btn_type, use_container_width=True):
                st.session_state["match_format"] = fmt
                st.rerun()

    l_col1, l_col2, l_col3, l_col4 = st.columns([2.4, 0.8, 0.8, 0.8])
    with l_col1:
        st.markdown("**Primi a vincere / Leg**")
        st.caption(f"Obiettivo: {st.session_state['legs_to_win']} leg")
    with l_col2:
        if st.button("−", key="legs_minus", use_container_width=True):
            st.session_state["legs_to_win"] = max(1, st.session_state["legs_to_win"] - 1)
            st.rerun()
    with l_col3:
        st.markdown(
            f"<div style='text-align:center;font-size:1.3rem;font-weight:800;color:#10B981;padding-top:0.35rem;'>{st.session_state['legs_to_win']}</div>",
            unsafe_allow_html=True,
        )
    with l_col4:
        if st.button("+", key="legs_plus", use_container_width=True):
            st.session_state["legs_to_win"] = min(15, st.session_state["legs_to_win"] + 1)
            st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)

    # 3. Modalità sfida
    hdr_c1, hdr_c2 = st.columns([1.8, 1.2])
    with hdr_c1:
        st.markdown("**3. MODALITÀ SFIDA**")
    with hdr_c2:
        if st.button("+ Nuovo Profilo", key="go_new_profile", use_container_width=True):
            st.session_state["view"] = "stats"
            st.session_state["stats_tab"] = "Profili"
            st.rerun()

    m_cols = st.columns(2)
    for idx, cmode in enumerate(["Giocatori Locali", "Sfida Bot (AI)"]):
        with m_cols[idx]:
            btn_type = "primary" if st.session_state["challenge_mode"] == cmode else "secondary"
            if st.button(cmode, key=f"cmode_{cmode}", type=btn_type, use_container_width=True):
                st.session_state["challenge_mode"] = cmode
                st.rerun()

    if st.session_state["challenge_mode"] == "Giocatori Locali":
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        selected_ids = st.session_state["selected_local_ids"]
        st.markdown(f"**Giocatori in Partita ({len(selected_ids)}/4)**")

        if profiles_df.empty:
            st.info("Nessun profilo salvato. Crea un profilo per iniziare!")
            if st.button("+ Crea il tuo Profilo", key="empty_create_prof", type="primary", use_container_width=True):
                st.session_state["view"] = "stats"
                st.session_state["stats_tab"] = "Profili"
                st.rerun()
        else:
            id_to_name = dict(zip(profiles_df["player_id"].astype(str), profiles_df["nome"].astype(str)))
            if selected_ids:
                for pid in list(selected_ids):
                    if pid in id_to_name:
                        rc1, rc2 = st.columns([3, 1])
                        with rc1:
                            st.markdown(f"🎯 **{id_to_name[pid]}**")
                        with rc2:
                            if st.button("Rimuovi", key=f"rem_sel_{pid}", use_container_width=True):
                                st.session_state["selected_local_ids"].remove(pid)
                                st.rerun()
            else:
                st.caption("Seleziona da 1 a 4 profili salvati qui sotto.")

            st.markdown("**Aggiungi da profili salvati (max 4):**")
            for _, prow in profiles_df.iterrows():
                pid = str(prow["player_id"])
                pname = str(prow["nome"])
                already = pid in selected_ids
                disabled = already or len(selected_ids) >= 4
                label = f"✓ {pname} (già aggiunto)" if already else f"+ Aggiungi {pname}"
                if st.button(label, key=f"add_prof_{pid}", disabled=disabled, use_container_width=True):
                    st.session_state["selected_local_ids"].append(pid)
                    st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)

        can_start = len(st.session_state["selected_local_ids"]) >= 1
        if st.button("▶ INIZIA PARTITA", key="start_local_match", type="primary", disabled=not can_start, use_container_width=True):
            id_to_name = dict(zip(profiles_df["player_id"].astype(str), profiles_df["nome"].astype(str)))
            players_payload = [
                {"player_id": pid, "name": id_to_name[pid], "is_bot": False, "bot_avg": 0}
                for pid in st.session_state["selected_local_ids"]
                if pid in id_to_name
            ]
            cfg = {
                "start_score": st.session_state["start_score"],
                "out_mode": st.session_state["out_mode"],
                "match_format": st.session_state["match_format"],
                "legs_to_win": st.session_state["legs_to_win"],
                "is_bot_match": False,
                "starter_idx": 0,
            }
            st.session_state["match_state"] = init_match_state(cfg, players_payload)
            st.session_state["multiplier_mode"] = "Single"
            st.session_state["match_saved"] = False
            st.session_state["view"] = "match"
            st.rerun()

    else:
        # Sfida Bot (AI)
        st.markdown('<div class="bot-card">', unsafe_allow_html=True)
        b_avg = int(st.session_state["bot_avg"])
        lvl_name = _get_bot_level_label(b_avg)
        hc1, hc2 = st.columns([2.5, 1])
        with hc1:
            st.markdown(f"### 🤖 DartBot • {lvl_name}")
            st.caption("Media obiettivo su 3 frecce")
        with hc2:
            st.markdown(
                f"<div style='text-align:right;font-size:1.7rem;font-weight:800;color:#F59E0B;'>{b_avg}<span style='display:block;font-size:0.7rem;color:#9CA3AF;'>AVG</span></div>",
                unsafe_allow_html=True,
            )

        slider_val = st.slider(
            "Media obiettivo Bot",
            min_value=20,
            max_value=120,
            value=b_avg,
            step=1,
            label_visibility="collapsed",
        )
        if slider_val != b_avg:
            st.session_state["bot_avg"] = slider_val
            st.rerun()

        st.caption("25 (Principiante)  •  65 (Club)  •  110 (Pro PDC)")

        presets = [
            ("Liv.1", 35),
            ("Liv.2", 50),
            ("Liv.3", 65),
            ("Liv.4", 80),
            ("Pro", 98),
        ]
        p_cols = st.columns(5)
        for idx, (p_label, p_val) in enumerate(presets):
            with p_cols[idx]:
                if st.button(f"{p_label}\n~{p_val}", key=f"preset_{p_label}", use_container_width=True):
                    st.session_state["bot_avg"] = p_val
                    st.rerun()

        st.markdown("<hr style='margin:0.8rem 0;border-color:#1F2937;'>", unsafe_allow_html=True)
        sc1, sc2, sc3 = st.columns([1.8, 0.8, 0.8])
        with sc1:
            st.markdown("**Chi inizia il 1° Leg:**")
        with sc2:
            t_type = "primary" if st.session_state["starter_choice"] == "Tu" else "secondary"
            if st.button("Tu", key="start_tu", type=t_type, use_container_width=True):
                st.session_state["starter_choice"] = "Tu"
                st.rerun()
        with sc3:
            b_type = "primary" if st.session_state["starter_choice"] == "Bot" else "secondary"
            if st.button("Bot", key="start_bot", type=b_type, use_container_width=True):
                st.session_state["starter_choice"] = "Bot"
                st.rerun()

        # Seleziona primo profilo o usa Giocatore
        human_id = ""
        human_name = "Giocatore"
        if not profiles_df.empty:
            options = {
                f"{r['nome']}": str(r["player_id"])
                for _, r in profiles_df.iterrows()
            }
            chosen_label = st.selectbox("Il tuo profilo", list(options.keys()))
            human_id = options[chosen_label]
            human_name = chosen_label
        else:
            st.caption("Nessun profilo salvato: giocherai come 'Giocatore' (senza salvataggio storico su profilo).")

        st.markdown("</div>", unsafe_allow_html=True)

        if st.button("▶ INIZIA PARTITA VS BOT", key="start_bot_match", type="primary", use_container_width=True):
            players_payload = [
                {"player_id": human_id, "name": human_name, "is_bot": False, "bot_avg": 0},
                {"player_id": "BOT", "name": f"DartBot ({st.session_state['bot_avg']})", "is_bot": True, "bot_avg": st.session_state["bot_avg"]},
            ]
            starter_idx = 0 if st.session_state["starter_choice"] == "Tu" else 1
            cfg = {
                "start_score": st.session_state["start_score"],
                "out_mode": st.session_state["out_mode"],
                "match_format": st.session_state["match_format"],
                "legs_to_win": st.session_state["legs_to_win"],
                "is_bot_match": True,
                "starter_idx": starter_idx,
            }
            m_state = init_match_state(cfg, players_payload)
            if m_state["players"][m_state["current_player_idx"]]["is_bot"]:
                m_state = play_bot_turn(m_state)
            st.session_state["match_state"] = m_state
            st.session_state["multiplier_mode"] = "Single"
            st.session_state["match_saved"] = False
            st.session_state["view"] = "match"
            st.rerun()


def _save_finished_match(state: dict):
    if st.session_state["match_saved"]:
        return
    winner_idx = state["winner_idx"]
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
    match_id = f"M_{datetime.now().strftime('%Y%m%d%H%M%S')}"
    cfg = state["config"]
    fmt_label = f"{cfg['match_format']} ({cfg['legs_to_win']})"

    all_names = [p["name"] for p in state["players"]]
    records = []
    for idx, p in enumerate(state["players"]):
        if p["is_bot"] or not p["player_id"]:
            continue
        opponents = ", ".join([n for i, n in enumerate(all_names) if i != idx]) or "Solo"
        stats = compute_live_stats(p)
        records.append(
            {
                "match_id": match_id,
                "played_at": now_str,
                "player_id": p["player_id"],
                "player_name": p["name"],
                "game_mode": str(cfg["start_score"]),
                "out_mode": cfg["out_mode"],
                "match_format": fmt_label,
                "opponent_summary": opponents,
                "won": 1 if idx == winner_idx else 0,
                "legs_won": p["legs_won"],
                "legs_lost": max(0, cfg["legs_to_win"] - p["legs_won"]) if idx == winner_idx else p["legs_won"],
                "three_dart_avg": stats["three_dart_avg"],
                "first_nine_avg": stats["first_nine_avg"],
                "count_180": p["count_180"],
                "count_140_plus": p["count_140_plus"],
                "count_100_plus": p["count_100_plus"],
                "checkout_attempts": p["checkout_attempts"],
                "checkout_hits": p["checkout_hits"],
                "highest_checkout": p["highest_checkout"],
            }
        )

    if records:
        p_df, m_df, ok, msg = record_match_results(
            st.session_state["profiles_df"],
            st.session_state["matches_df"],
            records,
        )
        st.session_state["profiles_df"] = p_df
        st.session_state["matches_df"] = m_df
        st.session_state["match_saved"] = True
        st.session_state["last_save_msg"] = msg


def _render_match():
    state = st.session_state["match_state"]
    if not state:
        st.session_state["view"] = "setup"
        st.rerun()

    # Header
    c1, c2 = st.columns([2.4, 1])
    with c1:
        st.markdown(
            """
            <div class="brand-title">DartScore <span class="brand-pro">PRO</span></div>
            <div class="brand-sub">Partita in corso</div>
            """,
            unsafe_allow_html=True,
        )
    with c2:
        if st.button("Esci", key="exit_match_btn", use_container_width=True):
            st.session_state["match_state"] = None
            st.session_state["view"] = "setup"
            st.rerun()

    cfg = state["config"]
    st.markdown(
        f"""
        <div class="match-meta">
            <span>{cfg['start_score']} · {cfg['out_mode']} · {cfg['match_format']} ({cfg['legs_to_win']})</span>
            <span style="color:#10B981;font-weight:800;">LEG {state['leg_number']}</span>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if state["banner_msg"]:
        st.info(state["banner_msg"])

    # Card giocatori (griglia a 2 colonne)
    players = state["players"]
    for row_start in range(0, len(players), 2):
        row_cols = st.columns(2)
        for offset in range(2):
            p_idx = row_start + offset
            if p_idx >= len(players):
                break
            p = players[p_idx]
            is_active = (not state["finished"]) and (p_idx == state["current_player_idx"])
            stats = compute_live_stats(p)
            box_class = "player-box-active" if is_active else "player-box"
            score_class = "score-big" if is_active else "score-big score-muted"

            last_html = "".join(
                [f"<span class='pill-badge {'pill-green' if is_active else ''}'>{val}</span>" for val in p["last_turns"][-3:]]
            ) or "<span class='pill-badge'>—</span>"

            with row_cols[offset]:
                st.markdown(
                    f"""
                    <div class="{box_class}">
                        <div style="display:flex;justify-content:space-between;align-items:center;">
                            <strong style="font-size:0.95rem;">{p['name']}</strong>
                            <span class="pill-badge {'pill-green' if is_active else ''}">LEG {p['legs_won']}</span>
                        </div>
                        <div class="{score_class}">{p['score']}</div>
                        <div style="display:flex;justify-content:space-between;font-size:0.78rem;color:#9CA3AF;margin-bottom:0.35rem;">
                            <span>Media: <strong style="color:#E5E7EB;">{stats['three_dart_avg']:.1f}</strong></span>
                            <span>Frecce: <strong style="color:#E5E7EB;">{p['darts_thrown_match']}</strong></span>
                        </div>
                        <div style="font-size:0.75rem;color:#9CA3AF;">Ultimi: {last_html}</div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

    # Se partita conclusa
    if state["finished"]:
        _save_finished_match(state)
        winner = state["players"][state["winner_idx"]]
        st.success(f"🏆 Vincitore: **{winner['name']}** — Salvato su Excel / GitHub ({st.session_state.get('last_save_msg', '')})")
        b1, b2 = st.columns(2)
        with b1:
            if st.button("📊 Vedi Statistiche", key="post_match_stats", type="primary", use_container_width=True):
                st.session_state["match_state"] = None
                st.session_state["view"] = "stats"
                st.rerun()
        with b2:
            if st.button("Nuova Partita", key="post_match_new", use_container_width=True):
                st.session_state["match_state"] = None
                st.session_state["view"] = "setup"
                st.rerun()
        return

    curr_p = players[state["current_player_idx"]]
    suggestion = get_checkout_suggestion(curr_p["score"], cfg["out_mode"])
    turn_pts = sum(d[0] for d in curr_p["turn_darts"])
    dart_labels = [d[2] for d in curr_p["turn_darts"]]
    slots = [
        dart_labels[0] if len(dart_labels) > 0 else "•",
        dart_labels[1] if len(dart_labels) > 1 else "•",
        dart_labels[2] if len(dart_labels) > 2 else "•",
    ]

    # Barra Checkout & freccia corrente
    co_c1, co_c2 = st.columns([3.4, 0.8])
    with co_c1:
        sugg_html = f"<span style='color:#FBBF24;font-weight:800;'>{suggestion}</span>" if suggestion else "<span style='color:#6B7280;'>—</span>"
        slots_html = "".join(
            [f"<span class='pill-badge pill-green' style='font-size:0.85rem;padding:0.22rem 0.55rem;'>{s}</span>" for s in slots]
        )
        st.markdown(
            f"""
            <div class="checkout-bar">
                <div style="display:flex;justify-content:space-between;font-size:0.8rem;color:#9CA3AF;margin-bottom:0.35rem;">
                    <span>Checkout ({curr_p['name']}):</span>
                    <span>{sugg_html}</span>
                </div>
                <div style="display:flex;justify-content:space-between;align-items:center;">
                    <div>{slots_html}</div>
                    <div style="font-size:1.35rem;font-weight:800;color:#F9FAFB;">{turn_pts}</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with co_c2:
        st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)
        if st.button("↩", key="undo_dart_top", use_container_width=True, disabled=len(state["history_stack"]) == 0):
            st.session_state["match_state"] = undo_last_action(state)
            st.rerun()

    # Tastierino Dark Mode: Single / Double / Treble / Bull 50 / Outer 25
    modes = [
        ("Single", "Single"),
        ("Double", "Double"),
        ("Treble", "Treble"),
        ("Bull\n50", "Bull"),
        ("Outer\n25", "Outer"),
    ]
    m_cols = st.columns(5)
    for idx, (m_label, m_key) in enumerate(modes):
        with m_cols[idx]:
            b_type = "primary" if st.session_state["multiplier_mode"] == m_key else "secondary"
            if st.button(m_label, key=f"mode_btn_{m_key}", type=b_type, use_container_width=True):
                if m_key == "Bull":
                    st.session_state["match_state"] = throw_dart(state, "Bull", 50)
                    if not st.session_state["match_state"]["finished"] and st.session_state["match_state"]["players"][st.session_state["match_state"]["current_player_idx"]]["is_bot"]:
                        st.session_state["match_state"] = play_bot_turn(st.session_state["match_state"])
                elif m_key == "Outer":
                    st.session_state["match_state"] = throw_dart(state, "Outer", 25)
                    if not st.session_state["match_state"]["finished"] and st.session_state["match_state"]["players"][st.session_state["match_state"]["current_player_idx"]]["is_bot"]:
                        st.session_state["match_state"] = play_bot_turn(st.session_state["match_state"])
                else:
                    st.session_state["multiplier_mode"] = m_key
                st.rerun()

    # Griglia numeri 1..20 (5 colonne x 4 righe)
    active_mode = st.session_state["multiplier_mode"]
    for row_i in range(4):
        n_cols = st.columns(5)
        for col_i in range(5):
            num = row_i * 5 + col_i + 1
            with n_cols[col_i]:
                if st.button(str(num), key=f"num_{num}", use_container_width=True):
                    next_state = throw_dart(state, active_mode, num)
                    # Riporta automaticamente a Single dopo Double/Treble se vuoi inserimento rapido
                    if active_mode in ("Double", "Treble"):
                        st.session_state["multiplier_mode"] = "Single"
                    if not next_state["finished"] and next_state["players"][next_state["current_player_idx"]]["is_bot"]:
                        next_state = play_bot_turn(next_state)
                    st.session_state["match_state"] = next_state
                    st.rerun()

    # Riga inferiore: Annulla + MISS
    b_left, b_right = st.columns([1, 1.5])
    with b_left:
        if st.button("↩ Annulla", key="undo_bottom", use_container_width=True, disabled=len(state["history_stack"]) == 0):
            st.session_state["match_state"] = undo_last_action(state)
            st.rerun()
    with b_right:
        if st.button("MISS", key="miss_bottom", use_container_width=True):
            next_state = throw_dart(state, "MISS", 0)
            if not next_state["finished"] and next_state["players"][next_state["current_player_idx"]]["is_bot"]:
                next_state = play_bot_turn(next_state)
            st.session_state["match_state"] = next_state
            st.rerun()


def _render_stats():
    _render_top_bar("Statistiche & Grafici", "← Torna al Gioco", "setup")
    st.caption(f"Origine dati: {st.session_state.get('storage_status', 'Locale')}")

    profiles_df = st.session_state["profiles_df"]
    matches_df = st.session_state["matches_df"]

    tabs = ["📈 Andamento", "👤 Profili", "📋 Partite"]
    tab_map = {"Andamento": "📈 Andamento", "Profili": "👤 Profili", "Partite": "📋 Partite"}
    current_tab_ui = st.radio(
        "Sezione",
        tabs,
        index=tabs.index(tab_map.get(st.session_state["stats_tab"], "📈 Andamento")),
        horizontal=True,
        label_visibility="collapsed",
    )
    st.session_state["stats_tab"] = current_tab_ui.split(" ", 1)[1]

    if current_tab_ui == "📈 Andamento":
        if profiles_df.empty:
            st.info("Nessun profilo creato. Vai su 'Profili' per crearne uno.")
            return

        name_to_id = {str(r["nome"]): str(r["player_id"]) for _, r in profiles_df.iterrows()}
        selected_name = st.selectbox("Giocatore", list(name_to_id.keys()))
        pid = name_to_id[selected_name]
        prow = profiles_df[profiles_df["player_id"].astype(str) == pid].iloc[0]

        interval = st.segmented_control(
            "Intervallo",
            options=["Ultime 10", "Ultime 25", "Tutte"],
            default="Ultime 10",
        )

        p_matches = matches_df[matches_df["player_id"].astype(str) == pid].copy()
        if interval == "Ultime 10":
            p_matches = p_matches.tail(10)
        elif interval == "Ultime 25":
            p_matches = p_matches.tail(25)

        # Unico grafico temporale: Three-Dart Average + First Nine Average insieme
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown("**Andamento Media Punti & Prime 9 Frecce**")
        if p_matches.empty:
            st.caption("Nessuna partita registrata per questo giocatore nell'intervallo selezionato.")
        else:
            p_matches = p_matches.reset_index(drop=True)
            x_labels = [f"#{i + 1} ({row['played_at'][5:16]})" for i, row in p_matches.iterrows()]
            y_3da = pd.to_numeric(p_matches["three_dart_avg"], errors="coerce").fillna(0)
            y_9da = pd.to_numeric(p_matches["first_nine_avg"], errors="coerce").fillna(0)

            fig = go.Figure()
            fig.add_trace(
                go.Scatter(
                    x=x_labels,
                    y=y_3da,
                    mode="lines+markers",
                    name="Three-Dart Avg",
                    line=dict(color="#10B981", width=3),
                    marker=dict(size=7),
                )
            )
            fig.add_trace(
                go.Scatter(
                    x=x_labels,
                    y=y_9da,
                    mode="lines+markers",
                    name="First Nine Avg",
                    line=dict(color="#38BDF8", width=3),
                    marker=dict(size=7),
                )
            )
            fig.update_layout(
                paper_bgcolor="#111827",
                plot_bgcolor="#0B111E",
                font=dict(color="#E5E7EB", size=11),
                margin=dict(l=10, r=10, t=25, b=10),
                height=260,
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                xaxis=dict(showgrid=False),
                yaxis=dict(gridcolor="#1F2937"),
            )
            st.plotly_chart(fig, use_container_width=True)
        st.markdown("</div>", unsafe_allow_html=True)

        # Statistiche numeriche (riferimento immagine 4)
        c_att = int(prow["checkout_attempts"])
        c_hits = int(prow["checkout_hits"])
        numeric_items = [
            ("Three-Dart Average", f"{float(prow['three_dart_avg']):.2f}"),
            ("First Nine Average", f"{float(prow['first_nine_avg']):.2f}"),
            ("180s", f"{int(prow['count_180'])}"),
            ("140+", f"{int(prow['count_140_plus'])}"),
            ("100+", f"{int(prow['count_100_plus'])}"),
            ("Checkout Attempts", f"{c_hits}/{c_att}"),
            ("Checkout Success", f"{float(prow['checkout_pct']):.2f}%"),
            ("Highest Checkout", f"{int(prow['highest_checkout'])}"),
        ]
        st.markdown(f"**Statistiche Dettagliate** — {int(prow['matches_played'])} partite")
        for label, val_str in numeric_items:
            st.markdown(
                f"""
                <div class="stat-row">
                    <div class="stat-header">
                        <span>{label}</span>
                        <span class="stat-val-main">{val_str}</span>
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )

    elif current_tab_ui == "👤 Profili":
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown("**Crea Nuovo Profilo**")
        with st.form("create_profile_form", clear_on_submit=True):
            new_name = st.text_input("Nome giocatore", placeholder="Es. Francesco")
            submitted = st.form_submit_button("Crea Profilo", type="primary", use_container_width=True)
            if submitted:
                upd_p, ok, msg = create_profile(
                    st.session_state["profiles_df"],
                    st.session_state["matches_df"],
                    new_name,
                )
                st.session_state["profiles_df"] = upd_p
                if ok:
                    st.success(f"Profilo creato ({msg})")
                    st.rerun()
                else:
                    st.error(msg)
        st.markdown("</div>", unsafe_allow_html=True)

        st.markdown("**Profili Salvati**")
        if profiles_df.empty:
            st.caption("Nessun profilo presente.")
        else:
            for _, prow in profiles_df.iterrows():
                pid = str(prow["player_id"])
                pname = str(prow["nome"])
                st.markdown('<div class="section-card">', unsafe_allow_html=True)
                pc1, pc2 = st.columns([2.5, 1])
                with pc1:
                    st.markdown(f"**{pname}**")
                    st.caption(
                        f"Partite: {int(prow['matches_played'])} • Vittorie: {int(prow['matches_won'])} • "
                        f"3-Dart Avg: {float(prow['three_dart_avg']):.2f}"
                    )
                with pc2:
                    if st.button("Elimina", key=f"del_prof_{pid}", use_container_width=True):
                        upd_p, upd_m, ok, msg = delete_profile(
                            st.session_state["profiles_df"],
                            st.session_state["matches_df"],
                            pid,
                        )
                        st.session_state["profiles_df"] = upd_p
                        st.session_state["matches_df"] = upd_m
                        if pid in st.session_state["selected_local_ids"]:
                            st.session_state["selected_local_ids"].remove(pid)
                        st.success(f"Profilo eliminato ({msg})")
                        st.rerun()
                st.markdown("</div>", unsafe_allow_html=True)

    else:
        st.markdown("**Storico Partite**")
        if matches_df.empty:
            st.caption("Nessuna partita salvata.")
        else:
            recent = matches_df.iloc[::-1].head(30)
            for _, mrow in recent.iterrows():
                outcome = "VINTA" if int(mrow["won"]) == 1 else "PERSA"
                st.markdown(
                    f"""
                    <div class="stat-row">
                        <div class="stat-header">
                            <span>{mrow['player_name']} vs {mrow['opponent_summary']}</span>
                            <span class="stat-val-main">{outcome}</span>
                        </div>
                        <div style="font-size:0.78rem;color:#9CA3AF;margin-top:0.25rem;">
                            {mrow['played_at']} • {mrow['game_mode']} {mrow['out_mode']} •
                            Leg {int(mrow['legs_won'])}-{int(mrow['legs_lost'])} •
                            3DA: {float(mrow['three_dart_avg']):.2f} • 9DA: {float(mrow['first_nine_avg']):.2f}
                        </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )


def main():
    _init_session()
    view = st.session_state["view"]
    if view == "setup":
        _render_setup()
    elif view == "match":
        _render_match()
    else:
        _render_stats()


if __name__ == "__main__":
    main()