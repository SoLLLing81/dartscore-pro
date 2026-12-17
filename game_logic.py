import random

CHECKOUT_TABLE = {
    170: "T20 T20 Bull",
    167: "T20 T19 Bull",
    164: "T20 T18 Bull",
    161: "T20 T17 Bull",
    160: "T20 T20 D20",
    158: "T20 T20 D19",
    157: "T20 T19 D20",
    156: "T20 T20 D18",
    155: "T20 T19 D19",
    154: "T20 T18 D20",
    153: "T20 T19 D18",
    152: "T20 T20 D16",
    151: "T20 T17 D20",
    150: "T20 T18 D18",
    140: "T20 T20 D10",
    130: "T20 T20 D5",
    120: "T20 20 D20",
    110: "T20 10 D20",
    100: "T20 D20",
    90: "T20 D15",
    80: "T20 D10",
    70: "T20 D5",
    60: "20 D20",
    50: "Bull",
    40: "D20",
    38: "D19",
    36: "D18",
    34: "D17",
    32: "D16",
    24: "D12",
    20: "D10",
    16: "D8",
    12: "D6",
    10: "D5",
    8: "D4",
    6: "D3",
    4: "D2",
    2: "D1",
}


def get_checkout_suggestion(score: int, out_mode: str = "Double Out") -> str:
    if score <= 1 or score > 170:
        return ""
    if out_mode == "Straight Out":
        if score <= 20:
            return f"{score}"
        if score == 25:
            return "Outer"
        if score == 50:
            return "Bull"
        if score <= 60:
            return f"T{score // 3}" if score % 3 == 0 else f"20 {score - 20}"

    if score in CHECKOUT_TABLE:
        return CHECKOUT_TABLE[score]
    if score <= 40 and score % 2 == 0:
        return f"D{score // 2}"
    if score < 40:
        rem = score - 2
        if rem > 0:
            return f"{rem} D1"
    return "Calcola su doppia"


def dart_value(multiplier_mode: str, number: int) -> tuple[int, bool, str]:
    """Restituisce (punti, is_double_or_bull, etichetta_freccia)."""
    if multiplier_mode == "MISS" or number == 0:
        return 0, False, "MISS"
    if multiplier_mode == "Bull":
        return 50, True, "BULL"
    if multiplier_mode == "Outer":
        return 25, False, "25"
    if multiplier_mode == "Double":
        return number * 2, True, f"D{number}"
    if multiplier_mode == "Treble":
        return number * 3, False, f"T{number}"
    return number, False, f"{number}"


def create_player_state(
    player_id: str,
    name: str,
    start_score: int,
    is_bot: bool = False,
    bot_avg: int = 50,
):
    return {
        "player_id": player_id,
        "name": name,
        "is_bot": is_bot,
        "bot_avg": bot_avg,
        "score": start_score,
        "turn_start_score": start_score,
        "legs_won": 0,
        "darts_thrown_match": 0,
        "points_scored_match": 0,
        "leg_darts": [],  # lista di tuple (points, is_double) nel leg corrente
        "turn_darts": [],  # frecce del turno corrente (max 3)
        "last_turns": [],  # ultimi punteggi turno completati
        "count_180": 0,
        "count_140_plus": 0,
        "count_100_plus": 0,
        "checkout_attempts": 0,
        "checkout_hits": 0,
        "highest_checkout": 0,
    }


def init_match_state(config: dict, players_info: list[dict]):
    start_score = int(config["start_score"])
    legs_to_win = int(config["legs_to_win"])
    match_format = config["match_format"]  # "First to (Legs)" | "Best of (Legs)"
    target_legs = legs_to_win if match_format == "First to (Legs)" else (legs_to_win // 2) + 1

    p_states = [
        create_player_state(
            player_id=p["player_id"],
            name=p["name"],
            start_score=start_score,
            is_bot=p.get("is_bot", False),
            bot_avg=p.get("bot_avg", 50),
        )
        for p in players_info
    ]

    starter_idx = int(config.get("starter_idx", 0)) % len(p_states)
    return {
        "config": {
            "start_score": start_score,
            "out_mode": config["out_mode"],
            "match_format": match_format,
            "legs_to_win": legs_to_win,
            "target_legs": target_legs,
            "is_bot_match": config.get("is_bot_match", False),
        },
        "players": p_states,
        "current_player_idx": starter_idx,
        "leg_starter_idx": starter_idx,
        "leg_number": 1,
        "finished": False,
        "winner_idx": None,
        "history_stack": [],  # per undo completo
        "banner_msg": "",
    }


def _snapshot_state(state: dict) -> dict:
    import copy
    snap = copy.deepcopy(state)
    snap["history_stack"] = []
    return snap


def _finalize_turn(state: dict, p: dict, busted: bool):
    if busted:
        # Ripristina i punti del leg all'inizio del turno
        darts_in_turn = len(p["turn_darts"])
        p["score"] = p["turn_start_score"]
        p["darts_thrown_match"] += darts_in_turn
        for _ in range(darts_in_turn):
            p["leg_darts"].append((0, False))
        p["last_turns"] = (p["last_turns"] + [0])[-3:]
        p["turn_darts"] = []
        p["turn_start_score"] = p["score"]
        state["banner_msg"] = f"BUST! {p['name']} torna a {p['score']}"
        state["current_player_idx"] = (state["current_player_idx"] + 1) % len(state["players"])
        return

    turn_points = sum(d[0] for d in p["turn_darts"])
    darts_in_turn = len(p["turn_darts"])
    p["darts_thrown_match"] += darts_in_turn
    p["points_scored_match"] += turn_points
    for pts, is_dbl in p["turn_darts"]:
        p["leg_darts"].append((pts, is_dbl))

    if turn_points == 180:
        p["count_180"] += 1
    elif turn_points >= 140:
        p["count_140_plus"] += 1
    elif turn_points >= 100:
        p["count_100_plus"] += 1

    p["last_turns"] = (p["last_turns"] + [turn_points])[-3:]
    p["turn_darts"] = []
    p["turn_start_score"] = p["score"]
    state["current_player_idx"] = (state["current_player_idx"] + 1) % len(state["players"])


def _handle_leg_win(state: dict, winner_p: dict, finishing_points: int):
    # Registra le frecce del turno vincente
    turn_points = sum(d[0] for d in winner_p["turn_darts"])
    darts_in_turn = len(winner_p["turn_darts"])
    winner_p["darts_thrown_match"] += darts_in_turn
    winner_p["points_scored_match"] += turn_points
    for pts, is_dbl in winner_p["turn_darts"]:
        winner_p["leg_darts"].append((pts, is_dbl))

    if turn_points == 180:
        winner_p["count_180"] += 1
    elif turn_points >= 140:
        winner_p["count_140_plus"] += 1
    elif turn_points >= 100:
        winner_p["count_100_plus"] += 1

    winner_p["checkout_hits"] += 1
    if finishing_points > winner_p["highest_checkout"]:
        winner_p["highest_checkout"] = finishing_points

    winner_p["legs_won"] += 1
    winner_p["last_turns"] = (winner_p["last_turns"] + [turn_points])[-3:]
    winner_p["turn_darts"] = []

    target_legs = state["config"]["target_legs"]
    if winner_p["legs_won"] >= target_legs:
        state["finished"] = True
        state["winner_idx"] = next(
            i for i, pl in enumerate(state["players"]) if pl["player_id"] == winner_p["player_id"]
        )
        state["banner_msg"] = f"PARTITA VINTA DA {winner_p['name'].upper()}!"
        return

    # Nuovo leg
    state["leg_number"] += 1
    next_starter = (state["leg_starter_idx"] + 1) % len(state["players"])
    state["leg_starter_idx"] = next_starter
    state["current_player_idx"] = next_starter
    start_score = state["config"]["start_score"]
    for pl in state["players"]:
        pl["score"] = start_score
        pl["turn_start_score"] = start_score
        pl["turn_darts"] = []
        pl["leg_darts"] = []
        pl["last_turns"] = []
    state["banner_msg"] = f"Leg vinto da {winner_p['name']}! Inizia il Leg {state['leg_number']}."


def throw_dart(state: dict, multiplier_mode: str, number: int):
    if state["finished"]:
        return state

    state["history_stack"].append(_snapshot_state(state))
    state["banner_msg"] = ""

    p = state["players"][state["current_player_idx"]]
    pts, is_double, label = dart_value(multiplier_mode, number)
    out_mode = state["config"]["out_mode"]

    # Controlla tentativo di chiusura prima della freccia se punteggio <= 170
    if p["score"] <= 170:
        p["checkout_attempts"] += 1

    new_score = p["score"] - pts
    p["turn_darts"].append((pts, is_double, label))

    # Verifica chiusura o bust
    if new_score < 0 or (out_mode == "Double Out" and new_score == 1) or (out_mode == "Double Out" and new_score == 0 and not is_double):
        p["score"] = new_score
        _finalize_turn(state, p, busted=True)
        return state

    p["score"] = new_score
    if new_score == 0:
        _handle_leg_win(state, p, finishing_points=pts)
        return state

    if len(p["turn_darts"]) >= 3:
        _finalize_turn(state, p, busted=False)

    return state


def undo_last_action(state: dict):
    if not state["history_stack"]:
        return state
    prev = state["history_stack"].pop()
    prev["history_stack"] = state["history_stack"]
    return prev


def play_bot_turn(state: dict):
    """Simula un intero turno del Bot basandosi sulla media 3 frecce obiettivo."""
    if state["finished"]:
        return state

    p = state["players"][state["current_player_idx"]]
    if not p["is_bot"]:
        return state

    target_3dart = max(15.0, float(p["bot_avg"]))
    expected_per_dart = target_3dart / 3.0
    out_mode = state["config"]["out_mode"]

    for _ in range(3):
        if state["finished"] or p["is_bot"] is False:
            break
        # Se il bot è in zona chiusura (<= 50) ha una probabilità calibrata di chiudere
        if p["score"] <= 50 and (out_mode == "Straight Out" or p["score"] in (40, 32, 20, 16, 10, 8, 4, 2)):
            prob_hit = min(0.65, max(0.08, target_3dart / 160.0))
            if random.random() < prob_hit:
                if out_mode == "Double Out" and p["score"] % 2 == 0 and p["score"] <= 40:
                    throw_dart(state, "Double", p["score"] // 2)
                else:
                    throw_dart(state, "Single", p["score"])
                break

        # Genera punteggio singola freccia con varianza realistica intorno a expected_per_dart
        dart_pts = int(round(random.gauss(expected_per_dart, expected_per_dart * 0.45)))
        dart_pts = max(0, min(60, dart_pts))

        if dart_pts == 0:
            throw_dart(state, "MISS", 0)
        elif dart_pts == 50 and out_mode == "Straight Out":
            throw_dart(state, "Bull", 50)
        elif dart_pts % 3 == 0 and dart_pts <= 60 and random.random() < 0.35:
            throw_dart(state, "Treble", dart_pts // 3)
        elif dart_pts % 2 == 0 and dart_pts <= 40 and random.random() < 0.25:
            throw_dart(state, "Double", dart_pts // 2)
        else:
            throw_dart(state, "Single", min(20, dart_pts))

        # Se il turno si è già concluso (es. bust o leg vinto), esce dal loop
        if state["finished"] or len(p["turn_darts"]) == 0:
            break

    return state


def compute_live_stats(p: dict) -> dict:
    three_dart_avg = (p["points_scored_match"] / p["darts_thrown_match"]) * 3.0 if p["darts_thrown_match"] > 0 else 0.0
    first_nine_darts = p["leg_darts"][:9]
    if first_nine_darts:
        first_nine_avg = (sum(d[0] for d in first_nine_darts) / len(first_nine_darts)) * 3.0
    else:
        first_nine_avg = 0.0

    c_att = p["checkout_attempts"]
    c_hits = p["checkout_hits"]
    c_pct = (c_hits / c_att) * 100.0 if c_att > 0 else 0.0

    return {
        "three_dart_avg": round(three_dart_avg, 2),
        "first_nine_avg": round(first_nine_avg, 2),
        "checkout_pct": round(c_pct, 2),
    }