import base64
import io
import os
from datetime import datetime
import pandas as pd
import requests
import streamlit as st
import zipfile

LOCAL_EXCEL_PATH = "dati.xlsx"

PROFILE_COLUMNS = [
    "player_id",
    "nome",
    "created_at",
    "matches_played",
    "matches_won",
    "three_dart_avg",
    "first_nine_avg",
    "count_180",
    "count_140_plus",
    "count_100_plus",
    "checkout_attempts",
    "checkout_hits",
    "checkout_pct",
    "highest_checkout",
]

MATCH_COLUMNS = [
    "match_id",
    "played_at",
    "player_id",
    "player_name",
    "game_mode",
    "out_mode",
    "match_format",
    "opponent_summary",
    "won",
    "legs_won",
    "legs_lost",
    "three_dart_avg",
    "first_nine_avg",
    "count_180",
    "count_140_plus",
    "count_100_plus",
    "checkout_attempts",
    "checkout_hits",
    "highest_checkout",
]


def _get_github_config():
    secrets = st.secrets if hasattr(st, "secrets") else {}
    gh = secrets.get("github", {}) if isinstance(secrets, dict) or hasattr(secrets, "get") else {}

    token = gh.get("token") or os.getenv("GITHUB_TOKEN", "")
    repo = gh.get("repo") or os.getenv("GITHUB_REPO", "")  # formato: "utente/nome-repo"
    branch = gh.get("branch") or os.getenv("GITHUB_BRANCH", "main")
    file_path = gh.get("file_path") or os.getenv("GITHUB_EXCEL_PATH", "dati.xlsx")

    if token and repo:
        return {
            "token": token,
            "repo": repo,
            "branch": branch,
            "file_path": file_path,
        }
    return None


def _empty_dataframes():
    return (
        pd.DataFrame(columns=PROFILE_COLUMNS),
        pd.DataFrame(columns=MATCH_COLUMNS),
    )


def _dfs_to_xlsx_bytes(profiles_df: pd.DataFrame, matches_df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        profiles_df[PROFILE_COLUMNS].to_excel(writer, sheet_name="Profili", index=False)
        matches_df[MATCH_COLUMNS].to_excel(writer, sheet_name="Partite", index=False)
    return output.getvalue()


def _xlsx_bytes_to_dfs(content: bytes):
    bio = io.BytesIO(content)
    excel_file = pd.ExcelFile(bio, engine="openpyxl")

    if "Profili" in excel_file.sheet_names:
        p_df = pd.read_excel(excel_file, sheet_name="Profili")
        for col in PROFILE_COLUMNS:
            if col not in p_df.columns:
                p_df[col] = 0 if col not in ["player_id", "nome", "created_at"] else ""
        p_df = p_df[PROFILE_COLUMNS]
    else:
        p_df = pd.DataFrame(columns=PROFILE_COLUMNS)

    if "Partite" in excel_file.sheet_names:
        m_df = pd.read_excel(excel_file, sheet_name="Partite")
        for col in MATCH_COLUMNS:
            if col not in m_df.columns:
                m_df[col] = 0 if col not in [
                    "match_id", "played_at", "player_id", "player_name",
                    "game_mode", "out_mode", "match_format", "opponent_summary"
                ] else ""
        m_df = m_df[MATCH_COLUMNS]
    else:
        m_df = pd.DataFrame(columns=MATCH_COLUMNS)

    return p_df, m_df


def _github_get_file(cfg):
    url = f"https://api.github.com/repos/{cfg['repo']}/contents/{cfg['file_path']}"
    headers = {
        "Authorization": f"Bearer {cfg['token']}",
        "Accept": "application/vnd.github+json",
    }
    params = {"ref": cfg["branch"]}
    resp = requests.get(url, headers=headers, params=params, timeout=15)
    if resp.status_code == 200:
        data = resp.json()
        raw_bytes = base64.b64decode(data["content"])
        return raw_bytes, data["sha"]
    if resp.status_code == 404:
        return None, None
    raise RuntimeError(f"Errore lettura GitHub ({resp.status_code}): {resp.text}")


def _github_put_file(cfg, content_bytes: bytes, sha: str | None, commit_message: str):
    url = f"https://api.github.com/repos/{cfg['repo']}/contents/{cfg['file_path']}"
    headers = {
        "Authorization": f"Bearer {cfg['token']}",
        "Accept": "application/vnd.github+json",
    }
    payload = {
        "message": commit_message,
        "content": base64.b64encode(content_bytes).decode("utf-8"),
        "branch": cfg["branch"],
    }
    if sha:
        payload["sha"] = sha

    resp = requests.put(url, headers=headers, json=payload, timeout=15)
    if resp.status_code not in (200, 201):
        raise RuntimeError(f"Errore salvataggio GitHub ({resp.status_code}): {resp.text}")


def _safe_read_xlsx(content: bytes):
    if not content:
        raise zipfile.BadZipFile("File vuoto")
    return _xlsx_bytes_to_dfs(content)


def load_all_data():
    """Carica profili e partite da GitHub (se configurato) oppure da dati.xlsx locale."""
    cfg = _get_github_config()
    if cfg:
        try:
            raw_bytes, sha = _github_get_file(cfg)
            st.session_state["gh_file_sha"] = sha
            if raw_bytes:
                p_df, m_df = _safe_read_xlsx(raw_bytes)
                with open(LOCAL_EXCEL_PATH, "wb") as f:
                    f.write(raw_bytes)
                return p_df, m_df, "GitHub"
            p_df, m_df = _empty_dataframes()
            fresh_bytes = _dfs_to_xlsx_bytes(p_df, m_df)
            _github_put_file(cfg, fresh_bytes, None, "Init dati.xlsx")
            _, new_sha = _github_get_file(cfg)
            st.session_state["gh_file_sha"] = new_sha
            with open(LOCAL_EXCEL_PATH, "wb") as f:
                f.write(fresh_bytes)
            return p_df, m_df, "GitHub (inizializzato)"
        except zipfile.BadZipFile:
            p_df, m_df = _empty_dataframes()
            fresh_bytes = _dfs_to_xlsx_bytes(p_df, m_df)
            try:
                sha = st.session_state.get("gh_file_sha")
                _github_put_file(cfg, fresh_bytes, sha, "Ripara dati.xlsx")
                _, new_sha = _github_get_file(cfg)
                st.session_state["gh_file_sha"] = new_sha
                with open(LOCAL_EXCEL_PATH, "wb") as f:
                    f.write(fresh_bytes)
                return p_df, m_df, "GitHub (riparato)"
            except Exception as exc:
                st.warning(f"Sync GitHub non riuscita: {exc}")
        except Exception as exc:
            st.warning(f"Sync GitHub non riuscita, uso copia locale se presente: {exc}")

    if os.path.exists(LOCAL_EXCEL_PATH):
        try:
            with open(LOCAL_EXCEL_PATH, "rb") as f:
                p_df, m_df = _safe_read_xlsx(f.read())
            return p_df, m_df, "Locale"
        except zipfile.BadZipFile:
            pass

    p_df, m_df = _empty_dataframes()
    fresh_bytes = _dfs_to_xlsx_bytes(p_df, m_df)
    with open(LOCAL_EXCEL_PATH, "wb") as f:
        f.write(fresh_bytes)
    return p_df, m_df, "Locale (nuovo)"


def save_all_data(profiles_df: pd.DataFrame, matches_df: pd.DataFrame, commit_msg="Aggiorna dati DartScore PRO"):
    """Salva su dati.xlsx locale e sincronizza automaticamente su GitHub se configurato."""
    xlsx_bytes = _dfs_to_xlsx_bytes(profiles_df, matches_df)
    with open(LOCAL_EXCEL_PATH, "wb") as f:
        f.write(xlsx_bytes)

    cfg = _get_github_config()
    if cfg:
        sha = st.session_state.get("gh_file_sha")
        try:
            _, latest_sha = _github_get_file(cfg)
            if latest_sha:
                sha = latest_sha
            _github_put_file(cfg, xlsx_bytes, sha, commit_msg)
            _, updated_sha = _github_get_file(cfg)
            st.session_state["gh_file_sha"] = updated_sha
            return True, "Sincronizzato su GitHub"
        except Exception as exc:
            return False, f"Salvato in locale, ma errore GitHub: {exc}"

    return True, "Salvato in locale (GitHub secrets non configurati)"


def recalculate_player_stats(profiles_df: pd.DataFrame, matches_df: pd.DataFrame) -> pd.DataFrame:
    """Ricalcola tutte le statistiche aggregate di ciascun profilo a partire dallo storico partite."""
    updated = profiles_df.copy()
    if updated.empty:
        return pd.DataFrame(columns=PROFILE_COLUMNS)

    for idx, row in updated.iterrows():
        pid = str(row["player_id"])
        p_matches = matches_df[matches_df["player_id"].astype(str) == pid]

        if p_matches.empty:
            updated.loc[idx, "matches_played"] = 0
            updated.loc[idx, "matches_won"] = 0
            updated.loc[idx, "three_dart_avg"] = 0.0
            updated.loc[idx, "first_nine_avg"] = 0.0
            updated.loc[idx, "count_180"] = 0
            updated.loc[idx, "count_140_plus"] = 0
            updated.loc[idx, "count_100_plus"] = 0
            updated.loc[idx, "checkout_attempts"] = 0
            updated.loc[idx, "checkout_hits"] = 0
            updated.loc[idx, "checkout_pct"] = 0.0
            updated.loc[idx, "highest_checkout"] = 0
            continue

        matches_played = int(len(p_matches))
        matches_won = int(pd.to_numeric(p_matches["won"], errors="coerce").fillna(0).sum())
        three_dart_avg = round(float(pd.to_numeric(p_matches["three_dart_avg"], errors="coerce").fillna(0).mean()), 2)
        first_nine_avg = round(float(pd.to_numeric(p_matches["first_nine_avg"], errors="coerce").fillna(0).mean()), 2)
        count_180 = int(pd.to_numeric(p_matches["count_180"], errors="coerce").fillna(0).sum())
        count_140_plus = int(pd.to_numeric(p_matches["count_140_plus"], errors="coerce").fillna(0).sum())
        count_100_plus = int(pd.to_numeric(p_matches["count_100_plus"], errors="coerce").fillna(0).sum())
        c_att = int(pd.to_numeric(p_matches["checkout_attempts"], errors="coerce").fillna(0).sum())
        c_hits = int(pd.to_numeric(p_matches["checkout_hits"], errors="coerce").fillna(0).sum())
        c_pct = round((c_hits / c_att) * 100.0, 2) if c_att > 0 else 0.0
        highest_co = int(pd.to_numeric(p_matches["highest_checkout"], errors="coerce").fillna(0).max())

        updated.loc[idx, "matches_played"] = matches_played
        updated.loc[idx, "matches_won"] = matches_won
        updated.loc[idx, "three_dart_avg"] = three_dart_avg
        updated.loc[idx, "first_nine_avg"] = first_nine_avg
        updated.loc[idx, "count_180"] = count_180
        updated.loc[idx, "count_140_plus"] = count_140_plus
        updated.loc[idx, "count_100_plus"] = count_100_plus
        updated.loc[idx, "checkout_attempts"] = c_att
        updated.loc[idx, "checkout_hits"] = c_hits
        updated.loc[idx, "checkout_pct"] = c_pct
        updated.loc[idx, "highest_checkout"] = highest_co

    return updated


def create_profile(profiles_df: pd.DataFrame, matches_df: pd.DataFrame, nome: str):
    clean_name = nome.strip()
    if not clean_name:
        return profiles_df, False, "Inserisci un nome valido."

    if not profiles_df.empty and clean_name.lower() in profiles_df["nome"].astype(str).str.lower().tolist():
        return profiles_df, False, "Esiste già un profilo con questo nome."

    new_id = f"P_{datetime.now().strftime('%Y%m%d%H%M%S%f')}"
    new_row = {
        "player_id": new_id,
        "nome": clean_name,
        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "matches_played": 0,
        "matches_won": 0,
        "three_dart_avg": 0.0,
        "first_nine_avg": 0.0,
        "count_180": 0,
        "count_140_plus": 0,
        "count_100_plus": 0,
        "checkout_attempts": 0,
        "checkout_hits": 0,
        "checkout_pct": 0.0,
        "highest_checkout": 0,
    }
    updated_p = pd.concat([profiles_df, pd.DataFrame([new_row])], ignore_index=True)
    updated_p = recalculate_player_stats(updated_p, matches_df)
    ok, msg = save_all_data(updated_p, matches_df, f"Crea profilo {clean_name}")
    return updated_p, ok, msg


def delete_profile(profiles_df: pd.DataFrame, matches_df: pd.DataFrame, player_id: str):
    target = profiles_df[profiles_df["player_id"].astype(str) == str(player_id)]
    player_name = target["nome"].iloc[0] if not target.empty else player_id

    updated_p = profiles_df[profiles_df["player_id"].astype(str) != str(player_id)].reset_index(drop=True)
    updated_m = matches_df[matches_df["player_id"].astype(str) != str(player_id)].reset_index(drop=True)
    updated_p = recalculate_player_stats(updated_p, updated_m)
    ok, msg = save_all_data(updated_p, updated_m, f"Elimina profilo {player_name}")
    return updated_p, updated_m, ok, msg


def record_match_results(profiles_df: pd.DataFrame, matches_df: pd.DataFrame, match_records: list[dict]):
    if not match_records:
        return profiles_df, matches_df, True, "Nessun record da salvare."

    new_m_df = pd.concat([matches_df, pd.DataFrame(match_records)], ignore_index=True)
    updated_p_df = recalculate_player_stats(profiles_df, new_m_df)
    ok, msg = save_all_data(updated_p_df, new_m_df, "Salva risultati partita")
    return updated_p_df, new_m_df, ok, msg