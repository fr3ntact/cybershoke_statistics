import re
import threading
import queue
import time
import sqlite3
import json
import os
import sys
import platform
import logging
import itertools
import random
import webbrowser
import weakref
from logging.handlers import RotatingFileHandler
from datetime import datetime, timedelta
from io import BytesIO
from urllib.parse import urlparse
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter import font as tkfont

import requests
try:
    from PIL import Image, ImageDraw, ImageTk
    PIL_AVAILABLE = True
except Exception:  # Pillow не установлен — программа работает без аватарок и со «ступенчатыми» кнопками
    PIL_AVAILABLE = False
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter



def configure_debug_logging():
    """Create a rotating diagnostic log in the user's local application data."""
    base_dir = Path(os.environ.get("LOCALAPPDATA") or (Path.home() / "AppData" / "Local"))
    log_dir = base_dir / "CybershokeStats"
    log_dir.mkdir(parents=True, exist_ok=True)
    log_path = log_dir / "app_debug.log"

    logger = logging.getLogger("cybershoke")
    logger.setLevel(logging.DEBUG)
    logger.propagate = False

    # Avoid duplicate handlers if the app is initialized more than once.
    for handler in list(logger.handlers):
        logger.removeHandler(handler)
        try:
            handler.close()
        except Exception:
            pass

    handler = RotatingFileHandler(
        log_path, maxBytes=3 * 1024 * 1024, backupCount=2, encoding="utf-8"
    )
    handler.setLevel(logging.DEBUG)
    handler.setFormatter(logging.Formatter(
        "%(asctime)s | %(levelname)s | %(threadName)s | %(message)s"
    ))
    logger.addHandler(handler)

    logger.info("=" * 72)
    logger.info("APPLICATION START")
    logger.info("Python: %s", sys.version.replace("\n", " "))
    logger.info("Platform: %s", platform.platform())
    logger.info("Executable: %s", sys.executable)
    logger.info("Log file: %s", log_path)
    return logger, log_path


API_URL = "https://cybershoke.net/api/api/v1/custom-matches/lobbys/info"

STAT_FIELDS = [
    ("Kills", "k"), ("Deaths", "d"), ("Assists", "a"),
    ("+/−", "pm"), ("K/D", "kd"), ("KR", "kr"), ("ADR", "adr"),
    ("HS %", "hs_pc"), ("KAST %", "kast"), ("Opening kills", "os"),
    ("Trade kills", "ns"), ("Assists (trade)", "as"), ("Wallbangs", "wb"),
    ("Entry kills", "fk"), ("Entry deaths", "fd"),
    ("1v5", "v5"), ("1v4", "v4"), ("1v3", "v3"), ("1v2", "v2"), ("1v1", "v1"),
    ("5K", "k5"), ("4K", "k4"), ("3K", "k3"), ("2K", "k2"), ("1K", "k1"),
    ("MVP", "mvp"), ("Rating", "rating"), ("Influence", "influence"),
]

def extract_lobby_id(line):
    line = line.strip()
    if not line:
        return None
    # Accept a plain ID or a room URL containing the numeric lobby ID.
    matches = re.findall(r"(?<!\d)(\d{5,})(?!\d)", line)
    return matches[-1] if matches else None

class TemporaryRequestError(Exception):
    pass


def fetch_lobby(session, lobby_id, max_attempts=3, log_callback=None):
    """Fetch one room; retry temporary rate-limit/server failures with backoff."""
    payload = {
        "id_lobby": str(lobby_id),
        "players_waiting_all": False,
        "waiting_players_sort": "join_new",
    }
    for attempt in range(1, max_attempts + 1):
        try:
            response = session.post(API_URL, json=payload, timeout=40)
            if response.status_code == 429 or response.status_code in (500, 502, 503, 504):
                if attempt == max_attempts:
                    response.raise_for_status()
                retry_after = response.headers.get("Retry-After")
                try:
                    wait_seconds = float(retry_after) if retry_after else 5 * (2 ** (attempt - 1))
                except ValueError:
                    wait_seconds = 5 * (2 ** (attempt - 1))
                wait_seconds = min(max(wait_seconds, 3), 60)
                if log_callback:
                    log_callback(f"Временная ошибка HTTP {response.status_code}; повтор {attempt + 1}/{max_attempts} через {int(wait_seconds)} сек.")
                time.sleep(wait_seconds)
                continue
            response.raise_for_status()
            try:
                body = response.json()
            except ValueError as exc:
                raise RuntimeError(f"Комната {lobby_id}: сервер вернул не JSON") from exc
            if isinstance(body, dict) and body.get("result") == "error":
                raise RuntimeError(f"Комната {lobby_id}: API сообщил об ошибке: {body}")
            data = body.get("data", body) if isinstance(body, dict) else {}
            if not isinstance(data, dict):
                raise RuntimeError(f"Комната {lobby_id}: неожиданный формат ответа")
            return data
        except requests.RequestException as exc:
            status = getattr(getattr(exc, "response", None), "status_code", None)
            retryable = status is None or status >= 500 or status == 429
            if not retryable or attempt == max_attempts:
                raise
            wait_seconds = min(5 * (2 ** (attempt - 1)), 60)
            if log_callback:
                log_callback(f"Сетевая/серверная ошибка; повтор {attempt + 1}/{max_attempts} через {wait_seconds} сек.: {exc}")
            time.sleep(wait_seconds)
    raise RuntimeError(f"Комната {lobby_id}: запрос не выполнен")

def find_players_dict(data):
    """Find the {steamid: player} dict of the newer lobby format (IDs starting with 9...)."""
    def looks_like_players(obj):
        return (
            isinstance(obj, dict) and obj
            and any(isinstance(v, dict) and "match_stats" in v for v in obj.values())
        )

    if not isinstance(data, dict):
        return {}
    if looks_like_players(data.get("players")):
        return data["players"]
    more = data.get("match_more_stats")
    if isinstance(more, dict) and looks_like_players(more.get("players")):
        return more["players"]

    # Fallback: search recursively for a "players" key with the expected shape.
    stack = [data]
    while stack:
        obj = stack.pop()
        if isinstance(obj, dict):
            for key, value in obj.items():
                if key == "players" and looks_like_players(value):
                    return value
                if isinstance(value, (dict, list)):
                    stack.append(value)
        elif isinstance(obj, list):
            stack.extend(v for v in obj if isinstance(v, (dict, list)))
    return {}


def _stat_number(value):
    return value if isinstance(value, (int, float)) and not isinstance(value, bool) else None


def extract_rows_from_players(data, lobby_id, team_names):
    """Newer format: players[steamid].match_stats.bo[map_no].live / match_stats.live."""
    players = find_players_dict(data)
    result = []
    map_numbers = set()
    for key, player in players.items():
        if not isinstance(player, dict):
            continue
        match_stats = player.get("match_stats") or {}
        if not isinstance(match_stats, dict):
            continue

        per_map = {}
        bo = match_stats.get("bo")
        if isinstance(bo, dict):
            for map_no, entry in bo.items():
                if not isinstance(entry, dict):
                    continue
                live = entry.get("live") if isinstance(entry.get("live"), dict) else entry
                if isinstance(live, dict) and "kills" in live:
                    per_map[str(map_no)] = live
        if not per_map and isinstance(match_stats.get("live"), dict) and "kills" in match_stats["live"]:
            per_map["1"] = match_stats["live"]
        if not per_map:
            continue

        slot = player.get("id_slot")
        team_key = f"team_{slot}" if slot in (2, 3) else "team_2"
        name_value = player.get("name", "")
        if isinstance(name_value, dict):
            name_value = name_value.get("name", "")

        for map_no, live in sorted(per_map.items(), key=lambda it: int(it[0]) if it[0].isdigit() else 999):
            kills = _stat_number(live.get("kills"))
            deaths = _stat_number(live.get("deaths"))
            assists = _stat_number(live.get("assists"))
            headshots = _stat_number(live.get("headshots"))
            row = {
                "lobby_id": str(lobby_id),
                "map_no": int(map_no) if map_no.isdigit() else map_no,
                "map": "",
                "match_id": None,
                "team": team_names.get(team_key, team_key),
                "team_key": team_key,
                "team_score": None,
                "player": name_value,
                "steamid64": player.get("steamid64") or str(key),
                "rounds_played": None,
                "is_bot": player.get("is_bot", False),
                "avatar": player.get("avatar") if isinstance(player.get("avatar"), str) else "",
            }
            for _, stat_key in STAT_FIELDS:
                row[stat_key] = None
            row["k"] = kills
            row["d"] = deaths
            row["a"] = assists
            row["adr"] = _stat_number(live.get("adr"))
            kd = _stat_number(live.get("kd"))
            if kd is None and kills is not None and deaths is not None:
                kd = round(kills / deaths, 2) if deaths else float(kills)
            row["kd"] = kd
            if kills is not None and deaths is not None:
                row["pm"] = kills - deaths
            if headshots is not None and kills is not None:
                row["hs_pc"] = round(headshots / kills * 100, 1) if kills else 0
            result.append(row)
            map_numbers.add(map_no)
    return result, len(map_numbers)


def extract_rows(data, lobby_id):
    result = []
    maps = data.get("match_more_stats", {}).get("maps", {}) or {}
    settings = data.get("match_settings", {}) or {}
    team_names = {
        "team_2": settings.get("team_2_name", "team_2"),
        "team_3": settings.get("team_3_name", "team_3"),
    }

    for map_no, map_obj in sorted(maps.items(), key=lambda item: int(item[0]) if str(item[0]).isdigit() else 999):
        stats = (map_obj or {}).get("stats") or {}
        if not stats:
            continue
        map_name = (stats.get("map") or {}).get("name", "")
        scoreboard = stats.get("scoreboard") or {}
        teams = stats.get("teams") or {}
        score_by_team = {}
        for team_key in ("team_2", "team_3"):
            score_by_team[team_key] = (teams.get(team_key) or {}).get("score")

        for team_key in ("team_2", "team_3"):
            team_list = ((scoreboard.get(team_key) or {}).get("list") or [])
            for player in team_list:
                name_value = player.get("name", "")
                if isinstance(name_value, dict):
                    name_value = name_value.get("name", "")
                row = {
                    "lobby_id": str(lobby_id),
                    "map_no": int(map_no) if str(map_no).isdigit() else map_no,
                    "map": map_name,
                    "match_id": stats.get("id_match"),
                    "team": team_names.get(team_key, team_key),
                    "team_key": team_key,
                    "team_score": score_by_team.get(team_key),
                    "player": name_value,
                    "steamid64": player.get("steamid64", player.get("id", "")),
                    "rounds_played": player.get("rounds_played"),
                    "is_bot": player.get("is_bot", False),
                }
                for _, key in STAT_FIELDS:
                    row[key] = player.get(key)
                result.append(row)
    map_diagnostics = []
    for map_no, map_obj in sorted(
        maps.items(),
        key=lambda item: int(item[0]) if str(item[0]).isdigit() else 999
    ):
        map_obj = map_obj or {}
        stats_obj = map_obj.get("stats") or {}
        scoreboard = stats_obj.get("scoreboard") or {}
        team_counts = {}
        for team_key in ("team_2", "team_3"):
            team_data = scoreboard.get(team_key) or {}
            team_counts[team_key] = len(team_data.get("list") or [])
        map_diagnostics.append(
            f"карта {map_no}: ключи карты={list(map_obj.keys())[:12]}, "
            f"ключи stats={list(stats_obj.keys())[:16]}, "
            f"ключи scoreboard={list(scoreboard.keys())[:10]}, "
            f"игроков team_2/team_3={team_counts['team_2']}/{team_counts['team_3']}"
        )

    map_total = len(maps)
    used_players_format = False
    if not result:
        alt_rows, alt_map_count = extract_rows_from_players(data, lobby_id, team_names)
        if alt_rows:
            result, map_total, used_players_format = alt_rows, alt_map_count, True

    if used_players_format:
        diagnostic = f"Формат players/match_stats: извлечено строк статистики — {len(result)}."
    elif not maps:
        diagnostic = (
            "В ответе API не найден путь match_more_stats.maps. "
            f"Ключи ответа: {list(data.keys())[:25]}. "
            f"Ключи match_more_stats: {list((data.get('match_more_stats') or {}).keys())[:20] if isinstance(data.get('match_more_stats'), dict) else type(data.get('match_more_stats')).__name__}."
        )
    elif not result:
        diagnostic = (
            "Карты в ответе есть, но строки игроков не извлечены. "
            + " | ".join(map_diagnostics)
        )
    else:
        diagnostic = f"Извлечено строк статистики: {len(result)}."

    return result, map_total, diagnostic

def make_workbook(all_rows, room_info, output_path):
    """Create one lifetime summary row per SteamID across all submitted rooms."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Игроки"

    # Group globally by SteamID, not by room or team.
    grouped = {}
    for row in all_rows:
        steamid = str(row.get("steamid64") or "").strip()
        if not steamid:
            # Fallback only when the API did not provide a SteamID.
            steamid = "name:" + str(row.get("player") or "Unknown").strip().casefold()
        if steamid not in grouped:
            grouped[steamid] = {"name": row.get("player") or "Unknown", "rows": [], "matches": set()}
        item = grouped[steamid]
        if row.get("player"):
            item["name"] = row["player"]
        item["rows"].append(row)
        item["matches"].add(str(row.get("lobby_id") or row.get("match_id") or "unknown"))

    def numeric_values(rows, key):
        values = []
        for r in rows:
            value = r.get(key)
            if isinstance(value, (int, float)):
                values.append(value)
            elif isinstance(value, str):
                try:
                    values.append(float(value.replace(",", ".")))
                except ValueError:
                    pass
        return values

    def total(rows, key):
        values = numeric_values(rows, key)
        return round(sum(values), 2) if values else 0

    def average(rows, key):
        values = numeric_values(rows, key)
        return round(sum(values) / len(values), 2) if values else None

    headers = [
        "Игрок", "SteamID64", "Матчей", "Карт",
        "Kills всего", "Deaths всего", "Assists всего", "+/- всего",
        "Общий K/D", "Средний ADR", "Средний HS %", "Средний KAST %",
        "Средний Rating", "MVP всего", "Entry kills всего", "Entry deaths всего",
        "1K", "2K", "3K", "4K", "5K",
        "1v1", "1v2", "1v3", "1v4", "1v5",
        "Средний KR", "Средний Influence",
    ]
    ws.append(headers)

    for steamid, item in sorted(grouped.items(), key=lambda pair: str(pair[1]["name"]).casefold()):
        rows = item["rows"]
        kills = total(rows, "k")
        deaths = total(rows, "d")
        overall_kd = round(kills / deaths, 2) if deaths else (float(kills) if kills else 0)
        map_count = len({(str(r.get("lobby_id")), str(r.get("map_no"))) for r in rows})
        ws.append([
            item["name"], steamid, len(item["matches"]), map_count,
            kills, deaths, total(rows, "a"), total(rows, "pm"),
            overall_kd, average(rows, "adr"), average(rows, "hs_pc"),
            average(rows, "kast"), average(rows, "rating"), total(rows, "mvp"),
            total(rows, "fk"), total(rows, "fd"),
            total(rows, "k1"), total(rows, "k2"), total(rows, "k3"),
            total(rows, "k4"), total(rows, "k5"),
            total(rows, "v1"), total(rows, "v2"), total(rows, "v3"),
            total(rows, "v4"), total(rows, "v5"),
            average(rows, "kr"), average(rows, "influence"),
        ])

    ws.freeze_panes = "A2"
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="243B53")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 26)
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="center")
    if ws.max_row >= 2:
        ws.auto_filter.ref = ws.dimensions

    wb.save(output_path)


def get_database_path():
    """Keep the database outside the temporary PyInstaller extraction folder."""
    base = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "CybershokeStats"
    base.mkdir(parents=True, exist_ok=True)
    return base / "cybershoke_stats.sqlite3"


def init_database():
    with sqlite3.connect(get_database_path()) as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS matches (
                lobby_id TEXT PRIMARY KEY,
                status TEXT NOT NULL,
                scanned_at TEXT NOT NULL,
                maps INTEGER DEFAULT 0,
                rows_count INTEGER DEFAULT 0,
                error TEXT DEFAULT '',
                match_date TEXT DEFAULT ''
            )
        """)
        existing_columns = {row[1] for row in conn.execute("PRAGMA table_info(matches)")}
        if "match_date" not in existing_columns:
            conn.execute("ALTER TABLE matches ADD COLUMN match_date TEXT DEFAULT ''")
        conn.execute("""
            CREATE TABLE IF NOT EXISTS player_rows (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                lobby_id TEXT NOT NULL,
                map_no TEXT,
                steamid64 TEXT,
                player TEXT,
                payload TEXT NOT NULL
            )
        """)
        conn.execute("CREATE INDEX IF NOT EXISTS idx_player_rows_lobby ON player_rows(lobby_id)")
        conn.execute("""
            CREATE TABLE IF NOT EXISTS hidden_players (
                steamid64 TEXT PRIMARY KEY,
                player TEXT NOT NULL DEFAULT ''
            )
        """)
        conn.commit()


def get_successfully_saved_lobbies():
    with sqlite3.connect(get_database_path()) as conn:
        return {
            row[0] for row in conn.execute(
                "SELECT lobby_id FROM matches WHERE status = 'success'"
            ).fetchall()
        }


def get_lobby_statuses():
    """Return {lobby_id: status} for every match already stored in the database."""
    with sqlite3.connect(get_database_path()) as conn:
        return dict(conn.execute("SELECT lobby_id, status FROM matches").fetchall())


def save_lobby_result(lobby_id, rows, map_count, status="success", error="", match_date=""):
    now = datetime.now().isoformat(timespec="seconds")
    with sqlite3.connect(get_database_path()) as conn:
        if status == "success":
            conn.execute("DELETE FROM player_rows WHERE lobby_id = ?", (str(lobby_id),))
            conn.executemany(
                """INSERT INTO player_rows
                   (lobby_id, map_no, steamid64, player, payload)
                   VALUES (?, ?, ?, ?, ?)""",
                [
                    (
                        str(lobby_id),
                        str(row.get("map_no", "")),
                        str(row.get("steamid64") or ""),
                        str(row.get("player") or ""),
                        json.dumps(row, ensure_ascii=False),
                    )
                    for row in rows
                ],
            )
        conn.execute("""
            INSERT INTO matches (lobby_id, status, scanned_at, maps, rows_count, error, match_date)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(lobby_id) DO UPDATE SET
                status=excluded.status,
                scanned_at=excluded.scanned_at,
                maps=excluded.maps,
                rows_count=excluded.rows_count,
                error=excluded.error,
                match_date=CASE WHEN excluded.match_date != '' THEN excluded.match_date ELSE matches.match_date END
        """, (str(lobby_id), status, now, int(map_count), len(rows), str(error), str(match_date or "")))
        conn.commit()


def load_all_saved_rows():
    with sqlite3.connect(get_database_path()) as conn:
        records = conn.execute(
            "SELECT payload FROM player_rows ORDER BY lobby_id, map_no, id"
        ).fetchall()
    return [json.loads(record[0]) for record in records]


def get_hidden_players():
    with sqlite3.connect(get_database_path()) as conn:
        return {row[0] for row in conn.execute("SELECT steamid64 FROM hidden_players").fetchall()}


def set_player_hidden(steamid, player, hidden=True):
    with sqlite3.connect(get_database_path()) as conn:
        if hidden:
            conn.execute(
                "INSERT OR REPLACE INTO hidden_players (steamid64, player) VALUES (?, ?)",
                (str(steamid), str(player))
            )
        else:
            conn.execute("DELETE FROM hidden_players WHERE steamid64 = ?", (str(steamid),))
        conn.commit()


def delete_players_from_rows(steamids):
    """Delete every saved stats row of the given players (by the same key as build_player_summary)."""
    targets = {str(s) for s in steamids}
    row_ids = []
    with sqlite3.connect(get_database_path()) as conn:
        for row_id, payload in conn.execute("SELECT id, payload FROM player_rows").fetchall():
            row = json.loads(payload)
            key = str(row.get("steamid64") or "").strip()
            if not key:
                key = "name:" + str(row.get("player") or "Unknown").strip().casefold()
            if key in targets:
                row_ids.append((row_id,))
        conn.executemany("DELETE FROM player_rows WHERE id = ?", row_ids)
        conn.executemany("DELETE FROM hidden_players WHERE steamid64 = ?", [(t,) for t in targets])
        conn.execute(
            "UPDATE matches SET rows_count = "
            "(SELECT COUNT(*) FROM player_rows WHERE player_rows.lobby_id = matches.lobby_id)"
        )
        conn.commit()
    return len(row_ids)


def load_saved_match_info():
    with sqlite3.connect(get_database_path()) as conn:
        return conn.execute("""
            SELECT lobby_id, status, scanned_at, maps, rows_count, error, match_date
            FROM matches ORDER BY scanned_at DESC
        """).fetchall()


def build_player_summary(all_rows):
    """Build the same all-time per-player summary that is exported to Excel."""
    grouped = {}
    for row in all_rows:
        steamid = str(row.get("steamid64") or "").strip()
        if not steamid:
            steamid = "name:" + str(row.get("player") or "Unknown").strip().casefold()
        if steamid not in grouped:
            grouped[steamid] = {"name": row.get("player") or "Unknown", "rows": [], "matches": set()}
        item = grouped[steamid]
        if row.get("player"):
            item["name"] = row["player"]
        item["rows"].append(row)
        item["matches"].add(str(row.get("lobby_id") or row.get("match_id") or "unknown"))

    def numeric_values(rows, key):
        values = []
        for row in rows:
            value = row.get(key)
            if isinstance(value, (int, float)):
                values.append(value)
            elif isinstance(value, str):
                try:
                    values.append(float(value.replace(",", ".")))
                except ValueError:
                    pass
        return values

    def total(rows, key):
        values = numeric_values(rows, key)
        return round(sum(values), 2) if values else 0

    def average(rows, key):
        values = numeric_values(rows, key)
        return round(sum(values) / len(values), 2) if values else None

    headers = [
        "Игрок", "SteamID64", "Матчей", "Карт",
        "Kills всего", "Deaths всего", "Assists всего", "+/- всего",
        "Общий K/D", "Средний ADR", "Средний HS %", "Средний KAST %",
        "Средний Rating", "MVP всего", "Entry kills всего", "Entry deaths всего",
        "1K", "2K", "3K", "4K", "5K",
        "1v1", "1v2", "1v3", "1v4", "1v5",
        "Средний KR", "Средний Influence",
    ]

    result = []
    for steamid, item in sorted(grouped.items(), key=lambda pair: str(pair[1]["name"]).casefold()):
        rows = item["rows"]
        kills = total(rows, "k")
        deaths = total(rows, "d")
        overall_kd = round(kills / deaths, 2) if deaths else (float(kills) if kills else 0)
        map_count = len({(str(r.get("lobby_id")), str(r.get("map_no"))) for r in rows})
        result.append([
            item["name"], steamid, len(item["matches"]), map_count,
            kills, deaths, total(rows, "a"), total(rows, "pm"),
            overall_kd, average(rows, "adr"), average(rows, "hs_pc"),
            average(rows, "kast"), average(rows, "rating"), total(rows, "mvp"),
            total(rows, "fk"), total(rows, "fd"),
            total(rows, "k1"), total(rows, "k2"), total(rows, "k3"),
            total(rows, "k4"), total(rows, "k5"),
            total(rows, "v1"), total(rows, "v2"), total(rows, "v3"),
            total(rows, "v4"), total(rows, "v5"),
            average(rows, "kr"), average(rows, "influence"),
        ])
    return headers, result



def extract_match_date(data):
    """Try common date/time keys in the API response without making extra requests."""
    candidates = {"date", "created_at", "created", "start_at", "started_at",
                  "match_date", "datetime", "timestamp", "date_create"}
    found = []
    def walk(obj):
        if isinstance(obj, dict):
            for key, value in obj.items():
                if str(key).lower() in candidates and value not in (None, ""):
                    found.append(value)
                if isinstance(value, (dict, list)):
                    walk(value)
        elif isinstance(obj, list):
            for value in obj:
                walk(value)
    walk(data)
    if not found:
        # Newer lobby format has no explicit match date; use the earliest player connect time.
        candidates = {"unixtime_connect"}
        walk(data)
        numbers = [v for v in found if isinstance(v, (int, float)) and v > 0]
        if numbers:
            found = [min(numbers)]
    if not found:
        return ""
    value = found[0]
    if isinstance(value, (int, float)):
        try:
            # Distinguish seconds from milliseconds.
            stamp = value / 1000 if value > 10_000_000_000 else value
            return datetime.fromtimestamp(stamp).strftime("%d.%m.%Y %H:%M")
        except (ValueError, OSError, OverflowError):
            return str(value)
    return str(value)[:40]


def steam_profile_url(steamid):
    value = str(steamid or "").strip()
    if value.isdigit() and len(value) >= 15:
        return f"https://steamcommunity.com/profiles/{value}"
    return ""


# Шаблон ссылки на матч. Если у сайта другой адрес страницы матча — поменяй только эту строку.
MATCH_URL_TEMPLATE = "https://cybershoke.net/match/{lobby_id}"

BASIC_COLUMNS = [
    "Сила", "Матчей", "Карт", "Kills всего", "Deaths всего", "Assists всего", "+/- всего",
    "Общий K/D", "Средний ADR", "Средний HS %", "Средний KAST %", "Средний Rating",
]


def match_url(lobby_id):
    return MATCH_URL_TEMPLATE.format(lobby_id=str(lobby_id).strip())


def get_settings_path():
    return get_database_path().with_name("settings.json")


def load_settings():
    try:
        with open(get_settings_path(), "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_settings(settings):
    try:
        with open(get_settings_path(), "w", encoding="utf-8") as f:
            json.dump(settings, f, ensure_ascii=False, indent=2)
    except OSError:
        logging.getLogger("cybershoke").exception("Could not save settings")


def delete_all_matches():
    """Remove every saved match and all player rows. Hidden-player list is kept."""
    with sqlite3.connect(get_database_path()) as conn:
        conn.execute("DELETE FROM player_rows")
        cursor = conn.execute("DELETE FROM matches")
        deleted = cursor.rowcount
        conn.commit()
    return deleted


# Составная оценка силы игрока: ни одна статистика не решает всё сама.
# (название метрики, вес)
STRENGTH_METRICS = [
    ("K/D", 0.28),
    ("ADR", 0.27),
    ("Rating", 0.20),
    ("KAST %", 0.10),
    ("HS %", 0.05),
    ("Ассисты/карта", 0.05),
    ("Entry-баланс/карта", 0.05),
]
STRENGTH_SHRINK_MAPS = 3  # при малом числе карт оценка подтягивается к среднему


def default_strength_weights():
    return {name: round(weight * 100) for name, weight in STRENGTH_METRICS}


def normalized_weights(weights=None):
    """Веса в процентах, приведённые к сумме 100. Некорректные или нулевые -> значения по умолчанию."""
    base = default_strength_weights()
    merged = {}
    for name in base:
        try:
            value = float((weights or {}).get(name, base[name]))
        except (TypeError, ValueError):
            value = base[name]
        merged[name] = max(0.0, value)
    total = sum(merged.values())
    if total <= 0:
        merged, total = {k: float(v) for k, v in base.items()}, float(sum(base.values()))
    return {name: value * 100 / total for name, value in merged.items()}


def describe_weights(weights=None):
    shown = normalized_weights(weights)
    return ", ".join(f"{name} ({round(value)}%)" for name, value in shown.items() if round(value) > 0)


def compute_player_strengths(headers, summary, weights=None):
    """Return {steamid: {"score": float, "maps": int, "metrics": int}}.

    Каждая метрика переводится в z-оценку относительно всех игроков в базе,
    затем берётся взвешенное среднее по доступным метрикам. Если у игрока мало
    карт, итог уменьшается коэффициентом maps / (maps + 3), чтобы случайный
    удачный матч не делал из игрока «звезду». weights — проценты по названиям метрик.
    """
    weight_for = normalized_weights(weights)
    idx = {h: i for i, h in enumerate(headers)}

    def num(row, header):
        value = row[idx[header]]
        return float(value) if isinstance(value, (int, float)) and not isinstance(value, bool) else None

    raw = {}
    for row in summary:
        steamid = str(row[idx["SteamID64"]])
        maps = num(row, "Карт") or 0.0
        assists = num(row, "Assists всего")
        fk = num(row, "Entry kills всего") or 0.0
        fd = num(row, "Entry deaths всего") or 0.0
        raw[steamid] = {
            "maps": maps,
            "values": {
                "K/D": num(row, "Общий K/D"),
                "ADR": num(row, "Средний ADR"),
                "Rating": num(row, "Средний Rating"),
                "KAST %": num(row, "Средний KAST %"),
                "HS %": num(row, "Средний HS %"),
                "Ассисты/карта": (assists / maps) if (maps and assists is not None) else None,
                "Entry-баланс/карта": ((fk - fd) / maps) if (maps and (fk or fd)) else None,
            },
        }

    stats = {}
    for name in weight_for:
        values = [d["values"][name] for d in raw.values() if d["values"][name] is not None]
        if len(values) < 2:
            continue
        mean = sum(values) / len(values)
        var = sum((v - mean) ** 2 for v in values) / len(values)
        std = var ** 0.5
        if std > 1e-9:
            stats[name] = (mean, std)

    result = {}
    for steamid, data in raw.items():
        weighted, weight_sum, used = 0.0, 0.0, 0
        for name, weight in weight_for.items():
            value = data["values"][name]
            if value is None or name not in stats or weight <= 0:
                continue
            mean, std = stats[name]
            z = max(-3.0, min(3.0, (value - mean) / std))
            weighted += weight * z
            weight_sum += weight
            used += 1
        score = weighted / weight_sum if weight_sum else 0.0
        maps = data["maps"]
        confidence = maps / (maps + STRENGTH_SHRINK_MAPS) if maps else 0.0
        result[steamid] = {"score": score * confidence, "maps": int(maps), "metrics": used}
    return result


def strength_to_display(score):
    """Перевод внутренней оценки в удобную шкалу (50 = средний игрок базы)."""
    return round(50 + 15 * score, 1)


class TeamSplitError(ValueError):
    """Условия «вместе / раздельно» невозможно выполнить."""


def split_teams(scores, together=(), apart=(), rng=None, tolerance=0.08, names=None):
    """Split players 0..n-1 into two teams with the closest possible total strength.

    together — группы индексов, которые обязаны быть в одной команде;
    apart    — пары индексов, которые обязаны быть в разных командах.
    Возвращает (team_a, team_b, diff). Перебираются все допустимые варианты, затем
    случайно выбирается один из почти идеальных (чтобы можно было «перемешать»).
    Если условия невыполнимы, выбрасывается TeamSplitError с понятным текстом.
    """
    rng = rng or random.Random()
    n = len(scores)

    def nm(i):
        return names[i] if names else str(i)

    # 1. «Вместе»: склеиваем игроков в компоненты.
    parent = list(range(n))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    for group in together:
        group = list(group)
        for other in group[1:]:
            ra, rb = find(group[0]), find(other)
            if ra != rb:
                parent[rb] = ra

    members = {}
    for i in range(n):
        members.setdefault(find(i), []).append(i)

    # 2. «Раздельно»: рёбра между компонентами, их надо раскрасить в два цвета.
    edges = {c: set() for c in members}
    for a, b in apart:
        ca, cb = find(a), find(b)
        if ca == cb:
            raise TeamSplitError(
                f"{nm(a)} и {nm(b)} нельзя разделить: они связаны правилом «вместе» (прямо или через других игроков)."
            )
        edges[ca].add(cb)
        edges[cb].add(ca)

    color, units = {}, []
    for start in members:
        if start in color:
            continue
        color[start] = 0
        sides = ([], [])
        stack = [start]
        while stack:
            c = stack.pop()
            sides[color[c]].extend(members[c])
            for d in edges[c]:
                if d not in color:
                    color[d] = 1 - color[c]
                    stack.append(d)
                elif color[d] == color[c]:
                    raise TeamSplitError(
                        "Правила «раздельно» противоречат друг другу: так игроков на две команды не разделить."
                    )
        units.append((sides[0], sides[1]))

    # 3. Перебор: каждый блок можно положить «как есть» или зеркально.
    cap_a = n // 2
    cap_b = n - cap_a
    units.sort(key=lambda u: -(len(u[0]) + len(u[1])))
    data = [
        (len(left), len(right), sum(scores[i] for i in left), sum(scores[i] for i in right))
        for left, right in units
    ]
    symmetric = cap_a == cap_b
    total = sum(scores)
    results = []
    best = [float("inf")]
    choice = [0] * len(units)

    def dfs(k, size_a, size_b, sum_a):
        if size_a > cap_a or size_b > cap_b:
            return
        if k == len(units):
            if size_a == cap_a:
                diff = abs(total - 2 * sum_a)
                results.append((diff, tuple(choice)))
                if diff < best[0]:
                    best[0] = diff
            return
        left_n, right_n, left_sum, right_sum = data[k]
        for orientation in (0, 1):
            if k == 0 and symmetric and orientation == 1:
                continue  # зеркальные варианты не нужны
            choice[k] = orientation
            if orientation == 0:
                dfs(k + 1, size_a + left_n, size_b + right_n, sum_a + left_sum)
            else:
                dfs(k + 1, size_a + right_n, size_b + left_n, sum_a + right_sum)

    dfs(0, 0, 0, 0.0)
    if not results:
        raise TeamSplitError(
            "С такими условиями не получается собрать команды нужного размера "
            "(например, слишком много игроков должны быть вместе)."
        )

    pool = [c for diff, c in results if diff <= best[0] + tolerance]
    picked = rng.choice(pool)
    team_a, team_b = [], []
    for k, (left, right) in enumerate(units):
        if picked[k] == 0:
            team_a += left
            team_b += right
        else:
            team_a += right
            team_b += left
    if symmetric and rng.random() < 0.5:
        team_a, team_b = team_b, team_a
    diff = abs(sum(scores[i] for i in team_a) - sum(scores[i] for i in team_b))
    return sorted(team_a), sorted(team_b), diff


# ---------- внешний вид: две темы (тёмно-серая и светлая) ----------
PALETTES = {
    "dark": {
        "bg": "#1f2023",          # фон окна
        "panel": "#2a2c30",       # панели, вкладки
        "field": "#232529",       # фон таблиц и полей ввода
        "field_alt": "#2b2d32",
        "border": "#3a3d43",
        "fg": "#e4e6ea",
        "muted": "#9aa0a8",
        "button": "#383b41",
        "button_hover": "#464a51",
        "select": "#48535f",      # выделенная строка
        "select_fg": "#ffffff",
        "accent": "#d4a62a",      # золотой акцент (прогресс, активная вкладка)
        "disabled_fg": "#6b7077",
        "title_bg": "#1f2023",    # цвет системной полосы заголовка окна (Windows 11)
        "title_fg": "#e4e6ea",
    },
    "light": {
        "bg": "#f3f3f3",
        "panel": "#e6e6e6",
        "field": "#ffffff",
        "field_alt": "#fafafa",
        "border": "#c9c9c9",
        "fg": "#1b1b1b",
        "muted": "#6a6a6a",
        "button": "#e4e4e4",
        "button_hover": "#d6d6d6",
        "select": "#cfe3f7",
        "select_fg": "#000000",
        "accent": "#0067c0",
        "disabled_fg": "#a0a0a0",
        "title_bg": "#f3f3f3",
        "title_fg": "#1b1b1b",
    },
}
PALETTES["dark"].update({"stripe": "#292b2f", "good": "#7bd88f", "bad": "#f08c84",
                         "danger": "#e5645d", "accent_fg": "#1b1b1b"})
PALETTES["light"].update({"stripe": "#f4f6f8", "good": "#1a7f37", "bad": "#cf222e",
                          "danger": "#c42b1c", "accent_fg": "#ffffff"})
THEME = dict(PALETTES["dark"], name="dark")
ICON_FILENAME = "app_icon.ico"


def set_theme(name):
    if name not in PALETTES:
        name = "dark"
    THEME.clear()
    THEME.update(PALETTES[name])
    THEME["name"] = name


def resource_path(name):
    """Путь к файлу ресурса и при обычном запуске, и внутри собранного exe (PyInstaller)."""
    base = getattr(sys, "_MEIPASS", None) or os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, name)


def _colorref(hex_color):
    h = hex_color.lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return (b << 16) | (g << 8) | r  # Windows COLORREF = 0x00BBGGRR


def apply_titlebar(window):
    """Перекрасить системную полосу заголовка окна под тему (Windows 10/11). На других ОС ничего не делает."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        window.update_idletasks()
        user32 = ctypes.windll.user32
        user32.GetParent.restype = ctypes.c_void_p
        user32.GetParent.argtypes = [ctypes.c_void_p]
        hwnd = user32.GetParent(window.winfo_id()) or window.winfo_id()
        dwm = ctypes.windll.dwmapi

        def set_attr(attribute, value):
            val = ctypes.c_int(value)
            return dwm.DwmSetWindowAttribute(
                ctypes.c_void_p(hwnd), ctypes.c_uint(attribute), ctypes.byref(val), ctypes.sizeof(val)
            )

        dark = 1 if THEME.get("name") == "dark" else 0
        if set_attr(20, dark) != 0:   # DWMWA_USE_IMMERSIVE_DARK_MODE (Windows 10 2004+ / 11)
            set_attr(19, dark)        # то же для Windows 10 1809–1909
        set_attr(35, _colorref(THEME["title_bg"]))   # DWMWA_CAPTION_COLOR (Windows 11)
        set_attr(36, _colorref(THEME["title_fg"]))   # DWMWA_TEXT_COLOR (Windows 11)
        set_attr(34, _colorref(THEME["border"]))     # DWMWA_BORDER_COLOR (Windows 11)
        # Заставляем окно перерисовать рамку, иначе цвет применится только после смены фокуса.
        user32.SetWindowPos.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_int, ctypes.c_int,
                                        ctypes.c_int, ctypes.c_int, ctypes.c_uint]
        user32.SetWindowPos(ctypes.c_void_p(hwnd), None, 0, 0, 0, 0, 0x0002 | 0x0001 | 0x0004 | 0x0010 | 0x0020)
    except Exception:
        logging.getLogger("cybershoke").exception("Could not style title bar")


def apply_theme(root):
    t = THEME
    style = ttk.Style(root)
    try:
        style.theme_use("clam")  # единственная встроенная тема, которую можно нормально перекрасить
    except tk.TclError:
        pass
    root.configure(bg=t["bg"])

    style.configure(".", background=t["bg"], foreground=t["fg"], fieldbackground=t["field"],
                    bordercolor=t["border"], lightcolor=t["border"], darkcolor=t["border"],
                    troughcolor=t["field"], focuscolor=t["bg"], insertcolor=t["fg"])
    style.configure("TFrame", background=t["bg"])
    style.configure("TLabel", background=t["bg"], foreground=t["fg"])
    style.configure("Muted.TLabel", background=t["bg"], foreground=t["muted"])
    style.configure("TLabelframe", background=t["bg"], bordercolor=t["border"])
    style.configure("TLabelframe.Label", background=t["bg"], foreground=t["muted"])

    style.configure("Status.TFrame", background=t["panel"])
    style.configure("Status.TLabel", background=t["panel"], foreground=t["muted"])
    style.configure("Empty.TLabel", background=t["field"], foreground=t["muted"], font=("Segoe UI", 11))
    for entry_style in ("TEntry", "TCombobox", "TSpinbox"):
        style.configure(entry_style, fieldbackground=t["field"], foreground=t["fg"], background=t["button"],
                        bordercolor=t["border"], lightcolor=t["border"], darkcolor=t["border"],
                        arrowcolor=t["muted"], insertcolor=t["fg"], padding=px(4))
    style.map("TCombobox", fieldbackground=[("readonly", t["field"])], foreground=[("readonly", t["fg"])],
              selectbackground=[("readonly", t["field"])], selectforeground=[("readonly", t["fg"])],
              background=[("active", t["button_hover"])])
    style.map("TEntry", fieldbackground=[("disabled", t["panel"])])
    root.option_add("*TCombobox*Listbox.background", t["field"])
    root.option_add("*TCombobox*Listbox.foreground", t["fg"])
    root.option_add("*TCombobox*Listbox.selectBackground", t["select"])
    root.option_add("*TCombobox*Listbox.selectForeground", t["select_fg"])
    style.configure("TCheckbutton", background=t["bg"], foreground=t["fg"])
    style.map("TCheckbutton", background=[("active", t["bg"])], foreground=[("disabled", t["disabled_fg"])])

    style.configure("Treeview", background=t["field"], fieldbackground=t["field"], foreground=t["fg"],
                    bordercolor=t["border"], rowheight=px(24), relief="flat")
    style.map("Treeview", background=[("selected", t["select"])], foreground=[("selected", t["select_fg"])])
    style.configure("Treeview.Heading", background=t["panel"], foreground=t["fg"], bordercolor=t["border"],
                    relief="flat", padding=(6, 5))
    style.map("Treeview.Heading", background=[("active", t["button_hover"])])

    style.configure("TNotebook", background=t["bg"], bordercolor=t["border"], tabmargins=(2, 4, 2, 0))
    style.configure("TNotebook.Tab", background=t["panel"], foreground=t["muted"], padding=(px(14), px(6)),
                    bordercolor=t["border"])
    style.map("TNotebook.Tab",
              background=[("selected", t["field_alt"]), ("active", t["button_hover"])],
              foreground=[("selected", t["accent"]), ("active", t["fg"])])

    for orient in ("Vertical", "Horizontal"):
        style.configure(f"{orient}.TScrollbar", background=t["button"], troughcolor=t["field"],
                        bordercolor=t["field"], arrowcolor=t["muted"], lightcolor=t["button"],
                        darkcolor=t["button"], relief="flat")
        style.map(f"{orient}.TScrollbar", background=[("active", t["button_hover"])])

    style.configure("Horizontal.TProgressbar", background=t["accent"], troughcolor=t["field"],
                    bordercolor=t["border"], lightcolor=t["accent"], darkcolor=t["accent"])
    return style


def style_text_widget(widget):
    t = THEME
    widget.configure(bg=t["field"], fg=t["fg"], insertbackground=t["fg"],
                     selectbackground=t["select"], selectforeground=t["select_fg"],
                     relief="flat", borderwidth=0, highlightthickness=1,
                     highlightbackground=t["border"], highlightcolor=t["muted"])


def style_menu(menu):
    t = THEME
    menu.configure(bg=t["panel"], fg=t["fg"], activebackground=t["select"], activeforeground=t["select_fg"],
                   disabledforeground=t["disabled_fg"], borderwidth=1, relief="flat")


def style_window(win):
    win.configure(bg=THEME["bg"])
    win.after_idle(lambda: apply_titlebar(win))


def _hex_to_rgb(color):
    c = color.lstrip("#")
    return int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)


def _blend(color_a, color_b, amount):
    """Смешать два цвета: amount=0 -> color_a, amount=1 -> color_b."""
    a, b = _hex_to_rgb(color_a), _hex_to_rgb(color_b)
    mixed = tuple(int(round(x + (y - x) * amount)) for x, y in zip(a, b))
    return "#%02x%02x%02x" % mixed


_RR_CACHE = {}


def rounded_rect_photo(width, height, radius, fill, outline):
    """Скруглённый прямоугольник со сглаженными краями (рисуется в 4-кратном размере и уменьшается)."""
    key = (width, height, radius, fill, outline)
    photo = _RR_CACHE.get(key)
    if photo is None:
        if len(_RR_CACHE) > 400:
            _RR_CACHE.clear()
        ss = 4
        image = Image.new("RGBA", (width * ss, height * ss), (0, 0, 0, 0))
        draw = ImageDraw.Draw(image)
        draw.rounded_rectangle((0, 0, width * ss - 1, height * ss - 1), radius=radius * ss, fill=outline)
        draw.rounded_rectangle((ss, ss, width * ss - 1 - ss, height * ss - 1 - ss),
                               radius=max(radius * ss - ss, 1), fill=fill)
        photo = ImageTk.PhotoImage(image.resize((width, height), Image.LANCZOS))
        _RR_CACHE[key] = photo
    return photo


class RoundedButton(tk.Canvas):
    """Кнопка с закруглёнными углами. kind: normal / accent (главное действие) / danger (удаление)."""

    _registry = weakref.WeakSet()

    def __init__(self, parent, text="", command=None, state="normal", kind="normal",
                 radius=10, padx=14, pady=7, **kwargs):
        self._text = text
        self._command = command
        self._state = state
        self._kind = kind
        self._radius = px(radius)
        self._padx = px(padx)
        self._pady = px(pady)
        self._hover = False
        self._pressed = False
        self._photo = None
        self._font = tkfont.nametofont("TkDefaultFont")
        self._bw = self._bh = 1
        super().__init__(parent, bg=THEME["bg"], highlightthickness=0, bd=0, takefocus=0, **kwargs)
        self._fit()
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<Configure>", self._on_configure)
        RoundedButton._registry.add(self)
        self._apply_cursor()
        self._draw()

    # --- размеры и отрисовка ---
    def _fit(self):
        self._bw = self._font.measure(self._text) + 2 * self._padx
        self._bh = self._font.metrics("linespace") + 2 * self._pady
        tk.Canvas.configure(self, width=self._bw, height=self._bh)

    def _on_configure(self, event):
        if event.width > 1 and (event.width != self._bw or event.height != self._bh):
            self._bw, self._bh = event.width, event.height
            self._draw()

    def _colors(self):
        t = THEME
        if self._state == "disabled":
            return t["panel"], t["border"], t["disabled_fg"]
        pressed = self._pressed and self._hover
        if self._kind == "accent":
            base = t["accent"]
            fill = _blend(base, "#000000", 0.2) if pressed else _blend(base, "#ffffff", 0.18) if self._hover else base
            return fill, fill, t["accent_fg"]
        if self._kind == "danger":
            if pressed:
                fill = _blend(t["danger"], "#000000", 0.2)
            elif self._hover:
                fill = t["danger"]
            else:
                fill = t["button"]
            return fill, t["danger"], "#ffffff" if self._hover else t["danger"]
        if pressed:
            return t["select"], t["border"], t["select_fg"]
        if self._hover:
            return t["button_hover"], t["border"], t["fg"]
        return t["button"], t["border"], t["fg"]

    def _round_rect(self, x1, y1, x2, y2, r, **kw):
        points = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2,
                  x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
        return self.create_polygon(points, smooth=True, **kw)

    def _draw(self):
        self.delete("all")
        fill, outline, fg = self._colors()
        if PIL_AVAILABLE and self._bw > 4 and self._bh > 4:
            self._photo = rounded_rect_photo(int(self._bw), int(self._bh), self._radius, fill, outline)
            self.create_image(0, 0, anchor="nw", image=self._photo)
        else:
            self._round_rect(1, 1, self._bw - 1, self._bh - 1, self._radius, fill=fill, outline=outline)
        self.create_text(self._bw / 2, self._bh / 2, text=self._text, fill=fg, font=self._font)

    def _apply_cursor(self):
        tk.Canvas.configure(self, cursor="arrow" if self._state == "disabled" else "hand2")

    # --- события ---
    def _on_enter(self, _event):
        self._hover = True
        self._draw()

    def _on_leave(self, _event):
        self._hover = False
        self._pressed = False
        self._draw()

    def _on_press(self, _event):
        if self._state != "disabled":
            self._pressed = True
            self._draw()

    def _on_release(self, _event):
        was_pressed = self._pressed
        self._pressed = False
        self._draw()
        if was_pressed and self._hover and self._state != "disabled" and self._command:
            self._command()

    def invoke(self):
        if self._state != "disabled" and self._command:
            self._command()

    # --- совместимость с ttk.Button ---
    def configure(self, cnf=None, **kw):
        if cnf:
            kw.update(cnf)
        redraw = False
        if "state" in kw:
            self._state = kw.pop("state")
            self._pressed = False
            self._apply_cursor()
            redraw = True
        if "text" in kw:
            self._text = kw.pop("text")
            self._fit()
            redraw = True
        if "command" in kw:
            self._command = kw.pop("command")
        if "kind" in kw:
            self._kind = kw.pop("kind")
            redraw = True
        if kw:
            tk.Canvas.configure(self, **kw)
        if redraw:
            self._draw()

    config = configure

    def cget(self, key):
        if key == "state":
            return self._state
        if key == "text":
            return self._text
        return tk.Canvas.cget(self, key)

    def refresh_theme(self):
        tk.Canvas.configure(self, bg=THEME["bg"])
        self._draw()


# ---------- масштаб интерфейса (DPI) ----------
UI_SCALE = 1.0


def px(value):
    """Пиксели с учётом масштаба Windows (125 %, 150 % ...)."""
    return int(round(value * UI_SCALE))


def enable_high_dpi():
    """Сказать Windows, что программа сама умеет масштабироваться, иначе текст выглядит размытым."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def detect_ui_scale(root):
    global UI_SCALE
    try:
        UI_SCALE = max(1.0, min(3.0, root.winfo_fpixels("1i") / 96.0))
    except tk.TclError:
        UI_SCALE = 1.0
    return UI_SCALE


# ---------- период статистики ----------
PERIODS = [
    ("all", "Всё время"),
    ("last5", "Последние 5 матчей"),
    ("last10", "Последние 10 матчей"),
    ("last20", "Последние 20 матчей"),
    ("last50", "Последние 50 матчей"),
    ("d7", "Последние 7 дней"),
    ("d30", "Последние 30 дней"),
    ("d90", "Последние 90 дней"),
]


def period_label(key):
    return dict(PERIODS).get(key, "Всё время")


def parse_match_datetime(match_date, scanned_at=""):
    """Дата матча из базы -> datetime. Если даты нет, берём дату добавления; иначе самое раннее время."""
    text = str(match_date or "").strip()
    for fmt in ("%d.%m.%Y %H:%M", "%d.%m.%Y"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            pass
    for candidate in (text, str(scanned_at or "").strip()):
        if candidate:
            try:
                return datetime.fromisoformat(candidate[:19].replace("Z", ""))
            except ValueError:
                pass
    return datetime.min


def filter_rows_by_period(rows, period, matches_info, now=None):
    """Оставить только строки матчей, попадающих в выбранный период."""
    if period == "all" or not period:
        return rows
    dates = {
        str(m[0]): parse_match_datetime(m[6], m[2])
        for m in matches_info if m[1] == "success"
    }
    if period.startswith("last"):
        count = int(period[4:])
        keep = set(sorted(dates, key=lambda lobby: dates[lobby], reverse=True)[:count])
    elif period.startswith("d"):
        cutoff = (now or datetime.now()) - timedelta(days=int(period[1:]))
        keep = {lobby for lobby, stamp in dates.items() if stamp >= cutoff}
    else:
        return rows
    return [row for row in rows if str(row.get("lobby_id")) in keep]


def row_player_key(row):
    steamid = str(row.get("steamid64") or "").strip()
    return steamid or "name:" + str(row.get("player") or "Unknown").strip().casefold()


def collect_avatar_urls(rows):
    urls = {}
    for row in rows:
        url = row.get("avatar")
        if isinstance(url, str) and url.startswith("https://"):
            urls[row_player_key(row)] = url
    return urls


# ---------- история игрока ----------
def build_player_history(all_rows, matches_info, steamid):
    """Список матчей игрока (по одному элементу на матч), от старых к новым."""
    info = {str(m[0]): (m[6], m[2]) for m in matches_info}
    per_match = {}
    for row in all_rows:
        if row_player_key(row) == steamid:
            per_match.setdefault(str(row.get("lobby_id")), []).append(row)

    def numbers(rows, key):
        values = []
        for r in rows:
            v = r.get(key)
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                values.append(float(v))
            elif isinstance(v, str):
                try:
                    values.append(float(v.replace(",", ".")))
                except ValueError:
                    pass
        return values

    history = []
    for lobby, rows in per_match.items():
        match_date, scanned_at = info.get(lobby, ("", ""))
        kills, deaths = sum(numbers(rows, "k")), sum(numbers(rows, "d"))
        adr, hs, rating = numbers(rows, "adr"), numbers(rows, "hs_pc"), numbers(rows, "rating")
        history.append({
            "lobby_id": lobby,
            "date": parse_match_datetime(match_date, scanned_at),
            "date_text": match_date or str(scanned_at or "")[:16].replace("T", " "),
            "maps": len({str(r.get("map_no")) for r in rows}),
            "k": int(kills), "d": int(deaths), "a": int(sum(numbers(rows, "a"))),
            "kd": round(kills / deaths, 2) if deaths else float(kills),
            "adr": round(sum(adr) / len(adr), 1) if adr else None,
            "hs": round(sum(hs) / len(hs), 1) if hs else None,
            "rating": round(sum(rating) / len(rating), 2) if rating else None,
        })
    history.sort(key=lambda item: item["date"])
    return history


# ---------- резервные копии базы ----------
BACKUP_REASONS = {
    "manual": "Вручную",
    "before_delete_all": "Перед удалением всех матчей",
    "before_delete_players": "Перед удалением игроков",
    "before_delete_matches": "Перед удалением матчей",
    "before_restore": "Перед восстановлением",
}
BACKUP_KEEP = 25


def get_backup_dir():
    directory = get_database_path().with_name("backups")
    directory.mkdir(parents=True, exist_ok=True)
    return directory


def create_backup(reason="manual"):
    """Consistent copy of the live database (sqlite backup API). Returns the new file path or None."""
    source_path = get_database_path()
    if not source_path.exists():
        return None
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    target = get_backup_dir() / f"cybershoke_stats_{stamp}_{reason}.sqlite3"
    counter = 1
    while target.exists():
        counter += 1
        target = get_backup_dir() / f"cybershoke_stats_{stamp}_{reason}_{counter}.sqlite3"
    source = sqlite3.connect(source_path)
    destination = sqlite3.connect(target)
    try:
        source.backup(destination)
    finally:
        destination.close()
        source.close()
    prune_backups()
    return target


def prune_backups(keep=BACKUP_KEEP):
    files = sorted(get_backup_dir().glob("cybershoke_stats_*.sqlite3"), key=lambda p: p.name, reverse=True)
    for old in files[keep:]:
        try:
            old.unlink()
        except OSError:
            pass


def list_backups():
    result = []
    for path in sorted(get_backup_dir().glob("cybershoke_stats_*.sqlite3"), key=lambda p: p.name, reverse=True):
        body = path.stem[len("cybershoke_stats_"):]
        stamp_text, reason = body[:15], body[16:]
        reason = re.sub(r"_\d+$", "", reason)
        try:
            created = datetime.strptime(stamp_text, "%Y%m%d_%H%M%S")
        except ValueError:
            created = datetime.fromtimestamp(path.stat().st_mtime)
        matches = None
        try:
            conn = sqlite3.connect(f"file:{path.as_posix()}?mode=ro", uri=True)
            try:
                matches = conn.execute("SELECT COUNT(*) FROM matches WHERE status = 'success'").fetchone()[0]
            finally:
                conn.close()
        except sqlite3.Error:
            pass
        result.append({
            "path": path, "created": created, "reason": BACKUP_REASONS.get(reason, reason or "—"),
            "matches": matches, "size": path.stat().st_size,
        })
    return result


def restore_backup(path):
    """Replace the live database by the chosen copy. The current state is saved first."""
    safety = create_backup("before_restore")
    source = sqlite3.connect(path)
    destination = sqlite3.connect(get_database_path())
    try:
        source.backup(destination)
    finally:
        destination.close()
        source.close()
    init_database()
    return safety


def delete_matches(lobby_ids):
    ids = [(str(i),) for i in lobby_ids]
    with sqlite3.connect(get_database_path()) as conn:
        conn.executemany("DELETE FROM player_rows WHERE lobby_id = ?", ids)
        conn.executemany("DELETE FROM matches WHERE lobby_id = ?", ids)
        conn.commit()
    return len(ids)


# ---------- таблица для Excel «как на экране» ----------
def make_table_workbook(headers, rows, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Игроки"
    ws.append(list(headers))
    for row in rows:
        ws.append(["" if v is None else v for v in row])
    ws.freeze_panes = "B2"
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="243B53")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 26)
    for r in ws.iter_rows(min_row=2):
        for cell in r:
            cell.alignment = Alignment(vertical="center")
    if ws.max_row >= 2:
        ws.auto_filter.ref = ws.dimensions
    wb.save(output_path)


# ---------- подсказки при наведении ----------
class Tooltip:
    def __init__(self, widget, text, delay=550):
        self.widget, self.text, self.delay = widget, text, delay
        self._after = None
        self._tip = None
        widget.bind("<Enter>", self._schedule, add="+")
        widget.bind("<Leave>", self._hide, add="+")
        widget.bind("<ButtonPress>", self._hide, add="+")

    def _schedule(self, _event=None):
        self._cancel()
        self._after = self.widget.after(self.delay, self._show)

    def _cancel(self):
        if self._after:
            try:
                self.widget.after_cancel(self._after)
            except tk.TclError:
                pass
            self._after = None

    def _show(self):
        self._after = None
        if self._tip or not self.text:
            return
        try:
            x = self.widget.winfo_rootx() + px(10)
            y = self.widget.winfo_rooty() + self.widget.winfo_height() + px(6)
            tip = tk.Toplevel(self.widget)
            tip.wm_overrideredirect(True)
            tip.wm_geometry(f"+{x}+{y}")
            tk.Label(
                tip, text=self.text, justify="left", bg=THEME["panel"], fg=THEME["fg"],
                highlightthickness=1, highlightbackground=THEME["border"], bd=0,
                padx=px(8), pady=px(4), wraplength=px(340),
            ).pack()
            self._tip = tip
        except tk.TclError:
            self._tip = None

    def _hide(self, _event=None):
        self._cancel()
        if self._tip is not None:
            try:
                self._tip.destroy()
            except tk.TclError:
                pass
            self._tip = None


# ---------- аватарки игроков ----------
class AvatarStore:
    """Скачивает аватарки Steam в фоне, хранит на диске и отдаёт круглые картинки для таблицы."""

    ALLOWED_HOSTS = ("steamstatic.com", "akamaihd.net")

    def __init__(self, directory, messages):
        self.directory = Path(directory)
        self.messages = messages
        self.directory.mkdir(parents=True, exist_ok=True)
        self._queue = queue.Queue()
        self._thread = None
        self._requested = set()
        self._photos = {}
        self.logger = logging.getLogger("cybershoke")

    @staticmethod
    def usable_id(steamid):
        return str(steamid).isdigit()

    def raw_path(self, steamid):
        return self.directory / f"{steamid}.jpg"

    def _allowed(self, url):
        try:
            parsed = urlparse(url)
        except ValueError:
            return False
        host = (parsed.hostname or "").lower()
        return parsed.scheme == "https" and any(host == h or host.endswith("." + h) for h in self.ALLOWED_HOSTS)

    def request(self, wanted):
        """wanted: {steamid: url}. Скачивает только то, чего ещё нет на диске."""
        if not PIL_AVAILABLE:
            return
        for steamid, url in wanted.items():
            if steamid in self._requested or not self.usable_id(steamid):
                continue
            self._requested.add(steamid)
            if not self.raw_path(steamid).exists() and self._allowed(url):
                self._queue.put((steamid, url))
        if not self._queue.empty() and (self._thread is None or not self._thread.is_alive()):
            self._thread = threading.Thread(target=self._run, name="Avatar-Downloader", daemon=True)
            self._thread.start()

    def _run(self):
        while True:
            try:
                steamid, url = self._queue.get_nowait()
            except queue.Empty:
                return
            candidates = [url.replace("_full.jpg", "_medium.jpg"), url] if "_full.jpg" in url else [url]
            for candidate in candidates:
                try:
                    response = requests.get(candidate, timeout=8, headers={"User-Agent": "Mozilla/5.0"})
                    data = response.content
                    if response.status_code != 200 or not data or len(data) > 1_000_000:
                        continue
                    Image.open(BytesIO(data)).verify()
                    self.raw_path(steamid).write_bytes(data)
                    self.messages.put(("avatar", steamid))
                    break
                except Exception:
                    self.logger.debug("Avatar download failed for %s", steamid, exc_info=True)

    def _circle(self, image, size):
        scale = 4
        image = image.convert("RGBA").resize((size, size), Image.LANCZOS)
        mask = Image.new("L", (size * scale, size * scale), 0)
        ImageDraw.Draw(mask).ellipse((0, 0, size * scale - 1, size * scale - 1), fill=255)
        image.putalpha(mask.resize((size, size), Image.LANCZOS))
        return image

    def photo(self, steamid, size):
        """Круглая аватарка нужного размера или None, если файла ещё нет."""
        if not PIL_AVAILABLE:
            return None
        key = (steamid, size)
        if key not in self._photos:
            path = self.raw_path(steamid) if self.usable_id(steamid) else None
            if not path or not path.exists():
                return None
            try:
                self._photos[key] = ImageTk.PhotoImage(self._circle(Image.open(path), size))
            except Exception:
                self.logger.debug("Avatar decode failed for %s", steamid, exc_info=True)
                return None
        return self._photos[key]

    def placeholder(self, size):
        if not PIL_AVAILABLE:
            return None
        key = ("placeholder", size, THEME["border"])
        if key not in self._photos:
            blank = Image.new("RGBA", (size, size), THEME["border"])
            self._photos[key] = ImageTk.PhotoImage(self._circle(blank, size))
        return self._photos[key]

    def drop_cache(self):
        self._photos.clear()


# ---------- график ----------
def draw_line_chart(canvas, labels, values, title="", reference=None, unit_digits=2):
    """Простой линейный график на Canvas в цветах текущей темы."""
    t = THEME
    canvas.delete("all")
    canvas.configure(bg=t["field"])
    width, height = max(canvas.winfo_width(), 200), max(canvas.winfo_height(), 120)
    left, right, top, bottom = px(54), px(18), px(30), px(34)
    plot_w, plot_h = width - left - right, height - top - bottom
    canvas.create_text(left, px(12), text=title, anchor="w", fill=t["fg"], font=("Segoe UI", 10, "bold"))
    points = [(i, v) for i, v in enumerate(values) if v is not None]
    if len(points) < 2:
        canvas.create_text(width / 2, height / 2, text="Мало матчей для графика (нужно хотя бы 2)", fill=t["muted"])
        return
    ys = [v for _, v in points] + ([reference] if reference is not None else [])
    lo, hi = min(ys), max(ys)
    if hi - lo < 1e-9:
        lo, hi = lo - 1, hi + 1
    pad = (hi - lo) * 0.12
    lo, hi = lo - pad, hi + pad
    n = max(len(values) - 1, 1)

    def X(i):
        return left + plot_w * i / n

    def Y(v):
        return top + plot_h * (1 - (v - lo) / (hi - lo))

    for k in range(5):
        value = lo + (hi - lo) * k / 4
        y = Y(value)
        canvas.create_line(left, y, width - right, y, fill=t["border"])
        canvas.create_text(left - px(8), y, text=f"{value:.{unit_digits}f}", anchor="e", fill=t["muted"], font=("Segoe UI", 8))
    if reference is not None and lo < reference < hi:
        canvas.create_line(left, Y(reference), width - right, Y(reference), fill=t["muted"], dash=(4, 3))
    # скользящее среднее по 3 матчам
    avg = []
    for idx, (i, v) in enumerate(points):
        window = [p[1] for p in points[max(0, idx - 2): idx + 1]]
        avg.append((i, sum(window) / len(window)))
    if len(avg) >= 3:
        canvas.create_line(*[c for i, v in avg for c in (X(i), Y(v))], fill=t["accent"], width=2, smooth=True)
    canvas.create_line(*[c for i, v in points for c in (X(i), Y(v))], fill=t["fg"], width=1)
    r = px(3)
    for i, v in points:
        canvas.create_oval(X(i) - r, Y(v) - r, X(i) + r, Y(v) + r, fill=t["fg"], outline=t["field"])
    last_i, last_v = points[-1]
    canvas.create_text(X(last_i), Y(last_v) - px(10), text=f"{last_v:.{unit_digits}f}", fill=t["accent"], font=("Segoe UI", 9, "bold"))
    canvas.create_text(left, height - px(14), text=str(labels[0]), anchor="w", fill=t["muted"], font=("Segoe UI", 8))
    canvas.create_text(width - right, height - px(14), text=str(labels[-1]), anchor="e", fill=t["muted"], font=("Segoe UI", 8))
    canvas.create_text(width / 2, height - px(14), text="золотая линия — среднее за 3 матча",
                       fill=t["muted"], font=("Segoe UI", 8))


class App:
    def __init__(self, root):
        self.root = root
        self.logger = logging.getLogger("cybershoke")
        self.settings = load_settings()
        _RR_CACHE.clear()
        detect_ui_scale(root)
        set_theme(self.settings.get("theme", "dark"))
        apply_theme(root)
        try:
            root.iconbitmap(default=resource_path(ICON_FILENAME))
        except tk.TclError:
            self.logger.warning("Could not load window icon %s", ICON_FILENAME)
        self._heartbeat_lock = threading.Lock()
        self._last_ui_heartbeat = time.monotonic()
        self._ui_stall_active = False
        self._last_stall_log = 0.0
        self.logger.info("Tk initialized: Tcl=%s Tk=%s", root.tk.call("info", "patchlevel"), root.tk.call("package", "require", "Tk"))
        self.logger.info("Building application interface")
        self.root.report_callback_exception = self._report_callback_exception
        self.root.after(250, self._ui_heartbeat)
        threading.Thread(target=self._ui_watchdog, name="UI-Watchdog", daemon=True).start()
        self.root.title("Cybershoke — сбор статистики")
        self.root.minsize(px(980), px(620))
        self.messages = queue.Queue()
        self.restore_window_geometry()
        self.sort_state = {}
        self.worker_running = False
        self.match_errors = {}
        init_database()
        self.keep_only = None  # None = показывать всех; set(steamid) = только эти игроки
        saved_period = self.settings.get("period", "all")
        self.period_key = saved_period if saved_period in dict(PERIODS) else "all"
        self.row_data, self.row_class, self.iid_by_sid = {}, {}, {}
        self._refresh_after = None
        self.avatar_size = px(20)
        self.avatars = AvatarStore(get_database_path().with_name("avatars"), self.messages)

        self.status_var = tk.StringVar(value="Готово")
        status_bar = ttk.Frame(root, style="Status.TFrame")
        status_bar.pack(side="bottom", fill="x")
        ttk.Label(status_bar, textvariable=self.status_var, style="Status.TLabel").pack(
            side="left", padx=px(12), pady=px(4))
        self.status_right = ttk.Label(status_bar, text="", style="Status.TLabel")
        self.status_right.pack(side="right", padx=px(12), pady=px(4))

        outer = ttk.Frame(root, padding=12)
        outer.pack(fill="both", expand=True)

        controls = ttk.Frame(outer)
        controls.pack(fill="x", pady=(0, 8))
        self.scan_button = RoundedButton(controls, text="Проверить и добавить новые матчи", command=self.start, kind="accent")
        self.scan_button.pack(side="left")
        self.export_button = RoundedButton(controls, text="Экспортировать в Excel", command=self.export_excel)
        self.export_button.pack(side="left", padx=(8, 0))
        self.backups_button = RoundedButton(controls, text="Копии базы…", command=self.open_backups_dialog)
        self.backups_button.pack(side="left", padx=(8, 0))
        self.hidden_button = RoundedButton(controls, text="Скрытые игроки…", command=self.manage_hidden)
        self.hidden_button.pack(side="left", padx=(8, 0))
        self.delete_button = RoundedButton(controls, text="Удалить все матчи", command=self.delete_all_matches_ui, kind="danger")
        self.delete_button.pack(side="left", padx=(8, 0))
        self.progress = ttk.Progressbar(controls, mode="determinate", length=px(160), maximum=100)
        self.progress.pack(side="right", fill="x", expand=True, padx=(12, 0))

        filters = ttk.Frame(outer)
        filters.pack(fill="x", pady=(0, 8))
        ttk.Label(filters, text="Период:").pack(side="left")
        self.period_var = tk.StringVar(value=period_label(self.period_key))
        self.period_box = ttk.Combobox(filters, textvariable=self.period_var, state="readonly", width=22,
                                       values=[label for _, label in PERIODS])
        self.period_box.pack(side="left", padx=(6, 18))
        self.period_box.bind("<<ComboboxSelected>>", self.on_period_changed)
        ttk.Label(filters, text="Поиск:").pack(side="left")
        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(filters, textvariable=self.search_var, width=26)
        self.search_entry.pack(side="left", padx=(6, 4))
        self.search_clear = RoundedButton(filters, text="×", command=self.clear_search, padx=9, pady=4)
        self.search_clear.pack(side="left")
        self.summary_label = ttk.Label(filters, text="")
        self.summary_label.pack(side="right")

        view_controls = ttk.Frame(outer)
        view_controls.pack(fill="x", pady=(0, 8))
        self.columns_button = RoundedButton(view_controls, text="Столбцы статистики…", command=self.choose_columns)
        self.columns_button.pack(side="left")
        self.keep_button = RoundedButton(view_controls, text="Оставить только выбранных", command=self.keep_only_selected)
        self.keep_button.pack(side="left", padx=(8, 0))
        self.reset_filter_button = RoundedButton(view_controls, text="Показать всех", command=self.reset_keep_filter, state="disabled")
        self.reset_filter_button.pack(side="left", padx=(8, 0))
        self.split_button = RoundedButton(view_controls, text="Сформировать две команды…", command=self.split_selected_into_teams)
        self.split_button.pack(side="left", padx=(8, 0))
        self.delete_players_button = RoundedButton(view_controls, text="Удалить выбранных…", command=self.delete_selected_players, kind="danger")
        self.delete_players_button.pack(side="left", padx=(8, 0))
        self.theme_button = RoundedButton(
            view_controls,
            text="Светлая тема" if THEME["name"] == "dark" else "Тёмная тема",
            command=self.toggle_theme,
        )
        self.theme_button.pack(side="right")

        self.notebook = ttk.Notebook(outer)
        self.notebook.pack(fill="both", expand=True)
        stats_tab = ttk.Frame(self.notebook, padding=5)
        matches_tab = ttk.Frame(self.notebook, padding=5)
        self.notebook.add(stats_tab, text="Статистика игроков")
        self.notebook.add(matches_tab, text="Сохранённые матчи")
        self.rooms_tab = ttk.Frame(self.notebook, padding=8)
        self.log_tab = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(self.rooms_tab, text="ID комнат")
        self.notebook.add(self.log_tab, text="Журнал")

        ttk.Label(self.rooms_tab, text="ID комнат или ссылки (по одной на строку):",
                  font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Label(self.rooms_tab, text="Вставь список и нажми «Проверить и добавить новые матчи».",
                  style="Muted.TLabel").pack(anchor="w", pady=(2, 0))
        rooms_body = ttk.Frame(self.rooms_tab)
        rooms_body.pack(fill="both", expand=True, pady=(6, 6))
        self.rooms = tk.Text(rooms_body, wrap="word", font=("Consolas", 10), undo=True)
        style_text_widget(self.rooms)
        rooms_scroll = ttk.Scrollbar(rooms_body, orient="vertical", command=self.rooms.yview)
        self.rooms.configure(yscrollcommand=rooms_scroll.set)
        rooms_scroll.pack(side="right", fill="y")
        self.rooms.pack(side="left", fill="both", expand=True)
        self.rooms.bind("<Control-v>", self.paste_rooms)
        self.rooms.bind("<Control-V>", self.paste_rooms)
        self.rooms.bind("<Shift-Insert>", self.paste_rooms)
        self.rooms.bind("<Control-a>", self.select_all_rooms)
        self.rooms.bind("<Button-3>", self.show_rooms_menu)
        self.rooms_menu = tk.Menu(self.rooms, tearoff=0)
        style_menu(self.rooms_menu)
        self.rooms_menu.add_command(label="Вставить", command=lambda: self.rooms.event_generate("<<Paste>>"))
        self.rooms_menu.add_command(label="Копировать", command=lambda: self.rooms.event_generate("<<Copy>>"))
        self.rooms_menu.add_command(label="Вырезать", command=lambda: self.rooms.event_generate("<<Cut>>"))
        self.rooms_menu.add_separator()
        self.rooms_menu.add_command(label="Выделить всё", command=self.select_all_rooms)
        rooms_buttons = ttk.Frame(self.rooms_tab)
        rooms_buttons.pack(fill="x")
        RoundedButton(rooms_buttons, text="Очистить поле", command=self.clear_rooms).pack(side="left")

        self.stats_columns = [
            "Игрок", "SteamID64", "Сила", "Матчей", "Карт", "Kills всего", "Deaths всего",
            "Assists всего", "+/- всего", "Общий K/D", "Средний ADR", "Средний HS %",
            "Средний KAST %", "Средний Rating", "MVP всего", "Entry kills всего",
            "Entry deaths всего", "1K", "2K", "3K", "4K", "5K",
            "1v1", "1v2", "1v3", "1v4", "1v5", "Средний KR", "Средний Influence"
        ]
        saved_columns = self.settings.get("visible_columns")
        if isinstance(saved_columns, list) and self.settings.get("columns_version", 1) < 2:
            saved_columns = saved_columns + ["Сила"]   # новый столбец показываем по умолчанию
        self.visible_columns = [
            c for c in self.stats_columns[1:]
            if not isinstance(saved_columns, list) or c in saved_columns
        ] or list(self.stats_columns[1:])
        # Two Treeviews: the player-name pane stays fixed while only the
        # statistics pane moves horizontally. Selection and vertical scrolling
        # are synchronized with a guard to prevent recursive event handling.
        table_frame = ttk.Frame(stats_tab)
        table_frame.pack(fill="both", expand=True)
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(1, weight=1)
        self._syncing_stats_widgets = False

        self.names_tree = ttk.Treeview(
            table_frame, columns=(), show="tree headings", selectmode="extended"
        )
        self.names_tree.heading("#0", text="Игрок")
        self.names_tree.column("#0", width=px(190), minwidth=px(150), stretch=False, anchor="w")
        self.names_tree.grid(row=0, column=0, sticky="nsew")

        self.stats_tree = ttk.Treeview(
            table_frame, columns=self.stats_columns[1:], show="headings", selectmode="extended"
        )
        self.stats_tree.grid(row=0, column=1, sticky="nsew")

        sy = ttk.Scrollbar(table_frame, orient="vertical", command=self.scroll_stats_y)
        sx = ttk.Scrollbar(table_frame, orient="horizontal", command=self.stats_tree.xview)
        self.names_tree.configure(yscrollcommand=sy.set)
        self.stats_tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sy.grid(row=0, column=2, sticky="ns")
        sx.grid(row=1, column=1, sticky="ew")

        for column in self.stats_columns[1:]:
            self.stats_tree.heading(column, text=column,
                                    command=lambda c=column: self.sort_stats(c))
            width = px(155) if column == "SteamID64" else px(105)
            self.stats_tree.column(column, width=width, minwidth=px(85), stretch=False, anchor="center")

        self.apply_visible_columns(save=False)
        self.configure_tags()
        self.empty_label = ttk.Label(table_frame, text="", style="Empty.TLabel", justify="center")

        for tree in (self.names_tree, self.stats_tree):
            tree.bind("<<TreeviewSelect>>", self.sync_stats_selection)
            tree.bind("<MouseWheel>", self.sync_stats_mousewheel)
            tree.bind("<Button-4>", self.sync_stats_mousewheel)
            tree.bind("<Button-5>", self.sync_stats_mousewheel)
            tree.bind("<Control-c>", self.copy_selected_stats)
            tree.bind("<Delete>", lambda _e: self.delete_selected_players())
            tree.bind("<Double-1>", self.on_player_double_click)
            tree.bind("<Button-3>", self.show_player_menu)
            tree.bind("<Button-1>", self.log_tree_click, add="+")
        self.player_menu = tk.Menu(root, tearoff=0)
        style_menu(self.player_menu)
        self.player_menu.add_command(label="История игрока…", command=self.open_history_for_selected)
        self.player_menu.add_separator()
        self.player_menu.add_command(label="Скрыть выбранных игроков", command=self.hide_selected_players)
        self.player_menu.add_command(label="Оставить только выбранных игроков", command=self.keep_only_selected)
        self.player_menu.add_command(label="Сформировать две команды…", command=self.split_selected_into_teams)
        self.player_menu.add_separator()
        self.player_menu.add_command(label="Удалить выбранных игроков из списка…", command=self.delete_selected_players)
        self.player_menu.add_separator()
        self.player_menu.add_command(label="Копировать выбранные строки", command=self.copy_selected_stats)
        self.player_menu.add_command(label="Открыть Steam-профиль", command=self.open_steam_profile)

        self.match_columns = ("ID матча", "Дата матча", "Дата добавления", "Карт", "Игроко-строк", "Статус / ошибка")
        self.matches_tree = self.create_tree(matches_tab, self.match_columns)
        self.matches_empty = ttk.Label(
            self.matches_tree.master, style="Empty.TLabel", justify="center",
            text="Сохранённых матчей пока нет.\n\nДобавь ID комнат на вкладке «ID комнат».")
        self.matches_tree.bind("<Delete>", lambda _e: self.delete_selected_matches())
        self.matches_tree.bind("<Control-c>", self.copy_selected_matches)
        self.matches_tree.bind("<Button-3>", self.show_match_menu)
        self.matches_tree.bind("<Double-1>", self.show_match_reason)
        self.matches_menu = tk.Menu(root, tearoff=0)
        style_menu(self.matches_menu)
        self.matches_menu.add_command(
            label="Повторить загрузку выбранного матча",
            command=self.retry_selected_matches
        )
        self.matches_menu.add_command(
            label="Показать причину / подробности",
            command=self.show_match_reason
        )
        self.matches_menu.add_separator()
        self.matches_menu.add_command(
            label="Открыть ссылку матча в браузере",
            command=self.open_selected_match_links
        )
        self.matches_menu.add_command(
            label="Копировать ссылку матча",
            command=self.copy_selected_match_links
        )
        self.matches_menu.add_separator()
        self.matches_menu.add_command(
            label="Удалить выбранные матчи…",
            command=self.delete_selected_matches
        )

        log_buttons = ttk.Frame(self.log_tab)
        log_buttons.pack(fill="x")
        RoundedButton(log_buttons, text="Копировать журнал", command=self.copy_log).pack(side="right")
        RoundedButton(log_buttons, text="Очистить", command=self.clear_log).pack(side="right", padx=(0, 6))
        log_body = ttk.Frame(self.log_tab)
        log_body.pack(fill="both", expand=True, pady=(6, 0))
        self.log = tk.Text(log_body, state="disabled", wrap="word", font=("Segoe UI", 9))
        style_text_widget(self.log)
        log_scroll = ttk.Scrollbar(log_body, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=log_scroll.set)
        log_scroll.pack(side="right", fill="y")
        self.log.pack(side="left", fill="both", expand=True)

        # --- подсказки ---
        for widget, hint in (
            (self.scan_button, "Загрузить статистику по ID из вкладки «ID комнат». Уже загруженные матчи пропускаются."),
            (self.export_button, "Выгрузить в Excel: как в таблице (видимые игроки и столбцы) или всё за всё время."),
            (self.backups_button, "Резервные копии базы: создать, восстановить. Копия делается автоматически перед любым удалением."),
            (self.hidden_button, "Список скрытых игроков, их можно вернуть."),
            (self.delete_button, "Удалить все сохранённые матчи и статистику. Перед этим создаётся копия базы."),
            (self.period_box, "За какой период считать статистику, «силу» игроков и команды."),
            (self.search_entry, "Поиск по нику или SteamID64."),
            (self.search_clear, "Очистить поиск."),
            (self.columns_button, "Выбрать, какие столбцы статистики показывать."),
            (self.keep_button, "Оставить в таблице только выделенных игроков."),
            (self.reset_filter_button, "Вернуть всех игроков в таблицу."),
            (self.split_button, "Разделить выделенных игроков на две равные по силе команды."),
            (self.delete_players_button, "Удалить выделенных игроков из статистики. Перед этим создаётся копия базы."),
            (self.theme_button, "Переключить тёмную и светлую тему."),
        ):
            Tooltip(widget, hint)

        self.search_var.trace_add("write", lambda *_: self.schedule_refresh())
        tab_index = self.settings.get("tab")
        if isinstance(tab_index, int) and 0 <= tab_index < len(self.notebook.tabs()):
            self.notebook.select(tab_index)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.bind("<Configure>", self._remember_geometry, add="+")
        self.refresh_views()
        self.root.after(150, self.poll_messages)
        self.root.after(80, lambda: apply_titlebar(self.root))
        self.logger.info("App initialization completed")

    def _report_callback_exception(self, exc_type, exc_value, exc_tb):
        self.logger.error(
            "UNHANDLED TK CALLBACK EXCEPTION",
            exc_info=(exc_type, exc_value, exc_tb)
        )

    def _ui_heartbeat(self):
        now = time.monotonic()
        with self._heartbeat_lock:
            self._last_ui_heartbeat = now
            if self._ui_stall_active:
                self.logger.info("UI RECOVERED: Tk event loop is responding again")
                self._ui_stall_active = False
        try:
            self.root.after(250, self._ui_heartbeat)
        except tk.TclError:
            self.logger.info("UI heartbeat stopped: Tk root was destroyed")

    def _ui_watchdog(self):
        while True:
            time.sleep(0.5)
            now = time.monotonic()
            with self._heartbeat_lock:
                delay = now - self._last_ui_heartbeat
                if delay > 2.5 and not self._ui_stall_active:
                    self._ui_stall_active = True
                    self._last_stall_log = now
                    self.logger.error(
                        "UI STALL detected: Tk heartbeat has not updated for %.2f seconds",
                        delay
                    )
                elif delay > 2.5 and now - self._last_stall_log >= 10:
                    self._last_stall_log = now
                    self.logger.error(
                        "UI STILL STALLED: Tk heartbeat delay %.2f seconds", delay
                    )

    def log_tree_click(self, event):
        try:
            tree = event.widget
            self.logger.debug(
                "TREE CLICK widget=%s region=%s row=%s column=%s selection_count=%d",
                "names_tree" if tree is self.names_tree else "stats_tree",
                tree.identify_region(event.x, event.y),
                tree.identify_row(event.y),
                tree.identify_column(event.x),
                len(tree.selection())
            )
        except Exception:
            self.logger.exception("Failed to log Treeview click")

    def create_tree(self, parent, columns):
        frame = ttk.Frame(parent)
        frame.pack(fill="both", expand=True)
        tree = ttk.Treeview(frame, columns=columns, show="headings", selectmode="extended")
        y_scroll = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        x_scroll = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        for column in columns:
            tree.heading(column, text=column)
            width = px(220) if column in ("ID матча", "Статус / ошибка") else px(145) if column in ("Дата матча", "Дата добавления") else px(110)
            tree.column(column, width=width, minwidth=px(85), stretch=False, anchor="center")
        return tree

    def paste_rooms(self, event=None):
        try:
            self.rooms.event_generate("<<Paste>>")
        except tk.TclError:
            pass
        return "break"

    def select_all_rooms(self, event=None):
        self.rooms.tag_add("sel", "1.0", "end-1c")
        self.rooms.mark_set("insert", "1.0")
        self.rooms.see("insert")
        self.rooms.focus_set()
        return "break"

    def show_rooms_menu(self, event):
        self.rooms.focus_set()
        try:
            self.rooms_menu.tk_popup(event.x_root, event.y_root)
        finally:
            self.rooms_menu.grab_release()
        return "break"

    def write_log(self, message):
        status_var = getattr(self, "status_var", None)
        if status_var is not None:
            first_line = str(message).splitlines()[0] if str(message).strip() else ""
            status_var.set(first_line[:200])
        self.log.configure(state="normal")
        self.log.insert("end", str(message) + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def clear_log(self):
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    def copy_log(self):
        value = self.log.get("1.0", "end-1c")
        self.root.clipboard_clear()
        self.root.clipboard_append(value)
        self.root.update()
        messagebox.showinfo("Журнал", "Журнал скопирован в буфер обмена.")

    def copy_selected_stats(self, _event=None):
        selected = self.stats_tree.selection()
        if not selected:
            return "break"
        all_columns = self.stats_columns[1:]
        index = {c: i for i, c in enumerate(all_columns)}
        shown = [c for c in all_columns if c in self.visible_columns]
        lines = ["\t".join(["Игрок"] + shown)]
        for iid in selected:
            name = self.names_tree.item(iid, "text")
            values = self.stats_tree.item(iid, "values")
            lines.append("\t".join(str(v) for v in ([name] + [values[index[c]] for c in shown])))
        self.root.clipboard_clear()
        self.root.clipboard_append("\n".join(lines))
        self.root.update()
        self.write_log(f"Скопировано строк статистики: {len(selected)}")
        return "break"

    def copy_selected_matches(self, _event=None):
        selected = self.matches_tree.selection()
        if selected:
            lines = ["\t".join(self.match_columns)]
            lines.extend("\t".join(map(str, self.matches_tree.item(i, "values"))) for i in selected)
            self.root.clipboard_clear()
            self.root.clipboard_append("\n".join(lines))
            self.root.update()
        return "break"

    def selected_player_ids(self):
        # Treeview item IDs are deliberately synthetic (player_0, player_1, ...).
        # SteamID64 is stored in the first value column, not used as a Tcl item ID.
        result = []
        for iid in self.stats_tree.selection():
            values = self.stats_tree.item(iid, "values")
            if values:
                result.append(str(values[0]))
        return result

    def scroll_stats_y(self, *args):
        self.names_tree.yview(*args)
        self.stats_tree.yview(*args)

    def sync_stats_selection(self, event=None):
        started = time.perf_counter()
        if self._syncing_stats_widgets:
            self.logger.debug("SELECTION SYNC skipped: recursion guard is active")
            return
        source = event.widget if event is not None else self.stats_tree
        target = self.names_tree if source is self.stats_tree else self.stats_tree
        source_name = "stats_tree" if source is self.stats_tree else "names_tree"
        self._syncing_stats_widgets = True
        try:
            source_selection = tuple(source.selection())
            target_selection = tuple(target.selection())
            self.logger.debug(
                "SELECTION SYNC start source=%s selected=%d target_selected=%d",
                source_name, len(source_selection), len(target_selection)
            )
            if target_selection != source_selection:
                target.selection_set(source_selection)
            focus = source.focus()
            if focus and target.focus() != focus:
                target.focus(focus)
            self.logger.debug(
                "SELECTION SYNC done source=%s duration_ms=%.2f selected=%d",
                source_name, (time.perf_counter() - started) * 1000,
                len(source_selection)
            )
        except Exception:
            self.logger.exception("SELECTION SYNC failed source=%s", source_name)
            raise
        finally:
            self._syncing_stats_widgets = False

    def sync_stats_mousewheel(self, event):
        if getattr(event, "num", None) == 4:
            delta = -1
        elif getattr(event, "num", None) == 5:
            delta = 1
        else:
            delta = -1 if event.delta > 0 else 1
        self.names_tree.yview_scroll(delta, "units")
        self.stats_tree.yview_scroll(delta, "units")
        return "break"

    def show_player_menu(self, event):
        tree = event.widget
        iid = tree.identify_row(event.y)
        if iid and iid not in tree.selection():
            self._syncing_stats_widgets = True
            try:
                for target in (self.names_tree, self.stats_tree):
                    if tuple(target.selection()) != (iid,):
                        target.selection_set(iid)
                    if target.focus() != iid:
                        target.focus(iid)
            finally:
                self._syncing_stats_widgets = False
        try:
            self.player_menu.tk_popup(event.x_root, event.y_root)
        finally:
            self.player_menu.grab_release()
        return "break"

    def hide_selected_players(self):
        for iid in self.stats_tree.selection():
            values = self.stats_tree.item(iid, "values")
            steamid = str(values[0]) if values else ""
            name = self.names_tree.item(iid, "text")
            if steamid:
                set_player_hidden(steamid, name or "", True)
        self.refresh_views()

    def manage_hidden(self):
        hidden = get_hidden_players()
        if not hidden:
            messagebox.showinfo("Скрытые игроки", "Скрытых игроков пока нет.")
            return
        win = tk.Toplevel(self.root)
        style_window(win)
        win.title("Скрытые игроки")
        win.geometry("430x420")
        ttk.Label(win, text="Выбери игроков, которых нужно вернуть:").pack(anchor="w", padx=10, pady=8)
        tree = ttk.Treeview(win, columns=("name", "steam"), show="headings", selectmode="extended")
        tree.heading("name", text="Игрок")
        tree.heading("steam", text="SteamID64")
        tree.column("name", width=160)
        tree.column("steam", width=230)
        tree.pack(fill="both", expand=True, padx=10, pady=5)
        rows = load_all_saved_rows()
        names = {}
        for row in rows:
            sid = str(row.get("steamid64") or "").strip()
            if sid in hidden:
                names[sid] = row.get("player") or names.get(sid, "Unknown")
        for sid in sorted(hidden):
            tree.insert("", "end", iid=sid, values=(names.get(sid, "Unknown"), sid))
        def restore():
            for sid in tree.selection():
                set_player_hidden(sid, "", False)
            win.destroy()
            self.refresh_views()
        RoundedButton(win, text="Вернуть выбранных", command=restore).pack(pady=10)

    def open_steam_profile(self, _event=None):
        selected = self.selected_player_ids()
        if not selected:
            return
        url = steam_profile_url(selected[0])
        if url:
            import webbrowser
            webbrowser.open(url)
        else:
            messagebox.showwarning("Steam", "Для этого игрока нет корректного SteamID64.")

    def sort_stats(self, column):
        started = time.perf_counter()
        reverse = self.sort_state.get(column, False)
        self.logger.info("SORT start column=%s rows=%d", column, len(self.stats_tree.get_children("")))
        items = []
        for iid in self.stats_tree.get_children(""):
            values = self.stats_tree.item(iid, "values")
            raw = values[self.stats_columns[1:].index(column)]
            try:
                key = (0, float(str(raw).replace(",", ".")))
            except (ValueError, TypeError):
                key = (1, str(raw).casefold())
            items.append((key, iid))
        items.sort(key=lambda item: item[0], reverse=reverse)
        for index, (_, iid) in enumerate(items):
            self.names_tree.move(iid, "", index)
            self.stats_tree.move(iid, "", index)
        self.sort_state[column] = not reverse
        self.restripe()
        arrow = " ↓" if reverse else " ↑"
        for col in self.stats_columns[1:]:
            self.stats_tree.heading(col, text=col + (arrow if col == column else ""),
                                    command=lambda c=col: self.sort_stats(c))
        self.logger.info("SORT done column=%s duration_ms=%.2f", column, (time.perf_counter() - started) * 1000)

    def refresh_views(self):
        started = time.perf_counter()
        self.logger.info("REFRESH start")
        all_rows = load_all_saved_rows()
        matches = load_saved_match_info()
        rows = filter_rows_by_period(all_rows, self.period_key, matches)
        headers, summary = build_player_summary(rows)
        strengths = compute_player_strengths(headers, summary, self.get_strength_weights())
        hidden = get_hidden_players()
        avatar_urls = collect_avatar_urls(all_rows)
        query = self.search_var.get().strip().casefold()
        size = self.avatar_size
        placeholder = self.avatars.placeholder(size)

        self.names_tree.delete(*self.names_tree.get_children())
        self.stats_tree.delete(*self.stats_tree.get_children())
        self.row_data, self.row_class, self.iid_by_sid = {}, {}, {}
        visible = 0
        wanted = {}
        for row in summary:
            sid = str(row[1])
            if sid in hidden:
                continue
            if self.keep_only is not None and sid not in self.keep_only:
                continue
            if query and query not in str(row[0]).casefold() and query not in sid.casefold():
                continue
            visible += 1
            # Avoid using long numeric SteamID64 values as Tk/Treeview item IDs.
            iid = f"player_{visible}"
            strength = strength_to_display(strengths.get(sid, {}).get("score", 0.0))
            full = [row[0], sid, strength] + list(row[2:])   # выровнено с self.stats_columns
            self.row_data[iid] = full
            self.row_class[iid] = "strong" if strength >= 58 else "weak" if strength <= 42 else ""
            self.iid_by_sid[sid] = iid
            photo = self.avatars.photo(sid, size) or placeholder
            options = {"image": photo} if photo is not None else {}
            self.names_tree.insert("", "end", iid=iid, text=row[0], **options)
            self.stats_tree.insert("", "end", iid=iid, values=["" if v is None else v for v in full[1:]])
            if sid in avatar_urls:
                wanted[sid] = avatar_urls[sid]
        self.restripe()
        self.avatars.request(wanted)

        self.matches_tree.delete(*self.matches_tree.get_children())
        self.match_errors = {}
        for row in matches:
            lobby_id, status, scanned_at, maps, rows_count, error, match_date = row
            if status == "success":
                status_text = "Загружен"
            elif status == "empty":
                status_text = "Нет статистики — можно повторить"
            elif status == "error":
                status_text = "Ошибка — можно повторить"
            else:
                status_text = str(status)
            date_text = match_date or "Дата не найдена в ответе"
            iid = self.matches_tree.insert(
                "", "end",
                values=(lobby_id, date_text, scanned_at, maps, rows_count, status_text)
            )
            self.match_errors[iid] = {
                "lobby_id": str(lobby_id),
                "status": str(status),
                "error": str(error or "")
            }
        successful = sum(1 for row in matches if row[1] == "success")
        in_period = len({str(r.get("lobby_id")) for r in rows})

        filter_text = ""
        if self.keep_only is not None:
            filter_text = f"    |    Фильтр: только выбранные ({len(self.keep_only)})"
        matches_text = f"Матчей: {successful}" + (f" (в периоде: {in_period})" if self.period_key != "all" else "")
        self.summary_label.configure(
            text=f"{matches_text}    |    Игроков: {visible}    |    Скрыто: {len(hidden)}{filter_text}"
        )
        self.status_right.configure(text=f"Период: {period_label(self.period_key)}")
        self.reset_filter_button.configure(state="normal" if self.keep_only is not None else "disabled")

        if visible == 0:
            if successful == 0:
                text = ("Пока нет данных.\n\nОткрой вкладку «ID комнат», вставь список комнат\n"
                        "и нажми «Проверить и добавить новые матчи».")
            else:
                text = "Никого не найдено.\n\nИзмени период, поиск или нажми «Показать всех»."
            self.empty_label.configure(text=text)
            self.empty_label.place(in_=self.stats_tree, relx=0.5, rely=0.45, anchor="center")
            self.empty_label.lift()
        else:
            self.empty_label.place_forget()
        if matches:
            self.matches_empty.place_forget()
        else:
            self.matches_empty.place(in_=self.matches_tree, relx=0.5, rely=0.45, anchor="center")
            self.matches_empty.lift()
        self.logger.info("REFRESH done players=%d matches=%d duration_ms=%.2f", visible, len(matches), (time.perf_counter() - started) * 1000)

    # ---------- окно: размер, позиция, закрытие ----------
    def restore_window_geometry(self):
        saved = self.settings.get("window", {})
        geometry = f"{px(1280)}x{px(790)}"
        match = re.match(r"^(\d+)x(\d+)([+-]-?\d+)([+-]-?\d+)$", str(saved.get("geometry", "")))
        if match:
            screen_w, screen_h = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
            width, height = min(int(match[1]), screen_w), min(int(match[2]), screen_h)
            x, y = int(match[3].replace("+", "", 1)), int(match[4].replace("+", "", 1))
            if -width + 100 < x < screen_w - 100 and 0 <= y < screen_h - 100:
                geometry = f"{width}x{height}{x:+d}{y:+d}"
            else:
                geometry = f"{width}x{height}"
        self.root.geometry(geometry)
        self._normal_geometry = geometry
        if saved.get("zoomed"):
            self.root.after(120, self._zoom_window)

    def _zoom_window(self):
        try:
            self.root.state("zoomed")
        except tk.TclError:
            pass

    def _remember_geometry(self, event):
        if event.widget is self.root:
            try:
                if self.root.state() == "normal":
                    self._normal_geometry = self.root.geometry()
            except tk.TclError:
                pass

    def on_close(self):
        try:
            try:
                zoomed = self.root.state() == "zoomed"
            except tk.TclError:
                zoomed = False
            self.settings["window"] = {"geometry": self._normal_geometry, "zoomed": zoomed}
            self.settings["tab"] = self.notebook.index(self.notebook.select())
            self.settings["period"] = self.period_key
            save_settings(self.settings)
        except Exception:
            self.logger.exception("Could not save window state")
        self.root.destroy()

    # ---------- период и поиск ----------
    def schedule_refresh(self):
        if self._refresh_after is not None:
            try:
                self.root.after_cancel(self._refresh_after)
            except tk.TclError:
                pass
        self._refresh_after = self.root.after(250, self._run_scheduled_refresh)

    def _run_scheduled_refresh(self):
        self._refresh_after = None
        self.refresh_views()

    def on_period_changed(self, _event=None):
        labels = {label: key for key, label in PERIODS}
        self.period_key = labels.get(self.period_var.get(), "all")
        self.settings["period"] = self.period_key
        save_settings(self.settings)
        self.write_log(f"Период статистики: {period_label(self.period_key)}.")
        self.refresh_views()

    def clear_search(self):
        self.search_var.set("")
        self.search_entry.focus_set()

    def period_rows(self):
        return filter_rows_by_period(load_all_saved_rows(), self.period_key, load_saved_match_info())

    def get_strength_weights(self):
        weights = self.settings.get("strength_weights")
        return weights if isinstance(weights, dict) else None

    def compute_strengths(self):
        headers, summary = build_player_summary(self.period_rows())
        return compute_player_strengths(headers, summary, self.get_strength_weights())

    # ---------- оформление таблицы ----------
    def configure_tags(self):
        for tree in (self.names_tree, self.stats_tree):
            tree.tag_configure("odd", background=THEME["stripe"])
            tree.tag_configure("even", background=THEME["field"])
        self.names_tree.tag_configure("strong", foreground=THEME["good"])
        self.names_tree.tag_configure("weak", foreground=THEME["bad"])

    def restripe(self):
        """Полосатые строки и подсветка имён сильных/слабых игроков (вызывается и после сортировки)."""
        for index, iid in enumerate(self.stats_tree.get_children("")):
            stripe = "odd" if index % 2 else "even"
            klass = self.row_class.get(iid)
            self.stats_tree.item(iid, tags=(stripe,))
            self.names_tree.item(iid, tags=(stripe, klass) if klass else (stripe,))

    def apply_avatar(self, steamid):
        iid = self.iid_by_sid.get(str(steamid))
        if not iid:
            return
        photo = self.avatars.photo(str(steamid), self.avatar_size)
        if photo is not None:
            try:
                self.names_tree.item(iid, image=photo)
            except tk.TclError:
                pass

    # ---------- общие диалоги ----------
    def center_window(self, win):
        try:
            win.update_idletasks()
            x = self.root.winfo_rootx() + (self.root.winfo_width() - win.winfo_reqwidth()) // 2
            y = self.root.winfo_rooty() + (self.root.winfo_height() - win.winfo_reqheight()) // 3
            win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        except tk.TclError:
            pass

    def ask_choice(self, title, message, choices):
        """Диалог с несколькими кнопками. choices = [(ключ, подпись)]. Возвращает ключ или None."""
        result = {"value": None}
        win = tk.Toplevel(self.root)
        style_window(win)
        win.title(title)
        win.transient(self.root)
        win.resizable(False, False)
        ttk.Label(win, text=message, wraplength=px(520), justify="left").pack(padx=18, pady=(18, 12))
        row = ttk.Frame(win)
        row.pack(fill="x", padx=18, pady=(0, 18))

        def pick(value):
            result["value"] = value
            win.destroy()

        for position, (key, label) in enumerate(choices):
            RoundedButton(row, text=label, command=lambda k=key: pick(k),
                          kind="accent" if position == 0 else "normal").pack(side="left", padx=(0, 8))
        RoundedButton(row, text="Отмена", command=win.destroy).pack(side="right")
        self.center_window(win)
        win.grab_set()
        win.wait_window()
        return result["value"]

    # ---------- резервные копии ----------
    def open_backups_dialog(self):
        win = tk.Toplevel(self.root)
        style_window(win)
        win.title("Копии базы")
        win.geometry(f"{px(780)}x{px(440)}")
        win.minsize(px(640), px(320))
        win.transient(self.root)
        ttk.Label(
            win,
            text=("Копия создаётся автоматически перед любым удалением и перед восстановлением. "
                  f"Хранятся последние {BACKUP_KEEP}."),
            style="Muted.TLabel", wraplength=px(740), justify="left",
        ).pack(anchor="w", padx=12, pady=(12, 6))

        body = ttk.Frame(win)
        body.pack(fill="both", expand=True, padx=12)
        tree = ttk.Treeview(body, columns=("date", "reason", "matches", "size"), show="headings", selectmode="browse")
        for column, title, width in (("date", "Дата", 150), ("reason", "Причина", 300),
                                     ("matches", "Матчей", 80), ("size", "Размер", 90)):
            tree.heading(column, text=title)
            tree.column(column, width=px(width), anchor="w" if column == "reason" else "center")
        scroll = ttk.Scrollbar(body, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        tree.pack(side="left", fill="both", expand=True)
        paths = {}

        def reload():
            tree.delete(*tree.get_children())
            paths.clear()
            for k, item in enumerate(list_backups()):
                iid = f"b{k}"
                paths[iid] = item
                size_kb = max(1, item["size"] // 1024)
                tree.insert("", "end", iid=iid, values=(
                    item["created"].strftime("%d.%m.%Y %H:%M:%S"), item["reason"],
                    "—" if item["matches"] is None else item["matches"], f"{size_kb} КБ"))

        def make_copy():
            path = create_backup("manual")
            self.write_log(f"Создана копия базы: {path.name}" if path else "Копию создать не удалось.")
            reload()

        def restore():
            selected = tree.selection()
            if not selected:
                messagebox.showinfo("Выбери копию", "Сначала выбери копию в списке.", parent=win)
                return
            if self.worker_running:
                messagebox.showinfo("Загрузка уже выполняется", "Дождись завершения текущей загрузки.", parent=win)
                return
            item = paths[selected[0]]
            when = item["created"].strftime("%d.%m.%Y %H:%M")
            if not messagebox.askyesno(
                "Восстановить копию?",
                f"Текущие данные будут заменены копией от {when} (матчей в ней: "
                f"{'—' if item['matches'] is None else item['matches']}).\n\n"
                "Перед этим автоматически создаётся копия текущего состояния, "
                "так что вернуться обратно можно.\n\nВосстановить?",
                icon="warning", default="no", parent=win,
            ):
                return
            try:
                restore_backup(item["path"])
            except Exception as exc:
                self.logger.exception("Backup restore failed")
                messagebox.showerror("Не удалось восстановить", str(exc), parent=win)
                return
            self.keep_only = None
            self.write_log(f"База восстановлена из копии от {when}.")
            self.refresh_views()
            reload()

        def open_folder():
            folder = get_backup_dir()
            try:
                if sys.platform == "win32":
                    os.startfile(str(folder))
                else:
                    webbrowser.open(folder.as_uri())
            except Exception:
                messagebox.showinfo("Папка копий", str(folder), parent=win)

        buttons = ttk.Frame(win)
        buttons.pack(fill="x", padx=12, pady=12)
        RoundedButton(buttons, text="Создать копию сейчас", command=make_copy, kind="accent").pack(side="left")
        RoundedButton(buttons, text="Восстановить выбранную", command=restore).pack(side="left", padx=(8, 0))
        RoundedButton(buttons, text="Открыть папку", command=open_folder).pack(side="left", padx=(8, 0))
        RoundedButton(buttons, text="Закрыть", command=win.destroy).pack(side="right")
        reload()
        self.center_window(win)

    def delete_selected_matches(self):
        ids = self.selected_match_lobby_ids()
        if not ids:
            return
        if self.worker_running:
            messagebox.showinfo("Загрузка уже выполняется", "Дождись завершения текущей загрузки.")
            return
        if not messagebox.askyesno(
            "Удалить матчи?",
            f"Будут удалены выбранные матчи ({len(ids)}) вместе со статистикой игроков из них.\n\n"
            "Перед удалением автоматически создаётся копия базы.\n\nУдалить?",
            icon="warning", default="no",
        ):
            return
        create_backup("before_delete_matches")
        delete_matches(ids)
        self.logger.info("DELETE MATCHES count=%d", len(ids))
        self.write_log(f"Удалено матчей: {len(ids)}.")
        self.refresh_views()

    # ---------- история игрока ----------
    def on_player_double_click(self, event):
        tree = event.widget
        if tree.identify_region(event.x, event.y) not in ("cell", "tree"):
            return None
        data = self.row_data.get(tree.identify_row(event.y))
        if data:
            self.show_player_history(data[1], data[0])
        return "break"

    def open_history_for_selected(self):
        for iid in self.stats_tree.selection():
            data = self.row_data.get(iid)
            if data:
                self.show_player_history(data[1], data[0])
                return
        messagebox.showinfo("Игрок не выбран", "Сначала выдели игрока в таблице.")

    def show_player_history(self, steamid, name):
        history = build_player_history(load_all_saved_rows(), load_saved_match_info(), steamid)
        if not history:
            messagebox.showinfo("История игрока", "У этого игрока нет сохранённых матчей.")
            return
        win = tk.Toplevel(self.root)
        style_window(win)
        win.title(f"История игрока — {name}")
        win.geometry(f"{px(900)}x{px(740)}")
        win.minsize(px(700), px(520))
        win.transient(self.root)

        total_k, total_d = sum(h["k"] for h in history), sum(h["d"] for h in history)
        overall_kd = round(total_k / total_d, 2) if total_d else float(total_k)
        adr_values = [h["adr"] for h in history if h["adr"] is not None]
        header = f"{name}   |   матчей: {len(history)}   |   общий K/D: {overall_kd}"
        if adr_values:
            header += f"   |   средний ADR: {round(sum(adr_values) / len(adr_values), 1)}"
        ttk.Label(win, text=header, font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=12, pady=(12, 6))

        top = ttk.Frame(win)
        top.pack(fill="x", padx=12)
        ttk.Label(top, text="График по матчам:").pack(side="left")
        metrics = {
            "K/D": ("kd", 2, 1.0), "ADR": ("adr", 1, None), "Kills": ("k", 0, None), "Rating": ("rating", 2, 1.0),
        }
        metric_var = tk.StringVar(value="K/D")
        metric_box = ttk.Combobox(top, textvariable=metric_var, values=list(metrics), state="readonly", width=10)
        metric_box.pack(side="left", padx=(8, 0))

        chart = tk.Canvas(win, height=px(250), highlightthickness=1, highlightbackground=THEME["border"], bd=0)
        chart.pack(fill="x", padx=12, pady=(8, 8))

        def redraw(_event=None):
            key, digits, reference = metrics[metric_var.get()]
            draw_line_chart(chart, [h["date_text"] for h in history], [h[key] for h in history],
                            title=f"{metric_var.get()} по матчам", reference=reference, unit_digits=digits)

        metric_box.bind("<<ComboboxSelected>>", redraw)
        chart.bind("<Configure>", redraw)

        ttk.Label(win, text="Двойной клик по матчу открывает его на сайте.", style="Muted.TLabel").pack(anchor="w", padx=12)
        body = ttk.Frame(win)
        body.pack(fill="both", expand=True, padx=12, pady=(4, 12))
        columns = ("date", "match", "maps", "k", "d", "a", "kd", "adr", "hs", "rating")
        titles = ("Дата", "ID матча", "Карт", "K", "D", "A", "K/D", "ADR", "HS %", "Rating")
        widths = (140, 110, 55, 55, 55, 55, 65, 70, 65, 70)
        tree = ttk.Treeview(body, columns=columns, show="headings", selectmode="browse")
        for column, title, width in zip(columns, titles, widths):
            tree.heading(column, text=title)
            tree.column(column, width=px(width), anchor="center", stretch=column == "date")
        scroll = ttk.Scrollbar(body, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        tree.pack(side="left", fill="both", expand=True)
        tree.tag_configure("odd", background=THEME["stripe"])
        tree.tag_configure("even", background=THEME["field"])

        def show(value):
            return "—" if value is None else value

        for index, item in enumerate(reversed(history)):
            tree.insert("", "end", iid=item["lobby_id"], tags=("odd" if index % 2 else "even",), values=(
                item["date_text"], item["lobby_id"], item["maps"], item["k"], item["d"], item["a"],
                item["kd"], show(item["adr"]), show(item["hs"]), show(item["rating"])))

        def open_match(_event=None):
            selected = tree.selection()
            if selected:
                webbrowser.open(match_url(selected[0]))

        tree.bind("<Double-1>", open_match)
        self.center_window(win)

    # ---------- сохранённые составы ----------
    def open_lineups_dialog(self, parent):
        lineups = self.settings.get("lineups", [])
        if not lineups:
            messagebox.showinfo("Сохранённые составы", "Пока нет сохранённых составов. "
                                "Нажми «Сохранить состав» в окне команд.", parent=parent)
            return
        win = tk.Toplevel(parent)
        style_window(win)
        win.title("Сохранённые составы")
        win.geometry(f"{px(860)}x{px(420)}")
        win.transient(parent)
        body = ttk.Frame(win)
        body.pack(fill="both", expand=True, padx=12, pady=(12, 6))
        tree = ttk.Treeview(body, columns=("time", "a", "b"), show="headings", selectmode="browse")
        for column, title, width in (("time", "Когда", 130), ("a", "Команда A", 340), ("b", "Команда B", 340)):
            tree.heading(column, text=title)
            tree.column(column, width=px(width), anchor="w")
        scroll = ttk.Scrollbar(body, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        tree.pack(side="left", fill="both", expand=True)

        def reload():
            tree.delete(*tree.get_children())
            for index, item in enumerate(self.settings.get("lineups", [])):
                tree.insert("", "end", iid=str(index), values=(
                    item.get("time", ""), ", ".join(item.get("a", [])), ", ".join(item.get("b", []))))

        def copy_selected():
            selected = tree.selection()
            if not selected:
                return
            item = self.settings["lineups"][int(selected[0])]
            text = "Команда A:\n" + "\n".join(item["a"]) + "\n\nКоманда B:\n" + "\n".join(item["b"])
            self.root.clipboard_clear()
            self.root.clipboard_append(text)
            self.root.update()
            self.write_log("Сохранённый состав скопирован в буфер обмена.")

        def remove_selected():
            selected = tree.selection()
            if selected:
                del self.settings["lineups"][int(selected[0])]
                save_settings(self.settings)
                reload()

        buttons = ttk.Frame(win)
        buttons.pack(fill="x", padx=12, pady=(0, 12))
        RoundedButton(buttons, text="Копировать", command=copy_selected).pack(side="left")
        RoundedButton(buttons, text="Удалить", command=remove_selected, kind="danger").pack(side="left", padx=(8, 0))
        RoundedButton(buttons, text="Закрыть", command=win.destroy).pack(side="right")
        reload()

    def clear_rooms(self):
        self.rooms.delete("1.0", "end")
        self.rooms.focus_set()

    # ---------- переключатель темы ----------
    def toggle_theme(self):
        self.apply_theme_by_name("light" if THEME["name"] == "dark" else "dark", save=True)

    def apply_theme_by_name(self, name, save=False):
        set_theme(name)
        apply_theme(self.root)
        for text_widget in (self.rooms, self.log):
            style_text_widget(text_widget)
        for menu in (self.rooms_menu, self.player_menu, self.matches_menu):
            style_menu(menu)
        for child in self.root.winfo_children():
            if isinstance(child, tk.Toplevel):
                style_window(child)
        self.configure_tags()
        self.avatars.drop_cache()
        for button in list(RoundedButton._registry):
            try:
                button.refresh_theme()
            except tk.TclError:
                pass
        self.theme_button.configure(text="Светлая тема" if THEME["name"] == "dark" else "Тёмная тема")
        apply_titlebar(self.root)
        if save:
            self.settings["theme"] = THEME["name"]
            save_settings(self.settings)
        self.refresh_views()
        self.logger.info("Theme switched to %s", THEME["name"])

    # ---------- удаление игроков из списка ----------
    def delete_selected_players(self):
        players = []
        for iid in self.stats_tree.selection():
            values = self.stats_tree.item(iid, "values")
            if values:
                players.append((str(values[0]), self.names_tree.item(iid, "text")))
        if not players:
            messagebox.showwarning("Игроки не выбраны", "Сначала выдели в таблице игроков, которых нужно удалить.")
            return
        preview = ", ".join(name for _, name in players[:5]) + (" и др." if len(players) > 5 else "")
        confirmed = messagebox.askyesno(
            "Удалить игроков из списка?",
            f"Будут удалены игроки: {preview} (всего {len(players)}).\n\n"
            "Их строки статистики исчезнут из всех сохранённых матчей, сами матчи останутся. "
            "Перед удалением автоматически создаётся копия базы (кнопка «Копии базы…»).\n\n"
            "Если нужно убрать игроков только из таблицы и без потери данных, используй "
            "«Скрыть выбранных» или «Оставить только выбранных».\n\nУдалить?",
            icon="warning", default="no",
        )
        if not confirmed:
            return
        create_backup("before_delete_players")
        deleted_rows = delete_players_from_rows([sid for sid, _ in players])
        if self.keep_only is not None:
            self.keep_only -= {sid for sid, _ in players}
            if not self.keep_only:
                self.keep_only = None
        self.logger.info("DELETE PLAYERS count=%d rows=%d", len(players), deleted_rows)
        self.write_log(f"Удалено игроков из списка: {len(players)} (строк статистики: {deleted_rows}).")
        self.refresh_views()

    def set_controls_state(self, state):
        for button in (self.scan_button, self.export_button, self.hidden_button, self.delete_button):
            button.configure(state=state)

    # ---------- выбор столбцов ----------
    def apply_visible_columns(self, save=True):
        all_columns = self.stats_columns[1:]
        columns = [c for c in all_columns if c in self.visible_columns] or list(all_columns)
        self.visible_columns = columns
        self.stats_tree.configure(
            displaycolumns="#all" if len(columns) == len(all_columns) else tuple(columns)
        )
        if save:
            self.settings["visible_columns"] = columns
            self.settings["columns_version"] = 2
            save_settings(self.settings)

    def choose_columns(self):
        columns = self.stats_columns[1:]
        win = tk.Toplevel(self.root)
        style_window(win)
        win.title("Какую статистику показывать")
        win.transient(self.root)
        win.resizable(False, False)
        ttk.Label(
            win, text="Отметь столбцы, которые нужно показывать (имя игрока видно всегда):"
        ).grid(row=0, column=0, columnspan=4, sticky="w", padx=12, pady=(10, 6))

        variables = {}
        per_column = 7
        for i, name in enumerate(columns):
            var = tk.BooleanVar(value=name in self.visible_columns)
            variables[name] = var
            ttk.Checkbutton(win, text=name, variable=var).grid(
                row=1 + i % per_column, column=i // per_column, sticky="w", padx=12, pady=2
            )

        def set_all(value):
            for var in variables.values():
                var.set(value)

        def set_basic():
            for name, var in variables.items():
                var.set(name in BASIC_COLUMNS)

        def apply():
            chosen = [name for name in columns if variables[name].get()]
            if not chosen:
                messagebox.showwarning("Нет столбцов", "Отметь хотя бы один столбец.", parent=win)
                return
            self.visible_columns = chosen
            self.apply_visible_columns()
            win.destroy()

        buttons = ttk.Frame(win)
        buttons.grid(row=2 + per_column, column=0, columnspan=4, sticky="ew", padx=12, pady=12)
        RoundedButton(buttons, text="Все", command=lambda: set_all(True)).pack(side="left")
        RoundedButton(buttons, text="Снять все", command=lambda: set_all(False)).pack(side="left", padx=(6, 0))
        RoundedButton(buttons, text="Основные", command=set_basic).pack(side="left", padx=(6, 0))
        RoundedButton(buttons, text="Отмена", command=win.destroy).pack(side="right")
        RoundedButton(buttons, text="Применить", command=apply).pack(side="right", padx=(0, 6))
        win.grab_set()

    # ---------- «оставить только выбранных» ----------
    def keep_only_selected(self):
        ids = set(self.selected_player_ids())
        if not ids:
            messagebox.showwarning("Игроки не выбраны", "Сначала выдели в таблице игроков, которых нужно оставить.")
            return
        self.keep_only = ids
        self.write_log(f"Фильтр: показаны только выбранные игроки ({len(ids)}). Остальные временно убраны из таблицы.")
        self.refresh_views()

    def reset_keep_filter(self):
        self.keep_only = None
        self.write_log("Фильтр «только выбранные» сброшен, показаны все игроки.")
        self.refresh_views()

    # ---------- удаление всех матчей ----------
    def delete_all_matches_ui(self):
        if self.worker_running:
            messagebox.showinfo("Загрузка уже выполняется", "Дождись завершения текущей загрузки.")
            return
        count = len(load_saved_match_info())
        if count == 0:
            messagebox.showinfo("Удаление матчей", "Сохранённых матчей нет.")
            return
        confirmed = messagebox.askyesno(
            "Удалить все матчи?",
            f"Будут удалены все сохранённые матчи ({count}) и вся статистика игроков, собранная из них.\n\n"
            "Список скрытых игроков и настройки столбцов останутся.\n"
            "Перед удалением автоматически создаётся копия базы (кнопка «Копии базы…»).\n\nПродолжить?",
            icon="warning", default="no",
        )
        if not confirmed:
            return
        create_backup("before_delete_all")
        deleted = delete_all_matches()
        self.keep_only = None
        self.logger.info("DELETE ALL MATCHES deleted=%d", deleted)
        self.write_log(f"Удалены все сохранённые матчи: {deleted}.")
        self.refresh_views()

    # ---------- ссылки на матчи ----------
    def selected_match_lobby_ids(self):
        result = []
        for iid in self.selected_match_iids():
            details = self.match_errors.get(iid)
            if details and details["lobby_id"] not in result:
                result.append(details["lobby_id"])
        return result

    def open_selected_match_links(self):
        ids = self.selected_match_lobby_ids()
        if not ids:
            return
        if len(ids) > 5 and not messagebox.askyesno(
            "Открыть ссылки", f"Выбрано матчей: {len(ids)}. Открыть все в браузере?"
        ):
            return
        for lobby_id in ids:
            webbrowser.open(match_url(lobby_id))
        self.write_log(f"Открыто ссылок на матчи: {len(ids)}.")

    def copy_selected_match_links(self):
        ids = self.selected_match_lobby_ids()
        if not ids:
            return
        self.root.clipboard_clear()
        self.root.clipboard_append("\n".join(match_url(i) for i in ids))
        self.root.update()
        self.write_log(f"Скопировано ссылок на матчи: {len(ids)}.")

    # ---------- разбиение на две равные команды ----------
    def split_selected_into_teams(self):
        players, seen = [], set()
        for iid in self.stats_tree.selection():
            values = self.stats_tree.item(iid, "values")
            if not values:
                continue
            steamid = str(values[0])
            if steamid in seen:
                continue
            seen.add(steamid)
            players.append((steamid, self.names_tree.item(iid, "text")))
        if len(players) < 2:
            messagebox.showwarning(
                "Мало игроков",
                "Выдели в таблице минимум двух игроков (Ctrl/Shift + клик), потом нажми «Сформировать две команды»."
            )
            return
        if len(players) > 20:
            messagebox.showwarning("Слишком много игроков", "Для формирования команд выбери не больше 20 игроков.")
            return
        self.open_team_window(players, self.compute_strengths())

    def open_team_window(self, players, strengths):
        rng = random.Random()
        names = [name for _, name in players]
        sids = [sid for sid, _ in players]
        sid_index = {sid: i for i, sid in enumerate(sids)}
        scores, info = [], []

        def load_scores(strength_map):
            scores[:] = [strength_map.get(sid, {}).get("score", 0.0) for sid in sids]
            info[:] = [strength_map.get(sid, {"maps": 0, "metrics": 0}) for sid in sids]

        load_scores(strengths)
        together, apart = [], []   # условия: группы «вместе» и пары «раздельно» (индексы игроков)

        # правила, запомненные раньше: подгружаем те, где все игроки есть среди выбранных
        saved_rules = self.settings.get("team_rules", {})
        init_together, init_apart = [], []
        for group in saved_rules.get("together", []):
            if len(group) >= 2 and all(s in sid_index for s in group):
                item = tuple(sorted(sid_index[s] for s in group))
                if item not in init_together:
                    init_together.append(item)
        for pair in saved_rules.get("apart", []):
            if len(pair) == 2 and all(s in sid_index for s in pair):
                item = tuple(sorted(sid_index[s] for s in pair))
                if item not in init_apart:
                    init_apart.append(item)

        win = tk.Toplevel(self.root)
        style_window(win)
        win.title("Сформировать две команды")
        win.geometry(f"{px(860)}x{px(880)}")
        win.minsize(px(740), px(720))
        win.transient(self.root)

        summary_label = ttk.Label(win, text="", font=("Segoe UI", 10, "bold"))
        summary_label.pack(anchor="w", padx=12, pady=(10, 2))
        diff_label = ttk.Label(win, text="")
        diff_label.pack(anchor="w", padx=12, pady=(0, 8))

        teams_frame = ttk.Frame(win)
        teams_frame.pack(fill="both", expand=True, padx=12)
        teams_frame.columnconfigure(0, weight=1)
        teams_frame.columnconfigure(1, weight=1)
        teams_frame.rowconfigure(0, weight=1)

        trees, frames = [], []
        for column, title in enumerate(("Команда A", "Команда B")):
            frame = ttk.LabelFrame(teams_frame, text=title, padding=6)
            frame.grid(row=0, column=column, sticky="nsew", padx=(0, 6) if column == 0 else (6, 0))
            tree = ttk.Treeview(frame, columns=("name", "power", "maps"), show="headings", height=7)
            tree.heading("name", text="Игрок")
            tree.heading("power", text="Сила")
            tree.heading("maps", text="Карт")
            tree.column("name", width=px(170), anchor="w")
            tree.column("power", width=px(60), anchor="center")
            tree.column("maps", width=px(50), anchor="center")
            tree.pack(fill="both", expand=True)
            frames.append(frame)
            trees.append(tree)

        state = {"a": [], "b": []}

        def team_average(indices):
            if not indices:
                return 0.0
            return strength_to_display(sum(scores[i] for i in indices) / len(indices))

        def fill(team_a, team_b, diff):
            state["a"], state["b"] = team_a, team_b
            for tree, indices, frame, label in ((trees[0], team_a, frames[0], "Команда A"),
                                                (trees[1], team_b, frames[1], "Команда B")):
                tree.delete(*tree.get_children())
                for i in sorted(indices, key=lambda k: scores[k], reverse=True):
                    maps = info[i].get("maps", 0)
                    tree.insert("", "end", values=(
                        names[i], strength_to_display(scores[i]),
                        f"{maps}{' *' if maps < STRENGTH_SHRINK_MAPS else ''}"
                    ))
                frame.configure(text=f"{label} — игроков: {len(indices)}, средняя сила: {team_average(indices)}")
            summary_label.configure(
                text=f"Средняя сила: A = {team_average(team_a)}   |   B = {team_average(team_b)}"
            )
            suffix = ""
            if len(team_a) != len(team_b):
                suffix = "  (игроков нечётное число, в одной команде на одного больше)"
            diff_label.configure(
                text=f"Разница суммарной силы: {round(diff * 15, 2)} пункта шкалы (чем меньше, тем ровнее){suffix}"
            )

        def run_split(new_together, new_apart):
            """Пробует собрать команды с условиями. Возвращает True, если получилось."""
            try:
                team_a, team_b, diff = split_teams(scores, new_together, new_apart, rng, names=names)
            except TeamSplitError as exc:
                messagebox.showwarning("Так не получится", str(exc), parent=win)
                return False
            together[:] = new_together
            apart[:] = new_apart
            refresh_rules()
            fill(team_a, team_b, diff)
            return True

        def refresh_rules():
            rules_tree.delete(*rules_tree.get_children())
            for k, group in enumerate(together):
                rules_tree.insert("", "end", iid=f"t{k}", text="Вместе: " + ", ".join(names[i] for i in group))
            for k, (a, b) in enumerate(apart):
                rules_tree.insert("", "end", iid=f"a{k}", text=f"Раздельно: {names[a]}  ≠  {names[b]}")

        def selected_indices():
            return sorted(int(iid) for iid in players_tree.selection())

        def add_together():
            idx = selected_indices()
            if len(idx) < 2:
                messagebox.showinfo("Выбери игроков", "Выдели слева минимум двух игроков, которые должны играть вместе.", parent=win)
                return
            group = tuple(idx)
            if group in together:
                return
            run_split(together + [group], list(apart))

        def add_apart():
            idx = selected_indices()
            if len(idx) != 2:
                messagebox.showinfo("Выбери игроков", "Для «раздельно» выдели слева ровно двух игроков.", parent=win)
                return
            pair = (idx[0], idx[1])
            if pair in apart:
                return
            run_split(list(together), apart + [pair])

        def remove_rule():
            selected = rules_tree.selection()
            drop_t = {int(iid[1:]) for iid in selected if iid.startswith("t")}
            drop_a = {int(iid[1:]) for iid in selected if iid.startswith("a")}
            if not drop_t and not drop_a:
                return
            run_split([g for k, g in enumerate(together) if k not in drop_t],
                      [p for k, p in enumerate(apart) if k not in drop_a])

        def clear_rules():
            if together or apart:
                run_split([], [])

        def shuffle():
            run_split(list(together), list(apart))

        def remember_rules():
            """Запомнить текущие правила для этих игроков: при следующем выборе они подгрузятся сами."""
            stored = self.settings.get("team_rules", {})
            current = set(sids)
            keep_t = [g for g in stored.get("together", []) if not set(g) <= current]
            keep_a = [p for p in stored.get("apart", []) if not set(p) <= current]
            keep_t += [[sids[i] for i in g] for g in together]
            keep_a += [[sids[i] for i in p] for p in apart]
            self.settings["team_rules"] = {"together": keep_t, "apart": keep_a}
            save_settings(self.settings)
            rules_note.configure(text=f"Запомнено правил: {len(together) + len(apart)}. "
                                      "Они подгрузятся сами, когда выбраны все указанные в них игроки.")

        def copy_teams():
            lines = []
            for label, indices in (("Команда A", state["a"]), ("Команда B", state["b"])):
                lines.append(f"{label}:")
                lines.extend(sorted((names[i] for i in indices), key=str.casefold))
                lines.append("")
            self.root.clipboard_clear()
            self.root.clipboard_append("\n".join(lines).strip())
            self.root.update()
            self.write_log("Составы команд скопированы в буфер обмена.")

        def save_lineup():
            if not state["a"] and not state["b"]:
                return
            lineups = self.settings.setdefault("lineups", [])
            lineups.insert(0, {
                "time": datetime.now().strftime("%d.%m.%Y %H:%M"),
                "a": sorted((names[i] for i in state["a"]), key=str.casefold),
                "b": sorted((names[i] for i in state["b"]), key=str.casefold),
            })
            del lineups[30:]
            save_settings(self.settings)
            self.write_log("Состав сохранён. Все сохранённые составы: кнопка «Сохранённые составы…».")
            messagebox.showinfo("Состав сохранён", "Состав сохранён. Открыть список: «Сохранённые составы…».", parent=win)

        def update_weights_note():
            weights_note.configure(
                text=("Сила — составная оценка: " + describe_weights(self.get_strength_weights()) + ". "
                      "Каждый показатель сравнивается со всеми игроками в базе за выбранный период; "
                      "если у игрока мало матчей, оценка подтягивается к среднему. Недостающие показатели пропускаются. "
                      f"«*» в колонке «Карт» — данных мало (меньше {STRENGTH_SHRINK_MAPS} карт). Шкала: 50 — средний игрок. "
                      "Условия выполняются строго, а среди подходящих вариантов выбирается самый ровный по силе.")
            )

        def open_weights():
            dlg = tk.Toplevel(win)
            style_window(dlg)
            dlg.title("Веса силы игрока")
            dlg.transient(win)
            dlg.resizable(False, False)
            ttk.Label(dlg, text="Насколько каждый показатель влияет на «силу» (проценты, сумма пересчитается до 100):",
                      wraplength=px(420), justify="left").grid(row=0, column=0, columnspan=3, sticky="w", padx=14, pady=(14, 8))
            current = normalized_weights(self.settings.get("strength_weights"))
            variables = {}
            for row_index, (metric, _) in enumerate(STRENGTH_METRICS, start=1):
                ttk.Label(dlg, text=metric).grid(row=row_index, column=0, sticky="w", padx=(14, 8), pady=4)
                variable = tk.IntVar(value=round(current[metric]))
                variables[metric] = variable
                ttk.Spinbox(dlg, from_=0, to=100, increment=5, width=6, textvariable=variable).grid(row=row_index, column=1, pady=4)
                ttk.Label(dlg, text="%").grid(row=row_index, column=2, sticky="w", padx=(4, 14))

            def reset_defaults():
                for metric, value in default_strength_weights().items():
                    variables[metric].set(value)

            def apply_weights():
                try:
                    chosen = {metric: int(variable.get()) for metric, variable in variables.items()}
                except (tk.TclError, ValueError):
                    messagebox.showwarning("Неверное значение", "Введи целые числа от 0 до 100.", parent=dlg)
                    return
                if sum(max(v, 0) for v in chosen.values()) <= 0:
                    messagebox.showwarning("Все веса нулевые", "Хотя бы один показатель должен быть больше нуля.", parent=dlg)
                    return
                self.settings["strength_weights"] = chosen
                save_settings(self.settings)
                load_scores(self.compute_strengths())
                update_weights_note()
                self.refresh_views()
                shuffle()
                dlg.destroy()

            row_buttons = ttk.Frame(dlg)
            row_buttons.grid(row=len(STRENGTH_METRICS) + 1, column=0, columnspan=3, sticky="ew", padx=14, pady=14)
            RoundedButton(row_buttons, text="Сбросить", command=reset_defaults).pack(side="left")
            RoundedButton(row_buttons, text="Отмена", command=dlg.destroy).pack(side="right")
            RoundedButton(row_buttons, text="Применить", command=apply_weights, kind="accent").pack(side="right", padx=(0, 8))
            self.center_window(dlg)
            dlg.grab_set()

        # --- условия «вместе / раздельно» ---
        rules_box = ttk.LabelFrame(win, text="Условия (необязательно)", padding=8)
        rules_box.pack(fill="x", padx=12, pady=(10, 0))
        rules_box.columnconfigure(0, weight=1)
        rules_box.columnconfigure(2, weight=2)

        players_wrap = ttk.Frame(rules_box)
        players_wrap.grid(row=0, column=0, sticky="nsew")
        players_tree = ttk.Treeview(players_wrap, show="tree", selectmode="extended", height=6)
        players_tree.column("#0", width=px(170))
        players_scroll = ttk.Scrollbar(players_wrap, orient="vertical", command=players_tree.yview)
        players_tree.configure(yscrollcommand=players_scroll.set)
        players_scroll.pack(side="right", fill="y")
        players_tree.pack(side="left", fill="both", expand=True)
        for i, name in enumerate(names):
            players_tree.insert("", "end", iid=str(i), text=name)

        rule_buttons = ttk.Frame(rules_box)
        rule_buttons.grid(row=0, column=1, padx=10)
        RoundedButton(rule_buttons, text="Держать вместе  →", command=add_together).pack(fill="x")
        RoundedButton(rule_buttons, text="Разделить  →", command=add_apart).pack(fill="x", pady=(6, 0))
        RoundedButton(rule_buttons, text="←  Убрать правило", command=remove_rule).pack(fill="x", pady=(14, 0))
        RoundedButton(rule_buttons, text="Сбросить все", command=clear_rules).pack(fill="x", pady=(6, 0))
        RoundedButton(rule_buttons, text="Запомнить правила", command=remember_rules).pack(fill="x", pady=(14, 0))

        rules_tree = ttk.Treeview(rules_box, show="tree", selectmode="extended", height=6)
        rules_tree.column("#0", width=px(260))
        rules_tree.grid(row=0, column=2, sticky="nsew")

        ttk.Label(
            rules_box,
            text="Выдели игроков слева (Ctrl/Shift + клик): «вместе» — от 2 игроков, «раздельно» — ровно 2.",
            style="Muted.TLabel",
        ).grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 0))
        rules_note = ttk.Label(rules_box, text="", style="Muted.TLabel")
        rules_note.grid(row=2, column=0, columnspan=3, sticky="w")

        weights_note = ttk.Label(win, text="", wraplength=px(810), style="Muted.TLabel", justify="left")
        weights_note.pack(anchor="w", padx=12, pady=(8, 4))
        update_weights_note()

        buttons = ttk.Frame(win)
        buttons.pack(fill="x", padx=12, pady=(4, 6))
        RoundedButton(buttons, text="Перемешать (другой равный вариант)", command=shuffle, kind="accent").pack(side="left")
        RoundedButton(buttons, text="Копировать составы", command=copy_teams).pack(side="left", padx=(8, 0))
        RoundedButton(buttons, text="Закрыть", command=win.destroy).pack(side="right")
        buttons2 = ttk.Frame(win)
        buttons2.pack(fill="x", padx=12, pady=(0, 12))
        RoundedButton(buttons2, text="Сохранить состав", command=save_lineup).pack(side="left")
        RoundedButton(buttons2, text="Сохранённые составы…", command=lambda: self.open_lineups_dialog(win)).pack(side="left", padx=(8, 0))
        RoundedButton(buttons2, text="Веса силы…", command=open_weights).pack(side="left", padx=(8, 0))

        def startup():
            if init_together or init_apart:
                try:
                    team_a, team_b, diff = split_teams(scores, init_together, init_apart, rng, names=names)
                except TeamSplitError as exc:
                    messagebox.showwarning("Сохранённые правила",
                                           f"Сохранённые правила не удалось применить: {exc}", parent=win)
                else:
                    together[:] = init_together
                    apart[:] = init_apart
                    refresh_rules()
                    fill(team_a, team_b, diff)
                    rules_note.configure(text=f"Подгружено сохранённых правил: {len(together) + len(apart)}.")
                    return
            shuffle()

        self.center_window(win)
        startup()

    def selected_match_iids(self):
        return tuple(self.matches_tree.selection())

    def show_match_menu(self, event):
        iid = self.matches_tree.identify_row(event.y)
        if iid and iid not in self.matches_tree.selection():
            self.matches_tree.selection_set(iid)
            self.matches_tree.focus(iid)
        if not self.matches_tree.selection():
            return "break"
        try:
            self.matches_menu.tk_popup(event.x_root, event.y_root)
        finally:
            self.matches_menu.grab_release()
        return "break"

    def show_match_reason(self, _event=None):
        selected = self.selected_match_iids()
        if not selected:
            return "break"
        details = self.match_errors.get(selected[0])
        if not details:
            return "break"
        status_labels = {
            "success": "Загружен успешно",
            "empty": "Статистика не извлечена",
            "error": "Ошибка запроса или обработки"
        }
        reason = details["error"].strip() or "Программа не сохранила дополнительное описание причины."
        messagebox.showinfo(
            f"Матч {details['lobby_id']}",
            f"Статус: {status_labels.get(details['status'], details['status'])}\n\n"
            f"Подробности:\n{reason}"
        )
        return "break"

    def retry_selected_matches(self):
        if self.worker_running:
            messagebox.showinfo("Загрузка уже выполняется", "Дождись завершения текущей загрузки.")
            return
        selected = self.selected_match_iids()
        if not selected:
            messagebox.showwarning("Матч не выбран", "Сначала выдели матч в списке.")
            return

        retry_ids = []
        skipped = []
        for iid in selected:
            details = self.match_errors.get(iid)
            if not details:
                continue
            if details["status"] in ("empty", "error"):
                retry_ids.append(details["lobby_id"])
            else:
                skipped.append(details["lobby_id"])

        if not retry_ids:
            messagebox.showinfo(
                "Повторная загрузка",
                "Среди выбранных матчей нет матчей со статусом «Нет статистики» или «Ошибка»."
            )
            return

        self.worker_running = True
        self.set_controls_state("disabled")
        self.progress.configure(maximum=max(1, len(retry_ids) * 2), value=0)
        self.write_log(f"Ручной повтор: выбрано матчей к загрузке — {len(retry_ids)}.")
        if skipped:
            self.write_log(f"Пропущено уже успешно загруженных матчей: {len(skipped)}.")
        self.logger.info("MANUAL RETRY requested count=%d", len(retry_ids))
        threading.Thread(target=self.worker, args=(retry_ids,), daemon=True).start()

    def start(self):
        if self.worker_running:
            messagebox.showinfo("Загрузка уже выполняется", "Дождись завершения текущей загрузки.")
            return
        ids, invalid = [], []
        for line in self.rooms.get("1.0", "end").splitlines():
            if not line.strip():
                continue
            lobby_id = extract_lobby_id(line)
            if lobby_id:
                if lobby_id not in ids:
                    ids.append(lobby_id)
            else:
                invalid.append(line)
        if not ids:
            self.notebook.select(self.rooms_tab)
            messagebox.showwarning("Нет ID комнат", "Вставь хотя бы один ID комнаты или ссылку.")
            return

        # Пропускаем и успешные, и «пустые» матчи: пустые повторяются только вручную
        # (контекстное меню в таблице матчей). Заново запрашиваются лишь новые и с ошибкой.
        statuses = get_lobby_statuses()
        new_ids = [lobby_id for lobby_id in ids if statuses.get(lobby_id) not in ("success", "empty")]
        if not new_ids:
            self.write_log("Все указанные матчи уже обработаны. Проверка выполнена локально, запросов к сайту не было.")
            messagebox.showinfo(
                "Новых матчей нет",
                "Все указанные матчи уже обработаны.\n"
                "Матчи со статусом «Нет статистики» можно повторить вручную через меню в таблице матчей."
            )
            return

        self.set_controls_state("disabled")
        self.clear_log()
        self.progress.configure(maximum=len(new_ids) * 2, value=0)
        self.write_log(f"Найдено ID: {len(ids)}. К загрузке/повторной попытке: {len(new_ids)}.")
        if len(ids) != len(new_ids):
            self.write_log(f"Пропущено уже обработанных матчей: {len(ids) - len(new_ids)}. Они не запрашивались у сайта.")
        for line in invalid:
            self.write_log(f"Не удалось распознать ID: {line}")
        self.worker_running = True
        threading.Thread(target=self.worker, args=(new_ids,), daemon=True).start()

    def worker(self, ids):
        self.logger.info("WORKER started match_count=%d", len(ids))
        try:
            self._worker_impl(ids)
        except Exception:
            self.logger.exception("WORKER crashed unexpectedly")
            self.messages.put(("log", "Критическая ошибка фоновой загрузки. Подробности записаны в app_debug.log."))
            self.messages.put(("finished", None))

    def _worker_impl(self, ids):
        session = requests.Session()
        session.headers.update({
            "Accept": "application/json, text/plain, */*",
            "Content-Type": "application/json",
            "Origin": "https://cybershoke.net",
            "Referer": "https://cybershoke.net/",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36",
        })
        failed = []
        total = len(ids) * 2
        progress = 0

        def process(lobby_id, attempt_label):
            nonlocal progress
            try:
                self.messages.put(("log", f"{attempt_label}: запрашиваю матч {lobby_id}…"))
                data = fetch_lobby(
                    session, lobby_id,
                    log_callback=lambda message: self.messages.put(("log", message))
                )
                rows, map_count, diagnostic = extract_rows(data, lobby_id)
                self.logger.info(
                    "MATCH RESPONSE lobby=%s maps=%d extracted_rows=%d diagnostic=%s",
                    lobby_id, map_count, len(rows), diagnostic
                )
                if rows:
                    match_date = extract_match_date(data)
                    save_lobby_result(lobby_id, rows, map_count, status="success", match_date=match_date)
                    self.messages.put(("log", f"{lobby_id}: успешно сохранено карт — {len({str(r.get('map_no')) for r in rows})}, строк статистики — {len(rows)}."))
                    return "success"
                save_lobby_result(lobby_id, [], map_count, status="empty", error=diagnostic)
                self.messages.put(("log", f"{lobby_id}: статистика не извлечена. Причина: {diagnostic}"))
                return "empty"
            except Exception as exc:
                self.logger.exception("WORKER match processing failed lobby=%s", lobby_id)
                save_lobby_result(lobby_id, [], 0, status="error", error=f"{type(exc).__name__}: {exc}")
                self.messages.put(("log", f"ОШИБКА {lobby_id}: {type(exc).__name__}: {exc}"))
                return "error"

        for lobby_id in ids:
            if process(lobby_id, "Первая попытка") == "error":
                failed.append(lobby_id)
            progress += 1
            self.messages.put(("progress", progress))
            if progress < total:
                time.sleep(0.5)

        if failed:
            self.messages.put(("log", f"Повторная очередь: {len(failed)} матч(ей)."))
            for lobby_id in failed:
                time.sleep(0.5)
                if process(lobby_id, "Повторная попытка") == "success":
                    self.messages.put(("log", f"{lobby_id}: успешно загружен со второй попытки."))
                progress += 1
                self.messages.put(("progress", progress))

        self.logger.info("WORKER finished")
        self.messages.put(("progress", total))
        self.messages.put(("finished", None))

    def export_excel(self):
        all_rows = load_all_saved_rows()
        if not all_rows:
            messagebox.showwarning("Нет статистики", "Сначала добавь хотя бы один матч со статистикой.")
            return
        choice = self.ask_choice(
            "Что выгрузить в Excel?",
            "«Как в таблице» — только видимые сейчас игроки и столбцы, за выбранный период, в текущем порядке сортировки.\n\n"
            "«Всё» — все игроки и все столбцы за всё время.",
            [("table", "Как в таблице"), ("all", "Всё за всё время")],
        )
        if not choice:
            return
        children = self.stats_tree.get_children("")
        if choice == "table" and not children:
            messagebox.showwarning("Таблица пуста", "В таблице нет игроков для выгрузки. Измени период или поиск.")
            return
        output = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")],
            initialfile="cybershoke_stats.xlsx"
        )
        if not output:
            return
        try:
            if choice == "table":
                visible = [c for c in self.stats_columns[1:] if c in self.visible_columns]
                index = {c: i for i, c in enumerate(self.stats_columns)}
                rows = [[self.row_data[iid][0]] + [self.row_data[iid][index[c]] for c in visible] for iid in children]
                make_table_workbook(["Игрок"] + visible, rows, output)
                self.write_log(f"Экспортирован Excel (как в таблице, игроков: {len(rows)}): {output}")
            else:
                make_workbook(all_rows, [], output)
                self.write_log(f"Экспортирован Excel (всё): {output}")
            messagebox.showinfo("Готово", f"Excel-файл создан:\n{output}")
        except Exception as exc:
            messagebox.showerror("Ошибка экспорта", str(exc))

    def poll_messages(self):
        try:
            while True:
                kind, value = self.messages.get_nowait()
                if kind == "log":
                    self.write_log(value)
                elif kind == "progress":
                    self.progress.configure(value=value)
                elif kind == "avatar":
                    self.apply_avatar(value)
                elif kind == "finished":
                    self.worker_running = False
                    self.set_controls_state("normal")
                    self.refresh_views()
                    self.write_log("Проверка завершена. Статистика обновлена.")
        except queue.Empty:
            pass
        self.root.after(150, self.poll_messages)

if __name__ == "__main__":
    logger, log_path = configure_debug_logging()
    try:
        enable_high_dpi()
        root = tk.Tk()
        app = App(root)
        logger.info("Application UI ready")
        root.mainloop()
        logger.info("Application mainloop ended normally")
    except Exception:
        logger.exception("FATAL APPLICATION ERROR")
        raise
