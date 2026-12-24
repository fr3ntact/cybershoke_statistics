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
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter import font as tkfont

import requests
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
    "Матчей", "Карт", "Kills всего", "Deaths всего", "Assists всего", "+/- всего",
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


def compute_player_strengths(headers, summary):
    """Return {steamid: {"score": float, "maps": int, "metrics": int}}.

    Каждая метрика переводится в z-оценку относительно всех игроков в базе,
    затем берётся взвешенное среднее по доступным метрикам. Если у игрока мало
    карт, итог уменьшается коэффициентом maps / (maps + 3), чтобы случайный
    удачный матч не делал из игрока «звезду».
    """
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
    for name, _ in STRENGTH_METRICS:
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
        for name, weight in STRENGTH_METRICS:
            value = data["values"][name]
            if value is None or name not in stats:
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

    style.configure("TCheckbutton", background=t["bg"], foreground=t["fg"])
    style.map("TCheckbutton", background=[("active", t["bg"])], foreground=[("disabled", t["disabled_fg"])])

    style.configure("Treeview", background=t["field"], fieldbackground=t["field"], foreground=t["fg"],
                    bordercolor=t["border"], rowheight=24, relief="flat")
    style.map("Treeview", background=[("selected", t["select"])], foreground=[("selected", t["select_fg"])])
    style.configure("Treeview.Heading", background=t["panel"], foreground=t["fg"], bordercolor=t["border"],
                    relief="flat", padding=(6, 5))
    style.map("Treeview.Heading", background=[("active", t["button_hover"])])

    style.configure("TNotebook", background=t["bg"], bordercolor=t["border"], tabmargins=(2, 4, 2, 0))
    style.configure("TNotebook.Tab", background=t["panel"], foreground=t["muted"], padding=(14, 6),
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


class RoundedButton(tk.Canvas):
    """Кнопка с закруглёнными углами. Поддерживает text, command, state (normal/disabled)."""

    _registry = weakref.WeakSet()

    def __init__(self, parent, text="", command=None, state="normal", radius=10, padx=14, pady=7, **kwargs):
        self._text = text
        self._command = command
        self._state = state
        self._radius = radius
        self._padx = padx
        self._pady = pady
        self._hover = False
        self._pressed = False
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

    def _round_rect(self, x1, y1, x2, y2, r, **kw):
        points = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2,
                  x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
        return self.create_polygon(points, smooth=True, **kw)

    def _draw(self):
        t = THEME
        self.delete("all")
        if self._state == "disabled":
            fill, fg = t["panel"], t["disabled_fg"]
        elif self._pressed and self._hover:
            fill, fg = t["select"], t["select_fg"]
        elif self._hover:
            fill, fg = t["button_hover"], t["fg"]
        else:
            fill, fg = t["button"], t["fg"]
        self._round_rect(1, 1, self._bw - 1, self._bh - 1, self._radius, fill=fill, outline=t["border"])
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



class App:
    def __init__(self, root):
        self.root = root
        self.logger = logging.getLogger("cybershoke")
        self.settings = load_settings()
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
        self.root.geometry("1280x790")
        self.root.minsize(980, 620)
        self.messages = queue.Queue()
        self.sort_state = {}
        self.worker_running = False
        self.match_errors = {}
        init_database()
        self.keep_only = None  # None = показывать всех; set(steamid) = только эти игроки

        outer = ttk.Frame(root, padding=12)
        outer.pack(fill="both", expand=True)

        controls = ttk.Frame(outer)
        controls.pack(fill="x", pady=(0, 8))
        self.scan_button = RoundedButton(controls, text="Проверить и добавить новые матчи", command=self.start)
        self.scan_button.pack(side="left")
        self.export_button = RoundedButton(controls, text="Экспортировать статистику в Excel", command=self.export_excel)
        self.export_button.pack(side="left", padx=(8, 0))
        self.hidden_button = RoundedButton(controls, text="Скрытые игроки…", command=self.manage_hidden)
        self.hidden_button.pack(side="left", padx=(8, 0))
        self.delete_button = RoundedButton(controls, text="Удалить все матчи", command=self.delete_all_matches_ui)
        self.delete_button.pack(side="left", padx=(8, 0))
        self.progress = ttk.Progressbar(controls, mode="determinate", length=200, maximum=100)
        self.progress.pack(side="right", fill="x", expand=True, padx=(12, 0))

        self.summary_label = ttk.Label(outer, text="")
        self.summary_label.pack(anchor="w", pady=(0, 6))

        view_controls = ttk.Frame(outer)
        view_controls.pack(fill="x", pady=(0, 6))
        self.columns_button = RoundedButton(view_controls, text="Столбцы статистики…", command=self.choose_columns)
        self.columns_button.pack(side="left")
        self.keep_button = RoundedButton(view_controls, text="Оставить только выбранных", command=self.keep_only_selected)
        self.keep_button.pack(side="left", padx=(8, 0))
        self.reset_filter_button = RoundedButton(view_controls, text="Показать всех", command=self.reset_keep_filter, state="disabled")
        self.reset_filter_button.pack(side="left", padx=(8, 0))
        self.split_button = RoundedButton(view_controls, text="Сформировать две команды…", command=self.split_selected_into_teams)
        self.split_button.pack(side="left", padx=(8, 0))
        self.delete_players_button = RoundedButton(view_controls, text="Удалить выбранных…", command=self.delete_selected_players)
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
            "Игрок", "SteamID64", "Матчей", "Карт", "Kills всего", "Deaths всего",
            "Assists всего", "+/- всего", "Общий K/D", "Средний ADR", "Средний HS %",
            "Средний KAST %", "Средний Rating", "MVP всего", "Entry kills всего",
            "Entry deaths всего", "1K", "2K", "3K", "4K", "5K",
            "1v1", "1v2", "1v3", "1v4", "1v5", "Средний KR", "Средний Influence"
        ]
        saved_columns = self.settings.get("visible_columns")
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
        self.names_tree.column("#0", width=170, minwidth=150, stretch=False, anchor="w")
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
            width = 155 if column == "SteamID64" else 105
            self.stats_tree.column(column, width=width, minwidth=85, stretch=False, anchor="center")

        self.apply_visible_columns(save=False)

        for tree in (self.names_tree, self.stats_tree):
            tree.bind("<<TreeviewSelect>>", self.sync_stats_selection)
            tree.bind("<MouseWheel>", self.sync_stats_mousewheel)
            tree.bind("<Button-4>", self.sync_stats_mousewheel)
            tree.bind("<Button-5>", self.sync_stats_mousewheel)
            tree.bind("<Control-c>", self.copy_selected_stats)
            tree.bind("<Delete>", lambda _e: self.delete_selected_players())
            tree.bind("<Button-3>", self.show_player_menu)
            tree.bind("<Button-1>", self.log_tree_click, add="+")
        self.player_menu = tk.Menu(root, tearoff=0)
        style_menu(self.player_menu)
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
            width = 220 if column in ("ID матча", "Статус / ошибка") else 145 if column in ("Дата матча", "Дата добавления") else 110
            tree.column(column, width=width, minwidth=85, stretch=False, anchor="center")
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
        arrow = " ↓" if reverse else " ↑"
        for col in self.stats_columns[1:]:
            self.stats_tree.heading(col, text=col + (arrow if col == column else ""),
                                    command=lambda c=col: self.sort_stats(c))
        self.logger.info("SORT done column=%s duration_ms=%.2f", column, (time.perf_counter() - started) * 1000)

    def refresh_views(self):
        started = time.perf_counter()
        self.logger.info("REFRESH start")
        all_rows = load_all_saved_rows()
        _, summary = build_player_summary(all_rows)
        hidden = get_hidden_players()
        self.names_tree.delete(*self.names_tree.get_children())
        self.stats_tree.delete(*self.stats_tree.get_children())
        visible = 0
        for row in summary:
            sid = str(row[1])
            if sid in hidden:
                continue
            if self.keep_only is not None and sid not in self.keep_only:
                continue
            visible += 1
            # Avoid using long numeric SteamID64 values as Tk/Treeview item IDs.
            # Some Tcl/Tk builds can behave badly with numeric-looking item IDs.
            iid = f"player_{visible}"
            self.names_tree.insert("", "end", iid=iid, text=row[0])
            self.stats_tree.insert(
                "", "end", iid=iid,
                values=["" if value is None else value for value in row[1:]]
            )

        self.matches_tree.delete(*self.matches_tree.get_children())
        self.match_errors = {}
        matches = load_saved_match_info()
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
        filter_text = ""
        if self.keep_only is not None:
            filter_text = f"    |    Фильтр: только выбранные ({len(self.keep_only)})"
        self.summary_label.configure(
            text=f"Сохранено матчей: {successful}    |    Игроков: {visible}    |    Скрыто: {len(hidden)}{filter_text}"
        )
        self.reset_filter_button.configure(state="normal" if self.keep_only is not None else "disabled")
        self.logger.info("REFRESH done players=%d matches=%d duration_ms=%.2f", visible, len(matches), (time.perf_counter() - started) * 1000)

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
            "Отменить удаление нельзя.\n\n"
            "Если нужно убрать игроков только из таблицы и без потери данных, используй "
            "«Скрыть выбранных» или «Оставить только выбранных».\n\nУдалить?",
            icon="warning", default="no",
        )
        if not confirmed:
            return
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
            "Отменить удаление нельзя.\n\nПродолжить?",
            icon="warning", default="no",
        )
        if not confirmed:
            return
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
        headers, summary = build_player_summary(load_all_saved_rows())
        strengths = compute_player_strengths(headers, summary)
        self.open_team_window(players, strengths)

    def open_team_window(self, players, strengths):
        rng = random.Random()
        names = [name for _, name in players]
        scores = [strengths.get(sid, {}).get("score", 0.0) for sid, _ in players]
        info = [strengths.get(sid, {"maps": 0, "metrics": 0}) for sid, _ in players]
        together, apart = [], []   # условия: группы «вместе» и пары «раздельно» (индексы игроков)

        win = tk.Toplevel(self.root)
        style_window(win)
        win.title("Сформировать две команды")
        win.geometry("840x800")
        win.minsize(720, 660)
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
            tree.column("name", width=170, anchor="w")
            tree.column("power", width=60, anchor="center")
            tree.column("maps", width=50, anchor="center")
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

        # --- условия «вместе / раздельно» ---
        rules_box = ttk.LabelFrame(win, text="Условия (необязательно)", padding=8)
        rules_box.pack(fill="x", padx=12, pady=(10, 0))
        rules_box.columnconfigure(0, weight=1)
        rules_box.columnconfigure(2, weight=2)

        players_wrap = ttk.Frame(rules_box)
        players_wrap.grid(row=0, column=0, sticky="nsew")
        players_tree = ttk.Treeview(players_wrap, show="tree", selectmode="extended", height=6)
        players_tree.column("#0", width=170)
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

        rules_tree = ttk.Treeview(rules_box, show="tree", selectmode="extended", height=6)
        rules_tree.column("#0", width=260)
        rules_tree.grid(row=0, column=2, sticky="nsew")

        ttk.Label(
            rules_box,
            text="Выдели игроков слева (Ctrl/Shift + клик): «вместе» — от 2 игроков, «раздельно» — ровно 2.",
            style="Muted.TLabel",
        ).grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 0))

        ttk.Label(
            win,
            text=("Сила — составная оценка: K/D (28%), ADR (27%), Rating (20%), KAST (10%), HS % (5%), "
                  "ассисты на карту (5%), баланс entry-киллов на карту (5%). Каждый показатель сравнивается "
                  "со всеми игроками в базе; если у игрока мало карт, оценка подтягивается к среднему. "
                  "Недостающие показатели пропускаются. «*» в колонке «Карт» — данных мало (меньше "
                  f"{STRENGTH_SHRINK_MAPS} карт). Шкала: 50 — средний игрок базы. Условия выполняются строго, "
                  "а среди подходящих вариантов выбирается самый ровный по силе."),
            wraplength=790, style="Muted.TLabel", justify="left",
        ).pack(anchor="w", padx=12, pady=(8, 4))

        buttons = ttk.Frame(win)
        buttons.pack(fill="x", padx=12, pady=(4, 12))
        RoundedButton(buttons, text="Перемешать (другой равный вариант)", command=shuffle).pack(side="left")
        RoundedButton(buttons, text="Копировать составы", command=copy_teams).pack(side="left", padx=(8, 0))
        RoundedButton(buttons, text="Закрыть", command=win.destroy).pack(side="right")

        shuffle()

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
        output = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")],
            initialfile="cybershoke_stats.xlsx"
        )
        if not output:
            return
        try:
            make_workbook(all_rows, [], output)
            messagebox.showinfo("Готово", f"Excel-файл создан:\n{output}")
            self.write_log(f"Экспортирован Excel: {output}")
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
        root = tk.Tk()
        app = App(root)
        logger.info("Application UI ready")
        root.mainloop()
        logger.info("Application mainloop ended normally")
    except Exception:
        logger.exception("FATAL APPLICATION ERROR")
        raise
