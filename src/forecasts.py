"""Импорт и анализ прогнозов годовых музыкальных Top-50."""
from __future__ import annotations

import json
import re
import sqlite3
from dataclasses import dataclass
from pathlib import Path
from statistics import mean
from typing import Iterable

from openpyxl import load_workbook

from .database import DATABASE_PATH, get_connection, initialize_database

BASE_DIR = Path(__file__).resolve().parent.parent
FORECAST_WORKBOOK_PATH = BASE_DIR / "data" / "music_predictions.xlsx"
REQUIRED_COLUMNS = ("Исполнители", "Песня", "Язык", "Страна", "Год")


def _norm(value: str) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip()).casefold()


def _split(value: object) -> tuple[str, ...]:
    if value is None:
        return ()
    return tuple(sorted({part.strip() for part in str(value).split(";") if part.strip()}, key=str.casefold))


def _identity(title: str, year: int, artists: Iterable[str]) -> tuple:
    return (_norm(title), int(year), tuple(sorted((_norm(a) for a in artists))))


@dataclass(frozen=True)
class ForecastMetric:
    year: int
    predicted_count: int
    actual_count: int
    hits: int
    misses: int
    unexpected: int
    precision: float
    recall: float
    mae: float | None
    exact_matches: int
    within_5: int
    within_10: int
    mentions_count: int = 0
    mentions_hits: int = 0
    mentions_misses: int = 0
    mentions_rate: float | None = None


@dataclass(frozen=True)
class ForecastComparison:
    forecast_year: int
    predicted_position: int | None
    title: str
    artists: tuple[str, ...]
    release_year: int
    actual_position: int | None
    position_error: int | None
    status: str
    first_actual_year: int | None
    delay_years: int | None
    first_actual_position: int | None = None
    forecast_type: str = "MAIN"


def _ensure_forecast_tables(connection: sqlite3.Connection) -> None:
    """Создаёт новую схему прогнозов и мигрирует старую без потери данных."""
    connection.execute("""CREATE TABLE IF NOT EXISTS forecast_years (
        forecast_year INTEGER PRIMARY KEY CHECK (forecast_year BETWEEN 1900 AND 2100)
    )""")
    table = connection.execute(
        "SELECT sql FROM sqlite_master WHERE type='table' AND name='forecast_entries'"
    ).fetchone()
    if table is None:
        connection.executescript("""
        CREATE TABLE forecast_entries (
            forecast_entry_id INTEGER PRIMARY KEY,
            forecast_year INTEGER NOT NULL,
            forecast_type TEXT NOT NULL DEFAULT 'MAIN' CHECK (forecast_type IN ('MAIN','MENTION')),
            predicted_position INTEGER,
            title TEXT NOT NULL,
            release_year INTEGER NOT NULL CHECK (release_year BETWEEN 1900 AND 2100),
            artists_json TEXT NOT NULL,
            languages_json TEXT NOT NULL,
            countries_json TEXT NOT NULL,
            identity_key TEXT NOT NULL,
            CHECK ((forecast_type='MAIN' AND predicted_position BETWEEN 1 AND 50)
                OR (forecast_type='MENTION' AND predicted_position IS NULL)),
            UNIQUE (forecast_year, identity_key),
            FOREIGN KEY (forecast_year) REFERENCES forecast_years(forecast_year) ON DELETE CASCADE
        );
        """)
    else:
        columns = {row[1]: row for row in connection.execute("PRAGMA table_info(forecast_entries)")}
        needs_migration = "forecast_type" not in columns or columns["predicted_position"][3] == 1
        if needs_migration:
            connection.execute("ALTER TABLE forecast_entries RENAME TO forecast_entries_legacy")
            connection.executescript("""
            CREATE TABLE forecast_entries (
                forecast_entry_id INTEGER PRIMARY KEY,
                forecast_year INTEGER NOT NULL,
                forecast_type TEXT NOT NULL DEFAULT 'MAIN' CHECK (forecast_type IN ('MAIN','MENTION')),
                predicted_position INTEGER,
                title TEXT NOT NULL,
                release_year INTEGER NOT NULL CHECK (release_year BETWEEN 1900 AND 2100),
                artists_json TEXT NOT NULL,
                languages_json TEXT NOT NULL,
                countries_json TEXT NOT NULL,
                identity_key TEXT NOT NULL,
                CHECK ((forecast_type='MAIN' AND predicted_position BETWEEN 1 AND 50)
                    OR (forecast_type='MENTION' AND predicted_position IS NULL)),
                UNIQUE (forecast_year, identity_key),
                FOREIGN KEY (forecast_year) REFERENCES forecast_years(forecast_year) ON DELETE CASCADE
            );
            """)
            connection.execute("""INSERT INTO forecast_entries
                (forecast_entry_id,forecast_year,forecast_type,predicted_position,title,release_year,
                 artists_json,languages_json,countries_json,identity_key)
                SELECT forecast_entry_id,forecast_year,'MAIN',predicted_position,title,release_year,
                       artists_json,languages_json,countries_json,identity_key
                FROM forecast_entries_legacy""")
            connection.execute("DROP TABLE forecast_entries_legacy")
    connection.execute("DROP INDEX IF EXISTS idx_forecast_entries_identity")
    connection.execute("CREATE INDEX IF NOT EXISTS idx_forecast_entries_identity ON forecast_entries(identity_key)")
    connection.execute("""CREATE UNIQUE INDEX IF NOT EXISTS idx_forecast_main_position
        ON forecast_entries(forecast_year,predicted_position) WHERE forecast_type='MAIN'""")


def import_forecasts(
    workbook_path: str | Path = FORECAST_WORKBOOK_PATH,
    db_path: str | Path | None = None,
    replace_existing: bool = True,
) -> int:
    """Импортирует основной Top-50 и следующие за ним строки «Достойных упоминания»."""
    path = Path(workbook_path)
    if not path.is_file():
        raise FileNotFoundError(f"Файл прогнозов не найден: {path}")
    book = load_workbook(path, read_only=True, data_only=True)
    parsed: dict[int, list[dict]] = {}
    errors: list[str] = []
    for sheet in book.worksheets:
        try:
            year = int(sheet.title)
        except ValueError:
            errors.append(f"Лист '{sheet.title}': название должно быть годом")
            continue
        rows = sheet.iter_rows(values_only=True)
        header = next(rows, None)
        if header is None or tuple(str(v).strip() for v in header[:5]) != REQUIRED_COLUMNS:
            errors.append(f"Лист {year}: ожидаются столбцы {', '.join(REQUIRED_COLUMNS)}")
            continue
        entries = []
        seen = set()
        data_number = 0
        for row in rows:
            if not any(v is not None and str(v).strip() for v in row[:5]):
                continue
            data_number += 1
            if data_number > 60:
                errors.append(f"Лист {year}: допускается не более 50 основных прогнозов и 10 достойных упоминания")
                continue
            excel_row = data_number + 1
            if len(row) < 5 or any(row[i] is None or not str(row[i]).strip() for i in range(5)):
                errors.append(f"Лист {year}, строка {excel_row}: заполните все пять полей")
                continue
            artists = _split(row[0])
            try:
                release_year = int(row[4])
            except (TypeError, ValueError):
                errors.append(f"Лист {year}, строка {excel_row}: некорректный год выпуска")
                continue
            if not artists or not 1900 <= release_year <= 2100:
                errors.append(f"Лист {year}, строка {excel_row}: некорректные исполнители или год")
                continue
            title = str(row[1]).strip()
            key = _identity(title, release_year, artists)
            if key in seen:
                errors.append(f"Лист {year}: повтор песни '{title}'")
            seen.add(key)
            forecast_type = "MAIN" if data_number <= 50 else "MENTION"
            entries.append({
                "position": data_number if forecast_type == "MAIN" else None,
                "forecast_type": forecast_type,
                "title": title, "release_year": release_year,
                "artists": artists, "languages": _split(row[2]), "countries": _split(row[3]),
                "identity_key": json.dumps(key, ensure_ascii=False),
            })
        parsed[year] = entries
    book.close()
    if errors:
        raise ValueError("Ошибки в книге прогнозов:\n- " + "\n- ".join(errors))
    if not parsed:
        raise ValueError("В книге не найдено ни одного листа с годом")

    initialize_database(db_path)
    with get_connection(db_path) as connection:
        _ensure_forecast_tables(connection)
        for year, entries in parsed.items():
            exists = connection.execute("SELECT 1 FROM forecast_years WHERE forecast_year=?", (year,)).fetchone()
            if exists and not replace_existing:
                continue
            if exists:
                connection.execute("DELETE FROM forecast_years WHERE forecast_year=?", (year,))
            connection.execute("INSERT INTO forecast_years(forecast_year) VALUES (?)", (year,))
            connection.executemany("""INSERT INTO forecast_entries
                (forecast_year,forecast_type,predicted_position,title,release_year,artists_json,languages_json,countries_json,identity_key)
                VALUES (:year,:forecast_type,:position,:title,:release_year,:artists,:languages,:countries,:identity_key)""",
                [{**e, "year": year, "artists": json.dumps(e["artists"], ensure_ascii=False),
                  "languages": json.dumps(e["languages"], ensure_ascii=False),
                  "countries": json.dumps(e["countries"], ensure_ascii=False)} for e in entries])
        connection.commit()
    return sum(len(v) for v in parsed.values())


def _actual_entries(connection: sqlite3.Connection) -> tuple[dict[int, dict], dict[tuple, dict[int, int]]]:
    years = {r["ranking_year"]: r["top_size"] for r in connection.execute("SELECT ranking_year,top_size FROM rankings")}
    rows = connection.execute("""SELECT r.ranking_year,re.position,s.title,s.release_year,a.artist_name
        FROM ranking_entries re JOIN rankings r USING(ranking_id) JOIN songs s USING(song_id)
        LEFT JOIN song_artists sa USING(song_id) LEFT JOIN artists a USING(artist_id)
        ORDER BY r.ranking_year,re.position""").fetchall()
    grouped: dict[tuple, dict[int, int]] = {}
    temp: dict[tuple, set[str]] = {}
    meta: dict[tuple, tuple[str,int]] = {}
    for row in rows:
        base = (_norm(row["title"]), int(row["release_year"]))
        temp.setdefault((base, row["ranking_year"], row["position"]), set())
        if row["artist_name"]:
            temp[(base, row["ranking_year"], row["position"])].add(row["artist_name"])
        meta[base] = (row["title"], int(row["release_year"]))
    for (base, year, position), artists in temp.items():
        key = (base[0], base[1], tuple(sorted(_norm(a) for a in artists)))
        grouped.setdefault(key, {})[year] = position
    return years, grouped


def get_forecast_analysis(db_path: str | Path | None = None) -> tuple[list[ForecastMetric], list[ForecastComparison], list[ForecastComparison]]:
    """Метрики основного Top-50, сопоставления всех прогнозов и неожиданные хиты."""
    with get_connection(db_path) as connection:
        _ensure_forecast_tables(connection)
        _actual_year_sizes, actual = _actual_entries(connection)
        forecast_rows = connection.execute("""SELECT * FROM forecast_entries
            ORDER BY forecast_year, CASE forecast_type WHEN 'MAIN' THEN 0 ELSE 1 END, predicted_position""").fetchall()
    if not forecast_rows:
        return [], [], []

    parsed_rows = []
    forecasts_by_key: dict[str, list[sqlite3.Row]] = {}
    for row in forecast_rows:
        artists = tuple(json.loads(row["artists_json"]))
        key = _identity(row["title"], row["release_year"], artists)
        key_text = json.dumps(key, ensure_ascii=False)
        forecasts_by_key.setdefault(key_text, []).append(row)
        parsed_rows.append((row, key, artists, key_text))
    first_forecast = {key: min(r["forecast_year"] for r in rows) for key, rows in forecasts_by_key.items()}
    comparisons: list[ForecastComparison] = []
    metrics: list[ForecastMetric] = []
    unexpected: list[ForecastComparison] = []
    forecast_years = sorted({r["forecast_year"] for r in forecast_rows})
    for year in forecast_years:
        year_rows = [item for item in parsed_rows if item[0]["forecast_year"] == year]
        main_rows = [item for item in year_rows if item[0]["forecast_type"] == "MAIN"]
        mention_rows = [item for item in year_rows if item[0]["forecast_type"] == "MENTION"]
        main_hits = 0
        mention_hits = 0
        errors: list[int] = []
        exact = within5 = within10 = 0
        forecast_keys = {item[1] for item in year_rows}
        actual_this_year = {k: positions[year] for k, positions in actual.items() if year in positions}

        for row, key, artists, key_text in year_rows:
            actual_pos = actual.get(key, {}).get(year)
            first_actual = min((y for y in actual.get(key, {}) if y >= first_forecast[key_text]), default=None)
            predicted_position = row["predicted_position"]
            forecast_type = row["forecast_type"]
            if actual_pos is not None:
                if forecast_type == "MAIN":
                    main_hits += 1
                    error = actual_pos - predicted_position
                    errors.append(abs(error))
                    exact += error == 0
                    within5 += abs(error) <= 5
                    within10 += abs(error) <= 10
                    status = "HIT"
                else:
                    mention_hits += 1
                    error = None
                    status = "MENTION_HIT"
            else:
                error = None
                status = "DELAYED" if first_actual is not None else "PENDING"
            comparisons.append(ForecastComparison(
                year, predicted_position, row["title"], artists, row["release_year"],
                actual_pos, error, status, first_actual,
                first_actual - first_forecast[key_text] if first_actual is not None else None,
                actual.get(key, {}).get(first_actual) if first_actual is not None else None,
                forecast_type,
            ))

        delayed_this_year = {
            key for key, positions in actual.items()
            if year in positions and key not in forecast_keys
            and json.dumps(key, ensure_ascii=False) in first_forecast
            and first_forecast[json.dumps(key, ensure_ascii=False)] < year
            and min((actual_year for actual_year in positions
                     if actual_year >= first_forecast[json.dumps(key, ensure_ascii=False)]), default=None) == year
        }
        for key, pos in actual_this_year.items():
            if key not in forecast_keys and key not in delayed_this_year:
                title = next((r["title"] for r,k,_,_ in parsed_rows if k == key), "")
                artists = next((a for r,k,a,_ in parsed_rows if k == key), ())
                if not title:
                    with get_connection(db_path) as connection:
                        song = connection.execute("""SELECT s.title,s.release_year,GROUP_CONCAT(a.artist_name,';') artists
                            FROM songs s JOIN ranking_entries re USING(song_id) JOIN rankings r USING(ranking_id)
                            LEFT JOIN song_artists sa USING(song_id) LEFT JOIN artists a USING(artist_id)
                            WHERE r.ranking_year=? AND re.position=? GROUP BY s.song_id""",(year,pos)).fetchone()
                    if song:
                        title = song["title"]
                        artists = tuple((song["artists"] or "").split(";"))
                unexpected.append(ForecastComparison(year, None, title, artists, key[1], pos, None,
                    "UNEXPECTED", year, 0, pos, "NONE"))

        actual_count = len(actual_this_year)
        unexpected_count = sum(1 for key in actual_this_year if key not in forecast_keys and key not in delayed_this_year)
        metrics.append(ForecastMetric(
            year, len(main_rows), actual_count, main_hits, len(main_rows)-main_hits,
            unexpected_count, main_hits/len(main_rows) if main_rows else 0,
            main_hits/actual_count if actual_count else 0, mean(errors) if errors else None,
            int(exact), int(within5), int(within10), len(mention_rows), mention_hits,
            len(mention_rows)-mention_hits, mention_hits/len(mention_rows) if mention_rows else None,
        ))

    comparisons.sort(key=lambda x: (x.forecast_year, x.predicted_position if x.predicted_position is not None else 999))
    unexpected.sort(key=lambda x: (x.forecast_year, x.actual_position or 999))
    return metrics, comparisons, unexpected


def get_delayed_forecasts(db_path: str | Path | None = None) -> list[ForecastComparison]:
    """Уникальные отложенные хиты из любого прогнозного списка, по первому прогнозу."""
    _, comparisons, _ = get_forecast_analysis(db_path)
    unique: dict[tuple, ForecastComparison] = {}
    for item in comparisons:
        if item.first_actual_year is not None and item.delay_years and item.delay_years > 0:
            key = _identity(item.title, item.release_year, item.artists)
            current = unique.get(key)
            if current is None or item.forecast_year < current.forecast_year:
                unique[key] = item
    return sorted(unique.values(), key=lambda x: (x.delay_years or 0, x.title.casefold()))
