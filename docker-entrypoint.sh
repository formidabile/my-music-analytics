#!/bin/sh
set -eu

DATABASE_FILE="database/music.db"

# При первом запуске создаём базу из актуальных Excel-книг.
# Если база уже содержит рейтинги, существующие данные не переимпортируются.
if [ ! -s "$DATABASE_FILE" ]; then
    echo "База данных не найдена. Выполняется первоначальный импорт рейтингов и прогнозов..."
    python import_data.py
fi

RANKING_COUNT=$(python -c '
import sqlite3
from pathlib import Path
path = Path("database/music.db")
if not path.is_file():
    print(0)
else:
    with sqlite3.connect(path) as connection:
        try:
            print(connection.execute("SELECT COUNT(*) FROM rankings").fetchone()[0])
        except sqlite3.Error:
            print(0)
')

if [ "$RANKING_COUNT" -eq 0 ]; then
    echo "В базе пока нет рейтингов. Выполняется импорт..."
    python import_data.py
fi

STREAMING_COUNT=$(python -c '
import sqlite3
from pathlib import Path
path = Path("database/music.db")
if not path.is_file():
    print(0)
else:
    with sqlite3.connect(path) as connection:
        try:
            print(connection.execute("SELECT COUNT(*) FROM streaming_entries").fetchone()[0])
        except sqlite3.Error:
            print(0)
')

if [ "$STREAMING_COUNT" -eq 0 ] && [ -f "data/music_streaming.xlsx" ]; then
    echo "Стриминговые данные ещё не импортированы. Выполняется импорт..."
    python -m src.streaming
fi

echo "Запуск Music Statistics Dashboard..."
exec python main.py
