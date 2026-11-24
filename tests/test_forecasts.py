from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from src.forecasts import import_forecasts, get_forecast_analysis, get_delayed_forecasts
from src.forecast_report import generate_forecast_report
from src.importer import import_excel

HEADERS = ["Исполнители", "Песня", "Язык", "Страна", "Год"]


class ForecastTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.db = self.root / "music.db"
        self.actual = self.root / "actual.xlsx"
        self.forecasts = self.root / "forecasts.xlsx"
        self._make_actual()
        self._make_forecasts()
        import_excel(self.actual, self.db)
        import_forecasts(self.forecasts, self.db)

    def tearDown(self) -> None:
        self.temp.cleanup()

    def _make_actual(self) -> None:
        wb = Workbook()
        for year in (2024, 2025):
            ws = wb.active if year == 2024 else wb.create_sheet()
            ws.title = str(year)
            ws.append(HEADERS)
            if year == 2024:
                ws.append(["Artist A", "Present 2024", "English", "USA", 2000])
            else:
                ws.append(["Artist B", "Delayed", "English", "USA", 2001])
                ws.append(["Artist C", "Repeat", "English", "USA", 2002])
            while ws.max_row < 51:
                n = ws.max_row
                ws.append([f"Artist {year}-{n}", f"Track {year}-{n}", "English", "USA", 1980+n])
        wb.save(self.actual)
        wb.close()

    def _make_forecasts(self) -> None:
        wb = Workbook()
        ws = wb.active
        ws.title = "2024"
        ws.append(HEADERS)
        ws.append(["Artist A", "Present 2024", "English", "USA", 2000])
        ws.append(["Artist B", "Delayed", "English", "USA", 2001])
        ws.append(["Artist C", "Repeat", "English", "USA", 2002])
        ws.append(["Artist D", "Never realized", "English", "USA", 2003])
        ws = wb.create_sheet("2025")
        ws.append(HEADERS)
        ws.append(["Artist C", "Repeat", "English", "USA", 2002])
        wb.save(self.forecasts)
        wb.close()

    def test_forecast_report_is_separate_and_contains_expected_sheets(self) -> None:
        output = self.root / "forecast_report.xlsx"
        generate_forecast_report(self.db, output)
        workbook = load_workbook(output, data_only=True)
        self.assertEqual(workbook.sheetnames, [
            "Сводка прогнозов", "Сопоставление прогнозов", "Неожиданные попадания",
            "Отложенные попадания", "Достойные упоминания", "Повторные прогнозы", "Нереализованные прогнозы", "Методика",
        ])
        summary = workbook["Сводка прогнозов"]
        self.assertEqual(summary.cell(2, 1).value, 2024)
        self.assertEqual(summary.cell(2, 3).value, 1)
        # 2024: 49 unexpected tracks in the synthetic Top-50; positions 2..50.
        self.assertEqual(summary.cell(2, 17).value, 26)
        self.assertEqual(summary.cell(2, 18).value, 26)
        self.assertEqual(summary.cell(2, 19).value, 2)
        self.assertEqual(summary.cell(2, 20).value, 50)
        self.assertEqual(summary.cell(2, 21).value, 9)
        self.assertEqual(summary.cell(2, 22).value, 19)
        self.assertAlmostEqual(summary.cell(2, 23).value, 49 / 50)
        self.assertEqual(workbook["Отложенные попадания"].cell(2, 1).value, 2024)
        self.assertEqual(workbook["Повторные прогнозы"].cell(2, 1).value, "Repeat")
        self.assertTrue(any(
            workbook["Нереализованные прогнозы"].cell(row, 4).value == "Never realized"
            for row in range(2, workbook["Нереализованные прогнозы"].max_row + 1)
        ))
        workbook.close()

    def test_metrics_and_delayed_repeated_forecast(self) -> None:
        metrics, comparisons, unexpected = get_forecast_analysis(self.db)
        by_year = {m.year: m for m in metrics}
        self.assertEqual(by_year[2024].predicted_count, 4)
        self.assertEqual(by_year[2024].hits, 1)
        self.assertEqual(by_year[2025].hits, 1)
        self.assertEqual(by_year[2024].unexpected, 49)
        delayed = get_delayed_forecasts(self.db)
        item = next(x for x in delayed if x.title == "Delayed")
        self.assertEqual(item.forecast_year, 2024)
        self.assertEqual(item.first_actual_year, 2025)
        self.assertEqual(item.delay_years, 1)
        self.assertEqual(item.first_actual_position, 1)
        repeated = [x for x in comparisons if x.title == "Repeat"]
        self.assertEqual([x.status for x in repeated], ["DELAYED", "HIT"])

    def test_additional_mentions_are_separate_and_can_be_delayed_hits(self) -> None:
        # A song first listed as a worthy mention in 2024 enters the actual ranking in 2025.
        wb = Workbook()
        ws = wb.active
        ws.title = "2024"
        ws.append(HEADERS)
        for n in range(1, 50):
            ws.append([f"Main Artist {n}", f"Main Track {n}", "English", "USA", 1980])
        ws.append(["Artist A", "Present 2024", "English", "USA", 2000])
        ws.append(["Mention Artist", "Mention delayed", "English", "USA", 2000])
        ws.append(["Mention Artist", "Mention pending", "English", "USA", 2001])
        ws2 = wb.create_sheet("2025")
        ws2.append(HEADERS)
        ws2.append(["Artist D", "Other forecast", "English", "USA", 2002])
        path = self.root / "mentions.xlsx"
        wb.save(path)
        wb.close()

        # Replace one filler song in the actual 2025 Top-50 with the delayed mention.
        actual_book = load_workbook(self.actual)
        actual_2025 = actual_book["2025"]
        actual_2025.cell(row=3, column=1, value="Mention Artist")
        actual_2025.cell(row=3, column=2, value="Mention delayed")
        actual_2025.cell(row=3, column=3, value="English")
        actual_2025.cell(row=3, column=4, value="USA")
        actual_2025.cell(row=3, column=5, value=2000)
        actual_path = self.root / "actual_with_mention.xlsx"
        actual_book.save(actual_path)
        actual_book.close()

        db = self.root / "mentions.db"
        import_excel(actual_path, db)
        import_forecasts(path, db)
        metrics, comparisons, unexpected = get_forecast_analysis(db)
        by_year = {item.year: item for item in metrics}
        self.assertEqual(by_year[2024].predicted_count, 50)
        self.assertEqual(by_year[2024].hits, 1)
        self.assertEqual(by_year[2024].mentions_count, 2)
        self.assertEqual(by_year[2024].mentions_hits, 0)
        self.assertEqual(by_year[2025].mentions_count, 0)
        delayed = get_delayed_forecasts(db)
        delayed_item = next(item for item in delayed if item.title == "Mention delayed")
        self.assertEqual(delayed_item.forecast_type, "MENTION")
        self.assertEqual(delayed_item.forecast_year, 2024)
        self.assertEqual(delayed_item.first_actual_year, 2025)
        self.assertFalse(any(item.title == "Mention delayed" for item in unexpected))
        mention_comparison = next(item for item in comparisons if item.title == "Mention pending")
        self.assertEqual(mention_comparison.forecast_type, "MENTION")
        self.assertEqual(mention_comparison.status, "PENDING")


    def test_mention_becomes_delayed_hit_even_if_promoted_to_main_list(self) -> None:
        actual_book = Workbook()
        for year in (2025, 2026):
            ws = actual_book.active if year == 2025 else actual_book.create_sheet()
            ws.title = str(year)
            ws.append(HEADERS)
            if year == 2026:
                ws.append(["Candidate Artist", "Promoted candidate", "English", "USA", 2000])
            for n in range(1, 50 if year == 2026 else 51):
                ws.append([f"Actual {year} Artist {n}", f"Actual {year} Track {n}", "English", "USA", 1980])
        actual_path = self.root / "actual_2025_2026.xlsx"
        actual_book.save(actual_path)
        actual_book.close()

        forecast_book = Workbook()
        ws = forecast_book.active
        ws.title = "2025"
        ws.append(HEADERS)
        for n in range(1, 51):
            ws.append([f"Forecast Artist {n}", f"Forecast Track {n}", "English", "USA", 1980])
        ws.append(["Candidate Artist", "Promoted candidate", "English", "USA", 2000])
        ws2 = forecast_book.create_sheet("2026")
        ws2.append(HEADERS)
        ws2.append(["Candidate Artist", "Promoted candidate", "English", "USA", 2000])
        forecast_path = self.root / "forecast_2025_2026.xlsx"
        forecast_book.save(forecast_path)
        forecast_book.close()

        db = self.root / "promotion.db"
        import_excel(actual_path, db)
        import_forecasts(forecast_path, db)
        metrics, comparisons, unexpected = get_forecast_analysis(db)
        delayed = get_delayed_forecasts(db)
        candidate_delayed = next(item for item in delayed if item.title == "Promoted candidate")
        self.assertEqual(candidate_delayed.forecast_year, 2025)
        self.assertEqual(candidate_delayed.forecast_type, "MENTION")
        self.assertEqual(candidate_delayed.first_actual_year, 2026)
        candidate_2026 = next(item for item in comparisons if item.title == "Promoted candidate" and item.forecast_year == 2026)
        self.assertEqual(candidate_2026.forecast_type, "MAIN")
        self.assertEqual(candidate_2026.status, "HIT")
        self.assertFalse(any(item.title == "Promoted candidate" for item in unexpected))
        self.assertEqual({item.year: item for item in metrics}[2026].hits, 1)

    def test_attached_workbook_has_50_main_and_8_mentions(self) -> None:
        from src.forecasts import FORECAST_WORKBOOK_PATH
        from openpyxl import load_workbook
        workbook = load_workbook(FORECAST_WORKBOOK_PATH, read_only=True, data_only=True)
        ws = workbook["2025"]
        self.assertEqual(ws.max_row - 1, 58)
        workbook.close()
        from src.forecasts import import_forecasts
        from src.database import get_connection
        import_forecasts(FORECAST_WORKBOOK_PATH, self.db)
        with get_connection(self.db) as connection:
            rows = connection.execute("""SELECT forecast_type,COUNT(*) count,MIN(predicted_position) min_pos,
                MAX(predicted_position) max_pos,COUNT(predicted_position) positioned
                FROM forecast_entries WHERE forecast_year=2025 GROUP BY forecast_type""").fetchall()
        by_type = {row["forecast_type"]: row for row in rows}
        self.assertEqual(by_type["MAIN"]["count"], 50)
        self.assertEqual(by_type["MAIN"]["min_pos"], 1)
        self.assertEqual(by_type["MAIN"]["max_pos"], 50)
        self.assertEqual(by_type["MENTION"]["count"], 8)
        self.assertEqual(by_type["MENTION"]["positioned"], 0)

    def test_legacy_forecast_table_is_migrated(self) -> None:
        import sqlite3
        from src.forecasts import import_forecasts
        from src.database import get_connection
        db = self.root / "legacy.db"
        import_excel(self.actual, db)
        with get_connection(db) as connection:
            connection.execute("DROP TABLE forecast_entries")
            connection.execute("INSERT INTO forecast_years(forecast_year) VALUES (2023)")
            connection.execute("""CREATE TABLE forecast_entries (
                forecast_entry_id INTEGER PRIMARY KEY, forecast_year INTEGER NOT NULL,
                predicted_position INTEGER NOT NULL CHECK (predicted_position > 0),
                title TEXT NOT NULL, release_year INTEGER NOT NULL,
                artists_json TEXT NOT NULL, languages_json TEXT NOT NULL,
                countries_json TEXT NOT NULL, identity_key TEXT NOT NULL,
                UNIQUE (forecast_year,predicted_position), UNIQUE (forecast_year,identity_key),
                FOREIGN KEY (forecast_year) REFERENCES forecast_years(forecast_year) ON DELETE CASCADE
            )""")
            connection.execute("""INSERT INTO forecast_entries VALUES
                (1,2023,1,'Legacy song',2000,'[\"Legacy artist\"]','[]','[]','legacy-key')""")
            connection.commit()
        import_forecasts(self.forecasts, db)
        with get_connection(db) as connection:
            columns = {row["name"] for row in connection.execute("PRAGMA table_info(forecast_entries)")}
            legacy = connection.execute("SELECT forecast_type,predicted_position FROM forecast_entries WHERE forecast_year=2023").fetchone()
        self.assertIn("forecast_type", columns)
        self.assertEqual(legacy["forecast_type"], "MAIN")
        self.assertEqual(legacy["predicted_position"], 1)


if __name__ == "__main__":
    unittest.main()
