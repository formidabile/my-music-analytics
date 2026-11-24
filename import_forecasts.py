"""Отдельное обновление прогнозов и отчёта без повторного импорта рейтингов."""
from src.forecasts import import_forecasts
from src.forecast_report import generate_forecast_report


def main() -> int:
    try:
        count = import_forecasts()
        report_path = generate_forecast_report()
    except (OSError, ValueError) as exc:
        print(f"Ошибка обновления прогнозов: {exc}")
        return 1
    print(f"Импортировано прогнозных записей: {count}.")
    print(f"Отчёт по прогнозам обновлён: {report_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
