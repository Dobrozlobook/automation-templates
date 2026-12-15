"""Разбор Excel-актов в единую таблицу pandas.

Формат акта и допустимые значения берутся из config/rules.json,
в коде нет «зашитых» названий колонок.

Запуск (из папки act-calc-core):
    $env:PYTHONPATH = "src"
    python -m act_calc.parse --acts data/acts --rules config/rules.json
"""

import argparse
import json
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

COLUMNS = ["workshop", "date", "product", "series", "unit", "produced", "written_off", "source"]


class ActFormatError(Exception):
    """Акт не соответствует ожидаемому формату."""


def load_rules(path):
    """Читает правила из JSON-файла."""
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def _to_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        try:
            return date.fromisoformat(value.strip())
        except ValueError:
            pass
    raise ActFormatError(f"дата не распознана: {value!r}")


def _to_count(value, name, row):
    """Целое неотрицательное число или ошибка с номером строки."""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ActFormatError(f"строка {row}: «{name}» не число: {value!r}")
    if value != int(value) or value < 0:
        raise ActFormatError(f"строка {row}: «{name}» должно быть целым и не меньше 0: {value!r}")
    return int(value)


def parse_act(path, rules):
    """Читает один акт. Возвращает список строк (словарей). При ошибке формата
    бросает ActFormatError."""
    cfg = rules["act"]
    cols = cfg["columns"]
    wb = load_workbook(path, data_only=True)
    if cfg["sheet"] not in wb.sheetnames:
        raise ActFormatError(f"нет листа «{cfg['sheet']}»")
    ws = wb[cfg["sheet"]]

    workshop = ws[cfg["workshop_cell"]].value
    if not workshop:
        raise ActFormatError(f"пустая ячейка мастерской {cfg['workshop_cell']}")
    day = _to_date(ws[cfg["date_cell"]].value)

    header_row = cfg["table_header_row"]
    expected = [cols[k] for k in ("product", "series", "unit", "produced", "written_off")]
    actual = [ws.cell(row=header_row, column=i).value for i in range(1, 6)]
    if actual != expected:
        raise ActFormatError(f"заголовок таблицы {actual} не совпадает с ожидаемым {expected}")

    rows = []
    r = header_row + 1
    while ws.cell(row=r, column=1).value not in (None, ""):
        product, series, unit, produced, written_off = (
            ws.cell(row=r, column=i).value for i in range(1, 6)
        )
        if unit != cfg["unit"]:
            raise ActFormatError(f"строка {r}: единица {unit!r}, ожидается {cfg['unit']!r}")
        produced = _to_count(produced, cols["produced"], r)
        written_off = _to_count(written_off, cols["written_off"], r)
        if written_off > produced:
            raise ActFormatError(f"строка {r}: списано {written_off} больше выпущенного {produced}")
        rows.append(
            {
                "workshop": workshop,
                "date": day,
                "product": product,
                "series": series,
                "unit": unit,
                "produced": produced,
                "written_off": written_off,
                "source": Path(path).name,
            }
        )
        r += 1
    if not rows:
        raise ActFormatError("в акте нет строк с изделиями")
    return rows


def parse_folder(acts_dir, rules):
    """Читает все акты папки. Возвращает (таблица, список ошибок).

    Один плохой акт не останавливает разбор остальных: его ошибка попадает
    в список, а правильные акты читаются дальше.
    """
    all_rows, errors = [], []
    for path in sorted(Path(acts_dir).glob("*.xlsx")):
        try:
            all_rows.extend(parse_act(path, rules))
        except ActFormatError as e:
            errors.append(f"{path.name}: {e}")
    return pd.DataFrame(all_rows, columns=COLUMNS), errors


def main():
    parser = argparse.ArgumentParser(description="Разбор Excel-актов")
    parser.add_argument("--acts", default="data/acts", help="папка с актами")
    parser.add_argument("--rules", default="config/rules.json", help="файл правил")
    args = parser.parse_args()

    rules = load_rules(args.rules)
    df, errors = parse_folder(args.acts, rules)
    print(f"Прочитано строк: {len(df)}, актов: {df['source'].nunique()}")
    if errors:
        print(f"Ошибок формата: {len(errors)}")
        for e in errors:
            print("  -", e)
    else:
        print("Ошибок формата нет")
    if len(df):
        print()
        print(df.groupby("workshop")[["produced", "written_off"]].sum())


if __name__ == "__main__":
    main()