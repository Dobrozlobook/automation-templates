"""Генератор синтетических Excel-актов и контрольного отчёта.

Все данные выдуманные: мастерские, изделия и количества не относятся
ни к какому реальному заказчику. Фиксированный seed даёт одинаковые данные
при каждом запуске, поэтому тесты воспроизводимы.

Запуск (из папки act-calc-core):
    python src/act_calc/generate.py --out data --seed 42
"""

import argparse
import random
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import Workbook

WORKSHOPS = {"W1": "Мастерская-1", "W2": "Мастерская-2", "W3": "Мастерская-3"}

# 12 выдуманных изделий в трёх сериях
PRODUCTS = (
    [(f"Изделие-{i:02d}", "Серия A") for i in range(1, 5)]
    + [(f"Изделие-{i:02d}", "Серия B") for i in range(5, 9)]
    + [(f"Изделие-{i:02d}", "Серия C") for i in range(9, 13)]
)

UNIT = "шт"
HEADERS = ["Изделие", "Серия", "Ед.", "Выпущено", "Списано"]
FIRST_ROW = 6  # строка, с которой начинается таблица в акте


def make_act(path, workshop_name, day, rows):
    """Записывает один акт в Excel-файл.

    Шапка: название, мастерская, дата. Ниже таблица: изделие, серия, единица,
    выпущено, списано.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Акт"
    ws["A1"] = "Акт выпуска и списания"
    ws["A2"] = "Мастерская:"
    ws["B2"] = workshop_name
    ws["A3"] = "Дата:"
    ws["B3"] = day
    ws["B3"].number_format = "YYYY-MM-DD"
    for col, title in enumerate(HEADERS, start=1):
        ws.cell(row=FIRST_ROW - 1, column=col, value=title)
    for offset, (product, series, produced, written_off) in enumerate(rows):
        r = FIRST_ROW + offset
        ws.cell(row=r, column=1, value=product)
        ws.cell(row=r, column=2, value=series)
        ws.cell(row=r, column=3, value=UNIT)
        ws.cell(row=r, column=4, value=produced)
        ws.cell(row=r, column=5, value=written_off)
    wb.save(path)


def generate(out_dir, seed=42, days=10, start=date(2026, 11, 2), inject_mismatch=False):
    """Создаёт акты и контрольный отчёт. Возвращает краткую сводку (словарь)."""
    rng = random.Random(seed)
    out = Path(out_dir)
    acts_dir = out / "acts"
    acts_dir.mkdir(parents=True, exist_ok=True)

    totals = defaultdict(lambda: [0, 0])  # (мастерская, изделие) -> [выпущено, списано]
    acts_count = 0

    for day_index in range(days):
        day = start + timedelta(days=day_index)
        for code, workshop_name in WORKSHOPS.items():
            chosen = rng.sample(PRODUCTS, k=rng.randint(5, 8))
            rows = []
            for product, series in chosen:
                produced = rng.randint(20, 120)
                written_off = rng.randint(0, max(1, produced // 12))
                rows.append((product, series, produced, written_off))
                totals[(workshop_name, product)][0] += produced
                totals[(workshop_name, product)][1] += written_off
            make_act(acts_dir / f"act_{code}_{day.isoformat()}.xlsx", workshop_name, day, rows)
            acts_count += 1

    control = pd.DataFrame(
        [(w, p, v[0], v[1]) for (w, p), v in sorted(totals.items())],
        columns=["Мастерская", "Изделие", "Выпущено", "Списано"],
    )

    injected = None
    if inject_mismatch:
        idx = rng.randrange(len(control))
        control.loc[idx, "Списано"] += 1
        injected = (control.loc[idx, "Мастерская"], control.loc[idx, "Изделие"])

    control_path = out / "control_report.xlsx"
    control.to_excel(control_path, index=False)

    return {
        "acts": acts_count,
        "control_rows": len(control),
        "control_path": str(control_path),
        "injected": injected,
    }


def main():
    parser = argparse.ArgumentParser(description="Генератор синтетических актов")
    parser.add_argument("--out", default="data", help="папка для результата")
    parser.add_argument("--seed", type=int, default=42, help="seed для повторяемости")
    parser.add_argument("--days", type=int, default=10, help="сколько дней актов")
    parser.add_argument(
        "--inject-mismatch",
        action="store_true",
        help="внести одно расхождение в контрольный отчёт (для проверки сверки)",
    )
    args = parser.parse_args()

    summary = generate(args.out, seed=args.seed, days=args.days, inject_mismatch=args.inject_mismatch)
    print(f"Создано актов: {summary['acts']}")
    print(f"Контрольный отчёт: {summary['control_path']} (строк: {summary['control_rows']})")
    if summary["injected"]:
        print(f"Внесено расхождение: {summary['injected'][0]}, {summary['injected'][1]}")


if __name__ == "__main__":
    main()