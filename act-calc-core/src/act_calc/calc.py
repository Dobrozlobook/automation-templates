"""Расчётное ядро: итоги по актам, проверка допусков, сверка с контрольным отчётом.

Запуск (из папки act-calc-core):
    $env:PYTHONPATH = "src"
    python -m act_calc.calc --acts data/acts --control data/control_report.xlsx --rules config/rules.json
"""

import argparse
from pathlib import Path

import pandas as pd

from act_calc.parse import load_rules, parse_folder

KEYS = ["workshop", "product"]


def summarize(df):
    """Итоги по каждой паре (мастерская, изделие): сумма выпущенного и списанного."""
    return (
        df.groupby(["workshop", "series", "product"], as_index=False)[["produced", "written_off"]]
        .sum()
        .sort_values(["workshop", "product"])
        .reset_index(drop=True)
    )


def check_tolerance(summary, rules):
    """Добавляет долю списания и флаг превышения допуска серии."""
    limits = rules["tolerance"]["max_write_off_share"]
    unknown = sorted(set(summary["series"]) - set(limits))
    if unknown:
        raise ValueError(f"в правилах нет допуска для серий: {unknown}")
    out = summary.copy()
    out["write_off_share"] = (out["written_off"] / out["produced"]).round(4)
    out["limit"] = out["series"].map(limits)
    out["over_limit"] = out["write_off_share"] > out["limit"]
    return out


def read_control(path, rules):
    """Читает контрольный отчёт и приводит названия колонок к внутренним."""
    cols = rules["control_report"]["columns"]
    raw = pd.read_excel(path)
    missing = [v for v in cols.values() if v not in raw.columns]
    if missing:
        raise ValueError(f"в контрольном отчёте нет колонок: {missing}")
    rename = {v: k for k, v in cols.items()}
    return raw.rename(columns=rename)[list(cols)]


def reconcile(summary, control, rules):
    """Сверка расчёта с контрольным отчётом по каждой паре (мастерская, изделие).

    Статусы: ok, расхождение, нет в отчёте, нет в актах.
    """
    tol = rules["reconciliation"]["abs_tolerance"]
    merged = summary.merge(
        control,
        on=KEYS,
        how="outer",
        suffixes=("_calc", "_control"),
        indicator=True,
    )
    merged["diff_produced"] = merged["produced_calc"] - merged["produced_control"]
    merged["diff_written_off"] = merged["written_off_calc"] - merged["written_off_control"]

    def status(row):
        if row["_merge"] == "left_only":
            return "нет в отчёте"
        if row["_merge"] == "right_only":
            return "нет в актах"
        if abs(row["diff_produced"]) > tol or abs(row["diff_written_off"]) > tol:
            return "расхождение"
        return "ok"

    merged["status"] = merged.apply(status, axis=1)
    cols = KEYS + [
        "produced_calc", "produced_control", "diff_produced",
        "written_off_calc", "written_off_control", "diff_written_off",
        "status",
    ]
    return merged[cols].sort_values(KEYS).reset_index(drop=True)


def run(acts_dir, control_path, rules_path, out_path=None):
    """Весь расчёт целиком. Возвращает словарь с таблицами и ошибками разбора."""
    rules = load_rules(rules_path)
    acts, errors = parse_folder(acts_dir, rules)
    summary = summarize(acts)
    tolerance = check_tolerance(summary, rules)
    control = read_control(control_path, rules)
    recon = reconcile(summary, control, rules)
    result = {"summary": tolerance, "reconciliation": recon, "errors": errors}
    if out_path:
        Path(out_path).parent.mkdir(parents=True, exist_ok=True)
        with pd.ExcelWriter(out_path) as writer:
            tolerance.to_excel(writer, sheet_name="Итоги", index=False)
            recon.to_excel(writer, sheet_name="Сверка", index=False)
            pd.DataFrame({"Ошибки формата": errors}).to_excel(writer, sheet_name="Ошибки", index=False)
    return result


def main():
    parser = argparse.ArgumentParser(description="Расчётное ядро по актам")
    parser.add_argument("--acts", default="data/acts")
    parser.add_argument("--control", default="data/control_report.xlsx")
    parser.add_argument("--rules", default="config/rules.json")
    parser.add_argument("--out", default="data/result.xlsx")
    args = parser.parse_args()

    res = run(args.acts, args.control, args.rules, args.out)
    summary, recon = res["summary"], res["reconciliation"]
    print(f"Пар «мастерская-изделие»: {len(summary)}")
    print(f"Превышений допуска списания: {int(summary['over_limit'].sum())}")
    print(f"Ошибок формата актов: {len(res['errors'])}")
    bad = recon[recon["status"] != "ok"]
    print(f"Сверка с контрольным отчётом: расхождений {len(bad)} из {len(recon)}")
    if len(bad):
        print(bad.to_string(index=False))
    print(f"Результат записан: {args.out}")


if __name__ == "__main__":
    main()