"""Тесты расчётного ядра на синтетических данных.

Запуск из папки act-calc-core:  pytest
"""

import shutil
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

from act_calc.calc import check_tolerance, read_control, reconcile, summarize
from act_calc.generate import generate
from act_calc.parse import load_rules, parse_folder

RULES_PATH = Path(__file__).resolve().parent.parent / "config" / "rules.json"


@pytest.fixture(scope="module")
def rules():
    return load_rules(RULES_PATH)


@pytest.fixture(scope="module")
def clean_data(tmp_path_factory):
    out = tmp_path_factory.mktemp("clean")
    generate(out, seed=42)
    return out


@pytest.fixture(scope="module")
def inject_data(tmp_path_factory):
    out = tmp_path_factory.mktemp("inject")
    generate(out, seed=42, inject_mismatch=True)
    return out


def break_act(src, dst):
    """Копирует акт и ломает его: списано 999 в первой строке данных (ячейка E6)."""
    shutil.copy(src, dst)
    wb = load_workbook(dst)
    wb["Акт"]["E6"] = 999
    wb.save(dst)


# --- генератор ---

def test_generate_counts(clean_data):
    assert len(list((clean_data / "acts").glob("*.xlsx"))) == 30
    assert len(pd.read_excel(clean_data / "control_report.xlsx")) == 36


def test_generate_is_deterministic(clean_data, tmp_path):
    generate(tmp_path, seed=42)
    a = pd.read_excel(clean_data / "control_report.xlsx")
    b = pd.read_excel(tmp_path / "control_report.xlsx")
    pd.testing.assert_frame_equal(a, b)


# --- разбор актов ---

def test_parse_clean_acts(clean_data, rules):
    df, errors = parse_folder(clean_data / "acts", rules)
    assert errors == []
    assert df["source"].nunique() == 30
    assert len(df) == 182


def test_parse_catches_written_off_over_produced(clean_data, rules, tmp_path):
    break_act(clean_data / "acts" / "act_W1_2026-11-02.xlsx", tmp_path / "act_W1_2026-11-02.xlsx")
    df, errors = parse_folder(tmp_path, rules)
    assert len(df) == 0
    assert len(errors) == 1
    assert "строка 6" in errors[0]
    assert "999" in errors[0]


def test_bad_act_does_not_stop_others(clean_data, rules, tmp_path):
    break_act(clean_data / "acts" / "act_W1_2026-11-02.xlsx", tmp_path / "act_W1_2026-11-02.xlsx")
    shutil.copy(clean_data / "acts" / "act_W2_2026-11-02.xlsx", tmp_path / "act_W2_2026-11-02.xlsx")
    df, errors = parse_folder(tmp_path, rules)
    assert len(errors) == 1
    assert df["source"].nunique() == 1
    assert len(df) > 0


# --- допуски ---

def make_summary(series, produced, written_off):
    return pd.DataFrame(
        {"workshop": ["М"], "series": [series], "product": ["И"],
         "produced": [produced], "written_off": [written_off]}
    )


def test_tolerance_over_limit(rules):
    out = check_tolerance(make_summary("Серия A", 100, 6), rules)
    assert bool(out.loc[0, "over_limit"]) is True


def test_tolerance_exactly_at_limit_is_ok(rules):
    out = check_tolerance(make_summary("Серия A", 100, 5), rules)
    assert bool(out.loc[0, "over_limit"]) is False


def test_tolerance_unknown_series_raises(rules):
    with pytest.raises(ValueError):
        check_tolerance(make_summary("Серия Z", 100, 1), rules)


# --- сверка ---

def build(data_dir, rules):
    acts, errors = parse_folder(data_dir / "acts", rules)
    assert errors == []
    return summarize(acts), read_control(data_dir / "control_report.xlsx", rules)


def test_reconcile_clean_has_no_discrepancies(clean_data, rules):
    summary, control = build(clean_data, rules)
    recon = reconcile(summary, control, rules)
    assert len(recon) == 36
    assert (recon["status"] == "ok").all()


def test_reconcile_finds_injected_mismatch(inject_data, rules):
    summary, control = build(inject_data, rules)
    recon = reconcile(summary, control, rules)
    bad = recon[recon["status"] != "ok"]
    assert len(bad) == 1
    row = bad.iloc[0]
    assert row["workshop"] == "Мастерская-3"
    assert row["product"] == "Изделие-05"
    assert row["diff_written_off"] == -1
    assert row["status"] == "расхождение"


def test_reconcile_row_missing_in_control(clean_data, rules):
    summary, control = build(clean_data, rules)
    recon = reconcile(summary, control.iloc[1:], rules)
    assert (recon["status"] == "нет в отчёте").sum() == 1