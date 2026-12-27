import csv
from pathlib import Path
from openpyxl import load_workbook
import pytest

from recipe import RecipeError, run_recipe

PAIR_DIR = Path(__file__).resolve().parent / "fixtures" / "pair"
RECIPE_PATH = Path(__file__).resolve().parent.parent / "recipe" / "synthetic_pair.json"

BASE_MAP = [
    ("4000", "Sales Revenue", "revenue"),
    ("5000", "Cloud Hosting", "cogs"),
    ("6000", "Software Subscriptions", "opex"),
    ("6100", "Recruitment Charges", "opex"),
]


def _write_mapping(path, rows):
    with path.open("w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["account", "pl_line", "type"])
        w.writerows(rows)


def _norm_lines(path):
    return path.read_text(encoding="utf-8").strip().splitlines()


def test_june_matches_expected_exactly(tmp_path):
    mapping = tmp_path / "mapping.csv"
    _write_mapping(mapping, BASE_MAP)
    out = tmp_path / "actuals.csv"

    run_recipe(PAIR_DIR / "june_export.xlsx", RECIPE_PATH, mapping, out)
    assert _norm_lines(out) == _norm_lines(PAIR_DIR / "june_expected.csv")


def test_july_stops_on_unmapped_6200(tmp_path):
    mapping = tmp_path / "mapping.csv"
    _write_mapping(mapping, BASE_MAP)
    out = tmp_path / "actuals.csv"

    with pytest.raises(RecipeError) as exc:
        run_recipe(PAIR_DIR / "july_export.xlsx", RECIPE_PATH, mapping, out)
    assert "6200" in str(exc.value)
    assert not out.exists()


def test_july_matches_after_6200_mapped(tmp_path):
    mapping = tmp_path / "mapping.csv"
    _write_mapping(mapping, BASE_MAP + [("6200", "Travel", "opex")])
    out = tmp_path / "actuals.csv"

    run_recipe(PAIR_DIR / "july_export.xlsx", RECIPE_PATH, mapping, out)
    assert _norm_lines(out) == _norm_lines(PAIR_DIR / "july_expected.csv")


def test_changed_grand_total_rejected(tmp_path):
    bad_xlsx = tmp_path / "june_bad_gt.xlsx"
    wb = load_workbook(PAIR_DIR / "june_export.xlsx")
    ws = wb["Ledger"]
    # Row 19 col 5 is Grand Total Debit ('1,20,000.00') -> bump by 1.00
    ws.cell(19, 5, "1,20,001.00")
    wb.save(bad_xlsx)

    mapping = tmp_path / "mapping.csv"
    _write_mapping(mapping, BASE_MAP)
    out = tmp_path / "actuals.csv"

    with pytest.raises(RecipeError) as exc:
        run_recipe(bad_xlsx, RECIPE_PATH, mapping, out)
    msg = str(exc.value).lower()
    assert "grand total" in msg
    assert "120001" in msg or "1,20,001" in msg
    assert "120000" in msg or "1,20,000" in msg
    assert not out.exists()
