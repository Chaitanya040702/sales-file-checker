import sys
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from check_sales_file import check_numbers_as_text, load, run_checks, write_report


def test_example_file_finds_every_planted_error(tmp_path):
    df = load(ROOT / "examples/small_shop_orders.csv")
    found = run_checks(df, "Price", "Qty", "Total")
    rows = {name: list(df.index[mask] + 2) for name, _, mask in found}  # Excel row numbers
    assert rows == {"Duplicate rows": [7], "Missing values": [9], "Inconsistent names": [4],
                    "Total is off by a fixed factor": [5], "Total doesn't match": [8]}
    write_report(df, found, tmp_path / "r.xlsx")
    assert len(pd.read_excel(tmp_path / "r.xlsx", sheet_name="Rows to check")) == 5


def test_clean_file_reports_nothing(tmp_path):
    df = pd.DataFrame({"City": ["Delhi"] * 3, "P": [1.5, 2, 0], "Q": [2, 3, 4], "T": [3.0, 6, 0]})
    assert run_checks(df, "P", "Q", "T") == []
    write_report(df, [], tmp_path / "r.xlsx")


def test_numbers_stored_as_text():
    df = pd.DataFrame({"T": ["₹1,200", 300, 450], "Name": ["a", "b", "7"]})
    found = check_numbers_as_text(df)
    assert len(found) == 1 and list(found[0][2]) == [True, False, False]
