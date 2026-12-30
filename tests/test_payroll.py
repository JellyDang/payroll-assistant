from copy import deepcopy
from decimal import Decimal
from fractions import Fraction

import pytest
from openpyxl import Workbook

from payroll import DEFAULT, Plan, employees
from workbooks import encode


def test_plan():
    plan = Plan({**DEFAULT, "exceptions": [["A", "Sales", "50"]]})
    weight, pay = plan.calculate("A", " sales ", 2175, 20, 21, -1.5, False, None)
    assert weight == Fraction(1, 2)
    assert pay == {"R": 2175, "S": 21, "T": 2196, "V": Decimal("2194.50")}
    weight, pay = plan.calculate("B", "Sales", 2175, 100, 200, None, True, 10)
    assert weight == Fraction(3, 10)
    assert pay == {"R": 1000, "S": 78, "T": 1078, "V": 1078}
    assert plan.calculate("", "", 1, 1, 1, 0, True, 0)[1]["V"] == 0
    with pytest.raises(ValueError, match="天数"):
        plan.calculate("", "", 10, 10, 10, 0, True, None)


def test_custom_rules():
    cfg = deepcopy(DEFAULT)
    cfg["formulas"]["S"] = ["= (P + Q) ÷ 2", 1]
    cfg["formulas"]["V"] = ["T + U × 2", 2]
    pay = Plan(cfg).calculate("", "", 10.555, -1, -1.1, -2, False, None)[1]
    assert pay == {
        "R": Decimal("10.56"),
        "S": Decimal("-1.1"),
        "T": Decimal("9.46"),
        "V": Decimal("5.46"),
    }
    for bad in ["R", "T+V", "M/0", "M**3", "open(1)", "P.real", "M+", ""]:
        cfg["formulas"]["R"][0] = bad
        with pytest.raises(ValueError, match="R 列"):
            Plan(cfg)
    for values in [
        {"monthly": "101"},
        {"days": "0"},
        {"exceptions": [["A", "x", "20"], ["a", "X", "10"]]},
    ]:
        with pytest.raises(ValueError):
            Plan({**DEFAULT, **values})


def test_batch(tmp_path):
    path = tmp_path / "sample.xlsx"
    book = Workbook()
    s = book.active
    for col, v in zip(
        ["B", "C", "D", "E", "M", "P", "Q", "U", "AA", "AB"],
        ["001", "Test", "A", "B", 2175, 100, 200, 3, "是", 10],
    ):
        s[col + "5"] = v
    path.write_bytes(encode(book, "demo"))
    (row,) = employees(path, "demo", 5)
    assert row[:2] == ("001", "Test")
    assert Plan(DEFAULT).calculate(*row[2:])[1]["V"] == 1081
    s["U5"] = "=1+2"
    path.write_bytes(encode(book))
    with pytest.raises(ValueError, match="U5"):
        employees(path, "", 5)
