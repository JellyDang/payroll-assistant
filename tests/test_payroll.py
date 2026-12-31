from copy import deepcopy
from decimal import Decimal
from fractions import Fraction

import pytest
from openpyxl import Workbook

from payroll import DEFAULT, Plan, employees
from workbooks import encode


def test_plan():
    plan = Plan({**DEFAULT, "exceptions": [["A", "Sales", "50"]]})
    weight, pay = plan.calculate("A", " sales ", 2175, 100, 20, 21, -1.5, False, None)
    assert weight == Fraction(1, 2)
    assert pay == {"R": 2175, "S": 21, "T": 2196, "U": -1.5, "V": Decimal("2194.50")}
    weight, pay = plan.calculate("B", "Sales", 2175, 100, 100, 200, None, True, 10)
    assert weight == Fraction(3, 10)
    assert pay == {"R": 1000, "S": 78, "T": 1078, "U": 0, "V": 1078}
    assert plan.calculate("", "", 1, 1, 1, 1, 0, True, 0)[1]["V"] == 0
    with pytest.raises(ValueError, match="天数"):
        plan.calculate("", "", 10, 10, 10, 10, 0, True, None)


def test_custom_rules():
    cfg = deepcopy(DEFAULT)
    cfg["formulas"]["S"] = ["= (P + Q) ÷ 2", 1]
    cfg["formulas"]["V"] = ["T + U × 2", 2]
    pay = Plan(cfg).calculate("", "", 10.555, 3000, -100, -110, -2, False, None)[1]
    assert pay == {
        "R": Decimal("10.56"),
        "S": Decimal("-1.1"),
        "T": Decimal("9.46"),
        "U": -2,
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
        ["B", "C", "D", "E", "M", "N", "P", "Q", "U", "AA", "AB"],
        ["001", "Test", "A", "B", 2175, 100, 100, 200, 3, "是", 10],
    ):
        s[col + "5"] = v
    path.write_bytes(encode(book, "demo"))
    (row,) = employees(path, "demo", 5)
    assert row.values[1:3] == ["001", "Test"]
    assert row.values[26] == "否"
    assert row.compute(Plan(DEFAULT))[1]["V"] == 2348
    s["U5"] = "=1+2"
    path.write_bytes(encode(book))
    with pytest.raises(ValueError, match="U5"):
        employees(path, "", 5)


def test_period_and_plans():
    from payroll import HEAD, Employee, period, upgrade

    cfg = upgrade({**DEFAULT, "exceptions": [["A", "a", "50"], ["A", "b", "50"]]})
    assert cfg["plans"] == [["30", []], ["50", [["A", "a"], ["A", "b"]]]]
    plan = Plan(cfg)
    for dept, s in [("b", 2700), ("c", 2580)]:
        assert (
            plan.calculate("A", dept, 1000, 3000, 100, 80, 0, False, None)[1]["S"] == s
        )
    record = ["01"] + [""] * 5 + ["新人", "否", "否", "2027.1-2027.3", "2026.12-2027.1"]
    emp = Employee([None] * 27)
    emp.edit(15, 80)
    assert len(emp.assess(record, "2027-01", HEAD)) == 1
    assert emp.values[16] == 100
    assert emp.assess(record, "2027-03", HEAD)
    assert emp.values[16] is None
    assert not emp.assess(record, "2027-04", HEAD)
    for bad in ("2027.4-2027.3", "2027.0", "2027.13", ""):
        with pytest.raises(ValueError):
            period(bad)


def test_staff_template_and_long_exemptions():
    from io import BytesIO

    from openpyxl import load_workbook

    from payroll import HEAD, STAFF, Employee, import_staff, staff_template

    book = load_workbook(BytesIO(staff_template()))
    sheet = book.active
    assert [c.value for c in sheet[1]] == STAFF
    sheet["I1"] = "业绩是否考核\n考核"
    sheet["J1"] = "行为不参与期间"
    sheet.append(
        [
            1,
            "张三",
            "中心",
            "部门",
            "岗位",
            "2021.07.09",
            "内勤",
            "否",
            "否",
            "2026.1-9999.12",
            "2026.1-2026.12",
        ]
    )
    person = import_staff(encode(book))["1"]
    emp = Employee([None] * 27)
    for month, defaults in [
        ("2025-12", set()),
        ("2026-01", {15, 16}),
        ("2026-12", {15, 16}),
        ("2027-01", {15}),
        ("9999-12", {15}),
    ]:
        assert not emp.assess(person, month, HEAD)
        assert emp.defaults == defaults
        for j in (15, 16):
            assert emp.values[j] == (100 if j in defaults else None)


def test_version_sequence(tmp_path):
    from payroll import next_result

    for v in [2, 10, 4]:
        (tmp_path / f"202612-销售组织薪酬-V{v}.xlsx").touch()
    assert next_result(tmp_path, "202612")[1] == 11
    assert next_result(tmp_path, "202612", {"version": 12})[1] == 13
    assert next_result(tmp_path, "202701")[1] == 1


def test_chinese_preview_headers():
    from payroll import HEAD, payroll_headers

    sheet = Workbook().active
    labels, _ = payroll_headers(sheet, 5)
    assert labels == HEAD
    assert labels[5:12] == [
        "公司",
        "现岗位名称",
        "年薪标准",
        "职级",
        "基础岗位工资",
        "绩效工资",
        "销售奖金/年终奖",
    ]
    assert labels[14] == "月度发放规划金额"
    sheet["I3"] = "2026年职级"
    assert payroll_headers(sheet, 5)[0][8] == "2026年职级"
