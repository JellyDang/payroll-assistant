"""Local salary rules. Formula operands are exact numbers, never executable code."""

import ast
import operator
import re
from copy import deepcopy
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal, InvalidOperation
from fractions import Fraction
from io import BytesIO
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

from workbooks import digest, encode, source, text_value

DEFAULT = {
    "days": "21.75",
    "monthly": "30",
    "exceptions": [],
    "formulas": {
        "R": ["M * 折算系数", 2],
        "S": ["(P * 月权重 + Q * 季权重) * N * 折算系数", 0],
        "T": ["R + S", 2],
        "U": ["底稿调整额", 2],
        "V": ["T + U", 2],
    },
}
TITLES = {
    "R": "基础工资",
    "S": "绩效工资",
    "T": "工资总额",
    "U": "多退少补",
    "V": "应发工资合计",
}
OPS = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: operator.truediv,
}


def number(value, name):
    text = str(value).strip()
    if not re.fullmatch(r"[+-]?[0-9]{1,16}(?:\.[0-9]{1,16})?", text):
        raise ValueError(f"{name}请填写有效数字")
    try:
        return Fraction(Decimal(text))
    except InvalidOperation:
        raise ValueError(f"{name}请填写有效数字") from None


def percentage(value):
    result = number(value, "绩效权重") / 100
    if not 0 <= result <= 1:
        raise ValueError("绩效权重须在 0% 至 100% 之间")
    return result


def rounded(amount, places):
    # Round halves away from zero, including negative adjustments.
    scale = 10**places
    units = int(abs(amount) * scale + Fraction(1, 2))
    return Decimal(-units if amount < 0 else units).scaleb(-places)


def expression(text, allowed):
    text = (
        text.strip()
        .removeprefix("=")
        .strip()
        .replace("−", "-")
        .replace("×", "*")
        .replace("÷", "/")
    )
    if len(text) > 160 or not re.fullmatch(r"[A-Za-z0-9一-鿿.+*/() -]+", text):
        raise ValueError("请输入四则运算公式，最长 160 字")
    try:
        tree = ast.parse(text, mode="eval").body
    except SyntaxError:
        raise ValueError("请检查公式格式及括号") from None

    def build(node):
        if isinstance(node, ast.Name) and node.id in allowed:
            return lambda env: env[node.id]
        if isinstance(node, ast.Constant) and type(node.value) in (int, float):
            val = number(ast.get_source_segment(text, node), "常数")
            return lambda env: val
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
            child = build(node.operand)
            return lambda env: (
                -child(env) if isinstance(node.op, ast.USub) else child(env)
            )
        if isinstance(node, ast.BinOp) and type(node.op) in OPS:
            left, right = build(node.left), build(node.right)
            if (
                isinstance(node.op, ast.Div)
                and not any(isinstance(n, ast.Name) for n in ast.walk(node.right))
                and right({}) == 0
            ):
                raise ValueError("公式的除数不能为零")
            return lambda env: OPS[type(node.op)](left(env), right(env))
        raise ValueError("仅支持数字、四则运算、括号及已定义的前置变量")

    return build(tree)


def org(center, department):
    return tuple(str(part or "").strip().casefold() for part in (center, department))


STAFF = [
    "员工编号",
    "姓名",
    "中心",
    "部门",
    "岗位",
    "入职时间",
    "人员类别",
    "行为是否考核",
    "业绩是否考核",
    "行为不考核周期",
    "业绩不考核周期",
]
HEAD = [
    "标签",
    "工号",
    "姓名",
    "中心",
    "部门",
    "公司",
    "现岗位名称",
    "年薪标准",
    "职级",
    "基础岗位工资",
    "绩效工资",
    "销售奖金/年终奖",
    "基础工资标准",
    "绩效工资标准",
    "月度发放规划金额",
    "行为考核分数",
    "业绩考核分数",
    "基础工资",
    "绩效工资",
    "工资总额",
    "多退少补",
    "应发工资合计",
    "备注",
    *STAFF[6:9],
    "是否当月离职",
]


def upgrade(cfg):
    cfg = deepcopy(cfg)
    if "plans" not in cfg:
        groups = {}
        for center, dept, w in cfg.pop("exceptions", []):
            groups.setdefault(str(w), []).append([center, dept])
        cfg["plans"] = [[cfg.pop("monthly"), []], *[[k, v] for k, v in groups.items()]]
        old = "(P*月权重+Q*季权重)*折算系数"
        if cfg["formulas"]["S"][0].replace(" ", "").lstrip("=") == old:
            cfg["formulas"]["S"][0] = DEFAULT["formulas"]["S"][0]
    if "U" not in cfg["formulas"]:
        for col in "RST":
            cfg["formulas"][col][0] = re.sub(
                r"\bU\b", "底稿调整额", cfg["formulas"][col][0]
            )
        cfg["formulas"]["U"] = DEFAULT["formulas"]["U"].copy()
    return cfg


def weights(plans):
    result = {}
    for w, orgs in plans[1:]:
        if not orgs:
            raise ValueError("请填写适用组织")
        for center, dept in orgs:
            key = org(center, dept)
            if not all(key) or key in result:
                raise ValueError("中心、部门必须填写且组合不能重复")
            result[key] = percentage(w)
    return result


def display(v):
    return v.strftime("%Y-%m-%d") if isinstance(v, date) else text_value(v)


def period(value):
    pattern = r"(\d{4})[年./-](\d{1,2})月?"
    match = re.fullmatch(
        pattern + r"(?:[-—至~～]" + pattern + ")?", value.replace(" ", "")
    )
    if match:
        y, m, y2, m2 = match.groups()
        first, last = (int(y), int(m)), (int(y2 or y), int(m2 or m))
        if first <= last and 1 <= first[1] <= 12 and 1 <= last[1] <= 12:
            return first, last
    raise ValueError("不考核周期请填写起止月份，例如 2027.1-2027.3")


def validate_staff(record):
    if not record[0]:
        raise ValueError("请填写员工编号")
    for i in (7, 8):
        if record[i] not in ("是", "否"):
            raise ValueError(f"{STAFF[i]}请填写是或否")
        if record[i] == "否" or record[i + 2]:
            period(record[i + 2])


def staff_template():
    book = Workbook()
    sheet = book.active
    sheet.title = "特殊考核人员"
    sheet.append(STAFF)
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="17223E")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.fill = PatternFill("solid", fgColor="9AB6DF")
        dim = sheet.column_dimensions[cell.column_letter]
        dim.width = max(16, len(cell.value) * 2 + 8)
        dim.number_format = "@"
    sheet.row_dimensions[1].height = 26
    sheet.auto_filter.ref = "A1:K1"
    sheet.freeze_panes = "A2"
    flags = DataValidation(type="list", formula1='"是,否"', showErrorMessage=True)
    sheet.add_data_validation(flags)
    flags.add("H2:I1048576")
    return encode(book)


def staff_header(value):
    name = re.sub(r"[\s\u200b\ufeff*＊：:]+", "", value)
    if name in ("工号", "员工工号"):
        return "员工编号"
    for kind in ("行为", "业绩"):
        if name.startswith(kind + "是否考核") or name == kind + "是否参与考核":
            return kind + "是否考核"
        if name in (
            kind + "不参与周期",
            kind + "不参与考核周期",
            kind + "不考核期间",
            kind + "不参与期间",
        ):
            return kind + "不考核周期"
    return name


def import_staff(data):
    book = load_workbook(BytesIO(data), read_only=True, data_only=True)
    try:
        records = {}
        columns = None
        missing = set(STAFF)
        for i, row in enumerate(book.worksheets[0].values, 1):
            values = list(map(display, row))
            if columns is None:
                names = [staff_header(v) for v in values]
                if len(set(STAFF) - set(names)) < len(missing):
                    missing = set(STAFF) - set(names)
                if all(k in names for k in STAFF):
                    columns = [names.index(k) for k in STAFF]
                continue
            record = [values[j] if j < len(values) else "" for j in columns]
            if not any(record):
                continue
            try:
                validate_staff(record)
                if record[0] in records:
                    raise ValueError("员工编号重复")
            except ValueError as e:
                raise ValueError(f"第 {i} 行：{e}") from None
            records[record[0]] = record
        if columns is None:
            raise ValueError("缺少表头：" + "、".join(k for k in STAFF if k in missing))
        if not records:
            raise ValueError("没有可导入的人员")
        return records
    finally:
        book.close()


@dataclass
class Employee:
    values: list
    leave_date: str = ""
    days: str = ""
    defaults: set = field(default_factory=set)

    adjustment: object = field(init=False)

    def __post_init__(self):
        self.adjustment = self.values[20]

    def edit(self, j, value):
        self.defaults.discard(j)
        self.values[j] = value

    def assess(self, record, month, headers):
        v = self.values
        for j in self.defaults:
            v[j] = None
        self.defaults.clear()
        v[23:26] = [""] * 3
        warnings = []
        if record:
            for j in range(23, 26):
                key = staff_header(headers[j])
                v[j] = record[STAFF.index(key) if key in STAFF else j - 17]
            for i, name in enumerate(("行为", "业绩")):
                if record[7 + i] == "否":
                    start, end = period(record[9 + i])
                    if start <= tuple(map(int, month.split("-"))) <= end:
                        if not display(v[15 + i]):
                            self.defaults.add(15 + i)
                            v[15 + i] = 100
                        if number(v[15 + i], name + "分数") != 100:
                            warnings.append(name + "免考，应为 100 分")
        return warnings

    def compute(self, plan):
        v = self.values
        return plan.calculate(
            v[3],
            v[4],
            v[12],
            v[13],
            v[15],
            v[16],
            self.adjustment,
            bool(self.leave_date),
            self.days,
        )


class Plan:
    def __init__(self, cfg):
        self.days = number(cfg["days"], "月计薪天数")
        if not 0 < self.days <= 31:
            raise ValueError("月计薪天数须大于 0 且不超过 31")
        cfg = upgrade(cfg)
        self.default = percentage(cfg["plans"][0][0])
        self.weights = weights(cfg["plans"])
        allowed = {
            "M",
            "N",
            "P",
            "Q",
            "底稿调整额",
            "月权重",
            "季权重",
            "折算系数",
            "工作天数",
            "计薪天数",
        }
        self.steps = {}
        for col in TITLES:
            formula, places = cfg["formulas"][col]
            try:
                self.steps[col] = (expression(formula, allowed), places)
            except ValueError as e:
                raise ValueError(f"{col} 列：{e}") from None
            allowed.add(col)

    def calculate(self, center, department, m, n, p, q, u, leaving, days):
        monthly = self.weights.get(org(center, department), self.default)
        worked = number(days, "离职员工实际工作天数") if leaving else self.days
        if not 0 <= worked <= 31:
            raise ValueError("工作天数须在 0 至 31 之间")
        env = {
            k: number(v, k + " 列")
            for k, v in zip("MNPQU", (m, n, p, q, 0 if u is None or u == "" else u))
        }
        # Scores are displayed and exported in points, used as ratios in formulas.
        env["P"] /= 100
        env["Q"] /= 100
        env.update(
            底稿调整额=env.pop("U"),
            月权重=monthly,
            季权重=1 - monthly,
            工作天数=worked,
            计薪天数=self.days,
            折算系数=worked / self.days,
        )
        result = {}
        for col, (calc, places) in self.steps.items():
            try:
                value = calc(env)
            except ZeroDivisionError:
                raise ValueError(f"{col} 列公式的除数不能为零") from None
            if abs(value) >= 10**16:
                raise ValueError(f"{col} 列金额超出范围")
            result[col] = rounded(value, places)
            env[col] = Fraction(result[col])
        return monthly, result


def employees(path, password, start):
    return read_rows(source(path, password), start)[0]


def payroll_headers(sheet, start):
    # Non-standard detail starts may leave only one heading row.
    top = [""] * 27
    labels = HEAD.copy()
    if start > 4:
        top = [display(sheet.cell(3, j).value) for j in range(1, 28)]
        for span in sheet.merged_cells.ranges:
            if span.min_row == 3 and span.max_col > span.min_col and span.min_col <= 27:
                for j in range(span.min_col, min(27, span.max_col)):
                    top[j] = top[span.min_col - 1]
    if start > 1:
        for j in range(27):
            value = display(sheet.cell(min(4, start - 1), j + 1).value)
            if value:
                labels[j] = value
            elif top[j]:
                labels[j] = top[j]
                top[j] = ""
    return labels, top


def next_result(folder, month, previous=None):
    prefix = f"{month}-销售组织薪酬-V"
    pattern = re.compile(re.escape(prefix) + r"(\d+)\.xlsx", re.IGNORECASE)
    last = (previous or {}).get("version", 0)
    for entry in folder.iterdir():
        match = pattern.fullmatch(entry.name)
        if match:
            last = max(last, int(match[1]))
    return folder / f"{prefix}{last + 1}.xlsx", last + 1


def read_rows(data, start):
    book = load_workbook(BytesIO(data), data_only=True)
    formulas = load_workbook(BytesIO(data), read_only=True)
    try:
        sheet = book.worksheets[0]
        if sheet.max_row >= 6 and sheet["D6"].value == "数据源及核算公式":
            raise ValueError("这是核算说明模板，请选择有员工明细的工资表")
        if sheet.max_row < start:
            raise ValueError("未找到员工明细")
        rows = []
        positions = []
        codes = set()
        headers, groups = payroll_headers(sheet, start)

        raw = formulas.worksheets[0].iter_rows(
            min_row=start, max_row=sheet.max_row, max_col=27
        )
        cached = sheet.iter_rows(min_row=start, max_col=27, values_only=True)
        for i, (row, original) in enumerate(zip(cached, raw, strict=True), start):
            for j in (*range(17), 20):
                c = original[j]
                if c.data_type == "f" and row[j] is None:
                    raise ValueError(
                        f"{c.coordinate} 公式缺少结果，请先在 Excel 中重算并保存"
                    )
                if c.data_type == "e" or row[j] in (
                    "#N/A",
                    "#VALUE!",
                    "#REF!",
                    "#DIV/0!",
                    "#NUM!",
                    "#NAME?",
                    "#NULL!",
                ):
                    raise ValueError(f"第 {i} 行有错误值，请检查工资表")
            if not any(v is not None for v in (*row[1:17], row[20])):
                continue
            code = text_value(row[1])
            if not code or code in codes:
                raise ValueError(f"第 {i} 行员工编号为空或重复")
            codes.add(code)
            positions.append(i)
            rows.append(
                Employee(
                    [
                        *row[:17],
                        None,
                        None,
                        None,
                        row[20] or 0,
                        None,
                        "",
                        "",
                        "",
                        "",
                        "否",
                    ]
                )
            )
        if not rows:
            raise ValueError("未找到员工明细")
        return rows, positions, headers, groups
    finally:
        book.close()
        formulas.close()


def save_result(path, password, start, snapshot, inputs, amounts, target):
    data, positions = snapshot
    if source(path, password) != data:
        raise ValueError("工资表已变更，请重新读取")
    book = load_workbook(BytesIO(data), data_only=True)
    sheet = book.worksheets[0]
    formulas = load_workbook(BytesIO(data), read_only=True)
    try:
        for cells in formulas.worksheets[0].iter_rows(min_row=start):
            for ref in cells:
                if (
                    ref.data_type == "f"
                    and ref.column not in (18, 19, 20, 22, 23, 24, 25, 26, 27)
                    and sheet[ref.coordinate].value is None
                ):
                    raise ValueError(
                        f"{ref.coordinate} 公式缺少结果，请在 Excel 中重算并保存后重新读取"
                    )
    finally:
        formulas.close()
    for other in list(book):
        if other != sheet:
            book.remove(other)
    sheet.sheet_state = "visible"
    # Write the calculated values at their original rows, including after blank lines.
    for row, employee, result in zip(positions, inputs, amounts, strict=True):
        for col, amount in result.items():
            sheet[f"{col}{row}"] = amount
        for j in (15, 16):
            sheet.cell(row, j + 1).value = Decimal(str(employee.values[j]))
            sheet.cell(row, j + 1).number_format = "0.00"
        for j in range(22, 27):
            cell = sheet.cell(row, j + 1)
            cell.value = employee.values[j]
            cell.data_type = "s"
        sheet[f"AA{row}"].comment = (
            Comment(
                f"离职日期 {employee.leave_date}，工作天数 {employee.days}", "薪酬助手"
            )
            if employee.leave_date
            else None
        )
    blob = encode(book, password)
    # Reserve a new name exclusively so a concurrent confirmation cannot overwrite it.
    with NamedTemporaryFile(dir=target.parent, suffix=".tmp", delete=False) as f:
        tmp = Path(f.name)
    try:
        tmp.write_bytes(blob)
        target.touch(exist_ok=False)
        try:
            tmp.replace(target)
        except OSError:
            target.unlink(missing_ok=True)
            raise
    finally:
        tmp.unlink(missing_ok=True)
    return {"path": str(target), "sha": digest(blob), "start": start}
