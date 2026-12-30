"""Local salary rules. Formula operands are exact numbers, never executable code."""

import ast
import operator
import re
from decimal import Decimal, InvalidOperation
from fractions import Fraction
from io import BytesIO

from openpyxl import load_workbook

from workbooks import source, text_value

DEFAULT = {
    "days": "21.75",
    "monthly": "30",
    "exceptions": [],
    "formulas": {
        "R": ["M * 折算系数", 2],
        "S": ["(P * 月权重 + Q * 季权重) * 折算系数", 0],
        "T": ["R + S", 2],
        "V": ["T + U", 2],
    },
}
TITLES = {"R": "基础工资", "S": "绩效工资", "T": "工资总额", "V": "应发工资合计"}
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


class Plan:
    def __init__(self, cfg):
        self.days = number(cfg["days"], "月计薪天数")
        if not 0 < self.days <= 31:
            raise ValueError("月计薪天数须大于 0 且不超过 31")
        self.default = percentage(cfg["monthly"])
        self.weights = {}
        for center, department, monthly in cfg["exceptions"]:
            key = org(center, department)
            if not all(key) or key in self.weights:
                raise ValueError("中心、部门必须填写且组合不能重复")
            self.weights[key] = percentage(monthly)
        allowed = {
            "M",
            "P",
            "Q",
            "U",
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

    def calculate(self, center, department, m, p, q, u, leaving, days):
        monthly = self.weights.get(org(center, department), self.default)
        worked = number(days, "离职员工实际工作天数") if leaving else self.days
        if not 0 <= worked <= 31:
            raise ValueError("工作天数须在 0 至 31 之间")
        env = {
            k: number(v, k + " 列")
            for k, v in zip("MPQU", (m, p, q, 0 if u is None or u == "" else u))
        }
        env.update(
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
    data = source(path, password)
    book = load_workbook(BytesIO(data), read_only=True, data_only=True)
    formulas = load_workbook(BytesIO(data), read_only=True)
    try:
        sheet = book.worksheets[0]
        header = next(
            sheet.iter_rows(min_row=6, max_row=6, max_col=4, values_only=True), ()
        )
        if header and header[-1] == "数据源及核算公式":
            raise ValueError("这是核算说明模板，请选择有员工明细的工资表")
        rows = []
        seen = set()
        raw = formulas.worksheets[0].iter_rows(min_row=start, max_col=28)
        cached = sheet.iter_rows(min_row=start, max_col=28, values_only=True)
        for i, (row, original) in enumerate(zip(cached, raw, strict=True), start):
            for j in (1, 3, 4, 12, 15, 16, 20, 26, 27):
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
            if not any(v is not None for v in row[1:]):
                continue
            code = text_value(row[1])
            if not code or code in seen:
                raise ValueError(f"第 {i} 行员工编号为空或重复")
            seen.add(code)
            flag = text_value(row[26])
            if flag not in ("", "否", "是"):
                raise ValueError(f"第 {i} 行 AA 列请填是或否")
            rows.append(
                (
                    code,
                    row[2],
                    row[3],
                    row[4],
                    row[12],
                    row[15],
                    row[16],
                    row[20],
                    flag == "是",
                    row[27],
                )
            )
        if not rows:
            raise ValueError("未找到员工明细")
        return rows
    finally:
        book.close()
        formulas.close()
