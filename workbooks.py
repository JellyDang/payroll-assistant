"""Offline Excel processing. Never start Excel or write the decrypted source to disk."""

import os
import re
import tempfile
from collections import defaultdict
from dataclasses import dataclass
from functools import lru_cache
from hashlib import sha256
from io import BytesIO
from pathlib import Path

import msoffcrypto
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string as col
from openpyxl.utils import get_column_letter as letter

import template_xml

DEFAULT_PATTERN = "{年月}-销售组织薪酬-{组织名称}.xlsx"


def digest(data):
    return sha256(data).hexdigest()


def filename(pattern, values):
    def replace(m):
        if m[1] not in values:
            raise ValueError(f"未知变量 {{{m[1]}}}")
        return str(values[m[1]])

    name = re.sub(r"\{([^{}]+)\}", replace, pattern.strip()).strip()
    if not name.lower().endswith(".xlsx"):
        name += ".xlsx"
    if (
        re.search(r'[\\/:*?"<>|\x00-\x1f{}]', name)
        or name.startswith((".", "~$"))
        or re.match(r"(?i)^(con|prn|aux|nul|com\d|lpt\d)\.", name)
        or len(name.encode()) > 255
    ):
        raise ValueError(f"请检查文件名中的特殊字符或长度（{name}）")
    return name


def months(month):
    year, n = map(int, re.fullmatch(r"(\d{4})年(\d{1,2})月", month).groups())
    return {
        "年月": month,
        "年份": str(year),
        "月份": str(n),
        "月度绩效月份": f"{year - int(n == 1)}年{(n - 2) % 12 + 1}月",
        "季度绩效周期": f"{year - int(n <= 3)}年第{((n - 1) // 3 - 1) % 4 + 1}季度",
    }


class TemplatePasswordRequired(ValueError):
    pass


def plain(blob, password="", *, template=False):
    if blob.startswith(b"PK"):
        return blob
    try:
        doc = msoffcrypto.OfficeFile(BytesIO(blob))
        if template and password is None and doc.is_encrypted():
            raise TemplatePasswordRequired("请输入工资表模板的打开密码")
        doc.load_key(password=password, verify_password=True)
        stream = BytesIO()
        doc.decrypt(stream)
        return stream.getvalue()
    except TemplatePasswordRequired:
        raise
    except Exception as exc:
        if template and isinstance(exc, msoffcrypto.exceptions.InvalidKeyError):
            raise TemplatePasswordRequired("模板密码错误，请重新输入") from None
        raise ValueError("无法解密，请确认是 .xlsx 文件并检查打开密码。") from exc


def encode(book, password=""):
    buf = BytesIO()
    book.save(buf)
    return encrypt(buf.getvalue(), password)


def encrypt(data, password):
    if not password:
        return data
    buf = BytesIO(data)
    out = BytesIO()
    msoffcrypto.OfficeFile(buf).encrypt(password, out)
    result = out.getvalue()
    if plain(result, password) != buf.getvalue():
        raise ValueError("加密后回读校验失败")
    return result


def source(path, password, *, template=False):
    if not Path(path).is_file():
        raise ValueError("请选择已有的工资表和模板")
    return plain(Path(path).read_bytes(), password, template=template)


GROUP_COLUMNS = ("D", "E")


def default_rule(cfg):
    return {
        "name": "按中心和部门",
        "sep": cfg.get("sep", "-"),
        "cases": [
            {
                "all_rows": True,
                "columns": list(GROUP_COLUMNS),
                "pattern": cfg.get("pattern") or DEFAULT_PATTERN,
            }
        ],
    }


def active_rule(cfg):
    if not cfg.get("rules"):
        return default_rule(cfg)
    for rule in cfg["rules"]:
        if rule["name"] == cfg.get("selected_rule"):
            return rule
    raise ValueError("请选择有效的拆分规则")


def parse_columns(text):
    keys = re.split(r"[,，、+\s]+", text.strip().upper())
    if not all(re.fullmatch("[A-Z]{1,3}", k) and col(k) <= 16384 for k in keys):
        raise ValueError("拆分列请填写 A 至 XFD 的列号，多列用逗号分隔")
    if len(keys) != len(set(keys)):
        raise ValueError("拆分列不能重复")
    return keys


@lru_cache(maxsize=256)
def condition_values(text):
    values = tuple(
        dict.fromkeys(v.strip() for v in re.split("[,，]", text) if v.strip())
    )
    if not values:
        raise ValueError("请填写至少一个指定值，如 8,9")
    return values


def rule_variables(rule, branch, parts, month):
    values = months(month) | {
        "规则名称": rule["name"],
        "组织名称": rule["sep"].join(p for p in parts if p),
    }
    if branch.get("when"):
        values[branch["when"]] = ",".join(condition_values(branch["value"]))
    for i, (key, value) in enumerate(zip(branch["columns"], parts), 1):
        values.update({key: value, f"字段{i}": value})
    for key, title in (("D", "中心"), ("E", "部门")):
        if key in values:
            values[title] = values[key]
    return values


def migrate_rule(rule):
    migrated = rule.copy()
    columns = migrated.pop("columns", None)
    inherited = migrated.pop("pattern", None)
    cases = [c.copy() for c in rule["cases"]]
    if columns and not cases:
        cases.append(
            {
                "columns": columns,
                "all_rows": True,
                "pattern": inherited or DEFAULT_PATTERN,
            }
        )
    for case in cases:
        if inherited and not case.get("pattern"):
            case["pattern"] = inherited
        if (
            len(cases) == 1
            and case.get("when") == case.get("value") == ""
            and (inherited or columns)
        ):
            case.pop("when")
            case.pop("value")
            case["all_rows"] = True
    migrated["cases"] = cases
    return migrated


def rule_columns(rule):
    cases = rule["cases"]
    if not cases:
        raise ValueError("请至少设置一条执行方式")
    keys = set()
    for n, case in enumerate(cases, 1):
        if not case.get("pattern", "").strip():
            raise ValueError(f"方式 {n} 请填写命名规则")
        if not case["columns"]:
            raise ValueError("请填写执行方式的拆分列")
        keys.update(case["columns"])
        if case.get("all_rows"):
            if len(cases) > 1:
                raise ValueError("多条执行方式均需填写判断列和指定值")
        elif case.get("when", "").strip() and case.get("value", "").strip():
            condition_values(case["value"])
            keys.add(case["when"])
        else:
            raise ValueError("请为每条执行方式填写判断列和指定值")
    return keys


def route(rule, values, i):
    matches = [
        n
        for n, c in enumerate(rule["cases"], 1)
        if c.get("all_rows") or values[c["when"]] in condition_values(c["value"])
    ]
    if not matches:
        raise ValueError(
            f"第 {i} 行未匹配任何执行方式，请在高级设置中补充条件后重新预览。"
        )
    index = matches[0]
    branch = rule["cases"][index - 1]
    parts = tuple(values[k] for k in branch["columns"])
    if not parts[0]:
        raise ValueError(
            f"第 {i} 行缺少拆分列 {branch['columns'][0]} 的值，请检查原表或设置结束行。"
        )
    return index, parts, len(matches) > 1


def text_value(value):
    return "" if value is None else str(value).strip()


@dataclass
class Group:
    org: str
    parts: tuple
    rows: list
    name: str
    branch: int = 1
    overlaps: int = 0


def read_groups(cfg, password, template_password):
    groups, temp, _ = read_preview(cfg, password, template_password)
    return groups, temp


def read_preview(cfg, password, template_password):
    raw = source(cfg["input"], password)
    temp = source(cfg["template"], template_password, template=True)
    wb = load_workbook(BytesIO(raw), data_only=True)
    ws = wb.worksheets[0]
    start = cfg["start"]
    first = col(cfg["first"])
    last = col(cfg["last"]) if cfg["last"] else ws.max_column
    end = cfg["end"] or ws.max_row
    rule = active_rule(cfg)
    indexes = {key: col(key) for key in rule_columns(rule)}
    keys = set(indexes.values())
    if max(keys) > ws.max_column:
        raise ValueError(
            f"判断列或拆分列 {letter(max(keys))} 超出原表末列 {letter(ws.max_column)}。"
        )
    # Rule inputs can lie outside the detail range copied to the template.
    left, right = min(first, *keys), max(last, *keys)
    employee = (cfg.get("employee") or "B").strip().upper()
    case = rule["cases"][0]
    roster = None
    if (
        len(rule["cases"]) == 1
        and not case.get("all_rows")
        and case.get("when") == employee
    ):
        roster = set(condition_values(case["value"]))
    skipped = 0
    if last < first or last > ws.max_column or end < start or end > 1048576:
        raise ValueError("请检查数据起止行、列")
    formulas = load_workbook(BytesIO(raw), read_only=True, data_only=False)[ws.title]
    groups = defaultdict(list)
    overlaps = defaultdict(int)
    for i, refs in enumerate(
        formulas.iter_rows(min_row=start, max_row=end, min_col=left, max_col=right),
        start,
    ):

        def checked_value(j, i=i, refs=refs):
            cell = ws.cell(i, j)
            ref = refs[j - left]
            if cell.data_type == "e" or (ref.data_type == "f" and cell.value is None):
                raise ValueError(
                    f"{cell.coordinate} 存在错误或公式没有缓存结果，请在 Excel 中重算并保存。"
                )
            return cell.value

        if roster is not None:
            code = text_value(checked_value(indexes[employee]))
            if code and code not in roster:
                skipped += 1
                continue
        data = [checked_value(j) for j in range(first, last + 1)]
        if not any(text_value(v) for v in data):
            continue
        values = {
            k: text_value(data[j - first] if first <= j <= last else checked_value(j))
            for k, j in indexes.items()
        }
        branch, parts, overlap = route(rule, values, i)
        groups[branch, parts].append(data)
        overlaps[branch, parts] += overlap
    if not groups and skipped:
        raise ValueError(f"没有匹配指定工号的明细，请检查 {employee} 列和工号名单。")
    if not groups:
        raise ValueError(f"从 {cfg['first']}{start} 开始未发现工资明细，请检查原表。")
    out = []
    names = set()
    orgs = set()
    for (index, parts), rows in groups.items():
        branch = rule["cases"][index - 1]
        variables = rule_variables(rule, branch, parts, cfg["month"])
        org = variables["组织名称"]
        name = filename(branch["pattern"], variables)
        if name.casefold() in names or org.casefold() in orgs:
            raise ValueError(
                f"多个分组共用同一组织名或文件名，请调整拆分列或命名规则（{name}）。"
            )
        names.add(name.casefold())
        orgs.add(org.casefold())
        out.append(Group(org, parts, rows, name, index, overlaps[index, parts]))
    # Validate the template before starting any output.
    template_xml.validate(temp, cfg)
    return out, temp, skipped


def write_group(group, raw, cfg, password):
    if not cfg["dest"]:
        raise ValueError("请选择输出目录")
    folder = Path(cfg["dest"]).expanduser().resolve()
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / group.name
    if path.resolve() in {Path(cfg[k]).resolve() for k in ("input", "template")}:
        raise ValueError("输出文件不能覆盖原始工资表或模板")
    if path.exists():
        if cfg["policy"] == "跳过":
            return "已跳过"
        if cfg["policy"] == "自动重命名":
            n = 2
            while path.exists():
                path = folder / f"{Path(group.name).stem} ({n}).xlsx"
                n += 1
    data = template_xml.render(raw, group.rows, cfg)
    template_xml.verify(raw, data, cfg, group.rows)
    result = encrypt(data, password)
    with tempfile.NamedTemporaryFile(dir=folder, delete=False) as tmp:
        tmp_path = Path(tmp.name)
        tmp.write(result)
    try:
        if cfg["policy"] == "覆盖":
            os.replace(tmp_path, path)
        else:
            os.link(tmp_path, path)
    finally:
        tmp_path.unlink(missing_ok=True)
    return str(path)


def import_contacts(path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = book.worksheets[0].iter_rows(max_col=3, values_only=True)
        header = [str(v or "").strip() for v in next(rows, ())]
        if (
            len(header) < 2
            or header[0] not in ("组织", "组织名称")
            or header[1] != "收件人"
            or (len(header) > 2 and header[2] not in ("", "抄送人", "抄送"))
        ):
            raise ValueError("首行请依次填写组织名称、收件人、抄送人")
        return [
            [str(x).strip() if x is not None else "" for x in r]
            for r in rows
            if any(str(x or "").strip() for x in r)
        ]
    finally:
        book.close()


def export_contacts(path, rows):
    book = Workbook()
    sheet = book.active
    sheet.append(["组织", "收件人", "抄送人"])
    for r in rows:
        sheet.append(r[:3])
        for c in sheet[sheet.max_row]:
            c.data_type = "s"
    for k in "ABC":
        sheet.column_dimensions[k].width = 36
    book.save(path)


def pay_columns(cfg):
    return tuple(
        cfg.get(k, default).strip().upper()
        for k, default in (("performance_pay", "S"), ("monthly_pay", "V"))
    )


def amount_totals(rows, first, columns):
    from decimal import Decimal, InvalidOperation

    sums = dict.fromkeys(filter(None, columns), Decimal(0))
    indexes = {key: col(key) - first for key in sums}
    for key, index in indexes.items():
        if not 0 <= index < len(rows[0]):
            raise ValueError(f"核对列 {key} 不在明细范围，请调整高级设置")
    for row in rows:
        for key, index in indexes.items():
            value = row[index]
            if value in (None, "", "-", "—"):
                continue
            try:
                sums[key] += Decimal(str(value))
            except InvalidOperation as exc:
                raise ValueError(f"{key} 列包含非数字金额") from exc
    return sums


def pay_totals(rows, cfg):
    columns = pay_columns(cfg)
    sums = amount_totals(rows, col(cfg["first"]), columns)
    return tuple(sums.get(key) for key in columns)


def metrics(rows, cfg, seen=None):
    first = col(cfg["first"])
    employee = cfg.get("employee", "B").strip().upper()
    if employee:
        index = col(employee) - first
        if not 0 <= index < len(rows[0]):
            raise ValueError(f"核对列 {employee} 不在明细范围，请调整高级设置")
        seen = set() if seen is None else seen
        for row in rows:
            code = str(row[index] or "").strip().casefold()
            if not code or code in seen:
                raise ValueError(f"{employee} 列工号为空或重复，请核对工号列")
            seen.add(code)
    amounts = [
        x.strip().upper()
        for x in cfg.get("amounts", "V").replace("，", ",").split(",")
        if x.strip()
    ]
    sums = amount_totals(rows, first, [*amounts, *pay_columns(cfg)])
    return f"{len(rows)} 人" + "".join(f" · {k} 合计 {v:.2f}" for k, v in sums.items())


def audit(path, group, cfg, password):
    blob = Path(path).read_bytes()
    if password and blob.startswith(b"PK"):
        raise ValueError("文件未加密")
    book = load_workbook(BytesIO(plain(blob, password)))
    if len(book.worksheets) != 1:
        raise ValueError("输出包含多余工作表")
    rows = []
    start = col(cfg["wcol"]) - 1
    width = len(group.rows[0])
    for r in book.active.iter_rows(min_row=cfg["write"], values_only=True):
        if any(x is not None for x in r[:start] + r[start + width :]):
            raise ValueError("写入区域外存在额外数据")
        rows.append(
            list(r[start : start + width]) + [None] * max(0, start + width - len(r))
        )
    while rows and all(x is None for x in rows[-1]):
        rows.pop()
    if len(rows) != len(group.rows):
        raise ValueError("回读人数与原表不一致")
    for i, (expected, actual) in enumerate(zip(group.rows, rows), cfg["write"]):
        for j, (a, b) in enumerate(zip(expected, actual), start + 1):
            if a != b and not (a == "" and b is None):
                raise ValueError(f"回读 {letter(j)}{i} 与原表不一致")
    summary = metrics(rows, cfg)
    if summary != metrics(group.rows, cfg):
        raise ValueError("金额合计不一致")
    return digest(blob), summary


def check_external(blob, path, org, month, cfg, password):
    if not password:
        raise ValueError("外部附件请在邮件内容 → 变量设置填写附件密码")
    if month not in Path(path).name:
        raise ValueError("外部附件文件名需包含工资月份，如 2026年12月")
    book = load_workbook(BytesIO(plain(blob, password)))
    if len(book.worksheets) != 1:
        raise ValueError("外部附件必须只有一个工作表")
    rule = active_rule(cfg)
    indexes = {
        k: col(cfg["wcol"]) - 1 + col(k) - col(cfg["first"]) for k in rule_columns(rule)
    }
    identity = None
    count = 0
    for row in book.active.iter_rows(min_row=cfg["write"], values_only=True):
        if all(v is None for v in row):
            continue
        if min(indexes.values()) < col(cfg["wcol"]) - 1 or max(indexes.values()) >= len(
            row
        ):
            raise ValueError("附件缺少判断列或拆分列，请检查拆分规则和模板写入位置")
        values = {k: text_value(row[j]) for k, j in indexes.items()}
        index, parts, _ = route(rule, values, cfg["write"] + count)
        if identity is None:
            identity = (index, parts)
        if identity != (index, parts) or rule["sep"].join(x for x in parts if x) != org:
            raise ValueError("附件明细组织与收件组织不一致")
        count += 1
    if not count:
        raise ValueError("附件没有明细")
