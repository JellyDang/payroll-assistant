"""Offline Excel processing. Never start Excel or write the decrypted source to disk."""

import os
import re
import tempfile
from collections import defaultdict
from copy import copy
from dataclasses import dataclass
from hashlib import sha256
from io import BytesIO
from pathlib import Path

import msoffcrypto
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Side
from openpyxl.utils import column_index_from_string as col
from openpyxl.utils import get_column_letter as letter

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
    if not password:
        return buf.getvalue()
    buf.seek(0)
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


@dataclass
class Group:
    org: str
    parts: tuple
    rows: list
    name: str


def read_groups(cfg, password, template_password):
    raw = source(cfg["input"], password)
    temp = source(cfg["template"], template_password, template=True)
    wb = load_workbook(BytesIO(raw), data_only=True)
    ws = wb.worksheets[0]
    start = cfg["start"]
    first = col(cfg["first"])
    last = col(cfg["last"]) if cfg["last"] else ws.max_column
    end = cfg["end"] or ws.max_row
    keys = [col(k) for k in GROUP_COLUMNS]
    if min(keys) < first or max(keys) > ws.max_column:
        raise ValueError("请检查原表的 D 列（中心）、E 列（部门）和明细起始列。")
    if last < first or last > ws.max_column or end < start or end > 1048576:
        raise ValueError("请检查数据起止行、列")
    formulas = load_workbook(BytesIO(raw), read_only=True, data_only=False)[ws.title]
    groups = defaultdict(list)
    for i, refs in enumerate(
        formulas.iter_rows(
            min_row=start, max_row=end, min_col=first, max_col=max([last, *keys])
        ),
        start,
    ):
        vals = [ws.cell(i, j) for j in range(first, max(last, *keys) + 1)]
        for cell, ref in zip(vals, refs):
            if cell.column > last and cell.column not in keys:
                continue
            if cell.data_type == "e" or (ref.data_type == "f" and cell.value is None):
                raise ValueError(
                    f"{cell.coordinate} 存在错误或公式没有缓存结果，请在 Excel 中重算并保存。"
                )
        data = [c.value for c in vals[: last - first + 1]]
        if not any(v is not None and str(v).strip() for v in data):
            continue
        parts = tuple(
            str(ws.cell(i, j).value).strip() if ws.cell(i, j).value is not None else ""
            for j in keys
        )
        if not parts[0]:
            raise ValueError(f"第 {i} 行缺少中心（D 列），请检查原表或设置结束行。")
        groups[parts].append(data)
    if not groups:
        raise ValueError(f"从 {cfg['first']}{start} 开始未发现工资明细，请检查原表。")
    out = []
    names = set()
    orgs = set()
    for parts, rows in groups.items():
        org = cfg["sep"].join(p for p in parts if p)
        variables = months(cfg["month"]) | {"组织名称": org}
        for j, (key, value) in enumerate(zip(GROUP_COLUMNS, parts), 1):
            variables.update({key: value, f"字段{j}": value})
        variables.update({"中心": parts[0], "部门": parts[1]})
        name = filename(cfg["pattern"], variables)
        if name.casefold() in names or org.casefold() in orgs:
            raise ValueError(f"多个分组共用同一组织名或文件名，请调整规则（{name}）。")
        names.add(name.casefold())
        orgs.add(org.casefold())
        out.append(Group(org, parts, rows, name))
    # Validate the template before starting any output.
    template(temp, cfg)
    return out, temp


def template(raw, cfg):
    wb = load_workbook(BytesIO(raw), keep_links=False)
    ws = wb.worksheets[0]
    for other in list(wb):
        if other != ws:
            wb.remove(other)
    ws.sheet_state = "visible"
    start = cfg["write"]
    if any(r.max_row >= start for r in ws.merged_cells.ranges):
        raise ValueError("写入区域含合并单元格，请检查模板及起始行。")
    for row in ws.iter_rows(min_row=start):
        for c in row:
            c.value = None
            c.comment = None
            c.hyperlink = None
    return wb, ws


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
    wb, ws = template(raw, cfg)
    start = cfg["write"]
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for i, row in enumerate(group.rows, start):
        for j, value in enumerate(row, col(cfg["wcol"])):
            c = ws.cell(i, j)
            if i > start and not c.has_style:
                c._style = copy(ws.cell(start, j)._style)
            c.value = value
            if isinstance(value, str):
                c.data_type = "s"
            if cfg["borders"]:
                c.border = border
    result = encode(wb, password)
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
    indexes = [col(cfg["wcol"]) - 1 + col(k) - col(cfg["first"]) for k in GROUP_COLUMNS]
    count = 0
    for row in book.active.iter_rows(min_row=cfg["write"], values_only=True):
        if all(v is None for v in row):
            continue
        if not indexes or min(indexes) < 0 or max(indexes) >= len(row):
            raise ValueError("请检查中心、部门列和拆分页的写入位置")
        parts = [str(row[i]).strip() for i in indexes if row[i] is not None]
        if cfg["sep"].join(x for x in parts if x) != org:
            raise ValueError("附件明细组织与收件组织不一致")
        count += 1
    if not count:
        raise ValueError("附件没有明细")
