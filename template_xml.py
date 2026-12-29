"""Write detail values into an XLSX package without re-exporting its drawings or styles."""

import posixpath
from datetime import date, time, timedelta
from io import BytesIO
from xml.dom import minidom
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl.utils import column_index_from_string as col
from openpyxl.utils import get_column_letter as letter
from openpyxl.utils.cell import coordinate_from_string, range_boundaries
from openpyxl.utils.datetime import to_ISO8601


def _xml(data):
    if b"<!DOCTYPE" in data.upper():
        raise ValueError("不支持包含 DTD 的模板")
    return minidom.parseString(data)


def _children(node, name):
    return [
        n
        for n in node.childNodes
        if n.nodeType == n.ELEMENT_NODE and n.localName == name
    ]


def _element(parent, name, **attrs):
    tag = f"{parent.prefix}:{name}" if parent.prefix else name
    node = parent.ownerDocument.createElementNS(parent.namespaceURI, tag)
    for k, v in attrs.items():
        node.setAttribute(k, str(v))
    return node


def _serialize(root):
    return root.ownerDocument.toxml(encoding="utf-8")


def _target(part, path):
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), path)).lstrip("/")


def _first_sheet(parts):
    """Remove other sheets and their relationships, never leave their data in the zip."""
    book = "xl/workbook.xml"
    rels = "xl/_rels/workbook.xml.rels"
    root = _xml(parts[book]).documentElement
    links = _xml(parts[rels]).documentElement
    sheets = _children(_children(root, "sheets")[0], "sheet")
    if not sheets:
        raise ValueError("模板没有工作表")
    ids = [
        s.getAttributeNS(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id"
        )
        for s in sheets
    ]
    target = None
    for rel in _children(links, "Relationship"):
        kind = rel.getAttribute("Type").rsplit("/", 1)[-1]
        if kind in (
            "externalLink",
            "pivotCacheDefinition",
            "connections",
            "vbaProject",
        ):
            raise ValueError("模板含外部数据、缓存或宏，请使用无外部数据的空白模板")
        rid = rel.getAttribute("Id")
        if rid == ids[0] and kind == "worksheet":
            target = _target(book, rel.getAttribute("Target"))
        if rid in ids[1:] or kind == "calcChain":
            links.removeChild(rel)
    if not target:
        raise ValueError("请将模板数据工作表移至首位")
    if len(sheets) > 1 or sheets[0].getAttribute("state") in ("hidden", "veryHidden"):
        for s in sheets[1:]:
            s.parentNode.removeChild(s)
        sheets[0].setAttribute("state", "visible")
        for view in root.getElementsByTagNameNS(root.namespaceURI, "workbookView"):
            view.setAttribute("activeTab", "0")
            view.setAttribute("firstSheet", "0")
        for name in root.getElementsByTagNameNS(root.namespaceURI, "definedName"):
            if name.getAttribute("localSheetId") not in ("", "0"):
                name.parentNode.removeChild(name)
        parts[book] = _serialize(root)
    if len(sheets) > 1 or "xl/calcChain.xml" in parts:
        parts[rels] = _serialize(links)
        _prune(parts)
    return target


def _prune(parts):
    # Trace package relationships after deleting worksheet links. Shared assets stay.
    keep = {"[Content_Types].xml"}
    queue = [""]
    while queue:
        part = queue.pop()
        folder, name = posixpath.split(part)
        rels = posixpath.join(folder, "_rels", name + ".rels")
        if rels not in parts:
            continue
        keep.add(rels)
        for rel in _children(_xml(parts[rels]).documentElement, "Relationship"):
            if rel.getAttribute("TargetMode") == "External":
                continue
            path = _target(part, rel.getAttribute("Target"))
            if path not in keep and path in parts:
                keep.add(path)
                queue.append(path)
    for path in set(parts) - keep:
        del parts[path]
    types = _xml(parts["[Content_Types].xml"]).documentElement
    for item in _children(types, "Override"):
        if item.getAttribute("PartName").lstrip("/") not in keep:
            types.removeChild(item)
    parts["[Content_Types].xml"] = _serialize(types)


def _clean_strings(parts, sheet):
    key = "xl/sharedStrings.xml"
    if key not in parts:
        return
    root = _xml(parts[key]).documentElement
    items = _children(root, "si")
    refs = [
        _children(c, "v")[0]
        for c in sheet.getElementsByTagNameNS(sheet.namespaceURI, "c")
        if c.getAttribute("t") == "s"
    ]
    used = sorted({int(v.firstChild.data) for v in refs})
    if used == list(range(len(items))) and root.getAttribute("count") == str(len(refs)):
        return
    mapping = {old: str(new) for new, old in enumerate(used)}
    for v in refs:
        v.firstChild.data = mapping[int(v.firstChild.data)]
    for i, item in enumerate(items):
        if i not in mapping:
            root.removeChild(item)
    root.setAttribute("count", str(len(refs)))
    root.setAttribute("uniqueCount", str(len(used)))
    parts[key] = _serialize(root)


def _set_value(cell, value):
    for child in list(cell.childNodes):
        if child.localName in ("f", "v", "is"):
            cell.removeChild(child)
    if cell.hasAttribute("t"):
        cell.removeAttribute("t")
    if value is None or value == "":
        return
    if isinstance(value, str):
        cell.setAttribute("t", "inlineStr")
        node = _element(cell, "is")
        text = _element(node, "t")
        text.setAttribute("xml:space", "preserve")
        text.appendChild(cell.ownerDocument.createTextNode(value))
        node.appendChild(text)
    else:
        node = _element(cell, "v")
        if isinstance(value, bool):
            cell.setAttribute("t", "b")
            value = int(value)
        elif isinstance(value, (date, time)):
            cell.setAttribute("t", "d")
            value = to_ISO8601(value)
        elif isinstance(value, timedelta):
            value = value.total_seconds() / 86400
        node.appendChild(cell.ownerDocument.createTextNode(str(value)))
    cell.insertBefore(node, cell.firstChild)


class _DetailStyles:
    """Append styles for detail cells without modifying shared template styles."""

    def __init__(self, parts):
        self.root = _xml(parts["xl/styles.xml"]).documentElement
        self.borders = _children(self.root, "borders")[0]
        self.formats = _children(self.root, "cellXfs")[0]
        self.original = _children(self.formats, "xf")
        self.original_borders = _children(self.borders, "border")
        self.border_ids = {}
        self.style_ids = {}

    def _border(self, index):
        if index in self.border_ids:
            return self.border_ids[index]
        border = self.original_borders[index].cloneNode(True)
        changed = False
        order = [
            "start",
            "end",
            "left",
            "right",
            "top",
            "bottom",
            "diagonal",
            "vertical",
            "horizontal",
        ]
        for name in ("left", "right", "top", "bottom"):
            sides = _children(border, name)
            if sides and sides[0].getAttribute("style") not in ("", "none"):
                continue
            side = _element(border, name, style="thin")
            side.appendChild(_element(side, "color", auto=1))
            if sides:
                border.replaceChild(side, sides[0])
            else:
                following = next(
                    (
                        n
                        for n in border.childNodes
                        if n.localName in order[order.index(name) + 1 :]
                    ),
                    None,
                )
                border.insertBefore(side, following)
            changed = True
        result = index
        if changed:
            result = len(_children(self.borders, "border"))
            self.borders.appendChild(border)
            self.borders.setAttribute("count", str(result + 1))
        self.border_ids[index] = result
        return result

    def framed(self, style):
        index = int(style or 0)
        if index not in self.style_ids:
            xf = self.original[index]
            old = int(xf.getAttribute("borderId") or 0)
            new = self._border(old)
            result = index
            if old != new or xf.getAttribute("applyBorder") in ("false", "0"):
                copy = xf.cloneNode(True)
                copy.setAttribute("borderId", str(new))
                copy.setAttribute("applyBorder", "1")
                result = len(_children(self.formats, "xf"))
                self.formats.appendChild(copy)
                self.formats.setAttribute("count", str(result + 1))
            self.style_ids[index] = str(result)
        return self.style_ids[index]

    def save(self, parts):
        if len(self.original) != len(_children(self.formats, "xf")):
            parts["xl/styles.xml"] = _serialize(self.root)


def _write_rows(sheet, rows, start, left, styles):
    data = _children(sheet, "sheetData")[0]
    existing = {int(r.getAttribute("r")): r for r in _children(data, "row")}
    columns = {}
    for block in _children(sheet, "cols"):
        for c in _children(block, "col"):
            if c.hasAttribute("style"):
                for i in range(
                    int(c.getAttribute("min")), int(c.getAttribute("max")) + 1
                ):
                    columns[i] = c.getAttribute("style")
    right = left + len(rows[0]) - 1
    end = start + len(rows) - 1
    if right > 16384 or end > 1048576:
        raise ValueError("数据超出 Excel 行列范围")
    for dim in _children(sheet, "dimension"):
        x, y, x2, y2 = range_boundaries(dim.getAttribute("ref"))
        if left < x or start < y or right > x2 or end > y2:
            dim.setAttribute(
                "ref",
                f"{letter(min(left, x))}{min(start, y)}:{letter(max(right, x2))}{max(end, y2)}",
            )
    sample = existing.get(start)
    first_styles = {}
    for n in sorted(set(existing) | set(range(start, end + 1))):
        if n < start:
            continue
        row = existing.get(n)
        if row is None:
            row = sample.cloneNode(False) if sample else _element(data, "row")
            row.setAttribute("r", str(n))
        cells = {
            col(coordinate_from_string(c.getAttribute("r"))[0]): c
            for c in _children(row, "c")
        }
        for j, c in cells.items():
            if n == start and c.hasAttribute("s"):
                first_styles[j] = c.getAttribute("s")
            if not left <= j <= right and any(
                _children(c, k) for k in ("v", "f", "is")
            ):
                raise ValueError(
                    f"模板 {c.getAttribute('r')} 在明细列之外含数据，请使用空白模板"
                )
            if n > end and left <= j <= right:
                _set_value(c, None)
        if n <= end:
            for j, value in enumerate(rows[n - start], left):
                cell = cells.get(j)
                if cell is None:
                    cell = _element(row, "c", r=f"{letter(j)}{n}")
                    cells[j] = cell
                if not cell.hasAttribute("s"):
                    style = (
                        row.getAttribute("s")
                        if row.getAttribute("customFormat") in ("1", "true")
                        else ""
                    )
                    style = style or columns.get(j, "") or first_styles.get(j, "")
                    if style:
                        cell.setAttribute("s", style)
                cell.setAttribute("s", styles.framed(cell.getAttribute("s")))
                _set_value(cell, value)
            for j in sorted(cells):
                row.appendChild(cells[j])
        data.appendChild(row)


def _load_template(raw, cfg):
    with ZipFile(BytesIO(raw)) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    target = _first_sheet(parts)
    sheet = _xml(parts[target]).documentElement
    if any(
        k.startswith(
            ("xl/comments", "xl/threadedComments", "xl/embeddings/", "xl/pivotCache/")
        )
        for k in parts
    ):
        raise ValueError("模板包含批注、嵌入文件或数据缓存，请先移除以免泄露信息")
    for merged in sheet.getElementsByTagNameNS(sheet.namespaceURI, "mergeCell"):
        if range_boundaries(merged.getAttribute("ref"))[3] >= cfg["write"]:
            raise ValueError("写入区域含合并单元格，请检查模板及起始行。")
    for link in sheet.getElementsByTagNameNS(sheet.namespaceURI, "hyperlink"):
        if range_boundaries(link.getAttribute("ref"))[3] >= cfg["write"]:
            raise ValueError("模板明细区域含旧超链接，请先清除。")
    return parts, target, sheet


def validate(raw, cfg):
    _load_template(raw, cfg)


def render(raw, rows, cfg):
    parts, target, sheet = _load_template(raw, cfg)
    styles = _DetailStyles(parts)
    _write_rows(sheet, rows, cfg["write"], col(cfg["wcol"]), styles)
    styles.save(parts)
    _clean_strings(parts, sheet)
    parts[target] = _serialize(sheet)
    buf = BytesIO()
    with ZipFile(buf, "w", ZIP_DEFLATED) as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    return buf.getvalue()


def verify(raw, result, cfg, rows):
    """Check the serialized package independently of the value writer."""
    from xml.etree import ElementTree as ET

    with ZipFile(BytesIO(raw)) as archive:
        original = {name: archive.read(name) for name in archive.namelist()}
    target = _first_sheet(original)
    with ZipFile(BytesIO(result)) as archive:
        if set(archive.namelist()) != set(original):
            raise ValueError("模板文件结构发生变化")
        for name, blob in original.items():
            if name not in (
                target,
                "xl/sharedStrings.xml",
                "xl/styles.xml",
            ) and blob != archive.read(name):
                raise ValueError(f"模板资源发生变化：{name}")
        actual_styles = archive.read("xl/styles.xml")
        before = ET.fromstring(original[target])
        after = ET.fromstring(archive.read(target))

    def structure(sh):
        return [
            (x.tag, x.attrib, x.text)
            for child in sh
            if child.tag.split("}")[-1] not in ("dimension", "sheetData")
            for x in child.iter()
        ]

    if structure(before) != structure(after):
        raise ValueError("模板列宽、冻结、合并区域或打印设置发生变化")

    def index(sh):
        return {int(r.get("r")): r for r in sh.find("{*}sheetData")}

    old, new = index(before), index(after)
    for n, row in old.items():
        if n not in new or row.attrib != new[n].attrib:
            raise ValueError(f"第 {n} 行模板格式不一致")
    defaults = {}
    for column in before.findall("{*}cols/{*}col"):
        if column.get("style"):
            for j in range(int(column.get("min")), int(column.get("max")) + 1):
                defaults[letter(j)] = column.get("style")
    start = cfg["write"]

    def styles(r):
        return {c.get("r").rstrip("0123456789"): c.get("s") for c in r if c.get("r")}

    first = styles(old.get(start, []))
    framed = _DetailStyles(original)
    left = col(cfg["wcol"])
    detail = [letter(j) for j in range(left, left + len(rows[0]))]
    if any(n not in new for n in range(start, start + len(rows))):
        raise ValueError("明细行缺失")
    for n, row in new.items():
        expected = styles(old.get(n, []))
        actual = styles(row)
        if start <= n < start + len(rows):
            for key in detail:
                inherited = (
                    row.get("s") if row.get("customFormat") in ("1", "true") else None
                )
                base = (
                    expected.get(key)
                    or inherited
                    or defaults.get(key)
                    or first.get(key)
                )
                if actual.get(key) != framed.framed(base):
                    raise ValueError(f"{key}{n} 明细格式或框线不一致")
                expected[key] = actual[key]
        for key in expected.keys() | actual.keys():
            if actual.get(key) != expected.get(key):
                raise ValueError(f"{key}{n} 模板格式不一致")
    framed.save(original)
    if original["xl/styles.xml"] != actual_styles:
        raise ValueError("模板样式或明细框线发生异常变化")
