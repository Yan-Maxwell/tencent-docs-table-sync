"""只读解析 Excel 中配置的工作表及列范围。"""
import copy
import hashlib
import io
import json
import os
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from mcp_wire import ProbeError

S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
NS = {"s": S[1:-1]}
DEFAULT_FONT = {"bold": False, "italic": False, "underline": "none", "strike_through": False,
                "font_color": "FF000000", "font_name": "等线", "font_size": 12}

def digest(value):
    return hashlib.sha256(json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode()).hexdigest()

def label(key):
    row, col = key
    letters = ""
    col += 1
    while col:
        col, rem = divmod(col - 1, 26)
        letters = chr(65 + rem) + letters
    return letters + str(row + 1)

def coordinate(ref):
    match = re.fullmatch(r"\$?([A-Z]+)\$?([1-9][0-9]*)", ref)
    if not match:
        raise ProbeError("无效的单元格地址：" + ref)
    col = 0
    for char in match.group(1):
        col = col * 26 + ord(char) - 64
    return int(match.group(2)) - 1, col - 1

def rectangle(ref):
    if "$" in ref and "!" not in ref and not ref.startswith("$"):
        ref = ref.split("$", 1)[-1]
    ref = ref.split("!")[-1]
    left, _, right = ref.partition(":")
    r1, c1 = coordinate(left)
    r2, c2 = coordinate(right or left)
    return r1, c1, r2, c2

def text(cell):
    if not cell:
        return ""
    kind = cell.get("value_type", "").upper()
    if kind == "RICH_STRING":
        return "".join(x.get("text", "") for x in cell.get("rich_string", []))
    if kind in ("STRING", "TIME_STRING", "ERROR"):
        return cell.get("string_value", "")
    if kind == "NUMBER":
        return str(cell.get("number_value", ""))
    if kind == "BOOL":
        return str(cell.get("bool_value", False))
    return ""

def content(cell):
    if not cell:
        return ("EMPTY", "")
    if cell.get("formula"):
        formula = cell["formula"]
        return ("FORMULA", formula if formula.startswith("=") else "=" + formula)
    kind = cell.get("value_type", "").upper()
    if kind in ("STRING", "RICH_STRING", "TIME_STRING"):
        value = text(cell)
        return ("STRING", value) if value else ("EMPTY", "")
    if kind == "NUMBER":
        return ("NUMBER", cell.get("number_value", 0))
    if kind == "BOOL":
        return ("BOOL", cell.get("bool_value", False))
    if kind == "ERROR":
        return ("ERROR", cell.get("string_value", ""))
    return ("EMPTY", "")

def serialize_cells(cells):
    return [dict(v, row=k[0], col=k[1]) for k, v in sorted(cells.items())]

def style_rectangles(styles):
    """把相邻、同样式的单元格合并成互不重叠的矩形。"""
    by_row = {}
    for (row, col), style in styles.items():
        by_row.setdefault(row, []).append((col, style))
    active, finished = {}, []
    for row in sorted(by_row):
        spans = []
        items = sorted(by_row[row])
        start = end = None
        previous = None
        for col, style in items:
            token = digest(style)
            if previous is not None and col == end + 1 and token == previous[0]:
                end = col
            else:
                if previous is not None:
                    spans.append((start, end, previous))
                start = end = col
                previous = (token, style)
        if previous is not None:
            spans.append((start, end, previous))
        new_active = {}
        for first, last, (token, style) in spans:
            key = (first, last, token)
            old = active.pop(key, None)
            if old and old["end_row"] == row - 1:
                old["end_row"] = row
                new_active[key] = old
            else:
                if old:
                    finished.append(old)
                new_active[key] = dict(style, start_row=row, end_row=row, start_col=first, end_col=last)
        finished.extend(active.values())
        active = new_active
    finished.extend(active.values())
    return sorted(finished, key=lambda x: (x["start_row"], x["start_col"]))

def source_signature(info):
    return info.st_dev, info.st_ino, info.st_mtime_ns, info.st_ctime_ns, info.st_size


def fill_changes(before, after, rows, columns):
    return {key: after.get(key, "FFFFFF") for key in before.keys() | after.keys()
            if key[0] < rows and key[1] < columns and before.get(key) != after.get(key)}


def worksheet_part(archive, sheet_name):
    workbook = ET.fromstring(archive.read("xl/workbook.xml"))
    matches = [sheet for sheet in workbook.find(S + "sheets") if sheet.get("name") == sheet_name]
    if len(matches) != 1:
        raise ProbeError("Excel 文件中找不到唯一的工作表：" + sheet_name)
    rid = matches[0].get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
    rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    target = next(item.get("Target") for item in rels if item.get("Id") == rid)
    return target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)


class Model:
    def __init__(self, path, config, *, validate_header=True):
        self.path = Path(path)
        self.config = config
        with self.path.open("rb") as source:
            signature = source_signature(os.fstat(source.fileno()))
            raw = source.read()
            if signature != source_signature(os.fstat(source.fileno())):
                raise OSError("读取时检测到 Excel 正在保存，请稍候重试。")
        self.raw = raw
        self.sha256 = hashlib.sha256(raw).hexdigest()
        self.source_signature = signature
        self.columns = config["columns"]
        self.fill_columns = config.get("row_fill_columns", self.columns)
        self.row_fills = {}
        self.header_row = config["header_row"]
        self.sheet_name = config["source_sheet"]
        self.font_map = config.get("font_map", {})
        with zipfile.ZipFile(io.BytesIO(raw)) as archive:
            part = worksheet_part(archive, self.sheet_name)
            shared = list(ET.fromstring(archive.read("xl/sharedStrings.xml"))) if "xl/sharedStrings.xml" in archive.namelist() else []
            style_root = ET.fromstring(archive.read("xl/styles.xml"))
            fonts = list(style_root.find(S + "fonts"))
            fills = list(style_root.find(S + "fills"))
            borders = list(style_root.find(S + "borders"))
            xfs = list(style_root.find(S + "cellXfs"))
            custom_formats = {int(x.get("numFmtId")): x.get("formatCode") for x in style_root.findall("s:numFmts/s:numFmt", NS)}
            self.theme = {}
            if "xl/theme/theme1.xml" in archive.namelist():
                theme = ET.fromstring(archive.read("xl/theme/theme1.xml"))
                a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
                scheme = theme.find(".//" + a + "clrScheme")
                if scheme is not None:
                    for color in scheme:
                        first = next(iter(color), None)
                        if first is not None:
                            self.theme[color.tag.split("}")[-1]] = first.get("lastClr", first.get("val"))
            root = ET.fromstring(archive.read(part))
            col_styles = {}
            self.column_widths = {}
            for col in root.findall("s:cols/s:col", NS):
                for c in range(max(0, int(col.get("min")) - 1), min(self.fill_columns, int(col.get("max")))):
                    col_styles[c] = int(col.get("style", "0"))
                    if c < self.columns and col.get("width") is not None:
                        self.column_widths[c] = float(col.get("width"))
            row_styles = {}
            self.row_heights = {}
            nodes = {}
            self.rows = self.header_row
            default_height = float(root.find(S + "sheetFormatPr").get("defaultRowHeight", "15")) if root.find(S + "sheetFormatPr") is not None else 15.0
            for row in root.findall("s:sheetData/s:row", NS):
                r = int(row.get("r")) - 1
                if row.get("s") is not None:
                    row_styles[r] = int(row.get("s"))
                self.row_heights[r] = float(row.get("ht", default_height))
                for cell in row.findall(S + "c"):
                    key = coordinate(cell.get("r"))
                    if key[1] >= self.fill_columns:
                        continue
                    nodes[key] = cell
                    if key[1] >= self.columns:
                        continue
                    v = cell.find(S + "v")
                    inline = cell.find(S + "is")
                    has = cell.find(S + "f") is not None or (v is not None and v.text is not None) or inline is not None
                    if has:
                        self.rows = max(self.rows, key[0] + 1)
            if self.rows > config["max_rows"]:
                raise ProbeError("本地表格有效行超过配置上限，已停止。")
            self.row_heights = {r: self.row_heights.get(r, default_height) for r in range(self.rows)}
            self.merges = []
            self.merge_interiors = set()
            for merged in root.findall("s:mergeCells/s:mergeCell", NS):
                rect = rectangle(merged.get("ref"))
                r1, c1, r2, c2 = rect
                if c2 >= self.columns or r2 >= self.rows:
                    raise ProbeError("本地合并区域超出受管理范围：" + merged.get("ref"))
                self.merges.append(rect)
                self.merge_interiors.update((r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (r, c) != (r1, c1))
            pane = root.find("s:sheetViews/s:sheetView/s:pane", NS)
            self.freeze = {"row_count": 0, "col_count": 0}
            if pane is not None and pane.get("state") in ("frozen", "frozenSplit"):
                self.freeze = {"row_count": int(float(pane.get("ySplit", "0"))), "col_count": int(float(pane.get("xSplit", "0")))}
            self.cells, self.styles, border_map = {}, {}, {}
            backgrounds = {}

            def style_index(r, c):
                cell = nodes.get((r, c))
                if cell is not None and cell.get("s") is not None:
                    return int(cell.get("s"))
                return row_styles.get(r, col_styles.get(c, 0))

            def background(index):
                if index not in backgrounds:
                    xf = xfs[index]
                    pattern = fills[int(xf.get("fillId", "0"))].find(S + "patternFill")
                    color = "FFFFFFFF"
                    if pattern is not None and pattern.get("patternType") == "solid":
                        color = self.color(pattern.find(S + "fgColor"))
                    backgrounds[index] = color
                return backgrounds[index]

            if self.fill_columns > self.columns:
                # Include explicit formatting after the last value row so
                # an online snapshot can identify stale right-hand colors.
                stored_rows = max((row for row, _ in nodes), default=-1) + 1
                formatted_rows = max(row_styles, default=-1) + 1
                limit = min(self.config["max_rows"], max(self.rows, stored_rows, formatted_rows))
                for r in range(limit):
                    for c in range(self.columns, self.fill_columns):
                        color = background(style_index(r, c))[-6:]
                        if color != "FFFFFF":
                            self.row_fills[(r, c)] = color
            cache = {}
            for r in range(self.rows):
                for c in range(self.columns):
                    key = (r, c)
                    cell = nodes.get(key)
                    index = style_index(r, c)
                    xf = xfs[index]
                    base = self.font(fonts[int(xf.get("fontId", "0"))])
                    if index not in cache:
                        alignment = xf.find(S + "alignment")
                        payload = {"bg_color": background(index), "font_family": self.font_map.get(base["font_name"], base["font_name"]),
                                   "font_color": base["font_color"], "font_size": base["font_size"],
                                   "bold": base["bold"], "italic": base["italic"], "underline": base["underline"],
                                   "strike_through": base["strike_through"],
                                   "horizontal_align": alignment.get("horizontal", "general") if alignment is not None else "general",
                                   "vertical_align": alignment.get("vertical", "bottom") if alignment is not None else "bottom",
                                   "wrap_text": alignment is not None and alignment.get("wrapText", "0") in ("1", "true")}
                        num_id = int(xf.get("numFmtId", "0"))
                        fmt = custom_formats.get(num_id, {0:"General",1:"0",2:"0.00",9:"0%",10:"0.00%",14:"yyyy-mm-dd"}.get(num_id))
                        if fmt:
                            payload["number_format_pattern"] = fmt
                        cache[index] = payload
                    self.styles[key] = cache[index]
                    border_map[label(key)] = int(xf.get("borderId", "0"))
                    value = {"row": r, "col": c, "value_type": "EMPTY"}
                    if cell is not None:
                        f, v = cell.find(S + "f"), cell.find(S + "v")
                        typ = cell.get("t", "n")
                        if f is not None:
                            if f.get("t") in ("shared", "array") or not f.text:
                                raise ProbeError("存在共享或数组公式，当前表格同步不改写此类公式。")
                            value.update(value_type="FORMULA", formula="=" + f.text)
                        elif typ in ("s", "inlineStr"):
                            item = shared[int(v.text)] if typ == "s" and v is not None else cell.find(S + "is")
                            runs = []
                            if item is not None:
                                children = item.findall(S + "r")
                                if children:
                                    for run in children:
                                        fmt = self.font(run.find(S + "rPr"), base)
                                        fmt["font_name"] = self.font_map.get(fmt["font_name"], fmt["font_name"])
                                        runs.append(dict(fmt, text="".join(t.text or "" for t in run.findall(S + "t"))))
                                else:
                                    fmt = dict(base)
                                    fmt["font_name"] = self.font_map.get(fmt["font_name"], fmt["font_name"])
                                    runs.append(dict(fmt, text="".join(t.text or "" for t in item.findall(S + "t"))))
                            if any(run["text"] for run in runs):
                                value.update(value_type="RICH_STRING", rich_string=runs)
                        elif v is not None and v.text is not None:
                            if typ == "b":
                                value.update(value_type="BOOL", bool_value=v.text in ("1", "true"))
                            elif typ in ("str", "d"):
                                value.update(value_type="STRING", string_value=v.text)
                            elif typ == "e":
                                raise ProbeError("本地表格含错误单元格：" + label(key))
                            else:
                                value.update(value_type="NUMBER", number_value=float(v.text))
                    self.cells[key] = value
            self.border_signature = digest({"borders": [ET.tostring(x, encoding="unicode") for x in borders], "cells": border_map})
            self.column_signature = digest(self.column_widths)
        if self.path.read_bytes() != raw:
            raise OSError("Excel 在读取期间发生变化，请稍后重试。")
        self.headers = [content(self.cells.get((self.header_row - 1, c))) for c in range(self.columns)]
        if validate_header and all(kind == "EMPTY" for kind, _ in self.headers):
            raise ProbeError(f"本地工作表第 {self.header_row} 行为空，请核对 header_row。")
        self.nonempty = sum(content(v)[0] != "EMPTY" for v in self.cells.values())
        self.records = len({r for (r, _), value in self.cells.items()
                            if r >= self.header_row and content(value)[0] != "EMPTY"})
        self.style_plan = style_rectangles(self.styles)
        self.fingerprint = digest({"cells": serialize_cells(self.cells), "styles": self.style_plan,
                                   "row_heights": self.row_heights, "merges": self.merges, "freeze": self.freeze,
                                   "row_fills": sorted(self.row_fills.items())})

    @property
    def range_address(self):
        return "A1:" + label((self.rows - 1, self.columns - 1))

    def color(self, node):
        if node is None:
            return "FF000000"
        if float(node.get("tint", "0")) != 0:
            raise ProbeError("测试区域包含带 tint 的字体颜色，需要补充映射后再同步。")
        if node.get("rgb"):
            color = node.get("rgb").upper()
            return color if len(color) == 8 else "FF" + color
        if node.get("theme") is not None:
            keys = ("lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink")
            key = keys[int(node.get("theme"))]
            if key not in self.theme:
                raise ProbeError("缺少字体主题颜色，未写入线上。")
            return "FF" + self.theme[key].upper()
        if node.get("indexed") is not None:
            index = int(node.get("indexed"))
            colors = ("000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF")
            if index < 8:
                return "FF" + colors[index]
            if index == 64:
                return "FF000000"
            raise ProbeError("测试区域包含尚未映射的索引颜色，未写入线上。")
        return "FF000000"

    def font(self, node, base=None):
        data = dict(base or DEFAULT_FONT)
        if node is None:
            return data
        for tag, key in (("b", "bold"), ("i", "italic"), ("strike", "strike_through")):
            item = node.find(S + tag)
            if item is not None:
                data[key] = item.get("val", "1") not in ("0", "false")
        underline = node.find(S + "u")
        if underline is not None:
            value = underline.get("val", "single")
            data["underline"] = {"singleAccounting": "single_accounting", "doubleAccounting": "double_accounting"}.get(value, value)
        name = node.find(S + "rFont")
        if name is None:
            name = node.find(S + "name")
        if name is not None:
            data["font_name"] = name.get("val")
        size = node.find(S + "sz")
        if size is not None:
            number = float(size.get("val"))
            if not number.is_integer():
                raise ProbeError("接口字号只支持整数；测试区域含小数字号，未写入线上。")
            data["font_size"] = int(number)
        color = node.find(S + "color")
        if color is not None:
            data["font_color"] = self.color(color)
        if node.find(S + "vertAlign") is not None:
            raise ProbeError("测试区域含上/下标，当前接口映射未覆盖，未写入线上。")
        return data
