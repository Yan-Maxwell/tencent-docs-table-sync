"""通过在线导出的 Excel 核对正文、富文本及受管理格式。"""
import xml.etree.ElementTree as ET
import zipfile
from xlsx_model import Model, content, coordinate, fill_changes, label, worksheet_part
from pathlib import Path

S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
FONTS = {"华文楷体":"STKaiti", "STKaiti":"STKaiti", "Kaiti SC":"STKaiti",
         "等线":"DengXian", "DengXian":"DengXian"}

def rgb(value):
    return str(value or "FF000000").lstrip("#")[-6:].upper()

def runs(cell):
    result = []
    for original in cell.get("rich_string", []):
        style = dict(original)
        text = style.pop("text", "")
        if not text:
            continue
        style["font_name"] = FONTS.get(style.get("font_name"), style.get("font_name"))
        style["font_color"] = rgb(style.get("font_color"))
        if result and result[-1][1] == style:
            result[-1] = (result[-1][0] + text, style)
        else:
            result.append((text, style))
    return result

def borders(path, rows, columns, sheet_name):
    with zipfile.ZipFile(path) as archive:
        st = ET.fromstring(archive.read("xl/styles.xml"))
        root = ET.fromstring(archive.read(worksheet_part(archive, sheet_name)))
    xfs, definitions = list(st.find(S+"cellXfs")), list(st.find(S+"borders"))
    column_styles, row_styles, cell_styles = {}, {}, {}
    for col in root.findall(S+"cols/"+S+"col"):
        for c in range(max(0,int(col.get("min"))-1), min(columns,int(col.get("max")))):
            column_styles[c] = int(col.get("style","0"))
    for row in root.findall(S+"sheetData/"+S+"row"):
        r = int(row.get("r"))-1
        if row.get("s") is not None:
            row_styles[r] = int(row.get("s"))
        for cell in row.findall(S+"c"):
            key = coordinate(cell.get("r"))
            if key[0] < rows and key[1] < columns:
                cell_styles[key] = int(cell.get("s", row_styles.get(r,column_styles.get(key[1],0))))
    result = {}
    for r in range(rows):
        for c in range(columns):
            index = cell_styles.get((r,c),row_styles.get(r,column_styles.get(c,0)))
            border = definitions[int(xfs[index].get("borderId","0"))]
            parts = []
            for edge in border:
                if not edge.get("style"):
                    continue
                color = edge.find(S+"color")
                if color is None or color.get("auto") == "1" or color.get("indexed") == "64":
                    key = ("rgb","000000")
                elif color.get("rgb"):
                    key = ("rgb",rgb(color.get("rgb")))
                else:
                    key = tuple(sorted(color.attrib.items()))
                parts.append((edge.tag.split("}")[-1],edge.get("style"),key))
            result[(r,c)] = sorted(parts)
    return result

def grid_edges(row, col):
    return {"top": ("h", row, col), "left": ("v", row, col),
            "bottom": ("h", row + 1, col), "right": ("v", row, col + 1)}


def border_edges(cells):
    result, owners = {}, {}
    for (r, c), sides in cells.items():
        positions = grid_edges(r, c)
        for side, style, color in sides:
            key = positions.get(side, ("cell", r, c, side))
            result.setdefault(key, set()).add((style, color))
            owners.setdefault(key, set()).add((r, c))
    return result, owners


def border_differences(before, after):
    """同一条共享边可由任一相邻单元格保存，按网格线比较。"""
    left, left_owners = border_edges(before)
    right, right_owners = border_edges(after)
    cells, differences = set(), []
    for edge in sorted(set(left) | set(right)):
        a, b = left.get(edge,set()), right.get(edge,set())
        if a == b:
            continue
        owner = min(left_owners.get(edge) or right_owners[edge])
        cells.add(owner)
        differences.append({"edge":edge,"cell":label(owner),"before":sorted(a),"after":sorted(b)})
    return [label(key) for key in sorted(cells)], differences

def compare_models(expected, actual, before, border_before=None, border_after=None):
    text_errors, rich_errors, style_errors = [], [], []
    for key,value in expected.cells.items():
        if key in expected.merge_interiors:
            continue
        other = actual.cells.get(key,{})
        if content(value) != content(other):
            text_errors.append(label(key))
        if value.get("value_type") == "RICH_STRING" and runs(value) != runs(other):
            rich_errors.append(label(key))
        for prop in ("bg_color","horizontal_align","vertical_align","wrap_text","number_format_pattern"):
            left,right = expected.styles[key].get(prop),actual.styles.get(key,{}).get(prop)
            if prop == "bg_color":
                left,right = rgb(left),rgb(right)
            if left != right:
                style_errors.append({"cell":label(key),"property":prop,"local":left,"online":right})
    heights = [{"row":r+1,"local":h,"online":actual.row_heights.get(r)}
               for r,h in expected.row_heights.items() if abs(h-actual.row_heights.get(r,0))>0.01]
    right_fills = {key: color for key, color in expected.row_fills.items() if key[0] < expected.rows}
    right_fill_changes = fill_changes(actual.row_fills, right_fills, max(expected.rows, before.rows),
                                      min(expected.fill_columns, actual.fill_columns))
    right_fill_errors = [{"cell": label(key), "local": color, "online": actual.row_fills.get(key, "FFFFFF")}
                         for key, color in sorted(right_fill_changes.items())]
    shared_rows = min(before.rows, expected.rows)
    if border_before is None:
        border_before = borders(before.path, shared_rows, expected.columns, before.sheet_name)
    if border_after is None:
        border_after = borders(actual.path, shared_rows, expected.columns, actual.sheet_name)
    columns = min(expected.fill_columns, actual.fill_columns, before.fill_columns)
    if columns > expected.columns:
        # Include both sides of the boundary. The same visible border
        # can move between the cells when Tencent materializes a fill.
        rows = max(before.rows, expected.rows)
        border_before = {**border_before, **{key: sides for key, sides in borders(before.path, rows, columns, before.sheet_name).items()
                                            if key[1] >= expected.columns}}
        border_after = {**border_after, **{key: sides for key, sides in borders(actual.path, rows, columns, actual.sheet_name).items()
                                          if key[1] >= expected.columns}}
    _, all_edge_errors = border_differences(border_before, border_after)
    edge_errors, right_border_errors = [], []
    for item in all_edge_errors:
        if columns > expected.columns and item["edge"][2] >= expected.columns:
            right_border_errors.append(item)
        else:
            edge_errors.append(item)
    border_errors = [label(key) for key in sorted({coordinate(item["cell"]) for item in edge_errors})]
    stored_border_differences = sum(border_before.get(k,[]) != border_after.get(k,[])
                                    for k in set(border_before)|set(border_after))
    widths = before.column_widths == actual.column_widths
    freeze = expected.freeze == actual.freeze
    merges = sorted(expected.merges) == sorted(actual.merges)
    result = {"text_mismatches":text_errors,"rich_mismatches":rich_errors,
              "style_mismatches":style_errors,"row_height_mismatches":heights,
              "right_fill_mismatches":right_fill_errors,
              "right_border_edge_mismatches":right_border_errors,
              "border_mismatches":border_errors,"column_widths_preserved":widths,
              "border_edge_mismatches":edge_errors,
              "border_cell_storage_differences":stored_border_differences,
              "freeze_verified":freeze,"merges_verified":merges,
              "native_rows":actual.rows,"native_records":actual.records}
    result["passed"] = not any((text_errors,rich_errors,style_errors,heights,right_fill_errors,
                                border_errors,right_border_errors)) and widths and freeze and merges
    return result

def exported_xlsx(value):
    if isinstance(value, dict):
        for name in ("online_before", "online_before_xlsx", "export_file", "backup", "directory", "path"):
            if value.get(name):
                return exported_xlsx(value[name])
        raise ValueError("无法识别导出结果中的文件路径")
    path = Path(value)
    if path.is_dir():
        path = path / "online_before.xlsx"
    if not path.is_file() or not zipfile.is_zipfile(path):
        raise ValueError("找不到有效的在线导出文件：" + str(path))
    return path

def verify(expected, exported_path, before_path, config):
    exported_path, before_path = exported_xlsx(exported_path), exported_xlsx(before_path)
    config = dict(config, font_map={}, source_sheet=config["target_sheet"])
    actual = Model(exported_path, config)
    before = Model(before_path, config, validate_header=False)
    reference = before.path
    border_before = borders(reference, min(before.rows, expected.rows), expected.columns, before.sheet_name)
    result = compare_models(expected,actual,before,border_before=border_before)
    result["border_reference_file"] = str(reference)
    result.update(export_file=str(exported_path), before_file=str(before_path))
    return result
