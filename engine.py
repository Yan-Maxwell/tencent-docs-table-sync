"""将本地 Excel 的有效范围同步到配置指定的在线工作表。"""
import copy
import datetime
import hashlib
import json
import shutil
import time
import urllib.request
import uuid
import zipfile
from pathlib import Path
from mcp_wire import ProbeError
from xlsx_model import Model, content, digest, fill_changes, label, rectangle, serialize_cells, style_rectangles

THIN_BLACK_BORDER = [(side, "thin", ("rgb", "000000")) for side in ("bottom", "left", "right", "top")]

def timestamp():
    return datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8))).strftime("%Y%m%d-%H%M%S")

def atomic_json(path, data):
    path = Path(path)
    temporary = path.with_suffix(path.suffix + ".tmp")
    temporary.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    temporary.replace(path)

class Engine:
    def __init__(self, config, root, client, progress=None):
        self.config = config
        self.root = Path(root)
        self.client = client
        self.progress = progress or (lambda **kwargs: None)
        self.model = None
        self.remote = None
        self.extent = 0
        self.backup = None
        self.call_count = 0
        self.sheet = None
        self.last_plan = None
        self.online_row_fills = {}

    def call(self, name, args=None):
        args = dict(args or {})
        if args.get("file_id", self.config["file_id"]) != self.config["file_id"]:
            raise ProbeError("目标文档 ID 不匹配。")
        if name != "manage.export_progress":
            args["file_id"] = self.config["file_id"]
        if name.startswith("sheet.") and name != "sheet.get_sheet_info":
            args["sheet_id"] = self.config["sheet_id"]
        self.call_count += 1
        self.progress(api=name, api_calls=self.call_count)
        return self.client.call(name, args)

    def info(self):
        data = self.call("sheet.get_sheet_info")
        matches = [s for s in data.get("sheets", []) if s.get("sheet_id") == self.config["sheet_id"]]
        if len(matches) != 1:
            raise ProbeError("在线文档没有指定的 tab=" + self.config["sheet_id"])
        self.sheet = matches[0]
        if self.sheet.get("sheet_name") != self.config["target_sheet"]:
            raise ProbeError("在线子表名称与配置不一致：" + str(self.sheet.get("sheet_name")))
        used = self.sheet.get("used_range") or {}
        used_rows = int(used.get("row_count") or 0)
        if used_rows > self.config["max_rows"]:
            raise ProbeError("在线已用行数超过管理上限，未写入。")
        return self.sheet

    def scan_extent(self, model):
        used = self.sheet.get("used_range")
        if isinstance(used, dict) and "row_count" in used:
            return max(model.rows, int(used.get("row_count") or 0))
        grid = int(self.sheet.get("row_count") or model.rows)
        if grid > self.config["max_rows"]:
            raise ProbeError("在线引擎未返回已用区域且网格过大，无法安全确定清理边界。")
        return max(model.rows, grid)

    def read(self, rows):
        cells = {}
        limit = min(rows, int(self.sheet.get("row_count") or rows))
        columns = min(self.config["columns"], int(self.sheet.get("col_count") or self.config["columns"]))
        step = self.config.get("read_rows_per_request", 100)
        for first in range(0, limit, step):
            result = self.call("sheet.get_cell_data", {"start_row": first, "end_row": min(limit - 1, first + step - 1),
                               "start_col": 0, "end_col": columns - 1,
                               "return_csv": False, "include_formula": True})
            if not isinstance(result.get("cells"), list):
                raise ProbeError("在线读取未返回 cells 数组。")
            for cell in result["cells"]:
                key = (cell.get("row"), cell.get("col"))
                if type(key[0]) is not int or type(key[1]) is not int:
                    raise ProbeError("在线单元格坐标无效。")
                if 0 <= key[0] < rows and 0 <= key[1] < self.config["columns"]:
                    cells[key] = cell
        return cells

    def export_backup(self, model, remote):
        directory = self.root / "backups" / (timestamp() + "-" + uuid.uuid4().hex[:8])
        directory.mkdir(parents=True)
        atomic_json(directory / "online_values_before.json", {"document_url": self.config["document_url"],
                    "sheet_id": self.config["sheet_id"], "cells": serialize_cells(remote)})
        (directory / "local_source.xlsx").write_bytes(model.raw)
        self.progress(stage="backup", message="正在导出在线表备份")
        task = self.call("manage.export_file").get("task_id")
        if not task:
            raise ProbeError("导出接口未返回备份任务 ID，尚未写入在线表格。")
        deadline = time.monotonic() + 300
        url = None
        while time.monotonic() < deadline:
            result = self.call("manage.export_progress", {"task_id": task})
            if result.get("progress") == 100 and result.get("file_url"):
                url = result["file_url"]
                break
            self.progress(stage="backup", message="等待在线备份导出", export_progress=result.get("progress", 0))
            time.sleep(5)
        if not url or not url.startswith("https://"):
            raise ProbeError("在线表备份未完成，尚未写入。")
        # 临时签名地址来自上述指定文档的导出结果；下载不附带账号 Token。
        with urllib.request.urlopen(url, timeout=60) as response:
            raw = response.read(64 * 1024 * 1024 + 1)
        if len(raw) > 64 * 1024 * 1024:
            raise ProbeError("在线备份超过大小上限，尚未写入。")
        path = directory / "online_before.xlsx"
        path.write_bytes(raw)
        with zipfile.ZipFile(path) as archive:
            if "xl/workbook.xml" not in archive.namelist() or archive.testzip() is not None:
                raise ProbeError("在线 Excel 备份校验失败，尚未写入。")
        return str(path)

    def verify_snapshot(self, model, checked):
        from native_verify import verify
        self.progress(stage="native_verification", message="正在导出并核对原生 Excel 格式")
        before = self.backup
        columns = min(model.fill_columns, int(self.sheet.get("col_count") or model.columns))
        verification_config = dict(self.config, row_fill_columns=columns)
        exported = self.export_backup(model, checked)
        report = verify(model, exported, before, verification_config)
        other_errors = any(report[name] for name in
                           ("text_mismatches", "rich_mismatches", "style_mismatches",
                            "row_height_mismatches", "right_fill_mismatches", "right_border_edge_mismatches"))
        if report["border_mismatches"] and not other_errors:
            self.restore_borders(report)
            exported = self.export_backup(model, checked)
            report = verify(model, exported, before, verification_config)
        atomic_json(self.root / "native_verification.json", report)
        if not report["passed"]:
            raise ProbeError("导出格式核对未通过，请查看 native_verification.json；自动同步已暂停。")
        return report

    def operation(self, script, marker):
        result = self.call("sheet.operation_sheet", {"js_script": script})
        log = result.get("log", "")
        if result.get("error") or "[ERROR]" in log or marker not in log:
            raise ProbeError("精细格式操作未通过：" + str(result.get("error") or log))
        return result

    def sheet_selector(self):
        sheet_name = json.dumps(self.config["target_sheet"], ensure_ascii=False)
        sheet_id = json.dumps(self.config["sheet_id"])
        return (f"const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName({sheet_name});"
                f'if(!sh || String(sh.sheetId)!=={sheet_id})throw new Error("Sheet identity mismatch");')

    @staticmethod
    def range_expression(rect):
        start = label((rect["start_row"], rect["start_col"]))
        end = label((rect["end_row"], rect["end_col"]))
        return f'sh.getRange("{start}:{end}")'

    @staticmethod
    def thin_border_call(range_expression):
        return range_expression + '.setBorder(true,true,true,true,true,true,"#000000",SpreadsheetApp.BorderStyle.SOLID);'

    def restore_thin_borders(self, cells):
        rectangles = style_rectangles({key: {} for key in cells})
        for first in range(0, len(rectangles), 40):
            script = self.sheet_selector()
            script += "".join(self.thin_border_call(self.range_expression(rect))
                              for rect in rectangles[first:first+40])
            self.operation(script + 'console.log("TABLE_SYNC_BORDER_OK");', "TABLE_SYNC_BORDER_OK")

    def apply_wrap(self, model):
        # set_cell_style 会重设整格字体和填色；这个专用接口只写换行属性。
        matrix = [[bool(model.styles[(r, c)]["wrap_text"]) for c in range(model.columns)]
                  for r in range(model.rows)]
        script = self.sheet_selector()
        script += 'sh.getRange("A1:' + label((model.rows-1, model.columns-1)) + '").setWrapTexts(' + json.dumps(matrix) + ');console.log("TABLE_SYNC_WRAP_OK");'
        self.progress(stage="wrap", message="精确设置换行，保留填色及富文本")
        self.operation(script, "TABLE_SYNC_WRAP_OK")

    def plan_row_fills(self, model):
        from native_verify import border_edges, borders, grid_edges

        grid_columns = int(self.sheet.get("col_count") or model.columns)
        columns = min(model.fill_columns, grid_columns)
        rows = max(model.rows, self.extent)
        expected = {key: color for key, color in model.row_fills.items()
                    if key[0] < model.rows and key[1] < columns}
        changes = fill_changes(self.online_row_fills, expected, rows, columns)
        if not changes:
            return changes, []
        border_rows = rows + (int(self.sheet.get("row_count") or rows) > rows)
        original_borders = borders(self.backup, border_rows, min(columns + 1, grid_columns),
                                   self.config["target_sheet"])
        visible, _ = border_edges(original_borders)
        thin_black = {("thin", ("rgb", "000000"))}
        styles = {}
        for key, color in changes.items():
            positions = grid_edges(*key)
            sides = original_borders[key]
            # A neighbor may own either side of a shared line. Use what
            # was visible to decide whether this cell had a full grid.
            full_grid = all(visible.get(edge) == thin_black for edge in positions.values())
            if sides and (not full_grid or any(side not in positions for side, _, _ in sides)):
                raise ProbeError("右侧填色涉及尚不支持自动保留的边框：" + label(key))
            styles[key] = {"color": "#" + color, "thin_border": full_grid}
        return changes, style_rectangles(styles)

    def apply_row_fills(self, changes, rectangles):
        """Copy only the backgrounds in the columns after the table data."""
        if not changes:
            return 0
        self.progress(stage="right_fills", message="同步表格右侧行底色", row_fill_cells=len(changes))
        for first in range(0, len(rectangles), 40):
            script = self.sheet_selector()
            for rect in rectangles[first:first+40]:
                target = self.range_expression(rect)
                script += f'{target}.setBackground("{rect["color"]}");'
                if rect["thin_border"]:
                    # The online fill API materializes cells, which can
                    # drop borders inherited from the row or column style.
                    script += self.thin_border_call(target)
            self.operation(script + 'console.log("TABLE_SYNC_ROW_FILLS_OK");', "TABLE_SYNC_ROW_FILLS_OK")
        # Keep the part of the initial online snapshot outside the rows
        # just synced, in case a later save expands into those rows.
        for key, color in changes.items():
            if color == "FFFFFF":
                self.online_row_fills.pop(key, None)
            else:
                self.online_row_fills[key] = color
        return len(changes)

    def restore_borders(self, report):
        from native_verify import borders
        from xlsx_model import coordinate
        expected = borders(self.backup, self.model.rows, self.config["columns"], self.config["target_sheet"])
        repairs = []
        for ref in report["border_mismatches"]:
            key = coordinate(ref)
            if expected.get(key) != THIN_BLACK_BORDER:
                raise ProbeError("边框类型需要另行核对，未自动改写：" + ref)
            repairs.append(key)
        self.progress(stage="borders", message="恢复原在线表的空白格边框", border_cells=len(repairs))
        self.restore_thin_borders(repairs)

    def differences(self, model, remote, rows):
        changes = []
        for r in range(rows):
            for c in range(self.config["columns"]):
                key = (r, c)
                if key in model.merge_interiors:
                    continue
                new, old = content(model.cells.get(key)), content(remote.get(key))
                if new != old:
                    changes.append({"cell": label(key), "online": old, "local": new})
        return changes

    def prepare(self):
        model = Model(self.config["source_file"], self.config)
        self.info()
        scan_rows = self.scan_extent(model)
        remote = self.read(scan_rows)
        last_value_row = max((k[0] + 1 for k, v in remote.items() if content(v)[0] != "EMPTY"), default=0)
        self.extent = max(model.rows, last_value_row)
        headers = [content(remote.get((model.header_row - 1, c))) for c in range(model.columns)]
        if last_value_row and headers != model.headers:
            raise ProbeError("在线表头与本地表格不一致，未写入。")
        self.backup = self.export_backup(model, remote)
        if model.fill_columns > model.columns:
            online_config = dict(self.config, source_sheet=self.config["target_sheet"], font_map={})
            self.online_row_fills = Model(self.backup, online_config, validate_header=False).row_fills
        self.model, self.remote = model, remote
        plan = {"source_file": str(model.path), "document_url": self.config["document_url"],
                "sheet_id": self.config["sheet_id"], "range": model.range_address,
                "rows": model.rows, "records": model.records, "nonempty_cells": model.nonempty,
                "source_sha256": model.sha256, "backup": self.backup,
                "content_differences": self.differences(model, remote, self.extent),
                "initial_rich_text_refresh": True, "style_rectangles": len(model.style_plan),
                "preserved_online_features": ["column_widths", "borders"]}
        plan["content_difference_count"] = len(plan["content_differences"])
        atomic_json(self.root / "preflight.json", plan)
        self.last_plan = plan
        return plan

    def apply(self, model, force=False):
        if self.remote is None or self.model is None or not self.backup:
            raise ProbeError("尚未完成只读核对和在线备份。")
        if model.headers != self.model.headers:
            raise ProbeError("本地表头已变化。请结束同步，核对两边表头后重新启动。")
        self.info()
        used_rows = int((self.sheet.get("used_range") or {}).get("row_count") or 0)
        extent = max(self.scan_extent(model), self.extent, used_rows)
        current = self.read(extent)
        conflicts = [label(k) for k in set(current) | set(self.remote)
                     if content(current.get(k)) != content(self.remote.get(k))]
        if conflicts:
            raise ProbeError("线上文字在核对后被修改，已停止：" + ", ".join(sorted(conflicts)[:30]))
        fill_changeset, fill_rectangles = self.plan_row_fills(model)
        grid_cols = int(self.sheet.get("col_count") or self.config["columns"])
        merged = self.call("sheet.get_merged_cells", {"start_row": 0, "end_row": min(extent, int(self.sheet.get("row_count") or extent)) - 1,
                           "start_col": 0, "end_col": min(self.config["columns"], grid_cols) - 1}).get("merged_cells", [])
        online_merges = [rectangle(ref) for ref in merged]
        if any(r[3] >= self.config["columns"] or r[2] >= self.config["max_rows"] for r in online_merges):
            raise ProbeError("线上存在超出管理范围的合并区域，已停止。")
        if force or model.fingerprint != self.model.fingerprint:
            checkpoint = self.root / "backups" / (timestamp() + "-checkpoint-" + uuid.uuid4().hex[:8])
            checkpoint.mkdir(parents=True)
            (checkpoint / "previous_local.xlsx").write_bytes(self.model.raw)
            atomic_json(checkpoint / "online_values_before.json", {"document_url": self.config["document_url"], "cells": serialize_cells(current)})
        grid_rows = int(self.sheet.get("row_count") or 0)
        if grid_rows < model.rows:
            self.call("sheet.insert_dimension", {"dimension_type": "row", "index": max(0, grid_rows - 1),
                      "direction": "after" if grid_rows else "before", "count": model.rows - grid_rows})
        if grid_cols < self.config["columns"]:
            self.call("sheet.insert_dimension", {"dimension_type": "col", "index": max(0, grid_cols - 1),
                      "direction": "after" if grid_cols else "before", "count": self.config["columns"] - grid_cols})
        if model.rows < self.extent:
            self.call("sheet.clear_range_all", {"start_row": model.rows, "end_row": self.extent - 1,
                      "start_col": 0, "end_col": self.config["columns"] - 1})
        def bounds(rect):
            r1, c1, r2, c2 = rect
            return {"start_row": r1, "end_row": r2, "start_col": c1, "end_col": c2}
        for rect in online_merges:
            if rect not in model.merges:
                self.call("sheet.unmerge_cell", bounds(rect))
        for rect in model.merges:
            if rect not in online_merges:
                self.call("sheet.merge_cell", dict(bounds(rect), merge_type="all"))
        changed_styles = {k: v for k, v in model.styles.items() if force or self.model.styles.get(k) != v}
        # 先设置单元格基础样式，再写各段富文本，防止整格字体覆盖局部格式。
        if self.config.get("copy_fill_alignment_and_font", True):
            rectangles = style_rectangles(changed_styles)
            for index, rect in enumerate(rectangles, 1):
                self.progress(stage="styles", progress=index, total=len(rectangles))
                self.call("sheet.set_cell_style", rect)
        keys = [k for k, v in model.cells.items() if k not in model.merge_interiors and
                (force or self.model.cells.get(k) != v or k in changed_styles)]
        values, blanks = [], {}
        allowed = {"row", "col", "value_type", "string_value", "rich_string", "number_value", "bool_value", "formula"}
        for key in keys:
            value = model.cells[key]
            if content(value)[0] == "EMPTY":
                if content(current.get(key))[0] != "EMPTY":
                    blanks[key] = {}
            else:
                values.append(dict({k: v for k, v in value.items() if k in allowed}, row=key[0], col=key[1]))
        batch = self.config.get("batch_size", 40)
        for index in range(0, len(values), batch):
            self.progress(stage="values", progress=min(index + batch, len(values)), total=len(values))
            self.call("sheet.set_range_value", {"values": values[index:index + batch]})
        for rect in style_rectangles(blanks):
            self.call("sheet.clear_range_cells", rect)
        if self.config.get("copy_row_heights", True):
            dimensions = [{"dimension_type": "row", "index": r, "size": height * self.config.get("row_height_api_scale", 4.0 / 3.0)}
                          for r, height in model.row_heights.items()
                          if force or self.model.row_heights.get(r) != height]
            for index in range(0, len(dimensions), 100):
                self.call("sheet.set_dimension_size", {"dimensions": dimensions[index:index + 100]})
        if force or model.freeze != self.model.freeze:
            self.call("sheet.set_freeze", model.freeze)
        if keys or changed_styles:
            self.apply_wrap(model)
        row_fill_cells = self.apply_row_fills(fill_changeset, fill_rectangles)
        self.info()
        checked = self.read(extent)
        mismatches = self.differences(model, checked, extent)
        if mismatches:
            atomic_json(self.root / "verification_failure.json", {"mismatches": mismatches})
            raise ProbeError("写入后文字核对未通过：" + ", ".join(x["cell"] for x in mismatches[:30]))
        warnings = []
        if model.column_signature != self.model.column_signature or model.border_signature != self.model.border_signature:
            warnings.append("检测到本地列宽或边框变化；在线已有列宽与边框保留，请另行核对这些布局。")
        native = self.verify_snapshot(model, checked) if force and self.config.get("native_verify_initial_sync", True) else None
        self.model, self.remote, self.extent = model, checked, model.rows
        result = {"range": model.range_address, "records": model.records,
                  "text_verified": True, "values_submitted": len(values), "cleared_cells": len(blanks),
                  "row_fill_cells": row_fill_cells,
                  "rich_format_readback_available": False, "source_sha256": model.sha256,
                  "warnings": warnings, "backup": self.backup, "native_verification_passed": native["passed"] if native else None}
        atomic_json(self.root / "last_sync.json", result)
        return result
