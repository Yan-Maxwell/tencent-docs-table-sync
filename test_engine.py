"""表格同步引擎回归测试；不访问网络、不修改表格。"""
import copy
import json
import re
import tempfile
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile
from xml.sax.saxutils import quoteattr
from engine import Engine, THIN_BLACK_BORDER
from mcp_wire import ProbeError
from xlsx_model import Model, S, content, label, rectangle, text
import sync_main

ROOT = Path(__file__).resolve().parent
CONFIG = json.loads((ROOT / "config.example.json").read_text(encoding="utf-8"))
CONFIG.update(source_sheet="本地清单", target_sheet="在线清单", header_row=2, batch_size=10,
              row_fill_columns=7)


def workbook(path, sheet_name, blank=False, row_fills=True):
    rows = ['<row r="1"><c r="A1" t="inlineStr"><is><t>测试表格</t></is></c></row>']
    for row in range(2, 9):
        values = ["编号", "分类", "名称", "状态", "说明"] if row == 2 else [f"值{row}-{col}" for col in range(5)]
        cells = []
        for col, value in enumerate(values):
            if (row, col) == (7, 4):
                inline = '<r><rPr><rFont val="楷体"/><b/></rPr><t>格式</t></r><r><t>示例</t></r>'
            else:
                inline = f"<t>{value}</t>"
            style = 1 if row == 3 else 2 if row == 4 else 0
            cells.append(f'<c r="{label((row - 1, col))}" s="{style}" t="inlineStr"><is>{inline}</is></c>')
        row_style = {3: ' s="4" customFormat="1"', 4: ' s="5" customFormat="1"'}.get(row, "") if row_fills else ""
        if row == 4:
            cells.append('<c r="G4" s="3"/>')
        rows.append(f'<row r="{row}" ht="{row + 14}"{row_style}>{"".join(cells)}</row>')
    namespace = S[1:-1]
    column_borders = '<cols><col min="6" max="26" style="3"/></cols>'
    target = f'<worksheet xmlns="{namespace}">{column_borders}<sheetData/></worksheet>'
    if not blank:
        target = (f'<worksheet xmlns="{namespace}"><sheetViews><sheetView><pane ySplit="2" state="frozen"/>'
                  '</sheetView></sheetViews>' + column_borders + '<sheetData>' + "".join(rows) +
                  '</sheetData><mergeCells><mergeCell ref="A1:E1"/></mergeCells></worksheet>')
    with ZipFile(path, "w") as archive:
        archive.writestr("xl/workbook.xml",
                         f'<workbook xmlns="{namespace}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                         f'<sheets><sheet name="辅助表格" r:id="r1"/><sheet name={quoteattr(sheet_name)} r:id="r2"/></sheets></workbook>')
        archive.writestr("xl/_rels/workbook.xml.rels",
                         '<Relationships><Relationship Id="r1" Target="worksheets/sheet1.xml"/>'
                         '<Relationship Id="r2" Target="worksheets/sheet2.xml"/></Relationships>')
        archive.writestr("xl/styles.xml", f'''<styleSheet xmlns="{namespace}">
                         <fonts><font><name val="等线"/><sz val="11"/></font></fonts>
                         <fills><fill/><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill>
                         <fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills>
                         <borders><border/><border><left style="thin"/><right style="thin"/>
                         <top style="thin"/><bottom style="thin"/></border></borders>
                         <cellXfs><xf/><xf fillId="1"/><xf fillId="2"><alignment wrapText="1"/></xf>
                         <xf borderId="1"/><xf fillId="1" borderId="1"/><xf fillId="2" borderId="1"/></cellXfs>
                         </styleSheet>''')
        archive.writestr("xl/worksheets/sheet1.xml", f'<worksheet xmlns="{namespace}"><sheetData/></worksheet>')
        archive.writestr("xl/worksheets/sheet2.xml", target)

class FakeClient:
    def __init__(self, model, config):
        self.config = config
        self.cells = copy.deepcopy(model.cells)
        self.rows = model.rows
        self.columns = model.fill_columns
        self.row_fills = dict(model.row_fills)
        from native_verify import borders
        self.right_borders = {key: sides for key, sides in borders(model.path, model.rows + 1, self.columns, model.sheet_name).items()
                              if key[1] >= model.columns and sides}
        self.merges = list(model.merges)
        self.styles = {}
        self.heights = {}
        self.freeze = {}
        self.calls = []
        self.writes = 0
        self.backed_up = False
        self.fail_write = False
    def call(self, name, args):
        assert name == "manage.export_progress" or args["file_id"] == self.config["file_id"]
        self.calls.append((name, copy.deepcopy(args)))
        if name == "sheet.get_sheet_info":
            used = max((k[0] + 1 for k, v in self.cells.items() if content(v)[0] != "EMPTY"), default=0)
            return {"sheets": [{"sheet_id": self.config["sheet_id"], "sheet_name": self.config["target_sheet"],
                               "row_count": self.rows, "col_count": self.columns,
                               "used_range": {"row_count": used}}]}
        assert args["sheet_id"] == self.config["sheet_id"]
        if name == "sheet.get_cell_data":
            result = []
            for (r, c), value in self.cells.items():
                if args["start_row"] <= r <= args["end_row"] and args["start_col"] <= c <= args["end_col"] and content(value)[0] != "EMPTY":
                    item = copy.deepcopy(value)
                    if item.get("value_type") == "RICH_STRING":
                        item = dict(item, value_type="STRING", string_value=text(item), rich_string=[])
                    result.append(dict(item, row=r, col=c))
            return {"cells": result}
        if name == "sheet.get_merged_cells":
            return {"merged_cells": [self.config["sheet_id"] + "$" + label((r1,c1)) + ":" + label((r2,c2))
                                     for r1,c1,r2,c2 in self.merges]}
        assert self.backed_up, "在线备份完成前执行了写入"
        self.writes += 1
        if self.fail_write:
            raise ProbeError("模拟写入失败")
        if name == "sheet.set_cell_style":
            for r in range(args["start_row"], args["end_row"] + 1):
                for c in range(args["start_col"], args["end_col"] + 1):
                    self.styles[(r,c)] = copy.deepcopy(args)
                    # 模拟整格格式可能覆盖原有局部富文本，验证引擎写入顺序。
                    value = self.cells.get((r,c))
                    if value and value.get("value_type") == "RICH_STRING":
                        self.cells[(r,c)] = {"row":r,"col":c,"value_type":"STRING","string_value":text(value)}
        elif name == "sheet.set_range_value":
            for value in args["values"]:
                self.cells[(value["row"],value["col"])] = copy.deepcopy(value)
        elif name in ("sheet.clear_range_cells", "sheet.clear_range_all"):
            for r in range(args["start_row"],args["end_row"]+1):
                for c in range(args["start_col"],args["end_col"]+1):
                    self.cells.pop((r,c),None)
        elif name == "sheet.insert_dimension":
            assert args["dimension_type"] == "row"
            self.rows += args["count"]
        elif name == "sheet.set_dimension_size":
            for d in args["dimensions"]:
                self.heights[d["index"]] = d["size"] * 0.75
        elif name == "sheet.set_freeze":
            self.freeze = {k:args[k] for k in ("row_count","col_count")}
        elif name == "sheet.unmerge_cell":
            rect = tuple(args[k] for k in ("start_row","start_col","end_row","end_col"))
            self.merges.remove(rect)
        elif name == "sheet.merge_cell":
            self.merges.append(tuple(args[k] for k in ("start_row","start_col","end_row","end_col")))
        elif name == "sheet.operation_sheet":
            script = args["js_script"]
            assert "SpreadsheetApp" in script
            if ".setWrapTexts(" in script:
                assert "set_cell_style" not in script
                return {"error":"", "log":"TABLE_SYNC_WRAP_OK"}
            if ".setBackground(" in script or ".setBorder(" in script:
                commands = re.findall(r'getRange\("([A-Z0-9:]+)"\)\.(setBackground|setBorder)\(([^)]*)\)', script)
                assert commands
                for address, method, arguments in commands:
                    first_row, first_col, last_row, last_col = rectangle(address)
                    assert self.config["columns"] <= first_col <= last_col < self.columns
                    assert last_row < self.rows
                    for row in range(first_row, last_row + 1):
                        for col in range(first_col, last_col + 1):
                            key = (row, col)
                            if method == "setBorder":
                                self.right_borders[key] = THIN_BLACK_BORDER
                                continue
                            self.right_borders.pop(key, None)
                            color = arguments.strip('"').removeprefix("#")
                            if color == "FFFFFF":
                                self.row_fills.pop(key, None)
                            else:
                                self.row_fills[key] = color
                marker = "TABLE_SYNC_ROW_FILLS_OK" if ".setBackground(" in script else "TABLE_SYNC_BORDER_OK"
                return {"error":"", "log":marker}
            raise AssertionError(script)
        else:
            raise AssertionError(name)
        return {}

class TestEngine(Engine):
    def verify_snapshot(self, model, checked):
        return {"passed": True, "simulated": True}
    def export_backup(self, model, remote):
        self.client.backed_up = True
        path = self.root / "online_before.xlsx"
        workbook(path, self.config["target_sheet"])
        return str(path)

def same(model, client):
    for key, value in model.cells.items():
        if key not in model.merge_interiors:
            assert content(value) == content(client.cells.get(key)), label(key)

def run():
    from native_verify import border_differences, borders, compare_models, verify
    from token_keychain import account_for
    line = ("thin", ("rgb","000000"))
    both = {(0,0):[("right",)+line], (0,1):[("left",)+line]}
    one = {(0,0):[], (0,1):[("left",)+line]}
    assert border_differences(both,one) == ([],[])
    assert border_differences(both,{(0,0):[],(0,1):[]})[0]
    with tempfile.TemporaryDirectory(prefix="table-sync-tests-") as directory:
        root = Path(directory)
        moved = root / "新目录"
        moved.mkdir()
        source = moved / "改名后的表格.xlsx"
        workbook(source, CONFIG["source_sheet"])
        before = source.read_bytes()
        config_file = root / "config.json"
        settings = dict(CONFIG, source_file=str(source.relative_to(root)))
        config_file.write_text(json.dumps(settings, ensure_ascii=False), encoding="utf-8")
        with patch.object(sync_main, "CONFIG", config_file):
            config = sync_main.load_config()
            assert config["source_file"] == str(source.resolve())
            config_file.write_text(json.dumps(dict(settings, file_id="NEW_FILE", sheet_id="NEW_TAB")))
            changed_target = sync_main.load_config()
            legacy_settings = {key: value for key, value in settings.items() if key != "row_fill_columns"}
            config_file.write_text(json.dumps(legacy_settings))
            legacy_config = sync_main.load_config()
            assert legacy_config["row_fill_columns"] == legacy_config["columns"]
        assert changed_target["document_url"] == "https://docs.qq.com/sheet/NEW_FILE?tab=NEW_TAB"
        assert account_for(config) != account_for(changed_target)

        model = Model(source, config)
        assert model.rows == 8 and model.records == 6 and model.nonempty == 36
        assert model.row_fills == {(2, 5): "FF0000", (2, 6): "FF0000", (3, 5): "FFFF00"}
        client = FakeClient(model, config)
        right_cell = {"row": 2, "col": 5, "value_type": "STRING", "string_value": "右侧备注"}
        client.cells[(2, 5)] = dict(right_cell)
        engine = TestEngine(config, directory, client)
        plan = engine.prepare()
        assert client.writes == 0
        assert plan["content_difference_count"] == 0
        assert engine.online_row_fills == model.row_fills
        client.row_fills.pop((2, 5))
        client.row_fills[(3, 6)] = "FF0000"
        engine.online_row_fills = dict(client.row_fills)
        original_right_borders = dict(client.right_borders)
        stored_borders = borders(engine.backup, model.rows, model.fill_columns, config["target_sheet"])
        # The cells above and below carry the horizontal lines for F3.
        stored_borders[(2, 5)] = [("left",) + line, ("right",) + line]
        client.right_borders[(2, 5)] = stored_borders[(2, 5)]
        assert border_differences(original_right_borders, client.right_borders) == ([], [])
        with patch("native_verify.borders", return_value=stored_borders):
            result = engine.apply(model, force=True)
        assert result["text_verified"] and result["values_submitted"] == model.nonempty
        assert result["row_fill_cells"] == 2
        assert client.row_fills == model.row_fills
        assert client.right_borders == original_right_borders
        assert client.cells[(2, 5)] == right_cell
        assert client.freeze == {"row_count":2,"col_count":0}
        assert len(client.heights) == model.rows
        assert all(abs(client.heights[r] - h) < 0.01 for r, h in model.row_heights.items())
        assert any(style["bg_color"] == "FFFF0000" for style in client.styles.values())
        assert any(style["bg_color"] == "FFFFFF00" for style in client.styles.values())
        assert all(client.cells[k].get("rich_string") == value.get("rich_string")
                   for k,value in model.cells.items() if value.get("value_type") == "RICH_STRING")
        assert any(run.get("font_name") == "华文楷体" for v in client.cells.values() for run in v.get("rich_string",[]))
        first_value = next(i for i, (name, _) in enumerate(client.calls) if name == "sheet.set_range_value")
        assert not any(name == "sheet.set_cell_style" for name, _ in client.calls[first_value:])
        assert any(name == "sheet.operation_sheet" and ".setWrapTexts(" in args["js_script"] for name, args in client.calls)
        assert any(name == "sheet.operation_sheet" and config["target_sheet"] in args["js_script"]
                   for name, args in client.calls)
        same(model,client)

        changed = copy.deepcopy(model)
        changed.cells[(6,4)]["rich_string"][0]["text"] += "同步回归测试"
        engine.apply(changed)
        same(changed,client)
        blank = copy.deepcopy(changed)
        blank.cells[(4,4)] = {"row":4,"col":4,"value_type":"EMPTY"}
        engine.apply(blank)
        assert content(client.cells.get((4,4)))[0] == "EMPTY"

        reordered = copy.deepcopy(blank)
        for c in range(5):
            for row, other in ((3,4),(4,3)):
                reordered.cells[(row,c)] = dict(blank.cells[(other,c)],row=row,col=c)
                reordered.styles[(row,c)] = copy.deepcopy(blank.styles[(other,c)])
        engine.apply(reordered)
        same(reordered,client)

        grown = copy.deepcopy(reordered)
        grown.rows = model.rows + 1
        grown.records += 1
        grown.row_fills = {(row + (row >= 2), col): color for (row, col), color in model.row_fills.items()}
        grown.row_fills[(model.rows, model.columns)] = "FF0000"
        for c in range(5):
            grown.cells[(model.rows,c)] = dict(model.cells[(model.rows - 1,c)], row=model.rows, col=c)
            grown.styles[(model.rows,c)] = copy.deepcopy(model.styles[(model.rows - 1,c)])
        grown.row_heights[model.rows] = 32.0
        engine.apply(grown)
        assert client.rows == grown.rows
        assert client.row_fills == grown.row_fills
        assert client.right_borders == original_right_borders
        same(grown,client)
        engine.apply(model)
        assert all(content(client.cells.get((model.rows,c)))[0] == "EMPTY" for c in range(5))
        assert client.row_fills == model.row_fills
        assert client.right_borders == original_right_borders
        same(model,client)

        client.cells[(2,2)] = {"row":2,"col":2,"value_type":"STRING","string_value":"线上其他人修改"}
        old_writes = client.writes
        try:
            engine.apply(changed)
            raise AssertionError("未阻止覆盖线上改动")
        except ProbeError:
            assert client.writes == old_writes
        client.cells[(2,2)] = copy.deepcopy(model.cells[(2,2)])
        client.fail_write = True
        try:
            engine.apply(changed)
            raise AssertionError("未传播写入失败")
        except ProbeError:
            assert content(engine.remote.get((6,4))) == content(model.cells[(6,4)])

        empty = FakeClient(model, changed_target)
        empty.cells.clear()
        empty.merges.clear()
        switch = TestEngine(changed_target, directory, empty)
        assert switch.prepare()["content_difference_count"] == model.nonempty
        assert empty.writes == 0
        assert switch.apply(model, force=True)["text_verified"]
        same(model, empty)

        wrong_header = FakeClient(model, config)
        wrong_header.cells[(1, 0)] = {"value_type": "STRING", "string_value": "别的表头"}
        try:
            TestEngine(config, directory, wrong_header).prepare()
            raise AssertionError("未阻止表头不匹配的在线表写入")
        except ProbeError as error:
            assert "表头" in str(error) and wrong_header.writes == 0

        exported, empty_backup = root / "导出.xlsx", root / "空白备份.xlsx"
        workbook(exported, config["target_sheet"])
        workbook(empty_backup, config["target_sheet"], blank=True)
        model_for_export = Model(source, dict(config, font_map={}))
        assert verify(model_for_export, exported, empty_backup, config)["passed"]
        without_fills = root / "右侧旧底色.xlsx"
        workbook(without_fills, config["target_sheet"], row_fills=False)
        fill_report = verify(model_for_export, without_fills, empty_backup, config)
        assert not fill_report["passed"]
        assert {item["cell"] for item in fill_report["right_fill_mismatches"]} == {"F3", "G3", "F4"}
        assert not fill_report["right_border_edge_mismatches"]
        exported_model = Model(exported, dict(config, source_sheet=config["target_sheet"], font_map={}))
        shared_border = compare_models(model_for_export, exported_model, exported_model,
                                       border_before={(2, 4): [("right",) + line]}, border_after={})
        assert shared_border["passed"]
        assert source.read_bytes() == before
    print("离线验证通过：备份、内容和格式、插行删行的右侧底色、边框保留、目标切换、表头保护、冲突及写入失败。")

if __name__ == "__main__":
    run()
