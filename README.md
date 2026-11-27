# 本地 Excel 同步到腾讯文档

在 Mac 上监听本地 `.xlsx` 的保存，将指定工作表单向同步到一张腾讯文档在线工作表。同步前会备份在线表。首轮写入后会导出 Excel 核对内容和格式，之后在后台监听保存。

## 首次配置

需要 macOS、Python 3.9 或更新版本，以及对目标文档有编辑权限的腾讯文档 MCP Token。

在项目目录运行以下命令，然后编辑复制出来的 `config.json`。

```sh
cp -n config.example.json config.json
```

| 字段 | 填写内容 |
| --- | --- |
| `source_file` | 本地 `.xlsx` 的路径。支持绝对路径、`~/` 和相对于配置文件的路径。 |
| `source_sheet` | 本地 Excel 底部的工作表名称。 |
| `file_id` | 腾讯文档链接中 `/sheet/` 后面的文档 ID。 |
| `sheet_id` | 目标工作表链接的 `tab=` 参数。保留前导零，并用 JSON 字符串填写。 |
| `target_sheet` | 腾讯文档底部的目标工作表名称，可以与本地名称不同。 |
| `header_row` | 表头所在行，从 1 开始。例如第一行是合并标题、第二行是列名，填写 `2`。 |
| `columns` | 从 A 列开始同步的列数。默认 `5` 表示 A:E。 |
| `row_fill_columns` | 同步行底色的最右列序号。例如 `columns=5`、`row_fill_columns=26` 时，F:Z 跟随本地行底色。省略此项时仅同步 `columns` 范围内的填色。 |
| `max_rows` | 同步允许的最大行数。程序会在本地或线上超出上限时报错。 |

例如链接 `https://docs.qq.com/sheet/SAMPLE_FILE_ID?tab=TAB123` 对应 `file_id` 为 `SAMPLE_FILE_ID`，`sheet_id` 为 `TAB123`。请先打开目标工作表再复制它的链接。

运行 `python3 sync_main.py --check-local` 检查 Excel 和配置。首次接入建议先运行下面的只读核对，检查终端显示的目标和生成的 `preflight.json`，再从另一个终端启用同步。

```sh
python3 sync_main.py
# 只读核对和备份通过后，从另一个终端运行
python3 sync_main.py --activate
```

## 双击启动和结束

- 双击项目内的「启动表格同步.command」，隐藏输入 Token。看到「后台进程已启动」后可以关闭窗口。状态变成「自动同步已开启」后，程序开始监听后续保存。
- 双击「结束表格同步.command」。程序会等待当前操作完成，检查并补传已保存的改动，然后显示最后成功同步时间。上传失败时会显示原因。
- 可以在桌面建立这两个文件的替身或符号链接，入口会从项目目录加载程序。Mac 重启后手动启动。

如果希望免输入启动，用 Xcode 或 macOS 命令行开发工具编译一次钥匙串助手。

```sh
xcrun swiftc -O -framework Security keychain_helper.swift -o keychain_helper
```

之后启动时输入一次 Token，输入 `y` 选择记住。通过在线只读核对后，程序将 Token 保存到本机钥匙串。后续启动会读取同一目标工作表的授权。直接回车则仅在本次进程内使用输入的 Token。

## 更换 Token

1. 双击「结束表格同步.command」，等进程退出。
2. 在项目目录运行 `python3 desktop_control.py start --new-token`，在终端隐藏输入新 Token。
3. 输入 `y` 可在只读核对通过后更新该目标的钥匙串记录。若临时使用新 Token，直接回车，下次仍会使用原来可用的钥匙串记录。

已记住的 Token 如果被腾讯文档以 HTTP 401 或 403 拒绝，结束后再启动会提示输入有效 Token。其他授权错误也可用上述步骤主动更换。

## 更改本地文件名、路径或表格

先结束同步并确认退出，再编辑 `config.json`。

| 要做的事 | 配置改法 |
| --- | --- |
| 同一文件改名或搬到别处 | 修改 `source_file`。如果本地工作表名称没变，保留 `source_sheet`。 |
| 换成另一份 Excel | 修改 `source_file` 并核对 `source_sheet`、`header_row`、`columns` 和 `max_rows`。 |
| 保留文件，只更换其中的工作表 | 修改 `source_sheet`，并核对表头行和列数。 |

保存配置后运行 `python3 sync_main.py --check-local`，确认输出指向正确文件，再重新启动。若仍写到原在线工作表，目标表头须与新源表头一致。表头不同的两份表格可先用新的空白在线工作表试跑。启动同步后，目标范围内的内容以新本地表格为准，线上多出的尾部记录会被清理。

## 更换在线表格

1. 结束同步并确认退出。
2. 打开新的腾讯文档工作表，修改 `file_id`、`sheet_id`、`target_sheet`。如果只在同一文档内换工作表，保留 `file_id`。
3. 检查新目标是空白表，或同一行的表头与本地一致。新目标按文档 ID 和工作表 ID 使用独立的钥匙串记录，首次接入时输入对新目标有编辑权限的 Token。
4. 先按首次配置中的只读方式核对链接、差异和备份，再启用写入。配置切换后，后续同步写到新目标。

## 同步范围和运行记录

- 内容及常用字体、填色、对齐、换行、行高、合并和冻结跟随本地文件。合并区域须位于所选范围内。列宽和边框以在线表为准。图片、图表、条件格式、数据验证、共享公式和数组公式不在同步范围。
- 启用 `row_fill_columns` 后，右侧已有列的底色会随插行、删行和重排行更新。程序保留在线原有的细黑边框，并在首轮导出核对该区域的颜色和边框。若目标单元格有其他边框样式，程序会提示其位置。
- 同步期间检测到线上内容被编辑会暂停。重新启动的首轮同步以本地文件为准。同步前的在线备份放在 `backups/`。
- `python3 sync_main.py --status` 查看运行状态。检查报告在 `preflight.json`、`last_sync.json` 和 `native_verification.json`。
- 运行 `python3 test_engine.py` 可用临时生成的表格和模拟接口离线回归。
