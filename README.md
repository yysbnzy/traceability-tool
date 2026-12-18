# 测试用例与需求溯源工具源码工程

## 文件说明

- `traceability_v3_1.py`：界面、溯源分析、筛选、统计及 Excel 导出。
- `xls_compat.py`：统一读取新旧 Excel，`.xls` 使用 xlrd，其余格式使用 openpyxl。
- `templates/`：系需、软需、系需+软需三个内置 Excel 模版。
- `requirements.txt`：运行和打包依赖。
- `打包.bat`：Windows 一键打包，自动内嵌模版，产物为 `dist/TraceabilityTool.exe`。

## 本地运行

```bat
python -m pip install -r requirements.txt
python traceability_v3_1.py
```

## 新增功能

优先在 `traceability_v3_1.py` 中修改：

- 界面控件：`create_ui`、`create_concat_config`。
- 文件加载：`select_case_file`、`select_req_file`。
- 核心分析：`analyze`。
- 工具模版输出：`export`。
- 自定义模版输出：`export_selected_template`、`_fill_detail_sheet`。
- ID 拆分：文件顶部的 `split_requirement_ids`。

新增第三方库时同步加入 `requirements.txt`，再执行 `打包.bat`。不要直接修改 EXE 字节码或内嵌归档。

## 当前已包含修复

- 用例文档固定读取 A～Z，支持后续列拼接。
- 支持顿号分隔需求 ID。
- 输入源需求数和去重总数按全部需求统计。
- 支持旧版 `.xls`，数字 ID 不会额外变成 `.0`。
- 用例文档分别配置系需 ID 列和软需 ID 列，至少选择一列即可分析。
- 支持工具、系需、软需、系需+软需四种单选导出模版。
- 自定义模版保留 Version、Help、Template History，填充 Summary，并追加“异常分析（发布需删除此页）”；正式发布前需删除该页。
- 三个模版的 Template History 统一为首行 `V1.0 / Released / 首版发布`，其余发布信息留空。
