"""测试用例与需求溯源工具 v3.1（可维护源码版）。"""
import re
import sys
import traceback
from copy import copy
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from xls_compat import load_workbook_compat

COLUMNS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
SOURCES = ("固定文本", "用例文档列", "需求文档列")


def split_requirement_ids(text):
    """拆分需求 ID，支持逗号、分号、顿号、斜杠、空白及换行。"""
    if text is None:
        return []
    normalized = re.sub(r"[，；。、/\s\n]+", ",", str(text))
    return [part.strip() for part in re.split(r"[,;/]+", normalized) if part.strip()]


def col_to_index(col):
    return ord(col) - ord("A")


def text_value(value):
    return str(value).strip() if value else ""


class TraceabilityTool:
    def __init__(self, root):
        self.root = root
        self.root.title("测试用例与需求溯源工具 v3.1")
        self.root.geometry("900x700")
        self.root.minsize(850, 650)
        self.case_file_path = None
        self.req_file_path = None
        self.case_wb = None
        self.req_wb = None
        self.concat_widgets = {}
        self.setup_styles()
        self.create_ui()

    def setup_styles(self):
        style = ttk.Style()
        style.configure("Title.TLabel", font=("Microsoft YaHei", 11, "bold"), foreground="#2c3e50")
        style.configure("Group.TLabelframe", font=("Microsoft YaHei", 10, "bold"))
        style.configure("Group.TLabelframe.Label", font=("Microsoft YaHei", 10, "bold"), foreground="#34495e")
        style.configure("Hint.TLabel", font=("Microsoft YaHei", 9), foreground="#7f8c8d")

    def create_ui(self):
        container = ttk.Frame(self.root, padding="12")
        container.pack(fill=tk.BOTH, expand=True)
        title = ttk.Frame(container)
        title.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(title, text="📊 测试用例与需求溯源工具", style="Title.TLabel").pack(side=tk.LEFT)
        ttk.Label(title, text="v3.1", style="Hint.TLabel").pack(side=tk.LEFT, padx=(10, 0))

        case_frame = ttk.LabelFrame(container, text="📄 用例文档配置", style="Group.TLabelframe", padding="8")
        case_frame.pack(fill=tk.X, pady=(0, 6))
        row = ttk.Frame(case_frame)
        row.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(row, text="文件路径:", width=10).pack(side=tk.LEFT)
        self.case_file_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.case_file_var).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        ttk.Button(row, text="📂 浏览", command=self.select_case_file, width=10).pack(side=tk.LEFT)
        row = ttk.Frame(case_frame)
        row.pack(fill=tk.X)
        ttk.Label(row, text="Sheet页:", width=10).pack(side=tk.LEFT)
        self.case_sheet = ttk.Combobox(row, values=["默认"], width=12, state="readonly")
        self.case_sheet.set("默认")
        self.case_sheet.pack(side=tk.LEFT, padx=(0, 20))
        ttk.Label(row, text="用例ID列:").pack(side=tk.LEFT)
        self.case_id_col = ttk.Combobox(row, values=list(COLUMNS), width=5, state="readonly")
        self.case_id_col.set("A")
        self.case_id_col.pack(side=tk.LEFT, padx=(5, 20))
        ttk.Label(row, text="系需ID列:").pack(side=tk.LEFT)
        self.case_system_req_col = ttk.Combobox(row, values=[""] + list(COLUMNS), width=4, state="readonly")
        self.case_system_req_col.set("")
        self.case_system_req_col.pack(side=tk.LEFT, padx=(5, 12))
        ttk.Label(row, text="软需ID列:").pack(side=tk.LEFT)
        self.case_software_req_col = ttk.Combobox(row, values=[""] + list(COLUMNS), width=4, state="readonly")
        self.case_software_req_col.set("")
        self.case_software_req_col.pack(side=tk.LEFT, padx=(5, 0))

        filter_frame = ttk.LabelFrame(container, text="🔍 溯源过滤配置", style="Group.TLabelframe", padding="8")
        filter_frame.pack(fill=tk.X, pady=(0, 6))
        row = ttk.Frame(filter_frame)
        row.pack(fill=tk.X, pady=(0, 5))
        ttk.Label(row, text="用例ID过滤:", width=10).pack(side=tk.LEFT)
        self.case_filter_prefix = ttk.Entry(row, width=30)
        self.case_filter_prefix.pack(side=tk.LEFT, padx=(0, 10))
        ttk.Label(row, text="(只显示此前缀开头的用例ID)", style="Hint.TLabel").pack(side=tk.LEFT)
        row = ttk.Frame(filter_frame)
        row.pack(fill=tk.X)
        ttk.Label(row, text="需求ID过滤:", width=10).pack(side=tk.LEFT)
        self.req_filter_prefix = ttk.Entry(row, width=30)
        self.req_filter_prefix.pack(side=tk.LEFT, padx=(0, 10))
        ttk.Label(row, text="(只显示此前缀开头的需求ID)", style="Hint.TLabel").pack(side=tk.LEFT)

        middle = ttk.Frame(container)
        middle.pack(fill=tk.X, expand=False, pady=(0, 6))
        middle.columnconfigure(0, weight=1)
        middle.columnconfigure(1, weight=1)
        left = ttk.LabelFrame(middle, text="🔗 用例ID拼接配置", style="Group.TLabelframe", padding="10")
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 5))
        right = ttk.LabelFrame(middle, text="🔗 需求ID拼接配置", style="Group.TLabelframe", padding="10")
        right.grid(row=0, column=1, sticky="nsew", padx=(5, 0))
        self.create_concat_config(left, "case")
        self.create_concat_config(right, "req")

        template_frame = ttk.LabelFrame(container, text="📤 导出模版选择", style="Group.TLabelframe", padding="8")
        template_frame.pack(fill=tk.X, pady=(0, 6))
        template_row = ttk.Frame(template_frame)
        template_row.pack(fill=tk.X)
        self.export_template_var = tk.StringVar(value="tool")
        for text, value in (("工具模版", "tool"), ("系需模版", "system"),
                            ("软需模版", "software"), ("系需+软需模版", "system_software")):
            ttk.Radiobutton(template_row, text=text, value=value,
                            variable=self.export_template_var).pack(side=tk.LEFT, padx=(0, 30))

        req_frame = ttk.LabelFrame(container, text="📄 需求文档配置（可选）", style="Group.TLabelframe", padding="8")
        req_frame.pack(fill=tk.X, pady=(0, 6))
        row = ttk.Frame(req_frame)
        row.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(row, text="文件路径:", width=10).pack(side=tk.LEFT)
        self.req_file_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.req_file_var).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        ttk.Button(row, text="📂 浏览", command=self.select_req_file, width=10).pack(side=tk.LEFT)
        row = ttk.Frame(req_frame)
        row.pack(fill=tk.X)
        ttk.Label(row, text="Sheet页:", width=10).pack(side=tk.LEFT)
        self.req_sheet = ttk.Combobox(row, values=["默认"], width=12, state="readonly")
        self.req_sheet.set("默认")
        self.req_sheet.pack(side=tk.LEFT, padx=(0, 20))
        ttk.Label(row, text="需求ID列:").pack(side=tk.LEFT)
        self.req_id_col = ttk.Combobox(row, values=list(COLUMNS), width=5, state="readonly")
        self.req_id_col.set("A")
        self.req_id_col.pack(side=tk.LEFT, padx=(5, 0))

        buttons = ttk.Frame(container)
        buttons.pack(fill=tk.X)
        ttk.Button(buttons, text="📖 使用说明", command=self.open_manual, width=12).pack(side=tk.LEFT)
        ttk.Button(buttons, text="❌ 退出", command=self.root.quit, width=12).pack(side=tk.RIGHT)
        ttk.Button(buttons, text="🚀 开始溯源分析", command=self.start_analysis, width=20).pack(side=tk.RIGHT, padx=(0, 10))

    def create_concat_config(self, parent, prefix):
        for field, label in (("prefix", "前缀来源:"), ("suffix", "后缀来源:")):
            frame = ttk.Frame(parent)
            frame.pack(fill=tk.X, pady=(0, 5))
            ttk.Label(frame, text=label, width=10).pack(side=tk.LEFT)
            source = ttk.Combobox(frame, values=SOURCES, width=12, state="readonly")
            source.set("固定文本")
            source.pack(side=tk.LEFT, padx=(0, 5))
            value_frame = ttk.Frame(frame)
            value_frame.pack(side=tk.LEFT, fill=tk.X, expand=True)
            value = ttk.Entry(value_frame, width=15)
            value.pack(fill=tk.X, expand=True)
            key = f"{prefix}_{field}"
            self.concat_widgets[key + "_source"] = source
            self.concat_widgets[key + "_value"] = value
            self.concat_widgets[key + "_frame"] = value_frame
            source.bind("<<ComboboxSelected>>", lambda _e, p=prefix, f=field: self.on_source_change(p, f))
        ttk.Label(parent, text="💡 示例: 前缀 + 原始ID + 后缀", style="Hint.TLabel", wraplength=350).pack(fill=tk.X)

    def on_source_change(self, prefix, field_type):
        key = f"{prefix}_{field_type}"
        source = self.concat_widgets[key + "_source"].get()
        frame = self.concat_widgets[key + "_frame"]
        for widget in frame.winfo_children():
            widget.destroy()
        if source == "固定文本":
            value = ttk.Entry(frame, width=15)
        else:
            value = ttk.Combobox(frame, values=list(COLUMNS), width=8, state="readonly")
            value.set("A")
        value.pack(fill=tk.X, expand=True)
        self.concat_widgets[key + "_value"] = value

    def get_concat_value(self, prefix, field_type, case_row, req_row):
        key = f"{prefix}_{field_type}"
        source = self.concat_widgets[key + "_source"].get()
        widget = self.concat_widgets[key + "_value"]
        if source == "固定文本":
            return widget.get().strip()
        if source == "用例文档列":
            return text_value(case_row[col_to_index(widget.get())]) if case_row and len(case_row) > col_to_index(widget.get()) else ""
        if source == "需求文档列" and self.req_wb:
            return text_value(req_row[col_to_index(widget.get())]) if req_row and len(req_row) > col_to_index(widget.get()) else ""
        return ""

    def select_case_file(self):
        path = filedialog.askopenfilename(title="选择用例文档", filetypes=self._file_types())
        if path:
            try:
                self.case_wb = load_workbook_compat(path, read_only=True, data_only=True)
                self.case_file_path = path
                self.case_file_var.set(path)
                sheets = list(self.case_wb.sheetnames)
                self.case_sheet.config(values=sheets)
                if sheets:
                    self.case_sheet.set("默认")
            except Exception as exc:
                messagebox.showerror("错误", f"加载用例文档失败: {exc}")

    def select_req_file(self):
        path = filedialog.askopenfilename(title="选择需求文档", filetypes=self._file_types())
        if path:
            try:
                self.req_wb = load_workbook_compat(path, read_only=True, data_only=True)
                self.req_file_path = path
                self.req_file_var.set(path)
                sheets = list(self.req_wb.sheetnames)
                self.req_sheet.config(values=sheets)
                if sheets:
                    self.req_sheet.set("默认")
            except Exception as exc:
                messagebox.showerror("错误", f"加载需求文档失败: {exc}")

    @staticmethod
    def _file_types():
        return [("Excel文件", "*.xlsx *.xls *.xlsm *.xltx *.xltm"), ("所有文件", "*.*")]

    @staticmethod
    def _sheet(workbook, selector):
        selected = selector.get()
        return workbook[selected] if selected and selected != "默认" else workbook.active

    def start_analysis(self):
        if not self.case_file_path:
            messagebox.showerror("错误", "请选择用例文档")
            return
        sources = [self.concat_widgets[f"{p}_{f}_source"].get() for p in ("case", "req") for f in ("prefix", "suffix")]
        if "需求文档列" in sources and not self.req_wb:
            messagebox.showwarning("提示", "您选择了'需求文档列'作为来源，但未上传需求文档。\n请先上传需求文档，或修改来源为其他选项。")
            return
        system_col = self.case_system_req_col.get()
        software_col = self.case_software_req_col.get()
        if not system_col and not software_col:
            messagebox.showwarning("提示", "请至少选择系需ID列或软需ID列。")
            return
        try:
            result = self.analyze(
                col_to_index(self.case_id_col.get()),
                col_to_index(system_col) if system_col else None,
                col_to_index(software_col) if software_col else None,
                col_to_index(self.req_id_col.get()),
            )
            if result:
                messagebox.showinfo("完成", "✅ 溯源分析已完成！")
        except Exception as exc:
            messagebox.showerror("错误", f"分析失败: {exc}")
            traceback.print_exc()

    def analyze(self, case_id_idx, system_req_idx, software_req_idx, req_id_idx):
        case_to_reqs, case_to_reqs_raw, req_to_cases = {}, {}, {}
        case_to_original_reqs = {}
        concat_case_map, concat_req_map = {}, {}
        unique_case_ids, all_req_ids_in_case_doc, unique_orphan_req_ids = set(), set(), set()
        typed = {
            "system": ({}, {}),
            "software": ({}, {}),
        }
        case_ws = self._sheet(self.case_wb, self.case_sheet)
        req_data_cache = {}
        req_ws = None
        if self.req_wb:
            req_ws = self._sheet(self.req_wb, self.req_sheet)
            for idx, row in enumerate(req_ws.iter_rows(min_row=2, values_only=True), start=2):
                req_id = text_value(row[req_id_idx]) if len(row) > req_id_idx else ""
                if req_id and req_id != "None":
                    req_data_cache[req_id] = row
                req_data_cache[f"__row_{idx}"] = row

        for idx, row in enumerate(case_ws.iter_rows(min_row=2, max_col=26, values_only=True), start=2):
            case_id = text_value(row[case_id_idx])
            system_req_ids = split_requirement_ids(row[system_req_idx]) if system_req_idx is not None else []
            software_req_ids = split_requirement_ids(row[software_req_idx]) if software_req_idx is not None else []
            req_ids = list(dict.fromkeys(system_req_ids + software_req_ids))
            if (not case_id or case_id == "None") and not req_ids:
                continue
            req_row = req_data_cache.get(req_ids[0]) if req_ids and self.req_wb else None
            if req_row is None:
                req_row = req_data_cache.get(f"__row_{idx}")
            case_prefix = self.get_concat_value("case", "prefix", row, req_row)
            case_suffix = self.get_concat_value("case", "suffix", row, req_row)
            valid_case = bool(case_id and case_id != "None")
            if valid_case:
                concat_case_map[case_id] = f"{case_prefix}{case_id}{case_suffix}"
                unique_case_ids.add(case_id)
                case_to_reqs.setdefault(case_id, set())
                case_to_reqs_raw.setdefault(case_id, set())
                case_to_original_reqs.setdefault(case_id, set())
                for case_map, _ in typed.values():
                    case_map.setdefault(case_id, set())

            for kind, ids in (("system", system_req_ids), ("software", software_req_ids)):
                typed_case_map, typed_req_map = typed[kind]
                for req_id in ids:
                    if valid_case:
                        typed_case_map[case_id].add(req_id)
                        typed_req_map.setdefault(req_id, set()).add(case_id)
                    else:
                        typed_req_map.setdefault(req_id, set())

            for req_id in req_ids:
                req_prefix = self.get_concat_value("req", "prefix", row, req_row)
                req_suffix = self.get_concat_value("req", "suffix", row, req_row)
                concat_req_map[req_id] = f"{req_prefix}{req_id}{req_suffix}"
                if not valid_case:
                    unique_orphan_req_ids.add(req_id)
                all_req_ids_in_case_doc.add(req_id)
                req_to_cases.setdefault(req_id, set())
                if valid_case:
                    req_to_cases[req_id].add(case_id)
                    case_to_reqs[case_id].add(req_id)
                    case_to_reqs_raw[case_id].add(req_id)
                    case_to_original_reqs[case_id].add(req_id)

        all_req_ids_raw = set()
        if req_ws:
            for row in req_ws.iter_rows(min_row=2, max_col=req_id_idx + 1, values_only=True):
                req_id = text_value(row[req_id_idx]) if len(row) > req_id_idx else ""
                if req_id and req_id != "None":
                    all_req_ids_raw.add(req_id)
        missing_case_reqs = all_req_ids_raw - set(req_to_cases)
        case_to_reqs_raw_full = dict(case_to_reqs_raw)
        req_to_cases_full = dict(req_to_cases)
        case_filter = self._clean_filter(self.case_filter_prefix.get())
        req_filter = self._clean_filter(self.req_filter_prefix.get())
        case_filtered_out, case_filtered_original, req_filtered_out, req_filtered_original = {}, {}, {}, {}

        if case_filter:
            case_filtered_out = {c: r for c, r in case_to_reqs.items() if not c.startswith(case_filter)}
            case_filtered_original = {c: case_to_original_reqs.get(c, set()) for c in case_filtered_out}
            case_to_reqs = {c: r for c, r in case_to_reqs.items() if c.startswith(case_filter)}
            case_to_reqs_raw = {c: r for c, r in case_to_reqs_raw.items() if c.startswith(case_filter)}
            req_to_cases = {r: cs for r, cases in req_to_cases.items() if (cs := {c for c in cases if c.startswith(case_filter)})}
        if req_filter:
            for case_id, reqs in list(case_to_reqs.items()):
                if not {r for r in reqs if r.startswith(req_filter)} and case_id not in case_filtered_out:
                    req_filtered_out[case_id] = reqs
                    req_filtered_original[case_id] = case_to_original_reqs.get(case_id, set())
            req_to_cases = {r: cs for r, cs in req_to_cases.items() if r.startswith(req_filter)}
            case_to_reqs = {c: rs for c, reqs in case_to_reqs.items() if (rs := {r for r in reqs if r.startswith(req_filter)})}
            case_to_reqs_raw = {c: rs for c, reqs in case_to_reqs_raw.items() if (rs := {r for r in reqs if r.startswith(req_filter)})}

        # 自定义模版沿用同样的原始ID前缀过滤规则。
        filtered_typed = {}
        for kind, (typed_case_map, _) in typed.items():
            filtered_cases = {
                case_id: {r for r in reqs if not req_filter or r.startswith(req_filter)}
                for case_id, reqs in typed_case_map.items()
                if not case_filter or case_id.startswith(case_filter)
            }
            filtered_cases = {c: reqs for c, reqs in filtered_cases.items() if reqs}
            filtered_reqs = {}
            for case_id, reqs in filtered_cases.items():
                for req_id in reqs:
                    filtered_reqs.setdefault(req_id, set()).add(case_id)
            filtered_typed[kind] = (filtered_cases, filtered_reqs)

        output_path = filedialog.asksaveasfilename(title="保存分析结果", defaultextension=".xlsx", filetypes=[("Excel文件", "*.xlsx")])
        if not output_path:
            return None
        source_case_map = case_to_reqs_raw_full or case_to_reqs_raw
        source_req_map = req_to_cases_full or req_to_cases
        orphan_cases = [c for c, reqs in source_case_map.items() if not reqs]
        orphan_reqs = [r for r, cases in source_req_map.items() if not cases]
        traceability_entries = len([c for c, reqs in case_to_reqs.items() if reqs])
        case_output = traceability_entries + len(orphan_cases) + len(case_filtered_out) + len(req_filtered_out)
        req_output = len(set(req_to_cases) | set(orphan_reqs) | missing_case_reqs)
        validation_errors = []
        if len(unique_case_ids) != case_output:
            validation_errors.append(f"用例数据校验失败：输入去重用例({len(unique_case_ids)}) ≠ 输出({case_output})")
        if len(all_req_ids_raw) != req_output:
            validation_errors.append(f"需求数据校验失败：输入去重需求({len(all_req_ids_raw)}) ≠ 输出({req_output})")
        if validation_errors:
            messagebox.showerror("数据校验失败", "数据完整性校验失败！\n\n" + "\n".join(validation_errors) + "\n\n请检查数据或联系开发人员。")
        anomaly_entries = len(orphan_cases) + len(case_filtered_out) + len(req_filtered_out) + len(orphan_reqs)
        total_input_unique = len(unique_case_ids) + len(all_req_ids_in_case_doc)
        anomaly_data = {
            "orphan_cases": orphan_cases,
            "orphan_reqs": orphan_reqs,
            "case_filtered_original": case_filtered_original,
            "req_filtered_original": req_filtered_original,
        }
        template = self.export_template_var.get()
        if template == "tool":
            self.export(output_path, case_to_reqs, case_to_reqs_raw, req_to_cases, all_req_ids_raw, missing_case_reqs,
                        case_to_reqs_raw_full, req_to_cases_full, case_filtered_out, case_filtered_original,
                        req_filtered_out, req_filtered_original, validation_errors, total_input_unique,
                        traceability_entries, anomaly_entries, unique_case_ids, unique_orphan_req_ids,
                        all_req_ids_in_case_doc, concat_case_map, concat_req_map)
        else:
            self.export_selected_template(output_path, template, filtered_typed,
                                          concat_case_map, concat_req_map, anomaly_data)
        return output_path

    @staticmethod
    def _clean_filter(value):
        value = value.strip()
        for char in ("\n", "\r", "\t", "\u200b"):
            value = value.replace(char, "")
        return value

    @staticmethod
    def _template_path(filename):
        base_dir = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
        return base_dir / "templates" / filename

    @staticmethod
    def _fill_detail_sheet(ws, source_to_targets, concat_source_map, concat_target_map):
        """填充明细页：来源 ID 纵向合并，目标 ID 每行一个。"""
        reserved_last_row = ws.max_row
        for merged_range in list(ws.merged_cells.ranges):
            if merged_range.min_row >= 3:
                ws.unmerge_cells(str(merged_range))

        # 清除模版预留区域中的示例值，但保留 Version、表头和原有样式。
        for row in ws.iter_rows(min_row=3, max_row=reserved_last_row, min_col=1, max_col=2):
            for cell in row:
                cell.value = None

        data_alignment = Alignment(horizontal="center", vertical="center")
        current_row = 3
        for source_id in sorted(source_to_targets):
            target_ids = sorted(source_to_targets[source_id])
            if not target_ids:
                continue
            start_row = current_row
            for target_id in target_ids:
                # 超过模版预留行时，沿用第 3 行的样式与行高。
                if current_row > reserved_last_row:
                    for col in (1, 2):
                        ws.cell(current_row, col)._style = copy(ws.cell(3, col)._style)
                    ws.row_dimensions[current_row].height = ws.row_dimensions[3].height
                source_cell = ws.cell(current_row, 1, concat_source_map.get(source_id, source_id))
                target_cell = ws.cell(current_row, 2, concat_target_map.get(target_id, target_id))
                source_cell.alignment = data_alignment
                target_cell.alignment = data_alignment
                current_row += 1
            if current_row - start_row > 1:
                ws.merge_cells(start_row=start_row, start_column=1,
                               end_row=current_row - 1, end_column=1)

    @staticmethod
    def _append_anomaly_sheet(wb, anomaly_data):
        ws = wb.create_sheet("异常分析（发布需删除此页）")
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        thin = Side(style="thin")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for col, value in enumerate(("异常类型", "ID", "说明"), 1):
            cell = ws.cell(1, col, value)
            cell.font, cell.fill, cell.border, cell.alignment = header_font, header_fill, border, center

        orphan_cases = anomaly_data.get("orphan_cases", [])
        orphan_reqs = anomaly_data.get("orphan_reqs", [])
        case_filtered_original = anomaly_data.get("case_filtered_original", {})
        req_filtered_original = anomaly_data.get("req_filtered_original", {})
        rows = (
            [("孤儿用例", case_id, "该用例未关联任何需求") for case_id in sorted(orphan_cases)]
            + [("用例被过滤", case_id,
                "用例ID不符合过滤条件: " + ", ".join(sorted(case_filtered_original.get(case_id, set()))))
               for case_id in sorted(case_filtered_original)]
            + [("需求被过滤", case_id,
                "关联需求全部不符合过滤条件: " + ", ".join(sorted(req_filtered_original.get(case_id, set()))))
               for case_id in sorted(req_filtered_original)]
            + [("孤儿需求", req_id, "该需求在用例文档中被引用，但无实际关联用例")
               for req_id in sorted(orphan_reqs)]
        )
        for row_idx, values in enumerate(rows, 2):
            for col, value in enumerate(values, 1):
                ws.cell(row_idx, col, value)
        ws.column_dimensions["A"].width = 20
        ws.column_dimensions["B"].width = 35
        ws.column_dimensions["C"].width = 70
        ws.freeze_panes = "A2"

    def export_selected_template(self, output_path, template, filtered_typed,
                                 concat_case_map, concat_req_map, anomaly_data):
        filenames = {
            "system": "系需模版.xlsx",
            "software": "软需模版.xlsx",
            "system_software": "系需+软需模版.xlsx",
        }
        if template not in filenames:
            raise ValueError(f"未知导出模版：{template}")
        template_path = self._template_path(filenames[template])
        if not template_path.exists():
            raise FileNotFoundError(f"未找到内置模版：{template_path}")

        wb = load_workbook(template_path)
        system_cases, system_reqs = filtered_typed["system"]
        software_cases, software_reqs = filtered_typed["software"]
        sheet_configs = (
            ("SE RD to System Test Spec ", system_reqs, concat_req_map, concat_case_map,
             "SE RD  to  System Test Spec "),
            ("System Test Spec to SE RD", system_cases, concat_case_map, concat_req_map,
             "System Test Spec  to  SE RD"),
            ("SW RD to Software Spec ", software_reqs, concat_req_map, concat_case_map,
             "SW RD to Software Spec "),
            ("Software Test Spec to SW RD", software_cases, concat_case_map, concat_req_map,
             "Software Test Spec to SW RD"),
        )
        summary = wb["Summary"]
        for sheet_name, mapping, source_map, target_map, summary_label in sheet_configs:
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]
            for row in ws.iter_rows(min_row=1, max_row=2, max_col=2):
                for cell in row:
                    if isinstance(cell.value, str):
                        cell.value = cell.value.replace("V1.0#", "")
            self._fill_detail_sheet(ws, mapping, source_map, target_map)
            unique_count = len(mapping)
            for row_idx in range(2, summary.max_row + 1):
                label = summary.cell(row_idx, 1).value
                if isinstance(label, str) and label.strip() == summary_label.strip():
                    summary.cell(row_idx, 2, unique_count)
                    summary.cell(row_idx, 3).value = None
                    summary.cell(row_idx, 4).value = None
                    summary.cell(row_idx, 5, unique_count)
                    for col in range(2, 6):
                        summary.cell(row_idx, col).alignment = Alignment(
                            horizontal="center", vertical="center")
                    break

        self._append_anomaly_sheet(wb, anomaly_data)
        try:
            wb.save(output_path)
            print(f"溯源分析完成，结果已保存至：{output_path}")
        except PermissionError:
            messagebox.showerror("错误", f"无法保存文件，文件可能被占用：{output_path}")
        except Exception as exc:
            messagebox.showerror("错误", f"保存文件失败：{exc}")

    def export(self, output_path, case_to_reqs, case_to_reqs_raw, req_to_cases, all_req_ids_raw,
               missing_case_reqs, case_to_reqs_raw_full, req_to_cases_full, case_filtered_out,
               case_filtered_original, req_filtered_out, req_filtered_original, validation_errors,
               total_valid_rows, traceability_entries, anomaly_entries, unique_case_ids,
               unique_orphan_req_ids, all_req_ids_in_case_doc, concat_case_map, concat_req_map):
        wb = Workbook()
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        thin = Side(style="thin")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        left = Alignment(horizontal="left", vertical="center", wrap_text=True)

        def header(ws, row, columns):
            for col, value in enumerate(columns, 1):
                cell = ws.cell(row, col, value)
                cell.font, cell.fill, cell.border, cell.alignment = header_font, header_fill, border, center

        ws = wb.active
        ws.title = "双向溯源表-合并版"
        header(ws, 1, ["用例ID", "关联需求ID", "", "需求ID", "关联用例ID"])
        sorted_cases = sorted(c for c, reqs in case_to_reqs.items() if reqs)
        sorted_reqs = sorted(r for r, cases in req_to_cases.items() if cases)
        current = 2
        for case_id in sorted_cases:
            reqs = sorted(case_to_reqs[case_id])
            start = current
            for req_id in reqs:
                ws.cell(current, 1, concat_case_map.get(case_id, case_id))
                ws.cell(current, 2, concat_req_map.get(req_id, req_id))
                current += 1
            if current - start > 1:
                ws.merge_cells(start_row=start, start_column=1, end_row=current - 1, end_column=1)
        req_row = 2
        for req_id in sorted_reqs:
            cases = sorted(req_to_cases[req_id])
            start = req_row
            for case_id in cases:
                ws.cell(req_row, 4, concat_req_map.get(req_id, req_id))
                ws.cell(req_row, 5, concat_case_map.get(case_id, case_id))
                req_row += 1
            if req_row - start > 1:
                ws.merge_cells(start_row=start, start_column=4, end_row=req_row - 1, end_column=4)
        for row in ws.iter_rows(min_row=1, max_row=max(current, req_row) - 1, max_col=5):
            for cell in row:
                cell.border = border
                if cell.row > 1:
                    cell.alignment = left if cell.column in (2, 5) else center
        stats_col = 7
        ws.cell(1, stats_col, "去重统计").font = Font(bold=True, size=11)
        for i, (name, value) in enumerate((("去重用例数", len(sorted_cases)), ("去重需求数", len(sorted_reqs)), ("总关联数", sum(len(case_to_reqs[c]) for c in sorted_cases))), 2):
            ws.cell(i, stats_col, name)
            ws.cell(i, stats_col + 1, value)
        for col in "ABDE":
            ws.column_dimensions[col].width = 30

        ws = wb.create_sheet("双向溯源表-逗号版")
        header(ws, 1, ["用例ID", "关联需求ID", "", "需求ID", "关联用例ID"])
        for idx, case_id in enumerate(sorted_cases, 2):
            ws.cell(idx, 1, concat_case_map.get(case_id, case_id))
            ws.cell(idx, 2, ", ".join(concat_req_map.get(r, r) for r in sorted(case_to_reqs[case_id])))
        for idx, req_id in enumerate(sorted_reqs, 2):
            ws.cell(idx, 4, concat_req_map.get(req_id, req_id))
            ws.cell(idx, 5, ", ".join(concat_case_map.get(c, c) for c in sorted(req_to_cases[req_id])))
        for col in "ABDE":
            ws.column_dimensions[col].width = 45

        ws = wb.create_sheet("输入源")
        header(ws, 1, ["用例ID", "系需ID", "软需ID"])
        case_ws = self._sheet(self.case_wb, self.case_sheet)
        case_col = col_to_index(self.case_id_col.get())
        system_col = self.case_system_req_col.get()
        software_col = self.case_software_req_col.get()
        system_req_col = col_to_index(system_col) if system_col else None
        software_req_col = col_to_index(software_col) if software_col else None
        output_row = 2
        for row in case_ws.iter_rows(min_row=2, max_col=26, values_only=True):
            case_val = text_value(row[case_col])
            system_val = text_value(row[system_req_col]) if system_req_col is not None else ""
            software_val = text_value(row[software_req_col]) if software_req_col is not None else ""
            if any(value and value != "None" for value in (case_val, system_val, software_val)):
                ws.cell(output_row, 1, case_val)
                ws.cell(output_row, 2, system_val)
                ws.cell(output_row, 3, software_val)
                output_row += 1
        for col in "ABC":
            ws.column_dimensions[col].width = 35

        source_case_map = case_to_reqs_raw_full or case_to_reqs_raw
        source_req_map = req_to_cases_full or req_to_cases
        orphan_cases = [c for c, reqs in source_case_map.items() if not reqs]
        orphan_reqs = [r for r, cases in source_req_map.items() if not cases]
        ws = wb.create_sheet("异常分析")
        header(ws, 1, ["异常类型", "ID", "说明"])
        rows = ([("孤儿用例", c, "该用例未关联任何需求") for c in sorted(orphan_cases)] +
                [("用例被过滤", c, "用例ID不符合过滤条件: " + ", ".join(sorted(case_filtered_original.get(c, set())))) for c in sorted(case_filtered_out)] +
                [("需求被过滤", c, "关联需求全部不符合过滤条件: " + ", ".join(sorted(req_filtered_original.get(c, set())))) for c in sorted(req_filtered_out)] +
                [("孤儿需求", r, "该需求在用例文档中被引用，但无实际关联用例") for r in sorted(orphan_reqs)])
        for idx, values in enumerate(rows, 2):
            for col, value in enumerate(values, 1):
                ws.cell(idx, col, value)
        for col in "ABC":
            ws.column_dimensions[col].width = 35

        ws = wb.create_sheet("需求缺失用例")
        header(ws, 1, ["需求ID", "状态", "说明"])
        for idx, req_id in enumerate(sorted(missing_case_reqs), 2):
            ws.cell(idx, 1, req_id)
            ws.cell(idx, 2, "未覆盖")
            ws.cell(idx, 3, "该需求在需求文档中存在，但未在测试用例中体现")
        for col in "ABC":
            ws.column_dimensions[col].width = 40

        total_cases = len(unique_case_ids)
        linked_cases = sum(bool(reqs) for reqs in case_to_reqs_raw_full.values())
        total_reqs = len(all_req_ids_in_case_doc)
        linked_reqs = sum(bool(cases) for cases in req_to_cases_full.values())
        coverage = linked_reqs / len(all_req_ids_raw) * 100 if all_req_ids_raw else 0
        case_integrity = not any("用例数据" in e for e in validation_errors)
        req_integrity = not any("需求数据" in e for e in validation_errors)
        stats = [
            ("输入源去重用例数", total_cases, "用例文档中不重复的用例ID总数"),
            ("输入源去重需求数", total_reqs, "用例文档中不重复的需求ID总数（含孤儿需求）"),
            ("输入源去重总数", total_valid_rows, "用例文档中不重复用例ID + 不重复需求ID总数"),
            ("", "", ""),
            ("双向溯源表去重用例数", traceability_entries, "过滤后双向溯源表中的用例数量（去重）"),
            ("双向溯源表去重需求数", len(sorted_reqs), "过滤后双向溯源表中的需求数量（去重）"),
            ("异常分析表条目数", anomaly_entries, "异常分析表中所有异常条目总数"),
            ("输出数据总计", traceability_entries + anomaly_entries, "双向溯源表 + 异常分析表"),
            ("", "", ""),
            ("总用例数", total_cases, "用例文档中用例ID非空的总数"),
            ("双向关联用例数", linked_cases, "有关联需求的用例数"),
            ("孤儿用例数", len(orphan_cases), "未关联任何需求的用例数"),
            ("用例被过滤数", len(case_filtered_out), "用例ID不符合过滤条件的用例数"),
            ("需求被过滤用例数", len(req_filtered_out), "关联需求全部被过滤的用例数"),
            ("", "", ""),
            ("用例中引用需求数", total_reqs, "用例文档中引用的需求ID总数"),
            ("双向关联需求数", linked_reqs, "有关联用例的需求数"),
            ("孤儿需求数", len(orphan_reqs), "有用例ID为空但引用的需求数"),
            ("", "", ""),
            ("需求文档总需求数", len(all_req_ids_raw), "需求文档中的需求总数"),
            ("需求缺失用例数", len(missing_case_reqs), "需求文档中有但用例未覆盖的需求数"),
            ("需求覆盖率", f"{coverage:.1f}%", "已覆盖需求数/需求文档总需求数"),
        ]
        ws = wb.create_sheet("统计汇总")
        header(ws, 1, ["统计项", "数量", "说明"])
        for idx, values in enumerate(stats, 2):
            for col, value in enumerate(values, 1):
                ws.cell(idx, col, value)
        row = len(stats) + 3
        ws.cell(row, 1, "数据完整性校验")
        ws.cell(row, 2, "通过" if not validation_errors else "失败")
        ws.cell(row, 3, f"用例校验: {'通过' if case_integrity else '失败'}  需求校验: {'通过' if req_integrity else '失败'}")
        for idx, error in enumerate(validation_errors, row + 1):
            ws.cell(idx, 1, "校验错误")
            ws.cell(idx, 3, error)
        for col in "ABC":
            ws.column_dimensions[col].width = 45
        try:
            wb.save(output_path)
            print(f"溯源分析完成，结果已保存至：{output_path}")
        except PermissionError:
            messagebox.showerror("错误", f"无法保存文件，文件可能被占用：{output_path}")
        except Exception as exc:
            messagebox.showerror("错误", f"保存文件失败：{exc}")

    def open_manual(self):
        window = tk.Toplevel(self.root)
        window.title("📖 使用说明")
        window.geometry("700x520")
        text = tk.Text(window, wrap=tk.WORD, font=("Microsoft YaHei", 10), padx=10, pady=10)
        text.pack(fill=tk.BOTH, expand=True)
        text.insert(tk.END, """【快速上手】
1. 选择用例文档，支持 .xlsx、.xls、.xlsm、.xltx、.xltm。
2. 设置 Sheet、用例ID列，并至少选择系需ID列或软需ID列；数据从第2行开始。
3. 可选：导入需求文档，用于计算需求覆盖率和缺失用例。
4. 选择工具、系需、软需或系需+软需导出模版。
5. 可选：设置前后缀与过滤条件。过滤匹配原始ID，拼接仅用于溯源表展示。
6. 点击开始分析并选择输出位置。

【分隔符】多个需求支持逗号、分号、顿号、斜杠、空白和换行。
【读取范围】用例文档固定读取 A～Z 列，拼接内容可来自后续列。
【工具模版输出】合并版、逗号版、输入源、异常分析、需求缺失用例、统计汇总。
【自定义模版输出】保留原工作表，填充双向明细及 Summary，并追加“异常分析（发布需删除此页）”。
【发布前检查】正式发布系需、软需或系需+软需文档前，请删除“异常分析（发布需删除此页）”工作表。
""")
        text.config(state=tk.DISABLED)
        ttk.Button(window, text="关闭", command=window.destroy).pack(pady=8)


def main():
    root = tk.Tk()
    TraceabilityTool(root)
    root.mainloop()


if __name__ == "__main__":
    main()
