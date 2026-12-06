# -*- coding: utf-8 -*-
"""
SNP 重测数据统计工具——Windows 图形界面。

功能：
1. 选择总文件夹，递归读取 .s3p/.s5p 文件；
2. 用表格配置多个 S 参数，以及每个参数各自的一个或多个频段；
3. 严格按“起始频率 + N × 步进”读取实际离散频点，包含起止点，不插值；
4. 分别统计各 S 参数、各频段的最小值或最大值；
5. 支持按一级子文件夹独立批处理并分别生成 Excel；
6. 后台处理、实时日志，单个文件失败不会中断其他文件。

本程序不依赖 scikit-rf（skrf），不会修改原始 SNP 文件。
"""

from __future__ import annotations

import contextlib
import logging
import math
import os
from pathlib import Path
import queue
import re
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import snp_core


APP_NAME = "SNP 重测数据统计工具"
APP_VERSION = "1.0.0"

# 默认配置与原脚本一致：S31 和 S32 分别统计各自的频段，步进均为 1 MHz。
DEFAULT_PARAMETER_ROWS = [
    {
        "parameter": "S31",
        "band_name": "4000_4400",
        "start": "4000",
        "end": "4400",
        "step": "1",
    },
    {
        "parameter": "S32",
        "band_name": "3700_3900",
        "start": "3700",
        "end": "3900",
        "step": "1",
    },
]

PARAMETER_PATTERN = re.compile(r"^S([1-5])([1-5])$")
INVALID_PREFIX_CHARACTERS = set('<>:"/\\|?*')
RESERVED_WINDOWS_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{number}" for number in range(1, 10)),
    *(f"LPT{number}" for number in range(1, 10)),
}


def parse_finite_float(value, field_name):
    """把界面输入转换为有限浮点数，并给出中文字段错误。"""
    try:
        number = float(str(value).strip())
    except (TypeError, ValueError) as exc:
        raise ValueError(f"{field_name}必须是数字") from exc

    if not math.isfinite(number):
        raise ValueError(f"{field_name}必须是有限数字")

    return number


def format_number(number):
    """以简洁文本显示频率，避免不必要的小数尾零。"""
    return f"{number:.12g}"


def normalize_s_parameter_label(text):
    """
    校验 S 参数标签。

    返回：（标准标签，端口对）。S31 对应（输出端口 3，输入端口 1）。
    ALL 是高级混合模式，对应 None；不能与其他 S 参数混用。
    """
    label = str(text).strip().upper().replace(" ", "")

    if label == "ALL":
        return "ALL", None

    match = PARAMETER_PATTERN.fullmatch(label)
    if not match:
        raise ValueError(
            f"S 参数 '{text}' 无效。请输入 S11～S55，例如 S13、S31、S51；"
            "高级混合模式可输入 ALL"
        )

    output_port, input_port = (int(value) for value in match.groups())
    return f"S{output_port}{input_port}", (output_port, input_port)


def normalize_parameter_row(row):
    """校验并规范化一条参数/频段配置。"""
    parameter, selection = normalize_s_parameter_label(row.get("parameter", ""))
    start = parse_finite_float(row.get("start", ""), "起始频率")
    end = parse_finite_float(row.get("end", ""), "结束频率")
    step = parse_finite_float(row.get("step", ""), "采样步进")

    if start >= end:
        raise ValueError(f"{parameter} 的起始频率必须小于结束频率")

    if step <= 0:
        raise ValueError(f"{parameter} 的采样步进必须大于 0")

    interval_count = (end - start) / step
    if not math.isclose(
        interval_count,
        round(interval_count),
        rel_tol=0.0,
        abs_tol=1e-9,
    ):
        raise ValueError(
            f"{parameter} 的频段 {format_number(start)}～{format_number(end)} MHz "
            f"不能按 {format_number(step)} MHz 整除，请调整起止频率或步进"
        )

    band_name = str(row.get("band_name", "")).strip()
    if not band_name:
        band_name = f"{format_number(start)}_{format_number(end)}"

    return {
        "parameter": parameter,
        "selection": selection,
        "band_name": band_name,
        "start": format_number(start),
        "end": format_number(end),
        "step": format_number(step),
        "start_value": start,
        "end_value": end,
        "step_value": step,
    }


def build_core_settings(
    parameter_rows,
    extreme_mode,
    recursive,
    batch_by_subfolder,
    zero_magnitude_db,
):
    """
    将图形界面的参数行转换为 snp_core 的全局配置字典。

    同一个 S 参数可以出现多行，每行代表一个独立频段；程序会自动合并为
    S_PARAMETER_BANDS={参数: [频段 1, 频段 2, ...]}。
    """
    if not parameter_rows:
        raise ValueError("请至少添加一条 S 参数和频段配置")

    if extreme_mode not in {"min", "max"}:
        raise ValueError("统计方式只能选择 min 或 max")

    normalized_rows = [normalize_parameter_row(row) for row in parameter_rows]
    zero_db = parse_finite_float(zero_magnitude_db, "零幅值替代值")
    labels = [row["parameter"] for row in normalized_rows]

    settings = {
        "EXTREME_MODE": extreme_mode,
        "RECURSIVE": bool(recursive),
        "BATCH_BY_SUBFOLDER": bool(batch_by_subfolder),
        "ZERO_MAGNITUDE_DB": zero_db,
    }

    if "ALL" in labels:
        if any(label != "ALL" for label in labels):
            raise ValueError("ALL 混合模式不能与其他 S 参数同时配置")

        settings.update({
            "S_PARAMETERS": None,
            "S_PARAMETER_BANDS": None,
            "BANDS": tuple(
                (
                    row["band_name"],
                    row["start_value"],
                    row["end_value"],
                    row["step_value"],
                )
                for row in normalized_rows
            ),
        })
        return settings

    selections = []
    seen_labels = set()
    parameter_bands = {}

    for row in normalized_rows:
        label = row["parameter"]

        if label not in seen_labels:
            seen_labels.add(label)
            selections.append(row["selection"])
            parameter_bands[label] = []

        parameter_bands[label].append((
            row["band_name"],
            row["start_value"],
            row["end_value"],
            row["step_value"],
        ))

    # 所有参数均有显式频段，因此全局 BANDS 设置为空元组即可。
    settings.update({
        "S_PARAMETERS": selections,
        "S_PARAMETER_BANDS": parameter_bands,
        "BANDS": (),
    })
    return settings


def apply_core_settings(settings):
    """把一份已校验的界面配置应用到处理核心。"""
    for name, value in settings.items():
        setattr(snp_core, name, value)


def validate_output_prefix(prefix):
    """校验 Windows Excel 文件名前缀。"""
    prefix = str(prefix).strip()

    if not prefix:
        raise ValueError("Excel 文件名前缀不能为空")

    if any(character in INVALID_PREFIX_CHARACTERS for character in prefix):
        raise ValueError('Excel 文件名前缀不能包含 < > : " / \\ | ? * 字符')

    if prefix.endswith("."):
        raise ValueError("Excel 文件名前缀不能以句点结尾")

    if prefix.split(".")[0].upper() in RESERVED_WINDOWS_NAMES:
        raise ValueError("Excel 文件名前缀不能使用 Windows 保留设备名")

    return prefix


class QueueLogHandler(logging.Handler):
    """把后台线程的 logging 日志安全地转发到界面事件队列。"""

    def __init__(self, event_queue):
        super().__init__()
        self.event_queue = event_queue

    def emit(self, record):
        try:
            self.event_queue.put(("log", self.format(record)))
        except Exception:
            self.handleError(record)


class QueueStream:
    """替代后台线程的 stdout/stderr，把 print 内容逐行送入界面日志。"""

    def __init__(self, event_queue):
        self.event_queue = event_queue
        self.buffer = ""

    def write(self, text):
        self.buffer += str(text)

        while "\n" in self.buffer:
            line, self.buffer = self.buffer.split("\n", 1)
            if line.strip():
                self.event_queue.put(("log", line.rstrip()))

        return len(text)

    def flush(self):
        if self.buffer.strip():
            self.event_queue.put(("log", self.buffer.strip()))
        self.buffer = ""


def processing_worker(input_dir, output_prefix, settings, event_queue):
    """工作线程入口：应用配置、执行批处理，并返回结构化结果。"""
    try:
        apply_core_settings(settings)
        snp_core.validate_configuration()

        if settings["S_PARAMETERS"] is None:
            logging.warning(
                "当前为 ALL 混合模式：每个频点先对全部 S 参数取最大 dB，"
                "再统计频段极值；不会分别输出各 S 参数"
            )
        else:
            logging.info("当前独立统计参数：%s", snp_core.describe_s_parameters())

        logging.info(
            "统计方式：%s；递归=%s；按一级子文件夹批量=%s",
            snp_core.describe_extreme_mode(),
            settings["RECURSIVE"],
            settings["BATCH_BY_SUBFOLDER"],
        )
        logging.info("输入文件夹：%s", input_dir)
        event_queue.put(("status", "正在读取 SNP、统计频点并生成 Excel……"))

        output_stream = QueueStream(event_queue)
        error_stream = QueueStream(event_queue)

        with contextlib.redirect_stdout(output_stream), contextlib.redirect_stderr(error_stream):
            reports = snp_core.run_batch(
                Path(input_dir),
                output_prefix=output_prefix,
            )

        output_stream.flush()
        error_stream.flush()
        event_queue.put(("done", {"reports": reports, "error": ""}))

    except Exception as exc:
        logging.exception("处理过程中发生未预期错误")
        event_queue.put(("done", {"reports": [], "error": str(exc)}))


class SnpGuiApp:
    """Tkinter 图形界面。所有控件事件只在主线程执行。"""

    def __init__(self, root):
        self.root = root
        self.event_queue = queue.Queue()
        self.parameter_rows = [dict(row) for row in DEFAULT_PARAMETER_ROWS]
        self.worker = None
        self.running = False
        self.closing = False
        self.last_output_dir = None
        self.controls_to_disable = []

        self.input_var = tk.StringVar()
        self.extreme_var = tk.StringVar(value="min")
        self.recursive_var = tk.BooleanVar(value=True)
        self.batch_var = tk.BooleanVar(value=True)
        self.output_prefix_var = tk.StringVar(value="SNP重测结果")
        self.zero_db_var = tk.StringVar(value="-300")
        self.status_var = tk.StringVar(value="就绪：请选择输入文件夹并检查参数配置")
        self.editor_vars = {
            "parameter": tk.StringVar(),
            "band_name": tk.StringVar(),
            "start": tk.StringVar(),
            "end": tk.StringVar(),
            "step": tk.StringVar(value="1"),
        }

        self._configure_window()
        self._build_ui()
        self._configure_logging()
        self._refresh_parameter_table(select_index=0)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.after(100, self._poll_events)

    def _configure_window(self):
        self.root.title(f"{APP_NAME} v{APP_VERSION}")
        self.root.geometry("1100x860")
        self.root.minsize(940, 740)

        style = ttk.Style(self.root)
        available_themes = style.theme_names()

        if sys.platform == "win32" and "vista" in available_themes:
            style.theme_use("vista")
        elif "clam" in available_themes:
            style.theme_use("clam")

        style.configure("Title.TLabel", font=("Microsoft YaHei UI", 17, "bold"))
        style.configure("Subtitle.TLabel", foreground="#555555")
        style.configure("Hint.TLabel", foreground="#555555")
        style.configure("Status.TLabel", foreground="#174A7C")
        style.configure("Run.TButton", font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("Treeview", rowheight=26)

    def _build_ui(self):
        main = ttk.Frame(self.root, padding=12)
        main.pack(fill="both", expand=True)
        main.columnconfigure(0, weight=1)
        main.rowconfigure(3, weight=3)
        main.rowconfigure(4, weight=2)

        header = ttk.Frame(main)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        ttk.Label(header, text=APP_NAME, style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text=(
                "支持 .s3p / .s5p｜多 S 参数独立频段｜严格离散采样｜"
                "最小值 / 最大值｜多文件夹独立 Excel"
            ),
            style="Subtitle.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        self._build_input_section(main)
        self._build_options_section(main)
        self._build_parameter_section(main)
        self._build_log_section(main)
        self._build_status_section(main)

    def _build_input_section(self, parent):
        frame = ttk.LabelFrame(parent, text="1. 输入与输出位置", padding=10)
        frame.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        frame.columnconfigure(1, weight=1)

        ttk.Label(frame, text="总文件夹：").grid(row=0, column=0, sticky="w")
        self.input_entry = ttk.Entry(frame, textvariable=self.input_var)
        self.input_entry.grid(row=0, column=1, sticky="ew", padx=6)

        self.browse_button = ttk.Button(frame, text="浏览…", command=self.browse_input_folder)
        self.browse_button.grid(row=0, column=2, padx=(0, 6))

        self.open_folder_button = ttk.Button(
            frame,
            text="打开输出目录",
            command=self.open_output_folder,
        )
        self.open_folder_button.grid(row=0, column=3)

        ttk.Label(
            frame,
            text=(
                "Excel 默认写入各 SNP 批次所在文件夹；原始 .s3p/.s5p 文件只读，不会被修改。"
            ),
            style="Hint.TLabel",
        ).grid(row=1, column=1, columnspan=3, sticky="w", pady=(6, 0))

        self.controls_to_disable.extend([
            (self.input_entry, "normal"),
            (self.browse_button, "normal"),
        ])

    def _build_options_section(self, parent):
        frame = ttk.LabelFrame(parent, text="2. 处理选项", padding=10)
        frame.grid(row=2, column=0, sticky="ew", pady=(0, 8))

        ttk.Label(frame, text="极值方式：").grid(row=0, column=0, sticky="w")
        self.extreme_combo = ttk.Combobox(
            frame,
            textvariable=self.extreme_var,
            values=("min", "max"),
            state="readonly",
            width=8,
        )
        self.extreme_combo.grid(row=0, column=1, sticky="w", padx=(0, 4))
        ttk.Label(frame, text="min=最小值，max=最大值", style="Hint.TLabel").grid(
            row=0, column=2, sticky="w", padx=(0, 18)
        )

        self.recursive_check = ttk.Checkbutton(
            frame,
            text="递归读取子目录",
            variable=self.recursive_var,
        )
        self.recursive_check.grid(row=0, column=3, sticky="w", padx=(0, 12))

        self.batch_check = ttk.Checkbutton(
            frame,
            text="每个一级子文件夹独立处理",
            variable=self.batch_var,
        )
        self.batch_check.grid(row=0, column=4, sticky="w")

        ttk.Label(frame, text="Excel 文件名前缀：").grid(row=1, column=0, sticky="w", pady=(9, 0))
        self.prefix_entry = ttk.Entry(
            frame,
            textvariable=self.output_prefix_var,
            width=24,
        )
        self.prefix_entry.grid(row=1, column=1, columnspan=2, sticky="w", pady=(9, 0))

        ttk.Label(frame, text="零幅值替代值（dB）：").grid(row=1, column=3, sticky="e", pady=(9, 0))
        self.zero_db_entry = ttk.Entry(frame, textvariable=self.zero_db_var, width=10)
        self.zero_db_entry.grid(row=1, column=4, sticky="w", pady=(9, 0))

        ttk.Label(
            frame,
            text="批量模式开启时，根目录直接存放的 SNP 会单独作为一批，不与子文件夹重复统计。",
            style="Hint.TLabel",
        ).grid(row=2, column=0, columnspan=5, sticky="w", pady=(7, 0))

        self.controls_to_disable.extend([
            (self.extreme_combo, "readonly"),
            (self.recursive_check, "normal"),
            (self.batch_check, "normal"),
            (self.prefix_entry, "normal"),
            (self.zero_db_entry, "normal"),
        ])

    def _build_parameter_section(self, parent):
        frame = ttk.LabelFrame(parent, text="3. S 参数与独立频段配置", padding=10)
        frame.grid(row=3, column=0, sticky="nsew", pady=(0, 8))
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(1, weight=1)

        ttk.Label(
            frame,
            text=(
                "S31 表示 PORT 1 输入、PORT 3 输出。同一 S 参数可添加多行以统计多个频段；"
                "ALL 为高级混合模式，且只能单独使用。"
            ),
            style="Hint.TLabel",
        ).grid(row=0, column=0, sticky="w", pady=(0, 6))

        table_frame = ttk.Frame(frame)
        table_frame.grid(row=1, column=0, sticky="nsew")
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)

        columns = ("parameter", "band_name", "start", "end", "step")
        self.parameter_table = ttk.Treeview(
            table_frame,
            columns=columns,
            show="headings",
            selectmode="browse",
            height=7,
        )
        headings = {
            "parameter": "S 参数",
            "band_name": "频段名称",
            "start": "起始频率（MHz）",
            "end": "结束频率（MHz）",
            "step": "采样步进（MHz）",
        }
        widths = {
            "parameter": 100,
            "band_name": 220,
            "start": 180,
            "end": 180,
            "step": 170,
        }

        for column in columns:
            self.parameter_table.heading(column, text=headings[column])
            self.parameter_table.column(
                column,
                width=widths[column],
                minwidth=80,
                anchor="center" if column == "parameter" else "w",
            )

        table_scroll = ttk.Scrollbar(
            table_frame,
            orient="vertical",
            command=self.parameter_table.yview,
        )
        self.parameter_table.configure(yscrollcommand=table_scroll.set)
        self.parameter_table.grid(row=0, column=0, sticky="nsew")
        table_scroll.grid(row=0, column=1, sticky="ns")
        self.parameter_table.bind("<<TreeviewSelect>>", self._on_parameter_selected)
        self.parameter_table.tag_configure("alternate", background="#F4F7FA")

        editor = ttk.Frame(frame)
        editor.grid(row=2, column=0, sticky="ew", pady=(9, 0))

        fields = ttk.Frame(editor)
        fields.pack(fill="x", expand=True)
        field_definitions = (
            ("parameter", "S 参数", 12),
            ("band_name", "频段名称（留空自动生成）", 22),
            ("start", "起始频率 MHz", 16),
            ("end", "结束频率 MHz", 16),
            ("step", "步进 MHz", 14),
        )

        for index, (key, label, width) in enumerate(field_definitions):
            fields.columnconfigure(index, weight=1)
            field = ttk.Frame(fields)
            field.grid(row=0, column=index, sticky="ew", padx=(0 if index == 0 else 4, 4))
            ttk.Label(field, text=label).pack(anchor="w")
            entry = ttk.Entry(
                field,
                textvariable=self.editor_vars[key],
                width=width,
            )
            entry.pack(fill="x", pady=(3, 0))
            self.controls_to_disable.append((entry, "normal"))

        buttons = ttk.Frame(editor)
        buttons.pack(fill="x", pady=(9, 0))
        self.add_button = ttk.Button(buttons, text="添加为新行", command=self.add_parameter_row)
        self.add_button.pack(side="left")
        self.update_button = ttk.Button(buttons, text="更新选中行", command=self.update_parameter_row)
        self.update_button.pack(side="left", padx=6)
        self.delete_button = ttk.Button(buttons, text="删除选中行", command=self.delete_parameter_row)
        self.delete_button.pack(side="left")
        self.defaults_button = ttk.Button(
            buttons,
            text="恢复默认参数",
            command=self.restore_default_parameters,
        )
        self.defaults_button.pack(side="left", padx=6)

        self.controls_to_disable.extend([
            (self.add_button, "normal"),
            (self.update_button, "normal"),
            (self.delete_button, "normal"),
            (self.defaults_button, "normal"),
        ])


    def _build_log_section(self, parent):
        frame = ttk.LabelFrame(parent, text="4. 实时处理日志", padding=8)
        frame.grid(row=4, column=0, sticky="nsew", pady=(0, 8))
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(1, weight=1)

        self.clear_log_button = ttk.Button(frame, text="清空日志", command=self.clear_log)
        self.clear_log_button.grid(row=0, column=0, sticky="e", pady=(0, 5))

        self.log_text = tk.Text(
            frame,
            height=10,
            wrap="word",
            state="disabled",
            font=("Consolas", 9),
            undo=False,
        )
        log_scroll = ttk.Scrollbar(frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_scroll.set)
        self.log_text.grid(row=1, column=0, sticky="nsew")
        log_scroll.grid(row=1, column=1, sticky="ns")

    def _build_status_section(self, parent):
        frame = ttk.Frame(parent)
        frame.grid(row=5, column=0, sticky="ew")
        frame.columnconfigure(1, weight=1)

        self.progress = ttk.Progressbar(frame, mode="indeterminate", length=190)
        self.progress.grid(row=0, column=0, sticky="w", padx=(0, 10))
        ttk.Label(frame, textvariable=self.status_var, style="Status.TLabel").grid(
            row=0, column=1, sticky="w"
        )
        self.start_button = ttk.Button(
            frame,
            text="开始处理",
            style="Run.TButton",
            command=self.start_processing,
        )
        self.start_button.grid(row=0, column=2, sticky="e", padx=(12, 0))

    def _configure_logging(self):
        self.log_handler = QueueLogHandler(self.event_queue)
        self.log_handler.setLevel(logging.INFO)
        self.log_handler.setFormatter(logging.Formatter(
            "%(asctime)s [%(levelname)s] %(message)s",
            datefmt="%H:%M:%S",
        ))
        root_logger = logging.getLogger()
        root_logger.setLevel(logging.INFO)
        root_logger.addHandler(self.log_handler)

    def _refresh_parameter_table(self, select_index=None):
        selected = self.parameter_table.selection() if hasattr(self, "parameter_table") else ()

        for item in self.parameter_table.get_children():
            self.parameter_table.delete(item)

        for index, row in enumerate(self.parameter_rows):
            self.parameter_table.insert(
                "",
                "end",
                iid=str(index),
                values=(
                    row["parameter"],
                    row["band_name"],
                    row["start"],
                    row["end"],
                    row["step"],
                ),
                tags=("alternate",) if index % 2 else (),
            )

        if select_index is None and selected:
            try:
                select_index = int(selected[0])
            except (TypeError, ValueError):
                select_index = None

        if select_index is not None and self.parameter_rows:
            select_index = max(0, min(int(select_index), len(self.parameter_rows) - 1))
            item = str(select_index)
            self.parameter_table.selection_set(item)
            self.parameter_table.focus(item)
            self.parameter_table.see(item)
            self._on_parameter_selected()

    def _on_parameter_selected(self, _event=None):
        selected = self.parameter_table.selection()
        if not selected:
            return

        index = int(selected[0])
        row = self.parameter_rows[index]

        for key, variable in self.editor_vars.items():
            variable.set(row[key])

    def _read_editor_row(self):
        row = {
            key: variable.get()
            for key, variable in self.editor_vars.items()
        }
        normalized = normalize_parameter_row(row)
        return {
            "parameter": normalized["parameter"],
            "band_name": normalized["band_name"],
            "start": normalized["start"],
            "end": normalized["end"],
            "step": normalized["step"],
        }

    def add_parameter_row(self):
        try:
            row = self._read_editor_row()
        except ValueError as exc:
            messagebox.showerror("参数配置错误", str(exc), parent=self.root)
            return

        self.parameter_rows.append(row)
        new_index = len(self.parameter_rows) - 1
        self._refresh_parameter_table(select_index=new_index)
        self.status_var.set(f"已添加 {row['parameter']} 的频段 {row['band_name']}")

    def update_parameter_row(self):
        selected = self.parameter_table.selection()
        if not selected:
            messagebox.showinfo("未选择配置", "请先在表格中选择要修改的行。", parent=self.root)
            return

        try:
            row = self._read_editor_row()
        except ValueError as exc:
            messagebox.showerror("参数配置错误", str(exc), parent=self.root)
            return

        index = int(selected[0])
        self.parameter_rows[index] = row
        self._refresh_parameter_table(select_index=index)
        self.status_var.set(f"已更新第 {index + 1} 行参数配置")

    def delete_parameter_row(self):
        selected = self.parameter_table.selection()
        if not selected:
            messagebox.showinfo("未选择配置", "请先在表格中选择要删除的行。", parent=self.root)
            return

        index = int(selected[0])
        removed = self.parameter_rows.pop(index)
        self._refresh_parameter_table(select_index=min(index, len(self.parameter_rows) - 1))
        self.status_var.set(f"已删除 {removed['parameter']} 的频段 {removed['band_name']}")

        if not self.parameter_rows:
            for variable in self.editor_vars.values():
                variable.set("")
            self.editor_vars["step"].set("1")

    def restore_default_parameters(self):
        self.parameter_rows = [dict(row) for row in DEFAULT_PARAMETER_ROWS]
        self._refresh_parameter_table(select_index=0)
        self.status_var.set("已恢复 S31 / S32 默认独立频段配置")

    def browse_input_folder(self):
        current = self.input_var.get().strip().strip("\"'")
        initial_dir = current if current and Path(current).is_dir() else str(Path.home())
        selected = filedialog.askdirectory(
            title="选择 SNP 总文件夹",
            initialdir=initial_dir,
            parent=self.root,
        )

        if selected:
            self.input_var.set(selected)
            self.last_output_dir = None
            self.status_var.set("已选择输入文件夹，请检查参数后开始处理")

    def open_output_folder(self):
        target = self.last_output_dir

        if target is None:
            raw_path = self.input_var.get().strip().strip("\"'")
            target = Path(raw_path).expanduser() if raw_path else None

        if target is None or not Path(target).is_dir():
            messagebox.showinfo(
                "输出目录不可用",
                "请先选择有效的输入文件夹，或完成一次 Excel 导出。",
                parent=self.root,
            )
            return

        try:
            target = str(Path(target).resolve())
            if sys.platform == "win32":
                os.startfile(target)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", target])
            else:
                subprocess.Popen(["xdg-open", target])
        except Exception as exc:
            messagebox.showerror("无法打开目录", str(exc), parent=self.root)

    def _collect_run_configuration(self):
        raw_path = self.input_var.get().strip().strip("\"'").strip()
        if not raw_path:
            raise ValueError("请先选择 SNP 总文件夹")

        input_dir = Path(raw_path).expanduser()
        if not input_dir.exists():
            raise ValueError(f"输入路径不存在：{input_dir}")
        if not input_dir.is_dir():
            raise ValueError(f"输入路径不是文件夹：{input_dir}")

        output_prefix = validate_output_prefix(self.output_prefix_var.get())
        settings = build_core_settings(
            parameter_rows=self.parameter_rows,
            extreme_mode=self.extreme_var.get(),
            recursive=self.recursive_var.get(),
            batch_by_subfolder=self.batch_var.get(),
            zero_magnitude_db=self.zero_db_var.get(),
        )
        return input_dir.resolve(), output_prefix, settings

    def start_processing(self):
        if self.running:
            return

        try:
            input_dir, output_prefix, settings = self._collect_run_configuration()
        except ValueError as exc:
            messagebox.showerror("无法开始处理", str(exc), parent=self.root)
            return

        self._set_running(True)
        self._append_log("─" * 80)
        self.status_var.set("正在校验配置并准备批处理……")
        self.worker = threading.Thread(
            target=processing_worker,
            args=(input_dir, output_prefix, settings, self.event_queue),
            name="SNP-Processing-Worker",
            daemon=True,
        )
        self.worker.start()

    def _set_running(self, running):
        self.running = running

        for widget, normal_state in self.controls_to_disable:
            widget.configure(state="disabled" if running else normal_state)

        self.start_button.configure(state="disabled" if running else "normal")

        if running:
            self.progress.start(12)
        else:
            self.progress.stop()

    def _poll_events(self):
        if self.closing:
            return

        try:
            while True:
                event, payload = self.event_queue.get_nowait()

                if event == "log":
                    self._append_log(payload)
                elif event == "status":
                    self.status_var.set(payload)
                elif event == "done":
                    self._processing_done(payload)

        except queue.Empty:
            pass

        self.root.after(100, self._poll_events)

    def _processing_done(self, payload):
        self._set_running(False)
        error = payload.get("error", "")
        reports = payload.get("reports", [])

        if error:
            self.status_var.set("处理失败：请查看日志中的错误信息")
            messagebox.showerror("处理失败", error, parent=self.root)
            return

        generated = [report for report in reports if report.get("status") == "success"]
        no_data = [report for report in reports if report.get("status") == "no_data"]
        export_failed = [
            report for report in reports if report.get("status") == "export_failed"
        ]
        failed_files = sum(int(report.get("failed", 0)) for report in generated)

        if generated:
            self.last_output_dir = Path(generated[0]["output_path"]).parent

        self.status_var.set(
            f"处理结束：生成 {len(generated)} 份 Excel；"
            f"失败文件 {failed_files} 个；无数据文件夹 {len(no_data)} 个"
        )

        message = (
            f"计划处理文件夹：{len(reports)} 个\n"
            f"成功生成 Excel：{len(generated)} 份\n"
            f"SNP 失败记录：{failed_files} 个（详见 Failed_Files）\n"
            f"无 SNP 数据文件夹：{len(no_data)} 个\n"
            f"Excel 写入失败文件夹：{len(export_failed)} 个"
        )

        if generated:
            message += f"\n\n首份结果位置：\n{generated[0]['output_path']}"
            messagebox.showinfo("处理完成", message, parent=self.root)
        else:
            messagebox.showwarning("处理结束，但未生成 Excel", message, parent=self.root)

    def _append_log(self, message):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", str(message).rstrip() + "\n")

        # 防止超长批处理让日志控件无限占用内存，仅保留最近约 5000 行。
        line_count = int(self.log_text.index("end-1c").split(".")[0])
        if line_count > 5500:
            self.log_text.delete("1.0", "501.0")

        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def clear_log(self):
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def on_close(self):
        if self.running:
            messagebox.showwarning(
                "任务正在运行",
                "为避免 Excel 写入不完整，请等待本次处理完成后再退出。",
                parent=self.root,
            )
            return

        self.closing = True
        logging.getLogger().removeHandler(self.log_handler)
        self.root.destroy()


def enable_windows_dpi_awareness():
    """改善 Windows 高 DPI 屏幕上的界面清晰度。"""
    if sys.platform != "win32":
        return

    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass


def main():
    enable_windows_dpi_awareness()
    root = tk.Tk()
    app = SnpGuiApp(root)
    # 保持引用，确保应用生命周期与主窗口一致。
    root._snp_app = app
    root.mainloop()


if __name__ == "__main__":
    main()
