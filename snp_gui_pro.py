# -*- coding: utf-8 -*-
"""
SNP 重测数据统计工具 —— 增强版图形界面。

新增能力：
1. 混合数据源：本地文件夹 + zip/tar/tar.gz/tgz/7z/rar，多源同时加载；
2. 全端口 .s2p~.s8p 配置；
3. Point Probe 只做精确匹配（容差 1 Hz），不做最近邻/插值；
4. 窗口自适应屏幕大小；
5. 心电图式 SNP 波形启动动画；
6. 右下角署名；
7. Spec 变更良率对比页签：按频段极值对比原/新 Spec 良率与变化；
8. 自动识别根目录下所有含 SNP 的文件夹（任意层级），每个文件夹独立重刷，
   结果 Excel 默认写入各自的 SNP 文件夹；也可在界面指定统一输出路径；
9. 独立「dBINT / 群时延」模块：dBINT 滑窗均值极值与滤波器群时延重刷，
   与正常 SNP 重刷分开配置、分开运行、分开输出 Excel；
10. 分析选项与分析配置合并为一个区域，配置自动保存，下次启动自动加载；
11. 指定批号/片号重刷：在压缩包内按文件夹名匹配批号与片号，每个命中组合
    单独输出「批号_片号.xlsx」，未找到的批号/片号记录在日志与未找到记录表。
12. 压缩包内按「直接包含 SNP 的文件夹」自动分组，每组独立输出、文件名取子文件夹名；
    独立「实虚部 Re/Im」页签：由 S 参数还原复数实部/虚部，频段内逐点管控判定，
    独立按钮「开始实虚部重刷」、独立输出 REIM_* Excel。

所有控件事件只在主线程执行，处理任务放后台线程，经队列回传日志。
"""

from __future__ import annotations

import contextlib
import csv
import json
import logging
import math
import os
import queue
import re
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
import traceback
from collections import deque
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import snp_core_pro as core
import snp_ext_pro as ext_core
import snp_reim_pro as reim_core
import snp_vfs

APP_NAME = "SNP 重测数据统计工具"
APP_VERSION = "2.7.0"
# 任务栏图标归属标识，随意改名会导致系统把窗口当成另一个程序
APP_USER_MODEL_ID = "THcode.SNPRetestTool.2"

# 界面右下角署名。可在此修改，或通过环境变量 SNP_AUTHOR 覆盖。
AUTHOR = os.environ.get("SNP_AUTHOR", "Auther：Morris Hou")

FONT_FAMILY = "Microsoft YaHei UI"

DEFAULT_PARAMETER_ROWS = [
    {"parameter": "S31", "band_name": "4000_4400", "start": "4000", "end": "4400",
     "step": "1", "spec_lower": "", "spec_upper": ""},
    {"parameter": "S32", "band_name": "3700_3900", "start": "3700", "end": "3900",
     "step": "1", "spec_lower": "", "spec_upper": ""},
]

DEFAULT_POINT_ROWS = [
    {"name": "F1", "freq_mhz": "4000", "s_params": "", "spec_lower": "", "spec_upper": ""},
]

DEFAULT_DBINT_ROWS = [dict(row) for row in ext_core.DEFAULT_DBINT_ROWS]
DEFAULT_GD_ROWS = [dict(row) for row in ext_core.DEFAULT_GD_ROWS]
DEFAULT_REIM_ROWS = [dict(row) for row in reim_core.DEFAULT_REIM_ROWS]

PARAMETER_PATTERN = re.compile(r"^S([1-8])([1-8])$")


def app_dir() -> Path:
    """程序所在目录：打包后是 EXE 目录，源码运行时是脚本目录。"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _writable(folder: Path) -> bool:
    try:
        folder.mkdir(parents=True, exist_ok=True)
        probe = folder / ".snp_write_probe"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
        return True
    except OSError:
        return False


def default_output_dir() -> Path:
    """
    结果默认写到哪里。

    以前固定用 Path.cwd()：从快捷方式、任务栏或「以管理员运行」启动时
    cwd 可能是 System32 等不可写目录，Excel 必然写失败，用户只看到「没反应」。
    """
    for candidate in (
        app_dir(),
        Path.home() / "Desktop",
        Path.home() / "Documents",
        Path(tempfile.gettempdir()),
    ):
        if _writable(candidate):
            return candidate
    return Path.cwd()


def config_file_path() -> Path:
    """
    用户配置保存位置。

    默认放 %APPDATA%/SNPRetestTool/config.json（不依赖 EXE 所在目录是否可写，
    换新版 EXE 也不会丢配置）；可用环境变量 SNP_CONFIG_PATH 指定别的文件。
    """
    override = os.environ.get("SNP_CONFIG_PATH", "").strip()
    if override:
        path = Path(override).expanduser()
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
        except OSError:
            pass
        return path

    candidates: list[Path] = []
    for env_name in ("APPDATA", "LOCALAPPDATA"):
        base = os.environ.get(env_name)
        if base:
            candidates.append(Path(base) / "SNPRetestTool")
    candidates.append(Path.home() / ".snp_retest_tool")
    for folder in candidates:
        if _writable(folder):
            return folder / "config.json"
    return app_dir() / "snp_retest_config.json"


def install_crash_logging() -> Path:
    """
    把未捕获异常写到 snp_crash.log。

    EXE 是 console=False，主线程/线程里抛异常时窗口直接消失或按钮无响应，
    现场完全看不到原因；落盘日志是唯一的排查依据。
    """
    log_path = app_dir() / "snp_crash.log"

    def _write(kind: str, exc_type, exc, tb) -> None:
        try:
            with log_path.open("a", encoding="utf-8") as handle:
                handle.write(f"\n[{datetime.now():%Y-%m-%d %H:%M:%S}] {kind}\n")
                handle.write("".join(traceback.format_exception(exc_type, exc, tb)))
        except OSError:
            pass

    def _hook(exc_type, exc, tb):
        _write("未捕获异常", exc_type, exc, tb)

    def _thread_hook(args):
        _write(f"线程 {getattr(args.thread, 'name', '?')} 异常",
               args.exc_type, args.exc_value, args.exc_traceback)

    sys.excepthook = _hook
    threading.excepthook = _thread_hook
    return log_path



# ============================================================================
# 启动动画：心电图式 SNP 波形
# ============================================================================

class SplashScreen:
    """无边框启动画面，绘制逐点推进的 SNP 带通波形，呈心电图描记效果。"""

    def __init__(self, root: tk.Tk, duration_ms: int = 2600):
        self.root = root
        self.duration = duration_ms
        self.window = tk.Toplevel(root)
        self.window.overrideredirect(True)
        self.window.configure(bg="#0E1B2E")

        width, height = 680, 300
        screen_w = root.winfo_screenwidth()
        screen_h = root.winfo_screenheight()
        left = (screen_w - width) // 2
        top = (screen_h - height) // 2
        self.window.geometry(f"{width}x{height}+{left}+{top}")
        self.window.attributes("-topmost", True)
        # 父窗口处于 withdraw 状态时，Toplevel 仍可独立显示，
        # 显式 deiconify + lift 保证启动画面一定浮在最前。
        self.window.deiconify()
        self.window.lift()
        self.window.focus_force()

        self.canvas = tk.Canvas(
            self.window, width=width, height=height,
            bg="#0E1B2E", highlightthickness=0,
        )
        self.canvas.pack(fill="both", expand=True)

        self.canvas.create_text(
            width // 2, 46,
            text=APP_NAME,
            fill="#EAF4FF",
            font=(FONT_FAMILY, 20, "bold"),
        )
        self.canvas.create_text(
            width // 2, 76,
            text=f"v{APP_VERSION}  ·  SNP RE-TEST ANALYZER",
            fill="#5FA8D3",
            font=(FONT_FAMILY, 10),
        )

        self.plot_left = 40
        self.plot_right = width - 40
        self.plot_mid = 205
        self.plot_amp = 58
        self.samples = deque(maxlen=self.plot_right - self.plot_left)

        # 基线网格
        for gx in range(self.plot_left, self.plot_right, 80):
            self.canvas.create_line(
                gx, 140, gx, 272, fill="#16304A", width=1,
            )
        self.canvas.create_line(
            self.plot_left, self.plot_mid + self.plot_amp + 26,
            self.plot_right, self.plot_mid + self.plot_amp + 26,
            fill="#24425E", width=1,
        )

        self.wave_line = self.canvas.create_line(
            [self.plot_left, self.plot_mid, self.plot_left, self.plot_mid],
            fill="#5FE0F0", width=3,
        )
        self.cursor_line = self.canvas.create_line(
            [self.plot_right, 135, self.plot_right, 270],
            fill="#5FE0F0", width=1, dash=(3, 5),
        )
        self.cursor_dot = self.canvas.create_oval(
            self.plot_right - 4, self.plot_mid - 4,
            self.plot_right + 4, self.plot_mid + 4,
            fill="#EAFFFF", outline="#5FE0F0", width=2,
        )

        self.status_text = self.canvas.create_text(
            width // 2, 284,
            text="正在初始化分析引擎…",
            fill="#7FA6C4",
            font=(FONT_FAMILY, 9),
        )

        self.phase = 0.0
        self.elapsed = 0
        self.step_ms = 24
        self.speed = 4

    def _wave_value(self, phase: float) -> float:
        """周期性带通脉冲：模拟一次扫频经过通带的心电图式波形。"""
        phase = phase % 1.0
        if phase < 0.12 or phase > 0.88:
            return 0.0 + 0.015 * math.sin(phase * 220)
        if phase < 0.3:
            t = (phase - 0.12) / 0.18
            return 1 / (1 + math.exp(-10 * (t - 0.5)))
        if phase < 0.7:
            inner = (phase - 0.3) / 0.4
            return 0.94 + 0.05 * math.sin(inner * 26)
        t = (phase - 0.7) / 0.18
        return 1 / (1 + math.exp(10 * (t - 0.5)))

    def start(self, on_done):
        """
        启动动画与「进入主界面」解耦：
        - 动画帧循环只负责画画，异常不影响主流程；
        - 主界面由外部 root.after(duration) 独立触发，保证一定会进入。
        """
        self.on_done = on_done
        self.root.after(60, self._tick)

    def _tick(self):
        # splash 窗口被销毁后画布失效属于正常收尾，直接停止动画即可。
        if not self.window.winfo_exists():
            return
        try:
            self._draw_frame()
            if self.elapsed < self.duration + 400:
                self.root.after(self.step_ms, self._tick)
        except Exception:
            # splash 窗口被销毁后画布失效属于正常收尾，静默收尾即可。
            pass

    def _draw_frame(self):
        for _ in range(self.speed):
            self.samples.append(self._wave_value(self.phase))
            self.phase += 0.0032

        points = []
        for i, value in enumerate(self.samples):
            x = self.plot_left + i
            y = self.plot_mid - value * self.plot_amp
            points.extend([x, y])
        self.canvas.coords(self.wave_line, *points)
        if points:
            self.canvas.coords(
                self.cursor_dot,
                points[-2] - 4, points[-1] - 4,
                points[-2] + 4, points[-1] + 4,
            )

        self.elapsed += self.step_ms
        progress = min(1.0, self.elapsed / self.duration)
        messages = [
            "正在初始化分析引擎…",
            "正在加载 Touchstone 解析器…",
            "正在准备 Point Probe 模块…",
            "就绪，正在进入主界面…",
        ]
        self.canvas.itemconfigure(
            self.status_text,
            text=messages[min(int(progress * len(messages)), len(messages) - 1)],
        )


# ============================================================================
# Point Probe 批量文本解析
# ============================================================================

def _split_point_line(line: str) -> list[str]:
    """
    按分隔符切分一行，保留空字段。

    不能直接用 re.split(r"[,;\\t]+") —— 连续分隔符会被合并成一个，
    导致 `F4,4300,S32,,` 这种带空列的 CSV 行错位（空 Spec 列被吃掉）。
    这里改成"先统一成单字符分隔再逐字符切分"，空列语义得以保留。
    """
    normalized = line.replace(";", ",").replace("\t", ",")
    # 多个空格当一个分隔符；用 \x00 占位避免与逗号混在一起。
    normalized = re.sub(r"\s{2,}", "\x00", normalized)

    tokens: list[str] = []
    for part in normalized.split(","):
        # 逗号分隔的每一段内部可能含 \x00（多空格分隔），逐段展开但保留空列。
        if "\x00" in part:
            tokens.extend(piece.strip() for piece in part.split("\x00"))
        else:
            tokens.append(part.strip())

    # 去掉首尾多余空列，但保留中间的空字段（Spec 为空时必须保留位置）。
    while tokens and not tokens[0]:
        tokens.pop(0)
    while tokens and not tokens[-1]:
        tokens.pop()
    return tokens


def parse_point_text(text: str) -> tuple[list[dict], list[str]]:
    """
    解析批量粘贴的频点文本。

    支持每行一个频点，列之间用逗号 / 分号 / 制表符 / 多个空格分隔：
        名称, 频点MHz, S参数, Spec下限, Spec上限
    只给一个数字时按「仅频点」处理。
    返回 (解析成功的行, 错误信息列表)。
    """
    lines = [line.strip() for line in text.splitlines()]
    lines = [line for line in lines if line and not line.startswith("#")]

    parsed: list[dict] = []
    errors: list[str] = []

    for number, line in enumerate(lines, start=1):
        tokens = _split_point_line(line)
        # 整行全空才跳过；中间的空字段必须保留（Spec 为空时靠位置表达）。
        if not any(tokens):
            continue

        # 定位频点列：标准布局里频点在第 2 列；
        # 若该列为空（例如 "F5,,5000"），退化为取行内第一个能转成数字的字段。
        freq_index = 1 if len(tokens) > 1 else 0
        if not tokens[freq_index]:
            for index, token in enumerate(tokens):
                try:
                    float(token)
                except ValueError:
                    continue
                freq_index = index
                break

        if len(tokens) == 1:
            try:
                float(tokens[0])
                tokens = ["", tokens[0]]
                freq_index = 1
            except ValueError:
                errors.append(f"第 {number} 行无法识别：{line}")
                continue

        values = (tokens + [""] * 5)[:5]
        name, freq, s_params, lower, upper = values[:5]

        # 频点列不在标准位置时，按"名称 + 频点"重新对齐，
        # 避免中间空列把后面的 Spec 值整体错位。
        if freq_index != 1:
            name = ""
            freq = tokens[freq_index]
            s_params = tokens[freq_index + 1] if freq_index + 1 < len(tokens) else ""
            lower = tokens[freq_index + 2] if freq_index + 2 < len(tokens) else ""
            upper = tokens[freq_index + 3] if freq_index + 3 < len(tokens) else ""

        try:
            float(freq)
        except ValueError:
            errors.append(f"第 {number} 行频点不是数字：{line}")
            continue

        parsed.append({
            "name": name, "freq_mhz": freq, "s_params": s_params,
            "spec_lower": lower, "spec_upper": upper,
        })

    return parsed, errors


def assign_point_names(parsed: list[dict], existing: list[dict]) -> list[dict]:
    """
    给没有名称的频点自动编号，避免与已有清单或本次内容重名。

    existing 为已有频点行；parsed 会被就地修改并返回。
    """
    used = {row.get("name") for row in existing if row.get("name")}
    used.update(row["name"] for row in parsed if row.get("name"))
    counter = len(existing) + 1

    for row in parsed:
        if not row["name"]:
            while f"F{counter}" in used:
                counter += 1
            row["name"] = f"F{counter}"
            used.add(row["name"])
            counter += 1

    return parsed


# ============================================================================
# 日志队列
# ============================================================================

class QueueLogHandler(logging.Handler):
    def __init__(self, event_queue: queue.Queue):
        super().__init__()
        self.event_queue = event_queue

    def emit(self, record):
        try:
            self.event_queue.put(("log", self.format(record)))
        except Exception:
            pass


class QueueStream:
    def __init__(self, event_queue: queue.Queue):
        self.event_queue = event_queue
        self.buffer = ""

    def write(self, text):
        self.buffer += text
        while "\n" in self.buffer:
            line, self.buffer = self.buffer.split("\n", 1)
            if line.strip():
                self.event_queue.put(("log", line))

    def flush(self):
        if self.buffer.strip():
            self.event_queue.put(("log", self.buffer.strip()))
        self.buffer = ""


# ============================================================================
# 主应用
# ============================================================================

class SnpGuiProApp:
    """Tkinter 主界面。"""

    def __init__(self, root: tk.Tk):
        self.root = root
        self.event_queue: queue.Queue = queue.Queue()
        self.parameter_rows = [dict(r) for r in DEFAULT_PARAMETER_ROWS]
        self.worker: threading.Thread | None = None
        self.running = False
        self.closing = False
        self.source_paths: list[str] = []
        self.last_output_dir: Path | None = None
        # 默认 None：每个文件夹的 Excel 直接写到各自 SNP 所在文件夹；
        # 界面「输出路径」留空时也为 None，填写后写到指定目录。
        self.output_dir: Path | None = None
        self.controls_to_disable: list[tuple[tk.Widget, str]] = []

        self.input_var = tk.StringVar()
        self.extreme_var = tk.StringVar(value="min")
        self.analysis_mode_var = tk.StringVar(value="both")
        self.point_output_var = tk.StringVar(value="separate")
        self.output_path_var = tk.StringVar()
        self.recursive_var = tk.BooleanVar(value=True)
        self.selective_enabled_var = tk.BooleanVar(value=False)
        self.output_prefix_var = tk.StringVar(value="SNP重测结果")
        self.zero_db_var = tk.StringVar(value="-300")
        self.status_var = tk.StringVar(value="就绪：请添加数据源并开始处理")
        self.editor_vars = {
            "parameter": tk.StringVar(),
            "band_name": tk.StringVar(),
            "start": tk.StringVar(),
            "end": tk.StringVar(),
            "step": tk.StringVar(value="1"),
            "spec_lower": tk.StringVar(),
            "spec_upper": tk.StringVar(),
        }
        self.point_editor_vars = {
            "name": tk.StringVar(),
            "freq_mhz": tk.StringVar(),
            "s_params": tk.StringVar(),
            "spec_lower": tk.StringVar(),
            "spec_upper": tk.StringVar(),
        }
        self.point_rows: list[dict] = [dict(r) for r in DEFAULT_POINT_ROWS]

        # 扩展模块（dBINT / 群时延）：与正常 SNP 重刷分开配置、分开输出。
        self.dbint_rows: list[dict] = [dict(r) for r in DEFAULT_DBINT_ROWS]
        self.gd_rows: list[dict] = [dict(r) for r in DEFAULT_GD_ROWS]
        self.dbint_editor_vars = {
            "name": tk.StringVar(),
            "s_param": tk.StringVar(),
            "start_mhz": tk.StringVar(),
            "end_mhz": tk.StringVar(),
            "window_mhz": tk.StringVar(),
            "extreme": tk.StringVar(value="max"),
            "spec_lower": tk.StringVar(),
            "spec_upper": tk.StringVar(),
        }
        self.gd_editor_vars = {
            "name": tk.StringVar(),
            "s_param": tk.StringVar(),
            "start_mhz": tk.StringVar(),
            "end_mhz": tk.StringVar(),
            "stat": tk.StringVar(value="max"),
            "spec_lower": tk.StringVar(),
            "spec_upper": tk.StringVar(),
        }
        self.ext_dbint_enabled_var = tk.BooleanVar(value=True)
        self.ext_gd_enabled_var = tk.BooleanVar(value=True)
        self.ext_prefix_var = tk.StringVar(value="扩展重测结果")

        # 实虚部（Re/Im）独立模块：独立页签、独立按钮、独立 Excel。
        self.reim_rows: list[dict] = [dict(r) for r in DEFAULT_REIM_ROWS]
        self.reim_editor_vars = {
            "name": tk.StringVar(),
            "s_param": tk.StringVar(),
            "start_mhz": tk.StringVar(),
            "end_mhz": tk.StringVar(),
            "re_lower": tk.StringVar(),
            "re_upper": tk.StringVar(),
            "im_lower": tk.StringVar(),
            "im_upper": tk.StringVar(),
        }
        self.reim_prefix_var = tk.StringVar(value="实虚部重测结果")

        # Spec 变更良率对比（what-if）：默认关闭，不影响原有分析流程。
        self.spec_compare_enabled_var = tk.BooleanVar(value=False)
        self.spec_compare_param_var = tk.StringVar(value="S31")
        self.spec_compare_start_var = tk.StringVar(value="3800")
        self.spec_compare_end_var = tk.StringVar(value="4200")
        self.spec_compare_step_var = tk.StringVar(value="10")
        self.spec_compare_extreme_var = tk.StringVar(value="max")
        self.spec_compare_limit_var = tk.StringVar(value="upper")
        self.spec_compare_old_var = tk.StringVar(value="-32")
        self.spec_compare_new_var = tk.StringVar(value="-30")
        self.spec_compare_result_var = tk.StringVar(
            value="勾选启用并开始处理后，这里显示原/新 Spec 的良率对比结果。"
        )

        self.font_scale = 1.0
        self.base_width = 1200
        self.named_fonts: dict[str, tuple[str, int, str]] = {}

        self._configure_window()
        self._build_ui()
        self._configure_logging()
        self._load_config()
        self._refresh_parameter_table(select_index=0)
        self._refresh_point_table(select_index=0)
        self._refresh_dbint_table(select_index=0)
        self._refresh_gd_table(select_index=0)
        self._refresh_reim_table(select_index=0)
        self._refresh_source_list()
        self._fit_window_height()

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.bind("<Configure>", self._on_configure)
        self.root.after(80, self._poll_events)

    def _fit_window_height(self):
        """保证窗口放得下分析配置页签的全部内容（屏幕不够时才截断）。

        默认 0.86 屏高在 1080p 及以下分辨率会把配置页签压到只剩 1 行表格，
        底部按钮被裁掉；这里按控件的实际需要高度抬高窗口，
        上限为屏幕高度减 40 px，避免超出屏幕。
        """
        self.root.update_idletasks()
        needed = self.root.winfo_reqheight()
        screen_h = self.root.winfo_screenheight()
        work_h = screen_h
        if sys.platform == "win32":
            try:
                import ctypes
                class _Rect(ctypes.Structure):
                    _fields_ = [
                        ("left", ctypes.c_long), ("top", ctypes.c_long),
                        ("right", ctypes.c_long), ("bottom", ctypes.c_long),
                    ]
                rect = _Rect()
                # SPI_GETWORKAREA：屏幕去掉任务栏后的可用区域
                if ctypes.windll.user32.SystemParametersInfoW(
                    0x0030, 0, ctypes.byref(rect), 0
                ):
                    work_h = rect.bottom - rect.top
            except Exception:
                pass
        # 标题栏 + 边框约占 40 px，否则窗口底部会压到任务栏下面
        max_h = max(work_h - 40, 620)
        height = min(max(self._win_height, needed), max_h)
        if height != self._win_height:
            self._win_height = height
            # 让整个外框（含标题栏/边框）落在工作区内，别压住任务栏
            top = max(work_h - height - 40, 0)
            self.root.geometry(
                f"{self._win_width}x{height}+{self._win_left}+{top}"
            )

    # -------------------------- 窗口与自适应 --------------------------
    def _configure_window(self):
        self.root.title(f"{APP_NAME} v{APP_VERSION}")
        self.root.withdraw()

        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        width = int(screen_w * 0.84)
        height = int(screen_h * 0.86)
        width = max(width, 980)
        height = max(height, 700)
        left = (screen_w - width) // 2
        top = max((screen_h - height) // 2 - 20, 0)
        self.root.geometry(f"{width}x{height}+{left}+{top}")
        self.root.minsize(860, 620)
        self.base_width = width
        self._win_width = width
        self._win_height = height
        self._win_left = left

        # 窗口图标：交给多尺寸 ICO，由系统按当前 DPI 选最清晰的一档
        apply_window_icon(self.root)

        style = ttk.Style(self.root)
        if sys.platform == "win32" and "vista" in style.theme_names():
            style.theme_use("vista")
        elif "clam" in style.theme_names():
            style.theme_use("clam")

        self.named_fonts = {
            "Title.TLabel": (FONT_FAMILY, 17, "bold"),
            "Subtitle.TLabel": (FONT_FAMILY, 9, "normal"),
            "Hint.TLabel": (FONT_FAMILY, 9, "normal"),
            "Status.TLabel": (FONT_FAMILY, 10, "bold"),
            "Accent.TButton": (FONT_FAMILY, 10, "bold"),
            "Treeview": (FONT_FAMILY, 10, "normal"),
        }
        self._apply_font_scale(1.0)

        style.configure("Title.TLabel", foreground="#1B3A5C")
        style.configure("Subtitle.TLabel", foreground="#5A6B7C")
        style.configure("Hint.TLabel", foreground="#7A8899")
        style.configure("Status.TLabel", foreground="#174A7C")
        style.configure("Treeview", rowheight=24)

    def _apply_font_scale(self, scale: float):
        style = ttk.Style(self.root)
        for name, (family, size, weight) in self.named_fonts.items():
            scaled = max(8, min(22, int(round(size * scale))))
            config = {"font": (family, scaled, weight)}
            if name == "Treeview":
                style.configure(name, rowheight=int(24 * scale), **config)
            else:
                style.configure(name, **config)

    def _on_configure(self, event):
        if event.widget is not self.root:
            return
        width = event.width
        if width <= 0:
            return
        scale = max(0.82, min(1.5, width / self.base_width))
        if abs(scale - self.font_scale) > 0.06:
            self.font_scale = scale
            self._apply_font_scale(scale)

    # -------------------------- 界面构建 --------------------------
    def _build_ui(self):
        main = ttk.Frame(self.root, padding=6)
        main.pack(fill="both", expand=True)
        main.columnconfigure(0, weight=1)
        main.rowconfigure(2, weight=3)
        main.rowconfigure(3, weight=2)

        header = ttk.Frame(main)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        ttk.Label(header, text=APP_NAME, style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text=(
                "自动识别含 SNP 文件夹逐组输出 ｜ 指定批号/片号重刷（压缩包） ｜ "
                "频段 / 频点 / Spec 对比 ｜ dBINT / 群时延 / 实虚部 ｜ 配置自动保存"
            ),
            style="Subtitle.TLabel",
        ).pack(anchor="w", pady=(3, 0))

        self._build_source_section(main)
        self._build_config_section(main)
        self._build_log_section(main)
        self._build_status_section(main)

    def _build_source_section(self, parent):
        frame = ttk.LabelFrame(
            parent,
            text="1. 数据源（给根目录即可自动识别所有含 SNP 的子文件夹，也支持单文件/压缩包）",
            padding=10,
        )
        frame.grid(row=1, column=0, sticky="ew", pady=(0, 6))
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(1, weight=1)

        button_bar = ttk.Frame(frame)
        button_bar.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 6))
        ttk.Button(
            button_bar, text="添加 SNP 文件…", command=self.add_snp_files
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            button_bar, text="添加根目录/文件夹…", command=self.add_folder
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            button_bar, text="添加压缩包…", command=self.add_archives
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            button_bar, text="移除选中", command=self.remove_selected_source
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            button_bar, text="清空", command=self.clear_sources
        ).pack(side="left", padx=(0, 6))

        list_frame = ttk.Frame(frame)
        list_frame.grid(row=1, column=0, columnspan=2, sticky="nsew")
        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)

        self.source_list = tk.Listbox(
            list_frame, selectmode="extended", height=2,
            font=(FONT_FAMILY, 9), activestyle="dotbox",
        )
        self.source_list.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(
            list_frame, orient="vertical", command=self.source_list.yview
        )
        self.source_list.configure(yscrollcommand=scroll.set)
        scroll.grid(row=0, column=1, sticky="ns")

        selective_bar = ttk.Frame(frame)
        selective_bar.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        selective_bar.columnconfigure(2, weight=1)
        self.selective_check = ttk.Checkbutton(
            selective_bar,
            text="指定批号/片号重刷（仅压缩包）",
            variable=self.selective_enabled_var,
        )
        self.selective_check.grid(row=0, column=0, sticky="nw", padx=(0, 10), pady=(2, 0))
        ttk.Label(selective_bar, text="批号 / 片号：").grid(
            row=0, column=1, sticky="nw", pady=(2, 0)
        )
        self.selective_text = tk.Text(
            selective_bar, height=2, wrap="word", font=(FONT_FAMILY, 9),
            relief="sunken", borderwidth=1, highlightthickness=0,
        )
        self.selective_text.grid(row=0, column=2, sticky="ew")
        ttk.Label(
            selective_bar,
            text=(
                "每行一组：批号 片号（例 A00123 3，也支持“批号：A00123 片号：3”）；"
                "命中输出 批号_片号.xlsx，未找到单独记录；仅作用于「开始处理」。"
            ),
            style="Hint.TLabel",
        ).grid(row=1, column=0, columnspan=3, sticky="w", pady=(3, 0))
        self.controls_to_disable.extend([
            (self.selective_check, "normal"),
            (self.selective_text, "normal"),
        ])

        ttk.Label(
            frame,
            text=(
                "只需给一个根目录：自动递归识别所有含 SNP 的文件夹（如 SNP/LOT/WAFER/01，"
                "子目录里的压缩包也会自动识别）；压缩包可直接读取、无需解压，"
                "可一次多选多个 lot 的压缩包（zip/tar/tar.gz/tgz/7z/rar）。"
            ),
            style="Hint.TLabel",
        ).grid(row=3, column=0, columnspan=2, sticky="w", pady=(6, 0))

    def _build_config_section(self, parent):
        """分析选项与分析配置合并为一个区域，减少重复控件，界面更紧凑。"""
        frame = ttk.LabelFrame(parent, text="2. 分析配置", padding=8)
        frame.grid(row=2, column=0, sticky="nsew", pady=(0, 8))
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(2, weight=1)

        # 第一行：常用分析选项 + 保存配置 / 开始处理
        toolbar = ttk.Frame(frame)
        toolbar.grid(row=0, column=0, sticky="ew")
        actions = ttk.Frame(toolbar)
        actions.pack(side="right")
        self.save_config_button = ttk.Button(
            actions, text="保存配置", command=self.save_config_clicked
        )
        self.save_config_button.pack(side="left", padx=(0, 8))
        self.start_button = ttk.Button(
            actions, text="开始处理", command=self.start_processing,
            style="Accent.TButton",
        )
        self.start_button.pack(side="left")

        left = ttk.Frame(toolbar)
        left.pack(side="left", fill="x", expand=True)
        ttk.Label(left, text="分析模式：").pack(side="left")
        self.analysis_mode_combo = ttk.Combobox(
            left, textvariable=self.analysis_mode_var,
            values=("band", "point", "both"), state="readonly", width=7,
        )
        self.analysis_mode_combo.pack(side="left")
        ttk.Label(
            left, text="band=频段　point=频点　both=两者", style="Hint.TLabel"
        ).pack(side="left", padx=(4, 12))

        self.recursive_check = ttk.Checkbutton(
            left, text="递归扫描子目录/包内路径", variable=self.recursive_var
        )
        self.recursive_check.pack(side="left", padx=(0, 12))

        ttk.Label(left, text="频点输出：").pack(side="left")
        self.point_output_combo = ttk.Combobox(
            left, textvariable=self.point_output_var,
            values=("separate", "combined"), state="readonly", width=10,
        )
        self.point_output_combo.pack(side="left")
        ttk.Label(
            left, text="separate=独立表　combined=并入 Summary",
            style="Hint.TLabel",
        ).pack(side="left", padx=(4, 0))

        # 第二行：输出路径（留空 = 各 SNP 原文件夹）
        path_row = ttk.Frame(frame)
        path_row.grid(row=1, column=0, sticky="ew", pady=(6, 4))
        path_row.columnconfigure(1, weight=1)
        ttk.Label(path_row, text="输出路径：").grid(row=0, column=0, sticky="w")
        self.output_path_entry = ttk.Entry(
            path_row, textvariable=self.output_path_var
        )
        self.output_path_entry.grid(row=0, column=1, sticky="ew", padx=(0, 6))
        self.browse_output_button = ttk.Button(
            path_row, text="选择文件夹…", command=self.browse_output_dir
        )
        self.browse_output_button.grid(row=0, column=2, padx=(0, 6))
        self.default_output_button = ttk.Button(
            path_row, text="恢复默认（原文件夹）", command=self.clear_output_dir
        )
        self.default_output_button.grid(row=0, column=3, padx=(0, 8))
        ttk.Label(
            path_row,
            text="留空 = 输出到各 SNP / 压缩包原文件夹",
            style="Hint.TLabel",
        ).grid(row=0, column=4, sticky="w")

        self.config_notebook = ttk.Notebook(frame)
        self.config_notebook.grid(row=2, column=0, sticky="nsew")

        band_tab = ttk.Frame(self.config_notebook, padding=6)
        point_tab = ttk.Frame(self.config_notebook, padding=6)
        spec_tab = ttk.Frame(self.config_notebook, padding=6)
        ext_tab = ttk.Frame(self.config_notebook, padding=6)
        reim_tab = ttk.Frame(self.config_notebook, padding=6)
        self.config_notebook.add(band_tab, text=" 频段重刷 ")
        self.config_notebook.add(point_tab, text=" 频点清单 ")
        self.config_notebook.add(spec_tab, text=" Spec 变更良率对比 ")
        self.config_notebook.add(ext_tab, text=" dBINT / 群时延（独立模块） ")
        self.config_notebook.add(reim_tab, text=" 实虚部 Re/Im ")

        self._build_band_tab(band_tab)
        self._build_point_tab(point_tab)
        self._build_spec_compare_tab(spec_tab)
        self._build_ext_tab(ext_tab)
        self._build_reim_tab(reim_tab)

        self.controls_to_disable.extend([
            (self.analysis_mode_combo, "readonly"),
            (self.point_output_combo, "readonly"),
            (self.recursive_check, "normal"),
            (self.output_path_entry, "normal"),
            (self.browse_output_button, "normal"),
            (self.default_output_button, "normal"),
            (self.save_config_button, "normal"),
        ])

    def _build_band_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(2, weight=1)

        ttk.Label(
            parent,
            text=(
                "S31 = PORT 1 输入、PORT 3 输出；支持 S11~S88（.s2p~.s8p）。"
                "同一 S 参数可添加多行统计多个频段。Spec 上下限留空表示不参与 Pass/Fail 判定。"
            ),
            style="Hint.TLabel",
        ).grid(row=0, column=0, columnspan=7, sticky="w", pady=(0, 6))

        # 频段极值只作用于本页的频段重刷；dBINT / Spec 对比各自另有极值设置。
        band_bar = ttk.Frame(parent)
        band_bar.grid(row=1, column=0, columnspan=7, sticky="w", pady=(0, 6))
        ttk.Label(band_bar, text="频段极值：").pack(side="left")
        self.extreme_combo = ttk.Combobox(
            band_bar, textvariable=self.extreme_var, values=("min", "max"),
            state="readonly", width=7,
        )
        self.extreme_combo.pack(side="left", padx=(0, 14))
        ttk.Label(band_bar, text="Excel 前缀：").pack(side="left")
        self.prefix_entry = ttk.Entry(
            band_bar, textvariable=self.output_prefix_var, width=20
        )
        self.prefix_entry.pack(side="left", padx=(0, 14))
        ttk.Label(band_bar, text="零幅值(dB)：").pack(side="left")
        self.zero_entry = ttk.Entry(
            band_bar, textvariable=self.zero_db_var, width=8
        )
        self.zero_entry.pack(side="left")
        self.controls_to_disable.extend([
            (self.extreme_combo, "readonly"),
            (self.prefix_entry, "normal"),
            (self.zero_entry, "normal"),
        ])

        columns = ("param", "band", "start", "end", "step", "lower", "upper")
        self.param_tree = ttk.Treeview(
            parent, columns=columns, show="headings", height=5,
        )
        headings = {
            "param": ("S 参数", 80), "band": ("频段名称", 120),
            "start": ("起始 MHz", 92), "end": ("结束 MHz", 92),
            "step": ("步进 MHz", 82),
            "lower": ("Spec下限 dB", 92), "upper": ("Spec上限 dB", 92),
        }
        for col in columns:
            self.param_tree.heading(col, text=headings[col][0])
            self.param_tree.column(col, width=headings[col][1], anchor="w")
        self.param_tree.grid(row=2, column=0, columnspan=7, sticky="nsew")
        self.param_tree.bind("<<TreeviewSelect>>", self._on_parameter_selected)
        self.controls_to_disable.append((self.param_tree, "normal"))

        editor = ttk.Frame(parent)
        editor.grid(row=3, column=0, columnspan=7, sticky="ew", pady=(8, 0))
        fields = [
            ("parameter", "S 参数", 9), ("band_name", "频段名称", 14),
            ("start", "起始", 9), ("end", "结束", 9), ("step", "步进", 7),
            ("spec_lower", "Spec下限", 9), ("spec_upper", "Spec上限", 9),
        ]
        for index, (key, label, width) in enumerate(fields):
            ttk.Label(editor, text=label).grid(row=0, column=index * 2, sticky="w", padx=(0, 3))
            ttk.Entry(
                editor, textvariable=self.editor_vars[key], width=width
            ).grid(row=0, column=index * 2 + 1, sticky="w", padx=(0, 8))

        ops = ttk.Frame(parent)
        ops.grid(row=4, column=0, columnspan=7, sticky="w", pady=(8, 0))
        for text, command in [
            ("添加为新行", self.add_parameter_row),
            ("更新选中行", self.update_parameter_row),
            ("删除选中行", self.delete_parameter_row),
            ("恢复默认", self.restore_default_parameters),
        ]:
            btn = ttk.Button(ops, text=text, command=command)
            btn.pack(side="left", padx=(0, 6))
            self.controls_to_disable.append((btn, "normal"))

    def _build_point_tab(self, parent):
        """独立的频点清单面板：增删改 + 批量粘贴 + 导入导出。"""
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)

        ttk.Label(
            parent,
            text=(
                "每行 = 一个指定目标频点，仅做精确匹配（容差 1 Hz），目标频点缺失即该点失败。"
                "S参数留空表示沿用全部已配置 S 参数；Spec 上下限留空表示不参与判定。"
            ),
            style="Hint.TLabel",
        ).grid(row=0, column=0, columnspan=5, sticky="w", pady=(0, 6))

        columns = ("name", "freq", "sparams", "lower", "upper")
        self.point_tree = ttk.Treeview(
            parent, columns=columns, show="headings", height=6,
        )
        headings = {
            "name": ("频点名称", 120), "freq": ("频点 MHz", 110),
            "sparams": ("S参数(可空)", 140),
            "lower": ("Spec下限 dB", 100), "upper": ("Spec上限 dB", 100),
        }
        for col in columns:
            self.point_tree.heading(col, text=headings[col][0])
            self.point_tree.column(col, width=headings[col][1], anchor="w")
        self.point_tree.grid(row=1, column=0, columnspan=5, sticky="nsew")
        self.point_tree.bind("<<TreeviewSelect>>", self._on_point_selected)
        self.controls_to_disable.append((self.point_tree, "normal"))

        editor = ttk.Frame(parent)
        editor.grid(row=2, column=0, columnspan=5, sticky="ew", pady=(8, 0))
        for index, (key, label, width) in enumerate([
            ("name", "名称", 12), ("freq_mhz", "频点 MHz", 11),
            ("s_params", "S参数(逗号分隔)", 18),
            ("spec_lower", "Spec下限", 9), ("spec_upper", "Spec上限", 9),
        ]):
            ttk.Label(editor, text=label).grid(row=0, column=index * 2, sticky="w", padx=(0, 3))
            ttk.Entry(
                editor, textvariable=self.point_editor_vars[key], width=width
            ).grid(row=0, column=index * 2 + 1, sticky="w", padx=(0, 8))

        ops = ttk.Frame(parent)
        ops.grid(row=3, column=0, columnspan=5, sticky="w", pady=(8, 0))
        for text, command in [
            ("添加为新行", self.add_point_row),
            ("更新选中行", self.update_point_row),
            ("删除选中行", self.delete_point_row),
            ("批量粘贴…", self.paste_points),
            ("导入 CSV…", self.import_points),
            ("导出 CSV…", self.export_points),
            ("清空", self.clear_points),
        ]:
            btn = ttk.Button(ops, text=text, command=command)
            btn.pack(side="left", padx=(0, 6))
            self.controls_to_disable.append((btn, "normal"))

    def _build_spec_compare_tab(self, parent):
        """Spec 变更良率对比：同一频段极值分别按原/新 Spec 判定并对比良率。"""
        parent.columnconfigure(0, weight=1)

        ttk.Label(
            parent,
            text=(
                "按频段逐点精确取值（容差 1 Hz）后取极值，分别用原 Spec 与新 Spec 判定同一批 die，"
                "输出两者良率及变化。"
            ),
            style="Hint.TLabel",
        ).grid(row=0, column=0, sticky="w", pady=(0, 6))

        self.spec_compare_check = ttk.Checkbutton(
            parent,
            text="启用 Spec 变更良率对比（结果写入 Spec_Compare 工作表）",
            variable=self.spec_compare_enabled_var,
        )
        self.spec_compare_check.grid(row=1, column=0, sticky="w", pady=(0, 8))

        fields = ttk.Frame(parent)
        fields.grid(row=2, column=0, sticky="w")

        # 第一行：S 参数 + 频段范围与步进
        ttk.Label(fields, text="S 参数：").grid(row=0, column=0, sticky="w")
        self.spec_compare_param_combo = ttk.Combobox(
            fields, textvariable=self.spec_compare_param_var,
            values=self._parameter_labels(), state="readonly", width=8,
        )
        self.spec_compare_param_combo.grid(row=0, column=1, sticky="w", padx=(0, 14))

        ttk.Label(fields, text="起始 MHz：").grid(row=0, column=2, sticky="w")
        self.spec_compare_start_entry = ttk.Entry(
            fields, textvariable=self.spec_compare_start_var, width=9
        )
        self.spec_compare_start_entry.grid(row=0, column=3, sticky="w", padx=(0, 14))

        ttk.Label(fields, text="结束 MHz：").grid(row=0, column=4, sticky="w")
        self.spec_compare_end_entry = ttk.Entry(
            fields, textvariable=self.spec_compare_end_var, width=9
        )
        self.spec_compare_end_entry.grid(row=0, column=5, sticky="w", padx=(0, 14))

        ttk.Label(fields, text="步进 MHz：").grid(row=0, column=6, sticky="w")
        self.spec_compare_step_entry = ttk.Entry(
            fields, textvariable=self.spec_compare_step_var, width=9
        )
        self.spec_compare_step_entry.grid(row=0, column=7, sticky="w")

        # 第二行：极值方式 + 卡控方向 + 原/新 Spec
        ttk.Label(fields, text="极值方式：").grid(
            row=1, column=0, sticky="w", pady=(8, 0)
        )
        self.spec_compare_extreme_combo = ttk.Combobox(
            fields, textvariable=self.spec_compare_extreme_var,
            values=("max", "min"), state="readonly", width=8,
        )
        self.spec_compare_extreme_combo.grid(
            row=1, column=1, sticky="w", padx=(0, 14), pady=(8, 0)
        )

        ttk.Label(fields, text="卡控方向：").grid(
            row=1, column=2, sticky="w", pady=(8, 0)
        )
        self.spec_compare_limit_combo = ttk.Combobox(
            fields, textvariable=self.spec_compare_limit_var,
            values=("upper", "lower"), state="readonly", width=8,
        )
        self.spec_compare_limit_combo.grid(
            row=1, column=3, sticky="w", padx=(0, 14), pady=(8, 0)
        )

        ttk.Label(fields, text="原 Spec(dB)：").grid(
            row=1, column=4, sticky="w", pady=(8, 0)
        )
        self.spec_compare_old_entry = ttk.Entry(
            fields, textvariable=self.spec_compare_old_var, width=9
        )
        self.spec_compare_old_entry.grid(
            row=1, column=5, sticky="w", padx=(0, 14), pady=(8, 0)
        )

        ttk.Label(fields, text="新 Spec(dB)：").grid(
            row=1, column=6, sticky="w", pady=(8, 0)
        )
        self.spec_compare_new_entry = ttk.Entry(
            fields, textvariable=self.spec_compare_new_var, width=9
        )
        self.spec_compare_new_entry.grid(
            row=1, column=7, sticky="w", pady=(8, 0)
        )

        ttk.Label(
            parent,
            text=(
                "极值：max=频段内最大值　min=频段内最小值；"
                "卡控：upper=≤ 上限（如最大值不得超过上限）　lower=≥ 下限（如最小值不得低于下限）。"
            ),
            style="Hint.TLabel",
        ).grid(row=3, column=0, sticky="w", pady=(8, 0))

        self.spec_compare_result_label = ttk.Label(
            parent,
            textvariable=self.spec_compare_result_var,
            style="Status.TLabel",
            justify="left",
            wraplength=860,
        )
        self.spec_compare_result_label.grid(row=4, column=0, sticky="w", pady=(8, 0))

        self.controls_to_disable.extend([
            (self.spec_compare_check, "normal"),
            (self.spec_compare_param_combo, "readonly"),
            (self.spec_compare_extreme_combo, "readonly"),
            (self.spec_compare_limit_combo, "readonly"),
            (self.spec_compare_start_entry, "normal"),
            (self.spec_compare_end_entry, "normal"),
            (self.spec_compare_step_entry, "normal"),
            (self.spec_compare_old_entry, "normal"),
            (self.spec_compare_new_entry, "normal"),
        ])

    # -------------------------- 扩展模块：dBINT / 群时延 --------------------------
    def _build_ext_tab(self, parent):
        """独立扩展模块页签：配置、运行、输出都与正常 SNP 重刷分开。"""
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, weight=1)

        self.ext_notebook = ttk.Notebook(parent)
        self.ext_notebook.grid(row=0, column=0, sticky="nsew")
        dbint_tab = ttk.Frame(self.ext_notebook, padding=6)
        gd_tab = ttk.Frame(self.ext_notebook, padding=6)
        self.ext_notebook.add(dbint_tab, text=" dBINT 重刷 ")
        self.ext_notebook.add(gd_tab, text=" 群时延 Group Delay ")
        self._build_dbint_subtab(dbint_tab)
        self._build_gd_subtab(gd_tab)

        bar = ttk.Frame(parent)
        bar.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        ttk.Label(bar, text="扩展结果前缀：").pack(side="left")
        prefix_entry = ttk.Entry(bar, textvariable=self.ext_prefix_var, width=18)
        prefix_entry.pack(side="left", padx=(2, 8))
        self.ext_start_button = ttk.Button(
            bar, text="开始扩展重刷（独立输出）",
            command=self.start_ext_processing, style="Accent.TButton",
        )
        self.ext_start_button.pack(side="left")
        ttk.Label(
            bar,
            text="与正常 SNP 重刷分开运行，输出独立 Excel（DBINT_* / GD_* 工作表）",
            style="Hint.TLabel",
        ).pack(side="left", padx=(10, 0))
        self.controls_to_disable.append((prefix_entry, "normal"))
        self.controls_to_disable.append((self.ext_start_button, "normal"))

    def _build_dbint_subtab(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)
        header = ttk.Frame(parent)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        self.ext_dbint_check = ttk.Checkbutton(
            header, text="启用 dBINT 重刷", variable=self.ext_dbint_enabled_var,
        )
        self.ext_dbint_check.pack(side="left")
        ttk.Label(
            header,
            text="每个扫描点起窗 + 窗口宽度（越过终点贴边取 终点−窗口），窗内线性均值转 dB，取最大/最小。",
            style="Hint.TLabel",
        ).pack(side="left", padx=(8, 0))
        self.controls_to_disable.append((self.ext_dbint_check, "normal"))

        columns = ("name", "param", "start", "end", "window", "extreme", "lower", "upper")
        self.dbint_tree = ttk.Treeview(parent, columns=columns, show="headings", height=3)
        headings = {
            "name": ("项目名称", 82), "param": ("S参数", 58),
            "start": ("起始 MHz", 76), "end": ("结束 MHz", 76),
            "window": ("窗口宽 MHz", 82), "extreme": ("极值", 58),
            "lower": ("Spec下限 dB", 86), "upper": ("Spec上限 dB", 86),
        }
        for col in columns:
            self.dbint_tree.heading(col, text=headings[col][0])
            self.dbint_tree.column(col, width=headings[col][1], anchor="w")
        self.dbint_tree.grid(row=1, column=0, sticky="nsew")
        self.dbint_tree.bind("<<TreeviewSelect>>", self._on_dbint_selected)
        self.controls_to_disable.append((self.dbint_tree, "normal"))

        editor = ttk.Frame(parent)
        editor.grid(row=2, column=0, sticky="ew", pady=(6, 0))
        fields = [
            ("name", "名称", 8), ("s_param", "S参数", 6),
            ("start_mhz", "起始", 7), ("end_mhz", "结束", 7),
            ("window_mhz", "窗口MHz", 7), ("extreme", "极值", 5),
            ("spec_lower", "Spec下限", 7), ("spec_upper", "Spec上限", 7),
        ]
        for index, (key, label, width) in enumerate(fields):
            ttk.Label(editor, text=label).grid(
                row=0, column=index * 2, sticky="w", padx=(0, 2)
            )
            if key == "extreme":
                widget = ttk.Combobox(
                    editor, textvariable=self.dbint_editor_vars[key],
                    values=("max", "min"), state="readonly", width=width,
                )
                state = "readonly"
            else:
                widget = ttk.Entry(
                    editor, textvariable=self.dbint_editor_vars[key], width=width
                )
                state = "normal"
            widget.grid(row=0, column=index * 2 + 1, sticky="w", padx=(0, 6))
            self.controls_to_disable.append((widget, state))

        ops = ttk.Frame(parent)
        ops.grid(row=3, column=0, sticky="w", pady=(6, 0))
        for text, command in [
            ("添加为新行", self.add_dbint_row),
            ("更新选中行", self.update_dbint_row),
            ("删除选中行", self.delete_dbint_row),
            ("恢复默认", self.restore_default_dbint),
        ]:
            btn = ttk.Button(ops, text=text, command=command)
            btn.pack(side="left", padx=(0, 6))
            self.controls_to_disable.append((btn, "normal"))

    def _build_gd_subtab(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)
        header = ttk.Frame(parent)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        self.ext_gd_check = ttk.Checkbutton(
            header, text="启用群时延重刷", variable=self.ext_gd_enabled_var,
        )
        self.ext_gd_check.pack(side="left")
        ttk.Label(
            header,
            text="相位先展开再按相邻 2/3 点线性拟合求导（端点 2 点、内部 3 点），单位 ns；统计方式 max/min/mean/pp。",
            style="Hint.TLabel",
        ).pack(side="left", padx=(8, 0))
        self.controls_to_disable.append((self.ext_gd_check, "normal"))

        columns = ("name", "param", "start", "end", "stat", "lower", "upper")
        self.gd_tree = ttk.Treeview(parent, columns=columns, show="headings", height=3)
        headings = {
            "name": ("项目名称", 90), "param": ("S参数", 64),
            "start": ("起始 MHz", 86), "end": ("结束 MHz", 86),
            "stat": ("统计方式", 86),
            "lower": ("Spec下限 ns", 90), "upper": ("Spec上限 ns", 90),
        }
        for col in columns:
            self.gd_tree.heading(col, text=headings[col][0])
            self.gd_tree.column(col, width=headings[col][1], anchor="w")
        self.gd_tree.grid(row=1, column=0, sticky="nsew")
        self.gd_tree.bind("<<TreeviewSelect>>", self._on_gd_selected)
        self.controls_to_disable.append((self.gd_tree, "normal"))

        editor = ttk.Frame(parent)
        editor.grid(row=2, column=0, sticky="ew", pady=(6, 0))
        fields = [
            ("name", "名称", 10), ("s_param", "S参数", 7),
            ("start_mhz", "起始", 8), ("end_mhz", "结束", 8),
            ("stat", "统计", 7),
            ("spec_lower", "Spec下限", 8), ("spec_upper", "Spec上限", 8),
        ]
        for index, (key, label, width) in enumerate(fields):
            ttk.Label(editor, text=label).grid(
                row=0, column=index * 2, sticky="w", padx=(0, 2)
            )
            if key == "stat":
                widget = ttk.Combobox(
                    editor, textvariable=self.gd_editor_vars[key],
                    values=("max", "min", "mean", "pp"),
                    state="readonly", width=width,
                )
                state = "readonly"
            else:
                widget = ttk.Entry(
                    editor, textvariable=self.gd_editor_vars[key], width=width
                )
                state = "normal"
            widget.grid(row=0, column=index * 2 + 1, sticky="w", padx=(0, 8))
            self.controls_to_disable.append((widget, state))

        ops = ttk.Frame(parent)
        ops.grid(row=3, column=0, sticky="w", pady=(6, 0))
        for text, command in [
            ("添加为新行", self.add_gd_row),
            ("更新选中行", self.update_gd_row),
            ("删除选中行", self.delete_gd_row),
            ("恢复默认", self.restore_default_gd),
        ]:
            btn = ttk.Button(ops, text=text, command=command)
            btn.pack(side="left", padx=(0, 6))
            self.controls_to_disable.append((btn, "normal"))

    def _build_reim_tab(self, parent):
        """实虚部（Re/Im）独立模块页签：独立配置、独立按钮、独立输出。"""
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)

        ttk.Label(
            parent,
            text=(
                "射频 S 参数复数原理：S = Re + j·Im。DB 格式用 10^(dB/20)×cosφ / sinφ，"
                "MA 格式用幅度×cosφ / sinφ，RI 格式直接取实部/虚部。"
                "频段内逐点管控：所有扫描点都在限内才 PASS，上下限留空的一端不判定。"
            ),
            style="Hint.TLabel",
            wraplength=1000,
            justify="left",
        ).grid(row=0, column=0, sticky="w", pady=(0, 4))

        columns = (
            "name", "param", "start", "end",
            "re_lower", "re_upper", "im_lower", "im_upper",
        )
        self.reim_tree = ttk.Treeview(parent, columns=columns, show="headings", height=4)
        headings = {
            "name": ("项目名称", 88), "param": ("S参数", 56),
            "start": ("起始 MHz", 78), "end": ("结束 MHz", 78),
            "re_lower": ("实部下限", 82), "re_upper": ("实部上限", 82),
            "im_lower": ("虚部下限", 82), "im_upper": ("虚部上限", 82),
        }
        for col in columns:
            self.reim_tree.heading(col, text=headings[col][0])
            self.reim_tree.column(col, width=headings[col][1], anchor="w")
        self.reim_tree.grid(row=1, column=0, sticky="nsew")
        self.reim_tree.bind("<<TreeviewSelect>>", self._on_reim_selected)
        self.controls_to_disable.append((self.reim_tree, "normal"))

        editor = ttk.Frame(parent)
        editor.grid(row=2, column=0, sticky="ew", pady=(6, 0))
        fields = [
            ("name", "名称", 9), ("s_param", "S参数", 6),
            ("start_mhz", "起始", 7), ("end_mhz", "结束", 7),
            ("re_lower", "实部下限", 7), ("re_upper", "实部上限", 7),
            ("im_lower", "虚部下限", 7), ("im_upper", "虚部上限", 7),
        ]
        for index, (key, label, width) in enumerate(fields):
            ttk.Label(editor, text=label).grid(
                row=0, column=index * 2, sticky="w", padx=(0, 2)
            )
            widget = ttk.Entry(
                editor, textvariable=self.reim_editor_vars[key], width=width
            )
            widget.grid(row=0, column=index * 2 + 1, sticky="w", padx=(0, 6))
            self.controls_to_disable.append((widget, "normal"))

        ops = ttk.Frame(parent)
        ops.grid(row=3, column=0, sticky="w", pady=(6, 0))
        for text, command in [
            ("添加为新行", self.add_reim_row),
            ("更新选中行", self.update_reim_row),
            ("删除选中行", self.delete_reim_row),
            ("恢复默认", self.restore_default_reim),
        ]:
            btn = ttk.Button(ops, text=text, command=command)
            btn.pack(side="left", padx=(0, 6))
            self.controls_to_disable.append((btn, "normal"))

        bar = ttk.Frame(parent)
        bar.grid(row=4, column=0, sticky="ew", pady=(8, 0))
        ttk.Label(bar, text="实虚部结果前缀：").pack(side="left")
        prefix_entry = ttk.Entry(bar, textvariable=self.reim_prefix_var, width=18)
        prefix_entry.pack(side="left", padx=(2, 8))
        self.reim_start_button = ttk.Button(
            bar, text="开始实虚部重刷（独立输出）",
            command=self.start_reim_processing, style="Accent.TButton",
        )
        self.reim_start_button.pack(side="left")
        ttk.Label(
            bar,
            text="与正常重刷、dBINT/群时延分开运行，输出独立 Excel（REIM_* 工作表）",
            style="Hint.TLabel",
        ).pack(side="left", padx=(10, 0))
        self.controls_to_disable.append((prefix_entry, "normal"))
        self.controls_to_disable.append((self.reim_start_button, "normal"))

    def _parameter_labels(self) -> tuple[str, ...]:
        """当前已配置频段的 S 参数标签（去重、保持界面顺序）。"""
        labels: list[str] = []
        for row in self.parameter_rows:
            label = str(row.get("parameter", "")).strip().upper()
            if label and label not in labels:
                labels.append(label)
        return tuple(labels)

    def _refresh_spec_param_values(self):
        """频段表变化后同步 Spec 对比的 S 参数候选项。"""
        if not hasattr(self, "spec_compare_param_combo"):
            return
        labels = self._parameter_labels()
        self.spec_compare_param_combo.configure(values=labels)
        current = self.spec_compare_param_var.get().strip().upper()
        if current not in labels:
            self.spec_compare_param_var.set(labels[0] if labels else "")

    def _build_log_section(self, parent):
        frame = ttk.LabelFrame(parent, text="3. 运行日志", padding=8)
        frame.grid(row=4, column=0, sticky="nsew")
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)

        self.log_text = tk.Text(frame, height=4, wrap="none", font=(FONT_FAMILY, 9))
        self.log_text.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scroll.set)
        scroll.grid(row=0, column=1, sticky="ns")

    def _build_status_section(self, parent):
        frame = ttk.Frame(parent)
        frame.grid(row=5, column=0, sticky="ew", pady=(8, 0))
        frame.columnconfigure(1, weight=1)

        self.open_dir_button = ttk.Button(
            frame, text="打开输出目录", command=self.open_output_folder,
            state="disabled",
        )
        self.open_dir_button.grid(row=0, column=0, padx=(0, 10))
        ttk.Label(frame, textvariable=self.status_var, style="Status.TLabel").grid(
            row=0, column=1, sticky="w"
        )
        ttk.Button(frame, text="清空日志", command=self.clear_log).grid(row=0, column=2, padx=(8, 0))
        ttk.Label(frame, text=AUTHOR, foreground="#8A98A8").grid(row=0, column=3, padx=(16, 0))

    def _configure_logging(self):
        handler = QueueLogHandler(self.event_queue)
        handler.setFormatter(logging.Formatter("%(asctime)s  %(levelname)s  %(message)s", "%H:%M:%S"))
        root_logger = logging.getLogger()
        root_logger.setLevel(logging.INFO)
        # 避免重复添加处理器
        for existing in list(root_logger.handlers):
            if isinstance(existing, QueueLogHandler):
                root_logger.removeHandler(existing)
        root_logger.addHandler(handler)

    # -------------------------- 数据源操作 --------------------------
    def add_folder(self):
        path = filedialog.askdirectory(title="选择 SNP 根目录（自动识别所有含 SNP 的文件夹）", parent=self.root)
        if path:
            self._add_paths([path])

    def add_archives(self):
        """多选多个 lot 的压缩包，直接读取包内 SNP，不走手工解压。"""
        paths = filedialog.askopenfilenames(
            title="选择压缩包（可多选多个 lot；直接读取内容，无需解压）",
            filetypes=[
                ("支持的压缩包", "*.zip *.tar *.tar.gz *.tgz *.gz *.7z *.rar"),
                ("所有文件", "*.*"),
            ],
            parent=self.root,
        )
        if paths:
            self._add_paths(list(paths))

    def add_snp_files(self):
        """直接挑选零散的 SNP 文件：现场最常见的用法。"""
        paths = filedialog.askopenfilenames(
            title="选择 SNP 文件（可多选）",
            filetypes=[
                ("SNP 文件", "*.s2p *.s3p *.s4p *.s5p *.s6p *.s7p *.s8p"),
                ("所有文件", "*.*"),
            ],
            parent=self.root,
        )
        if paths:
            self._add_paths(list(paths))

    def _add_paths(self, paths: list[str]):
        added = 0
        rejected: list[str] = []
        for raw in paths:
            path = str(raw).strip().strip("\"'")
            if path in self.source_paths:
                continue
            candidate = Path(path)
            if not (
                candidate.is_dir()
                or snp_vfs.is_archive(candidate)
                or snp_vfs.is_snp_file(candidate)
            ):
                rejected.append(candidate.name)
                continue
            self.source_paths.append(path)
            added += 1
        if added:
            self._refresh_source_list()
            self.status_var.set(f"已添加 {added} 个数据源，共 {len(self.source_paths)} 个")
        if rejected:
            messagebox.showwarning(
                "已跳过不支持的文件",
                "以下文件不是 SNP 文件也不是支持的压缩包，已跳过：\n"
                + "\n".join(rejected[:10]),
                parent=self.root,
            )

    def remove_selected_source(self):
        selected = set(self.source_list.curselection())
        if not selected:
            return
        self.source_paths = [
            p for i, p in enumerate(self.source_paths) if i not in selected
        ]
        self._refresh_source_list()

    def clear_sources(self):
        self.source_paths.clear()
        self._refresh_source_list()

    def _refresh_source_list(self):
        self.source_list.delete(0, "end")
        for path in self.source_paths:
            p = Path(path)
            if snp_vfs.is_archive(p):
                kind = "压缩包"
            elif p.is_dir():
                kind = "文件夹"
            elif snp_vfs.is_snp_file(p):
                kind = "SNP文件"
            else:
                kind = "未知"
            self.source_list.insert("end", f"[{kind}] {path}")

    # -------------------------- 参数表操作 --------------------------
    def _refresh_parameter_table(self, select_index=None):
        self.param_tree.delete(*self.param_tree.get_children())
        for row in self.parameter_rows:
            self.param_tree.insert("", "end", values=(
                row["parameter"], row["band_name"],
                row["start"], row["end"], row["step"],
                row.get("spec_lower", ""), row.get("spec_upper", ""),
            ))
        children = self.param_tree.get_children()
        if children and select_index is not None:
            index = min(select_index, len(children) - 1)
            self.param_tree.selection_set(children[index])
        self._refresh_spec_param_values()

    def _on_parameter_selected(self, _event=None):
        selected = self.param_tree.selection()
        if not selected:
            return
        values = self.param_tree.item(selected[0], "values")
        if len(values) < 7:
            return
        for key, value in zip(
            ("parameter", "band_name", "start", "end", "step",
             "spec_lower", "spec_upper"), values
        ):
            self.editor_vars[key].set(value)

    def _read_editor_row(self) -> dict:
        parameter = self.editor_vars["parameter"].get().strip().upper()
        if not PARAMETER_PATTERN.match(parameter):
            raise ValueError("S 参数格式应为 S11~S88，例如 S31")
        band_name = self.editor_vars["band_name"].get().strip()
        start = self.editor_vars["start"].get().strip()
        end = self.editor_vars["end"].get().strip()
        step = self.editor_vars["step"].get().strip()
        for value, label in ((start, "起始"), (end, "结束"), (step, "步进")):
            try:
                float(value)
            except ValueError as exc:
                raise ValueError(f"{label}频率必须是数字") from exc

        spec_lower = self.editor_vars["spec_lower"].get().strip()
        spec_upper = self.editor_vars["spec_upper"].get().strip()
        for value, label in ((spec_lower, "Spec下限"), (spec_upper, "Spec上限")):
            if value:
                try:
                    float(value)
                except ValueError as exc:
                    raise ValueError(f"{label}必须是数字") from exc
        if spec_lower and spec_upper and float(spec_lower) > float(spec_upper):
            raise ValueError("Spec 下限不能大于上限")

        return {
            "parameter": parameter,
            "band_name": band_name or f"{start}_{end}",
            "start": start, "end": end, "step": step,
            "spec_lower": spec_lower, "spec_upper": spec_upper,
        }

    def add_parameter_row(self):
        try:
            row = self._read_editor_row()
        except ValueError as exc:
            messagebox.showwarning("参数无效", str(exc), parent=self.root)
            return
        self.parameter_rows.append(row)
        self._refresh_parameter_table(select_index=len(self.parameter_rows) - 1)

    def update_parameter_row(self):
        selected = self.param_tree.selection()
        if not selected:
            messagebox.showwarning("未选中", "请先选中一行。", parent=self.root)
            return
        try:
            row = self._read_editor_row()
        except ValueError as exc:
            messagebox.showwarning("参数无效", str(exc), parent=self.root)
            return
        index = self.param_tree.index(selected[0])
        self.parameter_rows[index] = row
        self._refresh_parameter_table(select_index=index)

    def delete_parameter_row(self):
        selected = self.param_tree.selection()
        if not selected:
            return
        index = self.param_tree.index(selected[0])
        self.parameter_rows.pop(index)
        self._refresh_parameter_table(select_index=min(index, len(self.parameter_rows) - 1))

    def restore_default_parameters(self):
        self.parameter_rows = [dict(r) for r in DEFAULT_PARAMETER_ROWS]
        self._refresh_parameter_table(select_index=0)

    # -------------------------- dBINT 配置表操作 --------------------------
    def _refresh_dbint_table(self, select_index=None):
        self.dbint_tree.delete(*self.dbint_tree.get_children())
        for row in self.dbint_rows:
            self.dbint_tree.insert("", "end", values=(
                row.get("name", ""), row.get("s_param", ""),
                row.get("start_mhz", ""), row.get("end_mhz", ""),
                row.get("window_mhz", ""), row.get("extreme", "max"),
                row.get("spec_lower", ""), row.get("spec_upper", ""),
            ))
        children = self.dbint_tree.get_children()
        if children and select_index is not None:
            index = min(select_index, len(children) - 1)
            self.dbint_tree.selection_set(children[index])

    def _on_dbint_selected(self, _event=None):
        selected = self.dbint_tree.selection()
        if not selected:
            return
        values = self.dbint_tree.item(selected[0], "values")
        if len(values) < 8:
            return
        for key, value in zip(
            ("name", "s_param", "start_mhz", "end_mhz", "window_mhz",
             "extreme", "spec_lower", "spec_upper"), values
        ):
            self.dbint_editor_vars[key].set(value)

    def _read_dbint_editor_row(self) -> dict:
        name = self.dbint_editor_vars["name"].get().strip()
        if not name:
            raise ValueError("项目名称不能为空")
        s_param = self.dbint_editor_vars["s_param"].get().strip().upper()
        if not PARAMETER_PATTERN.match(s_param):
            raise ValueError("S 参数格式应为 S11~S88，例如 S31")
        numbers = {}
        for key, label in (
            ("start_mhz", "起始频率"), ("end_mhz", "结束频率"),
            ("window_mhz", "窗口宽度"),
        ):
            text = self.dbint_editor_vars[key].get().strip()
            try:
                numbers[key] = float(text)
            except ValueError as exc:
                raise ValueError(f"{label}必须是数字") from exc
        if numbers["start_mhz"] >= numbers["end_mhz"]:
            raise ValueError("起始频率必须小于结束频率")
        if numbers["window_mhz"] <= 0:
            raise ValueError("窗口宽度必须大于 0")
        extreme = self.dbint_editor_vars["extreme"].get().strip().lower()
        if extreme not in {"max", "min"}:
            raise ValueError("极值方式只能为 max 或 min")
        spec_lower = self.dbint_editor_vars["spec_lower"].get().strip()
        spec_upper = self.dbint_editor_vars["spec_upper"].get().strip()
        for value, label in ((spec_lower, "Spec下限"), (spec_upper, "Spec上限")):
            if value:
                try:
                    float(value)
                except ValueError as exc:
                    raise ValueError(f"{label}必须是数字") from exc
        if spec_lower and spec_upper and float(spec_lower) > float(spec_upper):
            raise ValueError("Spec 下限不能大于上限")
        return {
            "name": name, "s_param": s_param,
            "start_mhz": str(numbers["start_mhz"]),
            "end_mhz": str(numbers["end_mhz"]),
            "window_mhz": str(numbers["window_mhz"]),
            "extreme": extreme,
            "spec_lower": spec_lower, "spec_upper": spec_upper,
        }

    def add_dbint_row(self):
        try:
            row = self._read_dbint_editor_row()
        except ValueError as exc:
            messagebox.showwarning("dBINT 配置无效", str(exc), parent=self.root)
            return
        self.dbint_rows.append(row)
        self._refresh_dbint_table(select_index=len(self.dbint_rows) - 1)

    def update_dbint_row(self):
        selected = self.dbint_tree.selection()
        if not selected:
            messagebox.showwarning("未选中", "请先选中一行 dBINT 配置。", parent=self.root)
            return
        try:
            row = self._read_dbint_editor_row()
        except ValueError as exc:
            messagebox.showwarning("dBINT 配置无效", str(exc), parent=self.root)
            return
        index = self.dbint_tree.index(selected[0])
        self.dbint_rows[index] = row
        self._refresh_dbint_table(select_index=index)

    def delete_dbint_row(self):
        selected = self.dbint_tree.selection()
        if not selected:
            return
        index = self.dbint_tree.index(selected[0])
        self.dbint_rows.pop(index)
        self._refresh_dbint_table(select_index=min(index, len(self.dbint_rows) - 1))

    def restore_default_dbint(self):
        self.dbint_rows = [dict(r) for r in DEFAULT_DBINT_ROWS]
        self._refresh_dbint_table(select_index=0)

    # -------------------------- 群时延配置表操作 --------------------------
    def _refresh_gd_table(self, select_index=None):
        self.gd_tree.delete(*self.gd_tree.get_children())
        for row in self.gd_rows:
            self.gd_tree.insert("", "end", values=(
                row.get("name", ""), row.get("s_param", ""),
                row.get("start_mhz", ""), row.get("end_mhz", ""),
                row.get("stat", "max"),
                row.get("spec_lower", ""), row.get("spec_upper", ""),
            ))
        children = self.gd_tree.get_children()
        if children and select_index is not None:
            index = min(select_index, len(children) - 1)
            self.gd_tree.selection_set(children[index])

    def _on_gd_selected(self, _event=None):
        selected = self.gd_tree.selection()
        if not selected:
            return
        values = self.gd_tree.item(selected[0], "values")
        if len(values) < 7:
            return
        for key, value in zip(
            ("name", "s_param", "start_mhz", "end_mhz", "stat",
             "spec_lower", "spec_upper"), values
        ):
            self.gd_editor_vars[key].set(value)

    def _read_gd_editor_row(self) -> dict:
        name = self.gd_editor_vars["name"].get().strip()
        if not name:
            raise ValueError("项目名称不能为空")
        s_param = self.gd_editor_vars["s_param"].get().strip().upper()
        if not PARAMETER_PATTERN.match(s_param):
            raise ValueError("S 参数格式应为 S11~S88，例如 S31")
        numbers = {}
        for key, label in (("start_mhz", "起始频率"), ("end_mhz", "结束频率")):
            text = self.gd_editor_vars[key].get().strip()
            try:
                numbers[key] = float(text)
            except ValueError as exc:
                raise ValueError(f"{label}必须是数字") from exc
        if numbers["start_mhz"] >= numbers["end_mhz"]:
            raise ValueError("起始频率必须小于结束频率")
        stat = self.gd_editor_vars["stat"].get().strip().lower()
        if stat not in {"max", "min", "mean", "pp"}:
            raise ValueError("统计方式只能为 max / min / mean / pp")
        spec_lower = self.gd_editor_vars["spec_lower"].get().strip()
        spec_upper = self.gd_editor_vars["spec_upper"].get().strip()
        for value, label in ((spec_lower, "Spec下限"), (spec_upper, "Spec上限")):
            if value:
                try:
                    float(value)
                except ValueError as exc:
                    raise ValueError(f"{label}必须是数字") from exc
        if spec_lower and spec_upper and float(spec_lower) > float(spec_upper):
            raise ValueError("Spec 下限不能大于上限")
        return {
            "name": name, "s_param": s_param,
            "start_mhz": str(numbers["start_mhz"]),
            "end_mhz": str(numbers["end_mhz"]),
            "stat": stat,
            "spec_lower": spec_lower, "spec_upper": spec_upper,
        }

    def add_gd_row(self):
        try:
            row = self._read_gd_editor_row()
        except ValueError as exc:
            messagebox.showwarning("群时延配置无效", str(exc), parent=self.root)
            return
        self.gd_rows.append(row)
        self._refresh_gd_table(select_index=len(self.gd_rows) - 1)

    def update_gd_row(self):
        selected = self.gd_tree.selection()
        if not selected:
            messagebox.showwarning("未选中", "请先选中一行群时延配置。", parent=self.root)
            return
        try:
            row = self._read_gd_editor_row()
        except ValueError as exc:
            messagebox.showwarning("群时延配置无效", str(exc), parent=self.root)
            return
        index = self.gd_tree.index(selected[0])
        self.gd_rows[index] = row
        self._refresh_gd_table(select_index=index)

    def delete_gd_row(self):
        selected = self.gd_tree.selection()
        if not selected:
            return
        index = self.gd_tree.index(selected[0])
        self.gd_rows.pop(index)
        self._refresh_gd_table(select_index=min(index, len(self.gd_rows) - 1))

    def restore_default_gd(self):
        self.gd_rows = [dict(r) for r in DEFAULT_GD_ROWS]
        self._refresh_gd_table(select_index=0)

    # -------------------------- 实虚部配置表操作 --------------------------
    def _refresh_reim_table(self, select_index=None):
        self.reim_tree.delete(*self.reim_tree.get_children())
        for row in self.reim_rows:
            self.reim_tree.insert("", "end", values=(
                row.get("name", ""), row.get("s_param", ""),
                row.get("start_mhz", ""), row.get("end_mhz", ""),
                row.get("re_lower", ""), row.get("re_upper", ""),
                row.get("im_lower", ""), row.get("im_upper", ""),
            ))
        children = self.reim_tree.get_children()
        if children and select_index is not None:
            index = min(select_index, len(children) - 1)
            self.reim_tree.selection_set(children[index])

    def _on_reim_selected(self, _event=None):
        selected = self.reim_tree.selection()
        if not selected:
            return
        values = self.reim_tree.item(selected[0], "values")
        if len(values) < 8:
            return
        for key, value in zip(
            ("name", "s_param", "start_mhz", "end_mhz",
             "re_lower", "re_upper", "im_lower", "im_upper"), values
        ):
            self.reim_editor_vars[key].set(value)

    def _read_reim_editor_row(self) -> dict:
        name = self.reim_editor_vars["name"].get().strip()
        if not name:
            raise ValueError("项目名称不能为空")
        s_param = self.reim_editor_vars["s_param"].get().strip().upper()
        if not PARAMETER_PATTERN.match(s_param):
            raise ValueError("S 参数格式应为 S11~S88，例如 S31")
        numbers = {}
        for key, label in (("start_mhz", "起始频率"), ("end_mhz", "结束频率")):
            text = self.reim_editor_vars[key].get().strip()
            try:
                numbers[key] = float(text)
            except ValueError as exc:
                raise ValueError(f"{label}必须是数字") from exc
        if numbers["start_mhz"] >= numbers["end_mhz"]:
            raise ValueError("起始频率必须小于结束频率")
        limits = {}
        for key, label in (
            ("re_lower", "实部下限"), ("re_upper", "实部上限"),
            ("im_lower", "虚部下限"), ("im_upper", "虚部上限"),
        ):
            text = self.reim_editor_vars[key].get().strip()
            if text:
                try:
                    float(text)
                except ValueError as exc:
                    raise ValueError(f"{label}必须是数字") from exc
            limits[key] = text
        for low_key, up_key, label in (
            ("re_lower", "re_upper", "实部"), ("im_lower", "im_upper", "虚部"),
        ):
            if (limits[low_key] and limits[up_key]
                    and float(limits[low_key]) > float(limits[up_key])):
                raise ValueError(f"{label}下限不能大于上限")
        return {
            "name": name, "s_param": s_param,
            "start_mhz": str(numbers["start_mhz"]),
            "end_mhz": str(numbers["end_mhz"]),
            **limits,
        }

    def add_reim_row(self):
        try:
            row = self._read_reim_editor_row()
        except ValueError as exc:
            messagebox.showwarning("实虚部配置无效", str(exc), parent=self.root)
            return
        self.reim_rows.append(row)
        self._refresh_reim_table(select_index=len(self.reim_rows) - 1)

    def update_reim_row(self):
        selected = self.reim_tree.selection()
        if not selected:
            messagebox.showwarning("未选中", "请先选中一行实虚部配置。", parent=self.root)
            return
        try:
            row = self._read_reim_editor_row()
        except ValueError as exc:
            messagebox.showwarning("实虚部配置无效", str(exc), parent=self.root)
            return
        index = self.reim_tree.index(selected[0])
        self.reim_rows[index] = row
        self._refresh_reim_table(select_index=index)

    def delete_reim_row(self):
        selected = self.reim_tree.selection()
        if not selected:
            return
        index = self.reim_tree.index(selected[0])
        self.reim_rows.pop(index)
        self._refresh_reim_table(select_index=min(index, len(self.reim_rows) - 1))

    def restore_default_reim(self):
        self.reim_rows = [dict(r) for r in DEFAULT_REIM_ROWS]
        self._refresh_reim_table(select_index=0)

    # -------------------------- 频点清单操作 --------------------------
    def _refresh_point_table(self, select_index=None):
        self.point_tree.delete(*self.point_tree.get_children())
        for row in self.point_rows:
            self.point_tree.insert("", "end", values=(
                row.get("name", ""), row.get("freq_mhz", ""),
                row.get("s_params", ""), row.get("spec_lower", ""),
                row.get("spec_upper", ""),
            ))
        children = self.point_tree.get_children()
        if children and select_index is not None:
            index = min(select_index, len(children) - 1)
            self.point_tree.selection_set(children[index])

    def _on_point_selected(self, _event=None):
        selected = self.point_tree.selection()
        if not selected:
            return
        values = self.point_tree.item(selected[0], "values")
        if len(values) < 5:
            return
        for key, value in zip(
            ("name", "freq_mhz", "s_params", "spec_lower", "spec_upper"), values
        ):
            self.point_editor_vars[key].set(value)

    def _read_point_row(self) -> dict:
        name = self.point_editor_vars["name"].get().strip()
        freq = self.point_editor_vars["freq_mhz"].get().strip()
        s_params = self.point_editor_vars["s_params"].get().strip()
        spec_lower = self.point_editor_vars["spec_lower"].get().strip()
        spec_upper = self.point_editor_vars["spec_upper"].get().strip()

        if not freq:
            raise ValueError("频点频率不能为空")
        try:
            float(freq)
        except ValueError as exc:
            raise ValueError("频点频率必须是数字") from exc

        for value, label in ((spec_lower, "Spec下限"), (spec_upper, "Spec上限")):
            if value:
                try:
                    float(value)
                except ValueError as exc:
                    raise ValueError(f"{label}必须是数字") from exc
        if spec_lower and spec_upper and float(spec_lower) > float(spec_upper):
            raise ValueError("Spec 下限不能大于上限")

        # S 参数做格式校验，避免把垃圾值带进核心层。
        if s_params:
            for token in s_params.split(","):
                token = token.strip().upper()
                if token and not PARAMETER_PATTERN.match(token):
                    raise ValueError(f"S 参数 '{token}' 格式应为 S11~S88")

        return {
            "name": name,
            "freq_mhz": freq,
            "s_params": s_params,
            "spec_lower": spec_lower,
            "spec_upper": spec_upper,
        }

    def add_point_row(self):
        try:
            row = self._read_point_row()
        except ValueError as exc:
            messagebox.showwarning("频点无效", str(exc), parent=self.root)
            return
        if not row["name"]:
            row["name"] = f"F{len(self.point_rows) + 1}"
        self.point_rows.append(row)
        self._refresh_point_table(select_index=len(self.point_rows) - 1)

    def update_point_row(self):
        selected = self.point_tree.selection()
        if not selected:
            messagebox.showwarning("未选中", "请先选中一行频点。", parent=self.root)
            return
        try:
            row = self._read_point_row()
        except ValueError as exc:
            messagebox.showwarning("频点无效", str(exc), parent=self.root)
            return
        index = self.point_tree.index(selected[0])
        self.point_rows[index] = row
        self._refresh_point_table(select_index=index)

    def delete_point_row(self):
        selected = self.point_tree.selection()
        if not selected:
            return
        index = self.point_tree.index(selected[0])
        self.point_rows.pop(index)
        self._refresh_point_table(select_index=min(index, len(self.point_rows) - 1))

    def clear_points(self):
        if not self.point_rows:
            return
        if not messagebox.askyesno(
            "确认清空", f"确定清空全部 {len(self.point_rows)} 个频点吗？",
            parent=self.root,
        ):
            return
        self.point_rows.clear()
        self._refresh_point_table()

    def paste_points(self):
        """从剪贴板批量粘贴频点。

        支持每行一个频点，列之间用逗号 / 制表符 / 空格分隔：
            名称, 频点MHz, S参数, Spec下限, Spec上限
        只给一个数字时按「仅频点」处理，名称自动编号。
        """
        try:
            text = self.root.clipboard_get()
        except Exception:
            messagebox.showwarning("剪贴板为空", "剪贴板中没有可粘贴的内容。", parent=self.root)
            return

        lines = [line.strip() for line in text.splitlines()]
        lines = [line for line in lines if line and not line.startswith("#")]
        if not lines:
            messagebox.showwarning("无有效内容", "剪贴板内容中没有可识别的频点。", parent=self.root)
            return

        parsed, errors = parse_point_text(text)

        if not parsed:
            messagebox.showwarning(
                "粘贴失败", "没有解析出有效频点。\n\n" + "\n".join(errors[:10]),
                parent=self.root,
            )
            return

        # 名称为空则自动编号，避免重复名称导致校验失败。
        assign_point_names(parsed, self.point_rows)

        self.point_rows.extend(parsed)
        self._refresh_point_table(select_index=len(self.point_rows) - len(parsed))
        self.status_var.set(f"已粘贴 {len(parsed)} 个频点")
        messagebox.showinfo(
            "粘贴完成", f"已追加 {len(parsed)} 个频点。", parent=self.root
        )

    def import_points(self):
        """从 CSV 文件导入频点清单。"""
        path = filedialog.askopenfilename(
            title="导入频点清单",
            filetypes=[("CSV 文件", "*.csv"), ("所有文件", "*.*")],
            parent=self.root,
        )
        if not path:
            return

        try:
            with open(path, "r", encoding="utf-8-sig", newline="") as fh:
                rows = list(csv.reader(fh))
        except OSError as exc:
            messagebox.showerror("导入失败", f"无法读取文件：{exc}", parent=self.root)
            return

        if not rows:
            messagebox.showwarning("文件为空", "所选 CSV 文件没有内容。", parent=self.root)
            return

        # 跳过表头（首行含非数字且列名匹配已知字段）。
        header_keywords = ("name", "freq", "名称", "频点", "s参数", "sparam", "spec")
        if any(
            keyword in " ".join(rows[0]).lower() for keyword in header_keywords
        ):
            rows = rows[1:]

        parsed, errors = [], []
        for number, tokens in enumerate(rows, start=1):
            cells = [str(token).strip() for token in tokens]
            if not any(cells):
                continue
            # 复用粘贴解析的列定位规则，保证两条路径行为一致。
            values = (cells + [""] * 5)[:5]
            name, freq, s_params, lower, upper = values[:5]
            try:
                float(freq)
            except ValueError:
                errors.append(f"第 {number} 行频点不是数字：{freq}")
                continue
            parsed.append({
                "name": name, "freq_mhz": freq, "s_params": s_params,
                "spec_lower": lower, "spec_upper": upper,
            })

        if not parsed:
            messagebox.showwarning(
                "导入失败", "没有解析出有效频点。\n\n" + "\n".join(errors[:10]),
                parent=self.root,
            )
            return

        self.point_rows.extend(parsed)
        self._refresh_point_table(select_index=len(self.point_rows) - len(parsed))
        messagebox.showinfo(
            "导入完成", f"已追加 {len(parsed)} 个频点。", parent=self.root
        )

    def export_points(self):
        """把频点清单导出为 CSV。"""
        if not self.point_rows:
            messagebox.showwarning("无内容", "频点清单为空，无需导出。", parent=self.root)
            return

        path = filedialog.asksaveasfilename(
            title="导出频点清单",
            defaultextension=".csv",
            filetypes=[("CSV 文件", "*.csv")],
            initialfile="频点清单.csv",
            parent=self.root,
        )
        if not path:
            return

        try:
            with open(path, "w", encoding="utf-8-sig", newline="") as fh:
                writer = csv.writer(fh)
                writer.writerow(["名称", "频点MHz", "S参数", "Spec下限", "Spec上限"])
                for row in self.point_rows:
                    writer.writerow([
                        row.get("name", ""), row.get("freq_mhz", ""),
                        row.get("s_params", ""), row.get("spec_lower", ""),
                        row.get("spec_upper", ""),
                    ])
        except OSError as exc:
            messagebox.showerror("导出失败", f"无法写入文件：{exc}", parent=self.root)
            return

        self.status_var.set(f"频点清单已导出：{path}")
        messagebox.showinfo("导出完成", f"已导出 {len(self.point_rows)} 个频点。", parent=self.root)

    # -------------------------- 输出路径与配置保存 --------------------------
    def browse_output_dir(self):
        initial = self.output_path_var.get().strip()
        if not initial and self.last_output_dir:
            initial = str(self.last_output_dir)
        folder = filedialog.askdirectory(
            title="选择输出目录（留空则输出到原 SNP 文件夹）",
            initialdir=initial or None,
            parent=self.root,
        )
        if folder:
            self.output_path_var.set(folder)
            self.output_dir = Path(folder)

    def clear_output_dir(self):
        """恢复默认：不指定输出路径，写回各 SNP / 压缩包所在文件夹。"""
        self.output_path_var.set("")
        self.output_dir = None

    def _resolve_output_dir(self) -> Path | None:
        text = self.output_path_var.get().strip().strip('"')
        if text:
            return Path(text).expanduser()
        # 兼容外部直接赋值 app.output_dir 的调用方式
        return self.output_dir

    def _validate_output_dir(self, output_dir: Path | None) -> bool:
        if output_dir is None:
            return True
        if not _writable(output_dir):
            messagebox.showerror(
                "输出路径不可写",
                f"无法写入输出目录：\n{output_dir}\n请重新选择路径，或留空使用原 SNP 文件夹。",
                parent=self.root,
            )
            return False
        return True

    def _get_selective_text(self) -> str:
        try:
            return self.selective_text.get("1.0", "end-1c")
        except tk.TclError:
            return ""

    def _set_selective_text(self, text: str) -> None:
        widget = self.selective_text
        previous = str(widget.cget("state"))
        widget.configure(state="normal")
        widget.delete("1.0", "end")
        if text:
            widget.insert("1.0", text)
        widget.configure(state=previous if previous in {"normal", "disabled"} else "normal")

    @staticmethod
    def _clean_config_rows(raw, template: dict) -> list[dict] | None:
        """把配置里的行整理成完整字段的字符串字典；格式不对返回 None。"""
        if not isinstance(raw, list):
            return None
        rows: list[dict] = []
        for item in raw:
            if not isinstance(item, dict):
                continue
            row = {}
            for key, default in template.items():
                value = item.get(key, default)
                row[key] = "" if value is None else str(value)
            rows.append(row)
        return rows or None

    def _config_snapshot(self) -> dict:
        return {
            "version": 1,
            "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "parameter_rows": [dict(row) for row in self.parameter_rows],
            "point_rows": [dict(row) for row in self.point_rows],
            "analysis_mode": self.analysis_mode_var.get(),
            "point_output": self.point_output_var.get(),
            "extreme": self.extreme_var.get(),
            "recursive": bool(self.recursive_var.get()),
            "output_prefix": self.output_prefix_var.get(),
            "zero_db": self.zero_db_var.get(),
            "output_path": self.output_path_var.get().strip(),
            "selective_enabled": bool(self.selective_enabled_var.get()),
            "selective_pairs_text": self._get_selective_text(),
            "spec_compare": {
                "enabled": bool(self.spec_compare_enabled_var.get()),
                "param": self.spec_compare_param_var.get(),
                "start": self.spec_compare_start_var.get(),
                "end": self.spec_compare_end_var.get(),
                "step": self.spec_compare_step_var.get(),
                "extreme": self.spec_compare_extreme_var.get(),
                "limit": self.spec_compare_limit_var.get(),
                "old_spec": self.spec_compare_old_var.get(),
                "new_spec": self.spec_compare_new_var.get(),
            },
            "dbint_enabled": bool(self.ext_dbint_enabled_var.get()),
            "gd_enabled": bool(self.ext_gd_enabled_var.get()),
            "dbint_rows": [dict(row) for row in self.dbint_rows],
            "gd_rows": [dict(row) for row in self.gd_rows],
            "ext_prefix": self.ext_prefix_var.get(),
            "reim_rows": [dict(row) for row in self.reim_rows],
            "reim_prefix": self.reim_prefix_var.get(),
        }

    def _apply_config(self, data: dict) -> None:
        if not isinstance(data, dict):
            raise ValueError("配置文件内容不是 JSON 对象")

        rows = self._clean_config_rows(data.get("parameter_rows"), DEFAULT_PARAMETER_ROWS[0])
        if rows:
            self.parameter_rows = rows
        rows = self._clean_config_rows(data.get("point_rows"), DEFAULT_POINT_ROWS[0])
        if rows:
            self.point_rows = rows

        mode = str(data.get("analysis_mode", "")).strip()
        if mode in {"band", "point", "both"}:
            self.analysis_mode_var.set(mode)
        point_output = str(data.get("point_output", "")).strip()
        if point_output in {"separate", "combined"}:
            self.point_output_var.set(point_output)
        extreme = str(data.get("extreme", "")).strip()
        if extreme in {"min", "max"}:
            self.extreme_var.set(extreme)
        if "recursive" in data:
            self.recursive_var.set(bool(data.get("recursive")))
        if isinstance(data.get("output_prefix"), str):
            self.output_prefix_var.set(data["output_prefix"])
        if data.get("zero_db") not in (None, ""):
            self.zero_db_var.set(str(data["zero_db"]))
        output_path = str(data.get("output_path") or "").strip()
        self.output_path_var.set(output_path)
        self.output_dir = Path(output_path).expanduser() if output_path else None
        if "selective_enabled" in data:
            self.selective_enabled_var.set(bool(data.get("selective_enabled")))
        if isinstance(data.get("selective_pairs_text"), str):
            self._set_selective_text(data["selective_pairs_text"])

        spec = data.get("spec_compare")
        if isinstance(spec, dict):
            self.spec_compare_enabled_var.set(bool(spec.get("enabled")))
            if str(spec.get("param", "")).strip():
                self.spec_compare_param_var.set(str(spec["param"]).strip().upper())
            for key, var in (
                ("start", self.spec_compare_start_var),
                ("end", self.spec_compare_end_var),
                ("step", self.spec_compare_step_var),
                ("old_spec", self.spec_compare_old_var),
                ("new_spec", self.spec_compare_new_var),
            ):
                if spec.get(key) not in (None, ""):
                    var.set(str(spec[key]))
            if spec.get("extreme") in {"max", "min"}:
                self.spec_compare_extreme_var.set(spec["extreme"])
            if spec.get("limit") in {"upper", "lower"}:
                self.spec_compare_limit_var.set(spec["limit"])

        if "dbint_enabled" in data:
            self.ext_dbint_enabled_var.set(bool(data.get("dbint_enabled")))
        if "gd_enabled" in data:
            self.ext_gd_enabled_var.set(bool(data.get("gd_enabled")))
        rows = self._clean_config_rows(data.get("dbint_rows"), DEFAULT_DBINT_ROWS[0])
        if rows:
            for row in rows:
                if row.get("extreme") not in {"max", "min"}:
                    row["extreme"] = "max"
            self.dbint_rows = rows
        rows = self._clean_config_rows(data.get("gd_rows"), DEFAULT_GD_ROWS[0])
        if rows:
            for row in rows:
                if row.get("stat") not in {"max", "min", "mean", "pp"}:
                    row["stat"] = "max"
            self.gd_rows = rows
        if isinstance(data.get("ext_prefix"), str):
            self.ext_prefix_var.set(data["ext_prefix"])
        rows = self._clean_config_rows(data.get("reim_rows"), DEFAULT_REIM_ROWS[0])
        if rows:
            self.reim_rows = rows
        if isinstance(data.get("reim_prefix"), str):
            self.reim_prefix_var.set(data["reim_prefix"])

    def save_config(self, silent: bool = False) -> bool:
        """把当前全部配置写入 JSON；silent=True 用于自动保存，不弹窗。"""
        path = config_file_path()
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            temp = path.with_name(path.name + ".tmp")
            temp.write_text(
                json.dumps(self._config_snapshot(), ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
            os.replace(temp, path)
        except OSError as exc:
            if not silent:
                messagebox.showerror(
                    "保存配置失败", f"无法写入配置文件：\n{path}\n{exc}",
                    parent=self.root,
                )
            return False
        if not silent:
            self._append_log(f"配置已保存：{path}")
            self.status_var.set("配置已保存")
            messagebox.showinfo(
                "配置已保存",
                f"当前配置已保存：\n{path}\n下次启动会自动加载。",
                parent=self.root,
            )
        return True

    def save_config_clicked(self):
        self.save_config(silent=False)

    def _load_config(self) -> bool:
        path = config_file_path()
        if not path.is_file():
            return False
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            if not isinstance(data, dict):
                raise ValueError("配置格式无效")
            self._apply_config(data)
        except (OSError, ValueError, TypeError) as exc:
            self._append_log(f"读取上次配置失败，已使用默认配置：{exc}（{path}）")
            return False
        self._append_log(f"已加载上次保存的配置：{path}")
        return True

    # -------------------------- 处理流程 --------------------------
    def _build_core_settings(self) -> dict:
        selections: dict[str, list[tuple]] = {}
        for row in self.parameter_rows:
            band = (
                row["band_name"], float(row["start"]),
                float(row["end"]), float(row["step"]),
                float(row["spec_lower"]) if row.get("spec_lower") else None,
                float(row["spec_upper"]) if row.get("spec_upper") else None,
            )
            selections.setdefault(row["parameter"], []).append(band)

        pairs = []
        for label in selections:
            match = PARAMETER_PATTERN.match(label)
            if match:
                # S31 → group(1)=输出端口3, group(2)=输入端口1，
                # 核心层的端口对顺序是 (输出, 输入)。
                pairs.append((int(match.group(1)), int(match.group(2))))

        if not pairs:
            raise ValueError("请至少配置一个 S 参数")

        # 全局 BANDS 只作为「某参数未单独配频段」时的回落值，
        # 之前用 [:1] 只取第一个频段，回落到别的参数时会悄悄少算频段。
        bands = tuple(
            band for group in selections.values() for band in group
        )

        point_list = []
        for row in self.point_rows:
            point_list.append({
                "name": row.get("name", ""),
                "freq_mhz": row.get("freq_mhz", ""),
                "s_params": row.get("s_params", "") or None,
                "spec_lower": row.get("spec_lower", "") or None,
                "spec_upper": row.get("spec_upper", "") or None,
            })

        return {
            "S_PARAMETERS": pairs,
            "EXTREME_MODE": self.extreme_var.get(),
            "ZERO_MAGNITUDE_DB": self.zero_db_var.get(),
            "S_PARAMETER_BANDS": selections,
            "BANDS": bands,
            "ANALYSIS_MODE": self.analysis_mode_var.get(),
            "POINT_LIST": point_list,
            "POINT_OUTPUT_MODE": self.point_output_var.get(),
            "SPEC_COMPARE_ENABLED": bool(self.spec_compare_enabled_var.get()),
            "SPEC_COMPARE_S_PARAM": self.spec_compare_param_var.get().strip().upper(),
            "SPEC_COMPARE_START_MHZ": self.spec_compare_start_var.get().strip(),
            "SPEC_COMPARE_END_MHZ": self.spec_compare_end_var.get().strip(),
            "SPEC_COMPARE_STEP_MHZ": self.spec_compare_step_var.get().strip(),
            "SPEC_COMPARE_EXTREME": self.spec_compare_extreme_var.get().strip(),
            "SPEC_COMPARE_LIMIT_TYPE": self.spec_compare_limit_var.get().strip(),
            "SPEC_COMPARE_OLD_SPEC_DB": self.spec_compare_old_var.get().strip(),
            "SPEC_COMPARE_NEW_SPEC_DB": self.spec_compare_new_var.get().strip(),
        }

    def _build_ext_settings(self) -> dict:
        """扩展模块（dBINT / 群时延）配置，独立于正常重刷设置。"""
        return {
            "EXT_DBINT_ENABLED": bool(self.ext_dbint_enabled_var.get()),
            "EXT_GD_ENABLED": bool(self.ext_gd_enabled_var.get()),
            "DBINT_ITEMS": [dict(row) for row in self.dbint_rows],
            "GD_ITEMS": [dict(row) for row in self.gd_rows],
        }

    def _build_reim_settings(self) -> dict:
        """实虚部模块配置，独立于正常重刷与 dBINT / 群时延设置。"""
        return {"REIM_ITEMS": [dict(row) for row in self.reim_rows]}

    def start_processing(self):
        if self.running:
            return

        if not self.source_paths:
            messagebox.showwarning(
                "无数据源", "请先添加 SNP 文件、文件夹或压缩包。", parent=self.root
            )
            return

        selective_pairs = None
        if self.selective_enabled_var.get():
            try:
                selective_pairs = core.parse_selective_pairs(self._get_selective_text())
            except ValueError as exc:
                messagebox.showerror("指定批号/片号有误", str(exc), parent=self.root)
                return
            if not selective_pairs:
                messagebox.showwarning(
                    "未填写批号/片号",
                    "已勾选「指定批号/片号重刷」，请在输入框填写批号与片号。\n"
                    "每行一组：批号 片号（例如 A00123 3）。",
                    parent=self.root,
                )
                return

        try:
            settings = self._build_core_settings()
            float(settings["ZERO_MAGNITUDE_DB"])
            core.apply_settings(settings)
            core.validate_configuration()
        except Exception as exc:
            messagebox.showerror("配置校验失败", str(exc), parent=self.root)
            return

        output_dir = self._resolve_output_dir()
        if not self._validate_output_dir(output_dir):
            return
        self.output_dir = output_dir
        self.save_config(silent=True)

        self._set_running(True)
        self._append_log("─" * 76)
        mode_text = core.ANALYSIS_MODES.get(
            settings["ANALYSIS_MODE"], settings["ANALYSIS_MODE"]
        )
        if selective_pairs is not None:
            self._append_log(
                f"开始指定重刷：{len(selective_pairs)} 组批号/片号，模式={mode_text}，"
                f"频点 {len(settings['POINT_LIST'])} 个（精确匹配，只搜索压缩包内文件夹）"
            )
            preview = "；".join(f"{lot} / {wafer}" for lot, wafer in selective_pairs[:12])
            if len(selective_pairs) > 12:
                preview += f" …（共 {len(selective_pairs)} 组）"
            self._append_log(f"指定批号/片号：{preview}")
        else:
            self._append_log(
                f"开始分析：{len(self.source_paths)} 个数据源，"
                f"模式={mode_text}，"
                f"频点 {len(settings['POINT_LIST'])} 个（精确匹配）"
            )
        if self.output_dir is None:
            if selective_pairs is not None:
                self._append_log(
                    "输出位置：压缩包所在文件夹（每个命中组合输出 批号_片号.xlsx，未找到记录也写在这里）"
                )
            else:
                self._append_log("输出位置：各 SNP 所在文件夹（每个文件夹独立生成一份 Excel）")
        else:
            self._append_log(f"结果目录：{self.output_dir}")
        if settings.get("SPEC_COMPARE_ENABLED"):
            self._append_log(
                "Spec 变更对比："
                f"{settings['SPEC_COMPARE_S_PARAM']} "
                f"{settings['SPEC_COMPARE_START_MHZ']}~{settings['SPEC_COMPARE_END_MHZ']} MHz "
                f"步进 {settings['SPEC_COMPARE_STEP_MHZ']} / "
                f"极值 {settings['SPEC_COMPARE_EXTREME']} / "
                f"卡控 {settings['SPEC_COMPARE_LIMIT_TYPE']} / "
                f"原 {settings['SPEC_COMPARE_OLD_SPEC_DB']} dB → "
                f"新 {settings['SPEC_COMPARE_NEW_SPEC_DB']} dB"
            )
            self.spec_compare_result_var.set("正在计算 Spec 变更前后良率…")
        else:
            self.spec_compare_result_var.set("未启用 Spec 变更良率对比。")
        if selective_pairs is not None:
            self.status_var.set("正在搜索压缩包内的批号 / 片号文件夹…")
        else:
            self.status_var.set("正在扫描数据源并识别 SNP 文件夹…")

        # Tk 变量只能在主线程读取：在 worker 里访问 StringVar/BooleanVar 会抛
        # RuntimeError: main thread is not in main loop，整次分析直接失败。
        paths = list(self.source_paths)
        output_dir = self.output_dir
        prefix = self.output_prefix_var.get().strip() or "SNP重测结果"
        recursive = self.recursive_var.get()

        def on_file_progress(i, total, name):
            self.event_queue.put(("progress", f"[{i}/{total}] {Path(name).name}"))

        def on_group_progress(index, total_groups, label, phase, done, count):
            if total_groups > 1:
                prefix_text = f"[文件夹 {index}/{total_groups}] {label}"
            else:
                prefix_text = f"[文件夹] {label}"
            if phase == "start":
                self.event_queue.put(("progress", f"{prefix_text} 开始处理…"))
            elif phase == "export":
                self.event_queue.put(("progress", f"{prefix_text} 正在写入 Excel…"))
            elif phase == "done":
                self.event_queue.put(("progress", f"{prefix_text} 完成"))
            elif phase == "failed":
                self.event_queue.put(("log", f"  ✗ {prefix_text} 输出失败"))

        def worker():
            try:
                with contextlib.redirect_stderr(_QueueWriter(self.event_queue)):
                    report = core.run_analysis(
                        paths=paths,
                        output_dir=output_dir,
                        output_prefix=prefix,
                        recursive=recursive,
                        progress=on_file_progress,
                        group_progress=on_group_progress,
                        selective_pairs=selective_pairs,
                    )
                self.event_queue.put(("done", report))
            except Exception as exc:
                self.event_queue.put(("done", {
                    "status": "export_failed", "output_path": None,
                    "output_paths": [], "groups": [],
                    "errors": [str(exc)], "total": 0, "success": 0, "failed": 0,
                }))

        self.worker = threading.Thread(
            target=worker, name="SNP-Processing-Worker", daemon=True
        )
        self.worker.start()

    def start_ext_processing(self):
        """独立运行 dBINT / 群时延重刷，不触发正常 SNP 重刷，输出独立 Excel。"""
        if self.running:
            return
        if not self.source_paths:
            messagebox.showwarning(
                "无数据源", "请先添加 SNP 文件、文件夹或压缩包。", parent=self.root
            )
            return
        if self.selective_enabled_var.get():
            messagebox.showwarning(
                "指定重刷仅用于「开始处理」",
                "当前勾选了「指定批号/片号重刷」，该功能只作用于普通 SNP 重刷（开始处理）。\n"
                "扩展重刷（dBINT / 群时延）会处理全部数据；如果只想重刷指定批号/片号，"
                "请使用「开始处理」，或取消勾选后再运行扩展重刷。",
                parent=self.root,
            )
            return

        try:
            settings = self._build_ext_settings()
            ext_core.apply_ext_settings(settings)
            ext_core.validate_ext_configuration()
        except Exception as exc:
            messagebox.showerror("扩展配置校验失败", str(exc), parent=self.root)
            return

        output_dir = self._resolve_output_dir()
        if not self._validate_output_dir(output_dir):
            return
        self.output_dir = output_dir
        self.save_config(silent=True)

        self._set_running(True)
        self._append_log("─" * 76)
        self._append_log("开始扩展重刷（dBINT / 群时延独立模块，与正常 SNP 重刷分开输出）")
        if settings["EXT_DBINT_ENABLED"]:
            desc = "；".join(
                f"{item['name']} {str(item.get('s_param', '')).upper()} "
                f"{item.get('start_mhz')}~{item.get('end_mhz')}MHz "
                f"窗口 {item.get('window_mhz')}MHz 取{item.get('extreme', 'max')}"
                for item in settings["DBINT_ITEMS"]
            )
            self._append_log(f"dBINT：{desc or '（无配置）'}")
        else:
            self._append_log("dBINT：未启用")
        if settings["EXT_GD_ENABLED"]:
            desc = "；".join(
                f"{item['name']} {str(item.get('s_param', '')).upper()} "
                f"{item.get('start_mhz')}~{item.get('end_mhz')}MHz "
                f"{item.get('stat', 'max')}"
                for item in settings["GD_ITEMS"]
            )
            self._append_log(f"群时延：{desc or '（无配置）'}")
        else:
            self._append_log("群时延：未启用")
        if self.output_dir is None:
            self._append_log(
                "输出位置：各 SNP 所在文件夹（独立 扩展重测结果_*.xlsx，"
                "不会覆盖正常重刷结果）"
            )
        else:
            self._append_log(f"扩展结果目录：{self.output_dir}")
        self.status_var.set("正在运行 dBINT / 群时延扩展重刷…")

        # 与正常处理一致：Tk 变量只在主线程读取后再交给后台线程。
        paths = list(self.source_paths)
        output_dir = self.output_dir
        prefix = self.ext_prefix_var.get().strip() or "扩展重测结果"
        recursive = self.recursive_var.get()

        def on_file_progress(i, total, name):
            self.event_queue.put(
                ("progress", f"[扩展 {i}/{total}] {Path(name).name}")
            )

        def on_group_progress(index, total_groups, label, phase, done, count):
            prefix_text = (
                f"[扩展 文件夹 {index}/{total_groups}] {label}"
                if total_groups > 1 else f"[扩展 文件夹] {label}"
            )
            if phase == "start":
                self.event_queue.put(("progress", f"{prefix_text} 开始处理…"))
            elif phase == "export":
                self.event_queue.put(("progress", f"{prefix_text} 正在写入 Excel…"))
            elif phase == "done":
                self.event_queue.put(("progress", f"{prefix_text} 完成"))
            elif phase == "failed":
                self.event_queue.put(("log", f"  ✗ {prefix_text} 输出失败"))

        def worker():
            try:
                with contextlib.redirect_stderr(_QueueWriter(self.event_queue)):
                    report = ext_core.run_ext_analysis(
                        paths=paths,
                        output_dir=output_dir,
                        output_prefix=prefix,
                        recursive=recursive,
                        progress=on_file_progress,
                        group_progress=on_group_progress,
                    )
                self.event_queue.put(("ext_done", report))
            except Exception as exc:
                self.event_queue.put(("ext_done", {
                    "status": "export_failed",
                    "output_path": None,
                    "output_paths": [],
                    "groups": [],
                    "errors": [str(exc)],
                    "total": 0, "success": 0, "failed": 0,
                    "dbint_enabled": settings["EXT_DBINT_ENABLED"],
                    "gd_enabled": settings["EXT_GD_ENABLED"],
                }))

        self.worker = threading.Thread(
            target=worker, name="SNP-Ext-Worker", daemon=True
        )
        self.worker.start()

    def start_reim_processing(self):
        """独立运行实虚部（Re/Im）重刷，不触发正常 SNP 重刷与扩展模块，输出独立 Excel。"""
        if self.running:
            return
        if not self.source_paths:
            messagebox.showwarning(
                "无数据源", "请先添加 SNP 文件、文件夹或压缩包。", parent=self.root
            )
            return
        if self.selective_enabled_var.get():
            messagebox.showwarning(
                "指定重刷仅用于「开始处理」",
                "当前勾选了「指定批号/片号重刷」，该功能只作用于普通 SNP 重刷（开始处理）。\n"
                "实虚部重刷会处理全部数据；如果只想重刷指定批号/片号，"
                "请使用「开始处理」，或取消勾选后再运行实虚部重刷。",
                parent=self.root,
            )
            return

        try:
            settings = self._build_reim_settings()
            reim_core.apply_reim_settings(settings)
            reim_core.validate_reim_configuration()
        except Exception as exc:
            messagebox.showerror("实虚部配置校验失败", str(exc), parent=self.root)
            return

        output_dir = self._resolve_output_dir()
        if not self._validate_output_dir(output_dir):
            return
        self.output_dir = output_dir
        self.save_config(silent=True)

        self._set_running(True)
        self._append_log("─" * 76)
        self._append_log("开始实虚部（Re/Im）重刷（独立模块，与正常 SNP 重刷、dBINT/群时延分开输出）")
        desc = "；".join(
            f"{item['name']} {str(item.get('s_param', '')).upper()} "
            f"{item.get('start_mhz')}~{item.get('end_mhz')}MHz "
            f"实部[{item.get('re_lower') or '-∞'}, {item.get('re_upper') or '+∞'}] "
            f"虚部[{item.get('im_lower') or '-∞'}, {item.get('im_upper') or '+∞'}]"
            for item in settings["REIM_ITEMS"]
        )
        self._append_log(f"实虚部：{desc or '（无配置）'}")
        self._append_log(
            "判定口径：频段内逐点管控（所有扫描点都在限内才 PASS，留空的一端不判定）；"
            "DB/MA 由幅度相位换算实虚部，RI 直接取实虚部"
        )
        if self.output_dir is None:
            self._append_log(
                "输出位置：各 SNP 所在文件夹（独立 实虚部重测结果_*.xlsx，"
                "不会覆盖正常重刷与扩展结果）"
            )
        else:
            self._append_log(f"实虚部结果目录：{self.output_dir}")
        self.status_var.set("正在运行实虚部（Re/Im）重刷…")

        # 与正常处理一致：Tk 变量只在主线程读取后再交给后台线程。
        paths = list(self.source_paths)
        output_dir = self.output_dir
        prefix = self.reim_prefix_var.get().strip() or "实虚部重测结果"
        recursive = self.recursive_var.get()

        def on_file_progress(i, total, name):
            self.event_queue.put(
                ("progress", f"[实虚部 {i}/{total}] {Path(name).name}")
            )

        def on_group_progress(index, total_groups, label, phase, done, count):
            prefix_text = (
                f"[实虚部 文件夹 {index}/{total_groups}] {label}"
                if total_groups > 1 else f"[实虚部 文件夹] {label}"
            )
            if phase == "start":
                self.event_queue.put(("progress", f"{prefix_text} 开始处理…"))
            elif phase == "export":
                self.event_queue.put(("progress", f"{prefix_text} 正在写入 Excel…"))
            elif phase == "done":
                self.event_queue.put(("progress", f"{prefix_text} 完成"))
            elif phase == "failed":
                self.event_queue.put(("log", f"  ✗ {prefix_text} 输出失败"))

        def worker():
            try:
                with contextlib.redirect_stderr(_QueueWriter(self.event_queue)):
                    report = reim_core.run_reim_analysis(
                        paths=paths,
                        output_dir=output_dir,
                        output_prefix=prefix,
                        recursive=recursive,
                        progress=on_file_progress,
                        group_progress=on_group_progress,
                    )
                self.event_queue.put(("reim_done", report))
            except Exception as exc:
                self.event_queue.put(("reim_done", {
                    "status": "export_failed",
                    "output_path": None,
                    "output_paths": [],
                    "groups": [],
                    "errors": [str(exc)],
                    "total": 0, "success": 0, "failed": 0,
                    "reim_item_count": len(settings["REIM_ITEMS"]),
                }))

        self.worker = threading.Thread(
            target=worker, name="SNP-Reim-Worker", daemon=True
        )
        self.worker.start()

    def _set_running(self, running: bool):
        self.running = running
        for item in self.controls_to_disable:
            # 兼容历史写法：既接受 (控件, 恢复状态)，也接受裸控件。
            # 裸控件做元组解包会走 tkinter 的 __getitem__ → cget(int) 直接抛 TypeError，
            # 之前正是这一处让「开始处理」按钮点下去毫无反应。
            if isinstance(item, tuple):
                widget, normal_state = item
            else:
                widget, normal_state = item, "normal"
            try:
                widget.configure(state="disabled" if running else normal_state)
            except Exception:
                pass
        self.start_button.configure(state="disabled" if running else "normal")

    def _poll_events(self):
        if self.closing:
            return
        try:
            while True:
                kind, payload = self.event_queue.get_nowait()
                if kind == "log":
                    self._append_log(payload)
                elif kind == "progress":
                    self.status_var.set(payload)
                elif kind == "done":
                    self._processing_done(payload)
                elif kind == "ext_done":
                    self._ext_processing_done(payload)
                elif kind == "reim_done":
                    self._reim_processing_done(payload)
        except queue.Empty:
            pass
        self.root.after(80, self._poll_events)

    def _processing_done(self, report: dict):
        self._set_running(False)
        status = report.get("status")
        selective = report.get("selective")
        if selective is not None:
            self._selective_processing_done(report, selective)
            return
        for error in report.get("errors", []):
            self._append_log(f"提示：{error}")

        if status == "success":
            groups = report.get("groups") or []
            succeeded_groups = [
                g for g in groups if g.get("status") == "success"
            ]
            output_paths = report.get("output_paths") or [
                g.get("output_path") for g in succeeded_groups if g.get("output_path")
            ]
            group_count = report.get("group_count", len(groups))
            succeeded_count = report.get("succeeded_groups", len(succeeded_groups))
            failed_groups = report.get("failed_groups", 0)

            # 默认输出到各 SNP 文件夹时：单组直接指向该文件夹，多组指向它们共同的根目录。
            if self.output_dir is not None:
                self.last_output_dir = Path(self.output_dir)
            elif succeeded_groups:
                dirs = [
                    Path(g["output_dir"]) for g in succeeded_groups
                    if g.get("output_dir")
                ]
                if len(dirs) == 1:
                    self.last_output_dir = dirs[0]
                elif dirs:
                    try:
                        self.last_output_dir = Path(
                            os.path.commonpath([str(d) for d in dirs])
                        )
                    except ValueError:
                        self.last_output_dir = dirs[0]
            else:
                self.last_output_dir = None
            self.open_dir_button.configure(
                state="normal" if self.last_output_dir else "disabled"
            )

            judged = report.get("judged") or 0
            passed = report.get("passed") or 0
            yield_pct = report.get("yield_pct")
            yield_text = (
                f"\n良率：{passed}/{judged} = {yield_pct}%" if yield_pct is not None else ""
            )
            probe_text = (
                f"\n频点记录：{report['probe_count']} 条"
                if report.get("probe_count") else ""
            )

            spec = report.get("spec_compare")
            spec_dialog = ""
            spec_status = ""
            if spec:
                old_y = spec.get("old_yield_pct")
                new_y = spec.get("new_yield_pct")
                delta = spec.get("delta_pp")
                if spec.get("judged"):
                    sign = "+" if delta is not None and delta > 0 else ""
                    spec_dialog = (
                        f"\n\nSpec 变更良率（{spec['s_param']} {spec['band']}，"
                        f"{core.EXTREME_LABELS.get(spec['extreme'], spec['extreme'])}，"
                        f"{core.LIMIT_LABELS.get(spec['limit_type'], spec['limit_type'])}）："
                        f"\n  原 Spec {spec['old_spec']:g} dB：{spec['old_passed']}/{spec['judged']} = {old_y}%"
                        f"\n  新 Spec {spec['new_spec']:g} dB：{spec['new_passed']}/{spec['judged']} = {new_y}%"
                        f"\n  良率变化：{sign}{delta} 百分点"
                        f"（PASS→FAIL {spec['to_fail']}，FAIL→PASS {spec['to_pass']}）"
                    )
                    spec_status = f"，原 Spec 良率 {old_y}% → 新 Spec 良率 {new_y}%"
                    self.spec_compare_result_var.set(
                        f"原 Spec {spec['old_spec']:g} dB：{spec['old_passed']}/{spec['judged']} = {old_y}%"
                        f"　→　新 Spec {spec['new_spec']:g} dB：{spec['new_passed']}/{spec['judged']} = {new_y}%"
                        f"　｜　良率变化：{sign}{delta} 百分点"
                        f"（PASS→FAIL {spec['to_fail']}，FAIL→PASS {spec['to_pass']}）"
                    )
                else:
                    spec_dialog = "\n\nSpec 变更对比：没有可判定的文件（详见 Failed_Files）"
                    self.spec_compare_result_var.set(spec_dialog.strip())
                if spec.get("failed"):
                    spec_dialog += f"\n  对比失败文件：{spec['failed']} 个"
                self._append_log(
                    "Spec 变更良率对比：" + spec_dialog.strip().replace("\n", " | ")
                )

            self._append_log("各文件夹结果：")
            for idx, item in enumerate(groups, 1):
                if item.get("status") == "success":
                    rate = item.get("yield_pct")
                    rate_text = f"，良率 {rate}%" if rate is not None else ""
                    self._append_log(
                        f"  [{idx}/{len(groups)}] {item['group']}："
                        f"文件 {item['total']}，成功 {item['success']}，失败 {item['failed']}"
                        f"{rate_text} → {item['output_path']}"
                    )
                else:
                    self._append_log(
                        f"  [{idx}/{len(groups)}] {item['group']}：输出失败 "
                        + "；".join(item.get("errors") or [])
                    )

            group_text = ""
            if group_count > 1:
                group_text = (
                    f"\n已对 {succeeded_count}/{group_count} 个含 SNP 的文件夹独立重刷，"
                    "每份 Excel 已写入各自 SNP 文件夹。"
                )
                if failed_groups:
                    group_text += f"\n写入失败的文件夹：{failed_groups} 个（详见日志）。"
                if 1 < len(succeeded_groups) <= 6:
                    group_text += "".join(
                        f"\n  · {item['group']}：{item['total']} 个文件"
                        + (
                            f"，良率 {item['yield_pct']}%"
                            if item.get("yield_pct") is not None else ""
                        )
                        for item in succeeded_groups
                    )
                location_text = (
                    f"\n\n输出位置：{self.last_output_dir}\n（各 SNP 文件夹内）"
                )
            elif len(succeeded_groups) == 1:
                location_text = f"\n\n{output_paths[0]}"
            else:
                location_text = ""

            if group_count > 1:
                status_text = (
                    f"完成：{succeeded_count}/{group_count} 个文件夹独立输出；"
                    f"总数 {report['total']}，成功 {report['success']}，"
                    f"失败 {report['failed']}"
                    + (f"，良率 {yield_pct}%" if yield_pct is not None else "")
                    + spec_status
                )
            else:
                status_text = (
                    f"完成：总数 {report['total']}，成功 {report['success']}，"
                    f"失败 {report['failed']}"
                    + (f"，良率 {yield_pct}%" if yield_pct is not None else "")
                    + spec_status
                )
            self.status_var.set(status_text)
            if output_paths:
                self._append_log("Excel 已生成：" + " | ".join(output_paths))

            message = (
                f"总数 {report['total']}，成功 {report['success']}，"
                f"失败 {report['failed']}{yield_text}{probe_text}"
                f"{group_text}{spec_dialog}{location_text}"
            )
            if failed_groups:
                messagebox.showwarning(
                    "处理完成（部分文件夹写入失败）", message, parent=self.root
                )
            else:
                messagebox.showinfo("处理完成", message, parent=self.root)
        elif status == "no_data":
            errors = report.get("errors") or []
            detail = "\n".join(errors[:6])
            self.status_var.set("没有可处理的数据")
            self._append_log("未发现可处理的 SNP 文件，原因如下：")
            for error in errors[:20]:
                self._append_log(f"  · {error}")
            messagebox.showwarning(
                "没有找到可处理的 SNP 文件",
                "所选路径下没有找到可解析的 SNP 文件。\n"
                "请确认给的是包含 .s2p~.s8p 的根目录（支持任意层级子文件夹）、\n"
                "选中的是 SNP 文件，或支持 .zip/.tar/.tar.gz/.tgz/.7z/.rar 压缩包；\n"
                "并确认「递归扫描子目录/包内路径」已勾选。"
                + (f"\n\n具体原因：\n{detail}" if detail else ""),
                parent=self.root,
            )
        else:
            self.status_var.set("处理失败")
            if self.spec_compare_enabled_var.get():
                self.spec_compare_result_var.set("处理失败，未生成 Spec 对比结果（详见日志）。")
            messagebox.showerror(
                "处理失败", "\n".join(report.get("errors", ["未知错误"]))[:600],
                parent=self.root,
            )

    def _selective_processing_done(self, report: dict, selective: dict):
        """指定批号/片号重刷完成后的日志、状态栏与弹窗。"""
        groups = report.get("groups") or []
        succeeded_groups = [g for g in groups if g.get("status") == "success"]
        output_paths = report.get("output_paths") or [
            g.get("output_path") for g in succeeded_groups if g.get("output_path")
        ]
        found = selective.get("found") or []
        missing = selective.get("missing") or []
        requested = selective.get("requested") or []
        missing_path = selective.get("missing_output_path")

        # 供「打开输出目录」使用
        if output_paths:
            if self.output_dir is not None:
                self.last_output_dir = Path(self.output_dir)
            else:
                dirs = [
                    Path(g["output_dir"]) for g in succeeded_groups
                    if g.get("output_dir")
                ]
                if len(dirs) == 1:
                    self.last_output_dir = dirs[0]
                elif dirs:
                    try:
                        self.last_output_dir = Path(
                            os.path.commonpath([str(d) for d in dirs])
                        )
                    except ValueError:
                        self.last_output_dir = dirs[0]
        else:
            self.last_output_dir = None
        self.open_dir_button.configure(
            state="normal" if self.last_output_dir else "disabled"
        )

        self._append_log("指定批号/片号重刷结果：")
        for item in found:
            if item.get("status") == "success":
                rate = item.get("yield_pct")
                rate_text = f"，良率 {rate}%" if rate is not None else ""
                self._append_log(
                    f"  ✓ 批号 {item['lot']} / 片号 {item['wafer']}："
                    f"匹配 {item['file_count']} 个 SNP 文件，成功 {item.get('success', 0)}，"
                    f"失败 {item.get('failed', 0)}{rate_text} → {item.get('output_path')}"
                )
            else:
                detail = "；".join(
                    err
                    for g in groups
                    if g.get("lot") == item["lot"] and g.get("wafer") == item["wafer"]
                    for err in g.get("errors") or []
                )
                self._append_log(
                    f"  ✗ 批号 {item['lot']} / 片号 {item['wafer']}："
                    f"处理失败 {detail}".rstrip()
                )
        for item in missing:
            self._append_log(
                f"  ✗ 批号 {item['lot']} / 片号 {item['wafer']}：{item['reason']}"
            )
        missing_prefixes = [
            f"批号 {item['lot']} / 片号 {item['wafer']}：" for item in missing
        ]
        for error in report.get("errors", []):
            if not any(str(error).startswith(prefix) for prefix in missing_prefixes):
                self._append_log(f"提示：{error}")
        if missing_path:
            self._append_log(f"未找到记录：{missing_path}")
        if selective.get("missing_output_error"):
            self._append_log(f"提示：{selective['missing_output_error']}")
        if output_paths:
            self._append_log("Excel 已生成：" + " | ".join(output_paths))

        spec = report.get("spec_compare")
        spec_text = ""
        if spec and spec.get("judged"):
            old_y = spec.get("old_yield_pct")
            new_y = spec.get("new_yield_pct")
            delta = spec.get("delta_pp")
            sign = "+" if delta is not None and delta > 0 else ""
            self.spec_compare_result_var.set(
                f"原 Spec {spec['old_spec']:g} dB：{spec['old_passed']}/{spec['judged']} = {old_y}%"
                f"　→　新 Spec {spec['new_spec']:g} dB：{spec['new_passed']}/{spec['judged']} = {new_y}%"
                f"　｜　良率变化：{sign}{delta} 百分点"
            )
            spec_text = (
                f"Spec 变更良率（{spec['s_param']} {spec['band']}）："
                f"原 {old_y}% → 新 {new_y}%（变化 {sign}{delta} 百分点）"
            )
        elif self.spec_compare_enabled_var.get():
            self.spec_compare_result_var.set(
                "没有可判定的 Spec 对比结果（详见 Failed_Files）。"
            )

        if not found:
            self.status_var.set(
                f"指定重刷完成：{len(requested)} 组批号/片号均未找到"
            )
        else:
            self.status_var.set(
                f"指定重刷完成：找到 {len(found)}/{len(requested)} 组"
                f"（未找到 {len(missing)} 组），总数 {report.get('total', 0)}，"
                f"成功 {report.get('success', 0)}，失败 {report.get('failed', 0)}"
            )

        # 构造完成弹窗：命中的列出输出文件名，未找到的列出原因；过多时只列前 15 条。
        lines = [
            f"指定批号/片号共 {len(requested)} 组：找到 {len(found)} 组，未找到 {len(missing)} 组。"
        ]
        if found:
            lines.append("")
            for item in found[:15]:
                if item.get("status") == "success":
                    out_name = Path(item["output_path"]).name if item.get("output_path") else ""
                    lines.append(
                        f"✓ 批号 {item['lot']} / 片号 {item['wafer']}："
                        f"{item['file_count']} 个文件 → {out_name}"
                    )
                else:
                    lines.append(
                        f"✗ 批号 {item['lot']} / 片号 {item['wafer']}：Excel 写入失败（详见日志）"
                    )
            if len(found) > 15:
                lines.append(f"… 其余 {len(found) - 15} 组见日志")
        if missing:
            lines.append("")
            lines.append("未找到：")
            for item in missing[:15]:
                lines.append(
                    f"✗ 批号 {item['lot']} / 片号 {item['wafer']}：{item['reason']}"
                )
            if len(missing) > 15:
                lines.append(f"… 其余 {len(missing) - 15} 组见日志")
        if missing_path:
            lines.append(f"\n未找到记录：{missing_path}")
        if spec_text:
            lines.append(f"\n{spec_text}")
        if output_paths:
            lines.append(f"\n输出目录：{self.last_output_dir}")
        message = "\n".join(lines)

        failed_found = [item for item in found if item.get("status") != "success"]
        if not found:
            messagebox.showwarning(
                "指定重刷：未找到指定批号/片号", message, parent=self.root
            )
        elif missing or failed_found:
            messagebox.showwarning(
                "指定重刷完成（部分未找到或写入失败）", message, parent=self.root
            )
        else:
            messagebox.showinfo("指定重刷完成", message, parent=self.root)

    def _ext_processing_done(self, report: dict):
        """扩展模块（dBINT / 群时延）完成后的汇总、日志与弹窗。"""
        self._set_running(False)
        status = report.get("status")
        for error in report.get("errors", []):
            self._append_log(f"提示：{error}")

        if status == "success":
            groups = report.get("groups") or []
            succeeded_groups = [
                g for g in groups if g.get("status") == "success"
            ]
            output_paths = report.get("output_paths") or [
                g.get("output_path") for g in succeeded_groups
                if g.get("output_path")
            ]
            group_count = report.get("group_count", len(groups))
            succeeded_count = report.get("succeeded_groups", len(succeeded_groups))
            failed_groups = report.get("failed_groups", 0)

            if self.output_dir is not None:
                self.last_output_dir = Path(self.output_dir)
            elif succeeded_groups:
                dirs = [
                    Path(g["output_dir"]) for g in succeeded_groups
                    if g.get("output_dir")
                ]
                if len(dirs) == 1:
                    self.last_output_dir = dirs[0]
                elif dirs:
                    try:
                        self.last_output_dir = Path(
                            os.path.commonpath([str(d) for d in dirs])
                        )
                    except ValueError:
                        self.last_output_dir = dirs[0]
            else:
                self.last_output_dir = None
            self.open_dir_button.configure(
                state="normal" if self.last_output_dir else "disabled"
            )

            total = report.get("total", 0)
            success = report.get("success", 0)
            failed = report.get("failed", 0)
            module_lines: list[str] = []
            status_bits: list[str] = []
            if report.get("dbint_enabled"):
                judged = report.get("dbint_judged") or 0
                passed = report.get("dbint_passed") or 0
                if judged:
                    yp = report.get("dbint_yield_pct")
                    module_lines.append(
                        f"dBINT：PASS {passed}/{judged} = {yp}%"
                    )
                    status_bits.append(f"dBINT 良率 {yp}%")
                else:
                    module_lines.append("dBINT：无 Spec 判定结果")
            if report.get("gd_enabled"):
                judged = report.get("gd_judged") or 0
                passed = report.get("gd_passed") or 0
                if judged:
                    yp = report.get("gd_yield_pct")
                    module_lines.append(
                        f"群时延：PASS {passed}/{judged} = {yp}%"
                    )
                    status_bits.append(f"群时延良率 {yp}%")
                else:
                    module_lines.append("群时延：无 Spec 判定结果")
            module_text = (
                "\n" + "\n".join(module_lines) if module_lines else ""
            )

            self._append_log("扩展各文件夹结果：")
            for idx, item in enumerate(groups, 1):
                if item.get("status") == "success":
                    self._append_log(
                        f"  [{idx}/{len(groups)}] {item['group']}："
                        f"文件 {item['total']}，成功 {item['success']}，"
                        f"失败 {item['failed']} → {item['output_path']}"
                    )
                else:
                    self._append_log(
                        f"  [{idx}/{len(groups)}] {item['group']}：输出失败 "
                        + "；".join(item.get("errors") or [])
                    )

            group_text = ""
            if group_count > 1:
                group_text = (
                    f"\n已对 {succeeded_count}/{group_count} 个含 SNP 的"
                    "文件夹/压缩包独立输出扩展结果。"
                )
                if failed_groups:
                    group_text += f"\n写入失败的文件夹：{failed_groups} 个（详见日志）。"
                location_text = (
                    f"\n\n输出位置：{self.last_output_dir}\n（各 SNP 文件夹内）"
                )
            elif len(succeeded_groups) == 1:
                location_text = f"\n\n{output_paths[0]}"
            else:
                location_text = ""

            if group_count > 1:
                status_text = (
                    f"完成（扩展）：{succeeded_count}/{group_count} 个文件夹独立输出；"
                    f"总数 {total}，成功 {success}，失败 {failed}"
                )
            else:
                status_text = (
                    f"完成（扩展）：总数 {total}，成功 {success}，失败 {failed}"
                )
            if status_bits:
                status_text += "；" + "，".join(status_bits)
            self.status_var.set(status_text)
            if output_paths:
                self._append_log("扩展 Excel 已生成：" + " | ".join(output_paths))

            message = (
                f"扩展重刷（dBINT / 群时延）完成\n"
                f"总数 {total}，成功 {success}，失败 {failed}"
                f"{module_text}{group_text}{location_text}"
            )
            if failed_groups:
                messagebox.showwarning(
                    "扩展重刷完成（部分文件夹写入失败）", message, parent=self.root
                )
            else:
                messagebox.showinfo("扩展重刷完成", message, parent=self.root)
        elif status == "no_data":
            errors = report.get("errors") or []
            self.status_var.set("扩展重刷：没有可处理的数据")
            self._append_log("扩展重刷未发现可处理的 SNP 文件：")
            for error in errors[:20]:
                self._append_log(f"  · {error}")
            messagebox.showwarning(
                "没有找到可处理的 SNP 文件",
                "所选路径下没有找到可解析的 SNP 文件。\n"
                + ("\n".join(errors[:6]) if errors else ""),
                parent=self.root,
            )
        else:
            self.status_var.set("扩展重刷失败")
            messagebox.showerror(
                "扩展重刷失败",
                "\n".join(report.get("errors", ["未知错误"]))[:600],
                parent=self.root,
            )

    def _reim_processing_done(self, report: dict):
        """实虚部（Re/Im）独立模块完成后的汇总、日志与弹窗。"""
        self._set_running(False)
        status = report.get("status")
        for error in report.get("errors", []):
            self._append_log(f"提示：{error}")

        if status == "success":
            groups = report.get("groups") or []
            succeeded_groups = [
                g for g in groups if g.get("status") == "success"
            ]
            output_paths = report.get("output_paths") or [
                g.get("output_path") for g in succeeded_groups
                if g.get("output_path")
            ]
            group_count = report.get("group_count", len(groups))
            succeeded_count = report.get("succeeded_groups", len(succeeded_groups))
            failed_groups = report.get("failed_groups", 0)

            if self.output_dir is not None:
                self.last_output_dir = Path(self.output_dir)
            elif succeeded_groups:
                dirs = [
                    Path(g["output_dir"]) for g in succeeded_groups
                    if g.get("output_dir")
                ]
                if len(dirs) == 1:
                    self.last_output_dir = dirs[0]
                elif dirs:
                    try:
                        self.last_output_dir = Path(
                            os.path.commonpath([str(d) for d in dirs])
                        )
                    except ValueError:
                        self.last_output_dir = dirs[0]
            else:
                self.last_output_dir = None
            self.open_dir_button.configure(
                state="normal" if self.last_output_dir else "disabled"
            )

            total = report.get("total", 0)
            success = report.get("success", 0)
            failed = report.get("failed", 0)
            judged = report.get("judged") or 0
            passed = report.get("passed") or 0
            yield_pct = report.get("yield_pct")
            if judged:
                module_line = f"\n实虚部判定：PASS {passed}/{judged} = {yield_pct}%"
                status_bits = f"；实虚部良率 {yield_pct}%"
            else:
                module_line = "\n实虚部：无 Spec 判定结果（上下限均留空）"
                status_bits = ""

            self._append_log("实虚部各文件夹结果：")
            for idx, item in enumerate(groups, 1):
                if item.get("status") == "success":
                    self._append_log(
                        f"  [{idx}/{len(groups)}] {item['group']}："
                        f"文件 {item['total']}，成功 {item['success']}，"
                        f"失败 {item['failed']}，"
                        f"判定 PASS {item.get('passed', 0)}/{item.get('judged', 0)}"
                        f" → {item['output_path']}"
                    )
                else:
                    self._append_log(
                        f"  [{idx}/{len(groups)}] {item['group']}：输出失败 "
                        + "；".join(item.get("errors") or [])
                    )

            group_text = ""
            if group_count > 1:
                group_text = (
                    f"\n已对 {succeeded_count}/{group_count} 个含 SNP 的"
                    "文件夹/压缩包内子文件夹独立输出实虚部结果。"
                )
                if failed_groups:
                    group_text += f"\n写入失败的文件夹：{failed_groups} 个（详见日志）。"
                location_text = (
                    f"\n\n输出位置：{self.last_output_dir}\n（各 SNP 文件夹内）"
                )
                if output_paths:
                    # 多组时把实际文件名列出来，压缩包子文件夹的输出目录与文件名
                    # 不一定能直观对应（都落在压缩包所在目录），列出来便于核对。
                    shown = output_paths[:8]
                    lines = [f"  · {p}" for p in shown]
                    if len(output_paths) > len(shown):
                        lines.append(f"  · …共 {len(output_paths)} 个文件")
                    location_text += "\n" + "\n".join(lines)
            elif len(succeeded_groups) == 1:
                location_text = f"\n\n{output_paths[0]}"
            else:
                location_text = ""

            if group_count > 1:
                status_text = (
                    f"完成（实虚部）：{succeeded_count}/{group_count} 个文件夹独立输出；"
                    f"总数 {total}，成功 {success}，失败 {failed}"
                )
            else:
                status_text = (
                    f"完成（实虚部）：总数 {total}，成功 {success}，失败 {failed}"
                )
            self.status_var.set(status_text + status_bits)
            if output_paths:
                self._append_log("实虚部 Excel 已生成：" + " | ".join(output_paths))

            message = (
                f"实虚部（Re/Im）重刷完成\n"
                f"总数 {total}，成功 {success}，失败 {failed}"
                f"{module_line}{group_text}{location_text}"
            )
            if failed_groups:
                messagebox.showwarning(
                    "实虚部重刷完成（部分文件夹写入失败）", message, parent=self.root
                )
            else:
                messagebox.showinfo("实虚部重刷完成", message, parent=self.root)
        elif status == "no_data":
            errors = report.get("errors") or []
            self.status_var.set("实虚部重刷：没有可处理的数据")
            self._append_log("实虚部重刷未发现可处理的 SNP 文件：")
            for error in errors[:20]:
                self._append_log(f"  · {error}")
            messagebox.showwarning(
                "没有找到可处理的 SNP 文件",
                "所选路径下没有找到可解析的 SNP 文件。\n"
                + ("\n".join(errors[:6]) if errors else ""),
                parent=self.root,
            )
        else:
            self.status_var.set("实虚部重刷失败")
            messagebox.showerror(
                "实虚部重刷失败",
                "\n".join(report.get("errors", ["未知错误"]))[:600],
                parent=self.root,
            )

    def _append_log(self, message: str):
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        lines = int(self.log_text.index("end-1c").split(".")[0])
        if lines > 500:
            self.log_text.delete("1.0", "100.0")

    def clear_log(self):
        self.log_text.delete("1.0", "end")

    def open_output_folder(self):
        if self.last_output_dir and self.last_output_dir.exists():
            self._open_path(self.last_output_dir)
        elif self.output_dir is not None and self.output_dir.exists():
            self._open_path(self.output_dir)
        elif self.source_paths:
            target = Path(self.source_paths[0])
            self._open_path(target if target.is_dir() else target.parent)

    @staticmethod
    def _open_path(path: Path):
        try:
            if sys.platform == "win32":
                subprocess.Popen(["explorer", str(path)])
            else:
                subprocess.Popen(["xdg-open", str(path)])
        except Exception:
            pass

    def on_close(self):
        if self.running:
            if not messagebox.askyesno(
                "任务进行中",
                "处理任务尚未完成，直接关闭可能导致 Excel 写入不完整。\n确定仍要退出吗？",
                parent=self.root,
            ):
                return
        self.closing = True
        self.save_config(silent=True)
        self.root.destroy()


class _QueueWriter:
    """把 stderr 重定向到事件队列。"""

    def __init__(self, event_queue: queue.Queue):
        self.event_queue = event_queue
        self.buffer = ""

    def write(self, text):
        self.buffer += text
        while "\n" in self.buffer:
            line, self.buffer = self.buffer.split("\n", 1)
            if line.strip():
                self.event_queue.put(("log", line))

    def flush(self):
        if self.buffer.strip():
            self.event_queue.put(("log", self.buffer.strip()))
        self.buffer = ""


def enable_windows_dpi_awareness():
    if sys.platform != "win32":
        return
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def set_app_user_model_id(app_id: str = APP_USER_MODEL_ID) -> None:
    """
    给进程设置显式 AppUserModelID。

    Windows 默认按程序路径决定任务栏按钮归属。PyInstaller 单文件每次启动都会
    解压到不同的 _MEIxxxx 临时目录，任务栏可能把窗口归到「无归属」的默认图标，
    表现就是任务栏图标和桌面/EXE 图标不一致。显式指定 ID 后归属稳定。
    """
    if sys.platform != "win32":
        return
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(app_id)
    except Exception:
        pass


def resource_dir() -> Path:
    """资源目录：源码运行时是脚本所在目录，打包后是 _MEIPASS。"""
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS", "."))
    return Path(__file__).resolve().parent


def apply_window_icon(window: tk.Misc) -> bool:
    """
    设置窗口图标。

    优先用多尺寸 ICO：Windows 的 Tk 实现会按系统图标尺寸（16/24/32/48…）
    从 ICO 里挑最合适的一张，高分屏下也不会糊。旧版 ICO 只有 16×16 一张，
    所以标题栏和任务栏都是放大出来的糊图。
    """
    ico = resource_dir() / "app_icon.ico"
    if ico.is_file():
        try:
            window.iconbitmap(default=str(ico))
            return True
        except Exception:
            try:
                window.iconbitmap(str(ico))
                return True
            except Exception:
                pass

    png = resource_dir() / "app_icon.png"
    if png.is_file():
        try:
            photo = tk.PhotoImage(file=str(png))
            window.iconphoto(True, photo)
            window._icon_photo = photo  # 防止被回收导致图标消失
            return True
        except Exception:
            pass
    return False


def run_selftest(argv: list[str]) -> int:
    """
    打包后自检：不开界面，直接跑一遍完整分析并落盘日志。

    现场排查用：`SNP重测工具.exe --selftest <数据源路径>`
    能验证内置 7z、pandas/openpyxl、压缩包免解压读取在目标机器上是否真的可用。
    """
    index = argv.index("--selftest")
    target = argv[index + 1] if len(argv) > index + 1 else str(default_output_dir())
    log_path = app_dir() / f"selftest_{datetime.now():%Y%m%d_%H%M%S}.log"
    lines: list[str] = []

    def emit(text: str) -> None:
        lines.append(str(text))
        print(text)

    base_sheets = {"Wafer_Summary", "Summary", "Detail_Sampled", "Failed_Files"}

    def inspect_outputs(tag: str, report: dict, required: set[str]) -> bool:
        """检查一份或多份输出 Excel（自动分组后每个 SNP 文件夹各有一份）。"""
        outputs = report.get("output_paths") or (
            [report["output_path"]] if report.get("output_path") else []
        )
        emit(
            f"{tag}分组   ：{report.get('group_count', 0)} 个，成功 "
            f"{report.get('succeeded_groups', 0)}，失败 {report.get('failed_groups', 0)}，"
            f"文件数 {report.get('total', 0)}"
        )
        if not outputs:
            return False
        import openpyxl
        all_ok = report.get("status") == "success"
        for out in outputs[:10]:
            if not Path(out).is_file():
                all_ok = False
                continue
            workbook = openpyxl.load_workbook(out, read_only=True)
            sheets = workbook.sheetnames
            workbook.close()
            emit(f"{tag}Excel    ：{Path(out).parent} / {Path(out).name} → {sheets}")
            if not required <= set(sheets):
                all_ok = False
        if len(outputs) > 10:
            emit(f"{tag}（其余 {len(outputs) - 10} 份 Excel 已生成，省略明细）")
        return all_ok

    ok = False
    try:
        emit(f"时间       ：{datetime.now():%Y-%m-%d %H:%M:%S}")
        emit(f"EXE        ：{sys.executable}")
        emit(f"frozen     ：{getattr(sys, 'frozen', False)}")
        emit(f"数据源     ：{target}")
        emit(f"7z.exe     ：{snp_vfs.find_7z()}")
        emit(f"输出目录   ：{app_dir()}（自检统一写到这里，不改动原始 SNP 文件夹）")

        core.validate_configuration()
        report = core.run_analysis(
            paths=[target], output_dir=app_dir(),
            output_prefix="自检", recursive=True,
        )
        for key in ("status", "total", "success", "failed", "probe_count"):
            emit(f"{key:<11}: {report.get(key)}")
        if report.get("errors"):
            for error in report["errors"][:10]:
                emit(f"  错误提示：{error}")

        ok = inspect_outputs("自检", report, base_sheets)

        # 指定批号/片号重刷自检：把示例数据临时打成一个 zip，按批号/片号文件夹搜索
        selective_ok = False
        import shutil
        import tempfile
        import zipfile
        tmp_dir = Path(tempfile.mkdtemp(prefix="snp_selftest_"))
        try:
            s4p_files = sorted(Path(target).rglob("*.s4p"))
            if not s4p_files:
                emit("指定重刷  ：未执行（数据源里没有 .s4p 文件）")
            else:
                src_dir = s4p_files[0].parent
                zip_path = tmp_dir / "LOT_SELFTEST.zip"
                with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
                    for s4p in sorted(src_dir.glob("*.s4p")):
                        zf.write(s4p, f"SNP/A00123/3/{s4p.name}")
                sel_report = core.run_analysis(
                    paths=[str(zip_path)],
                    output_dir=app_dir(),
                    selective_pairs=[("A00123", "3"), ("A00123", "9"), ("ZZZ999", "1")],
                )
                sel = sel_report.get("selective") or {}
                sel_found = sel.get("found", [])
                sel_missing = sel.get("missing", [])
                emit(
                    f"指定重刷  ：请求 3 组，命中 {len(sel_found)} 组（"
                    + "、".join(
                        f"{item['lot']}/{item['wafer']} {item.get('file_count')} 个文件"
                        for item in sel_found
                    )
                    + f"），未找到 {len(sel_missing)} 组"
                )
                for item in sel_missing:
                    emit(f"  未找到    ：{item['lot']}/{item['wafer']} → {item['reason']}")
                selective_ok = inspect_outputs("指定重刷自检", sel_report, base_sheets)
                hit_ok = (
                    len(sel_found) == 1
                    and sel_found[0].get("lot") == "A00123"
                    and sel_found[0].get("wafer") == "3"
                    and sel_found[0].get("status") == "success"
                    and Path(str(sel_found[0].get("output_path", ""))).name == "A00123_3.xlsx"
                    and len(sel_missing) == 2
                    and Path(str(sel.get("missing_output_path", ""))).is_file()
                )
                if not hit_ok:
                    emit("指定重刷  ：命中/未找到结果与预期不一致")
                selective_ok = selective_ok and hit_ok
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)
        ok = ok and selective_ok

        # Spec 变更良率对比自检：按模块默认对比配置（S31 / 3800-4200 / 步进 10 / 原 -32 / 新 -30）
        core.SPEC_COMPARE_ENABLED = True
        spec_report = core.run_analysis(
            paths=[target], output_dir=app_dir(),
            output_prefix="自检Spec", recursive=True,
        )
        spec = spec_report.get("spec_compare")
        spec_ok = False
        if spec_report.get("status") == "success" and spec:
            emit(
                f"Spec 对比  ：{spec.get('s_param')} {spec.get('band')} "
                f"原 {spec.get('old_spec'):g} dB 良率 {spec.get('old_yield_pct')}% → "
                f"新 {spec.get('new_spec'):g} dB 良率 {spec.get('new_yield_pct')}%"
                f"（变化 {spec.get('delta_pp')} 百分点，对比失败 {spec.get('failed')}）"
            )
            spec_ok = inspect_outputs(
                "Spec 自检",
                spec_report,
                base_sheets | {"Spec_Compare", "Spec_Compare_Detail"},
            )
        else:
            emit(
                "Spec 对比  ：未执行（"
                + "; ".join(spec_report.get("errors", [])[:3])
                + "）"
            )
        ok = ok and spec_ok

        # 扩展模块自检：dBINT + 群时延独立输出（默认配置）
        ext_core.apply_ext_settings(ext_core.default_ext_settings())
        ext_ok = False
        try:
            ext_core.validate_ext_configuration()
            ext_report = ext_core.run_ext_analysis(
                paths=[target], output_dir=app_dir(),
                output_prefix="自检扩展", recursive=True,
            )
            if ext_report.get("status") == "success":
                emit(
                    f"扩展重刷  ：dBINT 判定 "
                    f"{ext_report.get('dbint_passed')}/{ext_report.get('dbint_judged')}，"
                    f"群时延判定 "
                    f"{ext_report.get('gd_passed')}/{ext_report.get('gd_judged')}，"
                    f"文件 {ext_report.get('success')}/{ext_report.get('total')} 成功"
                )
                ext_ok = inspect_outputs(
                    "扩展自检",
                    ext_report,
                    {
                        "DBINT_Wafer_Summary", "DBINT_Summary", "DBINT_Detail",
                        "GD_Wafer_Summary", "GD_Summary", "GD_Detail",
                        "Failed_Files",
                    },
                )
            else:
                emit(
                    "扩展重刷  ：未执行（"
                    + "; ".join(ext_report.get("errors", [])[:3])
                    + "）"
                )
        except Exception as exc:
            emit(f"扩展重刷  ：自检异常：{exc}")
        ok = ok and ext_ok

        # 实虚部独立模块自检：示例数据 + 相位换算实虚部，限值取 [-1, 1]
        reim_ok = False
        try:
            reim_core.apply_reim_settings({"REIM_ITEMS": [{
                "name": "自检", "s_param": "S31",
                "start_mhz": "4000", "end_mhz": "4400",
                "re_lower": "-1", "re_upper": "1",
                "im_lower": "-1", "im_upper": "1",
            }]})
            reim_core.validate_reim_configuration()
            reim_report = reim_core.run_reim_analysis(
                paths=[target], output_dir=app_dir(),
                output_prefix="自检实虚部", recursive=True,
            )
            if reim_report.get("status") == "success":
                emit(
                    f"实虚部重刷：判定 PASS {reim_report.get('passed', 0)}/"
                    f"{reim_report.get('judged', 0)} = {reim_report.get('yield_pct')}%，"
                    f"文件 {reim_report.get('success')}/{reim_report.get('total')} 成功"
                )
                reim_ok = inspect_outputs(
                    "实虚部自检", reim_report,
                    {"REIM_Wafer_Summary", "REIM_Summary", "REIM_Detail", "Failed_Files"},
                )
            else:
                emit(
                    "实虚部重刷：未执行（"
                    + "; ".join(reim_report.get("errors", [])[:3]) + "）"
                )
        except Exception as exc:
            emit(f"实虚部重刷：自检异常：{exc}")
        ok = ok and reim_ok

        emit("结论       ：" + ("通过" if ok else "未通过"))
    except Exception:
        emit("自检异常：\n" + traceback.format_exc())

    try:
        log_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
        print(f"日志：{log_path}")
    except OSError:
        pass
    return 0 if ok else 1


def main():
    install_crash_logging()
    enable_windows_dpi_awareness()
    # 必须在创建任何窗口之前设置，否则任务栏已经按默认身份分组了
    set_app_user_model_id()

    if "--selftest" in sys.argv:
        sys.exit(run_selftest(sys.argv))

    root = tk.Tk()
    # 图标要在窗口映射到任务栏之前设好，否则任务栏会先缓存默认的 Tk 图标
    apply_window_icon(root)
    # tk.Tk() 创建时自带一个可见的 200x200 默认窗口，
    # 不立刻 withdraw 的话会在启动动画前闪现一个小白框。
    root.withdraw()
    root.update_idletasks()
    splash = SplashScreen(root)
    state = {"app": None}

    def launch_main():
        try:
            try:
                splash.window.destroy()
            except Exception:
                pass
            # splash 的 overrideredirect 会让 root 继承异常几何属性，
            # 构建主界面前先重置，确保自适应尺寸真正生效。
            root.attributes("-topmost", False)
            root.overrideredirect(False)
            app = SnpGuiProApp(root)
            state["app"] = app
            root.deiconify()
            root.update_idletasks()
            # 兜底：按屏幕比例强制重设几何，防止 splash 残留状态导致窗口缩成默认尺寸。
            sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
            w, h = max(int(sw * 0.84), 980), max(int(sh * 0.86), 700)
            root.geometry(f"{w}x{h}+{(sw - w) // 2}+{max((sh - h) // 2 - 20, 0)}")
            root.lift()
            root.attributes("-topmost", True)
            root.after(300, lambda: root.attributes("-topmost", False))
        except Exception:
            logging.exception("主界面构建失败")
            messagebox.showerror(
                "启动失败", "主界面初始化失败，请查看日志。", parent=root
            )
            root.destroy()

    splash.start(lambda: None)
    # 主界面由独立的 root.after 触发，与动画帧循环解耦，避免动画异常卡在启动页。
    root.after(splash.duration + 200, launch_main)
    root.mainloop()


if __name__ == "__main__":
    main()
