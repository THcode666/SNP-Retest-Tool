# -*- coding: utf-8 -*-
"""
扩展参数重测模块：dBINT 与群时延（Group Delay）。

与正常 SNP 频段/频点重刷完全分开：
1. dBINT：
   在指定频段内，以频段内每个扫描点作为窗口起点、窗口宽度 W MHz（默认 19，
   可改成 17 / 9 等），窗口终点越过频段终点时贴边取 [终点-W, 终点]；
   窗口内先把各点 dB 转成线性信号 10^(dB/20) 求平均，再转回 dB；
   所有窗口取最大值（也可配置 min），输出最优窗口的 dBINT 值与窗口起始频率。
   参考现场代码 search_dBINT_test 的计算口径。
2. 群时延 Group Delay：
   取 S 参数相位（度），沿频率展开相位卷绕后按参考实现求导：
   端点用相邻 2 点、内部用左右 3 点做一次线性拟合得到 dφ/df，
   GD(ns) = -dφ/df / 360 × 1e9（频率换算为 Hz）。
   频段内按 max / min / mean / pp（峰峰值波动）汇总，与 Spec 上下限比对判定。
3. 独立配置、独立入口、独立 Excel（DBINT_* / GD_* 工作表），
   默认与正常结果一样写回各自 SNP 文件夹；多个文件夹/压缩包独立输出。
4. 复用 snp_vfs.SourceSet：压缩包直接读取、无需手工解压，自动分组与去重。

自研 Touchstone 解析，不依赖 scikit-rf，不修改原始 SNP 文件。
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Callable
import logging
import math
import os
import re

import pandas as pd

import snp_core_pro as core
import snp_vfs

# ============================================================================
# 配置区
# ============================================================================

EXT_DBINT_ENABLED = True
EXT_GD_ENABLED = True

DEFAULT_DBINT_ROWS: list[dict] = [
    {
        "name": "dBINT1",
        "s_param": "S31",
        "start_mhz": "4000",
        "end_mhz": "4400",
        "window_mhz": "19",
        "extreme": "max",
        "spec_lower": "",
        "spec_upper": "",
    },
]

DEFAULT_GD_ROWS: list[dict] = [
    {
        "name": "GD1",
        "s_param": "S31",
        "start_mhz": "4000",
        "end_mhz": "4400",
        "stat": "max",
        "spec_lower": "",
        "spec_upper": "",
    },
]

DBINT_ITEMS: list[dict] = [dict(row) for row in DEFAULT_DBINT_ROWS]
GD_ITEMS: list[dict] = [dict(row) for row in DEFAULT_GD_ROWS]

PARAMETER_PATTERN = re.compile(r"^S([1-8])([1-8])$")

DBINT_EXTREME_LABELS = {"max": "最大值", "min": "最小值"}
GD_STAT_LABELS = {
    "max": "最大值",
    "min": "最小值",
    "mean": "均值",
    "pp": "峰峰值(波动)",
}

SUMMARY_BASE_COLUMNS = [
    "源文件名", "wafer_id", "die_x", "die_y", "解析状态", "总体判定", "备注",
]
FAILED_COLUMNS = ["文件路径", "wafer_id", "模块", "失败原因"]
WAFER_COLUMNS = [
    "wafer_id", "文件总数", "成功数", "失败数",
    "判定PASS", "判定FAIL", "参与判定数", "良率_%",
]

DBINT_DETAIL_COLUMNS = [
    "源文件名", "wafer_id", "die_x", "die_y",
    "项目", "S参数", "窗口起始_MHz", "窗口结束_MHz",
    "窗口点数", "窗口均值_dB", "最优窗口",
]
GD_DETAIL_COLUMNS = [
    "源文件名", "wafer_id", "die_x", "die_y",
    "项目", "S参数", "频率_MHz", "相位_deg", "展开相位_deg", "群时延_ns",
]


# ============================================================================
# 配置校验
# ============================================================================

def _optional_float(value, label: str) -> float | None:
    if value is None:
        return None
    text = str(value).strip()
    if text == "":
        return None
    try:
        number = float(text)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"{label} 必须是数字：{value!r}") from exc
    if not math.isfinite(number):
        raise ValueError(f"{label} 不是有限数字：{value!r}")
    return number


def _required_float(value, label: str) -> float:
    number = _optional_float(value, label)
    if number is None:
        raise ValueError(f"{label} 不能为空")
    return number


def _normalize_spec(item: dict, scope: str) -> tuple[float | None, float | None]:
    lower = _optional_float(item.get("spec_lower"), f"{scope} 的 Spec 下限")
    upper = _optional_float(item.get("spec_upper"), f"{scope} 的 Spec 上限")
    if lower is not None and upper is not None and lower > upper:
        raise ValueError(f"{scope} 的 Spec 下限不能大于上限")
    return lower, upper


def normalize_dbint_items(items: list[dict] | None) -> list[dict]:
    """校验并规范化 dBINT 配置项。"""
    normalized: list[dict] = []
    names: set[str] = set()
    for index, item in enumerate(items or [], start=1):
        if not isinstance(item, dict):
            raise ValueError(f"第 {index} 个 dBINT 配置项必须是字典")
        name = str(item.get("name") or "").strip() or f"dBINT{index}"
        if name in names:
            raise ValueError(f"dBINT 项目名称重复：{name}")
        names.add(name)

        label = str(item.get("s_param") or "").strip().upper()
        if not PARAMETER_PATTERN.match(label):
            raise ValueError(
                f"dBINT 项目 {name} 的 S 参数应为 S11~S88，例如 S31：{label or '（空）'}"
            )
        start = _required_float(item.get("start_mhz"), f"dBINT 项目 {name} 的起始频率")
        end = _required_float(item.get("end_mhz"), f"dBINT 项目 {name} 的结束频率")
        window = _required_float(item.get("window_mhz"), f"dBINT 项目 {name} 的窗口宽度")
        if start >= end:
            raise ValueError(f"dBINT 项目 {name} 的起始频率必须小于结束频率")
        if window <= 0:
            raise ValueError(f"dBINT 项目 {name} 的窗口宽度必须大于 0")

        extreme = str(item.get("extreme") or "max").strip().lower()
        if extreme not in DBINT_EXTREME_LABELS:
            raise ValueError(
                f"dBINT 项目 {name} 的极值方式只能为 max 或 min：{extreme}"
            )
        lower, upper = _normalize_spec(item, f"dBINT 项目 {name}")

        normalized.append({
            "name": name,
            "s_param": label,
            "start_mhz": start,
            "end_mhz": end,
            "window_mhz": window,
            "extreme": extreme,
            "spec_lower": lower,
            "spec_upper": upper,
        })
    return normalized


def normalize_gd_items(items: list[dict] | None) -> list[dict]:
    """校验并规范化群时延配置项。"""
    normalized: list[dict] = []
    names: set[str] = set()
    for index, item in enumerate(items or [], start=1):
        if not isinstance(item, dict):
            raise ValueError(f"第 {index} 个群时延配置项必须是字典")
        name = str(item.get("name") or "").strip() or f"GD{index}"
        if name in names:
            raise ValueError(f"群时延项目名称重复：{name}")
        names.add(name)

        label = str(item.get("s_param") or "").strip().upper()
        if not PARAMETER_PATTERN.match(label):
            raise ValueError(
                f"群时延项目 {name} 的 S 参数应为 S11~S88，例如 S31：{label or '（空）'}"
            )
        start = _required_float(item.get("start_mhz"), f"群时延项目 {name} 的起始频率")
        end = _required_float(item.get("end_mhz"), f"群时延项目 {name} 的结束频率")
        if start >= end:
            raise ValueError(f"群时延项目 {name} 的起始频率必须小于结束频率")

        stat = str(item.get("stat") or "max").strip().lower()
        if stat not in GD_STAT_LABELS:
            raise ValueError(
                f"群时延项目 {name} 的统计方式只能为 max / min / mean / pp：{stat}"
            )
        lower, upper = _normalize_spec(item, f"群时延项目 {name}")

        normalized.append({
            "name": name,
            "s_param": label,
            "start_mhz": start,
            "end_mhz": end,
            "stat": stat,
            "spec_lower": lower,
            "spec_upper": upper,
        })
    return normalized


def default_ext_settings() -> dict:
    """扩展模块默认配置（用于自检/测试）。"""
    return {
        "EXT_DBINT_ENABLED": True,
        "EXT_GD_ENABLED": True,
        "DBINT_ITEMS": [dict(row) for row in DEFAULT_DBINT_ROWS],
        "GD_ITEMS": [dict(row) for row in DEFAULT_GD_ROWS],
    }


def apply_ext_settings(settings: dict) -> None:
    """把 GUI 配置写入模块级变量。"""
    global EXT_DBINT_ENABLED, EXT_GD_ENABLED, DBINT_ITEMS, GD_ITEMS
    EXT_DBINT_ENABLED = bool(settings.get("EXT_DBINT_ENABLED", True))
    EXT_GD_ENABLED = bool(settings.get("EXT_GD_ENABLED", True))
    dbint_items = settings.get("DBINT_ITEMS")
    gd_items = settings.get("GD_ITEMS")
    DBINT_ITEMS = [
        dict(row) for row in (
            DEFAULT_DBINT_ROWS if dbint_items is None else dbint_items
        )
    ]
    GD_ITEMS = [
        dict(row) for row in (
            DEFAULT_GD_ROWS if gd_items is None else gd_items
        )
    ]


def validate_ext_configuration() -> None:
    """校验扩展模块配置；供启动处理前调用。"""
    if not EXT_DBINT_ENABLED and not EXT_GD_ENABLED:
        raise ValueError("请至少启用 dBINT 或群时延其中一项")
    if EXT_DBINT_ENABLED:
        items = normalize_dbint_items(DBINT_ITEMS)
        if not items:
            raise ValueError("已启用 dBINT 重刷，但 dBINT 配置列表为空")
    if EXT_GD_ENABLED:
        items = normalize_gd_items(GD_ITEMS)
        if not items:
            raise ValueError("已启用群时延重刷，但群时延配置列表为空")


def _build_ext_plan() -> dict:
    """预计算本次扩展重刷的规范化计划。"""
    validate_ext_configuration()
    dbint_enabled = bool(EXT_DBINT_ENABLED)
    gd_enabled = bool(EXT_GD_ENABLED)
    dbint_items = normalize_dbint_items(DBINT_ITEMS) if dbint_enabled else []
    gd_items = normalize_gd_items(GD_ITEMS) if gd_enabled else []
    labels: list[str] = []
    for item in dbint_items + gd_items:
        if item["s_param"] not in labels:
            labels.append(item["s_param"])
    return {
        "dbint_enabled": dbint_enabled,
        "gd_enabled": gd_enabled,
        "dbint_items": dbint_items,
        "gd_items": gd_items,
        "labels": labels,
    }


def _dbint_prefix(item: dict) -> str:
    return f"DBINT_{item['name']}_{item['s_param']}"


def _gd_prefix(item: dict) -> str:
    return f"GD_{item['name']}_{item['s_param']}"


def get_dbint_summary_columns(plan: dict) -> list[str]:
    columns = list(SUMMARY_BASE_COLUMNS) + ["dBINT总体判定"]
    for item in plan["dbint_items"]:
        prefix = _dbint_prefix(item)
        columns.extend([
            f"{prefix}_dB", f"{prefix}_频率_MHz", f"{prefix}_判定",
        ])
    return columns


def get_gd_summary_columns(plan: dict) -> list[str]:
    columns = list(SUMMARY_BASE_COLUMNS) + ["群时延总体判定"]
    for item in plan["gd_items"]:
        prefix = _gd_prefix(item)
        columns.extend([
            f"{prefix}_ns", f"{prefix}_频率_MHz", f"{prefix}_判定",
        ])
    return columns


# ============================================================================
# Touchstone 解析（带相位）
# ============================================================================

def _pair_to_components(first: float, second: float, data_format: str
                        ) -> tuple[float, float, float, float]:
    """
    把一个复数对换算成 (dB, 相位_deg, 实部, 虚部)。

    Touchstone 三种数据格式统一到复平面（相位按 Touchstone 约定为角度制）：
      DB：|S| = 10^(dB/20)，Re = |S|cosφ，Im = |S|sinφ
      MA：Re = M cosφ，Im = M sinφ
      RI：Re / Im 直接取原值，再换算幅度与相位
    """
    if data_format == "DB":
        db, phase = float(first), float(second)
        magnitude = 10.0 ** (db / 20.0)
        radians = math.radians(phase)
        return db, phase, magnitude * math.cos(radians), magnitude * math.sin(radians)
    if data_format == "MA":
        magnitude, phase = float(first), float(second)
        if magnitude <= 0:
            return core.ZERO_MAGNITUDE_DB, phase, 0.0, 0.0
        radians = math.radians(phase)
        return (
            20.0 * math.log10(magnitude), phase,
            magnitude * math.cos(radians), magnitude * math.sin(radians),
        )
    if data_format == "RI":
        real, imag = float(first), float(second)
        magnitude = math.hypot(real, imag)
        db = core.ZERO_MAGNITUDE_DB if magnitude <= 0 else 20.0 * math.log10(magnitude)
        phase = math.degrees(math.atan2(imag, real)) if (real or imag) else 0.0
        return db, phase, real, imag
    raise ValueError(f"无法识别的数据格式：{data_format}")


def _pair_to_db_phase(first: float, second: float, data_format: str
                      ) -> tuple[float, float]:
    """把一个复数对换算成 (dB, 相位_deg)。"""
    db, phase, _real, _imag = _pair_to_components(first, second, data_format)
    return db, phase


def _parse_traces_impl(text: str, port_count: int,
                       labels: list[str]) -> tuple[
    list[float], dict[str, list[float]], dict[str, list[float]],
    dict[str, list[float]], dict[str, list[float]],
]:
    """
    解析 N 端口 Touchstone，只换算指定的 S 参数。

    返回 (排序后的频率列表 MHz, {标签: [dB]}, {标签: [相位_deg]},
          {标签: [实部]}, {标签: [虚部]})。
    供 parse_traces（dB/相位）与 parse_traces_reim（实部/虚部）共用。
    """
    unique_labels = list(dict.fromkeys(label.upper() for label in labels))
    if not unique_labels:
        raise ValueError("没有需要解析的 S 参数")

    index_by_label: dict[str, int] = {}
    for label in unique_labels:
        match = PARAMETER_PATTERN.match(label)
        if not match:
            raise ValueError(f"S 参数格式应为 S11~S88：{label}")
        index_by_label[label] = core.validate_s_parameter(
            (int(match.group(1)), int(match.group(2))), port_count
        )

    pair_count = port_count * port_count
    numbers_per_frequency = 1 + pair_count * 2
    frequency_factors = {"HZ": 1e-6, "KHZ": 1e-3, "MHZ": 1.0, "GHZ": 1e3}
    frequency_unit, data_format = "GHZ", "MA"
    option_found = False
    numeric_lines: list[tuple[int, list[float]]] = []

    for line_number, raw_line in enumerate(text.splitlines(), 1):
        content = raw_line.split("!", 1)[0].strip()
        if not content:
            continue
        if content.startswith("#"):
            tokens = content[1:].strip().split()
            if not tokens:
                continue
            unit = tokens[0].upper()
            if unit not in frequency_factors:
                raise ValueError(f"第 {line_number} 行频率单位无法识别：'{tokens[0]}'")
            formats = [t.upper() for t in tokens[1:] if t.upper() in {"MA", "DB", "RI"}]
            if not formats:
                raise ValueError(f"第 {line_number} 行未找到 MA、DB 或 RI 数据格式")
            frequency_unit, data_format = unit, formats[0]
            option_found = True
            continue
        if content.startswith("[") and "]" in content:
            continue
        numbers = [
            core._parse_numeric_token(token, line_number)
            for token in content.replace(",", " ").split()
        ]
        if numbers:
            numeric_lines.append((line_number, numbers))

    if not option_found:
        logging.warning("未找到 '#' 选项行，按 Touchstone 默认 GHz、MA 格式处理")
    if not numeric_lines:
        raise ValueError("文件中没有找到可解析的频率数据")

    if core._looks_like_single_line_records(numeric_lines) and all(
        len(numbers) == numbers_per_frequency for _, numbers in numeric_lines
    ):
        records = numeric_lines
    else:
        all_numbers: list[float] = []
        first_line = numeric_lines[0][0]
        for _, numbers in numeric_lines:
            all_numbers.extend(numbers)
        if len(all_numbers) % numbers_per_frequency != 0:
            raise ValueError(
                f"{port_count} 端口每个频率点应有 {numbers_per_frequency} 个数值，"
                f"实际总数 {len(all_numbers)} 无法整除"
            )
        records = []
        for offset in range(0, len(all_numbers), numbers_per_frequency):
            records.append(
                (first_line, all_numbers[offset:offset + numbers_per_frequency])
            )

    factor = frequency_factors[frequency_unit]
    needed_indexes = sorted(set(index_by_label.values()))
    frequencies: list[float] = []
    db_by_label: dict[str, list[float]] = {label: [] for label in unique_labels}
    phase_by_label: dict[str, list[float]] = {label: [] for label in unique_labels}
    re_by_label: dict[str, list[float]] = {label: [] for label in unique_labels}
    im_by_label: dict[str, list[float]] = {label: [] for label in unique_labels}

    for line_number, numbers in records:
        if len(numbers) != numbers_per_frequency:
            raise ValueError(
                f"第 {line_number} 行附近含 {len(numbers)} 个数值，"
                f"{port_count} 端口完整矩阵应为 {numbers_per_frequency} 个"
            )
        freq_mhz = numbers[0] * factor
        if not math.isfinite(freq_mhz):
            raise ValueError(f"第 {line_number} 行频率换算结果无效")

        data_values = numbers[1:]
        cache: dict[int, tuple[float, float, float, float]] = {}
        for pair_index in needed_indexes:
            cache[pair_index] = _pair_to_components(
                data_values[pair_index * 2],
                data_values[pair_index * 2 + 1],
                data_format,
            )
        frequencies.append(freq_mhz)
        for label, pair_index in index_by_label.items():
            db_value, phase_value, real_value, imag_value = cache[pair_index]
            db_by_label[label].append(db_value)
            phase_by_label[label].append(phase_value)
            re_by_label[label].append(real_value)
            im_by_label[label].append(imag_value)

    if not frequencies:
        raise ValueError("文件中没有生成有效的频率点")

    order = sorted(range(len(frequencies)), key=lambda i: frequencies[i])
    sorted_frequencies = [frequencies[i] for i in order]
    for label in unique_labels:
        for bucket in (db_by_label, phase_by_label, re_by_label, im_by_label):
            values = bucket[label]
            bucket[label] = [values[i] for i in order]
    return sorted_frequencies, db_by_label, phase_by_label, re_by_label, im_by_label


def parse_traces(text: str, port_count: int,
                 labels: list[str]) -> tuple[
                     list[float], dict[str, list[float]], dict[str, list[float]]
                 ]:
    """解析 N 端口 Touchstone，返回 (频率 MHz, {标签: [dB]}, {标签: [相位_deg]})。"""
    freqs, db_by_label, phase_by_label, _re, _im = _parse_traces_impl(
        text, port_count, labels
    )
    return freqs, db_by_label, phase_by_label


def parse_traces_reim(text: str, port_count: int,
                      labels: list[str]) -> tuple[
                          list[float], dict[str, list[float]],
                          dict[str, list[float]],
                      ]:
    """解析 N 端口 Touchstone，返回 (频率 MHz, {标签: [实部]}, {标签: [虚部]})。"""
    freqs, _db, _phase, re_by_label, im_by_label = _parse_traces_impl(
        text, port_count, labels
    )
    return freqs, re_by_label, im_by_label


# ============================================================================
# dBINT 计算
# ============================================================================

def compute_dbint_windows(freqs: list[float], values_db: list[float],
                          start_mhz: float, end_mhz: float,
                          window_mhz: float) -> list[dict]:
    """
    计算频段内所有窗口的 dBINT 均值。

    窗口口径（对齐现场 search_dBINT_test）：
      - 以频段内每个扫描点作为窗口起点，窗口终点 = 起点 + 窗口宽度；
      - 终点越过频段终点时贴边取 [频段终点 - 窗口宽度, 频段终点]；
      - 窗口内各点先转线性 10^(dB/20) 求平均，再 20log10 转回 dB；
      - 相同贴边窗口只保留一次，避免重复窗口。
    """
    if len(freqs) != len(values_db):
        raise ValueError("频率与 dB 数据长度不一致")
    if window_mhz <= 0:
        raise ValueError("dBINT 窗口宽度必须大于 0")

    eps = 1e-7
    band = [
        (float(f), float(v))
        for f, v in zip(freqs, values_db)
        if start_mhz - eps <= f <= end_mhz + eps
    ]
    if not band:
        raise ValueError(f"频段 {start_mhz:g}~{end_mhz:g} MHz 内没有扫描点")

    band_freqs = [item[0] for item in band]
    band_values = [item[1] for item in band]
    windows: list[dict] = []
    seen_starts: set[float] = set()
    span = end_mhz - start_mhz

    for freq in band_freqs:
        if freq + window_mhz <= end_mhz + eps:
            win_start, win_end = freq, freq + window_mhz
        else:
            # 贴边窗口：窗口结束固定在频段终点。窗口比频段还宽时退回频段起点。
            win_end = end_mhz
            win_start = max(start_mhz, end_mhz - window_mhz)
            if window_mhz > span:
                win_start = start_mhz
        key = round(win_start, 9)
        if key in seen_starts:
            continue
        seen_starts.add(key)

        points = [
            value
            for f, value in zip(band_freqs, band_values)
            if win_start - eps <= f <= win_end + eps
        ]
        if not points:
            continue
        linear_sum = 0.0
        for value in points:
            if not math.isfinite(value):
                raise ValueError("dB 数据中存在非有限值")
            linear_sum += 10.0 ** (value / 20.0)
        average_linear = linear_sum / len(points)
        average_db = (
            20.0 * math.log10(average_linear)
            if average_linear > 0 else core.ZERO_MAGNITUDE_DB
        )
        windows.append({
            "start_mhz": win_start,
            "end_mhz": win_end,
            "count": len(points),
            "value_db": average_db,
        })

    if not windows:
        raise ValueError("频段内没有生成有效窗口")
    return windows


def compute_dbint_item(freqs: list[float], values_db: list[float],
                       item: dict) -> tuple[dict, list[dict]]:
    """返回 (最优窗口, 全部窗口)。极值相同时保留窗口起始频率更低的那个。"""
    windows = compute_dbint_windows(
        freqs, values_db, item["start_mhz"], item["end_mhz"], item["window_mhz"]
    )
    best = windows[0]
    if item["extreme"] == "max":
        for window in windows[1:]:
            if window["value_db"] > best["value_db"]:
                best = window
    else:
        for window in windows[1:]:
            if window["value_db"] < best["value_db"]:
                best = window
    return best, windows


# ============================================================================
# 群时延计算
# ============================================================================

def unwrap_phase_deg(phases: list[float]) -> list[float]:
    """把相位（度）按相邻差值展开，消除 ±180° 卷绕跳变。"""
    if not phases:
        return []
    unwrapped = [float(phases[0])]
    for phase in phases[1:]:
        value = float(phase)
        previous = unwrapped[-1]
        difference = value - previous
        while difference > 180.0:
            difference -= 360.0
        while difference < -180.0:
            difference += 360.0
        unwrapped.append(previous + difference)
    return unwrapped


def _linear_slope(xs: list[float], ys: list[float]) -> float:
    """最小二乘一次拟合斜率（等价 np.polyfit(..., 1)[0]）。"""
    count = len(xs)
    if count < 2:
        raise ValueError("至少需要 2 个点才能拟合斜率")
    mean_x = sum(xs) / count
    mean_y = sum(ys) / count
    denominator = sum((x - mean_x) ** 2 for x in xs)
    if denominator <= 0:
        raise ValueError("频率点重复，无法计算群时延")
    numerator = sum((x - mean_x) * (y - mean_y) for x, y in zip(xs, ys))
    return numerator / denominator


def compute_group_delay_curve(freqs_mhz: list[float], phases_deg: list[float]
                              ) -> tuple[list[float], list[float]]:
    """
    按参考实现计算全频段群时延曲线。

    端点用相邻 2 点、内部用左右 3 点做一次线性拟合求 dφ/df（相位先展开），
    GD(ns) = slope(deg/Hz) × (-1/360) × 1e9。
    返回 (展开后的相位列表, 群时延 ns 列表)。
    """
    if len(freqs_mhz) != len(phases_deg):
        raise ValueError("频率与相位数据长度不一致")
    if len(freqs_mhz) < 2:
        raise ValueError("群时延至少需要 2 个频率点")

    unwrapped = unwrap_phase_deg(phases_deg)
    freqs_hz = [float(f) * 1e6 for f in freqs_mhz]
    delays: list[float] = []
    for index in range(len(freqs_hz)):
        if index == 0:
            xs = [freqs_hz[0], freqs_hz[1]]
            ys = [unwrapped[0], unwrapped[1]]
        elif index == len(freqs_hz) - 1:
            xs = [freqs_hz[-2], freqs_hz[-1]]
            ys = [unwrapped[-2], unwrapped[-1]]
        else:
            xs = [freqs_hz[index - 1], freqs_hz[index], freqs_hz[index + 1]]
            ys = [unwrapped[index - 1], unwrapped[index], unwrapped[index + 1]]
        slope = _linear_slope(xs, ys)
        delays.append(slope * (-1.0 / 360.0) * 1e9)
    return unwrapped, delays


def compute_gd_item(freqs: list[float], phases: list[float], item: dict,
                    curve_cache: dict[str, tuple[list[float], list[float]]],
                    label: str) -> tuple[float, float | None, list[dict]]:
    """
    计算单个群时延项目的统计值。

    返回 (统计值_ns, 频率_MHz|null, 频段内逐点明细列表)。
    """
    if label not in curve_cache:
        curve_cache[label] = compute_group_delay_curve(freqs, phases)
    unwrapped, delays = curve_cache[label]

    eps = 1e-7
    indices = [
        i for i, f in enumerate(freqs)
        if item["start_mhz"] - eps <= f <= item["end_mhz"] + eps
    ]
    if not indices:
        raise ValueError(
            f"频段 {item['start_mhz']:g}~{item['end_mhz']:g} MHz 内没有扫描点"
        )

    details = [
        {
            "freq_mhz": freqs[i],
            "phase_raw": phases[i],
            "phase_unwrapped": unwrapped[i],
            "gd_ns": delays[i],
        }
        for i in indices
    ]

    stat = item["stat"]
    if stat == "max":
        peak = max(d["gd_ns"] for d in details)
        # 线性相位经拟合会有 1e-13 量级的浮点抖动，并列判定带容差再取最低频，
        # 避免恒定群时延片上最优频率随机漂移。
        tol = 1e-9 * max(1.0, abs(peak))
        best = min(
            (d for d in details if d["gd_ns"] >= peak - tol),
            key=lambda d: d["freq_mhz"],
        )
        return best["gd_ns"], best["freq_mhz"], details
    if stat == "min":
        trough = min(d["gd_ns"] for d in details)
        tol = 1e-9 * max(1.0, abs(trough))
        best = min(
            (d for d in details if d["gd_ns"] <= trough + tol),
            key=lambda d: d["freq_mhz"],
        )
        return best["gd_ns"], best["freq_mhz"], details
    if stat == "mean":
        values = [d["gd_ns"] for d in details]
        return sum(values) / len(values), None, details
    if stat == "pp":
        values = [d["gd_ns"] for d in details]
        return max(values) - min(values), None, details
    raise ValueError(f"不支持的群时延统计方式：{stat}")


# ============================================================================
# 批处理
# ============================================================================

def _wafer_id_of(entry: snp_vfs.SnpSourceFile) -> str:
    path = getattr(entry, "wafer_path", "") or entry.relative_path
    return core.detect_wafer_id(path)


def _empty_row(plan: dict, source_name: str, wafer_id: str) -> dict:
    row = {
        "源文件名": source_name,
        "wafer_id": wafer_id,
        "die_x": None,
        "die_y": None,
        "解析状态": "解析失败",
        "总体判定": "",
        "备注": "",
    }
    if plan["dbint_enabled"]:
        row["dBINT总体判定"] = ""
        for item in plan["dbint_items"]:
            prefix = _dbint_prefix(item)
            row[f"{prefix}_dB"] = None
            row[f"{prefix}_频率_MHz"] = None
            row[f"{prefix}_判定"] = ""
    if plan["gd_enabled"]:
        row["群时延总体判定"] = ""
        for item in plan["gd_items"]:
            prefix = _gd_prefix(item)
            row[f"{prefix}_ns"] = None
            row[f"{prefix}_频率_MHz"] = None
            row[f"{prefix}_判定"] = ""
    return row


def _failed_row(source_name: str, wafer_id: str, module: str,
                reason: str) -> dict:
    return {
        "文件路径": source_name,
        "wafer_id": wafer_id,
        "模块": module,
        "失败原因": reason,
    }


def _verdict_for_failure(item: dict) -> str:
    if item.get("spec_lower") is not None or item.get("spec_upper") is not None:
        return "FAIL"
    return ""


def process_ext_files(files: list[snp_vfs.SnpSourceFile], plan: dict,
                      progress: Callable[[int, int, str], None] | None = None
                      ) -> tuple[list[dict], list[dict], list[dict], list[dict]]:
    """
    处理一组扩展重刷文件。

    返回 (results, dbint_details, gd_details, failures)。
    """
    results: list[dict] = []
    dbint_details: list[dict] = []
    gd_details: list[dict] = []
    failures: list[dict] = []
    total = len(files)

    for index, entry in enumerate(files, 1):
        source_name = entry.display_path
        wafer_id = _wafer_id_of(entry)
        if progress:
            progress(index, total, source_name)

        row = _empty_row(plan, source_name, wafer_id)

        try:
            die_x, die_y = core.parse_die_coordinates(entry.filename)
            row["die_x"], row["die_y"] = die_x, die_y
        except Exception as exc:
            reason = f"文件名坐标解析失败：{exc}"
            row["备注"] = reason
            failures.append(_failed_row(source_name, wafer_id, "文件名", reason))
            results.append(row)
            continue

        try:
            port_count = core.get_port_count(entry.filename)
        except Exception as exc:
            reason = f"SNP 文件类型无法识别：{exc}"
            row["备注"] = reason
            failures.append(_failed_row(source_name, wafer_id, "解析", reason))
            results.append(row)
            continue

        valid_labels: list[str] = []
        invalid_reasons: dict[str, str] = {}
        for label in plan["labels"]:
            match = PARAMETER_PATTERN.match(label)
            if not match:
                invalid_reasons[label] = f"S 参数格式无效：{label}"
                continue
            try:
                core.validate_s_parameter(
                    (int(match.group(1)), int(match.group(2))), port_count
                )
                valid_labels.append(label)
            except ValueError as exc:
                invalid_reasons[label] = str(exc)

        if not valid_labels:
            reason = "SNP 读取失败：" + "；".join(
                f"{label} {text}" for label, text in invalid_reasons.items()
            )
            row["备注"] = reason
            failures.append(_failed_row(source_name, wafer_id, "解析", reason))
            results.append(row)
            continue

        try:
            text = entry.read_text()
            freqs, db_by_label, phase_by_label = parse_traces(
                text, port_count, valid_labels
            )
        except Exception as exc:
            reason = f"SNP 读取或解析失败：{exc}"
            row["备注"] = reason
            failures.append(_failed_row(source_name, wafer_id, "解析", reason))
            results.append(row)
            continue

        evaluated = 0
        notes: list[str] = []

        # ------------------------------ dBINT ------------------------------
        dbint_verdicts: list[str] = []
        if plan["dbint_enabled"]:
            for item in plan["dbint_items"]:
                label = item["s_param"]
                prefix = _dbint_prefix(item)
                if label in invalid_reasons:
                    reason = (
                        f"dBINT 项目 {item['name']}（{label}）失败："
                        f"{invalid_reasons[label]}"
                    )
                    failures.append(
                        _failed_row(source_name, wafer_id, "dBINT", reason)
                    )
                    verdict = _verdict_for_failure(item)
                    row[f"{prefix}_判定"] = verdict
                    if verdict:
                        dbint_verdicts.append(verdict)
                        notes.append(f"dBINT {item['name']} 无法计算判 FAIL")
                    continue
                try:
                    best, windows = compute_dbint_item(
                        freqs, db_by_label[label], item
                    )
                    value = best["value_db"]
                    verdict = core.judge_spec(
                        value, item["spec_lower"], item["spec_upper"]
                    )
                    row[f"{prefix}_dB"] = value
                    row[f"{prefix}_频率_MHz"] = best["start_mhz"]
                    row[f"{prefix}_判定"] = verdict
                    if verdict:
                        dbint_verdicts.append(verdict)
                    evaluated += 1
                    for window in windows:
                        dbint_details.append({
                            "源文件名": source_name,
                            "wafer_id": wafer_id,
                            "die_x": die_x,
                            "die_y": die_y,
                            "项目": item["name"],
                            "S参数": label,
                            "窗口起始_MHz": window["start_mhz"],
                            "窗口结束_MHz": window["end_mhz"],
                            "窗口点数": window["count"],
                            "窗口均值_dB": window["value_db"],
                            "最优窗口": "是" if window is best else "",
                        })
                except Exception as exc:
                    reason = f"dBINT 项目 {item['name']}（{label}）失败：{exc}"
                    failures.append(
                        _failed_row(source_name, wafer_id, "dBINT", reason)
                    )
                    verdict = _verdict_for_failure(item)
                    row[f"{prefix}_判定"] = verdict
                    if verdict:
                        dbint_verdicts.append(verdict)
                        notes.append(f"dBINT {item['name']} 无法计算判 FAIL")
            row["dBINT总体判定"] = (
                "FAIL" if "FAIL" in dbint_verdicts
                else ("PASS" if dbint_verdicts else "")
            )

        # ------------------------------ 群时延 ------------------------------
        gd_verdicts: list[str] = []
        curve_cache: dict[str, tuple[list[float], list[float]]] = {}
        if plan["gd_enabled"]:
            for item in plan["gd_items"]:
                label = item["s_param"]
                prefix = _gd_prefix(item)
                if label in invalid_reasons:
                    reason = (
                        f"群时延项目 {item['name']}（{label}）失败："
                        f"{invalid_reasons[label]}"
                    )
                    failures.append(
                        _failed_row(source_name, wafer_id, "群时延", reason)
                    )
                    verdict = _verdict_for_failure(item)
                    row[f"{prefix}_判定"] = verdict
                    if verdict:
                        gd_verdicts.append(verdict)
                        notes.append(f"群时延 {item['name']} 无法计算判 FAIL")
                    continue
                try:
                    stat_value, stat_freq, band_details = compute_gd_item(
                        freqs, phase_by_label[label], item, curve_cache, label
                    )
                    verdict = core.judge_spec(
                        stat_value, item["spec_lower"], item["spec_upper"]
                    )
                    row[f"{prefix}_ns"] = stat_value
                    row[f"{prefix}_频率_MHz"] = stat_freq
                    row[f"{prefix}_判定"] = verdict
                    if verdict:
                        gd_verdicts.append(verdict)
                    evaluated += 1
                    for detail in band_details:
                        gd_details.append({
                            "源文件名": source_name,
                            "wafer_id": wafer_id,
                            "die_x": die_x,
                            "die_y": die_y,
                            "项目": item["name"],
                            "S参数": label,
                            "频率_MHz": detail["freq_mhz"],
                            "相位_deg": detail["phase_raw"],
                            "展开相位_deg": detail["phase_unwrapped"],
                            "群时延_ns": detail["gd_ns"],
                        })
                except Exception as exc:
                    reason = f"群时延项目 {item['name']}（{label}）失败：{exc}"
                    failures.append(
                        _failed_row(source_name, wafer_id, "群时延", reason)
                    )
                    verdict = _verdict_for_failure(item)
                    row[f"{prefix}_判定"] = verdict
                    if verdict:
                        gd_verdicts.append(verdict)
                        notes.append(f"群时延 {item['name']} 无法计算判 FAIL")
            row["群时延总体判定"] = (
                "FAIL" if "FAIL" in gd_verdicts
                else ("PASS" if gd_verdicts else "")
            )

        all_verdicts = dbint_verdicts + gd_verdicts
        row["总体判定"] = (
            "FAIL" if "FAIL" in all_verdicts
            else ("PASS" if all_verdicts else "")
        )
        if evaluated:
            row["解析状态"] = "成功"
        else:
            row["解析状态"] = "失败"
            notes.append("所有扩展测试项均未能计算")
        summary_bits = [f"{port_count}端口", f"S参数 {','.join(valid_labels)}"]
        if plan["dbint_enabled"]:
            summary_bits.append(f"dBINT {len(plan['dbint_items'])} 项")
        if plan["gd_enabled"]:
            summary_bits.append(f"群时延 {len(plan['gd_items'])} 项")
        row["备注"] = "；".join(summary_bits + notes)
        results.append(row)

    return results, dbint_details, gd_details, failures


def build_wafer_stats(results: list[dict], verdict_column: str) -> list[dict]:
    """按片号统计文件数、成功数与指定判定列的 P/F 良率。"""
    rows: list[dict] = []
    for wafer_id in sorted({r["wafer_id"] for r in results}):
        group = [r for r in results if r["wafer_id"] == wafer_id]
        successes = [r for r in group if r["解析状态"] == "成功"]
        passed = [r for r in group if r.get(verdict_column) == "PASS"]
        failed = [r for r in group if r.get(verdict_column) == "FAIL"]
        judged = len(passed) + len(failed)
        rows.append({
            "wafer_id": wafer_id,
            "文件总数": len(group),
            "成功数": len(successes),
            "失败数": len(group) - len(successes),
            "判定PASS": len(passed),
            "判定FAIL": len(failed),
            "参与判定数": judged,
            "良率_%": round(len(passed) / judged * 100, 3) if judged else None,
        })
    return rows


def _autofit_columns(writer) -> None:
    for worksheet in writer.book.worksheets:
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        sample_rows = min(worksheet.max_row, 200)
        widths: dict[str, int] = {}
        for row_cells in worksheet.iter_rows(min_row=1, max_row=sample_rows):
            for cell in row_cells:
                value = cell.value
                if value is None:
                    continue
                length = len(str(value))
                col = cell.column_letter
                if length > widths.get(col, 0):
                    widths[col] = length
        for col, length in widths.items():
            worksheet.column_dimensions[col].width = min(max(length * 1.2 + 2, 12), 60)


def export_ext_excel(results: list[dict], dbint_details: list[dict],
                     gd_details: list[dict], failures: list[dict],
                     output_path: Path, plan: dict) -> None:
    """导出扩展模块独立 Excel：DBINT_* / GD_* 各自一张汇总、明细、片号统计。"""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    failed_df = pd.DataFrame(failures or [], columns=FAILED_COLUMNS)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        if plan["dbint_enabled"]:
            pd.DataFrame(
                build_wafer_stats(results, "dBINT总体判定"),
                columns=WAFER_COLUMNS,
            ).to_excel(writer, sheet_name="DBINT_Wafer_Summary", index=False)
            pd.DataFrame(
                results, columns=get_dbint_summary_columns(plan)
            ).to_excel(writer, sheet_name="DBINT_Summary", index=False)
            pd.DataFrame(
                dbint_details or [], columns=DBINT_DETAIL_COLUMNS
            ).to_excel(writer, sheet_name="DBINT_Detail", index=False)

        if plan["gd_enabled"]:
            pd.DataFrame(
                build_wafer_stats(results, "群时延总体判定"),
                columns=WAFER_COLUMNS,
            ).to_excel(writer, sheet_name="GD_Wafer_Summary", index=False)
            pd.DataFrame(
                results, columns=get_gd_summary_columns(plan)
            ).to_excel(writer, sheet_name="GD_Summary", index=False)
            pd.DataFrame(
                gd_details or [], columns=GD_DETAIL_COLUMNS
            ).to_excel(writer, sheet_name="GD_Detail", index=False)

        failed_df.to_excel(writer, sheet_name="Failed_Files", index=False)
        _autofit_columns(writer)

    logging.info("扩展重测 Excel 写入成功：%s", output_path)


def _aggregate_verdict(results: list[dict], column: str) -> tuple[int, int, float | None]:
    judged = sum(1 for r in results if r.get(column) in {"PASS", "FAIL"})
    passed = sum(1 for r in results if r.get(column) == "PASS")
    yield_pct = round(passed / judged * 100, 3) if judged else None
    return judged, passed, yield_pct


def run_ext_analysis(paths: list[str], output_dir: Path | None = None,
                     output_prefix: str = "扩展重测结果",
                     recursive: bool = True,
                     progress: Callable[[int, int, str], None] | None = None,
                     group_progress: Callable[
                         [int, int, str, str, int, int], None
                     ] | None = None) -> dict:
    """
    dBINT / 群时延独立重刷入口。

    与 core.run_analysis 相同的自动分组与输出策略：
      output_dir=None 时每组 Excel 写回各自 SNP 文件夹（压缩包写到其所在目录）；
      指定 output_dir 时全部统一写到该目录（多组文件名带组标识）。
    """
    def _notify_group(gi, total_groups, label, phase, done, count):
        if group_progress:
            try:
                group_progress(gi, total_groups, label, phase, done, count)
            except Exception:
                pass

    def _empty_report(status: str, errors: list[str]) -> dict:
        return {
            "status": status,
            "output_path": None,
            "output_paths": [],
            "groups": [],
            "group_count": 0,
            "succeeded_groups": 0,
            "failed_groups": 0,
            "skipped_groups": 0,
            "errors": errors,
            "total": 0, "success": 0, "failed": 0,
            "judged": 0, "passed": 0, "yield_pct": None,
            "dbint_enabled": EXT_DBINT_ENABLED,
            "gd_enabled": EXT_GD_ENABLED,
            "dbint_judged": 0, "dbint_passed": 0, "dbint_yield_pct": None,
            "gd_judged": 0, "gd_passed": 0, "gd_yield_pct": None,
        }

    plan = _build_ext_plan()

    with snp_vfs.SourceSet(paths, recursive=recursive) as source_set:
        source_errors = list(source_set.errors)
        if not source_set.groups:
            return _empty_report(
                "no_data", source_errors or ["没有找到 SNP 文件"]
            )

        work_units: list[tuple[snp_vfs.SnpGroup, list[snp_vfs.SnpSourceFile]]] = []
        skipped_groups = 0
        for group in source_set.groups:
            files = group.files
            if not files:
                skipped_groups += 1
                continue
            work_units.append((group, files))

        if not work_units:
            report = _empty_report("no_data", source_errors + ["没有找到 SNP 文件"])
            report["skipped_groups"] = skipped_groups
            return report

        total_files = sum(len(files) for _, files in work_units)
        total_units = len(work_units)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        prefix = str(output_prefix or "扩展重测结果").strip() or "扩展重测结果"
        override_dir = Path(output_dir) if output_dir is not None else None
        multi_group = total_units > 1

        group_reports: list[dict] = []
        used_paths: set[str] = set()
        overall_done = 0

        for gi, (group, files) in enumerate(work_units, 1):
            _notify_group(gi, total_units, group.label, "start", overall_done, total_files)
            offset = overall_done

            def _progress(i, total, name, offset=offset):
                if progress:
                    progress(offset + i, total_files, name)

            results, dbint_details, gd_details, failures = process_ext_files(
                files, plan, progress=_progress
            )
            overall_done += len(files)

            if override_dir is not None:
                target_dir = override_dir
                stem = (
                    f"{prefix}_{core._safe_slug(group.slug)}_{timestamp}"
                    if multi_group
                    else f"{prefix}_{timestamp}"
                )
            else:
                target_dir = group.output_dir
                stem = f"{prefix}_{core._safe_slug(group.slug)}_{timestamp}"

            _notify_group(gi, total_units, group.label, "export", overall_done, total_files)

            success_count = sum(r["解析状态"] == "成功" for r in results)
            judged, passed, yield_pct = _aggregate_verdict(results, "总体判定")
            dbint_judged, dbint_passed, dbint_yield = _aggregate_verdict(
                results, "dBINT总体判定"
            ) if plan["dbint_enabled"] else (0, 0, None)
            gd_judged, gd_passed, gd_yield = _aggregate_verdict(
                results, "群时延总体判定"
            ) if plan["gd_enabled"] else (0, 0, None)

            try:
                target_dir.mkdir(parents=True, exist_ok=True)
                out_path = core._unique_output_path(target_dir, stem, used_paths)
                export_ext_excel(
                    results, dbint_details, gd_details, failures, out_path, plan
                )
            except Exception as exc:
                group_reports.append({
                    "group": group.label,
                    "kind": group.kind,
                    "output_dir": str(target_dir),
                    "output_path": None,
                    "status": "export_failed",
                    "errors": [f"Excel 写入失败：{exc}"],
                    "total": len(results),
                    "success": success_count,
                    "failed": len(results) - success_count,
                    "judged": judged,
                    "passed": passed,
                    "yield_pct": yield_pct,
                    "dbint_judged": dbint_judged,
                    "dbint_passed": dbint_passed,
                    "dbint_yield_pct": dbint_yield,
                    "gd_judged": gd_judged,
                    "gd_passed": gd_passed,
                    "gd_yield_pct": gd_yield,
                    "failure_count": len(failures),
                })
                _notify_group(gi, total_units, group.label, "failed", overall_done, total_files)
                continue

            group_reports.append({
                "group": group.label,
                "kind": group.kind,
                "output_dir": str(target_dir),
                "output_path": str(out_path),
                "status": "success",
                "errors": [],
                "total": len(results),
                "success": success_count,
                "failed": len(results) - success_count,
                "judged": judged,
                "passed": passed,
                "yield_pct": yield_pct,
                "dbint_judged": dbint_judged,
                "dbint_passed": dbint_passed,
                "dbint_yield_pct": dbint_yield,
                "gd_judged": gd_judged,
                "gd_passed": gd_passed,
                "gd_yield_pct": gd_yield,
                "failure_count": len(failures),
            })
            _notify_group(gi, total_units, group.label, "done", overall_done, total_files)

            del results, dbint_details, gd_details, failures

        succeeded = [g for g in group_reports if g["status"] == "success"]
        failed_groups = [g for g in group_reports if g["status"] != "success"]
        output_paths = [g["output_path"] for g in succeeded]

        errors = list(source_errors)
        for item in failed_groups:
            errors.extend(
                f"{item['group']}：{message}" for message in item.get("errors", [])
            )

        total = sum(g["total"] for g in group_reports)
        success_count = sum(g["success"] for g in group_reports)
        judged = sum(g["judged"] for g in group_reports)
        passed = sum(g["passed"] for g in group_reports)
        dbint_judged = sum(g["dbint_judged"] for g in group_reports)
        dbint_passed = sum(g["dbint_passed"] for g in group_reports)
        gd_judged = sum(g["gd_judged"] for g in group_reports)
        gd_passed = sum(g["gd_passed"] for g in group_reports)

        if succeeded:
            status = "success"
        elif failed_groups:
            status = "export_failed"
        else:
            status = "no_data"

        return {
            "status": status,
            "output_path": output_paths[0] if len(output_paths) == 1 else None,
            "output_paths": output_paths,
            "groups": group_reports,
            "group_count": total_units,
            "succeeded_groups": len(succeeded),
            "failed_groups": len(failed_groups),
            "skipped_groups": skipped_groups,
            "errors": errors,
            "total": total,
            "success": success_count,
            "failed": total - success_count,
            "judged": judged,
            "passed": passed,
            "yield_pct": round(passed / judged * 100, 3) if judged else None,
            "dbint_enabled": plan["dbint_enabled"],
            "gd_enabled": plan["gd_enabled"],
            "dbint_item_count": len(plan["dbint_items"]),
            "gd_item_count": len(plan["gd_items"]),
            "dbint_judged": dbint_judged,
            "dbint_passed": dbint_passed,
            "dbint_yield_pct": (
                round(dbint_passed / dbint_judged * 100, 3)
                if dbint_judged else None
            ),
            "gd_judged": gd_judged,
            "gd_passed": gd_passed,
            "gd_yield_pct": (
                round(gd_passed / gd_judged * 100, 3)
                if gd_judged else None
            ),
        }
