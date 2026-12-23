# -*- coding: utf-8 -*-
"""
SNP 重测数据统计工具 —— 增强版核心层。

功能概要：
1. .s2p ~ .s8p 全端口支持，按 N×N 完整矩阵解析；
2. Wafer ID 自动识别（从路径/文件名），用于输出表分片统计；
3. 频段极值 / 指定频点均只做精确匹配（容差 1 Hz）；
4. Spec 变更良率对比：按频段极值分别用原/新 Spec 判定，统计良率差与翻转数；
5. 指定批号/片号重刷：在压缩包内按文件夹名匹配批号与片号，每个命中组合
   独立输出「批号_片号.xlsx」，未命中的批号/片号单独记录；
6. 保留多 S 参数独立统计、min/max 极值、严格离散频点等原有能力。

自研 Touchstone 解析，不依赖 scikit-rf，不修改原始 SNP 文件。
"""

from __future__ import annotations

from bisect import bisect_left
from dataclasses import dataclass, replace
from datetime import datetime
from pathlib import Path
import logging
import math
import os
import re
from typing import Callable, Sequence

import pandas as pd

import snp_vfs

# ============================================================================
# 配置区
# ============================================================================

# 分析模式：band=仅频段重刷，point=仅指定频点重刷，both=两者都做。
# 频段与频点是并列关系，不是互斥的两种实现。
ANALYSIS_MODE = "both"        # band / point / both

# S 参数：(输出端口, 输入端口)。None 为 ALL 混合模式。
S_PARAMETERS: list[tuple[int, int]] | tuple[int, int] | None = [(3, 1), (3, 2)]

EXTREME_MODE = "min"          # min / max
ZERO_MAGNITUDE_DB = -300.0
RECURSIVE = True

# Point Probe 只做精确匹配：容差 FREQ_TOLERANCE_MHZ（1 Hz），缺失即失败。
FREQ_TOLERANCE_MHZ = 1e-6

# 频点清单：每项为一个指定目标频点。
#   name     频点名称（用于列名与输出标识）
#   freq_mhz 目标频率 MHz
#   s_params 该频点适用的 S 参数标签列表；None 表示沿用全局 S_PARAMETERS
#   spec_lower / spec_upper  该频点独立 Spec 上下限（dB），None 表示不判定
POINT_LIST: list[dict] = [
    {"name": "F1", "freq_mhz": 4000.0, "s_params": None,
     "spec_lower": None, "spec_upper": None},
]

# 频段配置，每项格式为：
#     （频段名称，起始频率 MHz，结束频率 MHz，采样步进 MHz，Spec下限, Spec上限）
# Spec 上下限为 None 表示该频段不做 Pass/Fail 判定。
BANDS: tuple = (
    ("3760_3840", 3760.0, 3840.0, 1.0, None, None),
    ("4020_4050", 4020.0, 4050.0, 1.0, None, None),
)

# 按 S 参数分别指定统计频段；键为 S 参数标签，值为该参数的频段列表。
# 未在此字典中配置的参数，自动使用上方全局 BANDS。
S_PARAMETER_BANDS = {
    "S31": [("4000_4400", 4000.0, 4400.0, 1.0, None, None)],
    "S32": [("3700_3900", 3700.0, 3900.0, 1.0, None, None)],
}

# 频点结果输出方式：
#   separate  单独输出到 Point_Probe 工作表
#   combined  与频段结果合并到同一张 Summary 表
POINT_OUTPUT_MODE = "separate"

# ----------------------------------------------------------------------------
# Spec 变更良率对比（what-if）：按频段取极值后，分别用原 Spec 与新 Spec 判定
# ----------------------------------------------------------------------------
# 是否启用；启用后在正常分析结果之外额外输出 Spec_Compare 工作表。
SPEC_COMPARE_ENABLED = False
# 参与对比的 S 参数标签，必须已出现在 S_PARAMETERS 配置中。
SPEC_COMPARE_S_PARAM = "S31"
# 频段扫描范围与步进（MHz），起止均包含。
SPEC_COMPARE_START_MHZ = 3800.0
SPEC_COMPARE_END_MHZ = 4200.0
SPEC_COMPARE_STEP_MHZ = 10.0
# 频段内极值：min 取最小值 / max 取最大值。
SPEC_COMPARE_EXTREME = "max"
# 卡控方向：upper = 上限（值 ≤ Spec 才 PASS）；lower = 下限（值 ≥ Spec 才 PASS）。
SPEC_COMPARE_LIMIT_TYPE = "upper"
# 原 Spec（变更前）与新 Spec（变更后）卡控值，单位 dB。
SPEC_COMPARE_OLD_SPEC_DB = -32.0
SPEC_COMPARE_NEW_SPEC_DB = -30.0

# ============================================================================
# 端口与 Wafer 规则
# ============================================================================

PORT_COUNT_BY_SUFFIX = {f".s{n}p": n for n in range(2, 9)}

# Wafer ID 识别规则：目录名/文件名中常见的片号写法，按顺序匹配，先命中先用。
# 保留原始编号前缀（WAFER01 / W01 / WAF-3 各自区分），仅去掉分隔符并转大写，
# 避免把不同写法的片号错误合并。
# 片号后紧跟 "_" 的情况很常见（WAFER05_site_30_5.s4p）："_" 在正则里属于单词字符，
# 用 \b 会匹配失败，所以改用显式分隔符/行尾做右边界。
WAFER_PATTERNS: list[str] = [
    r"(?i)(?<![A-Z0-9])(wafer[\s_\-]*[a-z0-9]{1,8})(?=$|[\\/_\-.])",
    r"(?i)(?<![A-Z0-9])(waf[\s_\-]*[a-z0-9]{1,8})(?=$|[\\/_\-.])",
    r"(?i)(?:^|[\\/_\-])(w[\s_\-]*\d{1,3})(?=$|[\\/_\-.])",
]

UNGROUPED = "未分组"

PROBE_LABELS = {
    "exact": "精确",
}

ANALYSIS_MODES = {
    "band": "频段重刷",
    "point": "指定频点重刷",
    "both": "频段 + 频点",
}

PASS_FAIL_LABELS = {
    "PASS": "PASS",
    "FAIL": "FAIL",
    "NA": "",
}

SUMMARY_BASE_COLUMNS = [
    "源文件名", "wafer_id", "die_x", "die_y", "解析状态", "总体判定", "备注",
]

DETAIL_COLUMNS = [
    "源文件名", "wafer_id", "die_x", "die_y",
    "频段", "S参数", "目标频率_MHz", "实际频率_MHz",
    "sample_value_dB", "取值方式", "频率偏差_MHz", "插值来源",
]

# 指定频点重刷的明细工作表列。
POINT_PROBE_COLUMNS = [
    "源文件名", "wafer_id", "die_x", "die_y",
    "频点名称", "目标频率_MHz", "S参数",
    "sample_value_dB", "取值方式", "实际频率_MHz",
    "频率偏差_MHz", "插值来源",
    "Spec下限_dB", "Spec上限_dB", "判定",
]

FAILED_COLUMNS = ["文件路径", "wafer_id", "失败原因"]

EXTREME_LABELS = {"min": "最小值", "max": "最大值"}
LIMIT_LABELS = {"upper": "上限 ≤", "lower": "下限 ≥"}
SPEC_COMPARE_CHANGE_LABELS = {
    "keep_pass": "保持PASS",
    "keep_fail": "保持FAIL",
    "to_fail": "转FAIL",
    "to_pass": "转PASS",
}

SPEC_COMPARE_SUMMARY_COLUMNS = [
    "范围", "参与判定数", "原Spec_dB", "原PASS数", "原FAIL数", "原良率_%",
    "新Spec_dB", "新PASS数", "新FAIL数", "新良率_%", "良率变化_百分点",
    "PASS转FAIL数", "FAIL转PASS数",
]

SPEC_COMPARE_DETAIL_COLUMNS = [
    "源文件名", "wafer_id", "die_x", "die_y", "S参数", "频段",
    "极值方式", "卡控方向", "极值_dB", "极值频率_MHz", "取值方式", "来源",
    "原Spec_dB", "原判定", "新Spec_dB", "新判定", "变化",
]


# ============================================================================
# 基础工具
# ============================================================================

def get_port_count(filepath: Path | str) -> int:
    suffix = Path(filepath).suffix.lower()
    if suffix not in PORT_COUNT_BY_SUFFIX:
        raise ValueError(f"不支持的 SNP 文件类型：{suffix}")
    return PORT_COUNT_BY_SUFFIX[suffix]


def _is_port_pair(value) -> bool:
    return (
        isinstance(value, (tuple, list))
        and len(value) == 2
        and all(isinstance(p, int) and not isinstance(p, bool) for p in value)
    )


def format_s_parameter(selection) -> str:
    return "ALL" if selection is None else f"S{selection[0]}{selection[1]}"


def get_s_parameter_selections() -> list[tuple[str, tuple[int, int] | None]]:
    configured = S_PARAMETERS
    if configured is None:
        items = [None]
    elif _is_port_pair(configured):
        items = [configured]
    elif isinstance(configured, (tuple, list)):
        items = list(configured)
    else:
        raise ValueError("S_PARAMETERS 必须为 None、端口对，或端口对列表")

    if not items:
        raise ValueError("S_PARAMETERS 列表不能为空")

    selections, labels = [], set()
    for selection in items:
        if selection is None:
            if len(items) != 1:
                raise ValueError("ALL 混合模式不能与其他 S 参数同时配置")
        elif not _is_port_pair(selection):
            raise ValueError(f"S_PARAMETERS 中的 '{selection}' 不是有效端口对")
        elif selection[0] < 1 or selection[1] < 1:
            raise ValueError("S 参数端口编号必须从 1 开始")

        label = format_s_parameter(selection)
        if label in labels:
            raise ValueError(f"S_PARAMETERS 中重复配置了 {label}")
        labels.add(label)
        selections.append((label, selection))

    return selections


def validate_s_parameter(selection, port_count: int) -> int | None:
    """校验端口对在当前 N 端口文件中的有效性，返回行序矩阵数据对索引。"""
    if selection is None:
        return None
    out_port, in_port = selection
    if not 1 <= out_port <= port_count:
        raise ValueError(
            f"S 参数输出端口 {out_port} 超出当前文件范围：端口数为 {port_count}"
        )
    if not 1 <= in_port <= port_count:
        raise ValueError(
            f"S 参数输入端口 {in_port} 超出当前文件范围：端口数为 {port_count}"
        )
    # Touchstone 完整矩阵按行排列：第 out 行第 in 列。
    return (out_port - 1) * port_count + (in_port - 1)


def get_bands_for_parameter(parameter_label: str):
    """取得某个 S 参数的频段配置，兼容旧的 4 元组写法（无 Spec）。"""
    if S_PARAMETER_BANDS is None:
        bands = BANDS
    else:
        if not isinstance(S_PARAMETER_BANDS, dict):
            raise ValueError("S_PARAMETER_BANDS 必须为 None 或字典")
        bands = S_PARAMETER_BANDS.get(parameter_label, BANDS)

    normalized = []
    for band in bands:
        # 旧配置为 4 元组，补齐为空 Spec。
        if len(band) == 4:
            normalized.append((band[0], band[1], band[2], band[3], None, None))
        elif len(band) == 6:
            normalized.append(tuple(band))
        else:
            raise ValueError(
                f"{parameter_label} 的频段配置必须包含 4 或 6 个字段："
                "频段名称、起始频率、结束频率、采样步进（可选 Spec 上下限）"
            )
    return normalized


def build_sample_frequencies(start_mhz, end_mhz, step_mhz) -> list[float]:
    """生成目标频点，包含起止点；不能整除时抛错。"""
    start, end, step = float(start_mhz), float(end_mhz), float(step_mhz)
    if not all(math.isfinite(v) for v in (start, end, step)):
        raise ValueError("频段起始、结束和步进频率都必须是有限数字")
    if start >= end:
        raise ValueError("起始频率必须小于结束频率")
    if step <= 0:
        raise ValueError("采样步进必须大于 0")

    raw = (end - start) / step
    count = int(round(raw))
    if not math.isclose(raw, count, rel_tol=0.0, abs_tol=1e-9):
        raise ValueError(
            f"频段 {start:g}～{end:g} MHz 不能按 {step:g} MHz 整除，"
            "请调整起止频率或采样步进"
        )

    frequencies = [start + i * step for i in range(count + 1)]
    frequencies[-1] = end
    return frequencies


def normalize_point_list(points: list[dict] | None) -> list[dict]:
    """
    规范化频点清单，补齐缺省字段并做基础校验。

    每项返回：name / freq_mhz / s_params / spec_lower / spec_upper
    s_params 为 None 表示沿用全局 S_PARAMETERS。
    """
    normalized = []

    for index, item in enumerate(points or [], start=1):
        if not isinstance(item, dict):
            raise ValueError(f"第 {index} 个频点配置必须是字典")

        name = str(item.get("name") or "").strip() or f"F{index}"
        freq_raw = item.get("freq_mhz")
        try:
            freq_mhz = float(freq_raw)
        except (TypeError, ValueError) as exc:
            raise ValueError(f"频点 {name} 的频率必须是数字") from exc
        if not math.isfinite(freq_mhz):
            raise ValueError(f"频点 {name} 的频率不是有限数字")

        raw_params = item.get("s_params")
        if raw_params is None:
            s_params = None
        else:
            if isinstance(raw_params, str):
                raw_params = [p.strip().upper() for p in raw_params.split(",")]
            s_params = [str(p).strip().upper() for p in raw_params if str(p).strip()]
            if not s_params:
                s_params = None

        def _optional_float(value, label):
            if value is None or value == "":
                return None
            try:
                number = float(value)
            except (TypeError, ValueError) as exc:
                raise ValueError(f"频点 {name} 的 {label} 必须是数字") from exc
            if not math.isfinite(number):
                raise ValueError(f"频点 {name} 的 {label} 不是有限数字")
            return number

        spec_lower = _optional_float(item.get("spec_lower"), "Spec下限")
        spec_upper = _optional_float(item.get("spec_upper"), "Spec上限")

        if spec_lower is not None and spec_upper is not None and spec_lower > spec_upper:
            raise ValueError(f"频点 {name} 的 Spec 下限大于上限")

        normalized.append({
            "name": name,
            "freq_mhz": freq_mhz,
            "s_params": s_params,
            "spec_lower": spec_lower,
            "spec_upper": spec_upper,
        })

    return normalized


def get_point_list() -> list[dict]:
    """取得规范化后的频点清单。"""
    return normalize_point_list(POINT_LIST)


def judge_spec(value_db: float | None,
               spec_lower: float | None,
               spec_upper: float | None) -> str:
    """
    按 Spec 上下限判定 PASS / FAIL / 空（不判定）。

    Spec 上下限都为空表示该点不参与判定，返回空串。
    """
    if spec_lower is None and spec_upper is None:
        return ""
    if value_db is None or not math.isfinite(value_db):
        return "FAIL"
    if spec_lower is not None and value_db < spec_lower:
        return "FAIL"
    if spec_upper is not None and value_db > spec_upper:
        return "FAIL"
    return "PASS"


def validate_configuration() -> None:
    if EXTREME_MODE not in {"min", "max"}:
        raise ValueError('EXTREME_MODE 只能为 "min" 或 "max"')
    if ANALYSIS_MODE not in ANALYSIS_MODES:
        raise ValueError("ANALYSIS_MODE 只能为 band / point / both")
    if POINT_OUTPUT_MODE not in {"separate", "combined"}:
        raise ValueError("POINT_OUTPUT_MODE 只能为 separate / combined")
    if not isinstance(ZERO_MAGNITUDE_DB, (int, float)) or not math.isfinite(ZERO_MAGNITUDE_DB):
        raise ValueError("ZERO_MAGNITUDE_DB 必须是有限数值")

    selections = get_s_parameter_selections()
    for label, _ in selections:
        bands = get_bands_for_parameter(label)
        if not bands:
            raise ValueError(f"{label} 没有配置任何统计频段")
        names = []
        for band in bands:
            if len(band) != 6:
                raise ValueError(
                    f"{label} 的频段配置必须含：名称、起始、结束、步进、Spec下限、Spec上限"
                )
            names.append(str(band[0]))
            build_sample_frequencies(band[1], band[2], band[3])
            if band[4] is not None and band[5] is not None and band[4] > band[5]:
                raise ValueError(f"{label} 的频段 {band[0]} 的 Spec 下限大于上限")
        if len(set(names)) != len(names):
            raise ValueError(f"{label} 内存在重复的频段名称")

    # 频点清单校验：仅在需要频点分析时强制要求非空。
    if ANALYSIS_MODE in {"point", "both"}:
        points = get_point_list()
        if not points:
            raise ValueError("已选择指定频点重刷，但频点清单为空")
        point_names = [p["name"] for p in points]
        if len(set(point_names)) != len(point_names):
            raise ValueError("频点清单中存在重复的频点名称")
        valid_labels = {label for label, _ in selections}
        for point in points:
            if point["s_params"]:
                unknown = set(point["s_params"]) - valid_labels
                if unknown:
                    raise ValueError(
                        f"频点 {point['name']} 引用了未配置的 S 参数："
                        f"{', '.join(sorted(unknown))}"
                    )

    # Spec 变更对比：未启用时不校验，避免残留的默认值挡住常规分析。
    if SPEC_COMPARE_ENABLED:
        get_spec_compare_plan()


def get_spec_compare_plan() -> dict | None:
    """
    校验并返回 Spec 变更对比的任务参数；未启用返回 None。

    返回字段：label / targets / band_text / extreme / limit_type / old_spec / new_spec
    """
    if not SPEC_COMPARE_ENABLED:
        return None

    label = str(SPEC_COMPARE_S_PARAM or "").strip().upper()
    valid_labels = [item[0] for item in get_s_parameter_selections()]
    if label not in valid_labels:
        raise ValueError(
            f"Spec 变更对比选用的 S 参数 {label or '（空）'} 未在分析配置中启用，"
            f"可选：{', '.join(valid_labels)}"
        )

    if SPEC_COMPARE_EXTREME not in EXTREME_LABELS:
        raise ValueError("Spec 变更对比的极值方式只能为 min 或 max")
    if SPEC_COMPARE_LIMIT_TYPE not in LIMIT_LABELS:
        raise ValueError("Spec 变更对比的卡控方向只能为 upper（上限）或 lower（下限）")

    start = float(SPEC_COMPARE_START_MHZ)
    end = float(SPEC_COMPARE_END_MHZ)
    step = float(SPEC_COMPARE_STEP_MHZ)
    targets = build_sample_frequencies(start, end, step)

    old_spec = float(SPEC_COMPARE_OLD_SPEC_DB)
    new_spec = float(SPEC_COMPARE_NEW_SPEC_DB)
    if not all(math.isfinite(v) for v in (old_spec, new_spec)):
        raise ValueError("Spec 变更对比的原 Spec / 新 Spec 必须是有限数字")

    return {
        "label": label,
        "targets": targets,
        "band_text": f"{start:g}-{end:g} MHz（步进 {step:g}）",
        "extreme": SPEC_COMPARE_EXTREME,
        "limit_type": SPEC_COMPARE_LIMIT_TYPE,
        "old_spec": old_spec,
        "new_spec": new_spec,
    }


def judge_limit(value_db: float, spec_db: float, limit_type: str) -> bool:
    """按卡控方向判定单个测量值是否在 Spec 内。"""
    if limit_type == "upper":
        return value_db <= spec_db
    if limit_type == "lower":
        return value_db >= spec_db
    raise ValueError(f"不支持的卡控方向：{limit_type}")


def _yield_pct(passed: int, judged: int) -> float | None:
    return round(passed / judged * 100, 3) if judged else None


def _spec_summary_row(scope: str, records: list[dict], plan: dict) -> dict:
    judged = len(records)
    old_passed = sum(r["原判定"] == "PASS" for r in records)
    new_passed = sum(r["新判定"] == "PASS" for r in records)
    to_fail = sum(
        r["原判定"] == "PASS" and r["新判定"] == "FAIL" for r in records
    )
    to_pass = sum(
        r["原判定"] == "FAIL" and r["新判定"] == "PASS" for r in records
    )
    delta = (
        round((new_passed - old_passed) / judged * 100, 3) if judged else None
    )
    return {
        "范围": scope,
        "参与判定数": judged,
        "原Spec_dB": plan["old_spec"],
        "原PASS数": old_passed,
        "原FAIL数": judged - old_passed,
        "原良率_%": _yield_pct(old_passed, judged),
        "新Spec_dB": plan["new_spec"],
        "新PASS数": new_passed,
        "新FAIL数": judged - new_passed,
        "新良率_%": _yield_pct(new_passed, judged),
        "良率变化_百分点": delta,
        "PASS转FAIL数": to_fail,
        "FAIL转PASS数": to_pass,
    }


def build_spec_compare_summary(records: list[dict], plan: dict) -> list[dict]:
    """生成 Spec 变更对比的汇总行：首行总体，其后按 wafer_id 分片。"""
    rows = [_spec_summary_row("总体", records, plan)]
    for wafer_id in sorted({r["wafer_id"] for r in records}):
        group = [r for r in records if r["wafer_id"] == wafer_id]
        rows.append(_spec_summary_row(wafer_id, group, plan))
    return rows


def parse_die_coordinates(filename: str) -> tuple[int | float, int | float]:
    """从文件名按 '_' 分割的第 3、4 字段读取 die x/y 坐标。"""
    fields = Path(filename).stem.split("_")
    if len(fields) < 4:
        raise ValueError("文件名字段不足，按 '_' 分割后至少需要 4 个字段")

    coords = []
    for name, text in zip(("x", "y"), (fields[2], fields[3])):
        text = text.strip()
        if not text:
            raise ValueError(f"文件名中的 {name} 坐标为空")
        try:
            value = float(text)
        except ValueError as exc:
            raise ValueError(f"文件名中的 {name} 坐标 '{text}' 无法转换为数字") from exc
        if not math.isfinite(value):
            raise ValueError(f"文件名中的 {name} 坐标不是有限数字")
        coords.append(int(value) if value.is_integer() else value)
    return coords[0], coords[1]


def detect_wafer_id(relative_path: str) -> str:
    """
    从包内/夹内相对路径识别 Wafer ID。

    逐段从最具体到最宽泛匹配：优先文件名，其次各级目录名。
    保留原始编号前缀，仅去除分隔符并转大写，例如 WAFER01 / waf-3 / W03。
    未命中返回 UNGROUPED。
    """
    parts = [Path(relative_path).name, *reversed(Path(relative_path).parts[:-1])]
    for part in parts:
        for pattern in WAFER_PATTERNS:
            match = re.search(pattern, part)
            if not match:
                continue
            token = re.sub(r"[\s_\-]+", "", match.group(1)).upper()
            if token:
                return token
    return UNGROUPED


# ============================================================================
# Touchstone 解析
# ============================================================================

def _parse_numeric_token(token: str, line_number: int) -> float:
    try:
        value = float(token.replace("D", "E").replace("d", "e"))
    except ValueError as exc:
        raise ValueError(f"第 {line_number} 行的数值 '{token}' 无法解析") from exc
    return value


def _looks_like_single_line_records(numeric_lines) -> bool:
    if not numeric_lines:
        return False
    expected = None
    for _, numbers in numeric_lines:
        if expected is None:
            expected = len(numbers)
        elif len(numbers) != expected:
            return False
    return True


def _convert_s_pair_to_db(first: float, second: float, data_format: str,
                          line_number: int, pair_index: int) -> float:
    """把 Touchstone 的 RI/MA/DB 复数对统一换算为 dB。"""
    if data_format == "DB":
        magnitude_db, _phase = first, second
        return magnitude_db
    if data_format == "MA":
        magnitude, _phase = first, second
    elif data_format == "RI":
        magnitude = math.hypot(first, second)
    else:
        raise ValueError(f"第 {line_number} 行的数据格式 {data_format} 无法识别")

    if magnitude <= 0:
        return ZERO_MAGNITUDE_DB
    return 20.0 * math.log10(magnitude)


def parse_snp_text(text: str, port_count: int) -> tuple[list[float], dict[str, list[float]]]:
    """自研解析 N 端口 Touchstone 文本，返回频率与各选中 S 参数的 dB 序列。"""
    s_parameter_pair_count = port_count * port_count
    numbers_per_frequency = 1 + s_parameter_pair_count * 2
    selections = get_s_parameter_selections()

    frequency_factors = {"HZ": 1e-6, "KHZ": 1e-3, "MHZ": 1.0, "GHZ": 1e3}
    frequency_unit, data_format = "GHZ", "MA"
    option_found, numeric_lines = False, []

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
            _parse_numeric_token(t, line_number)
            for t in content.replace(",", " ").split()
        ]
        if numbers:
            numeric_lines.append((line_number, numbers))

    if not option_found:
        logging.warning("未找到 '#' 选项行，按 Touchstone 默认 GHz、MA 格式处理")
    if not numeric_lines:
        raise ValueError("文件中没有找到可解析的频率数据")

    if _looks_like_single_line_records(numeric_lines) and all(
        len(n) == numbers_per_frequency for _, n in numeric_lines
    ):
        records = numeric_lines
    else:
        all_numbers, first_line = [], numeric_lines[0][0]
        for _, numbers in numeric_lines:
            all_numbers.extend(numbers)
        if len(all_numbers) % numbers_per_frequency != 0:
            raise ValueError(
                f"{port_count} 端口每个频率点应有 {numbers_per_frequency} 个数值，"
                f"实际总数 {len(all_numbers)} 无法整除"
            )
        records = []
        for offset in range(0, len(all_numbers), numbers_per_frequency):
            records.append((first_line, all_numbers[offset:offset + numbers_per_frequency]))

    selected_indexes = {
        label: validate_s_parameter(selection, port_count)
        for label, selection in selections
    }
    # 只换算被选中的 S 参数：4 端口文件有 16 个 S 参数，以前每个频点全部算一遍
    # 再挑 2 个，大文件批量重刷时白白多花 8 倍三角/对数运算。
    need_all = any(index is None for index in selected_indexes.values())
    needed_indexes = sorted({index for index in selected_indexes.values() if index is not None})
    values_by_parameter = {label: [] for label, _ in selections}
    factor = frequency_factors[frequency_unit]
    frequencies = []
    convert = _convert_s_pair_to_db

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
        if need_all:
            all_db = [
                convert(data_values[i * 2], data_values[i * 2 + 1],
                        data_format, line_number, i)
                for i in range(s_parameter_pair_count)
            ]
            cache = all_db
            max_db = max(all_db)
        else:
            cache = {
                i: convert(data_values[i * 2], data_values[i * 2 + 1],
                           data_format, line_number, i)
                for i in needed_indexes
            }
            max_db = None

        frequencies.append(freq_mhz)
        for label, pair_index in selected_indexes.items():
            value = max_db if pair_index is None else cache[pair_index]
            values_by_parameter[label].append(value)

    if not frequencies:
        raise ValueError("文件中没有生成有效的频率点")

    sorted_indexes = sorted(range(len(frequencies)), key=lambda i: frequencies[i])
    sorted_frequencies = [frequencies[i] for i in sorted_indexes]
    for label in values_by_parameter:
        values = values_by_parameter[label]
        values_by_parameter[label] = [values[i] for i in sorted_indexes]

    return sorted_frequencies, values_by_parameter


# ============================================================================
# Point Probe
# ============================================================================

@dataclass
class ProbePoint:
    """一个目标频点的取值结果，含完整来源信息。"""

    target_mhz: float
    value_db: float
    method: str             # 固定为 exact
    actual_mhz: float       # 实际命中的频率
    deviation_mhz: float
    source_detail: str      # 命中说明


def _find_nearest(freqs: list[float], target: float) -> tuple[float, int]:
    right = bisect_left(freqs, target)
    candidates = []
    if right < len(freqs):
        candidates.append(right)
    if right > 0:
        candidates.append(right - 1)
    if not candidates:
        raise ValueError("SNP 中没有频率点")
    idx = min(candidates, key=lambda i: abs(freqs[i] - target))
    return abs(freqs[idx] - target), idx


def probe_point(freqs: list[float], values: list[float], target: float) -> ProbePoint:
    """精确匹配目标频点，容差 1 Hz；缺失即抛错，不做最近邻或插值。"""
    if len(freqs) != len(values) or not freqs:
        raise ValueError("频率与 dB 数据数量不一致或为空")

    distance, idx = _find_nearest(freqs, target)
    if distance > FREQ_TOLERANCE_MHZ:
        raise ValueError(
            f"缺少目标频点 {target:g} MHz（最近点偏差 {distance:g} MHz），"
            "精确模式不做插值"
        )
    return ProbePoint(target, values[idx], "exact",
                      freqs[idx], distance, f"精确命中 {freqs[idx]:g} MHz")


def get_extreme_point(points: list[ProbePoint],
                      mode: str | None = None) -> ProbePoint:
    """按 min/max 取极值；相同值保留较低频率的来源点。mode 省略时用全局 EXTREME_MODE。"""
    if not points:
        raise ValueError("没有可比较的采样点")
    mode = mode or EXTREME_MODE
    if mode == "min":
        return min(points, key=lambda p: (p.value_db, p.actual_mhz))
    if mode == "max":
        return max(points, key=lambda p: (p.value_db, -p.actual_mhz))
    raise ValueError('EXTREME_MODE 只能为 "min" 或 "max"')


# ============================================================================
# 批处理
# ============================================================================

def _wafer_id_of(entry: snp_vfs.SnpSourceFile) -> str:
    """识别文件片号：指定重刷用输入片号，否则优先用带父目录层级的路径。"""
    override = getattr(entry, "wafer_override", "")
    if override:
        return override
    path = getattr(entry, "wafer_path", "") or entry.relative_path
    return detect_wafer_id(path)


def _build_run_plan() -> dict:
    """
    一次性预计算本次分析的配置计划。

    以前每个文件都要重新校验配置、生成目标频率列表、规范化频点清单，
    几千上万个文件时重复开销可观；这里统一算好，循环里只做取值和判定。
    """
    selections = get_s_parameter_selections()
    bands_by_label: dict[str, list[tuple[str, list[float], float | None, float | None]]] = {}
    for label, _ in selections:
        bands = []
        for band in get_bands_for_parameter(label):
            bands.append((
                str(band[0]),
                build_sample_frequencies(band[1], band[2], band[3]),
                band[4],
                band[5],
            ))
        bands_by_label[label] = bands

    points: list[tuple[dict, list[str], float]] = []
    if ANALYSIS_MODE in {"point", "both"}:
        for spec in get_point_list():
            points.append((spec, _point_parameter_labels(spec), float(spec["freq_mhz"])))

    spec_plan = get_spec_compare_plan() if SPEC_COMPARE_ENABLED else None
    return {
        "selections": selections,
        "bands_by_label": bands_by_label,
        "points": points,
        "spec_plan": spec_plan,
        "extreme_mode": EXTREME_MODE,
        "analysis_mode": ANALYSIS_MODE,
    }


def _make_empty_summary_row(source_name: str, wafer_id: str, plan: dict | None = None) -> dict:
    row = {
        "源文件名": source_name,
        "wafer_id": wafer_id,
        "die_x": None,
        "die_y": None,
        "解析状态": "解析失败",
        "总体判定": "",
        "备注": "",
    }
    plan = plan or _build_run_plan()
    if plan["analysis_mode"] in {"band", "both"}:
        for label, _ in plan["selections"]:
            for band_name, _targets, _lower, _upper in plan["bands_by_label"][label]:
                prefix = f"{band_name}_{label}_{plan['extreme_mode']}"
                row[prefix] = None
                row[f"{prefix}_freq_MHz"] = None
                row[f"{prefix}_取值方式"] = None
                row[f"{prefix}_来源"] = None
                row[f"{prefix}_判定"] = None
    if plan["analysis_mode"] in {"point", "both"}:
        for spec, labels, _freq in plan["points"]:
            for label in labels:
                prefix = f"{spec['name']}_{label}"
                row[prefix] = None
                row[f"{prefix}_freq_MHz"] = None
                row[f"{prefix}_取值方式"] = None
                row[f"{prefix}_来源"] = None
                row[f"{prefix}_判定"] = None
    return row


def make_empty_summary_row(source_name: str, wafer_id: str) -> dict:
    """兼容旧调用：按当前配置生成一行空白 Summary。"""
    return _make_empty_summary_row(source_name, wafer_id, _build_run_plan())


def _point_parameter_labels(point: dict) -> list[str]:
    """取得该频点适用的 S 参数标签；未指定则用全局配置。"""
    if point.get("s_params"):
        return list(point["s_params"])
    return [label for label, _ in get_s_parameter_selections()]


def get_summary_columns() -> list[str]:
    columns = list(SUMMARY_BASE_COLUMNS)
    if ANALYSIS_MODE in {"band", "both"}:
        for label, _ in get_s_parameter_selections():
            for band in get_bands_for_parameter(label):
                band_name = band[0]
                prefix = f"{band_name}_{label}_{EXTREME_MODE}"
                columns.extend([
                    prefix,
                    f"{prefix}_freq_MHz",
                    f"{prefix}_取值方式",
                    f"{prefix}_来源",
                    f"{prefix}_判定",
                ])
    if ANALYSIS_MODE in {"point", "both"}:
        for point in get_point_list():
            for label in _point_parameter_labels(point):
                prefix = f"{point['name']}_{label}"
                columns.extend([
                    prefix,
                    f"{prefix}_freq_MHz",
                    f"{prefix}_取值方式",
                    f"{prefix}_来源",
                    f"{prefix}_判定",
                ])
    return columns


def _evaluate_spec_compare(freqs: list[float], values: list[float], plan: dict,
                           source_name: str, wafer_id: str,
                           die_x, die_y) -> dict:
    """对单个文件计算 Spec 变更前后的判定结果，返回明细行。"""
    points = [
        probe_point(freqs, values, target)
        for target in plan["targets"]
    ]
    extreme = get_extreme_point(points, mode=plan["extreme"])
    old_ok = judge_limit(extreme.value_db, plan["old_spec"], plan["limit_type"])
    new_ok = judge_limit(extreme.value_db, plan["new_spec"], plan["limit_type"])
    if old_ok and new_ok:
        change = "keep_pass"
    elif old_ok and not new_ok:
        change = "to_fail"
    elif not old_ok and new_ok:
        change = "to_pass"
    else:
        change = "keep_fail"
    return {
        "源文件名": source_name,
        "wafer_id": wafer_id,
        "die_x": die_x,
        "die_y": die_y,
        "S参数": plan["label"],
        "频段": plan["band_text"],
        "极值方式": EXTREME_LABELS[plan["extreme"]],
        "卡控方向": LIMIT_LABELS[plan["limit_type"]],
        "极值_dB": extreme.value_db,
        "极值频率_MHz": extreme.actual_mhz,
        "取值方式": PROBE_LABELS.get(extreme.method, extreme.method),
        "来源": extreme.source_detail,
        "原Spec_dB": plan["old_spec"],
        "原判定": "PASS" if old_ok else "FAIL",
        "新Spec_dB": plan["new_spec"],
        "新判定": "PASS" if new_ok else "FAIL",
        "变化": SPEC_COMPARE_CHANGE_LABELS[change],
    }


def process_sources(files: list[snp_vfs.SnpSourceFile],
                    progress: Callable[[int, int, str], None] | None = None,
                    plan: dict | None = None,
                    ) -> tuple[list[dict], list[dict], list[dict], list[dict],
                               list[dict], list[dict]]:
    """
    处理统一数据源，返回 (results, details, failures, probe_rows,
    spec_records, spec_failures)。

    plan 为 _build_run_plan() 的预计算结果，批量处理时复用以减少重复计算。
    results        每个源文件一行的 Summary 数据
    details        频段重刷的逐点明细
    failures       失败文件与失败频点原因
    probe_rows     指定频点重刷的逐点明细（Point_Probe 工作表）
    spec_records   Spec 变更对比的逐文件明细（仅在启用对比时非空）
    spec_failures  Spec 变更对比失败的文件（失败原因标注为对比失败）
    """
    results, details, failures = [], [], []
    probe_rows: list[dict] = []
    spec_records: list[dict] = []
    spec_failures: list[dict] = []
    plan = plan or _build_run_plan()
    spec_plan = plan["spec_plan"]
    selections = plan["selections"]
    extreme_mode = plan["extreme_mode"]
    analysis_mode = plan["analysis_mode"]
    bands_by_label = plan["bands_by_label"]

    total = len(files)
    for index, entry in enumerate(files, 1):
        source_name = entry.display_path
        wafer_id = _wafer_id_of(entry)
        if progress:
            progress(index, total, source_name)

        row = _make_empty_summary_row(source_name, wafer_id, plan)

        try:
            die_x, die_y = parse_die_coordinates(entry.filename)
            row["die_x"], row["die_y"] = die_x, die_y
        except Exception as exc:
            reason = f"文件名坐标解析失败：{exc}"
            row["备注"] = reason
            results.append(row)
            failures.append({"文件路径": source_name, "wafer_id": wafer_id, "失败原因": reason})
            continue

        try:
            port_count = get_port_count(entry.filename)
            text = entry.read_text()
            freqs, values_by_parameter = parse_snp_text(text, port_count)
            band_results = []
            point_results = []

            # 频段重刷：整段缺任一目标点即整文件失败（与原行为一致）。
            if analysis_mode in {"band", "both"}:
                for label, _ in selections:
                    values = values_by_parameter[label]
                    for band_name, targets, spec_lower, spec_upper in bands_by_label[label]:
                        points = [
                            probe_point(freqs, values, target)
                            for target in targets
                        ]
                        band_results.append(
                            (band_name, label, points, spec_lower, spec_upper)
                        )

            # 指定频点重刷：每个频点独立取值，失败只影响该点，不影响其他频点。
            if analysis_mode in {"point", "both"}:
                for spec, labels, target_freq in plan["points"]:
                    for label in labels:
                        try:
                            point = probe_point(
                                freqs, values_by_parameter[label],
                                target_freq,
                            )
                            point_results.append((spec, label, point, None))
                        except Exception as exc:
                            point_results.append((spec, label, None, str(exc)))

            # Spec 变更良率对比：独立于常规频段/频点配置，按自己的频段与极值方式取值。
            if spec_plan is not None:
                try:
                    compare_label = spec_plan["label"]
                    if compare_label not in values_by_parameter:
                        raise ValueError(f"当前文件未解析出 {compare_label} 数据")
                    spec_records.append(_evaluate_spec_compare(
                        freqs, values_by_parameter[compare_label], spec_plan,
                        source_name, wafer_id, die_x, die_y,
                    ))
                except Exception as exc:
                    spec_failures.append({
                        "文件路径": source_name,
                        "wafer_id": wafer_id,
                        "失败原因": f"Spec 变更对比失败：{exc}",
                    })
        except Exception as exc:
            reason = f"SNP 读取或频点探测失败：{exc}"
            row["备注"] = reason
            results.append(row)
            failures.append({"文件路径": source_name, "wafer_id": wafer_id, "失败原因": reason})
            continue

        verdicts = []

        for band_name, label, points, spec_lower, spec_upper in band_results:
            extreme = get_extreme_point(points, mode=extreme_mode)
            prefix = f"{band_name}_{label}_{extreme_mode}"
            verdict = judge_spec(extreme.value_db, spec_lower, spec_upper)
            row[prefix] = extreme.value_db
            row[f"{prefix}_freq_MHz"] = extreme.actual_mhz
            row[f"{prefix}_取值方式"] = PROBE_LABELS.get(extreme.method, extreme.method)
            row[f"{prefix}_来源"] = extreme.source_detail
            row[f"{prefix}_判定"] = verdict
            if verdict:
                verdicts.append(verdict)

            for point in points:
                details.append({
                    "源文件名": source_name,
                    "wafer_id": wafer_id,
                    "die_x": die_x,
                    "die_y": die_y,
                    "频段": band_name,
                    "S参数": label,
                    "目标频率_MHz": point.target_mhz,
                    "实际频率_MHz": point.actual_mhz,
                    "sample_value_dB": point.value_db,
                    "取值方式": PROBE_LABELS.get(point.method, point.method),
                    "频率偏差_MHz": point.deviation_mhz,
                    "插值来源": point.source_detail,
                })

        for spec, label, point, error in point_results:
            prefix = f"{spec['name']}_{label}"
            if point is None:
                # 该频点探测失败：记录明细与失败原因，但不中断其他频点。
                row[prefix] = None
                row[f"{prefix}_取值方式"] = "失败"
                row[f"{prefix}_来源"] = error
                row[f"{prefix}_判定"] = "FAIL" if (
                    spec["spec_lower"] is not None or spec["spec_upper"] is not None
                ) else ""
                failures.append({
                    "文件路径": source_name,
                    "wafer_id": wafer_id,
                    "失败原因": f"频点 {spec['name']} ({label}) 探测失败：{error}",
                })
                if row[f"{prefix}_判定"]:
                    verdicts.append("FAIL")
                # 失败频点同样要进 Point_Probe 表，否则使用者看不到哪些频点没取到值。
                probe_rows.append({
                    "源文件名": source_name,
                    "wafer_id": wafer_id,
                    "die_x": die_x,
                    "die_y": die_y,
                    "频点名称": spec["name"],
                    "目标频率_MHz": spec["freq_mhz"],
                    "S参数": label,
                    "sample_value_dB": None,
                    "取值方式": "失败",
                    "实际频率_MHz": None,
                    "频率偏差_MHz": None,
                    "插值来源": error,
                    "Spec下限_dB": spec["spec_lower"],
                    "Spec上限_dB": spec["spec_upper"],
                    "判定": row[f"{prefix}_判定"],
                })
                continue

            verdict = judge_spec(point.value_db, spec["spec_lower"], spec["spec_upper"])
            row[prefix] = point.value_db
            row[f"{prefix}_freq_MHz"] = point.actual_mhz
            row[f"{prefix}_取值方式"] = PROBE_LABELS.get(point.method, point.method)
            row[f"{prefix}_来源"] = point.source_detail
            row[f"{prefix}_判定"] = verdict
            if verdict:
                verdicts.append(verdict)

            probe_rows.append({
                "源文件名": source_name,
                "wafer_id": wafer_id,
                "die_x": die_x,
                "die_y": die_y,
                "频点名称": spec["name"],
                "目标频率_MHz": spec["freq_mhz"],
                "S参数": label,
                "sample_value_dB": point.value_db,
                "取值方式": PROBE_LABELS.get(point.method, point.method),
                "实际频率_MHz": point.actual_mhz,
                "频率偏差_MHz": point.deviation_mhz,
                "插值来源": point.source_detail,
                "Spec下限_dB": spec["spec_lower"],
                "Spec上限_dB": spec["spec_upper"],
                "判定": verdict,
            })

        row["总体判定"] = (
            "FAIL" if "FAIL" in verdicts else ("PASS" if verdicts else "")
        )
        row["解析状态"] = "成功"
        parameter_names = ", ".join(item[0] for item in selections)
        row["备注"] = (
            f"{port_count}端口；{parameter_names}；{extreme_mode}；"
            f"{PROBE_LABELS['exact']}；"
            f"模式={ANALYSIS_MODES.get(analysis_mode, analysis_mode)}"
        )
        results.append(row)

    return results, details, failures, probe_rows, spec_records, spec_failures


def build_wafer_stats(results: list[dict]) -> list[dict]:
    """按片号统计文件数、成功数与 Pass/Fail 良率。"""
    rows = []
    for wafer_id in sorted({r["wafer_id"] for r in results}):
        group = [r for r in results if r["wafer_id"] == wafer_id]
        successes = [r for r in group if r["解析状态"] == "成功"]
        passed = [r for r in group if r.get("总体判定") == "PASS"]
        failed = [r for r in group if r.get("总体判定") == "FAIL"]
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


def export_excel(results: list[dict], details: list[dict], failures: list[dict],
                 probe_rows: list[dict], output_path: Path,
                 spec_summary: list[dict] | None = None,
                 spec_details: list[dict] | None = None) -> None:
    """
    导出 Excel。

    工作表：
      Wafer_Summary   片号维度统计（含 Pass/Fail 良率）
      Summary         每个源文件的汇总（频段结果 + 可选频点结果）
      Detail_Sampled  频段重刷逐点明细
      Point_Probe     指定频点重刷逐点明细（combined 模式下并入 Summary）
      Failed_Files    失败文件与失败频点原因
      Spec_Compare    Spec 变更良率对比汇总（启用时输出）
      Spec_Compare_Detail  Spec 变更对比逐文件明细（启用时输出）
    """
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    summary_df = pd.DataFrame(results, columns=get_summary_columns())
    detail_df = pd.DataFrame(details, columns=DETAIL_COLUMNS)
    failed_df = pd.DataFrame(failures, columns=FAILED_COLUMNS)
    probe_df = pd.DataFrame(probe_rows, columns=POINT_PROBE_COLUMNS)
    spec_summary_df = pd.DataFrame(
        spec_summary or [], columns=SPEC_COMPARE_SUMMARY_COLUMNS
    )
    spec_detail_df = pd.DataFrame(
        spec_details or [], columns=SPEC_COMPARE_DETAIL_COLUMNS
    )

    wafer_df = pd.DataFrame(
        build_wafer_stats(results),
        columns=["wafer_id", "文件总数", "成功数", "失败数",
                 "判定PASS", "判定FAIL", "参与判定数", "良率_%"],
    )

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        wafer_df.to_excel(writer, sheet_name="Wafer_Summary", index=False)
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        detail_df.to_excel(writer, sheet_name="Detail_Sampled", index=False)
        if POINT_OUTPUT_MODE == "separate":
            probe_df.to_excel(writer, sheet_name="Point_Probe", index=False)
        failed_df.to_excel(writer, sheet_name="Failed_Files", index=False)
        if spec_summary is not None:
            spec_summary_df.to_excel(writer, sheet_name="Spec_Compare", index=False)
            spec_detail_df.to_excel(
                writer, sheet_name="Spec_Compare_Detail", index=False
            )

        for worksheet in writer.book.worksheets:
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions
            # 列宽只采样前 200 行：以前遍历整张表的全部单元格，
            # 上万行明细时光是算列宽就要几十秒；采样后视觉效果一致。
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

    logging.info("Excel 文件写入成功：%s", output_path)


_INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def _safe_slug(text: str, fallback: str = "SNP") -> str:
    """把组名转成安全的文件名片段。"""
    slug = _INVALID_FILENAME_CHARS.sub("_", str(text or "")).strip(" .")
    return slug[:48] or fallback


def _unique_output_path(directory: Path, stem: str, used: set[str]) -> Path:
    """生成不与已有文件/本次已分配路径冲突的输出文件名。"""
    index = 1
    while True:
        name = f"{stem}.xlsx" if index == 1 else f"{stem}_{index}.xlsx"
        candidate = Path(directory) / name
        key = os.path.normcase(str(candidate))
        if key not in used and not candidate.exists():
            used.add(key)
            return candidate
        index += 1


def _spec_report_from_summary(spec_plan: dict, spec_summary: list[dict] | None,
                              failed_count: int) -> dict:
    overall = spec_summary[0] if spec_summary else {}
    return {
        "enabled": True,
        "s_param": spec_plan["label"],
        "band": spec_plan["band_text"],
        "extreme": spec_plan["extreme"],
        "limit_type": spec_plan["limit_type"],
        "old_spec": spec_plan["old_spec"],
        "new_spec": spec_plan["new_spec"],
        "judged": overall.get("参与判定数", 0),
        "old_passed": overall.get("原PASS数", 0),
        "old_yield_pct": overall.get("原良率_%"),
        "new_passed": overall.get("新PASS数", 0),
        "new_yield_pct": overall.get("新良率_%"),
        "delta_pp": overall.get("良率变化_百分点"),
        "to_fail": overall.get("PASS转FAIL数", 0),
        "to_pass": overall.get("FAIL转PASS数", 0),
        "failed": failed_count,
    }


def _aggregate_spec_reports(spec_plan: dict, group_reports: list[dict]) -> dict:
    """把各独立文件夹的 Spec 对比结果汇总成总体结论（加权良率）。"""
    parts = [g["spec_compare"] for g in group_reports if g.get("spec_compare")]
    judged = sum(int(p.get("judged") or 0) for p in parts)
    old_passed = sum(int(p.get("old_passed") or 0) for p in parts)
    new_passed = sum(int(p.get("new_passed") or 0) for p in parts)
    delta = (
        round((new_passed - old_passed) / judged * 100, 3) if judged else None
    )
    return {
        "enabled": True,
        "s_param": spec_plan["label"],
        "band": spec_plan["band_text"],
        "extreme": spec_plan["extreme"],
        "limit_type": spec_plan["limit_type"],
        "old_spec": spec_plan["old_spec"],
        "new_spec": spec_plan["new_spec"],
        "judged": judged,
        "old_passed": old_passed,
        "old_yield_pct": _yield_pct(old_passed, judged),
        "new_passed": new_passed,
        "new_yield_pct": _yield_pct(new_passed, judged),
        "delta_pp": delta,
        "to_fail": sum(int(p.get("to_fail") or 0) for p in parts),
        "to_pass": sum(int(p.get("to_pass") or 0) for p in parts),
        "failed": sum(int(p.get("failed") or 0) for p in parts),
        "group_count": len(parts),
    }


# ============================================================================
# 指定批号 / 片号重刷（压缩包内按文件夹名精确匹配）
# ============================================================================

_SELECTIVE_LABELED_LOT_FIRST = re.compile(
    r"批\s*号\s*[:：]\s*(?P<lot>[^\s,，;；、和\"“”'‘’]+)"
    r"\s*[,，;；、和]?\s*"
    r"片\s*号\s*[:：]\s*(?P<wafer>[^\s,，;；、和\"“”'‘’]+)"
)
_SELECTIVE_LABELED_WAFER_FIRST = re.compile(
    r"片\s*号\s*[:：]\s*(?P<wafer>[^\s,，;；、和\"“”'‘’]+)"
    r"\s*[,，;；、和]?\s*"
    r"批\s*号\s*[:：]\s*(?P<lot>[^\s,，;；、和\"“”'‘’]+)"
)
_SELECTIVE_INVALID_FOLDER_CHARS = set('\\/:*?"<>|')


def parse_selective_pairs(text: str) -> list[tuple[str, str]]:
    """
    解析「指定批号/片号」输入，返回去重后的 (批号, 片号) 列表。

    支持每行一组或用 ; / ； 分隔，组内支持：
      A00123 3          （空格/制表符/逗号分隔）
      批号：A00123 片号：3
      片号：3 批号：A00123
      "批号：A00123 片号：3"和"批号：A00123 片号：5"（一行多组也可）
    大小写不敏感去重。存在无法解析的行时抛 ValueError 列出原因。
    """
    normalized = str(text or "").replace("\r\n", "\n").replace("\r", "\n")
    chunks: list[str] = []
    for line in normalized.split("\n"):
        chunks.extend(re.split(r"[;；]", line))

    pairs: list[tuple[str, str]] = []
    seen: set[tuple[str, str]] = set()
    errors: list[str] = []

    def _add_pair(lot: str, wafer: str, raw: str) -> None:
        lot = lot.strip().strip('"“”\'‘’')
        wafer = wafer.strip().strip('"“”\'‘’')
        if not lot or not wafer:
            errors.append(f"缺少批号或片号：{raw}")
            return
        bad = sorted(set(lot + wafer) & _SELECTIVE_INVALID_FOLDER_CHARS)
        if bad:
            errors.append(
                f"批号/片号不能包含文件夹非法字符 {' '.join(bad)}：{raw}"
            )
            return
        key = (lot.casefold(), wafer.casefold())
        if key in seen:
            return
        seen.add(key)
        pairs.append((lot, wafer))

    for raw_chunk in chunks:
        chunk = raw_chunk.strip().strip('"“”\'‘’')
        if not chunk:
            continue

        if "批号" in chunk or "片号" in chunk:
            labeled = [
                (m.group("lot"), m.group("wafer"))
                for m in _SELECTIVE_LABELED_LOT_FIRST.finditer(chunk)
            ]
            if not labeled:
                labeled = [
                    (m.group("lot"), m.group("wafer"))
                    for m in _SELECTIVE_LABELED_WAFER_FIRST.finditer(chunk)
                ]
            if not labeled:
                errors.append(
                    f"无法识别（应写成「批号：A00123 片号：3」）：{chunk}"
                )
                continue
            # 一行内可能用「和」连接了多组带标签的数据
            leftover = _SELECTIVE_LABELED_LOT_FIRST.sub("", chunk)
            leftover = _SELECTIVE_LABELED_WAFER_FIRST.sub("", leftover)
            leftover = re.sub(r"[\s,，;；、和\"“”'‘’]+", "", leftover)
            if leftover:
                errors.append(
                    f"存在无法识别的内容（{leftover}）：{chunk}"
                )
                continue
            for lot, wafer in labeled:
                _add_pair(lot, wafer, chunk)
            continue

        tokens = [
            token.strip().strip('"“”\'‘’')
            for token in re.split(r"[\s,，、]+", chunk)
            if token.strip()
        ]
        if len(tokens) < 2 or len(tokens) % 2:
            errors.append(
                f"应为「批号 片号」成对输入（如 A00123 3）：{chunk}"
            )
            continue
        # 允许一行写多组（如 A00123 3, A00234 6、A00123 3 A00234 6）
        for index in range(0, len(tokens), 2):
            _add_pair(tokens[index], tokens[index + 1], chunk)

    if errors:
        raise ValueError(
            "指定批号/片号格式有误：\n" + "\n".join(f"· {item}" for item in errors)
        )
    return pairs


def _selective_last_segment(path: str) -> str:
    return path.rsplit("/", 1)[-1]


def _match_selective_pair(
    scans: list[snp_vfs.ArchiveScan],
    files_by_archive: dict[str, list[snp_vfs.SnpSourceFile]],
    lot: str,
    wafer: str,
) -> tuple[list[tuple[snp_vfs.ArchiveScan, snp_vfs.SnpSourceFile]],
           bool, bool, list[str]]:
    """在一个或多个压缩包的目录索引里匹配「批号文件夹 → 其下片号文件夹」。"""
    lot_cf = lot.casefold()
    wafer_cf = wafer.casefold()
    matched: list[tuple[snp_vfs.ArchiveScan, snp_vfs.SnpSourceFile]] = []
    lot_found = False
    wafer_found = False
    wafer_paths: list[str] = []

    for scan in scans:
        dirs = sorted(scan.dirs)
        lot_dirs = [
            d for d in dirs
            if _selective_last_segment(d).casefold() == lot_cf
        ]
        if not lot_dirs:
            continue
        lot_found = True
        lot_prefixes = [d.casefold() + "/" for d in lot_dirs]
        wafer_dirs: list[str] = []
        for d in dirs:
            if _selective_last_segment(d).casefold() != wafer_cf:
                continue
            dc = d.casefold()
            if any(dc.startswith(prefix) for prefix in lot_prefixes):
                wafer_dirs.append(d)
        if not wafer_dirs:
            continue
        wafer_found = True
        wafer_paths.extend(wafer_dirs)
        wafer_prefixes = [d.casefold() + "/" for d in wafer_dirs]
        for entry in files_by_archive.get(scan.key, []):
            relative = entry.relative_path.replace("\\", "/").lstrip("/").casefold()
            if any(relative.startswith(prefix) for prefix in wafer_prefixes):
                matched.append((scan, entry))
    return matched, lot_found, wafer_found, wafer_paths


def _build_selective_work_units(
    source_set: snp_vfs.SourceSet,
    pairs: Sequence[tuple[str, str]],
) -> tuple[list[tuple[snp_vfs.SnpGroup, list[snp_vfs.SnpSourceFile], str]],
           dict]:
    """
    按输入顺序为每个 (批号, 片号) 构造独立工作单元：
      · 在压缩包目录索引中查找批号文件夹，再在其子孙目录查找片号文件夹；
      · 命中则该片号文件夹下所有 SNP 文件归入这一个组合（跨多个压缩包会合并）；
      · 未命中时记录原因（批号不存在 / 片号不存在 / 文件夹内无 SNP）。
    """
    files_by_archive: dict[str, list[snp_vfs.SnpSourceFile]] = {}
    for group in source_set.groups:
        if group.kind == "archive":
            # 压缩包内已按子文件夹拆成多个组，按 archive_key 归回所属压缩包的目录索引。
            archive_key = group.archive_key or group.key
            files_by_archive.setdefault(archive_key, []).extend(group.files)
    scans = list(source_set.archive_scans.values())

    selective: dict = {"requested": [], "found": [], "missing": []}
    units: list[tuple[snp_vfs.SnpGroup, list[snp_vfs.SnpSourceFile], str]] = []

    for lot, wafer in pairs:
        selective["requested"].append({"lot": lot, "wafer": wafer})
        matched, lot_found, wafer_found, wafer_paths = _match_selective_pair(
            scans, files_by_archive, lot, wafer
        )
        if not matched:
            if not scans:
                reason = "没有可搜索的压缩包（指定批号/片号重刷仅支持压缩包数据源）"
            elif not lot_found:
                reason = f"未找到批号文件夹「{lot}」"
            elif not wafer_found:
                reason = (
                    f"找到批号文件夹「{lot}」，但其中未找到片号文件夹「{wafer}」"
                )
            else:
                sample = wafer_paths[0] if wafer_paths else wafer
                reason = f"找到文件夹「{sample}」，但其中没有 SNP 文件"
            selective["missing"].append({"lot": lot, "wafer": wafer, "reason": reason})
            continue

        # 同一文件只保留一次；多个压缩包都含同一批号/片号时合并为该组合的一组。
        unique: list[tuple[snp_vfs.ArchiveScan, snp_vfs.SnpSourceFile]] = []
        seen_uid: set[str] = set()
        for scan, entry in matched:
            if entry.uid in seen_uid:
                continue
            seen_uid.add(entry.uid)
            unique.append((scan, entry))

        output_dir = unique[0][0].output_dir
        label = f"批号 {lot} / 片号 {wafer}"
        stem = f"{_safe_slug(lot)}_{_safe_slug(wafer)}"
        group_key = f"selective:{lot.casefold()}|{wafer.casefold()}"
        entries = [
            replace(
                entry,
                group_key=group_key,
                group_label=label,
                output_dir=output_dir,
                wafer_override=wafer,
            )
            for _scan, entry in unique
        ]
        group = snp_vfs.SnpGroup(
            key=group_key, label=label, output_dir=output_dir,
            kind="selective", slug=stem, files=entries,
        )
        units.append((group, entries, stem))

        archive_paths: list[str] = []
        for scan, _entry in unique:
            archive = str(scan.archive)
            if archive not in archive_paths:
                archive_paths.append(archive)
        selective["found"].append({
            "lot": lot,
            "wafer": wafer,
            "group": label,
            "group_key": group_key,
            "file_count": len(entries),
            "archives": archive_paths,
            "status": "pending",
        })

    return units, selective


def _write_missing_report(path: Path, missing: list[dict]) -> None:
    """把未找到的批号/片号及原因写成 Excel，便于留档核对。"""
    rows = [
        {"批号": item["lot"], "片号": item["wafer"], "未找到原因": item["reason"]}
        for item in missing
    ]
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        pd.DataFrame(rows, columns=["批号", "片号", "未找到原因"]).to_excel(
            writer, sheet_name="未找到", index=False
        )


def _selective_missing_base(
    source_set: snp_vfs.SourceSet,
    paths: Sequence[str],
    override_dir: Path | None,
) -> Path:
    """未找到记录表的输出位置：优先指定输出目录，否则首个压缩包所在目录。"""
    if override_dir is not None:
        return override_dir
    scans = list(source_set.archive_scans.values())
    if scans:
        return scans[0].output_dir
    for raw in paths:
        text = str(raw).strip().strip("\"'")
        if not text:
            continue
        candidate = Path(os.path.abspath(str(Path(text).expanduser())))
        if candidate.exists():
            return candidate if candidate.is_dir() else candidate.parent
    return Path.cwd()


def _maybe_write_missing_report(
    selective_report: dict,
    target_dir: Path,
    timestamp: str,
) -> None:
    missing = selective_report.get("missing") or []
    if not missing:
        return
    try:
        target_dir.mkdir(parents=True, exist_ok=True)
        path = _unique_output_path(
            target_dir, f"指定重刷_未找到_{timestamp}", set()
        )
        _write_missing_report(path, missing)
        selective_report["missing_output_path"] = str(path)
    except Exception as exc:
        selective_report["missing_output_error"] = f"写入未找到记录失败：{exc}"


def run_analysis(paths: list[str], output_dir: Path | None = None,
                 output_prefix: str = "SNP重测结果",
                 recursive: bool = True,
                 progress: Callable[[int, int, str], None] | None = None,
                 group_progress: Callable[[int, int, str, str, int, int], None] | None = None,
                 selective_pairs: Sequence[tuple[str, str]] | None = None,
                 ) -> dict:
    """
    完整分析流程：加载数据源 → 按「直接包含 SNP 文件的文件夹」自动分组 →
    逐组独立统计并导出 Excel → 汇总返回报告。

    output_dir:
      None       默认：每组 Excel 写入各自 SNP 所在文件夹（压缩包写在其所在目录）
      指定目录   所有组统一写到该目录（多组时文件名带组标识，避免互相覆盖）

    group_progress 回调：(组序号, 组总数, 组名, phase, 已完成文件数, 文件总数)，
    phase 为 start / export / done / failed，用于大目录批量处理时展示进度。

    selective_pairs:
      None       正常模式（按文件夹 / 压缩包自动分组）
      非空列表   指定批号/片号重刷：只搜索压缩包内的批号文件夹及其下的片号文件夹，
                 每个命中组合独立重刷并输出「批号_片号.xlsx」；未命中的记录在
                 report["selective"]["missing"]，并写出「指定重刷_未找到_*.xlsx」。
    """
    selective_mode = selective_pairs is not None
    pairs: list[tuple[str, str]] = []
    if selective_mode:
        seen_pairs: set[tuple[str, str]] = set()
        for raw_lot, raw_wafer in selective_pairs or []:
            lot = str(raw_lot).strip()
            wafer = str(raw_wafer).strip()
            if not lot or not wafer:
                raise ValueError("指定批号/片号不能为空")
            key = (lot.casefold(), wafer.casefold())
            if key in seen_pairs:
                continue
            seen_pairs.add(key)
            pairs.append((lot, wafer))
        if not pairs:
            raise ValueError("指定重刷至少需要一组「批号 片号」")

    def _notify_group(gi, total_groups, label, phase, done, count):
        if group_progress:
            try:
                group_progress(gi, total_groups, label, phase, done, count)
            except Exception:
                pass

    with snp_vfs.SourceSet(paths, recursive=recursive) as source_set:
        source_errors = list(source_set.errors)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        override_dir = Path(output_dir) if output_dir is not None else None
        skipped_groups = 0
        work_units: list[
            tuple[snp_vfs.SnpGroup, list[snp_vfs.SnpSourceFile], str | None]
        ] = []
        selective_report: dict | None = None
        missing_base: Path | None = None

        if selective_mode:
            selective_units, selective_report = _build_selective_work_units(
                source_set, pairs
            )
            work_units = [
                (group, files, stem)
                for group, files, stem in selective_units
            ]
            missing_base = _selective_missing_base(source_set, paths, override_dir)
        else:
            if not source_set.groups:
                return {
                    "status": "no_data",
                    "output_path": None,
                    "output_paths": [],
                    "groups": [],
                    "group_count": 0,
                    "succeeded_groups": 0,
                    "failed_groups": 0,
                    "skipped_groups": 0,
                    "errors": source_errors or ["没有找到 SNP 文件"],
                    "total": 0, "success": 0, "failed": 0,
                    "probe_count": 0, "judged": 0, "passed": 0, "yield_pct": None,
                }
            for group in source_set.groups:
                files = group.files
                if not files:
                    skipped_groups += 1
                    continue
                work_units.append((group, files, None))

        if not work_units:
            if selective_mode and selective_report is not None:
                errors = [
                    f"批号 {item['lot']} / 片号 {item['wafer']}：{item['reason']}"
                    for item in selective_report["missing"]
                ]
                errors.extend(source_errors)
                if not errors:
                    errors.append("没有找到可重刷的批号/片号")
                if missing_base is not None:
                    _maybe_write_missing_report(selective_report, missing_base, timestamp)
            else:
                errors = source_errors + ["没有找到 SNP 文件"]
            empty_report = {
                "status": "no_data",
                "output_path": None,
                "output_paths": [],
                "groups": [],
                "group_count": 0,
                "succeeded_groups": 0,
                "failed_groups": 0,
                "skipped_groups": skipped_groups,
                "errors": errors,
                "total": 0, "success": 0, "failed": 0,
                "probe_count": 0, "judged": 0, "passed": 0, "yield_pct": None,
            }
            if selective_report is not None:
                empty_report["selective"] = selective_report
            return empty_report

        total_files = sum(len(files) for _, files, _ in work_units)
        total_units = len(work_units)
        prefix = str(output_prefix or "SNP重测结果").strip() or "SNP重测结果"
        plan = _build_run_plan()
        spec_plan = plan["spec_plan"]
        multi_group = total_units > 1

        group_reports: list[dict] = []
        used_paths: set[str] = set()
        overall_done = 0

        for gi, (group, files, custom_stem) in enumerate(work_units, 1):
            _notify_group(gi, total_units, group.label, "start", overall_done, total_files)
            offset = overall_done

            def _progress(i, total, name, offset=offset):
                if progress:
                    progress(offset + i, total_files, name)

            results, details, failures, probe_rows, spec_records, spec_failures = (
                process_sources(files, progress=_progress, plan=plan)
            )
            overall_done += len(files)

            spec_summary = (
                build_spec_compare_summary(spec_records, spec_plan)
                if spec_plan is not None else None
            )

            if custom_stem is not None:
                # 指定批号/片号：输出文件名固定为「批号_片号」，不加前缀与时间戳
                target_dir = override_dir if override_dir is not None else group.output_dir
                stem = custom_stem
            elif override_dir is not None:
                target_dir = override_dir
                stem = (
                    f"{prefix}_{_safe_slug(group.slug)}_{timestamp}"
                    if multi_group
                    else f"{prefix}_{timestamp}"
                )
            else:
                # 默认：各自 SNP 所在文件夹内生成 Excel，文件名带文件夹标识便于识别。
                target_dir = group.output_dir
                stem = f"{prefix}_{_safe_slug(group.slug)}_{timestamp}"

            _notify_group(gi, total_units, group.label, "export", overall_done, total_files)

            success_count = sum(r["解析状态"] == "成功" for r in results)
            judged = sum(1 for r in results if r.get("总体判定") in {"PASS", "FAIL"})
            passed = sum(1 for r in results if r.get("总体判定") == "PASS")

            try:
                target_dir.mkdir(parents=True, exist_ok=True)
                out_path = _unique_output_path(target_dir, stem, used_paths)
                export_excel(
                    results, details, failures + spec_failures,
                    probe_rows, out_path,
                    spec_summary=spec_summary,
                    spec_details=spec_records if spec_plan is not None else None,
                )
            except Exception as exc:
                # 单个目录写失败（被占用/无权限）不拖垮其他目录，继续处理剩余组。
                group_reports.append({
                    "group": group.label,
                    "kind": group.kind,
                    "output_dir": str(target_dir),
                    "output_path": None,
                    "status": "export_failed",
                    "errors": [f"Excel 写入失败：{exc}"],
                    "total": len(results),
                    "success": success_count,
                    "failed": len(failures),
                    "probe_count": len(probe_rows),
                    "judged": judged,
                    "passed": passed,
                    "yield_pct": _yield_pct(passed, judged),
                })
                _notify_group(gi, total_units, group.label, "failed", overall_done, total_files)
                continue

            group_report = {
                "group": group.label,
                "kind": group.kind,
                "output_dir": str(target_dir),
                "output_path": str(out_path),
                "status": "success",
                "errors": [],
                "total": len(results),
                "success": success_count,
                "failed": len(failures),
                "probe_count": len(probe_rows),
                "judged": judged,
                "passed": passed,
                "yield_pct": _yield_pct(passed, judged),
            }
            if spec_plan is not None:
                group_report["spec_compare"] = _spec_report_from_summary(
                    spec_plan, spec_summary, len(spec_failures)
                )
            group_reports.append(group_report)
            _notify_group(gi, total_units, group.label, "done", overall_done, total_files)

            # 及时释放本组明细，处理下一个文件夹时内存不会越积越大。
            del results, details, failures, probe_rows, spec_records, spec_failures

        if selective_report is not None:
            # found 列表与 group_reports 按输入顺序一一对应（失败组也会追加报告）。
            for info, group_report in zip(selective_report["found"], group_reports):
                info.update({
                    "status": group_report["status"],
                    "output_path": group_report.get("output_path"),
                    "output_dir": group_report.get("output_dir"),
                    "total": group_report["total"],
                    "success": group_report["success"],
                    "failed": group_report["failed"],
                    "yield_pct": group_report.get("yield_pct"),
                })
                group_report["lot"] = info["lot"]
                group_report["wafer"] = info["wafer"]
            if missing_base is not None:
                _maybe_write_missing_report(selective_report, missing_base, timestamp)

    succeeded = [g for g in group_reports if g["status"] == "success"]
    failed_groups = [g for g in group_reports if g["status"] != "success"]

    output_paths = [g["output_path"] for g in succeeded]

    errors = list(source_errors)
    for item in failed_groups:
        errors.extend(f"{item['group']}：{message}" for message in item.get("errors", []))
    if selective_report is not None:
        for item in selective_report["missing"]:
            errors.append(
                f"批号 {item['lot']} / 片号 {item['wafer']}：{item['reason']}"
            )

    total = sum(g["total"] for g in group_reports)
    success_count = sum(g["success"] for g in group_reports)
    failed_count = sum(g["failed"] for g in group_reports)
    probe_count = sum(g["probe_count"] for g in group_reports)
    judged = sum(g["judged"] for g in group_reports)
    passed = sum(g["passed"] for g in group_reports)

    if succeeded:
        status = "success"
    elif failed_groups:
        status = "export_failed"
    else:
        status = "no_data"

    report = {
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
        "failed": failed_count,
        "probe_count": probe_count,
        "judged": judged,
        "passed": passed,
        "yield_pct": _yield_pct(passed, judged),
    }

    if spec_plan is not None:
        report["spec_compare"] = _aggregate_spec_reports(spec_plan, succeeded)
    if selective_report is not None:
        report["selective"] = selective_report
    return report


def apply_settings(settings: dict) -> None:
    """把 GUI 配置写入模块级变量（单 worker 线程，无并发冲突）。"""
    global S_PARAMETERS, EXTREME_MODE
    global ZERO_MAGNITUDE_DB, S_PARAMETER_BANDS, BANDS
    global ANALYSIS_MODE, POINT_LIST, POINT_OUTPUT_MODE
    global SPEC_COMPARE_ENABLED, SPEC_COMPARE_S_PARAM
    global SPEC_COMPARE_START_MHZ, SPEC_COMPARE_END_MHZ, SPEC_COMPARE_STEP_MHZ
    global SPEC_COMPARE_EXTREME, SPEC_COMPARE_LIMIT_TYPE
    global SPEC_COMPARE_OLD_SPEC_DB, SPEC_COMPARE_NEW_SPEC_DB

    S_PARAMETERS = settings["S_PARAMETERS"]
    EXTREME_MODE = settings["EXTREME_MODE"]
    ZERO_MAGNITUDE_DB = float(settings["ZERO_MAGNITUDE_DB"])
    S_PARAMETER_BANDS = settings["S_PARAMETER_BANDS"]
    BANDS = settings["BANDS"]
    ANALYSIS_MODE = settings["ANALYSIS_MODE"]
    POINT_LIST = settings["POINT_LIST"]
    POINT_OUTPUT_MODE = settings["POINT_OUTPUT_MODE"]

    # 旧测试配置没有这些键，统一按默认关闭处理。
    SPEC_COMPARE_ENABLED = bool(settings.get("SPEC_COMPARE_ENABLED", False))
    SPEC_COMPARE_S_PARAM = settings.get("SPEC_COMPARE_S_PARAM", "S31")
    SPEC_COMPARE_START_MHZ = settings.get("SPEC_COMPARE_START_MHZ", 3800.0)
    SPEC_COMPARE_END_MHZ = settings.get("SPEC_COMPARE_END_MHZ", 4200.0)
    SPEC_COMPARE_STEP_MHZ = settings.get("SPEC_COMPARE_STEP_MHZ", 10.0)
    SPEC_COMPARE_EXTREME = settings.get("SPEC_COMPARE_EXTREME", "max")
    SPEC_COMPARE_LIMIT_TYPE = settings.get("SPEC_COMPARE_LIMIT_TYPE", "upper")
    SPEC_COMPARE_OLD_SPEC_DB = settings.get("SPEC_COMPARE_OLD_SPEC_DB", -32.0)
    SPEC_COMPARE_NEW_SPEC_DB = settings.get("SPEC_COMPARE_NEW_SPEC_DB", -30.0)
