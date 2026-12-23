# -*- coding: utf-8 -*-
"""
dBINT / 群时延独立模块 + 压缩包直读多 lot 验证。

运行：python 验证_扩展参数与压缩包.py

覆盖：
  1. dBINT：滑窗均值口径（线性均值转 dB）、边界贴边、19/17/9 MHz 可调、max/min
  2. 群时延：线性相位、相位卷绕展开、多 S 参数、max/min/mean/pp 统计
  3. 扩展模块独立输出：DBINT_* / GD_* 工作表、不产正常重刷表、分文件夹独立
  4. 压缩包免解压直读：多个 lot 压缩包（zip/tar.gz/7z）、包内多级目录、
     多压缩包同目录同名去冲突、根目录自动发现子目录压缩包、无旁路解压产物
  5. GUI：dBINT/群时延页签、配置表增删改、独立运行、消息与输出分离
  6. 异常路径：端口不匹配/频段无点失败隔离、配置校验、清理
"""

from __future__ import annotations

import gc
import hashlib
import math
import os
import shutil
import subprocess
import sys
import tarfile
import time
import tkinter as tk
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

import pandas as pd  # noqa: E402

import snp_core_pro as core  # noqa: E402
import snp_ext_pro as ext  # noqa: E402
import snp_gui_pro as gui  # noqa: E402
import snp_vfs  # noqa: E402

OUT = ROOT / "自检结果"
WORK = OUT / "_ext_tmp"
TEST_CONFIG = OUT / "_test_config_ext.json"
os.environ["SNP_CONFIG_PATH"] = str(TEST_CONFIG)
DELAYS = (5.0, 8.0)
FREQS = [float(4000 + i) for i in range(101)]  # 4000 ~ 4100 MHz，步进 1


def check(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, bool(ok), detail))
    print(f"{'PASS' if ok else 'FAIL'}  {name}" + (f"  ({detail})" if detail else ""))


RESULTS: list[tuple[str, bool, str]] = []


# ============================================================================
# 合成 SNP：可控幅度（dB）与相位（线性群时延）
# ============================================================================

def _to_pairs(mag_db: float, phase_deg: float, fmt: str) -> tuple[float, float]:
    if fmt == "DB":
        return mag_db, phase_deg
    magnitude = 10 ** (mag_db / 20.0)
    if fmt == "MA":
        return magnitude, phase_deg
    if fmt == "RI":
        rad = math.radians(phase_deg)
        return magnitude * math.cos(rad), magnitude * math.sin(rad)
    raise ValueError(fmt)


def write_snp(path: Path, mag_by_port: dict[str, list[float]],
              phase_by_port: dict[str, list[float]], freqs: list[float] | None = None,
              ports: int = 4, fmt: str = "DB", freq_unit: str = "MHZ") -> None:
    """写一个完整 N 端口 SNP；未指定的端口对默认 -30 dB / 0 度。"""
    freqs = freqs or FREQS
    default_db, default_phase = -30.0, 0.0
    lines = [
        "! 扩展模块验证用合成 SNP（不含真实数据）",
        f"# {freq_unit} S {fmt} R 50",
    ]
    for index, freq in enumerate(freqs):
        row = [f"{freq:.6f}"]
        for out_port in range(1, ports + 1):
            for in_port in range(1, ports + 1):
                key = f"S{out_port}{in_port}"
                db_series = mag_by_port.get(key)
                phase_series = phase_by_port.get(key)
                value_db = db_series[index] if db_series is not None else default_db
                phase_deg = phase_series[index] if phase_series is not None else default_phase
                first, second = _to_pairs(value_db, phase_deg, fmt)
                row.extend([f"{first:.8f}", f"{second:.6f}"])
        lines.append(" ".join(row))
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def phase_for_delay(freqs: list[float], delay_ns: float) -> list[float]:
    return [-360.0 * (f * 1e6) * (delay_ns * 1e-9) for f in freqs]


def constant(values: float, count: int = len(FREQS)) -> list[float]:
    return [float(values)] * count


def plateau_mag(plateau_db: float = -6.0, base_db: float = -20.0,
                low: int = 4010, high: int = 4019) -> list[float]:
    return [
        plateau_db if low <= f <= high else base_db
        for f in FREQS
    ]


def expected_window_avg_db(values: list[float], start: float, end: float) -> float:
    window = [v for f, v in zip(FREQS, values) if start - 1e-7 <= f <= end + 1e-7]
    linear = sum(10 ** (v / 20.0) for v in window) / len(window)
    return 20.0 * math.log10(linear)


def read_sheet(path: Path, sheet: str) -> pd.DataFrame:
    with pd.ExcelFile(path) as workbook:
        return workbook.parse(sheet)


def sheet_names(path: Path) -> list[str]:
    with pd.ExcelFile(path) as workbook:
        return list(workbook.sheet_names)


def xlsx_under(folder: Path) -> list[Path]:
    return sorted(folder.rglob("*.xlsx"))


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def clean_temp(path: Path) -> None:
    gc.collect()
    for _ in range(3):
        try:
            shutil.rmtree(path)
            return
        except OSError:
            time.sleep(0.1)


# ============================================================================
# 1. dBINT 算法
# ============================================================================

def scenario_dbint_unit() -> None:
    base_mag = plateau_mag(-6.0, -20.0)
    base_phase = phase_for_delay(FREQS, 5.0)

    # 19 MHz：窗口含 20 个扫描点（1MHz 步进 + 含两端），最优窗口含 10 个 -6 + 10 个 -20
    windows19 = ext.compute_dbint_windows(FREQS, base_mag, 4000, 4100, 19.0)
    expected19 = expected_window_avg_db(base_mag, 4010, 4029)
    best19, _ = ext.compute_dbint_item(FREQS, base_mag, {
        "name": "t", "s_param": "S31", "start_mhz": 4000, "end_mhz": 4100,
        "window_mhz": 19, "extreme": "max", "spec_lower": None, "spec_upper": None,
    })
    check("dBINT 默认 19 MHz：窗口数去重后 82 个（101 点 - 19）",
          len(windows19) == 82, f"windows={len(windows19)}")
    check("dBINT 19 MHz 最优值等于线性均值转 dB（非 dB 直接平均）",
          abs(best19["value_db"] - expected19) < 1e-6,
          f"got={best19['value_db']:.6f} exp={expected19:.6f}")
    check("dBINT 终点贴边：最后一个窗口结束=频段终点、起点=终点-19",
          abs(windows19[-1]["end_mhz"] - 4100) < 1e-9
          and abs(windows19[-1]["start_mhz"] - 4081) < 1e-9,
          f"{windows19[-1]['start_mhz']}~{windows19[-1]['end_mhz']}")
    check("dBINT 所有窗口均不越过频段终点",
          all(w["end_mhz"] <= 4100 + 1e-7 and w["start_mhz"] >= 4000 - 1e-7
              for w in windows19))

    # 9 MHz：窗口 10 个点，正好完整覆盖 plateau（4010~4019）→ -6.000 dB
    best9, _ = ext.compute_dbint_item(FREQS, base_mag, {
        "name": "t", "s_param": "S31", "start_mhz": 4000, "end_mhz": 4100,
        "window_mhz": 9, "extreme": "max", "spec_lower": None, "spec_upper": None,
    })
    check("dBINT 窗口改为 9 MHz：最优值 = -6.000 dB（正好覆盖 10 点平台）",
          abs(best9["value_db"] - (-6.0)) < 1e-6,
          f"got={best9['value_db']:.6f}")
    check("dBINT 9 MHz 最优窗口起点 = 4010 MHz",
          abs(best9["start_mhz"] - 4010) < 1e-9, f"freq={best9['start_mhz']}")

    # 17 MHz：窗口 18 个点，含 10 个平台 + 8 个低点
    best17, _ = ext.compute_dbint_item(FREQS, base_mag, {
        "name": "t", "s_param": "S31", "start_mhz": 4000, "end_mhz": 4100,
        "window_mhz": 17, "extreme": "max", "spec_lower": None, "spec_upper": None,
    })
    expected17 = expected_window_avg_db(base_mag, 4010, 4027)
    check("dBINT 窗口改为 17 MHz：均值随窗口宽度变化正确",
          abs(best17["value_db"] - expected17) < 1e-6,
          f"got={best17['value_db']:.6f} exp={expected17:.6f}")

    # 单调递增 dB 曲线：验证窗口越大纳入更低点，最大值更小、最优起点为 终点-W
    ramp = [-20.0 + 20.0 * i / 100.0 for i in range(len(FREQS))]
    best_ramp19, _ = ext.compute_dbint_item(FREQS, ramp, {
        "name": "t", "s_param": "S31", "start_mhz": 4000, "end_mhz": 4100,
        "window_mhz": 19, "extreme": "max", "spec_lower": None, "spec_upper": None,
    })
    best_ramp9, _ = ext.compute_dbint_item(FREQS, ramp, {
        "name": "t", "s_param": "S31", "start_mhz": 4000, "end_mhz": 4100,
        "window_mhz": 9, "extreme": "max", "spec_lower": None, "spec_upper": None,
    })
    check("dBINT 单调递增曲线：9 MHz 最大值 > 19 MHz 最大值（窗口口径生效）",
          best_ramp9["value_db"] > best_ramp19["value_db"],
          f"9M={best_ramp9['value_db']:.4f} 19M={best_ramp19['value_db']:.4f}")
    check("dBINT 贴边最优窗口起点 = 终点-W（19→4081，9→4091）",
          abs(best_ramp19["start_mhz"] - 4081) < 1e-9
          and abs(best_ramp9["start_mhz"] - 4091) < 1e-9,
          f"{best_ramp19['start_mhz']} / {best_ramp9['start_mhz']}")

    # 平均型 dB 与线性均值型 dB 的差异：两个点 -6 与 -20，线性均值约 -10.14，dB 直接平均 -13
    two_point = [-6.0, -20.0] + [-20.0] * (len(FREQS) - 2)
    lin_avg = 20 * math.log10((10 ** (-6 / 20) + 10 ** (-20 / 20)) / 2)
    best_two, _ = ext.compute_dbint_item(FREQS[:2], two_point[:2], {
        "name": "t", "s_param": "S31", "start_mhz": 4000, "end_mhz": 4001,
        "window_mhz": 9, "extreme": "max", "spec_lower": None, "spec_upper": None,
    })
    check("dBINT 线性均值口径：(-6,-20) 两点均值 ≈ -10.44 dB 而非 -13 dB",
          abs(lin_avg - (-10.44)) < 0.02 and abs(best_two["value_db"] - lin_avg) < 1e-6,
          f"got={best_two['value_db']:.4f} exp={lin_avg:.4f}")

    # min 极值
    best_min, _ = ext.compute_dbint_item(FREQS, base_mag, {
        "name": "t", "s_param": "S31", "start_mhz": 4000, "end_mhz": 4100,
        "window_mhz": 19, "extreme": "min", "spec_lower": None, "spec_upper": None,
    })
    check("dBINT 支持 min 极值（低于 max）", best_min["value_db"] < best19["value_db"],
          f"min={best_min['value_db']:.4f} max={best19['value_db']:.4f}")

    # 频段内无扫描点：抛错（由文件级隔离记录）
    try:
        ext.compute_dbint_windows(FREQS, base_mag, 3000, 3100, 19.0)
        ok_empty = False
    except ValueError as exc:
        ok_empty = "没有扫描点" in str(exc)
    check("dBINT 频段内无扫描点给出明确失败原因", ok_empty)


# ============================================================================
# 2. 群时延算法
# ============================================================================

def scenario_gd_unit() -> None:
    freqs = FREQS
    phase5 = phase_for_delay(freqs, 5.0)
    unwrapped, delays = ext.compute_group_delay_curve(freqs, phase5)
    check("群时延线性相位 5 ns：逐点群时延均为 5 ns",
          all(abs(d - 5.0) < 1e-6 for d in delays),
          f"min={min(delays):.9f} max={max(delays):.9f}")
    check("群时延端点/内部算法：首尾点也精确等于 5 ns",
          abs(delays[0] - 5.0) < 1e-6 and abs(delays[-1] - 5.0) < 1e-6)

    wrapped = [((p + 180.0) % 360.0) - 180.0 for p in phase5]
    _, delays_wrapped = ext.compute_group_delay_curve(freqs, wrapped)
    check("群时延相位卷绕展开：±180° 折叠后仍恢复 5 ns",
          all(abs(d - 5.0) < 1e-5 for d in delays_wrapped),
          f"max_err={max(abs(d - 5.0) for d in delays_wrapped):.2e}")

    # 非均匀频率点 + 线性相位
    sparse_freqs = [4000, 4001, 4003, 4007, 4012, 4020]
    sparse_phase = phase_for_delay(sparse_freqs, 2.5)
    _, sparse_delays = ext.compute_group_delay_curve(sparse_freqs, sparse_phase)
    check("群时延支持非均匀频率点：线性相位恢复 2.5 ns",
          all(abs(d - 2.5) < 1e-6 for d in sparse_delays),
          f"{[round(d, 6) for d in sparse_delays]}")

    # 统计方式 max / min / mean / pp
    item_max = {"name": "g", "s_param": "S31", "start_mhz": 4000, "end_mhz": 4100,
                "stat": "max", "spec_lower": None, "spec_upper": None}
    value, freq, details = ext.compute_gd_item(freqs, phase5, item_max, {}, "S31")
    check("群时延 max：值=5 ns、频率=4000 MHz（并列取最低频）、明细 101 点",
          abs(value - 5.0) < 1e-6 and abs(freq - 4000) < 1e-9 and len(details) == 101,
          f"value={value:.6f} freq={freq} n={len(details)}")
    value_min, freq_min, _ = ext.compute_gd_item(
        freqs, phase5, dict(item_max, stat="min"), {}, "S31"
    )
    check("群时延 min：值=5 ns、频率=4000 MHz",
          abs(value_min - 5.0) < 1e-6 and abs(freq_min - 4000) < 1e-9,
          f"value={value_min:.6f} freq={freq_min}")
    value_mean, freq_mean, _ = ext.compute_gd_item(
        freqs, phase5, dict(item_max, stat="mean"), {}, "S31"
    )
    check("群时延 mean：均值=5 ns、频率为空",
          abs(value_mean - 5.0) < 1e-6 and freq_mean is None,
          f"value={value_mean:.6f}")
    value_pp, _, _ = ext.compute_gd_item(
        freqs, phase5, dict(item_max, stat="pp"), {}, "S31"
    )
    check("群时延 pp：恒定群时延峰峰值≈0", abs(value_pp) < 1e-6,
          f"pp={value_pp:.2e}")

    # 两段斜率不同的相位：0~4050 为 5 ns，之后 3 ns（端点处可精确识别）
    piecewise = []
    for f in freqs:
        if f <= 4050:
            piecewise.append(-360.0 * (f * 1e6) * (5.0 * 1e-9))
        else:
            base = -360.0 * (4050 * 1e6) * (5.0 * 1e-9)
            piecewise.append(base - 360.0 * ((f - 4050) * 1e6) * (3.0 * 1e-9))
    _, piece_delays = ext.compute_group_delay_curve(freqs, piecewise)
    check("群时延分段线性相位：首点≈5 ns、末点≈3 ns",
          abs(piece_delays[0] - 5.0) < 1e-6 and abs(piece_delays[-1] - 3.0) < 1e-6,
          f"first={piece_delays[0]:.4f} last={piece_delays[-1]:.4f}")
    value_pmax, freq_pmax, _ = ext.compute_gd_item(
        freqs, piecewise, item_max, {}, "S31"
    )
    check("群时延分段相位：max 约 5 ns（跳变附近拟合略高于内部）",
          4.9 <= value_pmax <= 5.2 and freq_pmax <= 4052,
          f"value={value_pmax:.4f} freq={freq_pmax}")
    value_pp2, _, _ = ext.compute_gd_item(
        freqs, piecewise, dict(item_max, stat="pp"), {}, "S31"
    )
    check("群时延分段相位：pp 约为 2 ns（5→3）",
          1.7 <= value_pp2 <= 2.3, f"pp={value_pp2:.4f}")

    # 相位差 180 度边界与单点文件
    check("相位展开 170→-170→-160 = 170→190→200",
          ext.unwrap_phase_deg([170.0, -170.0, -160.0]) == [170.0, 190.0, 200.0])
    try:
        ext.compute_group_delay_curve([4000.0], [0.0])
        ok_single = False
    except ValueError as exc:
        ok_single = "至少需要 2 个" in str(exc)
    check("群时延少于 2 个频率点给出明确失败原因", ok_single)


def scenario_parser_formats() -> None:
    freqs = FREQS[:11]
    mag = [-10.0] * len(freqs)
    phase = phase_for_delay(freqs, 4.0)
    ref_db = None
    for fmt in ("DB", "MA", "RI"):
        path = WORK / "parse_formats" / f"fmt_{fmt}.s4p"
        write_snp(path, {"S31": mag}, {"S31": phase}, freqs=freqs, fmt=fmt)
        parsed_freqs, db_by, phase_by = ext.parse_traces(
            path.read_text(encoding="utf-8"), 4, ["S31"]
        )
        if fmt == "DB":
            ref_db = db_by["S31"]
            check("扩展解析器支持 DB 格式：S31 幅度与相位读出",
                  len(parsed_freqs) == len(freqs)
                  and max(abs(v - (-10.0)) for v in db_by["S31"]) < 1e-6
                  and max(abs(a - b) for a, b in zip(phase, phase_by["S31"])) < 1e-4,
                  f"db_first={db_by['S31'][0]:.4f} phase_first={phase_by['S31'][0]:.3f}")
        elif fmt == "MA":
            check("扩展解析器支持 MA 格式：换算 dB 与 DB 一致、保留相位",
                  ref_db is not None
                  and max(abs(a - b) for a, b in zip(ref_db, db_by["S31"])) < 1e-5
                  and max(abs(p - q) for p, q in zip(phase, phase_by["S31"])) < 1e-4,
                  f"db_err={max(abs(a-b) for a,b in zip(ref_db, db_by['S31'])):.2e}")
        else:
            parsed_unwrapped = ext.unwrap_phase_deg(phase_by["S31"])
            # RI 的实部/虚部把相位归一化到 ±180°，展开后与原始连续相位差一个
            # 360° 整数倍常量；比较相对首点的相位增量即可验证斜率一致。
            ref_delta = [p - phase[0] for p in phase]
            got_delta = [q - parsed_unwrapped[0] for q in parsed_unwrapped]
            check("扩展解析器支持 RI 格式：换算 dB 与相位（unwrap 后）一致",
                  ref_db is not None
                  and max(abs(a - b) for a, b in zip(ref_db, db_by["S31"])) < 1e-5
                  and max(abs(p - q) for p, q in zip(ref_delta, got_delta)) < 1e-3,
                  f"db_err={max(abs(a-b) for a,b in zip(ref_db, db_by['S31'])):.2e} "
                  f"ph_err={max(abs(p-q) for p,q in zip(ref_delta, got_delta)):.2e}")

    # 不同 S 参数独立提取：S32 相位对应 2 ns
    path = WORK / "parse_formats" / "multi.s4p"
    write_snp(path, {"S31": mag, "S32": mag},
              {"S31": phase_for_delay(freqs, 4.0),
               "S32": phase_for_delay(freqs, 2.0)}, freqs=freqs)
    _, _, phase_by = ext.parse_traces(path.read_text(encoding="utf-8"), 4, ["S31", "S32"])
    _, gd31 = ext.compute_group_delay_curve(freqs, phase_by["S31"])
    _, gd32 = ext.compute_group_delay_curve(freqs, phase_by["S32"])
    check("扩展解析器多 S 参数独立：S31=4 ns、S32=2 ns",
          all(abs(d - 4.0) < 1e-6 for d in gd31)
          and all(abs(d - 2.0) < 1e-6 for d in gd32),
          f"S31={gd31[0]:.3f} S32={gd32[0]:.3f}")
    check("S 参数非法标签被拒绝",
          _raises(lambda: ext.parse_traces("", 4, ["S99"])))
    check("端口不匹配（2 端口文件配置 S31）被拒绝",
          _raises(lambda: core.validate_s_parameter((3, 1), 2)))


def _raises(func) -> bool:
    try:
        func()
        return False
    except Exception:
        return True


# ============================================================================
# 3. 扩展模块端到端（独立 Excel / 分文件夹 / 判定 / 失败隔离）
# ============================================================================

def make_ext_settings(**overrides) -> dict:
    settings = {
        "EXT_DBINT_ENABLED": True,
        "EXT_GD_ENABLED": True,
        "DBINT_ITEMS": [
            {"name": "W19", "s_param": "S31", "start_mhz": "4000",
             "end_mhz": "4100", "window_mhz": "19", "extreme": "max",
             "spec_lower": "", "spec_upper": ""},
            {"name": "W9", "s_param": "S31", "start_mhz": "4000",
             "end_mhz": "4100", "window_mhz": "9", "extreme": "max",
             "spec_lower": "", "spec_upper": "-8"},
        ],
        "GD_ITEMS": [
            {"name": "GDmax", "s_param": "S31", "start_mhz": "4000",
             "end_mhz": "4100", "stat": "max", "spec_lower": "4",
             "spec_upper": "6"},
            {"name": "GDpp", "s_param": "S31", "start_mhz": "4000",
             "end_mhz": "4100", "stat": "pp", "spec_lower": "",
             "spec_upper": "0.5"},
        ],
    }
    settings.update(overrides)
    return settings


def scenario_ext_end_to_end() -> None:
    base = WORK / "ext_e2e"
    root = base / "SNP"
    g1 = root / "LOT1" / "WAFER51" / "01"
    g2 = root / "LOT2" / "WAFER52" / "02"

    phase5 = phase_for_delay(FREQS, 5.0)
    phase8 = phase_for_delay(FREQS, 8.0)
    # A：平台 -6（dBINT FAIL），GD 5ns（PASS）→ 总体 FAIL
    write_snp(g1 / "WAFER51_site_12_7.s4p",
              {"S31": plateau_mag(-6.0, -20.0)}, {"S31": phase5})
    # B：平坦 -10（dBINT PASS），GD 5ns（PASS）→ 总体 PASS
    write_snp(g1 / "WAFER51_site_13_7.s4p",
              {"S31": constant(-10.0)}, {"S31": phase5})
    # C：平坦 -10（dBINT PASS），GD 8ns（FAIL）→ 总体 FAIL
    write_snp(g2 / "WAFER52_site_20_5.s4p",
              {"S31": constant(-10.0)}, {"S31": phase8})
    # D：平坦 -10（dBINT PASS），GD 5ns（PASS）→ 总体 PASS
    write_snp(g2 / "WAFER52_site_21_5.s4p",
              {"S31": constant(-10.0)}, {"S31": phase5})

    ext.apply_ext_settings(make_ext_settings())
    ext.validate_ext_configuration()
    before_root_xlsx = list(base.glob("*.xlsx"))
    report = ext.run_ext_analysis([str(root)], output_prefix="扩展重测结果")
    output_paths = report["output_paths"]
    check("扩展重刷自动分 2 组并各输出 1 份 Excel",
          report["status"] == "success" and report["group_count"] == 2
          and report["succeeded_groups"] == 2 and len(output_paths) == 2,
          f"status={report['status']} groups={report['group_count']} outputs={len(output_paths)}")
    check("扩展输出默认写回各自 SNP 文件夹且根目录无输出",
          len(list(g1.glob("扩展重测结果_*.xlsx"))) == 1
          and len(list(g2.glob("扩展重测结果_*.xlsx"))) == 1
          and not (list(base.glob("*.xlsx")) and len(list(base.glob("*.xlsx"))) > len(before_root_xlsx)),
          f"g1={len(list(g1.glob('*.xlsx')))} g2={len(list(g2.glob('*.xlsx')))}")
    check("扩展文件与正常重刷文件名区分（扩展重测结果_ 前缀）",
          all("扩展重测结果_" in Path(p).name for p in output_paths)
          and not any("SNP重测结果_" in p.name for p in g1.glob("*.xlsx")),
          " / ".join(Path(p).name for p in output_paths))
    check("扩展汇总计数：4 文件全成功，总体良率 2/4 = 50%",
          report["total"] == 4 and report["success"] == 4 and report["failed"] == 0
          and report["judged"] == 4 and report["passed"] == 2
          and abs(report["yield_pct"] - 50.0) < 1e-6,
          f"{report['passed']}/{report['judged']}={report['yield_pct']}%")
    check("扩展 dBINT 良率 3/4 = 75%（W9 spec ≤ -8，仅平台片 FAIL）",
          report["dbint_judged"] == 4 and report["dbint_passed"] == 3
          and abs(report["dbint_yield_pct"] - 75.0) < 1e-6,
          f"{report['dbint_passed']}/{report['dbint_judged']}={report['dbint_yield_pct']}%")
    check("扩展群时延良率 3/4 = 75%（GDmax spec 4~6，8ns 片 FAIL）",
          report["gd_judged"] == 4 and report["gd_passed"] == 3
          and abs(report["gd_yield_pct"] - 75.0) < 1e-6,
          f"{report['gd_passed']}/{report['gd_judged']}={report['gd_yield_pct']}%")

    p1, p2 = Path(output_paths[0]), Path(output_paths[1])
    expected_sheets = {
        "DBINT_Wafer_Summary", "DBINT_Summary", "DBINT_Detail",
        "GD_Wafer_Summary", "GD_Summary", "GD_Detail", "Failed_Files",
    }
    check("扩展 Excel 含 7 张独立表且不含正常重刷表名",
          set(sheet_names(p1)) == expected_sheets and set(sheet_names(p2)) == expected_sheets,
          str(sheet_names(p1)))
    check("扩展 Excel 未被正常重刷表污染",
          all(s not in sheet_names(p1) for s in
              ("Wafer_Summary", "Summary", "Detail_Sampled", "Point_Probe")))

    # 组隔离
    g1_sheets = p1.parent.name, p2.parent.name
    summary1 = read_sheet(p1, "DBINT_Summary")
    summary2 = read_sheet(p2, "DBINT_Summary")
    check("组 1 Excel 只含 WAFER51 两个文件",
          list(summary1["wafer_id"]) == ["WAFER51", "WAFER51"]
          and len(summary1) == 2,
          f"rows={len(summary1)} wafers={set(summary1['wafer_id'])}")
    check("组 2 Excel 只含 WAFER52 两个文件",
          list(summary2["wafer_id"]) == ["WAFER52", "WAFER52"]
          and len(summary2) == 2,
          f"rows={len(summary2)} wafers={set(summary2['wafer_id'])}")

    # 数值核对：组 1 的 A 片 W19/W9 值
    row_a = summary1[summary1["源文件名"].str.contains("site_12_7")].iloc[0]
    row_b = summary1[summary1["源文件名"].str.contains("site_13_7")].iloc[0]
    exp_w19_a = expected_window_avg_db(plateau_mag(-6.0, -20.0), 4010, 4029)
    check("dBINT Summary 数值：平台片 19MHz 线性均值正确",
          abs(row_a["DBINT_W19_S31_dB"] - exp_w19_a) < 1e-5,
          f"{row_a['DBINT_W19_S31_dB']:.5f} vs {exp_w19_a:.5f}")
    check("dBINT Summary 数值：平台片 9MHz = -6、判定 FAIL；平坦片 = -10、判定 PASS",
          abs(row_a["DBINT_W9_S31_dB"] - (-6.0)) < 1e-6
          and row_a["DBINT_W9_S31_判定"] == "FAIL"
          and abs(row_b["DBINT_W9_S31_dB"] - (-10.0)) < 1e-6
          and row_b["DBINT_W9_S31_判定"] == "PASS",
          f"A={row_a['DBINT_W9_S31_dB']:.3f}/{row_a['DBINT_W9_S31_判定']} "
          f"B={row_b['DBINT_W9_S31_dB']:.3f}/{row_b['DBINT_W9_S31_判定']}")
    check("dBINT Summary 总体判定：平台片 FAIL、平坦片 PASS",
          row_a["dBINT总体判定"] == "FAIL" and row_b["dBINT总体判定"] == "PASS")

    gd1 = read_sheet(p1, "GD_Summary")
    gd_row_a = gd1[gd1["源文件名"].str.contains("site_12_7")].iloc[0]
    gd_row_b = gd1[gd1["源文件名"].str.contains("site_13_7")].iloc[0]
    check("群时延 Summary 数值：5 ns 片 max≈5ns、pp≈0、判定 PASS",
          abs(gd_row_a["GD_GDmax_S31_ns"] - 5.0) < 1e-5
          and abs(gd_row_a["GD_GDmax_S31_频率_MHz"] - 4000) < 1e-9
          and abs(gd_row_a["GD_GDpp_S31_ns"]) < 1e-5
          and gd_row_a["GD_GDmax_S31_判定"] == "PASS"
          and gd_row_a["群时延总体判定"] == "PASS",
          f"max={gd_row_a['GD_GDmax_S31_ns']:.4f} pp={gd_row_a['GD_GDpp_S31_ns']:.2e}")
    check("群时延 Summary 数值：平坦片 5ns 判定 PASS；8ns 片在组 2 判 FAIL",
          gd_row_b["GD_GDmax_S31_判定"] == "PASS",
          "")
    gd2 = read_sheet(p2, "GD_Summary")
    gd_fail = gd2[gd2["源文件名"].str.contains("site_20_5")].iloc[0]
    check("群时延 8 ns 片：值≈8ns、判定 FAIL、文件总体 FAIL",
          abs(gd_fail["GD_GDmax_S31_ns"] - 8.0) < 1e-5
          and gd_fail["GD_GDmax_S31_判定"] == "FAIL"
          and gd_fail["总体判定"] == "FAIL",
          f"value={gd_fail['GD_GDmax_S31_ns']:.4f}")

    # 明细核对：最优窗口每项目每文件恰好 1 个；GD 明细频率与值齐备
    detail1 = read_sheet(p1, "DBINT_Detail")
    best_counts = detail1[detail1["最优窗口"] == "是"].groupby(
        ["源文件名", "项目"]
    ).size()
    check("DBINT_Detail：每个文件每个项目仅标记 1 个最优窗口",
          len(detail1) > 0 and (best_counts == 1).all() and len(best_counts) == 4,
          f"detail_rows={len(detail1)} best_groups={len(best_counts)}")
    gd_detail = read_sheet(p1, "GD_Detail")
    check("GD_Detail：101 点/文件/项目，群时延 ns 数值完整",
          len(gd_detail) == 2 * 2 * 101
          and gd_detail["群时延_ns"].notna().all(),
          f"rows={len(gd_detail)}")
    check("群时延片 1 与片 2 数据互不混杂",
          set(gd_detail["wafer_id"]) == {"WAFER51"}
          and set(gd_detail["源文件名"].str.contains("WAFER52")) == {False},
          f"wafers={set(gd_detail['wafer_id'])}")
    wafer1 = read_sheet(p1, "DBINT_Wafer_Summary")
    check("DBINT_Wafer_Summary 良率：WAFER51 1/2 = 50%",
          len(wafer1) == 1 and wafer1.iloc[0]["wafer_id"] == "WAFER51"
          and abs(wafer1.iloc[0]["良率_%"] - 50.0) < 1e-6,
          str(wafer1.iloc[0].to_dict()))

    # 禁用其中一个模块：只输出对应表
    ext.apply_ext_settings(make_ext_settings(EXT_DBINT_ENABLED=False))
    report_gd_only = ext.run_ext_analysis(
        [str(g1)], output_dir=WORK / "ext_only_gd", output_prefix="只GD"
    )
    gd_only_paths = report_gd_only["output_paths"]
    gd_only_sheets = set(sheet_names(Path(gd_only_paths[0]))) if gd_only_paths else set()
    check("只启用群时延：Excel 仅含 GD_* + Failed_Files",
          report_gd_only["status"] == "success"
          and gd_only_sheets == {"GD_Wafer_Summary", "GD_Summary", "GD_Detail", "Failed_Files"},
          str(sorted(gd_only_sheets)))

    ext.apply_ext_settings(make_ext_settings(EXT_GD_ENABLED=False))
    report_db_only = ext.run_ext_analysis(
        [str(g1)], output_dir=WORK / "ext_only_db", output_prefix="只DB"
    )
    db_only_paths = report_db_only["output_paths"]
    db_only_sheets = set(sheet_names(Path(db_only_paths[0]))) if db_only_paths else set()
    check("只启用 dBINT：Excel 仅含 DBINT_* + Failed_Files",
          report_db_only["status"] == "success"
          and db_only_sheets == {"DBINT_Wafer_Summary", "DBINT_Summary", "DBINT_Detail", "Failed_Files"},
          str(sorted(db_only_sheets)))

    # 统一输出目录兼容：多组文件名带组标识且不覆盖
    ext.apply_ext_settings(make_ext_settings())
    unified = WORK / "ext_unified"
    report_unified = ext.run_ext_analysis([str(root)], output_dir=unified, output_prefix="统一扩展")
    names = [Path(p).name for p in report_unified["output_paths"]]
    check("统一输出目录兼容：2 份扩展 Excel 均写到统一目录且名称不冲突",
          report_unified["status"] == "success" and len(names) == 2
          and len(set(names)) == 2 and len(xlsx_under(unified)) == 2
          and len(list(g1.glob("扩展重测结果_*.xlsx"))) == 1,
          str(names))

    # 配置校验
    ext.apply_ext_settings(make_ext_settings(EXT_DBINT_ENABLED=False, EXT_GD_ENABLED=False))
    check("dBINT/群时延全部禁用时校验报错",
          _raises(ext.validate_ext_configuration))
    ext.apply_ext_settings(make_ext_settings())
    ext.DBINT_ITEMS[0]["window_mhz"] = "0"
    check("dBINT 窗口宽度 <=0 校验报错", _raises(ext.validate_ext_configuration))
    ext.apply_ext_settings(make_ext_settings())
    ext.DBINT_ITEMS[0]["s_param"] = "S99"
    check("dBINT 非法 S 参数校验报错", _raises(ext.validate_ext_configuration))
    ext.apply_ext_settings(make_ext_settings())
    ext.GD_ITEMS[0]["stat"] = "avg"
    check("群时延非法统计方式校验报错", _raises(ext.validate_ext_configuration))
    ext.apply_ext_settings(make_ext_settings())


def scenario_ext_failure_isolation() -> None:
    base = WORK / "ext_fail"
    folder = base / "LOT9" / "WAFER59" / "01"
    phase5 = phase_for_delay(FREQS, 5.0)
    # 正常 4 端口文件
    write_snp(folder / "WAFER59_site_1_1.s4p",
              {"S31": constant(-10.0)}, {"S31": phase5})
    # 2 端口文件：配置 S31 超出端口，应只影响该文件
    lines = ["# MHZ S DB R 50"]
    for f in FREQS[:5]:
        lines.append(f"{f:.6f} -3.0 0.0 -30.0 0.0 -30.0 0.0 -30.0 0.0")
    (folder / "WAFER59_site_2_2.s2p").write_text(
        "\n".join(lines) + "\n", encoding="utf-8"
    )
    # 文件名缺坐标：记录失败
    write_snp(folder / "badname.s4p",
              {"S31": constant(-10.0)}, {"S31": phase5})

    ext.apply_ext_settings(make_ext_settings(DBINT_ITEMS=[
        {"name": "W9", "s_param": "S31", "start_mhz": "4000", "end_mhz": "4100",
         "window_mhz": "9", "extreme": "max", "spec_lower": "", "spec_upper": "-8"},
        {"name": "Gap", "s_param": "S31", "start_mhz": "5000", "end_mhz": "5100",
         "window_mhz": "19", "extreme": "max", "spec_lower": "", "spec_upper": ""},
    ], GD_ITEMS=[
        {"name": "GDmax", "s_param": "S31", "start_mhz": "4000", "end_mhz": "4100",
         "stat": "max", "spec_lower": "4", "spec_upper": "6"},
    ]))
    report = ext.run_ext_analysis([str(folder)], output_prefix="隔离测试")
    path = Path(report["output_paths"][0])
    summary = read_sheet(path, "DBINT_Summary")
    gd_summary = read_sheet(path, "GD_Summary")
    failed = read_sheet(path, "Failed_Files")
    ok_row = summary[summary["源文件名"].str.contains("site_1_1")].iloc[0]
    gd_ok_row = gd_summary[gd_summary["源文件名"].str.contains("site_1_1")].iloc[0]
    check("扩展单文件失败不影响同目录其他文件（部分成功仍输出）",
          report["status"] == "success" and report["total"] == 3
          and report["success"] == 1 and report["failed"] == 2,
          f"total={report['total']} success={report['success']} failed={report['failed']}")
    check("频段无扫描点的项目只记录该项失败，文件其余项目照常计算",
          ok_row["解析状态"] == "成功"
          and abs(ok_row["DBINT_W9_S31_dB"] - (-10.0)) < 1e-6
          and ok_row["DBINT_W9_S31_判定"] == "PASS"
          and abs(gd_ok_row["GD_GDmax_S31_ns"] - 5.0) < 1e-5
          and pd.isna(ok_row["DBINT_Gap_S31_判定"]),
          f"status={ok_row['解析状态']} gap_judge={ok_row['DBINT_Gap_S31_判定']!r}")
    reasons = " | ".join(failed["失败原因"].astype(str))
    check("Failed_Files 记录端口不匹配/缺坐标/频段无点三类原因",
          "端口" in reasons and "坐标" in reasons and "没有扫描点" in reasons,
          reasons[:180])


# ============================================================================
# 4. 压缩包免解压直读（多个 lot 压缩包、嵌套目录、7z/tar.gz）
# ============================================================================

def _zip_folder(source: Path, archive: Path, arc_root: str = "") -> None:
    archive.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED) as zf:
        for file in sorted(source.rglob("*.s*p")):
            relative = file.relative_to(source).as_posix()
            arcname = f"{arc_root}/{relative}" if arc_root else relative
            zf.write(file, arcname)


def scenario_archives_multi_lot() -> None:
    base = WORK / "archives"
    stage = base / "_stage"
    lots = base / "lots"
    phase5 = phase_for_delay(FREQS, 5.0)

    # 压缩包 A（zip）：包含两级嵌套目录、多个文件夹、多个 SNP
    stage_a = stage / "A"
    write_snp(stage_a / "SNP" / "LOT_A" / "WAFER61" / "01" / "WAFER61_site_1_1.s4p",
              {"S31": constant(-10.0)}, {"S31": phase5})
    write_snp(stage_a / "SNP" / "LOT_A" / "WAFER61" / "01" / "WAFER61_site_2_2.s4p",
              {"S31": constant(-10.0)}, {"S31": phase5})
    write_snp(stage_a / "SNP" / "LOT_A" / "WAFER61" / "02" / "WAFER61_site_3_3.s4p",
              {"S31": constant(-10.0)}, {"S31": phase5})
    zip_a = lots / "lot_A" / "LOT_A_pack.zip"
    _zip_folder(stage_a, zip_a)

    # 压缩包 B（tar.gz）：另一个 lot
    stage_b = stage / "B"
    write_snp(stage_b / "SNP" / "LOT_B" / "WAFER62" / "03" / "WAFER62_site_4_4.s4p",
              {"S31": constant(-10.0)}, {"S31": phase5})
    write_snp(stage_b / "SNP" / "LOT_B" / "WAFER62" / "03" / "WAFER62_site_5_5.s4p",
              {"S31": constant(-10.0)}, {"S31": phase5})
    tar_b = lots / "lot_B" / "LOT_B_pack.tar.gz"
    tar_b.parent.mkdir(parents=True, exist_ok=True)
    with tarfile.open(tar_b, "w:gz") as tf:
        for file in sorted(stage_b.rglob("*.s*p")):
            tf.add(file, arcname="SNP/" + file.relative_to(stage_b / "SNP").as_posix())

    # 压缩包 C（7z）：验证内置 7-Zip 免解压直读（临时解压由程序内部管理）
    stage_c = stage / "C"
    write_snp(stage_c / "SNP" / "LOT_C" / "WAFER63" / "04" / "WAFER63_site_6_6.s4p",
              {"S31": constant(-10.0)}, {"S31": phase5})
    seven = snp_vfs.find_7z()
    pack_7z = lots / "lot_C" / "LOT_C_pack.7z"
    pack_7z.parent.mkdir(parents=True, exist_ok=True)
    ok_7z_create = False
    if seven and seven.is_file():
        result = subprocess.run(
            [str(seven), "a", "-t7z", "-y", str(pack_7z.resolve()), "SNP"],
            cwd=str(stage_c), capture_output=True, text=True,
            encoding="utf-8", errors="replace",
        )
        ok_7z_create = result.returncode == 0 and pack_7z.is_file()
    check("生成测试用 7z 压缩包（内置 7z.exe 可用）", ok_7z_create,
          f"7z={seven}")

    # 原始压缩包哈希，运行后校验未被改动
    before_hash = {p: sha256(p) for p in (zip_a, tar_b, pack_7z)}
    before_entries = {
        p.parent: sorted(x.name for x in p.parent.iterdir())
        for p in (zip_a, tar_b, pack_7z)
    }

    # 1) 直接添加多个压缩包（lot 路径不同）+ 正常 SNP 重刷
    core.apply_settings({
        "S_PARAMETERS": [(3, 1)], "EXTREME_MODE": "max",
        "S_PARAMETER_BANDS": {"S31": [("4000_4100", 4000.0, 4100.0, 1.0, None, None)]},
        "BANDS": (("4000_4100", 4000.0, 4100.0, 1.0, None, None),),
        "ANALYSIS_MODE": "band", "POINT_LIST": [], "POINT_OUTPUT_MODE": "separate",
        "ZERO_MAGNITUDE_DB": "-300",
    })
    paths = [str(zip_a), str(tar_b), str(pack_7z)] if ok_7z_create else [str(zip_a), str(tar_b)]
    # zip 内含 01/02 两个直接含 SNP 的子文件夹，tar 含 03，7z 含 04：按子文件夹分别成组
    expected_groups = 2 + 1 + (1 if ok_7z_create else 0)
    report = core.run_analysis(paths, output_prefix="压缩包重刷")
    groups = report["groups"]
    check("直接多选 3 个不同 lot 的压缩包：按包内子文件夹拆组并全部成功",
          report["status"] == "success" and report["group_count"] == expected_groups
          and report["succeeded_groups"] == expected_groups
          and report["total"] == 6 and report["success"] == 6,
          f"groups={report['group_count']} total={report['total']} success={report['success']}")
    archive_kinds = {g["kind"] for g in groups}
    check("压缩包拆出的组类型均为 archive", archive_kinds == {"archive"}, str(archive_kinds))
    labels = [g["group"] for g in groups]
    check("压缩包内子文件夹的组标签带 lot 父目录与包内路径可区分",
          all("lot_" in label for label in labels)
          and len(set(labels)) == expected_groups
          and any("/SNP/LOT_A/WAFER61/01" in label for label in labels)
          and any("/SNP/LOT_A/WAFER61/02" in label for label in labels),
          str(labels))
    outputs = [Path(p) for p in report["output_paths"]]
    check("压缩包输出写在各压缩包所在 lot 目录（不写到外层根/临时目录）",
          len(outputs) == expected_groups
          and all(out.parent in {zip_a.parent, tar_b.parent, pack_7z.parent} for out in outputs)
          and all(out.is_file() for out in outputs),
          str([str(o.parent.name) for o in outputs]))
    check("压缩包直读无旁路解压产物（目录中仅原压缩包+Excel，无新增文件夹）",
          all(
              all((p.parent / name).exists() for name in before_entries[p.parent])
              and not any(
                  (p.parent / x).is_dir()
                  and x not in before_entries[p.parent]
                  for x in (y.name for y in p.parent.iterdir())
              )
              for p in (zip_a, tar_b)
          ),
          "")
    check("压缩包文件本身未被修改（内容哈希不变、zip/tar/7z 仍可外部校验）",
          all(sha256(p) == digest for p, digest in before_hash.items())
          and zipfile.is_zipfile(zip_a) and tarfile.is_tarfile(tar_b),
          "")
    # zip 内容：包内两个直接含 SNP 的子文件夹 01(2 个文件) / 02(1 个文件) 分别成组输出
    zip_out_list = [o for o in outputs if o.parent == zip_a.parent]
    zip_by_slug: dict[str, Path] = {}
    for out in zip_out_list:
        if "_01_" in out.name:
            zip_by_slug["01"] = out
        elif "_02_" in out.name:
            zip_by_slug["02"] = out
    check("zip 包内 01 / 02 两个子文件夹分别独立输出（文件名取子文件夹名）",
          len(zip_out_list) == 2 and set(zip_by_slug) == {"01", "02"}
          and "LOT_A_pack" not in zip_out_list[0].name,
          str([o.name for o in zip_out_list]))
    if set(zip_by_slug) == {"01", "02"}:
        s01 = read_sheet(zip_by_slug["01"], "Summary")
        s02 = read_sheet(zip_by_slug["02"], "Summary")
        check("zip 子文件夹 01 含 2 个文件、02 含 1 个文件且互不混入",
              len(s01) == 2 and len(s02) == 1
              and (s01["解析状态"] == "成功").all()
              and (s02["解析状态"] == "成功").all()
              and set(s01["wafer_id"]) == {"WAFER61"}
              and set(s02["wafer_id"]) == {"WAFER61"},
              f"01={len(s01)} 02={len(s02)}")
    zipped_names = set(zipfile.ZipFile(zip_a).namelist())
    check("zip 内嵌套路径（SNP/LOT_A/WAFER61/01 与 02）确实存在",
          any("WAFER61/01/" in n for n in zipped_names)
          and any("WAFER61/02/" in n for n in zipped_names),
          f"entries={len(zipped_names)}")
    tar_out = next(o for o in outputs if o.parent == tar_b.parent)
    tar_summary = read_sheet(tar_out, "Summary")
    check("tar.gz 包内 03 子文件夹 2 个文件完整读取并按子文件夹命名",
          len(tar_summary) == 2 and "_03_" in tar_out.name
          and (tar_summary["解析状态"] == "成功").all(),
          f"rows={len(tar_summary)} name={tar_out.name}")
    if ok_7z_create:
        seven_out = next(o for o in outputs if o.parent == pack_7z.parent)
        seven_summary = read_sheet(seven_out, "Summary")
        check("7z 包内 04 子文件夹通过内置 7-Zip 免手工解压读取成功并按子文件夹命名",
              len(seven_summary) == 1 and "_04_" in seven_out.name
              and seven_summary.iloc[0]["解析状态"] == "成功",
              f"rows={len(seven_summary)} name={seven_out.name}")

    # 2) 添加一个根目录：自动递归发现子目录里的各 lot 压缩包
    root_report = core.run_analysis([str(lots)], output_prefix="根目录压缩包")
    root_groups = root_report["groups"]
    root_outputs = [Path(p) for p in root_report["output_paths"]]
    check("给根目录自动发现各 lot 子目录中的压缩包并按子文件夹逐组输出",
          root_report["status"] == "success"
          and root_report["group_count"] == expected_groups
          and all(g["kind"] == "archive" for g in root_groups)
          and len(root_outputs) == expected_groups,
          f"groups={root_report['group_count']} outputs={len(root_outputs)}")
    check("根目录发现压缩包时输出仍在各压缩包所在 lot 目录（未写到根目录）",
          all(out.parent in {zip_a.parent, tar_b.parent, pack_7z.parent}
              for out in root_outputs)
          and not list(lots.glob("*.xlsx")),
          str([o.parent.name for o in root_outputs]))

    # 3) 同一 lot 目录多个压缩包：输出不互相覆盖
    lots2 = base / "same_parent"
    lots2.mkdir(parents=True, exist_ok=True)
    zip_s1 = lots2 / "packX.zip"
    zip_s2 = lots2 / "packY.zip"
    shutil.copy2(zip_a, zip_s1)
    shutil.copy2(zip_a, zip_s2)
    same_report = core.run_analysis([str(zip_s1), str(zip_s2)], output_prefix="同目录压缩包")
    same_outputs = [Path(p) for p in same_report["output_paths"]]
    check("同一目录下多个压缩包：按子文件夹各生成独立 Excel，重名子文件夹自动补压缩包名不冲突",
          same_report["status"] == "success" and len(same_outputs) == 4
          and len(set(p.name for p in same_outputs)) == 4
          and all(p.is_file() for p in same_outputs)
          and any(p.name.startswith("同目录压缩包_packX_") and "_01_" in p.name
                  for p in same_outputs)
          and any(p.name.startswith("同目录压缩包_packY_") and "_01_" in p.name
                  for p in same_outputs),
          str([p.name for p in same_outputs]))

    # 4) 扩展模块直接读压缩包（多个 lot 压缩包免解压）
    ext.apply_ext_settings(make_ext_settings())
    base_xlsx = {lot: len(xlsx_under(lot)) for lot in lots.iterdir() if lot.is_dir()}
    ext_report = ext.run_ext_analysis(
        [str(zip_a), str(tar_b), str(pack_7z)] if ok_7z_create else [str(zip_a), str(tar_b)],
        output_prefix="扩展压缩包",
    )
    ext_outputs = [Path(p) for p in ext_report["output_paths"]]
    ext_sheet_ok = all(
        {"DBINT_Summary", "GD_Summary", "Failed_Files"} <= set(sheet_names(p))
        and "DBINT_Summary" in sheet_names(p)
        for p in ext_outputs
    )
    check("扩展模块直接读取多 lot 压缩包并按子文件夹输出独立 Excel",
          ext_report["status"] == "success" and len(ext_outputs) == expected_groups
          and ext_sheet_ok
          and all(o.parent in {zip_a.parent, tar_b.parent, pack_7z.parent}
                  for o in ext_outputs),
          f"outputs={len(ext_outputs)}")
    check("扩展模块读取压缩包后仅新增 Excel，未产生解压目录",
          all(
              len(xlsx_under(lot)) > base_xlsx.get(lot, 0)
              and not any((lot / n).is_dir() for n in ("SNP", "SNP.zip"))
              for lot in (lots / "lot_A", lots / "lot_B")
          ),
          "")

    # 源集合去重：根目录 + 其中单个压缩包 + 单文件同时添加不重复
    with snp_vfs.SourceSet([str(lots), str(zip_a)]) as source_set:
        total_files = len(source_set.files)
        group_count = len(source_set.groups)
    expected_total = 6 if ok_7z_create else 5
    check("重叠添加（根目录 + 其中压缩包）自动去重",
          total_files == expected_total and group_count == expected_groups,
          f"files={total_files} groups={group_count}")


# ============================================================================
# 5. GUI 全链路
# ============================================================================

def scenario_gui_ext() -> None:
    base = WORK / "gui_ext"
    lot_a = base / "lot_A"
    lot_b = base / "lot_B"
    phase5 = phase_for_delay(FREQS, 5.0)
    stage_a = base / "_stage_a"
    stage_b = base / "_stage_b"
    write_snp(stage_a / "SNP" / "LOT_A" / "WAFER71" / "01" / "WAFER71_site_1_1.s4p",
              {"S31": plateau_mag(-6.0, -20.0)}, {"S31": phase5})
    write_snp(stage_a / "SNP" / "LOT_A" / "WAFER71" / "01" / "WAFER71_site_2_2.s4p",
              {"S31": constant(-10.0)}, {"S31": phase5})
    write_snp(stage_b / "SNP" / "LOT_B" / "WAFER72" / "02" / "WAFER72_site_3_3.s4p",
              {"S31": constant(-10.0)}, {"S31": phase5})
    zip_a = lot_a / "LOT_A.zip"
    zip_b = lot_b / "LOT_B.zip"
    _zip_folder(stage_a, zip_a)
    _zip_folder(stage_b, zip_b)

    calls: list[tuple[str, str, str]] = []
    orig_info = gui.messagebox.showinfo
    orig_warn = gui.messagebox.showwarning
    orig_err = gui.messagebox.showerror
    gui.messagebox.showinfo = lambda *a, **k: calls.append(("info", str(a[0]), str(a[1])))
    gui.messagebox.showwarning = lambda *a, **k: calls.append(("warning", str(a[0]), str(a[1])))
    gui.messagebox.showerror = lambda *a, **k: calls.append(("error", str(a[0]), str(a[1])))
    root = tk.Tk()
    root.withdraw()
    try:
        app = gui.SnpGuiProApp(root)
        tabs = [app.config_notebook.tab(i, "text").strip()
                for i in range(len(app.config_notebook.tabs()))]
        check("GUI 配置 Notebook 增加 dBINT / 群时延独立页签",
              any("dBINT" in t and "群时延" in t for t in tabs), str(tabs))
        check("扩展页签默认各有 1 行配置并已填入表格",
              len(app.dbint_tree.get_children()) == 1
              and len(app.gd_tree.get_children()) == 1
              and app.ext_dbint_enabled_var.get() and app.ext_gd_enabled_var.get(),
              f"dbint={len(app.dbint_tree.get_children())} gd={len(app.gd_tree.get_children())}")

        # 配置表增删改：dBINT 添加/更新/删除，群时延添加/删除
        app.dbint_editor_vars["name"].set("T2")
        app.dbint_editor_vars["s_param"].set("s31")
        app.dbint_editor_vars["start_mhz"].set("4000")
        app.dbint_editor_vars["end_mhz"].set("4100")
        app.dbint_editor_vars["window_mhz"].set("9")
        app.dbint_editor_vars["extreme"].set("max")
        app.dbint_editor_vars["spec_lower"].set("")
        app.dbint_editor_vars["spec_upper"].set("-8")
        app.add_dbint_row()
        check("GUI dBINT 添加配置行",
              len(app.dbint_rows) == 2 and app.dbint_rows[-1]["s_param"] == "S31"
              and app.dbint_rows[-1]["window_mhz"] == "9.0",
              str(app.dbint_rows[-1]))
        app.dbint_editor_vars["window_mhz"].set("17")
        app.dbint_tree.selection_set(app.dbint_tree.get_children()[-1])
        app.update_dbint_row()
        check("GUI dBINT 更新选中行（窗口 9→17）",
              len(app.dbint_rows) == 2 and app.dbint_rows[-1]["window_mhz"] == "17.0")
        app.dbint_tree.selection_set(app.dbint_tree.get_children()[-1])
        app.delete_dbint_row()
        check("GUI dBINT 删除选中行", len(app.dbint_rows) == 1)

        app.gd_editor_vars["name"].set("G2")
        app.gd_editor_vars["s_param"].set("S31")
        app.gd_editor_vars["start_mhz"].set("4000")
        app.gd_editor_vars["end_mhz"].set("4100")
        app.gd_editor_vars["stat"].set("mean")
        app.gd_editor_vars["spec_lower"].set("4")
        app.gd_editor_vars["spec_upper"].set("6")
        app.add_gd_row()
        check("GUI 群时延添加配置行",
              len(app.gd_rows) == 2 and app.gd_rows[-1]["stat"] == "mean",
              str(app.gd_rows[-1]))
        app.gd_tree.selection_set(app.gd_tree.get_children()[-1])
        app.delete_gd_row()
        check("GUI 群时延删除选中行", len(app.gd_rows) == 1)

        # 校验：非法输入不会写入表
        app.dbint_editor_vars["name"].set("bad")
        app.dbint_editor_vars["s_param"].set("S99")
        before_calls = len(calls)
        app.add_dbint_row()
        check("GUI 非法 S 参数被拦截并提示",
              len(app.dbint_rows) == 1 and len(calls) == before_calls + 1
              and calls[-1][0] == "warning",
              calls[-1][1] if calls else "")

        # 配置为最终测试配置：dBINT 19/9，群时延 max/pp
        app.dbint_rows = [
            {"name": "W19", "s_param": "S31", "start_mhz": "4000", "end_mhz": "4100",
             "window_mhz": "19", "extreme": "max", "spec_lower": "", "spec_upper": ""},
            {"name": "W9", "s_param": "S31", "start_mhz": "4000", "end_mhz": "4100",
             "window_mhz": "9", "extreme": "max", "spec_lower": "", "spec_upper": "-8"},
        ]
        app.gd_rows = [
            {"name": "GDmax", "s_param": "S31", "start_mhz": "4000", "end_mhz": "4100",
             "stat": "max", "spec_lower": "4", "spec_upper": "6"},
            {"name": "GDpp", "s_param": "S31", "start_mhz": "4000", "end_mhz": "4100",
             "stat": "pp", "spec_lower": "", "spec_upper": "0.5"},
        ]
        app._refresh_dbint_table(select_index=0)
        app._refresh_gd_table(select_index=0)

        # 数据源：直接添加多个 lot 压缩包
        app._add_paths([str(zip_a), str(zip_b)])
        listed = [app.source_list.get(i) for i in range(app.source_list.size())]
        check("GUI 直接添加多个 lot 压缩包（数据源列表 2 项）",
              len(app.source_paths) == 2 and len(listed) == 2
              and all("压缩包" in text for text in listed)
              and any("LOT_A.zip" in text for text in listed)
              and any("LOT_B.zip" in text for text in listed),
              f"n={len(app.source_paths)} list={listed}")
        check("GUI 默认输出目录为 None（扩展模块同样写回各自目录）",
              app.output_dir is None)

        calls.clear()
        app.start_ext_processing()
        deadline = time.time() + 120
        while app.running and time.time() < deadline:
            root.update()
            time.sleep(0.02)
        for _ in range(30):
            root.update()
            time.sleep(0.02)
        info_calls = [c for c in calls if c[0] == "info"]
        warn_calls = [c for c in calls if c[0] == "warning"]
        check("GUI 扩展重刷完成并弹出成功提示",
              not app.running and len(info_calls) == 1 and not warn_calls
              and "扩展重刷" in info_calls[0][1]
              and "dBINT" in info_calls[0][2] and "群时延" in info_calls[0][2],
              info_calls[0][1] if info_calls else str(calls))
        ext_out_a = list(lot_a.glob("扩展重测结果_*.xlsx"))
        ext_out_b = list(lot_b.glob("扩展重测结果_*.xlsx"))
        check("GUI 扩展输出写回两个 lot 目录（压缩包所在目录）各 1 份",
              len(ext_out_a) == 1 and len(ext_out_b) == 1,
              f"a={len(ext_out_a)} b={len(ext_out_b)}")
        check("GUI 扩展运行未产出正常 SNP 重刷 Excel（模块严格分开）",
              not list(lot_a.glob("SNP重测结果_*.xlsx"))
              and not list(lot_b.glob("SNP重测结果_*.xlsx")),
              "no normal output")
        check("GUI 扩展结果 Excel 工作表为 DBINT/GD 独立表",
              set(sheet_names(ext_out_a[0])) ==
              {"DBINT_Wafer_Summary", "DBINT_Summary", "DBINT_Detail",
               "GD_Wafer_Summary", "GD_Summary", "GD_Detail", "Failed_Files"}
              if ext_out_a else False)
        check("GUI 状态栏/日志体现扩展重刷结果",
              "完成（扩展）" in app.status_var.get()
              and "扩展重刷" in app.log_text.get("1.0", "end")
              and "dBINT" in app.log_text.get("1.0", "end"),
              app.status_var.get())
        check("GUI 扩展完成打开目录指向两个 lot 的共同上级目录",
              app.last_output_dir is not None
              and app.last_output_dir.resolve() == base.resolve()
              and str(app.open_dir_button.cget("state")) == "normal",
              str(app.last_output_dir))

        # 扩展结果核对（组 A：2 文件，dBINT 1/2，GD 2/2；组 B：1 文件全 PASS）
        ext_summary_a = read_sheet(ext_out_a[0], "DBINT_Summary")
        ext_summary_b = read_sheet(ext_out_b[0], "DBINT_Summary")
        check("GUI 扩展摘要：组 A 2 文件（1 FAIL 1 PASS）、组 B 1 文件 PASS",
              len(ext_summary_a) == 2 and len(ext_summary_b) == 1
              and set(ext_summary_a["dBINT总体判定"]) == {"FAIL", "PASS"}
              and ext_summary_b.iloc[0]["dBINT总体判定"] == "PASS",
              f"a={set(ext_summary_a['dBINT总体判定'])} b={ext_summary_b.iloc[0]['dBINT总体判定']}")

        # 正常运行仍可单独产出正常 Excel（确认互不影响）
        calls.clear()
        app.start_processing()
        deadline = time.time() + 120
        while app.running and time.time() < deadline:
            root.update()
            time.sleep(0.02)
        for _ in range(30):
            root.update()
            time.sleep(0.02)
        normal_out_a = list(lot_a.glob("SNP重测结果_*.xlsx"))
        normal_out_b = list(lot_b.glob("SNP重测结果_*.xlsx"))
        normal_info = [c for c in calls if c[0] == "info"]
        check("正常 SNP 重刷仍独立运行并写回各自目录（与扩展结果并存不覆盖）",
              not app.running and len(normal_out_a) == 1 and len(normal_out_b) == 1
              and bool(normal_info)
              and set(sheet_names(normal_out_a[0])) ==
              {"Wafer_Summary", "Summary", "Detail_Sampled", "Point_Probe", "Failed_Files"},
              f"normal_a={len(normal_out_a)} normal_b={len(normal_out_b)}")
        check("正常重刷未改动扩展 Excel 文件数量",
              len(list(lot_a.glob("扩展重测结果_*.xlsx"))) == 1
              and len(list(lot_b.glob("扩展重测结果_*.xlsx"))) == 1)
    finally:
        try:
            root.destroy()
        except Exception:
            pass
        gui.messagebox.showinfo = orig_info
        gui.messagebox.showwarning = orig_warn
        gui.messagebox.showerror = orig_err


def scenario_gui_ext_no_data_and_validation() -> None:
    calls: list[tuple[str, str, str]] = []
    orig_info = gui.messagebox.showinfo
    orig_warn = gui.messagebox.showwarning
    orig_err = gui.messagebox.showerror
    gui.messagebox.showinfo = lambda *a, **k: calls.append(("info", str(a[0]), str(a[1])))
    gui.messagebox.showwarning = lambda *a, **k: calls.append(("warning", str(a[0]), str(a[1])))
    gui.messagebox.showerror = lambda *a, **k: calls.append(("error", str(a[0]), str(a[1])))
    root = tk.Tk()
    root.withdraw()
    try:
        app = gui.SnpGuiProApp(root)
        app.start_ext_processing()
        check("GUI 无数据源点扩展重刷给出提示",
              len(calls) == 1 and calls[-1][0] == "warning" and "无数据源" in calls[-1][1],
              str(calls[-1][:2]) if calls else "")
        calls.clear()
        empty_dir = WORK / "gui_empty"
        empty_dir.mkdir(parents=True, exist_ok=True)
        app._add_paths([str(empty_dir)])
        app.start_ext_processing()
        deadline = time.time() + 30
        while app.running and time.time() < deadline:
            root.update()
            time.sleep(0.02)
        for _ in range(15):
            root.update()
            time.sleep(0.02)
        warn_calls = [c for c in calls if c[0] == "warning"]
        check("GUI 扩展重刷面对空目录给出无数据提示（不崩溃）",
              not app.running and bool(warn_calls)
              and "没有找到" in warn_calls[-1][1],
              warn_calls[-1][1] if warn_calls else str(calls))
        # 全部禁用 → 校验错误
        calls.clear()
        app.ext_dbint_enabled_var.set(False)
        app.ext_gd_enabled_var.set(False)
        app.start_ext_processing()
        err_calls = [c for c in calls if c[0] == "error"]
        check("GUI 扩展模块两项都禁用时给出配置校验错误",
              bool(err_calls) and "至少启用" in err_calls[-1][2],
              err_calls[-1][2] if err_calls else str(calls))
    finally:
        try:
            root.destroy()
        except Exception:
            pass
        gui.messagebox.showinfo = orig_info
        gui.messagebox.showwarning = orig_warn
        gui.messagebox.showerror = orig_err


# ============================================================================
# 6. 性能基准（扩展模块）
# ============================================================================

def scenario_ext_benchmark() -> None:
    base = WORK / "ext_bench"
    root = base / "SNP"
    phase5 = phase_for_delay(FREQS, 5.0)
    groups = 5
    files_per_group = 5
    generated = 0
    for gi in range(1, groups + 1):
        folder = root / f"LOT{gi}" / f"WAFER8{gi}" / "01"
        for fi in range(1, files_per_group + 1):
            write_snp(
                folder / f"WAFER8{gi}_site_{fi}_{fi + 1}.s4p",
                {"S31": plateau_mag(-6.0, -20.0) if fi % 2 else constant(-10.0)},
                {"S31": phase5},
            )
            generated += 1
    ext.apply_ext_settings(make_ext_settings())
    t0 = time.time()
    report = ext.run_ext_analysis([str(root)], output_prefix="基准扩展")
    elapsed = time.time() - t0
    check("扩展模块基准：5 文件夹 × 5 文件 = 25 文件全部独立输出",
          report["status"] == "success" and report["group_count"] == groups
          and report["total"] == generated and report["success"] == generated
          and len(report["output_paths"]) == groups,
          f"groups={report['group_count']} files={report['total']}")
    check("扩展模块基准耗时在可接受范围（<120s）", elapsed < 120,
          f"{elapsed:.2f}s，约 {generated / max(elapsed, 0.001):.1f} 文件/秒")


def main() -> int:
    clean_temp(WORK)
    WORK.mkdir(parents=True, exist_ok=True)
    try:
        TEST_CONFIG.unlink()
    except OSError:
        pass
    try:
        scenario_dbint_unit()
        print("-" * 70)
        scenario_gd_unit()
        print("-" * 70)
        scenario_parser_formats()
        print("-" * 70)
        scenario_ext_end_to_end()
        print("-" * 70)
        scenario_ext_failure_isolation()
        print("-" * 70)
        scenario_archives_multi_lot()
        print("-" * 70)
        scenario_gui_ext()
        print("-" * 70)
        scenario_gui_ext_no_data_and_validation()
        print("-" * 70)
        scenario_ext_benchmark()
    finally:
        # 保留输出便于排查；这里不删目录，避免 Excel 句柄/杀软扫描导致清理报错。
        pass
    passed = sum(ok for _, ok, _ in RESULTS)
    print("=" * 74)
    print(f"合计 {len(RESULTS)} 项，通过 {passed}，失败 {len(RESULTS) - passed}")
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())
