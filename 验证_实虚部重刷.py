# -*- coding: utf-8 -*-
"""
实虚部（Re/Im）独立重刷模块验证。

运行：python 验证_实虚部重刷.py

覆盖：
  1. 复平面换算：DB / MA / RI 三种 Touchstone 格式 → 实部/虚部/幅度/相位
  2. 判定口径：频段内逐点管控（上下限含边界、单边留空不判、全空只输出数值）、
     多项目合并、频段无扫描点 / 不支持端口 / 非法配置的失败隔离
  3. 独立 Excel：REIM_Wafer_Summary / REIM_Summary / REIM_Detail / Failed_Files
  4. 独立入口：默认写回各自 SNP 文件夹 / 压缩包所在目录，指定输出目录统一写入；
     压缩包内按子文件夹拆组并按子文件夹命名；单组导出失败不拖垮整批
  5. GUI：实虚部 Re/Im 页签、配置表增删改与校验、独立按钮「开始实虚部重刷」、
     弹窗/日志/状态栏、配置保存与自动恢复、与正常重刷/扩展模块互不影响
"""

from __future__ import annotations

import gc
import math
import os
import shutil
import sys
import time
import tkinter as tk
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

import pandas as pd  # noqa: E402

import snp_core_pro as core  # noqa: E402
import snp_ext_pro as ext  # noqa: E402
import snp_reim_pro as reim  # noqa: E402

OUT = ROOT / "自检结果"
WORK = OUT / "_reim_tmp"
TEST_CONFIG = OUT / "_test_config_reim.json"
os.environ["SNP_CONFIG_PATH"] = str(TEST_CONFIG)

import snp_gui_pro as gui  # noqa: E402

FREQS = [float(4000 + i) for i in range(41)]  # 4000 ~ 4040 MHz，步进 1
SAMPLE = ROOT / "示例数据" / "WAFER01" / "WAFER01_site_12_7.s4p"
RESULTS: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, bool(ok), detail))
    print(f"{'PASS' if ok else 'FAIL'}  {name}" + (f"  ({detail})" if detail else ""))


def reset_config() -> None:
    for suffix in ("", ".tmp"):
        path = TEST_CONFIG.with_name(TEST_CONFIG.name + suffix)
        try:
            if path.exists():
                path.unlink()
        except OSError:
            pass


# ============================================================================
# 合成 SNP（按目标格式直接给每对数值）
# ============================================================================

def write_snp_pairs(path: Path, pairs: dict[str, list[tuple[float, float]]],
                    fmt: str = "RI", freqs: list[float] | None = None,
                    ports: int = 4) -> None:
    """
    写一个完整 N 端口 SNP。
    pairs 中的 (first, second) 已是目标格式的原始数值：
      DB → (dB, 相位_deg)；MA → (幅度, 相位_deg)；RI → (实部, 虚部)。
    未指定的端口对默认 -30 dB / 0°（RI: 0.0316, 0；MA: 0.0316, 0）。
    """
    freqs = freqs or FREQS
    defaults = {
        "DB": (-30.0, 0.0),
        "MA": (10 ** (-30.0 / 20.0), 0.0),
        "RI": (10 ** (-30.0 / 20.0), 0.0),
    }[fmt]
    lines = [
        "! 实虚部验证用合成 SNP（不含真实数据）",
        f"# MHZ S {fmt} R 50",
    ]
    for index, freq in enumerate(freqs):
        row = [f"{freq:.6f}"]
        for out_port in range(1, ports + 1):
            for in_port in range(1, ports + 1):
                key = f"S{out_port}{in_port}"
                series = pairs.get(key)
                first, second = series[index] if series is not None else defaults
                row.extend([f"{first:.10f}", f"{second:.10f}"])
        lines.append(" ".join(row))
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def pass_pairs_ri() -> dict[str, list[tuple[float, float]]]:
    """RI 格式：Re 从 0.200 线性升到 0.240（每 MHz +0.001），Im 恒为 -0.05。"""
    return {
        "S31": [(0.200 + 0.001 * i, -0.05) for i in range(len(FREQS))],
    }


def base_item(**overrides) -> dict:
    item = {
        "name": "A", "s_param": "S31",
        "start_mhz": "4005", "end_mhz": "4015",
        "re_lower": "0.20", "re_upper": "0.22",
        "im_lower": "-0.06", "im_upper": "-0.04",
    }
    item.update(overrides)
    return item


def read_sheet(path: Path | str, sheet: str) -> pd.DataFrame:
    with pd.ExcelFile(str(path)) as workbook:
        return workbook.parse(sheet)


def sheet_names(path: Path | str) -> list[str]:
    with pd.ExcelFile(str(path)) as workbook:
        return list(workbook.sheet_names)


def xlsx_under(folder: Path) -> list[Path]:
    return sorted(folder.rglob("*.xlsx"))


def _raises(func, keyword: str) -> bool:
    try:
        func()
    except ValueError as exc:
        return keyword in str(exc)
    except Exception:
        return False
    return False


# ============================================================================
# 1. 复平面换算与配置校验
# ============================================================================

def scenario_components_and_config() -> None:
    print("-" * 74)
    db, phase, real, imag = ext._pair_to_components(-6.020599913279624, 60.0, "DB")
    check("DB 格式：|S| = 10^(dB/20)，Re = |S|cosφ、Im = |S|sinφ",
          abs(real - 0.25) < 1e-6 and abs(imag - 0.4330127) < 1e-6
          and abs(db + 6.020599913279624) < 1e-9 and phase == 60.0,
          f"re={real:.6f} im={imag:.6f}")

    db, phase, real, imag = ext._pair_to_components(0.5, -90.0, "MA")
    check("MA 格式：Re = M cosφ、Im = M sinφ，dB 由幅度换算",
          abs(real) < 1e-12 and abs(imag + 0.5) < 1e-12
          and abs(db - 20 * math.log10(0.5)) < 1e-9 and phase == -90.0,
          f"re={real:.3g} im={imag:.3f} db={db:.4f}")

    db, phase, real, imag = ext._pair_to_components(0.3, -0.4, "RI")
    check("RI 格式：实部/虚部直接取原值，幅度与相位由 hypot/atan2 换算",
          real == 0.3 and imag == -0.4
          and abs(db - 20 * math.log10(0.5)) < 1e-9
          and abs(phase - math.degrees(math.atan2(-0.4, 0.3))) < 1e-9,
          f"db={db:.4f} phase={phase:.4f}")

    db0, phase0, re0, im0 = ext._pair_to_components(0.0, 123.0, "MA")
    check("MA 零幅度：实数/虚部记 0，dB 取零幅值常量，相位保留",
          re0 == 0.0 and im0 == 0.0 and db0 == core.ZERO_MAGNITUDE_DB and phase0 == 123.0)

    # 与 dB/相位解析结果互相印证
    text = SAMPLE.read_text(encoding="utf-8", errors="replace")
    ports = core.get_port_count(SAMPLE.name)
    freqs, db_by, phase_by = ext.parse_traces(text, ports, ["S31"])
    freqs2, re_by, im_by = ext.parse_traces_reim(text, ports, ["S31"])
    consistent = freqs == freqs2 and len(freqs) == len(re_by["S31"]) == len(im_by["S31"])
    if consistent:
        for i in range(0, len(freqs), 50):
            mag = 10 ** (db_by["S31"][i] / 20.0)
            rad = math.radians(phase_by["S31"][i])
            if (abs(re_by["S31"][i] - mag * math.cos(rad)) > 1e-9
                    or abs(im_by["S31"][i] - mag * math.sin(rad)) > 1e-9):
                consistent = False
                break
    check("parse_traces_reim 与 parse_traces（dB/相位）逐点自洽", consistent)

    # 配置校验
    check("normalize_reim_items：字符串下拉空项允许为空列表",
          reim.normalize_reim_items([]) == [])
    reim.apply_reim_settings({"REIM_ITEMS": []})
    check("validate：配置列表为空时明确报错",
          _raises(reim.validate_reim_configuration, "配置列表为空"))

    bad_cases = [
        ("S 参数非法", [base_item(s_param="S99")], "S11~S88"),
        ("起始频率不小于结束频率", [base_item(start_mhz="4100", end_mhz="4100")], "起始频率必须小于结束频率"),
        ("实部下限大于上限", [base_item(re_lower="0.5", re_upper="0.4")], "实部 Spec 下限不能大于上限"),
        ("虚部下限大于上限", [base_item(im_lower="0.2", im_upper="-0.2")], "虚部 Spec 下限不能大于上限"),
        ("项目名称重复", [base_item(), base_item()], "项目名称重复"),
        ("上下限非数字", [base_item(re_upper="abc")], "必须是数字"),
        ("起始频率缺失", [base_item(start_mhz="")], "不能为空"),
    ]
    all_ok = True
    for label, items, keyword in bad_cases:
        if not _raises(lambda items=items: reim.normalize_reim_items(items), keyword):
            all_ok = False
            print(f"   配置校验未按预期拦截：{label}")
    check("配置校验：S 参数/频段/实部虚部上下限/重名/非数字 全部拦截", all_ok)

    normalized = reim.normalize_reim_items([base_item(name=" X ", s_param="s31")])
    item = normalized[0]
    check("配置规范化：名称去空白、S 参数转大写、频率与限值转数字",
          item["name"] == "X" and item["s_param"] == "S31"
          and item["start_mhz"] == 4005.0 and item["end_mhz"] == 4015.0
          and item["re_lower"] == 0.20 and item["re_upper"] == 0.22
          and item["im_lower"] == -0.06 and item["im_upper"] == -0.04,
          str(item))


# ============================================================================
# 2. 判定口径（频段内逐点管控）与失败隔离
# ============================================================================

def scenario_core_judgement() -> None:
    print("-" * 74)
    base = WORK / "core"
    base.mkdir(parents=True, exist_ok=True)
    good = base / "WAFER21" / "WAFER21_site_1_1.s4p"
    write_snp_pairs(good, pass_pairs_ri(), fmt="RI")

    def run(items: list[dict], source: Path, tag: str) -> tuple[dict, Path]:
        reim.apply_reim_settings({"REIM_ITEMS": items})
        out_dir = base / f"out_{tag}"
        report = reim.run_reim_analysis(
            [str(source)], output_dir=out_dir, output_prefix=f"REIM{tag}",
        )
        return report, Path(report["output_paths"][0])

    # 2.1 项目 A 全 PASS（频段 4005~4015：Re 0.205~0.215，Im -0.05）
    report, out = run([base_item()], base / "WAFER21", "A")
    summary = read_sheet(out, "REIM_Summary")
    row = summary.iloc[0]
    check("频段内逐点管控：Re 0.205~0.215 落在 [0.20, 0.22]、Im=-0.05 落在 [-0.06, -0.04] → PASS",
          report["status"] == "success" and report["total"] == 1
          and row["REIM_A_S31_Re判定"] == "PASS"
          and row["REIM_A_S31_Im判定"] == "PASS"
          and row["总体判定"] == "PASS"
          and report["passed"] == 1 and report["judged"] == 1
          and report["yield_pct"] == 100.0,
          f"总体={row['总体判定']} re={row['REIM_A_S31_Re判定']} im={row['REIM_A_S31_Im判定']}")
    check("汇总值：Re最大=0.215、Re最小=0.205、Im最大=Im最小=-0.05",
          abs(row["REIM_A_S31_Re最大"] - 0.215) < 1e-9
          and abs(row["REIM_A_S31_Re最小"] - 0.205) < 1e-9
          and abs(row["REIM_A_S31_Im最大"] + 0.05) < 1e-9
          and abs(row["REIM_A_S31_Im最小"] + 0.05) < 1e-9,
          f"{row['REIM_A_S31_Re最大']} / {row['REIM_A_S31_Re最小']}")
    check("Summary 列：基础列 + 每项的 Re最大/Re最小/Re判定/Im最大/Im最小/Im判定",
          list(summary.columns) == [
              "源文件名", "wafer_id", "die_x", "die_y", "解析状态", "总体判定", "备注",
              "REIM_A_S31_Re最大", "REIM_A_S31_Re最小", "REIM_A_S31_Re判定",
              "REIM_A_S31_Im最大", "REIM_A_S31_Im最小", "REIM_A_S31_Im判定",
          ],
          str(list(summary.columns)))
    check("Excel 工作表：REIM_Wafer_Summary / REIM_Summary / REIM_Detail / Failed_Files",
          sheet_names(out) == [
              "REIM_Wafer_Summary", "REIM_Summary", "REIM_Detail", "Failed_Files",
          ],
          str(sheet_names(out)))
    wafer_df = read_sheet(out, "REIM_Wafer_Summary")
    check("片号统计：WAFER21 良率 100%（1/1），无 Failed_Files 行",
          len(wafer_df) == 1 and wafer_df.iloc[0]["判定PASS"] == 1
          and wafer_df.iloc[0]["良率_%"] == 100.0
          and read_sheet(out, "Failed_Files").empty,
          str(wafer_df.to_dict("records")))

    # 2.2 逐点管控：Re 上限 0.210 小于频段内最大 0.215 → FAIL（即使最小值在限内）
    report_b, out_b = run([base_item(name="B", re_upper="0.210", im_lower="", im_upper="")],
                          base / "WAFER21", "B")
    row_b = read_sheet(out_b, "REIM_Summary").iloc[0]
    check("频段内逐点管控：仅 Re 上限 0.210 时，频段内最大值 0.215 越限 → Re判定 FAIL",
          row_b["REIM_B_S31_Re判定"] == "FAIL"
          and abs(row_b["REIM_B_S31_Re最大"] - 0.215) < 1e-9,
          f"re判定={row_b['REIM_B_S31_Re判定']} re最大={row_b['REIM_B_S31_Re最大']}")
    check("仅设实部上限：虚部上下限留空 → 虚部判定留空，但虚部数值仍输出",
          pd.isna(row_b["REIM_B_S31_Im判定"]) or str(row_b["REIM_B_S31_Im判定"]) in ("", "nan")
          if True else False,
          repr(row_b["REIM_B_S31_Im判定"]))
    check("虚部不判定时：总体判定只由实部 FAIL 决定 → FAIL",
          row_b["总体判定"] == "FAIL")

    # 2.3 下限单独生效：Im 下限 -0.04（实际 -0.05 < -0.04）→ FAIL；Re 空 → 不判
    report_c, out_c = run([base_item(name="C", re_lower="", re_upper="",
                                     im_lower="-0.04", im_upper="")],
                          base / "WAFER21", "C2")
    row_c = read_sheet(out_c, "REIM_Summary").iloc[0]
    re_c = row_c["REIM_C_S31_Re判定"]
    check("仅设虚部下限 -0.04：实际 Im=-0.05 越下限 → 虚部 FAIL；实部留空不判",
          row_c["REIM_C_S31_Im判定"] == "FAIL"
          and (pd.isna(re_c) or str(re_c) in ("", "nan"))
          and row_c["总体判定"] == "FAIL",
          f"re={re_c!r} im={row_c['REIM_C_S31_Im判定']}")

    # 2.4 上下限全空：只输出数值，不做判定
    report_d, out_d = run([base_item(name="D", re_lower="", re_upper="",
                                     im_lower="", im_upper="")],
                          base / "WAFER21", "D")
    row_d = read_sheet(out_d, "REIM_Summary").iloc[0]
    wafer_d = read_sheet(out_d, "REIM_Wafer_Summary").iloc[0]
    check("上下限全空：只输出 Re/Im 最大最小，不产生 PASS/FAIL，良率留空",
          (pd.isna(row_d["总体判定"]) or str(row_d["总体判定"]) in ("", "nan"))
          and abs(row_d["REIM_D_S31_Re最大"] - 0.215) < 1e-9
          and report_d["judged"] == 0 and report_d["yield_pct"] is None
          and (pd.isna(wafer_d["良率_%"]) or wafer_d["判定PASS"] == 0),
          f"判定={row_d['总体判定']!r} judged={report_d['judged']} yp={report_d['yield_pct']}")

    # 2.5 多项目：一个 PASS 一个 FAIL → 总体 FAIL；频段外点不影响判定
    spike = base / "spike" / "WAFER22_site_1_1.s4p"
    spike_pairs = [(0.21, -0.05) for _ in FREQS]
    spike_pairs[30] = (0.95, -0.05)  # 4030 MHz，在频段 4005~4015 之外
    write_snp_pairs(spike, {"S31": spike_pairs}, fmt="RI")
    report_e, out_e = run([
        base_item(name="A"),
        base_item(name="B", re_upper="0.208", im_lower="", im_upper=""),
    ], base / "spike", "E")
    row_e = read_sheet(out_e, "REIM_Summary").iloc[0]
    detail_e = read_sheet(out_e, "REIM_Detail")
    check("多项目：A PASS、B FAIL → 各项目判定独立记录，文件总体 FAIL",
          row_e["REIM_A_S31_Re判定"] == "PASS"
          and row_e["REIM_B_S31_Re判定"] == "FAIL"
          and row_e["总体判定"] == "FAIL"
          and report_e["passed"] == 0 and report_e["judged"] == 1,
          f"A={row_e['REIM_A_S31_Re判定']} B={row_e['REIM_B_S31_Re判定']} 总={row_e['总体判定']}")
    check("频段外（4030 MHz 的 0.95）不参与 4005~4015 判定：A 仍 PASS，明细只含频段内 11 点",
          row_e["REIM_A_S31_Re判定"] == "PASS"
          and len(detail_e) == 22
          and set(detail_e["项目"]) == {"A", "B"}
          and detail_e["频率_MHz"].min() == 4005.0
          and detail_e["频率_MHz"].max() == 4015.0
          and abs(detail_e[detail_e["项目"] == "A"]["实部"].max() - 0.21) < 1e-9,
          f"rows={len(detail_e)} f=[{detail_e['频率_MHz'].min()},{detail_e['频率_MHz'].max()}]")

    # 2.6 明细表列与逐点判定
    detail_cols = list(detail_e.columns)
    check("明细表列：频率/实部/虚部/幅度/幅度_dB/相位/逐点判定 齐全",
          detail_cols == [
              "源文件名", "wafer_id", "die_x", "die_y", "项目", "S参数",
              "频率_MHz", "实部", "虚部", "幅度", "幅度_dB", "相位_deg",
              "实部判定", "虚部判定",
          ], str(detail_cols))
    first = detail_e[detail_e["项目"] == "A"].iloc[0]
    expect_mag = math.hypot(0.21, -0.05)
    check("明细数值自洽：幅度=hypot(Re,Im)、幅度_dB=20log10(幅度)、相位=atan2(Im,Re)",
          abs(first["幅度"] - expect_mag) < 1e-9
          and abs(first["幅度_dB"] - 20 * math.log10(expect_mag)) < 1e-6
          and abs(first["相位_deg"] - math.degrees(math.atan2(-0.05, 0.21))) < 1e-6
          and first["实部判定"] == "PASS" and first["虚部判定"] == "PASS",
          f"f={first['频率_MHz']} mag={first['幅度']:.6f}")

    # 2.7 失败隔离：S88 端口越界 + 频段无扫描点
    report_f, out_f = run([
        base_item(name="A"),
        base_item(name="D", s_param="S88", re_lower="", re_upper="",
                  im_lower="", im_upper=""),
        base_item(name="E", start_mhz="4100", end_mhz="4200"),
    ], base / "WAFER21", "F")
    row_f = read_sheet(out_f, "REIM_Summary").iloc[0]
    failed_f = read_sheet(out_f, "Failed_Files")
    reasons = " | ".join(failed_f["失败原因"].astype(str).tolist())
    check("失败隔离：S88 端口越界与频段无扫描点各记一条失败，不拖垮可计算项目 A",
          report_f["status"] == "success" and len(failed_f) == 2
          and set(failed_f["模块"]) == {"实虚部"}
          and "S88" in reasons and "没有扫描点" in reasons
          and row_f["REIM_A_S31_Re判定"] == "PASS",
          reasons[:160])
    check("失败项目判定：设了限值的 E 判 FAIL → 总体 FAIL；无数值项 D 判定留空",
          row_f["REIM_E_S31_Re判定"] == "FAIL"
          and "REIM_D_S88_Re判定" in row_f.index
          and (pd.isna(row_f["REIM_D_S88_Re判定"])
               or str(row_f["REIM_D_S88_Re判定"]) in ("", "nan"))
          and row_f["总体判定"] == "FAIL"
          and row_f["解析状态"] == "成功",
          f"E={row_f['REIM_E_S31_Re判定']} D={row_f.get('REIM_D_S88_Re判定')!r} 总={row_f['总体判定']}")

    # 2.8 三种 Touchstone 数据格式（DB / MA）
    db_file = base / "fmt_db" / "WAFER23_site_1_1.s4p"
    write_snp_pairs(db_file, {"S31": [(-6.020599913279624, 60.0)] * len(FREQS)}, fmt="DB")
    report_db, out_db = run([base_item(name="DB", start_mhz="4000", end_mhz="4040",
                                       re_lower="0.2499", re_upper="0.2501",
                                       im_lower="0.4330", im_upper="0.4331")],
                            base / "fmt_db", "DB")
    row_db = read_sheet(out_db, "REIM_Summary").iloc[0]
    check("DB 格式（-6.0206 dB / 60°）→ Re≈0.25、Im≈0.433，按实虚部限值判 PASS",
          abs(row_db["REIM_DB_S31_Re最大"] - 0.25) < 1e-4
          and abs(row_db["REIM_DB_S31_Im最大"] - 0.4330127) < 1e-4
          and row_db["REIM_DB_S31_Re判定"] == "PASS"
          and row_db["REIM_DB_S31_Im判定"] == "PASS",
          f"re={row_db['REIM_DB_S31_Re最大']:.6f} im={row_db['REIM_DB_S31_Im最大']:.6f}")

    ma_file = base / "fmt_ma" / "WAFER24_site_1_1.s4p"
    write_snp_pairs(ma_file, {"S31": [(0.5, -90.0)] * len(FREQS)}, fmt="MA")
    report_ma, out_ma = run([base_item(name="MA", start_mhz="4000", end_mhz="4040",
                                       re_lower="-1e-6", re_upper="1e-6",
                                       im_lower="-0.6", im_upper="-0.4")],
                            base / "fmt_ma", "MA")
    row_ma = read_sheet(out_ma, "REIM_Summary").iloc[0]
    check("MA 格式（0.5 / -90°）→ Re≈0、Im≈-0.5，按实虚部限值判 PASS",
          abs(row_ma["REIM_MA_S31_Re最大"]) < 1e-6
          and abs(row_ma["REIM_MA_S31_Im最大"] + 0.5) < 1e-6
          and row_ma["REIM_MA_S31_Re判定"] == "PASS"
          and row_ma["REIM_MA_S31_Im判定"] == "PASS",
          f"re={row_ma['REIM_MA_S31_Re最大']:.2e} im={row_ma['REIM_MA_S31_Im最大']:.6f}")


# ============================================================================
# 3. 独立入口：默认输出 / 压缩包子目录 / 指定输出路径 / 失败隔离
# ============================================================================

def scenario_run_and_outputs() -> None:
    print("-" * 74)
    base = WORK / "run"
    src = base / "src"
    folder_a = src / "LOT1" / "WAFER31" / "01"
    folder_b = src / "LOT1" / "WAFER31" / "02"
    for name in ("WAFER31_site_1_1.s4p", "WAFER31_site_2_2.s4p"):
        write_snp_pairs(folder_a / name, pass_pairs_ri(), fmt="RI")
    write_snp_pairs(folder_b / "WAFER31_site_3_3.s4p", pass_pairs_ri(), fmt="RI")

    zip_path = base / "LOT_MIX.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.write(folder_a / "WAFER31_site_1_1.s4p", "SNP/LOTZ/3/WAFER31_site_1_1.s4p")
        zf.write(folder_a / "WAFER31_site_2_2.s4p", "SNP/LOTZ/4/WAFER31_site_2_2.s4p")
        zf.write(folder_b / "WAFER31_site_3_3.s4p", "SNP/LOTZ/4/WAFER31_site_3_3.s4p")

    reim.apply_reim_settings({"REIM_ITEMS": [base_item()]})
    report = reim.run_reim_analysis([str(src), str(zip_path)])

    groups = report.get("groups") or []
    outputs = [Path(p) for p in report.get("output_paths") or []]
    check("混合数据源：文件夹 2 组 + 压缩包内 2 个子文件夹 = 4 组独立输出",
          report["status"] == "success" and report["group_count"] == 4
          and report["succeeded_groups"] == 4 and len(outputs) == 4
          and report["total"] == 6 and report["success"] == 6
          and report["passed"] == 6 and report["yield_pct"] == 100.0,
          f"groups={report['group_count']} outputs={len(outputs)} total={report['total']}")

    folder_outputs = [p for p in outputs if p.parent in (folder_a, folder_b)]
    zip_outputs = sorted(p for p in outputs if p.parent == base)
    check("文件夹组默认写回各自 SNP 文件夹，文件名带文件夹名（01 / 02）",
          len(folder_outputs) == 2
          and any(p.parent == folder_a and "_01_" in p.name for p in folder_outputs)
          and any(p.parent == folder_b and "_02_" in p.name for p in folder_outputs),
          str([f"{p.parent.name}/{p.name}" for p in folder_outputs]))
    check("压缩包子文件夹默认写回压缩包所在目录，文件名取子文件夹名（3 / 4）",
          len(zip_outputs) == 2
          and all(p.name.startswith("实虚部重测结果_") for p in zip_outputs)
          and any("_3_" in p.name for p in zip_outputs)
          and any("_4_" in p.name for p in zip_outputs)
          and not any("LOT_MIX" in p.name for p in zip_outputs),
          str([p.name for p in zip_outputs]))
    if len(zip_outputs) == 2:
        out3 = next(p for p in zip_outputs if "_3_" in p.name)
        out4 = next(p for p in zip_outputs if "_4_" in p.name)
        s3 = read_sheet(out3, "REIM_Summary")
        s4 = read_sheet(out4, "REIM_Summary")
        check("压缩包内子文件夹互不混入：3 号 1 个文件、4 号 2 个文件，均来自包内路径",
              len(s3) == 1 and len(s4) == 2
              and s3["源文件名"].str.contains("LOT_MIX.zip/SNP/LOTZ/3/").all()
              and s4["源文件名"].str.contains("LOT_MIX.zip/SNP/LOTZ/4/").all()
              and (s3["总体判定"] == "PASS").all() and (s4["总体判定"] == "PASS").all(),
              f"3={len(s3)} 4={len(s4)}")
        check("压缩包子组 Excel 工作表为 REIM 独立表",
              sheet_names(out3) == [
                  "REIM_Wafer_Summary", "REIM_Summary", "REIM_Detail", "Failed_Files",
              ], str(sheet_names(out3)))

    # 指定统一输出目录 + 自定义前缀
    custom = base / "统一输出"
    report2 = reim.run_reim_analysis(
        [str(zip_path)], output_dir=custom, output_prefix="我的实虚部",
    )
    outs2 = [Path(p) for p in report2["output_paths"]]
    check("指定输出目录：多组统一写入并带组标识，不写到压缩包目录",
          report2["status"] == "success" and len(outs2) == 2
          and all(p.parent == custom for p in outs2)
          and any(p.name.startswith("我的实虚部_3_") for p in outs2)
          and any(p.name.startswith("我的实虚部_4_") for p in outs2)
          and len(list(base.glob("我的实虚部_*.xlsx"))) == 0,
          str([p.name for p in outs2]))

    # 单组导出失败不拖垮其他组
    fail_src = base / "fail_src"
    fa = fail_src / "LOT2" / "WAFER32" / "01"
    fb = fail_src / "LOT2" / "WAFER32" / "02"
    write_snp_pairs(fa / "WAFER32_site_1_1.s4p", pass_pairs_ri(), fmt="RI")
    write_snp_pairs(fb / "WAFER32_site_2_2.s4p", pass_pairs_ri(), fmt="RI")
    real_export = reim.export_reim_excel

    def flaky_export(results, details, failures, output_path, plan):
        if Path(output_path).parent.name == "02":
            raise PermissionError("模拟 Excel 被其他程序占用")
        return real_export(results, details, failures, output_path, plan)

    reim.export_reim_excel = flaky_export
    try:
        report3 = reim.run_reim_analysis([str(fail_src)])
    finally:
        reim.export_reim_excel = real_export
    failed_groups = [g for g in report3["groups"] if g["status"] != "success"]
    check("单组 Excel 写入失败不拖垮整批：其余组成功、失败组记入报告",
          report3["status"] == "success" and report3["succeeded_groups"] == 1
          and report3["failed_groups"] == 1 and len(failed_groups) == 1
          and "Excel 写入失败" in " ".join(failed_groups[0].get("errors", []))
          and len(xlsx_under(fa)) == 1 and len(xlsx_under(fb)) == 0,
          f"ok={report3['succeeded_groups']} fail={report3['failed_groups']}")

    # 无数据
    empty = base / "empty"
    empty.mkdir(parents=True, exist_ok=True)
    report4 = reim.run_reim_analysis([str(empty)])
    check("空数据源：status=no_data，不生成 Excel",
          report4["status"] == "no_data" and report4["group_count"] == 0
          and not xlsx_under(empty)
          and any("没有找到" in e for e in report4["errors"]),
          str(report4["errors"]))


# ============================================================================
# 4. GUI 全链路
# ============================================================================

def collect_texts(widget) -> list[str]:
    texts: list[str] = []
    try:
        value = widget.cget("text")
        if value:
            texts.append(str(value))
    except Exception:
        pass
    try:
        for child in widget.winfo_children():
            texts.extend(collect_texts(child))
    except Exception:
        pass
    return texts


def scenario_gui() -> None:
    print("-" * 74)
    reset_config()
    base = WORK / "gui"
    zip_path = base / "GUILOT.zip"
    data_ok = base / "_stage" / "WAFER41_site_1_1.s4p"
    write_snp_pairs(data_ok, pass_pairs_ri(), fmt="RI")
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.write(data_ok, "SNP/LOTZ/3/WAFER41_site_1_1.s4p")
        zf.write(data_ok, "SNP/LOTZ/3/WAFER41_site_2_2.s4p")
        zf.write(data_ok, "SNP/LOTZ/4/WAFER41_site_1_1.s4p")

    calls: list[tuple[str, str, str]] = []
    orig_info = gui.messagebox.showinfo
    orig_warn = gui.messagebox.showwarning
    orig_err = gui.messagebox.showerror
    gui.messagebox.showinfo = lambda *a, **k: calls.append(("info", str(a[0]), str(a[1])))
    gui.messagebox.showwarning = lambda *a, **k: calls.append(("warning", str(a[0]), str(a[1])))
    gui.messagebox.showerror = lambda *a, **k: calls.append(("error", str(a[0]), str(a[1])))

    root = tk.Tk()
    root.withdraw()
    app = gui.SnpGuiProApp(root)
    try:
        tabs = [app.config_notebook.tab(i, "text").strip()
                for i in range(len(app.config_notebook.tabs()))]
        check("GUI 配置 Notebook 新增「实虚部 Re/Im」独立页签",
              "实虚部 Re/Im" in tabs, str(tabs))
        check("实虚部页签默认 1 行配置、默认前缀「实虚部重测结果」",
              len(app.reim_tree.get_children()) == 1
              and app.reim_rows[0]["name"] == "REIM1"
              and app.reim_prefix_var.get() == "实虚部重测结果"
              and hasattr(app, "reim_start_button")
              and hasattr(app, "reim_tree"),
              f"rows={len(app.reim_tree.get_children())}")
        check("实虚部控件纳入运行中禁用列表",
              all(any(item[0] is widget for item in app.controls_to_disable
                      if isinstance(item, tuple))
                  for widget in (app.reim_tree, app.reim_start_button)))
        joined = " ".join(collect_texts(root))
        check("界面说明包含复平面原理与逐点管控口径",
              "S = Re + j·Im" in joined and "频段内逐点管控" in joined
              and "RI 格式直接取实部/虚部" in joined, "")
        check("界面包含独立按钮与输出说明",
              "开始实虚部重刷" in joined and "REIM_* 工作表" in joined)

        # 配置表增删改
        app.reim_editor_vars["name"].set("R2")
        app.reim_editor_vars["s_param"].set("s31")
        for key, value in (("start_mhz", "4000"), ("end_mhz", "4100"),
                           ("re_lower", "0.2"), ("re_upper", "0.22"),
                           ("im_lower", "-0.06"), ("im_upper", "-0.04")):
            app.reim_editor_vars[key].set(value)
        app.add_reim_row()
        check("GUI 实虚部添加配置行（S 参数转大写、限值照填）",
              len(app.reim_rows) == 2 and app.reim_rows[-1]["s_param"] == "S31"
              and app.reim_rows[-1]["re_upper"] == "0.22"
              and len(app.reim_tree.get_children()) == 2,
              str(app.reim_rows[-1]))
        app.reim_editor_vars["re_upper"].set("0.215")
        app.reim_tree.selection_set(app.reim_tree.get_children()[-1])
        app.update_reim_row()
        check("GUI 实虚部更新选中行（实部上限 0.22→0.215）",
              len(app.reim_rows) == 2 and app.reim_rows[-1]["re_upper"] == "0.215")

        # 非法输入拦截
        before = len(calls)
        app.reim_editor_vars["name"].set("bad")
        app.reim_editor_vars["s_param"].set("S99")
        app.add_reim_row()
        check("GUI 实虚部非法 S 参数被拦截并提示",
              len(app.reim_rows) == 2 and len(calls) == before + 1
              and calls[-1][0] == "warning",
              calls[-1][1] if calls else "")
        before = len(calls)
        app.reim_editor_vars["name"].set("bad2")
        app.reim_editor_vars["s_param"].set("S31")
        app.reim_editor_vars["re_lower"].set("0.5")
        app.reim_editor_vars["re_upper"].set("0.4")
        app.add_reim_row()
        check("GUI 实虚部实部下限大于上限被拦截并提示",
              len(app.reim_rows) == 2 and len(calls) == before + 1
              and calls[-1][0] == "warning"
              and "下限不能大于上限" in calls[-1][2],
              calls[-1][2] if calls else "")
        app.reim_tree.selection_set(app.reim_tree.get_children()[-1])
        app.delete_reim_row()
        check("GUI 实虚部删除选中行", len(app.reim_rows) == 1)

        # 最终配置：单项目 A
        app.reim_rows = [base_item()]
        app._refresh_reim_table(0)
        app._add_paths([str(zip_path)])
        app.output_path_var.set("")
        app.output_dir = None

        # 指定重刷勾选时拦截
        app.selective_enabled_var.set(True)
        calls.clear()
        app.start_reim_processing()
        check("勾选指定批号/片号重刷时，实虚部重刷给出提示并中止",
              len(calls) == 1 and calls[-1][0] == "warning"
              and "仅用于「开始处理」" in calls[-1][1],
              str(calls[-1][:2]) if calls else "")
        app.selective_enabled_var.set(False)

        # 正常跑通
        calls.clear()
        app.start_reim_processing()
        deadline = time.time() + 120
        while app.running and time.time() < deadline:
            root.update()
            time.sleep(0.02)
        for _ in range(30):
            root.update()
            time.sleep(0.02)
        infos = [c for c in calls if c[0] == "info"]
        warns = [c for c in calls if c[0] == "warning"]
        check("GUI 实虚部重刷完成并弹出成功提示（含判定良率与输出位置）",
              not app.running and len(infos) == 1 and not warns
              and "实虚部重刷完成" in infos[0][1]
              and "PASS 3/3 = 100.0%" in infos[0][2]
              and "实虚部重测结果_3_" in infos[0][2]
              and "实虚部重测结果_4_" in infos[0][2],
              infos[0][1] if infos else str(calls))
        out3 = list(base.glob("实虚部重测结果_3_*.xlsx"))
        out4 = list(base.glob("实虚部重测结果_4_*.xlsx"))
        check("GUI 实虚部输出写回压缩包所在目录并按子文件夹命名（3 / 4 各 1 份）",
              len(out3) == 1 and len(out4) == 1,
              f"3={len(out3)} 4={len(out4)}")
        check("GUI 实虚部结果工作表为 REIM 独立表，且未产出正常/扩展 Excel",
              bool(out3) and sheet_names(out3[0]) == [
                  "REIM_Wafer_Summary", "REIM_Summary", "REIM_Detail", "Failed_Files",
              ]
              and not list(base.glob("SNP重测结果_*.xlsx"))
              and not list(base.glob("扩展重测结果_*.xlsx")),
              str([p.name for p in base.glob("*.xlsx")]))
        log_text = app.log_text.get("1.0", "end")
        check("GUI 状态栏/日志体现实虚部重刷过程与结果",
              "完成（实虚部）" in app.status_var.get()
              and "实虚部良率 100.0%" in app.status_var.get()
              and "开始实虚部（Re/Im）重刷" in log_text
              and "频段内逐点管控" in log_text
              and "实虚部 Excel 已生成" in log_text,
              app.status_var.get())
        check("GUI 打开输出目录指向压缩包所在目录",
              app.last_output_dir is not None
              and app.last_output_dir.resolve() == base.resolve()
              and str(app.open_dir_button.cget("state")) == "normal",
              str(app.last_output_dir))
        if out3:
            g3 = read_sheet(out3[0], "REIM_Summary")
            g4 = read_sheet(out4[0], "REIM_Summary")
            check("GUI 结果内容正确：3 号 2 个文件 PASS、4 号 1 个文件 PASS",
                  len(g3) == 2 and len(g4) == 1
                  and (g3["总体判定"] == "PASS").all()
                  and (g4["总体判定"] == "PASS").all(),
                  f"3={len(g3)} 4={len(g4)}")

        # 空配置校验
        app.reim_rows = []
        app._refresh_reim_table(0)
        calls.clear()
        app.start_reim_processing()
        errs = [c for c in calls if c[0] == "error"]
        check("GUI 实虚部配置列表为空时给出校验错误",
              bool(errs) and "配置列表为空" in errs[-1][2],
              errs[-1][2] if errs else str(calls))

        # 无数据源 / 空目录
        app.clear_sources()
        calls.clear()
        app.start_reim_processing()
        check("GUI 无数据源点实虚部重刷给出提示",
              len(calls) == 1 and calls[-1][0] == "warning"
              and "无数据源" in calls[-1][1],
              str(calls[-1][:2]) if calls else "")
        empty_dir = WORK / "gui_empty"
        empty_dir.mkdir(parents=True, exist_ok=True)
        app._add_paths([str(empty_dir)])
        app.reim_rows = [base_item()]
        app._refresh_reim_table(0)
        calls.clear()
        app.start_reim_processing()
        deadline = time.time() + 30
        while app.running and time.time() < deadline:
            root.update()
            time.sleep(0.02)
        for _ in range(15):
            root.update()
            time.sleep(0.02)
        warns = [c for c in calls if c[0] == "warning"]
        check("GUI 实虚部面对空目录给出无数据提示（不崩溃）",
              not app.running and bool(warns)
              and "没有找到" in warns[-1][1],
              warns[-1][1] if warns else str(calls))

        # 配置保存与恢复
        app.reim_rows = [base_item(name="保存项", re_upper="0.215")]
        app._refresh_reim_table(0)
        app.reim_prefix_var.set("我的实虚部")
        calls.clear()
        app.save_config_clicked()
        check("保存配置写出 reim_rows / reim_prefix",
              TEST_CONFIG.is_file() and calls and calls[-1][0] == "info")
    finally:
        try:
            root.destroy()
        except Exception:
            pass

    root2 = tk.Tk()
    root2.withdraw()
    app2 = gui.SnpGuiProApp(root2)
    try:
        check("重新打开自动恢复实虚部配置与前缀",
              len(app2.reim_rows) == 1
              and app2.reim_rows[0]["name"] == "保存项"
              and app2.reim_rows[0]["re_upper"] == "0.215"
              and len(app2.reim_tree.get_children()) == 1
              and app2.reim_prefix_var.get() == "我的实虚部",
              str(app2.reim_rows[:1]))
    finally:
        try:
            root2.destroy()
        except Exception:
            pass
        gui.messagebox.showinfo = orig_info
        gui.messagebox.showwarning = orig_warn
        gui.messagebox.showerror = orig_err


def remove_work() -> None:
    gc.collect()
    for _ in range(15):
        try:
            if WORK.exists():
                shutil.rmtree(WORK)
            return
        except OSError:
            time.sleep(0.2)


def main() -> int:
    OUT.mkdir(parents=True, exist_ok=True)
    reset_config()
    remove_work()
    WORK.mkdir(parents=True, exist_ok=True)
    try:
        scenario_components_and_config()
        scenario_core_judgement()
        scenario_run_and_outputs()
        scenario_gui()
    finally:
        reset_config()
    passed = sum(ok for _, ok, _ in RESULTS)
    print("=" * 74)
    print(f"合计 {len(RESULTS)} 项，通过 {passed}，失败 {len(RESULTS) - passed}")
    for name, ok, _ in RESULTS:
        if not ok:
            print("  ✗", name)
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())
