# -*- coding: utf-8 -*-
"""
Spec 变更良率对比功能验证。

运行：python 验证_Spec变更对比.py

自动在「自检结果/_spec_tmp」生成 4 个模拟 SNP（S31 频段内最大值落在 -32 / -30 附近），
验证核心统计、Excel 工作表、校验规则、失败路径以及 GUI 调用链。
"""

from __future__ import annotations

import math
import os
import shutil
import sys
import time
import tkinter as tk
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

import pandas as pd  # noqa: E402

import snp_core_pro as core  # noqa: E402
import snp_gui_pro as gui  # noqa: E402

OUT = ROOT / "自检结果"
WORK = OUT / "_spec_tmp"
DATA = WORK / "data"
# 隔离 GUI 配置，避免测试读写用户真实配置
TEST_CONFIG = OUT / "_test_config_spec.json"
os.environ["SNP_CONFIG_PATH"] = str(TEST_CONFIG)
RESULTS: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, bool(ok), detail))
    print(f"{'PASS' if ok else 'FAIL'}  {name}" + (f"  ({detail})" if detail else ""))


def _ripple(freq: float) -> float:
    """在 3800~4200 上幅值约 ±0.25 dB，便于精确控制频段内最大值。"""
    return 0.25 * math.sin((freq - 3800.0) / 7.0)


def write_snp(path: Path, s31_base: float, seed: int) -> None:
    """写 4 端口 Touchstone：S31 按基准值 + 小波动生成，S32 固定 -10 dB。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    lines = [
        "! Spec 变更对比验证用模拟数据",
        "# MHZ S DB R 50",
    ]
    for index in range(0, 901):
        freq = 3600.0 + index
        values: list[str] = []
        for out_port in range(1, 5):
            for in_port in range(1, 5):
                if (out_port, in_port) == (3, 1):
                    value = s31_base + _ripple(freq) + 0.02 * math.sin(seed + freq)
                elif (out_port, in_port) == (3, 2):
                    value = -10.0
                elif out_port == in_port:
                    value = -18.0
                else:
                    value = -25.0 - 0.01 * ((seed + freq + out_port + in_port) % 7)
                phase = ((seed * 17 + out_port * 31 + in_port * 7 + index) % 360) - 180
                values.extend([f"{value:.4f}", f"{phase:.2f}"])
        lines.append(f"{freq:.6f} " + " ".join(values))
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def make_data() -> None:
    if WORK.exists():
        shutil.rmtree(WORK)
    DATA.mkdir(parents=True, exist_ok=True)
    # 频段内最大值（约）：-33.75 / -30.75 / -28.75 / -33.75
    write_snp(DATA / "WAFER01" / "WAFER01_site_1_1.s4p", -34.0, 1)
    write_snp(DATA / "WAFER01" / "WAFER01_site_2_1.s4p", -31.0, 2)
    write_snp(DATA / "WAFER02" / "WAFER02_site_1_1.s4p", -29.0, 3)
    write_snp(DATA / "WAFER02" / "WAFER02_site_2_1.s4p", -34.0, 4)


def settings(**overrides) -> dict:
    base = {
        "S_PARAMETERS": [(3, 1)],
        "EXTREME_MODE": "min",
        "ZERO_MAGNITUDE_DB": "-300",
        "S_PARAMETER_BANDS": {
            "S31": [("4000_4400", 4000.0, 4400.0, 1.0, -8.0, 0.0)],
        },
        "BANDS": (("4000_4400", 4000.0, 4400.0, 1.0, -8.0, 0.0),),
        "ANALYSIS_MODE": "band",
        "POINT_LIST": [],
        "POINT_OUTPUT_MODE": "separate",
        "SPEC_COMPARE_ENABLED": True,
        "SPEC_COMPARE_S_PARAM": "S31",
        "SPEC_COMPARE_START_MHZ": 3800.0,
        "SPEC_COMPARE_END_MHZ": 4200.0,
        "SPEC_COMPARE_STEP_MHZ": 10.0,
        "SPEC_COMPARE_EXTREME": "max",
        "SPEC_COMPARE_LIMIT_TYPE": "upper",
        "SPEC_COMPARE_OLD_SPEC_DB": -32.0,
        "SPEC_COMPARE_NEW_SPEC_DB": -30.0,
    }
    base.update(overrides)
    return base


def run_core(name: str, prefix: str, paths: list[str], **overrides) -> dict:
    core.apply_settings(settings(**overrides))
    core.validate_configuration()
    return core.run_analysis(paths=paths, output_dir=WORK / "out",
                             output_prefix=prefix, recursive=True)


def read_group_sheet(report: dict, sheet: str) -> pd.DataFrame:
    """把各独立文件夹输出 Excel 里的同一张表拼起来看（仅用于汇总断言）。"""
    frames = [
        pd.read_excel(item["output_path"], sheet_name=sheet)
        for item in report.get("groups", [])
        if item.get("status") == "success" and item.get("output_path")
    ]
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()


def scenario_core_upper() -> None:
    report = run_core("upper", "Spec_上限", [str(DATA)])
    check("核心：分析成功", report["status"] == "success", str(report.get("errors")))
    spec = report.get("spec_compare") or {}
    check("核心：参与判定 4 个文件", spec.get("judged") == 4, str(spec.get("judged")))
    check("核心：原 Spec 良率 50%", spec.get("old_yield_pct") == 50.0,
          str(spec.get("old_yield_pct")))
    check("核心：新 Spec 良率 75%", spec.get("new_yield_pct") == 75.0,
          str(spec.get("new_yield_pct")))
    check("核心：良率变化 +25 百分点", spec.get("delta_pp") == 25.0,
          str(spec.get("delta_pp")))
    check("核心：PASS→FAIL=0，FAIL→PASS=1",
          spec.get("to_fail") == 0 and spec.get("to_pass") == 1, str(spec))

    outputs = report.get("output_paths") or []
    check("分组：WAFER01 / WAFER02 各输出一份 Excel",
          report.get("group_count") == 2 and len(outputs) == 2,
          f"groups={report.get('group_count')} outputs={len(outputs)}")
    sheet_names = [set(pd.ExcelFile(p).sheet_names) for p in outputs]
    check("Excel：每份均包含 Spec_Compare 与 Spec_Compare_Detail",
          all({"Spec_Compare", "Spec_Compare_Detail"} <= names for names in sheet_names),
          str(sheet_names))
    for item in report["groups"]:
        frame = pd.read_excel(item["output_path"], sheet_name="Spec_Compare")
        check(f"Excel：{item['group']} 的 Spec_Compare 为 总体 + 本片号",
              list(frame["范围"]) == ["总体", Path(item["group"]).name],
              str(list(frame["范围"])))
    summary_by_wafer = {
        Path(item["group"]).name: pd.read_excel(
            item["output_path"], sheet_name="Spec_Compare"
        ).iloc[0]
        for item in report["groups"]
    }
    wafer1 = summary_by_wafer["WAFER01"]
    wafer2 = summary_by_wafer["WAFER02"]
    check("Excel：WAFER01 良率 50% → 100%",
          wafer1["参与判定数"] == 2 and wafer1["原良率_%"] == 50.0
          and wafer1["新良率_%"] == 100.0
          and wafer1["良率变化_百分点"] == 50.0, wafer1.to_dict().__str__())
    check("Excel：WAFER02 良率 50% → 50%",
          wafer2["参与判定数"] == 2 and wafer2["原良率_%"] == 50.0
          and wafer2["新良率_%"] == 50.0
          and wafer2["良率变化_百分点"] == 0.0, wafer2.to_dict().__str__())

    detail = read_group_sheet(report, "Spec_Compare_Detail")
    check("Excel：明细 4 行且不跨文件夹混杂",
          len(detail) == 4, str(len(detail)))
    row = detail[detail["源文件名"].str.contains("WAFER01_site_2_1")].iloc[0]
    check("Excel：-30.75 dB 原 FAIL 新 PASS（转PASS）",
          row["原判定"] == "FAIL" and row["新判定"] == "PASS"
          and row["变化"] == "转PASS" and row["极值方式"] == "最大值"
          and row["卡控方向"] == "上限 ≤", row.to_dict().__str__())
    row_fail = detail[detail["源文件名"].str.contains("WAFER02_site_1_1")].iloc[0]
    check("Excel：-28.75 dB 两边均 FAIL（保持FAIL）",
          row_fail["原判定"] == "FAIL" and row_fail["新判定"] == "FAIL"
          and row_fail["变化"] == "保持FAIL", row_fail.to_dict().__str__())
    row_keep = detail[detail["源文件名"].str.contains("WAFER01_site_1_1")].iloc[0]
    check("Excel：-33.75 dB 两边均 PASS（保持PASS）",
          row_keep["原判定"] == "PASS" and row_keep["新判定"] == "PASS"
          and row_keep["变化"] == "保持PASS", row_keep.to_dict().__str__())


def scenario_lower_min() -> None:
    report = run_core(
        "lower", "Spec_下限", [str(DATA / "WAFER01" / "WAFER01_site_2_1.s4p")],
        SPEC_COMPARE_EXTREME="min", SPEC_COMPARE_LIMIT_TYPE="lower",
    )
    spec = report.get("spec_compare") or {}
    # 该文件频段内最小值约 -31.25：≥ -32 原 PASS；≥ -30 新 FAIL
    check("下限+最小值：新卡控更严导致良率 100% → 0%",
          spec.get("old_yield_pct") == 100.0 and spec.get("new_yield_pct") == 0.0
          and spec.get("delta_pp") == -100.0 and spec.get("to_fail") == 1
          and spec.get("to_pass") == 0, str(spec))


def scenario_disabled() -> None:
    report = run_core("disabled", "Spec_关闭", [str(DATA)],
                      SPEC_COMPARE_ENABLED=False)
    outputs = report.get("output_paths") or []
    sheets_ok = bool(outputs) and all(
        "Spec_Compare" not in pd.ExcelFile(path).sheet_names for path in outputs
    )
    check("关闭对比：不产出 Spec 工作表且无 spec_compare 字段",
          "spec_compare" not in report and sheets_ok,
          f"outputs={len(outputs)}")


def scenario_validation() -> None:
    cases = [
        ("S 参数未启用", {"SPEC_COMPARE_S_PARAM": "S21"}),
        ("频段不能整除", {"SPEC_COMPARE_STEP_MHZ": 7.0}),
        ("极值方式非法", {"SPEC_COMPARE_EXTREME": "avg"}),
        ("卡控方向非法", {"SPEC_COMPARE_LIMIT_TYPE": "both"}),
        ("Spec 非数字", {"SPEC_COMPARE_OLD_SPEC_DB": "abc"}),
        ("起点不小于终点", {"SPEC_COMPARE_START_MHZ": 4200.0,
                            "SPEC_COMPARE_END_MHZ": 3800.0}),
    ]
    for name, override in cases:
        core.apply_settings(settings(**override))
        try:
            core.validate_configuration()
            check(f"校验：{name} 应报错", False, "未抛异常")
        except ValueError as exc:
            check(f"校验：{name} 被拦截", True, str(exc))


def scenario_probe_failure() -> None:
    # 目标 4510 MHz 高于模拟数据最大 4500 MHz → 每个文件对比取值失败
    report = run_core("probe_fail", "Spec_取值失败", [str(DATA)],
                      SPEC_COMPARE_START_MHZ=4210.0,
                      SPEC_COMPARE_END_MHZ=4510.0)
    spec = report.get("spec_compare") or {}
    check("失败路径：对比失败 4 个且判定数为 0",
          spec.get("failed") == 4 and spec.get("judged") == 0, str(spec))
    failed = read_group_sheet(report, "Failed_Files")
    reasons = failed["失败原因"].astype(str)
    check("失败路径：各文件夹 Failed_Files 标注 Spec 变更对比失败",
          reasons.str.contains("Spec 变更对比失败").sum() == 4,
          str(reasons.head(2).tolist()))


def scenario_gui() -> None:
    calls: list[tuple[str, str, str]] = []
    gui.messagebox.showinfo = lambda *a, **k: calls.append(("info", a[0], a[1]))
    gui.messagebox.showwarning = lambda *a, **k: calls.append(("warning", a[0], a[1]))
    gui.messagebox.showerror = lambda *a, **k: calls.append(("error", a[0], a[1]))

    root = tk.Tk()
    root.withdraw()
    app = gui.SnpGuiProApp(root)
    gui_out = WORK / "gui_out"
    app.output_dir = gui_out
    app._add_paths([str(DATA)])

    check("GUI：默认未勾选对比", not app.spec_compare_enabled_var.get())
    check("GUI：默认参数 3800/4200/10/max/upper/-32/-30",
          (app.spec_compare_start_var.get(), app.spec_compare_end_var.get(),
           app.spec_compare_step_var.get(), app.spec_compare_extreme_var.get(),
           app.spec_compare_limit_var.get(), app.spec_compare_old_var.get(),
           app.spec_compare_new_var.get())
          == ("3800", "4200", "10", "max", "upper", "-32", "-30"))

    # S 参数候选项随频段表变化
    app.parameter_rows = [
        row for row in app.parameter_rows if row["parameter"] != "S31"
    ]
    app._refresh_parameter_table(select_index=0)
    check("GUI：S 参数候选随频段表刷新",
          list(app.spec_compare_param_combo.cget("values")) == ["S32"]
          and app.spec_compare_param_var.get() == "S32",
          str(app.spec_compare_param_combo.cget("values")))
    app.parameter_rows = [dict(gui.DEFAULT_PARAMETER_ROWS[0])]
    app._refresh_parameter_table(select_index=0)

    # 校验失败：步进 7 不能整除
    app.spec_compare_enabled_var.set(True)
    app.spec_compare_step_var.set("7")
    app.start_processing()
    check("GUI：非法步进弹出配置校验失败且未启动",
          not app.running and calls and calls[-1][0] == "error",
          str(calls[-1:])[:120])
    app.spec_compare_step_var.set("10")

    # 正常执行 GUI 全链路
    app.start_processing()
    deadline = time.time() + 120
    while app.running and time.time() < deadline:
        root.update()
        time.sleep(0.02)
    for _ in range(30):
        root.update()
        time.sleep(0.02)

    check("GUI：处理完成", not app.running and app.last_output_dir is not None,
          app.status_var.get())
    check("GUI：状态栏显示原/新良率",
          "原 Spec 良率 50.0% → 新 Spec 良率 75.0%" in app.status_var.get(),
          app.status_var.get())
    check("GUI：页签结果显示对比结论",
          "良率变化：+25.0 百分点" in app.spec_compare_result_var.get()
          and "原 Spec -32 dB：2/4 = 50.0%" in app.spec_compare_result_var.get()
          and "新 Spec -30 dB：3/4 = 75.0%" in app.spec_compare_result_var.get(),
          app.spec_compare_result_var.get())
    info = [c for c in calls if c[0] == "info"]
    check("GUI：完成弹窗包含 Spec 对比明细",
          bool(info) and "Spec 变更良率" in info[-1][2]
          and "良率变化：+25.0 百分点" in info[-1][2],
          info[-1][2][:160] if info else "无 info 弹窗")

    outputs = sorted(gui_out.glob("SNP重测结果_*.xlsx"),
                     key=lambda p: p.stat().st_mtime)
    if outputs:
        sheets = pd.ExcelFile(outputs[-1]).sheet_names
        check("GUI：输出 Excel 含 7 张表（原 5 张 + Spec 2 张）",
              len(sheets) == 7 and "Spec_Compare" in sheets
              and "Spec_Compare_Detail" in sheets, str(sheets))
    else:
        check("GUI：输出 Excel 存在", False, "未找到输出文件")
    root.destroy()


def main() -> int:
    OUT.mkdir(parents=True, exist_ok=True)
    try:
        TEST_CONFIG.unlink()
    except OSError:
        pass
    make_data()
    print("=" * 74)
    scenario_core_upper()
    print("-" * 74)
    scenario_lower_min()
    print("-" * 74)
    scenario_disabled()
    print("-" * 74)
    scenario_validation()
    print("-" * 74)
    scenario_probe_failure()
    print("-" * 74)
    scenario_gui()
    print("=" * 74)

    failed = [name for name, ok, _ in RESULTS if not ok]
    print(f"合计 {len(RESULTS)} 项，通过 {len(RESULTS) - len(failed)}，失败 {len(failed)}")
    for name in failed:
        print("  ✗", name)
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
