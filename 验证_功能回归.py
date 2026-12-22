# -*- coding: utf-8 -*-
"""
功能回归自检：核心层场景矩阵 + 真实 GUI 调用链。

运行：python 验证_功能回归.py
依赖示例数据（先跑 make_mock_snp.py 即可重新生成）。
结果 Excel 输出到「自检结果」目录，不写入其他位置。
"""

from __future__ import annotations

import os
import shutil
import sys
import time
import tkinter as tk
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

import snp_core_pro as core  # noqa: E402
import snp_gui_pro as gui  # noqa: E402

DATA = ROOT / "示例数据"
ABNORMAL = ROOT / "示例数据_异常"
OUT = ROOT / "自检结果"
# 隔离 GUI 配置，避免读到用户真实配置或把测试配置写进用户目录
TEST_CONFIG = OUT / "_test_config_functional.json"
os.environ["SNP_CONFIG_PATH"] = str(TEST_CONFIG)

RESULTS: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, bool(ok), detail))
    print(f"{'PASS' if ok else 'FAIL'}  {name}" + (f"  ({detail})" if detail else ""))


def settings(mode: str = "both",
             points: list[dict] | None = None) -> dict:
    """与界面默认值一致的配置：S31/S32 各一段带内 Spec，两个频点。"""
    return {
        "S_PARAMETERS": [(3, 1), (3, 2)],
        "EXTREME_MODE": "min",
        "ZERO_MAGNITUDE_DB": "-300",
        "S_PARAMETER_BANDS": {
            "S31": [("4000_4400", 4000.0, 4400.0, 1.0, -8.0, 0.0)],
            "S32": [("3700_3900", 3700.0, 3900.0, 1.0, -8.0, 0.0)],
        },
        "BANDS": (("4000_4400", 4000.0, 4400.0, 1.0, -8.0, 0.0),),
        "ANALYSIS_MODE": mode,
        "POINT_LIST": points if points is not None else [
            {"name": "F1", "freq_mhz": 4000.0, "s_params": "S31",
             "spec_lower": -8.0, "spec_upper": 0.0},
            {"name": "F2", "freq_mhz": 3800.0, "s_params": "S32",
             "spec_lower": -8.0, "spec_upper": 0.0},
        ],
        "POINT_OUTPUT_MODE": "separate",
    }


def run(paths: list[str], label: str) -> dict:
    core.apply_settings(settings())
    core.validate_configuration()
    return core.run_analysis(paths=paths, output_dir=OUT,
                             output_prefix=label, recursive=True)


def scenario_single_files() -> None:
    """回归重点：直接选中零散 SNP 文件（旧版直接报「不支持的输入类型」）。"""
    single = DATA / "WAFER01" / "WAFER01_site_12_7.s4p"
    report = run([str(single)], "A_单文件")
    check("单个 SNP 文件可运行", report["status"] == "success"
          and report["total"] == 1, str(report.get("errors")))
    check("单文件产出 Excel", bool(report.get("output_path")))

    report_multi = run([
        str(single),
        str(DATA / "WAFER02" / "WAFER02_site_13_7.s4p"),
        str(DATA / "WAFER05" / "WAFER05_site_30_5.s4p"),
    ], "A_多文件")
    check("多选 SNP 文件可运行", report_multi["status"] == "success"
          and report_multi["total"] == 3, f"total={report_multi.get('total')}")

    mixed = run([str(single), str(DATA / "WAFER02")], "A_混合去重")
    check("文件 + 文件夹混合且去重", mixed["status"] == "success"
          and mixed["total"] == 3, f"total={mixed.get('total')}")


def scenario_folder_and_archives() -> None:
    report = run([str(DATA)], "B_文件夹")
    check("文件夹加载成功", report["status"] == "success", str(report.get("errors")))
    check("识别到 6 个样例文件", report["total"] == 6, f"total={report['total']}")
    check("6 个文件全部解析成功", report["success"] == 6, f"success={report['success']}")

    zip_path = OUT / "mock_pack.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in DATA.rglob("*.s*p"):
            zf.write(f, f.relative_to(DATA).as_posix())
    report_zip = run([str(zip_path)], "B_zip")
    check("zip 免解压读取成功", report_zip["status"] == "success"
          and report_zip["total"] == 6, f"total={report_zip.get('total')}")

    cn_zip = OUT / "中文包_测试.zip"
    with zipfile.ZipFile(cn_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.write(DATA / "WAFER05" / "WAFER05_site_30_5.s4p", "片号五/WAFER05_site_30_5.s4p")
    report_cn = run([str(cn_zip)], "B_中文zip")
    check("中文路径压缩包可读", report_cn["status"] == "success"
          and report_cn["total"] == 1, str(report_cn.get("errors")))


def scenario_judgement() -> None:
    passed = run([str(DATA / "WAFER01")], "C_合格片")
    check("合格片良率 100%", passed["yield_pct"] == 100.0,
          f"yield={passed.get('yield_pct')}")

    bad = run([str(DATA / "WAFER02")], "C_混良率片")
    check("混良率片良率 50%", bad["yield_pct"] == 50.0,
          f"yield={bad.get('yield_pct')}")

    corrupt = run([str(ABNORMAL / "WAFER03")], "D_损坏文件")
    check("损坏文件记为失败", corrupt["status"] == "success"
          and corrupt["success"] == 0 and corrupt["failed"] >= 1,
          f"success={corrupt.get('success')} failed={corrupt.get('failed')}")

    nocoord = run([str(ABNORMAL / "WAFER04")], "D_缺坐标")
    check("缺 die 坐标记为失败", nocoord["success"] == 0 and nocoord["failed"] >= 1)

    s2p = run([str(ABNORMAL / "WAFER06")], "D_双端口")
    check("双端口文件报端口越界", s2p["success"] == 0 and s2p["failed"] >= 1)

    gb = run([str(DATA / "WAFER05")], "D_GB18030")
    check("GB18030 文件可解析", gb["success"] == 1, str(gb.get("errors")))


def scenario_probe_modes() -> None:
    """Point Probe 只支持精确匹配：网格外目标频点直接失败，网格内命中为「精确」。"""
    import pandas as pd
    off_grid = [{"name": "PX", "freq_mhz": 4000.25, "s_params": "S31",
                 "spec_lower": -8.0, "spec_upper": 0.0}]
    core.apply_settings(settings(mode="point", points=off_grid))
    core.validate_configuration()
    report = core.run_analysis(
        paths=[str(DATA / "WAFER01" / "WAFER01_site_12_7.s4p")],
        output_dir=OUT, output_prefix="E_off_grid",
    )
    frame = pd.read_excel(report["output_path"], sheet_name="Point_Probe")
    label = str(frame.iloc[0]["取值方式"])
    check("频点非网格目标值不再最近邻/插值，直接记失败",
          label == "失败" and report["failed"] >= 1,
          f"取值方式={label}，值 {frame.iloc[0]['sample_value_dB']}")

    on_grid = [{"name": "FY", "freq_mhz": 4000.0, "s_params": "S31",
                "spec_lower": -8.0, "spec_upper": 0.0}]
    core.apply_settings(settings(mode="point", points=on_grid))
    core.validate_configuration()
    report_ok = core.run_analysis(
        paths=[str(DATA / "WAFER01" / "WAFER01_site_12_7.s4p")],
        output_dir=OUT, output_prefix="E_on_grid",
    )
    frame_ok = pd.read_excel(report_ok["output_path"], sheet_name="Point_Probe")
    check("频点精确命中时取值方式为「精确」",
          str(frame_ok.iloc[0]["取值方式"]) == "精确"
          and abs(float(frame_ok.iloc[0]["实际频率_MHz"]) - 4000.0) < 1e-9,
          f"取值方式={frame_ok.iloc[0]['取值方式']} freq={frame_ok.iloc[0]['实际频率_MHz']}")


def scenario_excel_layout() -> None:
    import pandas as pd
    # 根目录下 3 个片号文件夹各自独立输出一份 Excel（统一写到 OUT 便于检查）。
    report = run([str(DATA)], "F_Excel")
    outputs = report.get("output_paths") or []
    check("自动识别 3 个 SNP 文件夹并各输出一份 Excel",
          report["status"] == "success" and report.get("group_count") == 3
          and len(outputs) == 3,
          f"groups={report.get('group_count')} outputs={len(outputs)}")
    first_path = outputs[0]
    sheets = pd.ExcelFile(first_path).sheet_names
    check("每组 Excel 含 5 张表", sheets == ["Wafer_Summary", "Summary",
                                            "Detail_Sampled", "Point_Probe", "Failed_Files"],
          str(sheets))
    summary = pd.read_excel(first_path, sheet_name="Summary")
    check("Summary 同时含频段列与频点列",
          "4000_4400_S31_min" in summary.columns and "F1_S31" in summary.columns)
    probe = pd.read_excel(first_path, sheet_name="Point_Probe")
    check("Point_Probe 含取值方式/来源/判定",
          {"取值方式", "插值来源", "判定"} <= set(probe.columns))
    wafer = pd.read_excel(first_path, sheet_name="Wafer_Summary")
    check("Wafer_Summary 有良率列", "良率_%" in wafer.columns)
    # 每个文件夹的 Excel 只包含自己文件夹内的文件，互相不混。
    for item in report["groups"]:
        frame = pd.read_excel(item["output_path"], sheet_name="Summary")
        expected_wafer = Path(item["group"]).name
        wafers = set(frame["wafer_id"])
        check(f"分组 {item['group']} 只含本文件夹数据",
              len(frame) == item["total"] and wafers == {expected_wafer},
              f"rows={len(frame)} wafers={wafers}")


def scenario_gui() -> None:
    """真实 GUI 调用链：按钮逻辑 → 后台线程 → 事件队列 → Excel。"""
    calls: list[str] = []
    gui.messagebox.showinfo = lambda *a, **k: calls.append("info")
    gui.messagebox.showwarning = lambda *a, **k: calls.append("warning")
    gui.messagebox.showerror = lambda *a, **k: calls.append("error")

    root = tk.Tk()
    root.withdraw()
    app = gui.SnpGuiProApp(root)
    app.output_dir = OUT

    single = str(DATA / "WAFER01" / "WAFER01_site_12_7.s4p")
    app._add_paths([single])
    check("GUI 接受单个 SNP 文件", app.source_paths == [single])
    check("数据源标签识别为 SNP文件", "SNP文件" in app.source_list.get(0))

    app.start_processing()
    deadline = time.time() + 120
    while app.running and time.time() < deadline:
        root.update()
        time.sleep(0.02)
    for _ in range(40):
        root.update()
        time.sleep(0.02)
    check("GUI 单文件分析完成", not app.running and app.last_output_dir is not None,
          app.status_var.get())
    check("GUI 弹出成功提示", bool(calls) and calls[-1] == "info", str(calls))

    app.clear_sources()
    app._add_paths([str(DATA), str(OUT / "mock_pack.zip")])
    app.start_processing()
    deadline = time.time() + 300
    while app.running and time.time() < deadline:
        root.update()
        time.sleep(0.02)
    for _ in range(40):
        root.update()
        time.sleep(0.02)
    check("GUI 混合数据源分析完成", not app.running, app.status_var.get())
    check("GUI 混合源无报错弹窗", bool(calls) and calls[-1] == "info", str(calls[-1:]))

    root.destroy()


def main() -> int:
    if not DATA.exists() or not ABNORMAL.exists():
        print("缺少示例数据，请先运行：python make_mock_snp.py")
        return 2
    if OUT.exists():
        try:
            shutil.rmtree(OUT)
        except OSError as exc:
            print(f"提示：旧输出目录未能自动清理（{exc}），请先手动删除后重跑：{OUT}")
    OUT.mkdir(parents=True, exist_ok=True)
    try:
        TEST_CONFIG.unlink()
    except OSError:
        pass

    print("=" * 74)
    scenario_single_files()
    print("-" * 74)
    scenario_folder_and_archives()
    print("-" * 74)
    scenario_judgement()
    print("-" * 74)
    scenario_probe_modes()
    print("-" * 74)
    scenario_excel_layout()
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
