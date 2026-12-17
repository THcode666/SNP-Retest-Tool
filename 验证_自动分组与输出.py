# -*- coding: utf-8 -*-
"""
自动识别 SNP 文件夹 + 分文件夹独立输出 + 大数据量验证。

运行：python 验证_自动分组与输出.py

覆盖：
  1. 任意层级目录（SNP/LOT/WAFER/01）自动发现所有含 SNP 的文件夹
  2. 每个文件夹独立重刷，Excel 默认写入各自 SNP 文件夹，互不混杂
  3. 重复运行不覆盖旧结果、重叠数据源去重
  4. 直接选单文件按所在文件夹分组；片号从父目录识别
  5. 根目录内压缩包独立成组并输出到压缩包所在目录
  6. 片号筛选、单组导出失败隔离、统一输出目录兼容模式
  7. GUI 默认输出位置 + 扫描片号（跨线程读取修复）
  8. 1000 个文件 / 50 个文件夹大数据量基准
"""

from __future__ import annotations

import gc
import math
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
import snp_gui_pro as gui  # noqa: E402
import snp_vfs  # noqa: E402

SOURCE = ROOT / "示例数据"
OUT = ROOT / "自检结果"
WORK = OUT / "_group_tmp"
RESULTS: list[tuple[str, bool, str]] = []

GOOD1 = SOURCE / "WAFER01" / "WAFER01_site_12_7.s4p"
GOOD2 = SOURCE / "WAFER01" / "WAFER01_site_13_7.s4p"
GOOD3 = SOURCE / "WAFER01" / "WAFER01_site_14_7.s4p"
MIX_PASS = SOURCE / "WAFER02" / "WAFER02_site_12_7.s4p"
MIX_FAIL = SOURCE / "WAFER02" / "WAFER02_site_13_7.s4p"
GB18030_FILE = SOURCE / "WAFER05" / "WAFER05_site_30_5.s4p"


def check(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, bool(ok), detail))
    print(f"{'PASS' if ok else 'FAIL'}  {name}" + (f"  ({detail})" if detail else ""))


def base_settings(**overrides) -> dict:
    s = {
        "S_PARAMETERS": [(3, 1), (3, 2)],
        "EXTREME_MODE": "min",
        "POINT_PROBE_MODE": "exact",
        "ZERO_MAGNITUDE_DB": "-300",
        "S_PARAMETER_BANDS": {
            "S31": [("4000_4400", 4000.0, 4400.0, 10.0, -8.0, 0.0)],
            "S32": [("3700_3900", 3700.0, 3900.0, 10.0, -8.0, 0.0)],
        },
        "BANDS": (("4000_4400", 4000.0, 4400.0, 10.0, -8.0, 0.0),),
        "ANALYSIS_MODE": "both",
        "POINT_LIST": [
            {"name": "F1", "freq_mhz": 4000.0, "s_params": "S31",
             "spec_lower": -8.0, "spec_upper": 0.0},
            {"name": "F2", "freq_mhz": 3800.0, "s_params": "S32",
             "spec_lower": -8.0, "spec_upper": 0.0},
        ],
        "POINT_OUTPUT_MODE": "separate",
        "NEAREST_TOLERANCE_MHZ": 0.05,
        "SPEC_COMPARE_ENABLED": False,
    }
    s.update(overrides)
    return s


def apply_settings(settings: dict) -> None:
    core.apply_settings(settings)
    core.validate_configuration()


def copy_file(src: Path, folder: Path, rename: str | None = None) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    target = folder / (rename or src.name)
    shutil.copyfile(src, target)
    return target


def read_sheet(path: str | Path, sheet: str) -> pd.DataFrame:
    with pd.ExcelFile(str(path)) as xls:
        return pd.read_excel(xls, sheet_name=sheet)


def sheet_names(path: str | Path) -> list[str]:
    with pd.ExcelFile(str(path)) as xls:
        return list(xls.sheet_names)


def xlsx_under(folder: Path) -> list[Path]:
    return sorted(folder.rglob("*.xlsx"))


def make_nested_tree(base: Path) -> Path:
    """构造多层目录：含不同分支同名子目录、根目录直属文件、混合目录与空目录。"""
    root = base / "SNP"
    g1 = root / "LOT1" / "WAFER01" / "01"
    copy_file(GOOD1, g1)
    copy_file(GOOD2, g1)
    g2 = root / "LOT1" / "WAFER02" / "02"
    copy_file(MIX_PASS, g2)
    copy_file(MIX_FAIL, g2)
    # 不同分支下同名文件夹 01，但内容/片号不同
    g3 = root / "LOT2" / "WAFER01" / "01"
    copy_file(GB18030_FILE, g3)
    # 文件夹直接放 SNP（没有更深的 01 子目录）
    g4 = root / "LOT2" / "WAFER02"
    copy_file(GOOD3, g4, "WAFER02_site_14_7.s4p")
    # 同一文件夹既有直属 SNP，又有子文件夹含 SNP —— 各自独立成组
    g5 = root / "LOT2" / "mixed"
    copy_file(GOOD1, g5, "WAFER07_site_1_1.s4p")
    (g5 / "readme.txt").write_text("not snp", encoding="utf-8")
    g6 = g5 / "sub"
    copy_file(GOOD2, g6, "WAFER08_site_2_2.s4p")
    # 根目录直接放文件
    copy_file(GOOD3, root, "WAFER09_site_3_3.s4p")
    # 空目录与无关文件必须被忽略
    (root / "EMPTY" / "deep").mkdir(parents=True, exist_ok=True)
    (root / "LOT1" / "notes.txt").write_text("ignore", encoding="utf-8")
    return root


def scenario_nested_default_output() -> Path:
    base = WORK / "nested"
    root = make_nested_tree(base)
    apply_settings(base_settings())
    report = core.run_analysis(paths=[str(root)], output_prefix="SNP重测结果")

    expected = {
        "SNP/LOT1/WAFER01/01": (2, {"WAFER01"}, 100.0),
        "SNP/LOT1/WAFER02/02": (2, {"WAFER02"}, 50.0),
        "SNP/LOT2/WAFER01/01": (1, {"WAFER05"}, 100.0),
        "SNP/LOT2/WAFER02": (1, {"WAFER02"}, 100.0),
        "SNP/LOT2/mixed": (1, {"WAFER07"}, 100.0),
        "SNP/LOT2/mixed/sub": (1, {"WAFER08"}, 100.0),
        "SNP": (1, {"WAFER09"}, 100.0),
    }
    groups = report.get("groups") or []
    check("多层目录识别到 7 个含 SNP 的文件夹",
          report["status"] == "success" and report.get("group_count") == 7
          and len(groups) == 7,
          f"status={report['status']} groups={report.get('group_count')} err={report.get('errors')}")
    check("共 9 个 SNP 文件全部解析成功",
          report["total"] == 9 and report["success"] == 9,
          f"total={report['total']} success={report['success']}")
    check("多组时 output_path 为空、output_paths 共 7 个",
          report.get("output_path") is None and len(report.get("output_paths") or []) == 7,
          str(len(report.get("output_paths") or [])))

    by_rel = {}
    for item in groups:
        rel = Path(item["output_dir"]).relative_to(base).as_posix()
        by_rel[rel] = item
    check("分组目录集合与预期完全一致",
          set(by_rel) == set(expected), f"{sorted(by_rel)}")

    all_ok = True
    details: list[str] = []
    for rel, (count, wafers, yield_pct) in expected.items():
        item = by_rel.get(rel)
        if not item:
            all_ok = False
            details.append(f"{rel} 缺失")
            continue
        out = Path(item["output_path"])
        folder = Path(item["output_dir"])
        # 输出必须直接写在该 SNP 文件夹内，文件名带文件夹标识
        if out.parent != folder or not out.is_file() or "SNP重测结果_" not in out.name:
            all_ok = False
            details.append(f"{rel} 输出位置异常 {out}")
            continue
        frame = read_sheet(out, "Summary")
        if len(frame) != count or set(frame["wafer_id"]) != wafers:
            all_ok = False
            details.append(f"{rel} Summary={len(frame)} wafers={set(frame['wafer_id'])}")
        if item["yield_pct"] != yield_pct:
            all_ok = False
            details.append(f"{rel} 良率={item['yield_pct']} 期望={yield_pct}")
        # 只包含本文件夹内文件的相对路径（不跨文件夹混数据）
        if not frame["源文件名"].astype(str).str.contains("/" + Path(rel).name + "/").all() and rel != "SNP":
            # 根目录直属文件不适用该目录名判断
            all_ok = False
            details.append(f"{rel} 混入其他目录文件 {list(frame['源文件名'])[:2]}")
    check("每个文件夹独立输出、独立统计且 Excel 只含本文件夹数据",
          all_ok, "; ".join(details[:4]))

    files = xlsx_under(base)
    check("输出 Excel 数量 = 7 且全部位于各自 SNP 文件夹内",
          len(files) == 7
          and all(p.parent in {Path(i["output_dir"]) for i in groups} for p in files),
          f"xlsx={len(files)}")
    check("空目录与无关文件未产生输出/分组",
          not xlsx_under(base / "SNP" / "EMPTY"), "EMPTY 下有 xlsx")
    return root


def scenario_repeat_and_dedupe(root: Path) -> None:
    base = WORK / "nested"
    first_inputs = [str(p) for p in xlsx_under(base)]
    apply_settings(base_settings())
    report2 = core.run_analysis(paths=[str(root)], output_prefix="SNP重测结果")
    outputs2 = set(report2.get("output_paths") or [])
    check("重复运行不覆盖旧结果（新文件名、旧文件仍在）",
          len(outputs2) == 7
          and all(Path(p).is_file() for p in first_inputs)
          and outputs2.isdisjoint(set(first_inputs))
          and len(xlsx_under(base)) == 14,
          f"xlsx={len(xlsx_under(base))}")

    # 重叠数据源：根目录 + 深层文件夹 + 单文件 + 根目录重复传入
    sub = root / "LOT1" / "WAFER01" / "01"
    single = sub / "WAFER01_site_12_7.s4p"
    report3 = core.run_analysis(
        paths=[str(root), str(sub), str(single), str(root)],
        output_prefix="去重",
    )
    check("重叠数据源（根目录/子目录/单文件/重复路径）全部去重",
          report3["status"] == "success"
          and report3["group_count"] == 7 and report3["total"] == 9,
          f"groups={report3['group_count']} total={report3['total']}")
    # 子目录单独列出的分组标签可能不同，但组数/文件数必须一致


def scenario_single_file_grouping() -> None:
    base = WORK / "single"
    fa = base / "folderA"
    fb = base / "folderB"
    fw = base / "WAFER07"
    a = copy_file(GOOD1, fa, "WAFER11_site_1_1.s4p")
    b1 = copy_file(GOOD1, fb, "WAFER12_site_1_1.s4p")
    b2 = copy_file(GOOD2, fb, "WAFER12_site_2_2.s4p")
    # 文件名里没有片号，只能从父目录 WAFER07 识别
    w = copy_file(GOOD1, fw, "sample_site_1_1.s4p")

    apply_settings(base_settings())
    report = core.run_analysis(paths=[str(a), str(b1), str(b2), str(w)],
                               output_prefix="SNP重测结果")
    by_dir = {Path(g["output_dir"]): g for g in report.get("groups", [])}
    check("直接选多个单文件：按所在文件夹分为 3 组",
          report["status"] == "success" and report["group_count"] == 3
          and set(by_dir) == {fa.resolve(), fb.resolve(), fw.resolve()},
          f"groups={report['group_count']} dirs={[p.name for p in by_dir]}")
    check("单文件分组计数正确（1 / 2 / 1）",
          by_dir.get(fa.resolve(), {}).get("total") == 1
          and by_dir.get(fb.resolve(), {}).get("total") == 2
          and by_dir.get(fw.resolve(), {}).get("total") == 1,
          str({p.name: g.get("total") for p, g in by_dir.items()}))
    check("单文件输出在各自所在文件夹内",
          all(Path(g["output_path"]).parent == Path(g["output_dir"])
              for g in report["groups"])
          and len(xlsx_under(fa)) == 1 and len(xlsx_under(fb)) == 1
          and len(xlsx_under(fw)) == 1,
          f"xlsx={len(xlsx_under(base))}")
    frame_w = read_sheet(by_dir[fw.resolve()]["output_path"], "Summary")
    check("文件名无片号时从父目录识别（WAFER07）",
          set(frame_w["wafer_id"]) == {"WAFER07"}, str(set(frame_w["wafer_id"])))


def scenario_archive_in_root() -> None:
    base = WORK / "archive"
    root = base / "archive_root"
    folder = root / "LOT1" / "WAFER21" / "01"
    copy_file(GOOD1, folder)
    copy_file(GOOD2, folder)
    zip_dir = root / "LOT1"
    zip_path = zip_dir / "pack.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.write(GOOD1, "inner/WAFER22/a_site_1_1.s4p")
        zf.write(GOOD2, "inner/WAFER22/b_site_2_2.s4p")
        zf.writestr("inner/note.txt", "not snp")

    apply_settings(base_settings())
    report = core.run_analysis(paths=[str(root)], output_prefix="SNP重测结果")
    by_kind = {}
    for item in report.get("groups", []):
        by_kind.setdefault(item["kind"], []).append(item)
    folder_groups = by_kind.get("folder", [])
    archive_groups = by_kind.get("archive", [])
    check("根目录下文件夹与压缩包各自分组",
          report["status"] == "success" and len(folder_groups) == 1
          and len(archive_groups) == 1 and report["total"] == 4,
          f"folder={len(folder_groups)} archive={len(archive_groups)} total={report['total']}")
    if folder_groups and archive_groups:
        fg, ag = folder_groups[0], archive_groups[0]
        check("文件夹组输出在其 SNP 文件夹内",
              Path(fg["output_path"]).parent == folder.resolve()
              and fg["total"] == 2,
              fg["output_path"])
        check("压缩包组输出在压缩包所在目录且文件名带包名",
              Path(ag["output_path"]).parent == zip_dir.resolve()
              and "pack" in Path(ag["output_path"]).name
              and ag["total"] == 2,
              ag["output_path"])
    check("压缩包未被修改，内部嵌套目录作为一整个组读取",
          zip_path.is_file() and len(xlsx_under(root)) == 2,
          f"xlsx={len(xlsx_under(root))}")


def scenario_wafer_filter() -> None:
    base = WORK / "filter"
    root = base / "SNP"
    g_a = root / "LOT1" / "WAFER31" / "01"
    copy_file(GOOD1, g_a, "WAFER31_site_1_1.s4p")
    g_b = root / "LOT2" / "WAFER32" / "02"
    copy_file(MIX_FAIL, g_b, "WAFER32_site_13_7.s4p")

    apply_settings(base_settings())
    report = core.run_analysis(paths=[str(root)], output_prefix="筛选",
                               wafer_filter={"WAFER32"})
    check("片号筛选只处理命中的文件夹并跳过其余组",
          report["status"] == "success" and report["group_count"] == 1
          and report["skipped_groups"] == 1 and report["total"] == 1
          and report["yield_pct"] == 0.0,
          f"groups={report['group_count']} skipped={report['skipped_groups']} total={report['total']}")
    check("未命中文件夹不产生 Excel，命中文件夹正常输出",
          not xlsx_under(g_a) and len(xlsx_under(g_b)) == 1,
          f"a={len(xlsx_under(g_a))} b={len(xlsx_under(g_b))}")

    report_none = core.run_analysis(paths=[str(root)], output_prefix="筛选无",
                                    wafer_filter={"NOT_EXIST"})
    check("筛选无命中返回 no_data 且不产生文件",
          report_none["status"] == "no_data"
          and not report_none.get("output_paths")
          and len(xlsx_under(g_b)) == 1,
          f"status={report_none['status']}")


def scenario_failure_isolation(root: Path) -> None:
    base = WORK / "nested"
    before = len(xlsx_under(base))
    failed_folder = (root / "LOT1" / "WAFER02" / "02").resolve()
    before_failed = len(xlsx_under(failed_folder))
    real_export = core.export_excel

    def flaky(results, details, failures, probe_rows, output_path, **kwargs):
        if Path(output_path).parent.resolve() == failed_folder:
            raise PermissionError("模拟 Excel 被其他程序占用")
        return real_export(results, details, failures, probe_rows, output_path, **kwargs)

    core.export_excel = flaky
    try:
        apply_settings(base_settings())
        report = core.run_analysis(paths=[str(root)], output_prefix="隔离")
    finally:
        core.export_excel = real_export

    failed = [g for g in report["groups"] if g["status"] != "success"]
    check("单个文件夹写入失败不拖垮整批任务",
          report["status"] == "success" and report["group_count"] == 7
          and report["succeeded_groups"] == 6 and report["failed_groups"] == 1,
          f"status={report['status']} ok={report['succeeded_groups']} fail={report['failed_groups']}")
    check("失败原因写入报告并继续输出其余 6 份 Excel",
          bool(failed) and "模拟 Excel 被其他程序占用" in " ".join(failed[0].get("errors", []))
          and len(xlsx_under(base)) == before + 6
          and len(xlsx_under(failed_folder)) == before_failed,
          f"xlsx {before}->{len(xlsx_under(base))}")


def scenario_output_override(root: Path) -> None:
    base = WORK / "nested"
    before = len(xlsx_under(base))
    override = WORK / "override_out"
    if override.exists():
        shutil.rmtree(override)
    apply_settings(base_settings())
    report = core.run_analysis(paths=[str(root)], output_dir=override,
                               output_prefix="统一")
    outputs = report.get("output_paths") or []
    check("指定统一输出目录时所有组写入该目录且文件名互不冲突",
          report["status"] == "success" and len(outputs) == 7
          and len(set(outputs)) == 7
          and all(Path(p).parent == override.resolve() for p in outputs)
          and all(Path(p).is_file() for p in outputs),
          f"outputs={len(outputs)} unique={len(set(outputs))}")
    check("统一输出目录模式不在原 SNP 文件夹新增文件",
          len(xlsx_under(base)) == before,
          f"xlsx {before}->{len(xlsx_under(base))}")
    check("统一输出目录文件名包含组标识",
          any("_mixed_" in Path(p).name or "_01_" in Path(p).name for p in outputs),
          str([Path(p).name for p in outputs[:3]]))


def scenario_gui_default() -> None:
    base = WORK / "gui"
    root_dir = base / "SNP"
    g1 = root_dir / "LOT1" / "WAFER41" / "01"
    # 重命名使文件名里的片号与父目录一致：文件名片号优先于父目录名
    copy_file(GOOD1, g1, "WAFER41_site_12_7.s4p")
    copy_file(GOOD2, g1, "WAFER41_site_13_7.s4p")
    g2 = root_dir / "LOT2" / "WAFER42" / "02"
    copy_file(MIX_PASS, g2, "WAFER42_site_12_7.s4p")
    copy_file(MIX_FAIL, g2, "WAFER42_site_13_7.s4p")

    calls: list[tuple[str, str, str]] = []
    orig_info = gui.messagebox.showinfo
    orig_warn = gui.messagebox.showwarning
    orig_err = gui.messagebox.showerror
    orig_selector = gui.WaferSelector
    gui.messagebox.showinfo = lambda *a, **k: calls.append(("info", str(a[0]), str(a[1])))
    gui.messagebox.showwarning = lambda *a, **k: calls.append(("warning", str(a[0]), str(a[1])))
    gui.messagebox.showerror = lambda *a, **k: calls.append(("error", str(a[0]), str(a[1])))

    selector_seen: list[dict] = []

    class FakeSelector:
        def __init__(self, parent, counts):
            selector_seen.append(dict(counts))
            self.selected = None

        def show(self):
            return self.selected

    gui.WaferSelector = FakeSelector
    root = tk.Tk()
    root.withdraw()
    try:
        app = gui.SnpGuiProApp(root)
        check("GUI 默认输出目录为 None（按 SNP 文件夹自动输出）",
              app.output_dir is None)
        apply_settings(base_settings())
        app._add_paths([str(root_dir)])

        # 扫描片号：不能跨线程读 Tk 变量，且能统计分组数
        app.scan_wafers()
        deadline = time.time() + 60
        while time.time() < deadline:
            root.update()
            if selector_seen and app.scan_button.cget("state") == "normal":
                break
            time.sleep(0.02)
        for _ in range(10):
            root.update()
            time.sleep(0.02)
        check("扫描片号在后台线程正常完成（无跨线程异常）",
              bool(selector_seen) and set(selector_seen[0]) == {"WAFER41", "WAFER42"},
              str(selector_seen))
        log_text = app.log_text.get("1.0", "end")
        check("扫描日志给出文件夹数量",
              "片号扫描完成" in log_text and "2 个含 SNP 的文件夹" in log_text,
              log_text.strip().splitlines()[-1] if log_text.strip() else "")

        # 默认按文件夹输出完整 GUI 链路
        app.start_processing(None)
        deadline = time.time() + 180
        while app.running and time.time() < deadline:
            root.update()
            time.sleep(0.02)
        for _ in range(40):
            root.update()
            time.sleep(0.02)

        x1 = xlsx_under(g1)
        x2 = xlsx_under(g2)
        check("GUI 处理完成并在两个 SNP 文件夹各生成 1 份 Excel",
              not app.running and len(x1) == 1 and len(x2) == 1
              and not list(root_dir.glob("*.xlsx")),
              f"g1={len(x1)} g2={len(x2)} root={len(list(root_dir.glob('*.xlsx')))}")
        check("GUI 完成后打开目录指向共同根目录",
              app.last_output_dir is not None
              and app.last_output_dir.resolve() == root_dir.resolve(),
              str(app.last_output_dir))
        check("GUI 状态栏体现按文件夹独立输出",
              "2/2 个文件夹" in app.status_var.get(), app.status_var.get())
        info_calls = [c for c in calls if c[0] == "info"]
        check("GUI 完成弹窗说明各文件夹独立重刷并写入原文件夹",
              bool(info_calls)
              and "2/2 个含 SNP 的文件夹独立重刷" in info_calls[-1][2]
              and "各自 SNP 文件夹" in info_calls[-1][2],
              info_calls[-1][2][:160] if info_calls else "无 info")
        summary1 = read_sheet(x1[0], "Summary") if x1 else pd.DataFrame()
        summary2 = read_sheet(x2[0], "Summary") if x2 else pd.DataFrame()
        check("GUI 输出的两份 Excel 数据互相独立",
              len(summary1) == 2 and len(summary2) == 2
              and set(summary1["wafer_id"]) == {"WAFER41"}
              and set(summary2["wafer_id"]) == {"WAFER42"},
              f"rows={len(summary1)}/{len(summary2)}")
        check("GUI 日志列出各文件夹结果",
              "各文件夹结果" in app.log_text.get("1.0", "end"),
              "")
    finally:
        try:
            root.destroy()
        except Exception:
            pass
        gui.messagebox.showinfo = orig_info
        gui.messagebox.showwarning = orig_warn
        gui.messagebox.showerror = orig_err
        gui.WaferSelector = orig_selector


def make_mini_snp_text(s31_value: float = -4.0, s32_value: float = -3.0) -> str:
    lines = ["! 大数据量基准用迷你 4 端口 SNP", "# MHZ S DB R 50"]
    for step in range(0, 81):  # 3600 ~ 4400 MHz，步进 10
        freq = 3600.0 + step * 10.0
        values: list[str] = []
        for out_port in range(1, 5):
            for in_port in range(1, 5):
                if (out_port, in_port) == (3, 1):
                    value = s31_value
                elif (out_port, in_port) == (3, 2):
                    value = s32_value
                elif out_port == in_port:
                    value = -18.0
                else:
                    value = -25.0
                values.extend([f"{value:.3f}", "0.00"])
        lines.append(f"{freq:.3f} " + " ".join(values))
    return "\n".join(lines) + "\n"


def scenario_benchmark() -> None:
    base = WORK / "bench"
    root_dir = base / "SNP"
    content = make_mini_snp_text(-4.0, -3.0).encode("utf-8")
    groups_count, per_group = 50, 20
    t_gen = time.perf_counter()
    for g in range(groups_count):
        lot = g // 5 + 1
        wafer = f"WAFER{100 + g:03d}"
        folder = root_dir / f"LOT{lot:02d}" / wafer / "01"
        folder.mkdir(parents=True, exist_ok=True)
        for j in range(per_group):
            name = f"{wafer}_site_{j + 1}_{g + 1}.s4p"
            (folder / name).write_bytes(content)
    gen_seconds = time.perf_counter() - t_gen

    benchmark_settings = base_settings(
        S_PARAMETERS=[(3, 1)],
        S_PARAMETER_BANDS={"S31": [("4000_4400", 4000.0, 4400.0, 10.0, -8.0, 0.0)]},
        BANDS=(("4000_4400", 4000.0, 4400.0, 10.0, -8.0, 0.0),),
        POINT_LIST=[{"name": "F1", "freq_mhz": 4000.0, "s_params": "S31",
                     "spec_lower": -8.0, "spec_upper": 0.0}],
    )
    apply_settings(benchmark_settings)

    t_scan = time.perf_counter()
    with snp_vfs.SourceSet([str(root_dir)]) as source_set:
        scan_groups = len(source_set.groups)
        scan_files = len(source_set.files)
    scan_seconds = time.perf_counter() - t_scan
    check("基准数据扫描：50 组 × 20 文件 = 1000 个",
          scan_groups == groups_count and scan_files == groups_count * per_group,
          f"groups={scan_groups} files={scan_files} 用时 {scan_seconds:.2f}s")

    progress_snapshots: list[tuple] = []
    t0 = time.perf_counter()
    report = core.run_analysis(
        paths=[str(root_dir)], output_prefix="SNP重测结果",
        group_progress=lambda *args: progress_snapshots.append(args),
    )
    elapsed = time.perf_counter() - t0
    check("基准分析：1000 文件 / 50 文件夹全部独立输出成功",
          report["status"] == "success" and report["group_count"] == groups_count
          and report["total"] == groups_count * per_group
          and report["success"] == groups_count * per_group
          and len(report.get("output_paths") or []) == groups_count,
          f"status={report['status']} total={report['total']} outputs={len(report.get('output_paths') or [])}")
    check("基准输出：每份 Excel 写入各自 SNP 文件夹",
          all(Path(g["output_path"]).parent.resolve() == Path(g["output_dir"]).resolve()
              for g in report["groups"])
          and len(xlsx_under(root_dir)) == groups_count,
          f"xlsx={len(xlsx_under(root_dir))}")
    # 抽查一份输出内容
    sample = report["groups"][0]
    summary = read_sheet(sample["output_path"], "Summary")
    detail = read_sheet(sample["output_path"], "Detail_Sampled")
    probe = read_sheet(sample["output_path"], "Point_Probe")
    check("基准输出内容：Summary 20 行 / Detail 820 行 / Point_Probe 20 行",
          len(summary) == per_group and len(detail) == per_group * 41
          and len(probe) == per_group,
          f"{len(summary)}/{len(detail)}/{len(probe)}")
    check("基准进度回调覆盖所有组（每组 start/export/done）",
          len(progress_snapshots) == groups_count * 3,
          str(len(progress_snapshots)))
    check("基准耗时在可接受范围（<240s）", elapsed < 240.0,
          f"{elapsed:.2f}s")

    print(
        f"  [基准] 生成 {gen_seconds:.2f}s | 扫描 {scan_seconds:.2f}s | "
        f"分析与输出 {elapsed:.2f}s | {report['total'] / max(elapsed, 1e-6):.1f} 文件/秒"
    )


def remove_work() -> None:
    gc.collect()
    for _ in range(6):
        try:
            if WORK.exists():
                shutil.rmtree(WORK)
            return
        except PermissionError:
            time.sleep(0.3)
    print(f"提示：临时目录未能自动删除，可手动清理 {WORK}")


def main() -> int:
    OUT.mkdir(parents=True, exist_ok=True)
    if WORK.exists():
        shutil.rmtree(WORK, ignore_errors=True)
    WORK.mkdir(parents=True, exist_ok=True)

    print("=" * 74)
    root = scenario_nested_default_output()
    print("-" * 74)
    scenario_repeat_and_dedupe(root)
    print("-" * 74)
    scenario_single_file_grouping()
    print("-" * 74)
    scenario_archive_in_root()
    print("-" * 74)
    scenario_wafer_filter()
    print("-" * 74)
    scenario_failure_isolation(root)
    print("-" * 74)
    scenario_output_override(root)
    print("-" * 74)
    scenario_gui_default()
    print("-" * 74)
    scenario_benchmark()
    print("=" * 74)

    failed = [name for name, ok, _ in RESULTS if not ok]
    print(f"合计 {len(RESULTS)} 项，通过 {len(RESULTS) - len(failed)}，失败 {len(failed)}")
    for name in failed:
        print("  ✗", name)
    remove_work()
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
