# -*- coding: utf-8 -*-
"""
界面整理与配置持久化验证。

运行：python 验证_配置与界面.py

覆盖：
  1. 去除片号扫描：相关类/方法/控件/核心参数全部移除
  2. 分析选项与分析配置合并：单一「分析配置」区域、无取值预设/最近邻/插值
  3. 输出路径：默认原文件夹、界面指定目录、恢复默认、非法路径拦截、扩展模块共用
  4. 配置保存与自动加载：手动保存、关闭自动保存、下次启动恢复、损坏配置回退默认
"""

from __future__ import annotations

import json
import os
import shutil
import sys
import time
import tkinter as tk
from pathlib import Path
from tkinter import ttk

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

OUT = ROOT / "自检结果"
WORK = OUT / "_ui_tmp"
TEST_CONFIG = OUT / "_test_config_ui.json"
os.environ["SNP_CONFIG_PATH"] = str(TEST_CONFIG)

import snp_core_pro as core  # noqa: E402
import snp_ext_pro as ext  # noqa: E402
import snp_gui_pro as gui  # noqa: E402

SOURCE = ROOT / "示例数据"
GOOD1 = SOURCE / "WAFER01" / "WAFER01_site_12_7.s4p"
GOOD2 = SOURCE / "WAFER01" / "WAFER01_site_13_7.s4p"
MIX1 = SOURCE / "WAFER02" / "WAFER02_site_12_7.s4p"

RESULTS: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, bool(ok), detail))
    print(f"{'PASS' if ok else 'FAIL'}  {name}" + (f"  ({detail})" if detail else ""))


def reset_config() -> None:
    try:
        TEST_CONFIG.unlink()
    except OSError:
        pass


def copy_file(src: Path, folder: Path, rename: str | None = None) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    target = folder / (rename or src.name)
    shutil.copyfile(src, target)
    return target


def xlsx_under(folder: Path) -> list[Path]:
    if not folder.exists():
        return []
    return sorted(folder.rglob("*.xlsx"))


def walk(widget):
    yield widget
    for child in widget.winfo_children():
        yield from walk(child)


def collect_texts(root) -> list[str]:
    texts: list[str] = []
    for widget in walk(root):
        try:
            if isinstance(widget, (ttk.Label, ttk.LabelFrame, ttk.Button,
                                   ttk.Checkbutton)):
                texts.append(str(widget.cget("text")))
            elif isinstance(widget, ttk.Notebook):
                for tab in widget.tabs():
                    texts.append(str(widget.tab(tab, "text")))
            elif isinstance(widget, ttk.Combobox):
                values = widget.cget("values")
                if values:
                    texts.append(" ".join(str(v) for v in values))
        except Exception:
            continue
    return texts


def is_descendant(widget, ancestor) -> bool:
    current = widget
    while current is not None:
        if current == ancestor:
            return True
        current = getattr(current, "master", None)
    return False


def make_app():
    root = tk.Tk()
    root.withdraw()
    app = gui.SnpGuiProApp(root)
    return root, app


def wait_idle(root, app, timeout: float = 180.0) -> None:
    deadline = time.time() + timeout
    while app.running and time.time() < deadline:
        root.update()
        time.sleep(0.02)
    for _ in range(40):
        root.update()
        time.sleep(0.02)


def scenario_no_scan_and_exact() -> None:
    reset_config()
    root, app = make_app()
    try:
        check("已删除片号选择对话框类 WaferSelector",
              not hasattr(gui, "WaferSelector"))
        check("已删除扫描片号方法/控件/片号统计字段",
              not hasattr(app, "scan_wafers")
              and not hasattr(app, "scan_button")
              and not hasattr(app, "wafer_counts")
              and not hasattr(app, "_handle_wafers"))
        texts = collect_texts(root)
        joined = " ".join(texts)
        check("界面不再出现「扫描片号」入口与提示",
              "扫描片号" not in joined and "片号扫描" not in joined)
        check("界面不再出现取值预设/最近邻/插值选项",
              "取值预设" not in joined
              and "nearest" not in joined
              and "interpolate" not in joined
              and "最近邻容差" not in joined,
              joined[:120])
        check("GUI 不再保留取值预设/最近邻容差变量",
              not hasattr(app, "probe_var")
              and not hasattr(app, "probe_combo")
              and not hasattr(app, "nearest_tol_var")
              and not hasattr(app, "nearest_tol_entry"))
        check("核心层移除取值预设/最近邻常量",
              not hasattr(core, "POINT_PROBE_MODE")
              and not hasattr(core, "NEAREST_TOLERANCE_MHZ"))
        import inspect
        check("核心 run_analysis 不再支持 wafer_filter 参数",
              "wafer_filter" not in inspect.signature(core.run_analysis).parameters)
        check("扩展 run_ext_analysis 不再支持 wafer_filter 参数",
              "wafer_filter" not in inspect.signature(ext.run_ext_analysis).parameters)

        frames = [
            str(w.cget("text")) for w in walk(root)
            if isinstance(w, ttk.LabelFrame)
        ]
        check("分析选项与分析配置已合并为单一「分析配置」区域",
              any("分析配置" in f for f in frames)
              and not any("分析选项" in f for f in frames)
              and not any("3. 分析配置" in f for f in frames),
              str(frames))
        check("合并区包含分析模式/递归/频点输出/输出路径/保存配置/开始按钮",
              all(hasattr(app, name) for name in (
                  "analysis_mode_combo", "recursive_check", "point_output_combo",
                  "output_path_entry", "save_config_button", "start_button",
              )))
        check("频段极值移入频段页签（与 dBINT 极值不再重复显示在顶部）",
              is_descendant(app.extreme_combo, app.config_notebook)
              and not is_descendant(app.analysis_mode_combo, app.config_notebook))
        tabs = [app.config_notebook.tab(i, "text").strip()
                for i in range(len(app.config_notebook.tabs()))]
        check("页签包含频段/频点/Spec 对比/扩展模块/实虚部",
              tabs == ["频段重刷", "频点清单", "Spec 变更良率对比",
                       "dBINT / 群时延（独立模块）", "实虚部 Re/Im"], str(tabs))
    finally:
        root.destroy()


def scenario_output_path() -> None:
    reset_config()
    base = WORK / "out_src"
    g1 = base / "LOT1" / "WAFER91" / "01"
    g2 = base / "LOT2" / "WAFER92" / "02"
    copy_file(GOOD1, g1, "WAFER91_site_1_1.s4p")
    copy_file(GOOD2, g1, "WAFER91_site_2_2.s4p")
    copy_file(MIX1, g2, "WAFER92_site_1_1.s4p")

    calls: list[tuple[str, str, str]] = []
    orig_info = gui.messagebox.showinfo
    orig_warn = gui.messagebox.showwarning
    orig_err = gui.messagebox.showerror
    gui.messagebox.showinfo = lambda *a, **k: calls.append(("info", str(a[0]), str(a[1])))
    gui.messagebox.showwarning = lambda *a, **k: calls.append(("warning", str(a[0]), str(a[1])))
    gui.messagebox.showerror = lambda *a, **k: calls.append(("error", str(a[0]), str(a[1])))
    root, app = make_app()
    try:
        check("输出路径默认留空（输出到原 SNP 文件夹）",
              app.output_path_var.get() == "" and app.output_dir is None
              and app._resolve_output_dir() is None)
        app._add_paths([str(base)])
        app.start_processing()
        wait_idle(root, app)
        check("未设置输出路径时写回各自 SNP 文件夹",
              len(xlsx_under(g1)) == 1 and len(xlsx_under(g2)) == 1
              and not list(base.glob("*.xlsx")),
              f"g1={len(xlsx_under(g1))} g2={len(xlsx_under(g2))}")

        custom = WORK / "custom_out"
        orig_ask = gui.filedialog.askdirectory
        gui.filedialog.askdirectory = lambda *a, **k: str(custom)
        try:
            app.browse_output_dir()
        finally:
            gui.filedialog.askdirectory = orig_ask
        check("「选择文件夹…」写入输出路径并生效",
              app.output_path_var.get() == str(custom)
              and app.output_dir == custom
              and app._resolve_output_dir() == custom)

        before1 = set(xlsx_under(g1))
        before2 = set(xlsx_under(g2))
        app.start_processing()
        wait_idle(root, app)
        outs = list(custom.glob("SNP重测结果_*.xlsx"))
        check("指定输出路径后所有组统一写到该目录",
              len(outs) == 2 and set(xlsx_under(g1)) == before1
              and set(xlsx_under(g2)) == before2,
              f"custom={len(outs)}")
        check("指定路径时「打开输出目录」指向指定目录",
              app.last_output_dir is not None
              and app.last_output_dir.resolve() == custom.resolve(),
              str(app.last_output_dir))

        app.clear_output_dir()
        check("「恢复默认（原文件夹）」清空输出路径",
              app.output_path_var.get() == "" and app.output_dir is None
              and app._resolve_output_dir() is None)

        blocker = WORK / "blocker_file"
        blocker.parent.mkdir(parents=True, exist_ok=True)
        blocker.write_text("x", encoding="utf-8")
        app.output_path_var.set(str(blocker / "sub"))
        calls.clear()
        app.start_processing()
        check("输出路径不可写时拦截并提示，不启动处理",
              not app.running and calls and calls[-1][0] == "error"
              and "输出路径" in calls[-1][1],
              str(calls[-1:])[:120])
        app.clear_output_dir()
    finally:
        root.destroy()
        gui.messagebox.showinfo = orig_info
        gui.messagebox.showwarning = orig_warn
        gui.messagebox.showerror = orig_err


def scenario_config_persistence() -> None:
    reset_config()
    calls: list[tuple[str, str, str]] = []
    orig_info = gui.messagebox.showinfo
    orig_err = gui.messagebox.showerror
    gui.messagebox.showinfo = lambda *a, **k: calls.append(("info", str(a[0]), str(a[1])))
    gui.messagebox.showerror = lambda *a, **k: calls.append(("error", str(a[0]), str(a[1])))

    saved_out = WORK / "saved_out"
    root, app = make_app()
    try:
        app.parameter_rows = [{
            "parameter": "S31", "band_name": "4100_4200",
            "start": "4100", "end": "4200", "step": "2",
            "spec_lower": "-12", "spec_upper": "-1",
        }]
        app.point_rows = [{
            "name": "P1", "freq_mhz": "4050", "s_params": "S31",
            "spec_lower": "-9", "spec_upper": "0",
        }]
        app.analysis_mode_var.set("both")
        app.point_output_var.set("combined")
        app.extreme_var.set("max")
        app.recursive_var.set(False)
        app.output_prefix_var.set("我的重测")
        app.zero_db_var.set("-250")
        app.output_path_var.set(str(saved_out))
        app.spec_compare_enabled_var.set(True)
        app.spec_compare_param_var.set("S31")
        app.spec_compare_start_var.set("4100")
        app.spec_compare_end_var.set("4200")
        app.spec_compare_step_var.set("5")
        app.spec_compare_extreme_var.set("min")
        app.spec_compare_limit_var.set("lower")
        app.spec_compare_old_var.set("-15")
        app.spec_compare_new_var.set("-13")
        app.ext_dbint_enabled_var.set(True)
        app.ext_gd_enabled_var.set(False)
        app.dbint_rows = [{
            "name": "W17", "s_param": "S32", "start_mhz": "3700",
            "end_mhz": "3900", "window_mhz": "17", "extreme": "min",
            "spec_lower": "-15", "spec_upper": "-5",
        }]
        app.gd_rows = [{
            "name": "G1", "s_param": "S31", "start_mhz": "4000",
            "end_mhz": "4100", "stat": "pp", "spec_lower": "", "spec_upper": "0.5",
        }]
        app.ext_prefix_var.set("我的扩展")
        app._refresh_parameter_table(0)
        app._refresh_point_table(0)
        app._refresh_dbint_table(0)
        app._refresh_gd_table(0)

        calls.clear()
        app.save_config_clicked()
        check("「保存配置」写出 JSON 配置文件并提示",
              TEST_CONFIG.is_file() and calls and calls[-1][0] == "info"
              and "已保存" in calls[-1][1],
              str(calls[-1:])[:100])
        raw = json.loads(TEST_CONFIG.read_text(encoding="utf-8"))
        check("配置文件包含全部配置项",
              raw.get("version") == 1
              and raw["parameter_rows"][0]["band_name"] == "4100_4200"
              and raw["point_rows"][0]["name"] == "P1"
              and raw["spec_compare"]["old_spec"] == "-15"
              and raw["dbint_rows"][0]["window_mhz"] == "17"
              and raw["gd_rows"][0]["stat"] == "pp"
              and raw["output_path"] == str(saved_out),
              str(sorted(raw.keys())))
    finally:
        root.destroy()

    # 新进程式重建：同一配置路径应自动加载全部设置
    root2, app2 = make_app()
    try:
        check("重新打开自动加载配置（不显示手动保存弹窗）",
              "已加载上次保存的配置" in app2.log_text.get("1.0", "end"))
        check("自动恢复频段/频点配置",
              len(app2.parameter_rows) == 1
              and app2.parameter_rows[0]["band_name"] == "4100_4200"
              and app2.parameter_rows[0]["step"] == "2"
              and len(app2.parameter_rows) == 1
              and app2.point_rows[0]["name"] == "P1"
              and len(app2.param_tree.get_children()) == 1
              and len(app2.point_tree.get_children()) == 1)
        check("自动恢复分析选项/输出路径/前缀",
              app2.analysis_mode_var.get() == "both"
              and app2.point_output_var.get() == "combined"
              and app2.extreme_var.get() == "max"
              and app2.recursive_var.get() is False
              and app2.output_prefix_var.get() == "我的重测"
              and app2.zero_db_var.get() == "-250"
              and app2.output_path_var.get() == str(saved_out)
              and app2.output_dir == saved_out)
        check("自动恢复 Spec 变更对比配置",
              app2.spec_compare_enabled_var.get() is True
              and app2.spec_compare_start_var.get() == "4100"
              and app2.spec_compare_end_var.get() == "4200"
              and app2.spec_compare_step_var.get() == "5"
              and app2.spec_compare_extreme_var.get() == "min"
              and app2.spec_compare_limit_var.get() == "lower"
              and app2.spec_compare_old_var.get() == "-15"
              and app2.spec_compare_new_var.get() == "-13")
        check("自动恢复 dBINT / 群时延配置及启用状态",
              app2.ext_dbint_enabled_var.get() is True
              and app2.ext_gd_enabled_var.get() is False
              and app2.dbint_rows[0]["name"] == "W17"
              and app2.dbint_rows[0]["window_mhz"] == "17"
              and app2.dbint_rows[0]["extreme"] == "min"
              and app2.gd_rows[0]["stat"] == "pp"
              and app2.ext_prefix_var.get() == "我的扩展"
              and len(app2.dbint_tree.get_children()) == 1
              and len(app2.gd_tree.get_children()) == 1)

        # 关闭自动保存：下次启动直接调用上一次的设置
        app2.output_prefix_var.set("自动保存前缀")
        app2.on_close()
        raw = json.loads(TEST_CONFIG.read_text(encoding="utf-8"))
        check("关闭窗口自动保存当前配置",
              raw.get("output_prefix") == "自动保存前缀",
              str(raw.get("output_prefix")))
    except Exception:
        try:
            root2.destroy()
        except Exception:
            pass
        raise

    root3, app3 = make_app()
    try:
        check("下次启动调用的是关闭时的最新设置",
              app3.output_prefix_var.get() == "自动保存前缀")
        app3.root.destroy()
    finally:
        pass

    # 损坏 JSON：不崩溃，回退默认并提示
    TEST_CONFIG.write_text("{ this is not json", encoding="utf-8")
    root4, app4 = make_app()
    try:
        check("配置文件损坏时回退默认配置且不崩溃",
              app4.output_prefix_var.get() == "SNP重测结果"
              and app4.dbint_rows[0]["name"] == "dBINT1"
              and app4.gd_rows[0]["name"] == "GD1"
              and "读取上次配置失败" in app4.log_text.get("1.0", "end"))
    finally:
        root4.destroy()

    # 结构不完整的 JSON：缺字段/类型不对也不能崩
    TEST_CONFIG.write_text(json.dumps({
        "parameter_rows": "bad", "point_rows": [], "dbint_rows": [{"name": "X"}],
        "gd_rows": None, "analysis_mode": "unknown", "extreme": "weird",
        "spec_compare": {"enabled": "yes"},
    }, ensure_ascii=False), encoding="utf-8")
    root5, app5 = make_app()
    try:
        check("配置字段缺失/类型异常时安全回退",
              app5.parameter_rows[0]["band_name"] == "4000_4400"
              and app5.dbint_rows[0]["name"] == "X"
              and app5.dbint_rows[0]["extreme"] == "max"
              and app5.gd_rows[0]["name"] == "GD1"
              and app5.analysis_mode_var.get() == "both")
    finally:
        root5.destroy()

    gui.messagebox.showinfo = orig_info
    gui.messagebox.showerror = orig_err


def scenario_ext_uses_output_path() -> None:
    reset_config()
    src = WORK / "ext_src" / "LOT1" / "WAFER93" / "01"
    copy_file(GOOD1, src, "WAFER93_site_1_1.s4p")
    custom = WORK / "ext_custom_out"

    orig_info = gui.messagebox.showinfo
    orig_err = gui.messagebox.showerror
    orig_warn = gui.messagebox.showwarning
    gui.messagebox.showinfo = lambda *a, **k: None
    gui.messagebox.showerror = lambda *a, **k: None
    gui.messagebox.showwarning = lambda *a, **k: None
    root, app = make_app()
    try:
        app._add_paths([str(src.parents[2])])
        app.output_path_var.set(str(custom))
        app.output_dir = custom
        app.start_ext_processing()
        wait_idle(root, app)
        outs = list(custom.glob("扩展重测结果_*.xlsx"))
        check("扩展模块同样使用自定义输出路径",
              len(outs) == 1 and not xlsx_under(src)
              and app.last_output_dir is not None
              and app.last_output_dir.resolve() == custom.resolve(),
              f"custom={len(outs)} src={len(xlsx_under(src))}")
        raw = json.loads(TEST_CONFIG.read_text(encoding="utf-8"))
        check("扩展重刷开始前自动保存配置（含输出路径）",
              raw.get("output_path") == str(custom))
    finally:
        root.destroy()
        gui.messagebox.showinfo = orig_info
        gui.messagebox.showerror = orig_err
        gui.messagebox.showwarning = orig_warn


def main() -> int:
    reset_config()
    if WORK.exists():
        shutil.rmtree(WORK, ignore_errors=True)
    WORK.mkdir(parents=True, exist_ok=True)
    try:
        scenario_no_scan_and_exact()
        print("-" * 74)
        scenario_output_path()
        print("-" * 74)
        scenario_config_persistence()
        print("-" * 74)
        scenario_ext_uses_output_path()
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
