# -*- coding: utf-8 -*-
"""
指定批号 / 片号重刷验证（v2.6.0）。

运行：python 验证_指定批号片号重刷.py

覆盖：
  1. 批号/片号输入解析：空格、逗号、标签、全角冒号、分号/换行多组、去重、非法输入
  2. 压缩包内按文件夹匹配：任意层级、批号下嵌套片号、跨级目录、非 SNP 忽略
  3. 未找到分类：批号不存在 / 片号不存在 / 文件夹内无 SNP / 无压缩包数据源
  4. 每个命中组合输出 批号_片号.xlsx（不覆盖、无时间戳）、指定输出路径、未找到记录表
  5. 多压缩包合并（zip / tar.gz / 7z）、普通模式不受影响
  6. GUI：输入控件、校验提示、仅普通重刷生效、完成日志/弹窗/状态栏、配置保存与恢复
"""

from __future__ import annotations

import io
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

OUT = ROOT / "自检结果"
WORK = OUT / "_selective_tmp"
TEST_CONFIG = OUT / "_test_config_selective.json"
os.environ["SNP_CONFIG_PATH"] = str(TEST_CONFIG)

import pandas as pd  # noqa: E402

import snp_core_pro as core  # noqa: E402
import snp_gui_pro as gui  # noqa: E402
import snp_vfs  # noqa: E402

SAMPLE = ROOT / "示例数据" / "WAFER01" / "WAFER01_site_12_7.s4p"
SAMPLE_B = ROOT / "示例数据" / "WAFER01" / "WAFER01_site_13_7.s4p"

RESULTS: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, bool(ok), detail))
    print(f"{'PASS' if ok else 'FAIL'}  {name}" + (f"  ({detail})" if detail else ""))


def reset_config() -> None:
    try:
        TEST_CONFIG.unlink()
    except OSError:
        pass


def apply_settings() -> None:
    core.apply_settings({
        "S_PARAMETERS": [(3, 1)],
        "EXTREME_MODE": "min",
        "S_PARAMETER_BANDS": {
            "S31": [("4000_4100", 4000.0, 4100.0, 1.0, None, None)],
        },
        "BANDS": (("4000_4100", 4000.0, 4100.0, 1.0, None, None),),
        "ANALYSIS_MODE": "band",
        "POINT_LIST": [],
        "POINT_OUTPUT_MODE": "separate",
        "ZERO_MAGNITUDE_DB": "-300",
    })


def make_zip(path: Path, entries: list[tuple[str, bytes | None]]) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w") as zf:
        for name, data in entries:
            if data is None:
                zf.writestr(name, b"")
            else:
                zf.writestr(name, data)
    return path


def make_tar_gz(path: Path, entries: list[tuple[str, bytes | None]]) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    with tarfile.open(path, "w:gz") as tf:
        for name, data in entries:
            info = tarfile.TarInfo(name)
            if data is None:
                info.type = tarfile.DIRTYPE
                info.mode = 0o755
                tf.addfile(info)
            else:
                info.size = len(data)
                tf.addfile(info, io.BytesIO(data))
    return path


def make_7z(path: Path, top_name: str, entries: list[tuple[str, bytes]]) -> bool:
    """用内置 7z.exe 生成测试压缩包：entries 为 top_name 下的相对路径。"""
    seven = snp_vfs.find_7z()
    if seven is None:
        return False
    stage = WORK / f"_stage_{path.stem}"
    if stage.exists():
        shutil.rmtree(stage, ignore_errors=True)
    for relative, data in entries:
        target = stage / top_name / relative
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(data)
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.exists():
        path.unlink()
    result = subprocess.run(
        [str(seven), "a", "-t7z", "-y", str(path.resolve()), top_name],
        cwd=str(stage), capture_output=True, text=True,
        encoding="utf-8", errors="replace",
    )
    shutil.rmtree(stage, ignore_errors=True)
    return result.returncode == 0 and path.is_file()


def summary_rows(xlsx: Path) -> pd.DataFrame:
    return pd.read_excel(xlsx, sheet_name="Summary")


def collect_texts(widget) -> list[str]:
    texts: list[str] = []
    try:
        text = str(widget.cget("text"))
        if text:
            texts.append(text)
    except Exception:
        pass
    for child in widget.winfo_children():
        texts.extend(collect_texts(child))
    return texts


def scenario_parser() -> None:
    print("-" * 74)
    pairs = core.parse_selective_pairs("A00123 3")
    check("解析：空格分隔 A00123 3", pairs == [("A00123", "3")], str(pairs))

    pairs = core.parse_selective_pairs("A00123,3\nA00123，5；A00234\t6")
    check("解析：逗号/换行/分号/制表符多组",
          pairs == [("A00123", "3"), ("A00123", "5"), ("A00234", "6")],
          str(pairs))

    pairs = core.parse_selective_pairs("A00123 3, A00124 4、A00125 5")
    check("解析：一行多组未带标签（逗号/顿号/空格分隔）",
          pairs == [("A00123", "3"), ("A00124", "4"), ("A00125", "5")], str(pairs))

    pairs = core.parse_selective_pairs("批号：A00123 片号：3\n批号:A00234 片号:6")
    check("解析：带「批号：」「片号：」标签（全角/半角冒号）",
          pairs == [("A00123", "3"), ("A00234", "6")], str(pairs))

    pairs = core.parse_selective_pairs("“批号：A00123 片号：3”和“批号：A00123 片号：5”")
    check("解析：同一行用「和」连接的多组带标签数据",
          pairs == [("A00123", "3"), ("A00123", "5")], str(pairs))

    pairs = core.parse_selective_pairs("片号：6 批号：A00234")
    check("解析：片号在前、批号在后也支持", pairs == [("A00234", "6")], str(pairs))

    pairs = core.parse_selective_pairs("a00123 3\nA00123 3\nA00123 5")
    check("解析：批号/片号大小写不敏感去重并保持顺序",
          pairs == [("a00123", "3"), ("A00123", "5")], str(pairs))

    check("解析：空白输入返回空列表", core.parse_selective_pairs("  \n； ") == [])

    errors = []
    for bad in ["A00123", "批号：A00123", "A/1 3", "A00123 片号：3 abc"]:
        try:
            core.parse_selective_pairs(bad)
        except ValueError as exc:
            errors.append("指定批号/片号格式有误" in str(exc))
    check("解析：缺项/非法字符/多余内容抛出明确错误", all(errors), str(errors))


def scenario_core_basic() -> None:
    print("-" * 74)
    base = WORK / "basic"
    zip_path = make_zip(base / "LOT_MIX.zip", [
        ("SNP/A00123/WAFER/3/A00123_3_12_7.s4p", SAMPLE.read_bytes()),
        ("SNP/A00123/WAFER/3/A00123_3_13_7.s4p", SAMPLE_B.read_bytes()),
        ("SNP/A00123/WAFER/5/A00123_5_12_7.s4p", SAMPLE.read_bytes()),
        ("SNP/A00234/6/A00234_6_12_7.s4p", SAMPLE.read_bytes()),
        ("SNP/A00234/7/A00234_7_12_7.s4p", SAMPLE.read_bytes()),
        ("SNP/A00123/A00123_9_12_7.s4p", SAMPLE.read_bytes()),
        ("SNP/A00123/WAFER/3/readme.txt", b"not snp"),
    ])
    apply_settings()
    report = core.run_analysis(
        [str(zip_path)],
        selective_pairs=[
            ("A00123", "3"), ("A00123", "5"), ("A00234", "6"),
            ("A00234", "8"), ("B99999", "1"),
        ],
    )
    sel = report.get("selective") or {}
    check("基础：3 个命中组合处理成功、2 组未找到",
          report["status"] == "success" and report["group_count"] == 3
          and report["succeeded_groups"] == 3 and len(sel.get("missing", [])) == 2,
          f"status={report['status']} groups={report['group_count']} missing={len(sel.get('missing', []))}")
    check("基础：只处理命中片号下的文件（合计 4 个）",
          report["total"] == 4 and report["success"] == 4 and report["failed"] == 0,
          f"total={report['total']} success={report['success']} failed={report['failed']}")

    names = sorted(Path(p).name for p in report["output_paths"])
    check("基础：每个 Excel 以「批号_片号.xlsx」命名",
          names == ["A00123_3.xlsx", "A00123_5.xlsx", "A00234_6.xlsx"], str(names))
    check("基础：默认输出到压缩包所在文件夹",
          all(Path(p).parent == base for p in report["output_paths"]),
          str([str(Path(p).parent) for p in report["output_paths"]]))

    df3 = summary_rows(base / "A00123_3.xlsx")
    df5 = summary_rows(base / "A00123_5.xlsx")
    df6 = summary_rows(base / "A00234_6.xlsx")
    check("基础：A00123_3 仅含片号 3 下的 2 个文件",
          len(df3) == 2 and df3["wafer_id"].astype(str).tolist() == ["3", "3"]
          and df3["源文件名"].str.contains("/WAFER/3/").all(),
          df3["源文件名"].tolist())
    check("基础：A00123_5 / A00234_6 各 1 个文件，片号列为输入片号",
          len(df5) == 1 and len(df6) == 1
          and df5["wafer_id"].astype(str).tolist() == ["5"]
          and df6["wafer_id"].astype(str).tolist() == ["6"],
          f"{len(df5)}/{len(df6)}")
    check("基础：未命中片号(7)与批号直属文件(9)不会混入",
          not (base / "A00234_7.xlsx").exists()
          and not list(base.glob("A00123_9*")))

    found = sel.get("found", [])
    check("基础：命中列表按输入顺序记录批号/片号/文件数/压缩包",
          [(f["lot"], f["wafer"], f["file_count"], f["status"]) for f in found]
          == [("A00123", "3", 2, "success"), ("A00123", "5", 1, "success"),
              ("A00234", "6", 1, "success")]
          and all(Path(f["archives"][0]) == zip_path for f in found),
          str([(f["lot"], f["wafer"], f["file_count"]) for f in found]))

    missing = { (m["lot"], m["wafer"]): m["reason"] for m in sel.get("missing", []) }
    check("基础：区分「批号存在但片号不存在」与「批号不存在」",
          missing.get(("A00234", "8"), "").startswith("找到批号文件夹「A00234」")
          and "未找到片号文件夹「8」" in missing.get(("A00234", "8"), "")
          and missing.get(("B99999", "1"), "") == "未找到批号文件夹「B99999」",
          str(missing))
    check("基础：未找到原因同步写入 errors",
          any("B99999" in e and "未找到批号文件夹" in e for e in report["errors"])
          and any("A00234" in e and "未找到片号文件夹「8」" in e for e in report["errors"]),
          str(report["errors"]))

    miss_path = Path(sel.get("missing_output_path") or "")
    check("基础：生成未找到记录表（含 2 行及原因）",
          miss_path.is_file() and miss_path.name.startswith("指定重刷_未找到_")
          and miss_path.parent == base,
          str(miss_path.name))
    if miss_path.is_file():
        mdf = pd.read_excel(miss_path, sheet_name="未找到")
        check("基础：未找到记录表列齐全（批号/片号/未找到原因）",
              list(mdf.columns) == ["批号", "片号", "未找到原因"]
              and len(mdf) == 2
              and set(zip(mdf["批号"].astype(str), mdf["片号"].astype(str)))
              == {("A00234", "8"), ("B99999", "1")},
              str(mdf.to_dict("records")))
    else:
        check("基础：未找到记录表列齐全（批号/片号/未找到原因）", False)

    # 普通模式对照：不传 selective_pairs 时按压缩包内「直接含 SNP 的子文件夹」拆组
    # SNP/A00123/WAFER/3、.../5、SNP/A00234/6、SNP/A00234/7、SNP/A00123 共 5 组 6 个文件
    normal_out = base / "normal_out"
    report2 = core.run_analysis([str(zip_path)], output_dir=str(normal_out), output_prefix="常规")
    normal_names = sorted(Path(p).name for p in report2["output_paths"])
    normal_rows = sum(
        len(pd.read_excel(p, sheet_name="Summary")) for p in report2["output_paths"]
    )
    check("基础：普通模式按压缩包内子文件夹拆成 5 组输出（合计 6 个文件）",
          report2["group_count"] == 5 and report2["total"] == 6 and normal_rows == 6
          and any(name.startswith("常规_3_") for name in normal_names)
          and any(name.startswith("常规_A00123_") for name in normal_names),
          f"groups={report2['group_count']} total={report2['total']} rows={normal_rows} names={normal_names}")
    check("基础：普通模式不含 selective 字段",
          "selective" not in report2)


def scenario_output_and_merge() -> None:
    print("-" * 74)
    base = WORK / "merge"
    zip_a = make_zip(base / "lotA" / "A00123.zip", [
        ("SNP/A00123/3/A00123_3_12_7.s4p", SAMPLE.read_bytes()),
        ("SNP/A00123/5/A00123_5_12_7.s4p", SAMPLE.read_bytes()),
    ])
    zip_b = make_zip(base / "lotB" / "A00123_extra.zip", [
        ("ROOT/A00123/3/A00123_3_13_7.s4p", SAMPLE_B.read_bytes()),
    ])
    tar_c = make_tar_gz(base / "lotC" / "deep.tar.gz", [
        ("TOP/L1/L2/SNP/A00300/SUB/3/NESTED/A00300_3_12_7.s4p", SAMPLE.read_bytes()),
        ("TOP/L1/L2/SNP/A00300/SUB/3/A00300_3_13_7.s4p", SAMPLE_B.read_bytes()),
        ("TOP/L1/L2/SNP/A00300/4/A00300_4_12_7.s4p", SAMPLE.read_bytes()),
    ])
    apply_settings()

    unified = base / "统一输出"
    report = core.run_analysis(
        [str(zip_a), str(zip_b), str(tar_c)],
        output_dir=str(unified),
        selective_pairs=[("A00123", "3"), ("A00300", "3")],
    )
    checks = sorted(Path(p).name for p in report["output_paths"])
    check("合并：输出路径指定后统一写到该目录，按 批号_片号 命名",
          checks == ["A00123_3.xlsx", "A00300_3.xlsx"]
          and all(Path(p).parent == unified for p in report["output_paths"]),
          str(checks))
    check("合并：不会在压缩包所在目录产生 Excel",
          not list(zip_a.parent.glob("*.xlsx"))
          and not list(zip_b.parent.glob("*.xlsx"))
          and not list(tar_c.parent.glob("*.xlsx")))
    a3 = summary_rows(unified / "A00123_3.xlsx")
    check("合并：同一批号/片号分布在 2 个压缩包时合并为 1 份 Excel（2 个文件）",
          len(a3) == 2 and report["group_count"] == 2 and report["total"] == 4,
          f"rows={len(a3)} groups={report['group_count']} total={report['total']}")
    found = report["selective"]["found"][0]
    check("合并：命中记录列出两个来源压缩包",
          len(found["archives"]) == 2 and found["file_count"] == 2,
          f"{found['archives']} file_count={found['file_count']}")
    deep = summary_rows(unified / "A00300_3.xlsx")
    check("tar.gz：任意层级批号文件夹 + 多层子目录下的片号文件夹 + 片号下嵌套目录",
          len(deep) == 2
          and deep["源文件名"].str.contains("/SUB/3/").all()
          and "/A00300/4/" not in "\n".join(deep["源文件名"].tolist()),
          deep["源文件名"].tolist())

    # 同一目录重复运行不覆盖旧结果，仍以 批号_片号 开头
    again = core.run_analysis(
        [str(zip_a)], output_dir=str(unified), selective_pairs=[("a00123", "3")],
    )
    second_name = Path(again["output_paths"][0]).name
    check("命名：重复运行不覆盖，自动追加 _2（批号/片号匹配大小写不敏感）",
          second_name == "a00123_3_2.xlsx"
          and (unified / "a00123_3_2.xlsx").is_file()
          and (unified / "A00123_3.xlsx").is_file(),
          second_name)
    again2 = core.run_analysis(
        [str(zip_a)], output_dir=str(unified), selective_pairs=[("a00123", "3")],
    )
    check("命名：再次运行追加 _3 保留全部历史结果",
          Path(again2["output_paths"][0]).name == "a00123_3_3.xlsx"
          and (unified / "A00123_3.xlsx").is_file(),
          Path(again2["output_paths"][0]).name)


def scenario_7z_and_empty() -> None:
    print("-" * 74)
    base = WORK / "seven"
    ok_7z = make_7z(base / "lot7.7z", "SNP", [
        ("A00400/3/A00400_3_12_7.s4p", SAMPLE.read_bytes()),
        ("A00400/5/A00400_5_12_7.s4p", SAMPLE.read_bytes()),
    ])
    check("7z：测试压缩包创建成功", ok_7z)
    apply_settings()
    if ok_7z:
        out7 = base / "out7"
        report = core.run_analysis(
            [str(base / "lot7.7z")], output_dir=str(out7),
            selective_pairs=[("A00400", "3")],
        )
        check("7z：包内二级/三级目录可被指定批号片号命中并单独输出",
              report["status"] == "success" and report["group_count"] == 1
              and report["total"] == 1
              and [Path(p).name for p in report["output_paths"]] == ["A00400_3.xlsx"],
              f"total={report['total']} outs={[Path(p).name for p in report['output_paths']]}")

    # 文件夹里只有目录但没有 SNP 文件：应报告「找到文件夹但没有 SNP」
    empty_zip = make_zip(base / "empty.zip", [
        ("SNP/A00500/3/", None),
        ("SNP/A00500/3/readme.txt", b"no snp here"),
    ])
    out_empty = base / "out_empty"
    report2 = core.run_analysis(
        [str(empty_zip)], output_dir=str(out_empty),
        selective_pairs=[("A00500", "3")],
    )
    miss = report2["selective"]["missing"]
    check("空文件夹：命中目录但无 SNP 文件时给出专门原因",
          report2["status"] == "no_data" and len(miss) == 1
          and "找到文件夹" in miss[0]["reason"] and "没有 SNP 文件" in miss[0]["reason"],
          miss[0]["reason"] if miss else "")
    miss_path = Path(report2["selective"].get("missing_output_path") or "")
    check("空文件夹：仍生成未找到记录表",
          miss_path.is_file() and miss_path.parent == out_empty,
          str(miss_path.name))

    # 只有普通文件夹数据源：明确提示指定重刷仅支持压缩包
    folder_only = WORK / "folder_only" / "WAFER01"
    folder_only.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(SAMPLE, folder_only / "WAFER01_site_1_1.s4p")
    report3 = core.run_analysis(
        [str(WORK / "folder_only")], selective_pairs=[("A00123", "3")],
    )
    miss3 = report3["selective"]["missing"]
    check("无压缩包：只选文件夹时提示指定重刷仅支持压缩包",
          report3["status"] == "no_data" and len(miss3) == 1
          and "仅支持压缩包" in miss3[0]["reason"],
          miss3[0]["reason"] if miss3 else "")

    # 同时选文件夹与压缩包：指定重刷只搜压缩包，不把文件夹里的 SNP 混进来
    zip_ok = make_zip(base / "onlyzip.zip", [
        ("SNP/A00600/3/A00600_3_12_7.s4p", SAMPLE.read_bytes()),
    ])
    out_mix = base / "out_mix"
    report4 = core.run_analysis(
        [str(WORK / "folder_only"), str(zip_ok)],
        output_dir=str(out_mix), selective_pairs=[("A00600", "3")],
    )
    df_mix = summary_rows(out_mix / "A00600_3.xlsx")
    check("混合数据源：指定重刷只处理压缩包内命中文件，忽略普通文件夹",
          report4["total"] == 1 and len(df_mix) == 1
          and "onlyzip.zip" in df_mix["源文件名"].iloc[0],
          df_mix["源文件名"].tolist())

    # 全部未找到：不产生命中 Excel，只产生未找到记录表，状态 no_data
    out_none = base / "out_none"
    report5 = core.run_analysis(
        [str(zip_ok)], output_dir=str(out_none),
        selective_pairs=[("ZZZ999", "1")],
    )
    check("全部未找到：status=no_data 且不生成命中 Excel",
          report5["status"] == "no_data" and report5["group_count"] == 0
          and not list(out_none.glob("A*.xlsx")),
          f"status={report5['status']}")
    check("全部未找到：未找到记录表照常生成并包含原因",
          Path(report5["selective"].get("missing_output_path", "")).is_file()
          and any("ZZZ999" in e for e in report5["errors"]),
          str(report5["errors"]))


def scenario_gui() -> None:
    print("-" * 74)
    reset_config()
    base = WORK / "gui"
    zip_path = make_zip(base / "GUILOT.zip", [
        ("SNP/A00123/3/A00123_3_12_7.s4p", SAMPLE.read_bytes()),
        ("SNP/A00123/3/A00123_3_13_7.s4p", SAMPLE_B.read_bytes()),
        ("SNP/A00234/6/A00234_6_12_7.s4p", SAMPLE.read_bytes()),
    ])
    gui_dir = base / "GUI输出"
    calls: list[tuple] = []
    orig_info = gui.messagebox.showinfo
    orig_warn = gui.messagebox.showwarning
    orig_err = gui.messagebox.showerror
    gui.messagebox.showinfo = lambda *a, **k: calls.append(("info", str(a[0]), str(a[1])))
    gui.messagebox.showwarning = lambda *a, **k: calls.append(("warning", str(a[0]), str(a[1])))
    gui.messagebox.showerror = lambda *a, **k: calls.append(("error", str(a[0]), str(a[1])))

    def wait_idle(root, app, timeout=120.0):
        deadline = time.time() + timeout
        while app.running and time.time() < deadline:
            root.update()
            time.sleep(0.02)
        for _ in range(50):
            root.update()
            time.sleep(0.02)

    root = tk.Tk()
    root.withdraw()
    app = gui.SnpGuiProApp(root)
    try:
        check("GUI：存在指定批号/片号重刷复选框与多行输入框",
              hasattr(app, "selective_enabled_var")
              and hasattr(app, "selective_check")
              and hasattr(app, "selective_text")
              and not app.selective_enabled_var.get()
              and app._get_selective_text() == "")
        check("GUI：指定重刷控件纳入运行中禁用列表",
              any(item[0] is app.selective_check for item in app.controls_to_disable
                  if isinstance(item, tuple))
              and any(item[0] is app.selective_text for item in app.controls_to_disable
                      if isinstance(item, tuple)))
        joined_text = " ".join(collect_texts(root))
        check("GUI：界面包含示例提示与 批号_片号.xlsx 命名说明",
              "每行一组：批号 片号" in joined_text
              and "批号_片号.xlsx" in joined_text
              and "仅作用于「开始处理」" in joined_text)

        app._add_paths([str(zip_path)])
        app.output_path_var.set(str(gui_dir))
        app.output_dir = None

        # 开启但未填写 -> 提示
        app.selective_enabled_var.set(True)
        app._set_selective_text("   ")
        calls.clear()
        app.start_processing()
        check("GUI：勾选指定重刷但未填写时拦截提示",
              not app.running and calls and calls[-1][0] == "warning"
              and calls[-1][1] == "未填写批号/片号",
              str(calls[-1:])[:120])

        # 格式错误 -> 报错
        app._set_selective_text("A00123")
        calls.clear()
        app.start_processing()
        check("GUI：批号/片号格式错误时弹窗报错且不启动",
              not app.running and calls and calls[-1][0] == "error"
              and calls[-1][1] == "指定批号/片号有误" and "应为「批号 片号」" in calls[-1][2],
              str(calls[-1:])[:160])

        # 勾选指定重刷时，扩展重刷不执行
        calls.clear()
        app.start_ext_processing()
        check("GUI：勾选指定重刷时扩展重刷给出提示并中止",
              not app.running and calls and calls[-1][0] == "warning"
              and calls[-1][1] == "指定重刷仅用于「开始处理」",
              str(calls[-1:])[:140])

        # 正常指定重刷
        text = "批号：A00123 片号：3\nA00234 6\nB99999 1"
        app._set_selective_text(text)
        calls.clear()
        app.start_processing()
        wait_idle(root, app)
        outs = sorted(p.name for p in gui_dir.glob("*.xlsx"))
        check("GUI：按 批号_片号 输出命中结果并生成未找到记录表",
              "A00123_3.xlsx" in outs and "A00234_6.xlsx" in outs
              and any(name.startswith("指定重刷_未找到_") for name in outs)
              and len(outs) == 3,
              str(outs))
        check("GUI：未在压缩包目录产生结果 Excel",
              not list(base.glob("*.xlsx")))
        check("GUI：完成弹窗说明部分未找到并列出未命中的批号",
              calls and calls[-1][0] == "warning"
              and calls[-1][1] == "指定重刷完成（部分未找到或写入失败）"
              and "B99999" in calls[-1][2]
              and "未找到批号文件夹「B99999」" in calls[-1][2]
              and "A00234_6.xlsx" in calls[-1][2],
              str(calls[-1:])[:300])
        log_text = app.log_text.get("1.0", "end")
        check("GUI：日志逐组列出命中输出与未找到原因",
              "指定批号/片号重刷结果" in log_text
              and "批号 A00123 / 片号 3" in log_text
              and "未找到批号文件夹「B99999」" in log_text
              and "A00234_6.xlsx" in log_text,
              "")
        check("GUI：状态栏汇总找到/未找到组数",
              "找到 2/3 组" in app.status_var.get()
              and "未找到 1 组" in app.status_var.get(),
              app.status_var.get())
        check("GUI：处理完成后可打开输出目录且指向指定输出目录",
              app.last_output_dir is not None
              and app.last_output_dir.resolve() == gui_dir.resolve())

        # 关闭窗口自动保存配置，重启恢复勾选状态与批号/片号文本
        app.on_close()
        root = tk.Tk()
        root.withdraw()
        app2 = gui.SnpGuiProApp(root)
        check("GUI：配置自动保存并在下次启动恢复指定重刷开关与输入内容",
              app2.selective_enabled_var.get()
              and app2._get_selective_text().strip() == text.strip(),
              repr(app2._get_selective_text()[:60]))
        app2.on_close()
        root = None
    finally:
        if root is not None:
            try:
                root.destroy()
            except Exception:
                pass
        gui.messagebox.showinfo = orig_info
        gui.messagebox.showwarning = orig_warn
        gui.messagebox.showerror = orig_err


def remove_work() -> None:
    for _ in range(15):
        try:
            if WORK.exists():
                shutil.rmtree(WORK)
            return
        except OSError:
            time.sleep(0.2)
    print(f"提示：临时目录未能自动删除，可手动清理 {WORK}")


def main() -> int:
    OUT.mkdir(parents=True, exist_ok=True)
    if WORK.exists():
        shutil.rmtree(WORK, ignore_errors=True)
    WORK.mkdir(parents=True, exist_ok=True)
    reset_config()

    print("=" * 74)
    scenario_parser()
    scenario_core_basic()
    scenario_output_and_merge()
    scenario_7z_and_empty()
    scenario_gui()
    print("=" * 74)

    failed = [name for name, ok, _ in RESULTS if not ok]
    print(f"合计 {len(RESULTS)} 项，通过 {len(RESULTS) - len(failed)}，失败 {len(failed)}")
    for name in failed:
        print("  ✗", name)
    remove_work()
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
