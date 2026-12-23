# -*- coding: utf-8 -*-
"""
实虚部（Re/Im）独立重刷模块。

参考射频 S 参数的复数原理：
    S = Re + j·Im = |S|·e^(jφ)
    · DB 格式（dB, φ）：|S| = 10^(dB/20)，Re = |S|·cosφ，Im = |S|·sinφ
    · MA 格式（M, φ） ：Re = M·cosφ，Im = M·sinφ
    · RI 格式（Re, Im）：直接取原值，同时换算出幅度与相位
  相位按 Touchstone 约定为角度制；0 幅度时的 dB 仍按核心层 ZERO_MAGNITUDE_DB 记。

判定口径：频段内逐点管控
    每个配置项给出 S 参数、频段、实部上下限、虚部上下限（留空的一端不管）。
    频段内所有扫描点都落在限内才算该项 PASS（上/下限均含边界，与核心层
    judge_spec 完全一致）；实部、虚部各出一个判定，任一为 FAIL 则该项 FAIL；
    任一项 FAIL 则文件总体判定 FAIL。限全部留空时只输出数值，不做判定。

与正常 SNP 重刷、dBINT / 群时延模块完全分开：
独立配置、独立按钮「开始实虚部重刷」、独立 Excel
（REIM_Wafer_Summary / REIM_Summary / REIM_Detail / Failed_Files）。
"""

from __future__ import annotations

import logging
import math
from datetime import datetime
from pathlib import Path
from typing import Callable

import pandas as pd

import snp_core_pro as core
import snp_ext_pro as ext_core
import snp_vfs

# ============================================================================
# 配置区
# ============================================================================

DEFAULT_REIM_ROWS: list[dict] = [
    {
        "name": "REIM1",
        "s_param": "S31",
        "start_mhz": "4000",
        "end_mhz": "4400",
        "re_lower": "",
        "re_upper": "",
        "im_lower": "",
        "im_upper": "",
    },
]

REIM_ITEMS: list[dict] = [dict(row) for row in DEFAULT_REIM_ROWS]

REIM_DETAIL_COLUMNS = [
    "源文件名", "wafer_id", "die_x", "die_y",
    "项目", "S参数", "频率_MHz",
    "实部", "虚部", "幅度", "幅度_dB", "相位_deg",
    "实部判定", "虚部判定",
]

SUMMARY_BASE_COLUMNS = list(ext_core.SUMMARY_BASE_COLUMNS)
FAILED_COLUMNS = list(ext_core.FAILED_COLUMNS)
WAFER_COLUMNS = list(ext_core.WAFER_COLUMNS)

PARAMETER_PATTERN = ext_core.PARAMETER_PATTERN


# ============================================================================
# 配置校验
# ============================================================================

def _spec_limits(item: dict, name: str, part: str) -> tuple[float | None, float | None]:
    """读取并校验实部 / 虚部的 Spec 上下限（都可留空）。"""
    lower = ext_core._optional_float(
        item.get(f"{part}_lower"), f"实虚部项目 {name} 的{_part_label(part)} Spec 下限"
    )
    upper = ext_core._optional_float(
        item.get(f"{part}_upper"), f"实虚部项目 {name} 的{_part_label(part)} Spec 上限"
    )
    if lower is not None and upper is not None and lower > upper:
        raise ValueError(
            f"实虚部项目 {name} 的{_part_label(part)} Spec 下限不能大于上限"
        )
    return lower, upper


def _part_label(part: str) -> str:
    return "实部" if part == "re" else "虚部"


def normalize_reim_items(items: list[dict] | None) -> list[dict]:
    """校验并规范化实虚部配置项。"""
    normalized: list[dict] = []
    names: set[str] = set()
    for index, item in enumerate(items or [], start=1):
        if not isinstance(item, dict):
            raise ValueError(f"第 {index} 个实虚部配置项必须是字典")
        name = str(item.get("name") or "").strip() or f"REIM{index}"
        if name in names:
            raise ValueError(f"实虚部项目名称重复：{name}")
        names.add(name)

        label = str(item.get("s_param") or "").strip().upper()
        if not PARAMETER_PATTERN.match(label):
            raise ValueError(
                f"实虚部项目 {name} 的 S 参数应为 S11~S88，例如 S31：{label or '（空）'}"
            )
        start = ext_core._required_float(
            item.get("start_mhz"), f"实虚部项目 {name} 的起始频率"
        )
        end = ext_core._required_float(
            item.get("end_mhz"), f"实虚部项目 {name} 的结束频率"
        )
        if start >= end:
            raise ValueError(f"实虚部项目 {name} 的起始频率必须小于结束频率")

        re_lower, re_upper = _spec_limits(item, name, "re")
        im_lower, im_upper = _spec_limits(item, name, "im")

        normalized.append({
            "name": name,
            "s_param": label,
            "start_mhz": start,
            "end_mhz": end,
            "re_lower": re_lower,
            "re_upper": re_upper,
            "im_lower": im_lower,
            "im_upper": im_upper,
        })
    return normalized


def default_reim_settings() -> dict:
    """实虚部模块默认配置（用于自检/测试）。"""
    return {"REIM_ITEMS": [dict(row) for row in DEFAULT_REIM_ROWS]}


def apply_reim_settings(settings: dict) -> None:
    """把 GUI 配置写入模块级变量。"""
    global REIM_ITEMS
    items = settings.get("REIM_ITEMS")
    REIM_ITEMS = [
        dict(row) for row in (DEFAULT_REIM_ROWS if items is None else items)
    ]


def validate_reim_configuration() -> None:
    """校验实虚部配置；供「开始实虚部重刷」前调用。"""
    items = normalize_reim_items(REIM_ITEMS)
    if not items:
        raise ValueError("已启用实虚部重刷，但实虚部配置列表为空")


def _build_reim_plan() -> dict:
    """预计算本次实虚部重刷的规范化计划。"""
    validate_reim_configuration()
    items = normalize_reim_items(REIM_ITEMS)
    labels: list[str] = []
    for item in items:
        if item["s_param"] not in labels:
            labels.append(item["s_param"])
    return {"items": items, "labels": labels}


def _reim_prefix(item: dict) -> str:
    return f"REIM_{item['name']}_{item['s_param']}"


def get_reim_summary_columns(plan: dict) -> list[str]:
    columns = list(SUMMARY_BASE_COLUMNS)
    for item in plan["items"]:
        prefix = _reim_prefix(item)
        columns.extend([
            f"{prefix}_Re最大", f"{prefix}_Re最小", f"{prefix}_Re判定",
            f"{prefix}_Im最大", f"{prefix}_Im最小", f"{prefix}_Im判定",
        ])
    return columns


# ============================================================================
# 实虚部计算
# ============================================================================

def _combine_verdicts(*verdicts: str) -> str:
    """实部 / 虚部两个判定合并：任一 FAIL 即 FAIL；有 PASS 即 PASS；否则空。"""
    if "FAIL" in verdicts:
        return "FAIL"
    if "PASS" in verdicts:
        return "PASS"
    return ""


def _sub_verdicts_for_failure(item: dict) -> tuple[str, str]:
    """项目无法计算时的实部/虚部判定：设置了对应限值就判 FAIL，否则留空。"""
    re_verdict = (
        "FAIL" if item["re_lower"] is not None or item["re_upper"] is not None else ""
    )
    im_verdict = (
        "FAIL" if item["im_lower"] is not None or item["im_upper"] is not None else ""
    )
    return re_verdict, im_verdict


def compute_reim_item(freqs: list[float], re_values: list[float],
                      im_values: list[float], item: dict) -> tuple[dict, list[dict]]:
    """
    计算单个实虚部项目在频段内的数值与判定（频段内逐点管控）。

    返回 (汇总字典, 频段内逐点明细列表)。
    汇总字典字段：re_max / re_min / im_max / im_min / re_verdict / im_verdict。
    """
    if not (len(freqs) == len(re_values) == len(im_values)):
        raise ValueError("频率与实部/虚部数据长度不一致")

    eps = 1e-7
    indices = [
        i for i, f in enumerate(freqs)
        if item["start_mhz"] - eps <= f <= item["end_mhz"] + eps
    ]
    if not indices:
        raise ValueError(
            f"频段 {item['start_mhz']:g}~{item['end_mhz']:g} MHz 内没有扫描点"
        )

    points: list[dict] = []
    re_verdicts: list[str] = []
    im_verdicts: list[str] = []
    for i in indices:
        real = re_values[i]
        imag = im_values[i]
        re_verdict = core.judge_spec(real, item["re_lower"], item["re_upper"])
        im_verdict = core.judge_spec(imag, item["im_lower"], item["im_upper"])
        magnitude = math.hypot(real, imag)
        magnitude_db = (
            core.ZERO_MAGNITUDE_DB if magnitude <= 0
            else 20.0 * math.log10(magnitude)
        )
        phase = math.degrees(math.atan2(imag, real)) if (real or imag) else 0.0
        points.append({
            "freq_mhz": freqs[i],
            "re": real,
            "im": imag,
            "mag": magnitude,
            "mag_db": magnitude_db,
            "phase": phase,
            "re_verdict": re_verdict,
            "im_verdict": im_verdict,
        })
        re_verdicts.append(re_verdict)
        im_verdicts.append(im_verdict)

    def _overall(verdicts: list[str]) -> str:
        if "FAIL" in verdicts:
            return "FAIL"
        if "PASS" in verdicts:
            return "PASS"
        return ""

    result = {
        "re_max": max(p["re"] for p in points),
        "re_min": min(p["re"] for p in points),
        "im_max": max(p["im"] for p in points),
        "im_min": min(p["im"] for p in points),
        "re_verdict": _overall(re_verdicts),
        "im_verdict": _overall(im_verdicts),
    }
    return result, points


# ============================================================================
# 批处理
# ============================================================================

def _wafer_id_of(entry: snp_vfs.SnpSourceFile) -> str:
    path = getattr(entry, "wafer_path", "") or entry.relative_path
    return core.detect_wafer_id(path)


def _empty_row(plan: dict) -> dict:
    row = {
        "源文件名": "",
        "wafer_id": "",
        "die_x": None,
        "die_y": None,
        "解析状态": "解析失败",
        "总体判定": "",
        "备注": "",
    }
    for item in plan["items"]:
        prefix = _reim_prefix(item)
        row[f"{prefix}_Re最大"] = None
        row[f"{prefix}_Re最小"] = None
        row[f"{prefix}_Re判定"] = ""
        row[f"{prefix}_Im最大"] = None
        row[f"{prefix}_Im最小"] = None
        row[f"{prefix}_Im判定"] = ""
    return row


def _failed_row(source_name: str, wafer_id: str, module: str,
                reason: str) -> dict:
    return {
        "文件路径": source_name,
        "wafer_id": wafer_id,
        "模块": module,
        "失败原因": reason,
    }


def process_reim_files(files: list[snp_vfs.SnpSourceFile], plan: dict,
                       progress: Callable[[int, int, str], None] | None = None
                       ) -> tuple[list[dict], list[dict], list[dict]]:
    """
    处理一组实虚部重刷文件。

    返回 (results, reim_details, failures)。
    """
    results: list[dict] = []
    details: list[dict] = []
    failures: list[dict] = []
    total = len(files)

    for index, entry in enumerate(files, 1):
        source_name = entry.display_path
        wafer_id = _wafer_id_of(entry)
        if progress:
            progress(index, total, source_name)

        row = _empty_row(plan)
        row["源文件名"] = source_name
        row["wafer_id"] = wafer_id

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
            freqs, re_by_label, im_by_label = ext_core.parse_traces_reim(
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
        item_verdicts: list[str] = []

        for item in plan["items"]:
            label = item["s_param"]
            prefix = _reim_prefix(item)
            if label in invalid_reasons:
                re_v, im_v = _sub_verdicts_for_failure(item)
                reason = (
                    f"实虚部项目 {item['name']}（{label}）失败："
                    f"{invalid_reasons[label]}"
                )
                failures.append(_failed_row(source_name, wafer_id, "实虚部", reason))
                row[f"{prefix}_Re判定"] = re_v
                row[f"{prefix}_Im判定"] = im_v
                item_verdict = _combine_verdicts(re_v, im_v)
                if item_verdict:
                    item_verdicts.append(item_verdict)
                    notes.append(f"实虚部 {item['name']} 无法计算判 FAIL")
                continue
            try:
                result, points = compute_reim_item(
                    freqs, re_by_label[label], im_by_label[label], item
                )
                re_v, im_v = result["re_verdict"], result["im_verdict"]
                row[f"{prefix}_Re最大"] = result["re_max"]
                row[f"{prefix}_Re最小"] = result["re_min"]
                row[f"{prefix}_Re判定"] = re_v
                row[f"{prefix}_Im最大"] = result["im_max"]
                row[f"{prefix}_Im最小"] = result["im_min"]
                row[f"{prefix}_Im判定"] = im_v
                item_verdict = _combine_verdicts(re_v, im_v)
                if item_verdict:
                    item_verdicts.append(item_verdict)
                evaluated += 1
                for point in points:
                    details.append({
                        "源文件名": source_name,
                        "wafer_id": wafer_id,
                        "die_x": die_x,
                        "die_y": die_y,
                        "项目": item["name"],
                        "S参数": label,
                        "频率_MHz": point["freq_mhz"],
                        "实部": point["re"],
                        "虚部": point["im"],
                        "幅度": point["mag"],
                        "幅度_dB": point["mag_db"],
                        "相位_deg": point["phase"],
                        "实部判定": point["re_verdict"],
                        "虚部判定": point["im_verdict"],
                    })
            except Exception as exc:
                re_v, im_v = _sub_verdicts_for_failure(item)
                reason = f"实虚部项目 {item['name']}（{label}）失败：{exc}"
                failures.append(_failed_row(source_name, wafer_id, "实虚部", reason))
                row[f"{prefix}_Re判定"] = re_v
                row[f"{prefix}_Im判定"] = im_v
                item_verdict = _combine_verdicts(re_v, im_v)
                if item_verdict:
                    item_verdicts.append(item_verdict)
                    notes.append(f"实虚部 {item['name']} 无法计算判 FAIL")

        row["总体判定"] = (
            "FAIL" if "FAIL" in item_verdicts
            else ("PASS" if item_verdicts else "")
        )
        if evaluated:
            row["解析状态"] = "成功"
        else:
            row["解析状态"] = "失败"
            notes.append("所有实虚部测试项均未能计算")
        summary_bits = [
            f"{port_count}端口",
            f"S参数 {','.join(valid_labels)}",
            f"实虚部 {len(plan['items'])} 项",
        ]
        row["备注"] = "；".join(summary_bits + notes)
        results.append(row)

    return results, details, failures


def export_reim_excel(results: list[dict], details: list[dict],
                      failures: list[dict], output_path: Path, plan: dict) -> None:
    """导出实虚部独立 Excel：REIM_Wafer_Summary / REIM_Summary / REIM_Detail / Failed_Files。"""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    failed_df = pd.DataFrame(failures or [], columns=FAILED_COLUMNS)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        pd.DataFrame(
            ext_core.build_wafer_stats(results, "总体判定"),
            columns=WAFER_COLUMNS,
        ).to_excel(writer, sheet_name="REIM_Wafer_Summary", index=False)
        pd.DataFrame(
            results, columns=get_reim_summary_columns(plan)
        ).to_excel(writer, sheet_name="REIM_Summary", index=False)
        pd.DataFrame(
            details or [], columns=REIM_DETAIL_COLUMNS
        ).to_excel(writer, sheet_name="REIM_Detail", index=False)
        failed_df.to_excel(writer, sheet_name="Failed_Files", index=False)
        ext_core._autofit_columns(writer)

    logging.info("实虚部重测 Excel 写入成功：%s", output_path)


def _aggregate_verdict(results: list[dict]) -> tuple[int, int, float | None]:
    judged = sum(1 for r in results if r.get("总体判定") in {"PASS", "FAIL"})
    passed = sum(1 for r in results if r.get("总体判定") == "PASS")
    yield_pct = round(passed / judged * 100, 3) if judged else None
    return judged, passed, yield_pct


def run_reim_analysis(paths: list[str], output_dir: Path | None = None,
                      output_prefix: str = "实虚部重测结果",
                      recursive: bool = True,
                      progress: Callable[[int, int, str], None] | None = None,
                      group_progress: Callable[
                          [int, int, str, str, int, int], None
                      ] | None = None) -> dict:
    """
    实虚部（Re/Im）独立重刷入口。

    与 core.run_analysis / ext.run_ext_analysis 相同的自动分组与输出策略：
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
            "reim_item_count": 0, "failure_count": 0,
        }

    plan = _build_reim_plan()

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
        prefix = str(output_prefix or "实虚部重测结果").strip() or "实虚部重测结果"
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

            results, reim_details, failures = process_reim_files(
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
            judged, passed, yield_pct = _aggregate_verdict(results)

            try:
                target_dir.mkdir(parents=True, exist_ok=True)
                out_path = core._unique_output_path(target_dir, stem, used_paths)
                export_reim_excel(results, reim_details, failures, out_path, plan)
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
                "failure_count": len(failures),
            })
            _notify_group(gi, total_units, group.label, "done", overall_done, total_files)

            del results, reim_details, failures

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
            "reim_item_count": len(plan["items"]),
            "failure_count": sum(g.get("failure_count", 0) for g in group_reports),
        }
