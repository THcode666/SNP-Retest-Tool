# -*- coding: utf-8 -*-
"""
生成模拟 SNP（Touchstone）数据，用于功能验证与现场演示。

运行：python make_mock_snp.py

产物：
  示例数据/       合格片、超标片、GB18030 中文注释片 —— 可直接拖进工具跑通
  示例数据_异常/  损坏文件、缺 die 坐标、双端口文件 —— 验证失败提示是否清楚

所有数据均为程序合成，不含任何真实测试信息。
"""

from __future__ import annotations

import math
import random
import shutil
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "示例数据"
ABNORMAL = ROOT / "示例数据_异常"

PORTS = 4
START_MHZ = 3600.0
END_MHZ = 4500.0
STEP_MHZ = 1.0

# 频段内目标插损（dB）：-4 / -3 合格，-15 触发 Spec FAIL
GOOD_S31, GOOD_S32 = -4.0, -3.0
BAD_S31 = -15.0


def _mag(out_port: int, in_port: int, freq: float, s31: float, s32: float,
         rng: random.Random) -> float:
    if out_port == in_port:
        return -18.0 + rng.uniform(-0.5, 0.5)
    if (out_port, in_port) == (3, 1):
        base = s31 if 4000 <= freq <= 4400 else -12.0
        return base + math.sin(freq / 37.0) * 0.8 + rng.uniform(-0.2, 0.2)
    if (out_port, in_port) == (3, 2):
        base = s32 if 3700 <= freq <= 3900 else -10.0
        return base + math.cos(freq / 41.0) * 0.8 + rng.uniform(-0.2, 0.2)
    return -28.0 + rng.uniform(-2.0, 2.0)


def dump_snp(path: Path, s31: float, s32: float, seed: int,
             encoding: str = "utf-8") -> None:
    """写一个 4 端口完整矩阵的 Touchstone 文件。"""
    rng = random.Random(seed)
    lines = [
        "! 模拟 SNP 数据，仅用于功能验证，不含任何真实测试信息",
        "! mock data for validation only",
        "# MHZ S DB R 50",
    ]
    count = int(round((END_MHZ - START_MHZ) / STEP_MHZ))
    for i in range(count + 1):
        freq = START_MHZ + i * STEP_MHZ
        values: list[str] = []
        for out_port in range(1, PORTS + 1):
            for in_port in range(1, PORTS + 1):
                values.extend([
                    f"{_mag(out_port, in_port, freq, s31, s32, rng):.4f}",
                    f"{rng.uniform(-180.0, 180.0):.2f}",
                ])
        lines.append(f"{freq:.6f} " + " ".join(values))
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(("\n".join(lines) + "\n").encode(encoding, errors="replace"))


def dump_s2p(path: Path, seed: int) -> None:
    """双端口文件：用来验证 S31/S32 配置遇到 2 端口时的报错是否清楚。"""
    rng = random.Random(seed)
    lines = ["! 双端口模拟数据（仅验证报错路径）", "# MHZ S DB R 50"]
    for i in range(0, 901):
        freq = START_MHZ + i * STEP_MHZ
        lines.append(
            f"{freq:.6f} {-0.5 + rng.uniform(-0.2, 0.2):.4f} "
            f"{rng.uniform(-180, 180):.2f} "
            f"{-30.0 + rng.uniform(-1, 1):.4f} {rng.uniform(-180, 180):.2f}"
        )
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> int:
    for folder in (DATA, ABNORMAL):
        if folder.exists():
            shutil.rmtree(folder)

    # 合格片：全部 die 的 S31 / S32 都在 Spec 内
    dump_snp(DATA / "WAFER01" / "WAFER01_site_12_7.s4p", GOOD_S31, GOOD_S32, 1)
    dump_snp(DATA / "WAFER01" / "WAFER01_site_13_7.s4p", GOOD_S31, GOOD_S32, 2)
    dump_snp(DATA / "WAFER01" / "WAFER01_site_14_7.s4p", GOOD_S31, GOOD_S32, 3)

    # 混良率片：12_7 合格，13_7 的 S31 掉到 -15 dB（FAIL）
    dump_snp(DATA / "WAFER02" / "WAFER02_site_12_7.s4p", GOOD_S31, GOOD_S32, 4)
    dump_snp(DATA / "WAFER02" / "WAFER02_site_13_7.s4p", BAD_S31, GOOD_S32, 5)

    # GB18030 中文注释：验证编码兜底
    dump_snp(DATA / "WAFER05" / "WAFER05_site_30_5.s4p",
             GOOD_S31, GOOD_S32, 7, encoding="gb18030")

    # 异常样本 1：内容损坏（截断）
    corrupt = ABNORMAL / "WAFER03" / "WAFER03_site_20_9.s4p"
    corrupt.parent.mkdir(parents=True, exist_ok=True)
    corrupt.write_text("# MHZ S DB R 50\n4000.0 1 2 3\n", encoding="utf-8")

    # 异常样本 2：文件名缺 die 坐标
    dump_snp(ABNORMAL / "WAFER04" / "WAFER04_nocoord.s4p", GOOD_S31, GOOD_S32, 6)

    # 异常样本 3：双端口文件
    dump_s2p(ABNORMAL / "WAFER06" / "WAFER06_site_1_1.s2p", 8)

    for folder in (DATA, ABNORMAL):
        files = sorted(p for p in folder.rglob("*.s*p"))
        print(f"{folder.name}：{len(files)} 个文件")
        for p in files:
            print("   ", p.relative_to(folder))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
