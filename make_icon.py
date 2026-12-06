# -*- coding: utf-8 -*-
"""
生成软件图标：SNP 波形 + 右下角扳手。

高分辨率超采样绘制，输出多尺寸 ICO（供 EXE 与窗口标题栏）与 PNG 预览。
不依赖外部素材，纯代码绘制。
"""

from __future__ import annotations

import math
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter

BASE = 512
SS = 4
SIZE = BASE * SS


def lerp(a, b, t):
    return a + (b - a) * t


def bg_gradient(size: int) -> Image.Image:
    """深蓝黑对角渐变背景。"""
    img = Image.new("RGBA", (size, size))
    px = img.load()
    top = (14, 27, 46)
    bottom = (10, 18, 34)
    for y in range(size):
        t = y / size
        r = int(lerp(top[0], bottom[0], t))
        g = int(lerp(top[1], bottom[1], t))
        b = int(lerp(top[2], bottom[2], t))
        for x in range(size):
            px[x, y] = (r, g, b, 255)
    return img


def draw_wave(layer: Image.Image, size: int) -> None:
    """绘制带通型 S 参数波形（S21 插损曲线）及淡色填充。"""
    d = ImageDraw.Draw(layer, "RGBA")
    s = size / BASE

    x0, x1 = 58 * s, 430 * s
    y_high, y_low = 168 * s, 320 * s
    pass_start, pass_end = 150 * s, 322 * s

    def sigmoid(t):
        return 1.0 / (1.0 + math.exp(-t))

    def wave_y(x):
        # 上升沿 / 通带 / 下降沿
        rise = sigmoid((x - pass_start) / (11 * s))
        fall = 1.0 - sigmoid((x - pass_end) / (13 * s))
        envelope = rise * fall
        # 通带内轻微 ripple，阻带内小噪声
        ripple = 5 * s * math.sin((x - pass_start) / (9 * s)) * envelope
        noise = 2.2 * s * math.sin(x / (4 * s)) * (1 - envelope)
        return lerp(y_low, y_high, envelope) + ripple + noise

    steps = 360
    points = []
    for i in range(steps + 1):
        x = lerp(x0, x1, i / steps)
        points.append((x, wave_y(x)))

    # 渐变填充到基线
    fill = Image.new("RGBA", layer.size, (0, 0, 0, 0))
    fd = ImageDraw.Draw(fill, "RGBA")
    poly = points + [(x1, y_low + 26 * s), (x0, y_low + 26 * s)]
    fd.polygon(poly, fill=(74, 141, 255, 42))

    # 波形主体描边（外发光 + 主线）
    glow = Image.new("RGBA", layer.size, (0, 0, 0, 0))
    gd = ImageDraw.Draw(glow, "RGBA")
    gd.line(points, fill=(77, 208, 225, 120), width=int(15 * s), joint="curve")
    glow = glow.filter(ImageFilter.GaussianBlur(radius=int(9 * s)))
    layer.alpha_composite(glow)
    layer.alpha_composite(fill)

    d.line(points, fill=(110, 224, 240, 255), width=int(7 * s), joint="curve")

    # 数据点标记
    for frac in (0.18, 0.34, 0.5, 0.66, 0.82):
        idx = int(frac * steps)
        px, py = points[idx]
        d.ellipse(
            [px - 5 * s, py - 5 * s, px + 5 * s, py + 5 * s],
            fill=(233, 250, 255, 255),
            outline=(77, 208, 225, 255),
            width=int(2 * s),
        )

    # 坐标基线
    d.line(
        [x0, y_low + 26 * s, x1, y_low + 26 * s],
        fill=(90, 120, 160, 110),
        width=int(2 * s),
    )
    for tick in range(6):
        tx = lerp(x0, x1, tick / 5)
        d.line(
            [tx, y_low + 22 * s, tx, y_low + 31 * s],
            fill=(120, 150, 190, 150),
            width=int(2 * s),
        )


def draw_wrench(layer: Image.Image, size: int) -> None:
    """右下角开口扳手，银灰带高光，倾斜 -45°。"""
    s = size / BASE
    d = ImageDraw.Draw(layer, "RGBA")

    cx, cy = 372 * s, 372 * s
    angle = math.radians(-45)

    def rotate(px, py):
        ca, sa = math.cos(angle), math.sin(angle)
        return cx + px * ca - py * sa, cy + px * sa + py * ca

    def oval_points(rx, ry, n=48):
        return [rotate(rx * math.cos(2 * math.pi * i / n),
                       ry * math.sin(2 * math.pi * i / n)) for i in range(n)]

    # 手柄（沿 +x 局部方向延伸，远端圆角）
    handle_pts = [
        rotate(0, -17 * s), rotate(120 * s, -17 * s),
        rotate(120 * s, 17 * s), rotate(0, 17 * s),
    ]
    d.polygon(handle_pts, fill=(196, 208, 222, 255))
    # 手柄末端圆弧
    hx, hy = rotate(120 * s, 0)
    d.ellipse(
        [hx - 17 * s, hy - 17 * s, hx + 17 * s, hy + 17 * s],
        fill=(196, 208, 222, 255),
    )
    # 手柄中缝高光
    d.line([rotate(8 * s, -8 * s), rotate(112 * s, -8 * s)],
           fill=(232, 240, 248, 200), width=int(4 * s))

    # 头部：外圆 + 内圆挖空 + 开口缺口
    outer = [rotate(52 * s * math.cos(2 * math.pi * i / 64),
                    52 * s * math.sin(2 * math.pi * i / 64)) for i in range(64)]
    d.polygon(outer, fill=(210, 221, 232, 255))

    # 内圆用透明挖空（局部坐标半径 26）
    inner = [rotate(26 * s * math.cos(2 * math.pi * i / 64),
                    26 * s * math.sin(2 * math.pi * i / 64)) for i in range(64)]
    # 先在临时层画内圆透明，再合成
    # 直接覆盖背景色不理想，改用 polygon 的“even-odd”近似：画环形扇区
    # 重画为环形：外圈 - 内圈（开口方向保留）
    d.polygon(outer, fill=(210, 221, 232, 255))

    # 开口：从中心沿局部 -x 方向切出一条缝（透明度 0）
    gap_pts = [
        rotate(-4 * s, -25 * s), rotate(-62 * s, -13 * s),
        rotate(-62 * s, 13 * s), rotate(-4 * s, 25 * s),
    ]
    d.polygon(gap_pts, fill=(0, 0, 0, 0))

    # 内孔透明（用背景近似色填充，使开口可辨）
    d.polygon(inner, fill=(14, 27, 46, 255))

    # 再补一次开口，确保切穿内孔
    d.polygon(gap_pts, fill=(0, 0, 0, 0))

    # 头部高光弧
    d.arc(
        [cx - 52 * s, cy - 52 * s, cx + 52 * s, cy + 52 * s],
        start=200, end=300, fill=(245, 250, 255, 210), width=int(6 * s),
    )


def main() -> None:
    out_dir = Path(__file__).resolve().parent

    # 背景
    img = bg_gradient(SIZE)

    # 圆角蒙版
    mask = Image.new("L", (SIZE, SIZE), 0)
    md = ImageDraw.Draw(mask)
    md.rounded_rectangle(
        [10 * SS, 10 * SS, SIZE - 10 * SS, SIZE - 10 * SS],
        radius=92 * SS, fill=255,
    )

    # 波形层
    wave_layer = Image.new("RGBA", (SIZE, SIZE), (0, 0, 0, 0))
    draw_wave(wave_layer, SIZE)
    img.alpha_composite(wave_layer)

    # 扳手层
    wrench_layer = Image.new("RGBA", (SIZE, SIZE), (0, 0, 0, 0))
    draw_wrench(wrench_layer, SIZE)
    img.alpha_composite(wrench_layer)

    # 外描边
    edge = Image.new("RGBA", (SIZE, SIZE), (0, 0, 0, 0))
    ed = ImageDraw.Draw(edge)
    ed.rounded_rectangle(
        [10 * SS, 10 * SS, SIZE - 10 * SS, SIZE - 10 * SS],
        radius=92 * SS, outline=(70, 150, 210, 190), width=int(4 * SS),
    )
    img.alpha_composite(edge)

    img.putalpha(mask)

    # 缩小到 512 预览
    preview = img.resize((BASE, BASE), Image.LANCZOS)
    preview.save(out_dir / "app_icon.png")

    # 多尺寸 ICO
    sizes = [16, 24, 32, 48, 64, 128, 256]
    resized = [preview.resize((s, s), Image.LANCZOS) for s in sizes]
    resized[0].save(
        out_dir / "app_icon.ico",
        format="ICO",
        sizes=[(s, s) for s in sizes],
    )

    print(f"图标已生成：{out_dir / 'app_icon.ico'}")
    print(f"预览图：{out_dir / 'app_icon.png'}")


if __name__ == "__main__":
    main()
