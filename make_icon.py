# -*- coding: utf-8 -*-
"""
生成软件图标：SNP 带通波形 + 扳手徽标。

设计要点（上一版的关键缺陷）
- 旧版把 16×16 的图交给 Pillow 当 ICO 基准，`sizes` 里超过 16 的尺寸全被跳过，
  最终 ICO 只有一张 16×16，Windows 只能把它放大到 32/48/256 —— 所以到处都糊。
- 旧版是「2048 画一次再缩小」，细小描边（刻度、数据点、发光）缩到 16px 只剩淡影。

本版改为：每个尺寸单独渲染（按目标像素反推线宽与细节等级），
再用 8 倍超采样降采样抗锯齿，ICO 内写入 16~256 全部原生尺寸。

用法：python make_icon.py
"""

from __future__ import annotations

import math
from pathlib import Path

from PIL import Image, ImageChops, ImageDraw

# 归一化设计尺寸：1.0 代表整块图标边长，所有几何按比例定义，便于逐尺寸重绘。
SS = 8  # 超采样倍数

ICO_SIZES = (16, 20, 24, 32, 40, 48, 64, 128, 256)
PNG_SIZE = 512

# 配色
NAVY_TOP = (23, 47, 76)
NAVY_BOTTOM = (10, 21, 36)
RIM = (62, 132, 180)
WAVE = (96, 226, 244)
WAVE_GLOW = (70, 200, 226)
WAVE_FILL = (72, 200, 232, 46)
STEEL = (222, 231, 241)
STEEL_DARK = (150, 168, 186)
BADGE_BG = (11, 25, 41)


def sigmoid(t: float) -> float:
    return 1.0 / (1.0 + math.exp(-t))


def tile_gradient(w: int, h: int) -> Image.Image:
    """深蓝纵向渐变底。"""
    mask = Image.linear_gradient("L").resize((w, h), Image.BILINEAR)
    top = Image.new("RGBA", (w, h), NAVY_TOP + (255,))
    bottom = Image.new("RGBA", (w, h), NAVY_BOTTOM + (255,))
    return Image.composite(bottom, top, mask)


def wave_curve(width: int, height: int, samples: int = 420) -> list[tuple[float, float]]:
    """带通波形折线（归一化坐标 → 画布像素）。"""
    x0, x1 = 0.100, 0.900
    y_base, y_top = 0.640, 0.305
    points: list[tuple[float, float]] = []
    for i in range(samples + 1):
        tx = i / samples
        x = x0 + (x1 - x0) * tx
        rise = sigmoid((tx - 0.300) / 0.033)
        fall = 1.0 - sigmoid((tx - 0.715) / 0.036)
        env = rise * fall
        ripple = 0.008 * math.sin((tx - 0.285) * 30) * env
        noise = 0.004 * math.sin(tx * 17) * (1 - env)
        y = y_base - (y_base - y_top) * (env + ripple + noise)
        points.append((x * width, y * height))
    return points


def paste_solid(layer: Image.Image, color: tuple[int, int, int], mask: Image.Image) -> None:
    """用蒙版把纯色贴进图层（不用 ImageDraw 的 alpha 混合，避免叠绘色斑）。"""
    solid = Image.new("RGBA", layer.size, color + (255,))
    layer.paste(solid, (0, 0), mask)


def stroke_polygon(pts: list[tuple[float, float]], half: float) -> list[tuple[float, float]]:
    """
    把折线转成等宽轮廓多边形。

    PIL 的 ImageDraw.line(width=..., joint="curve") 在绘制超宽折线时，
    线段与接缝圆会重复叠画，边缘出现密集竖条毛刺（16~256 全尺寸都有）。
    手工按法线偏移生成上下两条边，再合成闭合多边形，边缘绝对干净。
    """
    upper: list[tuple[float, float]] = []
    lower: list[tuple[float, float]] = []
    n = len(pts)
    for i, (x, y) in enumerate(pts):
        # 用相邻点估算切线，端点退化为单侧差分
        x0, y0 = pts[max(i - 1, 0)]
        x1, y1 = pts[min(i + 1, n - 1)]
        dx, dy = x1 - x0, y1 - y0
        length = math.hypot(dx, dy) or 1.0
        nx, ny = -dy / length, dx / length
        upper.append((x + nx * half, y + ny * half))
        lower.append((x - nx * half, y - ny * half))
    return upper + lower[::-1]


def draw_wave(layer: Image.Image, size_px: int) -> None:
    """绘制波形：向下渐隐的填充 + 等宽描边（线宽随目标尺寸调整）。"""
    w, h = layer.size
    pts = wave_curve(w, h)
    stroke = max(1.7, size_px * 0.068) * SS  # 目标像素线宽 → 超采样画布线宽

    # 1) 曲线下方淡青填充：直落画布底部并向下渐隐，避免出现生硬的水平切线
    fill_mask = Image.new("L", layer.size, 0)
    ImageDraw.Draw(fill_mask).polygon([(0, h)] + pts + [(w, h)], fill=255)
    fade = Image.eval(
        Image.linear_gradient("L").resize(layer.size, Image.BILINEAR),
        lambda v: int(96 - v * 0.32),  # 顶部最亮，越往下越淡
    )
    fill_mask = ImageChops.multiply(fill_mask, fade)
    paste_solid(layer, WAVE_FILL[:3], fill_mask)

    # 2) 描边：偏移多边形，无接缝、无毛刺
    line_mask = Image.new("L", layer.size, 0)
    lm = ImageDraw.Draw(line_mask)
    lm.polygon(stroke_polygon(pts, stroke / 2), fill=255)
    # 两端补圆头
    for px, py in (pts[0], pts[-1]):
        lm.ellipse([px - stroke / 2, py - stroke / 2,
                    px + stroke / 2, py + stroke / 2], fill=255)

    # 小图标时发光会糊成一片，只在较大尺寸加一层很薄的辉光
    if size_px >= 48:
        from PIL import ImageFilter

        glow = line_mask.filter(
            ImageFilter.GaussianBlur(radius=size_px * 0.013 * SS)
        ).point(lambda v: int(v * 0.5))
        paste_solid(layer, WAVE_GLOW, glow)

    paste_solid(layer, WAVE, line_mask)


def draw_wrench(layer: Image.Image, size_px: int) -> None:
    """右下角扳手徽标：深色底盘 + 钢色开口扳手，小尺寸保持同一轮廓。"""
    w, h = layer.size
    d = ImageDraw.Draw(layer, "RGBA")

    cx, cy = 0.765 * w, 0.785 * h
    badge_r = 0.205 * w

    # 底盘：压住波形尾巴，让扳手在任何背景下都能分离
    disc = Image.new("L", layer.size, 0)
    dd = ImageDraw.Draw(disc)
    dd.ellipse([cx - badge_r, cy - badge_r, cx + badge_r, cy + badge_r], fill=255)
    paste_solid(layer, BADGE_BG, disc)

    rim = Image.new("L", layer.size, 0)
    ImageDraw.Draw(rim).ellipse(
        [cx - badge_r, cy - badge_r, cx + badge_r, cy + badge_r],
        outline=110, width=max(1, int(0.007 * w)),
    )
    paste_solid(layer, RIM, rim)

    angle = math.radians(-38)
    ca, sa = math.cos(angle), math.sin(angle)

    def pt(u: float, v: float) -> tuple[float, float]:
        # (u, v) 为相对徽标中心的归一化偏移（1.0 = 整块图标边长）
        ux, vy = u * w, v * h
        return cx + ux * ca - vy * sa, cy + ux * sa + vy * ca

    mask = Image.new("L", layer.size, 0)
    md = ImageDraw.Draw(mask)

    # 手柄：细长条 + 圆头
    handle_end, half_w = 0.170, 0.030
    md.polygon(
        [pt(-0.060, -half_w), pt(handle_end, -half_w),
         pt(handle_end, half_w), pt(-0.060, half_w)],
        fill=255,
    )
    ex, ey = pt(handle_end, 0)
    cap = half_w * w
    md.ellipse([ex - cap, ey - cap, ex + cap, ey + cap], fill=255)

    # 头部：实心圆头 + 外侧 U 形钳口（开口扳手的典型轮廓，比"圆孔+细缝"更好认）
    head_r = 0.088
    hx, hy = pt(-0.108, 0)
    hr = head_r * w
    md.ellipse([hx - hr, hy - hr, hx + hr, hy + hr], fill=255)

    jaw_half = 0.040
    md.polygon(
        [pt(-0.108 - head_r * 1.4, -jaw_half), pt(-0.108 + 0.004, -jaw_half),
         pt(-0.108 + 0.004, jaw_half), pt(-0.108 - head_r * 1.4, jaw_half)],
        fill=0,
    )
    jx, jy = pt(-0.108 + 0.020, 0)
    jr = 0.040 * w
    md.ellipse([jx - jr, jy - jr, jx + jr, jy + jr], fill=0)

    paste_solid(layer, STEEL, mask)


def render(size_px: int) -> Image.Image:
    """渲染单个目标尺寸：超采样绘制后降采样，边缘干净无锯齿。"""
    canvas = size_px * SS
    img = tile_gradient(canvas, canvas)

    # 圆角蒙版
    mask = Image.new("L", (canvas, canvas), 0)
    radius = 0.19 * canvas
    ImageDraw.Draw(mask).rounded_rectangle(
        [0, 0, canvas - 1, canvas - 1], radius=radius, fill=255
    )

    draw_wave(img, size_px)
    draw_wrench(img, size_px)

    # 外框描边：足够大时才画，小尺寸描边只会让边缘发灰
    if size_px >= 40:
        ImageDraw.Draw(img).rounded_rectangle(
            [1, 1, canvas - 2, canvas - 2],
            radius=radius,
            outline=RIM + (140,),
            width=max(1, int(0.010 * canvas)),
        )

    img.putalpha(mask)
    return img.resize((size_px, size_px), Image.LANCZOS)


def main() -> None:
    out_dir = Path(__file__).resolve().parent

    # 逐尺寸原生渲染，ICO 内每个尺寸都是真图，不靠系统放大
    frames = {size: render(size) for size in ICO_SIZES}

    base = frames[256]
    base.save(
        out_dir / "app_icon.ico",
        format="ICO",
        sizes=[(s, s) for s in ICO_SIZES],
        append_images=[frames[s] for s in ICO_SIZES if s != 256],
    )

    # 预览图独立渲染 512，不用放大，细节更实
    render(PNG_SIZE).save(out_dir / "app_icon.png")

    with Image.open(out_dir / "app_icon.ico") as check:
        actual = sorted(check.info.get("sizes", []))
    print(f"图标已生成：{out_dir / 'app_icon.ico'}")
    print(f"内含尺寸  ：{actual}")
    print(f"预览图    ：{out_dir / 'app_icon.png'}")


if __name__ == "__main__":
    main()
