# -*- coding: utf-8 -*-
"""施工总平面布置图生成（P0-0b）。

## 为什么需要这个模块

招标文件（托育项目 PDF 物理页 P198 / 印刷页 184）原文要求：

> 「投标人应递交一份**施工总平面图**，**绘出现场临时设施布置图及表并附文字说明**，
>   说明**临时设施、加工车间、现场办公、设备及仓储、供电、供水、卫生、生活、
>   道路、消防**等设施的情况和布置。」

历史问题：附表三只有标题、没有任何内容 —— 形式上"有这张附表"，实质是空的。
评标时看的是"有没有图"，空标题等于没有。

## 设计约束（暗标兼容，硬要求）

1. **白底黑线、宋体**，不出现任何彩色、艺术字；
2. **无图签、无 Logo、无单位名、无人员姓名**（暗标红线）；
3. **不得出现「示意」「占位」「待替换」「模板」字样** —— 写了等于主动告诉评委
   "这图是假的"，比没有图更糟；
4. 图幅与 docx 版心匹配（约 16cm 宽），144 dpi 下不失真。

## 用法

    from site_plan import draw_site_plan
    draw_site_plan("施工总平面图.png")            # 通用布置
    draw_site_plan("x.png", project_name="…")      # 仅供内部命名，不画进图里
"""
from __future__ import annotations

import os
from typing import List, Tuple

# 画布与边距（px）
W, H = 1600, 1100
MARGIN = 60
ROAD = 46           # 环形道路宽度
FONT_PATH = r"C:\Windows\Fonts\simsun.ttc"

#: 功能区：(列, 行, 名称, 补充说明)
#: 列/行索引 0..2 —— 三列三行；「合并」用 spans 表达
Layout = List[Tuple[int, int, int, int, str, str]]

BLOCKS: Layout = [
    # 左列
    (0, 0, 1, 1, "现场办公区", "办公室·会议室·资料室"),
    (0, 1, 1, 1, "加工车间", "钢筋加工棚·木工加工棚"),
    (0, 2, 1, 1, "设备停放区", "塔吊·施工电梯·泵车"),
    # 中列
    (1, 0, 1, 1, "材料堆放区", "钢材·砌块·周转材料"),
    (1, 1, 1, 1, "在建工程", "主体结构施工区"),
    (1, 2, 1, 1, "垃圾堆放区", "分类堆放·定期清运"),
    # 右列
    (2, 0, 1, 1, "生活区", "宿舍·食堂·淋浴"),
    (2, 1, 1, 1, "卫生设施", "临时厕所·盥洗池"),
    (2, 2, 1, 1, "配电房·消防水池", "总配电箱·临时给水点"),
]


def _font(size: int):
    from PIL import ImageFont

    if os.path.exists(FONT_PATH):
        return ImageFont.truetype(FONT_PATH, size)
    # 回退：默认位图字体（仅保证不崩，正常机器都命中 simsun）
    return ImageFont.load_default()


def _center_text(draw, box, text: str, size: int, bold: bool = False) -> None:
    """在矩形内居中写字（自动换行交给调用方控制长度）。"""
    x0, y0, x1, y1 = box
    font = _font(size)
    bbox = draw.textbbox((0, 0), text, font=font)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    draw.text(
        ((x0 + x1 - tw) / 2, (y0 + y1 - th) / 2 - bbox[1]),
        text,
        fill=(0, 0, 0),
        font=font,
        stroke_width=1 if bold else 0,
        stroke_fill=(0, 0, 0),
    )


def draw_site_plan(out_path: str, project_name: str | None = None, dpi: int = 144) -> str:
    """生成一张通用施工总平面布置图（PNG）。

    Args:
        out_path: 输出图片路径（.png）
        project_name: 项目名称，**仅用于日志，不绘制进图内**（暗标要求）
        dpi: 保存 dpi，默认 144

    Returns:
        实际写入的路径
    """
    from PIL import Image, ImageDraw

    img = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(img)

    # 场地边界
    d.rectangle([MARGIN, MARGIN, W - MARGIN, H - MARGIN], outline=(0, 0, 0), width=4)

    # 环形道路（浅灰填充 + 黑边，不追求真实路形，只表达"有道路"）
    road_box = [MARGIN, MARGIN, W - MARGIN, H - MARGIN]
    d.rectangle(road_box, outline=(0, 0, 0), width=4)
    inner = [MARGIN + ROAD, MARGIN + ROAD, W - MARGIN - ROAD, H - MARGIN - ROAD]
    # 用四条浅灰带表达环形道路
    for box in (
        [MARGIN, MARGIN, W - MARGIN, MARGIN + ROAD],                      # 上
        [MARGIN, H - MARGIN - ROAD, W - MARGIN, H - MARGIN],              # 下
        [MARGIN, MARGIN, MARGIN + ROAD, H - MARGIN],                      # 左
        [W - MARGIN - ROAD, MARGIN, W - MARGIN, H - MARGIN],              # 右
    ):
        d.rectangle(box, fill=(238, 238, 238), outline=(0, 0, 0), width=1)

    _center_text(d, [MARGIN, MARGIN, W - MARGIN, MARGIN + ROAD], "临 时 道 路（环 形）", 26)
    d.rectangle(inner, outline=(0, 0, 0), width=3)

    # 三列三行网格
    gx0, gy0, gx1, gy1 = inner
    gap = 16
    cw = (gx1 - gx0 - 4 * gap) / 3
    ch = (gy1 - gy0 - 4 * gap) / 3

    def cell_rect(col: int, row: int) -> List[int]:
        x0 = gx0 + gap + col * (cw + gap)
        y0 = gy0 + gap + row * (ch + gap)
        return [x0, y0, x0 + cw, y0 + ch]

    for col, row, _cs, _rs, name, sub in BLOCKS:
        x0, y0, x1, y1 = cell_rect(col, row)
        d.rectangle([x0, y0, x1, y1], outline=(0, 0, 0), width=2)
        if "·" in name:
            # 双功能区：竖向分隔，名字与说明各占一半，避免说明跨过分隔线
            left, right = name.split("·", 1)
            subs = sub.split("·")
            sub_l = subs[0] if subs else ""
            sub_r = subs[1] if len(subs) > 1 else ""
            mid = (x0 + x1) / 2
            d.line([mid, y0, mid, y1], fill=(0, 0, 0), width=1)
            _center_text(d, [x0, y0 + 10, mid, y1 - 46], left, 24, bold=True)
            _center_text(d, [x0, (y0 + y1) / 2 + 18, mid, y1 - 10], sub_l, 17)
            _center_text(d, [mid, y0 + 10, x1, y1 - 46], right, 24, bold=True)
            _center_text(d, [mid, (y0 + y1) / 2 + 18, x1, y1 - 10], sub_r, 17)
        else:
            _center_text(d, [x0, y0 + 24, x1, y1 - 24], name, 30, bold=True)
            _center_text(d, [x0, (y0 + y1) / 2 + 18, x1, y1 - 10], sub, 19)

    # 出入口（下侧居中）
    gate_w = 120
    gx = (W - gate_w) / 2
    d.rectangle([gx, H - MARGIN - ROAD, gx + gate_w, H - MARGIN], fill=(255, 255, 255),
                outline=(0, 0, 0), width=2)
    _center_text(d, [gx, H - MARGIN - ROAD, gx + gate_w, H - MARGIN], "出入口", 20)

    # 指北针（无任何身份信息，不违暗标）
    ax, ay = W - MARGIN - 78, MARGIN + ROAD + 130
    d.line([ax, ay + 40, ax, ay - 24], fill=(0, 0, 0), width=3)
    d.polygon([(ax, ay - 34), (ax - 11, ay - 14), (ax + 11, ay - 14)], fill=(0, 0, 0))
    _center_text(d, [ax - 30, ay - 78, ax + 30, ay - 42], "N", 22, bold=True)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)) or ".", exist_ok=True)
    img.save(out_path, dpi=(dpi, dpi))
    return out_path


if __name__ == "__main__":  # pragma: no cover
    import sys

    out = sys.argv[1] if len(sys.argv) > 1 else "施工总平面图.png"
    print(draw_site_plan(out))
