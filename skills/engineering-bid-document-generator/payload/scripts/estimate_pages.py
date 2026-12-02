# -*- coding: utf-8 -*-
"""按实际排版参数模拟 Word 分页，估算 docx 页数（无 Word/LibreOffice 环境下的近似计算）。

计算口径：
  A4 210×297mm；上下边距 25mm，左右边距 30/26mm → 版心 154mm × 247mm
  1mm = 2.8346pt → 版心宽 436.5pt、高 700.1pt
  正文小四宋体 12pt：全角字符宽 12pt，行距 1.5 → 行高 18pt
  每行可容字符 = 436.5 / 12 ≈ 36.4 字
"""
from __future__ import annotations

import math
import sys
from pathlib import Path

from docx import Document
from docx.shared import Pt

MM = 2.8346
PAGE_H = 247.0 * MM          # 版心高(pt)
PAGE_W = 436.5               # 版心宽(pt)
LINE_H_BODY = 12 * 1.5       # 正文行高 18pt（仅作**未设置行距时**的兜底参考）
CHAR_W = 12.0                # 小四中文字符宽 12pt
CHARS_PER_LINE = PAGE_W / CHAR_W

# 排版模型统一到 page_metrics（与 assembler 共用同一份，避免同源不一致）
_ROOT_DIR = Path(__file__).resolve().parents[1]
if str(_ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(_ROOT_DIR))
from page_metrics import (  # noqa: E402
    DEFAULT_MULT_BODY, DEFAULT_MULT_HEAD, PAGE_H as _PM_PAGE_H,
    line_height_pt, para_height_pt, first_run_size_pt,
    paragraph_block_height, table_height_pt, place_block,
    estimate_doc_pages,
)


def para_height(text, size, line_h, space_before, space_after, first_indent_chars=2):
    """段高（pt）。

    ⚠️ 第三参数现为**单行高度(pt)**，不再是行距倍数 ——
    否则固定值行距（如 28pt）会被错误地再乘一次字号。
    兼容旧调用：若传入的 line_h 看起来像倍数（≤5），按 `size * 倍数` 折算。
    """
    if line_h is not None and line_h <= 5:
        line_h = size * line_h
    return para_height_pt(text, size, line_h or (size * DEFAULT_MULT_BODY),
                          space_before, space_after, first_indent_chars)


def table_height(table):
    """表格高度（pt）—— 委托共享实现 `page_metrics.table_height_pt`（同源一致）。"""
    return table_height_pt(table)


def estimate(path):
    """估算页数 —— 委托 `page_metrics.estimate_doc_pages`（与 assembler 同口径）。

    统计段落/表格数仅为附带输出，分页算法统一在共享模块，避免同源不一致。
    """
    doc = Document(path)
    n_para = len(doc.paragraphs)
    n_table = len(doc.tables)
    pages = estimate_doc_pages(doc)
    return pages, n_para, n_table


def _place(total_h: float, h: float, pages: int, page_h: float = PAGE_H):
    """把一段（或一表）放入页面 —— 委托共享实现（含分页损失）。

    原先是纯累加 `total += h` 再 `pages += floor(total / PAGE_H)`，
    **完全没有分页损失**，因此系统性低估（实测缺口 46 页 / +8.7%）。
    真实 Word：一段放不下会**整体推到下一页**，页尾留白。详见 `place_block`。
    """
    return place_block(total_h, h, pages, page_h)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(
            "用法：python scripts/estimate_pages.py <标书.docx>\n"
            "注意：本脚本只做**过程估算**，交付页数请用 COM 实测"
            "（page_metrics.real_page_count_with_reason）。"
        )
    p = sys.argv[1]
    pages, np_, nt = estimate(p)
    print(f"估算页数 ≈ {pages} 页 | 段落 {np_} | 表格 {nt}")
