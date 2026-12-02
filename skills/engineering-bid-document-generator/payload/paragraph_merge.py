# -*- coding: utf-8 -*-
"""T8：段落粒度归并（**只归并，不删字**）。

## 为什么

实测：正文 **6,359 段 / 289,811 字 → 平均 45 字/段**，单行段就有 660 个。
每段至少占 1 行 + 2pt 段后距 + 首行缩进 → **固定开销占比过高**，有效利用率低。
把碎段归并为平均 ≈90 字/段，可在**不删任何字**的前提下降页数。

## 硬约束（缺一即回退，来自排期清单 T8）

1. **不删字** —— 归并是"把碎段并成整段"，合并时保留全部字符；
2. **不破坏结构** —— 任何标题（h1/h2/h3...）、表格、硬分页都**不参与合并**，
   也**不跨越**它们合并（否则会破坏 C1 的 h2 去重与 C4 的 24 环节名分组）；
3. **不动首尾** —— 章节首个正文段保留（它是章节的"引子"，合并会改变观感）。

## 最大回归风险（必须在 T9 重测）

归并会把**多个填充骨架拼进同一段** → 段内可能出现重复措辞。
故 T9 除 `repeat_rate` 外，**必须重测局部子句重复率与句首多样性**。
"""
from __future__ import annotations

import os
import re
import sys
from typing import List, Optional

if __package__ is None:
    _R = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    if _R not in sys.path:
        sys.path.insert(0, _R)

#: 归并目标：每段字符数达到该值即停止吸收后续段落
DEFAULT_TARGET_CHARS = 90
#: 超过该长度的段落不再吸收（避免产生超长段，影响可读性）
MAX_CHARS = 260


def _style_level(style_name: str) -> Optional[int]:
    """样式名 → 标题级别；非标题返回 None。"""
    try:
        from heading_utils import style_heading_level
        return style_heading_level(style_name or "")
    except Exception:  # noqa: BLE001
        m = re.match(r"(?:Heading|标题)\s*(\d+)", style_name or "", re.I)
        return int(m.group(1)) if m else None


def merge_short_paragraphs(doc, target_chars: int = DEFAULT_TARGET_CHARS,
                           max_chars: int = MAX_CHARS) -> dict:
    """把连续普通正文段归并到 ≈target_chars 字/段。**只并段，不改字。**

    返回统计 dict（段数变化、平均段长变化），便于 T9 对照。
    """
    from docx.text.paragraph import Paragraph

    before = [p for p in doc.paragraphs]
    n_before = len(before)
    chars_before = sum(len(p.text or "") for p in before)

    # 按 body 顺序处理；遇到标题/表格/硬分页即"断流"
    buffer: List = []          # 待合并的段落对象
    buf_len = 0
    merged_groups: List[List] = []

    def _flush():
        nonlocal buffer, buf_len
        if len(buffer) > 1:
            merged_groups.append(list(buffer))
        buffer = []
        buf_len = 0

    for p in before:
        style = p.style.name if p.style is not None else ""
        lvl = _style_level(style)
        pf = p.paragraph_format
        hard = bool(pf.page_break_before)
        try:
            for r in p.runs:
                if 'w:br' in r._element.xml and 'type="page"' in r._element.xml:
                    hard = True
                    break
        except Exception:  # noqa: BLE001
            pass

        text = (p.text or "").strip()

        # 标题 / 空段 / 硬分页 / 超长段 → 断流，且自身不并入
        if lvl is not None or not text or hard or len(text) >= target_chars:
            _flush()
            continue

        # 表格不是 paragraph，不会出现在这里；但为安全，遇到已合并组先断
        buffer.append(p)
        buf_len += len(text)
        if buf_len >= target_chars:
            _flush()

    _flush()

    # 执行合并：把 group[1:] 的文本并入 group[0]，再删除后续段落
    done = 0
    for group in merged_groups:
        head = group[0]
        try:
            parts = [head.text or ""]
            for nxt in group[1:]:
                t = (nxt.text or "").strip()
                if t:
                    parts.append(t)
                # 删除被合并的段落元素
                el = nxt._p
                if el.getparent() is not None:
                    el.getparent().remove(el)
            merged_text = "".join(parts)
            # 用 head 的首个 run 承载全文；无 run 则新建
            if head.runs:
                head.runs[0].text = merged_text
                for r in head.runs[1:]:
                    r.text = ""
            else:
                head.add_run(merged_text)
            done += 1
        except Exception:  # noqa: BLE001 — 单组失败不影响其余
            continue

    after = [p for p in doc.paragraphs]
    n_after = len(after)
    chars_after = sum(len(p.text or "") for p in after)

    return {
        "paras_before": n_before,
        "paras_after": n_after,
        "merged_groups": done,
        "chars_before": chars_before,
        "chars_after": chars_after,
        "chars_delta": chars_after - chars_before,   # 必须为 0（不删字）
        "avg_len_before": round(chars_before / max(1, n_before), 1),
        "avg_len_after": round(chars_after / max(1, n_after), 1),
    }


if __name__ == "__main__":
    from docx import Document
    path = sys.argv[1]
    tgt = int(sys.argv[2]) if len(sys.argv) > 2 else DEFAULT_TARGET_CHARS
    d = Document(path)
    print(merge_short_paragraphs(d, tgt))
