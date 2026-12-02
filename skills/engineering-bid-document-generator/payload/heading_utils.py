# -*- coding: utf-8 -*-
"""标题级别判定 —— **唯一实现**，供 `coverage_score` 与 `report_stages` 共用。

## 为什么单独抽出来（C6-4 的教训）

同一件事（样式名 → 标题级别）原先在两个文件里各写一份，且**松紧不一致**：

| 位置 | 写法 | 问题 |
|---|---|---|
| `scripts/coverage_score.py` | `re.search(r'(?:heading\\|标题)\\s*(\\d+)')` | **不锚定** → 把「Normal Heading 1 副本」「目录标题 1」解析成标题级别 |
| `pipeline/report_stages.py` | `re.match(r'(?:heading\\|标题)\\s*(\\d+)$')` | 锚定 |

而这正是本轮反复出现的「**同源不一致**」类缺陷（Bug C 的根因也是
「h1 只认英文 Heading，排除逻辑却兼容中文」）。

**规则**：凡是「同一语义在两处各有一份实现」，一律抽到本模块，只留一份。

## 锚定策略

样式名解析**严格锚定整串**（允许首尾空白）。锚定失败时**不得让能力退化** ——
调用方须由 `w:outlineLvl`（Word 权威来源）与中文序号正则
`^[一二三四五六七八九十]+、` 两个兜底接管，避免再出现
「chapters=[] → 覆盖率整体不可用」。
"""
from __future__ import annotations

import re
from typing import Optional

#: 严格锚定：整串必须就是标题样式名（如 `Heading 1` / `标题 2` / `heading3`）
_STYLE_HEADING_STRICT = re.compile(r'^\s*(?:heading|标题)\s*(\d+)\s*$', re.I)

#: 章节正文里的一级标题序号（如 `一、施工组织整体方案`）——锚定失败时的兜底
CN_H1_PREFIX = re.compile(r'^[一二三四五六七八九十]+、')


def style_heading_level(style_name: str) -> Optional[int]:
    """段落**样式名** → 标题级别（1 基）；非标题返回 None。

    严格锚定整串，不做子串匹配 —— 否则「Normal Heading 1 副本」
    「目录标题 1」这类样式名会被误判为标题。

    >>> style_heading_level('Heading 1')
    1
    >>> style_heading_level('标题 2')
    2
    >>> style_heading_level('Normal Heading 1 副本') is None
    True
    """
    m = _STYLE_HEADING_STRICT.match(style_name or '')
    return int(m.group(1)) if m else None


def xml_para_heading_level(p_el) -> Optional[int]:
    """`w:p` **XML 元素** → 大纲级别（1 基）；非标题返回 None。

    判定依据（按权威性排序）：
      1. `w:pPr/w:outlineLvl` 的 val（0 基）—— Word 大纲级别的权威来源；
      2. `w:pPr/w:pStyle` 的 val，用**同一个** `style_heading_level` 解析。

    为什么要能处理 XML：在 `_remove_empty_headings` 里拿到的是
    `paragraph._p`（lxml 元素），它**没有** `style_name` 属性。
    """
    from docx.oxml.ns import qn

    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        return None
    ol = ppr.find(qn('w:outlineLvl'))
    if ol is not None:
        try:
            return int(ol.get(qn('w:val'))) + 1      # outlineLvl 0 基 → 1 基
        except (TypeError, ValueError):
            return None
    pstyle = ppr.find(qn('w:pStyle'))
    if pstyle is None:
        return None
    return style_heading_level(pstyle.get(qn('w:val')))
