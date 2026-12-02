# -*- coding: utf-8 -*-
"""技术偏离表（逐条参数响应）—— 交付件。

用途
----
技术标（承包人实施方案）原有一股交付件缺口：评委按条给分时看不到「逐条参数
响应情况」，且负偏离无说明会直接构成不响应。本模块把 ``parse_tender`` 解析出的
**技术参数清单**与**已生成正文**逐条对照，产出可放进交付目录的
``<主文档名>_技术偏离表.md``：五列 —— 序号 / 技术参数（招标要求）/ 投标响应 /
偏离类型（正·无·负）/ 支撑材料·说明。

判定口径（**先算数、再算词，判不了不硬判**）
==========================================
1. **数值优先**：期限类（工期/质保期/保修期/缺陷责任期/养护期/服务期限）直接复用
   ``pipeline.pre_submit_review`` 的 ``_extract_constraints``（与封标前审查同源，
   不另立一套）；非期限参数（面积/高度/强度/台数…）仅在**正文同一句里出现该参数
   标签 + 同单位数值**时才做比对（避免跨句抓错数）。
   - 比较符：``≤/不超过/不大于`` → 正文更小为**正偏离**、相等为**无偏离**、更大为**负偏离**；
     ``≥/不低于/不少于`` 反向；无比较符 → 数值不等即**负偏离**（与封标前审查同口径）。
   - 约数（约/左右/暂定）不做数值判决，回落到关键词路径。
2. **关键词兜底**：数值判不了时，用 ``_match_keywords`` 的工程承诺词表判「正文有无
   响应」——命中即**无偏离**（宁可少报）；一个都不命中 → **负偏离（未响应）**，
   不做「通过」推定（本项目的病是静默假绿灯，这里一律保守）。
3. **★/实质性条款**（``star_clauses`` / ``disqualify_clauses_structured``，以及
   ``key_params`` 里带 ``is_star/mandatory`` 或含「★」者）**一律不允许负偏离**：
   出现即判红线，说明栏写得再好也不豁免，产物里用 ``【红线】`` + ``★`` 显著标出。
4. **非★负偏离**必须给出替代方案/补偿措施（条目自带 ``alternative``/``compensation``/
   ``note`` 等字段，或正文中与该条关键词同句出现「替代/补偿/弥补/补救/等效」等），
   否则标 ``【待补】`` **并计入红线**。

v12（2026-10-28）四条修正 —— 全部是「尺子量不出来」而不是「正文没写」
====================================================================
5. **数值同义归一**：``层数：5层`` 与正文「地上5层」、``8612.54平方米`` 与
   「8612.54㎡」字面不同，旧实现按连续子串找 → 判未检出 → 假红线。现按
   「数值 + 量词」归一后**在正文里真的找到**才判无偏离（阿拉伯/中文数字、
   ㎡/平方米/m2、日历天/天 都归一）。
6. **履约义务短语核对**：``农民工工资专用账户`` / ``实名制`` / ``到岗率`` 这类
   具体义务名词，条款里出现的**每一条**都要在正文出现才算响应。
7. **同一义务去重**：同一义务的多处表述（★条款里一条、废标清单里一条）
   只留一行 —— 否则评标人会以为重复的那行是漏项。
8. **不跨类抄替代方案**：说明栏只允许三种来源：条目自带说明、正文里**该条自己**
   的替代方案（关键词锚定）、按条款类别给的补偿措施；判不出类别就留空。

硬约束
------
- 纯标准库；仅在需要读取 ``draft_path`` 时用 python-docx（工程既有依赖）。
- 只读输入，不回写正文。
- **生成失败显式报错**：拿不到解析结果、读不到正文、Markdown 落盘失败 → 抛
  :class:`DeviationTableError`，绝不静默返回空表。
  唯一允许「空表」的情形是解析结果里**确实没有任何技术参数/★条款**——此时产物中
  写明「空表说明」并明示**不等于无偏离**（而不是假装通过）。

数据链（v11.2：单一真源）
==========================
**一条数据、两种渲染**：

    collect_deviation_items(...)  →  list[dict]（唯一产出条款数据的地方）
            ├── _render_markdown()  →  ``<主文档名>_技术偏离表.md``
            └── append_deviation_section()  →  docx 内嵌「技术偏离表」

历史上 docx 内嵌表走的是**另一条链路**：``generator._render_deviation_table()``
→ ``DeviationChecker``（同目录 ``deviation_checker.py``）+ ``deviation_table.py``。
那条链路把 ``disqualify_clauses_structured`` **全部**条款（含商务/资格）都算进去，
且与 Markdown 各算一遍 —— 同一份标书里两张偏离表条数、口径都可能不同。
本模块在 Stage 里把旧表**整段删除**后，用同一份 ``items`` 重写 docx 表，
并用 ``docx.rows == markdown.rows == len(items)`` 做硬断言（不一致直接报错）。

公开接口
--------
``collect_deviation_items(parse_result, draft_text="", *, draft_path="") -> dict``
``build_deviation_table(parse_result, draft_text="", *, draft_path="") -> dict``
``write_docx_deviation_table(path, items, summary) -> dict``
``DeviationTableStage``（``@register_stage("deviation_table")``）
"""
from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional, Tuple

from .context import StageContext
from .output_paths import aux_path
from .registry import register_stage
from .stage import Stage

#: 产品名称单一来源（用户 2026-10-29：名称永久固定为「工程标书工作台」）。
#: 落款必须读它，不得硬编码 —— 改名时只改 constants 一处。
try:
    from constants import PRODUCT_NAME
except Exception:  # noqa: BLE001 — 包内导入兜底
    PRODUCT_NAME = "工程标书工作台"

# ── 复用 #10（封标前审查）的解析/判定实现：同源，非复制 ──────────────────
try:  # 常规（项目根在 sys.path）
    from .pre_submit_review import (  # type: ignore
        _extract_constraints, _field, _match_keywords, _norm, _op_of,
        _read_docx_text,
    )
except Exception:  # noqa: BLE001 — 包外直接 import 兜底
    from pipeline.pre_submit_review import (  # type: ignore
        _extract_constraints, _field, _match_keywords, _norm, _op_of,
        _read_docx_text,
    )

__all__ = [
    "DeviationTableError",
    "build_deviation_table",
    "collect_deviation_items",
    "count_markdown_rows",
    "append_deviation_section",
    "write_docx_deviation_table",
    "remove_legacy_deviation_block",
    "DOCX_SECTION_TITLE",
    "DeviationTableStage",
]

# 偏离类型（对外展示即这三类）
DEV_POSITIVE = "正偏离"
DEV_NONE = "无偏离"
DEV_NEGATIVE = "负偏离"

# 条目状态
STATUS_NORMAL = "正常"
STATUS_EXPLAINED = "已说明偏离"
STATUS_PENDING = "待补"
STATUS_REDLINE = "红线"

# 产物里的可 grep 标记（**契约**：红线必须能被 grep 到，不接受「只在 JSON 里」）
MARK_REDLINE = "【红线】"
MARK_PENDING = "【待补】"

# 参数/条款来源：key_params 默认非★；★条款与废标（实质性）条款强制按★处理
_SOURCES: Tuple[Tuple[str, bool], ...] = (
    ("key_params", False),
    ("star_clauses", True),
    ("disqualify_clauses_structured", True),
)
_SOURCE_LABEL = {
    "key_params": "技术参数",
    "star_clauses": "★条款",
    "disqualify_clauses_structured": "★实质性条款",
}

_MAX_ITEMS = 500
_STAR = "★"

# 非★负偏离的「已说明」判据：正文同句须出现该条关键词之一 + 下列强标记之一。
# 刻意不收「优化/加强」这类在施工方案里遍地都是的词 —— 会误判成已说明（假绿灯）。
_ALT_MARKERS: Tuple[str, ...] = (
    "替代方案", "替代措施", "替代", "补偿措施", "补偿", "弥补", "补救",
    "等效", "同等性能", "不低于原",
)
_EXPLICIT_NOTE_KEYS = (
    "alternative", "compensation", "deviation_note", "response_note", "remark", "note",
)


class DeviationTableError(RuntimeError):
    """技术偏离表生成失败（显式报错，不静默返回空表）。"""


# ════════════════════════════════════════════════════════════════════
# 0. 通用小工具
# ════════════════════════════════════════════════════════════════════

def _excerpt(text: Any, limit: int = 120) -> str:
    s = re.sub(r"\s+", " ", str(text or "").strip())
    return s if len(s) <= limit else s[: max(1, limit - 1)] + "…"


def _md_esc(text: Any) -> str:
    """Markdown 单元格转义：HTML 元字符 + 表格分隔符 + 换行。"""
    s = re.sub(r"\s+", " ", str(text or "").strip())
    s = s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return s.replace("|", "\\|")


_RE_SENT = re.compile(r"[\n。；;！？!?]")


def _sentences(text: Any) -> Iterator[str]:
    for seg in _RE_SENT.split(str(text or "")):
        s = seg.strip()
        if s:
            yield s


def _fmt_num(v: float) -> str:
    return str(int(v)) if float(v).is_integer() else str(v)


def _doc_text(doc) -> str:
    """按**正文顺序**遍历段落与表格 → 纯文本。

    ⚠️ 不能用 ``doc.paragraphs`` + ``doc.tables`` 两趟读：那是「先所有段落、
    再所有表格」，表格会被搬到文末。剔除偏离表时一旦表格被搬到后面，
    「标题之后紧跟的表格」就切不干净 —— 表格行会残留在正文里继续自证
    （B 线在 ``report_stages.ConsistencyStage`` 实测残留 12 行）。
    故这里按 ``body`` 子元素的真实顺序走。
    """
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    parts: List[str] = []
    for child in doc.element.body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            t = (Paragraph(child, doc).text or "").strip()
            if t:
                parts.append(t)
        elif tag == "tbl":
            for row in Table(child, doc).rows:
                seen = set()
                cells: List[str] = []
                for c in row.cells:
                    if id(c._tc) in seen:
                        continue
                    seen.add(id(c._tc))
                    if (c.text or "").strip():
                        cells.append(c.text.strip())
                if cells:
                    parts.append(" | ".join(cells))
    return "\n".join(parts)


#: 偏离表章节标题：允许「第8章 / 8 / 8.1」前缀（C 线装配时可能加编号）。
_RE_DEV_TITLE = re.compile(
    r"^(?:第[一二三四五六七八九十百\d]+[章节]\s*)?(?:\d+(?:\.\d+)*\s*[、.．]?\s*)?技术偏离表$")


def _heading_level(p: Any) -> Optional[int]:
    try:
        name = (p.style.name or "").strip().lower()
    except Exception:  # noqa: BLE001
        return None
    m = re.match(r"(?:heading|标题)\s*(\d)", name)
    return int(m.group(1)) if m else None


def _strip_deviation_section(doc) -> int:
    """整段删除本表（标题 + 表体），返回删除的元素数。

    ## 为什么不用 ``star_response_stage.remove_section()``

    ``remove_section(title)`` 要求**样式恰为 Heading 1 且文本完全等于标题**，
    并以「下一个 H1」为界。两个边界都会出事（B 线合并前提出的分叉点）：

    1. **识别不到**：C 线装配时若把标题写成 `第8章 技术偏离表`（H1）或
       `8.1 技术偏离表`（H2），`remove_section` 直接返回 0 —— 表没删掉，
       于是它继续给自己作证（**静默错误**，最坏的一种）；
    2. **删过头**：若标题是 H2 而边界按 H1 算，会把后面的 8.2、8.3 正文一起删掉。

    这里改为：标题**整行匹配（允许编号前缀、任意标题级别）**，删除边界取
    「下一个**同级或更高级**标题」，两个方向都不会错。
    """
    from docx.text.paragraph import Paragraph

    body = doc.element.body
    children = list(body)
    start, level = None, None
    for i, el in enumerate(children):
        if not el.tag.endswith("}p"):
            continue
        txt = re.sub(r"\s+", "", Paragraph(el, doc).text or "")
        if _RE_DEV_TITLE.match(txt):
            start = i
            level = _heading_level(Paragraph(el, doc)) or 1
            break
    if start is None:
        return 0

    removed = 0
    for el in children[start:]:
        if el is not children[start]:
            if el.tag.endswith("}p"):
                lv = _heading_level(Paragraph(el, doc))
                # 同级（8.2）或更高级（下一章）→ 本表到此为止
                if lv is not None and lv <= level:
                    break
            if el.tag.endswith("}sectPr"):
                # 页面设置不是正文内容，删了文档就没有 section 了
                continue
        try:
            body.remove(el)
            removed += 1
        except Exception:  # noqa: BLE001
            break
    return removed


def _read_draft_body(path: str) -> str:
    """读成稿正文（**按正文顺序**），并**剔除本表自己**（v12）。

    病灶：偏离表是写进 docx 正文末尾的。重跑一次时，上一轮的偏离表会被当成
    「正文已响应」的证据 —— 表里那句「农民工工资专用账户……」原本只是一个**待判定
    的条款原文**，却被当作"我方已承诺"回了自己一票。表不能给自己作证。

    剔除按 body 子元素顺序（标题 → 下一个同级/更高级标题）整段做掉，表体随之消失；
    若用两趟读（先段落再表格），表格会被搬到文末、切不干净（B 线实测残留 12 行）。
    因此全程走 :func:`_doc_text` 的顺序遍历。
    """
    try:
        from docx import Document

        doc = Document(path)
    except Exception:  # noqa: BLE001 — 打不开就退回旧读法，由调用方判空
        return _read_docx_text(path)
    _strip_deviation_section(doc)
    text = _doc_text(doc)
    return text if text.strip() else _read_docx_text(path)


# ════════════════════════════════════════════════════════════════════
# 1. 参数行提取
# ════════════════════════════════════════════════════════════════════

def _req_text(raw: Any) -> str:
    """把一条解析结果归一成「招标要求」原文。

    ``key_params`` 的 ``text`` 常只是「180日历天」，语义靠 ``item``（如「工期」）；
    故 item 未出现在 text 里时前置成「工期：180日历天」，否则数值约束抽不出来。
    """
    if isinstance(raw, dict):
        text = _field(raw, "text", "content", "name")
        item = str(raw.get("item") or "").strip()
        if item and item not in text:
            return f"{item}：{text}" if text else item
        if text:
            return text
        value = str(raw.get("value") or "").strip()
        unit = str(raw.get("unit") or "").strip()
        return f"{item} {value}{unit}".strip()
    return str(raw or "")


def _is_star(raw: Any, forced: bool, text: str) -> bool:
    if forced:
        return True
    if _STAR in text:
        return True
    if isinstance(raw, dict):
        for key in ("is_star", "star", "is_mandatory", "mandatory", "substantive"):
            if raw.get(key):
                return True
    return False


def _scope_of(raw: Any, text: str) -> str:
    """取一条款的**分册归属**（technical / commercial / formal / qualification）。

    优先读 ``scope`` 字段（由 ``parser._classify_scope()`` 统一判定一次）；
    字段缺失时（旧缓存/外部构造的 parse_result）**现场按同一套规则判一次**，
    而不是默认放行 —— 放行正是「技术偏离表混进 15 条商务/形式条款」的成因。

    规则本身仍然只有 ``parser._classify_scope()`` 一份实现（延迟导入，parser 仅依赖
    标准库，无循环依赖）；导入不到时退化为 ``technical``（保持旧行为，不静默丢条款）。
    """
    if isinstance(raw, dict):
        sc = str(raw.get("scope") or "").strip()
        if sc:
            return sc
    try:  # 延迟导入：parser 只依赖 stdlib，不会与 pipeline 成环
        from parser import _classify_scope  # type: ignore
    except Exception:  # noqa: BLE001 — 打包/单测环境下取不到 parser 时保持旧行为
        return "technical"
    sc, _cat = _classify_scope(text)
    return sc


def _iter_rows(parse_result: Dict[str, Any],
               stats: Optional[Dict[str, int]] = None) -> Iterator[Tuple[str, Any, str, bool]]:
    """逐条产出**技术/履约**条款；非技术条款被过滤（可由 ``stats`` 计数）。

    ``stats`` 传入 dict 时，过滤掉的商务/形式/资格条款计入 ``stats["nontech"]``，
    供主入口在「结果为空」时区分「真的没参数」与「条款全被判给了商务标」——
    后者若仍写「未提取到任何技术参数」，就是又一处假绿灯。
    """
    for source, forced_star in _SOURCES:
        value = parse_result.get(source)
        if not isinstance(value, list):
            continue
        for raw in value:
            # ── 2026-10-27：偏离表**只列技术/履约条款** ──
            # 商务（保证金/质保金/报价/付款）与形式（有效期/盖章/密封/份数）条款
            # 由《非技术标响应清单》承接，不在这里逐条对照。原因：
            #   ① 它们本来就不由技术标响应，列进来只会产生假红线；
            #   ② 技术标正文会出现商务金额（用户明确禁止「技术标正文不得出现投标保证金」）；
            #   ③ 偏离表是技术标附件，混入商务条款会让评标人误判。
            # v11.1：parser 已给 star_clauses / red_line_clauses /
            # disqualify_clauses_structured **全部**打上 scope；对缺字段的条目由
            # `_scope_of()` 现场补判，确保「没有 scope 就不过滤」的漏洞不再存在。
            text = _req_text(raw)
            if _scope_of(raw, text) != "technical":
                if stats is not None:
                    stats["nontech"] = stats.get("nontech", 0) + 1
                continue
            if len(_norm(text)) < 4:
                continue
            # ── v12：解析脚手架（章节标题 / 表头 / 引导句）不得进偏离表 ──
            # parser 已在抽取阶段剔除；这里再兜一层，覆盖**旧缓存 / 外部构造**的
            # parse_result（缓存里可能还留着上一版没剔干净的脚手架）。
            if _is_scaffolding_text(text):
                if stats is not None:
                    stats["scaffold"] = stats.get("scaffold", 0) + 1
                continue
            yield source, raw, text, _is_star(raw, forced_star, text)


def _is_scaffolding_text(text: str) -> bool:
    """复用 ``parser._is_scaffolding()``（同一张表，不另写一套）。"""
    try:
        from parser import _is_scaffolding  # type: ignore
    except Exception:  # noqa: BLE001
        return False
    try:
        return bool(_is_scaffolding(text))
    except Exception:  # noqa: BLE001
        return False


#: 去重键：**同一义务的多处表述**只留一条（v12）。
#: 实测样例：「4. 农民工工资支付：中标人须开设农民工工资专用账户，按月足额发放…」
#: 与「★6 | 中标人须开设农民工工资专用账户，实行实名制管理与按月足额支付」是
#: 同一条义务的两次表述，却因前 40 字指纹不同而各占一行 —— 评标人会以为我方
#: 漏了两条。只认**具体义务名词**，不用「工期/分包」这类泛词（会把不同条款并掉）。
_DEDUP_OBLIGATIONS: Tuple[str, ...] = (
    "农民工工资专用账户", "农民工工资", "实名制管理", "实名制",
    "到岗率", "投标有效期", "投标保证金", "履约保证金",
    "质量保证金", "最高投标限价", "保修期",
)


def _dedup_key(text: str) -> str:
    """条款去重键：能认定义务就按义务，否则按前 40 字指纹。"""
    norm = _norm(text)
    if not norm:
        return ""
    hits = [k for k in _DEDUP_OBLIGATIONS if k in norm]
    if hits:
        return "obl:" + max(hits, key=len)
    return "txt:" + norm[:40]


# ════════════════════════════════════════════════════════════════════
# 2. 数值比对（期限类同源复用；非期限类只认「同句同标签 + 同单位」）
# ════════════════════════════════════════════════════════════════════

_UNIT_ALIAS = {
    "㎡": "m2", "m²": "m2", "平方米": "m2",
    "m³": "m3", "立方米": "m3",
    "毫米": "mm", "厘米": "cm", "米": "m",
    "兆帕": "MPa", "Mpa": "MPa", "mpa": "MPa",
    "吨": "t", "兆瓦": "MW",
}

_RE_NUM = re.compile(
    r"(≥|≤|>|<|不低于|不少于|不小于|不超过|不大于|不得低于|不得高于)?\s*"
    r"(\d+(?:\.\d+)?)\s*"
    r"(平方米|立方米|毫米|厘米|米|MPa|Mpa|mpa|MW|kV|kW|kg|mm|cm|m2|m3|㎡|m²|m³|"
    r"t|吨|%|℃|个|台|套|人|年|天|小时|h)"
)


def _unit_norm(unit: str) -> str:
    u = (unit or "").strip()
    return _UNIT_ALIAS.get(u, u)


def _numbers(text: Any) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    for m in _RE_NUM.finditer(str(text or "")):
        try:
            value = float(m.group(2))
        except (TypeError, ValueError):
            continue
        out.append({
            "op": _op_of(m.group(1) or ""),
            "value": value,
            "unit": _unit_norm(m.group(3)),
            "raw": m.group(0).strip(),
        })
    return out


def _compare(req_value: float, got_value: float, op: Optional[str]) -> str:
    """招标侧比较符 vs 正文取值 → 偏离类型。"""
    if op == "le":
        if got_value < req_value:
            return DEV_POSITIVE
        return DEV_NONE if got_value == req_value else DEV_NEGATIVE
    if op == "ge":
        if got_value > req_value:
            return DEV_POSITIVE
        return DEV_NONE if got_value == req_value else DEV_NEGATIVE
    return DEV_NONE if got_value == req_value else DEV_NEGATIVE


def _expected(op: Optional[str], value: float, unit: str) -> str:
    sign = "≤" if op == "le" else ("≥" if op == "ge" else "=")
    return f"{sign}{_fmt_num(value)}{unit}"


def _multi_judge(tender: List[Dict[str, Any]], draft_text: str) -> Optional[Dict[str, str]]:
    """多分项条款**逐项**比对（v12.0.0）。

    例：`屋面防水保修期5年，装修保修期2年，其他按法规` → 三个约束各自验。

    ## 为什么必须这样

    原来 `_numeric_judge` 只取 `tender[0]`：正文写了「保修期 5 年」就整条判
    **无偏离**，而装修的 2 年**根本没验**。用户明确要求「禁止再合并成一个 5 年口径」。

    判据：每个分项的 `(cat, unit_class)` 与正文约束同类且比较结果为
    `无偏离/正偏离` 才算响应；任一不满足 → 整条负偏离并点名。

    返回 ``None`` 表示**判不了**（无可比对分项），交回关键词路径 ——
    绝不能"什么都没验"却报「无偏离」。
    """
    draft_cons = _extract_constraints(draft_text)
    parts: List[str] = []
    bad: List[str] = []
    for t in tender:
        if t.get("approx"):
            continue
        expected = _expected(t["op"], t["value"], t["unit"])
        hit = None
        for d in draft_cons:
            if d["cat"] != t["cat"] or d["unit_class"] != t["unit_class"]:
                continue
            if _compare(t["value"], d["value"], t["op"]) in (DEV_NONE, DEV_POSITIVE):
                hit = d
                break
        if hit:
            parts.append(f"{expected} ✓")
        else:
            parts.append(f"{expected} ✗")
            bad.append(expected)
    if bad:
        return {
            "deviation": DEV_NEGATIVE,
            "response": (f"分项未响应：{'、'.join(bad)}"
                         f"（本条款共 {len(tender)} 个分项，需逐项承诺）"),
            "note": "",
        }
    if not parts:
        # 所有分项都是约数/未拆分出可比对约束 → **判不了**。
        # 之前这里会返回「正文逐项满足 0 个分项｜无偏离」—— 什么都没验就放行。
        # 交回 None 让调用方走关键词路径，而不是默认给绿灯。
        return None
    return {
        "deviation": DEV_NONE,
        "response": f"正文逐项满足 {len(parts)} 个分项：{'、'.join(parts)}",
        "note": "",
    }


def _numeric_judge(text: str, label: str, draft_text: str) -> Optional[Dict[str, str]]:
    """数值比对。判不了（无约束/约数/正文无同口径数值）返回 None → 走关键词。"""
    tender = _extract_constraints(text)
    if tender:
        # ── v12.0.0：多分项条款必须**逐项**验，不能只看第一个约束 ──
        # 实测事故：`★10 质量保修：屋面防水保修期5年，装修保修期2年，其他按法规`
        # 原来 `tender[0]` 只判 5 年 → 正文写了 5 年 → 整条判「无偏离」，
        # 而装修的 2 年**根本没验**。用户明确要求"禁止再合并成一个 5 年口径"。
        if len(tender) > 1:
            return _multi_judge(tender, draft_text)
        t = tender[0]
        if t.get("approx"):
            return None
        expected = _expected(t["op"], t["value"], t["unit"])
        for d in _extract_constraints(draft_text):
            if d["cat"] != t["cat"]:
                continue
            if d["unit_class"] != t["unit_class"]:
                continue
            kind = _compare(t["value"], d["value"], t["op"])
            got = f"{_fmt_num(d['value'])}{d['unit']}"
            return _numeric_result(kind, got, expected, d.get("raw", ""))
        return None

    req_nums = _numbers(text)
    if not req_nums or not label:
        return None
    t = req_nums[0]
    op = t["op"] or _op_of(text)
    expected = _expected(op, t["value"], t["unit"])
    for sent in _sentences(draft_text):
        if label not in sent:
            continue
        same_unit = [n for n in _numbers(sent) if n["unit"] == t["unit"]]
        if not same_unit:
            continue
        d = same_unit[0]
        kind = _compare(t["value"], d["value"], op)
        got = f"{_fmt_num(d['value'])}{t['unit']}"
        return _numeric_result(kind, got, expected, sent)
    return None


def _numeric_result(kind: str, got: str, expected: str, source: str) -> Dict[str, str]:
    if kind == DEV_POSITIVE:
        response = f"正文承诺 {got}，优于招标要求 {expected}"
    elif kind == DEV_NONE:
        response = f"正文承诺 {got}，满足招标要求 {expected}"
    else:
        response = f"正文承诺 {got}，不满足招标要求 {expected}"
    note = "" if kind == DEV_NEGATIVE else f"正文原文：{_excerpt(source, 60)}"
    return {"deviation": kind, "response": response, "note": note}


# ════════════════════════════════════════════════════════════════════
# 2b. 数值同义归一（v12：`层数：5层` 与正文「地上5层」必须能对上）
# ════════════════════════════════════════════════════════════════════
#
# 病灶（2026-10-28 实测）：`_draft_evidence` 只在正文里找条款关键词的**连续子串**。
# 「层数：5层」与正文「地上5层」字面不同 → 判未检出 → 假红线；
# 「建筑面积：8612.54平方米」与正文「8612.54㎡」只差一个单位写法，同样落空。
# 这两条都不是"没响应"，是**尺子量不出来**。
#
# 解法：把条款里的「数值 + 量词」抽出来做归一（阿拉伯/中文数字、㎡/平方米/m2、
# 日历天/天/日），再到正文里找**同一量词 + 同一数值**。只有真的在正文里找到了
# 才判无偏离；找不到照旧回落关键词路径（不推定通过）。

#: 量词 → 归一单位。**刻意不收「元/万元」**：金额属商务标，不该靠数字撞车判响应。
_QTY_UNITS: Tuple[Tuple[str, str], ...] = (
    ("平方米", "m2"), ("平米", "m2"), ("m²", "m2"), ("㎡", "m2"), ("m2", "m2"),
    ("立方米", "m3"), ("m³", "m3"), ("m3", "m3"),
    ("日历天", "d"), ("个日历天", "d"), ("天", "d"), ("日", "d"),
    ("个月", "mo"), ("月", "mo"),
    ("年", "y"),
    ("层", "floor"), ("栋", "bldg"), ("幢", "bldg"), ("间", "room"),
    ("毫米", "mm"), ("mm", "mm"), ("厘米", "cm"), ("cm", "cm"),
    ("米", "m"), ("m", "m"),
    ("兆帕", "MPa"), ("MPa", "MPa"), ("Mpa", "MPa"), ("mpa", "MPa"),
    ("千瓦", "kW"), ("kW", "kW"), ("千伏", "kV"), ("kV", "kV"),
    ("吨", "t"), ("t", "t"),
    ("%", "%"), ("％", "%"),
    ("人", "p"), ("台", "p"), ("套", "p"), ("个", "p"), ("处", "p"),
)

_QTY_UNIT_MAP: Dict[str, str] = {u: n for u, n in _QTY_UNITS}

_UNIT_PAT = "|".join(re.escape(u) for u, _ in
                     sorted(_QTY_UNITS, key=lambda x: -len(x[0])))
_RE_QTY = re.compile(r"(\d+(?:\.\d+)?)\s*(" + _UNIT_PAT + r")")

_CN_DIGITS = {"零": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5,
              "六": 6, "七": 7, "八": 8, "九": 9}
_RE_QTY_CN = re.compile(
    r"([零一二两三四五六七八九十百]{1,4})\s*(" + _UNIT_PAT + r")")


def _cn_to_int(s: str) -> Optional[int]:
    """中文数字 → int（只处理「五」「十五」「二十」「一百」这类常规写法）。"""
    s = (s or "").strip()
    if not s:
        return None
    total, section, num = 0, 0, 0
    for ch in s:
        if ch in _CN_DIGITS:
            num = _CN_DIGITS[ch]
        elif ch == "十":
            section += (num or 1) * 10
            num = 0
        elif ch == "百":
            section += (num or 1) * 100
            num = 0
        else:
            return None
    return total + section + num


def _quantities(text: Any) -> List[Dict[str, Any]]:
    """抽取「数值 + 量词」（阿拉伯数字与中文数字都认）。"""
    out: List[Dict[str, Any]] = []
    seen = set()
    for m in _RE_QTY.finditer(str(text or "")):
        unit = _QTY_UNIT_MAP.get(m.group(2), m.group(2))
        key = (float(m.group(1)), unit)
        if key in seen:
            continue
        seen.add(key)
        out.append({"value": float(m.group(1)), "unit": unit, "raw": m.group(0)})
    for m in _RE_QTY_CN.finditer(str(text or "")):
        v = _cn_to_int(m.group(1))
        if v is None:
            continue
        unit = _QTY_UNIT_MAP.get(m.group(2), m.group(2))
        key = (float(v), unit)
        if key in seen:
            continue
        seen.add(key)
        out.append({"value": float(v), "unit": unit, "raw": m.group(0)})
    return out


def _excerpt_body(sent: str) -> str:
    """去掉证据句里可能自带的前缀（避免产出「正文原文：正文原文：…」）。"""
    s = re.sub(r"^(?:正文原文|正文载明)\s*[:：]\s*", "", str(sent or "").strip())
    return s


def _pick_sentence(text: str, token: str, hint: str = "") -> str:
    """挑一句话当证据：必须含 ``token``，**不能是条款原文自己**，尽量与条款用词重合。

    为什么不能"取第一句含 token 的"：
      1. ``80%`` 在正文里出现多次（"一次验收合格率目标≥95%，单位工程优良率目标
         ≥80%"），取第一句会把**优良率**当成**项目经理到岗率**的证据 —— 判定可能
         是对的，引用的原文却是错的；
      2. ★响应章节的格式是「【条款 N】招标要求：<条款原文>」+「响应：…落实措施：…」，
         取第一句引用的其实是**招标要求本身**，等于拿条款证明条款（自证）。
    故：先滤掉"招标要求"行与条款原文片段，再用条款原文的二字片段给候选句打分。
    """
    hint_norm = _norm(hint)
    cands = []
    for s in _sentences(text):
        if not token or token not in s:
            continue
        if "招标要求" in s or s.startswith("【条款"):
            continue
        sn = _norm(s)
        # 条款原文自己不是"我方响应"（允许容忍标点/空格差异）
        if hint_norm and sn and sn in hint_norm:
            continue
        cands.append(s)
    if not cands:
        # 全被滤掉（正文只有一处提及且与条款同句）→ 退回"含 token 的任意句"
        cands = [s for s in _sentences(text) if token and token in s]
    if not cands:
        return ""
    grams = {hint[i:i + 2] for i in range(len(hint) - 1)} if hint else set()
    grams = {g for g in grams if not re.search(r"[\s|｜：:]", g)}

    def _score(s: str) -> int:
        return sum(1 for g in grams if g in s)

    best = max(cands, key=_score)
    return best if _score(best) > 0 else cands[0]


_APPROX = ("左右", "暂定", "约为", "大约")


def _quantity_match(text: str, draft_text: str) -> Optional[Dict[str, str]]:
    """条款的「数值+量词」在正文里找到**同值同单位** → 无偏离；找不到 → None。

    只认条款里的**第一个**数量（与 ``_numeric_judge`` 同口径，避免跨句抓错数）。
    找不到就返回 None 交给关键词路径 —— 本函数**不做"推定通过"**。
    """
    if any(a in str(text or "") for a in _APPROX):
        return None
    req = _quantities(text)
    if not req:
        return None
    t = req[0]
    if t["value"] <= 0:
        return None
    for d in _quantities(draft_text):
        if d["unit"] != t["unit"] or abs(d["value"] - t["value"]) > 1e-9:
            continue
        sent = _pick_sentence(draft_text, d["raw"], text) or d["raw"]
        return {
            "deviation": DEV_NONE,
            "response": f"正文载明 {d['raw']}，与招标要求 {t['raw']} 一致",
            "note": f"正文原文：{_excerpt(_excerpt_body(sent), 60)}",
        }
    return None


#: 履约义务短语：条款里出现这些**具体义务名词**时，用它到正文核对是否真的写了。
#: 比 `_RESPONSE_KEYWORDS` 里的「质量/安全/人员」这类泛词精确得多 ——
#: 「农民工工资专用账户」在正文里有没有，是可以一眼核对的硬事实。
_EVIDENCE_PHRASES: Tuple[str, ...] = (
    "农民工工资专用账户", "农民工工资", "实名制", "按月足额", "工资台账",
    "到岗率", "考勤打卡", "保修期", "质量保修", "封样", "检测报告",
    "见证取样", "不转包", "违法分包", "专项施工方案", "消防通道",
    "临时用电", "扬尘", "噪声", "夜间施工",
)


def _evidence_phrases(text: str) -> List[str]:
    t = str(text or "")
    return [p for p in _EVIDENCE_PHRASES if p in t]


def _phrase_match(text: str, draft_text: str) -> Optional[Dict[str, str]]:
    """条款里的**全部**履约义务短语都在正文出现 → 无偏离（少一条就不算）。"""
    phrases = _evidence_phrases(text)
    if not phrases:
        return None
    missing = [p for p in phrases if p not in draft_text]
    if missing:
        return None
    sent = _pick_sentence(draft_text, phrases[0], text)
    return {
        "deviation": DEV_NONE,
        "response": f"正文已响应（检出：{'、'.join(phrases[:4])}）",
        "note": (f"正文原文：{_excerpt(_excerpt_body(sent), 60)}" if sent
                 else f"建议附支撑材料：{'、'.join(phrases[:3])}相关方案/记录"),
    }



# ════════════════════════════════════════════════════════════════════
# 3. 单条判定
# ════════════════════════════════════════════════════════════════════

def _label_of(raw: Any, text: str) -> str:
    if isinstance(raw, dict):
        item = str(raw.get("item") or "").strip()
        if item:
            return item
    kws = _match_keywords(text)
    return kws[0] if kws else ""


def _explicit_note(raw: Any) -> str:
    if not isinstance(raw, dict):
        return ""
    for key in _EXPLICIT_NOTE_KEYS:
        val = raw.get(key)
        if val and str(val).strip():
            return _excerpt(val, 80)
    return ""


def _find_alternative(text: str, draft_text: str) -> str:
    """在正文里找**该条自己的**替代方案/补偿措施（同句须含该条关键词之一 + 强标记）。

    ⚠️ v12（2026-10-28）：必须**锚定关键词**。原实现里 `if not kws or ...` 的
    前半句是致命的 —— 条款提不出关键词时（如「层数：5层」），它会把正文里
    **第一个**含「不低于原」的句子当成该条的替代方案。实测后果：所有条目的
    「支撑材料/说明」列都被抄成同一句人员替换承诺
    （「未经招标人书面同意不予更换，确需更换时以不低于原资格条件的人员替换」），
    评标人一眼就看出是模板套用。提不出关键词 → 返回空，交给类别化方案。
    """
    kws = _match_keywords(text)
    if not kws:
        return ""
    for sent in _sentences(draft_text):
        if not any(m in sent for m in _ALT_MARKERS):
            continue
        if any(k in sent for k in kws):
            return _excerpt(sent, 80)
    return ""


#: 按条款类别给替代方案。**只给本类别的**，跨类一律不给（宁可留空）。
_ALT_BY_CLASS: Tuple[Tuple[str, str], ...] = (
    # 客观工程参数（项目概况里的既有事实）不是"承诺"，无法用施工措施去补偿 ——
    # 只能回到工程概况章节把招标载明的参数照录一遍。
    (r"层数|建筑面积|结构类型|檐高|栋数|层高|建筑高度",
     "在工程概况章节照录招标文件载明的工程参数（层数 / 建筑面积 / 结构形式），与本条一致"),
    (r"人员|到岗|项目经理|班组|劳动力",
     "以不低于原资格条件的人员替换，事先报招标人书面同意后实施"),
    (r"工期|进度|节点|日历天",
     "增加班组与作业面、错峰施工，编制赶工预案，确保按期完工"),
    (r"质量|验收|检测|试验|封样",
     "返工、加固或更换，复检合格后方可进入下道工序，费用由我方承担"),
    (r"材料|品牌|设备|门窗|防水|真石漆|卷材",
     "以同等或更优性能的同档次材料替代，使用前报招标人书面确认并封样"),
    (r"安全|消防|临电|防护|危大",
     "增设专项施工方案与防护设施，经验收合格后方可使用"),
    (r"环保|扬尘|噪声|文明施工",
     "增设围挡喷淋、湿法作业与隔声屏障，作业时段报招标人确认"),
    (r"保修|售后|回访|质保",
     "按承诺保修期执行，接到通知 24 小时内到场，重大缺陷 48 小时内提出处理方案"),
    (r"分包|转包|劳务",
     "取消该分包或改由自有队伍实施，已实施部分的连带责任由我方承担"),
)


def _categorized_alternative(text: str) -> str:
    """按条款类别给**建议性**补偿措施（不跨类）。判不出类别 → 空串（表里留「—」）。

    ⚠️ 这只是「建议」，**不能**让一条负偏离变成"已说明"：泛泛一句"增加班组赶工"
    并不等于正文里真的写了该条的补偿措施。所以它进说明栏，但状态仍是「待补」，
    照旧计入红线 —— 否则等于靠话术把红线清掉。
    """
    for pat, alt in _ALT_BY_CLASS:
        if re.search(pat, str(text or "")):
            return alt
    return ""


def _judge(text: str, label: str, raw: Any, draft_text: str,
           draft_norm: str) -> Dict[str, str]:
    numeric = _numeric_judge(text, label, draft_text)
    if numeric is not None:
        return numeric

    # v12：数值同义（「层数：5层」↔正文「地上5层」）+ 履约义务短语核对。
    # 两者都在**正文里真的找到了**才判无偏离，找不到照旧往下走（不推定通过）。
    for extra in (_quantity_match(text, draft_text), _phrase_match(text, draft_text)):
        if extra is not None:
            return extra

    kws = _match_keywords(text)
    hits = [k for k in kws if k in draft_norm]
    if hits:
        return {
            "deviation": DEV_NONE,
            "response": f"正文已响应（检出：{'、'.join(hits[:4])}）",
            "note": f"建议附支撑材料：{'、'.join(hits[:3])}相关方案/记录",
        }
    why = ("未在本稿检出对该条的响应" if not kws
           else f"未在本稿检出可核对表述（关键词：{'、'.join(kws[:3])}）")
    return {"deviation": DEV_NEGATIVE, "response": why, "note": ""}


def _build_item(no: int, source: str, raw: Any, text: str, is_star: bool,
                draft_text: str, draft_norm: str) -> Dict[str, Any]:
    label = _label_of(raw, text)
    judged = _judge(text, label, raw, draft_text, draft_norm)
    deviation = judged["deviation"]
    response = judged["response"]
    note = judged["note"]

    status = STATUS_NORMAL
    reason = ""
    if deviation == DEV_NEGATIVE:
        # 说明栏只允许三种来源，**绝不跨类套用**（v12 病灶）：
        #   ① 条目自带说明；② 正文里**该条自己**的替代方案（关键词锚定）；
        #   ③ 按条款类别给的**建议**补偿措施（判不出类别就留「—」）。
        # ①② 才算「已说明」；③ 只是给用户的建议，状态照旧「待补」并计入红线。
        explained = note or _explicit_note(raw) or _find_alternative(text, draft_text)
        suggested = explained or _categorized_alternative(text)
        if is_star:
            status = STATUS_REDLINE
            reason = (f"{_SOURCE_LABEL.get(source, source)}出现负偏离 —— ★/实质性条款"
                      "不允许负偏离，出现即构成不响应")
            note = suggested
        else:
            if explained:
                status = STATUS_EXPLAINED
                note = explained
            else:
                status = STATUS_PENDING
                reason = "非★条款负偏离未给出替代方案/补偿措施（待补）"
                note = (f"建议补偿措施（须在正文落实）：{suggested}" if suggested else "")

    return {
        "no": no,
        "source": source,
        "source_label": _SOURCE_LABEL.get(source, source),
        "requirement": _excerpt(text),
        "response": response,
        "deviation": deviation,
        "note": note,
        "is_star": is_star,
        "status": status,
        "reason": reason,
        "is_redline": status in (STATUS_REDLINE, STATUS_PENDING),
    }


# ════════════════════════════════════════════════════════════════════
# 4. Markdown 产物
# ════════════════════════════════════════════════════════════════════

_TABLE_HEAD = "| 序号 | 技术参数（招标要求） | 投标响应 | 偏离类型 | 支撑材料/说明 |"
_TABLE_SEP = "|---|---|---|---|---|"


def _deviation_cell(item: Dict[str, Any]) -> str:
    if item["status"] == STATUS_PENDING:
        return f"{item['deviation']}{MARK_PENDING}"
    if item["status"] == STATUS_REDLINE:
        return f"{item['deviation']}{MARK_REDLINE}"
    return item["deviation"]


def _star_prefix(item: Dict[str, Any]) -> str:
    """★ 前缀：原文已带★就不重复加（避免「★ ★工期…」）。"""
    if item["is_star"] and _STAR not in item["requirement"]:
        return f"{_STAR} "
    return ""


def _render_markdown(items: List[Dict[str, Any]], summary: Dict[str, Any],
                     notes: List[str], generated_at: str) -> str:
    lines: List[str] = ["# 技术偏离表", ""]
    lines.append(f"- 生成时间：{generated_at}")
    lines.append(f"- 条款总项：{summary['total']}")
    if items:
        lines += [
            f"- 正偏离：{summary['positive']}",
            f"- 无偏离：{summary['none']}",
            f"- 负偏离：{summary['negative']}",
            f"- ★/实质性条款负偏离：{summary['star_negative']}（红线）",
            f"- 非★负偏离待补（无替代方案/补偿措施）：{summary['pending']}（红线）",
            f"- 红线合计：{summary['redline']}",
            f"- 结论：{summary['verdict']}",
        ]
    lines.append("- 数据来源：key_params / star_clauses / disqualify_clauses_structured"
                 "（**只列 scope=technical 的技术/履约条款**；商务、形式、资格条款由"
                 "《非技术标响应清单》承接，不在本表出现）")
    lines.append("- 判定口径：期限类数值按比较符比对；非期限参数仅在正文同标签同单位时比对；"
                 "其余按承诺关键词判定（判不了宁可保守，不推定通过）")
    lines.append("")

    if not items:
        _nontech = int(summary.get("nontech_excluded") or 0)
        lines += [
            "## 空表说明",
            "",
            "未从招标解析结果中提取到任何**技术**参数（key_params）、★条款（star_clauses）"
            "或实质性条款（disqualify_clauses_structured），**本次未生成任何偏离行**。",
            "",
        ]
        if _nontech:
            lines += [
                f"本次解析出的 {_nontech} 条实质性条款**全部**属商务/形式/资格审查分册，"
                "技术标本就不响应，已转由《非技术标响应清单》逐条承接 —— "
                "这**不是漏项**，但也不能据此宣称「无偏离」。",
                "",
            ]
        lines += [
            "这**不等于「无偏离」**：常见原因是招标文件为扫描件/加密件未解析出参数，"
            "或参数以图纸、工程量清单、设备表形式给出。",
            "",
            "请先确认解析结果是否完整（必要时重跑解析 / OCR），再人工补充技术偏离表；"
            "核对完成前，不得以本空表作为「无偏离」证明提交。",
            "",
        ]

    lines += ["## 偏离表", "", _TABLE_HEAD, _TABLE_SEP]
    if items:
        for it in items:
            flag = _star_prefix(it)
            note = it["note"] or ("（未给出替代方案/补偿措施）" if it["status"] == STATUS_PENDING else "")
            lines.append("| {no} | {req} | {resp} | {dev} | {note} |".format(
                no=it["no"],
                req=_md_esc(flag + it["requirement"]),
                resp=_md_esc(it["response"]),
                dev=_md_esc(_deviation_cell(it)),
                note=_md_esc(note),
            ))
    else:
        lines.append("| — | （无参数可列） | — | — | 见上方空表说明 |")

    redlines = [it for it in items if it["is_redline"]]
    lines += ["", "## ❌ 红线（存在即不得提交）", ""]
    if redlines:
        lines += ["| 序号 | 偏离类型 | 条款 | 原因 |", "|---|---|---|---|"]
        for it in redlines:
            lines.append("| {no} | {dev} | {req} | {why} |".format(
                no=it["no"],
                dev=_md_esc(_deviation_cell(it)),
                req=_md_esc(_star_prefix(it) + it["requirement"]),
                why=_md_esc(it["reason"]),
            ))
    else:
        lines.append("无")

    lines += ["", "## 说明", ""]
    lines += [
        f"- 本表由「{PRODUCT_NAME}」自动生成，偏离判定基于解析出的参数与已成稿正文，"
        "**不替代评标专家的实质判断**。",
        "- ★/实质性条款负偏离一律判红线（偏离类型列带红线标记），不接受说明豁免；"
        "须改正文或按招标文件允许的偏离范围重新申报。",
        "- 非★负偏离必须写明替代方案/补偿措施，否则标「待补」并计入红线。",
        "- 资质、业绩、财务数据的真实性无知识库可比对，本表不作背书，须人工核验原件。",
    ]
    for n in notes:
        lines.append(f"- {n}")
    return "\n".join(lines) + "\n"


# ════════════════════════════════════════════════════════════════════
# 5. 主入口
# ════════════════════════════════════════════════════════════════════

def build_deviation_table(parse_result: Dict[str, Any], draft_text: str = "",
                          *, draft_path: str = "") -> Dict[str, Any]:
    """逐条生成技术偏离表（Markdown 成品）。

    Args:
        parse_result: ``parse_tender`` 产出的解析结果（含 key_params / star_clauses /
            disqualify_clauses_structured）。
        draft_text: 成稿全文文本；为空且给了 ``draft_path`` 时自行用 python-docx 读取。
        draft_path: 成稿 docx 路径（可选）。

    Returns:
        ``{'items': [...], 'summary': {...}, 'markdown': str, 'status': 'ok'|'empty_params'}``

    Raises:
        DeviationTableError: 解析结果不是 dict、或读不到正文（不静默返回空表）。

    ⚠️ 条款数据**只由** :func:`collect_deviation_items` 产出；本函数只负责渲染。
    """
    res = collect_deviation_items(parse_result, draft_text, draft_path=draft_path)
    generated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    res["markdown"] = _render_markdown(res["items"], res["summary"], res["notes"],
                                       generated_at)
    res["markdown_path"] = ""
    return res


def collect_deviation_items(parse_result: Dict[str, Any], draft_text: str = "",
                            *, draft_path: str = "") -> Dict[str, Any]:
    """**唯一**的偏离条款数据产出函数（docx 表与 Markdown 共用这份 ``items``）。

    Returns:
        ``{'status', 'items', 'summary', 'notes'}``（无 ``markdown``，由调用方渲染）
    """
    if not isinstance(parse_result, dict):
        raise DeviationTableError(
            "技术偏离表：parse_result 缺失或不是 dict，无法提取技术参数（拒绝生成空表）")

    text = draft_text if isinstance(draft_text, str) else ""
    if not text.strip() and draft_path:
        text = _read_draft_body(draft_path)
    if not text.strip():
        where = draft_path or "（未提供 draft_path）"
        raise DeviationTableError(
            f"技术偏离表：未能读取成稿正文（{where}），无法逐条判定偏离（拒绝生成空表）")

    draft_norm = _norm(text)
    items: List[Dict[str, Any]] = []
    seen: Dict[str, str] = {}
    merged = 0
    truncated = 0
    _stats: Dict[str, int] = {}

    for source, raw, req, is_star in _iter_rows(parse_result, _stats):
        dedup_key = _dedup_key(req)
        if dedup_key and dedup_key in seen:
            merged += 1
            continue
        if len(items) >= _MAX_ITEMS:
            truncated += 1
            continue
        if dedup_key:
            seen[dedup_key] = source
        items.append(_build_item(len(items) + 1, source, raw, req, is_star,
                                 text, draft_norm))

    positive = sum(1 for it in items if it["deviation"] == DEV_POSITIVE)
    none = sum(1 for it in items if it["deviation"] == DEV_NONE)
    negative = sum(1 for it in items if it["deviation"] == DEV_NEGATIVE)
    star_negative = sum(1 for it in items
                        if it["is_star"] and it["deviation"] == DEV_NEGATIVE)
    pending = sum(1 for it in items if it["status"] == STATUS_PENDING)
    redline = sum(1 for it in items if it["is_redline"])
    by_source = {src: sum(1 for it in items if it["source"] == src) for src, _ in _SOURCES}

    verdict = "禁止提交（存在红线，须先处理）" if redline else "可提交（无红线）"
    summary = {
        "total": len(items),
        "positive": positive,
        "none": none,
        "negative": negative,
        "star_negative": star_negative,
        "pending": pending,
        "redline": redline,
        "by_source": by_source,
        # 被分流到《非技术标响应清单》的条款数（商务/形式/资格），用于解释空表
        "nontech_excluded": _stats.get("nontech", 0),
        "verdict": verdict,
    }

    notes: List[str] = []
    status = "ok"
    if not items:
        status = "empty_params"
    if _stats.get("nontech"):
        notes.append(
            f"另有 {_stats['nontech']} 条商务/形式/资格条款未列入本表（技术标不响应这些内容），"
            "已由《非技术标响应清单》承接，不算漏项。")
    if truncated:
        notes.append(f"条款数超出上限 {_MAX_ITEMS}，已截断（约 {truncated} 条未纳入）。")
    if merged:
        notes.append(f"同一义务的重复表述已合并 {merged} 条（只列一次，不是漏项）。")
    if _stats.get("scaffold"):
        notes.append(
            f"另有 {_stats['scaffold']} 条结构性文本（章节标题 / 表头 / 「下列条款…：」"
            "引导句）不属于可响应条款，未列入本表，也不计入红线。")

    return {"status": status, "items": items, "summary": summary, "notes": notes}


# ════════════════════════════════════════════════════════════════════
# 5.5 docx 内嵌表（**同一份 items**，只是渲染方式不同）
# ════════════════════════════════════════════════════════════════════

DOCX_SECTION_TITLE = "技术偏离表"

_DOCX_HEADER = ("序号", "技术参数（招标要求）", "投标响应", "偏离类型", "支撑材料/说明")

#: 旧链路（``generator._render_deviation_table`` → ``DeviationChecker``）写出的章节标题。
#: Stage 会在写新表之前把这一段整段删掉 —— 否则同一份 docx 里会有两张口径不同的偏离表。
_LEGACY_TITLES = ("投标文件偏离表",)


def count_markdown_rows(markdown: str) -> int:
    """数 Markdown 成品里「## 偏离表」的**数据行**（不含表头与分隔行）。"""
    rows = 0
    inside = False
    saw_placeholder = False
    for line in (markdown or "").splitlines():
        if not inside:
            if line.startswith("## 偏离表"):
                inside = True
            continue
        if line.startswith("## "):
            break
        if line.startswith("|"):
            if "（无参数可列）" in line:
                saw_placeholder = True
            rows += 1
    if saw_placeholder:
        return 0
    return max(0, rows - 2)  # 去掉表头行 + 分隔行


def append_deviation_section(doc, items: List[Dict[str, Any]],
                             summary: Dict[str, Any]) -> int:
    """在 docx 末尾写「技术偏离表」章节，返回写入的**条款行数**。

    强调一律用 ``run.bold``（禁止 Markdown 星号进 Word）。
    """
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt

    doc.add_page_break()
    head = doc.add_heading(DOCX_SECTION_TITLE, level=1)
    for r in head.runs:
        r.font.size = Pt(16)
        r.bold = True

    lead = doc.add_paragraph()
    lead.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    lead.add_run(
        f"本表逐条响应招标文件中属技术/履约范畴的参数与★条款，共 {summary.get('total', 0)} 条；"
        "与同名 Markdown 报告同源同数。商务、形式、资格条款不在本表出现，"
        "由《非技术标响应清单》承接。"
    )

    if not items:
        warn = doc.add_paragraph()
        r = warn.add_run("未提取到任何技术参数 / ★条款，本表为空 —— **空表不等于无偏离**，"
                         "须人工核对招标文件后补填。".replace("**", ""))
        r.bold = True
        return 0

    table = doc.add_table(rows=len(items) + 1, cols=len(_DOCX_HEADER))
    table.style = "Table Grid"
    for j, text in enumerate(_DOCX_HEADER):
        cell = table.rows[0].cells[j]
        cell.text = text
        for para in cell.paragraphs:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for r in para.runs:
                r.bold = True
                r.font.size = Pt(9)

    for i, it in enumerate(items, 1):
        values = (
            str(it.get("no", i)),
            _star_prefix(it) + str(it.get("requirement", "")),
            str(it.get("response", "")),
            _deviation_cell(it),
            str(it.get("note", "") or ("（未给出替代方案/补偿措施）"
                                       if it.get("status") == STATUS_PENDING else "")),
        )
        cells = table.rows[i].cells
        for j, val in enumerate(values):
            cells[j].text = val
            for para in cells[j].paragraphs:
                para.alignment = (WD_ALIGN_PARAGRAPH.CENTER if j in (0, 3)
                                  else WD_ALIGN_PARAGRAPH.LEFT)
                for r in para.runs:
                    r.font.size = Pt(8)
                    if j == 3 and it.get("is_redline"):
                        r.bold = True

    return len(items)


def _paragraph_style_map(doc) -> Dict[Any, str]:
    """元素 → 样式名（lxml 元素可哈希）。"""
    out: Dict[Any, str] = {}
    for p in doc.paragraphs:
        try:
            out[p._element] = (p.style.name or "")
        except Exception:  # noqa: BLE001
            out[p._element] = ""
    return out


def _is_heading_name(name: str) -> bool:
    n = (name or "").strip().lower()
    return n.startswith("heading") or n.startswith("标题")


def _element_text(el) -> str:
    try:
        return re.sub(r"\s+", " ", "".join(el.itertext())).strip()
    except Exception:  # noqa: BLE001
        return ""


def remove_legacy_deviation_block(doc) -> int:
    """删除旧链路（DeviationChecker + deviation_table.py）写进 docx 的整段偏离表。

    旧表与 Markdown **各算一遍**，且把商务/资格条款也算进去 —— 同一份标书出现
    两张条数、口径都不同的偏离表，评标人一眼看出是机器拼的。这里按标题定位，
    一直删到**下一个标题**（任意级别）为止，返回删除的元素数。
    """
    body = doc.element.body
    children = list(body)
    style_map = _paragraph_style_map(doc)

    title_idx = None
    for idx, el in enumerate(children):
        if not el.tag.endswith("}p"):
            continue
        txt = _element_text(el)
        if txt in _LEGACY_TITLES or (len(txt) <= 60 and txt.endswith("投标文件偏离表")):
            title_idx = idx
            break
    if title_idx is None:
        return 0

    # 紧邻其前若是空段/分页段，一并删掉，避免留下半页空白
    start = title_idx
    if start > 0:
        prev = children[start - 1]
        if prev.tag.endswith("}p") and not _element_text(prev):
            start -= 1

    removed = 0
    for idx in range(start, len(children)):
        el = children[idx]
        # 边界：旧表标题**之后**遇到的第一个标题即下一章节 → 停手
        if idx > title_idx and el.tag.endswith("}p") \
                and _is_heading_name(style_map.get(el, "")):
            break
        if el.tag.endswith("}sectPr"):
            # 页面设置不是正文内容，删了会让文档失去唯一 section（后续 add_table 直接崩）
            continue
        try:
            body.remove(el)
            removed += 1
        except Exception:  # noqa: BLE001
            break
    return removed


def write_docx_deviation_table(path: str, items: List[Dict[str, Any]],
                               summary: Dict[str, Any]) -> Dict[str, Any]:
    """把**同一份 items** 写进 docx（先删旧链路表与本节旧版，再追加）。

    Returns:
        ``{'written': True, 'rows': int, 'removed_legacy': int}``
    """
    from docx import Document

    from .star_response_stage import remove_section  # 幂等：按 H1 整段删除

    doc = Document(path)
    removed_legacy = remove_legacy_deviation_block(doc)
    removed_prev = remove_section(doc, DOCX_SECTION_TITLE)
    rows = append_deviation_section(doc, items, summary)
    doc.save(path)
    return {"written": True, "rows": rows,
            "removed_legacy": removed_legacy, "removed_previous": removed_prev}


# ════════════════════════════════════════════════════════════════════
# 6. Stage（@register_stage，不改 pipeline/__init__.py）
# ════════════════════════════════════════════════════════════════════

def _attr(req: Any, name: str, default: Any = None) -> Any:
    if isinstance(req, dict):
        return req.get(name, default)
    return getattr(req, name, default) if req is not None else default


def _ctx_flag(ctx: StageContext, name: str, default: bool = True) -> bool:
    val = _attr(getattr(ctx, "req", None), name, None)
    if val is not None:
        return bool(val)
    data = getattr(ctx, "data", None)
    if isinstance(data, dict) and data.get(name) is not None:
        return bool(data[name])
    return default


def _result_path(ctx: StageContext) -> str:
    p = ctx.get("result_path")
    return p if isinstance(p, str) else ""


def _parse_result(ctx: StageContext) -> Dict[str, Any]:
    """ctx → req → ctx.data 三处取解析结果（与 pro_stages 同口径，避开历史坑）。

    CLI 路径下 ``parse_result`` 挂在 req 上、``TenderParseStage`` 又会因此跳过执行
    → 只读 ``ctx["parse_result"]`` 会恒拿空 dict。**三处都没有时显式报错**，
    而不是把「没解析」伪装成「无参数」。
    """
    data = ctx.data if isinstance(ctx.data, dict) else {}
    empty: Optional[Dict[str, Any]] = None
    for value in (ctx.get("parse_result"),
                  _attr(getattr(ctx, "req", None), "parse_result"),
                  data.get("parse_result")):
        if not isinstance(value, dict):
            continue
        if value:
            return value
        if empty is None:
            empty = value
    if empty is not None:
        return empty
    raise DeviationTableError(
        "技术偏离表：ctx / req / data 中均无 parse_result（拒绝生成空表；"
        "请确认招标文件已解析）")


@register_stage("deviation_table")
class DeviationTableStage(Stage):
    """技术偏离表（逐条参数响应）→ docx 内嵌表 + ``<主文档名>_技术偏离表.md``。非阻断。

    v11.2：docx 表与 Markdown **共用** :func:`collect_deviation_items` 的同一份
    ``items``；写表前先删掉旧链路（DeviationChecker）留下的整段表，避免两张表并存。
    """

    name = "deviation_table"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        rp = _result_path(ctx)
        return _ctx_flag(ctx, "enable_deviation_table", True) and bool(rp) and Path(rp).exists()

    def run(self, ctx: StageContext) -> None:
        result_path = _result_path(ctx)
        parse_result = _parse_result(ctx)
        res = build_deviation_table(parse_result, "", draft_path=result_path)

        md_path = aux_path(ctx, result_path, "_技术偏离表.md")
        if md_path is None:
            res["notes"].append(
                "emit_auxiliary=False：未落盘 Markdown（结果仍保存在 ctx['deviation_table']）。")
        else:
            try:
                Path(md_path).parent.mkdir(parents=True, exist_ok=True)
                Path(md_path).write_text(res["markdown"], encoding="utf-8")
            except OSError as exc:
                raise DeviationTableError(
                    f"技术偏离表落盘失败：{md_path}（{type(exc).__name__}: {exc}）") from exc
            res["markdown_path"] = str(md_path)

        # ── docx 内嵌表：同一份 items，另一种渲染 ──
        docx_info: Dict[str, Any] = {"written": False, "rows": 0, "reason": ""}
        if parse_result.get("deviation_allowed") is False:
            # 招标明确「不允许偏离」→ 投标文件里本就不该出现偏离表（与 v9.4.1 同口径）
            docx_info["reason"] = "招标文件明确不允许偏离，docx 不写偏离表"
        else:
            try:
                docx_info = write_docx_deviation_table(
                    result_path, res["items"], res["summary"])
            except Exception as exc:  # noqa: BLE001 — 显式报错，不静默跳过
                raise DeviationTableError(
                    f"技术偏离表写入 docx 失败：{result_path}"
                    f"（{type(exc).__name__}: {exc}）") from exc

        # ── 同源同数断言（同一份 items 渲染两遍，条数必须一致）──
        md_rows = count_markdown_rows(res["markdown"])
        res["docx"] = docx_info
        res["same_source"] = (not docx_info["written"]
                              or (docx_info["rows"] == md_rows == res["summary"]["total"]))
        if docx_info["written"] and not res["same_source"]:
            raise DeviationTableError(
                "技术偏离表同源校验失败：docx 内嵌表 "
                f"{docx_info['rows']} 条 / Markdown {md_rows} 条 / 数据源 "
                f"{res['summary']['total']} 条 —— 三者必须相等（禁止两条链路各算一遍）")

        ctx.set("deviation_table", res)
