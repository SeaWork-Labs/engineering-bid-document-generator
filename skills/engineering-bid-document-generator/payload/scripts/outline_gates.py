#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""大纲阶段三卡关卡（P4-1 监督关卡产品化）。

清单原文只给了「生成大纲后自动跑三卡」，没有定义三卡口径。**本模块落地的三卡口径如下
（产物中同样显式写出，便于用户校正）**：

====================  ================================================  ==========================================
卡                    检查什么                                          判据 / NG 级别
====================  ================================================  ==========================================
卡一 · 覆盖卡         大纲每章是否承接 ≥1 个招标评分项；有没有评分项      评分项未映射到任何章 = 漏项 = **NG**；
                      没有任何章节承接                                  章节不承接任何评分项 = 提示（不判 NG）
卡二 · 篇幅卡         各章页数/字数预算是否与所承接评分项分值成正比      高分项预算 ≤ 低分项预算（分值差 ≥1.5 倍）
                                                                        = 篇幅倒挂 = **FAIL**（不判 NO-GO）
卡三 · 矛盾卡         大纲内部数值与承诺是否自洽                        同指标多值 / 章节承诺与评分项冲突 /
                                                                       工期与工序逻辑冲突 = 全部进**待决策清单**
====================  ================================================  ==========================================

总判定：覆盖卡漏项 → ``NO-GO``；矛盾卡命中或篇幅卡倒挂 → ``NEEDS-DECISION``；全部通过 → ``GO``。

CLI
---
::

    python scripts/outline_gates.py --outline <大纲.md|大纲.docx|计划.json> \\
        --scoring <评分表.docx|评分项.json|评分项.md> [--json] [--output <报告.md>]

输入宽容度（三种大纲都吃）
--------------------------
1. ``planner.plan_chapters`` 输出结构（dict / JSON 文件：``{"chapters":[{"title","target_pages"...}]}``）；
2. Markdown 大纲（``# 第1章 xxx`` / ``## 第1章 xxx`` / ``第1章 xxx`` 均可，块内识别
   ``页数/字数`` 预算与 ``承接评分项：`` 声明）；
3. docx 大纲（Heading 样式 / ``第N章`` 段落 / 章节表格三列均可）。

评分项输入：``.json``（list / ``{"score_items":[...]}`` / ``{名称: 分值}``）、
``.docx``（评分表：表头含「评分项 + 分值」按列取；无表头按行取；再回落到
``scoring_strategy.parse_score_items`` 的「名称（N分）」识别）、``.md``/``.txt``。

硬约束：纯标准库 + 工程既有 python-docx；只读输入，不改任何既有模块。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

_ROOT = Path(__file__).resolve().parents[1]
if str(_ROOT) not in sys.path:
    sys.path.insert(0, str(_ROOT))

try:  # 扁平模块 → bid_core.* 包路径垫片（与 scripts/parse_tender.py 同序）
    import _package_shim  # noqa: F401,E402
except Exception:  # noqa: BLE001 — 已在包内导入时无需垫片
    pass

__all__ = [
    "GATES",
    "REPORT_SUFFIX",
    "build_outline_gate_report",
    "load_outline",
    "load_scoring_items",
    "main",
]

REPORT_SUFFIX = "_大纲关卡报告.md"

GATE_COVERAGE = "卡一 · 覆盖卡"
GATE_BUDGET = "卡二 · 篇幅卡"
GATE_CONFLICT = "卡三 · 矛盾卡"
GATES: Tuple[str, str, str] = (GATE_COVERAGE, GATE_BUDGET, GATE_CONFLICT)

VERDICT_GO = "GO"
VERDICT_NO_GO = "NO-GO"
VERDICT_DECISION = "NEEDS-DECISION"

STATUS_PASS = "PASS"
STATUS_FAIL = "FAIL"
STATUS_UNKNOWN = "需人工确认"
STATUS_DECISION = "NEEDS-DECISION"

# 评分项 → 章节 视为「承接」的最低匹配度；低于该值一律算未映射（宁可报漏项，不放过）
_MATCH_MIN = 0.55
# 篇幅倒挂判定：高分项分值 ≥ 低分项 1.5 倍，预算却不多于低分项
_BUDGET_GAP_RATIO = 1.5

_MAX_DECISIONS = 40
_MAX_INVERSIONS = 30


# ════════════════════════════════════════════════════════════════════
# 0. 基础工具
# ════════════════════════════════════════════════════════════════════

_SCORE_SUFFIX_RE = re.compile(r"\s*[（(]\s*\d+(?:\.\d+)?\s*分\s*[）)]\s*$")
_LEAD_NUM_RE = re.compile(r"^\s*(?:\d+(?:\.\d+)*[.、．)）:：]|[一二三四五六七八九十]+[、.．)）])\s*")
_CHAPTER_PREFIX_RE = re.compile(
    r"^第\s*[一二三四五六七八九十百千零〇两0-9０-９]+\s*[章节篇部]\s*[、.．:：]?\s*")
_PUNCT_RE = re.compile(r"[\s\u3000·・,，。;；:：、|｜（）()\[\]【】《》<>“”\"'’‘`~!！?？\-—_/\\]+")


def _clean_name(raw: Any) -> str:
    """评分项/章节名归一：去分值与行首序号（仅用于匹配，不改原文展示）。"""
    s = str(raw or "").strip()
    s = _SCORE_SUFFIX_RE.sub("", s)
    s = _LEAD_NUM_RE.sub("", s)
    return s.strip(" 　、，,。.;；:：-—")


def _norm_title(raw: Any) -> str:
    """匹配用归一：去章号/分值/标点空白，转小写。"""
    s = _clean_name(raw)
    s = _CHAPTER_PREFIX_RE.sub("", s)
    return _PUNCT_RE.sub("", s).lower()


def _grams(s: str) -> set:
    return {s[i:i + 2] for i in range(len(s) - 1)} or ({s} if s else set())


def _dice(a: str, b: str) -> float:
    ga, gb = _grams(a), _grams(b)
    if not ga or not gb:
        return 0.0
    return 2 * len(ga & gb) / (len(ga) + len(gb))


def _lcs(a: str, b: str) -> str:
    """最长公共子串（只用于给匹配依据一个可读说法，规模很小）。"""
    if not a or not b:
        return ""
    best, end, cur = 0, 0, [0] * (len(b) + 1)
    for i in range(1, len(a) + 1):
        prev = 0
        for j in range(1, len(b) + 1):
            tmp = cur[j]
            cur[j] = prev + 1 if a[i - 1] == b[j - 1] else 0
            if cur[j] > best:
                best, end = cur[j], i
            prev = tmp
    return a[end - best:end]


def _md_esc(text: Any) -> str:
    """Markdown 单元格转义（HTML 元字符 + 表格分隔符 + 换行）。"""
    s = re.sub(r"\s+", " ", str(text or "").strip())
    s = s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return s.replace("|", "\\|")


def _fmt_num(v: Any) -> str:
    try:
        f = float(v)
    except (TypeError, ValueError):
        return str(v or "-")
    return str(int(f)) if abs(f - round(f)) < 1e-9 else f"{f:.1f}"


# ════════════════════════════════════════════════════════════════════
# 1. 大纲读取（计划 dict / markdown / docx 三种）
# ════════════════════════════════════════════════════════════════════

_HEAD_MD_RE = re.compile(r"^(#{1,6})\s*(.+?)\s*$")
_ZHANG_RE = re.compile(
    r"^第\s*([一二三四五六七八九十百千零〇两0-9０-９]+)\s*[章篇部]\s*[、.．:：]?\s*(.*)$")
_JIE_RE = re.compile(r"^第\s*[一二三四五六七八九十百千零〇两0-9０-９]+\s*节\s*[、.．:：]?\s*(.*)$")
_TABLE_ROW_RE = re.compile(r"^\|(.+)\|\s*$")

_PAGES_PATTERNS = (
    re.compile(r"页数\s*[:：=]?\s*(\d+(?:\.\d+)?)"),
    re.compile(r"(?:计划|预算|预计|目标)\s*(?:页数)?\s*[:：=]?\s*(\d+(?:\.\d+)?)\s*页"),
    re.compile(r"[（(]\s*(\d+(?:\.\d+)?)\s*页\s*[）)]"),
    re.compile(r"(\d+(?:\.\d+)?)\s*(?:页|P)(?![a-zA-Z0-9])"),
)
_WORDS_PATTERNS = (
    re.compile(r"字数\s*[:：=]?\s*(\d+(?:\.\d+)?)"),
    re.compile(r"(\d{3,7})\s*字"),
    re.compile(r"(\d+(?:\.\d+)?)\s*万\s*字"),
)
_DECLARED_RE = re.compile(
    r"(?:承接|对应|关联|覆盖|所属)?\s*评分项\s*[:：]\s*(.+)$")


def _new_chapter(title: str) -> Dict[str, Any]:
    return {
        "title": _clean_name(title) or str(title or "").strip(),
        "pages": None,
        "words": None,
        "declared": [],
        "text": [],
    }


def _chapter_from_dict(raw: Dict[str, Any]) -> Dict[str, Any]:
    ch = _new_chapter(str(raw.get("title") or raw.get("name") or raw.get("chapter") or ""))
    for key in ("target_pages", "pages", "page_budget", "planned_pages"):
        if ch["pages"] is None and isinstance(raw.get(key), (int, float)) and raw.get(key) > 0:
            ch["pages"] = float(raw[key])
    for key in ("target_words", "words", "char_budget", "planned_words"):
        if ch["words"] is None and isinstance(raw.get(key), (int, float)) and raw.get(key) > 0:
            ch["words"] = float(raw[key])
    declared = raw.get("score_items") or raw.get("declared_items") or []
    for it in declared:
        name = it.get("name") or it.get("title") if isinstance(it, dict) else it
        if name:
            ch["declared"].append(str(name))
    if raw.get("declared"):
        ch["declared"].extend(str(x) for x in raw["declared"] if x)
    return ch


def load_outline(source: Any, *, label: str = "") -> Dict[str, Any]:
    """读取大纲，返回 ``{'chapters': [...], 'text': str, 'kind': str, 'label': str}``。

    source 可为：plan dict（plan_chapters 输出）、JSON 文件路径、md/txt 路径、docx 路径。
    """
    kind = ""
    if isinstance(source, dict):
        chapters = [_chapter_from_dict(c) for c in (source.get("chapters") or []) if isinstance(c, dict)]
        text = "\n".join(
            str(x) for x in (source.get("text") or source.get("outline_text") or "").splitlines())
        return _finish_outline(chapters, text, "计划(plan_chapters)", label or "plan")
    if isinstance(source, (list, tuple)):
        chapters = [_chapter_from_dict(c) for c in source if isinstance(c, dict)]
        return _finish_outline(chapters, "", "章节列表", label or "list")

    path = Path(str(source))
    suffix = path.suffix.lower()
    if suffix == ".json":
        data = json.loads(path.read_text(encoding="utf-8-sig"))
        res = load_outline(data, label=str(path))
        res["kind"] = "计划(JSON)"
        return res
    if suffix == ".docx":
        lines = _read_docx_lines(path)
        parsed = _parse_outline_lines(lines)
        return _finish_outline(parsed["chapters"], "\n".join(parsed["loose"]),
                               "docx", label or str(path))
    text = path.read_text(encoding="utf-8-sig", errors="replace")
    parsed = _parse_outline_lines(text.splitlines())
    return _finish_outline(parsed["chapters"], "\n".join(parsed["loose"]),
                           "markdown", label or str(path))


def _finish_outline(chapters: List[Dict[str, Any]], loose_text: str,
                    kind: str, label: str) -> Dict[str, Any]:
    full = "\n".join(
        [loose_text] + ["\n".join(c.get("text") or []) for c in chapters]).strip()
    return {
        "chapters": chapters,
        "text": full,
        "loose_text": loose_text or "",
        "kind": kind,
        "label": label,
    }


def _parse_outline_lines(lines: Iterable[str]) -> Dict[str, Any]:
    """行序列 → 章节列表。识别 # 标题 / 第N章 / 表格行首列，块内抽预算与承接声明。

    两段式：先判断这份大纲里有没有「第N章」写法；有则只认「第N章」（其余标题降为正文），
    没有则把所有 markdown 标题当作章 —— 避免把文档大标题（如「技术标大纲」）误判成章。
    """
    chapters: List[Dict[str, Any]] = []
    loose: List[str] = []
    cur: Optional[Dict[str, Any]] = None

    raw_lines = [ln for ln in lines if (ln or "").strip()]

    def _strip_md(s: str) -> str:
        m = _HEAD_MD_RE.match(s.strip())
        return m.group(2).strip() if m else s.strip()

    has_zhang = any(_ZHANG_RE.match(_strip_md(ln)) for ln in raw_lines)

    for raw in raw_lines:
        stripped = raw.strip()

        title: Optional[str] = None
        table_pages: Optional[float] = None

        m_md = _HEAD_MD_RE.match(stripped)
        if m_md:
            candidate = m_md.group(2).strip()
            if _ZHANG_RE.match(candidate) or (
                    not has_zhang and _looks_like_chapter_title(candidate)):
                title = candidate
        elif _ZHANG_RE.match(stripped):
            title = stripped
        else:
            m_row = _TABLE_ROW_RE.match(stripped)
            if m_row:
                cells = [c.strip() for c in m_row.group(1).split("|")]
                if cells and (_ZHANG_RE.match(cells[0])
                              or (not has_zhang and _looks_like_chapter_title(cells[0]))):
                    title = cells[0]
                    for cell in cells[1:]:
                        val = _first_number(
                            cell, _PAGES_PATTERNS + (re.compile(r"^(\d+(?:\.\d+)?)$"),))
                        if val is not None:
                            table_pages = val
                            break
            elif _JIE_RE.match(stripped):
                # 节：并到当前章正文，不单独成章
                if cur is not None:
                    cur["text"].append(stripped)

        if title:
            cur = _new_chapter(title)
            if table_pages is not None:
                cur["pages"] = table_pages
            chapters.append(cur)
            continue

        if cur is None:
            loose.append(stripped)
            continue

        cur["text"].append(stripped)
        m_decl = _DECLARED_RE.search(stripped)
        if m_decl:
            for part in re.split(r"[、，,；;]", m_decl.group(1)):
                part = part.strip()
                if len(part) >= 2:
                    cur["declared"].append(part)
        if cur["pages"] is None:
            val = _first_number(stripped, _PAGES_PATTERNS)
            if val is not None:
                cur["pages"] = val
        if cur["words"] is None:
            val = _first_number(stripped, _WORDS_PATTERNS)
            if val is not None:
                cur["words"] = val

    return {"chapters": chapters, "loose": loose}


def _looks_like_chapter_title(text: str) -> bool:
    """无 # / 无「第N章」时的兜底：形如「一、xxx」「1. xxx」且短、不成句。"""
    s = (text or "").strip()
    if len(s) < 4 or len(s) > 40:
        return False
    if s[-1] in "。；;，,！？!?":
        return False
    if re.match(r"^\d+[.、．]\s*\S{2,}$", s):
        return True
    return bool(re.match(r"^[一二三四五六七八九十]+[、.．]\s*\S{2,}$", s))


def _first_number(text: str, patterns: Sequence[re.Pattern]) -> Optional[float]:
    for pat in patterns:
        m = pat.search(text)
        if not m:
            continue
        try:
            val = float(m.group(1))
        except (TypeError, ValueError):
            continue
        if "万" in m.group(0):
            val *= 10000
        return val
    return None


def _read_docx_lines(path: Path) -> List[str]:
    """docx → 行序列。Heading/标题样式补 # 前缀，表格行压成 ``| a | b |``。"""
    try:
        from docx import Document  # noqa: PLC0415
    except Exception:  # noqa: BLE001
        raise RuntimeError("读取 docx 需要 python-docx（工程既有依赖），当前不可用")
    try:
        doc = Document(str(path))
    except Exception as exc:  # noqa: BLE001
        raise RuntimeError(f"无法打开 docx：{path}（{type(exc).__name__}: {exc}）") from exc

    lines: List[str] = []
    for p in doc.paragraphs:
        t = (p.text or "").strip()
        if not t:
            continue
        style = ""
        try:
            style = str(p.style.name or "") if p.style is not None else ""
        except Exception:  # noqa: BLE001
            style = ""
        level = 0
        if "Heading" in style or "标题" in style:
            m = re.search(r"(\d)", style)
            level = min(int(m.group(1)) if m else 1, 6)
        if level:
            lines.append("#" * level + " " + t)
        else:
            lines.append(t)

    for tbl in doc.tables:
        for row in tbl.rows:
            seen: set = set()
            cells: List[str] = []
            for c in row.cells:
                if id(c._tc) in seen:
                    continue
                seen.add(id(c._tc))
                cells.append(re.sub(r"\s+", " ", (c.text or "").strip()))
            if any(cells):
                lines.append("| " + " | ".join(cells) + " |")
    return lines


# ════════════════════════════════════════════════════════════════════
# 2. 评分项读取
# ════════════════════════════════════════════════════════════════════

_HEADER_NAME_KEYS = ("评分项", "评分因素", "评审因素", "评审项目", "评分内容", "考核内容", "项目", "内容")
_HEADER_SCORE_KEYS = ("分值", "分数", "权重", "满分", "标准分", "得分")
_HEADER_JUNK = set(_HEADER_NAME_KEYS) | set(_HEADER_SCORE_KEYS)
_SCORE_CELL_RE = re.compile(r"^(\d+(?:\.\d+)?)\s*分?$")
_INLINE_ITEM_RE = re.compile(r"([^\n|（(]{2,40})[（(]\s*(\d+(?:\.\d+)?)\s*分\s*[）)]")


def _norm_score_value(raw: Any) -> Optional[float]:
    if isinstance(raw, (int, float)):
        return float(raw) if raw > 0 else None
    s = str(raw or "").strip().replace("分", "").strip()
    if not re.match(r"^\d+(?:\.\d+)?$", s):
        return None
    v = float(s)
    return v if v > 0 else None


def _score_item(name: Any, score: Any, source: str = "") -> Optional[Dict[str, Any]]:
    nm = _clean_name(name)
    val = _norm_score_value(score)
    if not nm or len(nm) < 2 or val is None:
        return None
    return {"name": nm, "score": val, "source": source}


def _dedup_items(items: Iterable[Dict[str, Any]]) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    seen: Dict[str, int] = {}
    for it in items:
        key = _norm_title(it["name"])
        if not key:
            continue
        if key in seen:
            prev = out[seen[key]]
            if it["score"] > prev["score"]:
                prev["score"] = it["score"]
            continue
        seen[key] = len(out)
        out.append(dict(it))
    return out


def load_scoring_items(source: Any, *, label: str = "") -> List[Dict[str, Any]]:
    """读取评分项。支持 dict / list / .json / .docx / .md / .txt。"""
    if isinstance(source, list):
        items = []
        for it in source:
            if isinstance(it, dict):
                got = _score_item(it.get("name") or it.get("title") or it.get("内容"),
                                  it.get("score", it.get("weight", it.get("分值"))), label)
            else:
                items.append(None)
                got = None
            if got:
                items.append(got)
        return _dedup_items([i for i in items if i])
    if isinstance(source, dict):
        for key in ("score_items", "items", "scoring_items", "评分项"):
            if isinstance(source.get(key), list):
                return load_scoring_items(source[key], label=label)
        # {名称: 分值}
        mapped = [_score_item(k, v, label) for k, v in source.items()
                  if isinstance(v, (int, float, str))]
        return _dedup_items([m for m in mapped if m])

    path = Path(str(source))
    suffix = path.suffix.lower()
    if suffix == ".json":
        data = json.loads(path.read_text(encoding="utf-8-sig"))
        return load_scoring_items(data, label=label or str(path))
    if suffix == ".docx":
        rows = _read_docx_rows(path)
        items = _items_from_table_rows(rows)
        text = "\n".join(_read_docx_lines(path))
        items += _items_from_text(text)
        return _dedup_items(items)
    text = path.read_text(encoding="utf-8-sig", errors="replace")
    return _dedup_items(_items_from_text(text))


def _items_from_text(text: str) -> List[Dict[str, Any]]:
    """「名称（N分）」识别：优先复用 scoring_strategy.parse_score_items（口径同源）。"""
    items: List[Dict[str, Any]] = []
    try:
        from scoring_strategy import parse_score_items  # noqa: PLC0415

        for it in parse_score_items(text) or []:
            got = _score_item(it.get("name"), it.get("score"), "scoring_strategy")
            if got:
                items.append(got)
    except Exception:  # noqa: BLE001 — 依赖不可用时走本地正则
        pass
    if not items:
        for m in _INLINE_ITEM_RE.finditer(text):
            got = _score_item(m.group(1), m.group(2), "文本正则")
            if got:
                items.append(got)
    return items


def _read_docx_rows(path: Path) -> List[List[str]]:
    try:
        from docx import Document  # noqa: PLC0415
    except Exception:  # noqa: BLE001
        return []
    try:
        doc = Document(str(path))
    except Exception:  # noqa: BLE001
        return []
    rows: List[List[str]] = []
    for tbl in doc.tables:
        for row in tbl.rows:
            seen: set = set()
            cells: List[str] = []
            for c in row.cells:
                if id(c._tc) in seen:
                    continue
                seen.add(id(c._tc))
                cells.append(re.sub(r"\s+", " ", (c.text or "").strip()))
            if any(cells):
                rows.append(cells)
    return rows


def _items_from_table_rows(rows: List[List[str]]) -> List[Dict[str, Any]]:
    """评分表逐行取「名称 + 分值」：先按表头定位列，无表头时按行启发式取。"""
    items: List[Dict[str, Any]] = []
    col_name: Optional[int] = None
    col_score: Optional[int] = None
    for cells in rows:
        if not any(cells):
            continue
        if col_name is None:
            ni = next((i for i, c in enumerate(cells)
                       if any(k in c for k in _HEADER_NAME_KEYS) and len(c) <= 12), None)
            si = next((i for i, c in enumerate(cells)
                       if any(k in c for k in _HEADER_SCORE_KEYS) and len(c) <= 12), None)
            if ni is not None and si is not None and ni != si:
                col_name, col_score = ni, si
                continue

        if col_name is not None and col_score is not None:
            if max(col_name, col_score) >= len(cells):
                continue
            got = _score_item(cells[col_name], cells[col_score], "评分表(表头列)")
            if got:
                items.append(got)
            continue

        # 无表头：名称 = 首个 ≥3 字且非纯数字的单元格；分值 = 最靠右的纯数字单元格
        nums = [(i, _norm_score_value(c)) for i, c in enumerate(cells)]
        nums = [(i, v) for i, v in nums if v is not None and v <= 100]
        if not nums:
            continue
        si, sv = nums[-1]
        ni = next((i for i, c in enumerate(cells)
                   if i != si and len(c) >= 3 and _norm_score_value(c) is None
                   and c not in _HEADER_JUNK), None)
        if ni is None:
            continue
        got = _score_item(cells[ni], sv, "评分表(行推断)")
        if got:
            items.append(got)
    return items


# ════════════════════════════════════════════════════════════════════
# 3. 卡一 · 覆盖卡
# ════════════════════════════════════════════════════════════════════

def _load_route_keywords() -> Dict[str, List[str]]:
    try:
        from planner import _CHAPTER_ROUTE_KEYWORDS  # noqa: PLC0415
        return dict(_CHAPTER_ROUTE_KEYWORDS)
    except Exception:  # noqa: BLE001
        return {}


_ROUTE_KEYWORDS = _load_route_keywords()


def _route_skeleton(name: str) -> Optional[str]:
    """复用 planner 的骨架章路由表：评分项 → 最贴近的骨架章名（无匹配 None）。"""
    best, best_kw = None, 0
    for title, kws in _ROUTE_KEYWORDS.items():
        for kw in kws:
            if kw in name and len(kw) > best_kw:
                best, best_kw = title, len(kw)
    return best


def _match_score(item_name: str, chapter: Dict[str, Any]) -> Tuple[float, str]:
    """评分项 → 章节 匹配度（0~1）与依据。低于 ``_MATCH_MIN`` 视为未承接。"""
    a = _norm_title(item_name)
    b = _norm_title(chapter.get("title"))
    for d in chapter.get("declared") or []:
        nd = _norm_title(d)
        if nd and a and (a in nd or nd in a):
            return 1.0, "大纲显式承接"
    if not a or not b:
        return 0.0, ""
    if a in b or b in a:
        if min(len(a), len(b)) >= 3:
            return 0.95, "名称包含"
    d = _dice(a, b)
    if d >= _MATCH_MIN:
        return round(d, 2), "名称相似"
    # 公共片段只有在「主题词前置」时才算数：中文章名/评分项名都是主题在前，
    # 故要求公共片段是两者的前缀。否则「安全生产保证措施」与「质量保证措施」
    # 会因共享后缀「保证措施」被误判为同一项（真漏项被吞掉）。
    lcs = _lcs(a, b)
    if len(lcs) >= 4 and (a.startswith(lcs) or b.startswith(lcs)):
        return 0.65, f"公共片段「{lcs}」"
    skel = _route_skeleton(a)
    if skel:
        nb = _norm_title(skel)
        if nb in b or _dice(nb, b) >= 0.6:
            return 0.70, "骨架章路由"
    return 0.0, ""


def check_coverage(chapters: List[Dict[str, Any]],
                   items: List[Dict[str, Any]]) -> Dict[str, Any]:
    """卡一：每个评分项必须映射到 ≥1 章；未映射 = 漏项（NG 级）。"""
    matrix: List[Dict[str, Any]] = []
    covered_ids: Dict[str, int] = {}
    for it in items:
        best = (0.0, "", None)
        for idx, ch in enumerate(chapters):
            score, why = _match_score(it["name"], ch)
            if score > best[0]:
                best = (score, why, idx)
        hit = best[0] >= _MATCH_MIN
        row = {
            "name": it["name"],
            "score": it["score"],
            "covered": hit,
            "chapter": chapters[best[2]]["title"] if hit else "",
            "chapter_index": best[2] if hit else None,
            "match": best[0],
            "why": best[1],
        }
        matrix.append(row)
        if hit:
            covered_ids[it["name"]] = best[2]

    uncovered = [r for r in matrix if not r["covered"]]
    orphan = [ch["title"] for i, ch in enumerate(chapters) if i not in set(covered_ids.values())]

    status = STATUS_FAIL if uncovered else STATUS_PASS
    reasons: List[str] = []
    if uncovered:
        reasons.append("漏项 {} 个：{}".format(
            len(uncovered), "、".join(r["name"] for r in uncovered[:6]))
            + ("…" if len(uncovered) > 6 else ""))
    if orphan:
        reasons.append(f"另有 {len(orphan)} 章未承接任何评分项（提示，不判 NG）")

    return {
        "gate": GATE_COVERAGE,
        "status": status,
        "matrix": matrix,
        "uncovered": uncovered,
        "orphan_chapters": orphan,
        "reasons": reasons,
        "ng": status == STATUS_FAIL,
    }


# ════════════════════════════════════════════════════════════════════
# 4. 卡二 · 篇幅卡
# ════════════════════════════════════════════════════════════════════

def check_budget(chapters: List[Dict[str, Any]], coverage: Dict[str, Any]) -> Dict[str, Any]:
    """卡二：承接评分项的章预算应与分值成正比；高分项预算 ≤ 低分项 = 篇幅倒挂。"""
    per_item: Dict[int, List[Dict[str, Any]]] = {}
    for row in coverage["matrix"]:
        if row["covered"]:
            per_item.setdefault(int(row["chapter_index"]), []).append(row)

    # 预算单位：页优先（≥2 章给了页数），其次字数；两者都不足则无法比较
    if sum(1 for c in chapters if c.get("pages")) >= 2:
        unit, key = "页", "pages"
    elif sum(1 for c in chapters if c.get("words")) >= 2:
        unit, key = "字", "words"
    else:
        unit, key = "", ""

    rows: List[Dict[str, Any]] = []
    for idx, groups in per_item.items():
        ch = chapters[idx]
        total = ch.get(key) if key else None
        score_sum = sum(float(g["score"]) for g in groups) or 1.0
        for g in groups:
            budget = None
            if total:
                if len(groups) == 1:
                    budget = float(total)
                else:  # 一章承接多项：按分值占比分摊，避免把共享预算算成倒挂
                    budget = float(total) * float(g["score"]) / score_sum
            rows.append({
                "name": g["name"],
                "score": float(g["score"]),
                "chapter": ch["title"],
                "budget": budget,
                "unit": unit,
                "per_score": (budget / float(g["score"])) if (budget and g["score"]) else None,
                "shared": len(groups) > 1,
            })

    known = [r for r in rows if r["budget"]]
    inversions: List[Dict[str, Any]] = []
    for hi in known:
        for lo in known:
            if hi is lo:
                continue
            if hi["score"] >= lo["score"] * _BUDGET_GAP_RATIO and hi["budget"] <= lo["budget"] + 1e-9:
                inversions.append({
                    "high_item": hi["name"], "high_score": hi["score"], "high_budget": hi["budget"],
                    "low_item": lo["name"], "low_score": lo["score"], "low_budget": lo["budget"],
                    "unit": unit,
                })
                if len(inversions) >= _MAX_INVERSIONS:
                    break
        if len(inversions) >= _MAX_INVERSIONS:
            break

    if len(known) < 2:
        status = STATUS_UNKNOWN
        reasons = ["大纲未给出可比的篇幅预算（页/字数），无法判定是否倒挂；请在大纲中写明各章页数"]
    elif inversions:
        status = STATUS_FAIL
        reasons = [f"篇幅倒挂 {len(inversions)} 处（高分项预算未高于低分项）"]
    else:
        status = STATUS_PASS
        reasons = []

    return {
        "gate": GATE_BUDGET,
        "status": status,
        "unit": unit or "页",
        "rows": rows,
        "inversions": inversions,
        "reasons": reasons,
        "ng": False,
    }


# ════════════════════════════════════════════════════════════════════
# 5. 卡三 · 矛盾卡 → 待决策清单
# ════════════════════════════════════════════════════════════════════

_METRIC_SPECS: Tuple[Dict[str, Any], ...] = (
    {
        "key": "工期",
        "label": "总工期",
        "patterns": (
            (re.compile(r"(?:总工期|计划工期|施工工期|合同工期|工期)\s*(?:为|是|：|:)?\s*(\d{2,4})\s*(?:个)?\s*(?:日历天|天|日)"), 1),
            (re.compile(r"(?:总工期|计划工期|施工工期|合同工期|工期)\s*(?:为|是|：|:)?\s*(\d{1,2}(?:\.\d+)?)\s*个?\s*月"), 30),
            (re.compile(r"(?:总工期|计划工期|施工工期|合同工期|工期)\s*(?:为|是|：|:)?\s*(\d{1,2}(?:\.\d+)?)\s*年"), 360),
        ),
    },
    {
        "key": "保修期",
        "label": "保修/质保/缺陷责任期",
        "patterns": (
            (re.compile(r"(?:保修期|质保期|缺陷责任期|养护期|服务期)\s*(?:为|是|：|:)?\s*(\d{1,2})\s*年"), 365),
            (re.compile(r"(?:保修期|质保期|缺陷责任期|养护期|服务期)\s*(?:为|是|：|:)?\s*(\d{1,2})\s*个?\s*月"), 30),
            (re.compile(r"(?:保修期|质保期|缺陷责任期)\s*(?:为|是|：|:)?\s*(\d{1,4})\s*(?:天|日)"), 1),
        ),
    },
    {
        "key": "建筑面积",
        "label": "建筑面积",
        "patterns": (
            (re.compile(r"(?:总?建筑面积)\s*(?:约|为|：|:)?\s*([\d,]+(?:\.\d+)?)\s*(?:万平米|万平方米)"), 10000),
            (re.compile(r"(?:总?建筑面积)\s*(?:约|为|：|:)?\s*([\d,]+(?:\.\d+)?)\s*(?:平方米|平米|㎡|m2)"), 1),
        ),
    },
    {
        "key": "建筑高度",
        "label": "建筑高度",
        "patterns": (
            (re.compile(r"(?:建筑高度|檐口高度|檐高)\s*(?:约|为|：|:)?\s*(\d+(?:\.\d+)?)\s*(?:米|m)"), 1),
        ),
    },
    {
        "key": "层数",
        "label": "层数",
        "patterns": (
            (re.compile(r"地上\s*(\d{1,2})\s*层"), 1),
        ),
    },
    {
        "key": "质量目标",
        "label": "质量目标",
        "patterns": (
            (re.compile(r"质量目标\s*(?:为|是|：|:)?\s*(合格|优良|省优|国优|鲁班奖)"), 1),
        ),
    },
)

_NEGATION_RE = re.compile(r"(不包含|不含|不涉及|不提供|不响应|无需|无须|不适用|不予|不承诺|不参与)")
_LOGIC_AFTER_RE = re.compile(
    r"(竣工|完工|验收|交付)[^。；;\n]{0,8}(?:后|之后)[^。；;\n]{0,12}"
    r"(开工|进场|开始施工|开始主体|主体施工|土方施工)")
_LOGIC_REVERSE_RE = re.compile(
    r"(主体|装修|安装|竣工)[^。；;\n]{0,6}(?:完成后|结束后|完工后)[^。；;\n]{0,10}"
    r"(基础|土方|开工|进场)")
_PHASE_ORDER = {"开工": 0, "基础": 1, "主体": 2, "装修": 3, "竣工": 4}
_PHASE_DAY_RE = re.compile(
    r"第?\s*(\d{1,4})\s*天[^。；;\n]{0,10}(开工|基础|主体|装修|竣工)")
_PHASE_DAY_RE2 = re.compile(
    r"(开工|基础|主体|装修|竣工)[^。；;\n\d]{0,8}第?\s*(\d{1,4})\s*天")


def _decision(no: int, topic: str, conflict: str, opt_a: str, opt_b: str,
              advice: str, where: str = "") -> Dict[str, Any]:
    return {
        "no": no,
        "topic": topic,
        "conflict": conflict,
        "option_a": opt_a,
        "option_b": opt_b,
        "advice": advice,
        "reason": "",
        "where": where,
    }


def _collect_metric_values(chapters: List[Dict[str, Any]], loose_text: str
                           ) -> List[Dict[str, Any]]:
    """同指标多值：按指标归一后比较，≥2 个不同取值 → 一条矛盾。"""
    buckets: Dict[str, Dict[str, Any]] = {}
    blocks: List[Tuple[str, str]] = [(ch["title"], "\n".join(ch.get("text") or []))
                                     for ch in chapters]
    blocks.append(("全文（前言）", loose_text or ""))
    for where, text in blocks:
        if not text:
            continue
        for spec in _METRIC_SPECS:
            for pat, factor in spec["patterns"]:
                for m in pat.finditer(text):
                    raw_num = m.group(1)
                    try:
                        if spec["key"] in ("质量目标",):
                            canon = raw_num
                        else:
                            canon = round(float(raw_num.replace(",", "")) * factor, 2)
                    except (TypeError, ValueError):
                        continue
                    b = buckets.setdefault(spec["key"], {
                        "label": spec["label"], "values": {}, "where": {}})
                    disp = m.group(0).strip()
                    b["values"].setdefault(str(canon), disp)
                    b["where"].setdefault(str(canon), where)

    conflicts: List[Dict[str, Any]] = []
    for key, b in buckets.items():
        if len(b["values"]) < 2:
            continue
        buckets_list = sorted(b["values"].items(), key=lambda kv: _safe_float(kv[0]))
        detail = "；".join(
            f"{b['where'][k]}：「{v}」" for k, v in buckets_list[:6])
        conflicts.append({
            "kind": "同指标多值",
            "topic": f"统一「{b['label']}」口径",
            "conflict": f"大纲中「{b['label']}」出现 {len(b['values'])} 个不同取值 —— {detail}",
            "option_a": f"采用「{buckets_list[0][1]}」（取较小/较早口径）",
            "option_b": f"采用「{buckets_list[-1][1]}」（取较大/较晚口径）",
            "advice": "以招标文件（或已中标口径）为唯一准绳，全稿统一为单一取值；"
                      "若两值分别指总目标与阶段目标，须在对应章节写明口径，避免评委按低值打分。",
            "where": "、".join(dict.fromkeys(b["where"].values())),
        })
    return conflicts


def _safe_float(v: str) -> float:
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def _collect_negation_conflicts(chapters: List[Dict[str, Any]],
                                coverage: Dict[str, Any]) -> List[Dict[str, Any]]:
    """章节承诺与评分项冲突：承接某评分项的章里出现「不含/不涉及/不提供…」且指向该项。"""
    out: List[Dict[str, Any]] = []
    by_chapter: Dict[int, List[Dict[str, Any]]] = {}
    for row in coverage["matrix"]:
        if row["covered"]:
            by_chapter.setdefault(int(row["chapter_index"]), []).append(row)

    for idx, items in by_chapter.items():
        ch = chapters[idx]
        text = "\n".join(ch.get("text") or [])
        if not text:
            continue
        for sentence in re.split(r"[。；;\n]", text):
            if not _NEGATION_RE.search(sentence):
                continue
            for it in items:
                name = it["name"]
                probes = [name] + [name[i:i + 3] for i in range(len(name) - 2)]
                hit = next((p for p in probes if len(p) >= 2 and p in sentence), None)
                if not hit:
                    continue
                out.append({
                    "kind": "章节承诺与评分项冲突",
                    "topic": f"「{ch['title']}」是否真的承载「{name}」",
                    "conflict": f"第 {idx + 1} 章承接评分项「{name}」（{_fmt_num(it['score'])} 分），"
                                f"但正文出现否定表述：「{sentence.strip()[:60]}」",
                    "option_a": "删除该否定表述，按评分项要求正面响应并承诺",
                    "option_b": "保留否定表述，同时把该评分项改由其它章节承接（并同步改大纲）",
                    "advice": "评分项对应的否定表述最容易被判「不响应」，建议优先选项 A；"
                              "确因范围外而不做的，必须在偏离表中显式说明。",
                    "where": ch["title"],
                })
                break
    return out


def _collect_logic_conflicts(chapters: List[Dict[str, Any]], loose_text: str
                             ) -> List[Dict[str, Any]]:
    """工期与工序逻辑冲突：竣工后开工 / 主体完成后做基础 / 天序颠倒。"""
    out: List[Dict[str, Any]] = []
    blocks: List[Tuple[str, str]] = [(ch["title"], "\n".join(ch.get("text") or []))
                                     for ch in chapters]
    blocks.append(("全文（前言）", loose_text or ""))

    for where, text in blocks:
        for m in _LOGIC_AFTER_RE.finditer(text):
            out.append({
                "kind": "工期与工序逻辑冲突",
                "topic": "修正工序与工期节点表述",
                "conflict": f"{where}：「{m.group(0).strip()}」——竣工/验收之后才开始施工，逻辑倒置",
                "option_a": "改为「开工/进场后…，竣工前完成」的正常工序表述",
                "option_b": "若确指保修期/运维期内的二次施工，改写为「竣工交付后（保修期内）…」并注明依据",
                "advice": "评委按工序逻辑核对总进度计划，倒置表述会被直接判「方案不可行」；建议按选项 A 统一改写。",
                "where": where,
            })
        for m in _LOGIC_REVERSE_RE.finditer(text):
            out.append({
                "kind": "工期与工序逻辑冲突",
                "topic": "修正工序先后顺序",
                "conflict": f"{where}：「{m.group(0).strip()}」——后续工序完成后才做前序工序",
                "option_a": "按「基础→主体→装修→竣工」重排并同步总进度计划",
                "option_b": "若为局部穿插施工，注明「分区流水、非全断面」及对应分区",
                "advice": "工序倒置会被判不响应工期要求；建议按选项 A 重排，穿插施工须写清分区与流水段。",
                "where": where,
            })
        pairs = _phase_days(text)
        if len(pairs) >= 2:
            pairs.sort(key=lambda p: p[1])
            for (p1, d1), (p2, d2) in zip(pairs, pairs[1:]):
                if _PHASE_ORDER[p1] > _PHASE_ORDER[p2] and d1 <= d2:
                    out.append({
                        "kind": "工期与工序逻辑冲突",
                        "topic": "统一里程碑天数",
                        "conflict": f"{where}：「{p1}」排在第 {d1} 天，「{p2}」排在第 {d2} 天，后序工序反而更早",
                        "option_a": f"按工序顺序调整：「{p2}」提前到第 {d1} 天之前，「{p1}」顺延",
                        "option_b": "保留现排期，但注明并行施工的作业面与前置条件",
                        "advice": "里程碑天序颠倒会被判进度计划不成立；建议按选项 A 调整。",
                        "where": where,
                    })
    return out


def _phase_days(text: str) -> List[Tuple[str, int]]:
    pairs: List[Tuple[str, int]] = []
    for m in _PHASE_DAY_RE.finditer(text):
        pairs.append((m.group(2), int(m.group(1))))
    for m in _PHASE_DAY_RE2.finditer(text):
        pairs.append((m.group(1), int(m.group(2))))
    return pairs


def check_conflicts(chapters: List[Dict[str, Any]], coverage: Dict[str, Any],
                    loose_text: str = "") -> Dict[str, Any]:
    """卡三：矛盾全部转成「待决策清单」条目（事项/冲突点/选项A/选项B/建议/决策理由）。"""
    found: List[Dict[str, Any]] = []
    found += _collect_metric_values(chapters, loose_text)
    found += _collect_negation_conflicts(chapters, coverage)
    found += _collect_logic_conflicts(chapters, loose_text)

    dedup: List[Dict[str, Any]] = []
    seen: set = set()
    for it in found:
        key = (it["kind"], it["conflict"])
        if key in seen:
            continue
        seen.add(key)
        dedup.append(it)
        if len(dedup) >= _MAX_DECISIONS:
            break

    decisions = [
        _decision(i + 1, it["topic"], it["conflict"], it["option_a"], it["option_b"],
                  it["advice"], it.get("where", ""))
        for i, it in enumerate(dedup)
    ]
    status = STATUS_DECISION if decisions else STATUS_PASS
    return {
        "gate": GATE_CONFLICT,
        "status": status,
        "hits": dedup,
        "decisions": decisions,
        "reasons": ([f"命中 {len(decisions)} 项矛盾，已全部转入待决策清单"] if decisions else []),
        "ng": False,
    }


# ════════════════════════════════════════════════════════════════════
# 6. 组装 + Markdown 报告
# ════════════════════════════════════════════════════════════════════

_GATE_DEFINITION = (
    ("卡一 · 覆盖卡", "大纲每章是否承接 ≥1 个招标评分项；有没有评分项没有任何章节承接",
     "评分项未映射到任何章 = 漏项 = NG"),
    ("卡二 · 篇幅卡", "各章页数/字数预算是否与所承接评分项的**分值**成正比",
     "高分项（≥1.5 倍分值）预算 ≤ 低分项 = 篇幅倒挂 = FAIL"),
    ("卡三 · 矛盾卡", "大纲内部数值与承诺是否自洽（同指标多值 / 章节承诺与评分项冲突 / 工期与工序逻辑冲突）",
     "命中即进「待决策清单」，由用户拍板并填写决策理由"),
)


def build_outline_gate_report(outline: Any, scoring: Any, *,
                              outline_label: str = "",
                              scoring_label: str = "") -> Dict[str, Any]:
    """跑三卡，返回 ``{verdict, cards, decisions, markdown, ...}``。

    Args:
        outline: 计划 dict / 大纲 md 路径 / docx 路径 / JSON 路径。
        scoring: 评分项 list / dict / JSON / docx / md 路径。
    """
    od = load_outline(outline, label=outline_label)
    items = load_scoring_items(scoring, label=scoring_label)
    chapters = od["chapters"]

    if not items:
        raise ValueError("未读到任何评分项（评分表为空或格式无法识别），"
                         "三卡无法成立；请提供含「评分项 + 分值」的评分表。")
    if not chapters:
        raise ValueError("未读到任何章节（大纲为空或格式无法识别）；"
                         "支持 plan_chapters 输出、# 第N章 形式的 markdown、docx。")

    coverage = check_coverage(chapters, items)
    budget = check_budget(chapters, coverage)
    conflict = check_conflicts(chapters, coverage, od.get("loose_text") or "")

    if coverage["status"] == STATUS_FAIL:
        verdict = VERDICT_NO_GO
    elif conflict["decisions"] or budget["status"] == STATUS_FAIL:
        verdict = VERDICT_DECISION
    else:
        verdict = VERDICT_GO

    result: Dict[str, Any] = {
        "verdict": verdict,
        "gates": list(GATES),
        "cards": {
            "coverage": coverage,
            "budget": budget,
            "conflict": conflict,
        },
        "decisions": conflict["decisions"],
        "summary": {
            "chapters": len(chapters),
            "scoring_items": len(items),
            "scoring_total": round(sum(float(i["score"]) for i in items), 2),
            "uncovered": len(coverage["uncovered"]),
            "orphan_chapters": len(coverage["orphan_chapters"]),
            "inversions": len(budget["inversions"]),
            "decisions": len(conflict["decisions"]),
        },
        "sources": {
            "outline": od["label"],
            "outline_kind": od["kind"],
            "scoring": scoring_label or "",
        },
    }
    result["markdown"] = _render_report(result, od, items)
    return result


def _render_report(res: Dict[str, Any], od: Dict[str, Any],
                   items: List[Dict[str, Any]]) -> str:
    cov = res["cards"]["coverage"]
    bud = res["cards"]["budget"]
    con = res["cards"]["conflict"]
    s = res["summary"]
    verdict = res["verdict"]

    lines: List[str] = ["# 大纲关卡报告", ""]
    lines += [
        f"- 总判定：**{verdict}**",
        f"- 输入大纲：{_md_esc(od['label'] or '-')}（来源：{_md_esc(od['kind'])}，{s['chapters']} 章）",
        f"- 评分项：{s['scoring_items']} 项，合计 {_fmt_num(s['scoring_total'])} 分",
        f"- 三卡：{GATE_COVERAGE} → {cov['status']}；{GATE_BUDGET} → {bud['status']}；"
        f"{GATE_CONFLICT} → {con['status']}",
        "",
        "## 本报告的三卡 = 哪三卡",
        "",
        "| 卡 | 检查什么 | 判据 |",
        "|---|---|---|",
    ]
    for name, what, rule in _GATE_DEFINITION:
        lines.append(f"| {name} | {what} | {rule} |")
    lines += ["", "（清单原文只写「跑三卡」，未定义口径；以上为本工具落地的口径，可按需校正。）", ""]

    # ── 卡一 ────────────────────────────────────────────────
    lines += ["## 卡一 · 覆盖卡", "", f"**结论：{cov['status']}**"]
    if cov["uncovered"]:
        lines += ["", f"漏项 {len(cov['uncovered'])} 个（NG 级，直接导致总判定 NO-GO）：", "",
                  "| 序号 | 评分项 | 分值 |", "|---|---|---|"]
        for i, r in enumerate(cov["uncovered"], 1):
            lines.append(f"| {i} | {_md_esc(r['name'])} | {_fmt_num(r['score'])} |")
    lines += ["", "### 覆盖矩阵", "",
              "| 评分项 | 分值 | 承接章节 | 匹配度 | 依据 |", "|---|---|---|---|---|"]
    for r in cov["matrix"]:
        lines.append("| {} | {} | {} | {} | {} |".format(
            _md_esc(r["name"]), _fmt_num(r["score"]),
            _md_esc(r["chapter"]) if r["covered"] else "**（无）**",
            (f"{r['match']:.2f}" if r["covered"] else "-"),
            _md_esc(r["why"]) or "-"))
    lines += ["", "### 未承接任何评分项的章节（提示，不判 NG）", ""]
    if cov["orphan_chapters"]:
        for t in cov["orphan_chapters"]:
            lines.append(f"- {_md_esc(t)}")
    else:
        lines.append("无")

    # ── 卡二 ────────────────────────────────────────────────
    lines += ["", "## 卡二 · 篇幅卡", "", f"**结论：{bud['status']}**", ""]
    if bud["rows"]:
        lines += ["| 评分项 | 分值 | 承接章节 | 预算（" + bud["unit"] + "） | 每分预算 |",
                  "|---|---|---|---|---|"]
        for r in bud["rows"]:
            lines.append("| {} | {} | {} | {} | {} |".format(
                _md_esc(r["name"]), _fmt_num(r["score"]), _md_esc(r["chapter"]),
                _fmt_num(r["budget"]) if r["budget"] else "**未给**",
                _fmt_num(round(r["per_score"], 2)) if r["per_score"] else "-"))
    else:
        lines.append("无可比预算：大纲未按章给出页数/字数。")
    lines += ["", "### 篇幅倒挂", ""]
    if bud["inversions"]:
        for it in bud["inversions"]:
            lines.append(
                f"- {_md_esc(it['high_item'])}（{_fmt_num(it['high_score'])} 分，"
                f"{_fmt_num(it['high_budget'])} 页）≤ {_md_esc(it['low_item'])}"
                f"（{_fmt_num(it['low_score'])} 分，{_fmt_num(it['low_budget'])} 页）")
    else:
        lines.append("无")

    # ── 卡三 ────────────────────────────────────────────────
    lines += ["", "## 卡三 · 矛盾卡", "", f"**结论：{con['status']}**"]
    if con["hits"]:
        lines += ["", "| 序号 | 类型 | 事项 | 冲突点 | 位置 |", "|---|---|---|---|---|"]
        for i, h in enumerate(con["hits"], 1):
            lines.append("| {} | {} | {} | {} | {} |".format(
                i, _md_esc(h["kind"]), _md_esc(h["topic"]),
                _md_esc(h["conflict"]), _md_esc(h.get("where", ""))))
    else:
        lines += ["", "未命中矛盾（同指标单值、章节承诺与评分项一致、工序顺序成立）。"]

    # ── 待决策清单 ──────────────────────────────────────────
    lines += ["", "## 待决策清单", ""]
    if con["decisions"]:
        lines += ["矛盾点一律不自动拍板：请逐条勾选选项并**填写决策理由**，"
                  "理由为空视为未决策（本报告据此仍为 NEEDS-DECISION）。", "",
                  "| 序号 | 事项 | 冲突点 | 选项A | 选项B | 建议 | 决策理由（用户填） |",
                  "|---|---|---|---|---|---|---|"]
        for d in con["decisions"]:
            lines.append("| {} | {} | {} | {} | {} | {} | {} |".format(
                d["no"], _md_esc(d["topic"]), _md_esc(d["conflict"]),
                _md_esc(d["option_a"]), _md_esc(d["option_b"]),
                _md_esc(d["advice"]), _md_esc(d["reason"]) or "（待填）"))
    else:
        lines.append("无（卡三未命中矛盾，无需用户决策）。")

    # ── 判定规则 ────────────────────────────────────────────
    lines += [
        "", "## 判定规则", "",
        "- 覆盖卡有任何评分项未映射到章（漏项）→ **NO-GO**（NG 级，不允许放行）。",
        "- 矛盾卡命中 → 全部进待决策清单，总判定 **NEEDS-DECISION**，须用户逐条给理由。",
        "- 篇幅卡倒挂 → 总判定 **NEEDS-DECISION**（须调整预算或删并章节后重跑）。",
        "- 以上均无 → **GO**。",
        "",
        "## 匹配口径与逃生口",
        "",
        "- 评分项 → 章节按「大纲显式承接声明 ＞ 名称包含 ＞ 名称相似（二元组 Dice ≥ 0.55）"
        "＞ 公共片段（≥4 字且为主题前缀）＞ 骨架章路由」，匹配度 < 0.55 视为未承接。",
        "- 若确认某评分项已被覆盖但被判漏项，请在该章写一行 "
        "`承接评分项：<评分项原名>` 后重跑（显式承接优先级最高）。",
        "- 一节（`第N节`）不单独成章，并入所属章正文参与矛盾扫描。",
        "",
    ]
    return "\n".join(lines)


# ════════════════════════════════════════════════════════════════════
# 7. CLI
# ════════════════════════════════════════════════════════════════════

def main(argv: Optional[Sequence[str]] = None) -> int:
    ap = argparse.ArgumentParser(
        description="大纲阶段三卡关卡（覆盖卡 / 篇幅卡 / 矛盾卡）→《大纲关卡报告》")
    ap.add_argument("--outline", required=True,
                    help="大纲：.md / .docx / .json（plan_chapters 输出）")
    ap.add_argument("--scoring", required=True,
                    help="评分表：.docx / .json / .md / .txt")
    ap.add_argument("--json", action="store_true", help="以 JSON 输出结果（不含 markdown 正文）")
    ap.add_argument("--output", help="报告落盘路径（默认与大纲同目录 <stem>_大纲关卡报告.md）")
    args = ap.parse_args(argv)

    outline_path = Path(args.outline)
    try:
        res = build_outline_gate_report(
            str(outline_path), str(args.scoring),
            outline_label=str(outline_path), scoring_label=str(args.scoring))
    except (ValueError, RuntimeError, OSError) as exc:
        print(f"[outline_gates] 失败：{exc}", file=sys.stderr)
        return 2

    out_path = Path(args.output) if args.output else \
        outline_path.parent / (outline_path.stem + REPORT_SUFFIX)
    try:
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(res["markdown"], encoding="utf-8")
    except OSError as exc:
        print(f"[outline_gates] 报告落盘失败：{out_path}（{exc}）", file=sys.stderr)
        return 2
    res["markdown_path"] = str(out_path)

    if args.json:
        payload = {k: v for k, v in res.items() if k != "markdown"}
        payload["markdown_path"] = str(out_path)
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        print(res["markdown"])
        print(f"\n[outline_gates] 报告已写入：{out_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
