# -*- coding: utf-8 -*-
"""废标红线自查清单（可逐项勾选，30+ 项）。

用途
----
把 ``parse_tender`` 解析出的废标红线及其相关要求，转成**成稿后可逐项自查的
checklist**，对缺项高亮，并输出可直接放进交付物目录的 Markdown。

公开接口
--------
``build_redline_checklist(parse_result, draft_text="", *, draft_path="") -> dict``

口径一致性（**本模块刻意不另立一套判定**）
==========================================
1. **A/B/C 分类直接复用 ``scripts/selfcheck.py`` 的 ``bucket_of``**
   （``red_line_clauses`` 已有的「A 技术标实质 / B 程序商务报价 / C 承诺信誉资格」
   三分类，规则表 ``_BUCKET_RULES``，命中顺序 B→C→A，未命中默认 B）。
   非红线来源（星号条款/资格要求/强制声明/形式要件）走**同一张规则表**，
   仅在规则全不命中时改用「来源默认类别」，不新增任何分类规则。
2. **「已响应」判定直接 import ``pipeline.pre_submit_review`` 的函数**
   （``_match_keywords`` 承诺词表 / ``_FORMAT_EVIDENCE`` 形式要件证据词 /
   ``_norm`` / ``_excerpt`` / ``_read_docx_text`` / ``_field``），
   与封标前审查共用同一份实现，**不是复制**。

状态口径（保守）
----------------
- ``已响应``：成稿检出任一要求关键词/证据词（承诺词表命中即算，宁可少报）。
- ``缺失``：
  * 形式要件：证据词一个都检不到（与 #10 一致）；
  * A 类（技术标实质）红线/条款：检不到任何关键词。
- ``需人工确认``（**拿不准一律归这里，不硬判通过、也不硬判缺失**）：
  * 要求里提不出可核对关键词；
  * B/C 类属技术标范围外（商务标 / 承诺函 / 资格文件），本稿不承载，未检出响应时
    交人工确认，而非判缺失；
  * 未提供成稿文本（没有成稿就无法判定「缺」）；
  * 形式要件类型未知且无可核对证据词。

Markdown 产物
-------------
- 表格含「自查」勾选列（☑ / ☐）、序号 / 类别 / 来源 / 条款摘要 / 状态 / 命中证据 / 需人工动作；
- 缺项单独高亮成节；
- **不含未转义的 ``<`` ``>``**（所有动态文本统一转义，且正文不使用 HTML 标签与
  引用块 ``>``，防注入）。

硬约束
------
纯标准库；仅在需要 ``draft_path`` 时用 python-docx（工程既有依赖）。只读、不改输入。
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

# ── 复用 #10（封标前审查）的判定实现：同源，非复制 ──────────────────────
try:  # 常规（项目根在 sys.path）
    from pipeline.pre_submit_review import (  # type: ignore
        _FORMAT_EVIDENCE, _STRUCT_TOKENS, _excerpt, _field, _match_keywords,
        _norm, _read_docx_text,
    )
except Exception:  # noqa: BLE001 — 包内相对导入兜底
    from .pre_submit_review import (  # type: ignore
        _FORMAT_EVIDENCE, _STRUCT_TOKENS, _excerpt, _field, _match_keywords,
        _norm, _read_docx_text,
    )

#: 产品名称单一来源（用户 2026-10-29：名称永久固定为「工程标书工作台」）。
try:  # 常规
    from constants import PRODUCT_NAME
except Exception:  # noqa: BLE001 — 包内兜底
    try:
        from ..constants import PRODUCT_NAME  # type: ignore
    except Exception:  # noqa: BLE001
        PRODUCT_NAME = "工程标书工作台"

__all__ = ["build_redline_checklist"]

_MAX_ITEMS = 400
_CATEGORY_LABEL = {"A": "A 技术标实质", "B": "B 程序/商务/报价", "C": "C 承诺/信誉/资格"}

_STATUS_DONE = "已响应"
_STATUS_MANUAL = "需人工确认"
_STATUS_MISSING = "缺失"


# ════════════════════════════════════════════════════════════════════
# 1. 复用 scripts/selfcheck.py 的 A/B/C 分类规则（不另立）
# ════════════════════════════════════════════════════════════════════

def _load_classifier() -> Tuple[Optional[Any], Tuple[Tuple[str, Tuple[str, ...]], ...]]:
    """取回 ``bucket_of`` 与 ``_BUCKET_RULES``。

    优先常规 import（项目根在 sys.path）；否则按文件路径加载同一份源码。
    两者都失败时返回 (None, ())，由上层按「来源默认类别」降级并显式说明。
    """
    try:
        from scripts.selfcheck import _BUCKET_RULES, bucket_of  # type: ignore
        return bucket_of, tuple(_BUCKET_RULES)
    except Exception:  # noqa: BLE001
        pass
    try:
        import importlib.util  # noqa: PLC0415

        src = Path(__file__).resolve().parent.parent / "scripts" / "selfcheck.py"
        spec = importlib.util.spec_from_file_location("_bid_selfcheck_shared", str(src))
        if spec is None or spec.loader is None:
            return None, ()
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)  # type: ignore
        return getattr(mod, "bucket_of"), tuple(getattr(mod, "_BUCKET_RULES", ()))
    except Exception:  # noqa: BLE001
        return None, ()


_BUCKET_OF, _BUCKET_RULES = _load_classifier()
_CLASSIFIER_OK = _BUCKET_OF is not None


def _categorize(text: str, default: str) -> str:
    """与 ``bucket_of`` 同一张规则表、同一命中顺序；仅「全不命中」时用来源默认类别。"""
    if _CLASSIFIER_OK:
        for code, kws in _BUCKET_RULES:
            if any(k in text for k in kws):
                return code
        return default
    return default


def _category_of_redline(text: str) -> str:
    """废标红线沿用 ``bucket_of`` 原样（含其默认 B）。"""
    if _CLASSIFIER_OK:
        try:
            return _BUCKET_OF(text)
        except Exception:  # noqa: BLE001
            pass
    return _categorize(text, "B")


_RE_LEAD_NUM = re.compile(r"^[\s\d０-９.．、,，:：;；|｜]+")

# 形式要件类型 → 中文短标签：同一句招标要求常同时对应「盖章」「签字」等多个要件，
# 类型写进摘要，清单里才不会出现几行摘要一模一样、只能靠人工动作区分的条目。
_FORMAT_LABELS: Dict[str, str] = {
    "seal": "盖章", "signature": "签字", "binding": "装订", "copy": "份数",
    "electronic": "电子件", "sealed": "密封", "legal_rep": "法人",
}


def _dedup_fingerprint(text: str) -> str:
    """跨来源去重指纹：全文归一 + 去掉前导序号与表格分隔符。

    为什么必须这样做（真样例实测）：同一条废标条款会**同时**出现在
    ``red_line_clauses`` 与 ``disqualify_clauses_structured`` 里，而且两份的文本
    形态不同 —— 一份是表格行压平后的「1 | 投标文件未按…」，一份是纯正文
    「投标文件未按…」。只按截断后的 ``rule`` 文本判重，这两条键值不同 → 整条
    重复进清单（某真实样例 64 项里有 20 项是副本，占 31%）。
    指纹取**全文**而非 40 字截断，避免不同条款因前 40 字相同被误合并。
    """
    s = _norm(text).replace("|", " ").replace("｜", " ")
    return re.sub(r"\s+", "", _RE_LEAD_NUM.sub("", s))


# ════════════════════════════════════════════════════════════════════
# 2. 条目收集
# ════════════════════════════════════════════════════════════════════

def _iter_sources(parse_result: Dict[str, Any]):
    """按来源依次产出 (source, raw_item, kind, default_category)。

    kind: 'clause'（承诺/条款类，走关键词判定）| 'format'（形式要件，走证据词判定）
    default_category: 非红线来源在「规则全不命中」时采用的类别（红线传 None → 严格用 bucket_of）。
    非列表字段一律跳过（防止把 dict 的键当成条款）。
    """
    groups = (
        (("red_line_clauses", "disqualify_clauses_structured"), "clause", None),
        (("star_clauses",), "clause", "A"),            # 星号承诺默认为技术标实质
        (("mandatory_declarations",), "clause", "A"),
        (("qualification_reqs",), "clause", "C"),
        (("format_requirements",), "format", "B"),
    )
    for keys, kind, default_cat in groups:
        for key in keys:
            value = parse_result.get(key)
            if not isinstance(value, list):
                continue
            for it in value:
                yield key, it, kind, default_cat


def _format_tokens(req: Dict[str, Any]) -> Tuple[Tuple[str, ...], str]:
    """形式要件的成稿证据词与缺失建议（与 #10 同一张表）。"""
    rtype = str(req.get("type") or "").strip()
    text = _field(req, "text", "content")
    base, advice = _FORMAT_EVIDENCE.get(rtype, ((), ""))
    struct = tuple(t for t in _STRUCT_TOKENS if t in text)
    return tuple(dict.fromkeys(tuple(base) + struct)), advice


def _judge_clause(text: str, category: str, draft_norm: str,
                  draft_ok: bool) -> Tuple[str, str, str]:
    """条款类判定 → (status, evidence, manual_action)。"""
    kws = _match_keywords(text)
    if not kws:
        return (_STATUS_MANUAL, "",
                "要求中提不出可核对关键词，请人工核对该条是否已响应")
    hits = [k for k in kws if k in draft_norm]
    if hits:
        return _STATUS_DONE, "、".join(hits[:6]), ""
    if not draft_ok:
        return (_STATUS_MANUAL, "",
                "未提供成稿文本，无法自动核对；请提供成稿后重跑")
    if category == "A":
        return (_STATUS_MISSING, "",
                f"在正文对应章节补充对「{'、'.join(kws[:3])}」的响应与承诺")
    return (_STATUS_MANUAL, "",
            "属技术标范围外（商务标 / 承诺函 / 资格文件），请在对应文件中确认")


def _judge_format(req: Dict[str, Any], draft_norm: str, draft_ok: bool
                  ) -> Tuple[str, str, str]:
    """形式要件判定 → (status, evidence, manual_action)。"""
    tokens, advice = _format_tokens(req)
    if not tokens:
        return (_STATUS_MANUAL, "",
                "该形式要件无法按类型自动核对，请人工确认已落实（签字/盖章/装订/密封等）")
    if not draft_ok:
        return (_STATUS_MANUAL, "",
                "未提供成稿文本，无法自动核对；请提供成稿后重跑")
    hits = [t for t in tokens if _norm(t) in draft_norm]
    if hits:
        return _STATUS_DONE, "、".join(hits[:6]), ""
    return (_STATUS_MISSING, "",
            advice or f"按招标要求补充形式要件：{'/'.join(tokens[:4])}")


# ════════════════════════════════════════════════════════════════════
# 3. Markdown 产物
# ════════════════════════════════════════════════════════════════════

def _md_esc(text: Any) -> str:
    """Markdown 单元格转义：HTML 元字符 + 表格分隔符 + 换行。"""
    s = re.sub(r"\s+", " ", str(text or "").strip())
    s = s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    s = s.replace("|", "\\|")
    return s


_MD_CHECK = {_STATUS_DONE: "☑", _STATUS_MANUAL: "☐", _STATUS_MISSING: "☐"}


def _render_markdown(items: List[Dict[str, Any]], summary: Dict[str, Any],
                     notes: List[str]) -> str:
    lines: List[str] = ["# 废标红线自查清单", ""]
    if not items:
        lines.append("未解析到废标红线条款（parse_result 中 red_line_clauses / "
                     "disqualify_clauses_structured / star_clauses / qualification_reqs / "
                     "mandatory_declarations / format_requirements 均为空）。")
        lines.append("")
        lines.append("封标前请人工按招标文件逐条自查；若确认招标文件确有废标条款，"
                     "请先重新执行解析（必要时先做 OCR / 解密）。")
        for n in notes:
            lines.append(f"- {n}")
        return "\n".join(lines) + "\n"

    dist = summary.get("by_category") or {}
    lines += [
        f"- 条款总项：{summary.get('total', 0)}",
        f"- 已响应：{summary.get('done', 0)}",
        f"- 需人工确认：{summary.get('manual', 0)}",
        f"- 缺失：{summary.get('missing', 0)}",
        f"- 分类分布：A {dist.get('A', 0)} / B {dist.get('B', 0)} / C {dist.get('C', 0)}",
        "- 数据来源：red_line_clauses / disqualify_clauses_structured / star_clauses / "
        "qualification_reqs / mandatory_declarations / format_requirements",
        "- 判定口径：承诺词表命中即视为已响应（与封标前审查同源）；A/B/C 分类沿用"
        " scripts/selfcheck.py 的 bucket_of；拿不准的一律标「需人工确认」，不硬判",
        "",
        "## 自查表",
        "",
        "| 自查 | 序号 | 类别 | 来源 | 条款摘要 | 状态 | 命中证据 | 需人工动作 |",
        "|---|---|---|---|---|---|---|---|",
    ]
    for it in items:
        lines.append("| {chk} | {no} | {cat} | {src} | {rule} | {st} | {ev} | {act} |".format(
            chk=_MD_CHECK.get(it["status"], "☐"),
            no=it["no"],
            cat=it["category"] or "-",
            src=_md_esc(it["source"]),
            rule=_md_esc(it["rule"]),
            st=_md_esc(it["status"]),
            ev=_md_esc(it["evidence"]),
            act=_md_esc(it["manual_action"]),
        ))

    missing = [it for it in items if it["status"] == _STATUS_MISSING]
    manual = [it for it in items if it["status"] == _STATUS_MANUAL]
    lines += ["", "## ❌ 缺失（须处理后才能封标）", ""]
    if missing:
        for it in missing:
            lines.append(f"{it['no']}. （{it['category'] or '-'} / {_md_esc(it['source'])}）"
                         f"{_md_esc(it['rule'])}")
    else:
        lines.append("无")
    lines += ["", "## ⚠️ 需人工确认", ""]
    if manual:
        for it in manual:
            lines.append(f"{it['no']}. （{it['category'] or '-'} / {_md_esc(it['source'])}）"
                         f"{_md_esc(it['rule'])}")
    else:
        lines.append("无")

    lines += [
        "",
        "## 说明",
        "",
        f"- 本清单由「{PRODUCT_NAME}」自动生成，仅作封标前自查线索；"
        "「已响应」指成稿中检出相关表述，**不等于评审通过**。",
        "- 资质 / 业绩真实性、签章、密封与递交须人工完成。",
        "- 拿不准的条目统一标「需人工确认」，未做「通过」推定。",
    ]
    for n in notes:
        lines.append(f"- {n}")
    return "\n".join(lines) + "\n"


# ════════════════════════════════════════════════════════════════════
# 4. 主入口
# ════════════════════════════════════════════════════════════════════

def build_redline_checklist(parse_result: Dict[str, Any], draft_text: str = "",
                            *, draft_path: str = "") -> Dict[str, Any]:
    """把废标红线转成可逐项自查的清单（含 Markdown 成品）。

    Args:
        parse_result: ``parse_tender`` 产出的解析结果。
        draft_text: 成稿全文文本；为空且给了 ``draft_path`` 时自行用 python-docx 读取。
        draft_path: 成稿 docx 路径（可选）。

    Returns:
        ``{'items': [...], 'summary': {...}, 'markdown': str}``
    """
    if not isinstance(parse_result, dict):
        parse_result = {}
    text = draft_text if isinstance(draft_text, str) else ""
    if not text.strip() and draft_path:
        text = _read_docx_text(draft_path)
    draft_ok = bool(text.strip())
    draft_norm = _norm(text)

    items: List[Dict[str, Any]] = []
    seen: Dict[str, int] = {}          # 去重指纹 → items 下标（保留首次出现的来源）
    merged = 0
    truncated = 0
    entries = [
        (source, raw, kind, default_cat)
        for source, raw, kind, default_cat in _iter_sources(parse_result)
        if len(_field(raw, "content", "text", "name")) >= 6
    ]
    for source, raw, kind, default_cat in entries:
        text_of = _field(raw, "content", "text", "name")
        rule = _excerpt(text_of)
        fp = _dedup_fingerprint(text_of)
        if kind == "format":
            # 形式要件按「同文本 + 同类型」判重：同一句话常同时对应盖章/签字两类，
            # 两类的成稿证据词与缺失建议不同，合并会丢掉一类，故类型计入指纹。
            ftype = str((raw.get("type") if isinstance(raw, dict) else "") or "")
            fp += "#" + ftype
            label = _FORMAT_LABELS.get(ftype, "")
            if label:
                rule = "[" + label + "] " + _excerpt(text_of, 40 - len(label) - 3)
        if fp and fp in seen:
            merged += 1
            prev = items[seen[fp]]
            if source != prev["source"]:
                prev["also_in"] = (prev.get("also_in", "") + "、" + source).strip("、")
            continue

        if kind == "format":
            category = _categorize(str(raw.get("type") or "") + text_of
                                   if isinstance(raw, dict) else text_of, default_cat)
            status, evidence, action = _judge_format(
                raw if isinstance(raw, dict) else {"text": text_of}, draft_norm, draft_ok)
        else:
            category = (_category_of_redline(text_of) if default_cat is None
                        else _categorize(text_of, default_cat))
            status, evidence, action = _judge_clause(text_of, category, draft_norm, draft_ok)

        if len(items) >= _MAX_ITEMS:
            truncated += 1
            continue
        if fp:
            seen[fp] = len(items)
        items.append({
            "no": len(items) + 1,
            "category": category,
            "rule": rule,
            "source": source,
            "status": status,
            "manual_action": action,
            "evidence": evidence,
        })

    done = sum(1 for it in items if it["status"] == _STATUS_DONE)
    manual = sum(1 for it in items if it["status"] == _STATUS_MANUAL)
    missing = sum(1 for it in items if it["status"] == _STATUS_MISSING)
    by_cat = {c: sum(1 for it in items if it["category"] == c) for c in ("A", "B", "C")}

    notes: List[str] = []
    if not _CLASSIFIER_OK:
        notes.append("A/B/C 分类器（scripts/selfcheck.py）不可用，类别取来源默认值，请人工复核。")
    if not draft_ok and items:
        notes.append("未提供成稿文本：全部条目只能标记为「需人工确认」，无法判定缺项。")
    if truncated:
        notes.append(f"条款数超出上限 {_MAX_ITEMS}，已截断（约 {truncated} 条未纳入）。")
    if merged:
        notes.append(f"同一要求的重复条目已合并 {merged} 项（同一条款常同时出现在多个解析字段里，只列一次）。")

    summary = {
        "total": len(items),
        "done": done,
        "manual": manual,
        "missing": missing,
        "by_category": by_cat,
    }
    return {
        "items": items,
        "summary": summary,
        "markdown": _render_markdown(items, summary, notes),
    }
