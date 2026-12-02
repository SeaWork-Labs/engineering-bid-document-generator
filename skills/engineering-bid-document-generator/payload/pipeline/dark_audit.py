# -*- coding: utf-8 -*-
"""暗标格式自检（Dark-bid Audit）—— docx 级公司标识残留检测。

定位
----
暗标（匿名评审）要求「投标文件不得出现投标人名称 / 标识」。生成阶段的
``dark_formatter`` 会在写正文时把自称词与第三方单位名泛化，但**成稿仍有残留渠道**：
页眉页脚、目录、附表单元格、以及经常被忽略的**文档属性**（作者 / 公司 / 最后修改者 /
备注）。本模块在**成稿 docx 上**逐处复检，输出残留清单交人工确认。

口径复用（**不另起一套**）
------------------------
公司全称的判定与「空白归一化」**直接复用** ``pipeline.pre_submit_review`` 的
``_RE_COMPANY`` / ``_norm`` / ``_field``（见 ``pre_submit_review`` 第 4.4 节
「暗标场景残留公司标识」）—— 同一正则、同一归一化，保证「成稿自检」与
「封标前审查」两个出口对同一段文本给出**一致**结论。

检查位置
--------
- **正文**：``doc.paragraphs``（非目录样式段）
- **目录**：样式名含 ``TOC`` / ``目录`` 的段落
- **页眉 / 页脚**：各 section 的 header / footer（段落 + 表格）
- **表格**：``doc.tables`` 单元格
- **文档属性**：``core_properties``（author / last_modified_by / comments / keywords …
  等文本属性）+ ``docProps/app.xml`` 的 ``Company`` / ``Manager``

判定依据
--------
调用方传入的 ``company_names`` / ``third_party_entities``（字符串或 ``{'name': ...}``），
以及 ``_RE_COMPANY`` 命中的公司全称（``XX有限公司 / XX集团 / XX建工 / XX工程局`` 等）。

⚠️ 纪律：只检测 + 给建议，**绝不自动删改正文**
--------------------------------------------
本模块默认**只读**：输出 ``hits`` 清单与替换建议，正文 / 页眉页脚 / 目录 / 表格的
删改**必须交人工**（暗标一旦漏改就是废标级事故，机器不该替人拍板）。
仅**文档属性**这一类允许可选的程序化清理，且独立成 ``scrub_core_properties``，
**不与检测混在一起、默认不调用**。
``sanitize=True`` 也不违背这条：它**只在副本上做**，原文档一字不改（见下）。

公开接口
--------
``audit_dark_bid(docx_path, *, company_names=None, third_party_entities=None,
                 deep=False, sanitize=False) -> dict``
``scan_entities(text, names) -> list``          # 纯函数，供复用与测试
``scan_non_company_residuals(text) -> list``    # 纯函数：自称词 / 证号 / ``***`` 检出
``scrub_core_properties(docx_path) -> dict``    # 可选：仅清理 core_properties（留痕返回）
``scrub_extended_properties(docx_path) -> dict``  # 可选：清 app.xml 的 Company/Manager
``sanitize_dark_copy(docx_path, ...) -> dict``  # 可选：另存去标识稿（**改副本、不改原件**）

v11.0.0 并入（都**默认关闭**，均只新增、不改既有判定）
----------------------------------------------------
- ``deep=True``：除公司标识外，再检出**自称词**（``DarkFormatter.DEFAULT_FILTER_WORDS``
  ∪ ``selfcheck._DARK_SELF_WORDS``）、**身份标识/证号**（``selfcheck._ID_LIKE``）、
  **``***`` 占位符**。默认关闭是为保持既有出口语义 =「只报公司标识」不变
  （``hits`` 里每条都应含公司名）；暗标稿建议由编排层显式开启。
- ``sanitize=True``：另存 ``<名>.dark.docx`` 去标识稿（自称词 → ``本单位``，第三方单位 →
  既有 ``_generalize_entity`` 泛化词，并清空文档属性），**原文档一字不改**。
- ``scrub_extended_properties``：python-docx 写不了 ``docProps/app.xml`` 的
  ``Company``/``Manager``（其 ``core_properties`` 无 company 字段），本入口走 **zip 层重写**
  补上这一刀；默认不调用。

硬约束
------
- 纯标准库（``re`` / ``zipfile`` / ``xml.etree``）+ python-docx（既有依赖）。
- 检测路径只读；读不到文件时 ``clean=False``（**不敢认证**），并回传 ``error``。
"""
from __future__ import annotations

import difflib
import io
import os
import re
import time
import zipfile
from typing import Any, Dict, List, Optional, Sequence
from xml.etree import ElementTree as ET

# ── 复用封标前审查的口径（同一正则 / 同一归一化，不复制逻辑）────────────
from pipeline import pre_submit_review as _psr  # noqa: E402

_RE_COMPANY = _psr._RE_COMPANY      # 公司全称模式（与 pre_submit_review 同一对象）
_norm = _psr._norm                  # 空白归一化
_field = _psr._field                # list 元素取文本

__all__ = ["audit_dark_bid", "scan_entities", "scan_non_company_residuals",
           "scrub_core_properties", "scrub_extended_properties",
           "sanitize_dark_copy", "scan_surfaces", "check_visible_bid_identity",
           "LOCATIONS", "SURFACE_CHECKS", "STATUS_PASS", "STATUS_FAIL", "STATUS_SKIP"]

# 检测位置（summary.by_location 的键域）
LOCATIONS = ("正文", "页眉", "页脚", "目录", "表格", "文档属性",
             "图片元数据", "批注修订", "文本框", "文件名")

# 三态：PASS = 查过且干净；FAIL = 查过且有问题；SKIP = **没查**（不等于通过）
STATUS_PASS = "PASS"
STATUS_FAIL = "FAIL"
STATUS_SKIP = "SKIP"

# v11.1.0 补的四个盲区表面（id → 人读名）。顺序即报告顺序。
SURFACE_CHECKS = (
    ("image_exif", "图片 EXIF / 元数据"),
    ("revisions", "批注与修订记录"),
    ("textbox", "文本框"),
    ("filename", "文件名"),
)

# core_properties 里参与检测的**文本**属性（跳过日期 / 修订号等非标识字段）
_CORE_TEXT_FIELDS = ("author", "last_modified_by", "comments", "category",
                     "content_status", "identifier", "keywords", "subject",
                     "title", "version", "language")

# docProps/app.xml 里的标识属性
_APP_FIELDS = ("Company", "Manager")


# ════════════════════════════════════════════════════════════════════
# 0. 实体汇集与命中判定
# ════════════════════════════════════════════════════════════════════

def _collect_names(company_names: Optional[Sequence[Any]],
                   third_party_entities: Optional[Sequence[Any]]) -> List[str]:
    """归并待查实体：字符串 / {'name': ...} 均可，去重保序。"""
    out: List[str] = []
    seen = set()
    for src in (company_names, third_party_entities):
        for ent in (src or []):
            name = _field(ent, "name") if isinstance(ent, dict) else str(ent or "")
            name = (name or "").strip()
            if len(name) < 2 or name in seen:
                continue
            seen.add(name)
            out.append(name)
    return out


def scan_entities(text: str, names: Sequence[str]) -> List[str]:
    """纯函数：返回 ``text`` 中命中的实体名（去重、保序）。

    命中口径 = 调用方给定实体（按 ``_norm`` 归一后做子串判定）
    **或** ``_RE_COMPANY`` 命中的公司全称 —— 与 ``pre_submit_review`` 同一正则、
    同一归一化。

    显示归一（不改变口径）：``_RE_COMPANY`` 的前缀字符类含全部 CJK，命中串可能
    把前导虚词一并吃进来（如「本项目由XX集团有限公司」）。若该命中串**包含**
    调用方给定的实体，则回显实体本身，避免报告里出现「本项目由…」这类前缀噪声。
    """
    out: List[str] = []
    seen = set()
    norm_text = _norm(text)
    for name in (names or []):
        n = (name or "").strip()
        if len(n) < 2 or n in seen:
            continue
        if _norm(n) in norm_text:
            seen.add(n)
            out.append(n)
    for m in _RE_COMPANY.finditer(text or ""):
        hit = m.group(1)
        if not hit:
            continue
        inner = next((n for n in (names or [])
                      if n and len(n) >= 2 and _norm(n) in _norm(hit)), None)
        shown = inner or hit
        if shown in seen:
            continue
        seen.add(shown)
        out.append(shown)
    return out


def _suggest(entity: str) -> str:
    """替换建议（只说方向，不代人拍板）。"""
    if _RE_COMPANY.search(entity or ""):
        return "改为中性自称「投标人 / 本投标人」"
    return "泛化为中性表述（如「建设单位 / 相关单位 / 监理单位」等）"


def _is_toc_style(style_name: str) -> bool:
    s = (style_name or "")
    return "TOC" in s.upper() or "目录" in s


# ════════════════════════════════════════════════════════════════════
# 1. 检测
# ════════════════════════════════════════════════════════════════════

class _HitCollector:
    """收集命中并去重（where + field + text）。"""

    def __init__(self, names: List[str]):
        self.names = names
        self.hits: List[Dict[str, str]] = []
        self._seen = set()

    def add_text(self, where: str, field: str, text: str) -> None:
        if not text:
            return
        for ent in scan_entities(text, self.names):
            key = (where, field, ent)
            if key in self._seen:
                continue
            self._seen.add(key)
            self.hits.append({
                "where": where,
                "field": field,
                "text": ent,
                "suggest": _suggest(ent),
            })

    @staticmethod
    def _field_name(prefix: str, tail: str) -> str:
        return f"{prefix}/{tail}" if prefix else tail

    def add_container(self, where: str, prefix: str, container: Any) -> None:
        """扫描段落容器（正文 / 页眉 / 页脚）。"""
        for i, p in enumerate(getattr(container, "paragraphs", []) or [], 1):
            style = getattr(getattr(p, "style", None), "name", "") or ""
            where_use = "目录" if (where == "正文" and _is_toc_style(style)) else where
            self.add_text(where_use, self._field_name(prefix, f"段落#{i}"),
                          getattr(p, "text", "") or "")

    def add_table(self, where: str, prefix: str, table: Any) -> None:
        for ri, row in enumerate(getattr(table, "rows", []) or [], 1):
            seen_cells = set()
            for ci, cell in enumerate(row.cells, 1):
                if id(cell._tc) in seen_cells:      # 合并单元格去重
                    continue
                seen_cells.add(id(cell._tc))
                self.add_text(where, self._field_name(prefix, f"行#{ri}列#{ci}"),
                              getattr(cell, "text", "") or "")


def _scan_doc(doc: Any, names: List[str]) -> List[Dict[str, str]]:
    col = _HitCollector(names)

    # 1) 正文 / 目录
    col.add_container("正文", "", doc)

    # 2) 正文表格
    for ti, tbl in enumerate(getattr(doc, "tables", []) or [], 1):
        col.add_table("表格", f"表格#{ti}", tbl)

    # 3) 页眉 / 页脚（逐 section）
    for si, section in enumerate(getattr(doc, "sections", []) or [], 1):
        for where, attr in (("页眉", "header"), ("页脚", "footer")):
            try:
                cont = getattr(section, attr)
            except Exception:  # noqa: BLE001 — 部件缺失不阻断
                continue
            col.add_container(where, f"{where}#{si}", cont)
            for ti, tbl in enumerate(getattr(cont, "tables", []) or [], 1):
                col.add_table(where, f"{where}#{si}表格#{ti}", tbl)

    # 4) 文档属性：core_properties
    core = getattr(doc, "core_properties", None)
    if core is not None:
        for name in _CORE_TEXT_FIELDS:
            val = getattr(core, name, None)
            col.add_text("文档属性", f"core.{name}", str(val) if val else "")

    return col.hits


def _app_property_texts(docx_path: str) -> Dict[str, str]:
    """读 docProps/app.xml 的 Company / Manager（python-docx 未暴露）。"""
    out: Dict[str, str] = {}
    try:
        with zipfile.ZipFile(docx_path) as z:
            if "docProps/app.xml" not in z.namelist():
                return out
            root = ET.fromstring(z.read("docProps/app.xml"))
    except Exception:  # noqa: BLE001 — 非 docx / 损坏 → 无 app 属性
        return out
    for el in root.iter():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag in _APP_FIELDS and (el.text or "").strip():
            out[tag] = el.text.strip()
    return out


def _summarize(hits: List[Dict[str, str]]) -> Dict[str, Any]:
    by_location: Dict[str, int] = {}
    for h in hits:
        by_location[h["where"]] = by_location.get(h["where"], 0) + 1
    return {"total": len(hits), "by_location": by_location}


# ════════════════════════════════════════════════════════════════════
# 2. 主入口
# ════════════════════════════════════════════════════════════════════

def audit_dark_bid(docx_path: str, *, company_names: Optional[List[str]] = None,
                   third_party_entities: Optional[List[str]] = None,
                   deep: bool = False, sanitize: bool = False) -> Dict[str, Any]:
    """docx 级暗标残留自检（只检测 + 给建议，不改文档）。

    Args:
        docx_path: 成稿 docx 路径。
        company_names: 投标人 / 集团等企业名称（字符串列表；也兼容 ``{'name': ...}``）。
        third_party_entities: 第三方单位名（同上；一般取自 ``parse_result``）。
        deep: True 时额外检出自称词 / 证号 / ``***`` 占位符（默认 False，语义不变）。
        sanitize: True 时**另存**去标识稿 ``<名>.dark.docx``（默认 False，原文档不动）。

    Returns:
        ``{'hits': [{'where', 'field', 'text', 'suggest'}],
           'summary': {'total': n, 'by_location': {位置: 计数}},
           'clean': bool,                 # 无残留且可读
           'readable': bool,
           'entities_checked': [...],
           'checks': [{'id', 'label', 'status', 'checked', 'detail', 'items'}],  # v11.1.0 四表面三态
           'coverage': {...},             # checked / passed / failed / skipped / unchecked_ids
           'sanitized_path': str,         # sanitize=True 时的去标识稿路径
           'sanitized_after': int,        # 去标识稿复检后的残留数（-1 = 未生成）
           'boundaries': [...]}``
    """
    names = _collect_names(company_names, third_party_entities)

    boundaries = [
        "本模块只检测、只建议；正文 / 页眉页脚 / 目录 / 表格的删改一律交人工，绝不自动改写。",
        "文档属性（core_properties）可由 scrub_core_properties 单独清理，默认不自动执行。",
        "app.xml 的 Company/Manager 可由 scrub_extended_properties 走 zip 层重写清除，默认不自动执行。",
        "公司全称判定复用 pre_submit_review._RE_COMPANY（XX有限公司/集团/建工/工程局等），"
        "裸「XX集团」等非全称形态须由调用方经 entities 传入才能命中。",
        "目录按段落样式名（含 TOC / 目录）识别；样式被改写的稿子可能漏检，请人工复核。",
        "自称词 / 证号 / *** 占位符的检出与去标识均需 deep / sanitize 显式开启；"
        "页眉页脚「链接到上一节」时不重复扫描，只算实际承载内容的那一节。",
    ]

    try:
        from docx import Document
        doc = Document(docx_path)
    except Exception as exc:  # noqa: BLE001 — 读不到就不敢认证
        skipped = [_check_row(cid, STATUS_SKIP, f"未检查：docx 不可读（{exc}）")
                   for cid, _label in SURFACE_CHECKS]
        return {
            "hits": [],
            "summary": {"total": 0, "by_location": {}},
            "clean": False,
            "readable": False,
            "entities_checked": names,
            "checks": skipped,
            "coverage": _coverage(skipped),
            "error": f"无法读取 docx：{exc}",
            "boundaries": boundaries,
        }

    hits = _scan_doc(doc, names)

    # 文档属性：app.xml 的 Company / Manager
    seen = {(h["where"], h["field"], h["text"]) for h in hits}
    for field_name, val in _app_property_texts(docx_path).items():
        for ent in scan_entities(val, names):
            key = ("文档属性", f"app.{field_name}", ent)
            if key not in seen:
                seen.add(key)
                hits.append({"where": "文档属性", "field": f"app.{field_name}",
                             "text": ent, "suggest": _suggest(ent)})

    # v11.0.0：deep 模式补扫自称词 / 证号 / *** 占位符（默认关闭 → 既有出口语义不变）
    if deep:
        for h in _deep_scan_doc(doc, docx_path):
            key = (h["where"], h["field"], h["text"])
            if key not in seen:
                seen.add(key)
                hits.append(h)

    # v11.1.0：四个盲区表面（图片 EXIF / 批注修订 / 文本框 / 文件名）。
    # 与既有 hits 同形并入**同一份报告**；三态另存 checks / coverage，
    # 让「查过且干净（PASS）」与「根本没查（SKIP）」在数据层就分得开。
    surface = scan_surfaces(docx_path, names, deep=deep)
    checks = surface["checks"]
    for h in surface["hits"]:
        key = (h["where"], h["field"], h["text"])
        if key not in seen:
            seen.add(key)
            hits.append(h)

    summary = _summarize(hits)
    coverage = _coverage(checks)
    boundaries = boundaries + [_coverage_line(checks)]

    sanitized_path = ""
    sanitized_after = -1
    if sanitize:
        san = sanitize_dark_copy(docx_path, third_party_entities=list(names),
                                 company_names=list(names))
        sanitized_path = str(san.get("cleaned_path") or "")
        if sanitized_path:
            after = audit_dark_bid(sanitized_path, company_names=list(names),
                                   third_party_entities=list(names), deep=deep)
            sanitized_after = int(after["summary"]["total"])
            if sanitized_after:
                boundaries = boundaries + [
                    f"去标识稿仍残留 {sanitized_after} 处（跨 run 拆分 / 属性字段 / 非全称单位名），"
                    "请人工复核 —— 不得凭「已 sanitize」就认定干净。"]
        else:
            boundaries = boundaries + [
                f"去标识稿未能生成：{san.get('error') or '未知原因'}；原文档未改动。"]

    return {
        "hits": hits,
        "summary": summary,
        "clean": summary["total"] == 0,
        "readable": True,
        "entities_checked": names,
        "checks": checks,
        "coverage": coverage,
        "sanitized_path": sanitized_path,
        "sanitized_after": sanitized_after,
        "boundaries": boundaries,
    }


# ════════════════════════════════════════════════════════════════════
# 3. 可选：仅清理文档属性（默认不调用；正文一律不动）
# ════════════════════════════════════════════════════════════════════

_SCRUB_TO = {
    "author": "投标人",
    "last_modified_by": "投标人",
    "comments": "",
    "category": "",
    "content_status": "",
    "identifier": "",
    "keywords": "",
    "subject": "",
    "title": "",
    "version": "",
}


def scrub_core_properties(docx_path: str) -> Dict[str, Any]:
    """【可选·默认不调用】仅清理 ``core_properties`` 里的标识文本。

    ⚠️ 只动**文档属性**（作者 / 最后修改者 / 备注 / 关键词 …）。
    **不碰正文、页眉页脚、目录、表格** —— 那些必须交人工。
    ``docProps/app.xml`` 的 ``Company`` / ``Manager`` python-docx 无法写入，
    本函数**不改**，若检测到会原样列入 ``remaining``；要连这两个字段一起清，
    调 ``scrub_extended_properties``（zip 层重写，见该函数说明）。

    Returns:
        ``{'scrubbed': {字段: 原值}, 'remaining': [...], 'note': str}``
    """
    from docx import Document

    doc = Document(docx_path)
    core = getattr(doc, "core_properties", None)
    scrubbed: Dict[str, str] = {}
    failed: Dict[str, str] = {}
    if core is not None:
        for name, replacement in _SCRUB_TO.items():
            old = getattr(core, name, None)
            if not old:
                continue
            # ⚠️ 顺序很关键：**先写、再确认、最后才记 scrubbed**。
            # 原实现先 `scrubbed[name] = str(old)` 再 `setattr`，失败还 `pass` 吞掉 ——
            # 结果是"报告说已清理，文档里泄漏还在"，属**废标级谎报**（2026-10-27 审计发现）。
            try:
                setattr(core, name, replacement)
            except Exception as exc:  # noqa: BLE001 — 失败必须如实上报，绝不算"已清理"
                failed[name] = f"{type(exc).__name__}: {exc}"
                continue
            # setattr 不抛异常 ≠ 真写进去了（某些属性可能被静默忽略）→ 回读确认
            after = getattr(core, name, None)
            if str(after) == str(replacement):
                scrubbed[name] = str(old)
            else:
                failed[name] = f"写入未生效（回读仍为 {after!r}）"
        doc.save(docx_path)

    remaining = [f"app.{k}" for k in _app_property_texts(docx_path)]
    # core 层没清掉的也必须进 remaining —— 不能让报告只盯 app.xml 就宣布干净
    remaining += [f"core.{k}" for k in failed]
    return {
        "scrubbed": scrubbed,
        "failed": failed,
        "remaining": remaining,
        "note": ("已清理 core_properties（逐字段回读确认）；正文 / 页眉页脚 / 目录 / 表格未改动（须人工）。"
                 "app.xml 的 Company/Manager python-docx 写不了，见 remaining；"
                 "要用 zip 层重写清掉，调 scrub_extended_properties。"),
    }


# ════════════════════════════════════════════════════════════════════
# 4. v11.0.0 并入：更深一层身份检出 + app.xml 清理 + 副本去标识
#
# 纪律：本节**只新增**。既有判定（scan_entities / _scan_doc / scan 口径）一行未改，
# 因此既有出口语义 =「只报公司标识」保持不变；新能力一律要 deep / sanitize 显式开启。
# 遍历骨架与 _scan_doc 对齐但独立成函数（本节刻意为「不改既有结构」付出一点重复代价）。
# ════════════════════════════════════════════════════════════════════

# 去标识后自称词统一落到这个词：中性、无身份，且**不在任何既有词表内**。
# 为什么不直接用既有 _SAFE_WORD_MAP：它把「本公司」映射到「投标人」，而「投标人」
# **本身就在** DEFAULT_FILTER_WORDS 里 → 替换后再检一次又命中，去标识不收敛。
_SELF_TARGET = "本单位"

# 兜底词表 / 兜底证号正则（仅当既有实现导入不到时启用，与它们同口径）
_FALLBACK_SELF_WORDS = ("我方", "本公司", "我公司", "我单位", "本企业", "本团体", "投标单位")
_FALLBACK_ID_RE = re.compile(
    r"\d{15,18}|(?:证号|编号|注册号|统一社会信用代码|信用代码)[:：]?\s*[A-Z0-9]{6,}")

_MARKER = "***"

# 副本去标识时要清空的文档属性字段（一律置空，不写「投标人」这类会再被自查命中的词）
_COPY_BLANK_FIELDS = ("author", "last_modified_by", "comments", "keywords",
                      "category", "subject", "title", "identifier",
                      "content_status", "version")

_EXTRA_KIND_LABEL = {
    "self_word": "自称词",
    "marker": "占位符",
    "id_code": "身份标识/证号",
}

_EXTRA_ADVICE = {
    "self_word": "暗标不得出现投标人自称，替换为中性自称「本单位 / 投标人」",
    "marker": f"占位符「{_MARKER}」不得留在成稿中，须回填真实内容或删除",
    "id_code": "证号 / 统一社会信用代码 / 15~18 位数字等身份标识须删除或替换",
}

_EXTRA_SRC: Optional[Dict[str, Any]] = None


def _import_first(candidates: List[str]) -> Any:
    """按顺序尝试导入，返回第一个成功的模块（全失败抛最后一个异常）。"""
    last: Optional[Exception] = None
    for mod_name in candidates:
        try:
            import importlib  # noqa: PLC0415

            return importlib.import_module(mod_name)
        except Exception as exc:  # noqa: BLE001
            last = exc
    raise last if last else ImportError("无可导入模块")


def _extra_sources() -> Dict[str, Any]:
    """惰性汇集自称词表 / 证号正则 / 泛化函数（失败只记 notes，不抛）。"""
    global _EXTRA_SRC
    if _EXTRA_SRC is not None:
        return _EXTRA_SRC

    src: Dict[str, Any] = {"notes": []}
    words: set = set()
    try:
        fm = _import_first(["dark_formatter", "bid_core.dark_formatter"])
        formatter = fm.DarkFormatter
        words |= set(formatter.DEFAULT_FILTER_WORDS)
        src["safe_map"] = dict(formatter._SAFE_WORD_MAP)
        src["generalize"] = formatter._generalize_entity
    except Exception as exc:  # noqa: BLE001
        src["notes"].append(f"dark_formatter 不可用（{exc}）：自称词改用 selfcheck 词表")
    try:
        sc = _import_first(["scripts.selfcheck", "selfcheck"])
        words |= set(sc._DARK_SELF_WORDS)
    except Exception:  # noqa: BLE001
        words |= set(_FALLBACK_SELF_WORDS)
        src["notes"].append("scripts.selfcheck 不可用：自称词与证号改用内置兜底表")
    try:
        sc = _import_first(["scripts.selfcheck", "selfcheck"])
        src["id_re"] = sc._ID_LIKE
    except Exception:  # noqa: BLE001
        src["id_re"] = _FALLBACK_ID_RE
    src.setdefault("safe_map", {})
    src.setdefault("generalize", None)
    src["self_words"] = tuple(sorted(words, key=len, reverse=True))
    _EXTRA_SRC = src
    return src


def _self_word_safe(target: str, word_set: Any) -> bool:
    """目标词自身**及子串**都不得再命中词表（否则去标识不收敛）。"""
    return not any(w in target or target in w for w in word_set)


def _extra_row(kind: str, text: str, count: int) -> Dict[str, Any]:
    return {"kind": kind, "kind_label": _EXTRA_KIND_LABEL.get(kind, kind),
            "text": text, "count": count,
            "suggest": _EXTRA_ADVICE.get(kind, "请人工核对并去标识")}


def scan_non_company_residuals(text: str) -> List[Dict[str, Any]]:
    """纯函数：检出**非公司类**身份残留（自称词 / 证号 / ``***`` 占位符）。

    与 ``scan_entities``（公司标识）互补 —— 两者合起来才是「暗标身份残留」全集。
    口径复用：自称词 = ``DarkFormatter.DEFAULT_FILTER_WORDS`` ∪ ``selfcheck._DARK_SELF_WORDS``；
    证号 = ``selfcheck._ID_LIKE``。都导入不到时才用内置兜底表。

    Returns:
        ``[{'kind', 'kind_label', 'text', 'count', 'suggest'}]``（保序、同一 token 去重）。
    """
    out: List[Dict[str, Any]] = []
    if not text:
        return out
    src = _extra_sources()
    for word in src["self_words"]:
        n = text.count(word)
        if n:
            out.append(_extra_row("self_word", word, n))
    if _MARKER in text:
        out.append(_extra_row("marker", _MARKER, text.count(_MARKER)))
    id_re = src.get("id_re")
    if id_re is not None:
        seen = set()
        for m in id_re.finditer(text):
            token = m.group(0)[:40]
            if token in seen:
                continue
            seen.add(token)
            out.append(_extra_row("id_code", token, 1))
    return out


def _iter_extra_paragraphs(doc: Any) -> List[Any]:
    """产出 ``(where, field, paragraph)``：正文 / 目录 / 页眉 / 页脚 / 附表单元格。

    页眉页脚「链接到上一节」时**跳过**（内容由上一节承载：重复扫描会虚增命中，
    去标识时还可能把继承内容实体化）。与 ``_scan_doc`` 的骨架对齐，但独立成函数。
    """
    items: List[Any] = []

    def _cells(where: str, prefix: str, table: Any) -> None:
        for ri, row in enumerate(getattr(table, "rows", []) or [], 1):
            seen = set()
            for ci, cell in enumerate(getattr(row, "cells", []) or [], 1):
                if id(cell._tc) in seen:          # 合并单元格去重
                    continue
                seen.add(id(cell._tc))
                for p in getattr(cell, "paragraphs", []) or []:
                    items.append((where, f"{prefix}行#{ri}列#{ci}" if prefix
                                  else f"行#{ri}列#{ci}", p))

    for i, p in enumerate(getattr(doc, "paragraphs", []) or [], 1):
        style = getattr(getattr(p, "style", None), "name", "") or ""
        items.append(("目录" if _is_toc_style(style) else "正文", f"段落#{i}", p))
    for ti, tbl in enumerate(getattr(doc, "tables", []) or [], 1):
        _cells("表格", f"表格#{ti}", tbl)
    for si, section in enumerate(getattr(doc, "sections", []) or [], 1):
        for where, attr in (("页眉", "header"), ("页脚", "footer")):
            try:
                cont = getattr(section, attr)
                if cont.is_linked_to_previous:
                    continue
            except Exception:  # noqa: BLE001 — 部件缺失不阻断
                continue
            for i, p in enumerate(getattr(cont, "paragraphs", []) or [], 1):
                items.append((where, f"{where}#{si}段落#{i}", p))
            for ti, tbl in enumerate(getattr(cont, "tables", []) or [], 1):
                _cells(where, f"{where}#{si}表格#{ti}", tbl)
    return items


def _extra_hit(where: str, field: str, row: Dict[str, Any]) -> Dict[str, Any]:
    """把纯函数结果包成与既有 hits 同形的条目（多带 kind / count，渲染端可忽略）。"""
    return {"where": where, "field": field, "text": row["text"],
            "kind": row["kind"], "count": row["count"], "suggest": row["suggest"]}


def _deep_scan_doc(doc: Any, docx_path: str) -> List[Dict[str, Any]]:
    """deep 模式补扫：段落 / 附表 + 文档属性文本（core + app.xml）。"""
    hits: List[Dict[str, Any]] = []
    for where, field, p in _iter_extra_paragraphs(doc):
        for row in scan_non_company_residuals(getattr(p, "text", "") or ""):
            hits.append(_extra_hit(where, field, row))
    core = getattr(doc, "core_properties", None)
    if core is not None:
        for name in _CORE_TEXT_FIELDS:
            val = getattr(core, name, None)
            for row in scan_non_company_residuals(str(val) if val else ""):
                hits.append(_extra_hit("文档属性", f"core.{name}", row))
    for field_name, val in _app_property_texts(docx_path).items():
        for row in scan_non_company_residuals(val):
            hits.append(_extra_hit("文档属性", f"app.{field_name}", row))
    return hits


def scrub_extended_properties(docx_path: str) -> Dict[str, Any]:
    """【可选·默认不调用】清掉 ``docProps/app.xml`` 的 ``Company`` / ``Manager``。

    为什么必须绕过 python-docx：``core_properties`` **没有 company 字段**
    （``getattr(cp, 'company', None)`` 恒空，``dedup.metadata_leak`` 因此永远读不到它），
    Word 把公司名实际写在 ``docProps/app.xml`` 的 ``<Company>`` 里。python-docx 的
    ``save()`` 不会替我们抹掉它 —— 只能按 zip 层重写：读出全部条目 → 正则删字段 →
    ``writestr`` 回写 → ``os.replace`` 顶替原文件。

    ⚠️ 会**原地改**传入的 docx（这是"清理"入口，不是检测入口）。要保留原件请先复制。

    Returns:
        ``{'stripped': {字段: 原值}, 'changed': bool, 'remaining': [...],
           'note': str, 'error': str}``；``remaining`` 为清理后复检的残留字符串。
    """
    out: Dict[str, Any] = {"stripped": {}, "changed": False, "remaining": [],
                           "error": "",
                           "note": "python-docx 写不了 app.xml；本入口按 zip 层重写清除。"}
    if not docx_path or not os.path.exists(docx_path):
        out["error"] = f"文件不存在: {docx_path}"
        return out
    before = _app_property_texts(docx_path)
    if not before:
        out["remaining"] = []
        return out
    out["stripped"] = dict(before)

    tmp = docx_path + ".tmp"
    try:
        with zipfile.ZipFile(docx_path) as z:
            names = z.namelist()
            if "docProps/app.xml" not in names:
                return out
            blobs = {n: z.read(n) for n in names}
        raw = blobs["docProps/app.xml"]
        text = ""
        enc = "utf-8"
        for cand in ("utf-8", "utf-16", "utf-8-sig"):
            try:
                text = raw.decode(cand)
                enc = cand
                break
            except Exception:  # noqa: BLE001 — 换下一个编码
                text = ""
        if not text:
            out["error"] = "app.xml 解码失败"
            return out
        new = re.sub(r"<(?:Company|Manager)\s*/>", "", text)
        new = re.sub(r"<(Company|Manager)\s*>.*?</\1>", "", new, flags=re.S)
        if new == text:
            return out
        blobs["docProps/app.xml"] = new.encode(enc)
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            for n, b in blobs.items():
                z.writestr(n, b)
        # Windows：刚被 python-docx 写过的文件常被 AV / 索引短暂占用 → 重试替换
        for attempt in range(10):
            try:
                os.replace(tmp, docx_path)
                break
            except PermissionError:
                if attempt == 9:
                    raise
                time.sleep(0.05)
    except Exception as exc:  # noqa: BLE001 — 失败必须留痕，不能静默当成功
        out["error"] = repr(exc)
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except Exception:  # noqa: BLE001
            pass
        return out

    out["changed"] = True
    out["remaining"] = [f"{k}={v}" for k, v in _app_property_texts(docx_path).items()]
    return out


def _sanitize_text(text: str, src: Dict[str, Any], names: List[str],
                   removed_ids: Optional[List[str]] = None) -> str:
    """文本级去标识：自称词 → 中性自称；公司全称 → 既有泛化词；证号 → 删除。

    ``***`` 占位符**故意不动**：它表示「此处待人工填真值」，机器删掉等于把待办抹掉、
    填一个值又是伪造 —— 只能留着并在报告里报出来（所以去标识后复检可能仍有残留，
    这正是要给人工看的信号，不是 bug）。
    """
    if not text:
        return text
    word_set = set(src["self_words"])
    safe_map = src.get("safe_map") or {}
    if src["self_words"]:
        pattern = re.compile("|".join(re.escape(w) for w in src["self_words"]))

        def _repl(m: Any) -> str:
            target = safe_map.get(m.group(0)) or _SELF_TARGET
            return target if _self_word_safe(target, word_set) else _SELF_TARGET

        text = pattern.sub(_repl, text)
    gen = src.get("generalize")
    for name in scan_entities(text, names):
        text = text.replace(name, (gen(name) if gen else None) or "相关单位")
    id_re = src.get("id_re")
    if id_re is not None:
        def _drop(m: Any) -> str:
            if removed_ids is not None:
                removed_ids.append(m.group(0)[:40])
            return ""

        text = id_re.sub(_drop, text)
    return text


def _sanitize_paragraph(p: Any, filt: Any) -> int:
    """段落去标识：先逐 run 替换（保格式）；跨 run 拆分的词仍有残留则整段重写。"""
    changed = 0
    runs = list(getattr(p, "runs", []) or [])
    for run in runs:
        new = filt(run.text)
        if new != run.text:
            run.text = new
            changed += 1
    if runs:
        joined = "".join(r.text for r in runs)
        cleaned = filt(joined)
        if cleaned != joined:
            runs[0].text = cleaned
            for run in runs[1:]:
                run.text = ""
            changed += 1
    return changed


def sanitize_dark_copy(docx_path: str, *, company_names: Optional[List[str]] = None,
                       third_party_entities: Optional[List[str]] = None,
                       out_path: str = "") -> Dict[str, Any]:
    """【可选·默认不调用】另存一份去标识稿；**原文档一字不改**。

    只做**文本级、可逆**的去标识（不删观点、不动结构）：
    - 自称词 → 「本单位」（``_SELF_TARGET``，保证二次检查不再命中）；
    - 公司全称 → 既有 ``DarkFormatter._generalize_entity`` 泛化词（如「相关单位」）；
    - 证号 / 统一社会信用代码 / 15~18 位数字 → **删除**（暗标不得留证号；删了什么一律列入
      ``removed_ids``，不静默。⚠️ 取舍：极长的普通数字也会被一并删掉 —— 宁可错删，
      也不留证号；人工可据 ``removed_ids`` 回填）；
    - ``***`` 占位符 → **不动**（它是「待人工填真值」的待办，机器删掉是抹待办、填值是伪造）；
    - 文档属性 → 清空 author / last_modified_by / …；app.xml 的 Company/Manager 走
      ``scrub_extended_properties``。

    Args:
        docx_path: 原成稿（只读）。
        company_names / third_party_entities: 待泛化的单位名（与 ``audit_dark_bid`` 同源）。
        out_path: 输出路径；留空则写 ``<原名>.dark.docx``（与原文件同目录）。

    Returns:
        ``{'cleaned_path', 'changed_paragraphs', 'removed_ids', 'stripped_extended',
           'remaining_extended', 'notes', 'error'}``
    """
    out: Dict[str, Any] = {"cleaned_path": "", "changed_paragraphs": 0,
                           "removed_ids": [], "stripped_extended": {},
                           "remaining_extended": [], "notes": [], "error": ""}
    try:
        from docx import Document
    except Exception as exc:  # noqa: BLE001
        out["error"] = f"python-docx 不可用: {exc}"
        return out
    if not docx_path or not os.path.exists(docx_path):
        out["error"] = f"成稿不存在: {docx_path}"
        return out

    src = _extra_sources()
    out["notes"].extend(src.get("notes") or [])
    names = _collect_names(company_names, third_party_entities)
    try:
        doc = Document(docx_path)
    except Exception as exc:  # noqa: BLE001
        out["error"] = f"成稿无法读取: {exc}"
        return out

    removed: List[str] = []
    marker_count = [0]

    def _filt(t: str) -> str:
        if t and _MARKER in t:
            marker_count[0] += t.count(_MARKER)
        return _sanitize_text(t, src, names, removed)

    changed = 0
    for _where, _field, p in _iter_extra_paragraphs(doc):
        changed += _sanitize_paragraph(p, _filt)
    out["changed_paragraphs"] = changed
    out["removed_ids"] = list(dict.fromkeys(removed))
    if removed:
        out["notes"].append(
            f"已删除 {len(removed)} 处疑似证号/长数字（见 removed_ids），请确认没有误删必要数据。")

    # 副本的文档属性一律清空（不用 _SCRUB_TO 的「投标人」——那本身就在自称词表里，
    # 一填就会被自查再报一次，等于没清干净）
    try:
        cp = doc.core_properties
        for f in _COPY_BLANK_FIELDS:
            try:
                if getattr(cp, f, None):
                    setattr(cp, f, "")
            except Exception:  # noqa: BLE001
                continue
    except Exception as exc:  # noqa: BLE001
        out["notes"].append(f"副本文档属性清空失败（{exc}）")

    if not out_path:
        base, ext = os.path.splitext(docx_path)
        out_path = f"{base}.dark{ext or '.docx'}"
    try:
        doc.save(out_path)
    except Exception as exc:  # noqa: BLE001
        out["error"] = f"去标识稿保存失败: {exc}"
        return out

    strip = scrub_extended_properties(out_path)
    out["stripped_extended"] = strip.get("stripped") or {}
    out["remaining_extended"] = strip.get("remaining") or []
    if strip.get("error"):
        out["notes"].append(f"app.xml 清理失败（{strip['error']}）：该字段仍在副本里，须人工处理。")
    if marker_count[0]:
        out["notes"].append(
            f"副本仍含占位符「{_MARKER}」×{marker_count[0]}：本模块**故意不填也不删**"
            "（待人工填真值），请人工处理后再定稿。")
    out["cleaned_path"] = out_path
    return out


# ════════════════════════════════════════════════════════════════════
# 5. v11.1.0 补盲：四个既有扫描走不到的表面 + 明标反向断言
#
# 为什么既有扫描扫不到（不是覆盖率不够，是**取数通道不同**）：
#   ① 图片 EXIF —— 不在 document.xml 里，在 word/media/* 的二进制里；
#   ② 批注修订 —— 在 word/comments.xml / word/people.xml / w:ins / w:del 里，
#      python-docx 的 ``doc.paragraphs`` 把 w:ins 的内容当正文吐出来、把作者丢了；
#   ③ 文本框   —— 正文扫描走 ``doc.paragraphs``，而后者的 ``p.text`` 只拼**直接子**
#      w:r/w:t，被包在 ``w:pict`` / ``wps:txbx`` 里的 ``w:txbxContent`` 整块跳过；
#   ④ 文件名   —— 压根不在文档内容里，在 ``os.path.basename`` 上。
#
# 三态纪律：一条检查**只有真读过目标载体**才可能 PASS；
# 载体不存在（无图片 / 无文本框）或工具不可用（PIL 缺失 / 解压失败）一律 SKIP，
# 并把 id 收进 ``coverage['unchecked_ids']`` —— 未测不得写成通过。
# ════════════════════════════════════════════════════════════════════

_EXIF_IDENTITY_TAGS = ((315, "Artist"), (33432, "Copyright"), (305, "Software"),
                       (271, "Make"), (272, "Model"))

_RE_XML_INS = re.compile(r"<w:ins\b")
_RE_XML_DEL = re.compile(r"<w:del\b")
_RE_XML_COMMENT = re.compile(r"<w:comment\b")
_RE_XML_AUTHOR = re.compile(r'w:author="([^"]*)"')

# 文本框 / 批注可能落在这些部件里（页眉页脚里的文本框同样会漏）
_RE_WORD_PART = re.compile(
    r"word/(?:document|header\d*|footer\d*|footnotes|endnotes)\.xml$")

# 文件名里的自称词 / 项目部类标记（不进正文扫描的词）
_RE_FILENAME_SELF = re.compile(r"我方|本公司|我公司|本企业|投标单位|项目部|项目经理部")

# 百家姓（判断「疑似人名」用；比「2~4 个汉字」靠谱得多，避免把「施工技术标」当人名）
_SURNAMES = ("王李张刘陈杨黄赵吴周徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾肖"
             "田董袁潘于蒋蔡余杜叶程苏魏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦付"
             "方白邹孟熊秦邱江尹薛闫段雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤")
_RE_FILENAME_PERSON = re.compile(
    rf"[{_SURNAMES}][\u4e00-\u9fff]{{1,2}}(?=技术标|施工组织设计|投标文件|标书|[-_（(])")

# 近似企业名的候选（宽口径：容忍「有限公可」这类错字），再靠相似度筛
_RE_COMPANY_LOOSE = re.compile(
    r"[\u4e00-\u9fff]{2,20}(?:公司|集团|工程局|建工|建设|建筑|设计院|研究院)")

# 明标反向断言：近似名判定阈值 / 长度容差
_NEAR_RATIO = 0.80
_NEAR_LEN_TOL = 4


def _decode_xml(raw: bytes) -> str:
    for enc in ("utf-8", "utf-16", "utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except Exception:  # noqa: BLE001 — 换下一个编码
            continue
    return raw.decode("utf-8", errors="replace")


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _check_row(check_id: str, status: str, detail: str,
               items: Optional[List[Dict[str, Any]]] = None) -> Dict[str, Any]:
    """一条检查的三态行。``checked`` 只对 PASS / FAIL 为真 —— SKIP 不算查过。"""
    label = dict(SURFACE_CHECKS).get(check_id, check_id)
    return {"id": check_id, "label": label, "status": status,
            "checked": status in (STATUS_PASS, STATUS_FAIL),
            "detail": detail, "items": list(items or [])}


def _coverage(checks: Sequence[Dict[str, Any]]) -> Dict[str, Any]:
    """把 checks 折成覆盖度：通过数 / 失败数 / **未检查数**（必须能分开读）。"""
    passed = [c["id"] for c in checks if c.get("status") == STATUS_PASS]
    failed = [c["id"] for c in checks if c.get("status") == STATUS_FAIL]
    skipped = [c["id"] for c in checks if c.get("status") == STATUS_SKIP]
    unknown = [c["id"] for c in checks
               if c.get("status") not in (STATUS_PASS, STATUS_FAIL, STATUS_SKIP)]
    return {"total": len(checks), "checked": len(passed) + len(failed),
            "passed": len(passed), "failed": len(failed), "skipped": len(skipped),
            "passed_ids": passed, "failed_ids": failed, "skipped_ids": skipped,
            "unchecked_ids": skipped + unknown}


def _coverage_line(checks: Sequence[Dict[str, Any]]) -> str:
    """一行披露「哪几面查了、哪几面没查」—— 渲染端无需改造即可看见。"""
    if not checks:
        return "表面覆盖：四盲区检查未执行（无 checks）。"
    parts = [f"{c['label']}={c['status']}" for c in checks]
    line = "表面覆盖（v11.1.0 四盲区）：" + " · ".join(parts)
    if any(c["status"] == STATUS_SKIP for c in checks):
        line += "  —— SKIP 表示**未检查**（载体不存在或工具缺失），不得当作通过。"
    return line


def _surface_hit(where: str, field: str, text: str, kind: str,
                 suggest: str, count: int = 1) -> Dict[str, Any]:
    """新表面的命中条目：与既有 hits 同形（多带 kind / count，渲染端可忽略）。"""
    return {"where": where, "field": field, "text": text, "kind": kind,
            "count": count, "suggest": suggest}


# ── ① 图片 EXIF / 元数据 ────────────────────────────────────────────

def _media_entries(docx_path: str) -> List[Any]:
    """取 ``word/media/*`` 的 (name, bytes)；解压失败抛异常（由调用方转 SKIP）。"""
    out: List[Any] = []
    with zipfile.ZipFile(docx_path) as z:
        for name in z.namelist():
            if name.startswith("word/media/") and not name.endswith("/"):
                out.append((name, z.read(name)))
    return out


def _exif_text(val: Any) -> str:
    if isinstance(val, bytes):
        return val.decode("utf-8", errors="ignore").strip("\x00 ").strip()
    if isinstance(val, (tuple, list)):
        return " / ".join(_exif_text(v) for v in val if v not in (None, ""))
    return str(val).strip()


def _scan_image_metadata(docx_path: str) -> Dict[str, Any]:
    """① 图片 EXIF：只在**存在 EXIF 且含身份字段**时报 FAIL；无图片 SKIP。"""
    try:
        entries = _media_entries(docx_path)
    except Exception as exc:  # noqa: BLE001
        return _check_row("image_exif", STATUS_SKIP, f"未检查：docx 无法解压（{exc}）")
    if not entries:
        return _check_row("image_exif", STATUS_SKIP,
                          "未检查：文档不含 word/media 图片（无载体可查）")

    try:
        from PIL import Image  # noqa: PLC0415 — 仅此处需要
    except Exception as exc:  # noqa: BLE001
        return _check_row("image_exif", STATUS_SKIP,
                          f"未检查：PIL 不可用（{exc}），{len(entries)} 张图片的 EXIF 未被读取")

    items: List[Dict[str, Any]] = []
    unreadable: List[str] = []
    with_exif = 0
    for name, data in entries:
        try:
            with Image.open(io.BytesIO(data)) as im:
                exif = im.getexif()
                found: Dict[str, str] = {}
                if exif:
                    with_exif += 1
                    for tag, label in _EXIF_IDENTITY_TAGS:
                        val = exif.get(tag)
                        if val:
                            found[label] = _exif_text(val)
                    try:
                        gps = exif.get_ifd(34853)
                    except Exception:  # noqa: BLE001 — 无 GPS IFD
                        gps = {}
                    if gps:
                        found["GPS"] = f"存在 GPS 定位（{len(gps)} 项）"
        except Exception as exc:  # noqa: BLE001 — 非位图 / 损坏不影响其它张
            unreadable.append(f"{name}（{type(exc).__name__}）")
            continue
        for label, val in found.items():
            items.append(_surface_hit(
                "图片元数据", f"{name}/{label}", val, "image_exif",
                "清除图片 EXIF（重导出 / 去元数据）后再嵌入；暗标不得带拍摄设备、作者、软件名"))

    readable = len(entries) - len(unreadable)
    if items:
        detail = (f"检查 {len(entries)} 张图片：{len(items)} 处身份字段"
                  f"（{with_exif} 张含 EXIF）")
        if unreadable:
            detail += f"；{len(unreadable)} 张无法解析：{'、'.join(unreadable)}"
        return _check_row("image_exif", STATUS_FAIL, detail, items)
    if readable == 0:
        return _check_row("image_exif", STATUS_SKIP,
                          f"未检查：{len(entries)} 张图片均无法解析（{'、'.join(unreadable)}）")
    detail = f"已检查 {len(entries)} 张图片，均无身份字段（{with_exif} 张含 EXIF）"
    if unreadable:
        detail += f"；{len(unreadable)} 张无法解析：{'、'.join(unreadable)}"
    return _check_row("image_exif", STATUS_PASS, detail)


# ── ② 批注与修订记录 ────────────────────────────────────────────────

def _scan_revisions(docx_path: str) -> Dict[str, Any]:
    """② 批注 / people.xml / w:ins / w:del：**存在即 FAIL**（暗标要净稿）。"""
    try:
        with zipfile.ZipFile(docx_path) as z:
            names = z.namelist()
            parts = {n: z.read(n) for n in names
                     if _RE_WORD_PART.match(n)}
            comments = z.read("word/comments.xml") if "word/comments.xml" in names else None
    except Exception as exc:  # noqa: BLE001
        return _check_row("revisions", STATUS_SKIP, f"未检查：docx 无法解压（{exc}）")

    items: List[Dict[str, Any]] = []
    if comments is not None:
        text = _decode_xml(comments)
        n = len(_RE_XML_COMMENT.findall(text))
        authors = sorted({a for a in _RE_XML_AUTHOR.findall(text) if a})
        desc = f"{max(n, 1)} 条批注"
        if authors:
            desc += f"，作者：{'、'.join(authors)}"
        items.append(_surface_hit("批注修订", "word/comments.xml", desc, "comment",
                                  "删除全部批注（审阅 → 删除所有批注）后再交付"))
    if "word/people.xml" in names:
        items.append(_surface_hit("批注修订", "word/people.xml",
                                  "存在 word/people.xml（作者名录部件）", "comment",
                                  "删除该部件（随批注一并清除）"))
    for part in sorted(parts):
        text = _decode_xml(parts[part])
        ins, dele = len(_RE_XML_INS.findall(text)), len(_RE_XML_DEL.findall(text))
        if ins or dele:
            items.append(_surface_hit(
                "批注修订", part, f"修订痕迹：<w:ins>×{ins} / <w:del>×{dele}", "revision",
                "接受 / 拒绝全部修订并关闭修订模式，交付净稿"))

    if items:
        return _check_row("revisions", STATUS_FAIL,
                          f"检出 {len(items)} 处批注/修订痕迹（暗标要求净稿）", items)
    return _check_row("revisions", STATUS_PASS,
                      f"已检查 {len(parts)} 个正文部件：无 comments.xml、无 people.xml、"
                      f"无 <w:ins>/<w:del>")


# ── ③ 文本框 ────────────────────────────────────────────────────────

def _iter_textbox_texts(docx_path: str) -> Dict[str, Any]:
    """产出 ``{'texts': [(field, text)], 'parts': n, 'error': str}``。

    只认 ``w:txbxContent``（VML 与 DrawingML 两条路径下的文本框都落到这里），
    取其中的 ``w:t`` 拼接 —— 与正文同一套身份词判定。
    """
    out: Dict[str, Any] = {"texts": [], "parts": 0, "error": ""}
    try:
        with zipfile.ZipFile(docx_path) as z:
            names = [n for n in z.namelist() if _RE_WORD_PART.match(n)]
            blobs = {n: z.read(n) for n in names}
    except Exception as exc:  # noqa: BLE001
        out["error"] = f"docx 无法解压：{exc}"
        return out
    idx = 0
    for part in sorted(blobs):
        out["parts"] += 1
        try:
            root = ET.fromstring(blobs[part])
        except Exception:  # noqa: BLE001 — 单部件坏不阻断其它部件
            continue
        for el in root.iter():
            if _local(el.tag) != "txbxContent":
                continue
            idx += 1
            text = "".join(t.text or "" for t in el.iter() if _local(t.tag) == "t")
            out["texts"].append((f"文本框#{idx}@{os.path.basename(part)}", text))
    return out


def _scan_textboxes(docx_path: str, names: List[str], deep: bool) -> Dict[str, Any]:
    """③ 文本框：无 ``w:txbxContent`` → SKIP；有则逐框跑同一套身份词检测。"""
    got = _iter_textbox_texts(docx_path)
    if got["error"]:
        return _check_row("textbox", STATUS_SKIP, f"未检查：{got['error']}")
    if not got["texts"]:
        return _check_row("textbox", STATUS_SKIP,
                          f"未检查：{got['parts']} 个部件中无 w:txbxContent（文档无文本框）")

    items: List[Dict[str, Any]] = []
    empty = 0
    for field, text in got["texts"]:
        if not (text or "").strip():
            empty += 1
        for ent in scan_entities(text or "", names):
            items.append(_surface_hit("文本框", field, ent, "textbox",
                                      "文本框内容同样受暗标约束：删除或泛化为中性表述"))
        if deep:
            for row in scan_non_company_residuals(text or ""):
                items.append(_surface_hit("文本框", field, row["text"], row["kind"],
                                          row["suggest"], int(row.get("count") or 1)))
    detail = f"已检查 {len(got['texts'])} 个文本框（{empty} 个为空）"
    if items:
        return _check_row("textbox", STATUS_FAIL, detail + f"，检出 {len(items)} 处身份残留",
                          items)
    return _check_row("textbox", STATUS_PASS, detail + "，无身份残留")


# ── ④ 文件名 ────────────────────────────────────────────────────────

def _scan_filename(docx_path: str, names: List[str]) -> Dict[str, Any]:
    """④ 文件名：对 **basename** 检查企业名 / 自称 / 疑似人名（不看内容）。"""
    base = os.path.basename(docx_path or "")
    stem = os.path.splitext(base)[0]
    if not stem:
        return _check_row("filename", STATUS_SKIP, "未检查：路径为空或无 basename")

    items: List[Dict[str, Any]] = []
    seen = set()

    def _add(token: str, kind: str, suggest: str) -> None:
        token = (token or "").strip()
        if not token or token in seen:
            return
        seen.add(token)
        items.append(_surface_hit("文件名", f"basename={base}", token, kind, suggest))

    for ent in scan_entities(stem, names):
        _add(ent, "filename", "交付文件名含投标人/单位名：改为「技术标」「施工组织设计」等中性名")
    for m in _RE_COMPANY.finditer(stem):
        _add(m.group(1), "filename", "交付文件名含公司全称：改为中性文件名")
    for m in _RE_FILENAME_SELF.finditer(stem):
        _add(m.group(0), "filename", "交付文件名含自称/项目部标记：改为中性文件名")
    for m in _RE_FILENAME_PERSON.finditer(stem):
        _add(m.group(0), "filename", "交付文件名疑似含人名：改为中性文件名")

    if items:
        return _check_row("filename", STATUS_FAIL,
                          f"文件名「{base}」含 {len(items)} 处身份特征", items)
    return _check_row("filename", STATUS_PASS, f"已检查文件名「{base}」：无企业名/自称/人名特征")


# ── 汇总入口（供 audit_dark_bid 调用，也可单独用于验证）──────────────

def scan_surfaces(docx_path: str, names: Optional[Sequence[str]] = None,
                  *, deep: bool = False) -> Dict[str, Any]:
    """跑四个盲区表面检查，返回 ``{'checks': [...], 'hits': [...]}``。

    ``checks`` 固定 4 条、顺序 = ``SURFACE_CHECKS``；``hits`` 是全部 check.items 的扁平化
    （与 ``audit_dark_bid`` 的 hits 同形），供并入同一份报告。
    """
    nm = [str(n) for n in (names or [])]
    checks = [
        _scan_image_metadata(docx_path),
        _scan_revisions(docx_path),
        _scan_textboxes(docx_path, nm, deep),
        _scan_filename(docx_path, nm),
    ]
    hits: List[Dict[str, Any]] = []
    for c in checks:
        hits.extend(c["items"])
    return {"checks": checks, "hits": hits}


# ════════════════════════════════════════════════════════════════════
# 6. 明标反向断言：企业信息**必须出现**，且与知识库一致
# ════════════════════════════════════════════════════════════════════

def _expected_names(expected: Any) -> List[str]:
    """把 ``expected`` 归一成企业名列表（str / dict / list 都吃）。"""
    out: List[str] = []
    seen = set()

    def _push(val: Any) -> None:
        name = str(val or "").strip()
        if len(name) < 2 or name in seen:
            return
        seen.add(name)
        out.append(name)

    def _walk(val: Any) -> None:
        if val is None:
            return
        if isinstance(val, str):
            _push(val)
        elif isinstance(val, dict):
            for key in ("company_name", "name", "company", "bidder", "company_full_name"):
                if key in val:
                    _walk(val[key])
        elif isinstance(val, (list, tuple, set)):
            for item in val:
                _walk(item)

    _walk(expected)
    return out


def _near_company_names(text: str, expected: str) -> List[str]:
    """找出与 ``expected`` **近似但不相等**的企业名（旧名 / 错字 / 少字）。

    判据：宽口径企业名候选，与期望名归一后相似度 ≥ 0.80，长度差 ≤ 4，
    且互不为子串（「XX建工」⊂「XX建工集团有限公司」属简称，不算不一致）。
    """
    exp = _norm(expected)
    out: List[str] = []
    seen = set()
    for m in _RE_COMPANY_LOOSE.finditer(text or ""):
        tok = m.group(0)
        ntok = _norm(tok)
        if not ntok or ntok in seen:
            continue
        if exp in ntok or ntok in exp:
            continue                                   # 简称 / 全称包含关系：不算冲突
        if abs(len(ntok) - len(exp)) > _NEAR_LEN_TOL:
            continue
        if difflib.SequenceMatcher(None, ntok, exp).ratio() >= _NEAR_RATIO:
            seen.add(ntok)
            out.append(tok)
    return out


def check_visible_bid_identity(docx_path: str, expected: Any, *,
                               cover_paragraphs: int = 12) -> Dict[str, Any]:
    """明标反向断言：正文 / 封面**必须**出现知识库里的企业名，且不得出现近似错名。

    与 ``audit_dark_bid`` 相反的方向：暗标要求身份信息为零，明标要求企业信息必须在、
    且与知识库一致。「模板把该填的地方漏了」和「填了个旧名/错字」是两类不同的事故，
    这里分别报出（前者 ``text`` = 期望名、``field`` = 未检出；后者 ``text`` = 实际值）。

    Args:
        docx_path: 待断言 docx。
        expected: 企业名；支持 ``'XX公司'`` / ``['XX公司']`` /
            ``{'company_name': ...}`` / ``{'company': {'name': ...}}``。
        cover_paragraphs: 前 N 个正文段落视为封面区（用于报「封面/正文」位置）。

    Returns:
        与 ``audit_dark_bid`` 同构的报告：``hits`` / ``summary`` / ``clean`` /
        ``readable`` / ``entities_checked`` / ``checks`` / ``coverage`` /
        ``boundaries``；``clean=True`` 表示断言全部通过。
    """
    names = _expected_names(expected)
    boundaries = [
        "明标方向与暗标相反：本函数断言企业名**必须**出现，不出现即 FAIL（模板漏填）。",
        "近似名（相似度 ≥ 0.80 且长度差 ≤ 4）判为不一致，用于抓旧名 / 错字；"
        "「XX建工」这类公认简称属包含关系，不算冲突。",
        f"封面按前 {cover_paragraphs} 个正文段落识别（无分节符信息可用），只影响位置描述，"
        "不影响是否命中的判定。",
        "扫描范围：正文 / 表格 / 页眉 / 页脚 / 文本框；文本框内容同样计入。",
    ]
    base = {"hits": [], "summary": {"total": 0, "by_location": {}}, "clean": False,
            "readable": False, "entities_checked": names, "checks": [],
            "coverage": _coverage([]), "boundaries": boundaries, "error": ""}

    try:
        from docx import Document
        doc = Document(docx_path)
    except Exception as exc:  # noqa: BLE001
        base["error"] = f"无法读取 docx：{exc}"
        base["checks"] = [{"id": "visible_identity", "label": "明标企业名断言",
                           "status": STATUS_SKIP, "checked": False,
                           "detail": f"未检查：{base['error']}", "items": []}]
        base["coverage"] = _coverage(base["checks"])
        return base

    segments: List[Any] = []
    for where, field, p in _iter_extra_paragraphs(doc):
        if where == "正文":
            try:
                idx = int(field.split("#")[-1])
            except Exception:  # noqa: BLE001
                idx = 0
            if idx and idx <= cover_paragraphs:
                where, field = "封面", field
        segments.append((where, field, getattr(p, "text", "") or ""))
    for field, text in _iter_textbox_texts(docx_path)["texts"]:
        segments.append(("文本框", field, text))
    full_text = "\n".join(t for _w, _f, t in segments)

    if not names:
        checks = [{"id": "visible_identity", "label": "明标企业名断言",
                   "status": STATUS_SKIP, "checked": False,
                   "detail": "未检查：未提供期望企业名（expected 为空），无法断言", "items": []}]
        base.update({"readable": True, "checks": checks, "coverage": _coverage(checks)})
        return base

    hits: List[Dict[str, Any]] = []
    checks = []
    for name in names:
        cid = f"visible_identity.{len(checks) + 1}"
        located = [(w, f) for w, f, t in segments if _norm(name) in _norm(t)]
        near = _near_company_names(full_text, name)
        items: List[Dict[str, Any]] = []
        for tok in near:
            items.append(_surface_hit(
                "正文", f"近似名（期望「{name}」）", tok, "visible_mismatch",
                "与知识库不一致（旧名 / 错字）：按知识库统一为正确全称"))
        if not located:
            field = "未检出（封面/正文均无）"
            if near:
                detail = (f"FAIL：未检出「{name}」，但出现近似名 "
                          f"{'、'.join(near)}（不一致）")
            else:
                detail = f"FAIL：封面/正文均未出现企业名「{name}」（疑似模板漏填）"
            items.insert(0, _surface_hit(
                "封面", field, name, "visible_missing",
                "明标必须出现投标人企业名：检查封面 / 正文的投标人栏位是否被模板漏填"))
        elif near:
            detail = (f"FAIL：已在 {located[0][0]}{located[0][1]} 出现「{name}」，"
                      f"但另出现不一致的 {'、'.join(near)}")
        else:
            detail = f"PASS：已在 {located[0][0]}{located[0][1]} 检出「{name}」"
        if items:
            hits.extend(items)
            checks.append({"id": cid, "label": f"明标企业名：{name}", "status": STATUS_FAIL,
                           "checked": True, "detail": detail, "items": items})
        else:
            checks.append({"id": cid, "label": f"明标企业名：{name}", "status": STATUS_PASS,
                           "checked": True, "detail": detail, "items": []})

    summary = _summarize(hits)
    base.update({
        "hits": hits,
        "summary": summary,
        "clean": not any(c["status"] == STATUS_FAIL for c in checks),
        "readable": True,
        "checks": checks,
        "coverage": _coverage(checks),
    })
    return base
