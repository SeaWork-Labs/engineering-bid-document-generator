# -*- coding: utf-8 -*-
"""一标多包 / 分包 —— 逐包分流（纯函数，不碰生成器）。

用途
----
一标多包时各包的技术要求并不相同。若把各包要求合并后生成一份稿子，要么漏响应某个
包的**特有**要求，要么把 A 包的要求错写进 B 包。本模块在 ``parse_tender`` 之上补一层
**逐包分流**：识别包结构，并给出「某个包应响应的要求集合 = 该包特有项 + 各包共有项」。

公开接口
--------
``detect_packages(parse_result) -> {'source', 'has_packages', 'packages', 'common', 'note'}``
``requirements_for_package(parse_result, index) -> {index, name, ...各要求列表}``

包结构识别（``source``）
------------------------
- ``explicit``：``parse_result['packages'] = [{'index','name','items':{...}}, ...]``
  的显式结构（解析层已分流时）；
- ``markers``：无显式结构，但条目文本里带「第X包 / 第X标段」标记 → 按标记归属；
  无标记的条目视为**公共要求**，并入每个包；
- ``none``：既无显式结构也无标记 → 视为单包（``requirements_for_package`` 仅接受
  ``index == 1``；``index > 1`` 抛 ``ValueError``，不臆造包）。

边界（不越界）
--------------
- **只做识别与分流，不做生成**：不接收企业资料、不产出稿子。「共用企业资料」是全局的
  （不随包变化），由编排层统一持有，本模块只解决「要求随包不同」。
- ``bid_packages``（多文件合并的**文件计数**）**不代表**逐包归属 → 不据此臆造包，
  只在 ``note`` 里说明。
- 标记识别是**文本启发式**（包标记写在条目描述/名称/正文里）；识别不到即按单包处理，
  宁可少报。
"""
from __future__ import annotations

import re
from typing import Any, Dict, List, Optional, Set, Tuple

__all__ = ["detect_packages", "requirements_for_package"]

# 参与分流的「要求类」字段（顺序即输出顺序）
_REQ_KEYS: Tuple[str, ...] = (
    "score_items", "star_clauses", "format_requirements", "qualification_reqs",
    "mandatory_declarations", "red_line_clauses", "disqualify_clauses_structured",
    "key_params", "deadlines", "quantities", "technical_chapters",
    "third_party_entities",
)

# 包标记：「第X包 / 第X标段」（X 为中文数字或阿拉伯数字）
_RE_PACKAGE_MARK = re.compile(r"第\s*[一二三四五六七八九十百零两0-9]+\s*(?:包|标段)")

_NOTE_NO_STRUCTURE = ""
_NOTE_BID_PACKAGES = (
    "bid_packages 仅表示多文件合并的计数，不代表逐包归属，故按单包处理（不臆造包）。")


def _items_of(parse_result: Dict[str, Any], key: str) -> List[Any]:
    value = parse_result.get(key)
    return list(value) if isinstance(value, list) else []


def _text_of(item: Any) -> str:
    """取条目的全部文本（用于查找包标记）。"""
    if isinstance(item, dict):
        return " ".join(str(v) for v in item.values() if isinstance(v, str))
    return str(item or "")


def _pkg_name_of(parse_result: Dict[str, Any], item: Any) -> str:
    """条目命中的包标记（无则空串）。"""
    m = _RE_PACKAGE_MARK.search(_text_of(item))
    return m.group(0).replace(" ", "") if m else ""


def _common_of(parse_result: Dict[str, Any]) -> Dict[str, List[Any]]:
    """顶层（非 packages）且不带包标记的条目 → 各包共有。"""
    common: Dict[str, List[Any]] = {}
    for key in _REQ_KEYS:
        kept = [it for it in _items_of(parse_result, key) if not _pkg_name_of(parse_result, it)]
        if kept:
            common[key] = kept
    return common


def detect_packages(parse_result: Any) -> Dict[str, Any]:
    """识别包结构。

    Returns:
        ``{'source': 'explicit'|'markers'|'none',
           'has_packages': bool,
           'packages': [{'index', 'name', 'items'?}],
           'common': {要求字段: [条目]},
           'note': str}``
    """
    if not isinstance(parse_result, dict):
        return {"source": "none", "has_packages": False, "packages": [],
                "common": {}, "note": _NOTE_NO_STRUCTURE}

    # ── explicit：解析层已给出逐包结构 ──
    raw_packages = parse_result.get("packages")
    if isinstance(raw_packages, list) and raw_packages:
        packages: List[Dict[str, Any]] = []
        for i, p in enumerate(raw_packages, 1):
            if not isinstance(p, dict):
                continue
            items = p.get("items") if isinstance(p.get("items"), dict) else {}
            packages.append({
                "index": p.get("index") if isinstance(p.get("index"), int) else i,
                "name": str(p.get("name") or f"第{i}包"),
                "items": items,
            })
        if packages:
            return {"source": "explicit", "has_packages": True, "packages": packages,
                    "common": _common_of(parse_result), "note": _NOTE_NO_STRUCTURE}

    # ── markers：条目文本带「第X包」标记 ──
    names: List[str] = []
    for key in _REQ_KEYS:
        for it in _items_of(parse_result, key):
            name = _pkg_name_of(parse_result, it)
            if name and name not in names:
                names.append(name)
    if names:
        packages = [{"index": i, "name": name} for i, name in enumerate(names, 1)]
        return {"source": "markers", "has_packages": True, "packages": packages,
                "common": _common_of(parse_result), "note": _NOTE_NO_STRUCTURE}

    # ── none：无包结构 → 按单包处理 ──
    note = _NOTE_BID_PACKAGES if parse_result.get("bid_packages") else _NOTE_NO_STRUCTURE
    return {"source": "none", "has_packages": False, "packages": [],
            "common": {}, "note": note}


def _empty_req() -> Dict[str, List[Any]]:
    return {k: [] for k in _REQ_KEYS}


def requirements_for_package(parse_result: Any, index: int) -> Dict[str, Any]:
    """取某个包应响应的**全部**要求（该包特有项 + 共有项）。

    Args:
        parse_result: 解析结果。
        index: 包序号（从 1 开始）。

    Raises:
        ValueError: ``index`` 非正整数 / 越界；单包文件传 ``index > 1``（不臆造包）。
    """
    if not isinstance(index, int) or isinstance(index, bool) or index < 1:
        raise ValueError(f"包序号必须是从 1 开始的整数，收到 {index!r}")

    info = detect_packages(parse_result)
    if not info["has_packages"]:
        if index != 1:
            raise ValueError(
                f"该招标文件无逐包结构（source={info['source']}），只有第 1 包可用，"
                f"收到 index={index}；拒绝臆造分包。")
        out: Dict[str, Any] = {"index": 1, "name": "单包"}
        out.update(_empty_req())
        for key in _REQ_KEYS:
            out[key] = _items_of(parse_result, key)
        return out

    pkg = next((p for p in info["packages"] if p["index"] == index), None)
    if pkg is None:
        raise ValueError(
            f"包序号越界：共 {len(info['packages'])} 包，收到 index={index}")

    out = {"index": pkg["index"], "name": pkg["name"]}
    out.update(_empty_req())
    items = pkg.get("items") or {}
    common = info.get("common") or {}
    for key in _REQ_KEYS:
        if info["source"] == "explicit":
            own = list(items.get(key) or []) if isinstance(items.get(key), list) else []
        else:
            own = [it for it in _items_of(parse_result, key)
                   if _pkg_name_of(parse_result, it) == pkg["name"]]
        out[key] = own + list(common.get(key) or [])
    return out
