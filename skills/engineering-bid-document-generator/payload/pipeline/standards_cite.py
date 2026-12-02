# -*- coding: utf-8 -*-
"""国标/行标引用溯源 + 拒答（一期必做项）。

技术标正文会引用国标 / 行标（如 ``GB 50311``、``GB/T 7714``、``JGJ 130``）。
模型写出的引用可能**编造标准号**或**写错年份版本**，而本工具若照抄进正文，
等于对「不存在的标准」做了真实性背书。本模块把这件事变成可核查、可拒绝：

1. :func:`extract_standard_citations` —— 从正文抽出标准规范引用（带 span 便于就地标注）；
2. :func:`check_citations` —— 逐条对照 :mod:`standards_db` 核对，
   分 ``verified`` / ``outdated`` / ``unverified`` 三支；
3. :func:`annotate_unverified` —— 把待核实 / 版本不符的引用**就地**标注，幂等。

设计红线（与 ``knowledge_base.fact_check_uncovered`` 同口径）：
    **库内没有的，一律进 ``unverified``，绝不推测标准名与年份**——即拒答：
    不作真实性背书，标「（待核实）」，由人工补实。

纯标准库实现，零新依赖；不改 ``standards_db.py``（只读它的 ``_STANDARDS_DB``）。
"""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

__all__ = [
    "extract_standard_citations",
    "check_citations",
    "annotate_unverified",
    "build_standards_index",
    "split_code_year",
    "MARK_UNVERIFIED",
]

# ── 前缀白名单 ──────────────────────────────────────────────
# 只认这些「标准发布机构前缀」；白名单之外的字母组合一律不认，防误判。
# 覆盖需求点：GB / GB/T / JGJ / CJJ / JG/T / DB / YB / SL 等。
_PREFIX_WHITELIST = frozenset({
    # 国家标准
    "GB", "GB/T", "GB/Z", "GBJ",
    # 建工 / 城建行业标准
    "JGJ", "JGJ/T", "JG/T", "CJJ", "CJJ/T", "CJ/T",
    # 水利 / 冶金 / 环保
    "SL", "SL/T", "YB", "YB/T", "HJ", "HJ/T",
    # 电力 / 交通
    "DL", "DL/T", "JT", "JT/T", "JTG", "JTS",
    # 铁路 / 石化 / 化工 / 石油
    "TB", "TB/T", "SH", "SH/T", "HG", "HG/T", "SY", "SY/T",
    # 能源 / 公安 / 卫生 / 医药 / 安全 / 地质矿产
    "NB", "NB/T", "GA", "GA/T", "WS", "WS/T", "YY", "YY/T",
    "AQ", "AQ/T", "MT", "MT/T", "DZ", "DZ/T",
    # 建材 / 轻工 / 纺织 / 商检 / 林业 / 农业
    "JC", "JC/T", "QB", "QB/T", "FZ", "FZ/T",
    "SN", "SN/T", "LY", "LY/T", "NY", "NY/T",
    # 特种设备安全技术规范 / 工程建设标准化协会 / 地方建工 / 上海工程规范
    "TSG", "CECS", "DBJ", "DG/TJ",
})

# 地方标准：DB + 2 位省级行政区代码（如 DB11 / DB31），省份代码必须紧贴，避免
# 把普通词「DB 2」当成标准号。
_DB_PREFIX_RE = re.compile(r"^DB\d{2}(?:/[TZ])?$")

# 标准号文字形态：
#   (?<![A-Za-z0-9])   左边界：前面不能是字母/数字（防止 "ABCGB 50311" 之类误匹配）
#   prefix             白名单校验（见 _is_known_prefix）
#   [ \t\u3000]+       「前缀」与「编号」之间必须有空白
#   \d{1,5}            标准顺序号（国标 4~5 位，行标常见 3 位；CJJ 3 为 1 位）
#   (?:-YYYY)?         可选年份版本
#   (?!\d)             右边界：编号不能是更长数字串的前缀（"GB 123456" 不算）
_CITE_RE = re.compile(
    r"(?<![A-Za-z0-9])"
    r"(?P<prefix>DB\d{2}(?:/[A-Za-z])?|DBJ|DG/TJ|[A-Za-z]{2,4}(?:/[A-Za-z])?)"
    r"[ \t\u3000]+"
    r"(?P<num>\d{1,5})"
    r"(?:\s*[-\u2010\u2011\u2013\u2014]\s*(?P<year>\d{4}))?"
    r"(?!\d)"
)

# 《标准名称》
_BOOK_TITLE_RE = re.compile(r"《([^《》\r\n]{1,60})》")

# 就地标注文案（幂等判定依赖这些字面量）
MARK_UNVERIFIED = "（待核实）"


# ── 基础工具 ────────────────────────────────────────────────
def _norm_display(code: str) -> str:
    """规范化标准号显示形态：大写、压缩空白、去掉 ``/`` 两侧空白。"""
    s = re.sub(r"[\s\u3000]+", " ", (code or "").strip()).upper()
    s = re.sub(r"\s*/\s*", "/", s)
    return s.strip()


def _key(code: str) -> str:
    """比较键：忽略一切空白，便于「GB/T 50326」与「GB/T50326」视为同一标准。"""
    return re.sub(r"[\s\u3000]", "", (code or "")).upper()


def split_code_year(full_code: str) -> Tuple[str, str]:
    """把 ``GB 50311-2016`` 拆成 ``('GB 50311', '2016')``；无年份则年份为 ``''``。"""
    s = (full_code or "").strip()
    m = re.match(r"^(?P<base>.+?)\s*[-\u2010\u2011\u2013\u2014]\s*(?P<year>\d{4})$", s)
    if m:
        return _norm_display(m.group("base")), m.group("year")
    return _norm_display(s), ""


def _is_known_prefix(prefix: str) -> bool:
    p = re.sub(r"[\s\u3000]", "", (prefix or "")).upper()
    if not p:
        return False
    return p in _PREFIX_WHITELIST or bool(_DB_PREFIX_RE.match(p))


def _skill_root() -> str:
    return str(Path(__file__).resolve().parents[1])


# ── 库加载（查询适配层；standards_db.py 只读，不修改）────────────────
def _load_builtin_records() -> List[Tuple[str, str]]:
    """读内置 ``standards_db._STANDARDS_DB``（形态：{类别: [(号, 名), ...]}）。"""
    try:
        import standards_db as _sdb  # type: ignore
    except Exception:  # noqa: BLE001 — 兜底把项目根加入 sys.path 再试
        root = _skill_root()
        if root not in sys.path:
            sys.path.insert(0, root)
        try:
            import standards_db as _sdb  # type: ignore
        except Exception:  # noqa: BLE001
            return []
    db = getattr(_sdb, "_STANDARDS_DB", None) or {}
    recs: List[Tuple[str, str]] = []
    if isinstance(db, dict):
        for items in db.values():
            for it in (items or []):
                if isinstance(it, (list, tuple)) and len(it) >= 2:
                    recs.append((str(it[0]), str(it[1])))
    return recs


def _load_py_records(path: Path) -> List[Tuple[str, str]]:
    import importlib.util

    spec = importlib.util.spec_from_file_location("_std_db_ext", str(path))
    if spec is None or spec.loader is None:
        return []
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)  # type: ignore[union-attr]
    db = getattr(mod, "_STANDARDS_DB", None) or {}
    recs: List[Tuple[str, str]] = []
    if isinstance(db, dict):
        for items in db.values():
            for it in (items or []):
                if isinstance(it, (list, tuple)) and len(it) >= 2:
                    recs.append((str(it[0]), str(it[1])))
    return recs


def _load_json_records(path: Path) -> List[Tuple[str, str]]:
    """支持 {号: 名} 与 {类别: [[号, 名], ...]} 两种形态。"""
    with open(path, "r", encoding="utf-8") as fh:
        data = json.load(fh)
    recs: List[Tuple[str, str]] = []

    def _push(it: Any) -> None:
        if isinstance(it, (list, tuple)) and len(it) >= 2:
            recs.append((str(it[0]), str(it[1])))
        elif isinstance(it, dict) and it.get("code"):
            recs.append((str(it["code"]), str(it.get("name", ""))))

    if isinstance(data, dict):
        if data and all(isinstance(v, str) for v in data.values()):
            recs.extend((str(k), str(v)) for k, v in data.items())
        else:
            for v in data.values():
                if isinstance(v, list):
                    for it in v:
                        _push(it)
    elif isinstance(data, list):
        for it in data:
            _push(it)
    return recs


def _iter_records(db_path: str = "") -> Iterable[Tuple[str, str]]:
    """产出 (标准号含年份, 标准名)。``db_path`` 为空 → 用内置 standards_db。

    路径不存在 / 不含标准 → 返回空集合，于是所有引用都会进 ``unverified``
    （fail-closed：拿不到依据就不背书，而不是放行）。
    """
    if not db_path:
        return _load_builtin_records()
    p = Path(db_path)
    try:
        if p.is_dir():
            cand = p / "standards_db.py"
            return _load_py_records(cand) if cand.is_file() else []
        if p.is_file():
            if p.suffix.lower() == ".json":
                return _load_json_records(p)
            return _load_py_records(p)
    except Exception:  # noqa: BLE001 — 读库失败一律视为空库（拒答方向）
        return []
    return []


def build_standards_index(db_path: str = "") -> Dict[str, List[Dict[str, Any]]]:
    """构建「规范化标准号 → 库内记录列表」索引（按基础号聚合，忽略年份）。

    返回 ``{'GB50311': [{'full_code': 'GB 50311-2016', 'base': 'GB 50311',
                        'year': '2016', 'name': '综合布线系统工程验收规范'}]}``

    这是本模块唯一的「查询入口」，测试可 monkeypatch 它来注入 mock 库。
    """
    index: Dict[str, List[Dict[str, Any]]] = {}
    for full_code, name in _iter_records(db_path):
        base, year = split_code_year(full_code)
        k = _key(base)
        if not k:
            continue
        bucket = index.setdefault(k, [])
        code_disp = _norm_display(full_code)
        if all(r["full_code"] != code_disp for r in bucket):
            bucket.append({
                "full_code": code_disp,
                "base": base,
                "year": year,
                "name": name or "",
            })
    return index


# ── 1) 抽取 ─────────────────────────────────────────────────
def _extract_name(text: str, start: int, end: int) -> str:
    """从引用前后取《标准名称》；取不到返回 ``''``（不推测、不补全）。"""
    # 后置：《…》（允许中间夹空格/冒号/顿号/破折号）
    tail = text[end:end + 80]
    m = re.match(r"^[\s\u3000:：,，、·\-—]*《([^《》\r\n]{1,60})》", tail)
    if not m:
        # 前置：GB 50311-2016 或《…》GB 50311-2016
        head = text[max(0, start - 80):start]
        m2 = re.search(r"《([^《》\r\n]{1,60})》[\s\u3000:：,，、（(]*$", head)
        if m2:
            m = m2
        else:
            return ""
    return m.group(1).strip()


def extract_standard_citations(text: str) -> List[Dict[str, Any]]:
    """从正文抽出标准规范引用。

    返回 ``[{'raw': 原始串, 'code': '规范号如 GB 50311', 'year': '2016' 或 '',
             'name': 标准名（从正文《》取，取不到为 ''）, 'span': (start, end)}]``

    防误判：必须「白名单前缀 + 空白 + 1~5 位编号」，无年份时编号至少 2 位——
    因此 ``第 3 条``、``3 个``、``DB 2`` 等普通表达不会被误抽。
    """
    out: List[Dict[str, Any]] = []
    if not text:
        return out
    for m in _CITE_RE.finditer(text):
        prefix = m.group("prefix")
        num = m.group("num")
        year = m.group("year") or ""
        if not _is_known_prefix(prefix):
            continue
        # 无年份版本时，1 位编号过于容易被普通数字撞上 → 不认
        if not year and len(num) < 2:
            continue
        start, end = m.start(), m.end()
        prefix_norm = re.sub(r"[\s\u3000]", "", prefix).upper()
        code = prefix_norm + " " + num
        out.append({
            "raw": text[start:end],
            "code": _norm_display(code),
            "year": year,
            "name": _extract_name(text, start, end),
            "span": (start, end),
        })
    return out


# ── 2) 核对 ─────────────────────────────────────────────────
def check_citations(citations: List[Dict[str, Any]], *,
                    standards_db_path: str = "") -> Dict[str, Any]:
    """逐条核对标准号是否有据。

    返回 ``{'verified': [...], 'outdated': [...], 'unverified': [...], 'summary': {...}}``：

    - ``verified``  ：库内有据（附库内名称 / 现行版本）；
    - ``outdated``  ：库内有该标准号，但正文写的年份不是现行版本（附现行版本）；
    - ``unverified``：库内无收录 → **不得背书**，标「待核实」+ 建议；
                      其 ``name`` / ``year`` 恒为 ``None``（绝不推测标准名与年份）。
    """
    index = build_standards_index(standards_db_path or "")
    verified: List[Dict[str, Any]] = []
    outdated: List[Dict[str, Any]] = []
    unverified: List[Dict[str, Any]] = []

    for c in (citations or []):
        code = str(c.get("code") or "")
        key = _key(code)
        if not key:
            continue
        cited_year = str(c.get("year") or "").strip()
        name_in_doc = str(c.get("name") or "").strip()
        common = {
            "raw": c.get("raw", ""),
            "code": _norm_display(code),
            "span": c.get("span"),
            "name_in_doc": name_in_doc,
        }
        recs = index.get(key)
        if not recs:
            entry = dict(common)
            entry.update({
                "status": "unverified",
                # 拒答红线：库内没有 → 名称/年份留空，绝不推测
                "name": None,
                "year": None,
                "cited_year": cited_year or None,
                "note": "标准库未收录该标准号，本工具无法核实其真伪（不作真实性背书）",
                "suggestion": f"请在现行标准目录中核对「{common['code']}」是否存在/是否现行；"
                              "无法核实前，正文应保留「待核实」或删去该引用。",
            })
            unverified.append(entry)
            continue

        current = max(recs, key=lambda r: (r.get("year") or ""))
        years = {r.get("year") for r in recs if r.get("year")}
        if cited_year and cited_year not in years:
            entry = dict(common)
            entry.update({
                "status": "outdated",
                "name": current.get("name") or "",
                "year": current.get("year") or None,
                "cited_year": cited_year,
                "current_version": current.get("full_code") or "",
                "db_code": current.get("full_code") or "",
                "note": "库内该标准号现行版本与正文所写年份不一致",
                "suggestion": f"请将引用改为现行版本「{current.get('full_code') or ''}」。",
            })
            outdated.append(entry)
        else:
            entry = dict(common)
            entry.update({
                "status": "verified",
                "name": current.get("name") or "",
                "year": current.get("year") or None,
                "cited_year": cited_year or None,
                "current_version": current.get("full_code") or "",
                "db_code": current.get("full_code") or "",
            })
            verified.append(entry)

    return {
        "verified": verified,
        "outdated": outdated,
        "unverified": unverified,
        "summary": {
            "total": len(verified) + len(outdated) + len(unverified),
            "verified": len(verified),
            "outdated": len(outdated),
            "unverified": len(unverified),
        },
    }


# ── 3) 就地标注 ─────────────────────────────────────────────
def _outdated_mark(current_version: str) -> str:
    v = (current_version or "").strip()
    if v:
        return f"（现行版本为 {v}，请核对）"
    return "（现行版本待核对）"


def _already_annotated(text: str, end: int, mark: str) -> bool:
    """判断引用后是否已有同类标注（幂等依据）。"""
    tail = text[end:end + max(len(mark), 26)]
    if tail.startswith(mark):
        return True
    if tail.startswith("（"):
        head = tail[:26]
        if "待核实" in head or "现行版本" in head:
            return True
    return False


def annotate_unverified(text: str, result: Dict[str, Any]) -> str:
    """把 ``unverified`` / ``outdated`` 的引用就地标注（幂等）。

    - ``unverified`` → 引用后追加「（待核实）」
    - ``outdated``   → 引用后追加「（现行版本为 XXX，请核对）」

    已有同类标注则不重复添加；重复调用返回相同文本。
    """
    if not text:
        return text or ""
    result = result or {}

    edits: List[Tuple[Any, str]] = []
    for it in (result.get("unverified") or []):
        edits.append((it.get("span"), MARK_UNVERIFIED))
    for it in (result.get("outdated") or []):
        edits.append((it.get("span"), _outdated_mark(it.get("current_version") or "")))

    valid: List[Tuple[int, int, str]] = []
    for span, mark in edits:
        if not isinstance(span, (list, tuple)) or len(span) != 2:
            continue
        try:
            s, e = int(span[0]), int(span[1])
        except (TypeError, ValueError):
            continue
        if 0 <= s <= e <= len(text) and mark:
            valid.append((s, e, mark))

    # 从右到左插入：低位 span 不会因高位插入而失准
    for _s, e, mark in sorted(valid, key=lambda x: x[1], reverse=True):
        if _already_annotated(text, e, mark):
            continue
        text = text[:e] + mark + text[e:]
    return text
