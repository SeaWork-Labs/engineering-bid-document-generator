# -*- coding: utf-8 -*-
"""单文件 HTML 交付体检报告渲染器（2026-09-23 新增；2026-10-09 起随包分发，不再分版）。

把管线已经落盘的 Markdown 体检产物（投标体检总览 / 废标风险自检报告 / 评分项命中矩阵 /
三维查重 / …）渲染成**一个可离线双击打开的单文件 HTML**：CSS 全部内联、零外链、
带打印样式与窄屏自适应。

设计约束（硬性）
----------------
1. **真正单文件**：没有任何 ``<link>`` / ``src=`` / ``@import`` / 外链字体或图片；
   正文里出现的 ``http(s)://`` 会被去协议化，确保产物中不存在可点击的外链。
2. **可打印**：``@media print`` 关闭交互元素、避免表格被分页切断、收紧字号。
3. **响应式**：``@media (max-width: 768px)`` 下卡片单列、表格可横向滚动，不撑破布局。
4. **绝不编造数据**：取不到的字段一律写「未提供」，并标注来源缺失；不填占位数字。
5. **零第三方依赖**：仅标准库；Markdown 转换器为手写小实现（标题/表格/列表/代码块/
   引用/分割线 + 行内粗体斜体行内码），并对所有用户内容做 HTML 转义防注入。

公开 API
--------
``render_html_report(artifacts, out_path, *, title=...) -> str``

``artifacts`` 约定
------------------
键为产物名（如 ``'投标体检总览'``），值为该产物的 Markdown 文本；
另可含两个特殊键：

- ``'meta'``：``{'项目名': ..., '生成时间': ..., '引擎版本': ...,
  'rendered_pages': 213, 'target_pages': 200}``（键名容忍多种别名，缺则「未提供」）
- ``'ocr'``：扫描件页级数据 ``{'pages', 'ok_pages', 'failed_pages',
  'suspect_marks', 'engine', 'elapsed_sec'}``；**没有该键则整节不显示**
- ``'unembedded'``：``[{'label': ..., 'reason': ...}, ...]`` —— **本次未内嵌**的
  交付产物及其原因；非空则渲染「未内嵌产物（如实标注）」一节，**不假装它们已被
  体检**（U10）。没有该键则整节不显示。
"""
from __future__ import annotations

import html as _html
import os
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

__all__ = ["render_html_report", "md_to_html"]

# 特殊键：不是「体检分项产物」，不参与正文逐份渲染
_RESERVED_KEYS = ("meta", "ocr", "unembedded")

# ── 产品既有达标线（来自 SKILL.md「达标线以 replay 后自检为准」段落，非本文件发明）─
# ⚠️ 页数**没有**本文件自己的阈值：判据与展示系数只来自 `page_truth`
#    （其值由 `page_metrics.acceptance_window` 推出，当前为目标 ±10%）。
#    曾有过「页数目标 ±10%」这个常量，与交付判决的验收区间并存
#    → 197/200 在 HTML 里绿灯、在判决里红灯（2026-10-27 已删）。
THRESHOLD_TEXT_REPEAT = 0.11         # 全文重复率 <11%
THRESHOLD_COVERAGE_SCORE = 54 / 60   # 细分项折算得分 ≥54/60（90%）
DISCLAIMER_UNKNOWN = "未提供"

_SCHEME_RX = re.compile(r"https?://", re.I)
_FENCE_RX = re.compile(r"^\s*```")
_HEADING_RX = re.compile(r"^(#{1,6})\s+(.+?)\s*$")
_HR_RX = re.compile(r"^\s*(?:-{3,}|\*{3,}|_{3,})\s*$")
_LIST_RX = re.compile(r"^([ \t]*)([-*+]|\d+[.)])\s+(.*)$")
_QUOTE_RX = re.compile(r"^\s*>\s?(.*)$")


# ══════════════════════════════════════════════════════════════════
# 一、文本工具
# ══════════════════════════════════════════════════════════════════
def _norm(s: Any) -> str:
    """归一化比较用字符串：去空白、小写。"""
    return re.sub(r"\s+", "", str(s or "")).lower()


def _defang(text: str) -> str:
    """去掉正文中的 http(s):// 协议前缀 —— 保证产物内不存在任何可点击外链。"""
    return _SCHEME_RX.sub("", text or "")


def _esc(text: Any) -> str:
    """HTML 转义 + URL 去协议化。所有用户内容进 HTML 前必须过这里。"""
    if text is None:
        return ""
    return _defang(_html.escape(str(text), quote=True))


def _num(text: Any) -> Optional[float]:
    """取字符串里第一个数字（容忍千分位逗号），取不到返回 None。"""
    if text is None:
        return None
    m = re.search(r"-?\d+(?:\.\d+)?", str(text).replace(",", ""))
    return float(m.group(0)) if m else None


def _int(text: Any) -> Optional[int]:
    v = _num(text)
    return int(v) if v is not None else None


def _ratio(text: Any) -> Optional[float]:
    """把 ``5%`` / ``0.0471`` / ``100`` 统一成 0~1 的比例；取不到返回 None。"""
    if text is None:
        return None
    t = str(text).strip()
    m = re.search(r"(\d+(?:\.\d+)?)\s*%", t)
    if m:
        return float(m.group(1)) / 100.0
    m = re.search(r"(\d+(?:\.\d+)?)", t)
    if not m:
        return None
    v = float(m.group(1))
    return v if v <= 1.0 else v / 100.0


def _pct(ratio: Optional[float], digits: int = 1) -> str:
    if ratio is None:
        return DISCLAIMER_UNKNOWN
    return f"{ratio * 100:.{digits}f}%"


# ══════════════════════════════════════════════════════════════════
# 二、Markdown → HTML 小转换器（手写，够用即可）
# ══════════════════════════════════════════════════════════════════
def _inline(text: str) -> str:
    """行内格式：先转义再套 行内码 / 粗体 / 斜体 / 删除线 / 链接。

    链接**只保留文字、丢弃目标地址**（http(s) 目标一律不外泄），带协议的裸 URL
    由 :func:`_defang` 去协议化。
    """
    s = _html.escape(str(text or ""), quote=True)
    # 行内码：先占位，避免其中的 * _ 被后续规则误伤
    codes: List[str] = []

    def _stash(m: "re.Match[str]") -> str:
        codes.append(m.group(1))
        return f"\x00{len(codes) - 1}\x00"

    s = re.sub(r"`([^`\n]+)`", _stash, s)
    # 链接 [文字](目标) —— 丢弃目标，杜绝外链
    s = re.sub(r"\[([^\]\n]*)\]\(([^)\s]*)\)",
               lambda m: (f'<span class="link">{m.group(1)}</span>'
                          + (f'<span class="link-target">（{m.group(2)}）</span>'
                             if not re.match(r"^\s*(?:https?:)?//", m.group(2), re.I)
                             else "")),
               s)
    s = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", s)
    s = re.sub(r"~~(.+?)~~", r"<del>\1</del>", s)
    s = re.sub(r"(?<!\*)\*([^*\n]+?)\*(?!\*)", r"<em>\1</em>", s)
    s = re.sub(r"(?<![\w])_([^_\n]+?)_(?![\w])", r"<em>\1</em>", s)
    for i, code in enumerate(codes):
        s = s.replace(f"\x00{i}\x00", f"<code>{code}</code>")
    return _defang(s)


def _cells(line: str) -> List[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    return [c.strip() for c in s.split("|")]


def _is_table_sep(line: str) -> bool:
    s = line.strip()
    if not s or "-" not in s:
        return False
    return bool(re.fullmatch(r"\|?[\s:|-]+\|?", s))


def _table_align(sep: List[str], i: int) -> str:
    c = sep[i] if i < len(sep) else ""
    left, right = c.startswith(":"), c.endswith(":")
    if left and right:
        return ' style="text-align:center"'
    if right:
        return ' style="text-align:right"'
    return ""


def _render_table(rows: List[str]) -> str:
    """rows[0]=表头，rows[1]=分隔行，其余为数据行。"""
    head = _cells(rows[0])
    sep = _cells(rows[1])
    out = ['<div class="table-wrap"><table><thead><tr>']
    for i, h in enumerate(head):
        out.append(f"<th{_table_align(sep, i)}>{_inline(h)}</th>")
    out.append("</tr></thead><tbody>")
    for row in rows[2:]:
        cells = _cells(row)
        cells += [""] * (len(head) - len(cells))
        out.append("<tr>")
        for i, c in enumerate(cells[:len(head)]):
            out.append(f"<td{_table_align(sep, i)}>{_inline(c)}</td>")
        out.append("</tr>")
    out.append("</tbody></table></div>")
    return "".join(out)


def _render_list(items: List[Tuple[int, bool, str]]) -> str:
    """items = [(indent, ordered, text)]；按缩进基线做最多两级嵌套。"""
    if not items:
        return ""
    base = min(i[0] for i in items)
    out: List[str] = []
    stack: List[Tuple[str, int]] = []

    for indent, ordered, text in items:
        level = max(0, (indent - base) // 2)
        tag = "ol" if ordered else "ul"
        while stack and stack[-1][1] > level:
            out.append(f"</li></{stack.pop()[0]}>")
        if not stack:
            out.append(f"<{tag}>")
            stack.append((tag, level))
        elif stack[-1][1] < level:
            out.append(f"<{tag}>")
            stack.append((tag, level))
        elif stack[-1][0] != tag:
            out.append(f"</li></{stack.pop()[0]}><{tag}>")
            stack.append((tag, level))
        else:
            out.append("</li>")
        task = re.match(r"^\[([ xX])\]\s*(.*)$", text)
        if task:
            checked = task.group(1).lower() == "x"
            box = "☑" if checked else "☐"
            out.append(f'<li class="task"><span class="cb">{box}</span> '
                       f"{_inline(task.group(2))}")
        else:
            out.append(f"<li>{_inline(text)}")
    while stack:
        out.append(f"</li></{stack.pop()[0]}>")
    return "".join(out)


def md_to_html(md: Any) -> str:
    """把体检产物 Markdown 转成 HTML 片段。

    支持：``#``~``######`` 标题、``|`` 表格（含对齐与分页不切断包装）、
    有序/无序/嵌套/任务列表、``>`` 引用、````` ``` ````` 代码块、``---`` 分割线、
    行内 ``**粗体**`` / ``*斜体*`` / ```` `行内码` ```` / ``~~删除线~~`` / 链接。
    所有内容先 HTML 转义，防注入。
    """
    if not md:
        return ""
    lines = str(md).replace("\r\n", "\n").replace("\r", "\n").split("\n")
    out: List[str] = []
    para: List[str] = []
    list_buf: List[Tuple[int, bool, str]] = []
    quote_buf: List[str] = []
    i = 0

    def flush_para() -> None:
        if para:
            out.append("<p>" + _inline("".join(para)) + "</p>")
            para.clear()

    def flush_list() -> None:
        if list_buf:
            out.append(_render_list(list_buf))
            list_buf.clear()

    def flush_quote() -> None:
        if quote_buf:
            out.append("<blockquote>" + "<br>".join(_inline(q) for q in quote_buf)
                       + "</blockquote>")
            quote_buf.clear()

    def flush_all() -> None:
        flush_para()
        flush_list()
        flush_quote()

    while i < len(lines):
        line = lines[i]

        # 代码块
        if _FENCE_RX.match(line):
            flush_all()
            block: List[str] = []
            i += 1
            while i < len(lines) and not _FENCE_RX.match(lines[i]):
                block.append(lines[i])
                i += 1
            i += 1  # 跳过结尾 ```
            out.append("<pre><code>"
                       + _defang(_html.escape("\n".join(block)))
                       + "</code></pre>")
            continue

        stripped = line.strip()
        # 空行 → 断段
        if not stripped:
            flush_all()
            i += 1
            continue

        # 标题
        m = _HEADING_RX.match(line)
        if m:
            flush_all()
            lvl = min(6, len(m.group(1)) + 1)  # 报告内降一级，h1 留给报告主标题
            out.append(f"<h{lvl}>{_inline(m.group(2))}</h{lvl}>")
            i += 1
            continue

        # 分割线
        if _HR_RX.match(line):
            flush_all()
            out.append("<hr>")
            i += 1
            continue

        # 表格（当前行以 | 开头且下一行是分隔行）
        if stripped.startswith("|") and i + 1 < len(lines) and _is_table_sep(lines[i + 1]):
            flush_all()
            rows = [line, lines[i + 1]]
            i += 2
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(lines[i])
                i += 1
            out.append(_render_table(rows))
            continue

        # 引用
        m = _QUOTE_RX.match(line)
        if m:
            flush_para()
            flush_list()
            quote_buf.append(m.group(1))
            i += 1
            continue

        # 列表
        m = _LIST_RX.match(line)
        if m:
            flush_para()
            flush_quote()
            indent = len(m.group(1).replace("\t", "  "))
            list_buf.append((indent, m.group(2)[0].isdigit(), m.group(3)))
            i += 1
            continue

        # 普通段落
        flush_list()
        flush_quote()
        para.append(stripped)
        i += 1

    flush_all()
    return "\n".join(out)


# ══════════════════════════════════════════════════════════════════
# 三、从产物文本里取字段（取不到一律 None，绝不编数字）
# ══════════════════════════════════════════════════════════════════
def _pick(artifacts: Any, *names: str) -> Optional[str]:
    """按名称模糊匹配取产物 Markdown 文本（跳过 meta / ocr 特殊键）。"""
    if not isinstance(artifacts, dict):
        return None
    cands = [(k, v) for k, v in artifacts.items()
             if k not in _RESERVED_KEYS and isinstance(v, str) and v.strip()]
    for name in names:
        want = _norm(name)
        for key, val in cands:
            if want and want in _norm(key):
                return val
    return None


def _kv_table(md: Optional[str], label: str) -> Optional[str]:
    """从两列 Markdown 表格里按标签取值。"""
    if not md:
        return None
    for ln in md.splitlines():
        s = ln.strip()
        if not s.startswith("|"):
            continue
        cells = _cells(s)
        if len(cells) != 2:
            continue
        key, val = cells
        if not val or re.fullmatch(r"[-:]+", val):
            continue
        if _norm(key) == _norm(label) or _norm(label) in _norm(key):
            return val
    return None


def _bullet(md: Optional[str], label: str) -> Optional[str]:
    """从 ``- 标签：值`` 形式的列表项里取值。"""
    if not md:
        return None
    for m in re.finditer(r"^[-*]\s*(?:\*\*)?([^：:*]+?)(?:\*\*)?[：:]\s*(.+)$", md, re.M):
        if _norm(label) in _norm(m.group(1)):
            return m.group(2).strip().strip("*").strip()
    return None


def _lookup(md: Optional[str], *labels: str) -> Optional[str]:
    for label in labels:
        for getter in (_kv_table, _bullet):
            val = getter(md, label)
            if val:
                return val
    return None


def _section(md: Optional[str], keyword: str) -> str:
    """取 ``## 含 keyword 的标题`` 起、到下一个同级或更高级标题前的正文。"""
    if not md:
        return ""
    lines = str(md).splitlines()
    start = level = None
    for idx, ln in enumerate(lines):
        m = _HEADING_RX.match(ln)
        if m and keyword in m.group(2):
            start, level = idx + 1, len(m.group(1))
            break
    if start is None:
        return ""
    buf: List[str] = []
    for ln in lines[start:]:
        m = _HEADING_RX.match(ln)
        if m and level is not None and len(m.group(1)) <= level:
            break
        buf.append(ln)
    return "\n".join(buf).strip()


def _declared_count(section: str) -> Optional[int]:
    m = re.search(r"共\s*(\d+)\s*项", section or "")
    return int(m.group(1)) if m else None


def _checkbox_items(section: str) -> List[str]:
    return [m.group(1).strip()
            for m in re.finditer(r"^\s*[-*]\s*\[[ xX]\]\s*(.+)$", section or "", re.M)]


def _numbered_items(section: str) -> List[str]:
    return [m.group(1).strip()
            for m in re.finditer(r"^\s*\d+\.\s*\[[ xX]\]\s*(.+)$", section or "", re.M)]


def _meta_get(meta: Any, *keys: str) -> Any:
    """从 meta 字典按别名取值（先精确、再包含）。"""
    if not isinstance(meta, dict):
        return None
    flat = {_norm(k): v for k, v in meta.items() if v not in (None, "")}
    for key in keys:
        if _norm(key) in flat:
            return flat[_norm(key)]
    for key in keys:
        want = _norm(key)
        for cand, val in flat.items():
            if want and want in cand:
                return val
    return None


# ══════════════════════════════════════════════════════════════════
# 四、总判定
# ══════════════════════════════════════════════════════════════════
_BADGE = {True: ("达标", "ok"), False: ("未达标", "bad"), None: ("未提供", "muted")}


def _extract_verdict(artifacts: Dict[str, Any], meta: Any) -> Tuple[str, str]:
    """返回 (判定桶, 原文)。

    判定桶 ∈ {可提交, 需修正, 不建议提交, 禁止提交, 禁止交付, 未提供}。

    ## 取值优先级（v12 修正）

    1. **`meta['final_readiness'].verdict`** —— 唯一提交判决（所有硬门禁最严结果）
    2. `meta['总判定'] / verdict` —— 同上，由 `_build_meta` 从 FinalReadiness 写入
    3. 体检总览 md 里的「技术标内容：…」—— **仅旧产物的兜底**，属分项，不是判决

    为什么 1/2 必须压过 3：体检总览那段只看页数/占位符/附表表头，
    完全不读偏离表与一致性校验 —— 实测同一份产物出现
    「偏离表 22 条红线：禁止提交」而「HTML：可提交」。
    v12 起总览的「综合结论」也改成引用 FinalReadiness，「技术标内容」只作分项。
    """
    fr = None
    try:
        fr = _meta_get(meta, "final_readiness", "final_readiness_verdict")
    except Exception:  # noqa: BLE001
        fr = None
    if isinstance(fr, dict) and fr.get("verdict"):
        return str(fr["verdict"]), str(fr.get("verdict_meaning") or fr["verdict"])

    # FinalReadiness 对象缺失时，退到 meta 上的扁平判决（同样由它写入）
    raw = None
    val = _meta_get(meta, "总判定", "final_verdict", "verdict", "content_verdict")
    if val:
        raw = str(val)
    if not raw:
        md = _pick(artifacts, "投标体检总览", "体检总览", "总览")
        if md:
            m = re.search(r"^\*\*技术标内容[：:]\s*(.+?)\*\*\s*$", md, re.M)
            if not m:
                m = re.search(r"^\|?\s*技术标内容[（(][^|]*分项[^|]*[)）]?\s*\|(.+?)\|", md, re.M)
            if m:
                raw = m.group(1).strip().strip("*").strip()
    if not raw:
        return "未提供", ""
    # ⚠️ 次序：'禁止交付'/'禁止提交'/'不可提交' 都含 '可提交' 子串，必须先判否定
    if "禁止交付" in raw:
        return "禁止交付", raw
    if "禁止提交" in raw:
        return "禁止提交", raw
    if "不可提交" in raw or "不建议提交" in raw:
        return "不建议提交", raw
    if "需整改" in raw or "需修正" in raw or "需修改" in raw:
        return "需修正", raw
    if "可提交" in raw:
        return "可提交", raw
    return "未提供", raw


# ══════════════════════════════════════════════════════════════════
# 五、六项体检
# ══════════════════════════════════════════════════════════════════
def _check_redlines(overview: Optional[str], risk_md: Optional[str]) -> Dict[str, Any]:
    """①废标红线三分类。"""
    n_content = n_manual = n_data = n_excluded = None
    uncovered = None
    if overview:
        sec = _section(overview, "内容缺陷")
        if sec:
            m = re.search(r"真缺陷[：:]\s*\**\s*(\d+)\s*条", sec)
            if m:
                n_content = int(m.group(1))
        if n_content is None:
            m = re.search(r"内容缺陷[^0-9]*?(\d+)\s*条", overview)
            if m:
                n_content = int(m.group(1))
        n_manual = _declared_count(_section(overview, "交付前人工动作清单"))
        n_data = _declared_count(_section(overview, "需补数据清单"))
        n_excluded = _declared_count(_section(overview, "已剔除"))
        m = re.search(r"废标红线/?★?未响应\s*\|\s*(\d+)\s*条", overview)
        if m:
            uncovered = int(m.group(1))
    if uncovered is None and risk_md:
        # 兜底：自检报告用「已检出响应 N/M」口径表达同一事实（未响应 = M − N）
        m = re.search(r"废标红线/?★?条款[：:]\s*(\d+)\s*/\s*(\d+)\s*已检出响应", risk_md)
        if m:
            uncovered = max(0, int(m.group(2)) - int(m.group(1)))
    parts = []
    if n_content is not None:
        parts.append(f"①内容缺陷 {n_content} 条")
    if n_manual is not None:
        parts.append(f"②人工动作 {n_manual} 项")
    if n_data is not None:
        parts.append(f"③待补数据 {n_data} 项")
    if n_excluded is not None:
        parts.append(f"④已剔除 {n_excluded} 项")
    if uncovered is not None:
        parts.append(f"红线/★未响应 {uncovered} 条")
    conclusion = " · ".join(parts) if parts else DISCLAIMER_UNKNOWN
    known = n_content is not None or uncovered is not None
    passed = None
    if known:
        passed = (n_content or 0) == 0 and (uncovered or 0) == 0
    return {
        "title": "废标红线三分类",
        "conclusion": conclusion,
        "threshold": "①内容缺陷 = 0；红线/★未响应 = 0（②③ 为人工/数据待办，不参与内容判决）",
        "passed": passed,
        "source_missing": "未找到「投标体检总览」中的内容缺陷 / 三分类清单段落",
    }


def _check_coverage(overview: Optional[str], matrix_md: Optional[str]) -> Dict[str, Any]:
    """②评分覆盖率。"""
    covered = total = None
    rate = None
    if overview:
        val = _lookup(overview, "评分项未覆盖")
        if val:
            m = re.search(r"(\d+)\s*/\s*(\d+)", val)
            if m:
                covered = int(m.group(2)) - int(m.group(1))
                total = int(m.group(2))
        rate = _ratio(_lookup(overview, "评分点响应率"))
    if total is None and matrix_md:
        m = re.search(r"总计\s*(\d+)\s*项\s*\|\s*已覆盖\s*(\d+)", matrix_md)
        if m:
            total, covered = int(m.group(1)), int(m.group(2))
    if rate is None and total:
        rate = (covered or 0) / total
    if total is not None:
        conclusion = f"已覆盖 {covered if covered is not None else DISCLAIMER_UNKNOWN}/{total} 项"
        if rate is not None:
            conclusion += f"（响应率 {_pct(rate)}）"
        passed = (covered or 0) >= total
    else:
        conclusion = DISCLAIMER_UNKNOWN
        passed = None
    return {
        "title": "评分覆盖率",
        "conclusion": conclusion,
        "threshold": f"未覆盖 = 0；细分项折算得分 ≥{int(THRESHOLD_COVERAGE_SCORE * 60)}/60（90%）",
        "passed": passed,
        "source_missing": "未找到「评分项未覆盖 / 评分点响应率」指标，也无「评分项命中矩阵」",
    }


def _acceptance_ratio_text(truth: Optional[Dict[str, Any]]) -> str:
    """「目标×90% ~ ×110%」这句话 —— 系数**只来自真源**，本文件不写死。

    优先取 `page_truth` 对象上的 `acceptance_ratio / upper_ratio`
    （`build_page_truth` 从 `page_metrics` 抄进来的），缺失时回落同一个模块的常量。
    两处都是同一真源；取不到就返回空串（宁可不写，也不自造一个百分比）。
    """
    try:
        from page_metrics import ACCEPTANCE_RATIO, ACCEPTANCE_UPPER_RATIO
    except Exception:  # noqa: BLE001 — 判据不可用时不显示系数，仍显示区间
        return ""
    _lo = _hi = None
    if isinstance(truth, dict):
        _lo, _hi = truth.get("acceptance_ratio"), truth.get("upper_ratio")
    try:
        lo = float(_lo) if _lo else float(ACCEPTANCE_RATIO)
        hi = float(_hi) if _hi else float(ACCEPTANCE_UPPER_RATIO)
    except (TypeError, ValueError):
        return ""
    return f"目标×{lo:.0%} ~ ×{hi:.0%}"


def _check_pages(artifacts: Dict[str, Any], meta: Any) -> Dict[str, Any]:
    """③真实渲染页数 —— **判定口径只读 `page_truth`**，本文件不自算一套。

    ## 为什么删掉本文件自己的阈值（2026-10-27）

    这里曾自带 `THRESHOLD_PAGE_DEVIATION = 0.10`，而交付判决用的是当时更窄的
    验收区间（下沿 −1%、上沿 +5%）。两套口径的差集里就有 **197 页**（−1.5%）：
    本文件绿灯、交付判决红灯 —— 同一份产物两张脸。现在验收口径统一为**目标 ±10%**
    （`page_metrics.acceptance_window`，200 → [180, 220]），本文件仍不持有任何阈值。

    现在本格只做一件事：把 `page_truth`（`page_metrics.build_page_truth`）的
    `primary_pages / acceptance_line / upper_line / status / meets_acceptance`
    如实搬过来。没有 `page_truth` 就写「未提供」，**不猜、不自己判**。
    """
    truth = _meta_get(meta, "page_truth")
    if isinstance(truth, dict) and truth:
        pages_i = _int(truth.get("primary_pages"))
        target_i = _int(truth.get("target_pages"))
        lo = _int(truth.get("acceptance_line"))
        hi = _int(truth.get("upper_line"))
        meets = truth.get("meets_acceptance")
        status = truth.get("status")
        word_i, wps_i = _int(truth.get("word_pages")), _int(truth.get("wps_pages"))
        if pages_i is None:
            return {
                "title": "真实渲染页数",
                "conclusion": DISCLAIMER_UNKNOWN,
                "threshold": (f"目标 {target_i} 页的验收区间 [{lo}, {hi}]"
                              if target_i else "目标页数未提供，无法判偏差"),
                "passed": None,
                "source_missing": (f"页数未实测：{truth.get('reason') or '未知原因'}"
                                   "（本格不做估算，不以估算值代替）"),
            }
        parts = [f"{pages_i} 页"]
        detail = []
        if target_i:
            detail.append(f"目标 {target_i} 页")
        if lo is not None and hi is not None:
            detail.append(f"验收区间 [{lo}, {hi}]")
        if word_i is not None or wps_i is not None:
            detail.append(f"Word {word_i if word_i is not None else '未测到'} / "
                          f"WPS {wps_i if wps_i is not None else '未测到'}")
        detail.append(f"结论 {status}")
        conclusion = parts[0] + (f"（{'，'.join(detail)}）" if detail else "")
        # 判定**直接取权威对象**：`meets_acceptance` 与 `status` 同源，
        # 不允许本文件再算一遍（算一遍就是第三套口径）。
        passed = None if meets is None else bool(meets and status == "PASS")
        diff = truth.get("engine_diff")
        # 系数也**只从真源取**：`build_page_truth` 把 `ACCEPTANCE_RATIO /
        # ACCEPTANCE_UPPER_RATIO` 一并写进对象，本文件不再另存一份系数。
        _ratio_txt = _acceptance_ratio_text(truth)
        thr = (f"验收区间 [{lo}, {hi}]"
               + (f"（{_ratio_txt}）" if _ratio_txt else "")
               + "；Word/WPS 差 ≤ 1 页")
        src = ("页数来自 `PageTruthStage` 对**最终交付文件**的双引擎实测"
               f"（来源 {truth.get('primary_source') or 'word_com'}）")
        _sha = str(truth.get("docx_sha256") or "")
        if _sha:
            src += f"；被测量的文件 SHA256 `{_sha}`（{truth.get('docx_bytes')} B）"
        if diff is not None and abs(int(diff)) > 1:
            src += f"；⚠️ 两引擎差 {int(diff):+d} 页（需查表格是否被撑开）"
        return {
            "title": "真实渲染页数",
            "conclusion": conclusion,
            "threshold": thr,
            "passed": passed,
            "source": src,
            "source_missing": src,
        }

    # ── 兜底：没有权威对象时只展示、不判定 ──
    pages = _meta_get(meta, "rendered_pages", "真实渲染页数", "页数", "page_count")
    if pages is None:
        for md in (artifacts.get("投标体检总览"), _pick(artifacts, "投标体检总览", "总览")):
            if isinstance(md, str):
                m = re.search(r"真实渲染页数[：:＝=]?\s*(\d+)", md)
                if m:
                    pages = m.group(1)
                    break
    pages_i = _int(pages)
    target_i = _int(_meta_get(meta, "target_pages", "目标页数", "page_target", "页数目标"))
    lo = hi = None
    if target_i:
        try:
            from page_metrics import acceptance_window

            window = acceptance_window(target_i)
            if window:
                lo, hi = window
        except Exception:  # noqa: BLE001 — 判据不可用时宁可"不判"，也不自造阈值
            lo = hi = None
    conclusion = (f"{pages_i} 页" if pages_i is not None else DISCLAIMER_UNKNOWN)
    if pages_i is not None and target_i:
        conclusion += f"（目标 {target_i} 页" + (f"，验收区间 [{lo}, {hi}]）" if lo else "）")
    passed = None
    if pages_i is not None and lo is not None:
        passed = lo <= pages_i <= hi
    _why = _meta_get(meta, "pages_source_reason")
    _src = _meta_get(meta, "pages_source")
    if pages_i is None:
        _miss = "生成期未落盘真实渲染页数"
        _miss += (f"（生成时未取得 Word 实测值：{_why}）" if _why
                  else "（生成时未取得 Word 实测值）")
        _miss += "；此处如实显示「未提供」，不以估算值代替"
    else:
        _miss = (f"真实渲染页数来自 Word 实测（来源：{_src or 'word_com'}）；"
                 "判定口径与交付判决同源（page_metrics.acceptance_window）")
    _ratio_txt = _acceptance_ratio_text(None)
    return {
        "title": "真实渲染页数",
        "conclusion": conclusion,
        "threshold": (f"验收区间 [{lo}, {hi}]"
                      + (f"（{_ratio_txt}）" if _ratio_txt else "")
                      if lo is not None else "未取得目标页数，本格不判定"),
        "passed": passed,
        "source_missing": _miss,
    }


def _check_repeat(overview: Optional[str], dedup_md: Optional[str]) -> Dict[str, Any]:
    """④文本重复率。"""
    rate = None
    if overview:
        rate = _ratio(_lookup(overview, "文本重复率", "文本重复率（三维查重）"))
    if rate is None and dedup_md:
        m = re.search(r"文本综合重复率[：:]\s*([0-9.]+)", dedup_md)
        if m:
            rate = _ratio(m.group(1))
    simhash = _ratio(_lookup(overview, "近义重复率")) if overview else None
    if rate is not None:
        conclusion = f"文本重复率 {_pct(rate)}"
        if simhash is not None:
            conclusion += f"；近义重复率 {_pct(simhash)}"
        passed = rate < THRESHOLD_TEXT_REPEAT
    else:
        conclusion = DISCLAIMER_UNKNOWN
        passed = None
    return {
        "title": "文本重复率",
        "conclusion": conclusion,
        "threshold": f"全文重复率 < {int(THRESHOLD_TEXT_REPEAT * 100)}%",
        "passed": passed,
        "source_missing": "未找到「文本重复率（三维查重）」指标，也无「三维查重」报告",
    }


def _check_dark(overview: Optional[str], risk_md: Optional[str]) -> Dict[str, Any]:
    """⑤暗标泄漏。"""
    leaks = residual = None
    if overview:
        leaks = _int(_lookup(overview, "暗标泄漏"))
        residual = _int(_lookup(overview, "暗标隐藏泄漏"))
    if leaks is None and risk_md:
        leaks = _int(_lookup(risk_md, "暗标泄漏"))
    if leaks is not None:
        conclusion = f"泄漏 {leaks} 处"
        if residual is not None:
            conclusion += f"；硬化后残留 {residual} 处"
        passed = leaks == 0 and (residual in (None, 0))
    else:
        conclusion = DISCLAIMER_UNKNOWN
        passed = None
    return {
        "title": "暗标泄漏",
        "conclusion": conclusion,
        "threshold": "0 处（正文/页眉页脚/目录/附表/文档属性均须为 0；提交即废标）",
        "passed": passed,
        "source_missing": "未找到「暗标泄漏 / 暗标隐藏泄漏」指标",
    }


def _check_form(overview: Optional[str], risk_md: Optional[str]) -> Dict[str, Any]:
    """⑥形式要件。"""
    issues = None
    if overview:
        issues = _int(_lookup(overview, "形式要件缺项"))
    if issues is None and risk_md:
        issues = _int(_lookup(risk_md, "形式要件缺项"))
    if issues is not None:
        conclusion = f"缺项 {issues} 项（签字/盖章/装订/密封等）"
        passed = issues == 0
    else:
        conclusion = DISCLAIMER_UNKNOWN
        passed = None
    return {
        "title": "形式要件",
        "conclusion": conclusion,
        "threshold": "0 项；缺项须由人工完成（②清单，不参与内容判决）",
        "passed": passed,
        "source_missing": "未找到「形式要件缺项」指标",
    }


def _six_checks(artifacts: Dict[str, Any]) -> List[Dict[str, Any]]:
    overview = _pick(artifacts, "投标体检总览", "体检总览", "总览")
    risk_md = _pick(artifacts, "废标风险自检报告", "废标风险")
    matrix_md = _pick(artifacts, "评分项命中矩阵")
    dedup_md = _pick(artifacts, "三维查重", "查重")
    return [
        _check_redlines(overview, risk_md),
        _check_coverage(overview, matrix_md),
        _check_pages(artifacts, artifacts.get("meta")),
        _check_repeat(overview, dedup_md),
        _check_dark(overview, risk_md),
        _check_form(overview, risk_md),
    ]


# ══════════════════════════════════════════════════════════════════
# 六、风险分级 / 待办清单 / 解析覆盖
# ══════════════════════════════════════════════════════════════════
def _risk_grades(overview: Optional[str], risk_md: Optional[str]) -> Dict[str, Any]:
    """高/中/低三档汇总。数据不足时如实标注来源缺失，不编数字。"""
    items: List[Tuple[str, str]] = []
    source = None
    if overview:
        sec = _section(overview, "整改优先级")
        for m in re.finditer(r"^\s*\d+\.\s*\[([^\]]+)\]\s*(.+)$", sec, re.M):
            tag, msg = m.group(1), m.group(2).strip()
            if "致命" in tag or "高危" in tag:
                lvl = "高危"
            elif "中危" in tag:
                lvl = "中危"
            elif "低危" in tag:
                lvl = "低危"
            else:
                lvl = "提示"
            items.append((lvl, msg))
        if items:
            source = "投标体检总览 · 整改优先级"
    if not items and risk_md:
        for m in re.finditer(r"风险库提示\[(critical|high|medium|low)\]\s*[：:]\s*(.+)",
                             risk_md, re.I):
            lvl = {"critical": "高危", "high": "高危",
                   "medium": "中危", "low": "低危"}[m.group(1).lower()]
            items.append((lvl, m.group(2).strip()))
        if items:
            source = "废标风险自检报告 · 风险库提示"
    if not items and risk_md:
        m = re.search(r"风险库核验[^0-9]*?(\d+)\s*项（高危\s*(\d+)）", risk_md)
        if m:
            return {"available": True, "high": [f"风险库核验 {m.group(1)} 项，其中高危 {m.group(2)} 项"
                                                "（明细未落盘，无法逐条列出）"],
                    "medium": [], "low": [], "source": "废标风险自检报告 · 风险库核验"}
    if not items:
        return {"available": False, "high": [], "medium": [], "low": [],
                "source": None,
                "note": "来源缺失：未找到「整改优先级」段落，亦无「风险库提示」逐条明细"}
    return {
        "available": True,
        "high": [m for lv, m in items if lv == "高危"],
        "medium": [m for lv, m in items if lv == "中危"],
        "low": [m for lv, m in items if lv == "低危"] + [m for lv, m in items if lv == "提示"],
        "source": source,
    }


def _todos(overview: Optional[str]) -> Dict[str, Any]:
    """待办清单：能结构化提取就提取，提不到就保留原文段落。"""
    groups: List[Tuple[str, List[str]]] = []
    if overview:
        manual = _checkbox_items(_section(overview, "交付前人工动作清单"))
        data = _checkbox_items(_section(overview, "需补数据清单"))
        final = _numbered_items(_section(overview, "提交前最终核对清单"))
        if manual:
            groups.append(("② 交付前人工动作（须人工完成）", manual))
        if data:
            groups.append(("③ 需补数据（须投标人提供）", data))
        if final:
            groups.append(("提交前最终核对", final))
    if groups:
        return {"structured": True, "groups": groups, "fallback_html": ""}
    # 提取不到 → 保留原文段落（不得凭空生成待办）
    raw_parts = []
    for kw in ("交付前人工动作清单", "需补数据清单", "提交前最终核对清单"):
        sec = _section(overview, kw)
        if sec:
            raw_parts.append(f"### {kw}\n{sec}")
    if raw_parts and overview:
        head = re.search(r"^#\s+(.+)$", overview, re.M)
        fallback = ("\n".join(raw_parts))
        return {"structured": False, "groups": [],
                "fallback_html": md_to_html(fallback),
                "note": (f"未能结构化提取待办项，以下为「{head.group(1) if head else '体检总览'}」"
                         "原文段落（忠实保留，未作改写）")}
    return {"structured": False, "groups": [], "fallback_html": "",
            "note": "来源缺失：未找到「投标体检总览」中的待办/核对清单段落"}


def _ocr_block(ocr: Any) -> str:
    """招标文件解析体检（仅当 artifacts 带 'ocr' 键时渲染）。"""
    if not isinstance(ocr, dict):
        return ""
    pages = _int(ocr.get("pages"))
    ok = _int(ocr.get("ok_pages"))
    failed = ocr.get("failed_pages") or []
    if not isinstance(failed, (list, tuple)):
        failed = [failed]
    marks = ocr.get("suspect_marks") or []
    if not isinstance(marks, (list, tuple)):
        marks = [marks]
    engine = ocr.get("engine") or DISCLAIMER_UNKNOWN
    elapsed = ocr.get("elapsed_sec")

    rows = [
        ("解析方式", "扫描件 OCR（图片型 PDF 经识别后进入同一解析流程）"),
        ("总页数", str(pages) if pages is not None else DISCLAIMER_UNKNOWN),
        ("成功识别页数", str(ok) if ok is not None else DISCLAIMER_UNKNOWN),
        ("失败页数", (str(len(failed)) + " 页") if failed else "0 页"),
        ("识别引擎", str(engine)),
        ("耗时", f"{elapsed} 秒" if isinstance(elapsed, (int, float)) else DISCLAIMER_UNKNOWN),
    ]
    html = ['<div class="table-wrap"><table><thead><tr><th>项目</th><th>结果</th></tr>'
            "</thead><tbody>"]
    for k, v in rows:
        html.append(f"<tr><td>{_esc(k)}</td><td>{_esc(v)}</td></tr>")
    html.append("</tbody></table></div>")

    if failed:
        shown = ", ".join(str(p) for p in list(failed)[:30])
        more = f"（其余 {len(failed) - 30} 页略）" if len(failed) > 30 else ""
        html.append(f'<p class="warn">失败页：{_esc(shown)}{_esc(more)}'
                    " —— 这些页未进入解析，评分项/星标条款可能缺失，请对照原件复核。</p>")
    if marks:
        html.append("<h4>需人工复核的识别标记</h4>")
        html.append('<ul class="marks">')
        for mk in list(marks)[:50]:
            html.append(f"<li>{_esc(mk)}</li>")
        html.append("</ul>")
    else:
        html.append('<p class="muted">未记录需复核标记（suspect_marks 为空）。</p>')

    html.append('<p class="disclosure">⚠ 本文档由扫描件识别而来：★星号条款、分值、'
                "单位可能有误，请对照原件人工复核后再据此投标。</p>")
    return "\n".join(html)


# ══════════════════════════════════════════════════════════════════
# 七、单文件 HTML 组装
# ══════════════════════════════════════════════════════════════════
_CSS = """
:root{--bg:#f4f6f9;--card:#ffffff;--ink:#1f2933;--muted:#6b7684;--line:#e2e8f0;
--ok:#177245;--ok-bg:#e8f5ee;--warn:#8a5a00;--warn-bg:#fdf3e0;--bad:#a4262c;--bad-bg:#fdecec;
--accent:#1a5fb4;--accent-bg:#eaf1fb;}
*{box-sizing:border-box}
body{margin:0;padding:0;background:var(--bg);color:var(--ink);
font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","Microsoft YaHei","PingFang SC",
"Hiragino Sans GB",sans-serif;font-size:15px;line-height:1.7}
.wrap{max-width:1080px;margin:0 auto;padding:0 20px 48px}
header.hd{background:linear-gradient(135deg,#12406f,#1a5fb4);color:#fff;padding:26px 0 22px}
header.hd .wrap{padding-bottom:0}
h1.title{margin:0 0 4px;font-size:24px;letter-spacing:.5px}
.sub{color:#d6e4f7;font-size:13px}
.meta-row{display:flex;flex-wrap:wrap;gap:10px 26px;margin-top:14px;font-size:13px}
.meta-row div span{color:#bcd3ef;margin-right:6px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;
padding:16px 18px;margin:16px 0;box-shadow:0 1px 2px rgba(16,32,64,.05)}
.verdict{display:flex;flex-wrap:wrap;align-items:center;gap:14px}
.verdict .big{font-size:26px;font-weight:700}
.verdict .reason{color:var(--muted);font-size:13px}
.v-ok{color:var(--ok)}.v-warn{color:var(--warn)}.v-bad{color:var(--bad)}
.v-muted{color:var(--muted)}
h2.sec{font-size:18px;margin:26px 0 10px;padding-left:10px;border-left:4px solid var(--accent)}
h3{font-size:16px;margin:18px 0 8px}
h4{font-size:14px;margin:14px 0 6px}
.grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px}
.check{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px;
display:flex;flex-direction:column;gap:8px;break-inside:avoid}
.check .hd2{display:flex;justify-content:space-between;align-items:center;gap:8px}
.check .nm{font-weight:600;font-size:14px}
.badge{font-size:12px;padding:1px 9px;border-radius:20px;white-space:nowrap;
border:1px solid transparent}
.badge.ok{color:var(--ok);background:var(--ok-bg);border-color:#bfe3cd}
.badge.bad{color:var(--bad);background:var(--bad-bg);border-color:#f3c4c6}
.badge.muted{color:var(--muted);background:#f0f2f5;border-color:#dfe3e8}
.check .cc{font-size:14px}
.check .th{font-size:12.5px;color:var(--muted)}
.table-wrap{overflow-x:auto;-webkit-overflow-scrolling:touch;margin:8px 0}
table{border-collapse:collapse;width:100%;min-width:420px;font-size:14px;background:#fff}
th,td{border:1px solid var(--line);padding:7px 10px;text-align:left;vertical-align:top;
word-break:break-word}
th{background:#f0f4fa;font-weight:600}
tbody tr:nth-child(even){background:#fafbfd}
ul,ol{margin:8px 0;padding-left:22px}
li{margin:3px 0}
li.task{list-style:none;margin-left:-18px}
li.task .cb{margin-right:6px;color:var(--accent)}
code{background:#f2f4f7;border:1px solid #e2e8f0;border-radius:4px;padding:0 4px;
font-family:Consolas,"Courier New",monospace;font-size:.92em}
pre{background:#f7f9fc;border:1px solid var(--line);border-radius:8px;padding:12px;
overflow-x:auto}
pre code{background:none;border:0;padding:0;font-size:13px}
blockquote{margin:10px 0;padding:8px 14px;border-left:4px solid var(--accent-bg);
background:#f7f9fd;color:#3b4652}
hr{border:0;border-top:1px solid var(--line);margin:18px 0}
.warn{color:var(--warn);background:var(--warn-bg);border:1px solid #f0dcb8;
border-radius:8px;padding:8px 12px;font-size:13.5px}
.muted{color:var(--muted);font-size:13px}
.disclosure{color:var(--warn);background:var(--warn-bg);border:1px solid #f0dcb8;
border-radius:8px;padding:10px 12px;font-size:13.5px}
.missing{color:var(--muted);font-size:12.5px;margin-top:4px}
.toc{display:flex;flex-wrap:wrap;gap:8px;margin:12px 0 0}
.toc a{font-size:12.5px;color:var(--accent);background:var(--accent-bg);
border-radius:20px;padding:3px 12px;text-decoration:none;border:1px solid #d3e2f7}
.grade{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px}
.grade .g{border-radius:10px;padding:12px 14px;border:1px solid var(--line);background:#fff}
.grade .g .gt{font-weight:600;font-size:14px;display:flex;justify-content:space-between}
.grade .g.high{border-color:#f3c4c6;background:var(--bad-bg)}
.grade .g.medium{border-color:#f0dcb8;background:var(--warn-bg)}
.grade .g.low{border-color:#cfe0c4;background:#f1f7ec}
.grade ul{padding-left:20px;font-size:13px;margin:6px 0 0}
.btn{position:fixed;right:18px;bottom:18px;background:var(--accent);color:#fff;border:0;
border-radius:24px;padding:9px 18px;font-size:13px;cursor:pointer;
box-shadow:0 3px 10px rgba(26,95,180,.35)}
.link{color:var(--accent)}
.link-target{color:var(--muted);font-size:.9em}
footer.ft{margin-top:28px;color:var(--muted);font-size:12px;text-align:center}
@media (max-width:768px){
 body{font-size:14px}
 .wrap{padding:0 12px 36px}
 .grid,.grade{grid-template-columns:1fr}
 h1.title{font-size:20px}
 table{min-width:520px}
 .btn{right:10px;bottom:10px}
}
@media print{
 @page{margin:14mm 12mm}
 body{background:#fff;color:#000;font-size:10.5pt;line-height:1.55}
 .no-print{display:none !important}
 header.hd{background:#fff !important;color:#000;border-bottom:2px solid #000;padding:0 0 8px}
 header.hd .sub,.meta-row div span{color:#333}
 .wrap{max-width:none;padding:0}
 .card,.check,.grade .g{box-shadow:none;border:1px solid #999;background:#fff !important}
 h1.title{font-size:17pt}
 h2.sec{font-size:13pt;border-left:3px solid #000;break-after:avoid}
 h3,h4{break-after:avoid}
 table{font-size:9.5pt;min-width:0}
 thead{display:table-header-group}
 tr,td,th{break-inside:avoid}
 .table-wrap{overflow:visible}
 .check,.grade .g,blockquote,pre{break-inside:avoid}
 .toc{display:none}
 a{color:#000;text-decoration:none}
}
"""


def _verdict_class(bucket: str) -> str:
    # 「禁止交付 / 禁止提交」都归到最严重的红色，不能落到 v-muted（灰）被当成"无结论"
    return {
        "可提交": "v-ok",
        "需修正": "v-warn",
        "不建议提交": "v-bad",
        "禁止提交": "v-bad",
        "禁止交付": "v-bad",
    }.get(bucket, "v-muted")


def _check_card(chk: Dict[str, Any]) -> str:
    label, cls = _BADGE[chk.get("passed")]
    parts = [f'<div class="check"><div class="hd2"><span class="nm">{_esc(chk["title"])}'
             f'</span><span class="badge {cls}">{label}</span></div>',
             f'<div class="cc">{_esc(chk["conclusion"])}</div>',
             f'<div class="th">合格线：{_esc(chk["threshold"])}</div>']
    if chk.get("passed") is None:
        parts.append(f'<div class="missing">来源缺失：{_esc(chk.get("source_missing", ""))}</div>')
    if chk.get("source"):
        parts.append(f'<div class="th">溯源：{_esc(chk["source"])}</div>')
    parts.append("</div>")
    return "".join(parts)


def _grade_col(label: str, cls: str, items: List[str]) -> str:
    lis = "".join(f"<li>{_esc(i)}</li>" for i in items) or '<li class="muted">无</li>'
    return (f'<div class="g {cls}"><div class="gt"><span>{_esc(label)}</span>'
            f"<span>{len(items)} 项</span></div><ul>{lis}</ul></div>")


def build_html(artifacts: Dict[str, Any], *, title: str = "技术标交付体检报告") -> str:
    """组装完整单文件 HTML（供测试直接断言，也可单独调用）。"""
    artifacts = artifacts if isinstance(artifacts, dict) else {}
    meta = artifacts.get("meta")

    project = _meta_get(meta, "项目名", "项目名称", "project", "project_name", "doc_name")
    generated = _meta_get(meta, "生成时间", "generated_at", "time", "timestamp")
    engine = _meta_get(meta, "引擎版本", "engine_version", "skill_version", "version")
    if project is None and isinstance(meta, dict):
        src = meta.get("source_docx") or meta.get("源文件")
        if src:
            project = Path(str(src)).stem

    bucket, raw = _extract_verdict(artifacts, meta)
    # v12：分项（技术标内容）与唯一判决分开展示。**只有** `final_readiness.verdict`
    # 能占据「总判定」位置；「技术标内容」只是维度表里的一个分项标签。
    _fr = None
    try:
        _fr = _meta_get(meta, "final_readiness")
    except Exception:  # noqa: BLE001
        _fr = None
    _fr = _fr if isinstance(_fr, dict) else {}
    _tech = _fr.get("technology_content") if isinstance(_fr.get("technology_content"), dict) else {}
    checks = _six_checks(artifacts)
    grades = _risk_grades(_pick(artifacts, "投标体检总览", "总览"),
                          _pick(artifacts, "废标风险自检报告", "废标风险"))
    todos = _todos(_pick(artifacts, "投标体检总览", "总览"))
    ocr_html = _ocr_block(artifacts.get("ocr")) if "ocr" in artifacts else ""

    # 分项体检产物（保留传入顺序）
    sections = [(k, v) for k, v in artifacts.items()
                if k not in _RESERVED_KEYS and isinstance(v, str) and v.strip()]

    def sid(name: str) -> str:
        return "sec-" + re.sub(r"[^0-9A-Za-z\u4e00-\u9fff]+", "-", str(name))

    h: List[str] = []
    h.append("<!DOCTYPE html>")
    h.append('<html lang="zh-CN"><head><meta charset="utf-8">')
    h.append('<meta name="viewport" content="width=device-width, initial-scale=1">')
    h.append(f"<title>{_esc(title)}</title>")
    h.append(f"<style>{_CSS}</style></head><body>")

    # ── 头部 ────────────────────────────────────────────────────
    h.append('<header class="hd"><div class="wrap">')
    h.append(f'<h1 class="title">{_esc(title)}</h1>')
    h.append('<div class="sub">工程投标技术标 · 交付前自检（单文件离线报告）</div>')
    h.append('<div class="meta-row">')
    for label, val in (("项目", project), ("生成时间", generated), ("引擎版本", engine)):
        h.append(f'<div><span>{_esc(label)}</span>{_esc(val) if val else DISCLAIMER_UNKNOWN}</div>')
    h.append("</div></div></header>")

    h.append('<div class="wrap">')

    # ── 总判定 ──────────────────────────────────────────────────
    h.append('<div class="card" id="sec-verdict"><div class="verdict">')
    h.append(f'<span class="big {_verdict_class(bucket)}">{_esc(bucket)}</span>')
    if bucket == "未提供":
        h.append('<span class="reason">来源缺失：meta 未提供 `final_readiness.verdict`，'
                 "体检产物里也没有可引用的判决行 —— 不代为判定。</span>")
    else:
        h.append(f'<span class="reason">判定依据：{_esc(raw)}</span>')
    h.append("</div>")
    # v12：分项标签与总判决**必须**视觉分离，禁止并排冒充双结论
    if _tech:
        h.append('<div class="th" style="margin-top:8px">'
                 f'分项：技术标内容 = {_esc(_tech.get("label") or _tech.get("verdict"))}'
                 f'（{_esc(_tech.get("note") or "不等于提交判决")}）</div>')
    h.append("</div>")

    # ── 六项体检 ────────────────────────────────────────────────
    h.append('<h2 class="sec" id="sec-six">六项体检</h2>')
    h.append('<div class="grid">')
    for chk in checks:
        h.append(_check_card(chk))
    h.append("</div>")

    # ── 风险分级 ────────────────────────────────────────────────
    h.append('<h2 class="sec" id="sec-risk">风险分级（高 / 中 / 低）</h2>')
    if grades.get("available"):
        h.append('<div class="grade">')
        h.append(_grade_col("高危（须提交前处理）", "high", grades["high"]))
        h.append(_grade_col("中危（建议处理）", "medium", grades["medium"]))
        h.append(_grade_col("低危 / 提示", "low", grades["low"]))
        h.append("</div>")
        h.append(f'<p class="muted">来源：{_esc(grades.get("source") or DISCLAIMER_UNKNOWN)}</p>')
    else:
        h.append(f'<p class="warn">风险分级：{_esc(grades.get("note", DISCLAIMER_UNKNOWN))}'
                 " —— 不编造档位与条数。</p>")

    # ── 待办清单 ────────────────────────────────────────────────
    h.append('<h2 class="sec" id="sec-todo">待办清单（须人工完成）</h2>')
    if todos.get("structured"):
        for gname, items in todos["groups"]:
            h.append(f"<h3>{_esc(gname)}（{len(items)} 项）</h3>")
            h.append('<ul class="todos">')
            for it in items:
                h.append(f"<li class=\"task\"><span class=\"cb\">☐</span> {_esc(it)}</li>")
            h.append("</ul>")
    elif todos.get("fallback_html"):
        h.append(f'<p class="muted">{_esc(todos.get("note", ""))}</p>')
        h.append(todos["fallback_html"])
    else:
        h.append(f'<p class="warn">{_esc(todos.get("note", DISCLAIMER_UNKNOWN))}</p>')

    # ── 招标文件解析体检（可选） ────────────────────────────────
    if ocr_html:
        h.append('<h2 class="sec" id="sec-ocr">招标文件解析体检</h2>')
        h.append('<div class="card">')
        h.append(ocr_html)
        h.append("</div>")

    # ── 分项体检产物 ────────────────────────────────────────────
    h.append('<h2 class="sec" id="sec-artifacts">分项体检产物</h2>')
    if sections:
        h.append('<div class="toc no-print">')
        for name, _ in sections:
            h.append(f'<a href="#{_esc(sid(name))}">{_esc(name)}</a>')
        h.append("</div>")
        for name, md in sections:
            h.append(f'<section class="card" id="{_esc(sid(name))}">')
            h.append(f"<h3>{_esc(name)}</h3>")
            h.append(md_to_html(md))
            h.append("</section>")
    else:
        h.append('<p class="warn">未传入任何分项体检产物（artifacts 为空）。</p>')

    # ── 未内嵌产物（如实标注：不假装它们已被体检）───────────────
    unemb = artifacts.get("unembedded")
    if isinstance(unemb, (list, tuple)) and unemb:
        h.append('<h2 class="sec" id="sec-unembedded">未内嵌产物（如实标注）</h2>')
        h.append('<p class="muted">下列交付产物本次<strong>未内嵌</strong>进本报告 —— '
                 "逐条列明原因；<strong>未内嵌 ≠ 已体检</strong>，取不到的数据一律"
                 "如实标注，不编造。</p>")
        h.append('<div class="table-wrap"><table><thead><tr>'
                 "<th>产物</th><th>原因</th></tr></thead><tbody>")
        for _it in unemb:
            if isinstance(_it, dict):
                h.append(f"<tr><td>{_esc(_it.get('label'))}</td>"
                         f"<td>{_esc(_it.get('reason'))}</td></tr>")
            else:
                h.append(f"<tr><td>{_esc(_it)}</td><td></td></tr>")
        h.append("</tbody></table></div>")

    h.append('<footer class="ft">本报告为单文件离线产物：样式内联、无任何外部资源与'
             "外链；数据全部来自生成期已落盘的体检产物，取不到的一律标注「未提供」。"
             "</footer>")
    h.append("</div>")
    h.append('<button class="btn no-print" onclick="window.print()">打印 / 存 PDF</button>')
    h.append("</body></html>")
    return _defang("\n".join(h))


def render_html_report(artifacts: Dict[str, Any], out_path: str,
                       *, title: str = "技术标交付体检报告") -> str:
    """把体检数据渲染成单文件 HTML，写入 ``out_path``，返回写入的绝对路径。

    Args:
        artifacts: 键为产物名（如 ``'投标体检总览'``），值为该产物的 Markdown 文本；
            另可含 ``'meta'``（项目名/生成时间/引擎版本/页数等）与 ``'ocr'``
            （扫描件页级数据，可选；无该键则「招标文件解析体检」整节不显示）。
        out_path: 目标 HTML 路径（目录不存在则创建）。
        title: 报告标题。

    Returns:
        写入文件的绝对路径。
    """
    target = Path(out_path)
    if target.parent and str(target.parent) not in ("", "."):
        target.parent.mkdir(parents=True, exist_ok=True)
    content = build_html(artifacts, title=title)
    target.write_text(content, encoding="utf-8")
    return os.path.abspath(str(target))
