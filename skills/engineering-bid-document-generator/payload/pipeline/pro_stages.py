# -*- coding: utf-8 -*-
"""交付物 Stage 包装：把 6 个「纯函数」交付物模块接进管线并落盘。

（模块名 ``pro_stages`` 沿用历史命名 —— 这些交付物曾属付费版；2026-10-09 取消分版后
全部随包分发，「pro」不再表示付费，仅作路径标识保留，不再改名以免牵动导入点。）

设计约束（对齐 pipeline/ 既有约定，**不重造轮子**）
-----------------------------------------------------
- **只做包装**：6 个业务模块（html_report / pre_submit_review / redline_checklist /
  standards_cite / dark_audit / package_split）本体一律不改，本文件只负责取数、
  调用、落盘、写 ctx。
- **Stage 内部延迟导入**业务函数（与 ``pipeline/__init__`` 的架构约束一致），
  包本身仅依赖标准库，可单独 import；也便于测试 monkeypatch。
- **全部非阻断**：``blocking = False``，任一 Stage 抛异常由
  :class:`~pipeline.orchestrator.PipelineOrchestrator` 记为 ``FAILED`` 并继续。
- **落盘复用既有约定**：统一走 :func:`pipeline.output_paths.aux_path`
  → 产出到 ``<主文档名>_交付物/<主文档名>_<产物名>.md``；唯一例外是交付体检 HTML，
  按产品口径放**主文档同级**（``<主文档名>_交付体检报告.html``）。
- **开关**：每个 Stage 一个 ``enable_xxx``，用 ``getattr(req, "enable_xxx", True)``
  读取（缺失即默认 True，不报错）；注册与 ``should_run`` 双重把关。

纪律
----
- ``StandardsCiteStage``：``annotate_unverified`` 的结果**只写进报告**，
  **绝不回写正文**（改正文必须交人工）。
- ``DarkAuditStage``：只检测（``audit_dark_bid``）；文档属性清理作为**可选参数**
  暴露且默认关闭（``auto_scrub=False``）。

公开接口
--------
``append_pro_stages(orchestrator, req) -> None``
"""
from __future__ import annotations

import logging
import os
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from .context import StageContext
from .deliverable_registry import pro_artifact_sources, resolve_key
from .orchestrator import PipelineOrchestrator
from .output_paths import aux_path
from .stage import Stage

_log = logging.getLogger(__name__)

__all__ = ["append_pro_stages"]

# 交付体检 HTML 的产物后缀（放主文档同级，不进 _交付物/）
_HTML_SUFFIX = "_交付体检报告.html"


# ════════════════════════════════════════════════════════════════════
# 0. 通用工具
# ════════════════════════════════════════════════════════════════════

def _attr(req: Any, name: str, default: Any = None) -> Any:
    """从 req（dict 或对象）取属性，缺失返回 default。"""
    if isinstance(req, dict):
        return req.get(name, default)
    return getattr(req, name, default) if req is not None else default


def _req_flag(req: Any, name: str, default: bool = True) -> bool:
    """读开关：缺失即默认值（不报错）。显式 False 才关闭。"""
    val = _attr(req, name, None)
    if val is None:
        return default
    return bool(val)


def _ctx_flag(ctx: StageContext, name: str, default: bool = True) -> bool:
    """读开关：优先 req 属性，其次 ctx.data（dict 请求路径兜底）。"""
    val = _attr(getattr(ctx, "req", None), name, None)
    if val is not None:
        return bool(val)
    data = getattr(ctx, "data", None)
    if isinstance(data, dict) and data.get(name) is not None:
        return bool(data[name])
    return default


def _now() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _result_path(ctx: StageContext) -> str:
    p = ctx.get("result_path")
    return p if isinstance(p, str) else ""


def _parse_result(ctx: StageContext) -> Dict[str, Any]:
    """取解析结果 —— **必须 ctx → req 双取**（与免费模块 `report_stages` 同口径）。

    ⚠️ 这是一个真实踩过的坑（2026-09-23 独立验收发现，4 个交付物集体退化）：
    CLI 路径下 `scripts/generate_bid.py` 把 `parse_result` 放在 **req**（dict）上；
    而 `TenderParseStage.should_run` 看到 req 里已有该键就**跳过**执行，
    于是管线**从不**写入 `ctx["parse_result"]`。
    免费模块处处写 `ctx.get(...) or _attr(req, ...)` 因此无感；
    本模块原先只读 ctx → 拿到空 dict → 废标红线清单 54 条变 0 条、
    封标前审查"缺失/偏离"恒 0、分包对照永不产出、暗标自检丢失实体名单。
    """
    pr = ctx.get("parse_result")
    if not isinstance(pr, dict) or not pr:
        pr = _attr(getattr(ctx, "req", None), "parse_result")
    return pr if isinstance(pr, dict) else {}


def _has_docx(ctx: StageContext) -> bool:
    rp = _result_path(ctx)
    return bool(rp) and os.path.exists(rp)


def _write_aux_md(ctx: StageContext, suffix: str, text: str) -> str:
    """按既有约定落盘到 ``<主文档名>_交付物/``；返回路径（不落盘返回 ''）。"""
    rp = _result_path(ctx)
    md_path = aux_path(ctx, rp, suffix)
    if not md_path:
        return ""
    try:
        Path(md_path).parent.mkdir(parents=True, exist_ok=True)
        Path(md_path).write_text(text or "", encoding="utf-8")
    except Exception as exc:  # noqa: BLE001 — 写盘失败不阻断
        _log.warning("产物落盘失败（%s）: %s", suffix, exc)
        return ""
    return str(md_path)


def _md_cell(value: Any) -> str:
    """Markdown 表格单元格转义：换行折叠、竖线转义。"""
    s = str(value if value is not None else "").replace("\r", " ").replace("\n", " ")
    return s.replace("|", "\\|").strip()


def _md_table(headers: Sequence[str], rows: Sequence[Sequence[Any]]) -> List[str]:
    if not rows:
        return ["（无）", ""]
    out = ["| " + " | ".join(headers) + " |",
           "| " + " | ".join("---" for _ in headers) + " |"]
    for row in rows:
        out.append("| " + " | ".join(_md_cell(c) for c in row) + " |")
    out.append("")
    return out


def _engine_version() -> str:
    """版本号 —— **单一来源是 `constants.__version__`**。

    ## v12.0.0 改口径（用户 2026-10-28 明确要求）

    原先读 `SKILL.md` frontmatter 的 `version`，等于"SKILL 是源、代码是消费者"。
    这与"统一代码/SKILL/HTML/包名到一个常量"的要求相反 —— 而且发版时极易漏改：
    实测 v11.1.0 时 `SKILL.md` 与 HTML 页脚就不同步过。

    现在：**`constants.__version__` 是唯一真源**，SKILL.md 由打包脚本注入。
    读不到常量时才回落 SKILL.md（兼容未打包的裸仓库）。
    """
    try:
        from constants import __version__ as _v

        _v = str(_v or "").strip()
        if _v:
            return _v if _v.startswith("v") else f"v{_v}"
    except Exception:  # noqa: BLE001
        pass
    # 回落：读 SKILL.md frontmatter（仅当常量取不到）
    try:
        skill_md = Path(__file__).resolve().parents[1] / "SKILL.md"
        text = skill_md.read_text(encoding="utf-8", errors="ignore")
    except Exception:  # noqa: BLE001
        return ""
    for line in text.splitlines():
        if line.strip().startswith("---") and line.strip() != "---":
            continue
        if line.lower().startswith("version:"):
            v = line.split(":", 1)[1].strip().strip("\"'")
            return f"v{v}" if v and not v.startswith("v") else v
    return ""


# ════════════════════════════════════════════════════════════════════
# 1. 封标前审查（pre_submit_review）
# ════════════════════════════════════════════════════════════════════

def _pre_submit_finding_line(res: Dict[str, Any]) -> str:
    """把本模块查到的三桶结果转成**分项结论**（不含提交判决）。

    v12.0.0：用户要求《封标前审查》不再单独出「总判定」——
    原先这里印「总判定：不建议提交」，而 HTML / 交付清单按 FinalReadiness 印
    「技术标可提交，整套投标文件待补」，同一份产物两个相反结论，用户无从判断。

    现在本模块只回答"我查到了什么"，判决统一由 FinalReadiness 出。
    """
    s = res.get("summary") or {}
    miss = int(s.get("missing", 0) or 0)
    dev = int(s.get("deviation", 0) or 0)
    risk = int(s.get("risk", 0) or 0)

    # 缺失里有多少属形式/商务/资格（不阻断技术标）
    try:
        from .final_readiness import _is_nontech_finding
    except Exception:  # noqa: BLE001
        _is_nontech_finding = lambda _x: True  # noqa: E731
    miss_items = res.get("missing") or []
    nontech = [m for m in miss_items if _is_nontech_finding(m)]
    tech_miss = [m for m in miss_items if not _is_nontech_finding(m)]

    parts = [f"缺失 {miss} 条", f"偏离 {dev} 条", f"风险 {risk} 条"]
    head = "本次审查 " + " · ".join(parts)

    if tech_miss:
        return (f"{head}；其中**技术条款缺失 {len(tech_miss)} 条**，"
                f"构成技术标阻断（详见下方「缺失」表）")
    if nontech:
        kinds = "、".join(sorted({str(m.get("source") or "形式文件") for m in nontech}))
        return (f"{head}；缺失项**全部属形式/商务/资格文件**"
                f"（{kinds}），是《整套投标文件待补》的**人工办理事项**，"
                f"不构成技术标阻断")
    return f"{head}；未发现技术条款缺失"


def _render_pre_submit(res: Dict[str, Any]) -> str:
    s = res.get("summary") or {}
    lines = [
        "# 封标前审查（三级清单：缺失 / 偏离 / 风险）",
        "",
        f"- 生成时间：{_now()}",
        # ── v12.0.0：不再出「总判定」 ──
        # 判决只能有一个，由 FinalReadiness 统一出（HTML / 交付清单 / 总览 / 本报告引用同一值）。
        f"- 分项审查结论：{_pre_submit_finding_line(res)}",
        f"- 提交判决：**见 FinalReadiness**（本模块不出判决；"
        f"唯一结论见《交付体检报告》顶部与《交付清单》「提交判决」）",
        f"- 缺失 {s.get('missing', 0)} 条 · 偏离 {s.get('deviation', 0)} 条 · "
        f"风险 {s.get('risk', 0)} 条 · 成稿字数 {s.get('draft_chars', 0)}",
        "",
        "## 缺失（要求了、稿子里没有）",
    ]
    lines += _md_table(["要求原文", "为什么算缺失", "建议动作", "来源"],
                       [[m.get("item"), m.get("why"), m.get("advice"), m.get("source")]
                        for m in (res.get("missing") or [])])
    lines += ["## 偏离（说了、但与招标对不上）"]
    lines += _md_table(["条款", "招标要求", "成稿实写", "建议动作", "来源"],
                       [[d.get("item"), d.get("expected"), d.get("found"),
                         d.get("advice"), d.get("source")]
                        for d in (res.get("deviation") or [])])
    lines += ["## 风险（判不了缺失/偏离，但值得人工看一眼）"]
    lines += _md_table(["等级", "事项", "说明", "建议动作", "来源"],
                       [[r.get("level"), r.get("item"), r.get("why"),
                         r.get("advice"), r.get("source")]
                        for r in (res.get("risk") or [])])
    boundaries = res.get("boundaries") or []
    if boundaries:
        lines += ["## 边界（本模块不判什么）"]
        lines += [f"- {b}" for b in boundaries]
    return "\n".join(lines)


class PreSubmitReviewStage(Stage):
    """封标前审查（三级清单）→ ``<主文档名>_封标前审查.md``。非阻断。"""

    name = "pre_submit_review"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        return _ctx_flag(ctx, "enable_pre_submit_review", True) and _has_docx(ctx)

    def run(self, ctx: StageContext) -> None:
        from .pre_submit_review import review_before_submit

        result_path = _result_path(ctx)
        res = review_before_submit(_parse_result(ctx), "", draft_path=result_path)
        res = dict(res or {})
        md_path = _write_aux_md(ctx, "_封标前审查.md", _render_pre_submit(res))
        res["markdown_path"] = md_path
        ctx.set("pre_submit_review", res)


# ════════════════════════════════════════════════════════════════════
# 2. 废标红线自查清单（redline_checklist）
# ════════════════════════════════════════════════════════════════════

class RedlineChecklistStage(Stage):
    """废标红线自查清单（可逐项勾选）→ ``<主文档名>_废标红线自查清单.md``。非阻断。"""

    name = "redline_checklist"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        return _ctx_flag(ctx, "enable_redline_checklist", True) and _has_docx(ctx)

    def run(self, ctx: StageContext) -> None:
        from .redline_checklist import build_redline_checklist

        result_path = _result_path(ctx)
        res = build_redline_checklist(_parse_result(ctx), "", draft_path=result_path)
        res = dict(res or {})
        # build_redline_checklist 已产出 markdown 成品 → 直接复用，不再重渲染
        md_path = _write_aux_md(ctx, "_废标红线自查清单.md",
                                str(res.get("markdown") or ""))
        res["markdown_path"] = md_path
        ctx.set("redline_checklist", res)


# ════════════════════════════════════════════════════════════════════
# 3. 国标引用核对（standards_cite）—— 只出报告，绝不回写正文
# ════════════════════════════════════════════════════════════════════

def _render_standards(res: Dict[str, Any], cited_total: int,
                      to_annotate: int) -> str:
    verified = res.get("verified") or []
    outdated = res.get("outdated") or []
    unverified = res.get("unverified") or []
    lines = [
        "# 国标规范引用核对（溯源 + 拒答）",
        "",
        f"- 生成时间：{_now()}",
        f"- 检出标准引用 {cited_total} 条：已核实 {len(verified)} · "
        f"版本不符 {len(outdated)} · 待核实 {len(unverified)}",
        "",
        "## 已核实（库内有据）",
    ]
    lines += _md_table(["标准号", "库内名称", "现行版本", "正文所写年份"],
                       [[c.get("code"), c.get("name"), c.get("current_version"),
                         c.get("cited_year")] for c in verified])
    lines += ["## 版本不符（正文年份非现行）"]
    lines += _md_table(["标准号", "库内名称", "正文所写", "现行版本", "建议"],
                       [[c.get("code"), c.get("name"), c.get("cited_year"),
                         c.get("current_version"), c.get("suggestion")] for c in outdated])
    lines += ["## 待核实（库内无收录，不作真实性背书）"]
    lines += _md_table(["标准号", "正文原始引用", "说明", "建议"],
                       [[c.get("code"), c.get("raw"), c.get("note"),
                         c.get("suggestion")] for c in unverified])
    lines += [
        "## 处置说明（纪律）",
        f"- 就地标注（``annotate_unverified``）本次会在正文 {to_annotate} 处加「（待核实）/版本不符」标记，",
        "- 但本 Stage **只把结论写进本报告，未回写正文** —— 改正文必须由人工确认后处理。",
        "- 库内没有的标准号一律进「待核实」，本工具不推测标准名与年份（拒答口径）。",
    ]
    if cited_total == 0:
        lines.append("- 本次成稿未检出标准规范引用（前缀白名单：GB/GB\\/T/JGJ/CJJ…）。")
    return "\n".join(lines)


class StandardsCiteStage(Stage):
    """国标引用溯源核对 → ``<主文档名>_国标引用核对.md``。非阻断；**不回写正文**。"""

    name = "standards_cite"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        return _ctx_flag(ctx, "enable_standards_cite", True) and _has_docx(ctx)

    def run(self, ctx: StageContext) -> None:
        from .pre_submit_review import _read_docx_text
        from .standards_cite import (
            MARK_UNVERIFIED, annotate_unverified, check_citations,
            extract_standard_citations,
        )

        text = _read_docx_text(_result_path(ctx))
        cites = extract_standard_citations(text)
        res = dict(check_citations(cites) or {})

        # 仅用于在报告里披露「如果不人工处理，会标注几处」；**不回写正文**
        to_annotate = 0
        try:
            annotated = annotate_unverified(text, res)
            to_annotate = max(0, annotated.count(MARK_UNVERIFIED)
                              - (text.count(MARK_UNVERIFIED)))
        except Exception:  # noqa: BLE001
            to_annotate = 0

        summary = {
            "cited_total": len(cites),
            "verified": len(res.get("verified") or []),
            "outdated": len(res.get("outdated") or []),
            "unverified": len(res.get("unverified") or []),
            "to_annotate": to_annotate,
            "applied_to_docx": False,   # 纪律：不回写
        }
        res["summary"] = summary
        md_path = _write_aux_md(
            ctx, "_国标引用核对.md",
            _render_standards(res, len(cites), to_annotate))
        res["markdown_path"] = md_path
        ctx.set("standards_cite", res)


# ════════════════════════════════════════════════════════════════════
# 4. 暗标残留自检（dark_audit）—— 只检测；sanitize 可选且默认关闭
# ════════════════════════════════════════════════════════════════════

def _company_names_from_ctx(ctx: StageContext) -> List[str]:
    """从知识库（user_context.company）取投标人企业名，供暗标自检比对。"""
    names: List[str] = []
    data = getattr(ctx, "data", None)
    uc = data.get("user_context") if isinstance(data, dict) else None
    if not isinstance(uc, dict):
        uc = _attr(getattr(ctx, "req", None), "user_context", None)
    if isinstance(uc, dict):
        comp = uc.get("company")
        if isinstance(comp, dict) and comp.get("name"):
            names.append(str(comp["name"]))
        elif isinstance(comp, str) and comp:
            names.append(comp)
        if uc.get("company_name"):
            names.append(str(uc["company_name"]))
    return names


def _render_dark_audit(res: Dict[str, Any]) -> str:
    s = res.get("summary") or {}
    hits = res.get("hits") or []
    # ── 检测范围必须披露（2026-09-23 独立验收发现 A）─────────────────
    # 只写"结论：干净"而不写"按几个实体名比对的"，读者无法区分
    # 「真的干净」与「实体名单为空导致的干净」—— 后者正是 BUG #1 能瞒过人的形态。
    # 所以名单为空时要**显式警告**，而不是给一个看起来一样的结论。
    _ec = [str(x) for x in (res.get("entities_checked") or [])]
    if _ec:
        _preview = "、".join(_ec[:3]) + ("…" if len(_ec) > 3 else "")
        _scope = f"- 检测范围：已按 **{len(_ec)}** 个实体名比对（{_preview}）"
    else:
        _scope = ("- 检测范围：⚠️ **未获得实体名单**（entities_checked 为空）—— 本次仅按公司全称正则扫描，"
                  "无「有限公司」字样的第三方单位名可能漏检，请人工复核。"
                  "（若本应为暗标项目，请确认解析结果里的 third_party_entities / 企业名是否取到）")

    lines = [
        "# 暗标残留自检（docx 级）",
        "",
        f"- 生成时间：{_now()}",
        _scope,
        f"- 结论：{'干净（未检出公司标识残留）' if res.get('clean') else '检出残留，须人工处理'}",
        f"- 命中 {s.get('total', 0)} 处 · 可读性：{'正常' if res.get('readable') else '失败'}",
    ]
    if res.get("error"):
        lines.append(f"- 读取错误：{res['error']}")
    by_loc = s.get("by_location") or {}
    if by_loc:
        lines.append("- 分布：" + "、".join(f"{k} {v} 处" for k, v in by_loc.items()))
    lines += ["", "## 残留清单（逐处定位，交人工确认）"]
    lines += _md_table(["位置", "字段/段落", "命中片段", "替换建议"],
                       [[h.get("where"), h.get("field"), h.get("text"), h.get("suggest")]
                        for h in hits])
    # 去重（独立验收发现 C）：`boundaries` 里常已含同义句，避免同一句连出两遍
    _boundaries = [str(b) for b in (res.get("boundaries") or [])]
    _dup = any(("只检测" in b or "交人工" in b) for b in _boundaries)
    lines.append("## 处置说明（纪律）")
    if not _dup:
        lines.append("- 本 Stage **只检测、只给建议**；正文 / 页眉页脚 / 目录 / 表格的删改一律交人工，绝不自动改写。")
    if res.get("auto_scrub"):
        lines.append(f"- 已按 auto_scrub 清理文档属性：{res.get('auto_scrub')}")
    else:
        lines.append("- 文档属性清理默认关闭（``auto_scrub=False``）；如需可另行开启。")
    for b in (res.get("boundaries") or []):
        lines.append(f"- {b}")
    return "\n".join(lines)


class DarkAuditStage(Stage):
    """暗标残留自检 → ``<主文档名>_暗标残留自检.md``。

    非阻断；**只检测**（``auto_scrub=False`` 默认不清理）。按既有约定，
    本 Stage 仅在 ``is_dark_bid=True`` 时执行（与 ``DarkLeakHardenStage`` 一致），
    避免对非暗标稿误报合法的投标人名称。
    """

    name = "dark_audit"
    blocking = False

    def __init__(self, auto_scrub: bool = False) -> None:
        # 可选：仅清理 docx 的 core_properties（正文一律不动）。默认关闭。
        self.auto_scrub = bool(auto_scrub)

    def should_run(self, ctx: StageContext) -> bool:
        return (_ctx_flag(ctx, "enable_dark_audit", True)
                and bool(_attr(getattr(ctx, "req", None), "is_dark_bid", False))
                and _has_docx(ctx))

    def run(self, ctx: StageContext) -> None:
        from .dark_audit import audit_dark_bid

        result_path = _result_path(ctx)
        third_party = _parse_result(ctx).get("third_party_entities") or []
        res = dict(audit_dark_bid(
            result_path,
            company_names=_company_names_from_ctx(ctx),
            third_party_entities=list(third_party),
        ) or {})

        if self.auto_scrub and res.get("readable"):
            try:
                from .dark_audit import scrub_core_properties
                res["auto_scrub"] = scrub_core_properties(result_path)
            except Exception as exc:  # noqa: BLE001
                res["auto_scrub"] = {"error": str(exc)}

        md_path = _write_aux_md(ctx, "_暗标残留自检.md", _render_dark_audit(res))
        res["markdown_path"] = md_path
        ctx.set("dark_audit", res)


# ════════════════════════════════════════════════════════════════════
# 5. 分包要求对照（package_split）—— 仅当识别到多包才产出
# ════════════════════════════════════════════════════════════════════

_REQ_LABELS = {
    "score_items": "评分项",
    "star_clauses": "星号/必须响应条款",
    "disqualify_clauses_structured": "结构化废标条款",
    "red_line_clauses": "废标红线",
    "qualification_reqs": "资格要求",
    "format_requirements": "形式要件",
    "mandatory_declarations": "强制声明",
    "key_params": "关键参数",
    "quantities": "工程量",
    "deadlines": "节点日期",
    "technical_chapters": "技术标章节",
}


def _package_rows(info: Dict[str, Any], parse_result: Dict[str, Any]):
    """各包「应响应要求」条目数 —— 走模块的 ``requirements_for_package``（含共有项）。"""
    from .package_split import requirements_for_package

    rows = []
    for p in info.get("packages") or []:
        idx = p.get("index")
        try:
            req = requirements_for_package(parse_result, idx) or {}
        except Exception:  # noqa: BLE001 — 取不到则该包计 0，不编数
            req = {}
        rows.append([p.get("name") or f"第{idx}包"]
                    + [len(req.get(k) or []) for k in _REQ_LABELS])
    return rows


def _render_packages(info: Dict[str, Any], parse_result: Dict[str, Any]) -> str:
    packages = info.get("packages") or []
    common = info.get("common") or {}
    lines = [
        "# 分包要求对照（一标多包）",
        "",
        f"- 生成时间：{_now()}",
        f"- 识别到 {len(packages)} 个包（来源：{info.get('source')}）",
    ]
    if info.get("note"):
        lines.append(f"- 说明：{info['note']}")
    lines += [
        "",
        "## 各包应响应要求条目数（该包特有项 + 共有项）",
    ]
    lines += _md_table(["包"] + list(_REQ_LABELS.values()),
                       _package_rows(info, parse_result))
    lines += ["## 公共要求（未带包标记，并入每个包）"]
    lines += _md_table(["要求类别", "条目数"],
                       [[label, len(common.get(key) or [])]
                        for key, label in _REQ_LABELS.items() if common.get(key)])
    lines += [
        "## 用法",
        "- 按包取该包的响应要求：``pipeline.package_split.requirements_for_package(parse_result, index)``"
        "（返回该包特有项 + 共有项）。",
        "- 单包 / 无包结构时本报告不产出（``has_packages=False`` 时行为与单包一致）。",
    ]
    return "\n".join(lines)


class PackageSplitStage(Stage):
    """分包要求对照 → ``<主文档名>_分包要求对照.md``（**仅当识别到多包才写**）。非阻断。

    调 ``package_split.detect_packages(parse_result)`` 识别包结构；若该入口缺失
    （模块被改写）则**如实报错**（Stage 记为 FAILED），绝不编造分包数据。
    """

    name = "package_split"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        return _ctx_flag(ctx, "enable_package_split", True) and _has_docx(ctx)

    def run(self, ctx: StageContext) -> None:
        from . import package_split as mod

        if not hasattr(mod, "detect_packages"):
            raise RuntimeError(
                "pipeline.package_split 未提供 detect_packages(parse_result) 入口"
                " → 无法分流，不编造分包数据（请确认该模块对外接口）。")

        pr = _parse_result(ctx)
        info = dict(mod.detect_packages(pr) or {})
        md_path = ""
        if info.get("has_packages"):
            md_path = _write_aux_md(ctx, "_分包要求对照.md", _render_packages(info, pr))
        info["markdown_path"] = md_path
        ctx.set("package_split", info)


# ════════════════════════════════════════════════════════════════════
# 6. 交付体检 HTML（html_report）—— 放主文档同级，汇总前面所有产物
# ════════════════════════════════════════════════════════════════════

# 产物清单来自**单一数据源**（pipeline/deliverable_registry.py）—— 见该模块
# docstring（U10）。形如 (标签, ctx 键, 取路径的属性名)；键已归一
# （dark_audit → dark_leak_harden）。**不要再在本文件维护第二份名单**。
_ARTIFACT_SOURCES: Sequence[Sequence[str]] = pro_artifact_sources()


def _path_of(value: Any, attr: str) -> Optional[str]:
    """从 ctx 取到的值里解析出 Markdown 路径。

    ``str`` 视为路径本身（如 ``kb_factcheck_report``）；``dict`` 取 ``attr``
    指定的属性（如 ``delivery`` 用 ``manifest_path``）。
    """
    if isinstance(value, str):
        return value.strip() or None
    if isinstance(value, dict):
        p = value.get(attr)
        return p if isinstance(p, str) and p.strip() else None
    return None


def _collect_artifacts(
        ctx: StageContext) -> Tuple[Dict[str, str], List[Tuple[str, str]]]:
    """按单一数据源的清单汇总各产物的 Markdown 文本。

    Returns:
        ``(artifacts, unembedded)``：``artifacts`` = ``{标签: Markdown 文本}``；
        ``unembedded`` = ``[(标签, 原因)]`` —— **如实列出本次未内嵌的产物**，
        不假装它们已被体检（见 U10）。
    """
    out: Dict[str, str] = {}
    unembedded: List[Tuple[str, str]] = []
    for name, key, attr in _ARTIFACT_SOURCES:
        rep = resolve_key(ctx.get, key)
        p = _path_of(rep, attr)
        text = None
        if p and os.path.exists(p):
            try:
                text = Path(p).read_text(encoding="utf-8")
            except Exception:  # noqa: BLE001
                text = None
        if text and text.strip():
            out[name] = text
        else:
            unembedded.append(
                (name,
                 f"本次运行未产出该产物（ctx 键 {key} 无值，或 markdown 文件未落盘）"))
    return out, unembedded


def _build_meta(ctx: StageContext) -> Dict[str, Any]:
    """组装 html_report 的 ``meta``；**取不到的字段一律不传（不编数字）**。"""
    req = getattr(ctx, "req", None)
    meta: Dict[str, Any] = {}
    name = _attr(req, "name", None)
    if not name and isinstance(getattr(ctx, "data", None), dict):
        name = ctx.data.get("name")
    if name:
        meta["项目名"] = name
    meta["生成时间"] = _now()
    ver = _engine_version()
    if ver:
        meta["引擎版本"] = ver
    # 目标页数：**优先级 权威页数对象 > ctx > req**。
    # `req.target_pages` 会被页数迭代放大（200 → 205），HTML 若照抄就会出现
    # "真实渲染 202 页（目标 205 页）"这种用户看不懂的数 —— 他要的是 200。
    # 权威对象里的 target 是用户原始目标，永远不会被迭代改写。
    target = None
    _truth = ctx.get("page_truth") if hasattr(ctx, "get") else None
    if isinstance(_truth, dict) and _truth.get("target_pages"):
        target = _truth["target_pages"]
    if not target and hasattr(ctx, "get"):
        target = ctx.get("target_pages")
    if not target:
        target = _attr(req, "target_pages", None)
    if target:
        meta["target_pages"] = target
    # 权威页数对象**整份**透出去：HTML 的页数卡片不再自己算一套达标口径，
    # 只读 `page_truth` 的 `acceptance_line / upper_line / meets_acceptance / status`
    # （2026-10-27：HTML 原来自带 ±10% 阈值，与交付判决的 [99%, 105%] 打架，
    #   同一份产物出现"HTML 绿灯 / 交付判决红灯"）。
    if isinstance(_truth, dict) and _truth:
        meta["page_truth"] = _truth

    # ── 提交判决（唯一 top-level verdict，2026-10-27）────────────────
    # 这里必须**算一次**并放进 meta：HTML 的结论栏原先把 `投标体检总览.md` 里的
    # 「技术标内容：可提交」当总判定，而那段只看页数/占位符/附表表头，
    # 完全不读偏离表（22 条红线）与一致性校验（9 处真缺失）——
    # 于是同一份产物出现「偏离表：禁止提交 / HTML：可提交」。
    # `build_final_readiness()` 取所有硬门禁的最严结果，四处报告共用这一个值。
    try:
        from .final_readiness import build_final_readiness

        _fr = build_final_readiness(ctx)
        ctx.set("final_readiness", _fr)
        meta["总判定"] = _fr["verdict"]
        meta["final_readiness"] = _fr
    except Exception as _exc:  # noqa: BLE001 — 判决失败不阻断渲染
        logging.getLogger(__name__).warning("FinalReadiness 计算失败：%s", _exc)
    # 真实渲染页数：由 `RealPageCountStage`（pipeline/stages.py，**两版都跑**）在
    # 生成收尾时用 Word COM 实测并写入 ctx。这里把它取出来放进 meta，供 HTML 报告渲染。
    # ⚠️ 2026-09-23 更正：本行原注释写「管线内通常拿不到（Word 实测在管线之外）」，
    #    该说法**已不成立**——管线内现在会真去实测；取不到通常只是本机没装 Word/pywin32。
    rendered = None
    for key in ("rendered_pages", "real_pages", "physical_pages", "page_count"):
        v = ctx.get(key)
        if v not in (None, ""):
            rendered = v
            break
    if rendered not in (None, ""):
        meta["rendered_pages"] = rendered
    # 同时把「来源」与「取不到的原因」透出去：HTML 报告要靠它如实说明
    # 「未提供」到底是为什么（没装 pywin32 / Word，还是 COM 调用失败），
    # 而不是笼统地说一句"来源缺失"。取到真实值时它也会显示来源=word_com。
    src = ctx.get("pages_source")
    why = ctx.get("pages_source_reason")
    if src not in (None, ""):
        meta["pages_source"] = src
    if why not in (None, ""):
        meta["pages_source_reason"] = why
    return meta


class HtmlReportStage(Stage):
    """单文件 HTML 交付体检报告 → ``<主文档名>_交付体检报告.html``（主文档同级）。非阻断。"""

    name = "html_report"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        return _ctx_flag(ctx, "enable_html_report", True) and _has_docx(ctx)

    def run(self, ctx: StageContext) -> None:
        from .html_report import render_html_report

        result_path = _result_path(ctx)
        artifacts, unembedded = _collect_artifacts(ctx)
        if unembedded:
            # 保留键 unembedded：让 HTML 如实标注「哪些产物没内嵌、为什么」，
            # 绝不假装它们已被体检（U10：HTML 自称「交付体检报告」，不能让读者
            # 误以为全部交付物都体检过了）。
            artifacts["unembedded"] = [{"label": n, "reason": r}
                                       for n, r in unembedded]
        meta = _build_meta(ctx)
        if meta:
            artifacts["meta"] = meta
        ocr = ctx.get("ocr_report")
        if not ocr:
            ocr = _parse_result(ctx).get("ocr_report")
        if ocr:
            artifacts["ocr"] = ocr

        out_path = Path(result_path).with_name(Path(result_path).stem + _HTML_SUFFIX)
        html_path = render_html_report(artifacts, str(out_path))
        report = {
            "generated_at": _now(),
            "html_path": html_path,
            "sections": [k for k in artifacts if k not in ("meta", "ocr", "unembedded")],
            "summary": {"sections": len(artifacts)
                        - (1 if "meta" in artifacts else 0)
                        - (1 if "ocr" in artifacts else 0)
                        - (1 if "unembedded" in artifacts else 0)},
        }
        ctx.set("html_report", report)


# ════════════════════════════════════════════════════════════════════
# 7. 注册入口
# ════════════════════════════════════════════════════════════════════

def append_pro_stages(orchestrator: PipelineOrchestrator, req: Any = None) -> None:
    """按 ``req`` 里的 ``enable_xxx`` 开关注册交付物 Stage（全部非阻断）。

    注册顺序有讲究：**先产出各分项报告，最后再渲染 HTML**（HTML 汇总前面的产物）。

    开关（缺失即默认 True；显式 False 则不注册）：
        enable_html_report / enable_pre_submit_review / enable_redline_checklist /
        enable_standards_cite / enable_dark_audit / enable_package_split
    """
    if _req_flag(req, "enable_pre_submit_review", True):
        orchestrator.register(PreSubmitReviewStage())
    if _req_flag(req, "enable_redline_checklist", True):
        orchestrator.register(RedlineChecklistStage())
    if _req_flag(req, "enable_standards_cite", True):
        orchestrator.register(StandardsCiteStage())
    if _req_flag(req, "enable_dark_audit", True):
        orchestrator.register(DarkAuditStage())
    if _req_flag(req, "enable_package_split", True):
        orchestrator.register(PackageSplitStage())
    # 最后注册：HTML 需要前面各 stage 的 markdown_path
    if _req_flag(req, "enable_html_report", True):
        orchestrator.register(HtmlReportStage())
    # 路径策略统一由 output_paths.aux_path 控制（emit_auxiliary=False 时各 Stage 仍执行、
    # 结果仍进 ctx，只是不落盘），此处无需再判断。
