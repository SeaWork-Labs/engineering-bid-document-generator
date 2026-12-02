# -*- coding: utf-8 -*-
"""薄包装 Stage：把现有业务能力登记为管道单元。

每个 Stage 仅做「读取 ctx → 调用真实业务函数（延迟导入）→ 写回 ctx」这一层包装，
不改动任何业务逻辑。业务函数签名严格对照真实 Skill 源（v9.2.1 已移除 appendix_lockfill）的实际调用。

ADR-005 影响：企业画像相关能力已删除，故：
- 不登记「企业资质业绩响应表」Stage；
- 可行性评估的 enterprise_info 改为 req.user_context（不再取 enterprise_profile）；
- 评分闭环补强调用时 enterprise_profile 传 None。
"""
from __future__ import annotations

import logging
import os
from typing import Any

from .context import StageContext, StageStatus
from .stage import Stage
from .registry import register_stage

_log = logging.getLogger(__name__)


def _attr(req: Any, name: str, default: Any = None) -> Any:
    """安全读取请求字段（兼容 BidRequest 与 dict 入参）。"""
    if isinstance(req, dict):
        return req.get(name, default)
    return getattr(req, name, default)


@register_stage("tender_parse")
class TenderParseStage(Stage):
    """招标文件解析（对应 main.py 的 parse_tender 分支）。非阻断。"""

    name = "tender_parse"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        req = ctx.req
        if _attr(req, "tender_file") and not _attr(req, "parse_result"):
            return ctx.get("parse_result") is None
        return False

    def run(self, ctx: StageContext) -> None:
        from bid_core.parser import parse_tender

        req = ctx.req
        parsed = parse_tender(_attr(req, "tender_file"), bid_type=_attr(req, "bid_type"),
                              llm_client=ctx.llm_client,
                              enable_llm_parse=_attr(req, "enable_llm_parse", False))
        if parsed.get("score_items") or parsed.get("star_clauses") or \
           parsed.get("qualification_reqs") or parsed.get("red_line_clauses"):
            req.parse_result = parsed  # type: ignore[attr-defined]
            ctx.set("parse_result", parsed)
            ctx.data["parse_result"] = parsed
        else:
            # 与原逻辑一致：解析不出有效条款则忽略
            pass


@register_stage("feasibility")
class FeasibilityStage(Stage):
    """投标可行性预评估（assess_bid_feasibility）。非阻断。"""

    name = "feasibility"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        req = ctx.req
        return bool(_attr(req, "enable_feasibility")) and (
            ctx.get("parse_result") is not None or _attr(req, "parse_result") is not None
        )

    def run(self, ctx: StageContext) -> None:
        from bid_feasibility import assess_bid_feasibility

        parse_result = ctx.get("parse_result") or _attr(ctx.req, "parse_result")
        # ADR-005: 企业画像删除后，资质匹配信息回退为通用 user_context
        feas_info = _attr(ctx.req, "user_context") or {}
        feas = assess_bid_feasibility(parse_result, enterprise_info=feas_info)
        ctx.set("feasibility_report", feas.to_dict())


@register_stage("generation")
class GenerationStage(Stage):
    """核心生成（generate_bid / generate_bid_with_hooks）。阻断性——生成失败即整体失败。"""

    name = "generation"
    blocking = True

    def should_run(self, ctx: StageContext) -> bool:
        # 单章节模式由入口函数提前返回，不进入此 Stage
        return not (_attr(ctx.req, "chapter_only") and _attr(ctx.req, "chapter_title"))

    def run(self, ctx: StageContext) -> None:
        from bid_generator import generate_bid, generate_bid_with_hooks

        req = ctx.req
        # 转发大标书填充预算（CLI 设置；BidRequest.model_dump 会丢弃 extra 字段，
        # 故在此显式灌入 project_info，生成器按 per_chapter/global/para_per_page 读取）
        for _key in ("per_chapter_fill_cap", "global_fill_cap",
                     "fill_para_per_page", "llm_fill_call_budget"):
            _val = _attr(req, _key, None)
            if _val is not None:
                ctx.data[_key] = _val

        parse_result = ctx.get("parse_result") or _attr(req, "parse_result")

        target_pages = _attr(req, "target_pages", 120)
        detail_level = _attr(req, "detail_level")
        output_path = _attr(req, "output_path") or f"技术标书_{_attr(req, 'name')}.docx"
        user_context = _attr(req, "user_context")
        is_dark_bid = _attr(req, "is_dark_bid", False)
        dark_bid_filter_words = _attr(req, "dark_bid_filter_words")
        reference_file = _attr(req, "reference_file")
        enable_risk_grading = _attr(req, "enable_risk_grading", False)
        enable_mock_review = _attr(req, "enable_mock_review", False)
        enable_knowledge_base = _attr(req, "enable_knowledge_base", False)
        knowledge_base_path = _attr(req, "knowledge_base_path")
        enable_deai = _attr(req, "enable_deai", True)
        enable_format = _attr(req, "enable_format", True)
        enable_deviation_table = _attr(req, "enable_deviation_table", False)
        heading_font = _attr(req, "heading_font", "黑体")
        body_font = _attr(req, "body_font", "仿宋")
        randomize = _attr(req, "randomize", False)

        if _attr(req, "enable_hooks", False):
            res = generate_bid_with_hooks(
                project_info=ctx.data,
                target_pages=target_pages,
                output_path=output_path,
                parse_result=parse_result,
                user_context=user_context,
                detail_level=detail_level,
                randomize=randomize,
                is_dark_bid=is_dark_bid,
                dark_bid_filter_words=dark_bid_filter_words,
                add_cover=_attr(req, "add_cover", True),
                add_toc=_attr(req, "add_toc", True),
                add_page_numbers=_attr(req, "add_page_numbers", True),
                enable_deai=enable_deai,
                enable_format=enable_format,
                enable_deviation_table=enable_deviation_table,
                reference_file=reference_file,
                enable_risk_grading=enable_risk_grading,
                enable_mock_review=enable_mock_review,
                enable_knowledge_base=enable_knowledge_base,
                knowledge_base_path=knowledge_base_path,
                heading_font=heading_font,
                body_font=body_font,
                llm_client=ctx.llm_client,
            )
            result_path = res.get("doc_path", output_path)
            hooks_result = res.get("hooks", {})
        else:
            result_path = generate_bid(
                project_info=ctx.data,
                target_pages=target_pages,
                output_path=output_path,
                parse_result=parse_result,
                detail_level=detail_level,
                user_context=user_context,
                bid_type=_attr(req, "bid_type"),
                randomize=randomize,
                is_dark_bid=is_dark_bid,
                dark_bid_filter_words=dark_bid_filter_words,
                add_cover=_attr(req, "add_cover", True),
                add_toc=_attr(req, "add_toc", True),
                add_page_numbers=_attr(req, "add_page_numbers", True),
                enable_deviation_table=enable_deviation_table,
                reference_file=reference_file,
                enable_risk_grading=enable_risk_grading,
                enable_mock_review=enable_mock_review,
                enable_knowledge_base=enable_knowledge_base,
                knowledge_base_path=knowledge_base_path,
                heading_font=heading_font,
                body_font=body_font,
                llm_client=ctx.llm_client,
                # ADR-005: 不再传 enterprise_profile
            )
            hooks_result = None

        ctx.set("result_path", result_path)
        ctx.set("hooks_result", hooks_result)
        # D1-③：透传评审自检结论供 SummaryStage 与规则闸门交叉呈现
        # 仅在此处 pop 一次（hooks 分支与 else 分支共用 result_path，避免二次 pop 清空）
        try:
            from bid_generator import pop_evaluation_result
            ctx.set("evaluator_check", pop_evaluation_result(result_path))
        except Exception:  # noqa: BLE001
            pass


@register_stage("dedup")
class DedupStage(Stage):
    """跨文档防串标查重（check_duplicates）。非阻断。"""

    name = "dedup"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        result_path = ctx.get("result_path")
        return bool(_attr(ctx.req, "previous_bids")) and bool(result_path) and os.path.exists(result_path)

    def run(self, ctx: StageContext) -> None:
        from bid_generator import check_duplicates

        result_path = ctx.get("result_path")
        report = check_duplicates([result_path] + list(_attr(ctx.req, "previous_bids")), mode="标书")
        ctx.set("cross_doc_similarity", report.get("overall_max_similarity"))
        ctx.set("cross_doc_risk", report.get("risk_level"))


@register_stage("risk_library")
class RiskLibraryStage(Stage):
    """废标风险库核验（check_risk_library）。非阻断。"""

    name = "risk_library"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        result_path = ctx.get("result_path")
        return bool(_attr(ctx.req, "enable_risk_grading")) and bool(result_path) and os.path.exists(result_path)

    def run(self, ctx: StageContext) -> None:
        from checker.risk_library import check_risk_library, _extract_doc_text

        result_path = ctx.get("result_path")
        parse_result = ctx.get("parse_result") or _attr(ctx.req, "parse_result")
        doc_text = _extract_doc_text(result_path)
        ctx.set("risk_library_findings", check_risk_library(parse_result, doc_text))


@register_stage("scoring_reinforce")
class ScoringReinforceStage(Stage):
    """评分响应闭环补强（run_scoring_reinforcement）。非阻断。"""

    name = "scoring_reinforce"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        result_path = ctx.get("result_path")
        return (
            bool(_attr(ctx.req, "enable_scoring_reinforce"))
            and (ctx.get("parse_result") or _attr(ctx.req, "parse_result")) is not None
            and bool(result_path)
            and os.path.exists(result_path)
        )

    def run(self, ctx: StageContext) -> None:
        from scoring_reinforce import run_scoring_reinforcement

        parse_result = ctx.get("parse_result") or _attr(ctx.req, "parse_result")
        result_path = ctx.get("result_path")
        # ADR-005: enterprise_profile 已删除，不再传该参数
        ctx.set("scoring_reinforcement", run_scoring_reinforcement(parse_result, result_path))


# ── 真实渲染页数（Word COM 实测）────────────────────────────────────
# 归属：``page_metrics``（仓库根，**随发布包分发**，任何安装都有）。
# ⚠️ 刻意**不**引用 ``tools/pdca_metrics.py`` 的 ``real_pages()``：``tools/`` 在
#    ``scripts/package_skill.py`` 的 ``EXCLUDE_DIRS`` 里，不随发布包分发，
#    管线里 import 它会在发布包内直接 ImportError。


def _load_real_page_count_with_reason():
    """加载 ``page_metrics.real_page_count_with_reason``；不可用返回 None（不抛）。"""
    try:
        from page_metrics import real_page_count_with_reason
        return real_page_count_with_reason
    except ImportError:
        pass
    try:
        import sys as _sys
        from pathlib import Path as _Path

        _root = str(_Path(__file__).resolve().parents[1])
        if _root not in _sys.path:
            _sys.path.insert(0, _root)
        from page_metrics import real_page_count_with_reason as _fn
        return _fn
    except Exception:  # noqa: BLE001 — 拿不到即降级，绝不阻断生成
        return None


@register_stage("real_page_count")
class RealPageCountStage(Stage):
    """真实渲染页数（Word COM 实测）→ ``ctx['rendered_pages']``。非阻断。

    为什么必须在这里数页（而不是 CLI 收尾再数）：
        「真实渲染页数」是 HTML 交付体检报告的一格，数据源是
        ``artifacts['meta']['rendered_pages']``（见 ``pipeline/pro_stages.py:_build_meta``），
        而 HTML 报告在**管线内**渲染（``HtmlReportStage``）—— CLI 收尾再取页数，
        报告早已落盘，来不及。故必须在管线内、HTML 之前写进 ctx。
    为什么必须排在最后：
        主 docx 在 format_hardening / content_densify / shell_kit / dark_harden 等
        Stage 里还会被改写，页数随之变化 → 必须在它们**全部改写落盘之后**才数页。
        注册点选在 ``pipeline/entry.py`` 的 ``append_summary`` 之后、交付物 Stage 之前。

    诚实降级：
        取不到 → 只记 ``pages_source='unavailable'`` 与原因，**不写** ``rendered_pages``，
        更不用估算值（``estimate_doc_pages``）顶替 —— 真实值与估算值必须分开呈现。
    """

    name = "real_page_count"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        if not _attr(ctx.req, "enable_real_page_count", True):
            return False
        result_path = ctx.get("result_path")
        return bool(result_path) and os.path.exists(result_path)

    def run(self, ctx: StageContext) -> None:
        target = _attr(ctx.req, "target_pages", None)

        # ══════════════════════════════════════════════════════════════════
        # v11.1 收口：**优先复用 PageTruthStage 产出的权威页数**，这里不重复测。
        #
        # 背景：本 Stage 排在 registry 的 9 个 Stage 之后（`entry.py` 里 append），
        # 如果它自己再测一遍，就会把 `PageTruthStage` 写进 ctx 的权威值**覆盖掉**——
        # 实测踩到：权威 59 页被这里有测成 49 页，HTML 报告于是写"49 页未达标"，
        # 而 `_页数实测.json` 写 59 PASS，同一份产物两个结论。
        #
        # 另外 `target_pages` 必须取**用户原始目标**：迭代会把 `req.target_pages`
        # 放大（60→76、200→205），HTML 若照抄就会出现"目标 205 页"这种用户看不懂的数。
        # ══════════════════════════════════════════════════════════════════
        truth = ctx.get("page_truth")
        if truth and truth.get("measured"):
            ctx.set("target_pages", truth.get("target_pages") or target)
            ctx.set("rendered_pages", truth.get("primary_pages"))
            ctx.set("pages_source", "dual_engine_final")
            ctx.set("pages_source_reason", truth.get("reason") or "")
            _log.info(
                "真实渲染页数（复用权威值）：Word %s / WPS %s（目标 %s，%s）",
                truth.get("word_pages"), truth.get("wps_pages"),
                truth.get("target_pages"), truth.get("status"),
            )
            return

        # 兜底：PageTruthStage 没跑成时才自己测（旧路径，保留兼容）
        if target:
            ctx.set("target_pages", target)

        fn = _load_real_page_count_with_reason()
        if fn is None:
            ctx.set("pages_source", "unavailable")
            ctx.set("pages_source_reason", "page_metrics 模块不可用")
            return

        n, reason = fn(ctx.get("result_path"))
        if n is not None:
            ctx.set("rendered_pages", n)
            ctx.set("pages_source", "word_com")
            _log.info("真实渲染页数（Word 实测）= %s 页（目标 %s）", n, target)
        else:
            ctx.set("pages_source", "unavailable")
            ctx.set("pages_source_reason", reason)
            _log.info("真实渲染页数未取到（来源缺失，如实标注，不用估算值顶替）：%s", reason)


def append_real_page_count(orchestrator) -> None:
    """注册真实渲染页数 Stage（非阻断）。"""
    orchestrator.register(RealPageCountStage())


# ---------------------------------------------------------------------------
# ADR-005 已删除的能力（不再登记为 Stage）：
#   - 企业资质业绩库加载（enterprise_profile.load_profile）
#   - 资质业绩响应表生成与注入（enterprise_profile.build_response_table / inject_section）
#   - 技术标附表锁格式配置（appendix_lockfill）：真实 Skill 源未包含该模块
# 原 main.py 通过 enterprise_profile 联动 feasibility / 生成 / 响应表 / 评分补强
# 四处，现已分别回退为「通用模板 / 规则引擎」实现，无需独立 Stage。
# ---------------------------------------------------------------------------
