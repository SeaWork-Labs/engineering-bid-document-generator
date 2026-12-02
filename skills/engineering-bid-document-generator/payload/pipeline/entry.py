# -*- coding: utf-8 -*-
"""管线入口：generate_bid_document_pipeline。

这是 main.generate_bid_document 的「编排版」等价实现，作为**新增代码**存在，
不覆盖原 main.py 中的函数。两者返回结构一致，便于 A/B 对照、跑通旧 409 测试后
再决定是否把 main.generate_bid_document 切换到本管线。

ADR-005 处理：企业画像相关字段（enterprise_profile_loaded / qualification_response_table）
在默认路径下本就为 False / None，这里直接固定为该值，删除对 enterprise_profile 的依赖。
"""
from __future__ import annotations

import json
import logging
import os
import time
from pathlib import Path
from typing import Any, Dict, Union

from .context import StageContext
from .orchestrator import PipelineOrchestrator
from .registry import build_default_pipeline
from .stage import Stage

_log = logging.getLogger(__name__)


def _sha256_file(path: str) -> str:
    """分块计算文件 sha256（大文件不整份读进内存）。"""
    import hashlib

    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _sanitize_docx_metadata(path: str) -> None:
    """清除文档属性 —— 薄封装，实现在 `pipeline/docx_meta.py`。

    ⚠️ **禁止用 `Document(path).save(path)` 重存整份文档**（2026-10-27 事故）：
    那会把整个 package 重新序列化，改变 sha256 / 体积。只要它跑在页数实测之后，
    就会出现「报告 59 页 PASS、磁盘 49 页」。实测踩到正是这一条。

    现在只做 zip 级最小改写，并且**必须排在页数实测之前**
    （由 `PageTruthStage` 统一调度：加固 → 清洗 → 测页数）。
    """
    try:
        from .docx_meta import sanitize_docx_metadata

        sanitize_docx_metadata(path)
    except Exception as e:  # noqa: BLE001
        _log.warning("文档元数据清洗跳过（不影响生成）: %s", e)


class DocxSanitizeStage(Stage):
    """管线内元数据清洗 Stage：在生成后尽早清除 python-docx 默认 author 等工具痕迹，

    使下游 Stage（如 T5 三维查重）读到的文档已是干净状态，报告口径一致。
    """

    name = "docx_sanitize"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        return bool(ctx.get("result_path"))

    def run(self, ctx: StageContext) -> None:
        _sanitize_docx_metadata(ctx.get("result_path"))
        _force_all_black(ctx.get("result_path"))
        _force_all_left(ctx.get("result_path"))


def _force_all_black(path) -> None:
    """ADR-009：全局置黑——遍历所有段落/表格 run，强制 font.color=黑。

    消除源 PDF 彩色 run、偏差表红绿、Word 默认 Heading 2/3 蓝色样式继承等
    彩色残留，统一为黑色。对尚未显式设色的 run 同样置黑，避免样式级颜色泄漏。
    """
    if not path or not os.path.exists(path):
        return
    try:
        from docx import Document
        from docx.shared import RGBColor

        doc = Document(path)
        black = RGBColor(0, 0, 0)
        for p in doc.paragraphs:
            for r in p.runs:
                r.font.color.rgb = black
        for t in doc.tables:
            for row in t.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        for r in p.runs:
                            r.font.color.rgb = black
        doc.save(path)
    except Exception as e:  # noqa: BLE001
        _log.warning("全局置黑跳过（不影响生成）: %s", e)


def _force_all_left(path) -> None:
    """v7.41: 全局强制左对齐——遍历所有段落与表格单元格段落，

    把 alignment 显式设为 LEFT，避免继承 Word 模板或样式里的两端对齐/分散对齐，
    造成中文字符间距异常（尤其是短标题行被拉散）。
    """
    if not path or not os.path.exists(path):
        return
    try:
        from docx import Document
        from docx.enum.text import WD_ALIGN_PARAGRAPH

        doc = Document(path)
        for p in doc.paragraphs:
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for t in doc.tables:
            for row in t.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        doc.save(path)
    except Exception as e:  # noqa: BLE001
        _log.warning("全局强制左对齐跳过（不影响生成）: %s", e)


def append_docx_sanitize(orchestrator: PipelineOrchestrator) -> None:
    orchestrator.register(DocxSanitizeStage())


def generate_bid_document_pipeline(args: Union[Dict[str, Any], Any],
                                    llm_client_override: Any = None) -> Dict[str, Any]:
    """生成工程标书（编排版）。

    Args:
        args: 项目信息字典或 BidRequest 模型实例（同 main.generate_bid_document）。
        llm_client_override: 可选，注入自定义 LLM 客户端（如零配置 Agent 执笔模式的
            回放/探针客户端），替代 load_llm_config() 的凭据探测结果。None 时走默认探测。

    Returns:
        与 main.generate_bid_document 相同结构的字典。
    """
    try:
        # ---- 归一化请求（同 main.py）----
        from bid_core.models import BidRequest, dict_to_request, request_to_dict

        if isinstance(args, dict):
            req = dict_to_request(args)
        else:
            req = args
        data = request_to_dict(req)

        # 大标书填充预算转发：BidRequest（含 dataclass 降级路径）会丢弃 extra 字段，
        # 在此显式从原始 args 取出并灌入 ctx.data，生成器按 project_info 键读取。
        for _key in ("per_chapter_fill_cap", "global_fill_cap",
                     "fill_para_per_page", "llm_fill_call_budget"):
            _val = args.get(_key) if isinstance(args, dict) else getattr(args, _key, None)
            if _val is not None:
                data[_key] = _val

        # ---- LLM 客户端（同 main.py，未配置则 None）----
        # 零配置 Agent 执笔模式：外部注入回放/探针客户端时，跳过凭据探测与脱敏装配。
        if llm_client_override is not None:
            llm_client = llm_client_override
        else:
            from bid_core.llm_client import load_llm_config, requires_egress_mask

            llm_client = load_llm_config()

            # ---- T2 双选项隐私：出网前挂载实体脱敏 Masker（与 main.py 一致）----
            # 判定依据是**实际端点是否出网**（requires_egress_mask），不是 backend 字段：
            # 「backend=local + 云端 base_url」是合法组合（出厂配置 + 宿主机凭据自动路由），
            # 按 backend 判断会漏装 Masker，导致 mask=True 却静默不脱敏。
            if llm_client is not None and requires_egress_mask(llm_client):
                try:
                    from llm_mask import build_masker_from_request
                    llm_client.masker = build_masker_from_request(req)
                except Exception as exc:  # noqa: BLE001
                    _log.warning("脱敏 Masker 装配失败，已回退模板生成: %s", exc)
                    llm_client = None
                else:
                    if llm_client.masker is None or not getattr(llm_client.masker, "entity_count", 0):
                        # 未能抽取到任何待脱敏实体：出网即等于明文外发，拒绝。
                        _log.warning("出网端点但未能构造有效脱敏实体，已回退模板生成"
                                     "（避免未脱敏数据外发）。")
                        llm_client = None
        # 请求级开关：enable_llm=False 时关闭 LLM 扩写（纯本地模板）
        if getattr(req, "enable_llm", True) is False:
            _log.info("按请求关闭 LLM 扩写（enable_llm=False），回退本地模板")
            llm_client = None

        target_pages = getattr(req, "target_pages", 120)
        detail_level = getattr(req, "detail_level", None)

        # ---- 单章节模式：提前返回（与原逻辑一致）----
        if getattr(req, "chapter_only", False) and getattr(req, "chapter_title", None):
            from bid_core.chapter_generator import generate_single_chapter

            single_req = data.copy()
            single_req["chapter_title"] = req.chapter_title
            single_req["detail_level"] = detail_level or 3
            single_req["parse_result"] = getattr(req, "parse_result", None)
            single_req["user_context"] = getattr(req, "user_context", None)
            single_req["bid_type"] = getattr(req, "bid_type", None)
            single_req["output_path"] = getattr(req, "output_path", None)
            single_req["llm_client"] = llm_client
            _log.info("单章节生成模式: %s", req.chapter_title)
            return generate_single_chapter(single_req)

        # ---- 装配并执行管线 ----
        ctx = StageContext(req=req, data=data, llm_client=llm_client)

        # 报告类 Stage（评分项命中矩阵 / 废标风险自检）以 ctx["parse_result"] 为准。
        # CLI 与 Agent 回放都把 parse_result 挂在 req 上 → TenderParseStage 的
        # should_run 因此跳过，ctx 里一直是空的，下游全靠 `_attr(req, ...)` 兜底。
        # 这里显式落地一次，保证「暗标主路径」与「直接解析路径」取数口径一致，
        # 也让新增报告 Stage 不必再各自实现一遍 req 兜底。
        if ctx.get("parse_result") is None and getattr(req, "parse_result", None):
            ctx.set("parse_result", getattr(req, "parse_result"))

        # ---- 资产与知识支撑层注入（assets 包；失败不阻断生成）----
        try:
            from assets.feeder import AssetFeeder

            # entry.py 位于 pipeline/ 下，parents[1] 即 Skill 仓库根（约定资产文件所在处）
            _skill_root = str(Path(__file__).resolve().parents[1])
            injected = AssetFeeder(base_dir=_skill_root).feed(ctx)
            if injected:
                _log.info("资产注入完成: %s", list(injected))
        except Exception as e:  # noqa: BLE001
            _log.warning("资产注入跳过（不影响生成）: %s", e)

        orchestrator: PipelineOrchestrator = build_default_pipeline()

        # ---- PDCA-Act 交付物 Stage（opt-in，默认启用高风险价交付物）----
        try:
            if getattr(req, "enable_risk_report", True):
                from .report_stages import append_risk_report
                append_risk_report(orchestrator)
            if getattr(req, "enable_scoring_matrix", True):
                from .report_stages import append_scoring_matrix
                append_scoring_matrix(orchestrator)
            if getattr(req, "enable_qualification", True):
                from .report_stages import append_qualification
                append_qualification(orchestrator)
            if getattr(req, "enable_requirement_closure", False):
                from .report_stages import append_requirement_closure
                append_requirement_closure(orchestrator)
            # ADR-009：专项补全（C22）默认关闭——其"评分可能沾边"的兜底章节会膨胀页数
            # 且未挂次级标题直接灌入正文，造成 200→525 页与无标题长尾。章节严格由招标文件评分项决定。
            if getattr(req, "enable_special_scheme", False):
                from .report_stages import append_special_scheme
                append_special_scheme(orchestrator)
            if getattr(req, "enable_reference_driven", True):
                from .report_stages import append_reference_driven
                append_reference_driven(orchestrator)
            if getattr(req, "enable_shell_kit", True):
                from .report_stages import append_shell_kit
                append_shell_kit(orchestrator)
            if getattr(req, "enable_doc_format", True):
                from .report_stages import append_doc_format
                append_doc_format(orchestrator)
            if getattr(req, "enable_national_standard", True):
                from .report_stages import append_national_standard
                append_national_standard(orchestrator)
            # ⚠️ `append_delivery`（交付清单/PDF）**不在这里**（2026-10-27 修正）。
            # 它要登记源文件 SHA256，必须排在 `PageTruthStage` **之后**，
            # 否则读到的是中间态哈希（实测：清单 8d616c0a / 磁盘 7e3eb249）。
            # 现移到页数真源之后注册。
            if getattr(req, "enable_schedule_chart", True):
                from .schedule_stage import append_schedule_chart
                append_schedule_chart(orchestrator)
            # T6：工程图表/图纸生成（甘特图 PNG + SVG 模板 + Mermaid），默认开启
            if getattr(req, "enable_charts", True):
                from .chart_stage import append_charts
                append_charts(orchestrator)
            # T2：LLM 核心桥接（仅启用且配置本地 LLM 时生效）
            if getattr(req, "enable_llm_core", False) and llm_client:
                from .tech_opt import append_llm_core
                append_llm_core(orchestrator)
            if getattr(req, "enable_consistency", True):
                from .report_stages import append_consistency
                append_consistency(orchestrator)
            # 元数据清洗：生成后尽早执行（默认开启），使下游 Stage（含 T5 三维查重）读到干净文档
            if getattr(req, "enable_docx_sanitize", True):
                append_docx_sanitize(orchestrator)
            # T8 段落粒度归并（默认开启、非阻断）：**必须在 format_hardening 之前**，
            # 这样硬化会对合并后的段落统一设行距/缩进。
            # ⚠️ 注意：该逻辑原先挂在 assembler.assemble_with_generator()，
            # 而该函数全项目无调用点（死代码）→ 归并从未生效。现改为正式 Stage。
            if getattr(req, "enable_content_densify", True):
                from .content_densify import append_content_densify
                append_content_densify(orchestrator)
            # 格式硬化：统一字体字号/页面/页码/目录域（默认开启）
            if getattr(req, "enable_format_hardening", True):
                from .format_hardening import append_format_hardening
                append_format_hardening(orchestrator)
            # v7.41: 生成后质量闸门（默认开启、阻断）：检查正文是否仍含评审标准/加分项/扣分点等禁用内容
            if getattr(req, "enable_docx_quality_gate", True):
                from .quality_gate_stage import append_docx_quality_gate
                append_docx_quality_gate(orchestrator)
            # T5：三维查重（文本/结构/元数据 + 图像层可选），默认开启，非阻断
            if getattr(req, "enable_dedup3d", True):
                from .dedup3d_stage import append_dedup3d
                append_dedup3d(orchestrator)
            # T7：知识库 RAG + 零幻觉事实核查（门槛 5：进默认路径，显式 False 可关闭）
            if getattr(req, "enable_kb_rag", True):
                from .kb_stage import append_kb_factcheck
                append_kb_factcheck(orchestrator)
            if getattr(req, "enable_dark_harden", True) and getattr(req, "is_dark_bid", False):
                from .report_stages import append_dark_leak_harden
                append_dark_leak_harden(orchestrator)

            # ══════════════════════════════════════════════════════════════
            # 页数单一真源 —— **必须挂在这里**（2026-10-27 修正）
            #
            # 为什么不在 `registry.build_default_pipeline()` 里：
            #   那 8 个 Stage 跑完**远不是终点**，后面这一批 report/pro Stage
            #   （requirement_closure / reference_driven / shell_kit / doc_format /
            #    national_standard / dark_leak_harden）**每一个都会 doc.save()**。
            #   把真源钉在 registry 里 → 它必然跑在它们之前 → 测的是半成品。
            #   实测代价：报告写 59 页 PASS（sha 26d976ec / 66888 B），
            #   磁盘交付 49 页（sha e0bce9f3 / 68752 B），差 10 页；
            #   200 档更狠：报告 198 → 实际 143。
            #
            # 为什么在 `append_summary` 之前：
            #   summary 会生成 `artifacts['meta']`（HTML 报告的目标页数取自这里），
            #   它只读不改 docx，排在真源之后才能拿到正确的 target。
            # ══════════════════════════════════════════════════════════════
            # ⚠️ `StarResponseStage` **不在这里注册**（2026-10-27 二次修正）。
            # 它已在 `registry.build_default_pipeline()` 里、排在 `DeviationTableStage`
            # 之前 —— 偏离表靠正文检索判"是否响应"，响应必须先写进正文。
            # 之前两处都注册，导致成稿出现**两份**「对招标文件实质性条款的响应」章节
            # （实测 v6_60：响应章节 = 2）。**同一个 Stage 只允许注册一次。**

            from .page_truth_stage import PageTruthStage

            orchestrator.register(PageTruthStage())

            # 交付清单 / PDF —— **必须排在 PageTruth 之后**：清单要登记最终文件的
            # SHA256，排在真源之前会读到中间态（实测三套哈希打架）。
            if getattr(req, "enable_delivery", True):
                from .delivery_stage import append_delivery

                append_delivery(orchestrator)

            # 交付前检查必须排在**页数真源之后** —— 它要报"页数（COM 实测）"，
            # 排在真源之前只能读到半成品（实测报 79 页 / 290 页，最终是 61 / 199）。
            from .delivery_check_stage import DeliveryCheckStage

            orchestrator.register(DeliveryCheckStage())

            if getattr(req, "enable_summary", True):
                from .report_stages import append_summary
                append_summary(orchestrator)
            # 真实渲染页数（Word COM 实测）—— 必须在主 docx **全部改写落盘之后**、
            # HTML 交付体检报告之前取：HTML 那一栏读的是 artifacts['meta']['rendered_pages']。
            # 放在交付物块**之前** → 这是度量能力，与 OCR 依赖、交付物开关无关，任何安装都能拿到。
            if getattr(req, "enable_real_page_count", True):
                from .stages import append_real_page_count
                append_real_page_count(orchestrator)
            # ── 交付物（2026-09-23 新增；2026-10-09 起**不再分版**）─────
            # HTML 交付体检报告 / 封标前审查 / 废标红线自查清单 /
            # 国标引用核对 / 暗标残留自检 / 分包要求对照（共 6 个 stage，全部非阻断）。
            #
            # ⚠️ 必须排在 append_summary **之后**：HtmlReportStage 汇总的是 ctx 里
            #    已经产出的各份 markdown_path，注册早了会收不到「投标体检总览」。
            # 关于下面这个 try/except：2026-10-09 取消分版后，`pro_stages` **总是随包分发**，
            #    所以它已从"免费包缺模块"的必需守卫，降级为**纯防御性兜底**
            #    （万一该模块被人误删/漏打包，也只记一条 warning 而不是让整个生成崩掉）。
            #    注意：包完整性由 `package_skill.py` 的 REQUIRED_FEATURE_RELPATHS 正向自检
            #    把关（缺模块直接拒绝打包）——这里只是运行期的最后一道软垫。
            if getattr(req, "enable_pro_deliverables", True):
                try:
                    from .pro_stages import append_pro_stages
                except ImportError:          # 防御：模块缺失时静默跳过（不是异常）
                    append_pro_stages = None
                if append_pro_stages is not None:
                    append_pro_stages(orchestrator, req)
        except Exception as e:  # noqa: BLE001
            _log.warning("交付物 Stage 追加跳过（不影响生成）: %s", e)

        orchestrator.run(ctx)

        result_path = ctx.get("result_path")

        # 元数据卫生（兜底）：正常已在 `PageTruthStage` 内做过（zip 级、测页数之前）。
        # 这里再调一次是幂等的 —— 字段已清空时 `sanitize_docx_metadata` **一个字节都不动**。
        if result_path:
            _sanitize_docx_metadata(result_path)

        # ══════════════════════════════════════════════════════════════════
        # 最终哈希守卫（2026-10-27 新增）
        #
        # 真源测完之后，理论上不该再有任何步骤改 docx。但历史教训是
        # 「理论上不该发生」的事情已经发生过一次（报告 59 页 / 磁盘 49 页）。
        # 所以这里做最后一道硬校验：**磁盘 sha256 必须等于真源记录的 sha256**。
        # 不等 → 真源已过期 → 立即重测并刷新落盘，绝不让旧值流到报告里。
        # ══════════════════════════════════════════════════════════════════
        page_truth = ctx.get("page_truth")
        if result_path and isinstance(page_truth, dict) and page_truth.get("docx_sha256"):
            try:
                _disk_sha = _sha256_file(result_path)
                if _disk_sha != page_truth["docx_sha256"]:
                    _log.warning(
                        "最终哈希守卫：真源 %s… ≠ 磁盘 %s…（文件在测后被改写）→ 重测刷新",
                        page_truth["docx_sha256"][:12], _disk_sha[:12],
                    )
                    from page_metrics import build_page_truth as _rebuild_truth

                    _t = None
                    if isinstance(args, dict):
                        _t = args.get("original_target_pages")
                    if not _t:
                        _t = getattr(req, "original_target_pages", None) or target_pages
                    page_truth = _rebuild_truth(result_path, _t)
                    ctx.set("page_truth", page_truth)
                    ctx.set("rendered_pages", page_truth.get("primary_pages"))
                    ctx.set("pages_source", "dual_engine_final" if page_truth.get("measured")
                             else "unavailable")
                    ctx.set("pages_source_reason", page_truth.get("reason") or "")
                    if page_truth.get("target_pages"):
                        ctx.set("target_pages", page_truth["target_pages"])
                    # 刷新权威 JSON，避免磁盘上留着过期真源
                    try:
                        from .output_paths import aux_path as _aux

                        _p = _aux(ctx, result_path, "_页数实测.json")
                        if _p:
                            Path(_p).parent.mkdir(parents=True, exist_ok=True)
                            with open(_p, "w", encoding="utf-8") as f:
                                json.dump(page_truth, f, ensure_ascii=False, indent=2)
                            page_truth["report_path"] = str(_p)
                    except Exception:  # noqa: BLE001
                        pass
            except Exception as exc:  # noqa: BLE001
                _log.warning("最终哈希守卫异常（已忽略）：%s", exc)

        # ══════════════════════════════════════════════════════════════════
        # 页数单一真源（v11.1 收口）
        #
        # **正常情况下这里什么都不做** —— `PageTruthStage` 已经排在
        # `DeviationTableStage` 之后、`DeliveryCheckStage` 之前测过一次，
        # 表格加固、双引擎页数、`_页数实测.json` 都在那儿完成，
        # 交付前检查与各报告读的就是那份。
        #
        # 这里只做**兜底**：Stage 没跑成（被跳过 / 抛异常）时才补测，
        # 保证 ctx 里永远有一个可用的 page_truth，绝不出现"报告里没有页数"。
        # ══════════════════════════════════════════════════════════════════
        page_truth = ctx.get("page_truth")
        if result_path and not page_truth:
            # ⚠️ 用**用户原始目标**做达标判定，不是内部迭代目标。
            # 页数迭代会把 `target_pages` 按比例放大（60 → 75 之类），
            # 若拿它当"目标"，报告就会写"目标 75、实测 59"，用户看到的完全错位。
            #
            # 取值链：原始 args（dict，最可靠）→ req 属性 → 当前 target_pages。
            # 注意 `dict_to_request()` 会**丢弃 extra 字段**（见函数开头注释），
            # 所以必须先从 args 读，不能只信 req。
            _truth_target = None
            if isinstance(args, dict):
                _truth_target = args.get("original_target_pages")
            if not _truth_target:
                _truth_target = getattr(req, "original_target_pages", None)
            if not _truth_target:
                _truth_target = target_pages
            try:
                from page_metrics import build_page_truth

                page_truth = build_page_truth(result_path, _truth_target)
            except Exception as exc:  # noqa: BLE001 — 测不到也要给出可解释的对象
                page_truth = {
                    "target_pages": int(target_pages) if target_pages else None,
                    "word_pages": None, "wps_pages": None,
                    "primary_pages": None, "primary_source": "",
                    "engine_diff": None, "deviation": None,
                    "status": "UNMEASURED", "measured": False,
                    "reason": f"页数实测异常：{type(exc).__name__}: {exc}",
                    "docx": Path(result_path).name, "docx_path": str(result_path),
                    "docx_sha256": "", "docx_bytes": 0,
                    "measured_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
                    "source": "final_artifact",
                }

            # ⚠️ StageContext 是只读映射（只有 get/set），不能用 ctx["k"]=v
            ctx.set("page_truth", page_truth)
            # 兼容旧消费方：rendered_pages / pages_source / pages_source_reason 仍可读，
            # 但值一律来自同一份 page_truth，不再各自测量。
            ctx.set("rendered_pages", page_truth.get("primary_pages"))
            ctx.set("pages_source", "dual_engine_final" if page_truth.get("measured") else "unavailable")
            ctx.set("pages_source_reason", page_truth.get("reason") or "")

            # 权威落盘：`<主文档名>_页数实测.json`（覆盖 generator 内部闭环写的那份）
            try:
                from .output_paths import aux_path

                _pt_path = aux_path(ctx, result_path, "_页数实测.json")
                if _pt_path:
                    Path(_pt_path).parent.mkdir(parents=True, exist_ok=True)
                    with open(_pt_path, "w", encoding="utf-8") as f:
                        json.dump(page_truth, f, ensure_ascii=False, indent=2)
                    page_truth["report_path"] = str(_pt_path)
            except Exception:  # noqa: BLE001 — 落盘失败不影响 ctx 里的值
                pass

        # ── 权威页数写入评审报告（2026-10-27）──
        # 评审报告由 `append_summary` 生成，而 summary 排在 `PageTruthStage` **之后**，
        # 所以 Stage 内追加时文件还不存在 —— 必须在 pipeline 全部跑完后补一次。
        # 不补的话，评审报告里只剩 generator 的内部诊断值（实测 62→76 页 vs 交付 59 页），
        # 用户会看到两个互相矛盾的页数。
        if result_path and isinstance(page_truth, dict) and page_truth.get("measured"):
            try:
                from .page_truth_stage import append_truth_to_review_report

                _rp_path = append_truth_to_review_report(result_path, page_truth)
                if _rp_path:
                    _log.info("权威页数已写入评审报告：%s", _rp_path)
            except Exception as exc:  # noqa: BLE001
                _log.warning("权威页数写入评审报告失败（已忽略）：%s", exc)

        hooks_result = ctx.get("hooks_result")

        # ---- 拼装结果（结构对齐 main.generate_bid_document）----
        return {
            "success": True,
            "message": "标书生成成功",
            "output_file": result_path,
            # 页数单一真源：CLI / 评审报告 / HTML 全部读这一份
            "page_truth": page_truth,
            "project": getattr(req, "name", None),
            "duration": getattr(req, "duration", None),
            "area": getattr(req, "area", None),
            "detail_level": detail_level
            or (3 if target_pages > 120 else 2 if target_pages > 50 else 1),
            "is_dark_bid": getattr(req, "is_dark_bid", False),
            "hooks_applied": hooks_result is not None,
            "feasibility_report": ctx.get("feasibility_report"),
            "cross_doc_similarity": ctx.get("cross_doc_similarity"),
            "cross_doc_risk": ctx.get("cross_doc_risk"),
            "risk_library_findings": ctx.get("risk_library_findings"),
            # ADR-005: 企业画像能力已删除，固定为默认（无画像）值
            "enterprise_profile_loaded": False,
            "qualification_response_table": None,
            "scoring_reinforcement": ctx.get("scoring_reinforcement"),
            # PDCA-Act 交付物（结构化自检报告 / 评分命中矩阵 / 电子标书交付清单）
            "risk_report": ctx.get("risk_report"),
            "scoring_matrix": ctx.get("scoring_matrix"),
            "qualification": ctx.get("qualification"),
            "req_closure": ctx.get("req_closure"),
            "doc_format": ctx.get("doc_format"),
            "national_standard": ctx.get("national_standard"),
            "shell_kit": ctx.get("shell_kit"),
            # v12.0.0：SME 声明函门禁结果 —— 由 `ShellKitStage` 产出。
            # FinalReadiness 读它来判断「需投标人据实填写中小企业声明函」是否
            # 应触发第 4 档（技术标可提交，整套投标文件待补）。
            "sme_declaration": ctx.get("sme_declaration"),
            "reference_driven": ctx.get("reference_driven"),
            "special_scheme": ctx.get("special_scheme"),
            "delivery": ctx.get("delivery"),
            "schedule_chart": ctx.get("schedule_chart"),
            # PDCA-Act 跨交付物一致性校验
            "consistency": ctx.get("consistency"),
            # T5：三维查重指标
            "dedup3d": ctx.get("dedup3d"),
            # T6：工程图表/图纸产物
            "charts": ctx.get("charts"),
            # T7：知识库检索 + 零幻觉核查
            "kb_rag": ctx.get("kb_rag"),
            "kb_factcheck": ctx.get("kb_factcheck"),
            # PDCA-Act 暗标零泄漏硬化（仅暗标启用）
            "dark_leak_harden": ctx.get("dark_leak_harden"),
            # PDCA-Act 总览（合并上述交付物的一页纸 Go/No-Go）
            "summary": ctx.get("summary"),
            # 真实渲染页数（Word COM 实测）：取到为 int，取不到为 None。
            # 度量能力，任何安装都透出；估算值另有字段，两者不得混同。
            "rendered_pages": ctx.get("rendered_pages"),
            "pages_source": ctx.get("pages_source"),
            "pages_source_reason": ctx.get("pages_source_reason"),
            # 编排可观测性：各 Stage 状态
            "pipeline": ctx.meta.get("stages", {}),
        }
    except Exception as e:  # noqa: BLE001
        _log.error("标书生成失败（管线）: %s", e, exc_info=True)
        # 失败时也要给出各 Stage 状态（2026-09-23 独立验收发现 B）：
        # 原先只返回 success/message，JSON 消费者看到 success=false，却**不知道是哪个 stage 崩的**
        # （人类看 stdout 日志还能看到，机器消费方不行）。
        # ctx 在 try 内创建，正常情况下此处可用；用 locals().get 守卫以兼容"更早失败"的情形。
        _ctx = locals().get("ctx")
        try:
            _stages = _ctx.meta.get("stages", {}) if _ctx is not None else {}
        except Exception:  # noqa: BLE001
            _stages = {}
        return {
            "success": False,
            "message": f"生成失败：{str(e)}",
            "pipeline": _stages,
        }
