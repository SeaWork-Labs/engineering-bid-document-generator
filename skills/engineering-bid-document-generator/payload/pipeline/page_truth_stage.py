# -*- coding: utf-8 -*-
"""页数单一真源 Stage：**所有 docx 改写结束之后**测一次，产出全仓唯一权威页数。

## 为什么需要它

早期是"谁需要谁自己测"：
- `generator` 内部闭环写 `<stem>_页数诊断.json`（半成品值）
- `pipeline` 的 ctx 另存一份 `rendered_pages`
- HTML 报告、评审报告再各读一遍

结果是同一个产物在不同报告里能出现 **210 PASS / 156 FAIL** 两个结论 —— 用户看到的就是
"你们自己都对不上"。实测半成品与最终文件能差 10 页以上（68 vs 57、212 vs 156）。

## 位置为什么在这里

注册在 `DeliveryCheckStage` **之前**：
- 前面所有会改 docx 内容的 Stage 都已跑完（生成 / 查重 / 加固 / 偏离表）；
- 后面的 `DeliveryCheckStage` 及各报告 Stage 需要页数 —— 它们只能读这一份；
- 再往后的 `_sanitize_docx_metadata()` 只改文档属性，**不影响分页**。

本 Stage 同时承担**表格跨 Office 加固**的最后一刀：generator 内部那次加固之后，
`DeviationTableStage` 还会往 docx 里写偏离表，新表格不带加固属性 —— 等于没加固。

## 产出

- `ctx["page_truth"]`：权威页数对象（`page_metrics.build_page_truth` 的结果）
- `ctx["rendered_pages"] / pages_source / pages_source_reason`：兼容旧消费方
- `<主文档名>_页数实测.json`：机读落盘，供外部复核
- 评审报告里的**唯一**「交付页数」段（generator 写的诊断段会被删掉）
"""
from __future__ import annotations

import json
import logging
import re
from pathlib import Path

from .context import StageContext
from .output_paths import aux_path
from .stage import Stage

log = logging.getLogger(__name__)

#: 权威页数段在 Markdown 里的起止标记（幂等锚点，重跑只替换不叠加）
TRUTH_MARK = "<!-- PAGE_TRUTH_SECTION -->"

#: generator 内部诊断段落的标题特征（评审报告里必须**删掉**，只留一组权威页数）
_DIAGNOSTIC_HEADING_PATTERNS = (
    "页数闭环实测",
    "页数诊断",
    "内部诊断，非交付页数",
)


def _truth_section_md(truth: dict) -> str:
    """权威页数段的 Markdown —— **全仓唯一实现**。

    生成端（本 Stage）与收尾补写端（`append_truth_to_review_report`）共用它，
    避免"两处各写一份、字段慢慢漂移"（本仓同名事故已发生多次）。

    只写**一组织威值**：目标 / Word / WPS / 引擎差 / 页数验收 / 达标 / SHA256 / 大小。
    不再出现"内部诊断页数"与"权威页数"并存的两组数字 —— 用户只需要一组。

    ⚠️ v12：本段**不自算提交判决**。
    - `页数验收`（PASS/FAIL）只是页数是否落在验收区间这一**分项事实**，
      以前叫「结论」，读者会误当成"能不能交"的结论；
    - 「提交判决」一栏只引用 `final_readiness`（`build_final_readiness` 会把
      verdict 回写进 `page_truth["final_verdict"]`）；拿不到时如实写「见最终判决」，
      绝不自己推一个出来。
    """
    _final = str(truth.get("final_verdict") or "").strip()
    return "\n".join([
        "",
        TRUTH_MARK,
        "## 交付页数（**权威值，以此为准**）",
        "",
        "| 项 | 值 |",
        "|---|---|",
        f"| 目标页数 | {truth.get('target_pages')} |",
        f"| Word 实测 | {truth.get('word_pages')} |",
        f"| WPS 实测 | {truth.get('wps_pages')} |",
        f"| 引擎差 | {truth.get('engine_diff')} |",
        f"| 验收区间 | [{truth.get('acceptance_line')}, {truth.get('upper_line')}] |",
        f"| 页数验收（分项） | **{truth.get('status')}** |",
        f"| 达标（验收线 {truth.get('acceptance_line')}） | "
        f"{'是' if truth.get('meets_acceptance') else '否'} |",
        f"| 提交判决（唯一结论） | {_final or '见最终判决'} |",
        f"| 文件 SHA256 | `{truth.get('docx_sha256')}` |",
        f"| 文件大小 | {truth.get('docx_bytes')} B |",
        "",
        "> 本段由 `PageTruthStage` 在**所有 docx 改写结束之后**对最终交付文件实测，",
        "> 与同目录 `_页数实测.json` 完全一致。**全文页数只此一组**：",
        "> 生成阶段的内部诊断页数（半成品值）已从本报告移除，仅留在",
        "> `_页数诊断.json`（`role: diagnostic`）供排查。",
        "> 「页数验收」是分项事实，**不是**提交结论；提交判决只有一个，",
        "> 见上表「提交判决」一栏（同源 `build_final_readiness()`）。",
        "",
    ])


def _strip_diagnostic_sections(text: str) -> str:
    """删掉报告里的 generator 内部诊断页数段（只保留一组权威页数）。

    按 `##` 级标题切段：标题命中 :data:`_DIAGNOSTIC_HEADING_PATTERNS` 就整段丢弃，
    直到下一个同级或更高级标题。**不动**其它任何段（评审意见、整改清单等）。
    """
    lines = (text or "").splitlines()
    out: list[str] = []
    skip_level = 0            # >0 表示正在丢弃该级别以下的段
    for line in lines:
        m = re.match(r"^(#{1,6})\s+(.*)$", line)
        if m:
            level, title = len(m.group(1)), m.group(2)
            if any(p in title for p in _DIAGNOSTIC_HEADING_PATTERNS):
                skip_level = level
                continue
            if skip_level and level <= skip_level:
                skip_level = 0
                out.append(line)
                continue
        if skip_level:
            continue
        out.append(line)
    # 去掉被删段留下的大片空行
    return re.sub(r"\n{3,}", "\n\n", "\n".join(out)).rstrip() + "\n"


def _find_review_report(result_path) -> "Path | None":
    """找评审报告：主文档同级 或 `<stem>_交付物/` 下（两个历史落点都认）。"""
    stem = Path(result_path).stem
    parent = Path(result_path).parent
    candidates = [
        parent / f"{stem}_评审报告.md",
        parent / f"{stem}_交付物" / f"{stem}_评审报告.md",
    ]
    return next((p for p in candidates if p.exists()), None)


def write_truth_to_review_report(result_path, truth: dict) -> str:
    """把权威页数写进 `<stem>_评审报告.md`（**唯一写入口**）；返回路径，失败返回空串。

    幂等：先删旧段（按 :data:`TRUTH_MARK`），再删内部诊断段，最后追加新段。
    这样跑几次都只有一组页数，且一定是最后测的那一组。
    """
    try:
        report = _find_review_report(result_path)
        if report is None:
            return ""
        txt = report.read_text(encoding="utf-8", errors="ignore")
        if TRUTH_MARK in txt:
            txt = txt.split(TRUTH_MARK)[0].rstrip() + "\n"
        txt = _strip_diagnostic_sections(txt)
        report.write_text(txt.rstrip() + "\n" + _truth_section_md(truth), encoding="utf-8")
        return str(report)
    except Exception as exc:  # noqa: BLE001 — 报告补写失败不得阻断交付
        log.warning("权威页数写入评审报告失败（已忽略）：%s", exc)
        return ""


class PageTruthStage(Stage):
    """测最终交付文件的页数（Word + WPS），并作为全仓唯一页数真源。"""

    name = "page_truth"
    # 非阻断：测不到页数不该让一份已生成的成稿作废，
    # 但必须产出 UNMEASURED 对象 + 原因，让报告如实标「未提供」。
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        result_path = ctx.get("result_path")
        return bool(result_path) and Path(result_path).exists()

    def run(self, ctx: StageContext) -> None:
        result_path = str(ctx.get("result_path"))

        # ── 1) 表格跨 Office 加固（最后一次内容改写，幂等）──
        try:
            from docx import Document

            from ooxml_helpers import harden_tables_for_cross_office

            doc = Document(result_path)
            stats = harden_tables_for_cross_office(doc)
            if stats.get("changed"):
                doc.save(result_path)
                log.info(
                    "表格加固（最终产物）：%s 张表 / %s 单元格 / 改动 %s 处",
                    stats["tables"], stats["cells"], stats["changed"],
                )
            else:
                log.info("表格加固（最终产物）：已是加固形态，跳过重写")
        except Exception as exc:  # noqa: BLE001 — 加固失败不阻断交付
            log.warning("表格加固失败（已忽略）：%s", exc)

        # ── 2) 元数据清洗（zip 级，**不改分页**）──
        # 必须在测页数**之前**：它会重写 zip（sha256 必变），若放在测量之后，
        # 报告里的哈希就指向一个已经不存在的文件（2026-10-27 事故）。
        try:
            from .docx_meta import sanitize_docx_metadata

            _meta = sanitize_docx_metadata(result_path)
            if _meta.get("changed"):
                log.info("元数据清洗：已清 %s", _meta.get("fields"))
        except Exception as exc:  # noqa: BLE001
            log.warning("元数据清洗失败（已忽略）：%s", exc)

        # ── 3) 双引擎页数 ──
        # 目标取**用户原始目标**：迭代会把 req.target_pages 放大（60→75 之类），
        # 拿它当目标会让报告写"目标 75、实测 60"，与用户认知完全错位。
        target = (
            ctx.req.get("original_target_pages")
            if isinstance(ctx.req, dict)
            else getattr(ctx.req, "original_target_pages", None)
        )
        if not target:
            target = (
                ctx.req.get("target_pages")
                if isinstance(ctx.req, dict)
                else getattr(ctx.req, "target_pages", None)
            )

        try:
            from page_metrics import build_page_truth

            truth = build_page_truth(result_path, target)
        except Exception as exc:  # noqa: BLE001
            truth = {
                "target_pages": int(target) if target else None,
                "word_pages": None, "wps_pages": None,
                "primary_pages": None, "primary_source": "",
                "engine_diff": None, "deviation": None,
                "status": "UNMEASURED", "measured": False,
                "reason": f"页数实测异常：{type(exc).__name__}: {exc}",
                "docx": Path(result_path).name, "docx_path": result_path,
                "docx_sha256": "", "docx_bytes": 0,
                "source": "final_artifact",
            }

        # ── 4) **哈希自检**：测完立刻复算，确认测量期间文件未被改写 ──
        # 跨进程测量 + zip 级清洗都可能让文件在测量过程中变化；
        # 只要不一致就重测一次，确保 `docx_sha256` 指向的确实是当前磁盘内容。
        try:
            import hashlib

            _h = hashlib.sha256()
            with open(result_path, "rb") as f:
                for chunk in iter(lambda: f.read(1 << 20), b""):
                    _h.update(chunk)
            _now = _h.hexdigest()
            if _now != truth.get("docx_sha256"):
                log.warning(
                    "页数真源自检失败：测量时 %s… 与现在 %s… 不一致 → 重测",
                    (truth.get("docx_sha256") or "")[:12], _now[:12],
                )
                from page_metrics import build_page_truth as _rebuild

                truth = _rebuild(result_path, target)
        except Exception as exc:  # noqa: BLE001
            log.warning("页数真源自检异常（已忽略）：%s", exc)

        # ── 5) 注入 ctx（含旧键兼容）──
        ctx.set("page_truth", truth)
        ctx.set("rendered_pages", truth.get("primary_pages"))
        ctx.set("pages_source", "dual_engine_final" if truth.get("measured") else "unavailable")
        ctx.set("pages_source_reason", truth.get("reason") or "")
        # ⚠️ **目标页数也在这里统一**：后续 `append_summary` 会用 `ctx["target_pages"]`
        # 生成 artifacts（HTML 报告的"目标"一栏就取自那里）。而本 Stage 排在 summary
        # **之前**，如果等到 `RealPageCountStage` 再改就晚了 ——
        # 实测踩到：HTML 写"真实渲染 200 页（目标 205 页）"，205 是迭代放大后的内部值，
        # 用户要的是 200。所以这里直接用权威目标覆盖一次。
        if truth.get("target_pages"):
            ctx.set("target_pages", truth["target_pages"])

        # ── 6) 机读落盘 ──
        try:
            out = aux_path(ctx, result_path, "_页数实测.json")
            if out:
                Path(out).parent.mkdir(parents=True, exist_ok=True)
                with open(out, "w", encoding="utf-8") as f:
                    json.dump(truth, f, ensure_ascii=False, indent=2)
                truth["report_path"] = str(out)
                log.info(
                    "页数真源：Word %s / WPS %s（目标 %s，%s）→ %s",
                    truth.get("word_pages"), truth.get("wps_pages"),
                    truth.get("target_pages"), truth.get("status"), out,
                )
        except Exception as exc:  # noqa: BLE001 — 落盘失败不影响 ctx 里的值
            log.warning("页数实测落盘失败（已忽略）：%s", exc)

        # ── 7) 评审报告只留这一组页数（诊断段在这里删掉）──
        # 生成阶段的「页数闭环实测（P4-4）」是半成品值，与真源能差几十页
        # （实测 79 vs 61、290 vs 199）。两组数字并存 = 用户不知道该信哪个。
        if write_truth_to_review_report(result_path, truth):
            log.info("权威页数已写入评审报告（并已移除内部诊断页数段）")


def append_truth_to_review_report(result_path, truth: dict) -> str:
    """收尾补写：pipeline 全部跑完后再写一次（评审报告此时才存在）。

    幂等由 :func:`write_truth_to_review_report` 内的标记保证；本函数只是
    保留给 `entry.py` 的调用点，**不再自己拼一份 Markdown** —— 拼两份必然漂移。
    """
    return write_truth_to_review_report(result_path, truth)
