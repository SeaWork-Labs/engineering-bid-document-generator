# -*- coding: utf-8 -*-
"""T8：段落粒度归并 Stage（**只并段，不删字**）。

## 为什么单独做成一个 Stage

第一次实现把归并放在 `assembler.assemble_with_generator()` 里，
但该函数**全项目没有任何调用点**（死代码）→ 归并根本没执行，
60 页样本页数纹丝不动才发现。**教训：改动必须落在真实被调用的路径上，
改完要用端到端指标确认生效，而不是"代码看起来对"。**

## 位置

必须在 `format_hardening` **之前**执行 —— 这样硬化会对合并后的段落
统一设置行距/缩进，与其余正文一致。

## 硬约束（缺一即回退）

1. **不删字**（`chars_delta` 必须为 0，运行中会校验并告警）；
2. 不破坏 C1/C4 结构：任何标题、表格、硬分页都不参与也不跨越合并；
3. 可用 `enable_content_densify=False` 关闭（A/B 与回退用）。
"""
from __future__ import annotations

import logging
import os

from .context import StageContext
from .stage import Stage

log = logging.getLogger(__name__)


class ContentDensifyStage(Stage):
    """把碎段归并为 ≈90 字/段（只并段，不删字）。非阻断。"""

    name = "content_densify"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        req = ctx.req
        if not getattr(req, "enable_content_densify", True):
            return False
        result_path = ctx.get("result_path")
        return bool(result_path) and os.path.exists(result_path)

    def run(self, ctx: StageContext) -> None:
        from docx import Document

        result_path = ctx.get("result_path")
        try:
            doc = Document(result_path)
            from paragraph_merge import merge_short_paragraphs
            stat = merge_short_paragraphs(
                doc,
                target_chars=int(getattr(ctx.req, "merge_target_chars", 90) or 90),
            )
            doc.save(result_path)
            ctx.set("content_densify", stat)
            log.info("段落归并: %s", stat)
            if stat.get("chars_delta", 0) != 0:
                log.warning("段落归并出现字数变化（应为 0，即不删字）：%s", stat)
        except Exception as e:  # noqa: BLE001 — 非阻断
            log.warning("段落归并失败（不阻断）: %s", e)
            ctx.set("content_densify", {"error": repr(e)})


def append_content_densify(orchestrator) -> None:
    orchestrator.register(ContentDensifyStage())
