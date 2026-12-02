# -*- coding: utf-8 -*-
"""Stage 注册表 + 默认管线装配。

- STAGE_REGISTRY：name → Stage 类，供插件式扩展（如电子标书输出适配器）。
- register_stage：装饰器，类定义时自动登记。
- build_default_pipeline：按真实 Skill 源（v9.2.1，已移除 appendix_lockfill）的真实执行顺序装配默认管线。

注意：本模块在顶层不 import stages，避免循环依赖；
build_default_pipeline 内才延迟导入具体 Stage 类。
"""
from __future__ import annotations

import logging
from typing import Dict, List, Optional, Type

from .orchestrator import PipelineOrchestrator
from .stage import Stage

_log = logging.getLogger(__name__)

STAGE_REGISTRY: Dict[str, Type[Stage]] = {}


def register_stage(name: Optional[str] = None):
    """装饰器：将 Stage 类登记到 STAGE_REGISTRY（key 默认取类.name）。"""

    def _deco(cls: Type[Stage]) -> Type[Stage]:
        key = name or getattr(cls, "name", None) or cls.__name__
        STAGE_REGISTRY[key] = cls
        return cls

    return _deco


def build_default_pipeline() -> PipelineOrchestrator:
    """按默认顺序装配管线。

    顺序严格对齐原 main.generate_bid_document 的环节：
    解析 → 可行性 → 生成(核心,阻断) → 查重 → 废标风险库 → 评分闭环补强。
    """
    # 延迟导入，避免 registry 与 stages 的循环依赖
    from .stages import (
        TenderParseStage,
        FeasibilityStage,
        GenerationStage,
        DedupStage,
        RiskLibraryStage,
        ScoringReinforceStage,
    )
    # v11.1（P1-8 接线）：技术偏离表 —— 必须在 GenerationStage 之后（依赖成稿 docx）
    from .deviation_stage import DeviationTableStage
    # v11.1（用户增补④）：交付前检查 —— 三个检查器（占位符/清单/表头）必须在主流程有调用点，
    # 只活在 scripts/ 里等于没人跑。非阻断 Stage，FAIL 原样写进 ctx 由入口决定是否放行。
    # ⚠️ 2026-10-27 二次修正：它**也不在本函数注册**了。
    # 原因同 PageTruthStage —— 它要报"页数（COM 实测）"，而页数真源在 entry 追加的阶段之后。
    # 若留在 registry，它必然跑在真源之前，只能读到半成品（实测报 79 页，最终 61 页）。
    # 正确位置：`entry.py` 里 **PageTruthStage 之后**。

    # ★ / 实质性条款响应 —— **必须在 DeviationTableStage 之前**（2026-10-27 修正）。
    # 它把承诺写进正文；偏离表靠关键词检索正文来判断"是否已响应"。
    # 若排在偏离表之后，偏离表检不到 → 白写 → 红线照旧（实测：写了 19 条落实措施，
    # 红线仍是 19 条，因为顺序反了）。
    from .star_response_stage import StarResponseStage

    stages: List[Stage] = [
        TenderParseStage(),
        FeasibilityStage(),
        GenerationStage(),
        DedupStage(),
        RiskLibraryStage(),
        ScoringReinforceStage(),
        StarResponseStage(),
        DeviationTableStage(),
    ]
    _log.debug("装配默认管线: %s", [s.name for s in stages])
    return PipelineOrchestrator(stages=stages)
