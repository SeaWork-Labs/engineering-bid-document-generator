# -*- coding: utf-8 -*-
"""大纲关卡 Stage（三卡：覆盖 / 篇幅 / 矛盾）—— 非阻断，按需挂载。

为什么单独成文件而不是塞进 ``pipeline/stages.py``
------------------------------------------------
本 Stage 有意**不进** ``pipeline/registry.py`` 的 ``build_default_pipeline()``：
默认管线长度被 ``pipeline/tests/test_orchestrator.py`` 以 ``==8`` 断言锁死，
擅自加 Stage 会撞断言；而大纲关卡依赖「先有章节计划」这一前置产物，默认链路
（解析→生成）并不天然提供。故提供两个**显式挂载**入口，由入口按需调用：

.. code-block:: python

    from pipeline.outline_gate_stage import append_outline_gate, register_outline_gate

    pipeline = build_default_pipeline()
    append_outline_gate(pipeline)          # 追加到末尾
    # 或：pipeline = register_outline_gate(pipeline, position=0)  # 插到最前（大纲阶段）

挂载后只要 ``ctx`` 里存在大纲（``outline`` / ``chapter_plan`` / ``plan``，或
``data['outline_path']``）且能取到评分项（``score_items`` 或 ``parse_result['score_items']``），
本 Stage 就会跑三卡；否则 ``should_run`` 返回 False（记为 SKIPPED，不阻断）。

产物
----
有 ``result_path`` 时落盘 ``<主文档名>_大纲关卡报告.md``；否则只把结果写进
``ctx['outline_gate']``（含 markdown 正文）。判定为 NO-GO 时额外置
``ctx['outline_gate_blocked'] = True``，是否因此中止由入口决定（本 Stage 不阻断）。
"""
from __future__ import annotations

import importlib.util
from pathlib import Path
from typing import Any, Dict, List, Optional

from .context import StageContext
from .output_paths import aux_path
from .registry import register_stage
from .stage import Stage

__all__ = ["OutlineGateStage", "append_outline_gate", "register_outline_gate"]

_OUTLINE_KEYS = ("outline", "chapter_plan", "plan")


def _load_impl():
    """加载 ``scripts/outline_gates.py``（项目根在 sys.path 时走常规 import）。"""
    try:
        from scripts.outline_gates import build_outline_gate_report  # noqa: PLC0415
        return build_outline_gate_report
    except Exception:  # noqa: BLE001 — 包内/路径异常时按文件加载同一份源码
        src = Path(__file__).resolve().parent.parent / "scripts" / "outline_gates.py"
        spec = importlib.util.spec_from_file_location("_bid_outline_gates_shared", str(src))
        if spec is None or spec.loader is None:
            raise RuntimeError(f"无法加载大纲关卡实现：{src}")
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)  # type: ignore
        return getattr(mod, "build_outline_gate_report")


def _attr(req: Any, name: str, default: Any = None) -> Any:
    if isinstance(req, dict):
        return req.get(name, default)
    return getattr(req, name, default)


def _flag(ctx: StageContext, key: str, default: bool = True) -> bool:
    val = ctx.data.get(key)
    if val is None:
        val = _attr(ctx.req, key, None)
    return default if val is None else bool(val)


def _parse_result(ctx: StageContext) -> Dict[str, Any]:
    pr = ctx.get("parse_result") or _attr(ctx.req, "parse_result") or {}
    return pr if isinstance(pr, dict) else {}


def _outline_of(ctx: StageContext) -> Optional[Any]:
    for key in _OUTLINE_KEYS:
        val = ctx.get(key)
        if val:
            return val
    for key in ("outline_path", "outline", "plan_path"):
        val = ctx.data.get(key)
        if val:
            return val
    return _attr(ctx.req, "outline", None)


def _score_items_of(ctx: StageContext) -> List[Dict[str, Any]]:
    val = ctx.get("score_items")
    if isinstance(val, list) and val:
        return val
    items = _parse_result(ctx).get("score_items") or []
    return items if isinstance(items, list) else []


@register_stage("outline_gate")
class OutlineGateStage(Stage):
    """大纲三卡关卡 → ``<主文档名>_大纲关卡报告.md``。非阻断。"""

    name = "outline_gate"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        if not _flag(ctx, "enable_outline_gate", True):
            return False
        return _outline_of(ctx) is not None and bool(_score_items_of(ctx))

    def run(self, ctx: StageContext) -> None:
        builder = _load_impl()
        outline = _outline_of(ctx)
        res = builder(outline, _score_items_of(ctx))

        result_path = ctx.get("result_path")
        md_path = None
        if result_path:
            try:
                md_path = aux_path(ctx, result_path, "_大纲关卡报告.md")
            except Exception:  # noqa: BLE001 — 辅助路径不可算时不落盘，不阻断
                md_path = None
        if md_path:
            try:
                Path(md_path).parent.mkdir(parents=True, exist_ok=True)
                Path(md_path).write_text(res["markdown"], encoding="utf-8")
                res["markdown_path"] = str(md_path)
            except OSError as exc:  # noqa: PERF203
                res.setdefault("notes", []).append(
                    f"大纲关卡报告落盘失败（{type(exc).__name__}: {exc}），结果仍在 ctx 中")

        ctx.set("outline_gate", res)
        if res.get("verdict") == "NO-GO":
            # 只标记，不阻断：是否中止由入口（entry）决定
            ctx.set("outline_gate_blocked", True)


def append_outline_gate(pipeline: Any, position: Optional[int] = None) -> Any:
    """把大纲关卡追加到既有管线（幂等）。返回同一 pipeline，便于链式调用。"""
    stages = getattr(pipeline, "stages", None)
    if stages is None:
        raise TypeError("pipeline 需提供 .stages 列表（PipelineOrchestrator）")
    if any(getattr(s, "name", "") == OutlineGateStage.name for s in stages):
        return pipeline
    stage = OutlineGateStage()
    if position is None:
        stages.append(stage)
    else:
        stages.insert(position, stage)
    return pipeline


def register_outline_gate(pipeline: Any = None, *, position: Optional[int] = None) -> Any:
    """按需挂载入口：未给 pipeline 时新建默认管线再挂。

    注意：**不改** ``registry.build_default_pipeline()`` 本身（默认管线长度有断言锁）。
    """
    if pipeline is None:
        from .registry import build_default_pipeline  # noqa: PLC0415 — 延迟导入防循环

        pipeline = build_default_pipeline()
    return append_outline_gate(pipeline, position)
