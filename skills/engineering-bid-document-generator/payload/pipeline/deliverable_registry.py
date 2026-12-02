# -*- coding: utf-8 -*-
"""交付产物清单（单一事实来源 / SSOT）。

独立核对编号 U10（2026-09-23）
------------------------------
``pipeline/pro_stages.py`` 的 HTML 体检报告内嵌清单（``_ARTIFACT_SOURCES``）与
``pipeline/report_stages.py`` 的 Markdown 总览「详细报告」清单（``detail_map``）
曾各自维护一份「全部交付产物」清单，两处各 14 项但**集合不同**，实测导致
``_一致性校验.md`` / ``_交付清单.md`` / ``_施工进度横道图.md`` 三个**已落盘**的
产物未进 HTML。同类「两份清单口径不同步」事故此前已发生过一次（任务 #21），
故此处**只保留一份清单**，两处消费端均从本模块派生，从机制上杜绝第三次。

设计约束
--------
- 两处消费端**结构不同**（一处按 ctx 键取数、一处按「对象 + 属性」取数），
  本模块**只收敛「清单集合」**这一个事实；两侧各自的映射细节保留在各自文件里，
  不强行统一调用方结构。
- 本模块只依赖标准库，可单独 import。

用法
----
- ``pro_artifact_sources()``：HTML 体检报告侧 ``(标签, ctx 键, 取路径的属性名)``。
- ``report_detail_sources()``：Markdown 总览「详细报告」侧，同构三元组。
- ``resolve_key(ctx_get, key)``：先取规范键，再回退历史别名。

取数约定
--------
ctx 值若是**路径字符串**（如 ``kb_factcheck_report``）则直接当路径用；若是
``dict`` 则取 ``*_attr`` 指定的属性（见 ``Deliverable``）。

键名归一
--------
历史上同一产物（暗标检测）在两处用了两个键名：``dark_audit`` 与
``dark_leak_harden``。此处**归一为一个规范键** ``dark_leak_harden``；
``dark_audit`` 降级为 ``LEGACY_ALIASES``（仅作兼容取数回退，**不再是规范键**），
以防「同一个东西两个键名」再次发生。
"""
from __future__ import annotations

from typing import Any, NamedTuple, Optional, Tuple

__all__ = [
    "Deliverable",
    "DELIVERABLES",
    "LEGACY_ALIASES",
    "pro_artifact_sources",
    "report_detail_sources",
    "resolve_key",
]


class Deliverable(NamedTuple):
    """一条交付产物：规范标签 + 规范键 + 两侧取数映射。"""

    label: str                        # 规范标签（全局唯一）
    key: str                          # 规范键（全局唯一；同一产物只允许一个键名）
    pro_ctx: Optional[str] = None     # HTML 侧取数用的 ctx 键；None = 该侧结构性取不到
    pro_attr: str = "markdown_path"
    report_ctx: Optional[str] = None  # Markdown 总览侧取数用的 ctx 键
    report_attr: str = "markdown_path"
    note: str = ""


#: 规范清单：**唯一事实来源**。有序。
#:
#: ``pro_ctx is None`` 表示 HTML 侧确实取不到该产物 —— 此时 HTML 会把它如实列入
#: 「未内嵌产物（原因）」，**不假装它已被体检**。
DELIVERABLES: Tuple[Deliverable, ...] = (
    Deliverable("投标体检总览", "summary", pro_ctx="summary",
                note="＝HTML 报告自身内嵌的总览正文；Markdown 总览不自引用"),
    Deliverable("废标风险自检报告", "risk_report", pro_ctx="risk_report",
                report_ctx="risk_report"),
    Deliverable("评分项命中矩阵", "scoring_matrix", pro_ctx="scoring_matrix",
                report_ctx="scoring_matrix"),
    Deliverable("三维查重", "dedup3d", pro_ctx="dedup3d",
                note="HTML 内嵌；Markdown 总览「详细报告」按其既有口径未列"),
    Deliverable("电子标书交付清单", "delivery", pro_ctx="delivery",
                pro_attr="manifest_path", report_ctx="delivery",
                report_attr="manifest_path",
                note="路径属性名是 manifest_path（不是 markdown_path）"),
    Deliverable("跨交付物一致性校验", "consistency", pro_ctx="consistency",
                report_ctx="consistency"),
    Deliverable("资格响应自查", "qualification", pro_ctx="qualification",
                report_ctx="qualification"),
    Deliverable("需求响应闭环", "req_closure", pro_ctx="req_closure",
                report_ctx="req_closure"),
    Deliverable("文档格式增强", "doc_format", pro_ctx="doc_format",
                report_ctx="doc_format"),
    Deliverable("专项方案补全", "special_scheme", pro_ctx="special_scheme",
                report_ctx="special_scheme"),
    Deliverable("国标格式套用", "national_standard", pro_ctx="national_standard",
                report_ctx="national_standard"),
    Deliverable("技术标外壳套件", "shell_kit", pro_ctx="shell_kit",
                report_ctx="shell_kit"),
    Deliverable("以标写标", "reference_driven", pro_ctx="reference_driven",
                report_ctx="reference_driven"),
    Deliverable("暗标零泄漏硬化", "dark_leak_harden", pro_ctx="dark_leak_harden",
                report_ctx="dark_leak_harden",
                note="历史别名 dark_audit 归一到本键（见 LEGACY_ALIASES）"),
    Deliverable("施工进度横道图", "schedule_chart", pro_ctx="schedule_chart",
                report_ctx="schedule_chart"),
    Deliverable("零幻觉事实核查", "kb_factcheck_report",
                pro_ctx="kb_factcheck_report",
                report_ctx="kb_factcheck_report",
                note="ctx 值是**路径字符串**（非 dict）"),
    Deliverable("封标前审查", "pre_submit_review", pro_ctx="pre_submit_review",
                note="pro 阶段产物，注册在 SummaryStage 之后 → Markdown 总览无法链接"),
    Deliverable("废标红线自查清单", "redline_checklist", pro_ctx="redline_checklist",
                note="同上：pro 阶段产物，Markdown 总览生成时尚未产出"),
    Deliverable("国标引用核对", "standards_cite", pro_ctx="standards_cite",
                note="同上：pro 阶段产物，Markdown 总览生成时尚未产出"),
    Deliverable("分包要求对照", "package_split", pro_ctx="package_split",
                note="同上：pro 阶段产物，Markdown 总览生成时尚未产出"),
)

#: 历史键名 → 规范键。**不是规范键**，仅作取数回退（先规范键，再回退别名）。
LEGACY_ALIASES = {"dark_audit": "dark_leak_harden"}


def pro_artifact_sources() -> Tuple[Tuple[str, str, str], ...]:
    """HTML 体检报告侧：(标签, ctx 键, 取路径的属性名)。键已归一。"""
    return tuple((d.label, d.pro_ctx, d.pro_attr)
                 for d in DELIVERABLES if d.pro_ctx)


def report_detail_sources() -> Tuple[Tuple[str, str, str], ...]:
    """Markdown 总览「详细报告」侧：(标签, ctx 键, 取路径的属性名)。"""
    return tuple((d.label, d.report_ctx, d.report_attr)
                 for d in DELIVERABLES if d.report_ctx)


def resolve_key(ctx_get: Any, key: str) -> Any:
    """先取规范键；取不到再依次回退历史别名；都取不到返回 ``None``。

    ``ctx_get`` 传 ``StageContext.get``（或等价的可调用）。
    """
    v = ctx_get(key)
    if v:
        return v
    for alias, canonical in LEGACY_ALIASES.items():
        if canonical == key:
            v = ctx_get(alias)
            if v:
                return v
    return None
