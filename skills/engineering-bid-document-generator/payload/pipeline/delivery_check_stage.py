# -*- coding: utf-8 -*-
"""交付检查 Stage：把「只活在 scripts/ 里」的三个检查器接进主流程。

## 为什么要这个 Stage

2026-10-27 审查发现 `scripts/placeholder_scan.py`、`scripts/pre_delivery_check.py`、
`scripts/check_table_headers.py` 三者**互相引用得很漂亮，却没有任何主流程调用点**：
grep 全仓，除了 `pre_delivery_check` import 另外两个，再无一处 import —— 也就是说
生成完一份标书之后，从来没有人跑它们。检查器写好了但没人跑 = 和没写一样，
是"假绿灯"的另一种形态（ADR-016：度量工具本身也必须被验证）。

本 Stage 按 `delivery_stage.py::append_delivery` 的写法提供
`register_delivery_check()` / `append_delivery_check(orchestrator)`，
供入口按需挂载。**不改** `pipeline/registry.py::build_default_pipeline()`
（默认管线数量由 `test_orchestrator.py` 的 `==7` 断言钉住）。

## 调用方式

**直接 import 函数调用，不起 subprocess** —— 三个脚本的核心都是纯函数
（`scan_file` / `audit` / `run`），子进程只会带来编码、路径、退出码三类噪音。

## 结果落地

- `ctx["delivery_check"]`：`status`（PASS/FAIL）+ 三份子结果 + Markdown；
- 辅助产物 `<主文档名>_交付前检查.md`（经 `aux_path`，受 `emit_auxiliary` 控制）。

非阻断（`blocking = False`）：检查器自身的异常不该让一次已生成的成稿作废；
但 FAIL 结论必须原样写进 ctx 与产物，由调用方/入口决定是否放行。
"""
from __future__ import annotations

import sys
from pathlib import Path
from typing import Any, Dict

from .context import StageContext
from .orchestrator import PipelineOrchestrator
from .output_paths import aux_path
from .registry import register_stage
from .stage import Stage

#: 脚本目录不在包搜索路径里（scripts/ 是并列目录），首次使用时注入并缓存模块对象。
_LIBS: Dict[str, Any] = {}


def _libs() -> Dict[str, Any]:
    """延迟导入三个检查器，返回 ``{模块短名: 模块对象}``（进程内只解析一次）。"""
    if not _LIBS:
        root = Path(__file__).resolve().parents[1]
        for p in (str(root), str(root / "scripts")):
            if p not in sys.path:
                sys.path.insert(0, p)
        import placeholder_scan as _ps
        import check_table_headers as _cth
        import pre_delivery_check as _pdc

        _LIBS.update(
            placeholder_scan=_ps,
            check_table_headers=_cth,
            pre_delivery_check=_pdc,
        )
    return _LIBS


def _flag(req: Any, name: str, default: Any = False) -> Any:
    if isinstance(req, dict):
        return req.get(name, default)
    return getattr(req, name, default) if req is not None else default


#: 第 6 项附表表头的展示上限（明细过长会把报告淹没）
_HEADER_DETAIL_LIMIT = 5


def build_delivery_check(path: str, *, max_pages: int = 330,
                         skip_pages: bool = False) -> Dict[str, Any]:
    """对一份成稿跑三项检查，返回结构化结论（不写盘）。

    Args:
        path: 成稿 docx 路径。
        max_pages: 页数上限（`pre_delivery_check` 第 1 项）。
        skip_pages: 跳过 COM 实测（无 Word 环境/CI 用）。

    Returns:
        ``{status, placeholder, headers, pre_delivery, markdown}``。
        ``status`` 为 ``FAIL`` 当且仅当：占位符 BLOCK > 0、附表表头有 FAIL、
        或 `pre_delivery_check` 有任一 FAIL。
    """
    libs = _libs()
    ps = libs["placeholder_scan"]
    cth = libs["check_table_headers"]
    pdc = libs["pre_delivery_check"]

    docx = Path(path)

    # ① 占位符（BLOCK/WARN/PROMISE 三级）
    scan = ps.scan_file(docx)
    placeholder = {
        "block": len(scan.block),
        "warn": len(scan.warn),
        "promise": len(scan.promises),
        "by_kind": scan.by_kind(),
    }

    # ② 附表表头（缺表记 SKIP —— 服务类标本就没有附表，不制造假红灯）
    header_results = cth.audit(docx, allow_missing=True)
    header_fail = [h for h in header_results if h.status == "FAIL"]
    headers = {
        "passed": sum(1 for h in header_results if h.status == "PASS"),
        "skipped": [h.num for h in header_results if h.status == "SKIP"],
        "failed": [{"num": h.num, "label": h.label, "detail": h.detail}
                   for h in header_fail],
    }

    # ③ 交付前六项（页数 / 清单双向 / 占位符 / 承诺句 / 参数一致性 / 附表表头）
    report = pdc.run(str(docx), max_pages=max_pages, skip_pages=skip_pages)

    failed = bool(placeholder["block"] or header_fail or report.failed)
    result: Dict[str, Any] = {
        "target": str(docx),
        "status": "FAIL" if failed else "PASS",
        "placeholder": placeholder,
        "headers": headers,
        "pre_delivery": report.as_dict(),
        "markdown": "",
    }
    result["markdown"] = _render(result, scan, header_results, report, pdc)
    return result


def _render(result: Dict[str, Any], scan: Any, header_results: list,
            report: Any, pdc: Any) -> str:
    """拼一份人读报告：三段检查 + 一句结论。"""
    lines = ["# 交付前检查（Stage 自动生成）", ""]
    lines.append(f"- 成稿：{result['target']}")
    lines.append(f"- 结论：**{result['status']}**")
    lines.append("")
    lines.append("## 一、占位符（BLOCK / WARN / PROMISE）")
    lines.append("")
    lines.append(f"- BLOCK {result['placeholder']['block']}（须为 0）")
    lines.append(f"- WARN {result['placeholder']['warn']}（合法行文，仅登记）")
    lines.append(f"- PROMISE {result['placeholder']['promise']}（须核对图件存在性）")
    lines.append(f"- 按类型：{result['placeholder']['by_kind']}")
    lines.append("")
    lines.append("## 二、附表表头（招标原文逐字）")
    lines.append("")
    if result["headers"]["failed"]:
        for h in result["headers"]["failed"][:_HEADER_DETAIL_LIMIT]:
            lines.append(f"- FAIL {h['label']}：{h['detail']}")
    elif result["headers"]["passed"]:
        lines.append(f"- {result['headers']['passed']} 张附表表头逐字一致")
    else:
        lines.append("- 未找到附表（服务类标），跳过")
    if result["headers"]["skipped"]:
        lines.append(f"- 缺表未校：{result['headers']['skipped']}")
    lines.append("")
    lines.append("## 三、交付前六项")
    lines.append("")
    lines.append("```")
    lines.append(pdc.render(report))
    lines.append("```")
    lines.append("")
    lines.append("## 占位符 BLOCK 明细（前 20 条）")
    lines.append("")
    lines.append("```")
    lines.append(_render_scan_block(scan))
    lines.append("```")
    return "\n".join(lines) + "\n"


def _render_scan_block(scan: Any) -> str:
    if not scan.block:
        return "无"
    out = []
    for h in scan.block[:20]:
        out.append(f"段{h.para_no:<5} …{h.context}…")
    return "\n".join(out)


@register_stage("delivery_check")
class DeliveryCheckStage(Stage):
    """成稿交付检查（占位符 / 附表表头 / 交付前六项）。非阻断。"""

    name = "delivery_check"
    blocking = False

    def __init__(self, max_pages: int = 330, skip_pages: bool = False) -> None:
        self.max_pages = max_pages
        self.skip_pages = skip_pages

    def should_run(self, ctx: StageContext) -> bool:
        result_path = ctx.get("result_path")
        if not _flag(ctx.req, "enable_delivery_check", True):
            return False
        return bool(result_path) and Path(result_path).exists()

    def run(self, ctx: StageContext) -> None:
        result_path = ctx.get("result_path")
        max_pages = _flag(ctx.req, "delivery_check_max_pages", self.max_pages)
        skip_pages = bool(_flag(ctx.req, "delivery_check_skip_pages", self.skip_pages))

        res = build_delivery_check(
            result_path, max_pages=int(max_pages), skip_pages=skip_pages
        )

        md_path = aux_path(ctx, result_path, "_交付前检查.md")
        if md_path is None:
            res["note"] = "emit_auxiliary=False：未落盘 Markdown（结果仍在 ctx['delivery_check']）"
        else:
            Path(md_path).parent.mkdir(parents=True, exist_ok=True)
            Path(md_path).write_text(res["markdown"], encoding="utf-8")
            res["markdown_path"] = str(md_path)

        ctx.set("delivery_check", res)


def register_delivery_check() -> None:
    """把 DeliveryCheckStage 显式登记进注册表（插件 opt-in）。幂等。"""
    register_stage("delivery_check")(DeliveryCheckStage)
    return None


def append_delivery_check(orchestrator: PipelineOrchestrator, *,
                          max_pages: int = 330,
                          skip_pages: bool = False) -> PipelineOrchestrator:
    """把 DeliveryCheckStage 追加到已有管线的末尾（需先 register_delivery_check）。

    ⚠️ 必须排在**所有改写 docx 的 Stage 之后**（格式硬化 / 元数据清洗 / 页数实测），
    否则检查的是中间态而不是交付态。
    """
    register_delivery_check()
    orchestrator.register(
        DeliveryCheckStage(max_pages=max_pages, skip_pages=skip_pages)
    )
    return orchestrator
