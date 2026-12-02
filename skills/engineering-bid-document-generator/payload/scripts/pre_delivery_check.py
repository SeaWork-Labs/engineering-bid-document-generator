# -*- coding: utf-8 -*-
"""交付前检查（P0-2）：六项机检，任一 FAIL 拒绝交付（rc≠0）。

## 为什么需要它

2026-10-25 托育项目一夜出三个事故，**每一个都是"没人机检"造成的**：

| 事故 | 本模块对应检查 |
|---|---|
| 431 页废稿与终稿并列在交付目录 | ② 交付清单 ↔ 磁盘双向核对 |
| 交付稿残留 342 处「待核实」，自检却报"过程性文字 0 处 ✔" | ③ 占位符模式扫描（移植自 `placeholder_scan`） |
| 稿内写"图件另附"，但图根本不存在 | ④ 承诺句 ↔ 图件存在性核对 |
| 页数靠模型估算，报 299.6 实测 431 | ① COM 实测页数（不用估算） |
| 同一参数前后不一致（项目经理 10 年 vs 5 年） | ⑤ 全文参数一致性（启发式，WARN 级） |
| 附表表头被"顺手规范化"（额定功率(KW) / 面积(㎡)） | ⑥ 附表表头 ↔ 招标原文常量（逐字） |

## 六项与判定

| # | 检查项 | 通过条件 | 不通过的后果 |
|---|---|---|---|
| ① | COM 实测页数 | ≤ 上限（默认 330） | FAIL |
| ② | 交付清单 ↔ 磁盘（含**交付唯一性**：无清单时目录只许 1 个**docx**并列） | 双向一致 | FAIL |
| ③ | 占位符 | BLOCK = 0 | FAIL |
| ④ | 承诺句 | PROMISE = 0 **或** 图件存在 | FAIL |
| ⑤ | 参数一致性 | 同一指标只有一个值 | WARN（启发式，易误报，不阻塞） |
| ⑥ | 附表表头（招标原文逐字） | 每张附表表头与常量一致 | FAIL（表头改动属实质性偏差）；无附表 → SKIP |

**交付物口径**：只认 `.docx`。交付目录里的 `招标文件.pdf`、`评分标准.pdf` 是**输入件**，
不是产物 —— 把它们算作交付物会让「唯一性」报假 FAIL。确属交付物的 pdf 必须在
交付清单里**显式列出**，才计入双向核对。

**取不到页数时记 UNMEASURED，不记 PASS** —— 按防跑偏框架 S5：
未测写「未测」，禁止写「通过」。

## 用法

    python scripts/pre_delivery_check.py 交付目录/
    python scripts/pre_delivery_check.py 标书.docx --max-pages 330
    python scripts/pre_delivery_check.py 交付目录/ --json
    python scripts/pre_delivery_check.py 标书.docx --skip-pages   # 无 COM 环境
    python scripts/pre_delivery_check.py 服务类标.docx --no-headers  # 无附表，跳过第 6 项

退出码：任一 FAIL → 1；否则 0。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

_HERE = Path(__file__).resolve().parent
_ROOT = _HERE.parent
for _p in (_ROOT, _HERE):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

import placeholder_scan as PS  # noqa: E402
import check_table_headers as CTH  # noqa: E402

#: 交付目录里视为"交付物"的扩展名 —— **只认 .docx**。
#: `.pdf` 不算：交付目录常同时放 `招标文件.pdf` / `评分标准.pdf`（输入件），
#: 一律计入会让「交付唯一性」报假 FAIL（实测：1 个终稿 + 1 个招标 pdf = 2 个并列 FAIL）。
#: 确属交付物的 pdf 必须在交付清单里显式列出才计入，见 `_iter_deliverables()`。
DELIVERABLE_EXTS = {".docx"}
#: 交付清单可以"认领"的扩展名（pdf 附件；不列 = 不当交付物）
LISTABLE_EXTS = {".docx", ".pdf"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".svg"}

#: 参数一致性检查的指标模式（启发式，WARN 级）。
#: ⚠️ 必须**锚定指标名**，不能只抓"数字+单位"——否则"养护 7 天""提前 3 天"
#: 都会被算成工期，实测一瞬间报出 74 个不同值，直接变成告警疲劳。
_METRIC_PATTERNS: dict[str, re.Pattern] = {
    "工期": re.compile(
        # 负向排除：「净工期 28 天」「设计工期 75 天」「分项/阶段/剩余工期」都是**局部**工期，
        # 不是总工期。不排除时实测一次报出 3 个不同值（真值只有 180），变成假告警。
        r"(?<!净)(?<!设计)(?<!分项)(?<!阶段)(?<!剩余)"
        r"(?:总工期|计划工期|合同工期|施工工期|工期(?:为|：|:))\s*(?:为|是|：|:)?\s*(\d{2,4})\s*(?:个)?(?:日历)?天"
    ),
    "建筑面积": re.compile(
        r"(?:总建筑面积|建筑面积(?:为|：|:))\s*(?:为|是|：|:)?\s*([\d,]+(?:\.\d+)?)\s*(?:㎡|m2|平方米)"
    ),
    "投资额": re.compile(
        r"(?:总投资|投资额|合同价|中标价)(?:为|：|:)\s*(?:为|是|：|:)?\s*([\d,]+(?:\.\d+)?)\s*万元"
    ),
    "托位数": re.compile(r"(?:托位数|托位数量|设置托位)\s*(?:为|：|:)?\s*(\d{1,4})\s*(?:个)?托位"),
}


@dataclass
class CheckItem:
    """一项检查结果。"""

    no: int
    name: str
    status: str          # PASS / FAIL / WARN / UNMEASURED / SKIP
    detail: str

    @property
    def ok(self) -> bool:
        return self.status in ("PASS", "WARN", "SKIP")

    def as_dict(self) -> dict:
        return {"no": self.no, "name": self.name, "status": self.status, "detail": self.detail}


@dataclass
class Report:
    target: str
    items: list[CheckItem] = field(default_factory=list)

    @property
    def failed(self) -> list[CheckItem]:
        return [i for i in self.items if i.status == "FAIL"]

    @property
    def verdict(self) -> str:
        return "FAIL" if self.failed else "PASS"

    def as_dict(self) -> dict:
        return {
            "target": self.target,
            "verdict": self.verdict,
            "failed": len(self.failed),
            "items": [i.as_dict() for i in self.items],
        }


# ---------------------------------------------------------------- ① 页数


def check_pages(docx: Path, max_pages: int, skip: bool = False) -> CheckItem:
    """COM 实测页数（不用估算值 —— 估算模型本轮两轮都失准）。"""
    if skip:
        return CheckItem(1, "页数（COM 实测）", "SKIP", "按 --skip-pages 跳过")
    try:
        import page_metrics as PM

        pages, reason = PM.real_page_count_with_reason(str(docx))
    except Exception as exc:  # noqa: BLE001
        return CheckItem(1, "页数（COM 实测）", "UNMEASURED", f"取不到：{exc}")
    if pages is None:
        return CheckItem(1, "页数（COM 实测）", "UNMEASURED", f"取不到：{reason or '未知原因'}")
    if pages > max_pages:
        return CheckItem(1, "页数（COM 实测）", "FAIL", f"{pages} 页 > 上限 {max_pages} 页")
    return CheckItem(1, "页数（COM 实测）", "PASS", f"{pages} 页 ≤ 上限 {max_pages} 页")


# ---------------------------------------------------------------- ② 清单双向


def _iter_deliverables(target_dir: Path, listed: set[str] | None = None) -> list[Path]:
    """交付目录下的交付物（排除 _old/、隐藏文件、锁文件）。

    `docx` 无条件算交付物；`pdf` **只有出现在 `listed`（交付清单）里才计入** ——
    目录里躺着的招标文件/评分标准是输入件，不是产物。
    """
    out: list[Path] = []
    for p in sorted(target_dir.iterdir()):
        if p.is_dir():
            continue
        if p.name.startswith(("_", "~$", ".")):
            continue
        ext = p.suffix.lower()
        if ext in DELIVERABLE_EXTS or (ext in LISTABLE_EXTS and listed and p.name in listed):
            out.append(p)
    return out


def check_manifest(target_dir: Path | None, docx: Path | None, manifest: Path | None) -> CheckItem:
    """交付清单 ↔ 磁盘双向核对。

    - 清单里提到的每个文件 → 必须存在；
    - 目录里每个 **docx**（及清单显式列出的 pdf）→ 必须在清单里出现。
    """
    if target_dir is None:
        return CheckItem(2, "交付清单双向核对", "SKIP", "目标是单个文件，无目录可核")
    if manifest is None:
        candidates = sorted(target_dir.glob("*交付清单*.md"))
        manifest = candidates[0] if candidates else None
    if manifest is None or not Path(manifest).exists():
        found = [p.name for p in _iter_deliverables(target_dir)]
        # 无清单时按"有没有歧义"判：只有 1 个交付物 → 不存在交错稿风险，可 PASS；
        # 多个并列 → 必须靠清单声明谁是终稿，否则就是"431 页废稿与终稿并列"那个事故。
        #
        # P0-3（交付唯一性）：本分支就是「目录内终稿唯一」规则的落地点 ——
        # 交付目录只允许一个终稿并列，多一个 docx 即视为废稿混交，直接 FAIL。
        # 不另立 `check_docx_uniqueness`：结论、判据、口径与此处完全同一份，
        # 拆成两项只会让同一次事故报两条 FAIL。清单**显式登记**多个交付物
        # （如技术标+商务标）属已声明场景，只有本分支（无清单）才是"谁都不认领"的混交。
        if len(found) <= 1:
            return CheckItem(
                2, "交付清单双向核对", "PASS",
                f"唯一性通过：目录内仅 1 个交付物（{found[0] if found else '无'}），"
                f"无并列废稿；建议后续补交付清单",
            )
        return CheckItem(
            2, "交付清单双向核对", "FAIL",
            f"唯一性未通过：未找到交付清单，而目录内有 {len(found)} 个交付物并列：{found}，"
            f"无法判定谁是终稿（废稿混交）",
        )

    text = Path(manifest).read_text(encoding="utf-8", errors="ignore")
    listed = set(re.findall(r"[\w\u4e00-\u9fa5（）()\-．.]+\.(?:docx|pdf)", text, re.I))
    # pdf 只有被清单显式认领才算交付物 → 传 listed 进去；未被认领的 pdf 不参与"多文件并列"
    on_disk = _iter_deliverables(target_dir, listed)
    disk_names = {p.name for p in on_disk}
    missing = sorted(n for n in listed if n not in disk_names)
    unlisted = sorted(n for n in disk_names if n not in listed)

    problems: list[str] = []
    if missing:
        problems.append(f"清单里有、磁盘上没有：{missing}")
    if unlisted:
        problems.append(f"磁盘上有、清单里没列：{unlisted}")
    if problems:
        return CheckItem(2, "交付清单双向核对", "FAIL", "；".join(problems))
    return CheckItem(2, "交付清单双向核对", "PASS", f"清单与磁盘一致（{len(disk_names)} 个交付物）")


# ---------------------------------------------------------------- ③④ 复用扫描器


def check_placeholders(docx: Path) -> tuple[CheckItem, PS.Result | None]:
    try:
        res = PS.scan_file(docx)
    except Exception as exc:  # noqa: BLE001
        return CheckItem(3, "占位符", "UNMEASURED", f"扫描失败：{exc}"), None
    n_block, n_warn = len(res.block), len(res.warn)
    if n_block:
        kinds = res.by_kind()
        return (
            CheckItem(3, "占位符", "FAIL", f"BLOCK {n_block} 处（须为 0）：{kinds}"),
            res,
        )
    return (
        CheckItem(3, "占位符", "PASS", f"BLOCK 0；WARN {n_warn} 处已登记（合法行文）"),
        res,
    )


def check_promises(docx: Path, res: PS.Result | None, target_dir: Path | None) -> CheckItem:
    """承诺句必须有对应图件，否则是文实不符。"""
    if res is None:
        return CheckItem(4, "承诺句 ↔ 图件", "UNMEASURED", "依赖第 3 项扫描结果，未取得")
    n = len(res.promises)
    if n == 0:
        return CheckItem(4, "承诺句 ↔ 图件", "PASS", "无「另附/见图」承诺句")

    # 有承诺句 → 必须有图
    search_dir = target_dir or docx.parent
    images = [
        p.name for p in search_dir.rglob("*")
        if p.is_file() and p.suffix.lower() in IMAGE_EXTS and "_old" not in p.parts
    ]
    if images:
        return CheckItem(
            4, "承诺句 ↔ 图件", "PASS", f"{n} 处承诺句，目录有图件 {len(images)} 个"
        )
    samples = "；".join(h.context[:40] for h in res.promises[:2])
    return CheckItem(
        4, "承诺句 ↔ 图件", "FAIL",
        f"{n} 处承诺句但**目录内无任何图件** —— 文实不符。示例：{samples}",
    )


# ---------------------------------------------------------------- ⑤ 参数一致性


def check_consistency(docx: Path) -> CheckItem:
    """同一指标全文只允许一个值（启发式，WARN 级）。"""
    try:
        phrases = PS.docx_paragraphs(docx)
    except Exception as exc:  # noqa: BLE001
        return CheckItem(5, "参数一致性", "UNMEASURED", f"读取失败：{exc}")

    text = "\n".join(phrases)
    issues: list[str] = []
    for metric, pat in _METRIC_PATTERNS.items():
        values = {m.group(1).replace(",", "") for m in pat.finditer(text)}
        # 过滤明显噪声：空值 / 过短（如"3 天"占位）
        values = {v for v in values if v and len(v) >= 2}
        if len(values) > 1:
            issues.append(f"{metric} 出现 {len(values)} 个不同值：{sorted(values)}")

    if issues:
        return CheckItem(5, "参数一致性", "WARN", "；".join(issues) + "（启发式，需人工确认）")
    return CheckItem(5, "参数一致性", "PASS", "未发现同一指标多值")


# ---------------------------------------------------------------- ⑥ 附表表头


def check_headers(docx: Path, skip: bool = False) -> CheckItem:
    """附表表头 ↔ 招标原文常量（`table_data.TENDER_HDRS_APPENDIX_*`，逐字）。

    表头被"顺手规范化"（「额定功率(KW)」/「面积(㎡)」）属**实质性偏差** —— 评标
    逐列核对时直接判不响应，所以是 FAIL 不是 WARN。
    服务类标没有附表 → SKIP，不报错（不制造假红灯）。
    """
    if skip:
        return CheckItem(6, "附表表头（招标原文逐字）", "SKIP", "按 --no-headers 跳过")
    try:
        # allow_missing=True：缺表记 SKIP（服务类标本就没有附表），
        # 第 6 项只对「表头被改」判 FAIL —— 缺内容是别的检查项的事，不在这里造红灯。
        results = CTH.audit(docx, allow_missing=True)
    except Exception as exc:  # noqa: BLE001
        return CheckItem(6, "附表表头（招标原文逐字）", "UNMEASURED", f"校验失败：{exc}")

    bad = [r for r in results if r.status == "FAIL"]
    if bad:
        detail = "；".join(f"{r.label} → {r.detail}" for r in bad[:3])
        return CheckItem(
            6, "附表表头（招标原文逐字）", "FAIL",
            f"{len(bad)} 张附表表头与招标原文不一致（实质性偏差）：{detail}",
        )
    good = [r for r in results if r.status == "PASS"]
    if not good:
        return CheckItem(
            6, "附表表头（招标原文逐字）", "SKIP", "未找到附表（服务类标无需附表），跳过"
        )
    missing = [r.num for r in results if r.status == "SKIP"]
    tail = f"；缺表未校 {len(missing)} 张：{missing}" if missing else ""
    return CheckItem(
        6, "附表表头（招标原文逐字）", "PASS", f"{len(good)} 张附表表头逐字一致{tail}"
    )


# ---------------------------------------------------------------- 汇总


def run(
    target: str,
    max_pages: int = 330,
    manifest: str | None = None,
    skip_pages: bool = False,
    skip_headers: bool = False,
) -> Report:
    """跑完六项检查。"""
    p = Path(target)
    if not p.exists():
        raise FileNotFoundError(p)

    target_dir = p if p.is_dir() else None
    if p.is_dir():
        docxs = sorted(x for x in p.iterdir() if x.suffix.lower() == ".docx"
                       and not x.name.startswith(("_", "~$", ".")))
        if not docxs:
            raise FileNotFoundError(f"{p} 下没有 docx")
        docx = docxs[0]
    else:
        docx = p

    rep = Report(target=str(p))
    rep.items.append(check_pages(docx, max_pages, skip=skip_pages))
    rep.items.append(check_manifest(target_dir, docx, Path(manifest) if manifest else None))

    item3, res = check_placeholders(docx)
    rep.items.append(item3)
    rep.items.append(check_promises(docx, res, target_dir))
    rep.items.append(check_consistency(docx))
    rep.items.append(check_headers(docx, skip=skip_headers))
    return rep


def render(rep: Report) -> str:
    lines = [f"交付前检查 · {Path(rep.target).name}", ""]
    icon = {"PASS": "PASS", "FAIL": "FAIL", "WARN": "WARN", "UNMEASURED": "未测", "SKIP": "跳过"}
    for it in rep.items:
        lines.append(f"  [{icon.get(it.status, it.status):<4}] {it.no} {it.name}：{it.detail}")
    lines.append("")
    if rep.failed:
        lines.append(f"  结论：FAIL —— {len(rep.failed)} 项未通过，拒绝交付")
    else:
        unmeasured = [i.name for i in rep.items if i.status == "UNMEASURED"]
        tail = f"（未测：{unmeasured}）" if unmeasured else ""
        lines.append(f"  结论：PASS{tail}")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description=(
            "交付前六项机检（页数 / 清单双向 / 占位符 / 承诺句 / 参数一致性 / 附表表头）"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    ap.add_argument("target", help="交付目录 或 单个 docx")
    ap.add_argument("--max-pages", type=int, default=330, help="页数上限（默认 330）")
    ap.add_argument("--manifest", help="交付清单 .md 路径（默认在目录里自动找）")
    ap.add_argument("--skip-pages", action="store_true", help="跳过 COM 页数实测")
    ap.add_argument("--no-headers", action="store_true", help="跳过第 6 项附表表头校验")
    ap.add_argument("--json", action="store_true", help="输出 JSON")
    args = ap.parse_args(argv)

    rep = run(args.target, args.max_pages, args.manifest, args.skip_pages, args.no_headers)
    print(json.dumps(rep.as_dict(), ensure_ascii=False, indent=2) if args.json else render(rep))
    return 1 if rep.failed else 0


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
