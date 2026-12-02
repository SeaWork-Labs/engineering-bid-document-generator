#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""事实台账校验 —— 交付前卡住「无来源 / 推算可追责事实 / 口径打架」的条目。

## 为什么需要它

`fact_ledger.FactLedger.audit()` 会算出问题清单，但没有人会在交付前手动调用。
本脚本是那道闸门：台账里有 BLOCK 就返回 1，出稿流程据此阻断。

## 用法

    python scripts/check_fact_ledger.py 台账.json
    python scripts/check_fact_ledger.py 台账.json --docx 成稿.docx
    python scripts/check_fact_ledger.py 台账.json --docx 成稿.docx --strict-docx

`--docx` 会从成稿正文/表格里抽出「数字 + 单位」的词元（180 日历天、3358.28 ㎡…），
与台账登记的值比对：

  · 默认 → 未登记的数字记 **WARN**（抽取是启发式的，日期/序号会误伤，不能一票否决）；
  · `--strict-docx` → 未登记的数字升为 **BLOCK**（"正文与台账同源"的硬口径验收用）。

退出码：
    0 = 无 BLOCK（WARN 不阻断）
    1 = 有 BLOCK（无来源 / 来源类型非法 / 值冲突 / 可追责事实被推算）
    2 = 入参或文件错误
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from fact_ledger import (  # noqa: E402
    LEVEL_BLOCK,
    LEVEL_WARN,
    FactLedger,
    SOURCE_LABELS,
)

#: 正文里的「数字 + 单位」词元（长单位在前，避免「日历天」被「天」截断）
_NUM_UNIT_RE = re.compile(
    r"\d+(?:\.\d+)?\s*(?:个?日历天|日历日|天|㎡|m²|m2|平方米|m³|立方米|吨|台|套|人|项|米|mm|kW|KW|%)"
)

_UNIT_ALIASES = (
    ("平方米", "㎡"),
    ("m2", "㎡"),
    ("m²", "㎡"),
    ("立方米", "m³"),
    ("日历日", "日历天"),
)


def _squash(text: str) -> str:
    """去全部空白 + 小写，用于值比对（展示值原样保留）。"""
    return re.sub(r"\s+", "", str(text or "")).casefold()


def _canon_unit(text: str) -> str:
    s = _squash(text)
    for src, dst in _UNIT_ALIASES:
        s = s.replace(src.casefold(), dst.casefold())
    return s


def load_ledger(path: Path) -> FactLedger:
    """读取台账 JSON；格式错直接抛 ValueError（CLI 映射为 rc=2）。"""
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ValueError(f"台账不是合法 JSON：{exc}") from exc
    return FactLedger.from_json(data)


def iter_docx_text(path: Path):
    """按文档顺序产出正文段落与表格单元格文本。"""
    from docx import Document

    doc = Document(str(path))
    for paragraph in doc.paragraphs:
        yield paragraph.text
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                yield cell.text


def extract_number_tokens(path: Path) -> list[str]:
    """从 docx 抽「数字 + 单位」词元（去重、按出现顺序）。"""
    tokens: list[str] = []
    seen: set[str] = set()
    for text in iter_docx_text(path):
        for match in _NUM_UNIT_RE.finditer(text or ""):
            token = match.group(0).strip()
            key = _canon_unit(token)
            if key and key not in seen:
                seen.add(key)
                tokens.append(token)
    return tokens


def uncovered_tokens(ledger: FactLedger, tokens: list[str]) -> list[str]:
    """返回台账里找不到出处的词元（值比对：词元须出现在某条登记的 value 内）。"""
    corpus = [_canon_unit(fact.value) for fact in ledger]
    missing: list[str] = []
    for token in tokens:
        key = _canon_unit(token)
        if not any(key in value for value in corpus if value):
            missing.append(token)
    return missing


def audit(ledger_path: Path, docx_path: Path | None = None,
          strict_docx: bool = False) -> list[str]:
    """汇总台账自检 + 正文比对的问题清单（不打印，供调用方消费）。"""
    ledger = load_ledger(ledger_path)
    problems = ledger.audit()

    if docx_path is not None:
        missing = uncovered_tokens(ledger, extract_number_tokens(docx_path))
        level = LEVEL_BLOCK if strict_docx else LEVEL_WARN
        for token in missing:
            problems.append(
                f"[{level}] 正文数字「{token}」未在台账登记"
                f"（正文/技术偏离表/附图须共用同一份台账）"
            )
    return problems


def check(ledger_path: Path, docx_path: Path | None = None,
          strict_docx: bool = False) -> int:
    """CLI 用：打印问题清单并返回退出码。"""
    ledger = load_ledger(ledger_path)
    problems = audit(ledger_path, docx_path, strict_docx)

    counts = ledger.count_by_source()
    summary = " / ".join(
        f"{SOURCE_LABELS[t]} {counts.get(t, 0)}" for t in SOURCE_LABELS
    )

    print(f"事实台账校验：{ledger_path}")
    print(f"登记条目：{len(ledger)}（{summary}）")
    if docx_path is not None:
        print(f"正文比对：{docx_path}{'（strict）' if strict_docx else ''}")
    print("-" * 70)

    blocks = [p for p in problems if p.startswith(f"[{LEVEL_BLOCK}]")]
    warns = [p for p in problems if p.startswith(f"[{LEVEL_WARN}]")]
    for line in blocks + warns:
        print(line)

    print("-" * 70)
    if blocks:
        print(f"❌ BLOCK {len(blocks)} 条 / WARN {len(warns)} 条 —— 台账未通过，"
              f"相关条目不得进正文")
        return 1
    if warns:
        print(f"✅ 无 BLOCK（WARN {len(warns)} 条待人工确认）")
        return 0
    print("✅ 台账全部条目有来源，无冲突")
    return 0


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description="事实台账校验：无来源 / 来源类型非法 / 值冲突 / 可追责事实被推算 → BLOCK")
    ap.add_argument("ledger", help="台账 JSON（fact_ledger.FactLedger.to_json() 的产物）")
    ap.add_argument("--docx", default=None, help="成稿 docx：抽出正文数字与台账比对")
    ap.add_argument("--strict-docx", action="store_true",
                    help="正文里未登记的数字升为 BLOCK（默认只 WARN）")
    args = ap.parse_args(argv)

    ledger_path = Path(args.ledger)
    if not ledger_path.is_file():
        print(f"✗ 台账不存在：{ledger_path}")
        return 2
    docx_path = Path(args.docx) if args.docx else None
    if docx_path is not None and not docx_path.is_file():
        print(f"✗ 成稿不存在：{docx_path}")
        return 2

    try:
        return check(ledger_path, docx_path, args.strict_docx)
    except ValueError as exc:
        print(f"✗ {exc}")
        return 2
    except Exception as exc:  # noqa: BLE001
        print(f"✗ 校验失败（{type(exc).__name__}: {exc}）")
        return 2


if __name__ == "__main__":
    sys.exit(main())
