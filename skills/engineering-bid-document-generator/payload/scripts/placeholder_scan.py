# -*- coding: utf-8 -*-
"""占位符模式扫描器（P0-0）：用模式 + 变体清单替换枚举式词表。

背景：v11.0.1 的自检用枚举词表（`knowledge_base.py::_PLACEHOLDERS`），漏掉了正文里
实际使用的「（待核实）」，导致交付稿残留 348 处空洞却报「过程性文字 0 处 ✔」。
本模块用正则模式扫描，分 **BLOCK / WARN** 两级，同时避免两类失败：

1. **漏检**（枚举必然漏）—— 用模式同时覆盖裸形态与括号变体；
2. **告警疲劳**（全量 FAIL 会被整体忽略，又成假绿灯）—— 用 WARN 豁免合法行文。

判定口径
--------
- ``BLOCK``：真占位符，正文不允许出现，必须逐条落实或改写；
- ``WARN`` ：合法行文，仅登记、不判失败。两类：
  - 「待核实」的**元语言**用法（描述"我们约定这样标注"，本身不是空洞）；
  - 「待定」的**业务术语**用法（整改待定状态／待定区／待定事项）。

用法::

    python scripts/placeholder_scan.py 标书.docx
    python scripts/placeholder_scan.py 标书.docx --json
    python scripts/placeholder_scan.py 标书.docx --strict   # WARN 也算失败

退出码：``BLOCK > 0`` → 1；否则 0（``--strict`` 时 ``WARN > 0`` 也返回 1）。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree as ET

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# 各种引号形态（半角 / 全角 / 直角引号），元语言判定必须全部覆盖
_QUOTES = '"\u201c\u201d\u300c\u300d\u2018\u2019'

#: 「待核实」的元语言前导：紧邻其前的词形说明这是"描述用法"而非"待填值"。
#: 实测托育终稿 348 处中恰好 6 处命中（与人工分类一致）。
_META_PRE = re.compile(
    r"(?:标注[{q}]|标注|标[{q}]|按[{q}]|按)$".format(q=_QUOTES)
)

#: 「待定」的业务术语形态（后接这些词时属正常表述）
_PENDING_TERM = re.compile(r"待定(?:状态|区|事项|内容|工程|区域|的|项目)")

#: 无歧义的硬占位符，一律 BLOCK
_HARD = re.compile(r"TODO|FIXME|待补充|待填写|此处填写|XXXX+|xxxx+")

#: 「另附 / 见图」类承诺句（图件是否真实存在需另行核对，见 P0-0b）
_PROMISE = re.compile(r"另附|详见.{0,10}(?:附图|见图)|图件另附")

#: 单条上下文截取长度
_CTX = 34


@dataclass
class Hit:
    """一处命中。"""

    kind: str          # 待核实 / 待定 / 硬占位符 / 承诺句
    level: str         # BLOCK / WARN / PROMISE（承诺句单列，计入 P0-0b，不污染占位符判据）
    text: str          # 命中词
    context: str       # 前后文
    index: int         # 在所属段落内的字符偏移
    para_no: int       # 段序号（1-based）

    def as_dict(self) -> dict:
        return {
            "kind": self.kind,
            "level": self.level,
            "text": self.text,
            "context": self.context,
            "para_no": self.para_no,
            "index": self.index,
        }


@dataclass
class Result:
    """一次扫描的结果。"""

    path: str
    hits: list[Hit] = field(default_factory=list)

    @property
    def block(self) -> list[Hit]:
        return [h for h in self.hits if h.level == "BLOCK"]

    @property
    def warn(self) -> list[Hit]:
        return [h for h in self.hits if h.level == "WARN"]

    @property
    def promises(self) -> list[Hit]:
        """「另附 / 见图」类承诺句——真伪需结合图件核对（P0-0b），不计入 BLOCK/WARN。"""
        return [h for h in self.hits if h.level == "PROMISE"]

    def by_kind(self) -> dict[str, int]:
        out: dict[str, int] = {}
        for h in self.hits:
            out[h.kind] = out.get(h.kind, 0) + 1
        return out

    def as_dict(self) -> dict:
        return {
            "path": self.path,
            "block": len(self.block),
            "warn": len(self.warn),
            "promise": len(self.promises),
            "total": len(self.hits),
            "by_kind": self.by_kind(),
            "hits": [h.as_dict() for h in self.hits],
        }


# ---------------------------------------------------------------- 文本抽取


def docx_paragraphs(path: str | Path) -> list[str]:
    """按段落抽取 docx 文本（含表格内段落），**不做**单元格去重。

    计数口径说明：这里遍历的是 ``w:p``（段落），每个段落内的 ``w:t`` 拼接后再计数，
    因此**不会**出现 python-docx 遍历 ``table.rows/cells`` 时合并单元格被重复计入的问题
    （实测差 62 字符）。
    """
    with zipfile.ZipFile(path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    out: list[str] = []
    for p in root.iter("{%s}p" % _W_NS):
        text = "".join(t.text or "" for t in p.iter("{%s}t" % _W_NS))
        if text.strip():
            out.append(text)
    return out


def text_paragraphs(text: str) -> list[str]:
    """纯文本按行切段。"""
    return [ln for ln in text.splitlines() if ln.strip()]


# ---------------------------------------------------------------- 扫描核心


def _context(text: str, start: int, end: int) -> str:
    a = max(0, start - _CTX)
    b = min(len(text), end + _CTX)
    return text[a:b].replace("\n", " ")


def scan_paragraphs(paragraphs: list[str], path: str = "<text>") -> Result:
    """扫描段落列表，返回 :class:`Result`。"""
    res = Result(path=path)
    for para_no, text in enumerate(paragraphs, 1):
        # 1) 待核实：先判元语言（WARN），否则 BLOCK
        for m in re.finditer("待核实", text):
            pre = text[max(0, m.start() - 8):m.start()]
            level = "WARN" if _META_PRE.search(pre) else "BLOCK"
            res.hits.append(
                Hit("待核实", level, m.group(), _context(text, m.start(), m.end()), m.start(), para_no)
            )

        # 2) 待定：业务术语 → WARN，其余 → BLOCK
        for m in re.finditer("待定", text):
            tail = text[m.start():m.start() + 4]
            level = "WARN" if _PENDING_TERM.match(tail) else "BLOCK"
            res.hits.append(
                Hit("待定", level, m.group(), _context(text, m.start(), m.end()), m.start(), para_no)
            )

        # 3) 硬占位符：一律 BLOCK
        for m in _HARD.finditer(text):
            res.hits.append(
                Hit("硬占位符", "BLOCK", m.group(), _context(text, m.start(), m.end()), m.start(), para_no)
            )

        # 4) 承诺句：单列 PROMISE（真伪需结合图件核对，见 P0-0b）
        for m in _PROMISE.finditer(text):
            res.hits.append(
                Hit("承诺句", "PROMISE", m.group(), _context(text, m.start(), m.end()), m.start(), para_no)
            )
    return res


def scan_file(path: str | Path) -> Result:
    """按扩展名扫描 docx / md / txt。"""
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(p)
    if p.suffix.lower() == ".docx":
        paragraphs = docx_paragraphs(p)
    else:
        paragraphs = text_paragraphs(p.read_text(encoding="utf-8", errors="ignore"))
    return scan_paragraphs(paragraphs, path=str(p))


# ---------------------------------------------------------------- 报告


def render(res: Result, limit: int = 20) -> str:
    """渲染人读报告。"""
    lines: list[str] = []
    lines.append(f"占位符扫描 · {Path(res.path).name}")
    lines.append(f"  BLOCK {len(res.block):>4}   必须处理（正文不允许留空洞）")
    lines.append(f"  WARN  {len(res.warn):>4}   合法行文，仅登记")
    lines.append(f"  PROM  {len(res.promises):>4}   「另附/见图」承诺句，须核对图件是否存在（P0-0b）")
    lines.append(f"  ─────────")
    lines.append(f"  TOTAL {len(res.hits):>4}")
    if res.hits:
        lines.append("")
        lines.append("按类型：")
        for k, v in sorted(res.by_kind().items(), key=lambda kv: -kv[1]):
            lines.append(f"  {k:<8}{v:>5}")
    if res.block:
        lines.append("")
        lines.append(f"BLOCK 明细（前 {min(limit, len(res.block))} 条 / 共 {len(res.block)} 条）：")
        for h in res.block[:limit]:
            lines.append(f"  段{h.para_no:<5} …{h.context}…")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description="占位符模式扫描（BLOCK/WARN 两级）",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    ap.add_argument("target", help="待扫描文件（.docx / .md / .txt）")
    ap.add_argument("--json", action="store_true", help="输出 JSON")
    ap.add_argument("--strict", action="store_true", help="WARN 也视为失败")
    ap.add_argument("--limit", type=int, default=20, help="明细最多打印条数")
    args = ap.parse_args(argv)

    res = scan_file(args.target)
    if args.json:
        print(json.dumps(res.as_dict(), ensure_ascii=False, indent=2))
    else:
        print(render(res, limit=args.limit))

    if res.block:
        return 1
    if args.strict and res.warn:
        return 1
    return 0


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
