#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""附表表头校验 —— 比对成稿 docx 的表头与招标文件原文常量（P1-2）。

## 为什么需要它

历史交付稿确认附表表头是否被改动，靠人肉逐列核对 3 页招标原文。
一次「顺手规范化」就可能把「额定功率（KW）」写成「额定功率(KW)」、
把「面 积（m2）」写成「面积(㎡)」—— 逐字口径没人守，就是每次全靠眼睛。

本脚本把口径固化在 `table_data.TENDER_HDRS_APPENDIX_*`（唯一来源），
逐张比对 docx 表头；改一个字即 FAIL。

## 用法

    python scripts/check_table_headers.py 成稿.docx
    python scripts/check_table_headers.py 成稿.docx --table 2.1 --table 2.6
    python scripts/check_table_headers.py 成稿.docx --allow-missing   # 缺表不算错

退出码：
    0 = 全部一致
    1 = 表头不一致 / 附表缺失（交付阻断）
    2 = 入参或文件错误

## 定位方式

先按「表号 + 标题」找附表标题段，取其后的第一张表（generator.py 的
`render_table()` 就是这个顺序）；标题没命中时，退化为按表头内容匹配。
"""
from __future__ import annotations

import argparse
import sys
from dataclasses import dataclass, field
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from docx import Document                      # noqa: E402
from docx.table import Table                   # noqa: E402
from docx.text.paragraph import Paragraph      # noqa: E402

from table_data import APPENDIX_TABLE_SPECS    # noqa: E402


def _norm(text: str) -> str:
    """归一化：去首尾空白、去行内换行；**保留词内空格**（「用 途」的空格是原文口径）。"""
    s = str(text or '')
    for ch in ('\u00a0', '\u3000'):
        s = s.replace(ch, ' ')
    s = s.replace('\r', '').replace('\n', '')
    return s.strip()


def iter_body(doc):
    """按文档顺序产出 ('p', Paragraph) / ('tbl', Table)。"""
    for child in doc.element.body.iterchildren():
        tag = child.tag.rsplit('}', 1)[-1]
        if tag == 'p':
            yield 'p', Paragraph(child, doc)
        elif tag == 'tbl':
            yield 'tbl', Table(child, doc)


def header_row(table: Table) -> list[str]:
    """表头行的单元格文本（单行表头；空表返回 []）。"""
    if not table.rows:
        return []
    return [_norm(c.text) for c in table.rows[0].cells]


def find_table(items, spec: dict) -> tuple[Table | None, str]:
    """定位某张附表：优先「表号+标题」段落后第一张表，退化按表头内容匹配。"""
    num = spec.get('_num', '')
    title = spec.get('title', '')
    expected = [_norm(h) for h in spec['docx_hdrs']]

    for i, (kind, obj) in enumerate(items):
        if kind != 'p':
            continue
        text = _norm(obj.text)
        if not text or not text.startswith(num):
            continue
        if title and (title in text or spec['appendix'] in text):
            for kind2, obj2 in items[i + 1:]:
                if kind2 == 'tbl':
                    return obj2, '按标题定位'
                if kind2 == 'p' and _norm(obj2.text).startswith(num):
                    break  # 撞到下一张附表标题 → 本表缺失
            return None, '标题存在但其后无表格'

    for kind, obj in items:
        if kind == 'tbl' and header_row(obj) == expected:
            return obj, '按表头内容定位'
    return None, '未找到'


def diff_headers(expected: list[str], actual: list[str]) -> list[str]:
    """逐列比对，返回人可读的差异行（空 = 一致）。"""
    problems: list[str] = []
    if len(expected) != len(actual):
        problems.append(f'列数：期望 {len(expected)} 列，实际 {len(actual)} 列')
    for i in range(max(len(expected), len(actual))):
        exp = expected[i] if i < len(expected) else '<缺列>'
        got = actual[i] if i < len(actual) else '<缺列>'
        if exp != got:
            problems.append(f'  [{i}] 期望「{exp}」 实际「{got}」')
    return problems


@dataclass
class TableResult:
    """单张附表的表头比对结果（供 CLI 打印与 `pre_delivery_check` 第 6 项消费）。"""

    num: str
    label: str
    status: str                                    # PASS / FAIL / SKIP（缺表且允许缺）
    how: str = ''
    problems: list[str] = field(default_factory=list)

    @property
    def detail(self) -> str:
        if self.status == 'FAIL':
            return '；'.join(p.strip() for p in self.problems) or '表头不一致'
        return self.how


def audit(docx_path: Path, only: list[str] | None = None,
          allow_missing: bool = False) -> list[TableResult]:
    """逐表比对表头，**不打印**，返回结构化结果（唯一来源 = table_data 常量）。

    `allow_missing=True` 时缺表记 SKIP；否则缺表记 FAIL。
    """
    doc = Document(str(docx_path))
    items = list(iter_body(doc))

    keys = list(only) if only else list(APPENDIX_TABLE_SPECS)
    unknown = [k for k in keys if k not in APPENDIX_TABLE_SPECS]
    if unknown:
        raise ValueError(f'不认识的表号：{unknown}（可选：{list(APPENDIX_TABLE_SPECS)}）')

    results: list[TableResult] = []
    for num in keys:
        spec = dict(APPENDIX_TABLE_SPECS[num])
        spec['_num'] = num
        table, how = find_table(items, spec)
        label = f'{spec["appendix"]}｜{num} {spec["title"]}'

        if table is None:
            if allow_missing:
                results.append(TableResult(num, label, 'SKIP', how))
            else:
                results.append(
                    TableResult(num, label, 'FAIL', how, [f'未找到该附表（{how}）'])
                )
            continue

        actual = header_row(table)
        problems = diff_headers([_norm(h) for h in spec['docx_hdrs']], actual)
        if problems:
            results.append(TableResult(num, label, 'FAIL', how, problems))
        else:
            results.append(TableResult(num, label, 'PASS', f'{how}，{len(actual)} 列'))
    return results


def check(docx_path: Path, only: list[str] | None = None,
          allow_missing: bool = False) -> int:
    """CLI 用：打印逐表结论并返回退出码（0 一致 / 1 不一致或缺表 / 2 入参错）。"""
    try:
        results = audit(docx_path, only, allow_missing)
    except ValueError as exc:
        print(f'✗ {exc}')
        return 2

    print(f'附表表头校验：{docx_path}')
    print(f'口径来源：table_data.TENDER_HDRS_APPENDIX_*（招标原文，逐字）')
    print('-' * 70)

    failed = 0
    checked = 0
    for res in results:
        if res.status == 'SKIP':
            print(f'… {res.label}：缺表（--allow-missing 已跳过）：{res.how}')
            continue
        if res.status == 'PASS':
            checked += 1
            print(f'✓ {res.label}（{res.how}）')
            continue
        failed += 1
        print(f'✗ {res.label}（{res.how}）')
        for p in res.problems:
            print(f'    {p}')
        print(f'    原文表头：{list(APPENDIX_TABLE_SPECS[res.num]["tender_hdrs"])}')

    print('-' * 70)
    if failed:
        print(f'❌ {failed} 张附表表头与招标原文不一致（比对 {checked} 张）')
        return 1
    print(f'✅ 全部一致（比对 {checked} 张）')
    return 0


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description='附表表头校验：比对成稿 docx 与招标原文表头常量（逐字）')
    ap.add_argument('docx', help='生成的标书 docx')
    ap.add_argument('--table', action='append', default=None,
                    help='只校验指定表号（可多次，如 --table 2.1 --table 2.6）')
    ap.add_argument('--allow-missing', action='store_true',
                    help='附表缺失时只提示、不判失败（服务类成稿用）')
    args = ap.parse_args(argv)

    path = Path(args.docx)
    if not path.is_file():
        print(f'✗ 文件不存在：{path}')
        return 2
    try:
        return check(path, args.table, args.allow_missing)
    except Exception as exc:  # noqa: BLE001
        print(f'✗ 校验失败（{type(exc).__name__}: {exc}）')
        return 2


if __name__ == '__main__':
    sys.exit(main())
