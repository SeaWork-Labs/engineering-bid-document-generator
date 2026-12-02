#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""模拟评委盲评（规则版）—— 逐条对照评分表判定标书能不能拿分。

**这是「规则版评估，非 LLM 判分」。** 不调用任何大模型，判定依据只有两条：
  1. 评分项原文措辞（名称 + 评分标准里的分项词）在标书里是否**逐字**出现；
  2. 命中内容落在哪个章节、第几段，篇幅是否撑得起该分值。

评标是「按条给分」：评委拿着评分表逐条找，找到就给分、找不到就丢分。
因此本脚本的输出不是"文档写得好不好"，而是**"评委照原文找得到吗"**——
这和真实丢分的原因（换个说法、写在别的章、篇幅薄到一眼看得出敷衍）一一对应。

CLI:
    python scripts/mock_evaluator.py --scoring 评分标准.docx --bid 技术标.docx
    python scripts/mock_evaluator.py --scoring 招标文件.pdf --bid 标书.docx --json out.json

退出码：0 = 正常输出；2 = 评分表读不出/识别不到评分项（不编数据，直接失败）。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

_ROOT_DIR = Path(__file__).resolve().parents[1]
if str(_ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(_ROOT_DIR))

import _package_shim  # noqa: E402,F401  —— 扁平化模块 → bid_core/bid_technical 虚拟包

from heading_utils import CN_H1_PREFIX, style_heading_level  # noqa: E402
from scoring_strategy import (  # noqa: E402
    _chars_per_page,
    allocate_char_budget,
    compute_reuse_rate,
    extract_tender_terms,
    parse_score_items,
)

# ────────────────────────────────────────────────────────────────
# 1. 读评分表（docx / pdf / txt）
# ────────────────────────────────────────────────────────────────

def _docx_text(path: Path) -> str:
    from docx import Document
    doc = Document(str(path))
    lines = [p.text for p in doc.paragraphs]
    for table in doc.tables:                     # 评分表常以表格呈现
        for row in table.rows:
            lines.append('  '.join(c.text.strip() for c in row.cells))
    return '\n'.join(lines)


def _pdf_text(path: Path) -> str:
    import pdfplumber
    with pdfplumber.open(str(path)) as pdf:
        return '\n'.join((page.extract_text() or '') for page in pdf.pages)


def load_scoring_items(path: str | Path) -> tuple[list[dict], str]:
    """读评分表 → (评分项列表, 来源说明)。

    识别不到任何「XXX（N分）」条目时返回 ``([], 原因)``，**绝不编造分值**。
    """
    p = Path(path)
    if not p.exists():
        return [], f'文件不存在：{p}'
    suffix = p.suffix.lower()
    try:
        if suffix == '.docx':
            text, how = _docx_text(p), 'docx 段落+表格'
        elif suffix == '.pdf':
            text, how = _pdf_text(p), 'pdf 文本层'
        else:
            text, how = p.read_text(encoding='utf-8', errors='ignore'), '纯文本'
    except Exception as exc:  # noqa: BLE001
        return [], f'读取失败（{type(exc).__name__}: {exc}）'

    items = parse_score_items(text)
    if not items:
        return [], (f'{how} 中未识别到「XXX（N分）」形式的评分项'
                    f'（共 {len(text)} 字）；可能是扫描件无文本层或分值在表格列中')
    return items, how


# ────────────────────────────────────────────────────────────────
# 2. 读标书 → 章节切分
# ────────────────────────────────────────────────────────────────

#: 中文序号一级标题（一、二、…）—— 样式锚定失败时的兜底
_NUM_H1_CN = re.compile(r'^[一二三四五六七八九十]{1,3}、\S{2,30}$')
#: 阿拉伯数字一级标题（1. / 1、）—— 只在「短且无句读」时认，
#: 否则正文里的「1、我司将严格落实…，并纳入…。」会被误判成章节（实测踩过）。
_NUM_H1_AR = re.compile(r'^\d{1,2}[.、](?!\d)\s*[^。，；：]{2,18}$')
#: 目录行特征：`1.1　概述`（点后接数字）或带制表符/省略号+页码
_TOC_LINE_RE = re.compile(r'[\t\.．]{2,}\s*\d+\s*$|^\d+[.、]\d+')


def split_chapters(docx_path: str | Path) -> tuple[list[dict], int]:
    """按一级标题切章，返回 (章节列表, 段落总数)。

    标题判定：样式名（锚定整串）→ ``w:outlineLvl`` → 中文序号正则，三级兜底。

    ⚠️ 2026-10-27 修复（模拟评委 0/15 归因时发现）：
    原实现**无论有没有样式化标题都用正则兜底**，结果把目录行 `1.1　概述` 和正文小节
    `1. 项目建设背景与定位` 全当成一级标题 —— 1699 段的成稿被切成 **337 章**，
    第一章只剩 189 字（实际 76,775 字），覆盖率被稀释约 **50 个百分点**，
    篇幅告警也全部误报。

    现在的规则：
      1. 整篇只要存在**样式化一级标题**（style 或 outlineLvl），就**只认样式**，不做正则兜底；
      2. 整篇没有任何样式标题（纯文本稿）才启用正则兜底；
      3. 正则本身也收紧：点号后紧跟数字（`1.1`）不算一级标题，目录行（含制表符/页码）不算。
    """
    from docx import Document
    from heading_utils import xml_para_heading_level

    doc = Document(str(docx_path))
    chapters: list[dict] = []
    current: dict | None = None

    # 先探一遍：整篇有没有样式化一级标题？有就不再依赖正则
    has_styled_h1 = any(
        (style_heading_level(p.style.name) or xml_para_heading_level(p._p)) == 1
        for p in doc.paragraphs
    )

    for idx, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        level = style_heading_level(para.style.name) or xml_para_heading_level(para._p)
        if (level is None and not has_styled_h1 and text and len(text) <= 40
                and not _TOC_LINE_RE.search(text)
                and (_NUM_H1_CN.match(text) or _NUM_H1_AR.match(text))):
            level = 1
        is_chapter = level == 1 and bool(text)

        if is_chapter:
            current = {'title': text, 'level': 1, 'paras': [], 'chars': 0}
            chapters.append(current)
            continue
        if current is None:
            current = {'title': '(卷首)', 'level': 1, 'paras': [], 'chars': 0}
            chapters.append(current)
        if text:
            current['paras'].append({'idx': idx, 'text': text})
            current['chars'] += len(text)

    for ch in chapters:
        ch['text'] = '\n'.join(p['text'] for p in ch['paras'])
    return chapters, len(doc.paragraphs)


# ────────────────────────────────────────────────────────────────
# 3. 逐条判定
# ────────────────────────────────────────────────────────────────

NAME_WEIGHT = 3          # 名称原词命中，权重高于评分标准里的分项词
HIT_COVERAGE = 0.5       # ≥50% 加权覆盖 → 命中
PARTIAL_COVERAGE = 0.2   # ≥20% → 部分命中


def _first_evidence(chapter: dict, terms: list[str]) -> dict:
    """在该章内定位最早出现原文词的段落。"""
    for para in chapter['paras']:
        for term in sorted(terms, key=len, reverse=True):
            if term in para['text']:
                return {'chapter_title': chapter['title'],
                        'para_index': para['idx'],
                        'snippet': para['text'][:60],
                        'term': term}
    return {'chapter_title': chapter['title'], 'para_index': -1,
            'snippet': chapter['paras'][0]['text'][:60] if chapter['paras'] else '',
            'term': ''}


def judge_item(item: dict, chapters: list[dict], char_target: float = 0) -> dict:
    """判定单条评分项在标书中的命中情况。"""
    terms = extract_tender_terms(item['name'], item.get('criteria', ''))
    name_terms = terms['name_terms']
    crit_terms = terms['criteria_terms']
    score = float(item['score'])
    total_weight = NAME_WEIGHT * len(name_terms) + len(crit_terms)

    best = None
    for ch in chapters:
        hay = f"{ch['title']}\n{ch['text']}"
        nh = [t for t in name_terms if t in hay]
        ch_ = [t for t in crit_terms if t in hay]
        cov = ((NAME_WEIGHT * len(nh) + len(ch_)) / total_weight) if total_weight else 0.0
        # 章标题命中名称原词额外加权：评委多半先看目录
        if any(t in ch['title'] for t in name_terms):
            cov = min(1.0, cov + 0.2)
        if best is None or cov > best[1]:
            best = (ch, cov, nh, ch_)

    chapter, coverage, name_hits, crit_hits = best if best else (None, 0.0, [], [])

    if coverage >= HIT_COVERAGE and name_hits:
        status = '命中'
    elif coverage >= PARTIAL_COVERAGE:
        status = '部分命中'
    else:
        status = '未命中'

    bands = item.get('bands') or {}
    if status == '命中':
        band_grade = '优'
    elif status == '部分命中':
        band_grade = '良' if coverage >= 0.35 else '一般'
    else:
        band_grade = '差'

    if status == '未命中':
        lo = hi = 0.0
        basis = ('招标原文：差或无此项不得分' if bands else '未命中 → 0 分')
    elif band_grade in bands:
        lo, hi = bands[band_grade]
        basis = f'{band_grade}档（招标原文 {lo:g}-{hi:g} 分）'
    else:
        pct = {'优': (0.70, 0.90), '良': (0.50, 0.65),
               '一般': (0.25, 0.45), '差': (0.0, 0.0)}[band_grade]
        lo, hi = round(score * pct[0], 1), round(score * pct[1], 1)
        basis = f'无招标档次 → 按比例折算 {pct[0]:.0%}-{pct[1]:.0%}'

    flags = []
    if char_target and chapter and chapter['chars'] < char_target * 0.6:
        flags.append(f"篇幅偏薄：{chapter['chars']} 字 < 应配 {char_target:.0f} 字的 60%")

    evidence = (_first_evidence(chapter, name_hits + crit_hits)
                if chapter else {'chapter_title': '(无)', 'para_index': -1,
                                 'snippet': '', 'term': ''})

    return {
        'name': item['name'],
        'score': score,
        'status': status,
        'coverage': round(coverage, 3),
        'matched_name_terms': name_hits,
        'matched_criteria_terms': crit_hits,
        'evidence': evidence,
        'est_range': [lo, hi],
        'est_mid': round((lo + hi) / 2, 2),
        'basis': basis,
        'chapter_chars': chapter['chars'] if chapter else 0,
        'char_target': round(char_target),
        'flags': flags,
    }


# ────────────────────────────────────────────────────────────────
# 4. 汇总
# ────────────────────────────────────────────────────────────────

def evaluate(scoring_path: str | Path, bid_path: str | Path,
             *, reuse_threshold: float = 0.60) -> dict:
    items, how = load_scoring_items(scoring_path)
    if not items:
        raise ValueError(f'评分表读不出：{how}')

    chapters, para_total = split_chapters(bid_path)
    total_score = sum(i['score'] for i in items)

    cpp = _chars_per_page()
    # 篇幅目标按「标书实际字数」等比分摊，避免用默认页数空谈
    body_chars = sum(c['chars'] for c in chapters)
    allocation = allocate_char_budget(
        items, body_chars, chars_per_page=cpp)
    target_of = {it['name']: it['char_budget'] for it in allocation['items']}

    results = [judge_item(it, chapters, target_of.get(it['name'], 0)) for it in items]

    est_low = round(sum(r['est_range'][0] for r in results), 1)
    est_high = round(sum(r['est_range'][1] for r in results), 1)
    est_mid = round(sum(r['est_mid'] for r in results), 1)

    hit_n = sum(1 for r in results if r['status'] == '命中')
    part_n = sum(1 for r in results if r['status'] == '部分命中')
    miss_n = sum(1 for r in results if r['status'] == '未命中')
    coverage_rate = (hit_n + 0.5 * part_n) / len(results) if results else 0.0

    losses = sorted(results, key=lambda r: r['score'] - r['est_mid'], reverse=True)
    loss_total = round(sum(max(0.0, r['score'] - r['est_mid']) for r in results), 1)

    reuse = compute_reuse_rate(chapters, items, threshold=reuse_threshold)

    return {
        'evaluator': '规则版（关键词原文匹配 + 篇幅校验），非 LLM 判分',
        'scoring_source': str(scoring_path),
        'scoring_how': how,
        'bid_source': str(bid_path),
        'total_score': round(total_score, 1),
        'items': results,
        'summary': {
            'hit': hit_n, 'partial': part_n, 'miss': miss_n,
            'item_count': len(results),
            'coverage_rate': round(coverage_rate * 100, 1),
            'est_total_low': est_low, 'est_total_high': est_high,
            'est_total_mid': est_mid,
            'loss_total': loss_total,
            'top_losses': [{'name': r['name'], 'score': r['score'],
                            'est_mid': r['est_mid'],
                            'loss': round(r['score'] - r['est_mid'], 1),
                            'status': r['status']} for r in losses[:3]],
        },
        'reuse': reuse,
        'chapters': [{'title': c['title'], 'chars': c['chars']} for c in chapters],
        'paragraphs': para_total,
    }


_STATUS_MARK = {'命中': '[命中]  ', '部分命中': '[部分]  ', '未命中': '[未命中]'}


def render_text(report: dict) -> str:
    s = report['summary']
    lines = [
        '=' * 72,
        '模拟评委盲评（规则版评估，非 LLM 判分）',
        f"评分表：{report['scoring_source']}（{report['scoring_how']}）",
        f"标书：  {report['bid_source']}（{report['paragraphs']} 段 / "
        f"{len(report['chapters'])} 章 / {sum(c['chars'] for c in report['chapters'])} 字）",
        '=' * 72,
    ]
    for i, r in enumerate(report['items'], 1):
        ev = r['evidence']
        lines.append(
            f"{_STATUS_MARK[r['status']]} {i:2d}. {r['name']}（{r['score']:g} 分）"
            f"→ 估 {r['est_range'][0]:g}-{r['est_range'][1]:g} 分")
        lines.append(
            f"          证据：{ev['chapter_title']} / 段落 #{ev['para_index']}"
            f"「{ev['snippet']}」"
            if ev['para_index'] >= 0 else '          证据：（未找到对应内容）')
        lines.append(
            f"          覆盖率 {r['coverage']:.0%}｜原文词命中 "
            f"{len(r['matched_name_terms'])}/{len(extract_tender_terms(r['name'])['name_terms'])}"
            f"｜{r['basis']}｜本章 {r['chapter_chars']} 字（应配 {r['char_target']} 字）")
        for flag in r['flags']:
            lines.append(f"          ⚠ {flag}")

    reuse = report['reuse']
    lines += [
        '-' * 72,
        f"总分估算：{s['est_total_low']:g}-{s['est_total_high']:g} 分"
        f"（中值 {s['est_total_mid']:g} / 满分 {report['total_score']:g}）",
        f"覆盖率：{s['coverage_rate']}%"
        f"（命中 {s['hit']} / 部分 {s['partial']} / 未命中 {s['miss']}，共 {s['item_count']} 条）",
        f"估失分：{s['loss_total']:g} 分",
        '失分项 Top3' + ('' if s['top_losses'] else '：无'),
    ]
    for j, lo in enumerate(s['top_losses'], 1):
        lines.append(f"  {j}. {lo['name']}（{lo['score']:g} 分，估得 {lo['est_mid']:g}）"
                     f" -{lo['loss']:g} 分｜{lo['status']}")
    lines += ['-' * 72,
              f"用词复用率：{reuse['rate_percent']}%"
              f"（{reuse['hit_chapters']}/{reuse['scored_chapters']} 章命中原文词，"
              f"支撑章节 {len(reuse['unmatched_chapters'])} 章不计入）"]
    if reuse['warn']:
        lines.append(f"WARN {reuse['message']}")
    lines.append('=' * 72)
    return '\n'.join(lines)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description='模拟评委盲评（规则版，非 LLM）')
    ap.add_argument('--scoring', required=True, help='评分表（.docx/.pdf/.txt）')
    ap.add_argument('--bid', required=True, help='待评标书（.docx）')
    ap.add_argument('--reuse-threshold', type=float, default=0.60,
                    help='用词复用率红线，默认 0.60')
    ap.add_argument('--json', dest='json_out', help='把完整报告写成 JSON')
    args = ap.parse_args(argv)

    try:
        report = evaluate(args.scoring, args.bid,
                          reuse_threshold=args.reuse_threshold)
    except ValueError as exc:
        print(f'ERROR {exc}', file=sys.stderr)
        return 2

    print(render_text(report))
    if args.json_out:
        Path(args.json_out).write_text(
            json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
        print(f'JSON 已写入 {args.json_out}')
    return 0


if __name__ == '__main__':
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding='utf-8')  # type: ignore[attr-defined]
        except Exception:  # noqa: BLE001
            pass
    sys.exit(main())
