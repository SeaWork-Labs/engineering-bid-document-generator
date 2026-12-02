# -*- coding: utf-8 -*-
"""PDCA-Act 交付物 Stage：废标风险结构化自检报告 + 评分项命中矩阵。

对应竞品对标中两个高价值差异化能力：
- 废标红线检出率（标猪侠 100% vs 行业 48-62%）：把 parse_result 的
  red_line_clauses / star_clauses / format_requirements 与生成稿交叉核验，
  产出可交付的「废标风险自检报告」（JSON 结构 + Markdown 文件）。
- 评分项逐条响应（专家共识「一页一证据、一处一索引」）：复用 scoring_reinforce
  的覆盖率探针 analyze_scoring_coverage，产出「评分项命中矩阵」交付物。

两者均为非阻断 Stage，默认由 pipeline 入口启用（enable_risk_report /
enable_scoring_matrix，默认 True），不影响主流程；缺失即提示，不阻断。
纯规则 + 数据，无 LLM、无外部依赖。
"""
from __future__ import annotations

import os
import re
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List

from .context import StageContext
from .deliverable_registry import report_detail_sources
from .orchestrator import PipelineOrchestrator
from .output_paths import aux_path, aux_dir, emit_auxiliary
from .stage import Stage

# 标题级别判定的**唯一实现**（C6-4）：本文件与 scripts/coverage_score.py
# 原先各写一份、松紧不一致（那边用 search 不锚定），现统一到 heading_utils。
import sys as _sys  # noqa: E402

_ROOT_DIR = Path(__file__).resolve().parents[1]
if str(_ROOT_DIR) not in _sys.path:
    _sys.path.insert(0, str(_ROOT_DIR))
from heading_utils import (  # noqa: E402
    style_heading_level as _style_heading_level_impl,
)

# 暗标泄漏检测模式（本地优先：帮用户自查，避免泄密导致废标）
_DARK_LEAK_PATTERNS = [
    (re.compile(r'1[3-9]\d{9}'), '手机号'),
    (re.compile(r'\S+@\S+\.\S+'), '电子邮箱'),
    (re.compile(r'(https?://|www\.)\S+', re.I), '网址链接'),
]


def _attr(req: Any, name: str, default: Any = None) -> Any:
    if isinstance(req, dict):
        return req.get(name, default)
    return getattr(req, name, default)


def _clause_text(c: Any) -> str:
    if isinstance(c, dict):
        return (c.get('text') or c.get('content') or c.get('clause')
                or c.get('keyword') or str(c))
    return str(c)


def _pre_qual_line(sme: Any) -> str:
    """「通用前置件」的**准确**表述（v12.0.0）。

    原来写「通用前置件补全：1 节（投标人资格声明书/中小企业声明函）」——
    笼统说"补全 1 节"，用户会以为两节都在正文里。实际上中小企业声明函
    因企业知识库缺划型数据**没写进正文**，已转形式文件人工办理清单。

    封标现场最怕这种含糊：以为交了，其实没交。
    """
    if isinstance(sme, dict) and sme.get("written"):
        return "投标人资格声明书已补入；中小企业声明函已按企业知识库划型数据写入正文"
    miss = (sme.get("missing_fields") if isinstance(sme, dict) else None)
    miss_txt = "、".join(str(m) for m in miss) if miss else "行业/从业人员/营业收入/资产总额/企业规模"
    return ("投标人资格声明书已补入；中小企业声明函因企业知识库缺少划型数据"
            f"（{miss_txt}）未写入正文，已转形式文件人工办理清单")


def _normalize_chars(s: str) -> str:
    """仅保留 CJK 与字母数字，去除空白与标点，便于 trigram 比较。"""
    return re.sub(r'[^\w\u4e00-\u9fff]', '', s or '')


def _ngrams(s: str, n: int = 2) -> set:
    s = _normalize_chars(s)
    if len(s) < n:
        return set(s)
    return {s[i:i + n] for i in range(len(s) - n + 1)}


def _coverage_detail(text: str, doc_text: str, threshold: float = 0.3):
    """判断生成稿是否响应了该条款。

    返回 match 类型：
    - 'exact'    子串精确命中（最快、最确定）
    - 'semantic' 字符 bigram 召回率达到阈值（捕捉同义改写/改写表述）
    - 'none'     未检出

    语义匹配用「条款 bigram 在 doc 全文中出现的比例（召回率）」而非整句相似度，
    避免被长文档稀释；阈值保守(0.3)，宁可降低召回也不把无关内容误判为已响应而
    掩盖废标风险。match 类型透出，报告诚实标注「疑似」。
    """
    if not doc_text or not text:
        return 'none'
    # 1) 精确子串命中
    phrases = [p.strip() for p in re.split(r'[，。；、（）()【】\[\]\n\s]+', text)
               if len(p.strip()) >= 4]
    for ph in phrases[:10]:
        if ph in doc_text:
            return 'exact'
    # 2) bigram 召回率（捕捉改写/同义表述）
    q = _ngrams(text, 2)
    if not q:
        return 'none'
    doc_g = _ngrams(doc_text, 2)
    if not doc_g:
        return 'none'
    recall = len(q & doc_g) / len(q)
    return 'semantic' if recall >= threshold else 'none'


def _coverage(text: str, doc_text: str) -> bool:
    """向后兼容：返回是否检出（exact 或 semantic 均算）。"""
    return _coverage_detail(text, doc_text) != 'none'


class RiskReportStage(Stage):
    """废标风险结构化自检报告。非阻断。"""

    name = "risk_report"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        req = ctx.req
        parse_result = ctx.get("parse_result") or _attr(req, "parse_result")
        result_path = ctx.get("result_path")
        return (bool(_attr(req, "enable_risk_report", True))
                and parse_result is not None
                and bool(result_path))

    def run(self, ctx: StageContext) -> None:
        from checker.risk_library import _extract_doc_text, _FMT_EXPECT, _FMT_LABEL

        req = ctx.req
        parse_result = ctx.get("parse_result") or _attr(req, "parse_result")
        result_path = ctx.get("result_path")
        doc_text = (_extract_doc_text(result_path)
                    if result_path and os.path.exists(result_path) else '')

        # 废标关键词呼应度（来自资产层 waste_bid_keywords，可选；缺失则跳过）
        _assets = ctx.get('assets') or {}
        _wbk = _assets.get('waste_bid_keywords') if isinstance(_assets, dict) else None
        kw_hits = kw_total = kw_ratio = None
        if isinstance(_wbk, dict):
            _kws = _wbk.get('keywords') or []
            if _kws and doc_text:
                kw_hits = sum(1 for k in _kws if k in doc_text)
                kw_total = len(_kws)
                kw_ratio = round(kw_hits / kw_total, 2)

        red_lines: List[Dict[str, Any]] = []
        for c in parse_result.get('red_line_clauses', []) or []:
            t = _clause_text(c)
            _m = _coverage_detail(t, doc_text)
            red_lines.append({'type': 'red_line', 'text': t[:160],
                              # scope 透传：商务/形式/资格条款不由技术标正文承接，
                              # 一致性校验不得把它们判成「已响应却无证据」的真缺失。
                              'scope': (c.get('scope') if isinstance(c, dict) else '') or 'technical',
                              'covered': _m != 'none', 'match': _m, 'severity': 'high'})

        star: List[Dict[str, Any]] = []
        for c in parse_result.get('star_clauses', []) or []:
            t = _clause_text(c)
            _m = _coverage_detail(t, doc_text)
            star.append({'type': 'star', 'text': t[:160],
                         'scope': (c.get('scope') if isinstance(c, dict) else '') or 'technical',
                         'covered': _m != 'none', 'match': _m, 'severity': 'high'})

        # 证据锚定：为已检出条款定位 docx 章节（与评分矩阵对称，一处一证据）
        _sections = _doc_outline(result_path)
        for x in red_lines + star:
            x['evidence_section'] = (_locate_evidence(x['text'], _sections)
                                     if x['covered'] else None)

        form_checks: List[Dict[str, Any]] = []
        for cat, kws in _FMT_EXPECT.items():
            form_checks.append({'category': cat, 'label': _FMT_LABEL.get(cat, cat),
                                'covered': any(k in doc_text for k in kws),
                                'keywords': kws})
        for fr in parse_result.get('format_requirements', []) or []:
            ft = _clause_text(fr)
            if not ft or len(ft) < 3:
                continue
            form_checks.append({'category': 'format_req', 'label': ft[:60],
                                'covered': _coverage(ft, doc_text), 'keywords': []})

        dark = None
        if _attr(req, "is_dark_bid", False):
            leaks = []
            for pat, label in _DARK_LEAK_PATTERNS:
                for m in pat.findall(doc_text):
                    leaks.append({'label': label, 'match': m[:40]})
            comp = _attr(req, "user_context") or {}
            _company = comp.get('company') if isinstance(comp, dict) else None
            # user_context.company 可能是 dict（{name: ...}）或纯字符串，统一取公司名
            comp_name = (_company.get('name') if isinstance(_company, dict)
                         else (_company or None))
            if comp_name and comp_name in doc_text:
                leaks.append({'label': '公司名称', 'match': comp_name})
            dark = {'enabled': True, 'leaks': leaks}

        # 合并默认管线已跑的 risk_library 核验结果（凝聚力优化：两风险能力合一）
        _lib = ctx.get('risk_library_findings')
        lib_findings = (_lib or {}).get('findings', []) if isinstance(_lib, dict) else []
        lib_high = sum(1 for f in lib_findings if f.get('level') == 'high')
        lib_medium = sum(1 for f in lib_findings if f.get('level') == 'medium')

        # ── v12（2026-10-28）：**只统计技术分册的条款** ──
        # 实测事故：`11 | 对招标文件任一星号条款存在重大负偏离的，视为否决投标`
        # 是纯程序元规则（`_classify_scope` 判 formal），但它留在 `star_clauses` 里
        # 且 `covered=False` → `uncovered` 变成 1 → 体检总览「红线/★未响应 1 条」→
        # FinalReadiness 顶到「不建议提交」。而技术偏离表同时报 **0 红线** ——
        # 两份报告互相打架，用户看到的是"既禁止提交又说内容没问题"。
        # 非技术条款本来就该由《非技术标响应清单》承接，不该在技术标正文里找证据。
        _is_tech = lambda x: (x.get("scope") or "technical") == "technical"
        _tech_red = [x for x in red_lines if _is_tech(x)]
        _tech_star = [x for x in star if _is_tech(x)]
        total = len(_tech_red) + len(_tech_star)
        uncovered = sum(1 for x in _tech_red + _tech_star if not x['covered'])
        exact_hits = sum(1 for x in _tech_red + _tech_star if x.get('match') == 'exact')
        semantic_hits = sum(1 for x in _tech_red + _tech_star if x.get('match') == 'semantic')
        form_issues = sum(1 for f in form_checks if not f['covered'])
        dark_leaks = len(dark['leaks']) if dark else 0
        # ── F2（v9.15.1）：合规健康分**只反映 content 类风险**（见 _content_health_score）
        _dev_ok = bool((parse_result or {}).get('deviation_allowed', True))
        _hs = _content_health_score(red_lines, star, form_checks, lib_findings,
                                    dark_leaks, deviation_allowed=_dev_ok)
        _c_unc = _hs['content_uncovered']
        _c_lib = _hs['content_library_high']
        _c_form = _hs['content_form_issues']
        score = _hs['score']

        report = {
            'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'summary': {
                'total_clauses': total,
                'covered': total - uncovered,
                'uncovered': uncovered,
                'content_uncovered': _c_unc,
                'content_library_high': _c_lib,
                'content_form_issues': _c_form,
                'exact_hits': exact_hits,
                'semantic_hits': semantic_hits,
                'form_issues': form_issues,
                'dark_bid_leaks': dark_leaks,
                'risk_score': score,
                'keyword_hits': kw_hits,
                'keyword_total': kw_total,
                'keyword_hit_ratio': kw_ratio,
                'library_findings': len(lib_findings),
                'library_high': lib_high,
            },
            'red_lines': red_lines,
            'star_clauses': star,
            'form_checks': form_checks,
            'dark_bid': dark,
            'library_findings': lib_findings,
            'recommendations': self._recommend(red_lines, star, form_checks, dark, lib_findings),
        }
        ctx.set('risk_report', report)

        try:
            self._write_markdown(ctx,report, result_path)
        except Exception:  # noqa: BLE001
            pass

    def _recommend(self, red_lines, star, form_checks, dark, lib_findings=None):
        recs = []
        for x in red_lines + star:
            if not x['covered']:
                recs.append(f"未检出响应：{x['text'][:40]}（{x['type']}，请逐条核对招标文件）")
        _sem = sum(1 for x in red_lines + star if x.get('match') == 'semantic')
        if _sem:
            recs.append(f"语义疑似匹配 {_sem} 条（非精确命中，建议人工确认表述是否到位）")
        for f in form_checks:
            if not f['covered']:
                recs.append(f"形式要件缺失：{f['label']}（请补充签字/盖章/装订/密封等说明）")
        if dark and dark['leaks']:
            recs.append("暗标泄漏：检测到 " + "、".join(l['label'] for l in dark['leaks']) + "，请清除")
        for f in (lib_findings or []):
            if f.get('level') in ('high', 'medium'):
                recs.append(f"风险库提示[{f.get('level')}]：{f.get('title', '')} —— {f.get('remediation', '')[:60]}")
        if not recs:
            recs.append("未发现明显废标红线缺项，仍建议人工终审（PDCA-Check）。")
        return recs

    def _write_markdown(self, ctx,report, result_path):
        if not result_path:
            return
        out = Path(result_path)
        md_path = aux_path(ctx, result_path,'_废标风险自检报告.md')
        s = report['summary']
        lines = [
            "# 废标风险自检报告（PDCA-Act 自动生成）",
            "",
            f"- 生成时间：{report['generated_at']}",
            f"- 废标红线/★条款：{s['covered']}/{s['total_clauses']} 已检出响应",
            f"- 形式要件缺项：{s['form_issues']}",
            f"- 暗标泄漏：{s['dark_bid_leaks']}",
            f"- 风险库核验：{s['library_findings']} 项（高危 {s['library_high']}）",
            f"- **内容风险分：{s['risk_score']}/100**（越高越可控；**只统计内容类风险**；"
            f"= 100 − 未响应×15 − 形式要件×10 − 暗标泄漏×20 − 风险库高危×5）",
            "",
            "## 综合结论",
            _verdict_phrase(s),
            "",
            "## 整改建议",
        ]
        for r in report['recommendations']:
            lines.append(f"- {r}")
        lines.append("")
        lines.append("图例：✓ 精确命中　~ 语义疑似（人工复核）　✗ 未检出")
        lines.append("")
        lines.append("## 废标红线明细")
        for x in report['red_lines']:
            _mk = '✓' if x['covered'] and x.get('match') == 'exact' else ('~' if x['covered'] else '✗')
            _ev = f"（证据：{x['evidence_section']}）" if x.get('evidence_section') else ''
            lines.append(f"- [{_mk}] {x['text']}{_ev}")
        lines.append("")
        lines.append("## ★实质性条款明细")
        for x in report['star_clauses']:
            _mk = '✓' if x['covered'] and x.get('match') == 'exact' else ('~' if x['covered'] else '✗')
            _ev = f"（证据：{x['evidence_section']}）" if x.get('evidence_section') else ''
            lines.append(f"- [{_mk}] {x['text']}{_ev}")
        if report.get('library_findings'):
            lines.append("")
            lines.append("## 风险库核验明细")
            for f in report['library_findings']:
                lvl = f.get('level', '')
                lines.append(f"- [{lvl}] {f.get('title', '')}：{f.get('remediation', '')[:80]}")
        if md_path:
            md_path.write_text('\n'.join(lines), encoding='utf-8')
        report['markdown_path'] = str(md_path)


class NationalStandardStage(Stage):
    """国标格式套用（PDCA-Act）：表格跨页表头重复 + 国标字体/行距。非阻断。

    C26（格式方向，对标招标文件对「排版规范」的普遍要求）：
    - 表格跨页表头重复：技术标大量分章节表格（机械设备表/人员表/进度表），跨页后
      表头不重复会严重影响评审查阅；为每个表格首行加 w:tblHeader，使表头在每页
      顶部自动重复。低侵入、可逆、幂等（已有则跳过）。
    - 国标字体/行距套用：把正文/标题样式套用为标准公文样式（正文仿宋、标题黑体、
      固定行距）。套的是「样式」而非逐 run 改写——样式级联、run 级显式设定优先，
      因此可逆且不破坏生成器对个别 run 的显式字体设定。
      纯规则、无 LLM、可逆 opt-in（enable_national_standard 默认 True）。
    """

    name = "national_standard"
    blocking = False

    # 国标样式映射（GB/T 9704 公文 + 工程技术标常见排版）：
    #   样式名 -> (字体, 字号pt, 行距pt 固定值)
    _GB_STYLES = {
        'Normal': ('仿宋', 16, 28),        # 三号仿宋、固定 28 磅
        'Title': ('黑体', 22, 30),         # 二号黑体（封面大标题）
        'Heading 1': ('黑体', 16, 28),     # 一级标题 黑体 三号
        '标题 1': ('黑体', 16, 28),
        'Heading 2': ('黑体', 15, 28),     # 二级标题 黑体 小三
        '标题 2': ('黑体', 15, 28),
        'Heading 3': ('黑体', 14, 28),     # 三级标题 黑体 小三偏下
        '标题 3': ('黑体', 14, 28),
    }

    def should_run(self, ctx: StageContext) -> bool:
        req = ctx.req
        result_path = ctx.get("result_path")
        return (bool(_attr(req, "enable_national_standard", True))
                and bool(result_path)
                and os.path.exists(result_path))

    @staticmethod
    def _apply_style(style, font_name, size_pt, line_spacing_pt):
        from docx.shared import Pt, RGBColor
        from docx.enum.text import WD_LINE_SPACING
        from docx.oxml.ns import qn
        # 字体：ASCII + 中文 eastAsia 一并设置，避免中文仍走默认宋体
        style.font.name = font_name
        rpr = style.element.get_or_add_rPr()
        rfonts = rpr.get_or_add_rFonts()
        rfonts.set(qn('w:eastAsia'), font_name)
        rfonts.set(qn('w:ascii'), font_name)
        rfonts.set(qn('w:hAnsi'), font_name)
        if size_pt:
            style.font.size = Pt(size_pt)
        # 标题/正文样式统一置黑，避免 Word 默认 Heading 2/3 蓝色样式继承
        style.font.color.rgb = RGBColor(0, 0, 0)
        pf = style.paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(line_spacing_pt)

    @staticmethod
    def _repeat_table_headers(doc):
        from docx.oxml.ns import qn
        repeated = 0
        for tbl in doc.tables:
            if not tbl.rows:
                continue
            tr = tbl.rows[0]._tr
            trPr = tr.get_or_add_trPr()
            if trPr.find(qn('w:tblHeader')) is None:
                th = trPr.makeelement(qn('w:tblHeader'), {qn('w:val'): 'true'})
                trPr.append(th)
                repeated += 1
        return repeated

    def run(self, ctx: StageContext) -> None:
        from docx import Document

        result_path = ctx.get("result_path")
        doc = Document(result_path)

        # 1) 表格跨页表头重复
        tables_total = len(doc.tables)
        headers_repeated = self._repeat_table_headers(doc)

        # 2) 国标样式套用（样式级，非 run 级；可逆、不破坏显式 run 设定）
        applied = []
        for style_name, (font_name, size_pt, line_pt) in self._GB_STYLES.items():
            try:
                style = doc.styles[style_name]
            except Exception:  # noqa: BLE001
                continue
            try:
                self._apply_style(style, font_name, size_pt, line_pt)
                applied.append(style_name)
            except Exception:  # noqa: BLE001
                pass

        doc.save(result_path)

        report = {
            'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'enabled': True,
            'tables_total': tables_total,
            'headers_repeated': headers_repeated,
            'styles_applied': applied,
            'summary': {
                'tables_total': tables_total,
                'headers_repeated': headers_repeated,
                'styles_applied': applied,
            },
        }
        ctx.set('national_standard', report)
        try:
            self._write_markdown(ctx,report, result_path)
        except Exception:  # noqa: BLE001
            pass

    def _write_markdown(self, ctx,report, result_path):
        if not result_path:
            return
        out = Path(result_path)
        md_path = aux_path(ctx, result_path,'_国标格式套用.md')
        s = report['summary']
        lines = [
            "# 国标格式套用（PDCA-Act 自动生成）",
            "",
            f"- 生成时间：{report['generated_at']}",
            f"- 表格跨页表头重复：{s['headers_repeated']} / {s['tables_total']} 个表格首行已置为重复表头",
            f"- 国标样式套用：{('、'.join(s['styles_applied'])) if s['styles_applied'] else '无（对应样式不存在）'}",
            "",
            "说明：表格首行加 w:tblHeader，跨页自动重复表头；字体/行距套用于文档「样式」"
            "（正文仿宋、标题黑体、固定行距），样式级联、不逐 run 改写，可逆且不破坏生成器显式设定。",
        ]
        if md_path:
            md_path.write_text('\n'.join(lines), encoding='utf-8')
        report['markdown_path'] = str(md_path)


class DarkLeakHardenStage(Stage):
    """暗标零泄漏硬化（PDCA-Act）。非阻断。

    C25（暗标零泄漏）：现有废标自检仅扫正文，漏掉「隐藏泄漏面」——
    页眉/页脚文本、文档属性元数据（author/last_modified_by）、水印（页眉中的
    文本框/形状文字）。这些在盲评中同样会暴露投标单位身份 → 废标。

    本 Stage：① 全覆盖扫描上述隐藏面（手机/邮箱/网址 + 公司名称）；② 默认硬化
    （scrub）：清空文档属性 author/last_modified_by、页眉页脚/水印中的公司名称
    替换为 ██；③ 重扫核算残留，产出 _暗标零泄漏硬化.md。纯规则、可逆 opt-in
    （scrub 默认开；只动身份元数据与页眉页脚/水印中的公司名，不碰正文业务文字）。
    """

    name = "dark_leak_harden"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        req = ctx.req
        return (bool(_attr(req, "is_dark_bid", False))
                and bool(_attr(req, "enable_dark_harden", True))
                and bool(ctx.get("result_path"))
                and os.path.exists(ctx.get("result_path") or ''))

    @staticmethod
    def _surfaces_text(doc, company):
        """返回 [(surface, text), ...]，覆盖所有隐藏泄漏面。"""
        from docx.oxml.ns import qn
        surfaces = []
        for sec in doc.sections:
            ht = '\n'.join(p.text or '' for p in sec.header.paragraphs)
            if ht.strip():
                surfaces.append(('页眉', ht))
            ft = '\n'.join(p.text or '' for p in sec.footer.paragraphs)
            if ft.strip():
                surfaces.append(('页脚', ft))
            # 水印 / 形状文字：页眉中的文本框（txbxContent），与页眉正文段落区分
            try:
                hdr_el = sec.header.part.element
            except Exception:  # noqa: BLE001
                hdr_el = None
            if hdr_el is not None:
                wm = []
                for tb in hdr_el.iter(qn('w:txbxContent')):
                    wm.append(''.join(t.text or '' for t in tb.iter(qn('w:t'))))
                wm_text = '\n'.join(wm)
                if wm_text.strip():
                    surfaces.append(('水印', wm_text))
        # 文档属性元数据（身份常藏于此）
        cp = doc.core_properties
        for prop in ('author', 'last_modified_by', 'title', 'subject',
                     'comments', 'category'):
            v = getattr(cp, prop, None) or ''
            if v.strip():
                surfaces.append(('文档属性:' + prop, v))
        return surfaces

    @staticmethod
    def _scan(surfaces, company):
        leaks = []
        for surface, text in surfaces:
            for pat, label in _DARK_LEAK_PATTERNS:
                for m in pat.findall(text):
                    leaks.append({'surface': surface, 'label': label,
                                  'match': m[:40]})
            if company and company in text:
                leaks.append({'surface': surface, 'label': '公司名称',
                              'match': company[:40]})
        return leaks

    def run(self, ctx: StageContext) -> None:
        from docx import Document
        from docx.oxml.ns import qn

        req = ctx.req
        result_path = ctx.get("result_path")
        _uc = _attr(req, "user_context") or {}
        _company = _uc.get('company') if isinstance(_uc, dict) else None
        # user_context.company 可能是 dict（{name: ...}）或纯字符串，统一取公司名
        company_name = (_company.get('name') if isinstance(_company, dict)
                        else (_company or None))

        doc = Document(result_path)
        surfaces = self._surfaces_text(doc, company_name)
        before = self._scan(surfaces, company_name)

        scrub = bool(_attr(req, "enable_dark_scrub", True))
        scrubbed = []
        if scrub:
            # 1) 文档属性身份元数据清空（author / last_modified_by）
            cp = doc.core_properties
            for prop in ('author', 'last_modified_by'):
                if getattr(cp, prop, None):
                    setattr(cp, prop, '')
                    scrubbed.append('文档属性:' + prop)
            # 2) 页眉/页脚中的公司名称替换
            if company_name:
                for sec in doc.sections:
                    for part in (sec.header, sec.footer):
                        for p in part.paragraphs:
                            if company_name in (p.text or ''):
                                for r in p.runs:
                                    if company_name in (r.text or ''):
                                        r.text = r.text.replace(company_name, '██')
            # 3) 水印（页眉 XML 中文本框文字）公司名替换
            if company_name:
                for sec in doc.sections:
                    try:
                        hdr_el = sec.header.part.element
                    except Exception:  # noqa: BLE001
                        hdr_el = None
                    if hdr_el is None:
                        continue
                    changed = False
                    for t in hdr_el.iter(qn('w:t')):
                        if t.text and company_name in t.text:
                            t.text = t.text.replace(company_name, '██')
                            changed = True
                    if changed:
                        scrubbed.append('水印')
            doc.save(result_path)

        # 重扫核算残留
        doc2 = Document(result_path)
        after = self._scan(self._surfaces_text(doc2, company_name), company_name)

        report = {
            'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'enabled': True,
            'scrubbed': scrub,
            'leaks_before': len(before),
            'before_leaks': before,
            'leaks_after': len(after),
            'leaks': after,
            'scrubbed_surfaces': scrubbed,
            'verdict': '零泄漏' if len(after) == 0 else '仍存在泄漏，请人工复核',
        }
        ctx.set('dark_leak_harden', report)
        try:
            self._write_markdown(ctx,report, result_path)
        except Exception:  # noqa: BLE001
            pass

    def _write_markdown(self, ctx,report, result_path):
        if not result_path:
            return
        out = Path(result_path)
        md_path = aux_path(ctx, result_path,'_暗标零泄漏硬化.md')
        s = report
        lines = [
            "# 暗标零泄漏硬化（PDCA-Act 自动生成）",
            "",
            f"- 生成时间：{s['generated_at']}",
            f"- 硬化（scrub）：{'已执行' if s['scrubbed'] else '未执行（仅检测）'}",
            f"- 隐藏泄漏面扫描：硬化前 {s['leaks_before']} 处 → 硬化后 {s['leaks_after']} 处",
            f"- **结论：{s['verdict']}**",
            "",
            "## 已硬化面",
        ]
        if s['scrubbed_surfaces']:
            for surf in s['scrubbed_surfaces']:
                lines.append(f"- {surf}：身份已清除/替换")
        else:
            lines.append("- （未执行硬化，或无需处理）")
        lines.append("")
        lines.append("## 硬化后残留泄漏（须人工复核）")
        if s['leaks']:
            for i, lk in enumerate(s['leaks'], 1):
                lines.append(f"{i}. [{lk['surface']}] {lk['label']}：{lk['match']}")
        else:
            lines.append("无残留泄漏。")
        lines.append("")
        lines.append("说明：本表覆盖页眉/页脚/水印/文档属性等隐藏泄漏面；正文泄漏见「废标风险自检报告」。"
                     "硬化仅清除身份元数据与页眉页脚/水印中的公司名称，不改动正文业务内容。")
        if md_path:
            md_path.write_text('\n'.join(lines), encoding='utf-8')
        report['markdown_path'] = str(md_path)


def _doc_outline(result_path):
    """按标题切分 docx，返回 [(section_title, section_body_text), ...]。

    失败（无 python-docx / 文件损坏）优雅降级为空列表，不影响主流程。
    """
    try:
        from docx import Document
        doc = Document(result_path)
    except Exception:  # noqa: BLE001
        return []
    sections = []
    cur_title = '（未分节/正文）'
    cur_body = []
    for p in doc.paragraphs:
        style = (p.style.name or '') if getattr(p, 'style', None) else ''
        if style.startswith('Heading') or style.startswith('标题'):
            if cur_body or cur_title != '（未分节/正文）':
                sections.append((cur_title, '\n'.join(cur_body)))
            cur_title = (p.text or '').strip() or cur_title
            cur_body = []
        else:
            t = (p.text or '').strip()
            if t:
                cur_body.append(t)
    if cur_body or cur_title != '（未分节/正文）':
        sections.append((cur_title, '\n'.join(cur_body)))
    return sections


def _locate_evidence(name, sections, anchor=None, threshold=0.25):
    """为评分项 name 在 docx 大纲中定位证据章节；返回章节标题或 None。

    用 bigram 召回率取最佳匹配章节，阈值保守，避免把弱相关章节误标为证据。
    anchor：上游生成 Stage（如需求响应闭环 C21）已记录的写入章节，命中即优先采用，
    实现 D1-②「响应段落带章节证据」的锚点回灌。
    """
    if not name or not sections:
        return anchor or None
    if anchor:
        # 显式锚点：与章节标题精确/包含匹配即采用，避免重复 bigram 检索
        for title, _ in sections:
            if title and (title == anchor or anchor in title or title in anchor):
                return title
    q = _ngrams(name, 2)
    if not q:
        return anchor or None
    best_title, best_recall = None, 0.0
    for title, body in sections:
        g = _ngrams(title + '\n' + body, 2)
        if not g:
            continue
        recall = len(q & g) / len(q)
        if recall > best_recall:
            best_recall, best_title = recall, title
    return best_title if best_recall >= threshold else (anchor or None)


# ── 评分项命中矩阵的最小 schema ────────────────────────────────────────
# 体检产物必须能被机检读：每行有稳定编号、覆盖状态是三态而非自由文本。
# schema 版本号写进产物首部，后续加列时按版本区分，不改动已有列的语义。
SCORING_MATRIX_SCHEMA = "scoring_matrix/1"
_STATUS_ICON = {"covered": "✅", "weak": "⚠️", "uncovered": "❌"}
_STATUS_LABEL = {"covered": "已覆盖", "weak": "弱覆盖", "uncovered": "未覆盖"}


def _item_ref(item: Dict[str, Any], idx: int) -> str:
    """评分项编号：优先用招标解析给出的原始序号，缺失时按出现顺序生成 S01…。

    parser 会在 ``_clean_score_name`` 里剥掉行首「1.」这类序号（避免标题污染），
    因此大多数情况下只剩顺序信息可用；顺序与招标评分表一致，可直接对回原表。
    """
    for key in ("no", "no_", "number", "id", "code", "index", "seq"):
        v = item.get(key)
        if v not in (None, ""):
            return str(v)
    return f"S{idx:02d}"


class ScoringMatrixStage(Stage):
    """评分项命中矩阵交付物。非阻断。"""

    name = "scoring_matrix"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        req = ctx.req
        parse_result = ctx.get("parse_result") or _attr(req, "parse_result")
        result_path = ctx.get("result_path")
        return (bool(_attr(req, "enable_scoring_matrix", True))
                and parse_result is not None
                and bool(result_path)
                and os.path.exists(result_path))

    def run(self, ctx: StageContext) -> None:
        from scoring_reinforce import analyze_scoring_coverage
        from checker.risk_library import _extract_doc_text

        req = ctx.req
        parse_result = ctx.get("parse_result") or _attr(req, "parse_result")
        result_path = ctx.get("result_path")
        doc_text = _extract_doc_text(result_path)
        cov = analyze_scoring_coverage(parse_result, doc_text)
        items = cov.get('items', []) or []
        # 证据定位：为每条评分项在 docx 大纲中锚定章节（一处一证据）
        _sections = _doc_outline(result_path)
        for idx, it in enumerate(items, 1):
            # 机检字段：编号（对回招标评分项）+ 三态状态（✅/⚠️/❌，可 grep 判定）
            it['id'] = _item_ref(it, idx)
            _st = it.get('status')
            it['status_icon'] = _STATUS_ICON.get(_st, "❌")
            it['status_label'] = _STATUS_LABEL.get(_st, "未覆盖")
            it['evidence_section'] = _locate_evidence(it.get('name', ''), _sections)
            # 改进建议：弱项/未覆盖项给出 actionable 提示（一弱一建议）
            _st = it.get('status')
            if _st == 'uncovered':
                it['suggestion'] = '尚未响应：请在对应章节补充专门段落，并锚定到该评分项'
            elif _st == 'weak':
                it['suggestion'] = '补充量化指标/案例/数据支撑，提升表述命中度'
            else:
                it['suggestion'] = ''
        reinforce = ctx.get("scoring_reinforcement") or {}
        injected = reinforce.get('injected', 0) if isinstance(reinforce, dict) else 0
        matrix = {
            'schema': SCORING_MATRIX_SCHEMA,
            'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'total': cov.get('total', 0),
            'covered': cov.get('covered', 0),
            'weak': cov.get('weak', 0),
            'uncovered': cov.get('uncovered', 0),
            'reinforcement_injected': injected,
            'items': items,
        }
        ctx.set('scoring_matrix', matrix)

        try:
            self._write_markdown(ctx,matrix, result_path)
        except Exception:  # noqa: BLE001
            pass

    def _write_markdown(self, ctx,matrix, result_path):
        if not result_path:
            return
        out = Path(result_path)
        md_path = aux_path(ctx, result_path,'_评分项命中矩阵.md')
        lines = ["# 评分项命中矩阵（PDCA-Act 自动生成）", ""]
        lines.append(f"- 生成时间：{matrix.get('generated_at', '')}")
        lines.append(f"- 矩阵 schema：{matrix.get('schema', '')}（机检列：编号 / 覆盖状态）")
        lines.append("- 覆盖状态：✅ 已覆盖 ｜ ⚠️ 弱覆盖 ｜ ❌ 未覆盖")
        lines.append("")
        lines.append(
            f"总计 {matrix['total']} 项 | 已覆盖 {matrix['covered']} | "
            f"弱项 {matrix['weak']} | 未覆盖 {matrix['uncovered']} | "
            f"自动补强注入 {matrix['reinforcement_injected']} 段")
        if matrix['uncovered'] or matrix['weak']:
            _pri = [f"{it.get('id')} {it.get('name', '')}"
                    for it in matrix['items']
                    if it.get('status') in ('uncovered', 'weak')]
            if _pri:
                lines.append("")
                lines.append(f"⚠ 优先整改（未覆盖/弱项）：{'、'.join(_pri)}")
        lines.append("")
        lines.append("| 编号 | 评分项 | 分值 | 覆盖状态 | 命中度 | 证据定位 | 建议 |")
        lines.append("| --- | --- | --- | --- | --- | --- | --- |")
        for it in matrix['items']:
            _ev = it.get('evidence_section') or '—'
            _sg = it.get('suggestion') or ''
            _icon = it.get('status_icon') or _STATUS_ICON.get(it.get('status', ''), '❌')
            _label = it.get('status_label') or _STATUS_LABEL.get(it.get('status', ''), '未覆盖')
            lines.append(f"| {it.get('id', '')} | {it.get('name', '')} | {it.get('score', '')} | "
                         f"{_icon} {_label} | {it.get('ratio', '')} | {_ev} | {_sg} |")
        if md_path:
            md_path.write_text('\n'.join(lines), encoding='utf-8')
        matrix['markdown_path'] = str(md_path)


class QualificationStage(Stage):
    """资格响应自查（PDCA-Act）。非阻断。

    对标竞品「资质业绩匹配」能力的**通用、零私有数据**版本：从招标文件解析出的
    资格要求(qualification_reqs)，逐条核验生成稿是否做出响应（含证据章节锚定）。
    不依赖企业自有资质（ADR-005 已删除企业画像），只校验「投标文件是否逐条回应了
    资格门槛」——这是资格不符导致废标前最该自查的一环。

    纯规则，无 LLM、无外部依赖。
    """

    name = "qualification"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        req = ctx.req
        parse_result = ctx.get("parse_result") or _attr(req, "parse_result")
        result_path = ctx.get("result_path")
        return (bool(_attr(req, "enable_qualification", True))
                and parse_result is not None
                and bool(result_path)
                and os.path.exists(result_path))

    def run(self, ctx: StageContext) -> None:
        from checker.risk_library import _extract_doc_text

        req = ctx.req
        parse_result = ctx.get("parse_result") or _attr(req, "parse_result")
        result_path = ctx.get("result_path")
        doc_text = (_extract_doc_text(result_path)
                    if result_path and os.path.exists(result_path) else '')

        _reqs = parse_result.get('qualification_reqs', []) or []
        items: List[Dict[str, Any]] = []
        for c in _reqs:
            t = _clause_text(c)
            if not t or len(t) < 4:
                continue
            _m = _coverage_detail(t, doc_text)
            items.append({'type': 'qualification', 'text': t[:160],
                          'covered': _m != 'none', 'match': _m,
                          'severity': 'high'})

        # 证据锚定：为已检出资格要求定位 docx 章节（与风险/评分对称，一处一证据）
        _sections = _doc_outline(result_path)
        for x in items:
            x['evidence_section'] = (_locate_evidence(x['text'], _sections)
                                     if x['covered'] else None)

        total = len(items)
        covered = sum(1 for x in items if x['covered'])
        uncovered = total - covered
        exact_hits = sum(1 for x in items if x.get('match') == 'exact')
        semantic_hits = sum(1 for x in items if x.get('match') == 'semantic')
        # 资格不符属废标级风险：每未响应项扣 15 分（与废标红线同级权重）
        qual_score = max(0, 100 - uncovered * 15)

        report = {
            'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'summary': {
                'total': total,
                'covered': covered,
                'uncovered': uncovered,
                'exact_hits': exact_hits,
                'semantic_hits': semantic_hits,
                'qual_score': qual_score,
            },
            'items': items,
        }
        ctx.set('qualification', report)

        try:
            self._write_markdown(ctx,report, result_path)
        except Exception:  # noqa: BLE001
            pass

    def _write_markdown(self, ctx,report, result_path):
        if not result_path:
            return
        out = Path(result_path)
        md_path = aux_path(ctx, result_path,'_资格响应自查.md')
        s = report['summary']
        lines = [
            "# 资格响应自查（PDCA-Act 自动生成）",
            "",
            f"- 生成时间：{report['generated_at']}",
            f"- 资格要求响应：{s['covered']}/{s['total']} 已检出响应",
            f"- 资格响应分：{s['qual_score']}/100（未响应每项扣 15）",
            "",
            "## 资格要求逐条核对",
            "",
            "| 资格要求 | 状态 | 命中 | 证据定位 |",
            "| --- | --- | --- | --- |",
        ]
        for x in report['items']:
            _mk = '✓' if x['covered'] and x.get('match') == 'exact' else ('~' if x['covered'] else '✗')
            _ev = x.get('evidence_section') or '—'
            lines.append(f"| {x['text']} | {_mk} | {x.get('match')} | {_ev} |")
        lines.append("")
        lines.append("图例：✓ 精确命中　~ 语义疑似（人工复核）　✗ 未检出")
        if md_path:
            md_path.write_text('\n'.join(lines), encoding='utf-8')
        report['markdown_path'] = str(md_path)


class RequirementClosureStage(Stage):
    """需求响应式内容闭环（PDCA-Act）。非阻断。

    把评分项 / 废标条款「要求」在生成稿对应章节处显式织入响应引导段，
    使投标文件在交付前即完成「一处一要求、一处一响应」的闭环——而非仅靠
    C3/C20 事后检查。这是 C21（完善技术标生成内容）的核心动作。

    实现：打开 result_path docx，按标题 bigram 召回定位匹配评分项/废标条款的
    章节，在其后插入【评分项响应】/【废标条款响应】引导段；幂等（同章节不叠加）。
    纯规则、无 LLM、无外部依赖，可逆 opt-in。
    """

    name = "req_closure"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        req = ctx.req
        parse_result = ctx.get("parse_result") or _attr(req, "parse_result")
        result_path = ctx.get("result_path")
        # v7.4: 默认关闭，避免正文顶部反复出现【评分项响应】引导段。
        # 如需启用，可在请求中显式设置 enable_requirement_closure=True。
        return (bool(_attr(req, "enable_requirement_closure", False))
                and parse_result is not None
                and bool(result_path)
                and os.path.exists(result_path))

    def run(self, ctx: StageContext) -> None:
        from docx import Document

        req = ctx.req
        parse_result = ctx.get("parse_result") or _attr(req, "parse_result")
        result_path = ctx.get("result_path")

        # 统一需求为 (kind, label, text, score)
        reqs = []
        for it in parse_result.get('score_items', []) or []:
            name = it.get('name') or it.get('title') or ''
            if name:
                reqs.append(('score', name, name, it.get('score', 0)))
        for c in parse_result.get('red_line_clauses', []) or []:
            t = _clause_text(c)
            if t and len(t) >= 4:
                reqs.append(('red_line', t[:80], t, 0))

        if not reqs or not result_path or not os.path.exists(result_path):
            ctx.set('req_closure', {'injected': 0, 'matched': 0,
                                    'total': len(reqs), 'items': []})
            return

        doc = Document(result_path)
        heading_paras = [p for p in doc.paragraphs
                         if (p.style.name or '').startswith('Heading')
                         or (p.style.name or '').startswith('标题')]

        items = []
        used = set()
        for kind, label, text, score in reqs:
            best_p, best_recall = None, 0.0
            for p in heading_paras:
                h = (p.text or '').strip()
                if not h:
                    continue
                g = _ngrams(h, 2)
                if not g:
                    continue
                recall = len(_ngrams(label, 2) & g) / max(1, len(_ngrams(label, 2)))
                if recall > best_recall:
                    best_recall, best_p = recall, p
            if best_p is None or best_recall < 0.3:
                items.append({'kind': kind, 'label': label[:60],
                              'matched': False, 'section': None})
                continue
            if id(best_p) in used:
                # 同一章节已注入（多要求映射到同章节），仅记录匹配
                items.append({'kind': kind, 'label': label[:60],
                              'matched': True, 'section': (best_p.text or '').strip()})
                continue
            # 跨运行幂等：该标题后已存在本 Stage 注入段则不重复注入
            _nxt = best_p._p.getnext()
            if _nxt is not None:
                _nxt_text = (_nxt.text or '').strip()
                if _nxt_text.startswith('【评分项响应】') or _nxt_text.startswith('【废标条款响应】'):
                    items.append({'kind': kind, 'label': label[:60],
                                  'matched': True, 'section': (best_p.text or '').strip()})
                    continue
            callout = doc.add_paragraph()
            if kind == 'score':
                body = (f'【评分项响应】本部分对应评分项："{label}"（{score} 分）。'
                        f'以下围绕上述要求在施工组织、技术方案、质量与安全保障等方面'
                        f'作出实质性响应，确保逐项对应、避免漏项。')
            else:
                body = (f'【废标条款响应】本部分须严格满足："{(label[:120])}"。'
                        f'未实质性响应将导致废标，请重点核对以下内容是否覆盖到位。')
            r = callout.add_run(body)
            r.italic = True
            best_p._p.addnext(callout._p)
            used.add(id(best_p))
            items.append({'kind': kind, 'label': label[:60],
                          'matched': True, 'section': (best_p.text or '').strip()})

        # 已织入正文的需求响应段总数（含历史运行注入的，确保跨运行幂等计数一致）
        injected = sum(1 for p in doc.paragraphs
                       if (p.text or '').strip().startswith(
                           ('【评分项响应】', '【废标条款响应】')))
        matched = sum(1 for x in items if x['matched'])
        doc.save(result_path)

        report = {
            'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'summary': {
                'total': len(reqs),
                'matched': sum(1 for x in items if x['matched']),
                'injected': injected,
            },
            'items': items,
        }
        ctx.set('req_closure', report)

        try:
            self._write_markdown(ctx,report, result_path)
        except Exception:  # noqa: BLE001
            pass

    def _write_markdown(self, ctx,report, result_path):
        if not result_path:
            return
        out = Path(result_path)
        md_path = aux_path(ctx, result_path,'_需求响应闭环.md')
        s = report['summary']
        lines = [
            "# 需求响应闭环（PDCA-Act 自动注入）",
            "",
            f"- 生成时间：{report['generated_at']}",
            f"- 需求总数：{s['total']}（评分项 + 废标条款）",
            f"- 匹配章节：{s['matched']}　已注入引导段：{s['injected']}",
            "",
            "## 逐条闭环",
            "",
            "| 类型 | 要求 | 匹配章节 | 状态 |",
            "| --- | --- | --- | --- |",
        ]
        for x in report['items']:
            _k = '评分项' if x['kind'] == 'score' else '废标条款'
            _st = '已注入' if x['matched'] else '未匹配章节'
            lines.append(f"| {_k} | {x['label']} | {x.get('section') or '—'} | {_st} |")
        lines.append("")
        lines.append("说明：本表记录生成稿中已显式织入「要求—响应」引导段的章节；"
                     "未匹配到章节的要求，建议在评分项命中矩阵(C3)中人工补强。")
        if md_path:
            md_path.write_text('\n'.join(lines), encoding='utf-8')
        report['markdown_path'] = str(md_path)


def _build_toc_field():
    """构造 Word TOC 域段落元素（层级 1-3，带超链接）。

    顺序：begin → instrText(TOC) → separate → 占位文字 → end。
    打开文档后右键「更新域」即生成可跳转目录。
    """
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    p = OxmlElement('w:p')
    rb = OxmlElement('w:r'); fb = OxmlElement('w:fldChar')
    fb.set(qn('w:fldCharType'), 'begin'); rb.append(fb)
    ri = OxmlElement('w:r'); it = OxmlElement('w:instrText')
    it.set(qn('xml:space'), 'preserve'); it.text = 'TOC \\o "1-3" \\h \\z \\u'; ri.append(it)
    rs = OxmlElement('w:r'); fs = OxmlElement('w:fldChar')
    fs.set(qn('w:fldCharType'), 'separate'); rs.append(fs)
    rt = OxmlElement('w:r'); tt = OxmlElement('w:t')
    tt.text = '右键「更新域」生成目录'; rt.append(tt)
    re_ = OxmlElement('w:r'); fe = OxmlElement('w:fldChar')
    fe.set(qn('w:fldCharType'), 'end'); re_.append(fe)
    for el in (rb, ri, rs, rt, re_):
        p.append(el)
    return p


def _paragraph_has_image(para) -> bool:
    """判断段落是否内嵌图片（含 w:drawing 元素，可能嵌套在 w:r 内）。"""
    from docx.oxml.ns import qn
    return any(True for _ in para._p.iter(qn('w:drawing')))


class ReferenceDrivenStage(Stage):
    """以标写标（参考标书驱动）内容强化（C23）。非阻断。

    设计：
    - 仅当提供参考标书（reference_file）时运行；未提供则跳过（不占主线）。
    - 加载失败时**明确记录原因并写报告**（不再静默忽略），供 SummaryStage 暴露为非阻断告警。
    - 加载成功时执行一个具体内容动作：把参考标书一级大纲中「生成稿缺失」的章节补为
      简要提纲桩，确保「以标写标」真正覆盖参考结构的全部一级章（content-driven，而非仅报告）。
    - 产出 _以标写标.md；SummaryStage 读产品增指标。
    """

    name = "reference_driven"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        req = ctx.req
        return bool(_attr(req, "enable_reference_driven", True)) and \
            bool(_attr(req, "reference_file")) and bool(ctx.get("result_path"))

    @staticmethod
    def _heading_level(p) -> int:
        style_name = ''
        try:
            style_name = (p.style.name or '') if p.style else ''
        except Exception:  # noqa: BLE001
            pass
        if not style_name:
            return 0
        if style_name.strip() == 'Title':
            return 0
        m = re.match(r'Heading\s*(\d+)', style_name, re.IGNORECASE)
        if m:
            return int(m.group(1))
        m2 = re.match(r'标题\s*(\d+)', style_name)
        if m2:
            return int(m2.group(1))
        return 0

    @staticmethod
    def _level1_titles(doc) -> list:
        out = []
        for p in doc.paragraphs:
            if ReferenceDrivenStage._heading_level(p) == 1:
                t = (p.text or '').strip()
                if t:
                    out.append(t)
        return out

    @staticmethod
    def _append_missing_stubs(doc, missing: list) -> list:
        """把缺失的一级章补为提纲桩；插入点取最后一个「附表/附录/附件」之前，否则文末。"""
        insert_el = None
        for p in doc.paragraphs:
            if ReferenceDrivenStage._heading_level(p) == 1 and \
                    any(k in (p.text or '') for k in ('附表', '附录', '附件')):
                insert_el = p._p
        appended = []
        for title in missing:
            h = doc.add_paragraph()
            try:
                h.style = doc.styles['Heading 1']
            except Exception:  # noqa: BLE001
                pass
            h.add_run(title)
            body = doc.add_paragraph()
            body.add_run('（本章依据参考标书结构补入提纲，内容待按本项目实际情况完善。）')
            if insert_el is not None:
                insert_el.addprevious(h._p)
                insert_el.addprevious(body._p)
            appended.append(title)
        return appended

    def run(self, ctx: StageContext) -> None:
        req = ctx.req
        result_path = ctx.get("result_path")
        ref_path = _attr(req, "reference_file")
        try:
            from bid_core.reference_loader import ReferenceLoader
        except Exception:  # noqa: BLE001
            from reference_loader import ReferenceLoader

        ref = ReferenceLoader(ref_path).load()
        result = {
            'status': getattr(ref, 'status', 'pending'),
            'path': ref_path,
            'chapter_count': len(ref.chapters),
            'outline': list(ref.outline),
        }
        if ref.status == 'failed':
            result['error'] = ref.error
            result['error_type'] = ref.error_type
            result['message'] = '参考标书加载失败，以标写标未生效（需人工提供有效参考标书）'
            result['markdown_path'] = self._write_markdown(ctx,result_path, result, failed=True)
            ctx.set('reference_driven', result)
            return

        from docx import Document
        doc = Document(result_path)
        existing = self._level1_titles(doc)
        missing = [t for t in ref.outline
                   if not any(t in e or e in t for e in existing)]
        appended = self._append_missing_stubs(doc, missing) if missing else []
        if appended:
            doc.save(result_path)
        result['missing_appended'] = len(appended)
        result['style_sample_count'] = len(ref.style_patterns)
        result['variable_map'] = ref.build_variable_map(ctx.data or {})
        result['markdown_path'] = self._write_markdown(ctx,result_path, result, failed=False)
        ctx.set('reference_driven', result)

    def _write_markdown(self, ctx,result_path: str, result: dict, failed: bool) -> str:
        out = Path(result_path)
        md_path = aux_path(ctx, result_path,'_以标写标.md')
        L = ['# 以标写标（参考标书驱动）报告', '']
        L.append(f'- 参考标书路径：{result.get("path")}')
        L.append(f'- 加载状态：{result.get("status")}')
        if failed:
            L.append(f'- 失败原因：{result.get("error_type")} | {result.get("error")}')
            L.append('')
            L.append('> 参考标书无法解析，本次生成未套用其结构；请提供有效的历史中标标书'
                     '（docx）后重试。以标写标属内容增强，失败不影响主流程。')
        else:
            L.append(f'- 解析章节数：{result.get("chapter_count")}')
            L.append(f'- 套用一级大纲：{len(result.get("outline") or [])} 项')
            L.append(f'- 缺失补入提纲：{result.get("missing_appended", 0)} 项')
            L.append(f'- 风格样本数：{result.get("style_sample_count", 0)}')
            L.append('')
            L.append('## 参考标书一级大纲（已套用）')
            for t in (result.get('outline') or []):
                L.append(f'- {t}')
            vm = result.get('variable_map') or {}
            if vm:
                L.append('')
                L.append('## 变量替换映射（参考 → 本项目）')
                for k, v in vm.items():
                    L.append(f'- {k} → {v}')
        if md_path:
            md_path.write_text('\n'.join(L), encoding='utf-8')
        return str(md_path)


class ShellKitStage(Stage):
    """技术标外壳套件（PDCA-Act）：封面之后的标准前置外壳。非阻断。

    C27（格式/合规方向）：招标文件普遍要求技术标含一组「前置外壳」——
    投标函、法定代表人身份证明、法定代表人授权委托书、承诺书（无重大违法记录/
    不串通/质量工期安全承诺等）。生成器当前只产封面+目录+正文，缺这组标准前置，
    漏交即可能废标/扣分。本 Stage 在「封面之后、目录之前」补入这组通用外壳模板
    （零私有数据、用占位符标注需人工填具项），让用户直接套用、据实补全。
    幂等（已含「投标函」标题则跳过），可逆 opt-in（enable_shell_kit 默认 True）。
    纯规则、无 LLM、不碰正文。
    """

    name = "shell_kit"
    blocking = False

    _SENTINEL = "投标函"  # 幂等哨兵：已含则跳过

    # 外壳模板：（标题, 段落列表）。占位符用「（…）」标注需人工填具项。
    _SHELL_SECTIONS = [
        ("投标函", [
            "（招标人名称）：",
            "1. 我方已仔细研究（项目名称）技术标招标文件全部内容，愿意按合同约定实施并交付。",
            "2. 我方投标工期（工期，如 90 日历天），质量目标（合格/优良），项目经理（姓名/注册证号）。",
            "3. 我方承诺：投标文件真实有效，不存在弄虚作假、串通投标等违法行为；若中标将按约履约。",
            "4. 随函附：法定代表人身份证明、授权委托书（如适用）、承诺书等。",
            "投标人（盖单位章）：我司    法定代表人或其委托代理人（签字）：",
            "日期：（年 月 日）",
        ]),
        ("法定代表人身份证明", [
            "投标人名称：我司",
            "单位性质：（企业类型，如 有限责任公司）",
            "成立时间：（年 月 日）",
            "经营期限：（起止期限）",
            "姓名：（法定代表人姓名）  性别：（男/女）  年龄：（岁）  职务：（职务）",
            "系我司的法定代表人。",
            "特此证明。",
            "投标人（盖单位章）：我司    日期：（年 月 日）",
        ]),
        ("法定代表人授权委托书", [
            "本人（法定代表人姓名）系我司的法定代表人，现委托（代理人姓名）",
            "（身份证号）为我方代理人，以本单位名义签署（项目名称）技术标投标文件。",
            "代理人在投标、开标、评标、签约过程中签署的文件和处理与之有关的一切事务，我均予以承认。",
            "委托期限：（自签署日至签约结束）。代理人无转委托权。",
            "投标人（盖单位章）：我司  法定代表人（签字）：  日期：（年 月 日）",
        ]),
        ("承诺书", [
            "致：（招标人名称）",
            "我方郑重承诺：",
            "一、近三年无重大违法记录，未因串通投标、弄虚作假被有关行政主管部门处罚；",
            "二、拟派项目管理班子真实有效，关键岗位人员无在建/兼职冲突；",
            "三、严格按招标文件工期、质量、安全文明施工要求履约，不转包、不违法分包；",
            "四、投标文件所附业绩、奖项、证书真实可查，接受招标人核查。",
            "如违背上述承诺，愿承担由此产生的一切责任与后果。",
            "投标人（盖单位章）：我司  法定代表人或其委托代理人（签字）：  日期：（年 月 日）",
        ]),
    ]

    # ── v11.0.0：投标文件「通用前置件」补全（一期必做）────────────────
    # 现状：`_SHELL_SECTIONS` 原仅含 4 节（投标函/法定代表人身份证明/授权委托书/
    # 承诺书），缺「投标人资格声明书」与「中小企业声明函」两类招标文件普遍要求
    # 的通用前置件 —— 漏交即可能资格性审查不通过。
    #
    # 🔴 不可改（实质性格式文件）：下列文书中的**声明/承诺条款**属资格性审查与
    # 采购监管口径下的实质性内容。措辞（尤其「我方…声明/承诺」「如有虚假，愿
    # 承担…责任」句式）一经改动，即可能导致该文书不被认可甚至废标。任何修改
    # 须经法务/投标负责人确认，**禁止"润色"**。
    #
    # 结构对照来源（MIT 许可，仅作要素对照；本处文本为独立撰写，未照抄）：
    #   third_party/flow-bid-document-generator/templates/bid-template.md
    #
    # 占位纪律（与 `_render_sections` 同口径）：
    #   · KB 有值（企业名称）→ 填实；
    #   · KB 没有的**敏感数据**（所属行业 / 从业人员 / 营业收入 / 资产总额 /
    #     企业规模 / 签字日期 / 关联法人单位等）→ 一律留显式占位「（待填写）」，
    #     **绝不代填、绝不编造**；
    #   · 中小企业声明函失实须依法担责，其划型数据（工信部联企业〔2011〕300 号
    #     口径）只能由用户据实填写，生成器不得代填。
    _FRONTMATTER_SECTIONS = [
        ("投标人资格声明书", [
            "致：（招标人名称）",
            "我方参加（项目名称）投标，现就本单位资格郑重声明如下：",
            "一、我方具有独立承担民事责任的能力，具有良好的商业信誉和健全的财务会计制度；",
            "二、我方具有履行合同所必需的设备和专业技术能力；",
            "三、我方有依法缴纳税收和社会保障资金的良好记录；",
            "四、我方参加本次投标前三年内，在经营活动中没有重大违法记录，"
            "未因串通投标、弄虚作假等行为被有关行政主管部门处罚；",
            "五、我方不属于公益一类事业单位，也不属于使用事业编制且由财政拨款保障的群团组织；",
            "六、我方不存在为本项目提供整体设计、规范编制或者项目管理、监理、检测等"
            "服务后，再参加本项目其他投标活动的情形；",
            "七、与我方存在“单位负责人为同一人或者存在直接控股、管理关系”的其他法人单位："
            "（如有，请据实列明；如无，填“无”）；",
            "八、我方所提交的全部资格证明材料真实、准确、完整，如有虚假，愿承担相应法律责任。",
            "投标人名称（加盖公章）：我司",
            "法定代表人或其委托代理人（签字）：            日期：（年 月 日）",
        ]),
        ("中小企业声明函", [
            "本公司郑重声明，根据《政府采购促进中小企业发展管理办法》（财库〔2020〕46号）"
            "及《中小企业划型标准规定》（工信部联企业〔2011〕300号）的规定，"
            "本公司参加（招标人名称）的（项目名称）采购活动，相关企业信息如下：",
            "一、标的名称：（待填写），属于（待填写）行业；承接企业为：我司，"
            "从业人员（待填写）人，营业收入（待填写）万元，资产总额（待填写）万元，"
            "属于（中型/小型/微型）企业；",
            "以上企业，不属于大企业的分支机构，不存在控股股东为大企业的情形，"
            "也不存在与大企业的负责人为同一人的情形。",
            "本企业对上述声明内容的真实性负责。如有虚假，将依法承担相应责任。",
            "企业名称（盖章）：我司            日期：（年 月 日）",
            "填写说明：从业人员、营业收入、资产总额应按《中小企业划型标准规定》"
            "（工信部联企业〔2011〕300号）对应行业的划型指标据实填写；"
            "本函为实质性声明文件，内容失实将依法承担相应责任，请勿代填。",
        ]),
    ]

    # ── v9.16：外壳套件与企业知识库联动 ────────────────────────────
    # 背景（G4 验收实测）：外壳原为"零私有数据"通用模板，把知识库里**已有**的
    # 法人 / 企业类型 / 成立时间 / 投标人名称一律留成「（…）」提示语 ——
    # 成稿里实测 5+ 处，与 G4「无占位符」直接冲突；且资质证书编号 / 有效期 /
    # 安全生产许可证在 ADR-005 移除企业画像后**全正文 0 命中**（无落点）。
    # 本方法做两件事：
    #   ① KB 有值的字段一律填实，只有 KB 真没有的（代理人身份证号、签字日期、
    #      性别/年龄/职务）才保留提示语 —— 这些确属"需人工填具项"；
    #   ② 新增「企业资质与证照响应」一节，给资质编号/有效期/安许证一个落点。
    # 向后兼容：KB 缺失或为示例数据时，返回**与原常量完全一致**的模板。

    _DEMO_MARKS = ('示例', '演示', '样例', 'DEMO', '某建设', '某某')

    @staticmethod
    def _is_demo(v: Any) -> bool:
        s = str(v or '').strip()
        return bool(s) and any(k in s for k in ShellKitStage._DEMO_MARKS)

    @classmethod
    def _load_kb(cls, req: Any) -> Dict[str, Any]:
        """读取企业知识库（显式路径优先 → 默认 data/user_knowledge_base.json）。"""
        import json
        cands: List[Path] = []
        p = _attr(req, 'knowledge_base_path')
        if p:
            cands.append(Path(p))
        cands.append(_ROOT_DIR / 'data' / 'user_knowledge_base.json')
        for c in cands:
            try:
                if not c.is_file():
                    continue
                data = json.loads(c.read_text(encoding='utf-8'))
                comp = data.get('company') or {}
                name = str(comp.get('name') or '').strip()
                if name and not cls._is_demo(name):
                    return data
            except Exception:  # noqa: BLE001
                continue
        return {}

    @classmethod
    def _find_pm(cls, kb: Dict[str, Any]) -> str:
        """知识库里的项目经理「姓名（证书）」串；无真实人员返回空串（不编造）。"""
        for p in (kb.get('key_personnel') or []):
            if not isinstance(p, dict):
                continue
            role = str(p.get('role') or '')
            if '经理' not in role:
                continue
            nm = str(p.get('name') or '').strip()
            if not nm or cls._is_demo(nm):
                continue
            cert = str(p.get('cert') or '').strip()
            return f'{nm}（{cert}）' if cert else nm
        return ''

    @classmethod
    def _credential_section(cls, kb: Dict[str, Any]) -> List[str]:
        """企业资质与证照响应：给资质编号/有效期/安许证提供落点（KB 有数据才生成）。"""
        comp = kb.get('company') or {}
        quals = comp.get('qualifications') or []
        qcert = comp.get('qualification_cert') or {}
        safe = comp.get('safety_license') or {}
        lines: List[str] = []
        rows = [
            ('企业名称', comp.get('name')),
            ('统一社会信用代码', comp.get('credit_code')),
            ('法定代表人', comp.get('legal_person')),
            ('注册资本', comp.get('registered_capital')),
            ('成立年份', comp.get('establish_year')),
            ('注册地址', comp.get('address')),
            # v9.16：经营范围是资格审查常用项（「经营范围是否覆盖」），
            # 此前在正文中 0 命中 —— 此处给出落点。
            ('经营范围', comp.get('business_scope')),
        ]
        for label, val in rows:
            v = str(val or '').strip()
            if v:
                lines.append(f'{label}：{v}' + (' 年' if label == '成立年份' and v.isdigit() else ''))
        if not lines and not quals and not safe:
            return []

        def _fmt_qual(q: Any, idx: int, top_no: str) -> str:
            """逐条资质。证书号与顶层证书号相同时不重复（本项目 4 条共用一证）。"""
            if isinstance(q, dict):
                nm = str(q.get('name') or '').strip()
                lv = str(q.get('level') or '').strip()
                no = str(q.get('cert_no') or '').strip()
                to = str(q.get('valid_to') or '').strip()
                seg = f'{idx}. {nm}{lv}'
                tail = []
                if no and no != top_no:
                    tail.append(f'证书编号：{no}')
                if to and not top_no:
                    tail.append(f'有效期至：{to}')
                if tail:
                    seg += f'（{"，".join(tail)}）'
                return seg
            return f'{idx}. {q}'

        if quals:
            lines.append('')
            lines.append('一、企业资质')
            no = str(qcert.get('cert_no') or '').strip()
            auth = str(qcert.get('authority') or '').strip()
            vf = str(qcert.get('valid_from') or '').strip()
            vt = str(qcert.get('valid_to') or '').strip()
            if no or auth or vf or vt:
                tail = []
                if auth:
                    tail.append(f'发证机关：{auth}')
                _issued = str(qcert.get('issued') or '').strip()
                if _issued:
                    tail.append(f'发证日期：{_issued}')
                if vf and vt:
                    tail.append(f'有效期：{vf} 至 {vt}')
                elif vt:
                    tail.append(f'有效期至：{vt}')
                lines.append(f'资质证书编号：{no or "见证书复印件"}'
                             + (f'（{"，".join(tail)}）' if tail else ''))
            for i, q in enumerate(quals, 1):
                seg = _fmt_qual(q, i, no)
                if seg.strip() and seg not in lines:
                    lines.append(seg)
        if safe:
            lines.append('')
            lines.append('二、安全生产许可证')
            for label, key in (('证书编号', 'cert_no'), ('许可范围', 'scope'),
                               ('发证机关', 'authority'), ('发证日期', 'issued')):
                v = str(safe.get(key) or '').strip()
                if v:
                    lines.append(f'{label}：{v}')
            vf = str(safe.get('valid_from') or '').strip()
            vt = str(safe.get('valid_to') or '').strip()
            if vf and vt:
                lines.append(f'有效期：{vf} 至 {vt}')
            elif vt:
                lines.append(f'有效期至：{vt}')
        if quals or safe:
            lines.append('')
            lines.append('上述证照均在有效期内，复印件随投标文件一并递交，接受招标人核查。')
        return lines

    def _render_sections(self, ctx: StageContext) -> List[tuple]:
        """渲染外壳套件：KB 有值即填实，无值保留「（…）」人工填具项。"""
        req = ctx.req
        kb = self._load_kb(req)
        comp = (kb.get('company') or {}) if kb else {}
        cname = str(comp.get('name') or '').strip()
        if not kb or not cname:
            return list(self._SHELL_SECTIONS)  # KB 缺失：与原行为完全一致

        legal = str(comp.get('legal_person') or '').strip()
        ctype = str(comp.get('company_type') or '').strip()
        est = str(comp.get('establish_year') or '').strip()
        proj = str(_attr(req, 'name') or _attr(req, 'project_name') or '').strip()
        dur = _attr(req, 'duration')
        qtarget = str(_attr(req, 'quality_target') or '').strip()
        pm = self._find_pm(kb)

        # 顺序敏感：先处理"落款/名称"整段，再处理其余占位符
        subst: List[tuple] = []
        if cname:
            subst += [('投标人（盖单位章）：我司', f'投标人（盖单位章）：{cname}'),
                      ('投标人名称：我司', f'投标人名称：{cname}'),
                      ('系我司的法定代表人', f'系{cname}的法定代表人')]
        if legal:
            subst.append(('（法定代表人姓名）', legal))
        if ctype:
            subst.append(('（企业类型，如 有限责任公司）', ctype))
        if est:
            subst.append(('成立时间：（年 月 日）', f'成立时间：{est} 年'))
        if proj:
            subst.append(('（项目名称）', proj))
        if dur:
            subst.append(('（工期，如 90 日历天）', f'{dur} 日历天'))
        if qtarget:
            subst.append(('（合格/优良）', qtarget))
        if pm:
            subst.append(('（姓名/注册证号）', pm))

        sections: List[tuple] = []
        for title, lines in self._SHELL_SECTIONS:
            out: List[str] = []
            for ln in lines:
                s = ln
                for old, new in subst:
                    s = s.replace(old, new)
                out.append(s)
            sections.append((title, out))

        cred = self._credential_section(kb)
        if cred:
            # 有资质/安许证 → 证照响应节；只有企业基础信息 → 基本情况节（标题与内容相符）
            has_cred = bool((comp.get('qualifications') or [])
                            or (comp.get('safety_license') or {}))
            sections.append(('企业资质与证照响应' if has_cred else '投标人基本情况', cred))
        return sections

    #: 未完成的法律声明：5 项划型数据缺任一即整段不写（契约 v12 §3.1）
    _SME_TITLE = "中小企业声明函"

    #: 中小企业声明函必备的 5 项划型数据（缺任一 —— 整段不写进正文）
    _SME_FIELDS = (
        ('industry', '行业', ('industry', '所属行业', '行业')),
        ('employees', '从业人员', ('employees', 'employee_count', '从业人员')),
        ('revenue', '营业收入', ('revenue', 'annual_revenue', '营业收入')),
        ('total_assets', '资产总额', ('total_assets', 'total_asset', '资产总额')),
        ('scale', '企业规模', ('scale', 'enterprise_scale', '企业规模')),
    )

    #: 缺数据时写进「形式文件人工办理清单」的条目（契约 §3.1 的固定文案）
    SME_MANUAL_ITEM = '需投标人据实填写中小企业声明函'

    @classmethod
    def _sme_values(cls, comp: Any) -> tuple:
        """从企业知识库取声明函 5 项真值 → (values, missing_labels)。

        **只认知识库**：取不到就是缺，绝不推算、绝不编造（失实依法担责）。
        示例数据（`_is_demo`）视同缺失，与既有 KB 退让口径一致。
        """
        comp = comp if isinstance(comp, dict) else {}
        values: Dict[str, str] = {}
        missing: List[str] = []
        for key, label, aliases in cls._SME_FIELDS:
            val = ''
            for a in aliases:
                cand = comp.get(a)
                if cand is None:
                    continue
                s = str(cand).strip()
                if s and not cls._is_demo(s):
                    val = s
                    break
            if val:
                values[key] = val
            else:
                missing.append(label)
        return values, missing

    @staticmethod
    def _sme_num(val: str, unit: str) -> str:
        """数值去单位：KB 里可能写「120 人」「3500 万元」，模板自带单位则剥掉。"""
        s = str(val or '').strip()
        for u in (unit, '万元', '元', '人'):
            if u and s.endswith(u):
                s = s[:-len(u)].strip()
                break
        return s

    @classmethod
    def _sme_data_line(cls, ctx: StageContext, comp: Dict[str, Any],
                       values: Dict[str, str]) -> str:
        """声明函「一、标的名称…」整句 —— 全部字段取 KB 真值，无任何占位。"""
        cname = str(comp.get('name') or '').strip() or '我司'
        proj = str(_attr(ctx.req, 'name') or _attr(ctx.req, 'project_name') or '').strip()
        industry = values['industry']
        # 「建筑业」+「行业」= 「建筑业行业」；已带「业/行业」后缀则不再叠加
        industry_part = (industry if industry.endswith(('行业', '业'))
                         else f'{industry}行业')
        scale = values['scale']
        scale = scale[:-2] if scale.endswith('企业') else scale
        return (
            f"一、标的名称：{proj or '本项目'}，属于{industry_part}；"
            f"承接企业为：{cname}，"
            f"从业人员{cls._sme_num(values['employees'], '人')}人，"
            f"营业收入{cls._sme_num(values['revenue'], '万元')}万元，"
            f"资产总额{cls._sme_num(values['total_assets'], '万元')}万元，"
            f"属于{scale}企业；"
        )

    @classmethod
    def _sme_declaration(cls, ctx: StageContext, comp: Dict[str, Any]) -> tuple:
        """中小企业声明函门禁（契约 v12 §3.1）。

        Returns:
            ``(lines, status)``。5 项齐备 → ``lines`` 为可写入正文的段落，
            ``status = {"written": True, "missing_fields": [], "reason": ""}``；
            缺任一项 → ``lines = None``，整段**不写进正文**（不留占位），
            ``status`` 带 ``missing_fields`` 与 ``reason``，由调用方转形式文件人工办理。
        """
        values, missing = cls._sme_values(comp)
        if missing:
            return None, {
                'written': False,
                'missing_fields': missing,
                'reason': (f"企业知识库缺少中小企业划型数据（{'、'.join(missing)}），"
                           "声明函不得留占位、亦不得代填，已从技术标正文移除，"
                           "转《形式文件人工办理清单》由投标人据实填写"),
            }
        tpl = dict(cls._FRONTMATTER_SECTIONS)[cls._SME_TITLE]
        cname = str(comp.get('name') or '').strip()
        proj = str(_attr(ctx.req, 'name') or _attr(ctx.req, 'project_name') or '').strip()
        subst: List[tuple] = []
        if cname and not cls._is_demo(cname):
            subst.append(('我司', cname))
        if proj:
            subst.append(('（项目名称）', proj))
        out: List[str] = []
        for ln in tpl:
            if ln.startswith('一、标的名称：'):
                out.append(cls._sme_data_line(ctx, comp, values))
                continue
            # 填写说明只对「留空待填」有意义；数据齐备时写入真值，说明句不再保留
            if ln.startswith('填写说明：'):
                continue
            s = ln
            for old, new in subst:
                s = s.replace(old, new)
            out.append(s)
        return out, {'written': True, 'missing_fields': [], 'reason': ''}

    @classmethod
    def _render_frontmatter_sections(cls, ctx: StageContext,
                                     comp: Any = None,
                                     sme_lines: List[str] | None = None) -> List[tuple]:
        """渲染「通用前置件」两节：投标人资格声明书 / 中小企业声明函。

        填实纪律与 `_render_sections` 一致：KB 有值（企业名称）→ 填实；
        **示例库自动退让**（不填）。

        ⚠️ v12 契约 §3.1/§3.2：「中小企业声明函」是**未完成的法律声明**，
        5 项划型数据（行业/从业人员/营业收入/资产总额/企业规模）缺任一即
        **整段不写入**（既不占位也不代填），改由形式文件人工办理。
        理由：空占位交上去既暴露机器生成，法律声明留空本身亦有风险。
        """
        if comp is None:
            kb = cls._load_kb(ctx.req)
            comp = (kb.get('company') or {}) if kb else {}
        comp = comp if isinstance(comp, dict) else {}
        cname = str(comp.get('name') or '').strip()
        proj = str(_attr(ctx.req, 'name') or _attr(ctx.req, 'project_name') or '').strip()

        subst: List[tuple] = []
        # 「我司」→ 企业名称（沿用既有外壳的占位约定）；示例/缺失 KB 时不替换
        if cname and not cls._is_demo(cname):
            subst.append(('我司', cname))
        if proj:
            subst.append(('（项目名称）', proj))

        if sme_lines is None:
            sme_lines, _status = cls._sme_declaration(ctx, comp)

        sections: List[tuple] = []
        for title, lines in cls._FRONTMATTER_SECTIONS:
            if title == cls._SME_TITLE:
                if sme_lines:
                    sections.append((title, sme_lines))
                continue        # 缺数据 → 整段不写（不留占位）
            out: List[str] = []
            for ln in lines:
                s = ln
                for old, new in subst:
                    s = s.replace(old, new)
                out.append(s)
            sections.append((title, out))
        return sections

    @classmethod
    def _strip_sme_section(cls, doc: Any) -> int:
        """从正文整段移除「中小企业声明函」（标题 + 其下非标题段落）。

        重跑已含占位的旧稿时，幂等分支会直接跳过插入 —— 若不清扫，
        遗留的「（待填写）」就永远留在正文里。故门禁不成立时先做一次清除。
        """
        from docx.oxml.ns import qn

        body = doc.element.body
        children = list(body.iterchildren())
        removed = 0
        i = 0
        while i < len(children):
            el = children[i]
            if el.tag != qn('w:p'):
                i += 1
                continue
            txt = ''.join(t.text or '' for t in el.iter(qn('w:t'))).strip()
            if not txt.startswith(cls._SME_TITLE):
                i += 1
                continue
            body.remove(el)
            removed += 1
            j = i + 1
            while j < len(children):
                nxt = children[j]
                if nxt.tag != qn('w:p') or _xml_para_heading_level(nxt) is not None:
                    break
                body.remove(nxt)
                removed += 1
                j += 1
            i = j
        return removed

    def should_run(self, ctx: StageContext) -> bool:
        req = ctx.req
        result_path = ctx.get("result_path")
        return (bool(_attr(req, "enable_shell_kit", True))
                and bool(result_path)
                and os.path.exists(result_path))

    @staticmethod
    def _shell_style(doc):
        """外壳标题样式：基于 Heading 1、大纲级别 1（纳入目录），但样式名不含
        Heading/标题 N，故 DocFormatStage 的多级编号正则不会命中 —— 前置外壳不占编号。

        复用原则：已存在则直接返回（避免 add_style 重名报错）；幂等、可逆。
        """
        name = '外壳标题'
        try:
            return doc.styles[name]
        except Exception:  # noqa: BLE001
            pass
        from docx.enum.style import WD_STYLE_TYPE
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
        base = None
        for nm in ('Heading 1', '标题 1'):
            try:
                base = doc.styles[nm]
                break
            except Exception:  # noqa: BLE001
                continue
        st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        if base is not None:
            try:
                st.base_style = base
            except Exception:  # noqa: BLE001
                pass
        # 显式设定大纲级别为 1（w:outlineLvl val 0 基），确保纳入目录、
        # 且（因其样式名非 Heading/标题 N）不被多级编号正则命中
        try:
            pPr = st.element.get_or_add_pPr()
            ol = pPr.find(qn('w:outlineLvl'))
            if ol is None:
                ol = OxmlElement('w:outlineLvl')
                pPr.append(ol)
            ol.set(qn('w:val'), '0')
        except Exception:  # noqa: BLE001
            pass
        return st

    def _find_insert_before(self, doc):
        # 插入点：目录 TOC 域段落之前（封面之后）；无则首个 Heading 之前；再无则文首
        for p in doc.paragraphs:
            xml = p._p.xml
            if 'TOC' in xml and 'instrText' in xml:
                return p
        for p in doc.paragraphs:
            st = (p.style.name or '') if getattr(p, 'style', None) else ''
            if re.match(r'(?:Heading|标题)\s*\d+', st):
                return p
        return None

    def run(self, ctx: StageContext) -> None:
        from docx import Document

        result_path = ctx.get("result_path")
        doc = Document(result_path)

        # v12 契约 §3.1：中小企业声明函门禁 —— 5 项划型数据缺任一即整段不写。
        # 声明函是**法律声明**：留空占位交上去既暴露机器生成、亦有法律风险，
        # 故门禁不成立时从正文移除整段，改转《形式文件人工办理清单》。
        kb = self._load_kb(ctx.req)
        comp = (kb.get('company') or {}) if kb else {}
        comp = comp if isinstance(comp, dict) else {}
        sme_lines, sme_status = self._sme_declaration(ctx, comp)
        # 旧稿（含占位）重跑：幂等分支会跳过插入，故先清掉遗留的声明函整段
        sme_stripped = 0
        if sme_lines is None:
            try:
                sme_stripped = self._strip_sme_section(doc)
            except Exception:  # noqa: BLE001 —— 清除失败不阻断，由交付前占位扫描兜底
                sme_stripped = 0
        ctx.set('sme_declaration', sme_status)
        form_manual = ([] if sme_status['written'] else [{
            'text': self.SME_MANUAL_ITEM,
            'source': 'form_manual',
            'scope': 'formal',
            'reason': sme_status['reason'],
            'missing_fields': sme_status['missing_fields'],
        }])
        ctx.set('form_manual_items', form_manual)

        # 幂等：已含哨兵标题则跳过（重跑不重复插入）
        _already = any((p.text or '').strip().startswith(self._SENTINEL)
                       for p in doc.paragraphs)
        if _already:
            if sme_stripped:
                doc.save(result_path)
            report = {
                'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'enabled': True,
                'sections_inserted': 0,
                'frontmatter_inserted': 0,
                'already_present': True,
                'sme_declaration': sme_status,
                'sme_stripped_paragraphs': sme_stripped,
                'form_manual': form_manual,
                'form_manual_count': len(form_manual),
                'summary': {'sections_inserted': 0, 'frontmatter_inserted': 0,
                            'already_present': True},
            }
            ctx.set('shell_kit', report)
            try:
                self._write_markdown(ctx,report, result_path)
            except Exception:  # noqa: BLE001
                pass
            return

        insert_before = self._find_insert_before(doc)
        _style = self._shell_style(doc)
        # v9.16：按企业知识库填实（KB 缺失时等同于原模板）
        sections = self._render_sections(ctx)
        # v11.0.0：在其后**追加**「通用前置件」两节（投标人资格声明书/中小企业声明函）。
        # 既有 4 节的内容/顺序/措辞完全不变；新增节另计（frontmatter_inserted）。
        # v12：声明函是否入正文由 `sme_lines` 决定（缺数据 → 整段不写）。
        frontmatter = self._render_frontmatter_sections(
            ctx, comp=comp, sme_lines=sme_lines)
        # 先全部追加到文末，收集其 _p，再整体移动到插入点之前（保持顺序，避免碎片化插入）
        created = []
        for title, lines in (sections + frontmatter):
            h = doc.add_paragraph()
            if _style is not None:
                try:
                    h.style = _style
                except Exception:  # noqa: BLE001
                    pass
            h.add_run(title)
            created.append(h._p)
            for ln in lines:
                pp = doc.add_paragraph()
                pp.add_run(ln)
                created.append(pp._p)
        body = doc.element.body
        for el in created:
            body.remove(el)
        if insert_before is not None:
            idx = body.index(insert_before._p)
            for el in created:
                body.insert(idx, el)
                idx += 1
        else:
            for i, el in enumerate(created):
                body.insert(i, el)
        doc.save(result_path)

        report = {
            'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'enabled': True,
            # sections_inserted 保持既有口径（外壳套件节数），不改既有交付物结构
            'sections_inserted': len(sections),
            # v11.0.0：通用前置件（投标人资格声明书/中小企业声明函）另计
            'frontmatter_inserted': len(frontmatter),
            'kb_filled': len(sections) > len(self._SHELL_SECTIONS),
            'already_present': False,
            # v12 契约 §3.1：声明函门禁结果（written / missing_fields / reason）
            'sme_declaration': sme_status,
            'sme_stripped_paragraphs': sme_stripped,
            # 缺数据时的形式文件人工待办（source=form_manual）
            'form_manual': form_manual,
            'form_manual_count': len(form_manual),
            'summary': {'sections_inserted': len(sections),
                        'frontmatter_inserted': len(frontmatter),
                        'kb_filled': len(sections) > len(self._SHELL_SECTIONS),
                        'already_present': False},
        }
        ctx.set('shell_kit', report)
        try:
            self._write_markdown(ctx,report, result_path)
        except Exception:  # noqa: BLE001
            pass

    def _write_markdown(self, ctx,report, result_path):
        if not result_path:
            return
        out = Path(result_path)
        md_path = aux_path(ctx, result_path,'_技术标外壳套件.md')
        s = report['summary']
        _fm = s.get('frontmatter_inserted', 0) or 0
        _sme = report.get('sme_declaration') or {}
        _sme_txt = ('已写入正文（5 项划型数据齐备，全部取企业知识库真值）'
                    if _sme.get('written')
                    else f"**未写入正文**（缺：{'、'.join(_sme.get('missing_fields') or []) or '—'}）"
                         " —— 已转《形式文件人工办理清单》，由投标人据实填写")
        lines = [
            "# 技术标外壳套件（PDCA-Act 自动生成）",
            "",
            f"- 生成时间：{report['generated_at']}",
            f"- 补入前置外壳：{s['sections_inserted']} 节"
            f"（{'已存在，跳过' if s.get('already_present') else '投标函/法定代表人身份证明/授权委托书/承诺书'}"
            f"{'/企业资质与证照响应' if s.get('kb_filled') else ''}）",
            # v12.0.0：不再笼统写「补全 N 节」—— 声明书进了正文，声明函没进，
            # 两者状态不同，必须分别说清（见 `_pre_qual_line`）。
            (f"- 通用前置件补全：{_pre_qual_line(_sme)}"
             if _fm else "- 通用前置件补全：未产生"),
            f"- 中小企业声明函：{_sme_txt}",
            "",
            "说明：在封面之后、目录之前补入标准前置外壳；"
            "**企业知识库有值的字段（企业名称/法定代表人/企业类型/成立年份/资质证书编号与有效期/"
            "安全生产许可证等）已自动填实**，仅知识库确实没有的项（代理人身份证号、签字日期、"
            "性别/年龄/职务）保留「（…）」提示语供人工填具。"
            "**中小企业声明函是法律声明**：只有知识库同时具备行业/从业人员/营业收入/资产总额/"
            "企业规模 5 项时才写入正文（各字段取真值），缺任一即整段不写、不留占位，"
            "改由《形式文件人工办理清单》要求投标人按工信部联企业〔2011〕300 号划型口径据实填写 —— "
            "生成器不代填、不编造（声明失实依法担责）。"
            "插入为「外壳标题」样式（大纲级别 1、纳入目录，但样式名不命中多级编号正则，故不占用正文编号）。"
            "幂等（已含投标函则跳过），可逆 opt-in。",
        ]
        if md_path:
            md_path.write_text('\n'.join(lines), encoding='utf-8')
        report['markdown_path'] = str(md_path)
        self._write_form_manual(ctx, report, result_path)

    def _write_form_manual(self, ctx, report, result_path):
        """《形式文件人工办理清单》：承接**不能由生成器代办**的形式事项。

        v12：中小企业声明函缺划型数据时在此立项（来源标 `form_manual`），
        与技术标正文分离 —— 正文不写、清单不丢。
        """
        items = report.get('form_manual') or []
        if not items:
            return
        md_path = aux_path(ctx, result_path, '_形式文件人工办理清单.md')
        lines = [
            "# 形式文件人工办理清单（form_manual）",
            "",
            f"- 生成时间：{report['generated_at']}",
            "- 本清单所列事项属**形式文件**，不写入技术标正文，须由投标人人工办理；",
            "  技术标不写 ≠ 不响应，**漏办即可能在资格性/形式性审查阶段被否决**。",
            "",
            "| # | 事项 | 来源 | 办理说明 |",
            "|---|---|---|---|",
        ]
        for i, it in enumerate(items, 1):
            lines.append(f"| {i} | {it.get('text', '')} | {it.get('source', '')} | "
                         f"{it.get('reason', '')} |")
        lines += [
            "",
            f"合计 **{len(items)}** 条。",
            "",
        ]
        if md_path:
            md_path.write_text('\n'.join(lines), encoding='utf-8')
            report['form_manual_path'] = str(md_path)


def _xml_para_heading_level(p_el):
    """`w:p` XML 元素 → 大纲级别（1 基）；非标题返回 None。

    **委托给 `heading_utils.xml_para_heading_level` 的唯一实现**（C6-4）。

    为什么要用 XML 判定而不能用 `p.style.name`：在 `_remove_empty_headings`
    里拿到的是 `paragraph._p`（lxml 元素），它**没有** `style_name` 属性 ——
    原实现用 `hasattr(sib, 'style_name')` 守卫后条件恒为 False，
    导致「遇到下一个标题就停止扫描」永不生效。

    C6-4 之前，本文件与 `scripts/coverage_score.py` 各有一份样式名解析，
    且松紧不一致（本处锚定、那边 `search` 不锚定）。现两处共用同一实现。
    """
    from docx.oxml.ns import qn

    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        return None
    ol = ppr.find(qn('w:outlineLvl'))
    if ol is not None:
        try:
            return int(ol.get(qn('w:val'))) + 1      # outlineLvl 0 基 → 1 基
        except (TypeError, ValueError):
            return None
    pstyle = ppr.find(qn('w:pStyle'))
    if pstyle is None:
        return None
    # 与 coverage_score 共用同一份解析规则（严格锚定）
    return _style_heading_level_impl(pstyle.get(qn('w:val')))


def _xml_para_has_visual(p_el) -> bool:
    """段落 XML 是否含图片/图形/嵌入对象（这些"内容"的 text 为空）。

    ⚠️ 为什么必须有这个判断：
    `_remove_empty_headings` 原先只按 `p.text` 判空。在 Fix3 修好「终止条件
    恒不成立」这一缺陷后，清理才真正生效 —— 于是暴露出**静默丢图**：
        「标题下方仅有一张图片（无文字）」
        → text 判空 → 视为空标题 → 标题连同图片一起被删除。
    且"连带删除紧随的连续空白段"同样会把含图段落删掉（其 text 也是空）。
    """
    from docx.oxml.ns import qn

    # 第三轮复核补：`w:object` 之外还要覆盖 VML 老式图片、文本框、公式。
    # 这些元素同样"text 为空但承载内容"，漏判会被连带删除。
    #
    # ⚠️ 必须用 try 包住每次 qn()：`qn()` 对**未在 nsmap 中注册的前缀**会抛
    # KeyError（实测 `mc:` 在部分文档里未注册 → 整个判定崩掉，
    # 反而让所有含图段落都被判为空）。故逐项容错，任一失败只跳过该项。
    _TAGS = ('w:drawing', 'w:pict', 'w:object', 'w:txbxContent',
             'm:oMath', 'm:oMathPara', 'v:imagedata', 'mc:AlternateContent')
    for tag in _TAGS:
        try:
            if p_el.find('.//' + qn(tag)) is not None:
                return True
        except (KeyError, ValueError):
            continue      # 该前缀未注册时跳过，不影响其余判定
    return False


def _heading_level_of_style(style_name: str):
    """样式名 → 标题级别（1 基）；非标题返回 None。

    委托给 `heading_utils.style_heading_level`（C6-4 的唯一实现）。
    """
    return _style_heading_level_impl(style_name)


class DocFormatStage(Stage):
    """文档格式硬化（PDCA-Act）：自动目录 + 多级标题编号。非阻断。

    C24 第一部分（高价值、低风险）：
    - 多级标题编号：按 Heading/标题 1/2/3 层级给标题前缀 1 / 1.1 / 1.1.2，
      重建层级计数；**仅改标题文本前缀、不动正文**，且幂等（先剥离旧前缀再加重编号）。
      置于管线后段（在内容匹配 Stage 之后），故不影响 C9/C14/C20/C21 的证据锚定。
    - 自动目录：在正文最前插入 Word TOC 域（打开后更新即生成，层级 1-3）；幂等。
    纯规则、无 LLM、可逆 opt-in。
    """

    name = "doc_format"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        req = ctx.req
        result_path = ctx.get("result_path")
        return (bool(_attr(req, "enable_doc_format", True))
                and bool(result_path)
                and os.path.exists(result_path))

    @staticmethod
    def _remove_empty_headings(doc) -> None:
        """ADR-009：删除其后无任何正文/表格内容的孤立标题（含紧随的纯空白段）。

        判定：从某标题向后扫描，直到遇到下一个同级/上级标题或文档末尾；
        期间若存在非空正文段落或表格（w:tbl），视为有内容，保留；否则删除。
        附表块（「附表」H1 起）整体豁免，避免误删承载子表的父标题。
        """
        from docx.oxml.ns import qn

        paras = doc.paragraphs
        n = len(paras)
        _heading_re = re.compile(r'(?:Heading|标题)\s*\d+')
        in_appendix = False
        to_delete = []
        for i, p in enumerate(paras):
            style = (p.style.name or '') if getattr(p, 'style', None) else ''
            cur_lv = _heading_level_of_style(style)
            if cur_lv is None:
                continue
            _txt = (p.text or '').strip()
            if _txt.startswith('附') or '附表' in _txt:
                in_appendix = True
                continue
            if in_appendix:
                continue
            has_content = False
            for j in range(i + 1, n):
                ns = (paras[j].style.name or '') if getattr(paras[j], 'style', None) else ''
                _nlv = _heading_level_of_style(ns)
                # ADR-009 原意：扫到**同级或上级**标题即止（下级标题是内容的一部分，
                # 不代表本节有正文）。此前用 `if _heading_re.match(ns): break`
                # 会把下级标题也当作终止条件，与注释不符。
                if _nlv is not None and _nlv <= cur_lv:
                    break
                # 含图片的段落也算内容（其 text 为空，不能只按 text 判）
                if (paras[j].text or '').strip() or _xml_para_has_visual(paras[j]._p):
                    has_content = True
                    break
            if not has_content:
                # 检查该标题与下一标题之间是否存在表格（doc.paragraphs 不含表格，需查 XML 兄弟）
                sib = p._p.getnext()
                while sib is not None:
                    if sib.tag == qn('w:tbl'):
                        has_content = True
                        break
                    # PDCA-C6 修复：原写法是
                    #     `sib.style_name or ''` 且用 hasattr 守卫 ——
                    # 但 lxml 元素**没有 style_name 属性**，hasattr 恒为 False，
                    # 该条件恒不成立 → 永不因「遇到下一个标题」而 break，
                    # 会一路向下扫到任意一个表格，把本该删除的空标题判为"有内容"。
                    # 结果：本函数（ADR-009 空标题清理）在含表格的文档里形同失效。
                    # 现改为按 XML 判定大纲级别（w:outlineLvl）或段落样式 id，
                    # 并且只在遇到**同级/上级**标题时停止（ADR-009 原意）。
                    if sib.tag == qn('w:p'):
                        _sib_lv = _xml_para_heading_level(sib)
                        if _sib_lv is not None and _sib_lv <= cur_lv:
                            break
                    sib = sib.getnext()
            if not has_content:
                to_delete.append(p._p)
        for el in to_delete:
            # 第三轮复核：`to_delete` 里可能有**两个相邻的空文本标题**，
            # 而"连带删除紧随空白段"会把后一个也一并删掉（它 text 为空），
            # 于是轮到它时 `getparent()` 已是 None → AttributeError →
            # 整个 doc_format 静默失效（不编号、不插目录）。
            if el.getparent() is None:
                continue
            # 连带删除紧随其后的连续空白段，避免残留空行。
            # ⚠️ 含图片的段落不可删（其 text 为空但承载内容）。
            nxt = el.getnext()
            while (nxt is not None and nxt.tag == qn('w:p')
                   and not (nxt.text or '').strip()
                   and not _xml_para_has_visual(nxt)):
                _n = nxt.getnext()
                nxt.getparent().remove(nxt)
                nxt = _n
            el.getparent().remove(el)

    @staticmethod
    def _toc_already_present(doc) -> bool:
        """判断文档是否已含目录：真实 TOC 域，或「目录 / 目  录」标题段。

        生成器在生成阶段已产出目录页（含自身 TOC 域），此时本 Stage 不应
        再叠加第二份目录，否则会出现重复目录、且本 Stage 的目录被错误地
        插到封面之前。
        """
        for p in doc.paragraphs:
            if 'TOC' in p._p.xml and 'instrText' in p._p.xml:
                return True
            _t = re.sub(r'\s+', '', p.text or '')
            if _t == '目录':
                return True
        return False

    def run(self, ctx: StageContext) -> None:
        from docx import Document

        result_path = ctx.get("result_path")
        doc = Document(result_path)

        # 0) 是否已存在目录（真实 TOC 域，或「目录/目  录」标题段）。
        #    生成器在生成阶段已产出目录页（含自身 TOC 域），此时不应再叠加，
        #    否则会出现「两份目录」且本 Stage 的目录被错误地插到封面之前。
        _toc_present = self._toc_already_present(doc)

        # 0.5) 空标题清理（ADR-009）：删除其后无正文/表格内容的孤立标题，
        #      避免生成出「标题下空白」的残缺章节。附表块整体豁免。
        self._remove_empty_headings(doc)

        # 1) 多级标题编号（ADR-009）：中文一级 / （一）二级 / 1．三级；
        #    附表块（含 2.1~2.6 子表）独立、跳过编号保留原样，杜绝 15.1~15.5。
        counters = []
        numbered = 0
        # 已有标题前缀（西方 1/1.1 或 中文 一、/（一）/ 1. 等）——剥离后再加重编号，避免叠加重号
        _prefix_re = re.compile(
            r'^(?:\d+(?:\.\d+)*\s+'
            r'|[（(]?[一二三四五六七八九十百零]+\s*[、.．）)]\s*'
            r'|\d+\s*[、.．]\s*)'
        )
        _CN = '一二三四五六七八九十'
        def _cn(n):
            if n <= 0:
                return str(n)
            if n <= 10:
                return _CN[n - 1]
            if n < 20:
                return '十' + (_CN[n - 11] if n >= 11 else '')
            if n < 100:
                tens, ones = divmod(n, 10)
                return _CN[tens - 1] + '十' + (_CN[ones - 1] if ones else '')
            return str(n)
        in_appendix = False
        for p in doc.paragraphs:
            style = (p.style.name or '') if getattr(p, 'style', None) else ''
            m = re.match(r'(?:Heading|标题)\s*(\d+)', style)
            if not m:
                continue
            level = int(m.group(1))
            if level < 1:
                continue
            _txt = (p.text or '').strip()
            # 附表独立块：从「附表」H1 起，其下所有标题（含 2.1~2.6 子表）保留原样不编号
            if level == 1 and ('附表' in _txt or _txt == '附' or _txt.startswith('附')):
                in_appendix = True
                continue
            if in_appendix:
                continue
            counters = counters[:level]
            # PDCA-C6：层级跳跃时必须**补足到 level 个**，而不是只补 1 个。
            # 原实现用 `if`（只 append 一次），当 `len(counters)` 与 `level`
            # 相差 >1 时补不满，随后 `counters[level-1]` 越界 →
            # 整个 doc_format Stage 抛 IndexError。
            # 触发条件：**h1 之后直接跳到 h3**（中间没有 h2）——
            # 例如 counters=[7] 且 level=3，append 一次后长度仅 2，仍不足 3。
            # 因该 Stage `blocking=False`，异常只在日志里留一行
            # 「Stage 失败（不阻断）: doc_format | IndexError」，
            # 后果是**全文标题编号静默失效**（实测 459 个 h3 全部未编号）。
            while len(counters) < level:
                counters.append(0)
            counters[level - 1] += 1
            if level == 1:
                prefix = f'{_cn(counters[0])}、'
            elif level == 2:
                prefix = f'（{_cn(counters[1])}）'
            else:
                prefix = f'{counters[level - 1]}．'
            _new = _prefix_re.sub('', _txt)
            p.text = f'{prefix}{_new}'
            numbered += 1

        # 1.5) 图表题注：为内嵌图片自动补「图N」编号题注（幂等：已有题注跳过）。
        #      仅针对 docx 内嵌图片（w:drawing），表格题注后续版本扩展。
        _assign = {}
        _fig_no = 0
        for p in doc.paragraphs:
            if not _paragraph_has_image(p):
                continue
            _nxt = p._p.getnext()
            if _nxt is not None and ((_nxt.text or '').strip().startswith(('图', '表'))):
                continue  # 已有题注，不补（不推进编号，保持后续图序连续）
            _fig_no += 1
            _assign[p._p] = _fig_no
        figures_captioned = 0
        for p in reversed(doc.paragraphs):
            n = _assign.get(p._p)
            if n is None:
                continue
            cap = doc.add_paragraph()
            r = cap.add_run(f'图{n} ')
            r.italic = True
            p._p.addnext(cap._p)
            figures_captioned += 1

        # 2) 自动目录（TOC 域）：仅当文档尚无目录时插入，置于「首个标题之前」
        #    （封面/扉页之后、正文之前），避免插到封面之前或重复生成。
        if not _toc_present:
            head = doc.add_paragraph('目录')
            # 用 Title 样式（非 Heading/标题 N，不在 TOC 大纲层级内）：
            # ① 不被多级编号正则命中（重跑时「目录」不会被编成「1 目录」破坏幂等）；
            # ② 更新域后不会成为 TOC 自引用首条。
            try:
                head.style = doc.styles['Title']
            except Exception:  # noqa: BLE001
                pass
            toc = doc.add_paragraph()
            toc._p.append(_build_toc_field())
            body = doc.element.body
            # 插入点：首个 Heading/标题 N 段落之前；若没有标题则置于正文最前
            insert_before = None
            for p in doc.paragraphs:
                st = (p.style.name or '') if getattr(p, 'style', None) else ''
                if re.match(r'(?:Heading|标题)\s*\d+', st):
                    insert_before = p
                    break
            if insert_before is not None:
                idx = body.index(insert_before._p)
                body.insert(idx, toc._p)
                body.insert(idx, head._p)
            else:
                body.insert(0, toc._p)
                body.insert(0, head._p)

        doc.save(result_path)

        report = {
            'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'summary': {'headings_numbered': numbered,
                        'figures_captioned': figures_captioned,
                        'toc_inserted': not _toc_present},
        }
        ctx.set('doc_format', report)
        try:
            self._write_markdown(ctx,report, result_path)
        except Exception:  # noqa: BLE001
            pass

    def _write_markdown(self, ctx,report, result_path):
        if not result_path:
            return
        out = Path(result_path)
        md_path = aux_path(ctx, result_path,'_文档格式增强.md')
        s = report['summary']
        lines = [
            "# 文档格式增强（PDCA-Act 自动生成）",
            "",
            f"- 生成时间：{report['generated_at']}",
            f"- 多级标题编号：{s['headings_numbered']} 个标题已编号（1 / 1.1 / 1.1.2）",
            f"- 图表题注：自动补 {s.get('figures_captioned', 0)} 张图题注（图N 顺序编号）",
            f"- 自动目录：{'已插入 Word TOC 域（打开后右键「更新域」生成）' if s.get('toc_inserted') else '文档已含目录，跳过（不重复插入）'}",
            "",
            "说明：编号仅改标题前缀、不动正文；置于内容匹配 Stage 之后，不影响证据锚定。",
        ]
        if md_path:
            md_path.write_text('\n'.join(lines), encoding='utf-8')
        report['markdown_path'] = str(md_path)


# 专项方案目录（标准《施工组织设计》必备专项方案；通用、零私有数据）。
# always=True 为核心必备方案（技术标普遍要求）；always=False 需触发词命中才补。
_SPECIAL_SCHEMES = [
    {
        'key': 'temp_power', 'title': '临时用电专项方案', 'level': 1, 'always': True,
        'triggers': ['用电', '临电', '电气', '供电', '配电', '电缆'],
        'outline': [
            '一、编制依据：按《施工现场临时用电安全技术规范》JGJ46 及现场勘测布置。',
            '二、负荷计算：统计主要用电设备，验算总负荷与变压器/发电机容量匹配并留余量。',
            '三、线路敷设：采用 TN-S 系统、三级配电两级保护，电缆埋地或架空并设标识。',
            '四、配电箱与开关箱：一机一闸一漏一箱，漏电动作电流≤30mA、动作时间≤0.1s。',
            '五、接地与防雷：重复接地电阻≤10Ω；塔吊、井架等做防雷接地。',
            '六、安全用电：持证上岗、巡检制度、夜间照明与警示，雨季加强绝缘检测。',
        ],
    },
    {
        'key': 'high_altitude', 'title': '高处作业专项方案', 'level': 1, 'always': True,
        'triggers': ['高处', '高空', '脚手架', '临边', '洞口', '攀登', '吊篮'],
        'outline': [
            '一、适用范围：坠落高度基准面 2m 及以上作业，含临边、洞口、攀登、悬空、操作平台。',
            '二、人员要求：特种作业持证、体检合格，佩戴安全带（高挂低用）与安全帽。',
            '三、防护设施：脚手架验收合格挂牌；临边洞口设防护栏杆+密目式安全网+挡脚板。',
            '四、作业管控：六级以上大风、雨雪雾天停止露天高处作业；工具入袋防坠落。',
            '五、验收与交底：作业前安全技术交底，防护设施逐层验收并留记录。',
        ],
    },
    {
        'key': 'seasonal', 'title': '季节性施工措施', 'level': 1, 'always': True,
        'triggers': ['冬', '雨', '夏', '季', '高温', '防汛', '防寒', '台风'],
        'outline': [
            '一、雨季施工：排水通畅、边坡监测、防雷接地、材料防雨防潮、脚手架基础加固。',
            '二、夏季/高温：防暑降温、避开高温时段、饮用水与急救药品配备。',
            '三、冬季施工：混凝土测温保温、防冻剂合规使用、消防与有毒气体（密闭空间通风）防控。',
            '四、台风/汛期：应急预案、大型机械防风加固、人员撤离路线明确。',
        ],
    },
    {
        'key': 'emergency', 'title': '应急救援预案', 'level': 1, 'always': True,
        'triggers': ['应急', '救援', '事故', '预案', '演练'],
        'outline': [
            '一、组织机构：成立项目应急救援小组，明确负责人、成员与联络方式。',
            '二、风险辨识：高处坠落、触电、坍塌、火灾、物体打击等分级管控。',
            '三、响应流程：报警→警戒→抢救→送医→上报，定期演练并留存记录。',
            '四、物资装备：急救箱、消防器材、通讯设备定点存放、专人管理、定期点检。',
        ],
    },
    {
        'key': 'deep_foundation', 'title': '深基坑支护专项方案', 'level': 1, 'always': False,
        'triggers': ['深基坑', '基坑', '开挖', '支护', '降水', '边坡', '地连墙'],
        'outline': [
            '一、支护选型：依地质与周边环境选排桩/地下连续墙/放坡，附计算书与图纸。',
            '二、降排水：管井/井点降水，水位监测，周边建（构）筑物沉降观测。',
            '三、开挖顺序：分层分段、先撑后挖、严禁超挖，栈桥限载。',
            '四、监测与预警：桩顶位移、周边管线沉降实时监测，超限立即停工处置。',
        ],
    },
    {
        'key': 'lifting', 'title': '起重吊装专项方案', 'level': 1, 'always': False,
        'triggers': ['起重', '吊装', '塔吊', '吊车', '吊运', '吊装机'],
        'outline': [
            '一、设备核验：起重机检测合格、司机持证，吊具索具验算破断拉力。',
            '二、作业环境：地基承载力满足，回转半径内无障碍与高压线安全距离。',
            '三、吊装作业：试吊离地 200mm 检查、持证指挥，六级及以上风停吊。',
            '四、安全措施：警戒区隔离、司索指挥一致、严禁人员停留于吊物下方。',
        ],
    },
]


def _doc_text_excluding_schemes(doc) -> str:
    """构造用于「条件触发词」检测的全文，但剔除本 Stage 已注入的专项方案章节正文。

    避免「上一轮注入的大纲含触发词（高处作业含『塔吊』、季节性含『边坡』）→
    本轮又触发同类方案」的自身反馈，破坏幂等。用户自身章节（非本 Stage 标题）
    的正文仍参与触发检测，故用户原文确实含相关工程特征时仍会正确补入。
    """
    _scheme_titles = {s['title'] for s in _SPECIAL_SCHEMES}
    lines = []
    in_scheme = False
    for p in doc.paragraphs:
        st = (p.style.name or '') if getattr(p, 'style', None) else ''
        is_head = st.startswith('Heading') or st.startswith('标题')
        t = (p.text or '').strip()
        if is_head:
            in_scheme = t in _scheme_titles
            if in_scheme:
                continue  # 跳过我们注入的章节标题本身
        if in_scheme:
            continue
        if t:
            lines.append(t)
    return '\n'.join(lines)


class SpecialSchemeStage(Stage):
    """专项方案自动补全（PDCA-Act）。非阻断。

    C22（完善技术标内容）：技术标常因缺必备专项方案被扣分/废标。本 Stage 扫描
    生成稿，对「核心必备方案（always）」或「触发词命中」的专项方案，若文档尚未
    包含则补入标准化提纲（通用、零私有数据、可人工扩写），置于「附表/附录」前
    或文末。幂等（标题已存在即跳过）；可逆 opt-in。

    纯规则 + 模板，无 LLM、无外部依赖。
    """

    name = "special_scheme"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        req = ctx.req
        result_path = ctx.get("result_path")
        return (bool(_attr(req, "enable_special_scheme", True))
                and bool(result_path)
                and os.path.exists(result_path))

    def run(self, ctx: StageContext) -> None:
        from docx import Document

        result_path = ctx.get("result_path")
        doc = Document(result_path)

        headings = [(p.text or '').strip() for p in doc.paragraphs
                    if (p.style.name or '').startswith('Heading')
                    or (p.style.name or '').startswith('标题')]
        # 条件触发词检测仅看「用户原文」，剔除本 Stage 已注入的专项方案章节正文，
        # 否则上一轮注入的大纲含触发词（如高处作业含「塔吊」、季节性含「边坡」）
        # 会在重跑时再次触发同类方案，破坏幂等。
        doc_text = _doc_text_excluding_schemes(doc)

        def _present(title: str) -> bool:
            for h in headings:
                if title in h or h in title:
                    return True
            return False

        injected = []
        for sch in _SPECIAL_SCHEMES:
            if _present(sch['title']):
                continue
            if (not sch['always']) and not any(t in doc_text for t in sch['triggers']):
                continue
            # 插入锚点：首个「附表/附录」标题之前；无则追加文末
            anchor = None
            for p in doc.paragraphs:
                st = (p.style.name or '') if getattr(p, 'style', None) else ''
                if st.startswith('Heading') or st.startswith('标题'):
                    _t = (p.text or '').strip()
                    if '附表' in _t or '附录' in _t:
                        anchor = p
                        break
            new_ps = []
            h = doc.add_paragraph(sch['title'])
            try:
                h.style = doc.styles['Heading %d' % sch['level']]
            except Exception:  # noqa: BLE001
                pass
            new_ps.append(h)
            for line in sch['outline']:
                new_ps.append(doc.add_paragraph(line))
            if anchor is not None:
                for np in reversed(new_ps):
                    anchor._p.addprevious(np._p)
            injected.append(sch['key'])

        doc.save(result_path)

        report = {
            'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'summary': {'injected': len(injected), 'schemes': injected},
        }
        ctx.set('special_scheme', report)
        try:
            self._write_markdown(ctx,report, result_path)
        except Exception:  # noqa: BLE001
            pass

    def _write_markdown(self, ctx,report, result_path):
        if not result_path:
            return
        out = Path(result_path)
        md_path = aux_path(ctx, result_path,'_专项方案补全.md')
        s = report['summary']
        lines = [
            "# 专项方案自动补全（PDCA-Act 自动生成）",
            "",
            f"- 生成时间：{report['generated_at']}",
            f"- 自动补入专项方案：{s['injected']} 项（{', '.join(s['schemes'])}）",
            "",
            "## 补入清单",
        ]
        _catalog = {x['key']: x['title'] for x in _SPECIAL_SCHEMES}
        for k in s['schemes']:
            lines.append(f"- {_catalog.get(k, k)}")
        lines.append("")
        lines.append("说明：以上为标准化提纲，建议结合工程实际（地质、体量、工期）由技术负责人扩写并签章。")
        if md_path:
            md_path.write_text('\n'.join(lines), encoding='utf-8')
        report['markdown_path'] = str(md_path)


class ConsistencyStage(Stage):
    """跨交付物一致性校验（PDCA-Act）。非阻断。

    校验维度（防止「报告声称已响应却指不出证据」的虚假一致）：
    - 废标红线/★条款中标记「已响应(covered)」的，是否都在 docx 中定位到证据章节；
      若报告声称已响应却找不到证据锚点，属一致性缺口（可能误判/漏标）。
    - 评分项命中矩阵中「已覆盖」的项是否都锚定了证据章节。
    - 若管线启用了电子标书交付(enable_delivery)，交付物是否已实际产出。

    产出一致性结论与 _一致性校验.md；缺失任一上游交付物则优雅降级（仅校验存在部分）。
    纯规则，无 LLM、无外部依赖。
    """

    name = "consistency"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        req = ctx.req
        return (bool(_attr(req, "enable_consistency", True))
                and ctx.get("risk_report") is not None
                and bool(ctx.get("result_path")))

    # ── T4 闸门标定：用真实 docx 文本验证「已响应」是否真在文中 ──
    @staticmethod
    def _norm_text(t: str) -> str:
        import re as _re
        return _re.sub(r"[\s，。；;、：:,.!！?？()（）\[\]【】\"'\"'“”%‰]", "", t or "")

    def _doc_text(self, result_path: str) -> str:
        """读取生成稿全文（**按文档顺序**，段落与表格交错），供证据锚点比对。

        ⚠️ v12：**必须剔除文末「技术偏离表」章节**。偏离表逐条罗列招标条款原文，
        若参与「正文是否已响应」的检索，每一条 covered 条款都能在表里找到自己的
        原文 → `true_missing` 恒为 0，一致性门禁形同虚设（表给自己作证）。

        为什么不用 `checker.risk_library._extract_doc_text`：那个实现把**全部段落**
        先输出、**全部表格**后输出，偏离表表格会跑到「附表」之后，按标题切段切不干净
        （实测：切完仍留 12 行表格文本，真缺失照旧被表自证为 0）。这里按 body 顺序
        遍历，才能把「标题 + 它的表格」整段拿掉，同时保留其它表格。

        删除边界 = **下一个同级或更高级标题**（与 `deviation_stage._strip_deviation_section`
        同口径）：按「遇到附表/附录才停」定界只是碰巧正确，表后紧跟一个不带「附表」
        字样的同级小节就会被整节吞掉。
        """
        if not result_path or not os.path.exists(result_path):
            return ""
        try:
            from docx import Document
            from docx.table import Table
            from docx.text.paragraph import Paragraph

            doc = Document(result_path)
            parts: List[str] = []
            skip_level = 0            # >0 表示正在剔除该级别的偏离表章节
            for child in doc.element.body.iterchildren():
                tag = child.tag.rsplit("}", 1)[-1]
                if tag == "p":
                    par = Paragraph(child, doc)
                    txt = par.text.strip()
                    _lv = self._heading_level(par)
                    if skip_level:
                        # 边界 = 下一个**同级或更高级**标题（同级兄弟不会被吃掉）
                        if _lv and _lv <= skip_level:
                            skip_level = 0
                        else:
                            continue
                    if self._DEV_HEAD_RE.match(txt):
                        skip_level = _lv or 1      # 无样式也当一级处理，至少删到下一个标题
                        continue
                    if txt:
                        parts.append(txt)
                elif tag == "tbl":
                    if skip_level:       # 偏离表自带的表格：整张丢掉
                        continue
                    for row in Table(child, doc).rows:
                        # ⚠️ 去重集合**必须**在行内重置：`id(c._tc)` 是 lxml 代理对象地址，
                        # 上一行的 `_Cell` 包装器在本轮结束后即被回收，代理地址会被下一行
                        # 复用 → 若集合跨行累积，第二行起几乎每个单元格都被误判为「重复」。
                        # 实测 10 行表只剩 2 行、30 行表只剩 2 行 —— 正文表格证据整批丢失，
                        # 条款全被判「真缺失」（假红）。合并单元格只在**行内**重复，故按行作用域即可。
                        seen, cells = set(), []
                        for c in row.cells:
                            if id(c._tc) in seen:
                                continue
                            seen.add(id(c._tc))
                            if c.text.strip():
                                cells.append(c.text.strip())
                        if cells:
                            parts.append(" | ".join(cells))
            return "\n".join(parts)
        except Exception:  # noqa: BLE001 —— 读不到就当作「无证据」，由调用方按缺失处理
            return ""

    #: 偏离表章节标题（与 `deviation_stage.DOCX_SECTION_TITLE` / 旧链路标题同口径）。
    #: 允许前缀编号（`第8章 ` / `8 ` / `8.1 ` / `一、`），**整行必须只有标题**。
    #:
    #: ⚠️ v12 修正：原先只认「第X章（中文数字）」与「一、」，`8.1 技术偏离表` /
    #: `第8章 技术偏离表`（阿拉伯数字）**一律认不出** → 表体留在正文里继续自证，
    #: `true_missing` 静默归 0（假绿）。与 A 线 `_strip_deviation_section` 同口径。
    #: 同时保留「整行匹配」：正文里「各条款响应情况详见技术偏离表。」不得当章节起点。
    _DEV_HEAD_RE = re.compile(
        r"^\s*(?:#{1,6}\s*)?"
        r"(?:第\s*(?:[0-9]+|[一二三四五六七八九十百]+)\s*[章节][\s、.．:：]*"
        r"|[0-9]+(?:\s*[.．]\s*[0-9]+)*\s*[、.．]?\s*"
        r"|[一二三四五六七八九十]+[、.．]\s*)?"
        r"(?:技术偏离表|投标文件偏离表)\s*$")

    @staticmethod
    def _heading_level(par) -> int:
        """取段落标题级别（`Heading N` → N）；非标题返回 0。

        用**级别**而不是「遇到附表/附录就停」当删除边界：后者只是碰巧正确 ——
        表后面若紧跟一个不带「附表」字样的 H2 小节，整节会被一起吞掉。
        """
        try:
            name = str(getattr(getattr(par, "style", None), "name", "") or "")
        except Exception:  # noqa: BLE001
            return 0
        m = re.match(r"^(?:Heading|标题)\s*(\d)$", name.strip())
        return int(m.group(1)) if m else 0

    def _appears(self, text: str, doc_text: str) -> bool:
        """归一化子串命中：条款/评分项关键文本是否在生成稿中出现。"""
        if not text or not doc_text:
            return False
        n = self._norm_text(text)
        if len(n) < 6:
            # 过短文本不可靠，直接判为已锚定（避免噪声误报）
            return True
        return n[:40] in self._norm_text(doc_text)

    #: 形式/程序条款的特征词 —— 这些**不是技术标内容**，正文里本就不该有。
    #: 用户指令：电子递交方式 / 正副本份数 / 密封送达 一律标「转交形式文件」，
    #: **不得计入 true_missing**（否则每份标书都会凭空多出几处「真缺失」）。
    #:
    #: ⚠️ v12：必须覆盖**变体**，否则漏判就会掉回「真缺失」：
    #:   - 份数：`一正四副` / `一式五份` / `正本 1 份、副本 4 份`（不能只认「副本」二字）
    #:   - 递交：`电子递交` / `电子投标文件` / `通过交易平台上传` / `U 盘（优盘）`、`光盘`
    #:   - 密封：`密封送达` / `密封并加盖骑缝章` / `封套` / `封装`
    _FORMAL_RE = re.compile(
        r"电子(?:标书|投标|递交|上传|文件|交易平台|开标|文档)|"
        r"正本|副本|份数|一正|"
        r"一式\s*[一二三四五六七八九十两\d]+\s*份|"
        r"[一二三四五六七八九十两\d]+\s*正\s*[一二三四五六七八九十两\d]+\s*副|"
        r"(?:正本|副本)[^，。；、]{0,8}[一二三四五六七八九十两\d]+\s*份|"
        r"密封|封装|封套|骑缝|送达|递交方式|递交地点|"
        r"装订|胶装|签字盖章|签章|"
        r"U\s*盘|优盘|光盘|移动存储|加密锁|数字证书|"
        r"(?<![A-Za-z])CA(?![A-Za-z])")

    @classmethod
    def _scope_of(cls, item: Dict[str, Any]) -> str:
        """条款分册归属：**形式特征词优先**，其次用上游 scope，缺省 technical。

        上游 ``risk_report`` 的条目常不带 scope（旧缓存/外部构造）。若只认 scope，
        电子递交方式、正副本份数、密封送达就会被判成「已响应但全文检不到证据」的
        **真缺失** —— 拿错了尺子：技术标正文本来就不该写这些。
        用户指令：这三类一律标「转交形式文件」，不计入 ``true_missing``。
        """
        text = item.get("text") or item.get("name") or ""
        if cls._FORMAL_RE.search(text or ""):
            return "formal"
        return (item.get("scope") or "technical").strip() or "technical"

    #: 形式文件三分类（供一致性报告分组披露）
    _FORM_KINDS = (
        ("电子递交", re.compile(r"电子(?:标书|投标|递交|上传|文件|交易平台|开标|文档)|"
                                r"U\s*盘|优盘|光盘|移动存储|CA|加密锁|数字证书")),
        ("份数", re.compile(r"正本|副本|份数|一正|"
                            r"一式\s*[一二三四五六七八九十两\d]+\s*份|"
                            r"[一二三四五六七八九十两\d]+\s*正\s*[一二三四五六七八九十两\d]+\s*副")),
        ("密封送达", re.compile(r"密封|封装|封套|骑缝|送达|递交方式|递交地点|装订|胶装|签字盖章|签章")),
    )

    @classmethod
    def _form_kind(cls, text: str) -> str:
        """把形式文件条款归到 电子递交 / 份数 / 密封送达（都不命中记「其他」）。"""
        for kind, pat in cls._FORM_KINDS:
            if pat.search(text or ""):
                return kind
        return "其他"

    def run(self, ctx: StageContext) -> None:
        rr = ctx.get("risk_report") or {}
        sm = ctx.get("scoring_matrix") or {}
        dl = ctx.get("delivery") or {}
        req = ctx.req
        result_path = ctx.get("result_path")

        # 红线/★条款：已响应
        _clauses = (rr.get("red_lines") or []) + (rr.get("star_clauses") or [])
        _covered_risk = [x for x in _clauses if x.get("covered")]
        # ── v11.1（2026-10-27）：**只有 technical 条款**才做「正文有证据」判定 ──
        # 商务（保证金/质保金/报价）与形式（有效期/盖章/密封/份数）条款按设计
        # **不写进技术标正文**，改由《非技术标响应清单》承接、在商务标/投标函里办理。
        # 若仍对它们做「已响应但全文检不到证据」检查，这些条款 100% 被判真缺失 ——
        # 属于拿错了尺子：正文里本来就**不该**有它们。
        _risk_tech = [x for x in _covered_risk if self._scope_of(x) == "technical"]
        _risk_nontech = [x for x in _covered_risk if self._scope_of(x) != "technical"]
        _risk_form = [x for x in _risk_nontech if self._scope_of(x) == "formal"]
        risk_covered = len(_covered_risk)
        risk_nontech = len(_risk_nontech)
        risk_form = len(_risk_form)
        # 评分项：已覆盖
        _items = sm.get("items") or []
        _cov_items = [it for it in _items if it.get("status") in ("covered", "strong")]
        scoring_covered = len(_cov_items)

        # T4 闸门标定：逐条比对真实 docx 文本
        #   anchored      = 上游已记录 evidence_section 或 关键文本在文中检索到
        #   unanchored    = 已标记响应但无 evidence_section，且关键文本在文中（内容已在，仅锚点未记录）→ 软提示
        #   truly_missing = 已标记响应，但关键文本全文检索不到 → 真缺口（计入一致性分）
        doc_text = self._doc_text(result_path)

        # D1-②：需求响应闭环（C21）已记录每条需求的写入章节，作为显式锚点回灌一致性闸门
        _rc = ctx.get("req_closure") or {}
        _rc_map = {}
        for _it in (_rc.get("items") or []):
            _lab = self._norm_text(_it.get("label") or "")
            _sec = _it.get("section")
            if _lab and _sec:
                _rc_map[_lab] = _sec

        def _classify(items, key):
            anchored, unanchored, missing = [], [], []
            for it in items:
                txt = (it.get(key) or "")[:80]
                _ntxt = self._norm_text(txt)
                # 认领 C21 锚点：同一需求文本既被 C21 写入某章节，即视为已锚定
                if _ntxt and _ntxt in _rc_map:
                    if not it.get("evidence_section"):
                        it["evidence_section"] = _rc_map[_ntxt]
                    anchored.append(it)
                elif it.get("evidence_section") or self._appears(txt, doc_text):
                    anchored.append(it)
                elif txt:
                    missing.append(it)          # 已响应但全文检不到 → 真缺失
                else:
                    unanchored.append(it)       # 无文本可比对 → 仅未锚定（软提示）
            return anchored, unanchored, missing

        _ra, _ru, _rm = _classify(_risk_tech, "text")
        _sa, _su, _sm = _classify(_cov_items, "name")
        risk_no_ev = len(_rm)
        scoring_no_ev = len(_sm)
        unanchored_count = len(_ru) + len(_su)

        # 交付物一致性：启用交付则应有交付物产出。
        delivery_expected = bool(_attr(req, "enable_delivery", True))
        _DL_DONE = ("delivered", "manifest_only", "success", "done", "ok")
        delivery_executed = bool(dl and dl.get("status") in _DL_DONE)
        delivery_missing = delivery_expected and not delivery_executed

        inconsistencies = []
        for x in _rm:
            inconsistencies.append(f"[真缺失] 红线/★条款已标记响应但全文未检到证据：{x.get('text', '')[:40]}")
        for it in _sm:
            inconsistencies.append(f"[真缺失] 评分项已覆盖但全文未检到证据：{it.get('name', '')}")
        # 形式文件（电子递交/份数/密封/送达）：**转交**而非缺失 —— 不进真缺失
        _form_by_kind: dict[str, int] = {}
        for x in _risk_form:
            _txt = x.get('text') or x.get('name') or ''
            _kind = self._form_kind(_txt)
            _form_by_kind[_kind] = _form_by_kind.get(_kind, 0) + 1
            inconsistencies.append(
                f"[转交形式文件]〔{_kind}〕电子递交/份数/密封类条款由投标函与形式文件办理，"
                f"不计入技术标真缺失：{_txt[:40]}")
        for x in _ru + _su:
            inconsistencies.append(f"[未锚定] 已响应但证据锚点未记录（内容疑似已在文中，建议补全锚点）："
                                   f"{(x.get('text') or x.get('name') or '')[:40]}")
        # v12 契约 §3.3：电子标书交付未产出是**形式文件事项**（导出/签章/上传由人工在
        # 交易平台办理），不是技术标正文缺陷 —— 判 `form_manual`，不计入 true_missing。
        if delivery_missing:
            inconsistencies.append(
                "[形式文件人工办理]（form_manual）电子标书交付未产出："
                "属形式文件/电子递交环节（导出、CA 签章、平台上传），由投标人人工办理，"
                "不计入技术标真缺失")

        # T4：一致性分只扣「真缺失」，未锚定仅轻扣，避免狼来了
        gaps = risk_no_ev + scoring_no_ev
        consistency_score = max(0, 100 - gaps * 10 - unanchored_count * 2)
        if gaps == 0 and unanchored_count == 0:
            verdict = "一致"
        elif gaps == 0:
            verdict = f"内容一致，{unanchored_count} 处证据锚点建议补全（不影响提交）"
        else:
            verdict = f"存在 {gaps} 处真缺失（请逐项核对）"

        report = {
            'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'risk_covered': risk_covered,
            'risk_technical': len(_risk_tech),
            # 非技术条款（商务/形式/资格）：不由技术标正文承接，
            # 交《非技术标响应清单》，**不计入真缺失**
            'risk_nontech_delegated': risk_nontech,
            # 形式文件（电子递交/份数/密封/送达）：转交投标函与形式文件，
            # **不计入真缺失**（用户指令：不得把电子递交方式计为技术标缺陷）
            'form_delegated': risk_form,
            # v12：形式文件三分类计数（电子递交 / 份数 / 密封送达 / 其他），
            # 供报告分组披露 —— 三类都必须落在 [转交形式文件]，true_missing 保持 0。
            'form_delegated_by_kind': _form_by_kind,
            'risk_without_evidence': risk_no_ev,
            'scoring_covered': scoring_covered,
            'scoring_without_evidence': scoring_no_ev,
            'unanchored_count': unanchored_count,
            'delivery_expected': delivery_expected,
            'delivery_executed': delivery_executed,
            # v12 契约 §3.3：交付未产出 = 形式文件人工办理（form_manual），
            # 计入本字段而**不**计入 gap_count / truly_missing。
            'form_manual_count': (1 if delivery_missing else 0),
            'form_manual_items': ([{
                'text': '电子标书交付未产出（导出/CA 签章/平台上传须人工办理）',
                'source': 'form_manual',
                'scope': 'formal',
            }] if delivery_missing else []),
            'inconsistencies': inconsistencies,
            'gap_count': gaps,
            'truly_missing': gaps,
            'consistency_score': consistency_score,
            'verdict': verdict,
        }
        ctx.set("consistency", report)
        try:
            self._write_markdown(ctx,report, result_path)
        except Exception:  # noqa: BLE001
            pass

    def _write_markdown(self, ctx,report, result_path):
        if not result_path:
            return
        out = Path(result_path)
        md_path = aux_path(ctx, result_path,'_一致性校验.md')
        s = report
        _dl_state = ('已产出' if s['delivery_executed']
                     else ('未产出' if s['delivery_expected'] else '—'))
        # v12：一致性结论只是**分项**（证据锚点是否成立），提交判决只有一个，
        # 引 FinalReadiness；本 Stage 不自己下"能不能交"的结论。
        _fr = ctx.get("final_readiness") if hasattr(ctx, "get") else None
        _fr_verdict = (str((_fr or {}).get("verdict") or "").strip()
                       if isinstance(_fr, dict) else "")
        lines = [
            "# 跨交付物一致性校验（PDCA-Act 自动生成 · T4 闸门标定）",
            "",
            f"- 生成时间：{s['generated_at']}",
            f"- **一致性结论：{s['verdict']}**（分项，不等于提交判决）",
            f"- **提交判决：{_fr_verdict or '见最终判决'}**（唯一结论，同源 FinalReadiness）",
            f"- 一致性评分：{s['consistency_score']}/100",
            "",
            "## 校验明细",
            f"- 废标红线/★：已响应 {s['risk_covered']} 条（其中技术条款 {s.get('risk_technical', s['risk_covered'])} 条，"
            f"**真缺失 {s['risk_without_evidence']}** 条，未锚定 {s.get('unanchored_count', 0)} 条）",
            f"- 非技术条款（商务/形式/资格）：{s.get('risk_nontech_delegated', 0)} 条 —— "
            "**不由技术标正文响应**，已交《非技术标响应清单》，不计入真缺失",
            f"- 其中形式文件条款（电子递交/正副本份数/密封送达）：{s.get('form_delegated', 0)} 条 —— "
            "**转交形式文件**办理，不计入真缺失"
            + (f"（分类："
               + "、".join(f"{k} {v} 条" for k, v in
                           (s.get('form_delegated_by_kind') or {}).items())
               + "）" if s.get('form_delegated_by_kind') else ""),
            f"- 评分项：已覆盖 {s['scoring_covered']} 项，其中 **真缺失 {s['scoring_without_evidence']}** 项",
            f"- 电子标书交付：{'预期' if s['delivery_expected'] else '未启用'}，{_dl_state}"
            + ("（属形式文件人工办理 form_manual，**不计入真缺失**）"
               if s.get('form_manual_count') else ""),
            "",
            "## 不一致清单（[真缺失]=影响提交 / [转交形式文件]=不属技术标 / [未锚定]=建议补全锚点）",
        ]
        if s['inconsistencies']:
            for i, inc in enumerate(s['inconsistencies'], 1):
                lines.append(f"{i}. {inc}")
        else:
            lines.append("无不一致项：所有「已响应/已覆盖」均在文中检索到证据。")
        if md_path:
            md_path.write_text('\n'.join(lines), encoding='utf-8')
        report['markdown_path'] = str(md_path)


def _fmt_ratio(r: Any) -> str:
    return f"{r * 100:.0f}%" if isinstance(r, (int, float)) else "—"


# ── P1-④（v9.15.0）：红项三分类 —— 只有①该扣内容分 ────────────────
#
# 病灶（G3 实测）：体检把三类完全不同的东西混在一起计扣分，导致
#   「初稿可用率 20%」「不建议提交（高风险）」，而**技术标内容真缺陷为 0**。
#   197 条红项实测分类：①内容缺陷 0 / ②交付前人工动作 91 / ③需补数据 27 / ④尺子误报 74。
#
# 三类的处置完全不同：
#   ① content —— 内容真缺，必须改稿 → **计入内容分**
#   ② manual  —— 盖章/签字/装订/密封/份数/CA 签章/出席开标/缴保证金
#                → 独立的「交付前人工动作清单」，**不计入内容分**
#   ③ data    —— 资质/证照/业绩/财务/信用/行贿记录/保证金账户/人员信息
#                → 独立的「需补数据清单」，**不计入内容分**
#
# 判定顺序 content → data → manual（data 优先于 manual，因为证照类往往同时提到"盖章"）。
_K_CONTENT = re.compile(
    r'未覆盖|未响应|缺失方案|方案缺失|内容缺失|未写|篇幅|章节内容|章节缺失|响应率|评分项|'
    r'偏离表|技术方案|施工组织|专项方案|重难点|进度计划|质量目标|安全技术措施')


def _action_text(item) -> str:
    """取用于分类的**最具体**文本。

    ⚠️ v9.15.1 踩过的坑：直接拿 `content` 分类会把「主题 + 补救说明」的长文本
    一并喂进分类器 —— 而补救说明里含「密封要求**章节**」这类词，
    会把 41 条盖章/签字类 finding 误判成 content（实测合规健康分被压到 40）。
    → **优先用 `title`（主题位）**，没有再用 content/desc。
    """
    if isinstance(item, str):
        return item
    if not isinstance(item, dict):
        return ''
    return (item.get('title') or item.get('content')
            or item.get('desc') or item.get('text') or '')
_K_DATA = re.compile(
    r'资质|营业执照|安全生产许可|证书|业绩|审计报告|财务报表|纳税|社保|信用|失信|'
    r'行贿|保函|资信证明|获奖|人员配置|项目经理|项目负责人|职称|保证金账户|'
    r'基本存款账户|开户许可|中小企业|信誉|资格|保证金|执业|岗位登记|项目管理机构')
_K_MANUAL = re.compile(
    r'公章|鲜章|电子章|盖章|签字|签章|签署|装订|胶装|线装|密封|份数|正本|副本|'
    r'骑缝|U盘|光盘|扫描件|CA|数字证书|身份证明|授权委托书|身份证|法定代表人|投标函|'
    r'开标会|递交|上传|缴纳|保证金|承诺函|承诺书')

# ── v9.15.0 P1 残留 1：**不属于本次投标人任何一类待办**的条目 ──────────
#
# 病灶：新「内容缺陷」桶里混进 9 条，**没有一条是技术标内容缺陷** ——
# 把 ④类误报从一个桶搬到了另一个桶（该桶注释自己写着"必须是 0"）。
# 三类来源，全部剔除：
#   ① 招标方 / 招标代理机构 / 评标委员会 **主体自身**的信息与签章位 —— 投标人无从处置；
#   ② **废标规则条文**（"什么情况会废标"）—— 那是招标文件的规则描述，不是待补内容；
#   ③ **商务条款**（招标代理费、最高投标限价）—— 不属技术标，也非投标人待办动作。
_K_OTHER_PARTY = re.compile(
    r'招标人|招标代理|采购人|评标委|评委|经办人|监督管理部门|行政监督|综合监督管理')
# 纯指针行：「符合第二章…第 X 项规定」本身不含动作，只是评审表里指向别处。
# 与 parser 的 `_RE_PROCEDURAL` 同口径 —— **同一语义必须用同一张表**（老毛病）。
_K_POINTER_ROW = re.compile(r'符合第[一二三四五六七八九十百\d]+章|见投标人须知前附表')
_K_DISQUALIFY_RULE = re.compile(
    r'即废标|将被否决|可能被否决|否决其投标|否决投标|应当否决|其投标被否决')
_K_BIZ_CLAUSE = re.compile(r'招标代理费|最高投标限价')

# F1（v9.15.1）：匹配前**归一化空白**。
# 病灶：招标文件模板里主体名常写成「招 标 人 」（字间带空格）、
# 「评标委会员」（变体/错字），按原样字符串匹配会整条漏掉 ——
# v5 实测漏掉「招 标 人 ： 工程名称： 评标委会员负责人（签字）：」。
# 故先剥空白再匹配；`评标委` 用前缀以覆盖 评标委员会 / 评标委会员。
_WS = re.compile(r'\s+')


def _classify_action(msg: str, deviation_allowed: bool = True) -> str:
    """把一条待办分到 content / data / manual / exclude 四类。

    只有 **content** 计入内容分；manual(②)/data(③) 各成清单；exclude(④) 直接剔除。
    判定顺序：剔除档 → content → data → manual（剔除档最先，否则「招标人盖章」会被
    后面的 `盖章` 规则捞成 manual）。
    """
    t = msg or ''
    tn = _WS.sub('', t)          # F1：先归一化空白，再匹配
    # v9.15.1：招标文件明确「不允许偏离」时，**偏离表类模式对本项目不适用** ——
    # 系统已按 deviation_allowed 正确改为输出《投标文件响应性承诺》，
    # 再报「偏离表缺失」就是拿一个不适用的通用模式扣分。
    if not deviation_allowed and '偏离' in tn:
        return 'exclude'
    if (_K_OTHER_PARTY.search(tn) or _K_POINTER_ROW.search(tn)
            or _K_DISQUALIFY_RULE.search(tn) or _K_BIZ_CLAUSE.search(tn)):
        return 'exclude'
    if _K_CONTENT.search(tn):
        return 'content'
    if _K_DATA.search(tn):
        return 'data'
    if _K_MANUAL.search(tn):
        return 'manual'
    return 'content'      # 兜底计入内容 —— 宁可严格，不可放过


# 整改优先级里的「汇总行」不是单条待办（如"废标红线/★条款未响应 11 条"），
# 拿它去跑 `_classify_action` 会因含"未响应"被判成「内容」——
# 与「内容缺陷 0 条」自相矛盾（v4 实测踩到）。故汇总行单独定档。
_BLOCKER_TAG_RULES = (
    (re.compile(r'暗标泄漏|评分项未覆盖|评分项弱项'), '内容'),
    (re.compile(r'资格要求未响应'), '③数据'),
    (re.compile(r'形式要件缺项'), '②人工'),
    (re.compile(r'风险库高危项|废标红线|★条款未响应|跨交付物一致性'), '②③交付前'),
)


def _form_action_msg(f) -> str:
    """形式要件缺项的统一消息形态 —— **②清单与合规健康分必须用同一条**。

    ⚠️ v9.15.1 踩过的坑：清单用带前缀的消息（含「需签字/盖章/装订/密封」→ 天然归 ②），
    而健康分用**裸 label** 分类 —— 个别 label 落进兜底 content，
    于是出现「内容缺陷 0 条」与「健康分被扣 10」自相矛盾。
    **同一语义的两处必须用同一份文本**（同源不一致的老毛病）。
    """
    return f"形式要件缺失〔需签字/盖章/装订/密封〕：{(f or {}).get('label', '')}"


def _content_health_score(red_lines, star, form_checks, lib_findings,
                          dark_leaks: int = 0, deviation_allowed: bool = True) -> dict:
    """F2（v9.15.1）：**内容风险分** —— 只反映 content 类风险，越高越可控。

    ## 为什么叫「内容风险分」而不是「合规健康分」（2026-10-27 更名）

    本函数**只统计 content 类**（`_classify_action(...) == 'content'`）：
    形式要件缺项、盖章签字、资格数据这些根本不计入（它们归 ②人工 / ③数据）。
    而旧名「合规健康分」会让读者以为它是**整份投标文件**的健康度 ——
    实测就出现过「形式要件缺 1、高危 3，分数仍显示 100/100」的观感矛盾。
    更名后口径自明：它衡量的只是技术标**内容**这一维。

    旧公式把 ②③④ 全量扣进去（47 条高危里 41 条是盖章签字 + 56 条形式要件），
    直接把分压到 0 —— 与同一页的「技术标内容：可提交」**自相矛盾**。
    v9.15.0 只改了标签、没改值；本函数把值也修过来。

    ⚠️ 扣分权重必须与展示文案**逐项一致**（`report_stages.py` 的「内容风险分」那一行）：
    未响应 ×15 / 形式要件 ×10 / 暗标泄漏 ×20 / 风险库高危 ×5。

    Returns:
        {'score': int, 'content_uncovered': int, 'content_library_high': int,
         'content_form_issues': int}
        content 类为 0 且无暗标泄漏时 → 100。
    """
    c_unc = sum(1 for x in list(red_lines or []) + list(star or [])
                if not x.get('covered')
                and _classify_action(_action_text(x), deviation_allowed) == 'content')
    c_lib = sum(1 for f in (lib_findings or [])
                if f.get('level') == 'high'
                and _classify_action(_action_text(f), deviation_allowed) == 'content')
    c_form = sum(1 for f in (form_checks or [])
                 if not f.get('covered')
                 and _classify_action(_form_action_msg(f), deviation_allowed) == 'content')
    score = 100 - c_unc * 15 - c_lib * 5 - c_form * 10 - int(dark_leaks or 0) * 20
    return {
        'score': max(0, min(100, score)),
        'content_uncovered': c_unc,
        'content_library_high': c_lib,
        'content_form_issues': c_form,
    }


def _blocker_tag(msg: str) -> str:
    """整改优先级汇总行的类别标签（不是内容缺陷的绝不标成「内容」）。"""
    for rx, tag in _BLOCKER_TAG_RULES:
        if rx.search(msg or ''):
            return tag
    return {'content': '内容', 'manual': '②人工', 'data': '③数据',
            'exclude': '④非本次'}[_classify_action(msg)]


def _verdict_phrase(s: Dict[str, Any]) -> str:
    # P1-③（v9.15.0）：本指标 = 100 − 各扣分项，**越高越可控**。
    # ⚠️ 它与 `bid_feasibility._score_risk` 的 `risk_score` **同名但不同义**
    #    （那个是"风险项越多分越高 = 越危险"，即越高越危险）。
    #    改名前两处极易互相误导，故此处标签写明方向，勿再简写成「废标风险分」。
    score = s.get('risk_score', 0) or 0
    lvl = '高危' if score < 60 else ('需关注' if score < 85 else '可控')
    return (f"内容风险分 **{score}/100**（越高越可控；**只统计内容类风险**；{lvl}）；废标红线/★条款 "
            f"{s.get('covered', 0)}/{s.get('total_clauses', 0)} 已响应，"
            f"{s.get('uncovered', 0)} 条未响应，请按下方整改建议逐项处理。")


def _standards_cite_disclosure(result_path: Any) -> Dict[str, Any]:
    """国标引用「核对量 + 标准库容量」披露数据（门槛 5 拒答口径的配套说明）。

    为什么必须连**容量**一起披露：标准库只收录有限标准号，正文里常见的
    ``GB 50011`` / ``GB/T 7714`` 这类只要未收录就一律进 ``unverified`` ——
    这是**设计行为**（拒答：不猜标准名、不猜年份），但若不说明容量，读者会把
    大量「待核实」误读成「系统在偷懒」或「引用有误」。故把「核对了多少条 /
    库总共能核对多少个标准号」两个数一起给出。

    实现纪律（勿改）：
    - ``standards_cite`` / ``pre_submit_review`` **自 2026-10-09 起随包分发**（取消分版，
      免费版即全功能版）。下面的 ImportError 处理因此是**纯防御性兜底**，
      不再是"免费包缺模块"的必需路径 —— 包完整性由 ``scripts/package_skill.py`` 的
      ``REQUIRED_FEATURE_RELPATHS`` 正向自检把关（缺模块直接拒绝打包）。
    - 本 Stage 排在交付物 Stage **之前**（``entry.py`` 先 ``append_summary`` 再
      ``append_pro_stages``），所以此处**自算**而不是读 ctx；正文抽取复用
      ``pre_submit_review._read_docx_text``，与 ``_国标引用核对.md``
      **同源同口径** —— 两份报告的数字必须对得上，否则就是新的口径分裂。
    - **只披露，不改判定口径**：绝不把 ``unverified`` 降级成「通过」。
    """
    try:
        from .pre_submit_review import _read_docx_text
        from .standards_cite import (
            build_standards_index, check_citations, extract_standard_citations,
        )
    except Exception:  # noqa: BLE001 —— 防御性兜底：模块缺失时报错静默跳过（非异常）
        return {}
    try:
        text = _read_docx_text(result_path)
        if not text:
            return {}
        cites = extract_standard_citations(text)
        res = check_citations(cites) or {}
        capacity = len(build_standards_index() or {})
    except Exception:  # noqa: BLE001 —— 披露失败绝不阻断总览
        return {}
    return {
        "total": len(cites),
        "verified": len(res.get("verified") or []),
        "outdated": len(res.get("outdated") or []),
        "unverified": len(res.get("unverified") or []),
        "capacity": capacity,
    }


class SummaryStage(Stage):
    """投标体检总览（Go/No-Go）。非阻断。

    合并已有交付物（risk_report / scoring_matrix / delivery / schedule_chart），
    输出一页纸可执行总览：综合结论 + 关键指标 + 按风险排序的整改清单。
    纯只读聚合，不修改任何既有报告，便于在管线末尾挂接；缺任一输入即优雅降级。
    """

    name = "summary"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        req = ctx.req
        return (bool(_attr(req, "enable_summary", True))
                and ctx.get("risk_report") is not None
                and bool(ctx.get("result_path")))

    def run(self, ctx: StageContext) -> None:
        rr = ctx.get("risk_report") or {}
        sm = ctx.get("scoring_matrix") or {}
        dl = ctx.get("delivery") or {}
        sc = ctx.get("schedule_chart") or {}
        cs = ctx.get("consistency") or {}
        ql = ctx.get("qualification") or {}
        cl = ctx.get("req_closure") or {}
        df = ctx.get("doc_format") or {}
        ss = ctx.get("special_scheme") or {}
        ns = ctx.get("national_standard") or {}
        sk = ctx.get("shell_kit") or {}
        rd = ctx.get("reference_driven") or {}
        dlh = ctx.get("dark_leak_harden") or {}
        result_path = ctx.get("result_path")
        # 门槛 5 配套：国标引用核对量 + 标准库容量（模块缺失时返回 {}，属防御性降级）
        standards_disc = _standards_cite_disclosure(result_path)

        s = rr.get("summary", {}) or {}
        risk_score = s.get("risk_score", 0) or 0
        dark_leaks = s.get("dark_bid_leaks", 0) or 0
        lib_high = s.get("library_high", 0) or 0
        form_issues = s.get("form_issues", 0) or 0
        uncovered_clauses = s.get("uncovered", 0) or 0
        kw_ratio = s.get("keyword_hit_ratio")
        semantic_hits = s.get("semantic_hits", 0) or 0
        exact_hits = s.get("exact_hits", 0) or 0

        sc_total = sm.get("total", 0) or 0
        sc_uncovered = sm.get("uncovered", 0) or 0
        sc_weak = sm.get("weak", 0) or 0

        consistency_gaps = cs.get("gap_count", 0) or 0
        consistency_unanchored = cs.get("unanchored_count", 0) or 0

        ql_summary = ql.get("summary", {}) or {}
        qual_total = ql_summary.get("total", 0) or 0
        qual_uncovered = ql_summary.get("uncovered", 0) or 0

        blockers = []
        if dark_leaks > 0:
            blockers.append(("致命", f"暗标泄漏 {dark_leaks} 处 —— 提交即废标，必须清除"))
        dark_residual = dlh.get('leaks_after', 0) or 0
        if dark_residual > 0:
            blockers.append(("致命", f"暗标隐藏泄漏面残留 {dark_residual} 处（页眉/页脚/水印/文档属性）—— 提交即废标，必须清除"))
        if lib_high > 0:
            blockers.append(("高危", f"风险库高危项 {lib_high} 项（承诺缺失/资质过期等）"))
        if uncovered_clauses > 0:
            blockers.append(("高危", f"废标红线/★条款未响应 {uncovered_clauses} 条"))
        if sc_uncovered > 0:
            blockers.append(("中危", f"评分项未覆盖 {sc_uncovered}/{sc_total} 项，将直接丢分"))
        if form_issues > 0:
            blockers.append(("中危", f"形式要件缺项 {form_issues} 项（签字/盖章/装订/密封等）"))
        if qual_uncovered > 0:
            blockers.append(("高危", f"资格要求未响应 {qual_uncovered}/{qual_total} 项（资格不符=废标风险）"))
        if consistency_gaps > 0:
            blockers.append(("中危", f"跨交付物一致性真缺失 {consistency_gaps} 处（已响应却全文检不到证据/交付未产出）"))
        # F3（v9.15.1）：删除「综合废标风险分 X/100 偏低，请复核」这条 ——
        # 旧语义（低分=异常）与更名后的「合规健康分（越高越可控）」**方向相反**，
        # 且内容缺陷已由顶行「技术标内容：…」直接表达，本条纯属误导。
        # 该分现在只在「关键指标」里陈述，不再作为整改项。

        # 提交前最终核对清单：必须先处理的（致命/高危）+ 通用提交提醒
        checklist = []
        for b in blockers:
            checklist.append({"level": b[0], "msg": b[1],
                              "mandatory": b[0] in ("致命", "高危")})
        checklist += [
            {"level": "提示", "msg": "已用 CA 证书对电子标书 PDF 签章（如平台要求）", "mandatory": False},
            {"level": "提示", "msg": "已按交易平台格式（.etnd/.XYTF/.BTBJ 等）导出并验证可打开", "mandatory": False},
            {"level": "提示", "msg": "已双人复核废标红线与评分项逐条响应", "mandatory": False},
            {"level": "提示", "msg": "已确认装订/密封/签字盖章符合招标文件要求", "mandatory": False},
        ]
        # T4 闸门标定：未锚定（内容疑似已在文中）仅作软提示，不触发"不建议提交"
        if consistency_unanchored > 0 and consistency_gaps == 0:
            checklist.append({"level": "提示", "msg":
                f"一致性锚点建议补全：{consistency_unanchored} 处已响应但证据锚点未记录（内容疑似已在文中，不影响提交）",
                "mandatory": False})

        # ── T9 量化指标披露（评分响应率 / 风险检出率 / 重复率 / 可用率 / 耗时）──
        _rf = ctx.get("risk_library_findings") or {}
        detection_rate = _rf.get("detection_rate")
        total_patterns = _rf.get("total_patterns")
        patterns_covered = _rf.get("patterns_covered")
        patterns_missing = _rf.get("patterns_missing")
        score_response_rate = (round((sc_total - sc_uncovered) / sc_total, 4)
                               if sc_total else None)
        _dd = ctx.get("dedup3d") or {}
        _dd_ok = isinstance(_dd, dict) and _dd.get("status") == "ok"
        text_repeat_rate = ((_dd.get("layers") or {}).get("text")
                            if _dd_ok else None)
        simhash_repeat_rate = _dd.get("simhash_self_similarity") if _dd_ok else None
        cross_doc_sim = ctx.get("cross_doc_similarity")
        # 初稿可用率：综合致命/高危信号扣分后的可提交就绪度（0–1）
        # ── P1-④（v9.15.0）：红项三分类，只有 ①content 扣内容分 ──────────
        # ②manual（签章装订递交）与 ③data（证照业绩信用）不是内容缺陷：
        # 它们是「人要做的事」和「要补的数据」，各自成清单，不参与内容扣分。
        _findings = ((ctx.get('risk_library_findings') or {}).get('findings') or [])
        _hi_items = [f for f in _findings if f.get('level') == 'high']
        _unc_items = [x for x in (rr.get('red_lines') or []) + (rr.get('star_clauses') or [])
                      if not x.get('covered')]
        # ⚠️ form_checks 的字段名是 `label`（不是 `name`）—— 用错会生成
        #    「形式要件缺失：」这种**空文本**，经分类器兜底落到 content，
        #    凭空撑出 56 条"内容缺陷"（v3 实测踩到）。
        #    同时显式加「签字/盖章」前缀，保证它天然归 ②manual。
        _form_msgs = [_form_action_msg(f) for f in (rr.get('form_checks') or [])
                      if not f.get('covered')]

        action_manual, action_data, action_content = [], [], []
        action_excluded = []             # ④：招标方主体 / 废标规则条文 / 商务条款
        # v9.15.1：招标文件明确「不允许偏离」时，偏离表类模式不适用 → 一并剔除
        # （注意：本作用域无 `req`，必须走 `ctx.req` —— 静态检查器抓到过一次）
        _dev_flag = bool(
            (_attr(ctx.req, "parse_result", None) or {}).get("deviation_allowed", True))

        def _put_action(_t):
            _k = _classify_action(_t, _dev_flag)
            if _k == 'exclude':
                action_excluded.append(_t)
            elif _k == 'manual':
                action_manual.append(_t)
            elif _k == 'data':
                action_data.append(_t)
            else:
                action_content.append(_t)

        for _it in _hi_items:
            _put_action(_action_text(_it))
        for _x in _unc_items:
            _put_action(_action_text(_x))
        # 形式要件缺项：**同样走分类器**（原先无条件塞进 ②manual，
        # 导致「招标人法定代表人（签字）：」这类招标方签章位混进人工清单 —— P1 残留 3）
        for _m in _form_msgs:
            _put_action(_m)

        n_content = len(action_content)
        _avail = 100
        if dark_leaks:
            _avail -= 40
        # ⚠️ 只用 **content 类** 扣分；②manual / ③data 走独立清单，不计入可用率
        if n_content:
            _avail -= min(60, n_content * 6)
        draft_usability_rate = round(max(0, min(100, _avail)) / 100, 4)
        # 生成耗时：管线 meta 计时
        # 注：orchestrator 在整轮循环结束后才写 finished_at，而本 Stage 运行于循环内
        # （最后一个 Stage），故此处若尚未落戳则先补戳，确保耗时可被披露（T9）。
        _meta = ctx.meta or {}
        if _meta.get("started_at") and not _meta.get("finished_at"):
            _meta["finished_at"] = time.time()
        generation_duration_ms = None
        if _meta.get("started_at") and _meta.get("finished_at"):
            generation_duration_ms = round((_meta["finished_at"] - _meta["started_at"]) * 1000, 1)

        # D1-③：评审自检结论（EvaluatorCheck）与规则闸门交叉呈现，消除两 verdict 张力
        ev = ctx.get("evaluator_check")
        ev_passed = None
        ev_high = 0
        ev_coverage = None
        ev_score = None
        evaluator_verdict = None
        if isinstance(ev, dict):
            _ev_risks = ev.get("risks") or {}
            ev_high = len(_ev_risks.get("high_risks") or [])
            ev_coverage = (ev.get("coverage") or {}).get("coverage_rate")
            ev_score = (ev.get("score_prediction") or {}).get("score_percentage")
            ev_passed = bool(ev.get("passed"))
            if ev_passed:
                evaluator_verdict = (
                    f"评审自检通过（覆盖率{ev_coverage*100:.1f}%，预测得分{ev_score:.1f}%，"
                    f"无高风险废标项）"
                )
            else:
                warnings = ev.get("warnings") or []
                evaluator_verdict = f"评审自检警示：{len(warnings)} 项（含{ev_high}项高风险废标风险）"

        # ── P1 残留 2：判决拆两条，**只有 content 类决定内容判决** ──────────
        # 病灶：顶行仍是「不建议提交（高风险）」，而它由 ②③ 的条数驱动 ——
        # 我只改了 draft_usability_rate，判决没改。
        # 现在：内容判决只看 content（+暗标泄漏这类硬伤）；②③ 并列陈述、不参与判决。
        _n_content = len(action_content)
        _n_manual = len(action_manual)
        _n_data = len(action_data)
        if dark_leaks > 0:
            content_verdict = f"不可提交（暗标泄漏 {dark_leaks} 处 —— 属硬伤，提交即废标）"
        elif _n_content > 0:
            content_verdict = f"需整改（内容缺陷 {_n_content} 条）"
        else:
            content_verdict = "可提交（内容缺陷 0 条）"
        pending_verdict = (
            f"人工动作 {_n_manual} 项 + 待补数据 {_n_data} 项（独立清单，不参与内容判决）"
            if (_n_manual or _n_data) else "无"
        )
        # 兼容旧字段：verdict 不再表达"整份标书可不可以交"，只表达内容结论
        verdict = f"技术标内容：{content_verdict}"

        # ── D1-③ 对称化：两闸「谁更严」双向都要有显式信号 ──────────────
        # 背景：原先只有 `gate_divergence`（规则闸门更严 + 评审自检通过）。反方向
        # （评审自检未通过 / 检出高风险废标项，而规则闸门放行）没有任何字段，
        # 读报告的人容易把「没有 gate_divergence」误读成「两闸一致 = 一切正常」。
        # 故补反方向字段；`gate_divergence` 的既有语义**保持不变**（下游有消费）。
        # 判定基准：规则闸门的「严」= blockers 里出现 致命/高危；放行 = 二者皆无。
        # 注意必须用 `isinstance(ev, dict)` 判定「评审自检真的跑过」：若 evaluator_check
        # 缺失或形态异常（非 dict），`ev_passed` 为 None，用 `not ev_passed` 会误判成
        # 「评审更严」。evaluator 未运行 → 无分歧。
        _ev_ran = isinstance(ev, dict)
        _gate_has_fatal = any(b[0] == "致命" for b in blockers)
        _gate_has_hard = any(b[0] == "高危" for b in blockers)
        gate_divergence = (ev is not None and ev_passed and _gate_has_hard)
        review_stricter_than_gate = bool(
            _ev_ran and (not ev_passed or ev_high > 0)
            and not _gate_has_fatal and not _gate_has_hard)

        # B3/D4：知识库与零幻觉状态（仅当 enable_kb_rag 启用且有产出）
        _kb_rag = ctx.get("kb_rag") or {}
        _kb_fc = ctx.get("kb_factcheck") or {}
        kb_status = _kb_fc.get("status") or _kb_rag.get("status") or "未启用"
        kb_loaded = bool(_kb_fc.get("kb_loaded")) or _kb_rag.get("status") == "ok"
        kb_retrieved = _kb_rag.get("retrieved_count") or 0
        kb_flagged = _kb_fc.get("flagged_count") or 0
        # 门槛 5：知识库未收录（拒绝背书）计数
        kb_uncovered = _kb_fc.get("uncovered_count") or 0
        kb_refusal = _kb_fc.get("refusal") or ""
        kb_is_demo = bool(_kb_fc.get("kb_is_demo"))
        kb_entry_count = _kb_rag.get("entry_count") or 0

        summary = {
            # ⚠️ v12：`verdict` 是**分项**文本（技术标内容），**不是**提交判决。
            # 真正的提交判决读 `summary['final_readiness_verdict']`（同源
            # FinalReadiness），本 Stage 不自己下结论。
            "verdict": verdict,
            "verdict_is_final": False,
            "final_readiness_verdict": (
                (ctx.get("final_readiness") or {}).get("verdict")
                if isinstance(ctx.get("final_readiness"), dict) else ""),
            # P1 残留 2：内容判决与交付前待办**并列**，后者不影响前者
            "content_verdict": content_verdict,
            "pending_verdict": pending_verdict,
            # D1-③：交叉呈现两路结论
            "evaluator_verdict": evaluator_verdict,
            "evaluator_passed": ev_passed,
            "evaluator_high_risks": ev_high,
            "evaluator_coverage_rate": ev_coverage,
            "evaluator_score_percentage": ev_score,
            "gate_divergence": gate_divergence,
            # D1-③ 对称化：评审自检更严（未通过 / 检出高风险）而规则闸门放行
            "review_stricter_than_gate": review_stricter_than_gate,
            # B3/D4：知识库与零幻觉
            "kb_status": kb_status,
            "kb_loaded": kb_loaded,
            "kb_is_demo": kb_is_demo,
            "kb_entry_count": kb_entry_count,
            "kb_retrieved": kb_retrieved,
            "kb_flagged": kb_flagged,
            "kb_uncovered": kb_uncovered,
            "kb_refusal": kb_refusal,
            # 门槛 5 配套披露：国标引用核对量 + 标准库容量（**只披露，不改判定口径**）
            # None = 模块缺失 / 成稿读不到正文 → 报告里整行不出现
            "standards_cite_total": standards_disc.get("total"),
            "standards_cite_verified": standards_disc.get("verified"),
            "standards_cite_outdated": standards_disc.get("outdated"),
            "standards_cite_unverified": standards_disc.get("unverified"),
            "standards_db_capacity": standards_disc.get("capacity"),
            "kb_factcheck_report": ctx.get("kb_factcheck_report"),
            "risk_score": risk_score,
            "dark_bid_leaks": dark_leaks,
            "dark_leak_residual": dark_residual,
            "dark_leak_harden": dlh,
            "library_high": lib_high,
            "uncovered_clauses": uncovered_clauses,
            "scoring_total": sc_total,
            "scoring_uncovered": sc_uncovered,
            "scoring_weak": sc_weak,
            "form_issues": form_issues,
            "consistency_gaps": consistency_gaps,
            "consistency_unanchored": consistency_unanchored,
            "national_standard": ns,
            "shell_kit": sk,
            "reference_driven": rd,
            "qualification_total": qual_total,
            "qualification_uncovered": qual_uncovered,
            "keyword_hit_ratio": kw_ratio,
            "delivery_status": dl.get("status"),
            "exact_hits": exact_hits,
            "semantic_hits": semantic_hits,
            # T9 量化指标
            "score_response_rate": score_response_rate,
            "risk_detection_rate": detection_rate,
            "risk_total_patterns": total_patterns,
            "risk_patterns_covered": patterns_covered,
            "risk_patterns_missing": patterns_missing,
            "text_repeat_rate": text_repeat_rate,
            "simhash_repeat_rate": simhash_repeat_rate,
            "cross_doc_similarity": cross_doc_sim,
            "draft_usability_rate": draft_usability_rate,
            "generation_duration_ms": generation_duration_ms,
            "blockers": [{"level": b[0], "msg": b[1]} for b in blockers],
            "checklist": checklist,
            # P1-④：②③ 独立成清单（不计入内容分），供体检总览分组渲染
            "action_manual": action_manual[:200],
            "action_data": action_data[:200],
            "action_content": action_content[:200],
            "action_excluded": action_excluded[:200],
            "n_action_manual": len(action_manual),
            "n_action_data": len(action_data),
            "n_action_content": len(action_content),
            "n_action_excluded": len(action_excluded),
        }
        ctx.set("summary", summary)
        try:
            self._write_markdown(ctx,summary, rr, sm, dl, sc, cs, ql, cl, df, ss, result_path)
        except Exception:  # noqa: BLE001
            pass

    def _write_markdown(self, ctx,summary, rr, sm, dl, sc, cs, ql, cl, df, ss, result_path):
        if not result_path:
            return
        out = Path(result_path)
        md_path = aux_path(ctx, result_path,'_投标体检总览.md')
        _ns = summary.get('national_standard', {}) or {}
        _sk = summary.get('shell_kit', {}) or {}
        _rd = summary.get('reference_driven', {}) or {}
        s = summary
        # ── v12：综合结论**必须**是 FinalReadiness 的唯一 verdict ──────────
        # 病灶（用户实测）：HTML 顶部「不建议提交」，同一份文档的投标体检总览
        # 却写「技术标内容：可提交（内容缺陷 0 条）」—— 两个结论并存，读者
        # 不知道该信谁。根因就是本行把**分项**（内容缺陷数）当成了总判决。
        # 现在：总判决位置只写 `ctx['final_readiness']['verdict']`；
        # 若本 Stage 跑在 FinalReadiness 之前（当前管线顺序即如此），
        # **留空并注明「见最终判决」**，绝不用中间态冒充结论。
        _fr = ctx.get("final_readiness") if hasattr(ctx, "get") else None
        _fr = _fr if isinstance(_fr, dict) else {}
        _fr_verdict = str(_fr.get("verdict") or "").strip()
        _fr_label = str(_fr.get("verdict_label") or "").strip()
        if _fr_verdict:
            _verdict_line = f"**提交判决：{_fr_label or _fr_verdict}**"
            _verdict_note = (f"> {_fr.get('verdict_meaning') or ''}".rstrip()
                             if _fr.get("verdict_meaning") else "")
        else:
            _verdict_line = "**提交判决：见最终判决**"
            _verdict_note = ("> 本页**不出结论**：FinalReadiness 尚未计算（本 Stage 排在其之前）。"
                             "唯一判决见《交付体检报告》顶部 / 交付清单的「提交判决」，"
                             "三处同源于 `build_final_readiness()`。")
        _content_item = s.get('content_verdict') or s.get('verdict')
        lines = [
            "# 投标体检总览（PDCA-Act 自动生成）",
            "",
            "## 综合结论",
            _verdict_line,
            "",
            _verdict_note,
            "",
            f"**交付前待办：{s.get('pending_verdict') or '—'}**",
            "",
            "| 维度 | 结果 |",
            "| --- | --- |",
            f"| 技术标内容（**分项，不等于提交判决**） | {_content_item} |",
            f"| 提交判决（唯一结论） | {_fr_verdict or '见最终判决'} |",
            "",
            "> 判决口径：**综合结论只认 FinalReadiness**；「技术标内容」是分项标签，"
            "只看内容缺陷，不参与提交判决（v12）。",
            "",
            "## 双闸交叉核验（D1-③）",
            "| 闸门 | 结论 |",
            "| --- | --- |",
            f"| 规则闸门（27 Stage 合规风控） | {s.get('content_verdict') or s.get('verdict')}（分项） |",
            (f"| 评审自检（EvaluatorCheck） | {s['evaluator_verdict']} |"
             if s.get('evaluator_verdict') else
             "| 评审自检（EvaluatorCheck） | 未运行（生成期自检未启用或异常） |"),
            (f"| **分歧提示** | 两闸结论不一致：规则闸门更严（响应缺口按高危计），"
             f"评审自检未检出高风险废标项。建议人工复核差异项后再提交。 |"
             if s.get('gate_divergence') else ""),
            (f"| **分歧提示（反向）** | 两闸结论不一致：评审自检更严"
             f"（评审未通过或检出高风险废标项），规则闸门未报致命/高危项。"
             f"建议人工复核差异项后再提交。 |"
             if s.get('review_stricter_than_gate') else ""),
            "",
            "## 关键指标",
            "| 维度 | 结果 |",
            "| --- | --- |",
            f"| 合规健康分（越高越可控） | {s['risk_score']}/100 |",
            f"| 暗标泄漏 | {s['dark_bid_leaks']} 处 |",
            f"| 暗标隐藏泄漏（硬化后） | 残留 {s['dark_leak_residual']} 处 |",
            f"| 风险库高危项 | {s['library_high']} 项 |",
            f"| 废标红线/★未响应 | {s['uncovered_clauses']} 条 |",
            f"| 评分项未覆盖 | {s['scoring_uncovered']}/{s['scoring_total']} 项 |",
            f"| 评分项弱项 | {s['scoring_weak']} 项 |",
            f"| 资格要求未响应 | {s['qualification_uncovered']}/{s['qualification_total']} 项 |",
            f"| 需求响应闭环 | {cl.get('summary', {}).get('injected', 0) or 0} 段已织入正文 |",
            f"| 文档格式硬化 | 编号 {df.get('summary', {}).get('headings_numbered', 0) or 0} 个 + 图注 {df.get('summary', {}).get('figures_captioned', 0) or 0} 张 + 目录域 |",
            f"| 专项方案补全 | 自动补入 {ss.get('summary', {}).get('injected', 0) or 0} 项 |",
            f"| 国标格式套用 | 表头重复 {_ns.get('summary', {}).get('headers_repeated', 0) or 0}"
            f"/{_ns.get('summary', {}).get('tables_total', 0) or 0} + 样式 {len(_ns.get('summary', {}).get('styles_applied', []) or [])} 项 |",
            f"| 技术标外壳套件 | 已补入 {_sk.get('summary', {}).get('sections_inserted', 0) or 0} 节前置外壳 |",
            *([f"| 通用前置件补全 | {_pre_qual_line(_sk.get('sme_declaration'))} |"]
              if (_sk.get('summary', {}).get('frontmatter_inserted') or 0) else []),
            (f"| 以标写标（参考驱动） | {_rd.get('status')}（{_rd.get('chapter_count', 0)} 章"
             f"/补 {_rd.get('missing_appended', 0)}） |" if _rd else
             "| 以标写标（参考驱动） | 未提供参考标书 |"),
            f"| 形式要件缺项 | {s['form_issues']} 项 |",
            f"| 跨交付物一致性缺口（真缺失/未锚定） | {s['consistency_gaps']} / {s.get('consistency_unanchored', 0)} 处 |",
            f"| 废标关键词呼应度 | {_fmt_ratio(s['keyword_hit_ratio'])} |",
            f"| 红线命中（精确/语义疑似） | {s['exact_hits']} / {s['semantic_hits']} |",
            f"| 电子标书交付 | {s['delivery_status'] or '未启用'} |",
            (f"| 知识库与零幻觉（B3/D4） | "
             f"{('未启用（enable_kb_rag=False 或知识库缺失）' if s.get('kb_status') in (None, '未启用', 'no_kb') else '')}"
             f"{('占位脚手架（' + str(s.get('kb_entry_count', 0)) + ' 条示例数据，核查已自动停用避免误报）' if s.get('kb_status') == 'demo_kb' else '')}"
             f"{('已加载 ' + str(s.get('kb_entry_count', 0)) + ' 条真实素材；检索命中 ' + str(s.get('kb_retrieved', 0)) + '；疑似编造 ' + str(s.get('kb_flagged', 0)) + ' 处；未收录（拒绝背书）' + str(s.get('kb_uncovered', 0)) + ' 处' if s.get('kb_status') == 'ok' else '')}"
             f" |"),
            *([f"| 零幻觉拒答口径（门槛5） | {s.get('kb_refusal')} |"] if s.get("kb_refusal") else []),
            # 门槛 5 配套：把「核对了多少条」与「库总共能核对多少个标准号」一起给出来。
            # 否则读者看到满屏「待核实」，无从判断是工具偷懒还是确无该标准数据。
            *([f"| 国标引用核对（溯源/拒答） | 共核对 {s.get('standards_cite_total')} 条引用："
               f"库内可核对 {s.get('standards_cite_verified')} 条 · "
               f"库内未收录 {s.get('standards_cite_unverified')} 条"
               + (f" · 版本不符 {s.get('standards_cite_outdated')} 条"
                  if (s.get('standards_cite_outdated') or 0) else "")
               + " |"]
              if s.get("standards_cite_total") is not None else []),
            *([f"| 标准库容量说明 | 本工具标准库当前收录 {s.get('standards_db_capacity')} 个标准号；"
               f"**未收录 ≠ 引用有误** —— 只是本工具没有该标准数据，故仅标「待核实」"
               f"（不猜标准名、不猜年份）、不予背书 |"]
              if (s.get("standards_cite_unverified") or 0) else []),
            "",
            "## 量化指标披露（T9）",
            "| 指标 | 结果 |",
            "| --- | --- |",
            f"| 评分点响应率 | {_fmt_ratio(s.get('score_response_rate'))} |",
            f"| 废标风险检出率 | {_fmt_ratio(s.get('risk_detection_rate'))}（覆盖 {s.get('risk_patterns_covered')}/{s.get('risk_total_patterns')} 项模式） |",
            f"| 文本重复率（三维查重） | {_fmt_ratio(s.get('text_repeat_rate'))} |",
            f"| 近义重复率（SimHash） | {_fmt_ratio(s.get('simhash_repeat_rate'))} |",
            f"| 跨文档相似度 | {_fmt_ratio(s.get('cross_doc_similarity'))} |",
            f"| 初稿可用率 | {_fmt_ratio(s.get('draft_usability_rate'))} |",
            f"| 生成耗时 | {s.get('generation_duration_ms')} ms |",
            "",
            "## 整改优先级（按风险排序）",
        ]
        if s["blockers"]:
            for i, b in enumerate(s["blockers"], 1):
                # P1 残留 2：每条整改项标注它属哪一类 —— 让 ②③ 一眼可辨，
                # 不再与内容缺陷混排在「高危」里（它们不影响内容判决）。
                lines.append(f"{i}. [{b['level']}·{_blocker_tag(b['msg'])}] {b['msg']}")
        else:
            lines.append("无高危/中危项，建议人工终审后提交。")

        # ── P1-④：②③ 独立成清单（不计入内容分）──────────────────────
        # 为什么要分开：盖章/签字/装订是**人要做的事**，证照/业绩是**要补的数据**，
        # 二者都不是「技术标内容写错了」。混在一起计分会让可用率恒 20%，
        # 把真正的 0 条内容缺陷淹没掉（G3 实测）。
        _n_c = s.get("n_action_content", 0)
        lines += ["", "## 内容缺陷（计入内容分，必须是 0）",
                  f"- 技术标范围内真缺陷：**{_n_c} 条**"]
        for _m in (s.get("action_content") or [])[:20]:
            lines.append(f"  - {_m[:80]}")
        lines += ["", "## ② 交付前人工动作清单（不计入内容分）",
                  f"共 {s.get('n_action_manual', 0)} 项 —— 盖章 / 签字 / 装订 / 密封 / 份数 / "
                  f"CA 签章 / 出席开标会 / 缴纳保证金 等，须由人工完成："]
        for _m in (s.get("action_manual") or [])[:25]:
            lines.append(f"  - [ ] {_m[:80]}")
        lines += ["", "## ③ 需补数据清单（不计入内容分）",
                  f"共 {s.get('n_action_data', 0)} 项 —— 资质 / 证照 / 业绩 / 财务 / "
                  f"信用 / 行贿记录 / 保证金账户 / 人员信息 等，须由投标人提供："]
        for _m in (s.get("action_data") or [])[:25]:
            lines.append(f"  - [ ] {_m[:80]}")
        # P1 残留 1：④类（招标方主体 / 废标规则条文 / 商务条款）**直接剔除**，
        # 不再落进任何桶（原先被搬进了「内容缺陷」桶，0/9 属内容）。
        lines += ["", "## ④ 已剔除（不属投标人待办、也不计内容分）",
                  f"共 {s.get('n_action_excluded', 0)} 项 —— 招标方/代理机构/评标委员会主体"
                  f"自身的信息与签章位、废标规则条文、商务条款（代理费/最高投标限价）："]
        for _m in (s.get("action_excluded") or [])[:15]:
            lines.append(f"  - {_m[:80]}")
        lines.append("")
        lines.append("## 提交前最终核对清单")
        for i, c in enumerate(s.get("checklist", []), 1):
            tag = "必办" if c.get("mandatory") else "建议"
            lines.append(f"{i}. [ ] [{tag}] {c['msg']}")
        if s.get("semantic_hits"):
            lines.append("")
            lines.append(f"⚠ 含 {s['semantic_hits']} 条语义疑似匹配（非精确命中），建议人工确认表述是否到位，避免漏标。")
        lines += ["", "## 详细报告"]
        # 清单来自**单一数据源**（pipeline/deliverable_registry.py）—— 见该模块
        # docstring（U10）。本函数只保留「本侧映射细节」：ctx 键 → 本地对象。
        # **不要再在本文件维护第二份名单**。
        _src_by_key = {
            "risk_report": rr,
            "scoring_matrix": sm,
            "delivery": dl,
            "consistency": cs,
            "qualification": ql,
            "req_closure": cl,
            "doc_format": df,
            "special_scheme": ss,
            "national_standard": _ns,
            "shell_kit": _sk,
            "reference_driven": _rd,
            "dark_leak_harden": summary.get("dark_leak_harden"),
            "schedule_chart": sc,
            "kb_factcheck_report": s.get("kb_factcheck_report"),
        }
        for label, ctx_key, attr in report_detail_sources():
            src = _src_by_key.get(ctx_key)
            if src is None:
                src = ctx.get(ctx_key)
            if isinstance(src, str):     # 路径字符串形态（如 kb_factcheck_report）
                src = {"markdown_path": src} if src else {}
            p = src.get(attr) if isinstance(src, dict) else None
            if p:
                lines.append(f"- {label}：{p}")
        if md_path:
            md_path.write_text('\n'.join(lines), encoding='utf-8')
        summary['markdown_path'] = str(md_path)


def append_risk_report(orchestrator: PipelineOrchestrator) -> PipelineOrchestrator:
    """把 RiskReportStage 追加到管线末尾。"""
    orchestrator.register(RiskReportStage())
    return orchestrator


def append_summary(orchestrator: PipelineOrchestrator) -> PipelineOrchestrator:
    """把 SummaryStage（投标体检总览）追加到管线末尾。"""
    orchestrator.register(SummaryStage())
    return orchestrator


def append_scoring_matrix(orchestrator: PipelineOrchestrator) -> PipelineOrchestrator:
    """把 ScoringMatrixStage 追加到管线末尾。"""
    orchestrator.register(ScoringMatrixStage())
    return orchestrator


def append_qualification(orchestrator: PipelineOrchestrator) -> PipelineOrchestrator:
    """把 QualificationStage（资格响应自查）追加到管线末尾。"""
    orchestrator.register(QualificationStage())
    return orchestrator


def append_requirement_closure(orchestrator: PipelineOrchestrator) -> PipelineOrchestrator:
    """把 RequirementClosureStage（需求响应闭环）追加到管线末尾。"""
    orchestrator.register(RequirementClosureStage())
    return orchestrator


def append_doc_format(orchestrator: PipelineOrchestrator) -> PipelineOrchestrator:
    """把 DocFormatStage（文档格式硬化：目录+多级编号）追加到管线末尾。"""
    orchestrator.register(DocFormatStage())
    return orchestrator


def append_national_standard(orchestrator: PipelineOrchestrator) -> PipelineOrchestrator:
    """把 NationalStandardStage（国标格式套用：跨页表头+国标字体/行距）追加到管线末尾。"""
    orchestrator.register(NationalStandardStage())
    return orchestrator


def append_shell_kit(orchestrator: PipelineOrchestrator) -> PipelineOrchestrator:
    """把 ShellKitStage（技术标外壳套件：投标函/身份证明/授权/承诺书）追加到管线末尾。"""
    orchestrator.register(ShellKitStage())
    return orchestrator


def append_reference_driven(orchestrator: PipelineOrchestrator) -> PipelineOrchestrator:
    """把 ReferenceDrivenStage（以标写标内容驱动）追加到管线末尾。"""
    orchestrator.register(ReferenceDrivenStage())
    return orchestrator


def append_special_scheme(orchestrator: PipelineOrchestrator) -> PipelineOrchestrator:
    """把 SpecialSchemeStage（专项方案自动补全）追加到管线末尾。"""
    orchestrator.register(SpecialSchemeStage())
    return orchestrator


def append_consistency(orchestrator: PipelineOrchestrator) -> PipelineOrchestrator:
    """把 ConsistencyStage（跨交付物一致性校验）追加到管线末尾。"""
    orchestrator.register(ConsistencyStage())
    return orchestrator


def append_dark_leak_harden(orchestrator: PipelineOrchestrator) -> PipelineOrchestrator:
    """把 DarkLeakHardenStage（暗标零泄漏硬化）追加到管线末尾。"""
    orchestrator.register(DarkLeakHardenStage())
    return orchestrator
