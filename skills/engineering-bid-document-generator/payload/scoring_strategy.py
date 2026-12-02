#!/usr/bin/env python3
"""
ScoringStrategy - 评分项→高分内容策略映射 v1.0

根据评分细则智能分配内容深度，为每个章节生成高分内容策略：
- 分析评分项权重，输出内容深度分配建议
- 根据章节+评分项+权重返回差异化内容策略
- 内置施工类15章/服务类7章的高分内容要素数据库
- 支持必须包含、加分项、常见遗漏三维度要素识别

与现有架构集成点：
- planner.py: plan_chapters() 可调用 analyze_score_items() 增强 detail_level 分配
- chapter_interface.py: ChapterInterface 可调用 get_content_strategy() 指导内容生成
- generator.py: render_chapter() 可调用 get_must_have_content() 确保内容完整性
"""


import json
import logging
import math
import re
from collections.abc import Mapping
from pathlib import Path

from bid_core.data_loader import DataLoader

try:  # 统一走项目日志（未配置时回退 stdlib，不阻断import）
    from bid_core.logger import get_logger as _get_logger
    _log = _get_logger(__name__)
except Exception:  # noqa: BLE001
    _log = logging.getLogger(__name__)

# ══════════════════════════════════════════════════════════════════
# 评分策略数据库 — 从 data/scoring_strategy.json 加载（v1.1 重构）
#
# 原硬编码于本文件 L21-569，共 550 行。现迁移至外部 JSON 配置，
# 修改策略无需改动代码，便于运营人员独立维护。
# JSON 路径：data/scoring_strategy.json（相对于项目根目录）
# v1.2: 通过统一 DataLoader 加载（P1-1 重构）
# ══════════════════════════════════════════════════════════════════


def _load_strategy_data() -> dict:
    """从 JSON 加载评分策略数据。

    Returns:
        包含 construction_strategy_db / service_strategy_db /
        chapter_match_keywords 三个键的字典。
    """
    return DataLoader().load_scoring_strategy()


_strategy_data = _load_strategy_data()
CONSTRUCTION_STRATEGY_DB: dict = _strategy_data['construction_strategy_db']
SERVICE_STRATEGY_DB: dict = _strategy_data['service_strategy_db']
CHAPTER_MATCH_KEYWORDS: dict = _strategy_data['chapter_match_keywords']


# ══════════════════════════════════════════════════════════════════
# P1-4 页数口径 —— 三档优先级（用户已拍板）
#
#   1) 用户显式指定：project_info 里已有传入值 → 直接用
#   2) 招标文件页数/字数限制：parse_result 里若有 → 换算后使用
#   3) 默认 ≤330 页（与 scripts/pre_delivery_check.py 的上限默认值一致）
#
# ⚠️ **明确不采用「金额 × 密度」推算**。实测证明它严重偏小：
#    某工程 449.04 万 × construction 密度 0.20 = 89.8 页，实际做了 293 页，
#    差 3.3 倍 —— 用它会系统性欠交（下限不足直接废标）。
#
# ⚠️ 向后兼容：三档都取不到（source == "default"）时，每章页数上限仍走
#    `_get_max_pages(detail_level)`，与改造前**逐位一致**。
# ══════════════════════════════════════════════════════════════════

#: 第 3 档：无任何外部约束时的总页数上限。
DEFAULT_TOTAL_MAX_PAGES = 330

#: 页容档位（字/页）。**本文件不写数字**：取值统一来自
#: `constants.CHARS_PER_PAGE_BY_STYLE`（ADR-016 口径唯一），
#: 新增字面量会被 `tools/check_no_hardcoded_density.py` 判违规。
#: dark_19pt = 宋体四号 14pt + 固定行距 19 磅 + 无页眉页脚：
#: 285,389 字 ÷ 293 页 ≈ 974 字/页。
PAGE_BUDGET_STYLE = 'dark_19pt'

#: 标定前提（版式指纹）。n=1 的标定**不会自己过期提醒**，
#: 只能靠这里逐项比对：任一字段与实际不符 → 该页容已失效。
CALIBRATION_BASELINE: dict = {
    'style_key': PAGE_BUDGET_STYLE,
    'body_font_size_pt': 14.0,
    'line_spacing_rule': 'exact',
    'line_spacing_pt': 19.0,
    'page_margins_mm': (25.0, 25.0, 28.0, 26.0),  # 上/下/左/右
    'has_header_footer': False,
}

#: 「标定失效」的三个触发面（任一变动即须重标定）。
CALIBRATION_CONDITIONS = ('版式（字体/字号/行距）', '页边距', '图件（表格字号/列宽、插图尺寸）')

#: 常量随每份页数预算一起回传，避免调用方「取到页数却看不到前提」。
CALIBRATION_ADVISORY = (
    '页容 974 字/页 的标定样本 n=1（285,389 字 ÷ 293 页）；'
    f'{"、".join(CALIBRATION_CONDITIONS)} 任一项变动都会让该标定静默过期，'
    '必须按 ADR-017 重跑标定并更新 constants.CHARS_PER_PAGE_BY_STYLE'
)

#: 用户显式指定的页数键（project_info）。
_USER_PAGE_KEYS = ('max_pages', 'page_limit', 'pages_limit', 'target_pages',
                   'total_pages', '页数上限', '总页数上限')

#: 招标文件页数键（parse_result 顶层）。
_TENDER_PAGE_KEYS = ('page_limit', 'max_pages', 'pages_limit', 'total_pages',
                     '页数上限', '页数限制', '总页数上限')

#: 招标文件字数键（parse_result 顶层）。
_TENDER_CHAR_KEYS = ('char_limit', 'chars_limit', 'word_limit', 'total_chars',
                     '字数上限', '总字数', '正文字数')

# 「不超过 N 页」/「页数上限 N 页」/「≤N 页」
_RE_PAGE_MAX = re.compile(
    r'(?:不超过|不得超过|不得多于|最多|上限|页数|≤|<=)[^0-9]{0,8}?(\d{1,4})\s*页')
# 「N 页以内 / 以下」
_RE_PAGE_WITHIN = re.compile(r'(\d{1,4})\s*页(?:以内|以下)')
# 「不少于 N 页」——下限，同样作为目标页数（欠交即废标）
_RE_PAGE_MIN = re.compile(r'(?:不少于|不低于|至少)[^0-9]{0,6}?(\d{1,4})\s*页')
# 「技术标/篇幅/总页数 … N 页」（无「不超过」等修饰时的上下文兜底）
_RE_PAGE_CTX = re.compile(r'(?:篇幅|总页数|技术标|投标文件|正文)[^0-9]{0,8}?(\d{1,4})\s*页')
# 「N 万字」/「N 字以内」
_RE_CHAR_WAN = re.compile(r'(\d{1,4}(?:\.\d+)?)\s*万\s*字')
_RE_CHAR_RAW = re.compile(r'(\d{4,7})\s*字(?:以内|以下)')


def _chars_per_page(style_key: str = PAGE_BUDGET_STYLE) -> float:
    """取页容（字/页）。取不到返回 0.0（调用方据此跳过「字数→页数」换算）。"""
    for mod_name in ('constants', 'bid_core.constants'):
        try:
            mod = __import__(mod_name, fromlist=['chars_per_page'])
            return float(mod.chars_per_page(style_key))
        except Exception:  # noqa: BLE001 —— 打包/独立运行时没有 constants 也要能跑
            continue
    _log.warning('取不到 constants.chars_per_page，本次不做「字数→页数」换算')
    return 0.0


def _positive_number(value):
    """把 300 / 300.0 / '300' / '不超过300页' 统一成正的数值；无效返回 None。"""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value) if value > 0 else None
    if isinstance(value, str):
        m = re.search(r'(\d+(?:\.\d+)?)', value)
        if m:
            v = float(m.group(1))
            return v if v > 0 else None
    return None


def _first_page_limit(text: str):
    """从一段文字里解析页数约束，返回 (页数, 说明) 或 None。

    识别顺序：上限 → 「N 页以内」→ 下限（下限同样作为目标，欠交即废标）。
    """
    if not text:
        return None
    for regex, label in ((_RE_PAGE_MAX, '上限'),
                         (_RE_PAGE_WITHIN, '上限'),
                         (_RE_PAGE_CTX, '上限'),
                         (_RE_PAGE_MIN, '下限')):
        m = regex.search(text)
        if m:
            return int(m.group(1)), label
    return None


def _first_char_limit(text: str):
    """从一段文字里解析字数约束（折算成字），返回 (字数, 说明) 或 None。"""
    if not text:
        return None
    m = _RE_CHAR_WAN.search(text)
    if m:
        return int(round(float(m.group(1)) * 10000)), '字数上限'
    m = _RE_CHAR_RAW.search(text)
    if m:
        return int(m.group(1)), '字数上限'
    return None


def _iter_limit_texts(parse_result: Mapping):
    """遍历 parse_result 中可能承载页数/字数限制的文本，产出 (来源, 文本)。"""
    if not isinstance(parse_result, Mapping):
        return

    for key in _TENDER_PAGE_KEYS + _TENDER_CHAR_KEYS:
        val = parse_result.get(key)
        if isinstance(val, str) and val.strip():
            yield f'parse_result.{key}', val
        elif isinstance(val, (int, float)) and not isinstance(val, bool):
            yield f'parse_result.{key}', f'{val}页' if 'page' in key or '页' in key else f'{val}字'

    # format_requirements：形式要件（parser._collect_format 的产物）
    for i, fr in enumerate(parse_result.get('format_requirements') or []):
        if isinstance(fr, str):
            yield f'format_requirements[{i}]', fr
        elif isinstance(fr, Mapping):
            parts = [str(fr.get(k) or '') for k in ('type', 'text', 'content', 'item')]
            txt = ' '.join(p for p in parts if p)
            if txt:
                yield f'format_requirements[{i}]', txt

    # key_params：关键参数（item/value/unit/text）
    for i, kp in enumerate(parse_result.get('key_params') or []):
        if isinstance(kp, str):
            yield f'key_params[{i}]', kp
        elif isinstance(kp, Mapping):
            parts = [str(kp.get(k) or '') for k in ('item', 'value', 'unit', 'text')]
            txt = ''.join(parts)
            if txt:
                yield f'key_params[{i}]', txt


def check_calibration(layout: Mapping | None = None) -> list[str]:
    """比对版式指纹，返回「必须重标定」的原因列表（空 = 未发现偏差）。

    Args:
        layout: 实际版式参数，可含 ``style_key`` / ``body_font_size_pt`` /
            ``line_spacing_rule`` / ``line_spacing_pt`` / ``page_margins_mm``
            （4 元序列，上/下/左/右；或含 top/bottom/left/right 的字典）/
            ``has_header_footer`` / ``table_font_size_pt``（图件）。
            为 None 时不做比对（但 ``CALIBRATION_ADVISORY`` 仍应随预算回传）。

    Returns:
        list[str]: 每项一句话说明哪个参数变了、该做什么。
    """
    if not layout:
        return []

    issues: list[str] = []
    for key, base in CALIBRATION_BASELINE.items():
        if key == 'page_margins_mm' or key not in layout:
            continue
        got = layout[key]
        if isinstance(base, bool):
            if bool(got) != base:
                issues.append(f'{key}: {got!r} ≠ 标定前提 {base!r}')
        elif isinstance(base, (int, float)):
            num = _positive_number(got)
            if num is None or abs(num - float(base)) > 0.05:
                issues.append(f'{key}: {got!r} ≠ 标定前提 {base!r}')
        elif str(got) != str(base):
            issues.append(f'{key}: {got!r} ≠ 标定前提 {base!r}')

    # 页边距（版式面）——单独比，避免「图件」这层被漏掉
    margins = layout.get('page_margins_mm')
    if margins:
        if isinstance(margins, Mapping):
            got = tuple(margins.get(k) for k in ('top', 'bottom', 'left', 'right'))
        else:
            got = tuple(margins)
        base = CALIBRATION_BASELINE['page_margins_mm']
        if len(got) != len(base) or any(
                _positive_number(g) is None or abs(float(g) - b) > 0.05
                for g, b in zip(got, base)):
            issues.append(f'page_margins_mm: {got!r} ≠ 标定前提 {base!r}')

    # 图件：表格字号/插图尺寸变了同样会让 974 字/页 失效
    # （原文成稿未记录表格字号，无法进基线 —— 一旦显式给出即视为「图件面已变化」）
    if 'table_font_size_pt' in layout:
        issues.append(
            f'table_font_size_pt: {layout["table_font_size_pt"]!r} 未纳入标定基线，'
            '图件版式变化需复核页容')

    if issues:
        reasons = '；'.join(issues)
        _log.warning('页数标定已失效（%s）→ 须按 ADR-017 重标定，详见 %s',
                     reasons, CALIBRATION_ADVISORY)
        return [f'{r} → 须按 ADR-017 重标定' for r in issues]
    return []


def resolve_page_budget(project_info: Mapping | None = None,
                        parse_result: Mapping | None = None, *,
                        layout: Mapping | None = None,
                        style_key: str | None = None) -> dict:
    """按三档优先级解析**总页数预算**（P1-4）。

    1) 用户显式指定（``project_info`` 的 max_pages/page_limit/target_pages…）
    2) 招标文件页数/字数限制（``parse_result``，字数按 974 字/页 换算）
    3) 默认 ``DEFAULT_TOTAL_MAX_PAGES``（330）

    Returns:
        dict: ``max_pages`` / ``char_budget`` / ``source`` / ``evidence`` /
        ``chars_per_page`` / ``style_key`` / ``advisory`` /
        ``recalibration_required`` / ``recalibration_reasons``
    """
    style = style_key or PAGE_BUDGET_STYLE
    cpp = _chars_per_page(style)
    reasons = check_calibration(layout)

    def _budget(pages: int, source: str, evidence: str) -> dict:
        return {
            'max_pages': int(pages),
            'char_budget': int(pages * cpp) if cpp > 0 else 0,
            'source': source,
            'evidence': evidence,
            'chars_per_page': cpp,
            'style_key': style,
            'advisory': CALIBRATION_ADVISORY,
            'recalibration_required': bool(reasons),
            'recalibration_reasons': reasons,
        }

    # ── 第 1 档：用户显式指定 ──
    if isinstance(project_info, Mapping):
        for key in _USER_PAGE_KEYS:
            num = _positive_number(project_info.get(key))
            if num:
                return _budget(int(round(num)), 'user', f'project_info.{key}={project_info.get(key)!r}')

    # ── 第 2 档：招标文件限制 ──
    if isinstance(parse_result, Mapping):
        # 2a. 结构化字段（数字/字符串）优先于正文文本
        for key in _TENDER_PAGE_KEYS:
            num = _positive_number(parse_result.get(key))
            if num:
                return _budget(int(round(num)), 'tender_page',
                               f'parse_result.{key}={parse_result.get(key)!r}')
        char_limit = None
        char_evidence = ''
        for key in _TENDER_CHAR_KEYS:
            num = _positive_number(parse_result.get(key))
            if num:
                char_limit, char_evidence = int(round(num)), f'parse_result.{key}={parse_result.get(key)!r}'
                break

        # 2b. 形式要件 / 关键参数里的自然语言表述
        for label, text in _iter_limit_texts(parse_result):
            hit = _first_page_limit(text)
            if hit:
                pages, bound = hit
                return _budget(pages, 'tender_page', f'{label}（{bound}）：{text.strip()[:60]}')
            if char_limit is None:
                chit = _first_char_limit(text)
                if chit:
                    char_limit, _ = chit
                    char_evidence = f'{label}：{text.strip()[:60]}'
        if char_limit:
            if cpp > 0:
                return _budget(int(math.ceil(char_limit / cpp)), 'tender_char',
                               f'{char_evidence} → {char_limit} 字 ÷ {cpp:g} 字/页')
            # 取不到页容时不敢换算，落到第 3 档并说明原因
            _log.warning('招标文件有字数限制（%s），但页容不可用，回退默认页数', char_evidence)

    # ── 第 3 档：默认 ──
    return _budget(DEFAULT_TOTAL_MAX_PAGES, 'default',
                   f'未取到用户指定与招标限制 → 默认 ≤{DEFAULT_TOTAL_MAX_PAGES} 页')


# ══════════════════════════════════════════════════════════════════
# 「能中」三件套 · 公共底座 —— 评分表原文解析 / 分值加权预算 / 用词复用
#
# 与「不漏」（覆盖率）的区别：覆盖率只回答「有没有对应章节」，
# 这里回答「该重的有没有重、评委会不会用原文词找到它」。
# 三者都基于同一份**招标原文**，故共用下面这套解析，避免各写一份口径。
# ══════════════════════════════════════════════════════════════════

#: 支撑章节（封面/目录/附表等无直接评分项的部分）预留的预算比例。
#: 取 4%（落在需求要求的 3–5% 区间中部）：太少会把封面目录压到不可交付，
#: 太多则从评分章节里白拿 5% 的篇幅。
SUPPORT_CHAPTER_RATIO = 0.04

#: 「XXX（N分）」——技术评分项的标准写法，兼容全半角括号与数字前后空格。
_SCORE_ITEM_RE = re.compile(
    r'(?P<name>[\u4e00-\u9fa5A-Za-z][\u4e00-\u9fa5A-Za-z0-9·（）()\-]{0,38}?)'
    r'\s*[（(]\s*(?P<score>\d+(?:\.\d+)?)\s*分\s*[）)]')

#: 评分项名称前的编号/条号残留（"2.2.4（1）" "1、" "（三）" "第3条" 等）。
#: ⚠️ 只剥编号，**不得**把「项/款/条」单字当编号剥 —— 否则「项目实施要点」
#: 会被削成「目实施要点」，原文匹配直接失效。
_NAME_LEAD_JUNK = re.compile(
    r'^(?:第[一二三四五六七八九十百\d]+[条章节款项]'
    r'|[一二三四五六七八九十]{1,3}、'
    r'|[\d.．、（）()\s])+')

#: 名称尾部不影响判分的泛化后缀（"…得分" "…分值" "…评分"）
_NAME_TAIL_JUNK = re.compile(r'(?:得分|分值|评分|分数|等)$')

#: 名称内部的分项分隔符（"施工组织总体设想、方案针对性" → 两个原文词）
_TERM_SPLIT = re.compile(r'[、，,；;／/｜|\s]+')

#: 不构成"原文措辞"的泛词（出现率过高，命中也不说明问题）
_TERM_STOPWORDS = frozenset({
    '得分', '评分', '分值', '分数', '措施', '方案', '要求', '标准', '内容',
    '情况', '项目', '工程', '进行', '以及', '包括', '相关', '工作',
})

#: "包括但不限于：A、B、C" 的引导语
_CRITERIA_LEAD = re.compile(r'包括(?:但)?不限于[：:]?\s*')

#: 评分档次（"优得 3.1-5 分，良得 2.1-3 分，一般得 0.1-2 分，差…不得分"）
_BAND_RE = re.compile(
    r'(?P<grade>优(?:秀)?|良(?:好)?|较好|一般|中|差)\s*(?:[得等])?\s*'
    r'(?P<lo>\d+(?:\.\d+)?)\s*[-—~至]\s*(?P<hi>\d+(?:\.\d+)?)\s*分')

#: 默认复用率红线（低于此值报 WARN）
DEFAULT_REUSE_THRESHOLD = 0.60

#: 归属打分时「评分项名称原词」相对「评分标准分项词」的权重
NAME_TERM_WEIGHT = 3


def _clean_item_name(raw: str) -> str:
    """去掉评分项名称前后的编号与泛化后缀，得到可做原文匹配的名称。"""
    name = _NAME_LEAD_JUNK.sub('', (raw or '').strip())
    name = name.strip(' 　、，,。.;；:：')
    stripped = _NAME_TAIL_JUNK.sub('', name)
    # 去掉"得分"后至少还要留 3 个字，否则说明原名本身就以这些词结尾（如"服务承诺"）
    return stripped if len(stripped) >= 3 else name


def parse_score_items(text: str, *, criteria_limit: int = 400) -> list[dict]:
    """从评分表**原文**（docx 段落拼接 / PDF 文本层 / 手抄）提取技术评分项。

    识别形如 ``总体实施方案（5分）`` 的条目，并把紧随其后的文字作为该条的
    评分标准描述（``criteria``）—— 评委正是照这段描述找内容。

    Args:
        text: 评分表原文（换行分隔即可，表格粘连的文本亦能识别）
        criteria_limit: 每条 criteria 的最大保留长度（防止把整页吞进一条）

    Returns:
        list[dict]: ``[{name, score, raw, criteria, bands}]``，按出现顺序。
        一条都识别不出时返回 ``[]``（调用方须如实报错，不得用假分值兜底）。
    """
    if not text:
        return []

    matches = list(_SCORE_ITEM_RE.finditer(text))
    items: list[dict] = []
    for i, m in enumerate(matches):
        name = _clean_item_name(m.group('name'))
        if not name:
            continue
        end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
        criteria = text[m.end():min(end, m.end() + criteria_limit)].strip()
        items.append({
            'name': name,
            'score': float(m.group('score')),
            'raw': text[m.start():m.end()].strip(),
            'criteria': criteria,
            'bands': parse_score_bands(criteria),
        })
    return items


def parse_score_bands(criteria: str) -> dict:
    """解析评分档次的分数区间（优/良/一般/差）。

    Returns:
        dict: ``{'优': (3.1, 5.0), '良': (2.1, 3.0), ...}``；解析不出返回 ``{}``。
    """
    if not criteria:
        return {}
    bands: dict = {}
    for m in _BAND_RE.finditer(criteria):
        grade = m.group('grade')
        key = ('优' if grade.startswith('优') else
               '良' if grade.startswith('良') else
               '较好' if grade == '较好' else
               '一般' if grade in ('一般', '中') else '差')
        lo, hi = float(m.group('lo')), float(m.group('hi'))
        if hi >= lo:
            bands.setdefault(key, (lo, hi))
    return bands


def extract_tender_terms(name: str, criteria: str = '') -> dict:
    """从评分项原文提取"评委对照用的原词"。

    **只做切分，不做同义词归一** —— 评委按原文用词逐字找内容，
    把「施工组织总体设想」写成「施工组织总体规划」就等于没写。

    Args:
        name: 评分项名称（如「施工组织总体设想、方案针对性」）
        criteria: 评分标准描述（可含「包括但不限于：项目目标、项目阶段划分…」）

    Returns:
        dict: ``{'name_terms': [...], 'criteria_terms': [...], 'all': [...]}``
    """
    def _split(raw: str, min_len: int) -> list[str]:
        out = []
        for seg in _TERM_SPLIT.split(raw or ''):
            seg = _NAME_LEAD_JUNK.sub('', seg.strip(' 　。；;：:'))
            seg = _NAME_TAIL_JUNK.sub('', seg) or seg
            if len(seg) >= min_len and seg not in _TERM_STOPWORDS:
                out.append(seg)
        return out

    clean_name = _clean_item_name(name)
    name_terms = _split(clean_name, 3) or ([clean_name] if clean_name else [])

    criteria_terms: list[str] = []
    if criteria:
        m = _CRITERIA_LEAD.search(criteria)
        head = criteria[m.end():] if m else criteria
        head = re.split(r'[。；;]', head)[0]
        criteria_terms = _split(head, 2)

    seen, merged = set(), []
    for t in name_terms + criteria_terms:
        if t not in seen:
            seen.add(t)
            merged.append(t)
    return {'name_terms': name_terms, 'criteria_terms': criteria_terms, 'all': merged}


def allocate_char_budget(score_items, total_char_budget: float, *,
                         support_ratio: float = SUPPORT_CHAPTER_RATIO,
                         chars_per_page: float = 0.0) -> dict:
    """按**分值占比**把总字符预算分摊到各评分项（第一件：篇幅跟着分值走）。

    旧口径按 ``detail_level`` 分档（L5 固定 35 页），同档内 10 分项与 7 分项
    拿一样的篇幅；这里改成连续比例，10 分项的预算是 3 分项的三倍以上。

    支撑章节（封面/目录/附表）先留 ``support_ratio`` 的固定小权重，
    余下 ``1 - support_ratio`` 按分值分摊，因此各章预算之和**恒等于**总预算。

    Args:
        score_items: 评分项列表（含 ``name``/``score``，``criteria`` 可选）
        total_char_budget: 总字符预算（通常取 ``resolve_page_budget()['char_budget']``）
        support_ratio: 支撑章节预留比例，需求区间 3%–5%
        chars_per_page: 页容（字/页）；>0 时同时给出页数预算

    Returns:
        dict: ``total_char_budget`` / ``support_char_budget`` / ``items`` /
        ``sum_char_budget`` / ``error_ratio``（分摊误差，应 <2%）。
    """
    ratio = min(max(float(support_ratio), 0.0), 0.5)
    total = max(float(total_char_budget or 0), 0.0)
    support_budget = int(round(total * ratio))
    body_budget = total - support_budget

    valid = [it for it in (score_items or []) if float(it.get('score') or 0) > 0]
    total_score = sum(float(it['score']) for it in valid)

    items: list[dict] = []
    for it in valid:
        score = float(it['score'])
        share = score / total_score if total_score > 0 else 0.0
        char_budget = int(round(body_budget * share))
        items.append({
            'name': it.get('name') or it.get('title', ''),
            'score': score,
            'weight_ratio': round(share, 4),
            'char_budget': char_budget,
            'page_budget': (round(char_budget / chars_per_page, 1)
                            if chars_per_page and chars_per_page > 0 else 0.0),
            'terms': (it.get('terms') or
                      extract_tender_terms(it.get('name') or it.get('title', ''),
                                           it.get('criteria', ''))['all']),
        })

    # 舍入残差补给分值最高的一项，保证「和 ≈ 总预算」且不虚增总预算
    allocated = support_budget + sum(i['char_budget'] for i in items)
    residual = int(round(total - allocated))
    if items and residual:
        top = max(items, key=lambda x: x['score'])
        top['char_budget'] += residual
        if chars_per_page and chars_per_page > 0:
            top['page_budget'] = round(top['char_budget'] / chars_per_page, 1)

    sum_budget = support_budget + sum(i['char_budget'] for i in items)
    return {
        'total_char_budget': int(round(total)),
        'support_ratio': round(ratio, 4),
        'support_char_budget': support_budget,
        'items': items,
        'sum_char_budget': sum_budget,
        'error_ratio': (abs(sum_budget - total) / total) if total > 0 else 0.0,
        'chars_per_page': chars_per_page,
    }


def _bigram_overlap(a: str, b: str) -> int:
    """两串共有的二字片段数（用于"这章讲的是哪个评分项"的归属判断）。"""
    ga = {a[i:i + 2] for i in range(len(a) - 1)}
    gb = {b[i:i + 2] for i in range(len(b) - 1)}
    return len(ga & gb)


def compute_reuse_rate(chapters, score_items, *,
                       threshold: float = DEFAULT_REUSE_THRESHOLD) -> dict:
    """计算「招标用词复用率」（第二件）。

    ``复用率 = 命中原文关键词的章节数 / 有对应评分项的章节数``

    口径说明（重要，避免指标失真）：
      - **归属先定，再看命中**。每个评分项先找它的"归属章节"（按该章出现的
        评分项词数打分，同分比标题相似度），归属与是否命中无关；否则会退化成
        "只在命中过的章节里统计命中率" = 恒 100%。
      - **分母只算有归属的章节**。封面/目录/附表匹配不到任何评分项，本就不该
        出现评分项原词，计入分母会让指标永远不及格。
      - **命中只看评分项名称（原文表述）**，评分标准里的分项词不算 —— 分项词
        是描述性用语，名称才是评委在目录里对照的那一行字。
      - 判定是**逐字子串匹配**，不做同义词归一：换成同义词即不命中，
        这正是评委"找不到就不给分"的真实行为。

    Args:
        chapters: 章节列表，元素为 ``{'title': str, 'text': str}`` 或 ``(title, text)``
        score_items: 评分项列表（含 ``name``/``score``；可选 ``criteria``）
        threshold: 复用率红线

    Returns:
        dict: ``rate`` / ``rate_percent`` / ``hit_chapters`` / ``scored_chapters`` /
        ``home_map`` / ``unmatched_chapters`` / ``missed_items`` / ``warn`` / ``message``
    """
    normalized: list[dict] = []
    for ch in chapters or []:
        if isinstance(ch, dict):
            normalized.append({'title': ch.get('title', ''), 'text': ch.get('text', '')})
        else:
            title, text = ch
            normalized.append({'title': title, 'text': text})

    prepared = []
    for it in score_items or []:
        name = it.get('name') or it.get('title', '')
        terms = extract_tender_terms(name, it.get('criteria', ''))
        prepared.append({
            'name': name,
            'score': float(it.get('score') or 0),
            'name_terms': terms['name_terms'],
            'criteria_terms': terms['criteria_terms'],
        })

    # ① 每个评分项找归属章节：一对一贪心（高分先挑），避免 4 个评分项挤在
    #    同一章、把分母压成 1 → 任一命中即 100% 的失真。
    candidates: list[tuple[tuple, int, int]] = []
    for idx, item in enumerate(prepared):
        for ci, ch in enumerate(normalized):
            hay = f"{ch['title']}\n{ch['text']}"
            name_hits = sum(1 for t in item['name_terms'] if t in hay)
            crit_hits = sum(1 for t in item['criteria_terms'] if t in hay)
            title_bonus = 2 if any(t in ch['title'] for t in item['name_terms']) else 0
            key = (NAME_TERM_WEIGHT * name_hits + crit_hits + title_bonus,
                   _bigram_overlap(item['name'], ch['title']))
            candidates.append((key, -item['score'], (idx, ci)))

    candidates.sort(key=lambda c: (c[0], c[1]), reverse=True)
    home_of: dict[int, int] = {}
    used: set[int] = set()
    for key, _neg_score, (idx, ci) in candidates:
        if idx in home_of or ci in used:
            continue
        if key[0] <= 0 and key[1] < 2:
            continue          # 词面与标题都不沾边 → 不认这个归属
        home_of[idx] = ci
        used.add(ci)
    # 兜底：词面完全不沾边的评分项，按标题相似度各配一章（优先未占用的），
    # 保证「有多少评分项就有多少归属章节」，分母不会塌成 1。
    if normalized:
        for idx in range(len(prepared)):
            if idx in home_of:
                continue
            pool = [ci for ci in range(len(normalized)) if ci not in used] \
                or list(range(len(normalized)))
            best_ci = max(pool, key=lambda ci: _bigram_overlap(
                prepared[idx]['name'], normalized[ci]['title']))
            home_of[idx] = best_ci
            used.add(best_ci)

    # ② 命中 = 归属章节里出现评分项名称原词
    hit_items = [False] * len(prepared)
    hit_chapters_set: set[int] = set()
    for idx, ch_idx in home_of.items():
        ch = normalized[ch_idx]
        hay = f"{ch['title']}\n{ch['text']}"
        if any(t in hay for t in prepared[idx]['name_terms']):
            hit_items[idx] = True
            hit_chapters_set.add(ch_idx)

    scored_chapters = len(set(home_of.values()))
    hit_chapters = len(hit_chapters_set)
    rate = hit_chapters / scored_chapters if scored_chapters else 0.0

    claimed = set(home_of.values())
    unmatched = [ch['title'] or '(无标题)'
                 for ci, ch in enumerate(normalized) if ci not in claimed]
    missed = [
        {'name': p['name'], 'score': p['score'], 'terms': p['name_terms']}
        for p, ok in zip(prepared, hit_items) if not ok
    ]
    warn = bool(scored_chapters) and rate < threshold

    if not scored_chapters:
        message = '无可判定的正文章节（章节数为 0），复用率不可用'
    elif warn:
        names = '、'.join(m['name'] for m in missed[:5]) or '(无)'
        message = (f'用词复用率 {rate:.0%} 低于红线 {threshold:.0%}：'
                   f'以下评分项的原文表述未被用作章节措辞——{names}')
    else:
        message = f'用词复用率 {rate:.0%}，达标（红线 {threshold:.0%}）'

    return {
        'rate': round(rate, 4),
        'rate_percent': round(rate * 100, 1),
        'total_chapters': len(normalized),
        'scored_chapters': scored_chapters,
        'hit_chapters': hit_chapters,
        'home_map': {prepared[i]['name']: normalized[c]['title']
                     for i, c in sorted(home_of.items())},
        'unmatched_chapters': unmatched,
        'missed_items': missed,
        'threshold': threshold,
        'warn': warn,
        'message': message,
    }


class ScoringStrategy:
    """
    评分项→高分内容策略映射

    核心功能：
    - analyze_score_items(): 分析评分项权重，输出内容深度分配建议
    - get_content_strategy(): 根据章节+评分项+权重返回内容策略
    - get_detail_level(): 根据权重占比返回 detail_level（1-5）
    - get_must_have_content(): 返回该章节必须包含的内容要素列表

    与现有架构兼容：
    - detail_level 1-5 向下兼容原有 1-3 体系（5→3, 4→3, 3→3, 2→2, 1→1）
    - 章节名匹配复用 planner.py 的 CHAPTER_KEYWORD_MAP 逻辑
    - 策略输出可直接注入 ChapterInterface.plan_info
    """

    def __init__(self, project_type="construction"):
        """
        初始化评分策略

        Args:
            project_type: 工程类型，'construction' 或 'service'
        """
        self.project_type = project_type
        if project_type == "service":
            self._db = SERVICE_STRATEGY_DB
        else:
            self._db = CONSTRUCTION_STRATEGY_DB

    # ── 核心方法 ──────────────────────────────────────────────

    def analyze_score_items(self, score_items, project_info=None, parse_result=None,
                            *, layout=None):
        """
        分析评分项权重，输出内容深度分配建议

        Args:
            score_items: 评分项列表，每项包含 name/title, score 等字段
                         例: [{"title": "施工方案", "score": 25}, ...]
            project_info: 项目信息（含用户显式指定的页数时优先采用）
            parse_result: 招标文件解析结果（含页数/字数限制时次优先）
            layout: 实际版式指纹（用于检测页容标定是否失效），见 check_calibration()

        Returns:
            dict: {
                "total_weight": 总分,
                "items_analysis": [
                    {
                        "name": 评分项名称,
                        "weight": 分值,
                        "weight_ratio": 权重占比(0-1),
                        "detail_level": 建议内容深度(1-5),
                        "max_pages": 页数上限,
                        "chapter_match": 匹配到的章节名,
                        "strategy": 内容策略字典,
                    },
                    ...
                ],
                "priority_order": 按权重排序的评分项索引列表,
                "high_priority_count": 高优先级(权重≥10%)评分项数量,
                "page_budget": 三档优先级解析出的总页数预算,
            }
        """
        budget = resolve_page_budget(project_info, parse_result, layout=layout)

        if not score_items:
            return {
                "total_weight": 0,
                "items_analysis": [],
                "priority_order": [],
                "high_priority_count": 0,
                "page_budget": budget,
            }

        total_weight = sum(item.get("score", 0) for item in score_items)
        items_analysis = []

        for item in score_items:
            name = item.get("name") or item.get("title", "")
            weight = item.get("score", 0)
            weight_ratio = weight / total_weight if total_weight > 0 else 0

            detail_level = self.get_detail_level(weight, total_weight)
            max_pages = self._resolve_max_pages(detail_level, budget=budget)
            chapter_match = self._match_chapter(name)
            strategy = self.get_content_strategy(chapter_match or name, item, weight,
                                                 project_info, parse_result, layout=layout)

            items_analysis.append({
                "name": name,
                "weight": weight,
                "weight_ratio": round(weight_ratio, 4),
                "detail_level": detail_level,
                "max_pages": max_pages,
                "chapter_match": chapter_match,
                "strategy": strategy,
            })

        # 第一件：按分值加权分摊字符预算（篇幅跟着分值走，不再只看 detail_level）
        chars_per_page = float(budget.get('chars_per_page') or 0)
        allocation = allocate_char_budget(
            [{"name": a["name"], "score": a["weight"]} for a in items_analysis],
            budget.get('char_budget') or 0,
            chars_per_page=chars_per_page,
        )
        for analysis, alloc in zip(items_analysis, allocation['items']):
            analysis['char_budget'] = alloc['char_budget']
            analysis['page_budget'] = alloc['page_budget']

        # 按权重降序排列的索引
        priority_order = sorted(
            range(len(items_analysis)),
            key=lambda i: items_analysis[i]["weight"],
            reverse=True,
        )

        high_priority_count = sum(
            1 for a in items_analysis if a["weight_ratio"] >= 0.10
        )

        return {
            "total_weight": total_weight,
            "items_analysis": items_analysis,
            "priority_order": priority_order,
            "high_priority_count": high_priority_count,
            "page_budget": budget,
            "char_allocation": allocation,
        }

    def get_content_strategy(self, chapter_name, score_item, weight,
                             project_info=None, parse_result=None, *, layout=None):
        """
        根据章节+评分项+权重返回内容策略

        Args:
            chapter_name: 章节名称
            score_item: 评分项字典（含 name/title, score, sub_items 等）
            weight: 评分项分值/权重
            project_info: 项目信息（用户显式页数优先）
            parse_result: 招标文件解析结果（页数/字数限制次优先）
            layout: 实际版式指纹（检测页容标定是否失效）

        Returns:
            dict: {
                "must_have": 必须包含要素列表,
                "bonus": 加分项要素列表,
                "common_omissions": 常见遗漏要素列表,
                "structure_template": 高分内容结构模板,
                "detail_level": 建议内容深度,
                "max_pages": 页数上限,
                "focus_areas": 重点聚焦领域,
            }
        """
        # 从数据库匹配章节策略
        strategy = self._find_chapter_strategy(chapter_name)

        # 根据权重计算 detail_level 和页数上限
        detail_level = self.get_detail_level(weight, max(weight, 100))
        max_pages = self._resolve_max_pages(detail_level, project_info=project_info,
                                            parse_result=parse_result, layout=layout)

        # 根据评分项子项调整聚焦领域
        focus_areas = self._derive_focus_areas(score_item, strategy)

        return {
            "must_have": strategy.get("must_have", []),
            "bonus": strategy.get("bonus", []),
            "common_omissions": strategy.get("common_omissions", []),
            "structure_template": strategy.get("structure_template", ""),
            "detail_level": detail_level,
            "max_pages": max_pages,
            "focus_areas": focus_areas,
        }

    def get_detail_level(self, score_item_weight, total_weight):
        """
        根据权重占比返回 detail_level（1-5）

        规则：
        - 权重≥15%: detail_level=5, 页数上限35页
        - 权重10-15%: detail_level=4, 页数上限30页
        - 权重5-10%: detail_level=3, 页数上限25页
        - 权重＜5%: detail_level=2, 页数上限15页
        - 无评分项: detail_level=1, 页数上限10页

        Args:
            score_item_weight: 单个评分项的分值
            total_weight: 所有评分项的总分值

        Returns:
            int: detail_level (1-5)
        """
        if total_weight <= 0 or score_item_weight <= 0:
            return 1

        ratio = score_item_weight / total_weight

        if ratio >= 0.15:
            return 5
        elif ratio >= 0.10:
            return 4
        elif ratio >= 0.05:
            return 3
        else:
            return 2

    def get_must_have_content(self, chapter_name, project_type=None):
        """
        返回该章节必须包含的内容要素列表

        Args:
            chapter_name: 章节名称
            project_type: 工程类型（'construction' 或 'service'），
                          为 None 时使用初始化时的类型

        Returns:
            dict: {
                "must_have": 必须包含要素列表,
                "bonus": 加分项要素列表,
                "common_omissions": 常见遗漏要素列表,
                "structure_template": 高分内容结构模板,
                "structure_layers": 结构层次说明,
            }
        """
        db = self._db
        if project_type and project_type != self.project_type:
            db = (
                SERVICE_STRATEGY_DB
                if project_type == "service"
                else CONSTRUCTION_STRATEGY_DB
            )

        strategy = self._find_chapter_strategy_in_db(chapter_name, db)

        return {
            "must_have": strategy.get("must_have", []),
            "bonus": strategy.get("bonus", []),
            "common_omissions": strategy.get("common_omissions", []),
            "structure_template": strategy.get("structure_template", ""),
            "structure_layers": strategy.get("structure_layers", []),
        }

    # ── 兼容性方法 ────────────────────────────────────────────

    @staticmethod
    def detail_level_to_legacy(level):
        """
        将 5 级 detail_level 转换为原有 3 级体系

        映射规则：
        - 5 → 3 (完整版)
        - 4 → 3 (完整版)
        - 3 → 3 (完整版)
        - 2 → 2 (标准版)
        - 1 → 1 (精简版)

        Args:
            level: 5 级 detail_level (1-5)

        Returns:
            int: 3 级 detail_level (1-3)
        """
        mapping = {5: 3, 4: 3, 3: 3, 2: 2, 1: 1}
        return mapping.get(level, 2)

    def get_plan_info_for_chapter(self, chapter_name, score_item, total_weight,
                                  project_info=None, parse_result=None, *, layout=None):
        """
        生成可直接注入 ChapterInterface.plan_info 的策略信息

        此方法是集成的便捷入口，输出格式与 plan_chapters() 中
        plan_info 字段完全兼容。

        Args:
            chapter_name: 章节名称
            score_item: 评分项字典
            total_weight: 总权重/总分
            project_info: 项目信息（用户显式页数优先）
            parse_result: 招标文件解析结果（页数/字数限制次优先）
            layout: 实际版式指纹（检测页容标定是否失效）

        Returns:
            dict: 可直接作为 plan_info 传入章节实例的策略信息
        """
        weight = score_item.get("score", 0)
        weight_ratio = weight / total_weight if total_weight > 0 else 0
        detail_level = self.get_detail_level(weight, total_weight)
        budget = resolve_page_budget(project_info, parse_result, layout=layout)
        max_pages = self._resolve_max_pages(detail_level, budget=budget)
        must_have_content = self.get_must_have_content(chapter_name)
        strategy = self.get_content_strategy(chapter_name, score_item, weight,
                                             project_info, parse_result, layout=layout)

        return {
            "detail_level": detail_level,
            "detail_level_legacy": self.detail_level_to_legacy(detail_level),
            "max_pages": max_pages,
            "page_budget": budget,
            "weight_ratio": round(weight_ratio, 4),
            "must_have": must_have_content["must_have"],
            "bonus": must_have_content["bonus"],
            "common_omissions": must_have_content["common_omissions"],
            "structure_template": must_have_content["structure_template"],
            "structure_layers": must_have_content["structure_layers"],
            "focus_areas": strategy.get("focus_areas", []),
        }

    # ── 内部方法 ──────────────────────────────────────────────

    def _find_chapter_strategy(self, chapter_name):
        """在当前类型的策略数据库中查找章节策略"""
        return self._find_chapter_strategy_in_db(chapter_name, self._db)

    @staticmethod
    def _find_chapter_strategy_in_db(chapter_name, db):
        """
        在指定策略数据库中查找章节策略

        匹配优先级：
        1. 精确匹配
        2. 章节名包含数据库key
        3. 数据库key包含章节名
        4. 关键词模糊匹配
        """
        if not chapter_name:
            return {}

        # 1. 精确匹配
        if chapter_name in db:
            return db[chapter_name]

        # 2. 章节名包含数据库key
        for key in db:
            if key in chapter_name:
                return db[key]

        # 3. 数据库key包含章节名核心词
        for key in db:
            if chapter_name[:4] in key:
                return db[key]

        # 4. 关键词模糊匹配
        best_match = None
        best_score = 0
        for key, keywords in CHAPTER_MATCH_KEYWORDS.items():
            if key not in db:
                continue
            for kw in keywords:
                if kw in chapter_name or chapter_name[:3] in kw:
                    score = len(kw)
                    if score > best_score:
                        best_score = score
                        best_match = key
                    break

        if best_match and best_match in db:
            return db[best_match]

        # 无匹配，返回空策略
        return {
            "must_have": [],
            "bonus": [],
            "common_omissions": [],
            "structure_template": "",
            "structure_layers": [],
        }

    def _match_chapter(self, score_item_name):
        """
        将评分项名称匹配到最相关的章节名

        匹配优先级：
        1. 章节名完全包含评分项名
        2. 评分项名完全包含章节名
        3. 关键词模糊匹配（优先匹配最具体的关键词）

        Args:
            score_item_name: 评分项名称

        Returns:
            str or None: 匹配到的章节名，未匹配返回 None
        """
        if not score_item_name:
            return None

        # 1. 章节名完全包含评分项名
        for chapter in self._db:
            if score_item_name in chapter or chapter in score_item_name:
                return chapter

        # 2. 关键词模糊匹配——多关键词匹配+覆盖率优先
        best_match = None
        best_score = 0

        for chapter, keywords in CHAPTER_MATCH_KEYWORDS.items():
            if chapter not in self._db:
                continue
            matched_count = 0
            max_kw_len = 0
            for kw in keywords:
                if kw in score_item_name:
                    matched_count += 1
                    max_kw_len = max(max_kw_len, len(kw))
            if matched_count > 0:
                # 评分：匹配关键词数量*10 + 最长关键词长度
                # 多关键词匹配优先，其次看关键词长度
                score = matched_count * 10 + max_kw_len
                if score > best_score:
                    best_score = score
                    best_match = chapter

        return best_match

    @staticmethod
    def _get_max_pages(detail_level):
        """
        根据 detail_level 返回页数上限

        这是**改造前**的唯一口径，现作为向后兼容回退：
        三档优先级都取不到外部约束（source == "default"）时按此输出，
        与改造前逐位一致。

        Args:
            detail_level: 内容深度等级 (1-5)

        Returns:
            int: 页数上限
        """
        page_limits = {
            5: 35,
            4: 30,
            3: 25,
            2: 15,
            1: 10,
        }
        return page_limits.get(detail_level, 15)

    #: 各档页数上限之和（35+30+25+15+10=115）——把「单章上限」折算成「占总预算的份额」用。
    _LEGACY_PAGE_TOTAL = 115

    def _resolve_max_pages(self, detail_level, budget=None, project_info=None,
                          parse_result=None, *, layout=None):
        """单章页数上限：按三档预算折算，无外部约束时回退 ``_get_max_pages``。

        - ``source == "default"``（既无用户指定、也无招标限制）→ 回退旧口径，
          行为与改造前完全一致；
        - 有用户/招标约束 → 按旧口径的比例分摊总预算（如总预算 200 页时
          L5 = 200 × 35/115 ≈ 61 页）。

        Args:
            detail_level: 内容深度等级 (1-5)
            budget: ``resolve_page_budget()`` 的结果；为 None 时现算
            project_info / parse_result / layout: 同 ``resolve_page_budget()``

        Returns:
            int: 本章页数上限
        """
        if budget is None:
            budget = resolve_page_budget(project_info, parse_result, layout=layout)

        legacy = self._get_max_pages(detail_level)
        if budget.get("source") == "default":
            return legacy

        total = int(budget.get("max_pages") or DEFAULT_TOTAL_MAX_PAGES)
        return max(1, int(round(total * legacy / self._LEGACY_PAGE_TOTAL)))

    @staticmethod
    def _derive_focus_areas(score_item, strategy):
        """
        根据评分项子项和章节策略推导重点聚焦领域

        当评分项包含 sub_items/includes 时，将子项与策略中的
        must_have/bonus 进行匹配，输出最相关的聚焦领域。

        Args:
            score_item: 评分项字典
            strategy: 章节策略字典

        Returns:
            list: 聚焦领域列表
        """
        focus_areas = []

        # 从评分项子项中提取聚焦领域
        sub_items = score_item.get("sub_items", score_item.get("includes", []))
        if sub_items:
            for si in sub_items:
                if isinstance(si, str):
                    focus_areas.append(si)
                elif isinstance(si, dict):
                    content = si.get("content", si.get("name", ""))
                    if content:
                        focus_areas.append(content)

        # 如果没有子项，从策略的 must_have 中提取前3项作为聚焦领域
        if not focus_areas and strategy:
            must_have = strategy.get("must_have", [])
            focus_areas = must_have[:3]

        return focus_areas


# ══════════════════════════════════════════════════════════════════
# 便捷函数（可直接从模块导入使用）
# ══════════════════════════════════════════════════════════════════

def create_strategy(project_type="construction"):
    """
    创建评分策略实例的便捷函数

    Args:
        project_type: 'construction' 或 'service'

    Returns:
        ScoringStrategy 实例
    """
    return ScoringStrategy(project_type=project_type)


def analyze_and_plan(score_items, project_type="construction"):
    """
    一站式分析评分项并生成完整策略建议

    Args:
        score_items: 评分项列表
        project_type: 工程类型

    Returns:
        dict: analyze_score_items() 的完整输出
    """
    strategy = ScoringStrategy(project_type=project_type)
    return strategy.analyze_score_items(score_items)


# ══════════════════════════════════════════════════════════════════
# 自测
# ══════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    print("=" * 60)
    print("ScoringStrategy 自测")
    print("=" * 60)

    # 测试1：施工类评分项分析
    print("\n--- 测试1：施工类评分项分析 ---")
    construction_items = [
        {"title": "主要分项工程施工方案和技术措施", "score": 25},
        {"title": "施工安全措施", "score": 15},
        {"title": "质量保证措施和创优计划", "score": 15},
        {"title": "施工总进度计划及保障措施", "score": 10},
        {"title": "现场文明施工、消防以及环保方案", "score": 8},
        {"title": "现场组织管理机构", "score": 7},
        {"title": "施工现场总平面布置", "score": 5},
        {"title": "冬季和雨季施工方案", "score": 5},
        {"title": "成品保护和工程保修", "score": 4},
        {"title": "紧急情况的处理措施", "score": 3},
        {"title": "定位和测量放线", "score": 2},
        {"title": "总承包管理", "score": 1},
    ]

    cs = ScoringStrategy(project_type="construction")
    result = cs.analyze_score_items(construction_items)

    print(f"总分: {result['total_weight']}")
    print(f"高优先级(≥10%)评分项: {result['high_priority_count']}个")
    print(f"优先级排序: {result['priority_order']}")
    print()
    for item in result["items_analysis"]:
        print(
            f"  {item['name'][:20]:20s} | "
            f"权重{item['weight']:5.1f} | "
            f"占比{item['weight_ratio']*100:5.1f}% | "
            f"深度L{item['detail_level']} | "
            f"上限{item['max_pages']:2d}页 | "
            f"匹配→{item['chapter_match'] or '未匹配'}"
        )

    # 测试2：服务类评分项分析
    print("\n--- 测试2：服务类评分项分析 ---")
    service_items = [
        {"title": "总体服务方案", "score": 30},
        {"title": "重难点分析及解决方案", "score": 20},
        {"title": "服务质量保证方案", "score": 15},
        {"title": "设施日常维护方案", "score": 15},
        {"title": "人员、设备安排计划", "score": 10},
        {"title": "应急预案", "score": 6},
        {"title": "服务承诺", "score": 4},
    ]

    ss = ScoringStrategy(project_type="service")
    result2 = ss.analyze_score_items(service_items)

    print(f"总分: {result2['total_weight']}")
    print(f"高优先级(≥10%)评分项: {result2['high_priority_count']}个")
    print()
    for item in result2["items_analysis"]:
        print(
            f"  {item['name'][:20]:20s} | "
            f"权重{item['weight']:5.1f} | "
            f"占比{item['weight_ratio']*100:5.1f}% | "
            f"深度L{item['detail_level']} | "
            f"上限{item['max_pages']:2d}页"
        )

    # 测试3：内容策略获取
    print("\n--- 测试3：施工方案内容策略 ---")
    strategy = cs.get_content_strategy(
        "主要分项工程施工方案和技术措施",
        {"title": "施工方案", "score": 25},
        25,
    )
    print(f"结构模板: {strategy['structure_template']}")
    print(f"必须包含: {strategy['must_have']}")
    print(f"加分项: {strategy['bonus'][:3]}...")
    print(f"常见遗漏: {strategy['common_omissions'][:2]}...")

    # 测试4：必须内容要素
    print("\n--- 测试4：质量保证必须内容 ---")
    must_have = cs.get_must_have_content("质量保证措施和创优计划")
    print(f"必须包含({len(must_have['must_have'])}项):")
    for i, item in enumerate(must_have["must_have"], 1):
        print(f"  {i}. {item}")
    print(f"结构: {must_have['structure_layers']}")

    # 测试5：detail_level兼容性
    print("\n--- 测试5：detail_level 5级→3级兼容映射 ---")
    for level in range(1, 6):
        legacy = ScoringStrategy.detail_level_to_legacy(level)
        print(f"  L{level} → L{legacy}")

    # 测试6：plan_info生成（与现有架构集成）
    print("\n--- 测试6：plan_info生成 ---")
    plan_info = cs.get_plan_info_for_chapter(
        "施工安全措施",
        {"title": "施工安全措施", "score": 15},
        100,
    )
    print(f"  detail_level: {plan_info['detail_level']} (legacy: {plan_info['detail_level_legacy']})")
    print(f"  max_pages: {plan_info['max_pages']}")
    print(f"  weight_ratio: {plan_info['weight_ratio']}")
    print(f"  must_have: {plan_info['must_have'][:2]}...")
    print(f"  focus_areas: {plan_info['focus_areas'][:3]}...")

    print("\n" + "=" * 60)
    print("自测完成 ✓")
    print("=" * 60)
