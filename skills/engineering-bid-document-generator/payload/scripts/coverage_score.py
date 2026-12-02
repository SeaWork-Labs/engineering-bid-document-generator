# -*- coding: utf-8 -*-
"""评分细分项覆盖率度量（"第三把尺子"产品化）。

替代手工金标准 golden_subitems.json：从招标文件解析结果自动生成细分项金标准，
限定章节内做语义响应判定，并按细分项折算预估得分（对应评标"逐条打分"逻辑）。

三步：
1. split_sub_items(desc)：评分项 description → 干净细分项列表（修 evaluator_check._extract_sub_items 的坏切分）
2. extract_keywords(sub)：细分项 → 关键要求词（jieba 分词 + 停用词，无 jieba 时降级规则）
3. score_document(parse_result, docx_path)：章节切分 + 语义响应判定 + 折算得分

CLI:
    python scripts/coverage_score.py <招标文件.docx> <标书.docx> [--json]

依赖：jieba（可选，缺失时降级到规则抽取，精度略降）。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from collections import Counter
from pathlib import Path

# 让根目录可导入（`heading_utils` 在根目录，而本文件在 scripts/ 下）
_ROOT_DIR = Path(__file__).resolve().parents[1]
if str(_ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(_ROOT_DIR))

# 标题级别判定唯一实现（C6-4：两处共用，避免同源不一致）
from heading_utils import CN_H1_PREFIX, style_heading_level  # noqa: E402

# ────────────────────────────────────────────────────────────────
# 1. 细分项结构化（P1-1）
# ────────────────────────────────────────────────────────────────
_INTRO = re.compile(r'包含但不限于[：:]?\s*')
_NUM_SPLIT = re.compile(r'(?=\d+\s*[、.．]\s*)')
_STD_CUT = re.compile(r'评审\s*标准')
_NUM_LEAD = re.compile(r'^\d+\s*[、.．]\s*')

# ── v9.10.0 泛化：分档打分式评分标准 ──────────────────────────────
# 另一类常见写法（区别于「包含但不限于 1、2、3」列举式）是把分值写进评分档次：
#   ⑴…要求…,3.5分＜得分≤5分；⑵…要求…,1.5分＜得分≤3.5分；⑶…0分。
# 旧实现用 (?=\d+[、.．]) 切列表序号，会把「3.5」的小数点误判成序号分隔符，
# 切出「3.5分＜得分≤」「配备齐全得」这类评分档次碎片，污染细分项金标准。
_SCORE_RANGE = re.compile(
    r'\d+(?:\.\d+)?\s*分?\s*[＜<≤]\s*得分\s*[≤＜<]\s*\d+(?:\.\d+)?\s*分')
_SCORE_SINGLE = re.compile(r'得\s*\d+(?:\.\d+)?\s*分')
# 档次序号：⑴⑵⑶ / ①②③ / （1）(1) 1、
_GRADE_MARK = re.compile(r'[⑴-⒇①-⑳]|[（(]\s*\d{1,2}\s*[）)]')
_GRADE_SPLIT = re.compile(r'(?=[⑴-⒇①-⑳]|[（(]\s*\d{1,2}\s*[）)])')
_GRADE_LEAD = re.compile(
    r'^\s*(?:[⑴-⒇①-⑳]|[（(]\s*\d{1,2}\s*[）)]|\d+)\s*[、.．]?\s*')
# 切剩下的纯分值/标点残渣（如「3.5分＜得分≤」「5分；」）不再算细分项
_FRAGMENT = re.compile(r'^[＜<≤≥>得分\d\.\s、，,；;。:：（）()]+$')
_CLEAN_EDGE = ' ；;，,。.、'

# ── PDCA-C3：评分体系用语（不承载「要求内容」，两侧都要剥）──────────
# 病灶：评分项描述 'BIM技术应用得分（3分）' 被当作细分项，
# 关键词抽成 ['技术应用得分'] —— 而**正文永远不会出现「得分」**，
# 于是该评分项必然判 0%（实测 11 项里唯一残留的 MISS 即此）。
# 这在其他 10 项被章节匹配 bug 掩盖时看不出来，修好匹配后才暴露。
_SCORE_POINTS = re.compile(r'[（(]\s*\d+(?:\.\d+)?\s*分\s*[）)]')  # （3分）/ (3.5分)
_SCORE_TAIL_WORD = re.compile(r'(?:得分|分值|评分|打分|满分|扣分)\s*$')


def _strip_score_meta(s: str) -> str:
    """剥掉评分体系用语：（X分）与结尾的「得分/分值/评分」等。"""
    return _SCORE_TAIL_WORD.sub('', _SCORE_POINTS.sub('', s or '')).strip(_CLEAN_EDGE)


def _strip_scores(s: str) -> str:
    """剥掉分值表达式，避免小数分值被误当列表序号切开。"""
    return _SCORE_SINGLE.sub('', _SCORE_RANGE.sub(' ', s))


def _grade_top_score(seg: str) -> float:
    """取该档可得的最高分，用于挑出最高档（不假设档次按降序排列）。"""
    m = _SCORE_RANGE.search(seg)
    if m:
        nums = re.findall(r'\d+(?:\.\d+)?', m.group(0))
        if len(nums) >= 2:
            return max(float(x) for x in nums)
    m2 = _SCORE_SINGLE.search(seg)
    if m2:
        n = re.search(r'\d+(?:\.\d+)?', m2.group(0))
        if n:
            return float(n.group(0))
    return -1.0


def split_sub_items(desc: str) -> list[str]:
    """评分项 description → 干净细分项列表。

    支持两类写法：
    - 分档打分式（…，3.5分＜得分≤5分；…）：取**最高档**要求作为唯一细分项
      —— 冲满分要满足的就是最高档，低档是降级描述，不该再占一条细分项；
    - 列举式（包含但不限于：1、… 2、…）：按序号切开。
    """
    if not desc:
        return []
    text = _STD_CUT.split(desc)[0]          # 切掉"评审标准"及之后
    m = _INTRO.search(text)
    if m:
        text = text[m.end():]
    text = text.replace('\n', ' ')

    # ① 分档打分式：按档次序号切段，挑最高档
    if _SCORE_RANGE.search(text):
        segs = [g for g in _GRADE_SPLIT.split(text) if g.strip()] \
            if _GRADE_MARK.search(text) else [text]
        best = max(segs, key=_grade_top_score) if len(segs) >= 2 else segs[0]
        top = _strip_score_meta(
            _GRADE_LEAD.sub('', _strip_scores(best)).strip(_CLEAN_EDGE))
        if len(top) >= 4 and not _FRAGMENT.match(top):
            return [top]
        return []

    # ② 列举式：先剥分值表达式，再按序号切
    items = []
    for p in _NUM_SPLIT.split(_strip_scores(text)):
        p = _strip_score_meta(_NUM_LEAD.sub('', p).strip(_CLEAN_EDGE))
        if len(p) >= 4 and not _FRAGMENT.match(p):
            items.append(p)
    return items


# ────────────────────────────────────────────────────────────────
# 2. 关键词抽取（P1-2，jieba + 停用词；无 jieba 降级规则）
# ────────────────────────────────────────────────────────────────
# 停用词分两层：
# _FUNC   虚词/功能词（分词阶段过滤，永不作为关键词）
# _GENERIC 通用实词（短语整体匹配时过滤）
_FUNC = {'的', '并', '且', '应', '具有', '可', '性', '与', '和', '及', '对', '在',
         '等', '其', '本', '此', '该', '各', '有', '将', '要', '从', '到', '向',
         '中', '上', '下', '内', '外', '使', '为', '以', '经', '由', '所', '之',
         '按', '被', '把', '就', '也', '都', '而', '或', '但', '不', '无', '应',
         '须', '需', '可', '应当', '相应', '相关', '具体', '符合', '明确', '建立',
         '制定', '确定', '进行', '针对', '根据', '按照', '采用', '编制', '提供',
         '包括', '包含', '达到', '实现', '完成', '满足', '作出', '做出', '通过',
         '保证', '需要', '确保', '规定', '规定', '要求',
         # PDCA-C3：评分体系用语 —— 出现在评分项描述里，但正文不会写，
         # 若不滤除会让该评分项必然判 0%（假阴性）
         '得分', '分值', '评分', '打分', '满分', '扣分', '加分'}

_GENERIC = {'项目', '工程', '措施', '方案', '管理', '施工', '建设', '内容', '情况',
            '特点', '方面', '工作', '人员', '制度', '职责', '计划', '标准', '要求',
            '规定', '评审', '供应商', '本项目', '采购人', '招标', '文件', '目标',
            '保证', '保障', '安全', '质量', '环境', '进度', '工期', '生产', '文明',
            '实施', '准备', '配置', '资源', '控制', '检查', '处理', '事故', '重要',
            '重大', '一般', '齐全', '完整', '合理', '科学', '有利', '促进', '条件',
            '技术', '组织', '机构', '现场', '专项', '特殊', '可靠', '一种', '一套',
            '项', '条', '款', '类', '级', '分', '节', '章'}

_KEEP = {'n', 'nr', 'ns', 'nt', 'nz', 'vn', 'v', 'an', 'l'}

_PFX = re.compile(r'^(项目|工程|施工|本工程|本项目|现场|供应商|采购人|的)')
_SFX = re.compile(r'(技术组织|组织技术|措施|制度|保证|保障|计划|方案|要求|规定|标准|工作|情况|特点|方面)$')


def _keywords_jieba(sub: str) -> list[str]:
    """jieba 分词 + 相邻实词合并 + 通用前后缀剥离，抽取关键要求词。"""
    import jieba.posseg as pseg
    kept = []
    for w, f in pseg.cut(sub):
        if f in _KEEP and len(w) >= 2 and w not in _FUNC:
            kept.append(w)
        else:
            kept.append('')
    phrases, cur = [], ''
    for w in kept:
        if w:
            cur += w
        else:
            if 2 <= len(cur) <= 12:
                phrases.append(cur)
            cur = ''
    if 2 <= len(cur) <= 12:
        phrases.append(cur)
    kws = []
    for ph in phrases:
        ph = _PFX.sub('', ph)
        ph = _SFX.sub('', ph)
        ph = ph.strip('的')
        if 2 <= len(ph) <= 8 and ph not in _GENERIC:
            kws.append(ph)
    return _dedup(kws)


def _keywords_fallback(sub: str) -> list[str]:
    """无 jieba 降级：去动词前缀 + 按并列拆分 + 去通用词。"""
    _verb = ('确定', '制定', '建立', '进行', '针对', '根据', '按照', '明确', '保证',
             '实现', '完成', '采用', '编制', '配置', '提供', '包括', '包含', '作出',
             '做出', '具有', '应有', '需要', '达到')
    segs = re.split(r'[，,、；;:\s]+', sub)
    kws = []
    for seg in segs:
        seg = seg.strip()
        if not seg:
            continue
        while len(seg) >= 2 and (seg[:2] in _verb or seg[0] in _verb):
            seg = seg[2:] if seg[:2] in _verb else seg[1:]
        for part in re.split(r'[和及并与]', seg):
            part = _PFX.sub('', part.strip('的之'))
            part = _SFX.sub('', part.strip('的之'))
            if 2 <= len(part) <= 8 and part not in _GENERIC:
                kws.append(part)
    return _dedup(kws)


def _dedup(kws: list[str]) -> list[str]:
    kws = list(dict.fromkeys(kws))
    # 去掉被更长词完全包含的短词
    final = [k for k in kws if not any(k in o and k != o for o in kws)]
    return final[:8]


def extract_keywords(sub: str) -> list[str]:
    try:
        return _keywords_jieba(sub)
    except ImportError:
        return _keywords_fallback(sub)


# ────────────────────────────────────────────────────────────────
# 2.1 语义单元命中（T4-1：词序容忍 + 同义兜底）
# ────────────────────────────────────────────────────────────────
#
# ⚠️ 起因（G3 真实模型验收，2026-09-15）：
#   细分项「确保工程**实施文明**进行…」被切出关键词 `实施文明`，
#   而自然中文只会写「文明实施 / 文明施工」—— 该词在任何合格标书里都恒为 0。
#   同类：`文明实施预案`（要求四字连写，实际写作「文明施工应急预案」）。
#
# ⚠️ 边界（Codex 明确要求，不得越线）：
#   - 只做**词序容忍**与**同义/近义兜底**；
#   - **不许放宽到「命中一个字就算」** —— 纯词袋匹配会让泛词（安全/质量/施工）
#     随便命中，重蹈 C3「以标答标」的覆辙；
#   - 因此「单元共现」这一档额外要求**至少一对相邻单元连续共现**，
#     把纯词袋挡在门外。
#
# 四道门（从严到宽，命中即返回，并记录命中来源便于审计）：
#   1. exact    原样连续命中
#   2. reordered 词元倒序后连续命中（实施文明 ↔ 文明实施）
#   3. units    所有词元都出现 **且** 至少一对相邻词元连续共现
#   4. synonym  同义/近义兜底

# 同义/近义组：招标文件原文用词 ↔ 标书自然表述。
# 收录准则（**新增必须同时满足**这两条，否则就是给本次样本开后门）：
#   ① 两侧都是**合格标书正文里会自然出现的写法**（不是为凑命中造的词）；
#   ② 属同一专业概念的**表达差异**，不是上下位扩展（如不得把「措施」并进「安全」）。
# 维护提示：新增请带一条能说明「为什么两者等价」的注释。
_SYNONYM_GROUPS: tuple[frozenset, ...] = (
    # 季节性：标书一律写具体季节/天气，不写抽象的「气候」
    frozenset({'气候', '季节', '季节性', '雨季', '汛期', '大风', '高温',
               '冬季', '夏季', '霜冻', '台风', '冬雨季'}),
    # 工艺：招标文件用「实施工艺」，标书自然写「工艺要求 / 施工工艺」
    frozenset({'实施工艺', '工艺要求', '施工工艺', '工艺流程', '工艺标准'}),
    # 重点：招标文件用「重点分析」，标书常写成「重点一 / 项目重点」
    frozenset({'重点分析', '项目重点', '重点难点', '关键点'}),
    frozenset({'难点分析', '技术难点', '重难点'}),
    # 应对：招标文件用「重难点应对」，标书自然写「应对措施 / 对策」
    frozenset({'重难点应对', '应对措施', '解决措施', '处置措施', '对策'}),
    # 季节性安全施工
    frozenset({'季节性安全施工', '季节性施工', '季节施工', '冬雨季施工'}),
)
# ⚠️ 以下两组**曾被加入又被删除**，勿再添加（每条都有代价）：
#   - {'实施文明','文明实施','文明施工'}：与「词序容忍」重复，且会让
#     「去掉词序容忍 → 应退回未命中」的反向验证失效（分不掉下来）。
#     词序颠倒属**词序问题**，只能由 reordered 一档解决，不得用同义兜底代偿。
#   - {'文明实施预案','应急预案',…}：把「文明」丢掉了，属上下位扩展而非表达差异，
#     会把安全章的应急预案也算成文明实施命中。该条实际已由 units 一档
#     （「文明实施」连续共现 + 「预案」存在）正确命中，无需同义兜底。

_SYNONYM_INDEX: dict = {}
for _g in _SYNONYM_GROUPS:
    for _w in _g:
        _SYNONYM_INDEX.setdefault(_w, set()).update(_g - {_w})


def _split_units(kw: str) -> list[str]:
    """把关键词切成语义单元：优先 jieba 实词；不足 2 单元时退化为 2 字切分。"""
    if len(kw) <= 2:
        return [kw]
    units: list[str] = []
    try:
        import jieba.posseg as pseg
        units = [w for w, f in pseg.cut(kw)
                 if len(w) >= 2 and f in _KEEP and w not in _FUNC]
    except Exception:  # noqa: BLE001 - jieba 不可用时退化为规则切分
        units = []
    if len(units) < 2:
        units = [kw[i:i + 2] for i in range(0, len(kw) - 1)]
        if len(kw) % 2:                       # 奇数长度补收尾部 3 字
            units.append(kw[-3:])
        units = [u for u in units if len(u) >= 2]
    return units


def _synonyms_of(kw: str) -> set:
    return _SYNONYM_INDEX.get(kw, set())


def keyword_hit(kw: str, body: str) -> tuple:
    """单个关键词是否在正文里被响应。

    Returns:
        (hit: bool, how: str)  how ∈ {'exact','reordered','units','synonym',''}

    ⚠️ 见本节顶部「四道门」注释：units 一档要求相邻单元连续共现，
    目的就是把「命中一堆零散字」挡在门外。
    """
    if not kw or not body:
        return False, ''
    # 1) 原样连续命中
    if kw in body:
        return True, 'exact'
    units = _split_units(kw)
    if len(units) >= 2:
        # 2) 词序颠倒容忍：实施文明 ↔ 文明实施
        if ''.join(reversed(units)) in body:
            return True, 'reordered'
        # 3) 所有词元都在 **且** 至少一对相邻词元连续共现（挡住纯词袋）
        if all(u in body for u in units):
            for i in range(len(units) - 1):
                if (units[i] + units[i + 1]) in body:
                    return True, 'units'
    # 4) 同义/近义兜底
    for syn in _synonyms_of(kw):
        if syn in body:
            return True, 'synonym'
    return False, ''


# ────────────────────────────────────────────────────────────────
# 3. 度量（章节切分 + 语义响应判定 + 折算得分）
# ────────────────────────────────────────────────────────────────
_H1 = CN_H1_PREFIX   # 一级标题序号（兜底判定用），定义见 heading_utils

# 标题级别判定统一走 heading_utils（C6-4：原先本文件与 pipeline/report_stages.py
# 各写一份、松紧不一致 —— 这里用 search 不锚定，那边用 match 锚定）。
# 现在只保留一份实现，避免再次漂移。
_style_heading_level = style_heading_level

# ── PDCA-C3：评分项名 ↔ 章节标题的匹配规范化 ──────────────────────
# 病灶（300 页实测）：11 个评分项**全部** 0% 覆盖率。
#   `if name in c['title']` 要求「评分项名是章节标题的**子串**」，而实际：
#       评分项名 '施工组织整体方案得分'   （多「得分」后缀）
#       章节标题 '一、施工组织整体方案'   （多「一、」序号前缀）
#   两者**双向都不成立** → body 恒为空 → 所有关键词都找不到 → 全项 0%。
# 这是 ADR-013 缺陷 5（"评分项名必须是章节标题的子串"）的**同类漏修点**：
# 当时只修了 agent_write.py::_inject_subitems，本文件遗漏。
_TITLE_PREFIX = re.compile(r'^\s*(?:[一二三四五六七八九十百]+|[0-9]+)\s*[、.．,，:：]\s*')
# 评分项名常见的通用后缀（不承载专业语义，比对前先剥掉）
_SCORE_SUFFIX = re.compile(r'(?:得分|分值|评分|的得分)\s*$')


def _norm_score_name(s: str) -> str:
    """评分项名归一：剥「得分」类后缀。"""
    return _SCORE_SUFFIX.sub('', (s or '').strip())


def _norm_chapter_title(s: str) -> str:
    """章节标题归一：剥「一、」类序号前缀。"""
    return _TITLE_PREFIX.sub('', (s or '').strip())


def _lcs_common(a: str, b: str) -> str:
    """最长公共连续子串（轻量 DP，返回子串本身）。"""
    if not a or not b:
        return ''
    prev = [0] * (len(b) + 1)
    best, end = 0, 0
    for i in range(1, len(a) + 1):
        cur = [0] * (len(b) + 1)
        for j in range(1, len(b) + 1):
            if a[i - 1] == b[j - 1]:
                cur[j] = prev[j - 1] + 1
                if cur[j] > best:
                    best, end = cur[j], i
        prev = cur
    return a[end - best:end]


# LCS 兜底的三个条件：长度、占比、**必须含专业语素**。
# 为什么第三条不能换成「公共子串须落在较短串开头」（第一版的做法）：
#     它能排除共享长尾缀，但会**误杀带前缀修饰的真同章** ——
#         match_chapter('工程质量管理体系', '质量管理体系与保证措施')
#         公共子串「质量管理体系」位于第 2 字，不在开头 → 被误判不匹配。
#     而「工程/项目/本项目/本工程」这类前缀修饰在评分项命名里极常见。
# 改为「含专业语素」后两种情况都能正确区分：
#     「质量管理体系」含「质」→ 是专业语素 → 匹配 ✓
#     「管理体系与保证措施」全由泛语素构成 → 不匹配 ✓
_LCS_MIN_LEN = 4
# ── C6-1/C6-2：改用「正向专业词判定」，不再依赖比例调参 ──────────────
#
# 演进（三轮，每轮都是「同一问题以新形态出现」）：
#   ①（C3）固定阈值 4：共享尾缀「管理体系」恰好 4 字 → 稳定误配；
#   ②（C3 修复）加「占较短串 ≥70%」比例约束 → 「本项目质量管理体系」(6/9=0.667)
#      被误杀；为过用例把阈值降到 0.65 → 又与下面的泛词闸门**互相掩盖**，
#      两个阈值耦合、彼此兜底，属「为过用例调参」。
#   ③（本轮）**彻底去掉比例**，改为正向判定：公共子串必须包含至少一个
#      **专业方向词**。这样：
#        质量管理体系 ⊂ 质量管理体系与保证措施  → 含「质量」→ 通过
#        本项目质量管理体系 的 LCS「质量管理体系」  → 含「质量」→ 通过
#        质量目标及保证措施 vs 进度目标及保证措施  → LCS 无专业词 → 拒绝
#        工程质量管理体系 vs 安全管理体系与保证措施 → LCS 无专业词 → 拒绝
#      不再需要在两个失败样本之间取折中，`_LCS_MIN_RATIO` 已删除。
#
# 为什么「负向泛词表」不够（C6-2 的教训）：
#   负向判定 = 「只要有一个字不在泛词表里，就算专业」——**任何漏收的字都变成漏洞**。
#   实测 `match_chapter('质量目标及保证措施','进度目标及保证措施') == True`，
#   仅仅因为「及」不在泛词表里。正向白名单从机制上关掉这一类。
_DOMAIN_TERMS = (
    # 质量
    '质量', '创优', '通病', '观感', '渗漏', '开裂', '空鼓',
    # 安全
    '安全', '危大', '防护', '应急', '消防', '演练', '抢险',
    # 进度
    '进度', '工期', '节点',
    # 绿色 / 环境
    '绿色', '环保', '节能', '扬尘', '降噪', '减排', '双碳', '四节一环保',
    # 季节
    '冬雨', '雨季', '冬季', '夏季', '高温', '台风', '季节', '防汛',
    # 资源
    '劳动力', '资源配备', '资源', '机械', '设备', '材料', '劳务',
    # 数字化
    'BIM', '智慧', '信息化', '数字化', '智能',
    # 成品保护 / 服务
    '成品保护', '保修', '回访', '交付',
    # 技术 / 难点
    '重难点', '深化设计', '测量', '试验', '检测', '监测',
    # 文明施工
    '文明', '标化', '场容',
    # 组织
    '组织机构', '人员配置',
)


def _has_domain_term(s: str) -> bool:
    """字符串是否含至少一个**专业方向词**（区分专业方向的信号）。"""
    return any(t in s for t in _DOMAIN_TERMS)


def match_chapter(name: str, title: str) -> bool:
    """评分项名与章节标题是否指向同一章。

    判定顺序（命中即匹配）：

    1. **归一化后双向包含** —— 归一化 = 剥评分项名的「得分」类后缀 +
       剥章节标题的「一、」类序号前缀。这是主干判据，覆盖绝大多数真实场景
       （如「施工组织整体方案得分」↔「一、施工组织整体方案」）。
    2. **原始形态双向包含** —— 向后兼容，避免归一化改动影响既有行为。
    3. **最长公共子串兜底** —— 仅需两个条件：
       - 长度 ≥ `_LCS_MIN_LEN`（4 字）；
       - **含至少一个专业方向词**（`_has_domain_term`）。
       应对「标题带额外修饰词」的情况（如「工程质量管理体系」↔
       「质量管理体系与保证措施」，公共子串「质量管理体系」含「质量」）。

    ⚠️ 两条**已被否决**的做法及原因（勿回退，详见文件内 `_DOMAIN_TERMS` 注释）：
    - **按长度比例设阈值**：会迫使在「共享尾缀误配」与「前缀修饰漏配」两个
      失败样本之间调参（0.65 就是这样调出来的），两个阈值互相掩盖；
      改为「含专业词」的正向判定后已无需比例。
    - **要求公共子串落在较短串开头**：会误杀带「工程 / 本项目」前缀修饰的
      真同章（「本项目质量管理体系」的公共子串并不在开头）。
    """
    n_raw, t_raw = (name or '').strip(), (title or '').strip()
    if not n_raw or not t_raw:
        return False
    n, t = _norm_score_name(n_raw), _norm_chapter_title(t_raw)
    if len(n) >= 2 and len(t) >= 2 and (n in t or t in n):
        return True
    if n_raw in t_raw or t_raw in n_raw:      # 兼容旧行为
        return True
    lcs = _lcs_common(n, t)
    if len(lcs) < _LCS_MIN_LEN:
        return False
    # 正向判定：公共子串必须指出一个**专业方向**，否则只是共享通用尾缀
    return _has_domain_term(lcs)


def _require_file(path: str, label: str) -> Path:
    """文件存在性硬闸门：不存在直接抛错，禁止静默返回空结果导致 0/0 假阴性。"""
    p = Path(path)
    if not p.is_file():
        raise FileNotFoundError(f'{label}不存在: {p}')
    return p


def load_chapters(docx_path: str):
    """按一级标题（一、二、…）切分章节，**只收集正文段落**。

    ⚠️ PDCA-C6：必须排除各级标题（尤其 h2/h3），只留正文。
    否则覆盖率会被「标题词」污染而虚高 —— 实测：
        C4 给填充段加了 h3 分组小标题（如「施工组织设计质量管控」
        「…安全防护」「…试验检测」），这些标签本身就含评分关键词；
        正文即使完全没写相关内容，仅凭 h3 标签就能命中关键词，
        判出虚高满分（实测「施工现场平面布置」章被判 8/8）。
    判定响应应当依据**正文实际写了什么**，标题只承担导航作用。
    """
    from docx import Document
    _require_file(docx_path, '标书文件')
    doc = Document(docx_path)
    chapters, cur = [], None
    for p in doc.paragraphs:
        txt = p.text.strip()
        if not txt:
            continue
        style = p.style.name if p.style is not None else ''
        lvl = _style_heading_level(style)
        # PDCA-C6：一级标题的判定与「排除各级标题」共用**同一个**
        # `heading_utils.style_heading_level` —— 同源才不会漂移。
        # 历史教训：原先 h1 只认英文 `Heading 1`（`'Heading' in style`），
        # 而排除逻辑却兼容中文样式名 → 中文样式文档 chapters 为空 →
        # score_document 抛 ValueError → 覆盖率整体不可用。
        # 兜底：样式名解析失败时，用中文序号 `^[一二三四五六七八九十]+、` 判定。
        if lvl == 1 or (lvl is None and _H1.match(txt)):
            cur = {'title': txt, 'paras': []}
            chapters.append(cur)
        elif cur is not None:
            if lvl is not None:              # 任意级标题都不计入正文
                continue
            cur['paras'].append(txt)
    return chapters


def score_document(parse_result: dict, docx_path: str, chapters: list = None) -> dict:
    """度量标书对评分细分项的响应率与折算得分。

    Args:
        parse_result: 招标文件解析结果（含 score_items）
        docx_path: 标书 docx 路径
        chapters: 可选。直接给定章节（供 T4-3「严格口径」复用同一份切分，
            避免重复读盘；为 None 时按 docx_path 现场切分）
    """
    if chapters is None:
        chapters = load_chapters(docx_path)
    if not chapters:
        raise ValueError(f'标书未识别到任何一级标题章节，无法按章节判定响应：{docx_path}')
    score_items = parse_result.get('score_items') or []
    if not score_items:
        raise ValueError('招标文件未提供评分项（score_items 为空），无法度量覆盖率')

    total_sub = hit_sub = 0
    weighted_got = weighted_full = 0.0
    per_item = []

    for it in score_items:
        name = it.get('name') or it.get('title') or ''
        score = float(it.get('score') or 0)
        desc = it.get('description') or ''
        subs = split_sub_items(desc)
        if not subs:
            continue
        body = ''
        matched_titles = []
        for c in chapters:
            if match_chapter(name, c['title']):
                body += '\n'.join(c['paras']) + '\n'
                matched_titles.append(c['title'])
        n_hit = 0
        n_unknown = 0            # 三层降级后仍无可用关键词 → 无法判定（≠ 未响应）
        unknown_subs = []
        hit_sources = []         # T4-1：命中来源留痕（审计用）
        for s in subs:
            # ── 分层降级：jieba 关键词 → 整体短语 → 无法判定 ──
            # 第 1 层：jieba 分词 + 泛词过滤（精确，但泛词表较宽）
            kws = extract_keywords(s)
            if not kws:
                # 第 2 层：回退用**细分项整体**做长短语匹配。
                # 实例：细分项「施工进度计划及保障措施」的词全被泛词表
                # （施工/进度/计划/保障/措施）过滤，但把整串当关键词去正文里找
                # 是安全的 —— 长短语整体匹配不存在泛词假阳性问题。
                core = _strip_score_meta(s).strip(_CLEAN_EDGE)
                if len(core) >= 4:
                    kws = [core]
            if not kws:
                # 第 3 层：确实无法判定。**不能当作「未响应」** ——
                # 那会凭空拉低覆盖率，误导用户去补已经写好的内容。
                n_unknown += 1
                unknown_subs.append(s)
                continue
            # T4-1：改用语义单元命中（原样 / 倒序 / 单元共现 / 同义兜底），
            # 仍保留「命中 ≥50% 关键词」的门槛 —— 只换判据，不放宽比例。
            detail = {k: keyword_hit(k, body) for k in kws}
            hits = [k for k, (ok, _how) in detail.items() if ok]
            if len(hits) / len(kws) >= 0.5:
                n_hit += 1
            # 命中来源留痕：用于审计「这分是靠复用用词拿的，还是靠同义兜底补的」
            hit_sources.append({
                'sub': s, 'kws': kws,
                'hit': {k: detail[k][1] for k in hits},
                'miss': [k for k in kws if k not in hits],
            })
        n_subs = len(subs) - n_unknown
        if n_subs <= 0:
            # 该评分项完全无法判定：记录但不计入加权（避免用噪声污染总分）
            per_item.append({
                'name': name, 'score': score, 'n_sub': 0, 'n_hit': 0,
                'got': 0.0, 'matched_chapters': matched_titles,
                'unmatched': not matched_titles, 'undecidable': True,
                'unknown_subs': unknown_subs, 'hit_sources': hit_sources,
            })
            continue
        total_sub += n_subs
        hit_sub += n_hit
        got = score * n_hit / n_subs
        weighted_got += got
        weighted_full += score
        per_item.append({
            'name': name, 'score': score, 'n_sub': n_subs, 'n_hit': n_hit,
            'got': round(got, 2),
            # PDCA-C3：匹配到的章节标题显式暴露。未匹配时为空列表 ——
            # 「静默给 0 分」比报错更危险（用户会以为标书完全没响应）。
            'matched_chapters': matched_titles,
            'unmatched': not matched_titles,
            'undecidable': False,
            'unknown_subs': unknown_subs,
            'hit_sources': hit_sources,
        })

    unmatched_items = [r['name'] for r in per_item if r['unmatched']]
    undecidable_items = [r['name'] for r in per_item if r.get('undecidable')]
    # T4-1：命中来源分布 —— 「同义兜底」占比高说明内容在但用词与招标文件不一致，
    # 应当去改写法（T4-2），而不是继续放宽尺子。
    src = Counter()
    for r in per_item:
        for h in r.get('hit_sources') or []:
            src.update(h.get('hit', {}).values())
    return {
        'sub_rate': round(100.0 * hit_sub / total_sub, 2) if total_sub else 0.0,
        'score': round(weighted_got, 2),
        'score_full': round(weighted_full, 2),
        'score_pct': round(100.0 * weighted_got / weighted_full, 2) if weighted_full else 0.0,
        'n_sub': total_sub,
        'n_hit': hit_sub,
        'n_unmatched_items': len(unmatched_items),
        'unmatched_items': unmatched_items,
        'n_undecidable_items': len(undecidable_items),
        'undecidable_items': undecidable_items,
        'hit_sources': dict(src),
        'per_item': per_item,
    }


def _load_parse_result(tender_file: str, bid_type: str) -> dict:
    ROOT = Path(__file__).resolve().parents[1]
    for d in (str(ROOT), str(ROOT / 'scripts')):
        if d not in sys.path:
            sys.path.insert(0, d)
    import _package_shim  # noqa: F401
    from bid_core.parser import parse_tender
    from bid_clean import clean_parse_result
    _require_file(tender_file, '招标文件')
    pr = parse_tender(tender_file, bid_type=bid_type)
    if pr.get('_error'):
        raise FileNotFoundError(f'招标文件解析失败: {pr["_error"]}')
    pr = clean_parse_result(pr)
    if not (pr.get('score_items') or []):
        raise ValueError(f'招标文件未提取到评分项（扫描件 PDF 需先 OCR）: {tender_file}')
    return pr


def main() -> int:
    ap = argparse.ArgumentParser(description='评分细分项覆盖率度量')
    ap.add_argument('tender_file', help='招标文件 .docx/.pdf')
    ap.add_argument('bid_doc', help='标书 .docx')
    ap.add_argument('--bid-type', default='construction')
    ap.add_argument('--json', action='store_true', help='输出 JSON')
    args = ap.parse_args()

    try:
        pr = _load_parse_result(args.tender_file, args.bid_type)
        _require_file(args.bid_doc, '标书文件')
        result = score_document(pr, args.bid_doc)
    except (FileNotFoundError, ValueError) as e:
        print(f'[错误] {e}', file=sys.stderr)
        return 2

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0

    print('=' * 60)
    print('评分细分项覆盖率度量')
    print('=' * 60)
    for r in result['per_item']:
        flag = 'OK ' if r['n_hit'] == r['n_sub'] else ('部分' if r['n_hit'] else 'MISS')
        print('  %-4s %d/%d  %-28s %.2f/%.1f' % (
            flag, r['n_hit'], r['n_sub'], r['name'][:28], r['got'], r['score']))
    print('-' * 60)
    print('细分项响应率 : %d/%d = %.1f%%' % (result['n_hit'], result['n_sub'], result['sub_rate']))
    print('折算预估得分 : %.2f / %.1f  (%.1f%%)' % (
        result['score'], result['score_full'], result['score_pct']))
    print('-' * 60)
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
