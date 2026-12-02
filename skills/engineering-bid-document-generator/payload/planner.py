#!/usr/bin/env python3
"""
章节规划器 v2.2
基于招标文件解析结果，规划章节结构+页数分配
v2.2: 数据从 data/chapter_config.json 加载（P1-3 统一数据源重构）
v2.1: 增强评分项权重页数分配、服务类/施工类自动识别、页数分配算法优化
"""
import json
import re

from bid_core.data_loader import DataLoader

# ══════════════════════════════════════════════════════════════════
# 章节配置数据 — 从 data/chapter_config.json 加载（v2.2 重构）
# 原 DEFAULT_CHAPTERS / SERVICE_CHAPTERS / CHAPTER_KEYWORD_MAP /
# DIVISION_TEMPLATES 硬编码于本文件 L10-75，现已迁移至外部 JSON。
# ══════════════════════════════════════════════════════════════════

_chapter_config = DataLoader().load_chapter_config()

DEFAULT_CHAPTERS: list = _chapter_config.get('construction_chapters', [])
SERVICE_CHAPTERS: list = _chapter_config.get('service_chapters', [])
CHAPTER_KEYWORD_MAP: dict = _chapter_config.get('keyword_map', {})
DIVISION_TEMPLATES: dict = _chapter_config.get('division_templates', {})

# 服务类/施工类识别关键词
_SERVICE_KEYWORDS: list = _chapter_config.get('service_keywords', [
    '服务', '清洗', '消毒', '维护', '巡查', '保洁', '物业管理', '养护',
    '二次供水', '供水设施', '设施管理', '运营管理', '运维',
])
_CONSTRUCTION_KEYWORDS: list = _chapter_config.get('construction_keywords', [
    '施工', '装饰', '装修', '安装', '改造', '新建', '土建',
    '市政', '道路', '管网', '结构', '防水', '涂装',
])


def _match_template_min_pages(item_name, chapter_template):
    """通过关键词匹配找到模板中的min_pages"""
    best_match = None
    best_score = 0
    item_lower = item_name.lower()
    
    for tmpl in chapter_template:
        tmpl_title = tmpl['title']
        # 精确子串匹配
        if tmpl_title[:4] in item_lower or item_lower[:4] in tmpl_title:
            score = 10
            if score > best_score:
                best_score = score
                best_match = tmpl
            continue
        # 关键词匹配
        for key, keywords in CHAPTER_KEYWORD_MAP.items():
            if key in tmpl_title:
                for kw in keywords:
                    if kw in item_lower:
                        score = len(kw)  # 匹配越长关键词得分越高
                        if score > best_score:
                            best_score = score
                            best_match = tmpl
                        break
    
    if best_match:
        return best_match.get('min_pages', 8)
    return 8


def _filter_valid_score_items(items):
    """ADR-007: 只保留真正的技术评分项，剔除日期/勾选项/评标散文/超短碎片。

    返回过滤后的评分项列表（保留原字典结构，供路由与权重计算复用）。
    """
    valid = []
    for it in items or []:
        name = (it.get('name') or it.get('title') or '').strip()
        if not name:
            continue
        # 必须有数值分值（真正的评分项才有）；允许 weight 充当分值
        score = it.get('score')
        if not isinstance(score, (int, float)) or score <= 0:
            score = it.get('weight')
        if not isinstance(score, (int, float)) or score <= 0:
            continue
        # 剔除超短碎片（<3 字基本是噪声，如 "1."、"日 17时"）
        if len(name) < 3:
            continue
        # 剔除纯日期片段（含 年月日）
        if re.search(r'\d{1,4}\s*年|\d{1,2}\s*月|\d{1,2}\s*日', name):
            continue
        # 剔除勾选项（☑/□/√）
        if '☑' in name or '□' in name or '√' in name:
            continue
        valid.append(it)
    return valid


# 评分项名后缀计分标注（如「（4分）」「（2.5分）」），成章时剥离，避免标题带分
_SCORE_SUFFIX_RE = re.compile(r'\s*[（(]\s*\d+(?:\.\d+)?\s*分\s*[）)]\s*$')

# 评分项名归一化：去行首序号（1. / 1、）与末尾「得分」，供名称跨源匹配
_NORM_LEAD_NUM = re.compile(r'^\s*\d+(?:\.\d+)*[.、．)）:：]\s*')
_NORM_TRAIL_SCORE = re.compile(r'得分\s*$')


def _norm_score_name(name: str) -> str:
    """归一化评分项名：去「（N分）」后缀、行首序号、末尾「得分」，仅用于名称匹配。"""
    n = (name or '').strip()
    n = _SCORE_SUFFIX_RE.sub('', n)
    n = _NORM_LEAD_NUM.sub('', n)
    n = _NORM_TRAIL_SCORE.sub('', n)
    return n.strip('（）()、，,。；;：: \t')


def _enrich_chapter_score_items(chapters, parse_result):
    """改动点1：把 parse_result.score_items 的细分项 description 并入各章 score_items。

    背景：技术评审表抽到的 technical_chapters 只带 name（无 description），而
    parse_result.score_items 里同名项带完整「包含但不限于：1、…2、…」评分细分项清单。
    该细分项清单是 LLM prompt 差异化的关键素材——按归一化名称匹配，把 description
    （及缺省分值）补进 chapter['score_items']，供 LLM 注入本章专属细分项，
    一举降重复（prompt 区分度提升）与提覆盖（细分项关键词进入正文）。
    """
    global_items = (parse_result or {}).get('score_items') or []
    if not global_items:
        return chapters
    by_name = {}
    for it in global_items:
        n = _norm_score_name(it.get('name') or it.get('title') or '')
        if n:
            by_name[n] = it
    for ch in chapters:
        for it in (ch.get('score_items') or []):
            if (it.get('description') or '').strip():
                continue
            n = _norm_score_name(it.get('name') or it.get('title') or '')
            src = by_name.get(n)
            if not src:
                continue
            if (src.get('description') or '').strip():
                it['description'] = src['description']
            if it.get('score') in (None, 0) and src.get('score'):
                it['score'] = src['score']
    return chapters


def _clean_chapter_title(name):
    """ADR-009：把评分项名清洗为纯章名（去掉「（N分）」后缀与首尾空白）。"""
    name = (name or '').strip()
    name = _SCORE_SUFFIX_RE.sub('', name).strip()
    return name


# ══════════════════════════════════════════════════════════════════
# 招标用词复用（v11.2）：评分项原文 → 章节标题
#
# 评委是**按原文逐条对照**打分的：评分表写「施工组织整体方案」，标书章名写
# 「施工组织总体设想」，他就得多翻几页才敢给分。实测（4 项真实评分表）：
# `compute_reuse_rate` = 0.0%，因为 planner 用的是模板通用章名。
# 这里把评分项原文接进段名生成：能对上骨架章就改用原文；对不上且限额未满
# 就补一章（不劫持原章语义）；与已有章名高度重合则合并，绝不重复建章。
# ══════════════════════════════════════════════════════════════════

#: 章名长度上限（超出按「及/与/和/、」断句取主干，最短保留 6 字）
_TENDER_TITLE_MAX = 20
#: 评分项名尾缀（成章时剥掉——章名里带「得分」既非原文也不是章名）
_TITLE_TAIL_SCORE = re.compile(r'(?:得分|分值|评分|分数|评标|考评分?)\s*$')
_TITLE_TAIL_JUNK = re.compile(r'[\s、，,。；;：:·]+$')
#: 「章名高度重合」判定的 Dice 阈值
_TITLE_MERGE_DICE = 0.6


def tender_title_from_item(name, max_len=_TENDER_TITLE_MAX):
    """评分项原文 → 章节标题：去序号/「（N分）」/「得分」尾缀，并限长。

    >>> tender_title_from_item('1. 施工组织整体方案得分')
    '施工组织整体方案'
    >>> tender_title_from_item('（3）冬雨季及特殊季节施工技术措施得分（4分）')
    '冬雨季及特殊季节施工技术措施'
    """
    n = _clean_chapter_title(name)
    n = _NORM_LEAD_NUM.sub('', n)
    n = re.sub(r'^[（(]\s*\d+\s*[）)]\s*', '', n)
    n = _TITLE_TAIL_SCORE.sub('', n.strip())
    n = _TITLE_TAIL_JUNK.sub('', n.strip())
    if len(n) > max_len:
        cut = None
        for i, ch in enumerate(n[:max_len + 1]):
            if ch in '及与和、' and 6 <= i <= max_len:
                cut = i                    # 取断句点里最靠后的一个（留最长主干）
        n = n[:cut] if cut else n[:max_len]
    return n.strip(' 　、，,。；;：:')


def _dice(a, b):
    """两串的二元组 Dice 系数（0~1），用于「这章讲的是不是这个评分项」。"""
    if len(a) < 2 or len(b) < 2:
        return 0.0
    ga = {a[i:i + 2] for i in range(len(a) - 1)}
    gb = {b[i:i + 2] for i in range(len(b) - 1)}
    return 2 * len(ga & gb) / (len(ga) + len(gb))


#: 章名尾缀（派生关键词时剥掉，避免「措施」「方案」这类泛词充当归属证据）
_KW_TAIL = re.compile(r'(?:措施|方案|计划|管理|工作|体系|制度|要求|分析|得分)\s*$')
#: 泛词：几乎所有技术标章名都含，不能当作「这章讲的就是这个评分项」的证据
#: （否则「施工组织整体方案」会被 施工+方案 两个泛词拖去「主要分部分项工程施工方案」）
_GENERIC_KW = frozenset({
    '施工', '方案', '技术', '实施', '工作', '管理', '计划', '要求',
    '工程', '措施', '项目', '分析', '组织', '设计', '内容', '情况',
})


def _chapter_keywords(title):
    """章名 → 归属关键词：骨架章用 ADR-007 的路由表，其它章用章名断句词根。"""
    kws = list(_CHAPTER_ROUTE_KEYWORDS.get(title, []))
    core = _clean_chapter_title(title)
    for seg in re.split(r'[及与和、]', core):
        seg = _KW_TAIL.sub('', seg.strip())
        if len(seg) >= 2 and seg not in kws:
            kws.append(seg)
    return [k for k in kws if len(k) >= 2 and k not in _GENERIC_KW]


def _item_chapter_evidence(item_name, chapter_title):
    """(命中关键词数, 最长命中词长, Dice) —— 评分项与该章的归属证据。"""
    hits = [k for k in _chapter_keywords(chapter_title) if k in item_name]
    return (len(hits), max((len(k) for k in hits), default=0),
            _dice(item_name, _clean_chapter_title(chapter_title)))


def _same_chapter_index(title, chapters):
    """title 与已有章名「高度重合」的章序号；不重合返回 None（用于合并而非新建）。"""
    for idx, ch in enumerate(chapters):
        t = tender_title_from_item(ch.get('title', ''))
        if not t:
            continue
        if t == title:
            return idx
        short, long_ = sorted((len(title), len(t)))
        if short >= 4 and (title in t or t in title) and short / long_ >= 0.7:
            return idx
        if _dice(title, t) >= _TITLE_MERGE_DICE:
            return idx
    return None


def _apply_tender_terms(chapters, parse_result):
    """把评分项原文写进章节标题（就地修改 chapters），返回改动台账。

    - 命中骨架章 → 章名改用原文，原章名存 ``template_title``（保留语义、供路由）
    - 与已有章名重合 → 合并进该章 ``score_items``（不重复建章）
    - 都对不上且新增配额未满 → 补一章（限额 = 现有章数 // 3，至少 1）
    """
    meta = {'renamed': [], 'created': [], 'merged': [], 'unmapped': []}
    items = _filter_valid_score_items((parse_result or {}).get('score_items') or [])
    if not chapters or not items:
        return meta

    items.sort(key=lambda it: float(it.get('score') or 0), reverse=True)
    new_budget = max(1, len(chapters) // 3)
    created = []

    for it in items:
        raw = it.get('name') or it.get('title') or ''
        title = tender_title_from_item(raw)
        if len(title) < 4:                  # 太短 → 不是可成章的评分项（噪声）
            meta['unmapped'].append(raw)
            continue

        idx = _same_chapter_index(title, chapters)
        if idx is not None:                 # ① 高度重合 → 合并
            ch = chapters[idx]
            names = [x.get('name') for x in (ch.get('score_items') or [])]
            if raw not in names:
                ch.setdefault('score_items', []).append(it)
            ch.setdefault('承接评分项', []).append(raw)
            if not ch.get('score_weight'):
                ch['score_weight'] = float(it.get('score') or 0)
            meta['merged'].append({'item': raw, 'chapter': ch['title']})
            continue

        best_idx, best_ev = None, (0, 0, 0.0)
        for ci, ch in enumerate(chapters):
            ev = _item_chapter_evidence(title, ch['title'])
            if ev > best_ev:
                best_idx, best_ev = ci, ev
        n_hits, max_len_, dice = best_ev
        strong = (n_hits >= 2 or max_len_ >= 4 or dice >= 0.45)

        if best_idx is not None and strong:     # ② 归属骨架章 → 改用原文当章名
            ch = chapters[best_idx]
            old = ch['title']
            ch['template_title'] = old
            ch['title'] = title
            ch['title_source'] = '评分项原文'
            ch['score_weight'] = float(it.get('score') or 0) or ch.get('score_weight', 0)
            ch.setdefault('score_items', []).append(it)
            ch.setdefault('承接评分项', []).append(raw)
            meta['renamed'].append({'from': old, 'to': title})
            continue

        if new_budget > 0:                      # ③ 补章（不劫持原章语义）
            new_budget -= 1
            ch = {
                'title': title,
                'template_title': None,
                'score_weight': float(it.get('score') or 0),
                'page_ratio': 0.0,
                'min_pages': 3,
                'score_items': [it],
                'source': '评分项补章',
                'category': '技术',
                'title_source': '评分项原文',
                '承接评分项': [raw],
            }
            chapters.append(ch)
            created.append(ch)
            meta['created'].append(title)
            continue

        meta['unmapped'].append(raw)            # ④ 配额用尽：如实记未接上

    # 新章按「现有章均值」取初始页占比，再整体归一（不改变原章的相对权重）
    if created and chapters:
        avg = sum(ch.get('page_ratio', 0) for ch in chapters) / max(1, len(chapters))
        for ch in created:
            ch['page_ratio'] = avg
        total_ratio = sum(ch.get('page_ratio', 0) for ch in chapters)
        if total_ratio > 0:
            for ch in chapters:
                ch['page_ratio'] = ch['page_ratio'] / total_ratio
    return meta


# 骨架章 → 归属关键词（ADR-007：把评分项路由到唯一正确技术章）
_CHAPTER_ROUTE_KEYWORDS = {
    '工程概况及施工部署': ['概况', '部署', '总体', '综述', '项目概况'],
    '施工总进度计划及保障措施': ['进度', '工期', '节点', '计划', 'timeline', '总进度', '进度计划', '总进度计划'],
    '施工总平面布置': ['平面', '布置', '场布', '临设', '总平', '总平面布置'],
    '主要分部分项工程施工方案': ['施工', '方案', '分部分项', '工艺', '工序', '技术', '实施', '施工方案', '分部分项工程'],
    '质量保证措施和创优计划': ['质量', '创优', '验收', '合格', '标准', '质保'],
    '安全生产保证措施': ['安全', '防护', '事故', '隐患', '消防', '安全生产'],
    '文明施工与环境保护措施': ['文明', '环保', '节能', '绿色', '环境', '扬尘', '围挡'],
    '季节性施工保障措施': ['季节', '雨季', '冬', '夏', '高温', '防汛', '季节性'],
    '应急预案与救援措施': ['应急', '预案', '救援', '演练', '抢险'],
    '劳动力及材料供应计划': ['劳动力', '材料', '供应', '资源', '物资'],
    '施工机械设备配置': ['设备', '机械', '机具', '装备', '仪器', '施工机械', '机械设备', '施工设备'],
    '项目管理班子配备': ['项目机构', '管理班子', '人员', '项目经理', '班子', '机构'],
    '成品保护及工程保修': ['成品保护', '保修', '维保', '养护'],
    # 服务类
    '项目理解与服务方案': ['理解', '服务', '需求', '认识'],
    '服务团队及人员配置': ['团队', '人员', '配置', ' staffing'],
    '服务流程与标准': ['流程', '标准', '规范', '规程'],
    '质量控制与保障措施': ['质量', '控制', '保障'],
    '应急响应机制': ['应急', '响应'],
    '安全与保密管理': ['安全', '保密'],
    '保密与合规管理': ['保密', '合规', '法规'],
}


def _route_score_item_to_chapter(name, chapter_template):
    """ADR-007: 把评分项名路由到唯一骨架章；无匹配返回 None（不建章）。

    命中关键词越长越优先，避免泛词误匹配到多个章。
    """
    if not name:
        return None
    best, best_kw = None, 0
    for ch in chapter_template:
        kws = _CHAPTER_ROUTE_KEYWORDS.get(ch['title'], [])
        for kw in kws:
            if kw in name and len(kw) > best_kw:
                best, best_kw = ch['title'], len(kw)
                break
    return best


def _table_pages_for_target(target_pages) -> int:
    """附表 + 固定附录的预留页数（**随目标变化**，不是恒定的 20）。

    ## 为什么不能写死 20，也不能按固定比例

    这一块由两部分组成，性质完全不同：

    | 成分 | 行为 | 依据 |
    |---|---|---|
    | 固定附录（管理机构/设备材料/总平面/横道图/工艺/偏离表/声明） | **恒为 12 页**，每节另起一页 | `generator._FIXED_APPENDIX_PAGES`，Word COM 实测 60/150/200 三档**都是 12** |
    | 核心附表 2.x | 行数随目标裁剪 → 页数随目标缓增（60 档 4 张 ≈4 页，200 档以上 9 张 ≈8 页） | `generator._scale_tables_to_target` + `_estimate_tables_pages` |

    所以：
    - 写死 20 → 60 档多扣 4 页（正文少写 4 页）、300 档少扣 0 页；
    - **按固定比例**（如 target×0.33）→ 200 档要扣 66 页，而实际只占 20 页，
      正文预算被砍掉 46 页 → 200 档直接掉到 150 页，比原病灶更糟。
      恒定项（12 页附录）本来就不该按比例缩放。

    取「12 + 附表缓增（4→8）」：60→17、100→18、200→20、300→20，与实测吻合。
    """
    try:
        t = max(0, int(target_pages or 0))
    except (TypeError, ValueError):
        t = 0
    if t <= 0:
        return 20
    # 附表页数：40 页以下 4 页，随目标缓增，160 页以上封顶 8 页（大目标裁到 9 张表）
    ratio = min(1.0, max(0.0, (t - 40) / 160.0))
    return 12 + int(round(4 + 4 * ratio))


def plan_chapters(parse_result=None, user_chapters=None, target_pages=300,
                  project_info=None, work_type=None, aggregate_score_items=True):
    """
    规划章节结构和页数分配 v2.1
    
    v2.1 changes:
    - 评分项高分项分配更多页数（加权分配）
    - 关键词匹配逻辑修复（不再逐字符遍历）
    - 服务类/施工类关键词更全面
    - 页数分配算法优化：高分项获得额外页数奖励
    """
    chapters = []
    source = 'default'
    
    # 判断标书类型
    bid_type = 'construction'
    if parse_result and parse_result.get('bid_type'):
        bid_type = parse_result['bid_type']
    elif project_info and project_info.get('bid_type'):
        bid_type = project_info['bid_type']
    else:
        # 通过工程内容关键词自动识别
        content = ''
        if project_info:
            content = (project_info.get('work_content', '') or '') + (project_info.get('work_type', '') or '')
        # 服务类关键词（v2.1扩展）
        SERVICE_KEYWORDS = _SERVICE_KEYWORDS
        # 施工类关键词
        CONSTRUCTION_KEYWORDS = _CONSTRUCTION_KEYWORDS
        service_score = sum(1 for kw in SERVICE_KEYWORDS if kw in content)
        construction_score = sum(1 for kw in CONSTRUCTION_KEYWORDS if kw in content)
        if service_score > construction_score:
            bid_type = 'service'
    
    # 选择章节模板
    if bid_type == 'service':
        chapter_template = SERVICE_CHAPTERS
    else:
        chapter_template = DEFAULT_CHAPTERS
    
    # 优先级1：技术评审表抽取的技术标一级章（ADR-009 修复：最可靠来源）
    #   招标文件「技术评审」评分表直接列出技术标应包含的章节
    #   （如「施工总进度计划及保障措施」），比泛化的 score_items
    #   （常混入形式/响应性/报价条款）更准确，且章名严格来自招标文件。
    tech_chapters = (parse_result or {}).get('technical_chapters') or []
    user_chapters = user_chapters or []

    # 优先级1：用户显式指定章节（最高优先，覆盖一切自动抽取——
    #   用户明确知道要哪些章，例如直接给出招标文件技术评审表的 13 个评分项）。
    if user_chapters:
        n = len(user_chapters)
        for ch in user_chapters:
            min_p = _match_template_min_pages(ch, chapter_template)
            chapters.append({
                'title': ch,
                'score_weight': 0,
                'page_ratio': 1.0 / n,
                'min_pages': min_p,
                'source': '用户指定',
            })
        source = '用户指定'

    # 优先级2：技术评审表抽取（ADR-009 修复：最可靠来源，章名严格来自招标文件）。
    #   要求 ≥5 项才采用——若仅抽到 1~4 项视为抽取不完整，降级到评分项/模板，
    #   避免残章劫持整份规划（此前武汉三镇中心抽取异常时只抽到 1 项即触发）。
    elif len(tech_chapters) >= 5:
        seen = set()
        n = len(tech_chapters)
        for it in tech_chapters:
            raw = it.get('name') or ''
            title = _clean_chapter_title(raw)
            if not title or title in seen:
                continue
            seen.add(title)
            chapters.append({
                'title': title,
                'score_weight': 0,
                'page_ratio': 1.0 / n,
                'min_pages': 3,
                'score_items': [it],
                'source': '技术评审表',
                'category': '技术',
            })
        source = '技术评审表'

    # 优先级3：解析到的评分项 → 直接作为技术章节（ADR-009：章节名严格来自招标文件）
    elif parse_result and parse_result.get('score_items') and aggregate_score_items:
        score_items = _filter_valid_score_items(parse_result['score_items'])
        if score_items:
            total_score = sum(it.get('score', 0) for it in score_items) or 1
            seen = set()
            for it in score_items:
                raw = it.get('name') or it.get('title') or ''
                title = _clean_chapter_title(raw)
                if not title or title in seen:
                    continue
                seen.add(title)
                w = it.get('score', 0) or 0
                ratio = (w / total_score) if w > 0 else (1.0 / len(score_items))
                chapters.append({
                    'title': title,
                    'score_weight': w,
                    'page_ratio': ratio,
                    'min_pages': 3,
                    'score_items': [it],
                    'source': '评分项驱动',
                    'category': '技术',
                })
            source = '评分项驱动'

    # 优先级4：默认章节模板
    else:
        total_weight = sum(ch['weight'] for ch in chapter_template)
        for ch in chapter_template:
            chapters.append({
                'title': ch['title'],
                'score_weight': 0,
                'page_ratio': ch['weight'] / total_weight,
                'min_pages': ch.get('min_pages', 8),
                'source': '服务类模板' if bid_type == 'service' else '默认模板',
                'bid_type': bid_type,
            })
    
    # 招标用词复用：章节标题优先采用评分项原文（评委按原文对照，换个说法就等于没写）。
    # 必须在页数分配之前 —— 改名的章要带着新标题去分页，补的章要有页占比。
    tender_terms = _apply_tender_terms(chapters, parse_result)

    # 页数分配（v2.1增强）
    table_pages = _table_pages_for_target(target_pages)   # 附表+固定附录预留（随目标变化，见函数说明）
    min_pages_scaled = False
    if target_pages > 0:
        budget = max(0, target_pages - table_pages)
        # ── v11.4：保底必须**跟随目标线性**，不能反过来改写预算 ─────────────
        #
        # 旧写法 `content_pages = max(target - table_pages, Σ min_pages)`：
        # 模板里 16 章的 `min_pages` 加起来 ≈128，于是**任何小目标都被抬到 128+20=148 页规划量**——
        # 用户要 60 页，规划却是 148 页（+147%），预算与目标彻底脱钩。
        # 实测连锁反应（60 档）：规划按 ~148 页铺开，正文填充预算按 60 页给，两者互相打架，
        # 首轮只落 53 页；外层迭代把目标抬到 100 才"配得上"这份规划，出 99 页，
        # 再被后续 Stage 压回 78 —— 78 页就是这么来的（**不是**填充写多了）。
        #
        # 现在：预算 < 模板保底时，**按比例压缩保底**（每章至少 1 页），
        # 让 content_pages 严格等于 `目标 − 附表`，规划量与目标一一对应。
        # 大目标（≥148 页）走不到这个分支，行为零变化。
        need = sum(int(ch.get('min_pages') or 1) for ch in chapters)
        if need > budget and chapters:
            scale = budget / float(need) if need else 0.0
            for ch in chapters:
                ch['min_pages'] = max(1, int(round(int(ch.get('min_pages') or 1) * scale)))
            min_pages_scaled = True
        content_pages = max(0, budget)
        
        # v2.1: 高分项获得额外页数奖励
        # 计算权重增强：高分项的page_ratio乘以增强系数
        if any(ch.get('score_weight', 0) > 0 for ch in chapters):
            max_score = max(ch.get('score_weight', 0) for ch in chapters)
            if max_score > 0:
                enhanced_ratios = []
                for ch in chapters:
                    base_ratio = ch['page_ratio']
                    score = ch.get('score_weight', 0)
                    # 高分项增强：得分/最高分 * 增强因子(1.0)，最高可达2.0x
                    enhancement = 1.0 + (score / max_score) * 1.0
                    enhanced_ratios.append(base_ratio * enhancement)
                
                # 归一化
                total_enhanced = sum(enhanced_ratios)
                if total_enhanced > 0:
                    for i, ch in enumerate(chapters):
                        ch['page_ratio'] = enhanced_ratios[i] / total_enhanced
        
        # 按增强后的权重分配页数
        for ch in chapters:
            ch['target_pages'] = max(ch['min_pages'], round(content_pages * ch['page_ratio']))
        
        # 修正舍入误差（每章页数不得低于 min_pages，防止把某章压到 0）
        allocated = sum(ch['target_pages'] for ch in chapters)
        diff = content_pages - allocated
        if diff != 0 and chapters:
            # 按当前页数降序调整，仅在高于 min_pages 时减，避免首章被清零
            order = sorted(chapters, key=lambda x: x['target_pages'], reverse=True)
            idx = 0
            guard = len(order) * 20
            while diff != 0 and idx <= guard:
                ch = order[idx % len(order)]
                if diff > 0:
                    ch['target_pages'] += 1
                    diff -= 1
                elif ch['target_pages'] > ch['min_pages']:
                    ch['target_pages'] -= 1
                    diff += 1
                # 该章已到下限且需减：跳过（宁可整体略超 content_pages，不把章压空）
                idx += 1

        # ── v11.4：整体**超预算**时，允许压到 min_pages 以下（但 ≥1 页）────────
        # 上面的循环只在 `> min_pages` 时减，于是"保底比均额大"的章会把总量顶高：
        # 实测 60 档规划 Σ=47（content_pages=44）→ 规划总量 63 ≠ 目标 60。
        # 小目标的 min_pages 本来就是按比例压出来的（见上方 min_pages_scaled），
        # 它不是模板的硬约束，所以超预算时可以继续往下压到 1 页 ——
        # 宁可每章 3 页，也不许规划量比用户要的页数多 5%。
        if min_pages_scaled and chapters:
            excess = sum(ch['target_pages'] for ch in chapters) - content_pages
            while excess > 0:
                cand = max((c for c in chapters if c['target_pages'] > 1),
                           key=lambda c: c['target_pages'], default=None)
                if cand is None:
                    break
                cand['target_pages'] -= 1
                excess -= 1
    else:
        for ch in chapters:
            ch['target_pages'] = 0
    
    # 匹配专项方案
    divisions = _match_divisions(project_info, work_type)
    
    total_pages = sum(ch['target_pages'] for ch in chapters) + table_pages
    
    # 计算detail_level
    detail_level = 2
    if target_pages >= 200:
        detail_level = 3
    elif target_pages > 0 and target_pages <= 50:
        detail_level = 1

    # 改动点1：把评分项细分项 description 并入各章 score_items（LLM prompt 差异化素材）
    _enrich_chapter_score_items(chapters, parse_result)

    return {
        'chapters': chapters,
        'total_chapters': len(chapters),
        'total_pages': total_pages if target_pages > 0 else 0,
        'divisions': divisions,
        'source': source,
        'detail_level': detail_level,
        'bid_type': bid_type,
        'tender_terms': tender_terms,
        # 预算口径留痕（报告/测试可核对"规划量到底按多少页铺的"）
        'table_pages': table_pages,
        'content_pages': content_pages if target_pages > 0 else 0,
        'min_pages_scaled': min_pages_scaled,
    }


def _match_divisions(project_info, work_type):
    """匹配工程类型的分项工程模板"""
    if not work_type and project_info:
        work_content = project_info.get('work_content', '') or project_info.get('work_type', '')
        if not work_content:
            work_content = '装饰装修'
    else:
        work_content = work_type or '装饰装修'
    
    divisions = []
    for key, templates in DIVISION_TEMPLATES.items():
        if key in work_content:
            divisions = templates
            break
    
    if not divisions:
        for key, templates in DIVISION_TEMPLATES.items():
            for t in templates:
                if t[:2] in work_content:
                    divisions = templates
                    break
            if divisions:
                break
    
    if not divisions:
        divisions = DIVISION_TEMPLATES['装饰装修']
    
    return divisions


if __name__ == '__main__':
    # 测试1：200页施工类
    r1 = plan_chapters(target_pages=200)
    print(f"测试1 200页施工类：{r1['total_chapters']}章，{r1['total_pages']}页，detail={r1['detail_level']}")
    for ch in r1['chapters']:
        print(f"  {ch['title']}：{ch['target_pages']}页（保底{ch['min_pages']}页）")
    
    # 测试2：评分项驱动（服务类）
    parse_result = {
        'score_items': [
            {'title': '安全生产', 'score': 10},
            {'title': '环境污染', 'score': 7.5},
            {'title': '项目质量', 'score': 7.5},
            {'title': '主要实施方案', 'score': 6},
            {'title': '劳动力', 'score': 6},
            {'title': '机械设备', 'score': 6},
            {'title': '文明施工', 'score': 6},
            {'title': '重难点', 'score': 6},
            {'title': '工程工期', 'score': 5},
        ],
        'bid_type': 'service',
    }
    r2 = plan_chapters(parse_result=parse_result, target_pages=250)
    print(f"\n测试2 250页服务类(评分项)：{r2['total_chapters']}章，{r2['total_pages']}页，detail={r2['detail_level']}")
    for ch in r2['chapters']:
        print(f"  {ch['title']}：{ch['target_pages']}页（评分{ch['score_weight']}分）")
    
    # 测试3：服务类自动识别
    r3 = plan_chapters(target_pages=200, project_info={'work_content': '二次供水设施清洗消毒维护服务'})
    print(f"\n测试3 200页服务类(自动识别)：{r3['total_chapters']}章，type={r3['bid_type']}")
    for ch in r3['chapters']:
        print(f"  {ch['title']}：{ch['target_pages']}页")
