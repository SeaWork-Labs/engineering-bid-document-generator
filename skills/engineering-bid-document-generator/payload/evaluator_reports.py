# -*- coding: utf-8 -*-
"""评标专家视角的「报告渲染层」（从 `evaluator_check.py` 拆出，P2-2 增量第二刀）。

## 为什么单独成模块

这 180 行原本是 `evaluator_check.py`（1650 行）中段的一块连续代码，只做一件事：
**把已经算好的检查结果渲染成人能看的报告**（模拟评审得分表、原创度自检、竞争力维度
覆盖自检）。它们不读 `self.parse_result`、不读 `self.doc_info`、不碰 `self.paragraphs`，
输入只有 dict / list，输出只有 dict / str —— 是整份文件里耦合最低的一段，
所以单独成层最安全。

拆出后 `evaluator_check.py` 只管「算」，这里只管「排版」。

## 调用路径不变

`EvaluatorCheck._COMPETE_DIMS` / `_build_mock_review` / `_render_mock_review_markdown` /
`_render_originality_markdown` / `_scan_compete_coverage` / `_render_compete_markdown`
在 `evaluator_check.py` 里以别名形式指回本模块，外部调用方一行都不用改。
"""
from typing import Dict, List

# ── 技术标竞争力维度（v7.28）─────────────────────────────────
# 扫描正文，报告本标书已落地的竞品对标型加分维度
# （v7.16~v7.27 逐轮对比 WPS/喜鹊/钛投标/红点智标补强）。
# 这些维度多为市面模板/竞品空白或泛写处，落地即构成相对竞品的差异化优势。
COMPETE_DIMS = [
    ('BIM深度应用', ['碰撞检查', '4D进度', '数字化交付', '管线综合'],
     '对标 WPS/钛投标"仅泛写应用BIM技术"'),
    ('绿色施工/双碳', ['碳排放', '建筑垃圾资源化', 'PM10', '四节一环保', '节能率', '节水率'],
     '对标市面"绿色施工标配话术、仅泛写节约资源"'),
    ('质量通病防治', ['通病防治', '塞缝', '空鼓率', '压实度', '附加层'],
     '对标喜鹊"质量章节内容空洞、套话占比高"'),
    ('危大工程管控', ['专家论证', '专项方案', '危大'],
     '对标竞品"仅泛写编制专项方案、不区分危大类型"'),
    ('创优奖项策划', ['创优', '鲁班', '国优', '质量奖'],
     '对标竞品"仅泛写确保合格、无奖项目标"'),
    ('智慧工地监管', ['实名制', '塔吊', '扬尘在线', 'AI摄像头'],
     '对标2026新规"智慧工地投入单列≥建安费2.1%否则扣3.8-5.2分"'),
    ('成品保护/保修', ['成品保护', '专职保护'],
     '对标许昌招标"成品保护缺项即0分"'),
    ('测量与试验检测', ['见证取样', 'CMA', '控制网', '标养试块'],
     '对标竞品空白具体做法（控制网复核/见证取样/计量检定）'),
    ('应急预案与演练', ['应急指挥中心', '专项预案', '演练', '防汛', '消防'],
     '对标竞品"网上抄一遍、98%雷同"的空预案（新华社批评"复制粘贴的防汛预案防不住风雨"）'),
    ('安全文明/CI形象', ['围挡', '七牌一图', '工完场清', '材料码放', '封闭管理'],
     '对标青岛评分表"安全文明施工描述空洞得1分"、竞品仅泛写"加强安全文明管理"'),
    ('劳务/工资保障', ['工资专用账户', '分账', '总包代发', '工资保证金', '维权信息告示牌'],
     '对标《保障农民工工资支付条例》法定刚性项、竞品仅泛写"加强劳务管理"'),
    ('季节/特殊工况', ['冬期', '雨期', '台风', '高温季节'],
     '对标竞品"保障措施千篇一律、不看气候"'),
    ('量化硬指标', ['合格率', '达成率', '100%'],
     '对标喜鹊"量化不足、泛泛而谈"'),
    ('评分项逐条响应', ['针对『', '针对「'],
     '对标 WPS/喜鹊"评分点逐条响应"核心卖点'),
]


# ── P2: 模拟评审得分表 ──────────────────────────────────────
def build_mock_review(score_prediction: Dict, suggestions: List[Dict]) -> Dict:
    """基于得分预测与改进建议，构建逐条模拟评审得分表。

    Returns:
        {
          'items': [{'score_item','full_score','predicted_score',
                     'deduction_reasons','improvement'}, ...],
          'score_prediction': ...,
          'markdown': str,
        }
    """
    # 改进建议按评分项/章节名建索引
    sug_map: Dict[str, Dict] = {}
    for s in (suggestions or []):
        key = s.get('item') or s.get('chapter') or ''
        if key:
            sug_map.setdefault(key, s)

    items: List[Dict] = []
    for d in score_prediction.get('item_details', []):
        name = d.get('item', '')
        sug = sug_map.get(name, {})
        reasons = d.get('deduction_reasons', [])
        reason_text = '；'.join(str(r.get('reason', '')) for r in reasons) if reasons else '无'
        improvement = (
            sug.get('suggestion')
            or sug.get('problem')
            or sug.get('repair_hint')
            or '无'
        )
        items.append({
            'score_item': name,
            'full_score': round(float(d.get('full_score', 0) or 0), 1),
            'predicted_score': round(float(d.get('predicted_score', 0) or 0), 1),
            'deduction_reasons': reason_text,
            'improvement': improvement,
        })

    markdown = render_mock_review_markdown(items, score_prediction)
    return {
        'items': items,
        'score_prediction': score_prediction,
        'markdown': markdown,
    }


def render_mock_review_markdown(items: List[Dict], score_prediction: Dict) -> str:
    """渲染模拟评审得分表为 Markdown。"""
    if not items:
        return '## 模拟评审得分表\n\n（无评分项可评估）'
    lines = [
        '## 模拟评审得分表',
        '',
        '| 评分项 | 满分 | 预估得分 | 扣分原因 | 改进建议 |',
        '|--------|------|----------|----------|----------|',
    ]
    for it in items:
        lines.append(
            f"| {it['score_item']} | {it['full_score']} | {it['predicted_score']} "
            f"| {it['deduction_reasons']} | {it['improvement']} |"
        )
    total_full = score_prediction.get('total_full_score', 0)
    total_pred = score_prediction.get('total_predicted_score', 0)
    pct = score_prediction.get('score_percentage', 0)
    lines.append('')
    lines.append(
        f'**综合预估得分：{round(float(total_pred), 1)} / {round(float(total_full), 1)}'
        f'（得分率 {round(float(pct), 1)}%）**'
    )
    return '\n'.join(lines)


def render_originality_markdown(o: Dict) -> str:
    """渲染文档原创度自检章节为 Markdown。"""
    if not o:
        return ''
    lines = [
        '## 文档原创度自检（v7.6 新增）',
        '',
        f'> 对标钛投标「标书查重」能力 —— 本引擎定位为「自查不雷同」：'
        f'扫描全文内部的重复 / 高度相似段落，让字面重复率可量化、可核查，'
        f'便于针对性改写以降查重合规风险。',
        '',
        f'- **原创度评分**：`{o.get("score", 0)}` / 100',
        f'- **评级**：{o.get("grade", "—")}',
        f'- **参与比较段落**：{o.get("total_paragraphs", 0)} 段',
        f'- **重复 / 高度相似段落**：{o.get("repeated_paragraphs", 0)} 段',
        f'- **相似度阈值**：{o.get("threshold", 0.82)}',
    ]
    pairs = o.get('repeated_pairs') or []
    if pairs:
        lines.append('')
        lines.append('**重复片段定位（建议改写）：**')
        for p in pairs[:10]:
            lines.append(
                f"- 第 {p['index_a']+1} 段 ≈ 第 {p['index_b']+1} 段 "
                f"（相似度 {p['similarity']}）：「{p['text_a']}…」"
            )
    else:
        lines.append('')
        lines.append('✅ 未发现明显重复段落。')
    return '\n'.join(lines)


def scan_compete_coverage(paragraphs: List[str]) -> Dict:
    """扫描正文段落，命中各竞争力维度的代表关键词，返回覆盖情况。"""
    text = '\n'.join(paragraphs or [])
    present, missing = [], []
    for name, kws, gap in COMPETE_DIMS:
        hit = any(k in text for k in kws)
        (present if hit else missing).append({'name': name, 'gap': gap})
    return {
        'present': present,
        'missing': missing,
        'coverage_rate': round(100.0 * len(present) / max(1, len(COMPETE_DIMS)), 1),
    }


def render_compete_markdown(result: Dict) -> str:
    """渲染竞争力维度覆盖自检为 Markdown。"""
    if not result:
        return ''
    lines = [
        '## 技术标竞争力维度覆盖自检（v7.28 新增）',
        '',
        f'> 逐轮对比 WPS AI / 喜鹊标书 / 钛投标 / 红点智标 等市面产品补强的差异化维度，'
        f'扫描本标书正文落地情况。覆盖越全，相对模板化竞品的加分优势越明显。',
        '',
        f'- **维度覆盖率**：`{result.get("coverage_rate", 0)}%`'
        f'（{len(result.get("present", []))}/{len(COMPETE_DIMS)}）',
        '',
        '**已落地维度（相对竞品的差异化优势）：**',
    ]
    for d in result.get('present', []):
        lines.append(f"- ✅ {d['name']} —— {d['gap']}")
    missing = result.get('missing', [])
    if missing:
        lines.append('')
        lines.append('**未检出维度（可针对性补强）：**')
        for d in missing:
            lines.append(f"- ⚠️ {d['name']} —— {d['gap']}")
    else:
        lines.append('')
        lines.append('✅ 全部竞争力维度均已落地。')
    return '\n'.join(lines)
