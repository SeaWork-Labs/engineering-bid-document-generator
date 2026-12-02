"""
原生招标文件解析器 v7.1
========================
支持 .docx（python-docx）与 .pdf（pdfplumber），启发式抽取：

    - score_items                  评分项（名称 / 分值 / 评分标准）
    - star_clauses                星号 / 红线 / 必须响应条款
    - qualification_reqs          资格审查条件（资质 / 财务 / 业绩 / 人员）
    - red_line_clauses            废标 / 无效标 / 否决条款
    - disqualify_clauses_structured  结构化废标条款（供偏离表使用）

产出与 deviation_checker 完全兼容的 parse_result 字典。
设计原则：健壮、不阻断——任何单步解析失败都降级，绝不抛异常中断上层生成。

典型用法：
    from bid_core.parser import parse_tender
    parse_result = parse_tender("招标文件.pdf")          # 或 .docx
    # 之后直接传给 generate_bid_document({"parse_result": parse_result, ...})
"""
from __future__ import annotations

import os
import re
import json
from typing import Any, Dict, List, Optional, Tuple

# ── OCR（扫描件识别）能力引用：`pipeline/ocr_stage.py` 自 2026-10-09 起随包分发 ──
# （模块历史上曾属付费版；故保留下面的 try/except 作为**纯防御性兜底**，
# 一旦模块缺失 → _ocr_pdf 为 None，parse_tender 自动退化为「判定 + 阻断」，
# **绝不抛 ImportError**（OCR 方案第 5 节的降级设计）。
# 注意：真正缺的是 OCR **依赖**（rapidocr/pypdfium2，按需安装）而非本模块，
# 且 ocr_stage 内部对其是延迟导入，故本行在任何环境下都能安全通过。
try:
    from pipeline.ocr_stage import ocr_pdf as _ocr_pdf  # type: ignore
except ImportError:  # 防御：模块缺失时降级（不该发生，包完整性由打包自检把关）
    _ocr_pdf = None  # type: ignore

# ── 正则 ─────────────────────────────────────────────────────────
_RE_SCORE_LINE = re.compile(
    r'([\u4e00-\u9fffA-Za-z0-9（）()、，,.\-\s]{2,40}?)'
    r'[\s:：]*?'
    r'(\d{1,3}(?:\.\d+)?)\s*分'
)
_RE_NUM = re.compile(r'^\d{1,3}(?:\.\d+)?$')
_RE_STAR = re.compile(r'[*★☆]|须|必须')
_RE_STAR_CONTEXT = re.compile(r'(?:.*?[*★☆]\s*.{0,40})|(?:.{0,30}(?:必须|须)\s*[\u4e00-\u9fff]{0,30}(?:提供|响应|承诺|具备|满足).{0,20})')
_RE_DISQUALIFY = re.compile(r'(废标|无效投标|无效标|取消投标资格|否决|视为不响应|按废标处理)')
# v8.7: 年份同时支持阿拉伯数字与中文数字（近3年 / 近三年 / 近十年 / 近两年），
# 修复此前仅匹配 \d+ 导致「近三年」类资格审查条件漏抽、召回率下降的问题。
_CN_NUM = r'[0-9两一二三四五六七八九十]'
_RE_QUAL = re.compile(
    r'(具备.{0,20}?(?:资质|资格)|注册资本[^。；;]{0,30}|'
    rf'近\s*{_CN_NUM}+\s*年[^。；;]{{0,30}}业绩|'
    r'不?少于\s*\d+[^。；;]{0,20}|'
    r'财务[^。；;]{0,20}(?:良好|审计|净资产|营业收入))'
)
_RE_CLAUSE_NO = re.compile(r'(\d+(?:\.\d+){0,2})[、．.条]')
# v7.3: 工程量清单 / 数量抽取（面积、体积、长度、重量、台套等）
_RE_QUANTITY = re.compile(
    r'(\d+(?:\.\d+)?)\s*'
    r'(㎡|平方米|m2|m²|m3|m³|立方米|公里|km|吨|t|项|套|台|座|延米|平方|个|平方米)'
)
# v7.3: 关键节点日期（投标截止 / 开标 / 递交截止）
_RE_DEADLINE = re.compile(
    r'(投标截止|开标|递交投标文件截止|投标截止时间|截止时间)[^。；;]{0,40}?'
    r'(\d{4})\s*[-年./]\s*(\d{1,2})\s*[-月./]\s*(\d{1,2})'
)
# v7.3: 技术参数（带比较运算符 + 数值 + 单位）
_RE_PARAM = re.compile(
    r'([一-龥A-Za-z]{1,12})?\s*'
    r'(?:≥|>=|≥|≤|<=|<|>)\s*'
    r'(\d+(?:\.\d+)?)\s*([a-zA-Zμ℃%°km/]*)[^，。；;]{0,18}'
)
# P1-3: 放宽技术参数——「数值 + 高置信中文单位」即视为关键参数（面积/栋数/工期/层数/距离），
# 不再要求比较运算符，避免「118栋」「11.16万平方米」「180日历天」这类无符号参数漏抽。
_RE_PARAM_LOOSE = re.compile(
    r'(\d+(?:\.\d+)?)\s*(万平方米|万㎡|㎡|平方米|m2|m²|栋|幢|座|日历天|层|公里)'
)
# 单位 → 参数类别标签（用于按类别去重，只保留首个高置信项）
_UNIT_LABEL = {
    '万平方米': '建筑面积', '万㎡': '建筑面积', '㎡': '建筑面积',
    '平方米': '建筑面积', 'm2': '建筑面积', 'm²': '建筑面积',
    '栋': '栋数', '幢': '栋数', '座': '栋数', '日历天': '工期',
    '层': '层数', '公里': '距离',
}
# 高度参数（「搭设高度 10 米」/「建筑高度 Xm」）——要求「高度」上下文，避免裸「米」噪声
_RE_HEIGHT = re.compile(
    r'(?:建筑高度|檐口高度|搭设高度|高度|楼高|总高)[^0-9]{0,10}(\d+(?:\.\d+)?)\s*(?:米|m)'
)
# G-1: 第三方专有单位名称（暗标泛化源）。匹配常见机关/企业后缀，
# 供暗标模式将具体单位全称泛化为「相关管理单位/建设单位」等中性词。
#
# v10.2.1 重写（2026-09-23 独立验收发现 D）：这条名单是**暗标自检的输入词表**，
# 脏名单会双向伤害——`dark_audit` 拿它扫描 → 误报「检出暗标残留」；`dark_formatter`
# 拿它替换 → 成稿正文被莫名改写。原实现 `([\u4e00-\u9fff]{2,20}?(?:…后缀))` 有三处缺陷：
#   ① 前缀无左边界、不排除标点 → `re` 取最早起点，句首标点后整段被吞；
#   ② 前缀上限 20 字 → 长中文串被截断在词中间（实测产出 23 字垃圾
#      `学教学楼维修改造工程已由某某市发展和改革委员会`，起点=11）；
#   ③ 后缀不分强弱 → 施工短语（`所有进场材料须经监理`）被当成单位名，且能在成稿里
#      **逐字命中**，造成真实暗标误报。
# 实测标准样本污染率 5/7 = 71%。改为「先认后缀、再向左回退定名」（见
# `_collect_third_party_entities` / `_third_party_name_at`）。
# ⚠️ `pipeline/pre_submit_review.py` 的 `_RE_COMPANY`（被 `dark_audit` 复用）是
# **另一处**同源贪婪缺陷，本批**未动**，单独登记为待办。
_RE_THIRD_PARTY = re.compile(
    r'(?:有限责任公司|股份有限公司|有限公司|集团公司|公司|集团|'
    r'人民政府|管理委员会|管委会|委员会|街道办事处|街道办|办事处|街道|'
    r'工程局|管理局|建设局|教育局|财政局|公安局|城管局|'
    r'设计院|研究院|勘察院|事务所|指挥部|项目部|监理|局)'
)
# 可由弱后缀续成的强后缀（`XX监理` + `有限公司` → `XX监理有限公司` 完整企业形态）
_RE_THIRD_PARTY_EXT = re.compile(r'(?:有限责任公司|股份有限公司|有限公司|公司|集团)')
# 常作普通名词/角色出现的弱后缀：须有足够长专名主干才采信
_WEAK_SUFFIXES = ('监理', '指挥部', '项目部', '办事处', '街道', '街道办', '事务所')
# 回退定名时的边界（标点/空白）——不得越过，防止跨句吞前缀
_NAME_BOUNDARY = '，。；：、,.;:!?！？（）()【】〔〕《》〈〉「」『』“”"\'` \t\r\n·—－_/\\|'
# 连接性动词/介词：主干里出现 → 说明是「动词 + 单位」的句子片段，须在其后重新起名
_NAME_CUT_MARKERS = ('已由', '须经', '由', '为', '到', '持', '从', '向', '受', '被', '给', '对')
_MAX_STEM = 20   # 单位专名主干长度上限（超出判为整句片段 → 丢弃）
_MIN_STEM = 2    # 主干最小长度（同时用于保护「华为/自由」这类名内动词字）
_MIN_NAME = 4    # 实体名最小总长（沿用旧实现的下限）
_RE_DATE = re.compile(r'(\d{4})\s*[-年./]\s*(\d{1,2})\s*[-月./]\s*(\d{1,2})')
# v9.4.1: 偏离许可识别（评标办法前附表勾选框）
_RE_DEVIATION_FORBID = re.compile(r'☑\s*不允许[\s\S]{0,60}?偏离|不允许[\s\S]{0,20}?偏离[\s\S]{0,20}?☑')
_RE_DEVIATION_ALLOW = re.compile(r'☑\s*允许[\s\S]{0,60}?偏离|允许[\s\S]{0,20}?偏离[\s\S]{0,20}?☑')
# FIX-1: 强制声明要求（招标文件明示「未提供视为未实质响应」的声明性义务，
# 如环境保护义务声明 / 施工噪音控制声明）。这类要求通常写在「发包人要求/合同
# 条款」而非废标条款正文，漏做即废标级，须单独抽取并驱动附件生成。
# 锚定强信号「未实质响应/视为未响应」，避免中间长描述导致窗口正则漏配。
_RE_MANDATORY_DECL = re.compile(
    r'(未实质响应|视为未响应|视同未响应|未响应招标|未实质响应招标文件)'
)
# 声明主题 → 附件标题映射（按关键词归类；顺序即优先级）
_DECL_TOPICS = [
    ('环境保护', ('环境保护', '环保', '环境')),
    ('施工噪音控制', ('噪音', '噪声')),
    ('施工安全', ('安全',)),
    ('质量', ('质量',)),
]
# v8.10: 形式要件抽取（签字/盖章/密封/装订/正副本/电子版/授权）
# 这些是最高频的「隐性废标」诱因，且通常不写入废标条款正文，须单独抽取。
_FORMAT_CATS = [
    ('seal', re.compile(r'(盖章|公章|鲜章|骑缝章|印章)')),
    ('signature', re.compile(r'(签字|签章|签署)')),
    ('binding', re.compile(r'(装订|胶装|线装|装订成册|合订)')),
    ('copy', re.compile(r'(正本|副本)')),
    ('electronic', re.compile(r'(电子版|电子文档|U盘|光盘|CA锁|电子标|电子光盘)')),
    ('sealed', re.compile(r'(密封|封套|包封|外层包封)')),
    ('legal_rep', re.compile(r'(法定代表人|授权委托书|授权书|授权代表|被授权人)')),
]

# v9.10.0 泛化：形式要件语境过滤
# 「签字/盖章/法定代表人」在招标文件里同样高频出现在**合同条款**（计量、结算、
# 甲方/乙方义务）中，那些不是投标形式要件。旧实现命中关键词即收录，第二份
# 招标文件因此混入「（1）本合同实行按月计量…加盖乙方公章…」等合同条款正文，
# 形式要件虚高且误导交付。规则：命中合同语境且既无投标语境、又无强形式特征 → 剔除。
_RE_CONTRACT_CTX = re.compile(
    r'(本合同|合同条款|通用条款|专用条款|甲方|乙方|计量|结算|'
    r'验工计价|工程量计算书|驻地代表|保修|缺陷责任|违约|索赔|工程款|进度款|'
    r'预付款|保证金退还|劳务分包|材料设备供应)')
_RE_BID_CTX = re.compile(r'(投标|开标|评标|中标|响应文件|资格预审)')
_RE_STRONG_FMT = re.compile(
    r'(法定代表人身份证明|法定代表人授权|授权委托书|（签字）|\(签字\)|'
    r'（盖章）|\(盖章\)|（签字或盖章）|（盖章或签字）)')


def parse_tender(path, bid_type: str = 'construction',
                 llm_client: Any = None, enable_llm_parse: bool = False) -> Dict[str, Any]:
    """解析招标文件，返回 parse_result 字典。

    Args:
        path: 招标文件路径（.docx / .pdf），或路径列表（一标多包，自动合并解析）。
        bid_type: 'construction' | 'service'
    Returns:
        与 deviation_checker 兼容的字典；解析失败时返回空结构 + _error 字段
    """
    # v7.3: 一标多包 —— 接受路径列表，逐文件解析后合并
    if isinstance(path, (list, tuple)):
        paths = [p for p in path if p]
        if not paths:
            return _empty('文件列表为空')
        merged: Dict[str, Any] = None
        errors = []
        for p in paths:
            r = parse_tender(p, bid_type)
            if r.get('_error'):
                errors.append(f'{p}: {r["_error"]}')
                continue
            merged = _merge_result(merged, r)
        if merged is None:
            return _empty('；'.join(errors) or '全部文件解析失败')
        merged['bid_packages'] = len(paths)
        if errors:
            merged['_warn'] = '；'.join(errors)
        return merged

    if not path or not os.path.exists(path):
        return _empty(f'文件不存在: {path}')
    ext = os.path.splitext(path)[1].lower()
    text_layer: Dict[str, Any] = {}
    ocr_report: Optional[Dict[str, Any]] = None
    try:
        if ext == '.pdf':
            # 页级文本层体检（扫描件判定）——必须在抽取前做，供上层决定是否阻断
            text_layer = pdf_text_layer_report(path)
            blocks = _extract_pdf(path)
            # OCR 方案第 2 步（2026-09-22）：扫描件 / 近乎无文本层的混合件改走 OCR。
            # 识别文本直接喂下方的 _analyze(blocks, bid_type) —— **下游零改动**。
            # 未装 OCR 依赖 / 引擎不可用 / 识别失败 → 保持原 blocks，行为完全不变。
            if _pdf_needs_ocr(text_layer, blocks):
                ocr_report, blocks = _try_ocr(path, blocks)
        elif ext in ('.docx', '.doc'):
            blocks = _extract_docx(path)
        else:
            return _empty(f'不支持的扩展名: {ext}')
    except Exception as exc:  # 解析本身失败，返回空结构
        return _empty(f'解析失败: {exc}')

    result = _analyze(blocks, bid_type)
    if text_layer:
        result['text_layer'] = text_layer
    # 扫描件识别报告（页级状态 / 耗时 / 待人工复核线索）；未走 OCR（未装依赖 / 文本型 PDF）恒为 None
    result['ocr_report'] = ocr_report

    # v9.4.1: 评分标准常写在「评标办法前附表」的分列表格中，正则无法召回，
    # 结构化提取结果置于正则结果之前（后续清洗按名称去重保留高分）。
    if ext in ('.docx', '.doc'):
        try:
            table_items = _extract_score_table(path)
            if table_items:
                result['score_items'] = table_items + list(result.get('score_items') or [])
        except Exception:
            pass
        # 偏离勾选框（「☑不允许 / □允许…偏离」）同样写在表格里，
        # 而 _extract_docx 只抽段落文本 → 必须并入表格文本重新判定。
        try:
            result['deviation_allowed'] = _detect_deviation_allowed(
                list(blocks) + [_docx_table_text(path)])
        except Exception:
            pass

    # T1：LLM 结构化抽取主路径（双路合并 + 置信度告警）
    # 仅单文件主路径启用；多文件合并路径用正则 merged 即可。
    if enable_llm_parse and llm_client:
        llm_res = _llm_extract(blocks, llm_client, bid_type)
        if llm_res:
            result = _merge_parse(result, llm_res)
            result['llm_enriched'] = True
            result['parse_confidence'] = _parse_confidence(result, llm_res)
        else:
            _w = result.get('_warn')
            result['_warn'] = (_w + '；' if _w else '') + 'LLM解析未返回有效结构，已回退正则'
    return result


# ── T1 LLM 双路抽取 ─────────────────────────────────────────────
_LLM_FIELDS = (
    'score_items', 'star_clauses', 'qualification_reqs', 'red_line_clauses',
    'disqualify_clauses_structured', 'quantities', 'deadlines', 'key_params',
    'format_requirements',
)


def _llm_extract(blocks: List[str], llm_client: Any, bid_type: str) -> Dict[str, Any]:
    """用 LLM 做结构化抽取主路径，返回与 parse_result 兼容的字典（可能为空）。

    失败/未启用返回空字典，由正则路径兜底。绝不抛异常。
    """
    if not llm_client:
        return {}
    text = '\n'.join(blocks)[:12000]  # 截断避免超长上下文
    system = (
        "你是资深招标文件解析专家。从给定文本中抽取结构化招标要素，"
        "只返回 JSON，不要任何解释。字段与示例结构："
        "score_items(评分项, 元素含 name/score)、"
        "star_clauses(星号/必须条款, 含 content/severity)、"
        "qualification_reqs(资格审查, 含 field/label/content)、"
        "red_line_clauses(废标/无效标条款, 含 content)、"
        "disqualify_clauses_structured(含 content/clause_number/severity)、"
        "quantities(含 value/unit/text)、deadlines(含 kind/date)、"
        "key_params(含 item/value/unit/text)、"
        "format_requirements(含 type/text)。"
        "无法识别的字段给空数组 []。"
    )
    user = f"招标文件文本：\n{text}\n\n请按上述结构返回 JSON。"
    try:
        raw = llm_client.chat(system, user)
        if not raw:
            return {}
        s = raw[raw.find('{'):raw.rfind('}') + 1]
        data = json.loads(s)
        if not isinstance(data, dict):
            return {}
        out: Dict[str, Any] = {}
        for f in _LLM_FIELDS:
            v = data.get(f)
            out[f] = v if isinstance(v, list) else []
        return out
    except Exception:  # noqa: BLE001
        return {}


def _merge_parse(base: Dict[str, Any], llm_res: Dict[str, Any]) -> Dict[str, Any]:
    """正则结果为主，LLM 抽取结果补充正则漏抽的条款（按签名去重）。"""
    for f in _LLM_FIELDS:
        a = base.get(f) or []
        b = llm_res.get(f) or []
        if not b:
            continue
        seen = {_sig(x) for x in a}
        for x in b:
            sg = _sig(x)
            if sg not in seen:
                a.append(x)
                seen.add(sg)
        base[f] = a
    return base


def _parse_confidence(base: Dict[str, Any], llm_res: Dict[str, Any]) -> Dict[str, Any]:
    """T1 置信度：正则与 LLM 抽取的条目量对比（用于未识别条款显式告警）。"""
    regex_total = sum(len(base.get(f) or []) for f in _LLM_FIELDS)
    llm_total = sum(len(llm_res.get(f) or []) for f in _LLM_FIELDS)
    return {
        'regex_items': regex_total,
        'llm_items': llm_total,
        'added_by_llm': max(0, llm_total - regex_total),
        'enrich_ratio': round(llm_total / (regex_total + llm_total + 1e-9), 3),
    }


def _merge_result(base: Optional[Dict[str, Any]], other: Dict[str, Any]) -> Dict[str, Any]:
    """合并两个 parse_result（一标多包）。列表类字段去重合并。"""
    if base is None:
        base = _empty('')
        base.pop('_error', None)
    for key in ('score_items', 'star_clauses', 'qualification_reqs',
                'red_line_clauses', 'disqualify_clauses_structured',
                'quantities', 'deadlines', 'key_params'):
        a = base.get(key) or []
        b = other.get(key) or []
        if not a:
            base[key] = list(b)
        elif b:
            # 按内容签名去重（避免 str(dict) 前缀相同导致漏合并）
            seen = {_sig(x) for x in a}
            for x in b:
                s = _sig(x)
                if s not in seen:
                    a.append(x)
                    seen.add(s)
            base[key] = a
    base['raw_block_count'] = (base.get('raw_block_count') or 0) + (other.get('raw_block_count') or 0)
    return base


def _sig(item: Any) -> str:
    """提取去重签名：优先内容字段，其次文本/名称+分值/日期/数量。"""
    if isinstance(item, dict):
        for f in ('content', 'text'):
            if item.get(f):
                return str(item[f])[:24]
        if 'name' in item and 'score' in item:
            return f"{item.get('name')}{item.get('score')}"[:24]
        if 'date' in item:
            return str(item.get('date'))[:24]
        if 'value' in item and 'unit' in item:
            return f"{item.get('value')}{item.get('unit')}"[:24]
        return str(item)[:24]
    return str(item)[:24]


# ── 抽取 ─────────────────────────────────────────────────────────
def _extract_docx(path: str) -> List[str]:
    from docx import Document
    doc = Document(path)
    blocks: List[str] = [p.text for p in doc.paragraphs if p.text and p.text.strip()]
    for tbl in doc.tables:
        for row in tbl.rows:
            cells = [c.text.strip() for c in row.cells if c.text and c.text.strip()]
            if cells:
                blocks.append(' | '.join(cells))
    return blocks


_MIN_CHARS_PER_TEXT_PAGE = 30   # 单页 ≥30 字符视为「有文本层」

# OCR（扫描件识别）触发口径（2026-09-22，OCR 方案第 2 步）：
#   kind == 'scanned'                        → 必须 OCR（整本无文本层）
#   kind == 'mixed' 且抽取到的有效文本极少   → 才 OCR（正文扫描 + 少量电子页）
# mixed 下若电子页本身有实质内容，**不 OCR** —— 避免"电子页被 OCR 反而变差"。
_OCR_MIXED_MIN_TEXT_CHARS = 500


def _pdf_needs_ocr(text_layer: Dict[str, Any], blocks: List[str]) -> bool:
    """判定这份 PDF 是否应改走 OCR（判定口径见 _OCR_MIXED_MIN_TEXT_CHARS 注释）。"""
    if not text_layer:
        return False
    kind = text_layer.get('kind')
    if kind == 'scanned':
        return True
    if kind == 'mixed':
        return sum(len(b) for b in (blocks or [])) < _OCR_MIXED_MIN_TEXT_CHARS
    return False


def _try_ocr(path: str, fallback_blocks: List[str]) -> Tuple[Optional[Dict[str, Any]], List[str]]:
    """调用 OCR；**任何失败都回退原 blocks**，绝不因 OCR 失败而中断解析。

    Returns:
        (ocr_report, blocks) —— 引擎缺失 / PDF 不可读 / 返回非法时 ocr_report 为 None；
        识别出的 blocks 为空时同样保留 fallback_blocks（不把"识别不出内容"变成"更差"）。
    """
    if _ocr_pdf is None:  # 防御：OCR 模块缺失（不应发生）→ 按"无 OCR"处理
        return None, fallback_blocks
    try:
        rep = _ocr_pdf(path)
    except Exception:  # noqa: BLE001 — 未装引擎/文件损坏等，由上层按"无 OCR"处理
        return None, fallback_blocks
    if not isinstance(rep, dict):
        return None, fallback_blocks
    new_blocks = list(rep.get('blocks') or [])
    return rep, (new_blocks if new_blocks else fallback_blocks)


def pdf_text_layer_report(path: str) -> Dict[str, Any]:
    """页级文本层体检（2026-09-22 新增，OCR 方案第 1 步）：判定 PDF 为文本型 / 混合型 / 扫描型。

    背景：扫描件（图片型 PDF）经 pdfplumber 抽取会得到空串，旧逻辑会**静默产出 0 条评分项**
    并继续生成一份没有骨架的废稿 —— 这比直接报错更糟（用户看到的是"生成成功"）。
    本函数只做只读判定、不引入任何 OCR 依赖，结论供上层决定是否阻断。

    判定口径（页级比例，避免被少数电子页稀释而误判为文本型）：
      text    文本型    scanned_ratio < 0.3
      mixed   混合型    0.3 ≤ scanned_ratio < 0.9
      scanned 扫描型    scanned_ratio ≥ 0.9 且中位字符数 < _MIN_CHARS_PER_TEXT_PAGE
      unknown 无法判断  读取失败或 0 页
    """
    per_page: List[int] = []
    try:
        import pdfplumber  # type: ignore
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                try:
                    per_page.append(len((page.extract_text() or '').strip()))
                except Exception:  # noqa: BLE001
                    per_page.append(0)
    except Exception:  # noqa: BLE001
        try:
            from PyPDF2 import PdfReader
            reader = PdfReader(path)
            for page in reader.pages:
                try:
                    per_page.append(len((page.extract_text() or '').strip()))
                except Exception:  # noqa: BLE001
                    per_page.append(0)
        except Exception:  # noqa: BLE001
            return {'pages': 0, 'text_pages': 0, 'scanned_ratio': 0.0,
                    'median_chars': 0, 'kind': 'unknown'}

    pages = len(per_page)
    if pages == 0:
        return {'pages': 0, 'text_pages': 0, 'scanned_ratio': 0.0,
                'median_chars': 0, 'kind': 'unknown'}

    text_pages = sum(1 for c in per_page if c >= _MIN_CHARS_PER_TEXT_PAGE)
    scanned_ratio = 1.0 - text_pages / pages
    ordered = sorted(per_page)
    mid = ordered[pages // 2] if pages % 2 else (
        ordered[pages // 2 - 1] + ordered[pages // 2]) / 2
    if scanned_ratio >= 0.9 and mid < _MIN_CHARS_PER_TEXT_PAGE:
        kind = 'scanned'
    elif scanned_ratio >= 0.3:
        kind = 'mixed'
    else:
        kind = 'text'
    return {'pages': pages, 'text_pages': text_pages,
            'scanned_ratio': round(scanned_ratio, 4),
            'median_chars': mid, 'kind': kind}


def _extract_pdf(path: str) -> List[str]:
    """提取 PDF 文本块。优先 pdfplumber（版面感知更佳）；缺失时回退 PyPDF2（已内置），
    保证真实 PDF 招标文件在任意环境下均可解析为 parse_result。"""
    try:
        import pdfplumber  # type: ignore
        blocks: List[str] = []
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                txt = page.extract_text() or ''
                for line in txt.splitlines():
                    line = line.strip()
                    if line:
                        blocks.append(line)
                for tbl in (page.extract_tables() or []):
                    for row in tbl:
                        cells = [str(c).strip() for c in row if c and str(c).strip()]
                        if cells:
                            blocks.append(' | '.join(cells))
        return blocks
    except ImportError:
        # 回退：PyPDF2（venv 已预置），无表格结构、仅纯文本，足够启发式抽取
        from PyPDF2 import PdfReader
        blocks = []
        reader = PdfReader(path)
        for page in reader.pages:
            txt = page.extract_text() or ''
            for line in txt.splitlines():
                line = line.strip()
                if line:
                    blocks.append(line)
        return blocks


# ── 分析 ─────────────────────────────────────────────────────────
def _collect_technical_chapters(blocks: List[str]) -> List[Dict[str, Any]]:
    """ADR-009 修复：从招标文件「技术评审」评分表抽取技术标一级章。

    该表为 条款号|评分因素|各评分因素细分项|分值|评分标准，
    细分项列形如「1.施工总进度计划及保障措施得分」，且常因列宽换行
    被拆成多行（如「3.主要分项工程施工方案和技术措⏎施得分」）或跨单元格拆行。

    做法：
    1. 定位含「技术评审」的表格区（分值构成块或评分因素=技术评审行）进入采集；
       遇到 2.2.3 / 负偏离 / 废标 / 否决投标 等明确结束标记即退出，避免把
       后续「负偏离」章节里的「1、投标文件技术部分的优点」误当章名；
    2. 仅采集「细分项」单元格（以「N.中文」开头 或 含「得分」且非评分区间文本），
       **抹平单元格内换行 \\n** 桥接拆行（关键修复：此前带 \\n 的章名无法被
       「数字.中文+得分」锚定正则匹配，导致 13 项只抽到 1 项）；
    3. 用「数字.中文+得分」锚定正则重建完整章名（已剥离前缀序号与后缀「得分」），
       排除「优秀为N分」等评分区间文本污染；返回 name 可直接作一级章标题。
    """
    collected: List[str] = []
    inside = False
    # 评分表结束标记：进入负偏离/否决/废标章节即退出采集区
    _STOP = ('2.2.3', '负偏离', '否决投标', '废标', '无效投标')
    for b in blocks:
        # 非表格块仅做状态切换（采集区起止），不采集内容
        if ' | ' not in b:
            if ('技术评审' in b) and ('评分因素' in b or '各评分因素细分项' in b):
                inside = True
            if inside and any(s in b for s in _STOP):
                inside = False
            continue

        # 抹平单元格内换行（关键修复）
        cells = [c.replace('\n', '').strip() for c in b.split(' | ')]
        has_tech = any('技术评审' in c for c in cells)
        if not inside:
            if has_tech:
                inside = True
            else:
                continue
        # 评分因素切到非技术评审（商务/响应性/形式）→ 退出
        factor = [c for c in cells if c and any(k in c for k in
                  ('技术评审', '商务评审', '响应性评审', '形式评审'))]
        if factor and '技术评审' not in ''.join(factor):
            inside = False
            continue
        # 明确结束标记 → 退出（兜底）
        if any(s in b for s in _STOP):
            inside = False
            continue
        # 关键修复：把整行（抹平换行、拼接所有单元格）作为候选文本收集，
        # 而非逐单元格匹配——长章名常被 pdfplumber 拆成多单元格
        # （如「4.对总承包…专业」|「分包…服」|「务方案得分」），
        # 逐单元格无法拼出「数字.中文+得分」锚点，导致残章漏抽。
        # 拼行后由末尾正则统一桥接跨单元格/跨行残章。
        row_text = ''.join(cells)
        if '得分' in row_text or re.match(r'^\s*\d+[.、．]', row_text):
            collected.append(row_text)
    text = ''.join(collected)
    items: List[Dict[str, Any]] = []
    seen = set()
    # 章名内部常含顿号「、」/间隔号「·」/一字线「—」（如「配合、协调、管理、服务方案」），
    # 必须纳入名称字符类，否则惰性匹配遇「、」即断、够不到末尾「得分」→ 整项漏抽。
    for m in re.finditer(r'(?:\d{1,3}[.、．]\s*)([\u4e00-\u9fffA-Za-z0-9、·—]{2,80}?)得分', text):
        name = m.group(1).strip()
        if len(name) < 4 or name in seen:
            continue
        # P1-1: 碎片过滤——名称含「报价」或纯编号的碎片不属技术章，丢弃
        if '报价' in name or not re.search(r'[\u4e00-\u9fff]', name):
            continue
        seen.add(name)
        # score 给 0（技术评审表的「分值」列未在抽取中捕获；
        # 数值 0 而非 None，避免下游 scoring_strategy 的 max(weight,100) 因 None 崩溃）
        # v9.7.1: 同时输出 title（与 name 同值）。下游 generator 填充按 title 取章节名，
        # 只给 name 会让绕过 planner 的消费路径拿到空标题 → 所有章节同名 → 正文趋同。
        items.append({'name': name, 'title': name, 'score': 0,
                      'source': 'technical_chapters'})
    return items


def _analyze(blocks: List[str], bid_type: str) -> Dict[str, Any]:
    score_items: List[Dict[str, Any]] = []
    star_clauses: List[Dict[str, Any]] = []
    qualification_reqs: List[Dict[str, Any]] = []
    red_line_clauses: List[Dict[str, Any]] = []
    disqualify: List[Dict[str, Any]] = []
    quantities: List[Dict[str, Any]] = []
    deadlines: List[Dict[str, Any]] = []
    key_params: List[Dict[str, Any]] = []
    format_requirements: List[Dict[str, Any]] = []
    third_party_entities: List[Dict[str, Any]] = []
    mandatory_declarations: List[Dict[str, Any]] = []

    seen_score = set()
    seen_star = set()
    seen_qual = set()
    seen_qty = set()
    seen_ddl = set()
    seen_param = set()
    seen_fmt = set()
    seen_third = set()
    seen_mand = set()

    for block in blocks:
        _collect_scores(block, score_items, seen_score)
        _collect_star(block, star_clauses, seen_star)
        _collect_qual(block, qualification_reqs, seen_qual)
        _collect_disqualify(block, red_line_clauses, disqualify)
        _collect_quantities(block, quantities, seen_qty)
        _collect_deadlines(block, deadlines, seen_ddl)
        _collect_params(block, key_params, seen_param)
        _collect_format(block, format_requirements, seen_fmt)
        _collect_third_party_entities(block, third_party_entities, seen_third)
        _collect_mandatory_declarations(block, mandatory_declarations, seen_mand)

    return _ensure_schema({
        'score_items': score_items,
        'technical_chapters': _collect_technical_chapters(blocks),
        'star_clauses': star_clauses,
        'qualification_reqs': qualification_reqs,
        'red_line_clauses': red_line_clauses,
        'disqualify_clauses_structured': disqualify,
        # v7.3: 工程量清单 / 节点 / 技术参数
        'quantities': quantities,
        'deadlines': deadlines,
        'key_params': key_params,
        # v8.10: 形式要件（签字/盖章/密封/装订/正副本/电子版/授权）
        'format_requirements': format_requirements,
        # G-1: 第三方专有单位名称（暗标泛化源）
        'third_party_entities': third_party_entities,
        # FIX-1: 强制声明要求（未提供视为未实质响应）
        'mandatory_declarations': mandatory_declarations,
        # v9.4.1: 招标文件是否允许提交偏离表（False=「☑不允许偏离」）
        'deviation_allowed': _detect_deviation_allowed(blocks),
        'raw_block_count': len(blocks),
        # 扫描件 OCR 报告（parse_tender 在 _analyze 之后覆盖为真实报告）
        'ocr_report': None,
    })


# v7.5: 清理评分项名称里混入的噪声词（满分/分值/（/）等）
# 注意：仅匹配完整噪声词，避免误删合法词首字（如"项目经理"的"项"）
_NOISE_LEAD = re.compile(r'^(?:满分|分值|配分|评分|权重|得分|本项|该项)[\s:：]*')
_NOISE_TRAIL = re.compile(r'(?:满分|分值|配分|评分|权重)\s*$')
_PAREN_TRAIL = re.compile(r'[（(]\s*$')
# C-3: 评分项名行首数字序号（如「1. 施工组织整体方案」），去序号避免响应段
# 出现「针对「1. 施工组织整体方案得分」」这类带编号的标题污染。
_NUM_LEAD = re.compile(r'^\s*\d+(?:\.\d+)*[.、．)）:：]\s*')


def _clean_score_name(name: str) -> str:
    """清洗评分项名称：去掉'满分/分值/（'等混入噪声，得到干净项名。"""
    name = name.strip()
    name = _PAREN_TRAIL.sub('', name)        # 去掉结尾左括号：技术方案（ → 技术方案
    name = _NOISE_LEAD.sub('', name)          # 去掉开头噪声：满分技术方案 → 技术方案
    name = _NUM_LEAD.sub('', name)            # C-3: 去掉行首数字序号：1. 技术方案 → 技术方案
    name = _NOISE_TRAIL.sub('', name)         # 去掉结尾噪声：技术方案满分 → 技术方案
    name = name.strip('（）()、，,。；;：: \t')
    return name


def _collect_scores(block: str, out: List[Dict[str, Any]], seen: set) -> None:
    # 1) 行内 "名称 ... 分值分"（含"满分10分""（5分）"等写法）
    for m in _RE_SCORE_LINE.finditer(block):
        name = _clean_score_name(m.group(1))
        score = float(m.group(2))
        if not name or len(name) < 2:
            continue
        key = (name, score)
        if key in seen:
            continue
        seen.add(key)
        out.append({
            'name': name,
            'score': score,
            'description': block[:120],
            'source': 'parser',
        })
    # 2) 表格行：一个数值单元格 + 一个描述单元格
    if ' | ' in block:
        cells = [c.strip() for c in block.split(' | ')]
        for i, c in enumerate(cells):
            if _RE_NUM.match(c):
                desc = max((cells[j] for j in range(len(cells)) if j != i and len(cells[j]) > 3),
                           key=len, default='')
                desc = _clean_score_name(desc)
                if desc and (desc, float(c)) not in seen:
                    seen.add((desc, float(c)))
                    out.append({'name': desc, 'score': float(c), 'description': block[:120], 'source': 'parser_table'})


# ── P1-①（v9.15.0）程序条款识别表 ────────────────────────────────
#
# 收录准则（**新增必须同时满足**，否则会漏检真实★条款）：
#   ① 该句描述的是**招标方 / 评标委员会自己的事务**，或**指向别处的指引句**；
#   ② 投标人**无法通过写技术标正文来响应它**（写了反而是错的，如"评标委员会成员不得…"）。
#
# 反面示例（**不得加入**）：「投标有效期」「履约担保」等虽不属技术标，但投标人
# 确实须在投标函/承诺函中响应 —— 它们属「非技术标范围」而非「尺子误报」，
# 应由交付前清单承接，不能在这里一剔了之。
#
# ⚠️ 过宽的一次尝试（已回退，勿重犯）：
#   最初把 `投标人须知前附表规定` / `评审标准` / `中标通知书` / `开标` 等
#   一并写进本表，实测**误剔了真实要求** —— 例如
#     「类似项目…须附中标通知书（如有）、合同协议书」（业绩材料）
#     「商务评审|机械设备|投标人…须包含抓铲挖掘机」（实质要求）
#     「…允许分包的，投标人应在投标文件中明确是否分包」（分包声明）
#     「在…投标有效期内，投标人不得要求撤销或修改其投标文件」
#   它们只是**引用**前附表的参数，本身仍是要求 → 属②③（非技术标/待补数据），
#   应交给「交付前人工清单 / 需补数据清单」承接，**不能在这里一剔了之**。
#   故本表只收「纯指针句」与「招标方/评委会自身事务」两类。
_RE_PROCEDURAL = re.compile(
    # 1) 纯指针句：要求内容本身被指向他处（"…：见投标人须知前附表" / "符合第X章…规定"）
    r'见投标人须知前附表|见投标须知前附表|见投标人须知附件|见投标人须知'
    r'|符合第[一二三四五六七八九十百]+章|投标人须知正文部分'
    # 2) 评标委员会 / 评标办法事务（评委会自己的事，投标人无从响应）
    r'|评标委员会|评标办法前附表|评标方法|评标专家|评标由招标人'
    r'|否决投标的情形|否决投标的情况说明表|否决所有投标'
    # 3) 招标方自己的动作与签章位（不是投标人该写进正文的内容）
    r'|由招标人|招标人将|招标人应|招标人通过|招标人在|招标人于'
    r'|招标人按|招标人对|招标人（盖章）|招标人法定代表人（签字）'
    r'|招标代理费|中标候选人|组织投标人踏勘|踏勘现场'
    # 4) 开标 / 定标 / 异议（招标程序环节）
    r'|唱标|解密|宣读|定标方式|中标公示|重新招标'
    r'|异议|监管部门|行政监督|综合监督管理'
    r'|否决投标的依据|投标文件存在的具体问题|投标人应仔细阅读'
    # 5) 中标之后才发生的事项（不影响本次技术标响应）
    r'|签订合同|履约担保|履约保证金|中标后须提交'
    # 6) 招标文件自身的编制要求（约束对象是招标人，不是投标人）
    r'|《示范文本》|不得修改第二章'
)


def _is_scaffolding(content: str) -> bool:
    """判断一条「★ 内容」是不是**解析脚手架**，而不是真正的实质性义务。

    ## 为什么需要（2026-10-27 用户实测：22 条红线里 6 条是假的）

    招标文件里的 ★ 会出现在各种结构性文本上：
    - 章节标题：`★ 第二章 投标人须知`
    - 小节标题：`2.3 星号条款（实质性要求，★）`
    - 引导句：`★ 下列条款为实质性要求，投标文件必须完全满足…：`
    - 表头行：`★ 序号 | 废标红线（出现任一情形，投标按废标处理）`

    这些被当成「独立★义务」后，正文当然检不到响应 → 假红线 → 偏离表报「禁止提交」，
    而实际成稿并没有漏任何东西。用户看到的就是"报告在冤枉我"。

    ## 判定规则（**保守**：只剔除确定无疑的，宁漏勿错删真条款）

    1. 表头行：以「序号」开头且含 `|`；或整行按 `|` 切开后每格都很短且无义务动词
    2. 引导句：以「下列/以下/如下」开头且以冒号结尾
    3. 标题：以「第X章/节」或「1.2.3」开头、**长度 < 25**、且**不含任何义务动词**

    「不含义务动词」是第 3 条的关键护栏 —— `2.3 中标人须开设农民工工资专户`
    同样以小节号开头，但含「须」，会被正确保留。
    """
    c = (content or "").strip()
    if not c:
        return True

    # 1a) 「序号 | …」表头
    if _RE_SCAFFOLD_SEQ_HEAD.match(c):
        return True
    # 1b) 竖线分隔且每格都很短的表格头
    if ("|" in c or "｜" in c) and not _RE_OBLIGATION.search(c):
        cells = [x.strip() for x in re.split(r"[|｜]", c) if x.strip()]
        if cells and all(len(x) <= 14 for x in cells):
            return True
    # 2) 引导句
    if _RE_SCAFFOLD_LEAD.match(c) and c.rstrip().endswith(("：", ":")):
        return True
    # 3) 短标题（无义务动词）
    if _RE_SCAFFOLD_HEADING.match(c) and len(c) < 25 and not _RE_OBLIGATION.search(c):
        return True
    return False


_RE_SCAFFOLD_SEQ_HEAD = re.compile(r"^[★*\s]*序号\s*[|｜]")
_RE_SCAFFOLD_LEAD = re.compile(r"^[★*\s]*(?:下列|以下|如下)(?:条款|要求|内容|各项)")
_RE_SCAFFOLD_HEADING = re.compile(
    r"^[★*\s]*(?:第[一二三四五六七八九十百]+[章节]|\d+(?:\.\d+)+)\s*"
)
#: 义务动词：出现任一即认为「这是一条要响应的事」，绝不当作标题剔除。
#: ⚠️ `须(?!知)` 是必须的：章节标题「投标人**须知**」里含「须」字，
#: 若写成裸 `须`，`★ 第二章 投标人须知` 会被判成"有义务"→ 漏过滤 → 假红线。
_RE_OBLIGATION = re.compile(
    r"须(?!知)|必须|应当|应该|不得|禁止|严禁|负责|应于|应提供|应按|应满足|"
    r"不少于|不超过|不低于|须提交|须提供|须承诺|应承诺"
)


#: 商务内容（**不写进技术标正文**，进《非技术标响应清单》）
#: 依据：用户 2026-10-27 指令 §2.4-B —— 保证金/限价/报价/付款/税费都属商务标。
#: ⚠️ 顺序敏感：必须先于 formal 判，`保修金` 要在 `保修期` 之前命中。
_RE_SCOPE_COMMERCIAL = re.compile(
    r"投标保证金|履约保证金|质量保证金|质保金|保修金|保证金金额|"
    r"最高投标限价|投标报价|中标金额|合同价|合同金额|"
    r"付款比例|预付款|进度款|结算|税费|税率|发票|"
    r"人民币\s*\d|万元"
)

#: 形式/程序内容（**不写进技术标正文**，进《非技术标响应清单》）
_RE_SCOPE_FORMAL = re.compile(
    r"投标有效期|签署|签字|盖章|公章|密封|封套|送达|递交地点|"
    r"正本|副本|份数|电子文档|U盘|光盘|装订"
)

#: 资格文件内容（**不写进技术标正文**，进《非技术标响应清单》）
#: 依据：补充指令 §1.4 —— 营业执照/资质/人员证书/业绩/财务/信用属资格审查分册。
_RE_SCOPE_QUALIFICATION = re.compile(
    r"营业执照|资质等级|资质证书|安全生产许可|建造师|职称|岗位证书|"
    # v11.1：`资质` 单写也要认。原表只有 `资质等级/资质证书`，导致
    # 「投标人须具备建筑工程施工总承包三级及以上资质」因含「施工」被兜底判成
    # technical → 混进技术标正文与技术偏离表（实测虚拟样例 2 条）。
    r"企业资质|具备[^。；，、]{0,25}?资质|总承包[^。；，、]{0,10}?资质|"
    r"类似业绩|类似工程业绩|财务(?:报告|状况)|审计报告|信用(?:记录|报告)|"
    r"失信被执行|社保(?:证明|缴纳)|纳税证明|"
    # v12（2026-10-28）：`业绩` 单写也要认。原表只认 `类似业绩`，
    # 导致废标条款「企业业绩不满足招标文件要求，或提供虚假业绩材料的，按废标处理」
    # 因无任何正则命中被兜底判成 technical → 进技术偏离表（属资格/商务，不属技术方案）。
    r"业绩"
)

#: 合规信用类（**不写进技术标正文**，进《非技术标响应清单》的资格审查分册）
#: v12（2026-10-28）：串通投标 / 围标 / 弄虚作假属「投标人主体信用」，
#: 技术标正文写了没有意义（技术方案不能证明自己没串标），但也不能丢。
_RE_SCOPE_INTEGRITY = re.compile(
    r"串通投标|围标|恶意串通|弄虚作假|提供虚假|虚假(?:业绩|材料|证明)|行贿|商业贿赂"
)

#: 纯程序元规则（**不写进技术标正文**，进《非技术标响应清单》的形式文件分册）
#: 这类条款约束的是**评标结果的处理方式**（"任一★条款负偏离即否决"），
#: 不是某条技术要求的实质内容 —— 把它当"技术参数"逐条判偏离毫无意义：
#: 它永远不可能被技术标正文"响应"，只会恒定产出假红线。
_RE_SCOPE_METARULE = re.compile(
    r"(?:任一|任何)[^。；;]{0,12}?(?:星号|★|加星|带星|实质性)[^。；;]{0,10}?条款"
    r"[^。；;]{0,30}?(?:负偏离|不响应|不满足)"
    r"|视为否决投标|否决其投标"
)

#: 技术/履约内容（写进技术标）
_RE_SCOPE_TECHNICAL = re.compile(
    r"工期|日历天|进度|施工|方案|工艺|质量|安全|环保|文明施工|扬尘|噪声|"
    r"人员|班组|项目经理|到岗|设备|机械|材料|品牌|检测|试验|封样|"
    r"分包|转包|劳务|农民工|实名制|保修|回访|验收|资料|归档|"
    r"冬雨|雨季|交叉作业|成品保护|临时设施|平面布置"
)


def _classify_scope(text: str) -> Tuple[str, str]:
    """判定一条★条款属于哪个分册 → ``(scope, category)``。

    ## 为什么必须分类（用户 2026-10-27 指令 §2.4）

    技术标只该响应**技术/履约**内容。把「投标保证金 10 万元」「投标有效期 90 天」
    这类商务/形式条款塞进技术标正文，会产生两个后果：

    1. 技术标显得不专业（评标人一看就知道是机器塞的）；
    2. 生成器会**编造数字** —— 任意项目的保证金都被写成 10 万、有效期都写成 90 天。

    但它们**也不能丢**（漏响应 = 漏项）。所以分流到《非技术标响应清单》，
    标明归属与待办，最终判决显示"技术标通过，整套投标文件仍有商务/形式待办"。

    ## 特殊边界（按用户指令）

    - 保修**期限**与**响应措施** → technical（可写）
    - 质保金/保修**金**额或比例 → commercial（不写）
    - 农民工工资专户/实名制 → technical（现场履约与劳务管理）

    ## v12（2026-10-28）：两类「不该进技术偏离表」的条款

    - **合规信用**（串通投标/围标/弄虚作假）→ 资格审查分册。技术方案无法"证明
      自己没串标"，逐条判偏离只会产假红线；
    - **纯程序元规则**（"任一★条款重大负偏离即否决"）→ 形式文件分册。它约束的是
      **评标结果的处理方式**，不是任何一条技术要求的实质内容。
    """
    t = text or ""
    # 先判 commercial：`保修金` 必须比 `保修` 先命中
    if _RE_SCOPE_COMMERCIAL.search(t):
        return "commercial", "保证金/限价/报价/付款/税费"
    # v12：合规信用 / 纯程序元规则必须在 technical **之前**判 ——
    # 否则「串通投标…按废标处理」会被 technical 兜底吞掉，重新混进技术偏离表。
    # ⚠️ 但要排在 qualification **之后**：「企业业绩不满足…或提供虚假业绩材料」
    # 主语仍是业绩（要证明材料），不能被"虚假"二字抢去当成纯信用条款。
    if _RE_SCOPE_FORMAL.search(t):
        return "formal", "有效期/签署/密封/份数/电子文档"
    if _RE_SCOPE_QUALIFICATION.search(t):
        return "qualification", "营业执照/资质/人员/业绩/财务/信用"
    if _RE_SCOPE_INTEGRITY.search(t):
        return "qualification", "合规信用（无串通投标/无虚假材料）"
    if _RE_SCOPE_METARULE.search(t):
        return "formal", "评标程序/否决规则（纯元规则，非技术要求）"
    if _RE_SCOPE_TECHNICAL.search(t):
        return "technical", "工期/质量/方案/安全/人员/材料/保修措施"
    # 兜底：判不出归属的，按 technical 处理（宁多响应，不漏项），
    # 但在 category 里标明"待人工确认归属"。
    return "technical", "待人工确认归属"


def _extract_values(text: str) -> Dict[str, Any]:
    """从条款原文提取**可核对参数**（金额/期限/百分比/年数）。

    这些值是「招标文件明确给出的」，技术标引用时**必须原样使用**，
    不允许代码里写死 10 万 / 90 天 / 80% / 5 年。

    返回示例：``{"amount_wan": 20.0, "days": 120, "percent": 80.0, "years": 5}``
    """
    vals: Dict[str, Any] = {}
    t = text or ""
    m = re.search(r"(\d+(?:\.\d+)?)\s*万元", t)
    if m:
        vals["amount_wan"] = float(m.group(1))
    m = re.search(r"(\d+(?:\.\d+)?)\s*万元", t)
    if not m:
        m = re.search(r"人民币\s*(\d+(?:\.\d+)?)\s*万", t)
        if m:
            vals["amount_wan"] = float(m.group(1))
    m = re.search(r"(\d+)\s*(?:个)?(?:日历)?天", t)
    if m:
        vals["days"] = int(m.group(1))
    m = re.search(r"(\d+(?:\.\d+)?)\s*[%％]", t)
    if m:
        vals["percent"] = float(m.group(1))
    m = re.search(r"(\d+)\s*年", t)
    if m:
        vals["years"] = int(m.group(1))
    return vals


def _collect_star(block: str, out: List[Dict[str, Any]], seen: set) -> None:
    if not _RE_STAR.search(block):
        return
    # 取包含星号/须/必须的整句
    m = _RE_STAR_CONTEXT.search(block)
    content = (m.group(0) if m else block).strip().rstrip('。；;，,')
    if content in seen or len(content) < 4:
        return
    # ── P1-①（v9.15.0）：剔除《投标人须知》/《评标办法》里的**程序条款** ──
    # 它们不是投标人的响应对象，混进 star_clauses 后会被下游判成
    # 「已标记响应但全文检不到证据」的**真缺失**。
    # 实测代价（一份 300 页成稿的 197 条红项）：**74 条属此类**（占 37.6%）。
    # 只剔除「招标方/评委会自己的事」与「指向他处的指引句」，**不动实质性要求**；
    # 误剔除的代价是漏检真实★条款，故本表只收**确定无疑**的标记（见函数下注释）。
    if _RE_PROCEDURAL.search(content):
        return
    # ── 2026-10-27：剔除**解析脚手架**（章节标题 / 表头 / 引导句）──
    # 实测 22 条红线里 6 条属此类，全是不该被当成独立★义务的结构性文本。
    if _is_scaffolding(content):
        return
    # ⚠️ v12：这里**不做 scope 过滤**（曾试过，导致非技术清单少 3 条 ——
    # 清单的数据源含 `star_clauses`，剔除后数不到）。
    # 「非技术条款不算★未响应」由 `final_readiness` 的 star 门禁按 scope 过滤实现。
    seen.add(content)
    is_must = ('须' in content or '必须' in content or '*' in content or '★' in content)
    # ── v11.1（2026-10-27）：统一字段，供 StarResponse / 非技术标清单消费 ──
    # `scope` 决定这条进技术标正文还是进《非技术标响应清单》；
    # `extracted_values` 是招标**明确给出的参数**（金额/期限/百分比），
    # 技术标引用时必须原样使用，禁止代码写死。
    _scope, _category = _classify_scope(content)
    out.append({
        'type': 'star_marked' if ('*' in content or '★' in content) else 'mandatory',
        'content': content,
        'severity': 'critical' if is_must else 'medium',
        'source': 'parser',
        'scope': _scope,
        'category': _category,
        'raw_text': content,
        'normalized_text': re.sub(r"\s+", "", content),
        'extracted_values': _extract_values(content),
        'source_type': 'explicit_tender',
    })


def _collect_qual(block: str, out: List[Dict[str, Any]], seen: set) -> None:
    """抽取资格条件（营业执照/资质/人员/业绩/财务）。

    ## 为什么这里**不加** ``scope``（与 star/red_line 不同）

    ``qualification_reqs`` 的消费方是**资格审查章节**（按 ``field``/``label`` 分组），
    **不经过** ``deviation_stage._iter_rows``（该表只读 key_params / star_clauses /
    disqualify_clauses_structured），也不经过《非技术标响应清单》（该清单由
    star_clauses 与 red_line_clauses 中 ``scope != technical`` 的条目组成）。
    逐条再打一个恒为 ``qualification`` 的 scope 字段，既没有读者，又会让
    「非技术标清单条数 == 非 technical 条款总数」的口径出现重复计数风险，
    故**故意不补**。若将来资格条件也要并入非技术标清单，再按需添加即可。
    """
    m = _RE_QUAL.search(block)
    if not m:
        return
    content = m.group(0).strip()
    if content in seen or len(content) < 6:
        return
    seen.add(content)
    field = 'enterprise_qual' if '资质' in content or '资格' in content else \
            'financial' if ('注册资本' in content or '财务' in content or '净资产' in content) else \
            'experience' if ('业绩' in content or '年' in content) else 'other'
    label = {'enterprise_qual': '企业资质', 'financial': '财务', 'experience': '业绩', 'other': '其他'}[field]
    out.append({
        'field': field,
        'label': label,
        'content': content,
        'is_mandatory': True,
        'source': 'parser',
    })


def _collect_disqualify(block: str, red_out: List[Dict[str, Any]], struct_out: List[Dict[str, Any]]) -> None:
    m = _RE_DISQUALIFY.search(block)
    if not m:
        return
    content = block.strip()
    # P1-①（v9.15.0）：与 `_collect_star` 同一张程序条款表。
    # ⚠️ 首版只过滤了 star_clauses，漏了这里 —— 实测复测体检的「内容缺陷」里
    # 仍混着「评标委员会成员不得…」「（2）经评标委员会评审后否决所有投标的」等
    # **招标方/评委会自己的事**，导致 ④类误报降不到 ≤5。
    # 同一语义的两条来源必须用同一张表，否则又成"同源不一致"。
    if _RE_PROCEDURAL.search(content):
        return
    # ── v12（2026-10-28）：与 `_collect_star` **同一张**脚手架表 ──
    # 病灶：`_is_scaffolding()` 首版只挂在 `_collect_star` 上，废标条款这条链路漏了，
    # 于是三个结构性文本被当成独立★义务判偏离：
    #   「下列条款为实质性要求，投标文件必须完全满足…：」（引导句）
    #   「2.4 废标红线（出现任一情形即否决投标）」（章节标题）
    #   「序号 | 废标红线（出现任一情形，投标按废标处理）」（表头行）
    # 三条在正文里当然检不到响应 → 恒定假红线。同语义的两条来源必须同一张表。
    if _is_scaffolding(content):
        return
    clause_no = ''
    cm = _RE_CLAUSE_NO.search(block)
    if cm:
        clause_no = cm.group(1)
    # 去重（按内容前20字）
    key = content[:20]
    if any(r.get('content', '').startswith(key) for r in red_out):
        return
    # ── v11.1（2026-10-27）：废标/红线条款也必须带 `scope` ──
    # 这是「技术偏离表混进 15 条商务/形式条款」的**根因**：
    # `star_clauses` 早已带 scope，而 `red_line_clauses` /
    # `disqualify_clauses_structured` 没有，`deviation_stage._iter_rows()` 的
    # `scope != technical → skip` 对它们失效（无字段即不过滤），
    # 于是「未按招标文件要求提交投标保证金…」照旧进了技术偏离表。
    # 分类与提值复用与 `_collect_star` **同一套**函数，保证同源同口径。
    _scope, _category = _classify_scope(content)
    _norm = re.sub(r"\s+", "", content)
    _vals = _extract_values(content)
    red_out.append({
        'type': 'disqualify',
        'content': content,
        'raw_match': m.group(0),
        'scope': _scope,
        'category': _category,
        'raw_text': content,
        'normalized_text': _norm,
        'extracted_values': _vals,
        'source_type': 'explicit_tender',
    })
    struct_out.append({
        'content': content,
        'clause_number': clause_no,
        'severity': 'critical',
        'source': 'parser',
        'scope': _scope,
        'category': _category,
        'raw_text': content,
        'normalized_text': _norm,
        'extracted_values': _vals,
        'source_type': 'explicit_tender',
    })


def _collect_format(block: str, out: List[Dict[str, Any]], seen: set) -> None:
    """v8.10: 抽取形式要件（签字/盖章/密封/装订/正副本/电子版/授权）。

    这些要件常以散句出现在「投标文件格式」「装订装订要求」章节，
    而非废标条款正文，漏做即隐性废标。按类别抽取并去重。
    """
    text = block.strip()
    # v9.10.0：剔除合同条款语境（计量/结算/甲方乙方义务）里的签字盖章句
    if (_RE_CONTRACT_CTX.search(text)
            and not (_RE_BID_CTX.search(text) or _RE_STRONG_FMT.search(text))):
        return
    for cat, rgx in _FORMAT_CATS:
        if not rgx.search(text):
            continue
        # 归一化空白后再去重：同一条款的「按 月 计量 / 按月 计量」应视为一条
        # ⚠️ 不要写成 f'{cat}:{re.sub(r"\s+", "", text)[:40]}' —— 反斜杠出现在 f-string
        #    表达式内是 **Python 3.12+ 才允许**的语法（PEP 701）；本项目对外声明 Python 3.9+，
        #    在 3.11 及以下会直接 SyntaxError，导致 import parser 失败、整个工具起不来。
        _norm_key = re.sub(r"\s+", "", text)[:40]
        key = f'{cat}:{_norm_key}'
        if key in seen:
            continue
        seen.add(key)
        out.append({
            'type': cat,
            'text': text[:160],
            'source': 'parser',
        })


def _collect_mandatory_declarations(block: str, out: List[Dict[str, Any]], seen: set) -> None:
    """FIX-1: 抽取「未提供视为未实质响应」类强制声明要求。

    识别招标文件中明示的声明性义务（环境保护 / 噪音控制 / 安全 / 质量等），
    并按关键词归类为主题标题，供生成器在文末自动生成对应附件。

    按句子切分逐句判定主题：同一段落可能混有多个主题词（如「安全与资料成果…
    环境污染…须提供噪音声明」），整段归类会把「噪音声明」误判为环保。
    """
    text = block.strip()
    if not _RE_MANDATORY_DECL.search(text):
        return
    for sent in re.split(r'[。；;]', text):
        sent = sent.strip()
        if not _RE_MANDATORY_DECL.search(sent):
            continue
        topic = '其他'
        for name, kws in _DECL_TOPICS:
            if any(k in sent for k in kws):
                topic = name
                break
        key = f'{topic}:{sent[:24]}'
        if key in seen:
            continue
        seen.add(key)
        out.append({
            'topic': topic,
            'title': f'{topic}声明',
            'content': sent[:240],
            'source': 'parser',
        })


def _collect_quantities(block: str, out: List[Dict[str, Any]], seen: set) -> None:
    """v7.3: 抽取工程量清单中的数量（面积/体积/长度/重量/台套等）。"""
    for m in _RE_QUANTITY.finditer(block):
        value = m.group(1)
        unit = m.group(2)
        key = f'{value}{unit}'
        if key in seen:
            continue
        # 仅保留 ≥1 的量级，过滤页码噪声
        try:
            if float(value) < 1:
                continue
        except ValueError:
            continue
        seen.add(key)
        out.append({'value': value, 'unit': unit, 'text': m.group(0), 'source': 'parser'})


def _collect_deadlines(block: str, out: List[Dict[str, Any]], seen: set) -> None:
    """v7.3: 抽取关键节点日期（投标截止/开标）。"""
    for m in _RE_DEADLINE.finditer(block):
        date = f'{m.group(2)}-{m.group(3).zfill(2)}-{m.group(4).zfill(2)}'
        kind = m.group(1)
        key = f'{kind}{date}'
        if key in seen:
            continue
        seen.add(key)
        out.append({'kind': kind, 'date': date, 'source': 'parser'})


def _collect_params(block: str, out: List[Dict[str, Any]], seen: set) -> None:
    """v7.3: 抽取技术参数（带比较运算符的数值要求）+ P1-3 宽松路径。"""
    for m in _RE_PARAM.finditer(block):
        item = (m.group(1) or '').strip()
        value = m.group(2)
        unit = m.group(3) or ''
        text = m.group(0).strip()
        if len(text) < 4:
            continue
        key = text[:20]
        if key in seen:
            continue
        seen.add(key)
        out.append({'item': item, 'value': value, 'unit': unit,
                    'text': text, 'source': 'parser'})
    # P1-3: 宽松路径——数值 + 高置信中文单位（面积/栋数/工期），按类别去重。
    for m in _RE_PARAM_LOOSE.finditer(block):
        value = m.group(1)
        unit = m.group(2)
        label = _UNIT_LABEL.get(unit)
        if not label:
            continue
        try:
            if float(value) < 1:
                continue
        except ValueError:
            continue
        key = f'#{label}'
        if key in seen:
            continue
        seen.add(key)
        out.append({'item': label, 'value': value, 'unit': unit,
                    'text': m.group(0).strip(), 'source': 'parser'})
    # P1-3: 高度参数（搭设高度/建筑高度）——带「高度」上下文，避免裸「米」噪声
    for m in _RE_HEIGHT.finditer(block):
        value = m.group(1)
        try:
            if float(value) < 1:
                continue
        except ValueError:
            continue
        key = '#高度'
        if key in seen:
            continue
        seen.add(key)
        out.append({'item': '高度', 'value': value, 'unit': '米',
                    'text': m.group(0).strip(), 'source': 'parser'})


def _third_party_name_at(text: str, suf_start: int, left_limit: int = 0) -> str:
    """由后缀起点向左回退，切出单位名主干；返回空串表示该命中应丢弃。

    调用方已用 `_RE_THIRD_PARTY` 定位到 `text[suf_start]`（后缀首字）。
    回退规则（v10.2.1，详见 `_RE_THIRD_PARTY` 上方注释）：
      1. 只回退到标点/空白边界，或到 `left_limit`（上一个已产出名字的末尾），不跨句；
      2. 主干里若含连接性动词/介词，取**最后一个**之后的片段重新起名；
      3. 主干长度须落在 [_MIN_STEM, _MAX_STEM]，否则判为整句片段 → 丢弃。
    """
    i = suf_start
    while i > left_limit and text[i - 1] not in _NAME_BOUNDARY:
        i -= 1
    stem = text[i:suf_start]
    if not stem:
        return ''
    # 含连接性动词/介词 → 在其后重新起名。
    # `idx >= _MIN_STEM` 保护「华为/自由」这类动词字恰在名内短前缀的情况。
    cut, cut_len = -1, 0
    for mk in _NAME_CUT_MARKERS:
        idx = stem.rfind(mk)
        if idx >= _MIN_STEM and idx > cut:
            cut, cut_len = idx, len(mk)
    if cut >= 0:
        stem = stem[cut + cut_len:]
    if not (_MIN_STEM <= len(stem) <= _MAX_STEM):
        return ''
    return stem


def _collect_third_party_entities(block: str, out: List[Dict[str, Any]], seen: set) -> None:
    """G-1: 抽取第三方专有单位名称（暗标泛化源）。

    匹配常见机关/企业后缀（集团/公司/局/政府/街道/办事处/设计院/监理等），
    供暗标模式将具体单位全称泛化为中性词，避免泄露第三方身份或造成记号废标。

    v10.2.1：由「按句子切分」改为「后缀定位 → 向左回退定名」，并按**归一化后的
    实体名**去重（同一单位名的不同前缀形态只保留一条）。机制说明见 `_RE_THIRD_PARTY`。
    """
    consumed: List[tuple] = []   # 已产出名字占用的区间 [(start, end), ...]
    for m in _RE_THIRD_PARTY.finditer(block):
        s, e = m.start(), m.end()
        # 已被上一个（更长的）名字覆盖 → 跳过，避免 `集团有限公司` 同时产出两条
        if any(cs <= s < ce for cs, ce in consumed):
            continue
        # 向右续成完整企业形态：`XX监理` + `有限公司` → `XX监理有限公司`
        for _ in range(4):
            ext = _RE_THIRD_PARTY_EXT.match(block, e)
            if not ext:
                break
            e = ext.end()
        left = consumed[-1][1] if consumed else 0
        stem = _third_party_name_at(block, s, left_limit=left)
        if not stem:
            continue
        suffix = block[s:e]
        name = (stem + suffix).strip()
        if len(name) < _MIN_NAME:
            continue
        # 弱后缀须有足够长主干（`工程监理` 采信；`须经监理` 已在回退第 2 步切空丢弃）
        if suffix in _WEAK_SUFFIXES and len(stem) < 4:
            continue
        start = s - len(stem)
        consumed.append((start, e))
        key = name.replace(' ', '')          # 归一化去重键
        if key in seen:
            continue
        seen.add(key)
        out.append({'name': name, 'source': 'parser'})


def _row_cells(row) -> list:
    """python-docx 合并单元格会重复返回同一 _tc，需按 _tc 去重后取文本。"""
    cells, seen = [], set()
    for c in row.cells:
        if id(c._tc) in seen:
            continue
        seen.add(id(c._tc))
        cells.append(c.text.strip())
    return cells


def _looks_like_score_std(cell: str) -> bool:
    """判定单元格是否为「评分标准」描述（长文本 + 评审口径词）。"""
    if len(cell) < 30:
        return False
    return any(k in cell for k in ('供应商', '投标人', '评审', '打分', '得分',
                                   '完整性', '合理性', '科学性'))


def _clean_cell_name(cell: str) -> str:
    """取评分因素/细分项名称：清洗噪声后限制长度。"""
    s = (cell or '').strip()
    s = re.sub(r'\s+', '', s)
    s = s.strip('（）()、，,。；;：:|｜')
    if len(s) > 30:
        return ''
    return s


def _extract_score_table(path: str) -> List[Dict[str, Any]]:
    """结构化提取「评标办法前附表」类评分表（v9.4.1）。

    不依赖表头，逐表逐行启发式定位：数值单元格（分值）+ 右侧长文本（评分标准）
    + 左侧短中文名（细分项名称）。因此兼容因分页被拆成多个 table、
    后续 table 无表头的情况。

    产出条目带 source='parser_score_table' 与 factor（技术评审/商务评审/投标报价）。
    """
    try:
        from docx import Document  # noqa: PLC0415
    except Exception:
        return []
    try:
        doc = Document(path)
    except Exception:
        return []

    items: List[Dict[str, Any]] = []
    seen: set = set()
    last_factor = ''
    factor_kw = ('技术评审', '商务评审', '投标报价', '其他评审')

    # v9.10.0 泛化：不少招标文件（如 EPC/专业分包）的评分表没有独立「分值」列，
    # 分值直接写在评分因素名称里——「总体施工组织布置及规划 （5分）」。
    # 这类表格只有「条款号 | 评分因素 | 评分标准」三/四列，旧逻辑（要求纯数值单元格）会全部漏抽。
    _RE_INLINE_SCORE = re.compile(
        r'^(?P<name>[^（(]{2,40}?)\s*[（(]\s*(?P<score>\d{1,3}(?:\.\d+)?)\s*分\s*[）)]\s*$')
    _RE_GROUP_HEADER = re.compile(
        r'(评分标准|评审标准|分值构成|条款内容|编列内容|条款号|备注|合计|小计|^注)')
    _GROUP_FACTOR = (('施工组织设计', '技术评审'), ('项目管理机构', '技术评审'),
                     ('技术方案', '技术评审'), ('施工组织', '技术评审'),
                     ('投标报价', '商务评审'), ('报价得分', '商务评审'),
                     ('其他因素', '其他评审'), ('其他评分', '其他评审'))

    def _row_factor(cells_: List[str], default: str) -> str:
        for key, fac in _GROUP_FACTOR:
            if any(key in c for c in cells_):
                return fac
        return default

    for tbl in doc.tables:
        for row in tbl.rows:
            cells = _row_cells(row)
            if len(cells) < 3:
                continue
            for c in cells:
                if c in factor_kw or ('评审' in c and len(c) <= 8):
                    last_factor = c
                    break
            for i, c in enumerate(cells):
                if not _RE_NUM.match(c):
                    continue
                val = float(c)
                if val <= 0 or val > 100:
                    continue
                std = next((r for r in cells[i + 1:] if _looks_like_score_std(r)), '')
                if not std:
                    continue
                name = ''
                for left in reversed(cells[:i]):
                    cand = _clean_cell_name(left)
                    if not cand or len(cand) > 30:
                        continue
                    if sum(1 for ch in cand if '一' <= ch <= '龥') < 4:
                        continue
                    if cand in ('分值', '标准分', '评分标准', '评审标准', '条款号'):
                        continue
                    name = cand
                    break
                if not name:
                    continue
                sig = (name, val, std[:60])
                if sig in seen:
                    continue
                seen.add(sig)
                items.append({
                    'name': name,
                    'score': val,
                    'description': std[:600],
                    'factor': last_factor or '',
                    'source': 'parser_score_table',
                })

            # ── v9.10.0 泛化 pass2：分值内嵌在评分因素名称中 ──
            row_factor = _row_factor(cells, last_factor)
            for i, c in enumerate(cells):
                m = _RE_INLINE_SCORE.match(c)
                if not m:
                    continue
                name = _clean_cell_name(m.group('name'))
                try:
                    val = float(m.group('score'))
                except Exception:
                    continue
                if not (0 < val <= 100):
                    continue
                # 分组表头（「施工组织设计评分标准 （40分）」）不是评分因素，跳过
                if not name or _RE_GROUP_HEADER.search(name):
                    continue
                if not (4 <= len(name) <= 30):
                    continue
                if sum(1 for ch in name if '一' <= ch <= '龥') < 4:
                    continue
                std = next((r for r in cells[i + 1:] if _looks_like_score_std(r)), '')
                if not std:
                    # 有的表格评分标准不含评审口径词，退化为"右侧较长的说明文本"
                    # （如「配备齐全得1.0分。（需提供岗位证）」仅 17 字，阈值 40 会漏抽）
                    std = next((r for r in cells[i + 1:] if len(r) >= 15), '')
                if not std:
                    continue
                sig = (name, val, std[:60])
                if sig in seen:
                    continue
                seen.add(sig)
                items.append({
                    'name': name,
                    'score': val,
                    'description': std[:600],
                    'factor': row_factor or '',
                    'source': 'parser_score_table_inline',
                })
    return items


def _docx_table_text(path: str) -> str:
    """抽取 docx 全部表格文本（用于扫描写在表格里的勾选框/条款）。"""
    try:
        from docx import Document  # noqa: PLC0415
    except Exception:
        return ''
    try:
        doc = Document(path)
    except Exception:
        return ''
    buf = []
    for tbl in doc.tables:
        for row in tbl.rows:
            seen = set()
            for c in row.cells:
                if id(c._tc) in seen:
                    continue
                seen.add(id(c._tc))
                if c.text.strip():
                    buf.append(c.text.strip())
    return '\n'.join(buf)


def _detect_deviation_allowed(blocks) -> bool:
    """识别前附表「☑不允许 … 偏离」/「☑允许 … 偏离」勾选。

    返回 True = 允许或未明确禁止（保守，不误伤）；False = 明确不允许偏离。
    """
    text = '\n'.join(b for b in (blocks or []) if isinstance(b, str))
    if not text:
        return True
    # 以「偏离」所在行为中心，取「上一行 + 本行 + 下一行」开窗，只认 ☑ 紧邻的
    # 不允许/允许组合（□ 未勾选不算）。这样既不会把「□不允许」误读为禁止，
    # 也不会把相邻条款（如「☑允许，除主体外允许分包」）的勾选框跨行误读。
    forbid = allow = False
    lines = text.split('\n')
    for idx, ln in enumerate(lines):
        if not re.search(r'偏\s*离', ln):
            continue
        win = '\n'.join(lines[max(0, idx - 1): idx + 2])
        if re.search(r'☑\s*不允许', win):
            forbid = True
        elif re.search(r'☑\s*允许', win):
            allow = True
    if forbid and not allow:
        return False
    return True


# P1-5: parse_result 结构契约——下游 Stage 依赖这些键，缺键会导致静默降级或 KeyError。
# _empty() 与 _analyze() 输出必须对齐本键集；新增字段必须同步加入这里与 _analyze。
_PARSE_RESULT_DEFAULTS: Dict[str, Any] = {
    'score_items': [],
    'technical_chapters': [],
    'star_clauses': [],
    'qualification_reqs': [],
    'red_line_clauses': [],
    'disqualify_clauses_structured': [],
    'quantities': [],
    'deadlines': [],
    'key_params': [],
    'format_requirements': [],
    'third_party_entities': [],
    'mandatory_declarations': [],
    'deviation_allowed': True,
    'raw_block_count': 0,
    # 扫描件 OCR 报告（识别后填充；未走 OCR 时恒为 None）
    'ocr_report': None,
}


def _empty(reason: str) -> Dict[str, Any]:
    """返回完整键集的空 parse_result（P1-5：键集与 _analyze 对齐）。"""
    return dict(_PARSE_RESULT_DEFAULTS, _error=reason)


def _ensure_schema(result: Dict[str, Any]) -> Dict[str, Any]:
    """出口校验：缺键补默认值并记 warning（P1-5，防止下游 KeyError）。"""
    missing = [k for k in _PARSE_RESULT_DEFAULTS if k not in result]
    if missing:
        for k in missing:
            result[k] = _PARSE_RESULT_DEFAULTS[k]
        _w = result.get('_warn')
        result['_warn'] = (_w + '；' if _w else '') + f'parse_result 缺键已补默认: {",".join(missing)}'
    return result
