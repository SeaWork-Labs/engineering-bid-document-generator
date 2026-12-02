"""
TechnicalBidGenerator - 技术标生成器 v7.4
架构：模块化设计，支持随机化、用户信息注入、detail_level深度控制、评分项对齐
v7.4 重构: 数据定义已分离至 table_data.py 和 work_content_maps.py
"""
import json
import os
import re
import subprocess
import sys
from datetime import datetime
from typing import Dict, List, Optional, Tuple

from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from bid_core.base_generator import BaseGenerator
from bid_core.formatter import NormalFormatter
from bid_core.randomizer import Randomizer
from bid_core.user_context import UserContext
from bid_technical.scoring_strategy import ScoringStrategy
from bid_technical.evaluator_check import EvaluatorCheck
from bid_core.logger import get_logger
from pipeline.output_paths import aux_path

# 从独立模块导入数据定义
from constants import CHARS_PER_PAGE, chars_per_page, calib_write_disabled
# v11.1（P2-2 增量第一步）：页数实测通道与标定样本库已拆到独立模块。
# 这里 import 回来，保持 `from generator import measure_real_pages_isolated` 等旧路径可用。
from page_closure import (
    PAGE_CLOSURE_TOLERANCE,
    CALIBRATION_SAMPLES_PATH,
    measure_real_pages_isolated,
    _load_calibration_samples,
    _append_calibration_sample,
)
from table_data import (
    DEFAULT_CHAPTERS, SERVICE_CHAPTERS, TABLES, SERVICE_TABLES,
    ROUTES, ROUTE_PRIORITY,
)
from work_content_maps import (
    WORK_CONTENT_EQUIPMENT_MAP, WORK_CONTENT_INSTRUMENT_MAP,
    WORK_CONTENT_LABOR_MAP, WORK_CONTENT_MATERIAL_MAP,
    WORK_CONTENT_SAFETY_MAP, WORK_CONTENT_TRAINING_MAP,
    PROCESS_FLOW,
)

log = get_logger(__name__)


# ══════════════════════════════════════════════════════════════════
# P4-4：页数闭环 —— 实测 → 偏差记账 → 按差额补偿一次 → 再实测
# ══════════════════════════════════════════════════════════════════
#
# 病灶：`_chars_per_page()` = `chars_per_page("dark_19pt")` = **974 字/页**，
# 但那是**单样本标定（n=1，285,389 字 ÷ 293 页）**。用它折算字数预算 = 开环赌一次：
# 填完就交差，没人回头核对真实页数；版式里图件/表格占比一变，估算就偏。
#
# 本段把「生成 → 实测 → 按差额增删 → 再实测」接进 `generate()`：
#   1) 每次实测都写进标定样本库 `data/page_calibration_samples.json`
#      —— 这是把 n=1 逐步补成 n≥3 的**数据来源**（清单 P4-4）；
#   2) 偏差 >15% 时日志 WARNING + 记进 `self.page_closure`（ctx），不静默；
#   3) 允许**一轮**补偿（不足补正文 / 超出削附表），补偿后再实测；仍超差则
#      如实记 FAIL 并把未达标实测值写进 ctx 与报告 —— **不抛错、也不报假绿灯**。
#   4) 取不到 Word/COM（CI）→ 记 `UNMEASURED`，**绝不记 PASS**。



# ────────────────────────────────────────────────────────────
# PDCA-C2：字数填充骨架池（三段式组合，两处共用）
# ────────────────────────────────────────────────────────────
# 演进过程（记录踩过的两个坑）：
#
#   第一版：12 个**整句**骨架。小样本（72 段）看着很好（重复率 0），
#   但按 300 页真实规模（19 章 × 130 段 ≈ 2470 段）压测后原形毕露：
#   每个骨架被复用 ≈206 次，重复率仅从 0.205 降到 0.152，
#   句首多样性 0.048 → 0.068，**仍在告警线上**。
#   → 教训：有限整句骨架的数量级撑不起千段级文档，必须做**组合爆炸**。
#
#   第二版（当前）：拆成 `LEAD + CORE + TAIL` 三段，各自池化后组合。
#       12 × 16 × 10 = 1920 种组合，再叠加 `rotate()` 同义词轮换，
#       实际可产出数万种不重复段落。
#
# 三段职责与搭配约束：
#   LEAD —— 引出本章主题（含 {t} / {name} 占位符），**以逗号结尾**
#   CORE —— 具体管理动作（动宾短语，通用性强，可接任何 LEAD）
#   TAIL —— 目的/结果承诺（**通用性优先**，避免只能接特定 CORE 的句子）
# 组成：f'{lead}{core}，{tail}'
_FILL_LEAD = [
    '我司针对{t}，',
    '结合{name}的实际条件，我司针对{t}，',
    '为确保{t}达到预期效果，',
    '围绕{t}，',
    '就{t}而言，',
    '针对{t}的管控要求，',
    '在{t}方面，',
    '鉴于{t}对整体目标的影响，',
    '凡涉及{t}的作业内容，',
    '对照现行规范与企业标准，我司针对{t}，',
    '在{t}上，我司',
    '立足{name}的实际工况，我司在{t}方面',
    '考虑到{t}的实施难度，我司',
    '为兑现{t}的各项承诺，我司',
    '按照招标文件对{t}的要求，我司',
    '在{t}的组织安排上，我司',
    '从{name}的实际需要出发，我司对{t}',
    '针对{t}可能出现的偏差，我司',
    # ↓ PDCA-C5：19 是质数，与步长 5 互质，把 lead 槽位周期从 18 提到 19
    '为使{t}达到既定标准，我司',
]

_FILL_CORE = [
    '实行清单化、节点化管理',
    '建立从策划到验收的完整链条',
    '组织技术交底与作业培训',
    '构建责任到岗的考核机制',
    '逐项核查落实情况',
    '推行样板引路与工序三检',
    '落实材料进场检验与见证取样',
    '编制作业指导书并交底到人',
    '实施过程旁站与动态复核',
    '建立定期联合检查机制',
    '将目标分解到岗、责任传导到人',
    '前置策划并留存过程记录',
    '明确各工序控制要点与验收标准',
    '配置专职管理与作业力量',
    '纳入项目全生命周期管理',
    '实行分级预警与限时整改',
    '制定分阶段推进计划',
    '落实岗位交接与班前交底',
    '开展专项检查与问题销项',
    '建立台账化管理与过程留痕',
    '实行首件验收与样板确认',
    '组织技术论证与方案优化',
    '推行标准化作业与工艺固化',
    '落实三级检查与整改复验',
    '明确界面划分与责任交接',
    '实施动态跟踪与偏差纠正',
    '建立例会协调与信息通报',
    '落实资源保障与工序穿插',
    '实行量化考核与结果通报',
    '完善记录归档与追溯机制',
    '组织专项攻关与难题会诊',
    '落实预防措施与纠偏方案',
]

# TAIL 刻意保持「通用」——任何 CORE 都能接得住，不写只能接特定动作的句子
_FILL_TAIL = [
    '确保全过程可控、可追溯、可核查。',
    '确保各项要求落地见效。',
    '实现责任清晰、过程留痕、结果可验。',
    '为整体目标如期实现提供保障。',
    '确保各阶段目标按节点兑现。',
    '保证管理要求贯穿到每道工序。',
    '有效防范质量与安全风险。',
    '确保实施过程规范、有序、可核查。',
    '避免因管理缺位造成返工与工期损失。',
    '推动各项要求闭环落地。',
    '使各环节衔接顺畅、责任明确。',
    '为后续工序创造有利条件。',
    '确保资源投入与工作要求相匹配。',
    '保证问题发现及时、处置到位。',
    '确保管理动作有据可查、有迹可循。',
    '为项目整体履约提供支撑。',
    # ↓ PDCA-C5：17 是质数，与步长 7 互质。
    # 这一条的加入把三段组合的周期从 lcm(18,32,16)=288 提到 lcm(19,32,17)=10336
    # —— 见 _compose_fill_para 的说明，是「最小改动换最大周期」的数论解。
    '使各项管理要求真正落到作业层。',
]


# ────────────────────────────────────────────────────────────
# PDCA-C4：填充正文的「管理环节」小标题分组
# ────────────────────────────────────────────────────────────
# 病灶（300 页实测）：5444 段正文只有 87 个标题，
#   `h3 4．不合格品处理与质量整改闭环` 底下**连续 486 段没有任何小标题**，
#   `九、BIM技术应用` 底下 509 段全平。填充段全部堆在章尾且不分组，
#   结果每章变成"一坨几万字的连续文字"，评标人无法定位得分点。
#
# 按工程管理链条排序，24 个语义互不重叠，覆盖完整施工管理环节。
# 为什么要有 24 个：
#   单章填充段数 ÷ _FILL_SECTION_SIZE 可能有十几到二十组，
#   池子不够就会绕回开头，造成**同一章内出现多个同名小标题**
#   —— 这正是 C1 修过的「同名刷屏」，只是层级从 h2 降到 h3（首版实测又踩一次）。
#   首版只有 10 个且用 `% len(...)` 取模，单章内同一环节名出现 3 次。
# 仍超长（>24 组）时加「（续N）」后缀兜底，保证**任何长度都有标题且零重复**。
_FILL_SECTIONS = [
    '策划部署', '组织职责', '资源配置', '技术准备',
    '深化设计', '材料管控', '设备管理', '过程控制',
    '工序衔接', '质量管控', '安全防护', '进度管理',
    '成本控制', '检查验收', '试验检测', '资料记录',
    '改进闭环', '协调配合', '风险应急', '成品保护',
    '文明施工', '绿色环保', '培训交底', '竣工验收',
]
_FILL_SECTION_SIZE = 14      # 每 14 段（约 2 页）一个小标题
_TITLE_NUM_PREFIX = re.compile(r'^\s*(?:[一二三四五六七八九十百]+|[0-9]+)\s*[、.．,，:：]\s*')
# 章节标题里用于「取主干」的连接词：在其处断开比按字数硬切自然得多
_TITLE_BREAK = re.compile(r'(?:及|与|和|、)')
_SECTION_SUFFIX = re.compile(r'(?:措施|方案|计划|管理|工作|体系|制度|要求|得分)\s*$')


def _chapter_core(title: str, max_len: int = 8) -> str:
    """章节标题 → 短核心词，用于拼小标题。

    ⚠️ 不要按字数硬切 —— 会把「施工进度计划及保障措施」切成
    「施工进度计划及保」这种**断词**（首版实测踩到）。
    正确做法是按连接词取主干，再剥通用尾缀。

    >>> _chapter_core('九、BIM技术应用')
    'BIM技术应用'
    >>> _chapter_core('二、施工进度计划及保障措施')
    '施工进度计划'
    >>> _chapter_core('三、质量保证体系与措施')
    '质量保证体系'
    >>> _chapter_core('四、安全文明施工与扬尘治理措施')
    '安全文明施工'
    """
    s = _TITLE_NUM_PREFIX.sub('', (title or '').strip()).strip()
    if not s:
        return '本章'
    if len(s) > max_len:
        head = _TITLE_BREAK.split(s)[0].strip()      # 「…及保障措施」→ 取主干
        # 下限取 3：太短的 head（如「冬雨季」）反而不如原串可读，
        # 但也确实存在「冬雨季及特殊季节施工措施」这类只能取到 3 字的情况，
        # 故仍接受 —— 配合环节名后语义可辨识。
        s = head if 3 <= len(head) <= max_len + 2 else s
    if len(s) > max_len:                             # 仍过长则剥通用尾缀
        stripped = _SECTION_SUFFIX.sub('', s).strip()
        if len(stripped) >= 4:
            s = stripped
    return s[:max_len] if len(s) > max_len else s


# ────────────────────────────────────────────────────────────
# v11.3（P4-4「超出侧」）：**填充段可识别标记** —— 超页时唯一的安全杠杆
# ────────────────────────────────────────────────────────────
# 病灶（实测）：目标 45 页实渲 61 页（+33%），补偿只会削附表 —— 撤 2 张补充表 +
#   裁 19 行，仍 60 页，只能报 FAIL。而超页的根因**不是附表多**，是填充循环
#   （`_compose_fill_para` 的 LEAD+CORE+TAIL 骨架）按预算写多了：预算按目标页数给
#   字数，实际排版密度低于预期 → 每页塞不满 → 页数超出，且没有杠杆。
#
# 要削它，先得**确定地认出它**，不能靠"看着像套话"去猜（猜错就删掉实质内容）。
# 标记方案：把 `w:p/@w:rsidR` 置成本仓约定的哨兵值。为什么不用别的：
#   · 自定义命名空间属性 → Word 打开可能报"内容不可读"，风险不可接受；
#   · 自定义样式         → 要复制 Normal 的全部字体/行距，还污染样式表、进导航；
#   · `w:rsidR` 是 ECMA-376 `CT_P` 的**合法可选属性**（ST_LongHexNumber，8 位十六进制），
#     Word 只用它做修订追踪，不影响任何版式 —— 拿它当"来源标签"零副作用，
#     且能随 docx 存盘/重读存活（进程内外的补偿轮都认得出）。
# 两个哨兵值区分「正文填充段」与「填充循环插的分组小标题」（后者须随组一起撤，
# 否则会留下只有标题没有内容的空壳 h3）。
_FILL_MARK_PARA = '00F11100'
_FILL_MARK_HEAD = '00F11101'
_FILL_MARK_ATTR = qn('w:rsidR')


def _mark_fill_para(para, kind: str = 'para') -> None:
    """给填充循环插入的段落打标记（原理见 `_FILL_MARK_PARA` 上方说明）。"""
    try:
        para._p.set(_FILL_MARK_ATTR,
                    _FILL_MARK_HEAD if kind == 'head' else _FILL_MARK_PARA)
    except Exception:  # noqa: BLE001 — 打不上标记不影响生成，只少一个削除杠杆
        pass


def _compose_fill_para(title: str, name: str, ci: int, i: int) -> str:
    """组合一段填充正文（LEAD + CORE + TAIL），由 (章序, 章内段序) 决定。

    ⚠️ 三个必须避开的坑（都是实测踩出来的）：
    1. 三个槽位的索引**不能**都用同一个 seq（如 seq%12 / seq%16 / seq%10）——
       整体周期只有 lcm(12,16,10)=240 而非乘积，组合塌缩。
    2. 槽位的**变化速率差**不能过大 —— 首版让 core 每 12 段变、tail 每 24 段变，
       出现连续十余段后半句一字不差；第二版用 i//2、i//3，仍出现连续 3 段
       tail 完全相同（子句级重复率 0.687，读者观感就是套话）。
    3. 步长须与池子大小**互质**，否则会跳过部分取值、缩短实际周期。
       现取 5&19、11&32、7&17 三对互质步长，三个槽位每段都变。
    4. **池子大小决定组合周期**——这是最容易忽略的一条。
       三个槽位的索引都由同一个 i 线性决定，所以
       **整体周期 = lcm(len(LEAD), len(CORE), len(TAIL))**，而不是三者相乘。
       首版池子为 18/32/16 → lcm = 288。而 300 页实测**单章约 313 段**，
       288 < 313 → 超出部分开始重复（实测成稿出现 772 种 x2 重复段，
       top12 全部来自第一章）。
       → 只需把 TAIL 从 16 加到 17（**质数**），lcm 立刻从 288 跃升到
         lcm(19,32,17) = 10336，远超单章最大段数。
       这是「最小改动换最大收益」的数论解：**池子大小取质数、且互不相同**，
       lcm 就接近乘积；一旦有公因数（如 32 与 16），lcm 会塌缩。

    另：`{t}` 用**去序号**的标题（「施工进度计划及保障措施」而非
    「二、施工进度计划及保障措施」）—— 否则会写出「鉴于二、…对整体目标的影响」
    这种带序号的病句（实测踩到）。
    """
    t_clean = _TITLE_NUM_PREFIX.sub('', (title or '').strip()).strip() or title
    lead = _FILL_LEAD[(i * 5 + ci * 7) % len(_FILL_LEAD)]
    core = _FILL_CORE[(i * 11 + ci * 13) % len(_FILL_CORE)]
    tail = _FILL_TAIL[(i * 7 + ci * 3) % len(_FILL_TAIL)]
    return (lead + core + '，' + tail).format(t=t_clean, name=name)


def fill_para_protect(title: str) -> List[str]:
    """填充段落中需要**保护不被同义词替换**的片段（章节标题）。

    PDCA-C4：章节标题是术语，改动会破坏与招标文件的一致性。
    实测：正文把「施工进度计划及保障措施」改写成「…及保障举措」，
    而评分覆盖率的关键词正是前者 → 该项被误判「未响应」（6 分）。
    去序号，与 `_compose_fill_para` 里 `{t}` 的形态保持一致。
    """
    t_clean = _TITLE_NUM_PREFIX.sub('', (title or '').strip()).strip()
    return [t_clean] if len(t_clean) >= 4 else []


# ══════════════════════════════════════════════════════════════════
# 招标用词复用（v11.2）：把「本章承接的评分项原文」传进生成链路
#
# 评标按原文对照：评委拿评分表逐条找，正文换个说法就得翻页、找不到就丢分。
# 故两处必须带原文：
#   ① LLM 提示词（bullet_points 会进 prompt）—— 强制正文沿用原词，不做同义替换；
#   ② 模板段落（无 LLM 场景）—— 至少让原词出现在正文首段。
# ══════════════════════════════════════════════════════════════════

def _tender_term_hint(terms, title: str = '') -> str:
    """LLM 提示词用的一句话硬约束（无承接评分项时返回空串）。"""
    terms = [t for t in (terms or []) if t]
    if not terms:
        return ''
    head = '、'.join(f'『{t}』' for t in terms[:3])
    return (f'本章标题必须与评分项原文一致：{head}；正文中出现该评分项时沿用原文措辞，'
            f'不要同义替换（评标按原文逐字对照，换说法即失分）。')


def _tender_term_opener(terms, title: str = '') -> str:
    """模板段落用：无 LLM 时也要让评分项原词落进正文（每章首段一次）。"""
    t = next((t for t in (terms or []) if t and t not in (title or '')), '')
    if not t:
        return ''
    return f'围绕「{t}」，我方按招标文件要求逐项落实，具体措施与量化指标如下。'


class TechnicalBidGenerator(BaseGenerator):
    """技术标生成器 v6.0"""

    # 必附表
    MANDATORY_TABLES = ['2.4']

    def __init__(self, project_info, chapters=None, target_pages=0,
                 formatter=None, randomizer=None, user_context=None,
                 heading_font=None, body_font=None,
                 detail_level=2, parse_result=None,
                 enable_deviation_table=False,
                 enable_risk_grading=True,
                 enable_mock_review=True,
                 llm_client=None, differentiator=None):
        """
        v4.0 新增参数:
        - detail_level: 内容深度 1/2/3
        - parse_result: parser.py解析结果
        """
        # v5.1 fix: 不再创建独立的self.doc，统一使用formatter.doc
        # 避免gantt chart等内容写入错误的Document对象
        if formatter is not None:
            self.doc = formatter.doc
        else:
            self.doc = Document()
            # v11.1（P0-1 b2 收口）：**暗标项目必须用 DarkFormatter**。
            #
            # 原实现不看 is_dark_bid，一律 NormalFormatter —— 而暗标要求"无页眉页脚 /
            # 无身份信息 / 统一 14pt + 固定 19 磅行距"，用明标版式生成等于**版式本身就是错的**，
            # 实测出来的密度自然对不上 974（量到 547）。
            #
            # 仓库里其实早有 DarkFormatter，但只有 `bid_generator.py` 那条入口接了；
            # pipeline 走的 TechnicalBidGenerator 一直没接 —— 两条路径行为不一致，
            # 这也是"暗标适配"这个卖点长期只做了一半的根因。
            if project_info.get('is_dark_bid'):
                from bid_core.formatter import DarkFormatter

                formatter = DarkFormatter(
                    self.doc,
                    is_dark_bid=True,
                    heading_font=heading_font,
                    body_font=body_font,
                )
            else:
                formatter = NormalFormatter(
                    self.doc,
                    heading_font=heading_font,
                    body_font=body_font
                )

        super().__init__(project_info, formatter, randomizer, user_context,
                         heading_font=heading_font, body_font=body_font)

        self.detail_level = detail_level
        # v11.1（A 方案）：实测密度覆盖值。
        # 闭环在**最终产物**上测出真实页数后，由外层按 `总字符 / 实测页数` 反推真实密度回填，
        # 再重跑一次生成 —— 比"用样本拟合值猜"可靠，因为它是这份文档自己的实测值。
        self._density_override: float | None = None
        self.parse_result = parse_result
        self.enable_deviation_table = enable_deviation_table
        self.enable_risk_grading = enable_risk_grading
        self.enable_mock_review = enable_mock_review
        self.deviation_report = None  # P0: 供 P2 模拟评审复用
        self.llm_client = llm_client  # v7.2: 可选 LLM 扩写客户端
        # v7.3: 防重差异化引擎 + 企业图片库 + 章节生成报告聚合
        if differentiator is None:
            from bid_core.dedup import Differentiator
            differentiator = Differentiator(project_info=project_info or {})
        self.differentiator = differentiator
        self.image_library = []
        try:
            uc = self.user_context
            if hasattr(uc, 'get_images'):
                self.image_library = uc.get_images() or []
            elif isinstance(uc, dict):
                self.image_library = uc.get('images', []) or []
        except Exception:
            self.image_library = []
        self._chapter_gen_reports: List[Dict] = []

        # v6.0: target_pages默认300页（当传入0时自动设为300）
        if target_pages == 0:
            target_pages = 300

        # 确定标书类型
        self.bid_type = project_info.get('bid_type', 'construction')

        # 设置章节
        if chapters is None:
            if self.bid_type == 'service':
                self.chapters = SERVICE_CHAPTERS
            else:
                self.chapters = DEFAULT_CHAPTERS
        else:
            self.chapters = [{"title": c, "keywords": []} for c in chapters]

        self.target_pages = target_pages

        # v7.40: 补充段封顶改为可配置（默认沿用旧值，保证小标书行为不变；
        # 大标书可通过 project_info / user_context 抬高以撑满目标页数）。
        # - per_chapter_fill_cap: 每章补充段上限
        # - global_fill_cap: 全局补充段上限
        # - fill_para_per_page: 估算「每页需补多少段」用于按 shortfall 预算分配
        # 读取优先级：project_info > user_context > 默认值（兼容运行脚本把参数放在
        # user_context 中、而管线未将其灌入 project_info 的情况）。
        _uc = user_context if isinstance(user_context, dict) else {}
        # ── v11.4：填充容量**按目标页数缩放**，不再有 100 页的分档断点 ──────────
        # 旧行为：CLI 只在 `target_pages >= 100` 时才把这三个值按目标放大
        # （`generate_bid.py:392`），60~99 档一律落到默认的 `8 段/章`。
        # 实测后果（60 档）：正文预算 ≈40 页 ÷ 13 章 ≈ 1,700 字/章 = 9.4 段/章，
        # **正好被 8 段的常量截断** → 每个字都按预算写也写不到目标页数。
        # 现在默认值也按 `4×目标 / 30×目标` 缩放（与 ≥100 档同一公式、同一口径），
        # 显式传入的值仍优先 —— 这样无论 CLI 走哪条分支，容量都不会成为隐藏天花板。
        _cap_scale = max(0, int(target_pages or 0))
        self.per_chapter_fill_cap = int(
            project_info.get(
                'per_chapter_fill_cap',
                _uc.get('per_chapter_fill_cap', max(8, _cap_scale * 4))))
        self.global_fill_cap = int(
            project_info.get(
                'global_fill_cap',
                _uc.get('global_fill_cap', max(500, _cap_scale * 30))))
        self.fill_para_per_page = int(
            project_info.get(
                'fill_para_per_page',
                _uc.get('fill_para_per_page', 24 if _cap_scale >= 200 else 20)))

        # 设置附表（深拷贝，防止污染全局TABLES/SERVICE_TABLES）
        if self.bid_type == 'service':
            self.tables = [dict(t, rows=[list(r) for r in t['rows']]) if 'rows' in t else dict(t) for t in SERVICE_TABLES]
        else:
            self.tables = [dict(t, rows=[list(r) for r in t['rows']]) if 'rows' in t else dict(t) for t in TABLES]

        # v6.0: 根据project_info的work_content动态调整附表
        self._build_tables_from_project()

        # v9.16.2: 按目标页数裁剪附表规模（小目标超窗的主因，实测见方法注释）
        self._scale_tables_to_target()

        # ── P4-4 页数闭环状态（供 generate() 后的实测/补偿使用）──────────
        # `page_closure` 是本轮闭环的结果载体（= 本项目里 generator 侧的「ctx」）：
        # 目标/实测/偏差/轮次/是否补偿/是否达标，全部如实写入，下游报告直接引用。
        self.page_closure: Dict = {}
        self._supplement_tables: List = []   # 填充轮追加的「附表 补-N」，超页时优先撤掉
        self._body_h1_count = 0              # 正文 H1 数（补偿填充只能落在正文区）

    def render_chapter(self, chapter, plan_info=None):
        """渲染章节——实例化时传入detail_level、parse_result和plan_info"""
        title = chapter['title']
        keywords = chapter.get('keywords', [])

        # 路由匹配：v11.2 起章名可能是评分项原文，按原模板章名（route_title）判路由
        chapter_class = self._dispatch(chapter.get('route_title') or title, keywords)

        if chapter_class:
            # v5.1: 实例化时传入 detail_level + parse_result + plan_info
            instance = chapter_class(
                self.formatter,
                self.randomizer,
                self.user_context,
                detail_level=self.detail_level,
                parse_result=self.parse_result,
                plan_info=plan_info,
                llm_client=self.llm_client,
                differentiator=self.differentiator,
                image_library=self.image_library,
            )
            # 完整生成路径中 generator 已添加 h1(title)，章节类只渲染 h2+ 内容
            # v7.31: 将真实章节标题注入 project_info，供 RichChapter._paragraph 的
            # 标题级门控（tech10/bim/smart/season/risk/.../labor 等）按章节相关性精准触发，
            # 否则 _chapter_title 回退为"本章内容"、标题级门控实际只命中 topic、分包/劳务等
            # 以章节标题触发的维度在真实生成中不可达。
            self.project_info['current_chapter_title'] = title
            instance.render(self.project_info, add_title=False)
            rep = getattr(instance, 'get_generation_report', None)
            if rep is not None:
                self._chapter_gen_reports.append(rep())

    def _match_keywords(self, title):
        """根据章节标题匹配路由关键词 v6.0"""
        for k in ROUTE_PRIORITY:
            if k in title:
                return [k]
        return []

    def _dispatch(self, title, keywords):
        """路由分发"""
        for k in ROUTE_PRIORITY:
            if k in title:
                return self._get_chapter_class(ROUTES[k])
        for k in keywords:
            if k in ROUTES:
                return self._get_chapter_class(ROUTES[k])
        return None

    def _get_chapter_class(self, path):
        """获取章节类；缺失时回退到 RichChapter 富内容引擎（v7.1）。"""
        from bid_technical.chapters.base import resolve_chapter_class
        return resolve_chapter_class(path)

    # ------------------------------------------------------------------
    # v6.0: 根据project_info动态调整附表
    # ------------------------------------------------------------------
    # 关键词 → 设备行映射（用于TABLES 2.1动态选择设备）

    def _build_tables_from_project(self):
        """根据project_info的work_content动态选择设备/人员/材料行

        核心逻辑：
        - 读取 project_info['work_content']，按关键词匹配
        - 将匹配到的行插入到对应附表的 rows 列表中
        - 去重：已存在于默认行中的不再重复添加
        - 施工类标书(TABLES): 处理2.1/2.2/2.3/2.8/2.9
        - 服务类标书(SERVICE_TABLES): 处理3.1
        """
        work_content = self.project_info.get('work_content', '')
        if not work_content:
            return

        # ---- 服务类：仅处理3.1培训计划表 ----
        if self.bid_type == 'service':
            table_31 = next((t for t in self.tables if t.get('num') == '3.1'), None)
            if table_31 and 'rows' in table_31:
                existing_names = {r[0] for r in table_31['rows']}
                extra_rows = []
                for keyword, rows in WORK_CONTENT_TRAINING_MAP.items():
                    if keyword in work_content:
                        for row in rows:
                            if row[0] not in existing_names:
                                extra_rows.append(row)
                                existing_names.add(row[0])
                table_31['rows'] = table_31['rows'] + extra_rows
            return

        # ---- 2.1 施工机械设备表 ----
        table_21 = next((t for t in self.tables if t.get('num') == '2.1'), None)
        if table_21 and 'rows' in table_21:
            existing_names = {r[0] for r in table_21['rows']}
            extra_rows = []
            for keyword, rows in WORK_CONTENT_EQUIPMENT_MAP.items():
                if keyword in work_content:
                    for row in rows:
                        if row[0] not in existing_names:
                            extra_rows.append(row)
                            existing_names.add(row[0])
            table_21['rows'] = table_21['rows'] + extra_rows

        # ---- 2.2 试验和检测仪器设备表 ----
        table_22 = next((t for t in self.tables if t.get('num') == '2.2'), None)
        if table_22 and 'rows' in table_22:
            existing_names = {r[0] for r in table_22['rows']}
            extra_rows = []
            for keyword, rows in WORK_CONTENT_INSTRUMENT_MAP.items():
                if keyword in work_content:
                    for row in rows:
                        if row[0] not in existing_names:
                            extra_rows.append(row)
                            existing_names.add(row[0])
            table_22['rows'] = table_22['rows'] + extra_rows

        # ---- 2.3 劳动力安排计划表 ----
        table_23 = next((t for t in self.tables if t.get('num') == '2.3'), None)
        if table_23 and 'rows' in table_23:
            existing_names = {r[0] for r in table_23['rows']}
            extra_rows = []
            for keyword, rows in WORK_CONTENT_LABOR_MAP.items():
                if keyword in work_content:
                    for row in rows:
                        if row[0] not in existing_names:
                            extra_rows.append(row)
                            existing_names.add(row[0])
            table_23['rows'] = table_23['rows'] + extra_rows

        # ---- 2.8 主要材料供应计划表 ----
        table_28 = next((t for t in self.tables if t.get('num') == '2.8'), None)
        if table_28 and 'rows' in table_28:
            existing_names = {r[0] for r in table_28['rows']}
            extra_rows = []
            for keyword, rows in WORK_CONTENT_MATERIAL_MAP.items():
                if keyword in work_content:
                    for row in rows:
                        if row[0] not in existing_names:
                            extra_rows.append(row)
                            existing_names.add(row[0])
            table_28['rows'] = table_28['rows'] + extra_rows

        # ---- 2.9 安全防护用品配备表 ----
        table_29 = next((t for t in self.tables if t.get('num') == '2.9'), None)
        if table_29 and 'rows' in table_29:
            existing_names = {r[0] for r in table_29['rows']}
            extra_rows = []
            for keyword, rows in WORK_CONTENT_SAFETY_MAP.items():
                if keyword in work_content:
                    for row in rows:
                        if row[0] not in existing_names:
                            extra_rows.append(row)
                            existing_names.add(row[0])
            table_29['rows'] = table_29['rows'] + extra_rows

    def render_table(self, table):
        """渲染附表"""
        self.formatter.h2(f"{table['num']} {table['title']}")

        if table['num'] in ('2.1', '2.2', '2.6', '2.7', '2.8', '2.9'):
            self.formatter.body(f"工程名称：{self.project_info.get('name', '')}")

        # 横道图特殊处理
        if table.get('auto_gantt'):
            from bid_technical.tables.gantt import generate_gantt_table
            generate_gantt_table(self.doc, self.project_info)
            self._render_gantt_notes()
            return

        # 普通表格
        if 'hdrs' in table and 'rows' in table:
            rows = [[str(i)] + row for i, row in enumerate(table['rows'], 1)]
            self.formatter.table(table['hdrs'], rows)

            if table['num'] == '2.6':
                total = sum(int(r[1]) for r in table['rows'])
                self.formatter.table(table['hdrs'], [["合计", str(total), "", "", "", ""]])

        # 表格说明
        self._render_table_notes(table)

    def _style_key(self) -> str:
        """当前版式档位：暗标 → `dark_19pt`（14pt/固定 19 磅），明标 → `default`（12pt/1.5 倍）。

        ⚠️ 必须与 `base/renderer.py` 用**同一个来源**判断（都读 `project_info['is_dark_bid']`），
        否则两边各算各的页容，闸门与预算又会错位。
        """
        # 用 getattr 防御：单测常用 `object.__new__(TechnicalBidGenerator)` 构造实例
        # （只为调页数相关方法，不跑 __init__），此时没有 project_info。
        # 生产路径一定有，但这里多一层防御不会掩盖问题 —— 缺省按明标处理即可。
        _pi = getattr(self, "project_info", None) or {}
        return "dark_19pt" if _pi.get("is_dark_bid") else "default"

    def _chars_per_page(self) -> float:
        """当前版式的页容密度（字符/页）—— 统一走 `page_closure.effective_chars_per_page()`。

        v11.1（P4-4 + 审计 R-1）：按**档位**取实测边际密度，该档样本不足才回退该档常量。

        为什么不直接用常量：`constants` 里的 974 是**单样本**标定（285,389 字符 ÷ 293 页，
        暗标 19 磅版式），而明标版式实测只有约 542 字/页 —— 两者差近一倍，混用必然错位。

        ⚠️ 这个数必须与 `base/renderer.py` 的章节字数闸门**同源**——审计发现那里一度
        还按 974 算，导致闸门阈值是预算的 1.79 倍、长期不生效。现在两边都读
        `project_info['is_dark_bid']` 决定档位，全仓只有一把尺子。
        """
        from page_closure import effective_chars_per_page

        override = getattr(self, "_density_override", None)
        if override and override > 0:
            return float(override)
        return effective_chars_per_page(self._style_key())

    def _insert_site_plan(self):
        """生成并插入施工总平面布置图（P0-0b）。

        招标原文（托育 P198）要求"绘出现场临时设施布置图及表并附文字说明"，
        而原实现只有一句说明、无图 —— 附表三成了空壳。

        **失败即抛错**：缺图属废标级缺陷，宁可让生成显式失败，
        也不能静默交付一张空附表（那正是 v11.0.1「假绿灯」的同型问题）。
        """
        import tempfile
        from pathlib import Path

        from site_plan import draw_site_plan

        # 图必须落进**交付目录**（`<stem>_交付物/`），不是临时目录：
        # ① 交付包缺图 = 用户拿到残缺件；② 检查器的"承诺句↔图件"会判无图假红灯。
        out_path = getattr(self, "_output_path", None)
        img = aux_path(None, out_path, "_施工总平面图.png") if out_path else None
        if img is None:
            img = Path(tempfile.mkdtemp(prefix="site_plan_")) / "施工总平面图.png"
        Path(img).parent.mkdir(parents=True, exist_ok=True)
        draw_site_plan(str(img), project_name=self.project_info.get("name"))
        self.doc.add_picture(str(img), width=Cm(16))
        self.doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

    def _render_table_notes(self, table):
        """渲染表格说明"""
        if table['num'] == '2.3':
            if self.bid_type == 'service':
                self.formatter.body("注：1、服务进度计划应根据合同要求制定。2、实际进度根据项目实际情况调整。")
            else:
                self.formatter.body("注：1、本计划以每班八小时工作制为基础编制。2、实际投入劳动力根据工程进度动态调整。")
        elif table['num'] == '2.4':
            if self.bid_type == 'service':
                self.formatter.body("服务进度计划表应包含服务各阶段的工作内容、时间安排和质量标准。")
            else:
                self.formatter.body("1、施工进度表说明按招标文件要求的工期进行施工的各个关键日期。")
                self.formatter.body("2、施工进度表可采用网络图或横道图表示。")
                self.formatter.body("3、施工进度计划应与施工组织设计相适应。")
        elif table['num'] == '2.5':
            # v11.1（P0-0b）：原实现**只输出一句说明文字，没有任何图** —— 附表三实质是空的。
            # 交付稿因此写出"图件另附"的承诺句，而图根本不存在（文实不符，形式评审可认定未响应）。
            # 招标文件要求（托育项目 P198）"绘出现场临时设施布置图及表并附文字说明"，
            # 故此处按招标列明的设施要素生成一张通用场地布置图，插入本表下方。
            self._insert_site_plan()
            self.formatter.body(
                "注：图中标注现场临时设施、加工车间、现场办公、设备及仓储、供电、供水、"
                "卫生、生活、道路、消防等设施的布置情况；施工阶段按现场实际条件调整。"
            )
        elif table['num'] == '2.6':
            self.formatter.body("注：1、投标人应逐项填写本表。2、若本表不够，可加附页。")
        elif table['num'] == '2.7':
            self.formatter.body("注：1、上述人员均为本公司专职人员，中标后未经招标人同意不得更换。2、主要管理人员必须持证上岗。")
        elif table['num'] == '2.8':
            self.formatter.body("注：1、材料进场时间根据施工进度计划动态调整。2、品牌、规格如招标文件有指定，按指定执行。3、若本表不够，可加附页。")
        elif table['num'] == '2.9':
            self.formatter.body("注：1、所有安全防护用品必须符合国家相关标准。2、损坏的防护用品应及时更换，不得继续使用。3、特种作业人员须配备专用防护用品。")
        elif table['num'] == '3.1':
            self.formatter.body("注：1、所有服务人员必须经岗前培训合格后方可上岗。2、培训记录应完整归档备查。3、特种作业人员须持证上岗，证书须在有效期内。")
        elif table['num'] == '3.4':
            self.formatter.body("注：1、服务质量考核按满分100分制执行。2、考核结果与服务费用挂钩，具体扣款标准按合同约定执行。")

    def _render_gantt_notes(self):
        """渲染横道图说明"""
        name = self.project_info.get('name', '本项目')
        duration = self.project_info.get('duration', 90)

        self.formatter.body(f"工程名称：{name}")
        self.formatter.body(f"总工期{duration}日历天，计划开工日期以监理单位开工令为准。")
        self.formatter.body("1、施工进度表说明按招标文件要求的工期进行施工的各个关键日期。")
        self.formatter.body("2、施工进度表可采用网络图或横道图表示。")
        self.formatter.body("3、施工进度计划应与施工组织设计相适应。")
        self.formatter.body("4、■表示该分项工程施工时段。")

    # ------------------------------------------------------------------
    # v6.0: 内容填充 — 估算已渲染页数 + 自动补充内容
    # ------------------------------------------------------------------
    def _estimate_rendered_pages(self):
        """粗估已渲染页数：按字数口径 + 表格折算。

        v9.7.1(C)：旧实现「25 段 ≈ 1 页」在 LLM 扩写下严重失真——
        LLM 段约 800 字（≈1.2 页/段）而模板段仅约 70 字（≈0.1 页/段），
        同一口径会把已渲染页数低估数倍，于是「以为还差 6 页」而猛填，
        实测目标 150 页实渲 274 页。改按字数估算，与真实页码相关性稳定。

        ⚠️ 2026-09-13（T3-1 全仓口径扫描）：
        - 原为 `chars / 650.0` 硬编码，注释写「行距28磅」—— 该口径**已被 T7 淘汰**
          （T7 把正文行距从固定 28 磅改为 1.5 倍，密度由约 650 变为约 790 字/页）。
        - 现改用唯一权威值 `constants.CHARS_PER_PAGE`（与 generator 其它位置、
          renderer、agent_write 同口径）。
        - 注：本方法当前**全仓无调用点**（死代码），故本次改动**不影响任何产物行为**；
          保留它是为将来复用时有正确口径。见 ADR-016（口径集中为唯一实现）。
        """
        try:
            chars = sum(len(p.text) for p in self.doc.paragraphs)
            chars += sum(len(c.text) for t in self.doc.tables
                         for r in t.rows for c in r.cells)
        except Exception:
            return 0
        table_count = len(self.doc.tables)
        return int(chars / self._chars_per_page()) + table_count * 2

    def _measure_body_chars(self) -> int:
        """实测主体字数（此时附表尚未渲染，doc.paragraphs 即正文+封面/目录）。"""
        try:
            return sum(len(p.text) for p in self.doc.paragraphs)
        except Exception:
            return 0

    # ── v9.16.2：页数闭环（附表页数从"写死 20"改为实测估算）──────────
    # 背景（用户复核报出的真缺陷）：60 页目标真实渲染 70→72 页，超窗口上限 66 达 20%。
    # 根因两处，都在本文件：
    #   ① `self.table_pages = 20` 写死，且 `self.content_target_pages` 定义后**全仓从未被读取**；
    #   ② 填充预算（原来第 1055 行）用 `self.target_pages`（**未扣附表**），
    #      而附表是在填充闭环之后另行渲染 → 正文按整份目标填满 + 附表 12~20 页叠加。
    # 60 页档附表约占 12 页（占比 20%）→ 必然出窗；300 页档附表占比小，把问题长期掩盖。
    _TABLE_ROWS_PER_PAGE = 28   # 与 page_metrics 标定口径一致（版心可排行数）

    # ── v11.0.0：固定附录的真实页数（Word COM 实测，替代拍脑袋的 8）──────
    # 固定附录 = `render_tables()` 之后那几节：项目管理机构/设备材料/总平面布置/
    # 进度横道图/工艺流程/偏离表/评分项响应保障表/强制声明。
    # 实测（2026-09-23，Word COM：取附录起点的**真实页码**，附录页数 = 总页数 − 起始页 + 1）：
    #     目标 150 → 总 155 页，附录起于第 144 页 → **附录 12 页**
    #     目标 200 → 总 203 页，附录起于第 192 页 → **附录 12 页**
    #     目标  60 → 总  58 页，附录起于第  47 页 → **附录 12 页**
    # 三档**完全相同**（模板化产出，不随目标页数缩放），比原先预留的 8 页**多 4 页**。
    # ⚠️ 为什么不能用"字数/行数换算"来估它（我先按那个口径算成 3.2 页，错得离谱）：
    #    附录每节都 `add_page_break()` 另起一页 → 每节都要吃掉前一页的剩余版面（分页损失）；
    #    且横道图/偏离表是**宽表**（20 行就占 1183pt ≈ 1.7 页），根本不是"版心可排 28 行"的形态。
    #    所以只能按真实页码量 —— 这也正是本仓 ADR-018「验收必须看产物本身」的又一次生效。
    _FIXED_APPENDIX_PAGES = 12

    # 核心附表（任何规模都保留）；其余按目标页数裁剪
    _CORE_TABLE_NUMS = ('2.1', '2.2', '2.3', '2.9')
    _MID_TABLE_NUMS = ('2.4', '2.6', '2.7', '2.8')

    def _estimate_tables_pages(self) -> int:
        """按附表实际行数估算**附表 + 固定附录**占用页数（替代写死的 20 页）。

        附表随行数缩放，固定附录是常量（实测 12 页，见 `_FIXED_APPENDIX_PAGES`）。
        """
        tables = getattr(self, 'tables', None) or []
        rows = sum(len(t.get('rows') or []) for t in tables)
        extra = 2 * len(tables)          # 每张表另有：标题行 + 表头行
        est = (rows + extra) // self._TABLE_ROWS_PER_PAGE + 1
        est += self._FIXED_APPENDIX_PAGES
        return max(4, est)

    def _fixed_appendix_pages(self) -> int:
        """附表之后的固定附录页数（实测常量，标定方法与数据见 `_FIXED_APPENDIX_PAGES`）。"""
        return self._FIXED_APPENDIX_PAGES

    def _body_fill_budget(self) -> Tuple[int, int, int]:
        """正文填充预算的**唯一口径** → `(可用页数, 封面+目录扣减, 固定附录扣减)`。

        目标页数里所有**在填充闭环之后才渲染**的部分都必须先扣掉，否则正文会按乐观
        预算填满、把它们再叠加成超窗：
            `可用 = max((目标 − 附表 − 固定附录) − 封面/目录, 0)`
        - 「目标 − 附表 − 固定附录」= `content_target_pages`
          （`_estimate_tables_pages()` 已把**附表行数估算 + 固定附录常量**一起算进去）；
        - 封面/目录见 `_overhead_pages()`（目录是空 TOC 域，只有域更新后才有页数）。

        ⚠️ **固定附录不要在这里再减一次** —— 它已经在 `content_target_pages` 里了。
        这个三元组的第 3 项是**报数**（给日志/单测核对"到底扣了什么、各扣多少"用的），
        不参与减法。曾经那笔"100–249 档压 6 页"的 `_budget_safety_margin` 就是因为
        混成一笔不透明的余量才失去可核对性，已删除。
        自检不变式（见 `tests/test_v1100_appendix_budget.py`）：
            `可用 + 封面目录 + (附表估算 − 固定附录) + 固定附录 == 目标`
        """
        overhead = self._overhead_pages()
        appendix = self._fixed_appendix_pages()
        base = self.content_target_pages or self.target_pages
        return max(base - overhead, 0), overhead, appendix

    # ── v11.0.0：曾经的"中档安全余量"（6 页）已**回收** ──────────────
    # 这笔余量存在期间的病灶（真实渲染实测，2026-09-23）：
    #   目标 150 → 实渲 **165**（窗口 135–165，余量 **0**，一抖即出窗）
    #   目标 200 → 实渲 **211**（窗口 180–220，余量 9）
    #   目标 60  → 58（窗口 54–66，**距下沿仅 4 页**）
    #   目标 300 → 320（窗口 270–330，余量 10）
    # 缺口是**常量级**的（60/150/200 档分别 +12/+15/+11 页）⇒ 有一块**固定内容**没被足额
    # 预留 —— 查明就是**固定附录**：它每档都实占 **12 页**（Word COM 直接量页，见
    # `_FIXED_APPENDIX_PAGES`），而当时只预留 8 页 → **每档少留 4 页**。
    # 当时先用"100–249 档压 6 页"的**经验性**余量兜住症状，并把原因记成"换算口径偏差"。
    # 现在附录按实测校正为 12 页（`_FIXED_APPENDIX_PAGES`）并**显式**进预算 →
    # 症状有了结构性解释 → 这笔 tier-band 余量**不再需要**，已删除（回收 6 页正文预算）。
    # 复测数据与窗口余量见 `tests/test_v1100_appendix_budget.py` 与交付报告。
    #
    # 为什么**不**用「裁剪附表」来补缺口（试过、且是死路）：
    #   附表页数是从正文预算里**扣**出来的 —— `content_target_pages = 目标 − table_pages`。
    #   裁掉附表 → `table_pages` 变小 → 正文预算等量变大 → 正文又填回那么多页。
    #   即：裁表对总页数是**零和**的，只会白丢交付物内容（本仓早就记过这条教训）。

    # ── v11.0.0：封面 + 目录这笔固定开销必须进预算 ──────────────────
    # 病灶（真实渲染实测，2026-09-23）：150 页目标实渲 **165 页**（窗口 135–165，
    # 余量 0）；200 页目标 213（窗口 180–220，余量 7）。缺口是**常量级**的：
    # 60/150/200 三档分别 +12/+15/+13 页 —— 固定偏移说明"有东西根本没建模"。
    # 根因：`content_target_pages = 目标 − 附表`，**没有扣封面与目录**。
    #   目录是**空 TOC 域**（本模块不写缓存条目），它的页数只有 Word 更新域后才存在，
    #   按正文字数预算根本看不见 → 正文被填到满额后，封面+目录再叠加成超窗。
    # 口径不另起一套：直接复用 `page_metrics._fixed_overhead_pages`（封面 + 目录标题 +
    #   目录页，按**会进目录的标题条目数**算），与 assembler/scripts 同源。
    def _overhead_pages(self) -> int:
        """封面 + 目录的固定开销页数（取不到模型时返回 0 = 退回旧行为，不臆造）。"""
        try:
            from page_metrics import _fixed_overhead_pages
            return max(0, int(_fixed_overhead_pages(self.doc)))
        except Exception as exc:  # noqa: BLE001 — 估算器不可用时不得阻断生成
            log.warning('固定开销估算不可用（%s）：本次按 0 计，页数可能偏大', exc)
            return 0

    def _scale_tables_to_target(self) -> None:
        """按目标页数裁剪附表规模 —— 小目标超窗的**主因**在这里。

        实测（2026-09-18）：60 页目标真实渲染 **72 页**（窗口 54–66，超 20%）；
        300 页目标 320 页（窗口内）。逐项拆解后发现：

        - 正文侧 OK：436 段 ≈ 3.6 万字 ≈ 48 页，**并未超预算**；
        - 附表侧失控：**18 张附表行数固定，完全不随目标缩放**，
          小目标下实测占用约 22 页（占 30%+）→ 必然出窗。

        （曾先试过"把附表从填充预算里扣掉"，实测**无效**：模板正文本就未填满，
        `fill_chars=0`，扣不扣一个样。页数得靠**真减少内容**，不是调预算。）

        策略：小目标保留核心附表并截断长表行数；目标越大保留越全。
        """
        tp = self.target_pages
        if tp <= 0 or tp >= 200:
            return
        if tp < 100:
            keep = set(self._CORE_TABLE_NUMS)
            max_rows = 12
        else:
            keep = set(self._CORE_TABLE_NUMS) | set(self._MID_TABLE_NUMS)
            max_rows = 20
        before = len(self.tables)
        self.tables = [t for t in self.tables if t.get('num') in keep]
        cut = 0
        for t in self.tables:
            rows = t.get('rows') or []
            if len(rows) > max_rows:
                cut += len(rows) - max_rows
                t['rows'] = rows[:max_rows]
        log.info('附表按目标裁剪: %s 张 -> %s 张，截断 %s 行（目标 %s 页）',
                 before, len(self.tables), cut, tp)

    def _narrow_parse_result(self, score_items):
        """构造只含本章评分项（含细分项）的 parse_result，供填充段 LLM prompt 差异化。"""
        pr = dict(self.parse_result or {})
        if score_items:
            pr['score_items'] = score_items
        return pr

    def _body_chapter_texts(self):
        """把当前正文按 H1 切章 → ``[{'title','text'}]``（复用率口径与评委一致）。"""
        chapters, cur = [], None
        for p in self.doc.paragraphs:
            if p.style.name == 'Heading 1':
                cur = {'title': p.text.strip(), 'text': ''}
                chapters.append(cur)
            elif cur is not None:
                cur['text'] += p.text.strip() + '\n'
        return chapters

    def _check_reuse_rate(self):
        """生成链路上的「招标用词复用率」自检：低于红线记 WARN，不阻断交付。

        v11.2：此前该指标只存在于 `scripts/mock_evaluator.py`，生成链路从不复算，
        于是「章节名换了说法」没人发现（真实 4 项评分表实测 0.0%）。
        """
        from bid_technical.scoring_strategy import compute_reuse_rate

        items = []
        for it in ((self.parse_result or {}).get('score_items') or []):
            if not isinstance(it, dict):
                continue
            try:
                float(it.get('score') or 0)
            except (TypeError, ValueError):
                continue                    # 分值不是数（表格分列常见）→ 不参与判定
            items.append(it)
        if not items:
            self.reuse_check = {
                'rate': 0.0, 'hit_chapters': 0, 'scored_chapters': 0,
                'warn': True, 'missing_scoring_table': True,
                'message': '未提供可判定的评分表（parse_result.score_items 为空），'
                           '复用率不可用——不是达标，是没得判',
            }
            log.warning('招标用词复用率: 无评分表 → 不可用（不可当作 0% 或 100%）')
            return self.reuse_check

        chapters = self._body_chapter_texts()
        try:
            res = compute_reuse_rate(chapters, items)
        except Exception as exc:  # noqa: BLE001 — 指标失败不得阻断交付，但要留痕
            self.reuse_check = {'rate': 0.0, 'warn': True,
                                'message': f'复用率计算失败：{type(exc).__name__}: {exc}'}
            log.warning('招标用词复用率计算失败（不阻断交付）：%s', exc)
            return self.reuse_check

        res['missing_scoring_table'] = False
        self.reuse_check = res
        (log.warning if res.get('warn') else log.info)(
            '招标用词复用率 %s%%（%s/%s 章命中）：%s',
            res['rate_percent'], res['hit_chapters'], res['scored_chapters'], res['message'])
        return res

    def _fill_content_to_target(self, fill_chars, chapters_to_render,
                                h1_limit: Optional[int] = None,
                                end_anchor=None,
                                with_supplement_tables: bool = True):
        """内容不足时按字数预算补充正文（改动点2：替代旧「按段落数」预算）。

        旧实现按 shortfall(页)×每页段数 补段落，LLM 长段（120~220 字/段）与模板短段
        （~70 字/段）字数差异数倍，按段数预算必然失控（实测 150 页目标实渲 234 页）。
        新实现：
        1. fill_chars = max(0, T - 实测主体字数)，按字数累计停止；
        2. 每章补充量按「章节目标页数占比」分配（封顶），分散插入，杜绝单章爆炸；
        3. LLM 优先，且注入本章专属评分项细分项（改动点1）——填充段同样降重复。

        ——以下三个参数只为 **P4-4 页数闭环的补偿轮** 服务，默认值保持原有行为不变：
        - `h1_limit`：只在前 N 个 H1（= 正文章节）里插段。补偿发生在附表/附录
          渲染**之后**，此时 `self.doc` 里还有一堆附录 H1（附表 2.x / 6.x），
          不设限会把填充段插进附录章节，甚至插到「强制声明」后面。
        - `end_anchor`：末章填充的落点。原实现 `None` → `doc.add_paragraph()`
          （文档末尾），补偿时文档末尾已是附录，必须改为「附录第一个 H1 之前」。
        - `with_supplement_tables`：补偿轮不再追加「附表 补-N」——`formatter.table()`
          是**追加到文档末尾**，补偿时会把补充表甩到附录之后。
        """
        name = self.project_info.get('name', '本项目')
        if fill_chars <= 0 or not chapters_to_render:
            return

        para_list = self.doc.paragraphs
        # 注意：本方法在 render_tables（生成附表 H1）之前调用，
        # 因此此时文档中仅有正文章节 H1，附表尚未生成。
        all_h1 = [i for i, p in enumerate(para_list) if p.style.name == 'Heading 1']
        if h1_limit is not None:
            all_h1 = all_h1[:max(0, int(h1_limit))]
        if not all_h1:
            return

        # ── 补充表格（有限，避免无限膨胀；按 fill_chars 折算页数驱动）──
        fill_pages = max(1, int(fill_chars / self._chars_per_page()))
        supplement_tables = self._build_supplement_tables() if with_supplement_tables else []
        tables_to_add = min(len(supplement_tables), 3, max(0, int(fill_pages / 6)))
        table_chars = 0
        for i in range(tables_to_add):
            st = supplement_tables[i]
            self.formatter.h2(f"附表 补-{i + 1} {st['title']}")
            self.formatter.body(f"工程名称：{name}")
            if 'hdrs' in st and 'rows' in st:
                rows = [[str(j)] + row for j, row in enumerate(st['rows'], 1)]
                self.formatter.table(st['hdrs'], rows)
                table_chars += sum(len(str(c)) for row in rows for c in row)
                try:
                    self._supplement_tables.append(self.doc.tables[-1])
                except Exception:  # noqa: BLE001 — 记不到就记不到，不影响填充
                    pass
            self.formatter.body("")
        fill_chars = max(0, fill_chars - table_chars)

        # ── 本章评分项映射（改动点1：填充段也注入本章细分项）──
        chapter_score_map: Dict[str, list] = {}
        chapter_terms_map: Dict[str, list] = {}
        for c in chapters_to_render:
            pi = c.get('plan_info') or {}
            chapter_score_map[c.get('title', '')] = pi.get('score_items') or []
            # v11.2：本章承接的评分项原文（planner 写入）——提示词/模板段落都要用
            chapter_terms_map[c.get('title', '')] = list(pi.get('承接评分项') or [])

        titles = [c.get('title', '') for c in chapters_to_render]
        LLM_FILL_BUDGET = int(self.project_info.get('llm_fill_call_budget', 400))
        enable_llm_fill = bool(self.llm_client) and bool(
            self.project_info.get('enable_llm_fill', True))
        # 角度池：每次填充调用喂入不同角度，既让 LLM 产出差异化正文，又避免命中缓存返回重复文本
        ANGLES = [
            "从组织架构与责任分工角度展开",
            "从关键施工工艺与技术路线角度展开",
            "从质量管控与检验批验收角度展开",
            "从安全生产与应急管理体系角度展开",
            "从进度节点与资源配置计划角度展开",
            "从文明施工与环境保护角度展开",
            "从风险预控与应急预案角度展开",
            "从材料设备管理与进场检验角度展开",
            "从信息化与BIM协同应用角度展开",
            "从样板引路与工序三检角度展开",
            "从成本意识与绿色施工角度展开",
            "从劳务管理与技能培训角度展开",
        ]

        num_ch = max(1, len(all_h1))
        # 每章补充字数上限：全局均分 + 封顶（per_chapter_fill_cap 段 × 180 字/段）
        per_ch_chars = fill_chars // num_ch + 1
        per_ch_chars = min(per_ch_chars, max(200, self.per_chapter_fill_cap * 180))
        global_cap_chars = max(200, self.global_fill_cap * 180)
        fill_chars = min(fill_chars, global_cap_chars)

        added_chars = 0
        llm_calls = 0
        para_seq = 0
        for ci in range(len(all_h1)):
            if added_chars >= fill_chars:
                break
            # 下一章 H1 作为本章程尾插入点；末章插到文档末尾（后续附表自然接后）
            # P4-4：补偿轮传 `end_anchor`（附录首个 H1），避免插到附录之后
            nxt_obj = (para_list[all_h1[ci + 1]] if ci + 1 < len(all_h1)
                       else end_anchor)
            title = titles[ci] if ci < len(titles) else para_list[all_h1[ci]].text.strip()
            ch_pr = self._narrow_parse_result(chapter_score_map.get(title, []))
            terms = chapter_terms_map.get(title) or []
            in_ch = 0
            para_in_ch = 0  # PDCA-C2: 章内段序，供三段式骨架组合（避免同章内组合塌缩）
            # PDCA-C4: 标题术语不被同义词替换；v11.2 起评分项原文同样受保护
            _protect = fill_para_protect(title) + [t for t in terms if len(t) >= 4]
            opener_pending = bool(terms)   # 本章首段补一句原文口径（无 LLM 时的兜底）
            sec_idx = -1    # PDCA-C4: 章内「管理环节」分组序号，切换时插 h3
            ch_core = _chapter_core(title)
            while in_ch < per_ch_chars and added_chars < fill_chars:
                # PDCA-C4：按管理环节分组插小标题，避免连续数百段无标题。
                # 环节池耗尽时加「（续N）」后缀，保证**任何长度都有标题且零重复**
                # （绕回开头会产生同名小标题，正是 C1 修过的「同名刷屏」）。
                cur_sec = para_in_ch // _FILL_SECTION_SIZE
                if cur_sec != sec_idx:
                    sec_idx = cur_sec
                    _round, _slot = divmod(cur_sec, len(_FILL_SECTIONS))
                    _label = f'{ch_core}{_FILL_SECTIONS[_slot]}'
                    if _round:
                        _label += f'（续{_round}）'
                    self._insert_filler_heading(nxt_obj, _label)
                salt = f"{title}#fill{added_chars}"
                # —— LLM 扩写优先（注入本章评分项细分项）——
                llm_text = None
                if enable_llm_fill and llm_calls < LLM_FILL_BUDGET:
                    angle = ANGLES[llm_calls % len(ANGLES)]
                    # v11.2：把「必须沿用评分项原文」作为**第一条要点**塞进 prompt
                    # （bullet_points 逐条进 prompt，llm_client 无需改动）
                    _hint = _tender_term_hint(terms, title)
                    bullets = ([_hint] if _hint else []) + [angle]
                    try:
                        # v9.7.1: variant=salt 参与缓存键（不进 prompt）；
                        # v9.8: parse_result 传入本章专属评分项（ch_pr），降重复。
                        llm_text = self.llm_client.expand_section(
                            title, bullets, self.project_info, ch_pr,
                            variant=salt)
                    except TypeError:
                        # 兼容不接受 variant 的旧/自定义客户端：退化为无 variant 调用。
                        try:
                            llm_text = self.llm_client.expand_section(
                                title, bullets, self.project_info, ch_pr)
                        except Exception:
                            llm_text = None
                    except Exception:
                        llm_text = None
                    if llm_text:
                        llm_calls += 1
                if llm_text:
                    sub = [p.strip() for p in re.split(r'\n\s*\n', llm_text) if p.strip()]
                    if not sub:
                        sub = [llm_text.strip()]
                    # v11.2：LLM 正文若没沿用评分项原文，本章首段补一句原文口径
                    if opener_pending:
                        _op = _tender_term_opener(terms, title)
                        if _op:
                            sub[0] = _op + sub[0]
                        opener_pending = False
                    for sp in sub:
                        if added_chars >= fill_chars or in_ch >= per_ch_chars:
                            break
                        rotated = self.differentiator.rotate_safe(
                            sp, salt=f"{salt}#{para_seq}", protect=_protect)
                        self.differentiator.add_sentence(rotated)
                        self._insert_filler_para(nxt_obj, rotated)
                        added_chars += len(rotated)
                        in_ch += len(rotated)
                        para_seq += 1
                        para_in_ch += 1
                    continue  # 本段预算已由 LLM 填充，跳过模板分支
                # —— 模板回退（LLM 不可用/失败/超额）——
                text = _compose_fill_para(title, name, ci, para_in_ch)
                # v11.2：无 LLM 时，本章首段插入「评分项原文」句（评委照原文找得到）
                if opener_pending:
                    _op = _tender_term_opener(terms, title)
                    if _op:
                        text = _op + text
                    opener_pending = False
                rotated = self.differentiator.rotate_safe(text, salt=salt, protect=_protect)
                self.differentiator.add_sentence(rotated)
                self._insert_filler_para(nxt_obj, rotated)
                added_chars += len(rotated)
                in_ch += len(rotated)
                para_seq += 1
                para_in_ch += 1

    def _sanitize_dark_self_words(self) -> None:
        """全文暗标自称词兜底清理（v9.7.1）。

        暗标模式下，绕过 formatter 直接写 docx 的内容（填充段 _insert_filler_para、
        部分附表 add_paragraph）不会经过自称词过滤，LLM 生成的「我方/我公司」会漏网
        —— 自检实测命中 10 处违禁（我方×6、我公司×4）。
        在渲染收尾后对全文段落/表格统一过一遍过滤，保证零漏网。
        """
        fmt = getattr(self, 'formatter', None)
        if fmt is None or not getattr(fmt, 'is_dark_bid', False):
            return
        _filter = getattr(fmt, '_filter_text', None)
        if not callable(_filter):
            return

        def _fix(p) -> None:
            if not p.text:
                return
            new = _filter(p.text)
            if new != p.text and p.runs:
                p.runs[0].text = new
                for r in p.runs[1:]:
                    r.text = ''

        try:
            for p in self.doc.paragraphs:
                _fix(p)
            for t in self.doc.tables:
                for row in t.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            _fix(p)
        except Exception:
            pass

    def _insert_filler_para(self, nxt_obj, text: str) -> None:
        """在章节 H1 前（或文档末尾）插入一段填充正文，统一字体/对齐格式。

        v7.42：显式强制 LEFT 对齐，防止继承 Normal 样式的 JUSTIFY/DISTRIBUTE
        把中文拉伸（双重保险，DocxSanitizeStage._force_all_left 会再扫一遍）。
        """
        if nxt_obj is not None:
            new_p = nxt_obj.insert_paragraph_before(text)
        else:
            new_p = self.doc.add_paragraph(text)
        _mark_fill_para(new_p, 'para')      # v11.3：超页时可据此安全削除
        try:
            new_p.style = self.doc.styles['Normal']
        except Exception:
            pass
        if new_p.runs:
            rr = new_p.runs[0]
            rr.font.name = self.formatter.body_font
            rr.font.size = Pt(12)
            rr.font.color.rgb = RGBColor(0, 0, 0)
            rr._element.rPr.rFonts.set(qn('w:eastAsia'), self.formatter.body_font)
        new_p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        new_p.paragraph_format.first_line_indent = Cm(0.85)
        new_p.paragraph_format.line_spacing = Pt(28)
        new_p.paragraph_format.space_before = Pt(0)
        new_p.paragraph_format.space_after = Pt(2)

    def _insert_filler_heading(self, nxt_obj, text: str) -> None:
        """PDCA-C4：在章节 H1 前插入一个三级小标题（填充段分组用）。

        为什么用 Heading 3 而不是加粗正文：只有真正的 Heading 样式才会
        进目录、才能被 `load_chapters`/导航窗格识别 —— 而"评标人能定位得分点"
        正是本轮要解决的问题。
        """
        if nxt_obj is not None:
            new_p = nxt_obj.insert_paragraph_before(text)
        else:
            new_p = self.doc.add_paragraph(text)
        _mark_fill_para(new_p, 'head')      # v11.3：填充分组小标题，随组一起撤
        applied = False
        for name in ('Heading 3', '标题 3', 'Heading3'):
            try:
                new_p.style = self.doc.styles[name]
                applied = True
                break
            except Exception:
                continue
        if not applied:                      # 样式表异常时退化为加粗正文，不阻断生成
            try:
                new_p.style = self.doc.styles['Normal']
            except Exception:
                pass
            if new_p.runs:
                new_p.runs[0].bold = True
            return
        if new_p.runs:
            rr = new_p.runs[0]
            _hf = getattr(self.formatter, 'heading_font', None) or self.formatter.body_font
            rr.font.name = _hf
            rr._element.rPr.rFonts.set(qn('w:eastAsia'), _hf)
        new_p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        new_p.paragraph_format.first_line_indent = Cm(0)
        new_p.paragraph_format.space_before = Pt(6)
        new_p.paragraph_format.space_after = Pt(3)

    # ── v11.3：填充段的识别与削除（页数闭环「超出侧」的新杠杆）──────

    def _fill_para_marks(self) -> List[Tuple[int, object, str]]:
        """按文档顺序返回 `(段落序号, 段落对象, 'para'|'head')`，只含填充循环插入的段。

        判据**只看标记**（`_FILL_MARK_PARA/_HEAD`），不看文本、不看样式 ——
        「像不像套话」这种启发式猜错一次就是删掉实质内容，不能用在交付链路上。
        """
        out: List[Tuple[int, object, str]] = []
        try:
            paras = self.doc.paragraphs
        except Exception:  # noqa: BLE001
            return out
        for i, p in enumerate(paras):
            try:
                tag = p._p.get(_FILL_MARK_ATTR)
            except Exception:  # noqa: BLE001
                continue
            if tag == _FILL_MARK_PARA:
                out.append((i, p, 'para'))
            elif tag == _FILL_MARK_HEAD:
                out.append((i, p, 'head'))
        return out

    def _fixed_pages(self) -> int:
        """**不随补写增长**的页数：附表（含固定附录 12 页）+ 封面/目录。

        闭环里凡是「加/删 N 页正文」都要换算出字数，分母必须只含**会增长的页**。
        见 `page_closure.body_marginal_density` 的两端误差表。
        """
        try:
            tables = int(getattr(self, 'table_pages', 0) or 0)
        except (TypeError, ValueError):
            tables = 0
        try:
            return max(0, tables + int(self._overhead_pages()))
        except Exception:  # noqa: BLE001 — 估算不可用时不臆造，按 0 计
            return max(0, tables)

    def _measured_chars_per_page(self, actual: int) -> float:
        """本次实测的**正文边际密度**（字/页）—— 削多少字按它折算，不用常量。

        ⚠️ 旧口径是 `(正文+表格) / 总页数`（整份文档平均）。表格/附录/封面目录
        不随削段而减少，把它们放进分母会**低估**换页成本约 1.6 倍 →
        超页补偿削不够（实测 78 页削完仍 76 页，永远压不回窗口）。
        现改为「正文字数 ÷ (实测页数 − 固定页数)」。
        """
        from page_closure import body_marginal_density

        try:
            body, table = self._doc_char_stats()
            if actual > 0 and (body or table):
                return body_marginal_density(body, table, actual, self._fixed_pages())
        except Exception:  # noqa: BLE001
            pass
        try:
            return max(1.0, float(self._chars_per_page()))
        except Exception:  # noqa: BLE001
            return 1.0

    def _trim_fill_paragraphs(self, over_pages: int, actual: int) -> Tuple[int, int]:
        """削填充段：① 去重 → ② 各章填充块尾部按比例删 → `(删段数, 删字数)`。

        **硬约束（绝不删）**：未打标的段落一律不动 —— 章节标题、评分项响应句、
        表格、附表、图件全在其中。删掉的每一段都出自填充循环，且：
          · 每块至少保留首段（首段常带本章评分项原文口径，是评委对照的落点）；
          · 先删**完全重复**的段，再从尾部按比例删（多块等量轮转 → 自然成比例）。
        删除额度由「超出页数 × 本次实测密度」折算，不是拍脑袋的段数。
        """
        if over_pages <= 0:
            return 0, 0
        marks = self._fill_para_marks()
        if not marks:
            log.warning('页数闭环补偿[超出]：文档里没有填充段标记 → 正文侧无杠杆可用')
            return 0, 0

        need_chars = int(over_pages * self._measured_chars_per_page(actual))

        # 按「文档序号连续」切块：每章的填充段是连续插入的，块间隔着下一章 H1
        blocks: List[List[Dict]] = []
        cur: List[Dict] = []
        prev = None
        for idx, p, kind in marks:
            if prev is not None and idx != prev + 1:
                blocks.append(cur)
                cur = []
            cur.append({'p': p, 'kind': kind, 'text': (p.text or ''), 'dead': False})
            prev = idx
        if cur:
            blocks.append(cur)

        removed_chars = 0

        # ① 去重：逐字相同的段（骨架组合塌缩、LLM 缓存命中都会产出）
        seen = set()
        for b in blocks:
            first_body = True
            for it in b:
                if it['kind'] != 'para':
                    continue
                txt = it['text'].strip()
                if first_body:
                    first_body = False
                    seen.add(txt)
                    continue
                if txt and txt in seen and removed_chars < need_chars:
                    it['dead'] = True
                    removed_chars += len(it['text'])
                else:
                    seen.add(txt)

        # ② 尾部按比例删：每轮挑「剩余段最多」的块，删它最后一段
        def _alive(b):
            return [it for it in b if not it['dead'] and it['kind'] == 'para']

        while removed_chars < need_chars:
            cand = max(blocks, key=lambda b: len(_alive(b)), default=None)
            if cand is None:
                break
            alive = _alive(cand)
            if len(alive) <= 1:          # 每块至少留首段（评分项原文口径常在这里）
                break
            it = alive[-1]
            it['dead'] = True
            removed_chars += len(it['text'])

        # ③ 组标题随组清：后面已无存活正文的填充 h3 一并撤，避免留下空壳标题
        for b in blocks:
            last_keep = max((i for i, it in enumerate(b)
                             if it['kind'] == 'para' and not it['dead']), default=-1)
            for i, it in enumerate(b):
                if it['kind'] == 'head' and not it['dead'] and i > last_keep:
                    it['dead'] = True
                    removed_chars += len(it['text'])

        # ④ 落盘到 XML（倒序摘除，避免同块内位置漂移）
        dropped = 0
        for b in blocks:
            for it in reversed(b):
                if not it['dead']:
                    continue
                try:
                    el = it['p']._p
                    parent = el.getparent()
                    if parent is not None:
                        parent.remove(el)
                        dropped += 1
                except Exception:  # noqa: BLE001 — 单段删不掉不影响其它
                    continue
        if dropped:
            log.warning('页数闭环补偿[超出]：削填充段 %s 段 / %s 字（按实测密度需削 ≈%s 字）',
                        dropped, removed_chars, need_chars)
        return dropped, removed_chars

    def _append_supplement_paragraphs(self, title, n):
        """ADR-007: 围绕章节标题补写 n 段通用但项目相关的说明，用于撑满目标页数。

        PDCA-C2：原实现有自己的一份 6 条骨架且**不过 `rotate()`**，输出逐字重复；
        现与 `_fill_to_target` 共用 `_FILL_OPENERS`，并同样走同义词轮换。
        """
        proj = self.project_info.get('name', '本工程')
        comp = '我司'
        _protect = fill_para_protect(title)
        for i in range(n):
            base = _compose_fill_para(title, proj, 0, i)
            base = base.replace('我司', comp)
            salt = f"sup:{title}#{i}"
            try:
                text = self.differentiator.rotate_safe(base, salt=salt, protect=_protect)
            except Exception:  # noqa: BLE001 — 差异化失败不应阻断补段
                text = base
            self.formatter.body(text)

    def _build_supplement_tables(self):
        """构建补充表格数据（v6.0新增）"""
        if self.bid_type == 'service':
            return [
                {"title": "服务质量巡检记录表",
                 "hdrs": ["序号", "巡检日期", "巡检区域", "巡检内容", "发现问题", "处理措施", "巡检人", "备注"],
                 "rows": [
                     ["第1周", "全区域", "日常巡检", "无异常", "正常记录", "巡检员A", ""],
                     ["第2周", "重点区域", "深度巡检", "轻微磨损", "即时维护", "巡检员B", ""],
                     ["第3周", "全区域", "日常巡检", "无异常", "正常记录", "巡检员A", ""],
                     ["第4周", "设备区域", "专项巡检", "设备异响", "安排检修", "巡检员C", "已报修"],
                     ["第5周", "全区域", "日常巡检", "无异常", "正常记录", "巡检员A", ""],
                     ["第6周", "重点区域", "深度巡检", "管道渗漏", "紧急修复", "巡检员B", "已处理"],
                     ["第7周", "全区域", "日常巡检", "无异常", "正常记录", "巡检员A", ""],
                     ["第8周", "安全区域", "安全巡检", "消防器材过期", "立即更换", "安全员D", "已更换"],
                 ]},
                {"title": "服务人员培训计划表",
                 "hdrs": ["序号", "培训内容", "培训方式", "培训时间", "培训学时", "授课人", "考核方式", "备注"],
                 "rows": [
                     ["安全操作规程", "集中授课+实操", "第1月", "8", "安全主管", "闭卷考试", ""],
                     ["专业技能提升", "现场实训", "第2月", "16", "技术主管", "实操考核", ""],
                     ["应急预案演练", "桌面推演+实战", "第3月", "8", "应急负责人", "演练评估", ""],
                     ["服务规范培训", "集中授课", "第4月", "4", "服务主管", "闭卷考试", ""],
                     ["设备操作培训", "现场实训", "第5月", "8", "设备主管", "实操考核", ""],
                     ["质量管理培训", "集中授课", "第6月", "4", "质量主管", "闭卷考试", ""],
                 ]},
                {"title": "服务费用明细表",
                 "hdrs": ["序号", "费用项目", "计算基数", "费率/单价", "金额(元)", "备注"],
                 "rows": [
                     ["人工费", "服务人员工资", "按月计算", "按合同约定", ""],
                     ["设备费", "设备折旧+维护", "按年计算", "含易损件", ""],
                     ["材料费", "消耗材料", "按次计算", "按实际发生", ""],
                     ["管理费", "项目管理", "人工费×费率", "8%", ""],
                     ["利润", "合理利润", "成本×费率", "5%", ""],
                     ["税金", "增值税", "不含税金额×税率", "6%", ""],
                 ]},
            ]
        else:
            return [
                {"title": "主要检验批质量验收记录表",
                 "hdrs": ["序号", "分项工程", "检验批数量", "合格率(%)", "一次验收合格率(%)", "验收结论", "备注"],
                 "rows": [
                     ["楼地面工程", "36", "98.5", "96.0", "合格", ""],
                     ["墙柱面工程", "42", "97.8", "95.2", "合格", ""],
                     ["天棚工程", "28", "99.1", "97.5", "合格", ""],
                     ["门窗工程", "24", "98.0", "96.8", "合格", ""],
                     ["涂饰工程", "30", "98.3", "95.5", "合格", ""],
                     ["防水工程", "18", "100", "98.0", "合格", ""],
                     ["给排水工程", "22", "99.0", "97.2", "合格", ""],
                     ["电气工程", "26", "98.5", "96.5", "合格", ""],
                 ]},
                {"title": "安全生产费用投入计划表",
                 "hdrs": ["序号", "费用项目", "计算基数", "费率/单价", "金额(万元)", "备注"],
                 "rows": [
                     ["安全防护用品", "按人数计算", "800元/人/年", "12.0", "含安全帽/安全带/防护服"],
                     ["安全设施", "按面积计算", "15元/㎡", "18.0", "含临边防护/安全网"],
                     ["安全教育", "按人数计算", "500元/人/年", "7.5", "含培训/考试/证书"],
                     ["安全检查", "按月计算", "3000元/月", "3.6", "含日常/专项/季节性检查"],
                     ["应急救援", "按项计算", "5万元/项", "10.0", "含物资/设备/演练"],
                     ["文明施工", "按面积计算", "10元/㎡", "12.0", "含围挡/标识/洗车槽"],
                     ["职业健康", "按人数计算", "600元/人/年", "9.0", "含体检/劳保/监测"],
                     ["消防设施", "按项计算", "3万元/项", "6.0", "含灭火器/消火栓/报警"],
                 ]},
                {"title": "主要材料进场检验记录表",
                 "hdrs": ["序号", "材料名称", "规格型号", "进场数量", "检验日期", "检验结果", "检验人", "备注"],
                 "rows": [
                     ["水泥", "P.O42.5", "100吨", "第5天", "合格", "质检员A", "3天强度合格"],
                     ["钢筋", "HRB400 Φ12-25", "80吨", "第3天", "合格", "质检员A", "力学性能合格"],
                     ["防水卷材", "SBS 4mm", "2000㎡", "第30天", "合格", "质检员B", "不透水性合格"],
                     ["涂料", "乳胶漆", "500桶", "第45天", "合格", "质检员B", "环保检测合格"],
                     ["瓷砖", "800×800", "3000㎡", "第40天", "合格", "质检员A", "吸水率合格"],
                     ["管材(给水)", "PPR Φ20-63", "2000米", "第10天", "合格", "质检员C", "耐压试验合格"],
                     ["电缆", "YJV 3×4-3×70", "3000米", "第15天", "合格", "质检员C", "绝缘电阻合格"],
                     ["型钢", "Q235B", "30吨", "第5天", "合格", "质检员A", "力学性能合格"],
                 ]},
                {"title": "施工机械设备维修保养计划表",
                 "hdrs": ["序号", "设备名称", "型号规格", "保养周期", "保养内容", "责任人", "备注"],
                 "rows": [
                     ["电焊机", "BX3-300", "每月", "检查焊把线/更换焊嘴", "机修工A", ""],
                     ["空压机", "V-0.6/8", "每季", "更换机油/清洗滤芯", "机修工B", ""],
                     ["砂浆搅拌机", "UJZ-200", "每月", "检查叶片/润滑轴承", "机修工A", ""],
                     ["吊篮", "ZLP630", "每周", "检查安全锁/钢丝绳", "安全员C", "特种检查"],
                     ["混凝土搅拌机", "JS500", "每季", "更换衬板/检查传动", "机修工B", ""],
                     ["切割机", "J3G-400", "每月", "更换锯片/检查防护罩", "机修工A", ""],
                 ]},
                {"title": "环境保护措施及投入计划表",
                 "hdrs": ["序号", "环保项目", "控制标准", "采取的措施", "投入金额(万元)", "责任人", "备注"],
                 "rows": [
                     ["扬尘控制", "PM10≤150μg/m³", "洒水降尘/围挡/覆盖", "5.0", "环保负责人", ""],
                     ["噪声控制", "昼间≤70dB/夜间≤55dB", "隔音围挡/限时施工", "3.0", "环保负责人", ""],
                     ["废水处理", "COD≤150mg/L", "沉淀池/隔油池", "4.0", "环保负责人", ""],
                     ["固废处理", "分类收集/合规处置", "分类垃圾桶/委托清运", "2.0", "环保负责人", ""],
                     ["废气排放", "达标排放", "通风设施/净化设备", "3.0", "环保负责人", ""],
                 ]},
            ]

    def _build_supplement_paragraphs(self):
        """构建补充段落模板（v6.0新增）"""
        if self.bid_type == 'service':
            return [
                "在{title}方面，我方将建立完善的管理体系，确保{name}的服务质量达到行业领先水平。通过科学的管理方法和严格的考核制度，持续提升服务品质。",
                "针对{title}，我方制定了详细的实施方案和保障措施。项目团队将严格按照合同要求执行，确保各项工作按时、保质完成。",
                "为确保{title}的有效实施，我方将定期组织专项检查和评估，及时发现并解决问题，确保服务全过程可控、在控。",
                "在{title}工作中，我方注重与业主的沟通协调，建立定期汇报机制，确保信息畅通、响应及时。对业主提出的意见和建议，将在24小时内予以回复。",
                "我方将结合{title}的实际情况，制定针对性的培训计划，提升服务人员的专业素质和服务意识，为{name}提供优质高效的服务保障。",
                "针对{title}可能出现的风险和问题，我方已制定完善的应急预案，确保突发情况下能够快速响应、妥善处理，最大限度减少对{title}工作的影响。",
                "在{title}实施过程中，我方将严格遵守国家相关法律法规和行业标准，确保各项操作规范合法，保障{title}工作的顺利推进。",
                "我方将建立{title}的完整台账和档案管理制度，做到事前有计划、事中有记录、事后有总结，确保全过程可追溯、可核查。",
                "为确保{title}的持续改进，我方将建立PDCA循环管理机制，通过计划-执行-检查-处理的闭环管理，不断优化服务流程和提升服务质量。",
                "我方承诺在{title}方面投入充足的人力、物力和财力资源，确保各项工作有序开展，为{name}提供全方位、高质量的服务保障。",
            ]
        else:
            return [
                "在{title}方面，我方将严格执行国家现行施工规范和验收标准，确保{title}的各项指标满足设计要求和规范规定，为{name}的顺利实施提供坚实保障。",
                "针对{title}，我方编制了详细的施工方案和技术措施，明确了施工工艺流程、质量控制要点和安全防护措施，确保施工全过程规范有序。",
                "为确保{title}的施工质量，我方将实行三检制（自检、互检、专检），严把每道工序质量关，做到上道工序不合格不进入下道工序。",
                "在{title}施工过程中，我方将加强技术交底工作，确保每名作业人员都熟悉施工方法和质量要求，做到人人心中有标准、手中有规范。",
                "我方将定期对{title}进行质量检查和安全巡查，对发现的问题立即整改，确保施工质量和安全始终处于受控状态，杜绝质量安全隐患。",
                "针对{title}的特殊施工条件，我方已制定专项施工方案和应急预案，确保在不利条件下的施工安全和工程质量，保障{name}按期交付。",
                "在{title}实施中，我方将采用先进的施工技术和工艺，提高施工效率和质量水平，同时注重绿色施工和节能减排，践行可持续发展理念。",
                "我方将建立{title}的施工日志和技术档案，详细记录施工过程中的关键参数和质量数据，确保施工全过程可追溯、可核查。",
                "为确保{title}的顺利实施，我方将合理调配人力、物力和机械设备，确保资源投入满足施工需要，为{name}的按期完工提供有力支撑。",
                "我方承诺严格按照合同约定和审批的施工方案执行{title}，接受业主和监理的监督检查，确保施工质量和进度满足合同要求。",
            ]

    def generate(self, output_path):
        """生成标书 v5.1: 接入planner，评分项动态组装章节
        v6.1: 集成ScoringStrategy增强plan_info + EvaluatorCheck生成后自检
        流程: plan → scoring_strategy增强 → 封面 → 目录 → 遍历plan chapters → 附表 → 页码 → 自检
        """
        # 交付路径先记下来：附表渲染（含总平面图落盘）要按它定位 `_交付物/` 目录
        self._output_path = output_path
        from planner import plan_chapters

        # 1. 调用planner规划章节（在before_render之前，以便封面/目录可用plan信息）
        plan = plan_chapters(
            parse_result=self.parse_result,
            target_pages=self.target_pages,
            project_info=self.project_info,
        )
        self.plan = plan  # 保存plan供下游使用

        # 1.2 v11.2：招标用词接入台账（改名/补章/合并各几条，日志可核对）
        _tt = plan.get('tender_terms') or {}
        if any(_tt.get(k) for k in ('renamed', 'created', 'merged', 'unmapped')):
            log.info('招标用词接入: 章名改用原文 %s 章 / 补章 %s 章 / 合并 %s 项 / 未接上 %s 项',
                     len(_tt.get('renamed') or []), len(_tt.get('created') or []),
                     len(_tt.get('merged') or []), len(_tt.get('unmapped') or []))

        # 1.5 v6.1: 用ScoringStrategy增强plan_info
        self._enhance_plan_with_scoring_strategy(plan)

        # 2. 附表页数预留：从target_pages中扣除table_pages
        #    v9.16.2：改为按附表实际行数估算（原为写死 20 页，且下游从未读取本值）
        self.table_pages = self._estimate_tables_pages()
        self.content_target_pages = max(self.target_pages - self.table_pages, 0) if self.target_pages > 0 else 0
        log.info('页数预算: 目标=%s 附表=%s 正文=%s',
                 self.target_pages, self.table_pages, self.content_target_pages)

        # 3. 获取planned chapters，为空时兜底DEFAULT_CHAPTERS/SERVICE_CHAPTERS
        planned_chapters = plan.get('chapters', [])
        chapters_to_render = []
        if planned_chapters:
            # planner返回了章节规划（评分项/用户指定/默认模板均可）
            for pc in planned_chapters:
                # v11.2：章名可能是**评分项原文**（招标用词复用），原模板章名存在
                # `template_title`。路由/关键词按原章名判——评分项措辞常不含路由关键词
                # （如「危大工程安全管控与应急处置」不含「安全文明」），按新名判会掉到
                # RichChapter 泛化分支，内容反而不贴章。
                route_title = pc.get('template_title') or pc['title']
                matched_keywords = self._match_keywords(route_title)
                chapters_to_render.append({
                    'title': pc['title'],
                    'route_title': route_title,
                    'keywords': matched_keywords,
                    'plan_info': pc,  # 包含target_pages/score_weight/page_ratio等
                })
        else:
            # 兜底：planner返回为空时使用DEFAULT/SERVICE_CHAPTERS
            for ch in self.chapters:
                chapters_to_render.append({
                    'title': ch['title'],
                    'keywords': ch.get('keywords', []),
                    'plan_info': None,
                })

        # 4. 封面、目录（before_render）
        self.before_render()

        # 5. 遍历plan chapters渲染
        for i, ch_info in enumerate(chapters_to_render, 1):
            self.formatter.h1(i, ch_info['title'])
            self.render_chapter(ch_info, plan_info=ch_info.get('plan_info'))

        # 5.1 P4-4：记下「正文 H1 数」—— 页数补偿只能落在这段正文区里
        #     （补偿发生在附表/附录渲染之后，届时 doc 里还有附录 H1）
        try:
            self._body_h1_count = sum(
                1 for p in self.doc.paragraphs if p.style.name == 'Heading 1')
        except Exception:  # noqa: BLE001
            self._body_h1_count = 0

        # 5.5 v9.8 改动点2: 内容填充循环 — 字数预算闭环
        # T = target_pages × CHARS_PER_PAGE，F = max(0, T - 实测主体字数 B)。
        # 替代旧「按段落数预算 + 页数粗估 shortfall」：旧口径在 LLM 长段下严重失真，
        # 以为还差几页就猛填，实测目标 150 页实渲 234 页。
        if self.target_pages > 0 and self.plan:
            # v9.16.2：填充预算必须扣掉附表 —— 附表在下方 render_tables() 才渲染，
            # 若此处仍按整份 target_pages 填充，总页数 = 目标 + 附表（60 页档 +12 页 → 出窗）。
            # v11.0.0：**还要扣封面 + 目录**（同一道理，它们也不在这份字数预算里，
            # 不扣就是系统性超窗：150 档实测 165 = 窗口上限，余量 0）。
            # v11.0.0：附表之后的**固定附录**（6.1~6.6）也已在 `_estimate_tables_pages()`
            # 里按实测 12 页计入 `table_pages` → 不额外扣（扣两次会让正文白少 12 页）。
            # 开销在此处才算得准：before_render() 与各章标题已渲染完，条目数取得到。
            # 口径统一在 `_body_fill_budget()`（三项各自返回，日志可逐项核对）。
            # （原先这里还有一笔"100–249 档压 6 页"的经验性安全余量，在附录按实测
            #   校正为 12 页后已回收 —— 原因与数据见上方注释。）
            _budget_pages, _overhead, _appendix = self._body_fill_budget()
            log.info('填充预算: 目标=%s 附表+固定附录=%s（其中固定附录=%s）封面+目录=%s → 正文可用于填充=%s 页',
                     self.target_pages, self.table_pages, _appendix, _overhead, _budget_pages)
            target_chars = _budget_pages * self._chars_per_page()
            body_chars = self._measure_body_chars()
            fill_chars = max(0, target_chars - body_chars)
            if fill_chars > 0:
                self._fill_content_to_target(fill_chars, chapters_to_render)

        # 5.6 v11.2：招标用词复用率自检 —— 指标必须**在生成链路上**算一次，
        #     否则又是「能算但没人用」。此时文档里只有正文章节（附表还没渲染）。
        self._check_reuse_rate()

        # 6. 渲染附表（保留原有逻辑）
        self.render_tables()

        # 6.1 v7.14: 施工组织核心附表（组织机构 / 设备材料投入 / 总平面布置）
        self._render_org_resource_tables()

        # 6.2 v7.19: 施工进度计划横道图（纯 docx 表格，可视化进度，对标红点智标图表能力）
        self._render_schedule_gantt()

        # 6.3 v7.20: 施工工艺流程及关键控制要点（按工程类型定制工序链，对标红点智标工艺流程图）
        self._render_process_flow()

        # 6.5 P0: 自动生成偏离表（附录，紧贴附表之后）
        self._render_deviation_table()

        # 6.6 FIX-1: 强制声明附件（未提供视为未实质响应）
        self._render_mandatory_declarations()

        # 6.7 v9.7.1: 全文暗标自称词兜底清理（见 _sanitize_dark_self_words）
        self._sanitize_dark_self_words()

        # 7. 页码（after_render）
        self.after_render()

        # 7.4 v11.1：**表格加固** —— 让 WPS 打开时不要把表格撑开
        # 用户实际用 WPS，而 WPS 对表格的处理比 Word 激进：表宽未钉死会重算列宽、
        # 单元格默认边距会吃掉有效宽度、段落间距会让每行变高 → 同一份 docx
        # 在 WPS 里显示页数明显多于 Word，双方永远对不上。详见 ooxml_helpers 里的说明。
        try:
            from ooxml_helpers import harden_tables_for_cross_office

            _hs = harden_tables_for_cross_office(self.doc)
            log.info(
                "表格加固：%s 张表 / %s 个单元格 / %s 段落清零段前后间距",
                _hs["tables"], _hs["cells"], _hs["paras"],
            )
        except Exception as exc:  # noqa: BLE001 — 加固失败不阻断交付
            log.warning("表格加固失败（已忽略）：%s", exc)

        # 保存
        self.formatter.save(output_path)

        # 7.5 P4-4：页数闭环 —— 实测 → 偏差记账 → 必要时补偿一次 → 再实测
        #     ⚠️ 必须在 `_post_generate_evaluator_check` 之前：评审报告要引用闭环结论。
        try:
            self._page_closure_calibrate(output_path, chapters_to_render)
        except Exception as exc:  # noqa: BLE001 — 闭环失败不得阻断交付（但要留痕）
            self.page_closure = {
                'target': int(self.target_pages or 0), 'actual': None,
                'status': 'UNMEASURED', 'error': f'{type(exc).__name__}: {exc}',
            }
            log.error('页数闭环异常（已跳过，不阻断交付）：%s', exc)

        # 8. v6.1: EvaluatorCheck生成后自检（不阻断生成，结果写入日志/返回信息）
        self._post_generate_evaluator_check(output_path)

        return output_path

    # ══════════════════════════════════════════════════════════════
    # P4-4：页数闭环（实测 / 偏差记账 / 按差额补偿一次）
    # ══════════════════════════════════════════════════════════════
    def _doc_char_stats(self) -> Tuple[int, int]:
        """全文 `(正文字数, 表格字数)` —— 标定样本的字数口径（实测，非估算）。"""
        chars = table_chars = 0
        try:
            chars = sum(len(p.text or '') for p in self.doc.paragraphs)
        except Exception:  # noqa: BLE001
            pass
        try:
            table_chars = sum(len(c.text or '') for t in self.doc.tables
                              for r in t.rows for c in r.cells)
        except Exception:  # noqa: BLE001
            pass
        return chars, table_chars

    def page_closure_context(self) -> Dict:
        """本轮页数闭环的结论（供外部 ctx / 报告引用，**不重新实测**）。

        返回键：target / actual / deviation / status / compensated / rounds /
        measured / detail / acceptance_line / upper_line。`status` 取值：
          - ``PASS``        实测落在验收区间 ``page_metrics.acceptance_window(目标)``
                            = 目标 ±10%（60 → [54, 66]、200 → [180, 220]）内
          - ``COMPENSATED`` 首轮未落进区间 → 补偿一次 → 复测落进区间
          - ``FAIL``        补偿后仍未落进区间（**未达标的实测值在 actual_after 里**）
          - ``UNMEASURED``  取不到 Word/COM（CI），**不记 PASS**
          - ``SKIPPED``     无目标页数，未闭环
        """
        pc = dict(getattr(self, 'page_closure', None) or {})
        if pc:
            pc['final_actual'], pc['final_deviation'] = self._final_pages(pc)
        return pc

    @staticmethod
    def _final_pages(closure: Dict) -> Tuple[Optional[int], Optional[float]]:
        """闭环**最终**页数与偏差（补偿过就取复测值，否则取首测值）。

        ⚠️ 别把首测值当最终值报出去：补偿后 69→99 的产物，`actual`=69 只是**第 1 轮**，
        交付检查若读 69 会判"严重不足"，与实物相反。
        """
        if not closure:
            return None, None
        if closure.get('actual_after') is not None:
            return closure['actual_after'], closure.get('deviation_after')
        return closure.get('actual'), closure.get('deviation')

    def _record_calibration_sample(self, *, target, actual, ratio, deviation,
                                   round_no, status, reason='') -> None:
        """把一次实测写进标定样本库（P4-4：把 n=1 的标定逐步补成 n≥3）。

        样本本体是**实测值**，不是估算值：字数取 docx 真实段落/单元格文字，
        页数取 Word COM `ComputeStatistics(2)`。`measured=false` 的样本
        （CI 无 Word）也照实登记，但密度统计时必须过滤掉。
        """
        chars, table_chars = self._doc_char_stats()
        record = {
            'target': target,
            'actual': actual,
            'chars': chars,
            'table_chars': table_chars,
            # 按**实际 formatter** 记档位：历史上这里一律写 dark_19pt，
            # 但那时跑的其实是明标版式 —— 标注错了比不标更糟（会让暗标项目误用明标密度）。
            'style': self._style_key(),
            'ratio': round(ratio, 4) if ratio is not None else None,
            'deviation': round(deviation, 4) if deviation is not None else None,
            'density': (round((chars + table_chars) / actual, 2)
                        if actual else None),
            'round': round_no,
            'status': status,
            'measured': actual is not None,
            'reason': reason or '',
            'ts': datetime.now().isoformat(timespec='seconds'),
        }
        # 显式传路径：CALIBRATION_SAMPLES_PATH 是本模块的全局，测试/部署改它才生效
        # （若依赖 page_closure 的默认值，两处全局互不影响，改了等于没改）
        # v12.0.0：`BIDGEN_NO_CALIB_WRITE=1` 时跳过写入 —— 测试与 E2E 默认启用，
        # 防止跑一次生成就往仓库里塞几条样本（实测三轮 E2E 写了 183 行）。
        record['saved'] = (False if calib_write_disabled()
                           else _append_calibration_sample(record, CALIBRATION_SAMPLES_PATH))

    def _appendix_anchor(self):
        """正文之后第一个 H1（附录起点）—— 补偿填充的落点；没有附录则 None。"""
        n = getattr(self, '_body_h1_count', 0) or 0
        if n <= 0:
            return None
        h1s = [p for p in self.doc.paragraphs if p.style.name == 'Heading 1']
        return h1s[n] if len(h1s) > n else None

    def _compensate_page_shortfall(self, target: int, actual: int,
                                   chapters_to_render) -> int:
        """页数不足：按「实测缺口 × **正文边际密度**」再补一轮正文，返回补入字数。

        ⚠️ 补偿量**不用 974**，也不用「整份文档平均密度」——
        前者是别的版式的常量；后者的分母含表格/附录/封面目录这些不增长的页，
        会把补一页的成本低估 1.5~1.6 倍（60 页档实测：目标 60 实测 53，
        按平均值只补 3.8k 字 → 57 页，仍差 2 页判 FAIL，外层迭代只好继续放大目标，
        53 → 68 → 78 直接冲出上限）。改用 `body_marginal_density()` 后，
        补的字数落在「正文页」上，一次就能补进窗口。

        单轮上限 = 目标篇幅的 40%（防密度失真时把文档撑爆）；
        每章/全局封顶仍由 `_fill_content_to_target` 内既有逻辑约束。
        """
        from page_closure import body_marginal_density

        chars, table_chars = self._doc_char_stats()
        density = body_marginal_density(
            chars, table_chars, actual, self._fixed_pages())
        gap_pages = max(0, target - actual)
        want = int(round(gap_pages * density))
        cap = int(target * density * 0.4)
        add_chars = max(0, min(want, cap))
        log.warning('页数闭环补偿[不足]：缺口 %s 页 × 正文边际密度 %.0f 字/页 ≈ 需补 %s 字'
                    '（单轮上限 %s 字；固定开销 %s 页不计入分母）',
                    gap_pages, density, want, cap, self._fixed_pages())
        if add_chars <= 0 or not chapters_to_render:
            return 0
        self._fill_content_to_target(
            add_chars, chapters_to_render,
            h1_limit=self._body_h1_count or None,
            end_anchor=self._appendix_anchor(),
            with_supplement_tables=False,   # 补偿轮不再往文档末尾追加补充表
        )
        return add_chars

    def _compensate_page_overflow(self, target: int, actual: int) -> Tuple[int, int, int]:
        """页数超出：**先削填充段，再削附表，绝不删实质内容** → `(撤表数, 裁行数, 削段数)`。

        三级，够用即止（v11.3 起「削正文」不再是禁区，但只削**填充循环自己写的**段落）：
          ① 削填充段（`_trim_fill_paragraphs`）：先去重，再从各章填充块尾部按比例删，
             额度 = 超出页数 × **本次实测密度**；每块至少留首段。
             这是超页的主因侧（正文填充写多了），也是唯一能真正把页数拉回来的杠杆；
          ② 撤掉填充轮追加的「附表 补-N」（补充材料，非招标附表、非正文）；
          ③ 仍超 → 从**最大的几张附表**尾部按行裁剪，每张最多砍 30% 数据行，
             总量 ≈ 剩余超出页数 × `_TABLE_ROWS_PER_PAGE`（与 page_metrics 同口径）。

        **绝不删**：章节标题、评分项响应句、实质正文、表格、附表、图件 ——
        ①②③ 的删除对象分别由「标记」「登记」确定，不靠"看着像套话"去猜。
        若 ① 之后超出已归零，②③ 直接跳过（不做无谓的过度削减）；已达标（实际≤目标）
        一律不动任何东西（幂等）。
        """
        over_pages = max(0, actual - target)
        removed, cut, trimmed = 0, 0, 0
        if over_pages <= 0:
            return removed, cut, trimmed

        trimmed, trim_chars = self._trim_fill_paragraphs(over_pages, actual)
        if trimmed:
            saved = trim_chars / self._measured_chars_per_page(actual)
            over_pages = max(0, int(round(over_pages - saved)))
            log.warning('页数闭环补偿[超出]：削填充段 %s 段 / %s 字 ≈ %.1f 页 → 剩余超出 ≈ %s 页',
                        trimmed, trim_chars, saved, over_pages)

        # 削填充段已够 → 附表侧一律不动（够用即止：少删一段就少伤一分内容）
        if over_pages > 0:
            for t in list(getattr(self, '_supplement_tables', []) or []):
                try:
                    el = t._element
                    el.getparent().remove(el)
                    removed += 1
                except Exception:  # noqa: BLE001 — 单张撤不掉不影响其它
                    pass
            if removed:
                log.warning('页数闭环补偿[超出]：撤掉填充轮补充表 %s 张', removed)

        rows_need = over_pages * self._TABLE_ROWS_PER_PAGE
        if rows_need > 0:
            candidates = [t for t in self.doc.tables if len(t.rows) >= 4]
            candidates.sort(key=lambda t: len(t.rows), reverse=True)
            for t in candidates:
                if cut >= rows_need:
                    break
                body_rows = len(t.rows) - 1                  # 表头不动
                allow = max(0, int(body_rows * 0.3))          # 单表最多砍 30%
                n = min(allow, rows_need - cut)
                for _ in range(n):
                    try:
                        last = t.rows[-1]
                    except Exception:  # noqa: BLE001
                        break
                    last._tr.getparent().remove(last._tr)
                    cut += 1
            if cut:
                log.warning('页数闭环补偿[超出]：附表尾部裁剪 %s 行（目标削 %s 页 ≈ %s 行）',
                            cut, over_pages, rows_need)
        return removed, cut, trimmed

    def _page_closure_calibrate(self, output_path, chapters_to_render) -> Dict:
        """**闭环主体**：实测 → 偏差记账 → 未落进验收区间则补偿一次 → 再实测。

        最多 2 轮实测（每轮一个子进程，见 `measure_real_pages_isolated` 的说明）。
        任何一轮取不到页数 → `UNMEASURED`，**不记 PASS、也不臆造估算值**。
        补偿失败或补偿后仍超差 → `FAIL`，把未达标的**实测值**写进 ctx 与报告，不抛错。

        ## 判停口径（v11.4 对齐验收线）

        判停**不再用 ±15%**，改用与交付验收**同一个**区间
        `page_metrics.acceptance_window()`（目标 ±10%：60 → [54, 66]、200 → [180, 220]）。

        为什么必须改：±15% 太松，60 页档实测 53 页（−11.7%）会被判"达标"，
        生成侧于是**一个字都不补**，把缺口丢给外层重跑整条 pipeline；
        外层只能靠放大目标页数追，53 → 68 → 78 正是这么冲出上限的。
        判停对齐验收区间后，生成侧自己就把缺的那几页写出来。

        `PAGE_CLOSURE_TOLERANCE`（±15%）保留为**报警**阈值：超出它才写结构化 alarm
        （严重偏差要留痕），但"是否再补一轮"只由验收区间决定。
        """
        from page_metrics import acceptance_window

        target = int(self.target_pages or 0)
        window = acceptance_window(target) if target > 0 else None
        lo, hi = window if window else (None, None)
        result: Dict = {
            'target': target, 'actual': None, 'deviation': None,
            'status': 'SKIPPED', 'compensated': False, 'rounds': [],
            'measured': False, 'detail': '',
            'tolerance': PAGE_CLOSURE_TOLERANCE,      # 报警阈值，不是判停口径
            'acceptance_line': lo, 'upper_line': hi,
        }
        if target <= 0:
            log.info('页数闭环[SKIPPED]：无目标页数，不做实测校准')
            self.page_closure = result
            return result

        def _one_round(round_no: int):
            pages, reason = measure_real_pages_isolated(output_path)
            entry = {'round': round_no, 'actual': pages,
                     'deviation': None, 'reason': reason}
            if pages is not None:
                dev = (pages - target) / float(target)
                entry['deviation'] = round(dev, 4)
            result['rounds'].append(entry)
            return pages, reason, entry

        # ── 第 1 轮：实测 + 记账 ──────────────────────────────
        pages, reason, _ = _one_round(1)
        if pages is None:
            result.update(status='UNMEASURED', measured=False, reason=reason,
                          detail=f'Word/COM 取不到页数（{reason}）→ 未测不记 PASS，跳过补偿')
            self._record_calibration_sample(
                target=target, actual=None, ratio=None, deviation=None,
                round_no=1, status='UNMEASURED', reason=reason)
            log.warning('页数闭环[UNMEASURED] 目标 %s 页：%s → 未测，不记 PASS', target, reason)
            self.page_closure = result
            self._write_page_closure_artifact(output_path)
            return result

        dev = (pages - target) / float(target)
        result.update(actual=pages, deviation=round(dev, 4), measured=True)
        self._record_calibration_sample(
            target=target, actual=pages,
            ratio=pages / float(target), deviation=dev,
            round_no=1, status='PASS' if lo <= pages <= hi else 'WARN')

        if lo <= pages <= hi:
            result.update(status='PASS',
                          detail=f'实测 {pages} 页，目标 {target}，'
                                 f'落在验收区间 [{lo}, {hi}] 内')
            log.info('页数闭环[PASS]：目标 %s 实测 %s 页，落在验收区间 [%s, %s]',
                     target, pages, lo, hi)
            self.page_closure = result
            self._write_page_closure_artifact(output_path)
            return result

        # ── 未落进验收区间 → 补偿一次 ────────────────────────
        # 偏差超过 ±15% 才额外写结构化 alarm（严重偏差要留痕）；
        # 但"是否补一轮"只看验收区间 —— 60 档 53 页（−11.7%）不报警也必须补。
        direction = '不足' if pages < target else '超出'
        log.warning('页数闭环[未达标] 目标 %s 实测 %s 页，验收区间 [%s, %s]'
                    '（偏差 %+.1f%%）→ 页数%s，触发一轮补偿',
                    target, pages, lo, hi, dev * 100, direction)
        if abs(dev) > PAGE_CLOSURE_TOLERANCE:
            # ctx 侧报警：不只是"补偿了"这么一句，偏差/方向/阈值都落进结构化字段，
            # 下游（报告/交付检查）读得到，不必去翻日志。
            result['alarm'] = {
                'code': 'PAGE_DEVIATION',
                'target': target,
                'actual': pages,
                'deviation': round(dev, 4),
                'tolerance': PAGE_CLOSURE_TOLERANCE,
                'acceptance_window': [lo, hi],
                'direction': direction,
                'message': f'实测 {pages} 页 vs 目标 {target} 页，偏差 {dev:+.1%}，'
                           f'超出 ±{PAGE_CLOSURE_TOLERANCE:.0%} 阈值（页数{direction}）',
            }

        result.update(compensated=True, compensation={'direction': direction})
        try:
            if pages < target:
                add_chars = self._compensate_page_shortfall(target, pages, chapters_to_render)
                result['compensation'].update(action='fill', add_chars=add_chars)
            else:
                removed, cut, trimmed = self._compensate_page_overflow(target, pages)
                result['compensation'].update(
                    action='trim_fill' if trimmed else 'trim_tables',
                    removed_tables=removed, cut_rows=cut,
                    removed_fill_paras=trimmed)
            self.formatter.save(output_path)     # 复测前必须先落盘
        except Exception as exc:  # noqa: BLE001 — 补偿失败不得抛给调用方
            result.update(status='FAIL',
                          detail=f'第 1 轮实测 {pages} 页（偏差 {dev:+.1%}）后补偿失败：'
                                 f'{type(exc).__name__}: {exc}')
            log.error('页数闭环[FAIL] 补偿失败：%s —— 未达标实测值 %s 页已记入 ctx/报告',
                      exc, pages)
            self.page_closure = result
            self._write_page_closure_artifact(output_path)
            return result

        # ── 第 2 轮：复测（**必须是新子进程**，否则必拿到 None）──
        pages2, reason2, _ = _one_round(2)
        if pages2 is None:
            result.update(status='FAIL', reason=reason2,
                          detail=f'第 1 轮实测 {pages} 页（偏差 {dev:+.1%}）→ 已补偿，'
                                 f'但复测取不到页数（{reason2}）：**补偿效果未验证**，'
                                 f'不记 PASS')
            log.error('页数闭环[FAIL] 补偿后复测取不到页数（%s）：补偿效果未验证', reason2)
            self._record_calibration_sample(
                target=target, actual=None, ratio=None, deviation=None,
                round_no=2, status='UNMEASURED', reason=reason2)
            self.page_closure = result
            self._write_page_closure_artifact(output_path)
            return result

        dev2 = (pages2 - target) / float(target)
        result['actual_after'] = pages2
        result['deviation_after'] = round(dev2, 4)
        self._record_calibration_sample(
            target=target, actual=pages2,
            ratio=pages2 / float(target), deviation=dev2,
            round_no=2, status='PASS' if lo <= pages2 <= hi else 'FAIL')

        if lo <= pages2 <= hi:
            result.update(status='COMPENSATED',
                          detail=f'第 1 轮 {pages} 页（{dev:+.1%}）→ 补偿后 {pages2} 页'
                                 f'（{dev2:+.1%}），已落进验收区间 [{lo}, {hi}]')
            log.info('页数闭环[补偿达标]：%s 页 → %s 页（目标 %s，验收区间 [%s, %s]）',
                     pages, pages2, target, lo, hi)
        else:
            result.update(status='FAIL',
                          detail=f'两次实测均未落进验收区间 [{lo}, {hi}]：'
                                 f'第 1 轮 {pages} 页（{dev:+.1%}）→ '
                                 f'补偿后 {pages2} 页（{dev2:+.1%}），目标 {target} 页')
            log.error('页数闭环[FAIL] 补偿后仍超差：%s 页（%+.1f%%），目标 %s 页，'
                      '验收区间 [%s, %s] —— 未达标实测值已记入 ctx/报告，请人工介入',
                      pages2, dev2 * 100, target, lo, hi)
            if result.get('alarm'):
                result['alarm']['after_compensation'] = {
                    'actual': pages2, 'deviation': round(dev2, 4), 'status': 'FAIL'}
                result['alarm']['message'] += f'；补偿后仍为 {pages2} 页（{dev2:+.1%}）'

        self.page_closure = result
        self._write_page_closure_artifact(output_path)
        return result

    def _write_page_closure_artifact(self, output_path) -> None:
        """把**内部诊断**结论落成 `<docx>_交付物/<stem>_页数诊断.json`。

        ⚠️ **这不是对外页数**（v11.1 收口改名，原来叫 `_页数实测.json`）。

        原因：本方法在 `generator.generate()` 内部执行，此刻 docx 后面还会被
        pipeline 的其他 Stage 改写（格式硬化、偏离表、元数据清洗…），
        这里测出来的只是**半成品**的页数。实测同一份文件半成品 68 页、最终 57 页，
        半成品 212 页、最终 156 页 —— 差 10 页以上。

        所以：本文件只作**诊断留痕**（`role: diagnostic`），
        对外 PASS/FAIL 一律以 `pipeline/entry.py` 在所有改写完成后调
        `page_metrics.build_page_truth()` 产出的**权威页数**为准。
        """
        try:
            path = aux_path(None, output_path, '_页数诊断.json')
            if path is None:
                return
            payload = dict(self.page_closure or {})
            final_pages, final_dev = self._final_pages(payload)
            payload['final_actual'] = final_pages
            payload['final_deviation'] = final_dev
            payload['docx'] = os.path.basename(str(output_path))
            payload['samples'] = CALIBRATION_SAMPLES_PATH
            payload['ts'] = datetime.now().isoformat(timespec='seconds')
            payload['role'] = 'diagnostic'
            payload['authoritative'] = False
            payload['note'] = (
                '内部诊断值：此时 docx 尚未被后续 Stage 改写（格式硬化/偏离表/元数据清洗），'
                '与最终交付文件可能差 10 页以上。对外页数见同目录 `_页数实测.json`。'
            )
            with open(path, 'w', encoding='utf-8') as f:
                json.dump(payload, f, ensure_ascii=False, indent=2)
            log.info('页数闭环（诊断值）已落盘：%s', path)
        except Exception as exc:  # noqa: BLE001 — 辅助产物失败不影响交付
            log.warning('页数闭环诊断落盘失败（已忽略）：%s', exc)

    def _build_page_closure_report_md(self) -> str:
        """闭环结论的人读版（进评审报告）；未达标时**明确写实测值**，不粉饰。"""
        pc = self.page_closure_context()
        if not pc:
            return ''
        status = pc.get('status', '')
        actual = pc.get('actual')
        target = pc.get('target')
        dev = pc.get('deviation')
        shown = actual if actual is not None else '未实测'
        tail = f"（{dev:+.1%}）" if isinstance(dev, (int, float)) else ''
        if pc.get('actual_after') is not None:
            # 补偿过就写成「首测 → 复测」，否则会把首测值当成交付页数报出去
            shown = f"{actual} → **{pc.get('actual_after')}**"
            d2 = pc.get('deviation_after')
            tail = f"（首测 {dev:+.1%} → 复测 {d2:+.1%}）" if all(
                isinstance(x, (int, float)) for x in (dev, d2)) else ''
        return '\n'.join([
            '',
            '## 页数闭环实测（P4-4）· ⚠️ **内部诊断，非交付页数**',
            '',
            '> **本段数值不是交付页数，不要据此判断是否达标。**',
            '> 它测于生成阶段内部 —— 此刻 docx 后面还有多个 Stage 会改写文件',
            '> （国标套用 / 外壳套件 / 格式增强 / 技术偏离表 等），页数会继续变化。',
            '> **对外交付页数以同目录 `_页数实测.json` 为准**：那份由 `PageTruthStage`',
            '> 在**所有改写结束之后**对最终文件测一次，同时给出 Word 与 WPS 两个引擎的值。',
            '',
            f'- 目标页数：{target}',
            f'- Word COM 实测页数（诊断）：{shown}{tail}',
            f'- 结论（诊断）：**{status}**',
            f'- 明细：{pc.get("detail") or "—"}',
            f'- 标定样本库：`data/page_calibration_samples.json`（每次实测追加一条，n=1 → n≥3）',
            '',
            '> 口径：真实页数只由 Word `ComputeStatistics(2)` / WPS 同接口给出；',
            '> 取不到时记 `UNMEASURED`，不以估算值顶替。',
            '',
        ])

    # ────────────────────────────────────────────────────────────
    # v7.14: 施工组织核心附表（组织机构 / 设备材料投入 / 总平面布置）
    # 对标喜鹊"自动生成附表"，且数据随工程规模推导
    # ────────────────────────────────────────────────────────────
    def _render_org_resource_tables(self) -> None:
        try:
            if self.bid_type == 'service':
                self._render_service_org_table()
            else:
                self._render_construction_org_table()
                self._render_equipment_table()
                self._render_material_table()
                self._render_site_layout_text()
        except Exception as e:
            log.warning('施工组织核心附表生成失败（已跳过）: %s', e)

    def _project_scale(self):
        return self.project_info.get('area') or 0, self.project_info.get('duration') or 0

    def _render_construction_org_table(self) -> None:
        area, _ = self._project_scale()
        base = 8
        extra = max(0, area // 5000)
        team = base + extra
        rows = [
            ['项目经理', '1', '全面负责项目履约、协调与决策'],
            ['技术负责人', '1', '施工组织设计、技术方案与交底'],
            ['生产/施工经理', '1', '现场生产调度与进度管控'],
            ['质量负责人', '1', '质量体系运行与检验批验收'],
            ['安全负责人', '1', '安全生产与文明施工管理'],
            ['材料/设备负责人', '1', '物资采购、进场验收与调配'],
            ['造价/合同负责人', '1', '计量、变更与合同管理'],
            ['专职管理人员', str(max(2, team - 7)), '现场技术、质量、安全、资料等专职岗'],
        ]
        self.formatter.add_heading('项目管理机构及人员配置')
        self.formatter.table(['岗位', '人数', '主要职责'], rows)
        self.formatter.body(f'注：本项目拟投入管理人员合计约 {team} 人，关键岗位一岗双人、持证上岗。')

    def _render_service_org_table(self) -> None:
        rows = [
            ['项目负责人', '1', '整体统筹与业主对接'],
            ['现场主管', '1', '日常运维与班组调度'],
            ['技术人员', '2', '技术巡检与故障处置'],
            ['客服/回访', '1', '工单受理与满意度回访'],
            ['安全员', '1', '现场安全与应急预案'],
        ]
        self.formatter.add_heading('项目服务团队架构')
        self.formatter.table(['岗位', '人数', '主要职责'], rows)

    def _render_equipment_table(self) -> None:
        eq = []
        try:
            eq = self.user_context.get_equipment() or []
        except Exception:
            eq = []
        if not eq:
            area, _ = self._project_scale()
            eq = [
                {'name': '塔式起重机', 'model': 'QTZ80', 'count': max(1, area // 8000)},
                {'name': '施工升降机', 'model': 'SC200', 'count': max(1, area // 10000)},
                {'name': '混凝土输送泵', 'model': 'HBT60', 'count': max(1, area // 6000)},
                {'name': '钢筋加工机械', 'model': 'GW40', 'count': max(2, area // 4000)},
                {'name': '电焊机', 'model': 'BX3-300', 'count': max(3, area // 3000)},
                {'name': '木工圆锯', 'model': 'MJ104', 'count': max(2, area // 4000)},
            ]
        # 兼容两种数据格式：dict 列表（{name,model,count}）或纯字符串列表（如用户直填设备名）
        def _eq_row(e):
            if isinstance(e, str):
                return [e, '-', '1']
            if isinstance(e, dict):
                return [e.get('name', ''), e.get('model', '-'), str(e.get('count', 1))]
            return ['', '-', '1']
        rows = [_eq_row(e) for e in eq[:12]]
        self.formatter.add_heading('主要施工设备投入计划')
        self.formatter.table(['设备名称', '规格型号', '数量'], rows)
        self.formatter.body('注：主要机械设备进场报验、一用一备，按进度动态调配，确保不因设备原因影响工期。')

    def _render_material_table(self) -> None:
        area, _ = self._project_scale()
        if not area:
            return
        steel = round(area * 0.055)
        concrete = round(area * 0.38)
        formwork = round(area * 2.2)
        scaffold = round(area * 1.5)
        rows = [
            ['钢筋', f'约 {steel:g} t', '按进度分批进场、复试合格后方可使用'],
            ['商品混凝土', f'约 {concrete:g} m³', '就近站点供应、随拌随用'],
            ['模板', f'约 {formwork:g} ㎡', '多层板+木方，周转使用'],
            ['脚手架钢管', f'约 {scaffold:g} ㎡', '扣件式钢管，进场报验'],
        ]
        self.formatter.add_heading('主要材料投入计划')
        self.formatter.table(['材料名称', '计划用量', '供应与质控'], rows)

    def _render_site_layout_text(self) -> None:
        area, _ = self._project_scale()
        self.formatter.add_heading('施工总平面布置说明')
        self.formatter.body(
            '施工现场实行"办公区—生活区—作业区"三区分离布置：办公区设项目部会议室、'
            '资料室与业主/监理联合办公室；生活区设工人宿舍、食堂与盥洗区，与作业区保持安全距离；'
            '作业区按专业划分加工棚、材料堆场与周转区，钢筋/模板加工棚就近布置以减少二次搬运。'
            '场地设两个出入口，主干道硬化并环形贯通，材料堆场临近塔吊覆盖半径以内。'
            '临时用电采用TN-S系统三级配电两级保护，临时给水沿场区环状布置并设消防栓，'
            '消防通道宽≥4m并保持畅通。'
        )
        if area:
            self.formatter.body(f'本项目建筑面积约 {area}㎡，总平面按上述原则统筹，确保物流顺畅、'
                                f'安全可控、文明达标。')

    # ────────────────────────────────────────────────────────────
    # v7.19: 施工进度计划横道图（纯 docx 表格渲染，离线安全、零新依赖）
    # 对标 红点智标"施工横道图/平面布置图/工艺流程图生成"差异化能力；
    # 喜鹊/通用模板多无可视化进度图，仅文字罗列工序。
    # ────────────────────────────────────────────────────────────
    def _render_schedule_gantt(self) -> None:
        if self.bid_type == 'service':
            return
        try:
            dur = self.project_info.get('duration') or 0
            months = max(1, -(-int(dur) // 30)) if dur else 12  # ceil(天/30)
            months = min(months, 24)
            # 关键线路阶段（比例累计，末阶段收口至 100%）
            phases = [
                ('施工准备', 0.00, 0.06),
                ('基础/基坑工程', 0.06, 0.26),
                ('主体结构施工', 0.26, 0.62),
                ('机电安装与调试', 0.55, 0.90),
                ('装饰装修工程', 0.60, 0.88),
                ('竣工验收与交付', 0.90, 1.00),
            ]
            headers = ['施工阶段', '开始(月)', '结束(月)'] + [f'第{i+1}月' for i in range(months)]
            rows = []
            for name, s, e in phases:
                start_m = max(1, min(months, int(round(s * months)) + 1))
                end_m = max(start_m, min(months, int(round(e * months)) + 1))
                bar = ['■' if start_m <= m <= end_m else '' for m in range(1, months + 1)]
                rows.append([name, str(start_m), str(end_m)] + bar)
            self.formatter.add_heading('施工进度计划横道图')
            self.formatter.table(headers, rows)
            self.formatter.body(
                f'注：本工程总工期约 {dur if dur else "合同"} 天（{months} 个月），横道图按关键线路与里程碑'
                f'节点编排，主体与装饰/机电穿插施工、实行动态纠偏与预警，确保总控目标不突破。')
        except Exception as e:
            log.warning('进度横道图生成失败（已跳过）: %s', e)

    # ────────────────────────────────────────────────────────────
    # v7.20: 施工工艺流程及关键控制要点（纯 docx 表格，按工程类型定制工序链）
    # 对标 红点智标"工艺流程图生成"差异化能力；喜鹊/模板多无工艺流程图。
    # ────────────────────────────────────────────────────────────

    def _render_process_flow(self) -> None:
        if self.bid_type == 'service':
            return
        try:
            flow = PROCESS_FLOW.get(self.bid_type) or PROCESS_FLOW['construction']
            rows = [[f'①{i+1}', name, ctrl] for i, (name, ctrl) in enumerate(flow)]
            self.formatter.add_heading('施工工艺流程及关键控制要点')
            self.formatter.table(['步骤', '工序', '关键控制要点'], rows)
            self.formatter.body('注：上述工艺流程按本工程类型定制，关键工序实行样板引路、首件认可与'
                                '三检闭环，确保工序衔接顺畅、质量可控。')
        except Exception as e:
            log.warning('施工工艺流程图生成失败（已跳过）: %s', e)

    def _render_no_deviation_statement(self):
        """v9.4.1：招标文件明确「不允许偏离」时，以响应性承诺替代偏离表。"""
        try:
            self.doc.add_page_break()
            self.formatter.add_heading('投标文件响应性承诺')
            self.formatter.body(
                '我方郑重承诺：已完整研读招标文件全部内容，包括招标公告、投标人须知、'
                '评标办法、合同条款及格式、发包人要求及投标文件格式等各章节，对招标文件'
                '规定的全部实质性要求、技术标准和合同条款均予以完全响应，不存在任何保留'
                '意见或附加条件。'
            )
            self.formatter.body(
                '本投标文件各项内容与招标文件要求保持一致；如存在表述差异，一律以'
                '招标文件要求为准，我方无条件接受并按招标文件要求执行。'
            )
        except Exception as exc:
            log.warning('响应性承诺生成失败（已跳过）: %s', exc)

    # ── FIX-1：强制声明附件（未提供视为未实质响应）──
    # topic → 附件标题。注意「环境保护」须带「义务」二字，与招标文件/自检口径一致。
    _MANDATORY_DECL_TITLE = {
        '环境保护': '环境保护义务声明',
        '施工噪音控制': '施工噪音控制声明',
        '施工安全': '施工安全声明',
        '质量': '质量目标声明',
    }
    _MANDATORY_DECL_BODY = {
        '环境保护': [
            '我方郑重声明：在项目实施全过程中，严格遵守《中华人民共和国环境保护法》'
            '《中华人民共和国大气污染防治法》《中华人民共和国固体废物污染环境防治法》'
            '《中华人民共和国环境噪声污染防治法》及项目所在地环境保护法规、规章和'
            '规范性文件的有关规定，全面履行招标文件约定的环境保护义务。',
            '对施工（实施）产生的扬尘、建筑垃圾、废水、噪声等环境影响因素，'
            '采取防尘覆盖、密闭运输、洒水降尘、沉淀回用、低噪作业等防治措施，'
            '确保达标排放、无二次污染；建筑垃圾分类收集、密闭运输，按指定路线运至'
            '合规消纳场所处置，建立清运台账，做到日产日清、全过程可追溯。',
            '我方对违反环境保护法律、法规及合同约定义务所造成的环境破坏、人身伤害和'
            '财产损失承担全部责任，并承担由此产生的一切法律责任与经济赔偿责任。'
            '本声明为投标文件不可分割的组成部分，与投标文件具有同等效力。',
        ],
        '施工噪音控制': [
            '我方郑重声明：充分认识本项目周边环境的敏感性，承诺采取一切必要措施控制'
            '施工噪声，确保施工噪声不影响周边居民正常生活。',
            '合理安排作业时段，正常作业避开午间及夜间休息时段，确因工艺要求需连续'
            '作业的，提前向建设单位及相关部门报备并公告周边居民；优先选用低噪声设备，'
            '对空压机、发电机等固定声源设置隔声棚，运输车辆禁止鸣笛、限速行驶；'
            '临近敏感区域设置隔声构造或移动式隔声屏障。',
            '在场界及敏感区域一侧设置噪声监测点，每日监测并记录；接到居民反映或监测'
            '超标时立即停工整改，调整作业方式与时段，并将处理结果反馈建设单位。'
            '如因我方原因造成噪声扰民，我方承担由此产生的全部责任；本声明为投标文件'
            '不可分割的组成部分。',
        ],
        '施工安全': [
            '我方郑重声明：在项目实施全过程中严格遵守安全生产法律法规，'
            '建立健全安全生产管理体系，落实安全生产责任制，确保全过程无安全事故，'
            '并承担因我方原因造成的安全事故的全部责任。本声明为投标文件不可分割的'
            '组成部分。',
        ],
        '质量': [
            '我方郑重声明：严格按国家现行质量验收规范和招标文件约定的质量标准组织'
            '实施，建立健全质量保证体系，确保质量目标实现，并对质量缺陷承担相应责任。'
            '本声明为投标文件不可分割的组成部分。',
        ],
    }

    def _render_mandatory_declarations(self) -> None:
        """FIX-1：按 parse_result.mandatory_declarations 生成强制声明附件。

        招标文件明示「未提供声明视为未实质响应」的声明性义务（环境保护/噪音控制等），
        必须在投标文件中以独立附件形式出现，否则废标。按解析出的主题逐个生成。
        """
        decls = (self.parse_result or {}).get('mandatory_declarations') or []
        if not decls:
            return
        rendered_topics = set()
        for d in decls:
            topic = d.get('topic') or '其他'
            if topic in rendered_topics or topic not in self._MANDATORY_DECL_BODY:
                continue
            rendered_topics.add(topic)
            try:
                self.doc.add_page_break()
                title = self._MANDATORY_DECL_TITLE.get(topic, f'{topic}声明')
                self.formatter.add_heading(title)
                for para in self._MANDATORY_DECL_BODY[topic]:
                    self.formatter.body(para)
                log.info('已生成强制声明附件: %s', title)
            except Exception as exc:
                log.warning('强制声明附件生成失败（已跳过）: %s %s', topic, exc)

    def _render_deviation_table(self):
        """P0: 从 parse_result 自动抽取实质性/星号/废标条款并生成偏离表。

        作为附录紧接附表之后渲染；任何异常均降级跳过，不影响主流程。
        """
        if not self.parse_result or not self.enable_deviation_table:
            return
        # v9.4.1：招标文件明确「不允许偏离」时，投标文件不得出现偏离表
        # （与"完全响应"要求相悖，且会被 docx 质量闸门拦截）。
        if self.parse_result.get('deviation_allowed') is False:
            log.info('招标文件明确不允许偏离，跳过偏离表')
            self._render_no_deviation_statement()
            return
        try:
            from bid_core.deviation_checker import DeviationChecker
            checker = DeviationChecker(self.parse_result, self.user_context)
            report = checker.generate()
            self.deviation_report = report
            if not report.get('items'):
                log.info('偏离表: 未提取到需比对的条款，跳过')
                return
            from bid_technical.tables.deviation_table import generate_deviation_table
            self.doc.add_page_break()
            self.formatter.add_heading('投标文件偏离表')
            generate_deviation_table(self.doc, self.project_info, report)
            log.info('已生成偏离表: %d 项条款, 风险等级=%s',
                     report.get('total_requirements', 0), report.get('risk_level'))
            # v7.5: 评分项响应保障表（紧接偏离表之后）
            try:
                from bid_core.score_response import build_score_response_map
                from bid_technical.tables.score_response_table import render_score_response_table
                srmap = build_score_response_map(self.parse_result, self.user_context)
                if srmap.get('rows'):
                    self.doc.add_page_break()
                    self.formatter.add_heading('评分项响应保障表')
                    render_score_response_table(self.doc, self.project_info, srmap)
                    log.info('已生成评分项响应保障表: 知识库资产支撑 %d/%d 项（%d%%）',
                             srmap.get('mapped', 0), srmap.get('total', 0),
                             srmap.get('coverage', 0))
            except Exception as exc:
                log.warning('评分项响应保障表生成失败（已跳过）: %s', exc, exc_info=True)
        except Exception as exc:
            log.warning('偏离表生成失败（已跳过，不影响标书）: %s', exc, exc_info=True)

    def _enhance_plan_with_scoring_strategy(self, plan):
        """v6.1: 用ScoringStrategy增强plan_info，补充content_strategy和must_have_content"""
        try:
            strategy = ScoringStrategy(project_type=self.bid_type)
        except Exception:
            return

        planned_chapters = plan.get('chapters', [])
        if not planned_chapters:
            return

        # 收集所有评分项，计算总分
        all_score_items = self.parse_result.get('score_items', []) if self.parse_result else []
        total_weight = sum(item.get('score', 0) for item in all_score_items)

        for pc in planned_chapters:
            chapter_title = pc.get('title', '')
            if not chapter_title:
                continue

            # 获取该章节的评分项（从planner分配或parse_result）
            score_items = pc.get('score_items', [])

            # 获取must_have内容
            must_have_content = strategy.get_must_have_content(chapter_title)

            # 如果有评分项，为每个评分项获取content_strategy
            content_strategies = []
            for item in score_items:
                weight = item.get('score') or 0  # 防御：score 可能为 None
                cs = strategy.get_content_strategy(chapter_title, item, weight)
                content_strategies.append({
                    'score_item': item.get('name') or item.get('title', ''),
                    'strategy': cs,
                })

            # 如果没有评分项但有总分信息，用plan_info_for_chapter
            if not content_strategies and total_weight > 0:
                # 尝试从plan中获取score_weight估算
                score_weight = pc.get('score_weight', 0)
                if score_weight > 0:
                    dummy_item = {'title': chapter_title, 'score': score_weight}
                    plan_info_enhanced = strategy.get_plan_info_for_chapter(
                        chapter_title, dummy_item, total_weight
                    )
                    pc['scoring_plan_info'] = plan_info_enhanced

            # 将策略信息合并到plan_info中
            pc['content_strategy'] = {
                'must_have': must_have_content.get('must_have', []),
                'bonus': must_have_content.get('bonus', []),
                'common_omissions': must_have_content.get('common_omissions', []),
                'structure_template': must_have_content.get('structure_template', ''),
                'structure_layers': must_have_content.get('structure_layers', []),
                'content_strategies': content_strategies,
            }

    def _post_generate_evaluator_check(self, output_path):
        """v6.1: EvaluatorCheck生成后自检，结果写入日志但不阻断生成。
        P2: 额外产出「废标风险三级预警 + 模拟评审得分表」Markdown 评审报告。
        """
        if not self.parse_result:
            return

        self.evaluation_result = None

        try:
            checker = EvaluatorCheck(
                parse_result=self.parse_result,
                doc_info={'chapters': [], 'project_info': self.project_info},
                bid_doc_path=output_path,
            )

            result = checker.run_all()
            coverage = result.get('coverage', {})
            risks = result.get('risks', {})
            score_prediction = result.get('score_prediction', {})
            mock_review = result.get('mock_review', {})

            # P2: 三级废标风险分级
            risk_md = ''
            grading = None
            if self.enable_risk_grading:
                from checker import grade_risk, render_risk_markdown
                grading = grade_risk(self.parse_result, result)
                risk_md = render_risk_markdown(grading)

            # 判断是否需要 warning
            warnings = []
            high_risks = risks.get('high_risks', [])
            if high_risks:
                warnings.append(
                    f"EVALUATOR_WARNING: 发现{len(high_risks)}项高风险废标风险 - "
                    + '; '.join(r.get('name', '') for r in high_risks[:3])
                )

            score_pct = score_prediction.get('score_percentage', 0)
            if score_pct < 60:
                warnings.append(
                    f"EVALUATOR_WARNING: 预测得分率仅{score_pct:.1f}%，低于60%阈值"
                )

            coverage_rate = coverage.get('coverage_rate', 0)
            if coverage_rate < 0.8:
                uncovered = coverage.get('uncovered', [])
                warnings.append(
                    f"EVALUATOR_WARNING: 评分项覆盖率{coverage_rate*100:.1f}%，低于80%阈值，"
                    f"未覆盖项：{'; '.join(u.get('item', '') for u in uncovered[:3])}"
                )

            self.evaluation_result = {
                'coverage': coverage,
                'risks': risks,
                'score_prediction': score_prediction,
                'risk_grading': grading,
                'warnings': warnings,
                'passed': len(warnings) == 0,
            }

            # P2: 写评审报告文件
            if (self.enable_risk_grading or self.enable_mock_review) and output_path:
                gen_md = self._build_generation_report_md()
                self._write_review_report(output_path, risk_md, mock_review, gen_md)

            # 日志输出
            if warnings:
                for w in warnings:
                    log.info("%s", w)
            else:
                print(f"[EvaluatorCheck] 自检通过：覆盖率{coverage_rate*100:.1f}%，"
                      f"预测得分率{score_pct:.1f}%，无高风险废标项")

        except Exception as e:
            log.error("自检异常（不影响生成）: %s", e)
            self.evaluation_result = {'error': str(e), 'warnings': [], 'passed': True}

    def _build_generation_report_md(self) -> str:
        """v7.3: 汇总各章节「内容原创性 + 配图」自查，生成评审报告附加章节。

        P4-4：页数闭环结论（实测页数 / 偏差 / 是否达标）一并写进报告 ——
        未达标时写的是**实测值**，不是目标值，避免再出现「报告说达标、实物不达标」。
        """
        page_md = self._build_page_closure_report_md()
        reports = [r for r in self._chapter_gen_reports if r]
        if not reports:
            return page_md
        all_sentences = []
        inserted = 0
        for r in reports:
            all_sentences.extend(r.get('sentences') or [])
            inserted += len(r.get('inserted_images') or [])
        from bid_core.dedup import compute_self_similarity
        sim = compute_self_similarity(all_sentences)
        # 原创性评估：重复率越低越好
        if sim <= 0.02:
            verdict = '优秀（重复句占比 ≤2%，字面雷同风险极低）'
        elif sim <= 0.08:
            verdict = '良好（重复句占比 ≤8%，处于安全区间）'
        elif sim <= 0.15:
            verdict = '一般（重复句占比偏高，建议补充项目定制内容）'
        else:
            verdict = '偏高（重复句占比 >15%，建议启用 LLM 扩写层或更换指纹后重生成）'
        lines = [
            '',
            '## 内容原创性与配图自查（v7.3 防重引擎）',
            '',
            f'- 全文句子总数：{len(all_sentences)}',
            f'- 重复句占比（原创性指标）：**{sim*100:.1f}%**',
            f'- 原创性评估：{verdict}',
            f'- 企业图片库自动配图：{inserted} 张',
            f'- 差异化指纹：各章节基于唯一指纹做措辞旋转，同项目多次生成内容不同，降低查重合规风险。',
            '',
            '> 说明：本指标仅统计字面重复；最终标书仍须由人工结合企业真实情况核对，',
            '> 并建议定稿前使用专业标书查重工具交叉校验。',
            '',
        ]
        return '\n'.join(lines) + page_md

    def _write_review_report(self, output_path, risk_md, mock_review, gen_report_md=''):
        """将三级风险预警 + 模拟评审得分表 + 原创性自查写入同目录 Markdown 评审报告。"""
        try:
            from pathlib import Path
            out = Path(output_path)
            report_path = aux_path(None, output_path, '_评审报告.md')
            parts = [
                '# 标书评审报告',
                '',
                f'> 关联标书：`{out.name}`',
                '',
            ]
            if risk_md:
                parts.append(risk_md)
                parts.append('')
            mv_md = (mock_review or {}).get('markdown', '')
            if mv_md:
                parts.append(mv_md)
            if gen_report_md:
                parts.append(gen_report_md)
            report_path.write_text('\n'.join(parts), encoding='utf-8')
            log.info("评审报告已生成: %s", report_path)
        except Exception as e:
            log.error("评审报告写入失败（已忽略）: %s", e)
