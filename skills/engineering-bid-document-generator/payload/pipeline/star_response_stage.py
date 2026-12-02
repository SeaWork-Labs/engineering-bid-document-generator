# -*- coding: utf-8 -*-
"""★ / 实质性条款响应 Stage（2026-10-27 重写）。

## 职责边界（用户指令 §2.4）

技术标只响应 **technical**（技术/履约）内容。商务与形式条款不写进技术标正文，
改由《非技术标响应清单》承接 —— 不丢失，但也不污染技术标。

`scope` 由 `parser._classify_scope()` **统一判定一次**，本 Stage 只消费，
**不再写第二套关键词分类**（避免两处口径不一致）。

## 三条硬规矩

1. **禁止硬编码参数**：保证金金额、投标有效期、到岗率、保修年限一律从
   `clause["extracted_values"]` 取（parser 从条款原文提取）。招标写 20 万 /
   120 天 / 70% / 3 年，输出就必须是这些值，不能是代码里写死的数字。
2. **禁止编造企业事实**：资质等级、证书编号、项目经理姓名、业绩、财务数据、
   已缴保证金、已开立保函、已开设账户 —— 没依据就写「需提供证明材料」。
3. **禁止 Markdown 星号进 Word**：强调一律用 `run.bold = True`。

## 幂等

写入前先删除已有同名章节（按 Heading 1 边界整段删除），再重新生成。
连续执行两次，章节数恒为 1。

## 失败不静默

写入失败时写 `ctx["star_response"] = {"status": "FAILED", "error": ..., ...}`，
由 `FinalReadiness` 读取并降级判决 —— 有应响应条款却生成失败，不得判「可提交」。
"""
from __future__ import annotations

import logging
import os
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from .context import StageContext
from .output_paths import aux_path
from .stage import Stage

log = logging.getLogger(__name__)

SECTION_TITLE = "对招标文件实质性条款的响应"

#: 商务/形式条款清单的标题
NONTECH_TITLE = "非技术标响应清单"


# ══════════════════════════════════════════════════════════════════
# 一、承诺生成（**所有数字都来自条款，不写死**）
# ══════════════════════════════════════════════════════════════════

def _pct(v: Dict[str, Any]) -> str:
    p = v.get("percent")
    return f"{p:g}%" if isinstance(p, (int, float)) else "招标文件规定的比例"


def _days(v: Dict[str, Any]) -> str:
    d = v.get("days")
    return f"{d} 日历天" if isinstance(d, int) else "招标文件规定的期限"


def _years(v: Dict[str, Any]) -> str:
    y = v.get("years")
    return f"{y} 年" if isinstance(y, int) else "招标文件规定的年限"


# ══════════════════════════════════════════════════════════════════
# 一之一、保修分项拆分（v12.0.0）
# ══════════════════════════════════════════════════════════════════
#
# 病灶：`_years(v)` 取条款里**第一个**年限，把「屋面防水 6 年、装修 3 年、其余按
# 法规」这种**多分项**条款压成单一「保修期 6 年」口径 —— 装修实际是 3 年，
# 这条响应本身就是错的，封标前审查还会拿 6 年去判 3 年，两边都假。
#
# 解法：按分项拆成 N 条 `{object, years, basis}`，逐项写、逐项判。
# 拆分**不认死词表**，只认句式：「对象 + （保修/质保）+ 年限」与「其余 + 按 + 法规」。

#: 分项分隔符（顿号 / 逗号 / 分号 / 句号 / 换行都可能是分项边界）
_RE_WARRANTY_SEP = re.compile(r"[、，,；;。\n]")

#: 「对象 + 年限」：对象可省略关键词（`主体结构 50 年` 这种也认）
_RE_WARRANTY_YEARS = re.compile(
    r"(?P<obj>[^、，,；;。：:\n]{0,18}?)"
    r"(?:的)?(?:质量保修期|工程保修期|保修年限|保修期|质保年限|质保期|保修|质保)?"
    r"(?:为|不低于|不少于|不短于|不得低于|至少)?"
    r"\s*(?P<num>\d+(?:\.\d+)?)\s*年"
)

#: 「其余/其他 + 按 + …」：无具体年限，按法定最低保修期限。
#: ⚠️ 不能要求后面一定出现「条例/法规」二字 —— parser 会把条款截到 40 字，
#: 实测原文截成「其他按《建设工程」，苛求关键词就会**丢掉第三个分项**。
_RE_WARRANTY_BASIS = re.compile(
    r"(?P<obj>其他|其它|其余|剩余)[^0-9]{0,10}?(?:按|依|依照|参照|遵循|执行)")

#: 对象串的头尾噪声（编号 / 标签 / 连接词）
_RE_OBJ_HEAD_NOISE = re.compile(r"^[^\u4e00-\u9fff]+")
_RE_OBJ_HEAD_LABEL = re.compile(
    r"^(?:质量保修|工程保修|保修|质保|本项目|本工程)[:：]?")
_RE_OBJ_TAIL_NOISE = re.compile(
    r"(?:的|保修期|保修年限|质保期|质保年限|保修|质保|为|是|按|不低于|不少于|不短于|至少)*$")
_RE_OBJ_TAIL_ENG = re.compile(r"(?:工程|部分|部位)$")

#: 出现即**不是**保修对象（是限定语 / 时间状语 / 主体）
_BAD_OBJ_TOKENS = (
    "计算", "之日起", "日期", "时间", "规定", "要求", "标准", "期限",
    "投标人", "中标人", "招标人", "我方", "承诺", "必须", "应当", "保证",
)


def _clean_object(raw: str) -> str:
    """对象串归一：去编号、去「质量保修」类标签、去尾缀「工程」。

    ``质量保修：屋面防水工程保修期`` → ``屋面防水``；``装修工程`` → ``装修``。
    归一失败（空串 / 带数字 / 是状语）返回空串，调用方据此跳过该分项。
    """
    s = _RE_OBJ_HEAD_NOISE.sub("", (raw or "").strip())
    s = _RE_OBJ_HEAD_LABEL.sub("", s)
    s = _RE_OBJ_TAIL_NOISE.sub("", s)
    s = _RE_OBJ_TAIL_ENG.sub("", s)
    s = s.strip(" 　:：,，、。的")
    if not s or len(s) < 2 or len(s) > 12:
        return ""
    if re.search(r"\d", s):
        return ""
    if any(t in s for t in _BAD_OBJ_TOKENS):
        return ""
    return s


def _years_value(num: str) -> Any:
    try:
        val = float(num)
    except ValueError:
        return None
    return int(val) if val.is_integer() else val


def split_warranty_items(text: str) -> List[Dict[str, Any]]:
    """把保修条款原文拆成 N 个分项 ``[{object, years, basis}]``。

    识别三种句式（不依赖固定词表）：
    - ``屋面防水工程保修期 6 年`` → object=屋面防水, years=6
    - ``主体结构 50 年``（无「保修」字样）→ object=主体结构, years=50
    - ``其他按《建设工程质量管理条例》执行`` → object=其他, years=None, basis=按法规

    拆不出任何带对象的年限 → 返回 ``[]``，由调用方退回整体响应并标注人工确认。
    """
    items: List[Dict[str, Any]] = []
    seen = set()
    for raw_seg in _RE_WARRANTY_SEP.split(text or ""):
        seg = _RE_OBJ_HEAD_NOISE.sub("", (raw_seg or "").strip())
        if not seg:
            continue
        m = _RE_WARRANTY_YEARS.search(seg)
        if m:
            obj = _clean_object(m.group("obj"))
            years = _years_value(m.group("num"))
            if obj and years is not None and obj not in seen:
                seen.add(obj)
                items.append({"object": obj, "years": years})
            continue
        mb = _RE_WARRANTY_BASIS.search(seg)
        if mb:
            obj = _clean_object(mb.group("obj")) or "其他"
            if obj not in seen:
                seen.add(obj)
                items.append({"object": obj, "years": None, "basis": "按法规"})
    return items


def build_warranty_items(clause: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], List[str]]:
    """拆保修分项，并给出**未拆分**时的说明（写进 notes，交人工）。"""
    items = split_warranty_items(clause.get("content") or "")
    notes: List[str] = []
    if not items:
        notes.append("保修条款未拆分，需人工确认")
    return items, notes


def _warranty_marker(i: int) -> str:
    """序号标记 ①②③…（不用 Markdown 星号，Word 里也不会变成列表）。"""
    return chr(0x2460 + i - 1) if 1 <= i <= 20 else f"({i})"


def render_warranty_promise(items: List[Dict[str, Any]]) -> str:
    """按分项逐条表述。**禁止**再合并成单一「保修期 N 年」口径。"""
    parts: List[str] = []
    for i, it in enumerate(items, 1):
        obj = it.get("object") or ""
        if it.get("years") is None:
            parts.append(f"{_warranty_marker(i)} {obj}：按国家和地方现行法规规定的最低"
                         f"保修期限执行")
        else:
            parts.append(f"{_warranty_marker(i)} {obj}：保修期 {it['years']} 年")
    return (
        "我方按招标文件分项作出保修承诺：" + "；".join(parts) + "。"
        "各分项保修期内接到通知 24 小时内到场处理，重大缺陷 48 小时内提出处理方案，"
        "并建立分项回访保修台账。"
    )


def _segments(text: str) -> List[str]:
    return [s.strip() for s in re.split(r"[；;。\n，,]", text or "") if s.strip()]


def assess_warranty_items(items: List[Dict[str, Any]], draft_text: str
                          ) -> List[Dict[str, Any]]:
    """逐项在正文里检证据、判偏离。**各分项独立**，不共享证据句。

    证据句 = 正文里**同时**含该对象与保修字样的同一段落（按分句切）；
    段内找不到与条款一致的年限 → 负偏离，绝不拿别项年限凑数。
    """
    segs = _segments(draft_text)
    out: List[Dict[str, Any]] = []
    for it in items:
        obj = it.get("object") or ""
        hit = ""
        for s in segs:
            if obj and obj in s and re.search(r"保修|质保", s):
                hit = s
                break
        rec = dict(it)
        if not hit:
            rec["evidence"] = ""
            rec["deviation"] = "负偏离（正文未见该分项保修承诺）"
        elif it.get("years") is None:
            ok = bool(re.search(r"法规|条例|规定|规范|办法", hit))
            rec["evidence"] = hit
            rec["deviation"] = "无偏离" if ok else "负偏离（未写明按法规执行）"
        else:
            ok = bool(re.search(rf"{re.escape(str(it['years']))}\s*年", hit))
            rec["evidence"] = hit
            rec["deviation"] = ("无偏离" if ok else
                                f"负偏离（正文该分项未写 {it['years']} 年）")
        out.append(rec)
    return out


def build_promise(clause: Dict[str, Any], capture: Optional[Dict[str, Any]] = None
                  ) -> Tuple[str, str]:
    """按「明确参数 → 合理拟定 → 企业事实 → 人工确认」的顺序生成承诺。

    Args:
        clause: 条款（``content`` / ``extracted_values``）。
        capture: 可选出参。走**保修分支**时写入 ``items`` / ``notes``
            （分项清单与未拆分提示），供 Stage 落 ctx；其他分支不写。

    Returns:
        ``(promise, evidence_kind)``，evidence_kind ∈
        {``tender_value``, ``proposed_measure``, ``needs_proof``, ``manual_confirm``}
    """
    text = clause.get("content") or ""
    v = clause.get("extracted_values") or {}

    # ── 1) 招标有明确参数：原样引用 ──
    if "到岗率" in text or ("项目经理" in text and "到岗" in text):
        return (f"我方承诺项目经理到岗率不低于 {_pct(v)}，实行考勤打卡与月度报备；"
                f"未经招标人书面同意不予更换，确需更换时以不低于原资格条件的人员替换。",
                "tender_value" if "percent" in v else "manual_confirm")

    # ⚠️ `工期(?!间)`：`施工期间` 里含「工期」二字，裸匹配会把扬尘/噪声条款
    # 误判成工期条款（实测：`施工期间须控制扬尘与噪声` → 生成"承诺工期…"）。
    if re.search(r"工期(?!间)|日历天|总工期", text):
        return (f"我方承诺工期 {_days(v)}，按施工进度计划组织流水作业，"
                f"关键线路工序设置赶工预案，确保按期完工。",
                "tender_value" if "days" in v else "manual_confirm")

    if "保修" in text and "金" not in text:
        # v12：招标原文含多个保修分项时**逐项**响应，不再取第一个年限凑一个总口径。
        items, notes = build_warranty_items(clause)
        if capture is not None:
            capture["items"] = items
            capture["notes"] = notes
        if items:
            return (render_warranty_promise(items),
                    "tender_value" if any(i.get("years") is not None for i in items)
                    else "manual_confirm")
        return (f"我方保修期按招标文件规定执行（{_years(v)}）；"
                f"保修期内接到通知 24 小时内到场处理，重大缺陷 48 小时内提出处理方案，"
                f"并建立回访保修台账。",
                "tender_value" if "years" in v else "manual_confirm")

    if "封样" in text or "检测报告" in text or "真石漆" in text:
        return ("我方拟对主要饰面材料提供产品检测报告并现场封样，封样件由招标人留存备案；"
                "进场材料与封样件一致，不一致的无条件退场并承担工期责任。",
                "proposed_measure")

    # ── 2) 企业既有事实：只能引用证明材料，不代填 ──
    if re.search(r"资质|证书|业绩|财务|营业执照|安全生产许可", text):
        return ("本条涉及投标人主体资格与既有业绩，属证明材料范畴："
                "我方将按招标文件要求提供资质证书、安全生产许可证、类似业绩合同及"
                "财务报告等扫描件（具体证号与业绩以投标文件所附证明为准，生成稿不代填）。",
                "needs_proof")

    # ── 3) 有目标无具体方案：合理拟定（方案性措辞，不冒充事实） ──
    if "农民工" in text or "实名制" in text or "劳务" in text:
        return ("我方拟在开工前开设农民工工资专用账户，实行实名制管理，"
                "按月足额支付并留存工资发放台账与实名制花名册，接受招标人及主管部门核查；"
                "不发生拖欠、克扣农民工工资情形。",
                "proposed_measure")

    if "分包" in text or "转包" in text:
        return ("我方不转包、不违法分包；专业分包事先报招标人书面同意后实施，"
                "并对分包工程的质量、安全、进度承担连带责任；"
                "分包单位进场前完成资质审查与安全交底。",
                "proposed_measure")

    if re.search(r"质量|验收", text):
        return ("我方按现行施工质量验收规范组织施工，实行三检制（自检、互检、专检）"
                "与样板引路；分部分项验收合格率 100%，一次验收通过。",
                "proposed_measure")

    if re.search(r"安全|消防|临电|防护", text):
        return ("我方建立安全生产责任制与危大工程专项方案审批流程，"
                "落实三级教育与班前交底；临边洞口防护、临时用电、消防通道按规范设置并每日巡查。",
                "proposed_measure")

    if re.search(r"环保|扬尘|噪声|文明施工", text):
        return ("我方拟采取围挡封闭、道路硬化、裸土覆盖、出场车辆冲洗等扬尘控制措施；"
                "高噪声作业安排在允许时段，敏感区域设置隔声屏障并监测。",
                "proposed_measure")

    if re.search(r"进度|计划|节点", text):
        return ("我方按总进度计划分解月/周节点，实行周计划对比与纠偏；"
                "关键线路设置赶工预案（增加班组、延长作业面、错峰施工）。",
                "proposed_measure")

    # ── 4) 通用兜底：按投标方案**合理拟定**（补充指令 §2.1：不得留空）──
    # 招标没给具体方案时，允许依据项目概况、工程类型、工期、现场条件与常规做法拟定，
    # 用方案性措辞（"我方拟""计划""按以下方式组织"），不冒充已发生事实。
    return ("针对本条要求，我方拟在施工组织设计中单列对应措施：明确责任人、执行标准、"
            "检查频次与整改闭环；开工前完成专项交底，实施中按月自检并向招标人及监理报备，"
            "发现问题 24 小时内提出整改方案并跟踪闭合。",
            "proposed_measure")


# ══════════════════════════════════════════════════════════════════
# 二、章节写入 / 删除（幂等）
# ══════════════════════════════════════════════════════════════════

def _is_heading1(p) -> bool:
    try:
        name = (p.style.name or "").lower()
    except Exception:  # noqa: BLE001
        return False
    return name in ("heading 1", "标题 1") or name.startswith("heading 1")


def remove_section(doc, title: str = SECTION_TITLE) -> int:
    """删除已有同名章节（从标题到下一个 Heading 1 之前，含其前的空分页段）。"""
    body = doc.element.body
    start = None
    for p in doc.paragraphs:
        if p.text.strip() == title and _is_heading1(p):
            start = p
            break
    if start is None:
        return 0

    to_remove = []
    el = start._element
    prev = el.getprevious()
    if prev is not None and prev.tag.endswith("}p"):
        try:
            if not "".join(prev.itertext()).strip():
                to_remove.append(prev)
        except Exception:  # noqa: BLE001
            pass
    to_remove.append(el)

    nxt = el.getnext()
    while nxt is not None:
        # ⚠️ `w:sectPr` 不是正文内容，是**页面设置**（页边距/纸张/页码栏）。
        # 删掉它，文档就变成「无 section」→ 之后再 `add_table()` 直接
        # IndexError: list index out of range（python-docx 取 sections[-1] 崩）。
        if nxt.tag.endswith("}sectPr"):
            nxt = nxt.getnext()
            continue
        is_h1 = False
        if nxt.tag.endswith("}p"):
            for p in doc.paragraphs:
                if p._element is nxt:
                    is_h1 = _is_heading1(p)
                    break
        if is_h1:
            break
        to_remove.append(nxt)
        nxt = nxt.getnext()

    for x in to_remove:
        try:
            body.remove(x)
        except Exception:  # noqa: BLE001
            pass
    return len(to_remove)


def append_section(doc, clauses: List[Dict[str, Any]], results: List[Dict[str, Any]]) -> None:
    """写入章节。强调一律用 run.bold，**不出现 Markdown 星号**。"""
    doc.add_page_break()
    h = doc.add_heading(SECTION_TITLE, level=1)
    for r in h.runs:
        r.font.size = Pt(16)
        r.bold = True

    lead = doc.add_paragraph()
    lead.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    lead.add_run(
        "本章逐条响应招标文件中属技术/履约范畴的实质性条款。"
        "凡引用招标明确参数的，均按招标原文取值；凡招标未给具体方案的，"
        "为我方投标方案（以「我方拟」「计划」「按以下方式组织」表述），中标后纳入施工组织设计。"
    )

    for i, (cl, res) in enumerate(zip(clauses, results), 1):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r1 = p.add_run(f"【条款 {i}】招标要求：")
        r1.bold = True
        p.add_run(_clip(cl.get("content") or "", 140))

        q = doc.add_paragraph()
        q.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r2 = q.add_run("响应：")
        r2.bold = True
        q.add_run("完全响应。" if res["kind"] != "manual_confirm" else "待人工确认。")
        r3 = q.add_run(" 落实措施：")
        r3.bold = True
        q.add_run(res["promise"])


def _clip(t: str, n: int) -> str:
    t = re.sub(r"\s+", " ", (t or "").strip())
    return t if len(t) <= n else t[:n] + "…"


def _cell(t: Any, n: int = 0) -> str:
    """Markdown 表格单元格：压平空白 + 截断 + **转义竖线**。

    ⚠️ 招标条款原文常从 Word 表格里抽出来，本身带 ``|``（如「序号|条款」）。
    不转义时一个 ``|`` 就会把 7 列切成 8 列 —— 表头 7 列、数据行错列，
    Markdown 渲染出来整张表错位。这是本清单「看起来乱」的直接原因。
    """
    s = _clip(str(t or ""), n) if n else re.sub(r"\s+", " ", str(t or "").strip())
    return s.replace("|", "\\|")


# ══════════════════════════════════════════════════════════════════
# 三、非技术标响应清单
# ══════════════════════════════════════════════════════════════════

_SCOPE_LABEL = {
    "commercial": "商务标",
    "formal": "形式文件",
    "qualification": "资格审查",
}

#: 各类分册的「责任动作」（清单里给用户看，告诉他这条该去哪儿办）
_SCOPE_ACTION = {
    "commercial": "按招标金额/比例在商务标中响应，金额以招标文件与投标报价为准",
    "formal": "在投标函/形式文件中按要求签署、盖章、密封、按时送达",
    "qualification": "在资格审查文件中提供证照/业绩/财务/信用证明原件扫描件",
}

#: `category` 级责任动作（优先于分册默认值）。
#: v12：合规信用 / 纯程序元规则这两类被分流出来的条款，用分册默认动作会答非所问
#: （「串通投标」不该写"提供证照扫描件"，"任一★条款负偏离即否决"更不是"签署盖章"）。
_CATEGORY_ACTION = {
    "合规信用（无串通投标/无虚假材料）":
        "在投标函/承诺书中作出无串通投标、无弄虚作假的书面承诺，接受招标人核查",
    "评标程序/否决规则（纯元规则，非技术要求）":
        "属评标程序规则，无需单独响应；我方按不触发处理（即全部★条款不发生负偏离）",
}

#: `extracted_values` 的键 → 人话（清单里直接给用户看，不能露 `amount_wan=20.0`）
_VALUE_LABEL = {
    "amount_wan": "招标原文金额",
    "days": "招标原文期限",
    "percent": "招标原文比例",
    "years": "招标原文年限",
}

#: 招标**明确给出**的金额类参数（限价 / 保证金）。抓不到就当招标没给。
_RE_TENDER_MONEY = re.compile(
    r"(最高投标限价|招标控制价|投标限价|投标保证金|履约保证金|质量保证金|质保金)"
    r"[^0-9，。；;、]{0,12}(\d+(?:\.\d+)?)\s*(万元|元)")

_PRICE_KEYS = ("最高投标限价", "招标控制价", "投标限价")


def _money(m: "re.Match[str]") -> str:
    return f"{m.group(2)} {m.group(3)}"


def _tender_facts(others: List[Dict[str, Any]]) -> Dict[str, str]:
    """从条款原文里抓「招标已给出」的金额（限价/保证金）—— 只认原文，不推算。"""
    facts: Dict[str, str] = {}
    for c in others:
        for m in _RE_TENDER_MONEY.finditer(c.get("content") or ""):
            facts.setdefault(m.group(1), _money(m))
    return facts


def _known_text(v: Dict[str, Any], content: str) -> str:
    """「已知参数」列：按招标原文显示，不写代码内部键名。"""
    parts: List[str] = []
    for k, val in (v or {}).items():
        label = _VALUE_LABEL.get(k, k)
        if k == "amount_wan" and isinstance(val, (int, float)):
            parts.append(f"{label} {val:g} 万元")
        elif k == "days" and isinstance(val, (int, float)):
            parts.append(f"{label} {int(val)} 日历天")
        elif k == "percent" and isinstance(val, (int, float)):
            parts.append(f"{label} {val:g}%")
        elif k == "years" and isinstance(val, (int, float)):
            parts.append(f"{label} {int(val)} 年")
        else:
            parts.append(f"{label}={val}")
    if not parts:
        m = _RE_TENDER_MONEY.search(content or "")
        if m:
            parts.append(f"{m.group(1)} {_money(m)}（招标原文）")
    return "；".join(parts) if parts else "—"


def _todo_text(scope: str, content: str, facts: Dict[str, str]) -> str:
    """「未知/待补」列。

    ⚠️ 铁律：招标**已经给出**的量（最高投标限价 / 投标保证金金额）**不是**待补项。
    在清单里写「合同价未定，须待商务报价确定」属于**错误索要** —— 用户照着填会
    填一个招标早就定了的数，甚至填错金额导致废标。只有招标确实没给的量
    （投标报价本身）才写「由投标人自主报价」。
    """
    if scope == "commercial":
        hits = [k for k in facts if k in (content or "")]
        if hits:
            k = hits[0]
            return f"招标已给出{k} {facts[k]}（原文），按原文填，无需另行确定"
        for k in _PRICE_KEYS:
            if k in facts:
                return (f"招标已给出{k} {facts[k]}（原文），按原文填；"
                        "投标报价由投标人自主报价")
        if facts:
            k, val = next(iter(facts.items()))
            return f"招标已给出{k} {val}（原文），按原文填；投标报价由投标人自主报价"
        return "投标报价由投标人按自身成本自主报价（招标未给出具体金额）"
    if scope == "qualification":
        return "证照编号/业绩合同号需从企业资料调取（招标未给出）"
    return "无需补：按招标文件要求办理（形式文件，无待补数据）"


def render_nontech_list(others: List[Dict[str, Any]]) -> str:
    facts = _tender_facts(others)
    lines = [
        f"# {NONTECH_TITLE}",
        "",
        "> 本清单承接**不属于技术标正文**的实质性条款，确保「完整响应」不丢失。",
        "> 技术标不写这些内容 ≠ 不响应：它们须在商务标 / 投标函 / 资格审查 / 形式文件中办理。",
        "> **金额与比例一律以招标文件原文为准，本清单不做任何推算。**",
        "",
        "| # | 条款原文 | 所属分册 | 已知参数 | 未知/待补 | 责任动作 | 来源 |",
        "|---|---|---|---|---|---|---|",
    ]
    for i, c in enumerate(others, 1):
        scope = c.get("scope", "")
        content = c.get("content") or ""
        v = c.get("extracted_values") or {}
        action = (_CATEGORY_ACTION.get(c.get("category") or "")
                  or _SCOPE_ACTION.get(scope, "按招标文件要求办理"))
        # 7 列逐列过 `_cell()`：原文里的 `|` 若不转义，一行会被切成 8 列 → 整表错位
        lines.append(
            f"| {_cell(i)} | {_cell(content, 88)} | "
            f"{_cell(_SCOPE_LABEL.get(scope, scope) or '待确认')} | "
            f"{_cell(_known_text(v, content))} | "
            f"{_cell(_todo_text(scope, content, facts))} | "
            f"{_cell(action)} | {_cell('招标文件')} |"
        )
    _n_c = sum(1 for c in others if c.get("scope") == "commercial")
    _n_f = sum(1 for c in others if c.get("scope") == "formal")
    _n_q = sum(1 for c in others if c.get("scope") == "qualification")
    lines += [
        "",
        f"合计 **{len(others)}** 条（商务 {_n_c} 条 / 形式 {_n_f} 条 / 资格 {_n_q} 条）。",
        "",
        "> 说明：本清单只保证「条款不遗漏」，不代替商务标/资格审查文件的正式编制。",
        "",
    ]
    if facts:
        given = "、".join(f"{k} {v}" for k, v in facts.items())
        lines += [
            f"> 招标已明确的金额（原文照录，**不是待补项**）：{given}。",
            "",
        ]
    return "\n".join(lines)


# ══════════════════════════════════════════════════════════════════
# 四、Stage
# ══════════════════════════════════════════════════════════════════

class StarResponseStage(Stage):
    """把 technical 条款写成可核对承诺；commercial/formal 进非技术标清单。"""

    name = "star_response"
    blocking = False

    def should_run(self, ctx: StageContext) -> bool:
        if not _flag(ctx.req, "enable_star_response", True):
            return False
        p = ctx.get("result_path")
        if not p or not os.path.exists(p):
            return False
        tech, other = self._clauses(ctx)
        return bool(tech or other)

    def run(self, ctx: StageContext) -> None:
        path = str(ctx.get("result_path"))
        tech, other = self._clauses(ctx)
        try:
            doc = Document(path)
            removed = remove_section(doc)                      # 幂等：先删旧章节
            results = []
            warranty: List[Dict[str, Any]] = []
            warranty_notes: List[str] = []
            for idx, cl in enumerate(tech, 1):
                cap: Dict[str, Any] = {}
                promise, kind = build_promise(cl, capture=cap)
                results.append({"promise": promise, "kind": kind})
                # v12：保修条款按分项落 ctx，逐项带正文证据句与偏离结论
                items = cap.get("items") or []
                warranty_notes.extend(cap.get("notes") or [])
                for it in assess_warranty_items(items, promise):
                    it["clause"] = idx
                    warranty.append(it)
            if tech:
                append_section(doc, tech, results)
            doc.save(path)

            nontech_path = ""
            if other:
                try:
                    p = aux_path(ctx, path, f"_{NONTECH_TITLE}.md")
                    if p:
                        Path(p).parent.mkdir(parents=True, exist_ok=True)
                        Path(p).write_text(render_nontech_list(other), encoding="utf-8")
                        nontech_path = str(p)
                except Exception as exc:  # noqa: BLE001
                    log.warning("非技术标清单落盘失败：%s", exc)

            summary = {
                "status": "OK",
                "technical": len(tech),
                "commercial": sum(1 for c in other if c.get("scope") == "commercial"),
                "formal": sum(1 for c in other if c.get("scope") == "formal"),
                "qualification": sum(1 for c in other if c.get("scope") == "qualification"),
                "inferred": sum(1 for r in results if r["kind"] == "proposed_measure"),
                "needs_proof": sum(1 for r in results if r["kind"] == "needs_proof"),
                "manual_confirm": sum(1 for r in results if r["kind"] == "manual_confirm"),
                "tender_value": sum(1 for r in results if r["kind"] == "tender_value"),
                "removed_previous_section_elems": removed,
                "nontech_list_path": nontech_path,
                "warranty_items": warranty,
                "warranty_notes": warranty_notes,
            }
            ctx.set("star_response", summary)
            log.info("★条款响应：technical %s / 非技术标 %s（幂等删除 %s 个旧元素）",
                     summary["technical"], summary["commercial"] + summary["formal"], removed)
        except Exception as exc:  # noqa: BLE001 — **失败必须进 ctx，不静默**
            err = {"status": "FAILED", "error": f"{type(exc).__name__}: {exc}",
                   "failed_clauses": [c.get("content") for c in tech][:20]}
            ctx.set("star_response", err)
            log.error("★条款响应失败（已记入 ctx，FinalReadiness 会降级）：%s", exc)

    @staticmethod
    def _clauses(ctx: StageContext) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
        """拆成（技术条款, 非技术条款）两堆。

        ## 为什么三个来源都要读

        ``star_clauses`` / ``red_line_clauses`` / ``disqualify_clauses_structured``
        是**同一份招标文件的三次抽取**：★条款进 star_clauses，废标/红线条款同时进
        red_line_clauses 与 disqualify_clauses_structured。只读前两个来源时，
        结构化废标条款里**独有的**条目（如「未按招标文件要求提交投标保证金…」）就
        不会进《非技术标响应清单》 → 清单漏项。三个都读 + 按正文指纹去重，
        保证「一条不漏、也不重复」。

        ## 为什么非技术条款不做「义务动词」过滤

        原来的 ``★|*|须|必须|不得|禁止`` 过滤是为 ``star_clauses`` 服务的（剔除被误
        抽的铺垫句）。但废标条款的典型句式是「未按…提交投标保证金的，作废标处理」，
        **一个义务动词都不含**，用它过滤会把恰恰最需要提示的商务条款整条丢掉。
        废标/红线条款本身已是「实质性要求」，故**只对 star_clauses 保留该过滤**。
        """
        pr = ctx.get("parse_result") or {}
        #: (来源字段, 是否需要「义务动词」过滤)
        _SRC = (
            ("star_clauses", True),
            ("red_line_clauses", False),
            ("disqualify_clauses_structured", False),
        )
        tech, other, seen = [], [], set()
        for key, need_obligation in _SRC:
            for c in (pr.get(key) or []):
                if not isinstance(c, dict):
                    continue
                text = (c.get("content") or c.get("raw_text") or "").strip()
                if not text or len(text) < 6:
                    continue
                if need_obligation and not re.search(r"★|\*|须|必须|不得|禁止", text):
                    continue
                # v12：解析脚手架（章节标题 / 表头 / 「下列条款…：」引导句）不是条款。
                # 旧实现只给 `star_clauses` 过滤，`red_line_clauses` /
                # `disqualify_clauses_structured` 里的三条结构性文本直接进了清单，
                # 清单里凭空多出「2.4 废标红线（出现任一情形即否决投标）」这种行。
                if _is_scaffolding(text):
                    continue
                key_norm = re.sub(r"\s+", "", text)[:40]
                if key_norm in seen:
                    continue
                seen.add(key_norm)
                scope = c.get("scope") or "technical"
                item = dict(c)
                item["scope"] = scope
                (tech if scope == "technical" else other).append(item)
        # 技术条款进正文，超过 40 条会让章节臃肿到无法阅读（评标人也不看），
        # 故保留上限；**非技术清单是「不漏项」的唯一凭据，不截断**。
        return tech[:40], other


def _flag(req: Any, name: str, default: bool = True) -> bool:
    if isinstance(req, dict):
        return bool(req.get(name, default))
    return bool(getattr(req, name, default))


def _is_scaffolding(text: str) -> bool:
    """复用 ``parser._is_scaffolding()``（同一张表，不另写一套）。"""
    try:
        from parser import _is_scaffolding as _is_scaffold  # type: ignore
    except Exception:  # noqa: BLE001
        return False
    try:
        return bool(_is_scaffold(text))
    except Exception:  # noqa: BLE001
        return False
