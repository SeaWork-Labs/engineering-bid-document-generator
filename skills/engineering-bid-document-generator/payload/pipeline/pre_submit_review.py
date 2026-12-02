# -*- coding: utf-8 -*-
"""封标前审查（Pre-submit Review）—— 对照招标要求审查已生成的成稿。

用途
----
生成只是入口，封标前最需要的是「还差什么才能交」。本模块把成稿与
``parse_tender`` 产出的 ``parse_result`` 逐条对照，输出三级清单：
**缺失 / 偏离 / 风险**，供交付体检报告与人工复核使用。

公开接口
--------
``review_before_submit(parse_result, draft_text, *, draft_path="") -> dict``

三级判定规则（**实现据此，可逐条复核**）
======================================

缺失（missing）——「要求了，稿子里没有」
    - ``format_requirements``（形式要件）：按条目 ``type`` 与 ``text`` 推导出应出现在
      成稿里的「证据词」（如 seal → 公章/盖章/骑缝章），成稿一个都检不到 → 缺失。
      条目若在正文里点名了目录/页码/附件清单等结构要件，则一并作为证据词核对。
    - ``star_clauses`` 的关键承诺：从句内容里匹配工程承诺词表得到关键词集合；
      成稿对**任一**关键词都无痕迹 → 缺失（任一命中即视为已响应，宁可少报）。
    - ``qualification_reqs`` 的资格承诺：同上（资质/业绩/财务/人员等）。
    - 含**数值型期限约束**的星号条款（如「工期不超过180日历天」）：成稿完全没有该
      类指标（如全文无工期）→ 缺失。
    无法从句内容提出任何可核对关键词者，**不硬判缺失**，降级为风险（低）。

偏离（deviation）——「说了，但和招标对不上」
    只对**可核对的数值型期限**自动判决（工期/总工期/计划工期/合同工期/质保期/
    保修期/缺陷责任期/养护期/服务期限）：
    - **按「条款对象 + 同一正文段落」逐项比较**（v12.0.0）：条款里的年限紧邻前置的
      工程对象（屋面防水 / 装修）会一并抽出，成稿侧同法抽取，只与**同一对象**的数值
      比对 —— 绝不拿屋面防水的年限去判装修的年限；
    - 招标带比较符（≤ / 不低于 / 不超过…）→ 成稿同类指标违反该比较符 → 偏离；
    - 招标未带比较符（直接写「工期180日历天」）→ 成稿同类指标数值不等 → 偏离；
    - 招标与成稿**单位口径不同**（如 24 个月 vs 2 年）→ 不硬判，归风险（中）；
    - 招标用「约/左右/暂定」等约数表述 → 不硬判，归风险（中）；
    - 条款对象抽不出、而同一指标在招标里已拆成多条 → 不判缺失，转「人工核对」（低）。
    面积/栋数/高度/层数等非期限参数不自动判决（见 ``boundaries``），避免瞎判。

风险（risk）——「判不了缺失/偏离，但值得人工看一眼」
    全部为**成稿侧可核对的模式**，逐处给出原文片段：
    - 占位符：待核实/待确认/待补充 → 中；待填写/未填写/TODO/XXX → 高；
    - 可核查编号与荣誉：证书编号/注册号/专利号 + 编号串、国家级/省部级奖项 → 中
      （本模块无企业知识库输入，无法判真伪，只提示逐字核对，绝不背书）；
    - 疑他项目残留：成稿出现「XX项目」形式的专名（排除本项目/该工程/招标项目等
      泛称）→ 低；
    - 暗标场景残留公司标识：招标文本出现暗标/匿名要求时，成稿若出现公司全称/
      第三方单位名 → 高（暗标目标零残留）。

判决口径
--------
⚠️ **v12.0.0 起，本模块不出提交判决。**

原先给三档「不建议提交 / 需修正 / 可提交」，被 HTML 内嵌后与
`FinalReadiness` 的「技术标可提交，整套投标文件待补」同页并存，用户看到两个
相反结论。现在只出**分项审查标记**：

- 有真技术缺失 或 存在「高」等级 risk → `needs_fix`
- 只剩形式/商务/资格待办（即缺失项全属非技术分册）→ `form_manual_only`
- 其余（含仅「低」风险）→ `clean`

唯一提交判决由 `final_readiness.build_final_readiness()` 出，
本模块的结果只回答"我查到了什么"。（宁可保守：缺失/高风险的稿子不放行。）

硬约束
------
- 不编造：每条清单项都能指回 ``parse_result`` 的某条要求或成稿原文片段；
  指不回去的一律不写。
- 纯标准库（``re``）；仅在需要读取 ``draft_path`` 时用 python-docx（工程既有依赖）。
- 本模块只读、不改动任何输入。
"""
from __future__ import annotations

import re
from typing import Any, Dict, List, Optional, Tuple

__all__ = ["review_before_submit"]

_MAX_ITEM = 40          # item 摘要上限（字）
_MAX_LIST = 300         # 单级清单上限，避免异常输入导致报告爆炸


# ════════════════════════════════════════════════════════════════════
# 0. 通用工具
# ════════════════════════════════════════════════════════════════════

def _norm(text: Any) -> str:
    """归一化空白，用于「是否出现」的匹配（不用于回显）。"""
    return re.sub(r"\s+", "", str(text or ""))


#: 分项审查标记 → 报告里显示的文字（v12.0.0）。
#: ⚠️ 这三个值**不是**提交判决，只是"本模块查到了什么"。
#: 唯一提交判决由 `final_readiness.build_final_readiness()` 出。
_FINDING_LABEL = {
    "needs_fix": "有需修正项（本模块不出提交判决，判决见 FinalReadiness）",
    "form_manual_only": "仅形式文件待办（本模块不出提交判决，判决见 FinalReadiness）",
    "clean": "未发现问题（本模块不出提交判决，判决见 FinalReadiness）",
}


def _excerpt(text: Any, limit: int = _MAX_ITEM) -> str:
    """原文摘要：折叠空白后截断到 limit 字内（超长加省略号）。"""
    s = re.sub(r"\s+", " ", str(text or "").strip())
    if len(s) <= limit:
        return s
    return s[: max(1, limit - 1)] + "…"


def _iter_sentences(text: str):
    """按行 / 句末标点切句，用于回显「出现占位符的那句话」。"""
    for line in str(text or "").split("\n"):
        line = line.strip()
        if not line:
            continue
        for seg in re.split(r"[。；;！？!?]", line):
            seg = seg.strip()
            if seg:
                yield seg


def _read_docx_text(path: str) -> str:
    """用 python-docx 读取成稿正文（段落 + 表格）。失败返回空串，不抛异常。"""
    try:
        from docx import Document  # noqa: PLC0415
    except Exception:  # noqa: BLE001
        return ""
    try:
        doc = Document(path)
    except Exception:  # noqa: BLE001
        return ""
    parts: List[str] = []
    for p in doc.paragraphs:
        t = (p.text or "").strip()
        if t:
            parts.append(t)
    for tbl in doc.tables:
        for row in tbl.rows:
            seen = set()
            cells: List[str] = []
            for c in row.cells:
                if id(c._tc) in seen:
                    continue
                seen.add(id(c._tc))
                if (c.text or "").strip():
                    cells.append(c.text.strip())
            if cells:
                parts.append(" | ".join(cells))
    return "\n".join(parts)


def _field(item: Any, *keys: str) -> str:
    """从 list 元素取文本：dict 取首个非空键；str 直接用。"""
    if isinstance(item, dict):
        for k in keys:
            v = item.get(k)
            if v:
                return str(v)
        return ""
    return str(item or "")


# ════════════════════════════════════════════════════════════════════
# 1. 形式要件 → 成稿证据词
# ════════════════════════════════════════════════════════════════════

# type → (成稿应出现的证据词, 缺失时的补充建议)
_FORMAT_EVIDENCE: Dict[str, Tuple[Tuple[str, ...], str]] = {
    "seal": (("公章", "盖章", "印章", "骑缝章", "鲜章"),
             "在需盖章位置补「（加盖单位公章）」签章位（封面 / 投标函 / 承诺函等）"),
    "signature": (("签字", "签章", "签署", "签名"),
                  "在需签字位置补「（签字）」签章位"),
    "binding": (("装订", "胶装", "线装", "成册"),
                "按招标要求补充装订方式说明，并在文档结构上预留装订位"),
    "copy": (("正本", "副本"),
             "在封面 / 交付说明中标注正本、副本份数"),
    "electronic": (("电子版", "电子文档", "U盘", "光盘", "CA锁", "电子标"),
                   "补充电子版（U盘 / 光盘）随附说明及其清单位置"),
    "sealed": (("密封", "封套", "包封"),
               "补充密封（包封）要求说明及外层封套标识位置"),
    "legal_rep": (("法定代表人", "授权委托书", "授权代表", "被授权人"),
                  "补法定代表人身份证明 / 授权委托书的签章位"),
}

# 形式要件正文里若点名这些结构要件，逐词核对成稿是否具备
_STRUCT_TOKENS = ("目录", "页码", "附件清单", "页眉", "页脚", "封面")


def _check_format_requirements(parse_result: Dict[str, Any],
                               draft_norm: str) -> Tuple[List[Dict[str, str]], List[Dict[str, str]]]:
    """形式要件缺失检查。返回 (missing, risk)。"""
    missing: List[Dict[str, str]] = []
    risk: List[Dict[str, str]] = []
    seen = set()
    reqs = parse_result.get("format_requirements") or []
    if not isinstance(reqs, list):
        return missing, risk
    for req in reqs:
        rtype = (req.get("type") or "").strip() if isinstance(req, dict) else ""
        text = _field(req, "text", "content")
        if not text:
            continue
        base_tokens, advice = _FORMAT_EVIDENCE.get(rtype, ((), ""))
        struct_tokens = tuple(t for t in _STRUCT_TOKENS if t in text)
        tokens = tuple(dict.fromkeys(base_tokens + struct_tokens))
        item = _excerpt(text)
        key = "fmt:" + _norm(item)
        if key in seen:
            continue
        seen.add(key)
        if not tokens:
            # 类型未知且未点名可核对结构要件 → 不硬判缺失，提示人工
            risk.append({
                "item": item,
                "level": "低",
                "why": "该形式要件无法按类型自动核对（缺可匹配的证据词）",
                "advice": "请人工确认成稿已按该条要求落实（签字/盖章/装订/密封等）",
                "source": "format_requirements",
            })
            continue
        if not any(_norm(t) in draft_norm for t in tokens):
            missing.append({
                "item": item,
                "source": "format_requirements",
                "why": f"招标形式要件要求「{'/'.join(tokens[:4])}」，成稿未见对应内容",
                "advice": advice or f"按招标要求补充：{'/'.join(tokens[:4])}",
            })
    return missing, risk


# ════════════════════════════════════════════════════════════════════
# 2. 星号条款 / 资格要求 → 关键承诺关键词
# ════════════════════════════════════════════════════════════════════

# 工程承诺关键词表：用于判断「该条款的关键承诺在成稿有无对应响应」。
# 命中即为「有响应」；全部不命中 → 判缺失。宁可少报，不做语义推断。
_RESPONSE_KEYWORDS: Tuple[str, ...] = (
    # 管理目标 / 通用
    "质量", "安全", "工期", "进度", "环保", "环境保护", "文明施工", "扬尘",
    "噪声", "噪音", "保密", "应急", "响应时间", "承诺", "履约",
    # 服务 / 交付
    "售后", "培训", "质保", "保修", "缺陷", "养护", "运维", "巡检", "驻场",
    "服务期", "响应", "交付", "验收", "竣工", "移交",
    # 技术 / 过程
    "检测", "试验", "见证取样", "封样", "报验", "材料", "设备", "人员",
    "方案", "措施", "深化设计", "BIM", "测量", "调试", "试运行", "样板",
    "工序", "交接", "成品保护", "绿色施工", "节能", "防水", "焊接", "脚手架",
    "模板", "混凝土", "钢筋", "基础", "主体", "装修", "安装", "机电", "管道",
    "电气", "通风", "空调", "消防", "给排水", "弱电", "智能化", "幕墙", "屋面",
    "门窗", "道路", "桥梁", "隧道", "管廊", "绿化", "安全文明",
    # 资料 / 组织
    "资料", "档案", "台账", "分包", "联合体", "计划", "组织", "协调",
    # 资格类（供 qualification_reqs 使用）
    "资质", "资格", "业绩", "注册资本", "财务", "净资产", "营业收入",
    "认证", "体系", "ISO", "安全生产许可证", "建造师", "职称", "证书",
)


def _match_keywords(text: str) -> List[str]:
    t = _norm(text)
    return [k for k in _RESPONSE_KEYWORDS if k in t]


def _check_response_clauses(items: Any, source: str, draft_norm: str,
                            ) -> Tuple[List[Dict[str, str]], List[Dict[str, str]]]:
    """星号条款 / 资格要求的关键承诺响应检查。返回 (missing, risk)。"""
    missing: List[Dict[str, str]] = []
    risk: List[Dict[str, str]] = []
    seen = set()
    if not isinstance(items, list):
        return missing, risk
    for raw in items:
        content = _field(raw, "content", "text", "name")
        if not content or len(content) < 6:
            continue
        item = _excerpt(content)
        key = source + ":" + _norm(item)
        if key in seen:
            continue
        seen.add(key)
        kws = _match_keywords(content)
        if not kws:
            # 提不出可核对关键词 → 不硬判，交人工
            risk.append({
                "item": item,
                "level": "低",
                "why": "无法从该条要求中提出可核对的关键词，未能自动判定是否已响应",
                "advice": "请人工核对成稿是否对该条作出响应",
                "source": source,
            })
            continue
        if not any(k in draft_norm for k in kws):
            kws_show = "/".join(kws[:3])
            missing.append({
                "item": item,
                "source": source,
                "why": f"要求响应「{kws_show}」，成稿中未见任何相关表述",
                "advice": f"在正文对应章节补充对「{kws_show}」的响应与承诺（含具体措施）",
            })
    return missing, risk


# ════════════════════════════════════════════════════════════════════
# 3. 数值型期限约束（缺失 / 偏离 / 风险）
# ════════════════════════════════════════════════════════════════════

_DUR_KW = ("工期", "总工期", "计划工期", "合同工期", "质保期", "保修期",
           "缺陷责任期", "养护期", "服务期限", "服务期", "保修年限")
_CAT_ALIAS = {"总工期": "工期", "计划工期": "工期", "合同工期": "工期",
              "服务期": "服务期限", "保修年限": "保修期"}
_CAT_LABEL = {"工期": "工期", "质保期": "质保期", "保修期": "保修期",
              "缺陷责任期": "缺陷责任期", "养护期": "养护期",
              "服务期限": "服务期限"}

_RE_DUR = re.compile(
    r"(工期|总工期|计划工期|合同工期|质保期|保修期|缺陷责任期|养护期|服务期限|服务期|保修年限)"
    # ⚠️ 顿号必须算分项边界：「防水5年、装修3年」若让前一条把后一条吞进 post，
    # 第二个分项就**整条丢失**，后续「按对象比对」无从谈起。
    r"([^。；;，,、\n]{0,12}?)"
    r"(\d+(?:\.\d+)?)\s*"
    r"(个日历天|日历天|个月|天|日|月|年)"
    r"([^。；;，,、\n]{0,6})"
)
_RE_OP_LE = re.compile(r"(不超过|不大于|不高于|不得超过|不得高于|至多|最多|≤|<=|<|以内|以下|之内)")
_RE_OP_GE = re.compile(r"(不低于|不少于|不小于|不得低于|至少|≥|>=|>|以上|或以上)")
_RE_APPROX = re.compile(r"(约|左右|暂定|预计|拟|宜|尽可能|大约|按实际|不少于?约)")

_DAY_UNITS = ("个日历天", "日历天", "天", "日")
_MONTH_UNITS = ("个月", "月")
_YEAR_UNITS = ("年",)


# ── 条款对象（v12.0.0）──────────────────────────────────────────────
#
# 病灶（2026-10-28 实测）：保修条款「屋面防水 6 年、装修 3 年、其余按法规」被抽成
# 两条同 ``cat=保修期`` 的约束，比对时**不区分对象**，拿屋面防水的 6 年去判装修的
# 3 年 → 假偏离。修法：把年限**紧邻前置的工程对象**一并抽出来，正文侧同法抽取，
# 只与同一对象的段落比对。对象抽不出（`我方承诺保修期1年` 这类）→ 空串，退回原口径。

#: 对象串的边界（句读）。**不含冒号**：冒号两侧的两种排布都要能取到对象 ——
#: `质量保修：屋面防水工程保修期`（冒号后是对象）与 `① 屋面防水：保修期 6 年`
#: （冒号前是对象），故冒号留给 ``_object_before`` 按「哪侧非空取哪侧」处理。
_OBJ_BOUNDS = "，,；;。、\n"
#: 出现即**不是**工程对象（是主语 / 状语 / 动作）
_OBJ_BAD_TOKENS = (
    "计算", "之日起", "日期", "时间", "规定", "要求", "标准", "期限",
    "投标人", "中标人", "招标人", "我方", "承诺", "必须", "应当", "保证",
    "本工程", "本项目", "施工", "编制", "设计", "按", "为", "是", "本", "该",
)
_RE_OBJ_HEAD_NOISE = re.compile(r"^[^\u4e00-\u9fff]+")
_RE_OBJ_TAIL_ENG = re.compile(r"(?:工程|部分|部位)$")


def _object_before(text: str, end: int) -> str:
    """取「年限关键词」紧邻前置的工程对象（`…屋面防水工程保修期` → `屋面防水`）。

    取不到 / 不像对象（主语、状语、带数字、过长）→ 空串。
    """
    start = end
    while start > 0 and text[start - 1] not in _OBJ_BOUNDS:
        start -= 1
    raw = text[start:end]
    # 冒号两侧二选一：「质量保修：屋面防水工程」取后半，「① 屋面防水：」取前半
    parts = re.split(r"[:：]", raw)
    if len(parts) > 1:
        raw = parts[-1] if parts[-1].strip(" 　") else parts[-2]
    s = _RE_OBJ_HEAD_NOISE.sub("", raw.strip())
    s = s.strip(" 　的")
    s = _RE_OBJ_TAIL_ENG.sub("", s)
    s = s.strip(" 　的为是")
    if not s or len(s) < 2 or len(s) > 10:
        return ""
    if re.search(r"\d", s):
        return ""
    if any(t in s for t in _OBJ_BAD_TOKENS):
        return ""
    return s


def _obj_match(a: str, b: str) -> bool:
    """对象是否同一（`屋面防水` 与 `屋面防水工程` 归一后视为同一）。"""
    x, y = _norm(a), _norm(b)
    if not x or not y:
        return False
    return x == y or x in y or y in x


def _unit_class(unit: str) -> str:
    u = (unit or "").strip()
    if u in _DAY_UNITS:
        return "day"
    if u in _MONTH_UNITS:
        return "month"
    if u in _YEAR_UNITS:
        return "year"
    return ""


def _op_of(text: str) -> Optional[str]:
    if _RE_OP_LE.search(text or ""):
        return "le"
    if _RE_OP_GE.search(text or ""):
        return "ge"
    return None


def _extract_constraints(text: str) -> List[Dict[str, Any]]:
    """从一段文本抽取「期限类」数值约束。

    Returns: [{cat, op('le'|'ge'|None), value(float), unit, unit_class,
               approx(bool), raw, object}]  —— 同 cat+object+op+value+unit 去重。

    ``object`` 是该年限**紧邻前置**的工程对象（`屋面防水` / `装修`），
    抽不出时为 ``""``（此时退回全文口径比对，不按对象分组）。
    """
    out: List[Dict[str, Any]] = []
    seen = set()
    for m in _RE_DUR.finditer(text or ""):
        kw, mid, val, unit, post = m.group(1), m.group(2), m.group(3), m.group(4), m.group(5)
        cat = _CAT_ALIAS.get(kw, kw)
        try:
            value = float(val)
        except ValueError:
            continue
        ctx = f"{mid}{post}"
        op = _op_of(ctx)
        approx = bool(_RE_APPROX.search(ctx))
        obj = _object_before(text or "", m.start())
        key = (cat, obj, op, value, unit)
        if key in seen:
            continue
        seen.add(key)
        out.append({
            "cat": cat, "op": op, "value": value, "unit": unit,
            "unit_class": _unit_class(unit), "approx": approx,
            "raw": m.group(0).strip(), "object": obj,
        })
    return out


def _constraints_from_key_params(parse_result: Dict[str, Any]) -> List[Dict[str, Any]]:
    """key_params 的宽松抽取路径不带「工期」字样（text 常为「180日历天」），
    故按其 item 归类补出约束。"""
    out: List[Dict[str, Any]] = []
    params = parse_result.get("key_params") or []
    if not isinstance(params, list):
        return out
    for kp in params:
        if not isinstance(kp, dict):
            continue
        item = str(kp.get("item") or "").strip()
        cat = _CAT_ALIAS.get(item, item)
        if cat not in _CAT_LABEL:
            continue
        try:
            value = float(str(kp.get("value") or "").strip())
        except ValueError:
            continue
        unit = str(kp.get("unit") or "").strip()
        if not _unit_class(unit):
            continue
        text = str(kp.get("text") or "")
        out.append({
            "cat": cat, "op": _op_of(text), "value": value, "unit": unit,
            "unit_class": _unit_class(unit), "approx": bool(_RE_APPROX.search(text)),
            "raw": text or f"{item}{value}{unit}", "object": "",
        })
    return out


def _tender_constraints(parse_result: Dict[str, Any]) -> List[Dict[str, Any]]:
    """汇总招标侧的期限约束（附来源键），去重。"""
    out: List[Dict[str, Any]] = []
    seen = set()

    def _push(cons: List[Dict[str, Any]], source: str) -> None:
        for c in cons:
            key = (c["cat"], c.get("object") or "", c["op"], c["value"], c["unit"])
            if key in seen:
                continue
            seen.add(key)
            c = dict(c)
            c["source"] = source
            out.append(c)

    for clause in parse_result.get("star_clauses") or []:
        _push(_extract_constraints(_field(clause, "content", "text")), "star_clauses")
    for clause in parse_result.get("red_line_clauses") or []:
        _push(_extract_constraints(_field(clause, "content", "text")), "red_line_clauses")
    for clause in parse_result.get("disqualify_clauses_structured") or []:
        _push(_extract_constraints(_field(clause, "content", "text")),
              "disqualify_clauses_structured")
    _push(_constraints_from_key_params(parse_result), "key_params")
    return out


_MISSING_SOURCES = ("star_clauses", "qualification_reqs", "format_requirements")


def _check_constraints(parse_result: Dict[str, Any], draft_text: str,
                       ) -> Tuple[List[Dict[str, str]], List[Dict[str, str]], List[Dict[str, str]]]:
    """期限约束比对。返回 (missing, deviation, risk)。

    ## 比对口径（v12.0.0：条款对象 + 同一段落）

    同一 ``cat``（如「保修期」）下可能有多条约束，**各自对应不同工程对象**
    （屋面防水 / 装修）。旧实现按 ``cat`` 取成稿的全部同年限值逐一比对，
    于是拿屋面防水的年限去判装修 → 假偏离。现在：

    1. 条款侧能抽出对象 → 只与成稿**同对象**的段落比对（对象走 ``_object_before``，
       两侧同法抽取，`质量保修：屋面防水工程保修期` 与 `① 屋面防水：保修期` 能对上）；
    2. 条款侧抽不出对象、但该 ``cat`` 在招标里有多个分项 → 不硬判，转「人工核对」；
    3. 其余情况沿用全文口径（单约束条款行为不变）。
    """
    missing: List[Dict[str, str]] = []
    deviation: List[Dict[str, str]] = []
    risk: List[Dict[str, str]] = []

    tender = _tender_constraints(parse_result)
    if not tender:
        return missing, deviation, risk
    draft_cons = _extract_constraints(draft_text)
    by_cat: Dict[str, List[Dict[str, Any]]] = {}
    for c in draft_cons:
        by_cat.setdefault(c["cat"], []).append(c)

    # 同一 cat 下是否有多条约束：抽不出对象时不能确定这条说的是哪个分项
    _cnt_by_cat: Dict[str, int] = {}
    for t in tender:
        _cnt_by_cat[t["cat"]] = _cnt_by_cat.get(t["cat"], 0) + 1
    multi_cons_cats = {c for c, n in _cnt_by_cat.items() if n > 1}

    seen = set()
    for t in tender:
        cat, unit = t["cat"], t["unit"]
        obj = t.get("object") or ""
        item = _excerpt(f"{obj}：{t['raw']}" if obj else t["raw"])
        key = "con:" + _norm(item)
        if key in seen:
            continue
        seen.add(key)
        label = f"{obj}{_CAT_LABEL.get(cat, cat)}" if obj else _CAT_LABEL.get(cat, cat)
        expected = ("" if t["op"] is None else ("≤" if t["op"] == "le" else "≥")) + \
                   f"{_fmt_num(t['value'])}{unit}"

        if t["approx"]:
            risk.append({
                "item": item,
                "level": "中",
                "why": f"招标对「{label}」用了约数表述（原文：{item}），不能作为硬约束自动比对",
                "advice": f"请人工确认成稿的「{label}」是否落在招标可接受区间",
                "source": t["source"],
            })
            continue

        if not obj and cat in multi_cons_cats:
            # 同一 cat 有多条约束但抽不出对象 —— 判不出这条说的是哪个分项
            risk.append({
                "item": item,
                "level": "低",
                "why": (f"无法确定条款对象（「{cat}」在招标中拆成 {_cnt_by_cat.get(cat, 1)} 条），"
                        f"不能自动比对，避免拿别的分项年限误判"),
                "advice": f"人工核对成稿「{cat}」各分项是否分别满足：{item}",
                "source": t["source"],
            })
            continue

        if obj:
            drafts = [d for d in by_cat.get(cat, [])
                      if _obj_match(obj, d.get("object") or "")]
        else:
            drafts = by_cat.get(cat, [])

        if not drafts:
            if obj:
                # 对象已知，但成稿没有该对象的年限：对象出现→值缺失；对象不出现→整条缺失
                if _norm(obj) in _norm(draft_text):
                    risk.append({
                        "item": item,
                        "level": "中",
                        "why": f"成稿出现「{obj}」但同段未见 {_CAT_LABEL.get(cat, cat)} 年限，无法核对",
                        "advice": f"在「{obj}」的段落内明确写出 {_CAT_LABEL.get(cat, cat)}{expected}",
                        "source": t["source"],
                    })
                elif t["source"] in _MISSING_SOURCES:
                    missing.append({
                        "item": item,
                        "source": t["source"],
                        "why": f"要求「{label}{expected}」，成稿全文未见「{obj}」相关承诺",
                        "advice": f"在正文「{obj}」段落明确写出「{label}{expected}」并给出保障措施",
                    })
                else:
                    risk.append({
                        "item": item,
                        "level": "中",
                        "why": f"招标给出「{label}{expected}」，成稿未见该分项，无法核对",
                        "advice": f"核对成稿是否需要写明「{label}」（当前来源：{t['source']}）",
                        "source": t["source"],
                    })
                continue
            if t["source"] in _MISSING_SOURCES:
                missing.append({
                    "item": item,
                    "source": t["source"],
                    "why": f"要求「{label}{expected}」，成稿全文未见「{label}」相关指标",
                    "advice": f"在正文明确写出「{label}」承诺（目标值 {expected}）并给出保障措施",
                })
            else:
                risk.append({
                    "item": item,
                    "level": "中",
                    "why": f"招标给出「{label}{expected}」，成稿未见该指标，无法核对",
                    "advice": f"核对成稿是否需要写明「{label}」（当前来源：{t['source']}）",
                    "source": t["source"],
                })
            continue

        # 逐条比对（已按对象收窄，不再跨分项）；任一违反 → 偏离；单位口径不同 → 风险
        violation: Optional[Dict[str, Any]] = None
        unit_mismatch = False
        for d in drafts:
            if d["unit_class"] != t["unit_class"]:
                unit_mismatch = True
                continue
            if t["op"] == "le":
                bad = d["value"] > t["value"]
            elif t["op"] == "ge":
                bad = d["value"] < t["value"]
            else:  # 招标直接给定值 → 不等即不一致
                bad = d["value"] != t["value"]
            if bad:
                violation = d
                break
        if violation is not None:
            actual = f"{_fmt_num(violation['value'])}{violation['unit']}"
            deviation.append({
                "item": item,
                "expected": f"{label}{expected}",
                "found": f"{label}{actual}",
                "advice": (f"将成稿「{label}」表述改为{expected}口径；"
                           f"若确需偏离，须在偏离表中如实申报"),
                "source": t["source"],
            })
        elif unit_mismatch:
            d = next(d for d in drafts if d["unit_class"] != t["unit_class"])
            risk.append({
                "item": item,
                "level": "中",
                "why": (f"招标要求{expected}（{t['unit']}），成稿写"
                        f"{_fmt_num(d['value'])}{d['unit']}，单位口径不同无法自动比对"),
                "advice": f"人工换算并确认成稿「{label}」是否满足 {expected}",
                "source": t["source"],
            })
    return missing, deviation, risk


def _fmt_num(v: float) -> str:
    return str(int(v)) if float(v).is_integer() else str(v)


# ════════════════════════════════════════════════════════════════════
# 4. 风险模式（全部落在成稿侧，可回显原文）
# ════════════════════════════════════════════════════════════════════

_RE_PH_HIGH = re.compile(r"(待填写|请填写|未填写|待录入|待补录|TODO|TBD|XXX|xx公司|XXX公司)")
_RE_PH_MID = re.compile(r"(待核实|待确认|待补充|待完善|待定|请补充|【待|\[待|（待|丢失)")

_RE_CERTNO = re.compile(r"(证书编号|证书号|证号|注册号|专利号|备案号|资质证书编号)"
                        r"\s*[:：]?\s*([A-Za-z0-9\-]{5,})")
_RE_HONOR = re.compile(r"(国家级|省部级|鲁班奖|詹天佑奖|优质工程奖|AAA信用|守合同重信用)")

_RE_PRJ_NAME = re.compile(r"([\u4e00-\u9fffA-Za-z0-9]{2,18}?项目)")
_PRJ_GENERIC_PREFIX = ("本", "该", "上述", "拟建", "在建", "招标", "投标", "类似",
                       "相关", "工程", "建设", "其他", "某", "各", "所有", "此项")

_RE_ANON_REQ = re.compile(
    r"(暗标|匿名(评审|标|编制|评审)|不得出现[^。；\n]{0,12}(投标人|供应商|公司|单位)?名称"
    r"|不得出现任何[^。；\n]{0,10}(标识|名称|字样)|不得体现[^。；\n]{0,8}(投标人|供应商|公司))")
_RE_COMPANY = re.compile(r"([\u4e00-\u9fff]{2,20}(?:有限公司|有限责任公司|集团公司|建工集团|建设集团|工程局))")


def _check_risk(parse_result: Dict[str, Any], draft_text: str,
                draft_norm: str) -> List[Dict[str, str]]:
    risk: List[Dict[str, str]] = []
    seen = set()

    # 4.1 占位符
    ph_seen = set()
    for sent in _iter_sentences(draft_text):
        hi = _RE_PH_HIGH.search(sent)
        mid = _RE_PH_MID.search(sent)
        m = hi or mid
        if not m:
            continue
        token = m.group(1)
        if token in ph_seen:
            continue
        ph_seen.add(token)
        risk.append({
            "item": _excerpt(sent),
            "level": "高" if hi else "中",
            "why": f"成稿出现占位符「{token}」，属未落定的待补内容",
            "advice": "补齐该处内容；确无资料的按知识库口径标注并列入人工核对清单",
            "source": "draft",
        })

    # 4.2 可核查编号与荣誉（无知识库输入 → 不判真伪，只提示逐字核对）
    for m in _RE_CERTNO.finditer(draft_text):
        key = "cert:" + m.group(0)[:24]
        if key in seen:
            continue
        seen.add(key)
        risk.append({
            "item": _excerpt(m.group(0)),
            "level": "中",
            "why": "成稿出现证书/注册/专利等可核查编号，本模块无法核验真伪",
            "advice": "逐字比对证书原件/扫描件，确认编号、有效期与主体一致后方可提交",
            "source": "draft",
        })
    for m in _RE_HONOR.finditer(draft_text):
        key = "honor:" + m.group(1)
        if key in seen:
            continue
        seen.add(key)
        risk.append({
            "item": _excerpt(m.group(0)),
            "level": "中",
            "why": f"成稿出现「{m.group(1)}」类荣誉/信用表述，须与可证明材料一致",
            "advice": "核实是否有对应获奖/信用证明，无证明则删除该表述（零幻觉底线）",
            "source": "draft",
        })

    # 4.3 疑他项目名称残留（低）
    names = set()
    for m in _RE_PRJ_NAME.finditer(draft_text):
        name = m.group(1)
        prefix = name[:-2]
        if len(prefix) < 4:
            continue
        if any(tok in prefix for tok in _PRJ_GENERIC_PREFIX):
            continue
        names.add(name)
    if names:
        key = "prj:" + "|".join(sorted(names))[:24]
        if key not in seen:
            seen.add(key)
            risk.append({
                "item": _excerpt("、".join(sorted(names))),
                "level": "低",
                "why": "成稿出现具体「XX项目」专名（非本项目/该工程等泛称），疑他家项目残留",
                "advice": "核对项目名称是否为本次投标项目，非本项目名称一律替换",
                "source": "draft",
            })

    # 4.4 暗标场景残留公司标识（高）—— 仅当招标文本出现暗标/匿名要求时启用
    tender_text = _join_tender_text(parse_result)
    if tender_text and _RE_ANON_REQ.search(tender_text):
        leaks: List[str] = []
        for ent in parse_result.get("third_party_entities") or []:
            name = _field(ent, "name")
            if name and _norm(name) in draft_norm:
                leaks.append(name)
        for m in _RE_COMPANY.finditer(draft_text):
            leaks.append(m.group(1))
        leaks = list(dict.fromkeys(leaks))
        if leaks:
            risk.append({
                "item": _excerpt("、".join(leaks)),
                "level": "高",
                "why": "招标文件含暗标/匿名要求，成稿出现公司全称或第三方单位名，属暗标泄漏",
                "advice": "全文（含页眉页脚/目录/附表/文档属性）将公司标识泛化为中性表述",
                "source": "draft",
            })
    return risk


def _join_tender_text(parse_result: Dict[str, Any]) -> str:
    """拼接 parse_result 的文本类字段，用于「招标是否含某要求」的判定。"""
    buf: List[str] = []
    for key in ("star_clauses", "red_line_clauses", "disqualify_clauses_structured",
                "format_requirements", "qualification_reqs", "mandatory_declarations",
                "score_items"):
        for item in parse_result.get(key) or []:
            buf.append(_field(item, "content", "text", "description", "name"))
    return " ".join(buf)


# ════════════════════════════════════════════════════════════════════
# 5. 主入口
# ════════════════════════════════════════════════════════════════════

def _dedup_cap(items: List[Dict[str, str]]) -> List[Dict[str, str]]:
    out: List[Dict[str, str]] = []
    seen = set()
    for it in items:
        key = _norm(it.get("item", "")) + "|" + str(it.get("source", ""))
        if key in seen:
            continue
        seen.add(key)
        out.append(it)
        if len(out) >= _MAX_LIST:
            break
    return out


def review_before_submit(parse_result: Dict[str, Any], draft_text: str,
                         *, draft_path: str = "") -> Dict[str, Any]:
    """对照招标要求审查成稿，返回三级清单（缺失 / 偏离 / 风险）。

    Args:
        parse_result: ``parse_tender`` 产出的解析结果（dict）。
        draft_text: 成稿全文文本；为空且给了 ``draft_path`` 时自行用 python-docx 读取。
        draft_path: 成稿 docx 路径（可选）。

    Returns:
        ``{'summary': {'missing','deviation','risk','verdict'},
           'missing': [...], 'deviation': [...], 'risk': [...],
           'boundaries': [...]}``
    """
    if not isinstance(parse_result, dict):
        parse_result = {}
    text = draft_text if isinstance(draft_text, str) else ""
    if not text.strip() and draft_path:
        text = _read_docx_text(draft_path)

    missing: List[Dict[str, str]] = []
    deviation: List[Dict[str, str]] = []
    risk: List[Dict[str, str]] = []

    if not text.strip():
        # 成稿读不到 → 无法对照，属高风险，明确不放行
        risk.append({
            "item": _excerpt(draft_path) or "成稿正文为空",
            "level": "高",
            "why": "未能读取成稿正文，无法完成对照审查",
            "advice": "确认成稿路径可读（docx 未损坏/未加密）后重跑审查",
            "source": "draft",
        })
        return _compose(parse_result, text, missing, deviation, risk)

    draft_norm = _norm(text)

    # 5.1 形式要件
    m, r = _check_format_requirements(parse_result, draft_norm)
    missing += m
    risk += r

    # 5.2 星号条款（含数值期限者走约束比对，避免与缺失重复计数）
    star_items, star_constrained = _split_constrained(parse_result.get("star_clauses"))
    m, r = _check_response_clauses(star_items, "star_clauses", draft_norm)
    missing += m
    risk += r

    # 5.3 资格要求
    m, r = _check_response_clauses(parse_result.get("qualification_reqs"),
                                   "qualification_reqs", draft_norm)
    missing += m
    risk += r

    # 5.4 数值期限约束（缺失 / 偏离 / 风险）
    m, d, r = _check_constraints(parse_result, text)
    missing += m
    deviation += d
    risk += r

    # 5.5 成稿侧风险模式
    risk += _check_risk(parse_result, text, draft_norm)

    return _compose(parse_result, text, missing, deviation, risk,
                    star_constrained=star_constrained)


def _split_constrained(clauses: Any) -> Tuple[List[Any], int]:
    """把「含数值期限约束」的星号条款从关键词检查里摘出（其是否响应由约束比对负责）。"""
    plain: List[Any] = []
    n = 0
    for c in clauses or []:
        content = _field(c, "content", "text")
        if _extract_constraints(content):
            n += 1
            continue
        plain.append(c)
    return plain, n


def _compose(parse_result: Dict[str, Any], text: str,
             missing: List[Dict[str, str]], deviation: List[Dict[str, str]],
             risk: List[Dict[str, str]], star_constrained: int = 0) -> Dict[str, Any]:
    missing = _dedup_cap(missing)
    deviation = _dedup_cap(deviation)
    risk = _dedup_cap(risk)

    high_risk = any(r.get("level") == "高" for r in risk)
    mid_risk = any(r.get("level") == "中" for r in risk)
    # ── v12.0.0：本模块**不出提交判决** ──
    # 原先这里给三档「不建议提交 / 需修正 / 可提交」，被 HTML 内嵌后与
    # FinalReadiness 的「技术标可提交，整套投标文件待补」同页并存 ——
    # 同一份产物两个相反结论，用户在封标现场根本不知道该信哪个。
    #
    # 现在只出**分项标记**（不进判决体系），提交判决统一由
    # `build_final_readiness()` 出，本模块的值只在报告里作为"我查到了什么"。
    try:
        from .final_readiness import _is_nontech_finding as _is_nf
    except Exception:  # noqa: BLE001
        def _is_nf(_x):  # noqa: E306
            return False

    if any(not _is_nf(m) for m in missing) or high_risk:
        finding_level = "needs_fix"            # 有真技术缺失或高风险
    elif missing or deviation or mid_risk:
        finding_level = "form_manual_only"     # 只剩形式/商务/资格待办
    else:
        finding_level = "clean"
    verdict = _FINDING_LABEL[finding_level]

    boundaries = [
        "非期限类技术参数（面积/栋数/高度/层数等）不做数值偏离判决，仅由人工核对。",
        "资质/业绩真伪无法判定：parse_result 不含企业知识库，本模块只对可核查编号/荣誉提示人工核验。",
        "他项目名称检测基于「XX项目」专名形态，泛称（本项目/该工程/招标项目）不计。",
        "暗标泄漏检查仅在招标文本出现暗标/匿名要求时启用（parse_result 无独立暗标开关）。",
        "商务/报价/纯程序类条款也会被计入缺失清单；是否转交商务标由人工判断。",
    ]
    if star_constrained:
        boundaries.append(
            f"另有 {star_constrained} 条星号条款含数值期限，已改走数值比对（缺失/偏离），不重复计入关键词缺失。")

    return {
        "summary": {
            "missing": len(missing),
            "deviation": len(deviation),
            "risk": len(risk),
            # v12.0.0：`verdict` 只是**显示文案**（给报告直接印），
            # 机检请读 `finding_level`（needs_fix / form_manual_only / clean）。
            # 两人分工：判决由 `build_final_readiness()` 出，本模块只报"查到了什么"。
            "verdict": verdict,
            "finding_level": finding_level,
            "draft_chars": len(text),
        },
        "missing": missing,
        "deviation": deviation,
        "risk": risk,
        "boundaries": boundaries,
    }
