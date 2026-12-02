# -*- coding: utf-8 -*-
"""招标解析结果清洗：过滤启发式解析产生的噪声，提升章节规划与评分响应质量。

启发式解析（parser.py）会把日期、地址、条款编号、评分档次（优为/良为…）
等误当作评分项；technical_chapters 也会混入「商务标最终/投标报价/技术评审」
等评标办法类别名。本模块在脚本层（CLI）统一清洗后再交给规划与补强，
不改动 parser 本身，避免破坏既有测试基线。
"""
from __future__ import annotations

import re

_DATEISH = re.compile(
    r"\d+\s*年|\d+\s*月|\d+\s*日|\d+\s*时|截止|开标|注册登记|网址|名\s*称|地\s*址|电话|"
    r"北京时间|交易平台|解密提示|报名|投标保证金递交"
)
_NOISE_PREFIXES = (
    "优为", "良为", "一般为", "差为", "的扣", "的，", "分钟（", "投标人可同时对",
    "构成本", "份数：", "小微企业", "满足条件", "政府采购", "串通投标", "H的取值",
    "开标时间", "招标人发出", "☑", "□",
)
_NUMBER_ONLY = re.compile(r"^\d+(\.\d+)*[\.、]?\s*$")
_TECH_CHAPTER_DENY = ("商务标", "报价", "评审", "评标")
_TECH_SCORE_PHRASES = (
    "施工方案", "技术措施", "保障措施", "进度计划", "质量保证", "安全措施",
    "文明施工", "环保", "应急预案", "成品保护", "保修", "平面布置", "组织管理",
    "劳动力", "材料供应", "机械设备", "项目管理班子", "工程概况", "季节性施工",
    "排危", "拆除", "消防改造", "施工部署", "创优", "施工组织设计",
)
# v9.4.1: 结构化来源（评分表专用列 / LLM 抽取）的评分项名称已足够干净，
# 豁免「名称必须含『得分』」的启发式硬规则，否则真实评分项会被全部丢弃。
_TRUSTED_SCORE_SOURCES = ("parser_score_table", "parser_score_table_inline", "llm", "score_table")
# 商务/报价类评分因素：技术标不响应
_COMMERCIAL_FACTORS = ("商务评审", "投标报价", "其他评审", "报价")

_COMMERCIAL_FORM_DENY = (
    "报价", "价格", "金额", "违约", "保证金", "联合体", "营业执照", "许可证",
    "注册建造师", "符合第二章", "符合第八章", "澄清", "串通",
    "弄虚作假", "政府采购", "预留份额", "材料用量", "混凝土用量", "投标工期",
    "投标文件能正常打开", "投标总报价", "安全防护、文明施工及环境保护费",
    "深基坑支护费", "桩基工程", "评标委员会", "开标", "投标人名称", "投标函",
    "误期", "商品混凝土", "工程质量标准", "对质量目标的承诺", "对文明施工管理目标的承诺",
    "对安全生产管理目标的承诺",
    "评分标准", "评审标准", "评审", "评标", "招标", "须知",
)


def _cjk_count(text: str) -> int:
    return sum(1 for ch in text if "\u4e00" <= ch <= "\u9fff")


def is_good_score_item(item) -> bool:
    """技术标专用评分项清洗：只保留技术评审类条目。

    丢弃：日期/地址/编号/评分档次碎片、评标办法类别（投标报价/技术评审）、
    形式评审与商务/资格条款（报价、保证金、资质证书、联合体等）。
    """
    name = (item.get("name") or item.get("title") or "").strip()
    if not name:
        return False
    if _NUMBER_ONLY.match(name):
        return False
    if name.startswith(_NOISE_PREFIXES):
        return False
    if _DATEISH.search(name):
        return False
    if _cjk_count(name) < 4:
        return False
    trusted = item.get("source") in _TRUSTED_SCORE_SOURCES
    if trusted:
        # 结构化来源：仅校验分值为正，且不属于商务/报价类评分因素
        if not (item.get("score") or 0) > 0:
            return False
        factor = (item.get("factor") or "").strip()
        if any(k in factor for k in _COMMERCIAL_FACTORS) and "技术" not in factor:
            return False
        return True
    if "得分" not in name:
        return False
    if any(k in name for k in _COMMERCIAL_FORM_DENY):
        return False
    return True


def is_good_tech_chapter(name: str) -> bool:
    """技术标一级章节清洗：丢弃评标办法类别名与碎片。"""
    name = (name or "").strip()
    if not name:
        return False
    if any(k in name for k in _TECH_CHAPTER_DENY):
        return False
    if _NUMBER_ONLY.match(name):
        return False
    if _cjk_count(name) < 4:
        return False
    return True


# P1-2: 资格审查条件清洗——过滤启发式解析产生的碎片。
_QUAL_KEYWORDS = (
    "具备", "具有", "持有", "注册", "资质", "资格", "证书", "业绩",
    "人员", "财务", "等级", "施工", "专业", "工程师",
)
# 以数字/量词开头的碎片（少于3日 / 不少于15分钟 / 近3年… 中的噪声片段）
_QUAL_NUM_LEAD = re.compile(
    r'^\s*(?:少于|不少于|大于|小于|不低于|不高于|超过|近\d+|'
    r'\d+\s*(?:日|天|年|月|个|人|份|套|万元|万|%|％))'
)


def is_good_qualification_req(item) -> bool:
    """资格要求清洗：保留有效资质/业绩/人员/财务条款，剔除碎片。"""
    content = (item.get("content") or item.get("text") or "").strip()
    if not content:
        return False
    if len(content) < 8:                 # 长度过短
        return False
    if "|" in content:                   # 表格拼接碎片
        return False
    if _QUAL_NUM_LEAD.match(content):     # 以数字/量词开头
        return False
    if not any(k in content for k in _QUAL_KEYWORDS):  # 不含资质/动词关键词
        return False
    return True


def clean_parse_result(pr: dict) -> dict:
    """返回清洗后的 parse_result（浅拷贝，不修改入参）。"""
    if not isinstance(pr, dict):
        return pr
    pr = dict(pr)
    pr["technical_chapters"] = [
        it for it in (pr.get("technical_chapters") or [])
        if is_good_tech_chapter(it.get("name") or "")
    ]
    # 评分项：过滤 + 按规范化名称去重（保留分值最高的一条）
    cleaned_items: dict[str, dict] = {}
    for it in (pr.get("score_items") or []):
        if not is_good_score_item(it):
            continue
        name = (it.get("name") or it.get("title") or "").strip()
        norm = _normalize_item_name(name)
        if norm not in cleaned_items or (it.get("score") or 0) > (cleaned_items[norm].get("score") or 0):
            cleaned_items[norm] = it
    pr["score_items"] = list(cleaned_items.values())
    # P1-1: technical_chapters 清洗后为空时，回退用评分因素名称作为章节来源
    # （评分表「技术评审」9 个评分因素 = 9 章，与评分项一一对应）。
    if not pr["technical_chapters"]:
        # v9.7.1: name 与 title 同值输出（下游按 title 取章节名，缺则正文趋同）
        _fallback: list = []
        for it in pr["score_items"]:
            if (it.get("score") or 0) <= 0:
                continue
            _n = _normalize_item_name((it.get("name") or it.get("title") or ""))
            _fallback.append({"name": _n, "title": _n,
                              "score": it.get("score") or 0,
                              "source": "score_factor"})
        pr["technical_chapters"] = _fallback
    # P1-2: 资格审查条件噪声过滤 + 按内容去重
    qual_out: list[dict] = []
    qual_seen: set[str] = set()
    for it in (pr.get("qualification_reqs") or []):
        if not is_good_qualification_req(it):
            continue
        c = (it.get("content") or "").strip()
        if c in qual_seen:
            continue
        qual_seen.add(c)
        qual_out.append(it)
    pr["qualification_reqs"] = qual_out
    return pr


def _normalize_item_name(name: str) -> str:
    """规范化评分项名称用于去重：去编号/空白/「（满分…」后缀。"""
    s = re.sub(r"^\s*\d+(\.\d+)*[\.、]?\s*", "", name)
    s = re.sub(r"\s+", "", s)
    s = re.split(r"（满分|\(满分", s)[0]
    return s.strip()
