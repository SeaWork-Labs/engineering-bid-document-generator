# -*- coding: utf-8 -*-
"""从招标文件解析结果自动提取项目参数（名称/工期/类型/内容），减少手工输入。

用法：from auto_extract import auto_extract_params
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Dict


def _all_text(pr: dict) -> str:
    """把 parse_result 中所有字符串字段拼起来，便于正则检索。"""
    chunks: list[str] = []

    def walk(obj: Any) -> None:
        if isinstance(obj, dict):
            for v in obj.values():
                walk(v)
        elif isinstance(obj, list):
            for v in obj:
                walk(v)
        elif isinstance(obj, str):
            chunks.append(obj)

    walk(pr)
    return "\n".join(chunks)


def _name_from_tender_doc(tender_file: str) -> str:
    """直接读招标文件 docx 封面，提取「（项目名称）」标签前的项目名。

   覆盖《武汉市工程建设项目招标文件通用示范文本》这类：项目名写在前、
   「（项目名称）」标签在后、parser 结构化结果未保留封面原文的情况。
   例：『云锦里片区改造项目房屋征收拆除服务（2 片区）（项目名称）    /（标段/包名称）服务 招标』
   应提取出『云锦里片区改造项目房屋征收拆除服务（2 片区）』。
    """
    if not tender_file:
        return ""
    try:
        from docx import Document  # 局部导入，避免无 docx 环境时模块加载失败
        doc = Document(tender_file)
    except Exception:
        return ""
    for p in doc.paragraphs[:80]:  # 只看封面区域
        t = p.text.strip()
        if not t or '项目名称' not in t:
            continue
        m = re.search(r"([^\n]{2,60}?)\s*[（(]项目名称[)）]", t)
        if not m:
            continue
        v = m.group(1).strip()
        # 排除表格头/占位/否决表等非项目名的行
        if any(k in v for k in ('工程名称', '否决', '说明表', '投标人名称', '标段', '包名称')):
            continue
        v = re.sub(r"^.*?[工程名称项目][：:]\s*", "", v)  # 去掉残留前缀
        v = v.strip(' /-—_、，。')
        if len(v) >= 4 and not re.search(r"[（(]\s*项目名称", v):
            return v
    return ""


def _extract_name(pr: dict, tender_file: str) -> str:
    """项目名称：优先招标文件封面「（项目名称）」标签，其次解析结果，再次文件名。"""
    # 1. 直接读招标文件封面（通用示范文本：项目名写在前、标签在后，最可靠）
    name = _name_from_tender_doc(tender_file)
    if name:
        return name
    text = _all_text(pr)
    # 2. 解析结果标准格式「项目名称：XXX」（字符类排除空白，避免匹配到纯空格后 strip 为空）
    m = re.search(r"项目名称[：:]\s*([^\s\n（(][^\n（(]{2,59})", text)
    if m and m.group(1).strip():
        return m.group(1).strip()
    m = re.search(r"工程名称[：:]\s*([^\s\n（(][^\n（(]{2,59})", text)
    if m and m.group(1).strip() and '评标' not in m.group(1):
        return m.group(1).strip()
    # 3. 文件名回退
    stem = Path(tender_file).stem
    stem = re.sub(r"^（招标文件）", "", stem).strip()
    stem = re.sub(r"[（(].*?[)）]", "", stem).strip()
    stem = re.sub(r"[-—_]*招标文件.*$", "", stem).strip(" -—_")
    return stem or "工程项目"


def _extract_duration(pr: dict) -> int:
    """工期（日历天）：匹配「工期…N 日历天 / N 天 / 总工期 N」等。"""
    text = _all_text(pr)
    patterns = [
        r"工期[^。\n]{0,20}?(\d+)\s*(?:日历天|天|个?月)",
        r"总工期[^。\n]{0,10}?(\d+)\s*(?:日历天|天)",
        r"计划工期[^。\n]{0,10}?(\d+)\s*(?:日历天|天)",
        r"(\d+)\s*日历天",
    ]
    for pat in patterns:
        m = re.search(pat, text)
        if m:
            v = int(m.group(1))
            if 15 <= v <= 3650:
                return v
    return 0


def _extract_bid_type(pr: dict, work_content: str) -> str:
    """工程类型：construction / service，按内容关键词粗判。"""
    text = _all_text(pr) + "\n" + work_content
    service_kw = ("服务", "保洁", "维护", "物业", "养护", "运维", "清洗", "消毒")
    construct_kw = ("施工", "改造", "安装", "拆除", "土建", "装修", "消防", "排危", "市政", "结构")
    s = sum(1 for k in service_kw if k in text)
    c = sum(1 for k in construct_kw if k in text)
    return "service" if s > c else "construction"


def auto_extract_params(pr: dict, tender_file: str) -> Dict[str, Any]:
    """自动提取参数；提取不到返回空值，由调用方决定是否要求用户补充。"""
    name = _extract_name(pr, tender_file)
    duration = _extract_duration(pr)
    bid_type = _extract_bid_type(pr, "")
    return {
        "name": name,
        "duration": duration,
        "bid_type": bid_type,
    }
