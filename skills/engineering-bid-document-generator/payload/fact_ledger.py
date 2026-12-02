# -*- coding: utf-8 -*-
"""Fact Ledger —— 事实台账：把「零编造」从口号变成可机检的机制。

## 为什么需要它

标书里每个数字/事实都必须有来源，否则就是编造。长期的问题是**事后无法追溯**：
"这个 180 天哪来的""这个 3358.28 ㎡ 谁给的"，评审一问就答不上来，因为正文是
LLM 顺手写的，没人登记过出处。

本模块是**内部机检用**的台账（不进正文、不向投标人输出说明）：每条事实登记
「值 / 来源 / 适用范围」，正文、技术偏离表、附图共用**同一份台账**。
`audit()` 把下列情况判为 BLOCK（该条目不许进正文）：

1. `source_ref` 为空 —— 有来源类型但指不到具体条款/页码/字段/推算依据；
2. `source_type` 不在 `tender / kb / derived` 三值内；
3. 同一 key 出现**不同 value** —— 正是"项目经理前 10 年、后 5 年"那类事故；
4. 可追责事实被标成 `derived` —— 见下。

## 可追责事实白名单（关键护栏）

企业侧**可追责事实**——人员年限、设备铭牌型号、证书编号、已完成业绩、资质——
一旦写进标书就是可被追着要证明的承诺。取不到来源时**只能改写为定性表述，
不许推算具体数字**：

    ❌ 推算"项目经理具有 12 年经验"
    ✅ 定性"项目经理具有同类工程管理经验"
    ❌ 推算设备铭牌型号"XX-2000 型"
    ✅ 定性"配置同等级或更优设备"

这不是推翻"A 方案"（能定的定死、能推的推），而是在其上再加一层护栏：
**可追责的个人/企业事实不参与推算**；工程技术参数（工期、面积、材料量）仍按
原口径推算，但必须在 `source_ref` 里写清推算依据。
"""
from __future__ import annotations

import json
import re
from dataclasses import dataclass

__all__ = [
    "Fact",
    "FactLedger",
    "SOURCE_TYPES",
    "SOURCE_LABELS",
    "ACCOUNTABLE_KEYWORDS",
    "LEVEL_BLOCK",
    "LEVEL_WARN",
    "normalize_key",
    "accountable_category",
    "is_accountable",
    "suggest_qualitative",
]

#: 台账版本号（`to_json` 写出，便于将来兼容迁移）
SCHEMA_VERSION = 1

LEVEL_BLOCK = "BLOCK"
LEVEL_WARN = "WARN"

#: 合法来源类型（三选一）
SOURCE_TYPES = ("tender", "kb", "derived")

#: 来源类型的中文名（写进问题清单，人读得懂）
SOURCE_LABELS = {
    "tender": "招标条款",
    "kb": "知识库字段",
    "derived": "推算",
}

#: 可追责事实关键词（按类别分组；key 命中任一词即视为可追责）
#: 命中后：source_type == "derived" → BLOCK，必须改成定性表述。
ACCOUNTABLE_KEYWORDS = {
    "人员": (
        "年限", "工龄", "经验", "从业", "执业", "人员", "项目经理", "项目总工",
        "技术负责人", "建造师", "职称", "学历", "简历", "社保",
    ),
    "设备": (
        "型号", "铭牌", "品牌", "制造年份", "出厂年份", "产地", "设备名称",
    ),
    "证书": (
        "证书", "证号", "编号", "证件", "资格证", "执业证", "上岗证", "许可证",
    ),
    "业绩": (
        "业绩", "已完", "类似工程", "同类工程", "合同额", "中标", "获奖",
        "荣誉", "案例",
    ),
    "资质": (
        "资质", "信用等级", "认证", "注册资本", "净资产", "营业执照",
    ),
}

#: 各类可追责事实的定性改写模板（audit 的建议字符串直接取这里）
_QUALITATIVE_HINTS = {
    "人员": "项目经理具有同类工程管理经验",
    "设备": "配置同等级或更优设备",
    "证书": "具备相应资质证书（以证书扫描件为准）",
    "业绩": "具有同类工程业绩（详见业绩证明材料）",
    "资质": "具备相应企业资质（以资质证书为准）",
}

_WS_RE = re.compile(r"\s+")


def normalize_key(key: str) -> str:
    """归一化 key：去空白（含全角空格）、统一大小写，用于判重与冲突检测。

    只做「同一性」比较，不改写展示用的 `key` 原文。
    """
    s = str(key or "").replace("\u3000", " ")
    return _WS_RE.sub("", s).casefold()


def _normalize_value(value: str) -> str:
    """归一化 value：仅去空白 + 统一大小写（「180 日历天」≡「180日历天」）。"""
    s = str(value or "").replace("\u3000", " ")
    return _WS_RE.sub("", s).casefold()


def accountable_category(key: str) -> str | None:
    """返回 key 命中的可追责类别（人员/设备/证书/业绩/资质），未命中返回 None。"""
    k = normalize_key(key)
    for category, words in ACCOUNTABLE_KEYWORDS.items():
        if any(w in k for w in words):
            return category
    return None


def is_accountable(key: str) -> bool:
    """该 key 是否属于「可追责事实」（不得推算具体数字/型号/编号）。"""
    return accountable_category(key) is not None


def suggest_qualitative(key: str) -> str:
    """给出该 key 的定性改写建议（audit 的提示语、人工改稿时的模板）。"""
    category = accountable_category(key)
    hint = _QUALITATIVE_HINTS.get(category or "", "具有同类工程管理经验")
    return f"{hint}（定性表述，不写具体数字/型号/编号）"


@dataclass
class Fact:
    """一条事实。

    key         归一化指标名，如「工期」「建筑面积」（同名 key 全文只能有一个值）
    value       展示值，如「180 日历天」「3358.28 ㎡」
    source_type tender / kb / derived（招标条款 / 知识库字段 / 推算）
    source_ref  条款号、页码、字段名，或推算依据（如「按工程概况+同类项目下限」）
    scope       适用范围（默认空 = 全文；同一 scope 内出现处共用这一条）
    """

    key: str
    value: str
    source_type: str
    source_ref: str
    scope: str = ""

    def __post_init__(self) -> None:
        self.key = str(self.key or "").strip()
        self.value = str(self.value or "").strip()
        self.source_type = str(self.source_type or "").strip()
        self.source_ref = str(self.source_ref or "").strip()
        self.scope = str(self.scope or "").strip()

    @property
    def source_label(self) -> str:
        """来源类型中文名；非法值原样带出，便于问题清单定位。"""
        return SOURCE_LABELS.get(self.source_type, f"非法({self.source_type})")

    def to_dict(self) -> dict:
        return {
            "key": self.key,
            "value": self.value,
            "source_type": self.source_type,
            "source_ref": self.source_ref,
            "scope": self.scope,
        }

    @classmethod
    def from_dict(cls, data: dict) -> "Fact":
        if isinstance(data, Fact):
            return data
        data = data or {}
        return cls(
            key=data.get("key", ""),
            value=data.get("value", ""),
            source_type=data.get("source_type", ""),
            source_ref=data.get("source_ref", ""),
            scope=data.get("scope", ""),
        )


class FactLedger:
    """事实台账：登记 + 取用 + 机检 + JSON 往返。

    铁律：正文 / 技术偏离表 / 附图共用**同一实例**；`audit()` 里有 BLOCK 的条目
    不得进正文（由 `scripts/check_fact_ledger.py` 在交付前卡住）。
    """

    def __init__(self, facts: list[Fact] | None = None) -> None:
        self._facts: list[Fact] = []
        self._index: dict[str, Fact] = {}
        for fact in facts or []:
            self.add(fact)

    # ------------------------------------------------------------ 登记 / 取用

    def add(self, fact: Fact) -> None:
        """登记一条事实。

        **不在此处拦截冲突**：冲突要靠 `audit()` 集中报（同一 key 先后写入两个值
        时，`add` 静默接受、`audit` 亮红灯，才能暴露"前 10 年后 5 年"那类事故）。
        """
        if not isinstance(fact, Fact):
            raise TypeError(f"FactLedger.add() 只接受 Fact，收到 {type(fact).__name__}")
        self._facts.append(fact)
        self._index[normalize_key(fact.key)] = fact

    def get(self, key: str) -> Fact | None:
        """按 key 取条目；同名 key 有冲突时返回**最后登记**的一条（冲突见 audit）。"""
        return self._index.get(normalize_key(key))

    def __len__(self) -> int:
        return len(self._facts)

    def __iter__(self):
        return iter(self._facts)

    def __contains__(self, key: object) -> bool:
        return normalize_key(str(key)) in self._index

    @property
    def facts(self) -> list[Fact]:
        """全部条目（含重复 key，按登记顺序）。"""
        return list(self._facts)

    def count_by_source(self) -> dict[str, int]:
        """按来源类型计数（CLI 抬头用）。"""
        counts = {t: 0 for t in SOURCE_TYPES}
        for fact in self._facts:
            counts[fact.source_type] = counts.get(fact.source_type, 0) + 1
        return counts

    # ------------------------------------------------------------ 机检

    def audit(self) -> list[str]:
        """返回问题清单（每行以 `[BLOCK]` / `[WARN]` 开头；空列表 = 通过）。

        能抓的四类问题：
          1. 来源缺失（`source_ref` 为空）→ BLOCK
          2. 来源类型非法（不在 tender/kb/derived）→ BLOCK
          3. 同一 key 值冲突（两个不同 value）→ BLOCK
          4. 可追责事实被标成 derived（推算）→ BLOCK
        另：值为空 → BLOCK（空值的"来源"没有意义）。
        """
        problems: list[str] = []

        for fact in self._facts:
            label = f"事实「{fact.key}」"
            st = fact.source_type

            if st not in SOURCE_TYPES:
                problems.append(
                    f"[{LEVEL_BLOCK}] {label} 来源类型非法：「{fact.source_type}」"
                    f"不在 {'/'.join(SOURCE_TYPES)} 内"
                    f"（应为 招标条款=tender / 知识库字段=kb / 推算=derived）"
                )

            if not fact.source_ref:
                problems.append(
                    f"[{LEVEL_BLOCK}] {label} 缺来源：source_ref 为空"
                    f"（来源类型={fact.source_label}）—— 台账无来源的条目不得进正文"
                )

            if not fact.value:
                problems.append(f"[{LEVEL_BLOCK}] {label} 值为空（无值可核，不得进正文）")

            if st == "derived" and is_accountable(fact.key):
                category = accountable_category(fact.key)
                problems.append(
                    f"[{LEVEL_BLOCK}] 可追责事实不得推算：{label} = 「{fact.value}」"
                    f"（{category}类，source_type=derived）；"
                    f"建议改为定性表述：{suggest_qualitative(fact.key)}"
                )

        # 同一 key 的两个不同 value —— 全文只能有一个口径
        grouped: dict[str, list[Fact]] = {}
        for fact in self._facts:
            grouped.setdefault(normalize_key(fact.key), []).append(fact)
        for items in grouped.values():
            seen: dict[str, str] = {}          # 归一化值 -> 首次出现的原始展示值
            for fact in items:
                seen.setdefault(_normalize_value(fact.value), fact.value)
            if len(seen) > 1:
                shown = " vs ".join(f"「{v}」" for v in seen.values())
                problems.append(
                    f"[{LEVEL_BLOCK}] 事实「{items[0].key}」值冲突：{shown}"
                    f"（同一 key 全文只能有一个值，正文/偏离表/附图必须同源）"
                )

        return problems

    def blocking(self) -> list[str]:
        """只取 BLOCK 级问题（交付卡口用；任何一条非空即不得出稿）。"""
        return [p for p in self.audit() if p.startswith(f"[{LEVEL_BLOCK}]")]

    # ------------------------------------------------------------ JSON 往返

    def to_json(self) -> dict:
        return {
            "schema": "fact_ledger",
            "version": SCHEMA_VERSION,
            "facts": [fact.to_dict() for fact in self._facts],
        }

    @classmethod
    def from_json(cls, data: dict | list | str) -> "FactLedger":
        """接受 `to_json()` 的 dict、`facts` 列表，或 JSON 字符串。"""
        if isinstance(data, str):
            data = json.loads(data)
        if isinstance(data, list):
            items = data
        elif isinstance(data, dict):
            items = data.get("facts") or []
        else:
            raise TypeError(f"无法解析台账：期望 dict/list/JSON 字符串，收到 {type(data).__name__}")
        return cls([Fact.from_dict(item) for item in items])
