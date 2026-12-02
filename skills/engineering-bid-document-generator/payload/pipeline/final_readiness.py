# -*- coding: utf-8 -*-
"""FinalReadiness —— **唯一提交判决**。

## 问题（2026-10-27 用户实测）

同一份产物，四份报告给出四种结论：

| 报告 | 结论 |
|---|---|
| 技术偏离表 | 22 条红线，**禁止提交** |
| 一致性校验 | 9 处真缺失 |
| 封标前审查 | 2 条缺失 + 10 条风险，**不建议提交** |
| 交付体检 HTML | **可提交**（4 处字样） |

根因：每份报告各自下结论，HTML 只看自己那几个格子（页数/占位符/附表表头），
根本不读偏离表与一致性校验 —— 它当然显示"可提交"。

## 解法

**只允许一个 top-level verdict**，取所有硬门禁里**最严**的那一个。
HTML / 评审报告 / 体检总览 / 交付清单全部消费这一个值。

严重度：`可提交 < 不建议提交 < 禁止提交 < 禁止交付`

## 判决规则（用户指定，逐条落地）

- `deviation.redline_count > 0` → **禁止提交**
- `consistency.true_missing > 0` → 不建议提交
- `pre_submit.missing > 0` 或 `pre_submit.high_risk > 0` → 不建议提交
- `page_truth.measured == False` 或 `status != PASS` **或 `meets_acceptance == False`** → 不建议提交
  （`meets_acceptance` 优先于 `status` 字符串：只要它是否，status 写成 PASS 也不放行）
- 最终交付文件哈希与真源不一致 → **禁止交付**
- 全部通过 → 可提交

⚠️ 「技术标内容可用」只能作为**分项**，不能替代「可提交」。
"""
from __future__ import annotations

import hashlib
import logging
import os
import re
from typing import Any, Dict, List, Tuple

log = logging.getLogger(__name__)

#: 严重度（越大越严）。判决取所有门禁里最大的那个。
#: 「技术标可提交，整套投标文件待补」介于 可提交 与 不建议提交 之间 ——
#: 技术部分没问题，但商务标/形式文件还有待办，绝不能只写「可提交」。
SEVERITY = {
    "可提交": 0,
    "技术标可提交，整套投标文件待补": 1,
    "不建议提交": 2,
    "禁止提交": 3,
    "禁止交付": 4,
}

#: 对外展示用的中文标签
VERDICT_META = {
    "可提交": ("✅", "可提交", "全部硬门禁通过，技术标与商务/形式均无待办"),
    "技术标可提交，整套投标文件待补": (
        "📌", "技术标可提交，整套投标文件待补",
        "技术标内容通过；商务标 / 投标函 / 形式文件仍有待办项（见《非技术标响应清单》）"),
    "不建议提交": ("⚠️", "不建议提交", "存在需处理项，处理后重新生成"),
    "禁止提交": ("⛔", "禁止提交", "存在红线项，必须先处理"),
    "禁止交付": ("🚫", "禁止交付", "最终交付文件与页数真源不一致（文件身份不成立）"),
}


def _num(d: Any, keys: Tuple[str, ...]) -> int:
    """从 dict 里按多个候选键取一个整数（容错，取第一个非空）。"""
    if not isinstance(d, dict):
        return 0
    for k in keys:
        v = d.get(k)
        if isinstance(v, bool):
            continue
        if isinstance(v, (int, float)):
            return int(v)
        if isinstance(v, (list, tuple, set)):
            return len(v)
        if isinstance(v, str) and v.strip().isdigit():
            return int(v.strip())
    return 0


def _sha256_file(path: str) -> str:
    if not path or not os.path.exists(path):
        return ""
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for c in iter(lambda: f.read(1 << 20), b""):
            h.update(c)
    return h.hexdigest()


#: `pre_submit_review` 里**非技术标**条目的来源标记 —— 这些条目的缺失由
#: 《非技术标响应清单》承接，不进技术标判断（v12）。
_NONTECH_SOURCES = frozenset({
    "format_requirements",     # 形式要件（签字/盖章/装订/密封/份数）
    "qualification_reqs",      # 资格要求（证照/业绩/人员）
    "commercial",              # 商务（保证金/报价/限价）
    "commercial_reqs",
    # ── v12.0.0 ──
    # 通用风险库提示：它是"这类项目通常要注意 X"的**经验性提醒**，
    # 不是"本招标文件第 N 条技术要求没响应"的**具体事实**。
    # 实测事故：一条泛泛的「行贿记录/授权委托书格式」提示被算成技术门禁，
    # 把已经 0 红线、0 负偏离的技术标判成「不建议提交」。
    "risk_library",
    "risk_library_findings",
    "generic_risk",
})

#: 分册归属里属「非技术标」的取值
_NONTECH_SCOPES = frozenset({"commercial", "formal", "qualification"})


#: 「未能自动判定」类标记 —— 解析器提不出可核对关键词，**不等于正文没写**。
#: 实测事故（v14_200 E2E）：`4. 农民工工资支付…` 优先级「低」，
#: 理由是「无法从该条要求中提出可核对的关键词，未能自动判定是否已响应」，
#: 却被算成"技术条款缺失 1 条"→ verdict 顶到「不建议提交」，
#: 而同一份产物的技术偏离表是 **0 红线 / 0 负偏离**。
#: 这类只能进「人工核对」，不能阻断交付 —— 把自身能力不足判成投标人失误，
#: 是最容易误导用户的一种假红。
_UNVERIFIABLE_RE = re.compile(
    r"无法从该条要求中提出|未能自动判定|无法自动判定|请人工核对"
)


def _is_unverifiable(item: Any) -> bool:
    """该条缺失是否只是「未能自动判定」（而非确证缺失）。"""
    if not isinstance(item, dict):
        return bool(_UNVERIFIABLE_RE.search(str(item or "")))
    text = " ".join(
        str(item.get(k) or "") for k in ("why", "reason", "action", "item", "text", "detail")
    )
    return bool(_UNVERIFIABLE_RE.search(text))


def _is_nontech_finding(item: Any) -> bool:
    """判断一条审查缺失是否属**非技术标**（商务 / 形式 / 资格）。

    依据（按优先级）：
    1. 条目自带的 ``scope`` 字段（parser 分册口径）；
    2. 条目自带的 ``source`` 字段（``pre_submit_review`` 的四类来源）；
    3. 文本特征词兜底（形式要件 / 商务 / 资格用语）。

    返回 True 表示「不属技术标正文承接」→ 只能降级到第 4 档，不得阻断。
    """
    if not isinstance(item, dict):
        # 字符串条目：按文本特征判断
        item = {"item": str(item or "")}
    scope = str(item.get("scope") or "").strip().lower()
    if scope in _NONTECH_SCOPES:
        return True
    if scope == "technical":
        return False
    src = str(item.get("source") or "").strip().lower()
    if src in _NONTECH_SOURCES:
        return True
    text = " ".join(str(item.get(k) or "") for k in ("item", "text", "content", "why"))
    return bool(_NONTECH_TEXT_RE.search(text))


#: 文本兜底：形式 / 商务 / 资格类用语
_NONTECH_TEXT_RE = re.compile(
    r"签字|盖章|签章|密封|封套|装订|胶装|正本|副本|份数|一正|一式|"
    r"电子(?:递交|标书|投标|上传|交易平台)|U盘|光盘|CA|加密锁|送达|递交方式|"
    r"保证金|质保金|投标报价|最高投标限价|有效期|"
    r"资质|资格|证照|营业执照|安全生产许可|业绩|财务报表|信用|建造师|项目经理|"
    # ── v12.0.0 补：这三类以前漏网，被当成"技术缺陷"顶判决 ──
    # ① 授权与签署（形式文件，与技术方案无关）
    r"授权委托书|委托书|法定代表人|授权代表|公章|法人章|"
    # ② 合规与信用（资格审查，技术标无法"证明自己没行贿"）
    r"行贿|受贿|串通投标|围标|串标|弄虚作假|失信被执行人|黑名单|行政处罚|"
    # ③ 通用风险库的经验性提醒（不是本招标的具体条款）
    r"通用风险|风险提示|建议关注|通常要求"
)


def backfill_report_verdicts(ctx, fr: Dict[str, Any]) -> List[str]:
    """把已落盘报告里的「见最终判决」占位**回填**成真实判决（幂等）。

    ## 为什么必须有这一步

    `entry.py` 的登记顺序是 `PageTruth → Delivery → DeliveryCheck → Summary →
    RealPageCount → pro_stages(HtmlReport)`。也就是说「投标体检总览」与
    「交付清单」**先**写、FinalReadiness **后**算 —— 这两份 md 生成时只能写占位。
    若不回填，HTML 内嵌的「投标体检总览」段里仍是「见最终判决」，
    顶部却是真判决 —— 又是同一份文档两个说法。

    ## 约束

    - **只改判决那几行**，其余内容一个字节都不动（幂等：占位/旧值都替换）
    - 任何异常都吞掉：回填失败绝不阻断渲染（报告照旧可读，只是留占位）
    """
    if not isinstance(fr, dict) or not fr.get("verdict"):
        return []
    label = str(fr.get("verdict_label") or fr["verdict"])
    verdict = str(fr["verdict"])
    meaning = str(fr.get("verdict_meaning") or "")
    touched: List[str] = []

    def _get(key):
        try:
            return ctx.get(key) if hasattr(ctx, "get") else None
        except Exception:  # noqa: BLE001
            return None

    # ① 投标体检总览
    _summ = _get("summary")
    _md_path = _summ.get("markdown_path") if isinstance(_summ, dict) else None
    if _md_path and os.path.exists(str(_md_path)):
        try:
            txt = open(str(_md_path), encoding="utf-8").read()
            new = re.sub(r"\*\*提交判决：.*?\*\*",
                         f"**提交判决：{label}**", txt, count=1)
            new = re.sub(r"\|\s*提交判决（唯一结论）\s*\|[^|\n]*\|",
                         f"| 提交判决（唯一结论） | {verdict} |", new)
            new = re.sub(r"> 本页\*\*不出结论\*\*：[\s\S]*?(?=\n\n)",
                         f"> {meaning}" if meaning else "> 见上文「提交判决」。", new, count=1)
            if new != txt:
                open(str(_md_path), "w", encoding="utf-8").write(new)
                touched.append(str(_md_path))
        except Exception as exc:  # noqa: BLE001
            log.warning("总览判决回填失败（已忽略）：%s", exc)

    # ② 交付清单
    _dl = _get("delivery")
    _man_path = _dl.get("manifest_path") if isinstance(_dl, dict) else None
    if _man_path and os.path.exists(str(_man_path)):
        try:
            txt = open(str(_man_path), encoding="utf-8").read()
            block = (f"## 提交判决（唯一结论）\n- **{label}**"
                     + (f"\n- 含义：{meaning}" if meaning else "")
                     + "\n- 来源：`build_final_readiness()`（与体检总览 / HTML 顶部同源）")
            new = re.sub(r"## 提交判决（唯一结论）\n(?:- .*\n?)*?(?=\n|##|$)",
                         block + "\n", txt, count=1)
            if new != txt:
                open(str(_man_path), "w", encoding="utf-8").write(new)
                touched.append(str(_man_path))
        except Exception as exc:  # noqa: BLE001
            log.warning("交付清单判决回填失败（已忽略）：%s", exc)
    return touched


def build_final_readiness(ctx, final_docx: str = "") -> Dict[str, Any]:
    """汇总所有硬门禁 → 唯一 verdict。返回可直接序列化的 dict。"""
    final_docx = final_docx or str(ctx.get("result_path") or "")
    gates: List[Dict[str, Any]] = []

    def _add(gate: str, verdict: str, detail: str, **extra):
        gates.append({"gate": gate, "verdict": verdict, "detail": detail, **extra})

    # ── 门禁 1：页数真源（必须同时看 measured / status / meets / 引擎差）──
    # ⚠️ 判据顺序：先看有没有测到，再看**验收结论**，最后才看 status 字符串。
    #    原因是 `meets_acceptance=False` 是"更硬"的事实 —— 只要它是否，
    #    无论 status 写成什么（历史 bug：只判下限时 78/60 被写成 PASS），
    #    都不得给出「可提交」。这正是本门禁存在的意义。
    pt = ctx.get("page_truth") or {}
    try:
        _pt_diff = int(pt.get("engine_diff")) if pt.get("engine_diff") is not None else None
    except (TypeError, ValueError):
        _pt_diff = None
    _pt_engine_ok = (_pt_diff is None) or (abs(_pt_diff) <= 1)
    if not pt.get("measured"):
        _add("page_truth", "不建议提交",
             f"页数未实测：{pt.get('reason') or '未知原因'}")
    elif pt.get("meets_acceptance") is False:
        # 权威对象的验收结论是否 —— 这条压过 status 字段，不许"可提交"
        _add("page_truth", "不建议提交",
             f"实测 {pt.get('primary_pages')} 页未落在验收区间 "
             f"[{pt.get('acceptance_line')}, {pt.get('upper_line')}]"
             f"（目标 {pt.get('target_pages')} 页，当前标注 {pt.get('status')}）")
    elif pt.get("status") != "PASS":
        _add("page_truth", "不建议提交",
             f"页数 {pt.get('primary_pages')} / 目标 {pt.get('target_pages')}"
             f"（偏差 {pt.get('deviation')}，验收线 {pt.get('acceptance_line')}，"
             f"{pt.get('status')}）")
    elif not _pt_engine_ok:
        _add("page_truth", "不建议提交",
             f"Word/WPS 页数差 {_pt_diff:+d} 页，超过允许的 1 页")
    else:
        _add("page_truth", "可提交",
             f"Word {pt.get('word_pages')} / WPS {pt.get('wps_pages')}，"
             f"目标 {pt.get('target_pages')}，验收区间 "
             f"[{pt.get('acceptance_line')}, {pt.get('upper_line')}] 内")

    # ── 门禁 1b：★条款响应执行状态（失败 → 不建议提交）──
    sr = ctx.get("star_response") or {}
    if sr.get("status") == "FAILED":
        _add("star_response", "不建议提交",
             f"★条款响应生成失败：{sr.get('error') or '未知'}")
    else:
        _add("star_response", "可提交",
             f"technical {sr.get('technical', 0)} 条 / "
             f"非技术标 {sr.get('commercial', 0) + sr.get('formal', 0)} 条")

    # ── 门禁 1c：交付前检查（占位符 BLOCK / 清单唯一性 / 参数一致 / 附表表头）──
    dc = ctx.get("delivery_check") or {}
    dc_status = str(dc.get("status") or "").upper()
    if dc_status in ("FAIL", "FAILED", "BLOCK", "BLOCKED"):
        _add("delivery_check", "不建议提交",
             f"交付前检查 {dc_status}：{(dc.get('summary') or dc.get('reason') or '')[:120]}")
    else:
        _add("delivery_check", "可提交", f"交付前检查 {dc_status or 'PASS'}")

    # ── 门禁 2：技术偏离表（红线 → 禁止提交）──────────────
    # ⚠️ `deviation_table` 的 `redline` 在 **`res["summary"]`** 里，不在顶层
    # （`deviation_stage.build_deviation_table` 返回 `{items, summary, notes, markdown, ...}`）。
    # 2026-10-28 实测踩到：只读顶层导致 redline 恒为 0 → 红线 8 条却判「不建议提交」
    # 而不是「禁止提交」，判决与偏离表自相矛盾。这里两层都读，取到的非零值为准。
    #
    # ⚠️ v12：**只认「红线」口径**，不再拿 `negative` 当红线兜底。
    #   `summary.negative` 是「技术条款负偏离总数」，含**非红线**的普通负偏离；
    #   用它当红线 → 一条不阻断的负偏离就会把判决顶到「禁止提交」。
    #   契约（docs/v12-接口约定.md §1）明确 `summary.redline` 才是真实红线数。
    dv = ctx.get("deviation_table") or {}
    _dv_summary = dv.get("summary") if isinstance(dv.get("summary"), dict) else {}
    red = max(
        _num(dv, ("redline_count", "red_lines", "redline")),
        _num(_dv_summary, ("redline", "redline_count")),
    )
    # 普通负偏离（非红线）：只披露，不阻断
    nonredline_negative = max(
        _num(dv, ("negative_count", "negative")),
        _num(_dv_summary, ("negative", "negative_count")),
    )
    if red > 0:
        _add("deviation", "禁止提交", f"红线 {red} 条（★/实质性条款存在负偏离）",
             redline_count=red, nonredline_negative=nonredline_negative)
    else:
        _add("deviation", "可提交",
             "无红线"
             + (f"（另有非红线负偏离 {nonredline_negative} 条，不阻断、须人工确认）"
                if nonredline_negative else ""),
             redline_count=0, nonredline_negative=nonredline_negative)

    # ── 门禁 3：一致性校验（真缺失 → 不建议提交）──────────
    cs = ctx.get("consistency") or {}
    miss = _num(cs, ("true_missing", "true_missing_count", "real_missing"))
    if miss > 0:
        _add("consistency", "不建议提交", f"真缺失 {miss} 处", true_missing=miss)
    else:
        _add("consistency", "可提交", "无真缺失", true_missing=0)

    # ── 门禁 4：封标前审查（缺失/高风险 → 不建议提交）────
    # ⚠️ v12：**只有技术条款缺失才阻断**。`pre_submit_review` 的 missing 清单里
    #   「商务/形式/资格」类条目（签字盖章、密封份数、证照业绩…）按设计不由
    #   技术标正文承接，归《非技术标响应清单》→ 只降级到第 4 档，不得顶成
    #   「不建议提交」。否则 16 条非技术待办就会把整份技术标判死。
    ps = ctx.get("pre_submit_review") or {}
    _ps_missing = ps.get("missing")
    ps_nontech = 0
    if isinstance(_ps_missing, list) and _ps_missing:
        # ⚠️ v12：「未能自动判定」不算缺失（见 `_is_unverifiable` 的说明）。
        _unverifiable = [m for m in _ps_missing if _is_unverifiable(m)]
        _hard = [m for m in _ps_missing if not _is_unverifiable(m)]
        _tech_missing = [m for m in _hard if not _is_nontech_finding(m)]
        ps_nontech = len(_hard) - len(_tech_missing)
        ps_unverifiable = len(_unverifiable)
        p_miss = len(_tech_missing)
    else:
        p_miss = _num(ps, ("missing", "missing_count", "missing_items"))
        ps_unverifiable = 0
    p_high = _num(ps, ("high_risk", "high_risk_count", "high"))
    if p_miss > 0 or p_high > 0:
        _add("pre_submit", "不建议提交",
             f"技术条款缺失 {p_miss} 条 / 高风险 {p_high} 条"
             + (f"（另有 {ps_nontech} 条非技术条款已转《非技术标响应清单》"
                if ps_nontech else "")
             + (f"；{ps_unverifiable} 条仅「未能自动判定」，转人工核对"
                if ps_unverifiable else "")
             + "）",
             missing=p_miss, high_risk=p_high, nontech_delegated=ps_nontech,
             unverifiable=ps_unverifiable)
    else:
        _add("pre_submit", "可提交",
             "无技术条款缺失、无高风险"
             + (f"（{ps_nontech} 条非技术条款已转《非技术标响应清单》）"
                if ps_nontech else ""),
             missing=0, high_risk=0, nontech_delegated=ps_nontech)

    # ── 门禁 5：最终交付文件身份（哈希不一致 → 禁止交付）──
    disk_sha = _sha256_file(final_docx)
    truth_sha = str(pt.get("docx_sha256") or "")
    if not final_docx or not disk_sha:
        _add("docx_identity", "禁止交付", "最终交付文件不存在或不可读")
    elif truth_sha and disk_sha != truth_sha:
        _add("docx_identity", "禁止交付",
             f"磁盘 {disk_sha[:12]}… ≠ 真源 {truth_sha[:12]}…（测后文件被改写）")
    elif not truth_sha:
        _add("docx_identity", "不建议提交", "真源未记录哈希")
    else:
        _add("docx_identity", "可提交", f"SHA256 {disk_sha[:12]}… 与真源一致")

    # ── 门禁 6：非技术标待办（商务/形式条款不能丢，也不能塞进技术标）──
    # 用户指令 §5.4：技术内容通过但仍有商务标/形式文件待办时，
    # 必须显示「技术标可提交，整套投标文件待补」，不能只写「可提交」。
    #
    # ⚠️ v12：本门禁**永不阻断**，只把判决降级到第 4 档（严重度 1）。
    #   是否阻断由 gate 1~5 决定；这里回答的是"技术标之外还剩多少活儿"。
    #   计数 = 星号条款分册统计 ∪ 封标前审查转出的非技术缺失（**同一批条款**的
    #   两个视角，取大者，不做加法 —— 相加会把 16 条算成 32 条）。
    _nt_star = (int(sr.get("commercial", 0)) + int(sr.get("formal", 0))
                + int(sr.get("qualification", 0)))
    # v12.0.0：并入「形式文件人工办理」—— 如「需投标人据实填写中小企业声明函」
    # （企业知识库 5 项数据不齐时，A 线会从正文移除该法律声明并落到 form_manual）。
    # 之前这里读不到它，导致"缺 SME 数据"既不写正文、也不降档，静默丢失。
    _sk = ctx.get("shell_kit") if hasattr(ctx, "get") else None
    _sk = _sk if isinstance(_sk, dict) else {}
    _fm = _sk.get("form_manual") if isinstance(_sk.get("form_manual"), list) else []
    _sme = ctx.get("sme_declaration") if hasattr(ctx, "get") else None
    _sme_missing = (isinstance(_sme, dict) and not _sme.get("written")
                    and _sme.get("missing_fields"))
    _nt = max(_nt_star, int(ps_nontech or 0), len(_fm), 1 if _sme_missing else 0)
    _nt_detail = f"{_nt} 条商务/形式/资格条款待对应分册响应"
    if _fm:
        _nt_detail += f"（含 {len(_fm)} 条形式文件人工办理）"
    if _sme_missing:
        _nt_detail += f"；中小企业声明函缺 {len(_sme.get('missing_fields') or [])} 项数据，需据实填写"
    if _nt > 0:
        _add("nontech_todo", "技术标可提交，整套投标文件待补",
             _nt_detail + "（见《非技术标响应清单》/《形式文件人工办理清单》；本项只降级、不阻断）",
             nontech_count=_nt, form_manual=len(_fm), sme_missing=bool(_sme_missing))
    else:
        _add("nontech_todo", "可提交", "无非技术标待办", nontech_count=0)

    # ── 汇总：取最严 ──────────────────────────────────────
    worst = max(gates, key=lambda g: SEVERITY.get(g["verdict"], 1))
    verdict = worst["verdict"]
    icon, label, meaning = VERDICT_META.get(verdict, ("?", verdict, ""))

    blockers = [g for g in gates if g["verdict"] in ("禁止提交", "禁止交付")]
    warns = [g for g in gates if g["verdict"] == "不建议提交"]

    # ── 分项：技术标内容（**不等于提交判决**）────────────────────
    # v12：这一项只能作为维度表里的分项标签出现。「综合结论」位置必须是
    # `verdict` —— 否则同一份产物又会同时存在「不建议提交」与「技术标内容：可提交」。
    _tech_gates = ("page_truth", "star_response", "delivery_check",
                   "deviation", "consistency")
    _tech_bad = [g for g in gates
                 if g["gate"] in _tech_gates
                 and SEVERITY.get(g["verdict"], 0) >= 2]
    technology_content = {
        "verdict": ("需整改" if _tech_bad else "可提交"),
        "label": (f"需整改（{len(_tech_bad)} 项技术门禁未通过）" if _tech_bad
                  else "可提交（技术门禁全通过）"),
        "note": "分项，不等于提交判决",
        "failed_gates": [g["gate"] for g in _tech_bad],
    }

    result = {
        "verdict": verdict,
        "verdict_label": f"{icon} {label}",
        "verdict_meaning": meaning,
        "all_pass": verdict == "可提交",
        "gates": gates,
        "blockers": blockers,
        "warnings": warns,
        "technology_content": technology_content,
        "final_docx": final_docx,
        "final_docx_sha256": disk_sha,
        "final_docx_bytes": os.path.getsize(final_docx) if disk_sha else 0,
        "page_truth_sha256": truth_sha,
        "sha_consistent": bool(disk_sha and truth_sha and disk_sha == truth_sha),
        "decided_at": __import__("time").strftime("%Y-%m-%dT%H:%M:%S"),
    }
    # 回写「提交判决」到页数真源对象：评审报告的「交付页数（权威值）」段在
    # `entry.py` 收尾时会被**再写一次**，那次只拿得到 `page_truth`。
    # 不把判决挂上去，评审报告就只能留「见最终判决」，永远引不到值。
    if isinstance(pt, dict):
        pt["final_verdict"] = verdict
        pt["final_verdict_label"] = result["verdict_label"]
    # 回填先落盘的两份报告（总览 / 交付清单）—— 见 backfill_report_verdicts 文档
    try:
        result["backfilled"] = backfill_report_verdicts(ctx, result)
    except Exception as exc:  # noqa: BLE001
        log.warning("报告判决回填异常（已忽略）：%s", exc)
        result["backfilled"] = []
    return result


def render_final_readiness_md(fr: Dict[str, Any]) -> str:
    """人读版（进评审报告 / 体检总览 / 交付清单，四处共用同一段）。"""
    lines = [
        "## 提交判决（FinalReadiness · **唯一结论**）",
        "",
        f"### {fr['verdict_label']}",
        "",
        f"> {fr['verdict_meaning']}",
        "",
        "| 门禁 | 结果 | 说明 |",
        "|---|---|---|",
    ]
    for g in fr["gates"]:
        mark = {
            "可提交": "✅",
            "技术标可提交，整套投标文件待补": "📌",
            "不建议提交": "⚠️",
            "禁止提交": "⛔",
            "禁止交付": "🚫",
        }.get(g["verdict"], "·")
        lines.append(f"| {g['gate']} | {mark} {g['verdict']} | {g['detail']} |")
    lines += [
        "",
        f"- 最终交付文件：`{fr['final_docx']}`",
        f"- SHA256：`{fr['final_docx_sha256']}`（{fr['final_docx_bytes']} B）",
        f"- 与页数真源一致：**{'是' if fr['sha_consistent'] else '否'}**",
        "",
    ]
    if fr["blockers"]:
        lines.append("**阻断项：**")
        for b in fr["blockers"]:
            lines.append(f"- ⛔ `{b['gate']}`：{b['detail']}")
        lines.append("")
    if fr["warnings"]:
        lines.append("**需处理项：**")
        for w in fr["warnings"]:
            lines.append(f"- ⚠️ `{w['gate']}`：{w['detail']}")
        lines.append("")
    lines.append("> 本段是**唯一提交判决**。其它报告里的「可提交/不建议提交」字样如与此处不一致，"
                 "以本段为准。")
    return "\n".join(lines)
