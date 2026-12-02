# -*- coding: utf-8 -*-
"""交付前自检（P1-4）：技术评分覆盖率 + 强制声明 + 废标红线分类 + 暗标违禁词 + 形式要件。

可被 generate_bid.py 在生成后调用，也可独立 CLI 运行：
    python scripts/selfcheck.py --tender 招标.docx --docx 标书.docx [--bid-type service] [--dark-bid]

输出 Markdown 报告到标书同目录《自检报告.md》。
"""
from __future__ import annotations

import argparse
import io
import re
from pathlib import Path

_VERB = re.compile(r"^(确定|制定|建立|进行|根据|按照|通过|明确|保证|做出|有|对|并|且|为|在|从|以|将|使|应|需|要)+")
_LEAD = re.compile(r"^\s*\d+\s*[、.．]?\s*")
# 暗标违禁：自称词 + 身份标识（证号/信用代码/身份证号）
_DARK_SELF_WORDS = ('我方', '本公司', '我公司', '我单位', '本企业', '本团体', '投标单位')
_ID_LIKE = re.compile(r'\d{15,18}|(?:证号|编号|注册号|统一社会信用代码|信用代码)[:：]?\s*[A-Z0-9]{6,}')

# v9.10.0：引用型条款（指向前附表/其他章节，本身无实质要求内容，技术标无需单独响应）
_REF_CLAUSE = re.compile(r"见.{0,12}前附表|见第[一二三四五六七八九十百]+章|详见|按本章第|见投标人须知|见第二章")
# v9.10.0：招投标通用词——命中它们不足以证明"已响应"，须剔除后再判定，避免假阳性
_GENERIC = set("""
项目 工程 要求 规定 标准 方法 程序 内容 情况 事项 资料 文件 单位 人员 部分 主体 定义
投标人 招标人 投标人须知 附表 前附表 招标文件 投标文件 评标委员会 采购人 供应商 标段
使用 采用 提供 递交 声明 进行 作出 具有 需要 应当 相关 相应 条件 方式 时间 下列 情形
本条 本章 本款 本项 其他 有关 上述 以下 以上 中的 及其 以及 或者 不得 可以 应当 必须
""".split())


def docx_text(path: str) -> str:
    """抽取 docx 全文（段落 + 表格，合并单元格去重）。"""
    from docx import Document
    doc = Document(path)
    buf = io.StringIO()
    for p in doc.paragraphs:
        if p.text.strip():
            buf.write(p.text.strip() + "\n")
    for t in doc.tables:
        for row in t.rows:
            cells, seen = [], set()
            for c in row.cells:
                if id(c._tc) in seen:
                    continue
                seen.add(id(c._tc))
                cells.append(c.text.strip())
            if any(cells):
                buf.write(" | ".join(cells) + "\n")
    return buf.getvalue()


def docx_body_text(path: str) -> str:
    """抽取 docx 正文段落文本（**不含表格**）。

    用于形式要件 / 暗标违禁词扫描：附表表头（如「评分标准」「评审标准」）
    属正常表格文字，若计进全文会把表头误报为「正文出现评审口径词」。
    """
    from docx import Document
    doc = Document(path)
    buf = io.StringIO()
    for p in doc.paragraphs:
        if p.text.strip():
            buf.write(p.text.strip() + "\n")
    return buf.getvalue()


def split_sub_items(desc: str) -> list[str]:
    """从「包含但不限于：1、… 2、… 评审标准：…」中切出细分项。

    统一复用 coverage_score 的实现（含分档打分式处理），避免两份逻辑漂移。
    """
    try:
        import sys as _s
        _root = str(Path(__file__).resolve().parent.parent)
        if _root not in _s.path:
            _s.path.insert(0, _root)
        from scripts.coverage_score import split_sub_items as _ss
        return _ss(desc)
    except Exception:
        desc = (desc or "").split("评审标准")[0]
        desc = re.sub(r"^[\s\S]*?包含但不限于[:：]", "", desc)
        parts = re.split(r"(?m)^\s*\d+\s*[、.．]", desc)
        out = []
        for p in parts:
            p = _LEAD.sub("", p).strip().rstrip("。;；")
            if len(p) >= 6:
                out.append(p)
        return out


def key_phrases(sub: str) -> list[str]:
    """取细分项里可检索的名词性短语（去掉引导动词）。"""
    segs = re.split(r"[，,。；;：:、]+", sub)
    out = []
    for s in segs:
        s = _VERB.sub("", s.strip())
        if len(s) >= 4:
            out.append(s)
    return out or [sub[:12]]


def _bigrams(s: str) -> list[str]:
    """仅保留汉字的 2-gram 序列，用于抗改写的覆盖率计算。"""
    s = re.sub(r"[^\u4e00-\u9fff]", "", s)
    return [s[i:i + 2] for i in range(len(s) - 1)]


def bg_ratio(sub: str, bg_set: set[str]) -> float:
    """子串的汉字 2-gram 在正文中出现的比例（0~1）。"""
    bgs = _bigrams(sub)
    if not bgs:
        return 0.0
    return sum(1 for b in bgs if b in bg_set) / len(bgs)


# 废标条款分类：区分「技术标应响应」与「范围外」
_BUCKET_RULES = [
    ("B", ("保证金", "投标函", "报价", "最高投标限价", "限价", "修正价格",
           "重新招标", "招标代理费", "评标委员会成员", "私下接触", "澄清",
           "开标", "评标纪律", "少于 3 个", "少于3个", "不足三个")),
    ("C", ("串通", "弄虚作假", "行贿", "暂停或取消投标资格", "责令停产停业",
           "吊销", "信誉", "资质", "营业执照", "财务状况", "业绩",
           "MAC", "CPU", "序列号", "网卡")),
    ("A", ("工期", "质量", "安全生产", "安全", "环境", "扬尘", "文明施工",
           "文明实施", "施工组织设计", "技术方案", "技术标准", "工期目标",
           "垃圾", "围挡", "噪声")),
]


def bucket_of(clause: str) -> str:
    for code, kws in _BUCKET_RULES:
        if any(k in clause for k in kws):
            return code
    return "B"  # 未命中关键词的默认归入程序类，避免过度解读


def _dark_bid_scan(text: str, parse_result: dict) -> tuple[list[str], int]:
    """暗标违禁词扫描：自称词 / *** / 身份标识 / 第三方单位全称。"""
    rows: list[str] = []
    hits = 0
    # P0-2：不应再出现 ***（已改为安全词替换）
    n = text.count("***")
    if n:
        rows.append(f"| `***` 占位符 | {n} 处（应替换为安全词） |")
        hits += n
    for w in _DARK_SELF_WORDS:
        n = text.count(w)
        if n:
            rows.append(f"| 自称词「{w}」 | {n} 处（暗标应匿名） |")
            hits += n
    for m in _ID_LIKE.finditer(text):
        rows.append(f"| 身份标识「{m.group(0)[:20]}」 | 疑似证号/编号 |")
        hits += 1
    # 第三方专有单位全称（若泛化生效，应已消失）
    third = (parse_result or {}).get("third_party_entities") or []
    for e in third:
        name = e.get("name") if isinstance(e, dict) else str(e)
        if name and name in text:
            rows.append(f"| 第三方单位「{name[:30]}」 | 暗标应泛化 |")
            hits += 1
    return rows, hits


def _extract_kw(s: str) -> list[str]:
    """抽取要求词（优先 jieba 版，与第三把尺子同口径）。"""
    try:
        import sys as _s
        _root = str(Path(__file__).resolve().parent.parent)
        if _root not in _s.path:
            _s.path.insert(0, _root)
        from scripts.coverage_score import extract_keywords
        return extract_keywords(s)
    except Exception:
        return [w for w in re.split(r'[，,、；;：:\s（）()]+', s) if len(w) >= 2][:8]


def _status_of(content: str, text: str, threshold: float = 0.5) -> tuple[str, str]:
    """判定单条要求/条款的响应状态，返回 (状态, 依据文本)。

    ✅ 自动匹配：剔除招投标通用词后的**实质要求词**，在标书正文命中比例 ≥ threshold；
    ⚠️ 待人工确认：未达阈值，附招标文件原文摘录作为依据；
    — 引用型：条款本身只是"见前附表 / 见第X章"的引用句，技术标无需单独响应。
    """
    content = (content or "").strip()
    if _REF_CLAUSE.search(content):
        return "— 引用型", "引用性条款（指向前附表/其他章节），技术标无需单独响应"
    kws_all = _extract_kw(content)
    kws = [k for k in kws_all if k not in _GENERIC]
    if not kws:
        return "⚠️ 待人工确认", f"未抽到实质要求词；依据（原文）：{content[:40]}"
    hits = [k for k in kws if k in text]
    if len(hits) / len(kws) >= threshold:
        return "✅ 自动匹配", "命中：" + "、".join(hits[:5])
    return ("⚠️ 待人工确认",
            f"未命中（要求词：{'、'.join(kws[:5])}）；依据（原文）：{content[:32]}")


def _fmt_status(item: dict, text: str) -> tuple[str, str]:
    """形式要件状态：签署/盖章/装订/密封类为物理动作，脚本不可核验，一律待人工确认。"""
    raw = (item.get("text") or "").strip()
    body = raw.split("：")[-1].split(":")[-1].strip() if "：" in raw or ":" in raw else raw
    if len(body) >= 4 and body in text:
        return "✅ 自动匹配", f"正文出现：{body[:40]}"
    return "⚠️ 待人工确认", f"依据（原文）：{raw[:48]}"


#: 招标文件明示「允许偏差 / 可偏离」的表述（用于判定「响应性承诺」不适用）
#: ⚠️ 必须用负向后行断言排除「**不**允许偏离」—— 否则「不允许偏离」里的
#: 「允许偏离」会把结论反转成「允许」，把必交的承诺书判成不适用。
_ALLOW_DEV_RE = re.compile(
    r"(?<![不未])允许(?:偏差|偏离|负偏离)|(?<![不未])可(?:以)?偏离|"
    r"偏差(?:允许)?(?:范围|不超过|在.{0,6}以内)|"
    r"偏离(?:范围|幅度)|据实(?:调整|结算)")

#: 招标文件明示「不允许偏离」的表述（此时承诺书是**替代文件**，判缺失才成立）
_DENY_DEV_RE = re.compile(r"不允许(?:偏差|偏离)|不得(?:偏差|偏离)|不接受(?:偏差|偏离)")


def _deviation_permitted(parse_result: dict, deviation_allowed: bool = True) -> bool:
    """本项目是否**允许偏差** → 决定《投标文件响应性承诺》是否适用。

    判据（按优先级，任一成立即「允许」）：
    1. 偏离表统计：`summary.positive + summary.none > 0`
       —— 说明偏离表本身有正偏离/无偏离空间，投标人可对条款作出偏离；
    2. 招标文件明文出现「允许偏差 / 可偏离 / 偏差不超过 …」；
    3. parser 的 `deviation_allowed` 标志（读「☑允许偏离 / ☑不允许偏离」得出，
       缺省 True）。

    只有「明确不允许」时才返回 False —— 那时承诺书才是必需替代文件，
    判「缺失」才成立；否则一律「不适用」。
    """
    pr = parse_result or {}
    # 1) 偏离表统计（A 线契约：summary.positive / summary.none）
    _dt = pr.get("deviation_table") if isinstance(pr.get("deviation_table"), dict) else {}
    _s = _dt.get("summary") if isinstance(_dt.get("summary"), dict) else {}
    if not _s and isinstance(pr.get("deviation_summary"), dict):
        _s = pr["deviation_summary"]
    try:
        if int(_s.get("positive") or 0) + int(_s.get("none") or 0) > 0:
            return True
    except (TypeError, ValueError):
        pass
    # 2) 招标文件明文
    _txt = " ".join(str(pr.get(k) or "") for k in
                    ("deviation_note", "deviation_text", "deviation_clause"))
    if _txt.strip():
        if _ALLOW_DEV_RE.search(_txt):
            return True
        if _DENY_DEV_RE.search(_txt):
            return False
    # 3) parser 标志
    return bool(deviation_allowed)


def _summary(rows: list[tuple]) -> str:
    """rows 结构：(…, 状态, 依据)。统计三态输出汇总行。"""
    ok = sum(1 for r in rows if r[-2].startswith("✅"))
    manual = sum(1 for r in rows if r[-2].startswith("⚠️"))
    na = sum(1 for r in rows if r[-2].startswith("—"))
    return (f"共 {len(rows)} 条：**✅ 自动匹配 {ok} 条 / ⚠️ 待人工确认 {manual} 条"
            f" / — 引用型 {na} 条**\n")


def generate_selfcheck_report(parse_result: dict, docx_path: str, output_path: str | None = None,
                              bid_type: str = "construction", is_dark_bid: bool = False,
                              tender_name: str = "") -> dict:
    """生成自检报告，返回摘要字典。"""
    docx_path = str(docx_path)
    if output_path is None:
        output_path = str(Path(docx_path).with_name("自检报告.md"))
    else:
        output_path = str(output_path)

    pr = parse_result or {}
    score_items = pr.get("score_items") or []
    red_lines = pr.get("red_line_clauses") or []
    disq = pr.get("disqualify_clauses_structured") or []
    quals = pr.get("qualification_reqs") or []
    fmt_reqs = pr.get("format_requirements") or []
    deviation_allowed = pr.get("deviation_allowed", True)

    text = docx_text(docx_path)
    # v9.7.1: 正文段落文本（不含表格），供形式要件 / 暗标违禁词扫描使用
    body_text = docx_body_text(docx_path)

    # 1) 评分覆盖率（第三把尺子：细分项语义响应率，限定章节 + jieba 关键词）
    # 优先用 jieba 版（区分度强，能识破"模板空话"）；jieba 缺失时降级 2-gram 粗筛。
    _jieba_ok = False
    try:
        import sys as _sys
        _root = str(Path(__file__).resolve().parent.parent)
        if _root not in _sys.path:
            _sys.path.insert(0, _root)
        from scripts.coverage_score import score_document as _score_doc
        _sc = _score_doc(pr, docx_path)
        total_score = _sc["score_full"]
        got = _sc["score"]
        cov_rows, weak = [], []
        for r in _sc["per_item"]:
            n_sub, n_hit = r["n_sub"], r["n_hit"]
            # PDCA-C3：三种「非正常」状态必须显式区分，否则会误导用户
            #   undecidable —— 关键词抽不出，无法判定（**不是**未响应）
            #   unmatched   —— 匹配不到任何章节（**不是**内容缺失）
            #   n_hit<n_sub —— 真未响应（这才是要去补的）
            if r.get("undecidable"):
                note = "无法判定"
            elif r.get("unmatched"):
                note = "未匹配章节"
            else:
                note = ""
            ratio = n_hit / n_sub if n_sub else 0
            cov_rows.append((r["name"], f"{r['score']:g}",
                             f"{n_sub}" if n_sub else "—",
                             f"{n_hit}/{n_sub}" if n_sub else "—",
                             f"{ratio * 100:.0f}%" if n_sub else note or "—"))
            if r.get("unmatched"):
                weak.append((r["name"], "未匹配到对应章节，无法判定响应（请人工确认章节标题）", ""))
            elif r.get("undecidable"):
                weak.append((r["name"], "细分项关键词无法提取，无法自动判定（请人工复核）", ""))
            elif n_hit < n_sub:
                weak.append((r["name"], f"{n_sub - n_hit} 条细分项未响应", ""))
        _jieba_ok = True
    except Exception:
        _jieba_ok = False

    if not _jieba_ok:
        bg_set = set(_bigrams(text))
        total_score = sum(float(i.get("score") or 0) for i in score_items)
        got = 0.0
        cov_rows, weak = [], []
        for it in score_items:
            name = (it.get("name") or "").strip()
            score = float(it.get("score") or 0)
            subs = split_sub_items(it.get("description") or "") or [name]
            hit = sum(1 for s in subs if bg_ratio(s, bg_set) >= 0.60)
            ratio = hit / len(subs) if subs else 0
            got += score * ratio
            cov_rows.append((name, f"{score:g}", f"{len(subs)}", f"{hit}/{len(subs)}",
                             f"{ratio * 100:.0f}%"))
            for s in subs:
                r = bg_ratio(s, bg_set)
                if r < 0.60:
                    weak.append((name, s, f"{r * 100:.0f}%"))

    # 2) 强制声明 / 禁用内容
    # FIX-1: 强制声明检查从 parse_result.mandatory_declarations 动态生成，
    # 标题与生成器 _render_mandatory_declarations 的标题映射对齐（环境保护→
    # 环境保护义务声明、施工噪音控制→施工噪音控制声明等），不再硬编码只认云锦里两条。
    _DECL_TITLE = {
        '环境保护': '环境保护义务声明',
        '施工噪音控制': '施工噪音控制声明',
        '施工安全': '施工安全声明',
        '质量': '质量目标声明',
    }
    checks = [
        ("投标文件响应性承诺", "☑不允许偏离时的替代文件"),
        ("偏离表", "☑不允许偏离 → 标书中不应出现"),
        ("评分标准", "暗标：正文不应出现评审口径词"),
        ("评审标准", "暗标：正文不应出现评审口径词"),
    ]
    mand_decls = pr.get('mandatory_declarations') or []
    for d in mand_decls:
        topic = d.get('topic') if isinstance(d, dict) else None
        title = _DECL_TITLE.get(topic) if topic else None
        if title:
            checks.insert(0, (title, "招标文件明示：未提供视为未实质响应"))
    neg = {"偏离表", "评分标准", "评审标准"}
    check_rows = []
    for kw, why in checks:
        # v9.7.1: 只查正文段落，避免附表表头（如「评分标准」）被误报为正文违禁词
        n = body_text.count(kw)
        # ── v12：允许偏差时「响应性承诺」**不适用**，不是缺失 ────────────
        # 病灶：《投标文件响应性承诺》只是「☑不允许偏离」时的替代文件
        # （generator._render_no_deviation_statement）。招标文件**允许偏差**时，
        # 系统会正常出《偏离表》、本来就不该出承诺书 —— 再把承诺书判「❌ 缺失」，
        # 等于拿一个不适用的通用项扣分，用户会去补一份根本不该存在的文件。
        # 判据：`deviation_allowed`（parser 读「☑允许偏离/不允许偏离」得出）；
        # 另外兜底识别招标文件「允许偏差 / 可偏离 / 偏差不超过」等表述。
        if kw == "投标文件响应性承诺" and _deviation_permitted(pr, deviation_allowed):
            check_rows.append((kw, why + "；本项目允许偏差 → 以《偏离表》承接",
                               "— 不适用", n))
            continue
        if kw in neg:
            ok = (n == 0)
            mark = "✅ 未出现" if ok else f"⚠️ 出现 {n} 次"
        else:
            ok = (n > 0)
            mark = "✅ 存在" if ok else "❌ 缺失"
        check_rows.append((kw, why, mark, n))

    # 3) 废标红线 / 否决条款分类
    pool = []
    for c in disq:
        content = (c.get("content") if isinstance(c, dict) else str(c) or "").strip()
        if len(content) >= 12:
            pool.append(content)
    for c in red_lines:
        content = (c.get("content") if isinstance(c, dict) else str(c) or "").strip()
        if len(content) >= 12:
            pool.append(content)
    seen, uniq = set(), []
    for c in pool:
        k = c[:40]
        if k in seen:
            continue
        seen.add(k)
        uniq.append(c)
    buckets: dict[str, list[str]] = {"A": [], "B": [], "C": []}
    for c in uniq:
        buckets[bucket_of(c)].append(c)

    # v9.10.0：三张响应状态清单（废标红线 / 资格要求 / 形式要件）
    # 清单1 —— 废标红线：A 类逐条判定；B/C 类标注非技术标范围
    def red_status(c: str) -> tuple[str, str]:
        return _status_of(c, text)

    a_status = [red_status(c) for c in buckets["A"]]
    a_hit = sum(1 for st, _ in a_status if st.startswith("✅"))
    a_manual = sum(1 for st, _ in a_status if st.startswith("⚠️"))
    red_rows = [(c[:60] + ("…" if len(c) > 60 else ""), st, ev)
                for c, (st, ev) in zip(buckets["A"], a_status)]

    # 清单2 —— 资格要求：资格项 + 强制声明 + 资质类星号条款
    qual_items: list[tuple[str, str, str | None]] = []
    for q in quals:
        if isinstance(q, dict):
            qual_items.append((q.get("label") or "资格要求", q.get("content") or "", None))
    for d in (pr.get("mandatory_declarations") or []):
        if isinstance(d, dict):
            topic = d.get("topic") if isinstance(d, dict) else None
            title = _DECL_TITLE.get(topic) if topic else None
            qual_items.append((d.get("title") or d.get("topic") or "强制声明",
                               d.get("content") or "", title))
    _STAR_KEEP = re.compile(r"资质|资格|注册|建造师|证书|业绩|安全生产许可|项目经理|技术负责人")
    for s in (pr.get("star_clauses") or []):
        if not isinstance(s, dict):
            continue
        c = (s.get("content") or "").strip()
        if len(c) >= 12 and _STAR_KEEP.search(c):
            qual_items.append(("星号强制条款", c, None))
    _seen_q, qual_uniq = set(), []
    for lab, c, title in qual_items:
        k = c[:40]
        if not c or k in _seen_q:
            continue
        _seen_q.add(k)
        qual_uniq.append((lab, c, title))
    qual_rows = []
    for lab, c, title in qual_uniq:
        # 强制声明类：生成器会落成独立章节，先按章节标题判定，避免要求词杂导致假阴性
        if title and title in text:
            st, ev = "✅ 自动匹配", f"正文含声明章节《{title}》"
        else:
            st, ev = _status_of(c, text)
        qual_rows.append((lab, c[:60] + ("…" if len(c) > 60 else ""), st, ev))
    q_ok = sum(1 for r in qual_rows if r[-2].startswith("✅"))
    q_manual = sum(1 for r in qual_rows if r[-2].startswith("⚠️"))

    # 清单3 —— 形式要件
    fmt_rows = []
    if fmt_reqs:
        seen_fmt = set()
        for f in fmt_reqs:
            if not isinstance(f, dict):
                continue
            cat = f.get("type", "-")
            txt = (f.get("text") or "").strip()[:60]
            key = (cat, txt)
            if not txt or key in seen_fmt:
                continue
            seen_fmt.add(key)
            fmt_rows.append((cat, txt, *_fmt_status(f, text)))
    f_ok = sum(1 for r in fmt_rows if r[-2].startswith("✅"))
    f_manual = sum(1 for r in fmt_rows if r[-2].startswith("⚠️"))

    # 4) 暗标违禁词扫描
    dark_rows, dark_hits = _dark_bid_scan(text, pr) if is_dark_bid else ([], 0)

    # ── 组装报告 ─────────────────────────────────────────────────
    L = []
    L.append("# 技术标 · 交付前自检报告\n")
    L.append(f"- 招标文件：`{tender_name or '—'}`")
    L.append(f"- 标书文件：`{Path(docx_path).name}`")
    L.append(f"- 正文规模：{len(text):,} 字")
    L.append(f"- 招标文件口径：偏离 = **{'允许' if deviation_allowed else '不允许'}**")
    L.append(f"- 模式：{'暗标（匿名化）' if is_dark_bid else '常规'}\n")

    L.append("## 一、技术评分覆盖率（细分项级）\n")
    L.append("| 评分因素 | 分值 | 细分项数 | 已响应 | 覆盖率 |")
    L.append("|---|---:|---:|---:|---:|")
    for r in cov_rows:
        L.append(f"| {r[0]} | {r[1]} | {r[2]} | {r[3]} | {r[4]} |")
    rate = got / total_score * 100 if total_score else 0
    L.append(f"\n**加权覆盖：{got:.1f} / {total_score:g} 分（{rate:.1f}%）**")
    # PDCA-C3：无法判定的评分项已从加权分母中剔除，必须显式说明，
    # 否则用户会以为「分母 50 分、我拿了 44 分，那 6 分去哪了」。
    _und = [r for r in cov_rows if r[4] in ("无法判定", "未匹配章节")]
    if _und:
        L.append(f"\n> ⚠️ 其中 **{len(_und)} 项无法自动判定**（已从分母中剔除，"
                 f"不计入上表加权）：")
        for r in _und:
            L.append(f">   - {r[0]} —— {r[4]}")
        L.append("> 原因通常是细分项关键词无法提取，或评分项名与章节标题对不上；"
                 "**这不等于未响应**，请人工复核后确认。")
    L.append("\n> 判定方法：取招标文件「包含但不限于」的每个细分项，抽取关键要求词"
             "（jieba 分词 + 停用词），在**对应章节正文内**做语义响应判定（命中 ≥50% 计为已响应），"
             "再按细分项折算得分。最终以人工复核为准。\n")
    if weak:
        L.append("### 1.1 未达标的评分因素（优先人工复核）\n")
        L.append("| 所属评分因素 | 说明 | 备注 |")
        L.append("|---|---|---:|")
        for n, s, r in weak:
            L.append(f"| {n} | {s[:50]} | {r} |")
        L.append("")

    L.append("## 二、强制声明与禁用内容\n")
    L.append("| 核查项 | 依据 | 结果 | 出现次数 |")
    L.append("|---|---|---|---:|")
    for kw, why, mark, n in check_rows:
        L.append(f"| {kw} | {why} | {mark} | {n} |")

    L.append("\n## 三、资格要求响应状态清单\n")
    L.append(_summary(qual_rows))
    L.append("| 类别 | 要求 / 声明 | 响应状态 | 依据文本 |")
    L.append("|---|---|---|---|")
    for lab, c, st, ev in qual_rows:
        L.append(f"| {lab} | {c} | {st} | {ev} |")
    L.append("\n> 资格与证照类要求多由资格审查文件响应，标书正文能匹配到的自动标 ✅；"
             "无法确认的标 ⚠️ 并附招标文件原文，**交付前须人工核对证照与声明是否齐备**。\n")

    L.append(f"\n## 四、废标红线响应状态清单（共 {len(uniq)} 条，已分类）\n")
    L.append("| 类别 | 含义 | 条数 | 本标书是否应响应 |")
    L.append("|---|---|---:|---|")
    L.append(f"| A 技术标实质条款 | 工期/质量/安全/环境等技术方案要求 | {len(buckets['A'])} | **是** |")
    L.append(f"| B 程序 / 商务 / 报价条款 | 保证金、报价、限价、重新招标等 | {len(buckets['B'])} | 否（属商务标/投标程序） |")
    L.append(f"| C 承诺 / 信誉 / 资格条款 | 串通投标、资质、信誉、机器码等 | {len(buckets['C'])} | 否（属承诺函/资格审查文件） |")

    if buckets["A"]:
        L.append(f"\n### 4.1 A 类：技术标应响应的实质性条款（{len(buckets['A'])} 条）\n")
        L.append(_summary(red_rows))
        L.append("| 条款摘要 | 响应状态 | 依据文本 |")
        L.append("|---|---|---|")
        for c, st, ev in red_rows:
            L.append(f"| {c} | {st} | {ev} |")
    else:
        L.append(f"\n### 4.1 A 类：技术标应响应的实质性条款（0 条）\n")
        L.append(f"> 本招标文件识别到的 {len(uniq)} 条红线全部为程序 / 商务 / 资格类"
                 f"（B {len(buckets['B'])} 条、C {len(buckets['C'])} 条），"
                 "**无技术方案类废标条款**，技术标正文无需直接响应，但相关承诺函 / 证照须齐备。\n")

    L.append(f"\n### 4.2 B 类：程序 / 商务 / 报价条款（{len(buckets['B'])} 条）\n")
    L.append("> 属商务标或投标程序事项，技术标不体现，状态统一记为「— 非技术标范围」。\n")

    L.append(f"\n### 4.3 C 类：承诺 / 信誉 / 资格条款（{len(buckets['C'])} 条）\n")
    L.append("> 靠承诺函或证照响应，技术标内不体现；本清单**全部标 ⚠️ 待人工确认**，"
             "需并入商务 / 资格审查文件后逐条核对。\n")
    if buckets["C"]:
        L.append("| 条款摘要 | 响应状态 | 依据文本 |")
        L.append("|---|---|---|")
        for c in buckets["C"][:15]:
            L.append(f"| {c[:70]}{'…' if len(c) > 70 else ''} | ⚠️ 待人工确认 | 依据（原文）：{c[:36]} |")

    # 5) 暗标违禁词
    if is_dark_bid:
        L.append("\n## 五、暗标违禁词扫描\n")
        if dark_rows:
            L.append("| 违禁项 | 说明 |")
            L.append("|---|---|")
            L.extend(dark_rows)
            L.append(f"\n**共命中 {dark_hits} 处，需处理后再交付。**")
        else:
            L.append("✅ 未发现自称词 / `***` / 身份标识 / 第三方单位全称。")

    # 6) 形式要件 checklist（P2-3）
    if fmt_rows:
        L.append("\n## 六、形式要件响应状态清单（签字/盖章/密封/装订等）\n")
        L.append(_summary(fmt_rows))
        L.append("| 类别 | 要件摘录 | 响应状态 | 依据文本 |")
        L.append("|---|---|---|---|")
        cat_label = {"seal": "盖章", "signature": "签字", "binding": "装订", "copy": "正副本",
                     "electronic": "电子版", "sealed": "密封", "legal_rep": "法定代表人/授权"}
        for cat, txt, st, ev in fmt_rows:
            L.append(f"| {cat_label.get(cat, cat)} | {txt} | {st} | {ev} |")
        L.append("\n> 签署、盖章、密封、装订、正副本份数等属**物理动作**，脚本无法核验，"
                 "一律标 ⚠️ 待人工确认；仅当要件原文在正文中出现时才标 ✅。"
                 "缺项可能导致形式审查废标，交付前须逐项核对。")

    L.append("\n> 本节为自动粗筛结果，仅供参考；最终以人工逐条核对为准。")

    Path(output_path).write_text("\n".join(L), encoding="utf-8")

    return {
        "score_coverage_rate": round(rate, 1),
        "weighted_score": round(got, 1),
        "total_score": round(total_score, 1),
        "declaration_missing": sum(1 for kw, _w, mark, _n in check_rows if mark.startswith("❌")),
        "dark_forbidden_hits": dark_hits,
        # v9.10.0 三张响应状态清单计数（供上层汇总 / 验收）
        "qual_auto": q_ok,
        "qual_manual": q_manual,
        "redline_auto": a_hit,
        "redline_manual": a_manual,
        "redline_na": len(buckets["B"]) + len(buckets["C"]),
        "format_auto": f_ok,
        "format_manual": f_manual,
        "report_path": output_path,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description="交付前自检")
    ap.add_argument("--tender", required=True, help="招标文件路径")
    ap.add_argument("--docx", required=True, help="标书 docx 路径")
    ap.add_argument("--output", default=None, help="自检报告输出路径（默认标书同目录）")
    ap.add_argument("--bid-type", choices=("construction", "service"), default="construction")
    ap.add_argument("--dark-bid", action="store_true", help="暗标模式（追加违禁词扫描）")
    args = ap.parse_args()

    import sys
    ROOT = Path(__file__).resolve().parents[1]
    if str(ROOT) not in sys.path:
        sys.path.insert(0, str(ROOT))
    if str(Path(__file__).resolve().parent) not in sys.path:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
    import _package_shim  # noqa: F401

    from bid_core.parser import parse_tender
    from bid_clean import clean_parse_result
    pr = parse_tender(args.tender, bid_type=args.bid_type)
    cleaned = clean_parse_result(pr)
    summary = generate_selfcheck_report(
        cleaned, args.docx, args.output, args.bid_type, args.dark_bid,
        tender_name=Path(args.tender).name)
    print(f"[自检] 评分覆盖率 {summary['score_coverage_rate']}% "
          f"({summary['weighted_score']}/{summary['total_score']} 分) | "
          f"暗标违禁 {summary['dark_forbidden_hits']} 处")
    print(f"[自检] 报告已写入：{summary['report_path']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
