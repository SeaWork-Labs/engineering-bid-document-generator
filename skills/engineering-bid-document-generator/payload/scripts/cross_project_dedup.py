# -*- coding: utf-8 -*-
r"""P2-8 跨项目查重：新标书 × 成果库历史标书（章节级）。

## 为什么要有这个脚本

`dedup.py` 做的是**文内自相似**（同一份标书里段落互相重复），挡不住真正致命的那类事故：
**这次投 A 项目，把上次投 B 项目的整段内容搬过来**。用户是总包，同一批人反复投不同业主的
项目，复用倾向天然存在；评委一眼看出"套模板"，轻则扣分，重则废标。

两者是**补充关系，不是替代关系**：

| | 管什么 | 数据来源 | 入口 |
|---|---|---|---|
| `dedup.py` | 文内自相似（同稿内重复句） | 当前 docx | `compute_self_similarity_3d` |
| 本脚本 | **跨项目相似**（历史稿 → 新稿） | `<成果库根>/_fingerprints.json` | `cross_project_dedup.py` |

本脚本**不修改** `dedup.py` 的任何行为，只复用 `archive_bid.extract_fingerprint` 产出的
章节指纹（simhash64 + 3-gram shingles），因此对已有 18 条归档测试零影响。

## 两个指标怎么算

- **汉明距离**：两章 simhash64（16 位十六进制）异或后置 1 的个数，0 = 完全同源。
  `≤3` 位差异按 simhash 理论即"高度同源"，本脚本再给一档 0.95 下限兜底。
- **重合率（Jaccard）**：两章 shingles 集合的 `|交集| / |并集|`。
  注意指纹库对超长章节做了 5000 条稳定抽样，抽样会**低估**重合率（偏保守），
  所以不能单看 Jaccard，必须和 simhash 一起看。

**组合方式（取"更严重者"）**：

    sim_from_ham = max(0.0, (24 - hamming) / 24)     # 24 位 ≈ 无关文本的期望距离，故映射到 0
    score        = max(jaccard, sim_from_ham)
    if hamming <= 3: score = max(score, 0.95)

为什么取 max 而不是加权平均：查重是**合规红线**，漏报（把抄来的段落放过去）的代价远大于
误报（让人多看一眼）。任一指标显示雷同即可疑，符合评审视角。
`scores` 里同时保留 `score_ham` / `score_jac`，便于人工判断哪一路触发的。

## 判定与报告口径

    score >= threshold            → 高度相似（需改写）
    threshold-0.25 <= score < ... → 中度（建议改写）
    score < threshold-0.25        → 正常（不进报告）

默认 `threshold=0.75` 时中度带即 `[0.50, 0.75)`，与清单口径一致；提高阈值会**同步上抬**
中度带下沿，因此阈值越高、报告条目越少（单调）。

## 白名单：哪些重复不算抄

通用规范表述天然重复（"严格执行 GB 50300"），报出来只是噪音，会让人不再看报告。以下不进报告：

1. 章节字数 `< 80`（片段过短，无实质内容）；
2. 标题属通用术语章（编制依据/术语和定义/引用标准…）且篇幅 `< 600` 字；
3. 纯规范号/编号引用：3-gram 中含数字的比例 `>= 30%` 且篇幅 `< 1500` 字。

白名单判定**只用指纹**（title/chars/shingles），不依赖原文——
这样历史侧（库里只有指纹、没有原文）与新侧口径完全一致，不会出现"单边白名单"。

## CLI

    python scripts/cross_project_dedup.py --docx 新标书.docx --library 技术标成果库 \
        [--threshold 0.75] [--json] [--top 20]

报告落盘：`<library>/_dedup_reports/<docx名>-<时间戳>.md`；`--json` 额外把结构化结果打到 stdout。

退出码：0 成功（含"库内无历史项目"）；1 参数/文档不可解析。
"""
from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from archive_bid import extract_fingerprint, load_fingerprints  # noqa: E402

# --------------------------------------------------------------------------
# 口径常量
# --------------------------------------------------------------------------

NEAR_DUP_HAMMING = 3        # ≤3 位差异：simhash 理论上的近重复
HAM_BASELINE = 24           # 无关文本的期望距离（64bit 均值 32，留保守余量）
NEAR_DUP_SCORE_FLOOR = 0.95  # 命中近重复直判时给的分数下限
MEDIUM_BAND = 0.25          # 中度带宽度（阈值下沿 = threshold - 0.25）

DEFAULT_THRESHOLD = 0.75
DEFAULT_TOP = 20

MIN_CHARS = 80
GENERIC_TITLES = (
    "编制依据", "术语和定义", "术语", "引用标准", "规范性引用文件",
    "标准规范", "编制说明", "规范依据",
)
DIGIT_GRAM_RATIO = 0.30      # 纯规范号判定的数字三元组占比
DIGIT_GRAM_MAX_CHARS = 1500
GENERIC_TITLE_MAX_CHARS = 600

REPORT_DIR = "_dedup_reports"

HIGH = "高度相似"
MEDIUM = "中度"
NORMAL = "正常"

ACT_REWRITE = "整段改写"
ACT_REPLACE = "替换项目专属信息"
ACT_KEEP = "保留（属通用规范表述）"


# --------------------------------------------------------------------------
# 指标
# --------------------------------------------------------------------------

def hamming_hex(a: str, b: str) -> int:
    """两个 16 位十六进制 simhash 的汉明距离。非法输入按"完全不同"处理（64）。"""
    try:
        x, y = int(a, 16), int(b, 16)
    except (TypeError, ValueError):
        return 64
    z = x ^ y
    return z.bit_count() if hasattr(int, "bit_count") else bin(z).count("1")


def jaccard(a, b) -> float:
    """shingles 集合的 Jaccard：|交集|/|并集|。任一侧为空返回 0。"""
    sa, sb = set(a or ()), set(b or ())
    if not sa or not sb:
        return 0.0
    inter = len(sa & sb)
    union = len(sa | sb)
    return inter / union if union else 0.0


def combine_score(hamming: int, jac: float) -> tuple[float, float, float]:
    """返回 (score, score_ham, score_jac)。取「更严重者」，见模块头注释。"""
    score_ham = max(0.0, (HAM_BASELINE - hamming) / HAM_BASELINE)
    score = max(jac, score_ham)
    if hamming <= NEAR_DUP_HAMMING:
        score = max(score, NEAR_DUP_SCORE_FLOOR)
    return score, score_ham, jac


def verdict_of(score: float, threshold: float) -> str:
    if score >= threshold:
        return HIGH
    if score >= threshold - MEDIUM_BAND:
        return MEDIUM
    return NORMAL


def action_of(verdict: str, jac: float, generic_title: bool, digit_ratio: float) -> str:
    if verdict == HIGH:
        return ACT_REWRITE if jac >= 0.80 else ACT_REPLACE
    if generic_title or digit_ratio >= 0.15:
        return ACT_KEEP
    return ACT_REPLACE


# --------------------------------------------------------------------------
# 白名单
# --------------------------------------------------------------------------

def digit_gram_ratio(chapter: dict) -> float:
    """3-gram 中含数字的比例 —— 规范号（GB 50300）密集度的指纹侧代理指标。"""
    sh = chapter.get("shingles") or []
    if not sh:
        return 1.0
    return sum(1 for s in sh if any(c.isdigit() for c in s)) / len(sh)


def is_generic_title(title: str) -> bool:
    t = (title or "").strip()
    return any(g in t for g in GENERIC_TITLES)


def boilerplate_reason(chapter: dict) -> str:
    """返回白名单原因；空串表示需要通过查重比对。"""
    chars = int(chapter.get("chars") or 0)
    title = (chapter.get("title") or "").strip()
    if chars < MIN_CHARS:
        return f"片段过短（{chars} 字 < {MIN_CHARS}）"
    if is_generic_title(title) and chars < GENERIC_TITLE_MAX_CHARS:
        return f"通用术语章「{title}」（{chars} 字）"
    if digit_gram_ratio(chapter) >= DIGIT_GRAM_RATIO and chars < DIGIT_GRAM_MAX_CHARS:
        return f"纯规范号/编号引用（数字三元组 {digit_gram_ratio(chapter):.0%}，{chars} 字）"
    return ""


# --------------------------------------------------------------------------
# 比对主流程
# --------------------------------------------------------------------------

def _project_label(entry: dict) -> str:
    return f"{entry.get('project', '未命名')}（{entry.get('date', '-')}/{entry.get('version', '-')}）"


def compare(
    docx_path: str | Path,
    library_root: str | Path,
    *,
    threshold: float = DEFAULT_THRESHOLD,
    top: int = DEFAULT_TOP,
) -> dict:
    """跑一次跨项目查重，返回结构化结果（含 report_path）。"""
    docx_path = Path(docx_path)
    library_root = Path(library_root)
    result: dict = {
        "status": "ok",
        "docx": str(docx_path),
        "library": str(library_root),
        "threshold": threshold,
        "top": top,
        "pairs": [],
        "whitelisted": [],
        "summary": {},
        "report_path": None,
        "notes": [],
    }

    try:
        new_fp = extract_fingerprint(docx_path)
    except Exception as exc:  # noqa: BLE001 - 坏 docx 要给出原因而不是栈回溯
        result["status"] = "error"
        result["error"] = f"无法解析 docx：{type(exc).__name__}: {exc}"
        result["summary"] = {"high": 0, "medium": 0, "normal": 0, "whitelisted": 0, "history": 0}
        return result

    result["docx_sha256"] = new_fp.get("sha256")
    result["docx_chars"] = new_fp.get("chars")

    lib = load_fingerprints(library_root)
    history = [p for p in lib.get("projects", []) if p.get("chapters")]
    # 同一份文件（sha256 相同）与自己比毫无意义，直接排除
    history = [p for p in history if p.get("sha256") != new_fp.get("sha256")]
    result["summary"]["history"] = len(history)

    new_chapters = new_fp.get("chapters") or []
    skipped: list[dict] = []
    # 新标书侧的白名单先算：即便库是空的，"哪些章被跳过"也该让人看见
    for nc in new_chapters:
        reason = boilerplate_reason(nc)
        if reason:
            skipped.append({"side": "新标书", "title": nc.get("title"), "reason": reason})

    if not history:
        result["notes"].append("库内无历史项目（或指纹库为空/不可解析），无可比对对象")
        result["whitelisted"] = skipped[:50]
        result["summary"].update({
            "high": 0, "medium": 0, "normal": 0, "whitelisted": len(skipped),
            "compared_new_chapters": len(new_chapters),
        })
        result["report_path"] = write_report(result)
        return result

    best: dict[tuple[int, str], dict] = {}
    normal = 0

    # 历史侧白名单只算一次（否则 新章数 × 历史章数 次遍历 shingles，库一大就卡）
    hist_rows: list[tuple[str, dict, str]] = []
    seen_reasons = {s["reason"] for s in skipped}
    for entry in history:
        label = _project_label(entry)
        for hc in entry.get("chapters") or []:
            h_reason = boilerplate_reason(hc)
            if h_reason:
                if h_reason not in seen_reasons:
                    seen_reasons.add(h_reason)
                    skipped.append({"side": label, "title": hc.get("title"), "reason": h_reason})
                continue
            hist_rows.append((label, hc, ""))

    for idx, nc in enumerate(new_chapters):
        if boilerplate_reason(nc):
            continue
        for label, hc, _ in hist_rows:
            ham = hamming_hex(nc.get("simhash", ""), hc.get("simhash", ""))
            jac = jaccard(nc.get("shingles"), hc.get("shingles"))
            score, s_ham, s_jac = combine_score(ham, jac)
            verdict = verdict_of(score, threshold)
            if verdict == NORMAL:
                normal += 1
                continue
            row = {
                "new_title": nc.get("title"),
                "new_chars": nc.get("chars"),
                "history_project": label,
                "history_title": hc.get("title"),
                "history_chars": hc.get("chars"),
                "hamming": ham,
                "jaccard": round(jac, 4),
                "score": round(score, 4),
                "score_ham": round(s_ham, 4),
                "score_jac": round(s_jac, 4),
                "verdict": verdict,
                "action": action_of(verdict, jac, is_generic_title(hc.get("title", "")),
                                    digit_gram_ratio(hc)),
            }
            # 同一（新章 × 历史项目）只留最像的一章，避免一个项目刷满整张表
            key = (idx, label)
            if key not in best or row["score"] > best[key]["score"]:
                best[key] = row

    pairs = sorted(best.values(), key=lambda r: (-r["score"], r["hamming"]))[: max(top, 1)]
    result["pairs"] = pairs
    result["whitelisted"] = skipped[:50]
    result["summary"].update({
        "high": sum(1 for p in pairs if p["verdict"] == HIGH),
        "medium": sum(1 for p in pairs if p["verdict"] == MEDIUM),
        "normal": normal,
        "whitelisted": len(skipped),
        "compared_new_chapters": len(new_chapters),
    })
    result["report_path"] = write_report(result)
    return result


# --------------------------------------------------------------------------
# 报告
# --------------------------------------------------------------------------

def _cell(text) -> str:
    """表格单元格转义：竖线会把 Markdown 表格撑坏。"""
    return str(text if text is not None else "").replace("|", "\\|").replace("\n", " ")


def render_markdown(result: dict) -> str:
    s = result.get("summary") or {}
    lines: list[str] = []
    lines.append("# 跨项目查重报告（P2-8）")
    lines.append("")
    lines.append(f"- 新标书：`{result.get('docx')}`")
    lines.append(f"- 成果库：`{result.get('library')}`")
    lines.append(f"- 阈值：{result.get('threshold')}")
    lines.append(f"- 生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    lines.append("")

    if result.get("status") != "ok":
        lines.append("## 结论")
        lines.append("")
        lines.append(f"**未能完成查重**：{result.get('error', '未知错误')}")
        lines.append("")
        lines.append("修法：确认文件是有效 .docx（能被 Word 打开），或用 `python scripts/archive_bid.py` "
                     "先把历史稿归档进指纹库后再查。")
        return "\n".join(lines) + "\n"

    lines.append("## 结论")
    lines.append("")
    if not s.get("history"):
        lines.append("**库内无历史项目** —— 本次没有可比对的对象，报告为空属正常。")
        lines.append("")
        lines.append("积累办法：每份终稿 `python scripts/archive_bid.py final --project ... --src ... "
                     "--root <成果库根>` 会自动写入章节指纹。")
    else:
        lines.append(f"- 比对历史项目：{s.get('history')} 份")
        lines.append(f"- 高度相似（需改写）：**{s.get('high', 0)}** 条")
        lines.append(f"- 中度（建议改写）：{s.get('medium', 0)} 条")
        lines.append(f"- 正常：{s.get('normal', 0)} 组")
        lines.append(f"- 白名单跳过（通用规范表述）：{s.get('whitelisted', 0)} 章")
    lines.append("")

    pairs = result.get("pairs") or []
    if pairs:
        lines.append("## 明细")
        lines.append("")
        lines.append("| 新章标题 | 相似历史项目 | 历史章标题 | 汉明距离 | 重合率 | 判定 | 建议动作 |")
        lines.append("|---|---|---|---|---|---|---|")
        for p in pairs:
            lines.append(
                f"| {_cell(p['new_title'])} | {_cell(p['history_project'])} "
                f"| {_cell(p['history_title'])} | {p['hamming']} "
                f"| {p['jaccard'] * 100:.1f}% | {p['verdict']} | {p['action']} |"
            )
        lines.append("")

        high = [p for p in pairs if p["verdict"] == HIGH]
        if high:
            lines.append("## 改写要点")
            lines.append("")
            for p in high:
                lines.append(
                    f"- 「{p['new_title']}」← {p['history_project']}「{p['history_title']}」："
                    f"汉明距离 {p['hamming']}（近重复线 ≤{NEAR_DUP_HAMMING}），"
                    f"重合率 {p['jaccard'] * 100:.1f}% → {p['action']}。"
                    f"重点换掉工程名称/部位/工期/资源配置，并补本项目特有数据。"
                )
            lines.append("")

    skipped = result.get("whitelisted") or []
    if skipped:
        lines.append("## 白名单跳过（通用规范表述，不计抄袭）")
        lines.append("")
        lines.append("| 来源 | 章节 | 原因 |")
        lines.append("|---|---|---|")
        for w in skipped:
            lines.append(f"| {_cell(w['side'])} | {_cell(w['title'])} | {_cell(w['reason'])} |")
        lines.append("")

    lines.append("## 指标口径")
    lines.append("")
    lines.append(f"- 汉明距离：两章 simhash64 异或后置 1 的位数，≤{NEAR_DUP_HAMMING} 视为近重复；0 = 同源。")
    lines.append("- 重合率：shingle 集合 Jaccard（交集/并集）。指纹库超 5000 条会稳定抽样，")
    lines.append("  抽样使重合率**偏低**（下界估计），故与汉明距离取「更严重者」作为综合分。")
    lines.append(f"- 综合分 = max(重合率, (24-汉明距离)/24)；汉明距离 ≤{NEAR_DUP_HAMMING} 时兜底 0.95。")
    lines.append(f"- 判定：≥{result.get('threshold')} 高度；"
                 f"{max(0.0, float(result.get('threshold') or 0) - MEDIUM_BAND):.2f}~"
                 f"{result.get('threshold')} 中度；更低为正常（不进报告）。")
    lines.append(f"- 文内自相似（同一份标书内部重复）不在本报告范围，见 `dedup.py`。")
    return "\n".join(lines) + "\n"


def write_report(result: dict) -> str:
    library = Path(result.get("library") or ".")
    try:
        out_dir = library / REPORT_DIR
        out_dir.mkdir(parents=True, exist_ok=True)
        stem = Path(result.get("docx") or "bid").stem or "bid"
        ts = datetime.now().strftime("%Y%m%d-%H%M%S")
        path = out_dir / f"{stem}-cross-dedup-{ts}.md"
        path.write_text(render_markdown(result), encoding="utf-8")
        return str(path)
    except OSError as exc:  # noqa: BLE001 - 报告落盘失败不应让查重结果丢失
        print(f"[warn] 报告写入失败：{exc}", file=sys.stderr)
        return ""


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(
        prog="cross_project_dedup.py",
        description="跨项目查重：新标书 vs 成果库历史标书（章节级 simhash + shingle 重合率）",
    )
    ap.add_argument("--docx", required=True, help="待查的新标书 .docx")
    ap.add_argument("--library", required=True, help="成果库根（内含 _fingerprints.json）")
    ap.add_argument("--threshold", type=float, default=DEFAULT_THRESHOLD,
                    help=f"高度相似判定线（默认 {DEFAULT_THRESHOLD}）")
    ap.add_argument("--top", type=int, default=DEFAULT_TOP, help=f"报告最多条数（默认 {DEFAULT_TOP}）")
    ap.add_argument("--json", action="store_true", help="结果同时以 JSON 打到 stdout")
    return ap


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if not 0 < args.threshold <= 1:
        print(f"[ERROR] --threshold 必须在 (0,1]：{args.threshold}", file=sys.stderr)
        return 1
    if args.top < 1:
        print(f"[ERROR] --top 必须 ≥1：{args.top}", file=sys.stderr)
        return 1

    result = compare(args.docx, args.library, threshold=args.threshold, top=args.top)

    if result["status"] != "ok":
        print(f"[ERROR] {result['error']}", file=sys.stderr)
        if result.get("report_path"):
            print(f"报告：{result['report_path']}")
        return 1

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        s = result["summary"]
        if not s.get("history"):
            print("[OK] 库内无历史项目，无可比对对象")
        else:
            print(f"[{'FAIL' if s.get('high') else 'OK'}] 高度相似 {s.get('high', 0)} 条，"
                  f"中度 {s.get('medium', 0)} 条，正常 {s.get('normal', 0)} 组，"
                  f"白名单跳过 {s.get('whitelisted', 0)} 章"
                  f"（比对历史项目 {s.get('history')} 份）")
            for p in result["pairs"]:
                print(f"  - [{p['verdict']}] {p['new_title']} ↔ {p['history_project']}"
                      f"「{p['history_title']}」 汉明 {p['hamming']} 重合率 {p['jaccard'] * 100:.1f}%")
                print(f"      建议：{p['action']}")
        if result.get("report_path"):
            print(f"报告：{result['report_path']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
