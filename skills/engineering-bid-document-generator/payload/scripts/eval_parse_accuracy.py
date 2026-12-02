# -*- coding: utf-8 -*-
"""评分项解析准确率评估（P1-7）。

## 为什么要有基线

评分项提取是整条链路的起点：**提取漏一条，后面所有"覆盖率 100%"都是假的**
（因为分母本身就少了）。但这个模块改过多次，每次改完只有"能跑通"，
没有"准不准"的量化口径 —— 于是出现"改好了没人知道、改坏了也没人知道"。

## 基线怎么来的（不是自拍）

`tests/fixtures/parse_golden.json` 里的 11 项分值，是**人工逐行核对招标原文表格**
（`测试样例/虚拟招标文件_教学楼维修改造工程.docx` 的 table[5]，条款号 3.3.1–3.3.11）
得来的，不是拿解析器的输出当标准答案。

## 指标

| 指标 | 含义 | 基线 |
|---|---|---|
| `count_ok` | 提取条数 == 标注条数 | True |
| `total_ok` | 提取总分 == 标注总分 | True |
| `name_hit_rate` | 标注名称被提取结果包含的比例 | ≥ 0.90 |
| `score_match_rate` | 名称命中的条目中，分值也一致的比例 | ≥ 0.90 |

## 用法

    python scripts/eval_parse_accuracy.py
    python scripts/eval_parse_accuracy.py --json

退出码：任一指标低于基线 → 1。
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

_ROOT = Path(__file__).resolve().parents[1]
for _p in (str(_ROOT), str(_ROOT / "scripts")):
    if _p not in sys.path:
        sys.path.insert(0, _p)

GOLDEN = _ROOT / "tests" / "fixtures" / "parse_golden.json"

#: 基线阈值（低于即判退化）
NAME_HIT_FLOOR = 0.90
#: 分值必须**全对**——11 项错 1 项就是 90.9%，用 0.90 阈值会被蒙混过去
#: （这是本文件第一次反证时踩到的洞：改成 0.909 仍判 PASS）
SCORE_MATCH_FLOOR = 1.00


def _read_docx_text(path: Path) -> str:
    """把 docx 的段落 + 表格拼成纯文本（表格逐行用 ' | ' 连接）。"""
    from docx import Document

    doc = Document(str(path))
    lines = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            cells = [c.text.strip() for c in row.cells]
            if any(cells):
                lines.append(" | ".join(cells))
    return "\n".join(lines)


def evaluate_case(case: dict) -> dict:
    """评估单个用例，返回指标字典。"""
    import _package_shim  # noqa: F401  扁平化路径垫片
    from scoring_strategy import parse_score_items

    src = _ROOT / case["source_relpath"]
    if not src.exists():
        return {
            "id": case["id"],
            "status": "SKIP",
            "reason": f"样例不存在：{case['source_relpath']}",
        }

    items = parse_score_items(_read_docx_text(src))
    got_names = [i.get("name", "") for i in items]
    got_scores = [float(i.get("score") or 0) for i in items]

    expects = case["items"]
    # 总分以 items 求和为准（单一数据源）。`expected_total_score` 仅作冗余校验：
    # 若两者不一致，说明 golden 自身被改坏了，必须报出来而不是各说各话。
    sum_items = sum(it["score"] for it in expects)
    declared_total = case.get("expected_total_score")
    golden_conflict = (
        declared_total is not None and abs(sum_items - declared_total) > 1e-6
    )
    hits = 0
    score_matches = 0
    misses: list[str] = []
    score_diffs: list[str] = []

    for exp in expects:
        # 名称用"标注名 ⊂ 提取名 或 提取名 ⊂ 标注名"双向子串匹配，
        # 避免因序号/尾缀（"1."、"得分"）差异误判为未命中
        hit_idx = next(
            (
                k
                for k, got in enumerate(got_names)
                if exp["name"] in got or got in exp["name"] or
                # 去掉空格/标点后比一次，容忍"BIM技术应用"这种中西混排差异
                exp["name"].replace(" ", "") in got.replace(" ", "")
            ),
            None,
        )
        if hit_idx is None:
            misses.append(f"{exp['no']} {exp['name']}")
            continue
        hits += 1
        if abs(got_scores[hit_idx] - exp["score"]) < 1e-6:
            score_matches += 1
        else:
            score_diffs.append(
                f"{exp['no']} {exp['name']}: 期望 {exp['score']} 实际 {got_scores[hit_idx]}"
            )

    n = len(expects)
    return {
        "id": case["id"],
        "status": "OK",
        "expected_count": n,
        "actual_count": len(items),
        "count_ok": len(items) == case["expected_count"],
        "expected_total": sum_items,
        "declared_total": declared_total,
        "golden_conflict": golden_conflict,
        "actual_total": sum(got_scores),
        "total_ok": abs(sum(got_scores) - sum_items) < 1e-6,
        "name_hit_rate": round(hits / n, 4) if n else 0.0,
        "score_match_rate": round(score_matches / hits, 4) if hits else 0.0,
        "misses": misses,
        "score_diffs": score_diffs,
        "actual_items": [
            {"name": g, "score": s} for g, s in zip(got_names, got_scores)
        ],
    }


def run(golden_path: Path = GOLDEN) -> dict:
    data = json.loads(Path(golden_path).read_text(encoding="utf-8"))
    results = [evaluate_case(c) for c in data["cases"]]

    failed: list[str] = []
    for r in results:
        if r["status"] == "SKIP":
            continue
        if r.get("golden_conflict"):
            failed.append(
                f"{r['id']}: 基线自相矛盾 —— items 求和 {r['expected_total']}"
                f" ≠ declared_total {r['declared_total']}（基线文件被改坏）"
            )
        if not r["count_ok"]:
            failed.append(f"{r['id']}: 条数 {r['actual_count']} ≠ 标注 {r['expected_count']}")
        if not r["total_ok"]:
            failed.append(f"{r['id']}: 总分 {r['actual_total']} ≠ 标注 {r['expected_total']}")
        if r["name_hit_rate"] < NAME_HIT_FLOOR:
            failed.append(f"{r['id']}: 名称命中率 {r['name_hit_rate']:.0%} < {NAME_HIT_FLOOR:.0%}")
        if r["score_match_rate"] < SCORE_MATCH_FLOOR:
            failed.append(f"{r['id']}: 分值匹配率 {r['score_match_rate']:.0%} < {SCORE_MATCH_FLOOR:.0%}")

    return {"results": results, "failed": failed, "rc": 1 if failed else 0}


def render(rep: dict) -> str:
    lines = ["评分项解析准确率", ""]
    for r in rep["results"]:
        if r["status"] == "SKIP":
            lines.append(f"  [跳过] {r['id']}：{r['reason']}")
            continue
        flag = "PASS" if not (
            r["count_ok"] is False
            or r["total_ok"] is False
            or r["name_hit_rate"] < NAME_HIT_FLOOR
            or r["score_match_rate"] < SCORE_MATCH_FLOOR
        ) else "FAIL"
        lines.append(
            f"  [{flag}] {r['id']}：{r['actual_count']} 项 / {r['actual_total']:.0f} 分"
            f"（标注 {r['expected_count']} 项 / {r['expected_total']} 分）｜"
            f"名称命中 {r['name_hit_rate']:.0%}｜分值匹配 {r['score_match_rate']:.0%}"
        )
        for m in r["misses"]:
            lines.append(f"         未命中：{m}")
        for d in r["score_diffs"]:
            lines.append(f"         分值不符：{d}")
    lines.append("")
    if rep["failed"]:
        lines.append("  结论：FAIL —— 解析准确率低于基线（疑似退化）")
        for f in rep["failed"]:
            lines.append(f"    · {f}")
    else:
        lines.append("  结论：PASS —— 达到基线")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="评分项解析准确率基线评估（P1-7）")
    ap.add_argument("--golden", default=str(GOLDEN), help="标注基线 JSON 路径")
    ap.add_argument("--json", action="store_true", help="输出 JSON")
    args = ap.parse_args(argv)

    rep = run(Path(args.golden))
    print(json.dumps(rep, ensure_ascii=False, indent=2) if args.json else render(rep))
    return rep["rc"]


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
