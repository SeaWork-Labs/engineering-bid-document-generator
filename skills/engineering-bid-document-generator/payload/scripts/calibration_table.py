# -*- coding: utf-8 -*-
"""页数–字数标定累积（P4-4）：把「版式参数 → 字符/页」累积成可查的表。

## 为什么需要它

`constants.CHARS_PER_PAGE_BY_STYLE` 里的 974 是**单样本标定**（285,389 字符 ÷ 293 页，n=1）。
单样本的问题不是"不准"，而是**谁也不知道它什么时候变得不准**：
一换版式、一改页边距、一多插图，974 就过期了，而且过期了没人知道。

本脚本把每次生成后的实测（`data/page_calibration_samples.json`，由页数闭环自动累积）
汇总成一张查表，并**主动比对当前常量**——偏差大就报出来。

## 它能发现的真问题

第一次跑就发现了：样本里 `style=dark_19pt` 的实测密度只有 **≈433–455 字/页**，
而常量是 974，**差一倍多**。说明那批样本生成时用的**并不是暗标版式**
（`NormalFormatter` 而非暗标 formatter）——样本的 `style` 标注与实际版式不符。
这类问题靠读代码永远发现不了，只有把实测攒起来对账才会露出来。

## 用法

    python scripts/calibration_table.py
    python scripts/calibration_table.py --json
    python scripts/calibration_table.py --min-samples 3 --tolerance 0.20

退出码：存在「样本足够但偏离常量超过容差」的档位 → 1；否则 0。
"""
from __future__ import annotations

import argparse
import json
import os
import statistics
import sys
from pathlib import Path

_ROOT = Path(__file__).resolve().parents[1]
for _p in (str(_ROOT), str(_ROOT / "scripts")):
    if _p not in sys.path:
        sys.path.insert(0, _p)

SAMPLES_PATH = _ROOT / "data" / "page_calibration_samples.json"

# 标定模型只有一份实现：放在 page_closure.py（生成链路 runtime 也要用），这里复用。
from page_closure import (  # noqa: E402
    fit_model,
    MIN_CALIBRATION_SAMPLES,
    MIN_CALIBRATION_R2,
)

#: 与 page_closure 保持同源（n=1 只能当起点）
MIN_SAMPLES = MIN_CALIBRATION_SAMPLES
#: 实测中位数与常量的相对偏差超过此值 → 判"标定过期"
TOLERANCE = 0.20


def _load(path: Path = SAMPLES_PATH) -> list[dict]:
    try:
        data = json.loads(Path(path).read_text(encoding="utf-8"))
    except FileNotFoundError:
        return []
    except Exception:  # noqa: BLE001
        return []
    if isinstance(data, dict):
        data = data.get("samples") or []
    return [s for s in data if isinstance(s, dict)]


def _density(sample: dict) -> float | None:
    """单条样本的真实密度 = 正文字符 / 实测页数。"""
    try:
        chars = float(sample.get("chars") or 0)
        pages = float(sample.get("actual") or 0)
    except (TypeError, ValueError):
        return None
    if chars <= 0 or pages <= 0:
        return None
    return chars / pages


def predict_chars(model: dict, target_pages: int) -> int | None:
    """给定目标页数，预测需要的正文字符数（扣掉固定开销）。"""
    if not model:
        return None
    fixed = model.get("fixed_pages") or 0
    body_pages = max(0.0, target_pages - fixed)
    return int(model["slope"] * body_pages)


def by_size_bucket(samples: list[dict]) -> list[dict]:
    """按页数分档看表观密度——用来说明"为什么中位数不可用"。"""
    buckets = [(0, 60), (60, 120), (120, 400), (400, 10 ** 6)]
    rows = []
    for lo, hi in buckets:
        vals = []
        for s in samples:
            d = _density(s)
            if d is None:
                continue
            p = float(s.get("actual") or 0)
            if lo <= p < hi:
                vals.append(d)
        if vals:
            rows.append({
                "range": f"{lo}–{hi if hi < 10**6 else '+'} 页",
                "n": len(vals),
                "median": round(statistics.median(vals), 1),
            })
    return rows


def build_table(samples: list[dict], min_samples: int = MIN_SAMPLES) -> list[dict]:
    """按 style 汇总成查表行。"""
    groups: dict[str, list[float]] = {}
    for s in samples:
        d = _density(s)
        if d is None:
            continue
        style = str(s.get("style") or "unknown")
        groups.setdefault(style, []).append(d)

    try:
        from constants import chars_per_page  # 当前常量（只读，不改）
    except Exception:  # noqa: BLE001
        chars_per_page = None

    rows: list[dict] = []
    for style, vals in sorted(groups.items()):
        vals = sorted(vals)
        n = len(vals)
        median = statistics.median(vals)
        row = {
            "style": style,
            "n": n,
            "median": round(median, 1),
            "mean": round(statistics.fmean(vals), 1),
            "p25": round(vals[max(0, int(n * 0.25) - 1)], 1) if n >= 4 else None,
            "p75": round(vals[min(n - 1, int(n * 0.75))], 1) if n >= 4 else None,
            "min": round(vals[0], 1),
            "max": round(vals[-1], 1),
            "enough": n >= min_samples,
        }
        # 与当前常量对账
        if chars_per_page is not None:
            try:
                declared = float(chars_per_page(style))
            except Exception:  # noqa: BLE001 — 未知档位回退 default，不阻断
                declared = None
            row["declared"] = declared
            if declared:
                row["drift"] = round((median - declared) / declared, 3)
                row["stale"] = bool(row["enough"] and abs(row["drift"]) > TOLERANCE)
        rows.append(row)
    return rows


def render(rows: list[dict], min_samples: int, tolerance: float,
           model: dict | None = None, buckets: list[dict] | None = None,
           targets=(60, 150, 200, 300, 330)) -> str:
    if not rows:
        return ("页数–字数标定表\n\n  样本库为空。先跑几次生成（页数闭环会自动累积样本），"
                "或用 --samples 指定样本库路径。\n")

    lines = ["页数–字数标定表（P4-4）", ""]

    # ── 一、按规模的表观密度（说明为什么不能只看中位数）
    if buckets:
        lines.append("  一、按规模的表观密度（同一份版式，规模不同差很多）")
        for b in buckets:
            lines.append(f"    {b['range']:<14} n={b['n']:<4} 中位 {b['median']:>7.1f} 字符/页")
        lines.append("")

    # ── 二、线性模型（真正可用的标定）
    if model:
        lines.append("  二、标定模型：正文字符 = k × 页数 + b")
        lines.append(
            f"    边际密度 k = {model['slope']:.0f} 字符/页　"
            f"固定开销 ≈ {model['fixed_pages']:.0f} 页　"
            f"R² = {model['r2']:.3f}　样本 n={model['n']}"
            f"（页数范围 {model['pages_range'][0]}–{model['pages_range'][1]}）"
        )
        if model["r2"] < 0.6:
            lines.append("    ⚠️ R² 偏低：样本太杂（版式/类型混在一起），结论仅供参考")
        lines.append("    按此模型预测「目标页数 → 需要多少正文字符」：")
        for t in targets:
            need = predict_chars(model, t)
            if need:
                lines.append(f"      {t:>4} 页 → 约 {need:,} 字符"
                             f"（正文页 {t - model['fixed_pages']:.0f} 页 × {model['slope']:.0f}）")
        lines.append("")

    # ── 三、与常量对账
    lines.append("  三、与当前常量对账（按 style 汇总）")
    lines.append(f"  {'版式档位':<14}{'样本':>4}  {'中位数':>8}  {'均值':>8}  "
                 f"{'区间':>14}  {'常量':>7}  {'偏差':>8}  判定")
    for r in rows:
        rng = f"{r['min']:.0f}–{r['max']:.0f}"
        declared = f"{r['declared']:.0f}" if r.get("declared") else "—"
        drift = f"{r['drift']:+.1%}" if r.get("drift") is not None else "—"
        if not r["enough"]:
            verdict = f"样本不足（需 ≥{min_samples}）"
        elif r.get("stale"):
            verdict = "⚠️ 标定过期（偏差超容差）"
        else:
            verdict = "OK"
        lines.append(
            f"  {r['style']:<14}{r['n']:>4}  {r['median']:>8.1f}  {r['mean']:>8.1f}  "
            f"{rng:>14}  {declared:>7}  {drift:>8}  {verdict}"
        )

    stale = [r for r in rows if r.get("stale")]
    lines.append("")
    if stale:
        lines.append("  结论：有档位与常量不符，需要人工核对后再改常量（本脚本不自动改）：")
        for r in stale:
            lines.append(
                f"    · {r['style']}：实测中位数 {r['median']:.0f} 字符/页，"
                f"常量 {r['declared']:.0f}，偏差 {r['drift']:+.1%}"
            )
        lines.append(
            "    ⚠️ **但先别急着改常量**：见上面「一、按规模的表观密度」——"
            "小文档的字符/页天然低，与常量（大文档标定）不可直接比。"
            "真正该看的是「二」的边际密度 k；只有 k 显著偏离常量，才说明版式变了。"
        )
    else:
        lines.append("  结论：各档实测与常量一致（或样本仍不足），暂无需调整。")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="页数–字数标定累积表（P4-4）")
    ap.add_argument("--samples", default=str(SAMPLES_PATH), help="样本库 JSON 路径")
    ap.add_argument("--min-samples", type=int, default=MIN_SAMPLES, help="可查表最少样本数")
    ap.add_argument("--tolerance", type=float, default=TOLERANCE, help="判过期的相对偏差")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args(argv)

    samples = _load(Path(args.samples))
    rows = build_table(samples, args.min_samples)
    model = fit_model(samples)
    buckets = by_size_bucket(samples)
    if args.json:
        print(json.dumps({"rows": rows, "model": model, "buckets": buckets,
                          "min_samples": args.min_samples,
                          "tolerance": args.tolerance}, ensure_ascii=False, indent=2))
    else:
        print(render(rows, args.min_samples, args.tolerance, model, buckets))
    return 1 if any(r.get("stale") for r in rows) else 0


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
