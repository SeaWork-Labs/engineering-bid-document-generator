# -*- coding: utf-8 -*-
r"""存量标书复用（P2-9 / M-5）：从成果库指纹 + 历史 docx 里捞"可复用的章节"。

## 为什么要有这个脚本

每个项目 60% 的章节在历史标书里已经写过一遍（质量体系、安全文明、机构配置……）。
从零写既慢又容易漏小节；直接复制又会被形式评审判"套模板"。
本脚本只做**第二章的第一半**：把"哪一章、在哪份历史标书里、有多像、能不能用"列清楚，
并把正文抽成带**改写清单**的 md。改写是人的事，脚本不替人写。

## CLI

    python scripts/reuse_from_archive.py --library <成果库根> --chapter "质量保证体系"
    python scripts/reuse_from_archive.py --library <成果库根> --chapter "质量保证体系" --top 8 --json
    python scripts/reuse_from_archive.py --library <成果库根> --export <输出目录>          # 批量导出高频章
    python scripts/reuse_from_archive.py --library <成果库根> --chapter "..." --export <输出目录>
    python scripts/reuse_from_archive.py --library <成果库根>                              # 库概览

`--export` 不给 `--chapter` 时进入**批量模式**：挑出在 ≥2 个历史项目里都出现过的章节标题
（复现率高 = 这类章节确实通用），每个标题导出最相似的一份正文。

## 只读铁律

- `_fingerprints.json` 与历史 docx **只读**，本脚本不写成果库内任何文件；
- `--export` 落在成果库内部时直接拒绝（rc=2），防止把导出物混进归档目录；
- 指纹库由 `scripts/archive_bid.py` 维护，本脚本只 import 它的读接口，不改它。

## 退出码

    0  成功
    1  无匹配 / 指纹库为空 / 全部导出失败
    2  参数或路径错误（库不存在、导出目录落在库内）

## 复用 ≠ 照抄

导出的每个 md 都带改写清单头部，导出目录另生成 `_复用守则.md`。
改完要跑同批交付的 `scripts/cross_project_dedup.py` 复核相似度是否真的降下来了。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
from difflib import SequenceMatcher
from pathlib import Path

_HERE = Path(__file__).resolve().parent
if str(_HERE) not in sys.path:
    sys.path.insert(0, str(_HERE))

from archive_bid import (  # noqa: E402 - 只读复用归档侧的指纹接口
    extract_fingerprint,
    load_fingerprints,
)

GUARD_NAME = "_复用守则.md"
MIN_SCORE_DEFAULT = 0.55
BATCH_MIN_PROJECTS = 2

# 改写清单头部：格式由 P2-9 的需求固定，不允许"简化"——少一条就少一道拦截。
HEADER_TEMPLATE = """<!-- ⚠️ 复用来源：{project} {date} {chapter} ｜ 相似度 {score:.2f}
     使用前必须逐项替换：
     - [ ] 项目名称、业主、地点
     - [ ] 面积/工期/层数等工程参数
     - [ ] 项目专属做法（工艺、材料品牌、特殊要求）
     - [ ] 与本次招标评分项对不上的小节（删掉，不要硬凑）
-->"""

GUARD_TEXT = """# 复用守则（导出目录自带，请先读完再动笔）

本目录下的 `.md` 全部由 `scripts/reuse_from_archive.py` 从历史标书**只读导出**，
原 docx 未被修改。文件头部的 `<!-- 复用来源 … -->` 是证据链，**不要删**——
删了就说不清这段文字从哪来，评审质疑"套模板"时无法自证。

## 一、为什么必须改写

评委识别"套模板"的标准很具体，不是感觉：

1. **专有信息穿帮**：上一份标的项目名、业主、地点、楼层数还留在正文里，
   这是最直接的废标级失误，几乎每年都有人栽。
2. **参数对不上**：面积、工期、层数与本次招标文件不一致，评委一对算术就能判定"未针对本项目编制"。
3. **做法与工程无关**：拿住宅的铝模工艺写医院改造，或拿新建项目的基坑方案写既有建筑加固，
   属于"技术方案不响应"，扣的是技术分的大项。
4. **跨项目雷同**：同一评委库里出现两份高度相似的标书时，可能被认定为
   **未实质响应招标文件**（部分地方还触发串标/围标嫌疑核查）。
   形式评审阶段一旦坐实，前面的技术分全部作废。

一句话：**复用骨架是本事，复用句子是风险。**

## 二、怎么改写（至少替换三类信息 + 重排小节）

1. **替换专有信息**：项目名称、业主单位、建设地点、监理单位、合同编号。
   全文搜索上一份标的项目名，逐个清零。
2. **替换工程参数**：建筑面积、层数、檐高、结构形式、工期天数、造价、标段划分。
   凡出现数字的地方都要回查来源，宁缺勿错。
3. **替换项目专属做法**：工艺选型、材料品牌与规格、特殊部位做法、当地规范与验收口径。
   这一段必须按本项目图纸和招标文件重写，不能只改名字。
4. **按本次评分项重排小节**：拿本次招标的评分表逐条比对，
   对不上的小节**直接删掉**，不要为了凑篇幅留着——评委按评分项找内容，找不到对应就是扣分，
   多余内容还会稀释重点。评分项里本次新增的要求，必须新写，不能靠旧文覆盖。

改写的验收标准：把两份标书并排放，**除了通用制度条款，找不到连续 3 句相同的话**。

## 三、配套检查（导出后必做）

```bash
# 1) 复核新旧文本重合率是否已降到安全线以下
python scripts/cross_project_dedup.py --docx <本次标书.docx> --library <成果库根>

# 2) 交付前统一体检
python scripts/pre_delivery_check.py --help
```

`cross_project_dedup` 给的是章节级重合率，两条线要分开看：

- **脚本红线**：`--threshold` 默认 0.75，命中即判"高度相似"，必须重写整章；
- **自我要求**：单章重合率 **< 0.35** 才算安全；0.35–0.55 继续改写做法段；
  0.55–0.75 基本等同于照抄，评委一眼能看出来。

---
生成时间由脚本运行时决定，本文件不做版本管理。每次 `--export` 会覆盖重建。
"""


# --------------------------------------------------------------------------
# 文本工具
# --------------------------------------------------------------------------

_CN_NUM = "0-9一二三四五六七八九十百"
_HEAD_NO_RE = re.compile(rf"^第[{_CN_NUM}]+[章节篇部]\s*")
_NUM_PREFIX_RE = re.compile(rf"^[（(]?[{_CN_NUM}]{{1,3}}[)）.、]\s*")
_NON_WORD_RE = re.compile(r"[^0-9a-z\u4e00-\u9fff]+")
_ILLEGAL_NAME_RE = re.compile(r'[\\/:*?"<>|\r\n\t]+')


def norm_heading(text: str) -> str:
    """标题归一化：去 NFKC/大小写/序号前缀/标点空白。只用于比对，不用于展示。"""
    s = unicodedata.normalize("NFKC", str(text or "")).strip().lower()
    s = _HEAD_NO_RE.sub("", s)
    s = _NUM_PREFIX_RE.sub("", s)
    return _NON_WORD_RE.sub("", s)


def _bigrams(s: str) -> set[str]:
    return {s[i:i + 2] for i in range(len(s) - 1)} if len(s) > 1 else {s}


def _jaccard(a: set[str], b: set[str]) -> float:
    if not a or not b:
        return 0.0
    return len(a & b) / len(a | b)


def title_score(query: str, cand: str) -> float:
    """章节标题相似度 0~1。

    三档口径（可解释、可回归）：
      - 归一化后完全相同 → 1.0
      - 一方是另一方子串（"质量保证体系" vs "质量保证体系及措施"）→ 0.82 起，按长度占比补足
      - 其余 → 0.9 × 序列相似度 + 0.1 × 字符二元组 Jaccard
    短标题不用 simhash：64bit 指纹对 6~10 个字的标题区分度不足，会误配。
    """
    q, c = norm_heading(query), norm_heading(cand)
    if not q or not c:
        return 0.0
    if q == c:
        return 1.0
    short, long_ = (q, c) if len(q) <= len(c) else (c, q)
    if short in long_:
        return round(0.82 + 0.18 * len(short) / len(long_), 4)
    return round(0.9 * SequenceMatcher(None, q, c).ratio() + 0.1 * _jaccard(_bigrams(q), _bigrams(c)), 4)


def _fmt_date(raw: str) -> str:
    s = str(raw or "").strip()
    if re.fullmatch(r"\d{8}", s):
        return f"{s[:4]}-{s[4:6]}-{s[6:]}"
    return s or "日期未知"


def _safe_name(text: str, limit: int = 40) -> str:
    s = _ILLEGAL_NAME_RE.sub("-", str(text or "").strip())
    s = re.sub(r"\s+", " ", s).strip(" .-")
    return (s[:limit] or "未命名")


def _dwidth(s: str) -> int:
    return sum(2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1 for ch in s)


def _pad(s: str, width: int) -> str:
    return s + " " * max(0, width - _dwidth(s))


# --------------------------------------------------------------------------
# docx 章节抽取（只读）
# --------------------------------------------------------------------------

def _heading_level(par) -> int:
    """与 archive_bid.extract_fingerprint 同口径：只认 Heading N / 标题 N。"""
    name = getattr(getattr(par, "style", None), "name", "") or ""
    m = re.match(r"^(?:Heading|标题)\s*(\d+)$", name.strip(), re.I)
    return int(m.group(1)) if m else 0


def _table_to_md(table) -> tuple[str, int]:
    rows: list[list[str]] = []
    for r in table.rows:
        rows.append([c.text.strip().replace("\n", " ").replace("|", "/") for c in r.cells])
    if not rows:
        return "", 0
    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]
    lines = ["| " + " | ".join(rows[0]) + " |", "| " + " | ".join(["---"] * width) + " |"]
    lines += ["| " + " | ".join(r) + " |" for r in rows[1:]]
    chars = sum(len(c) for r in rows for c in r)
    return "\n".join(lines), chars


def iter_chapters(docx_path: str | Path) -> list[dict]:
    """按一级标题切章，返回 [{"title", "text", "chars"}]。

    切分与字数口径刻意与 `archive_bid.extract_fingerprint` 一致：
    有 H1 才切，无 H1 整篇算「全文」；`chars` 只算段落（archive 的章节 chars 不含表格），
    否则"指纹说这章 800 字、抽出来 1500 字"会让人怀疑数据被换过。
    表格仍会出现在 `text` 里（导出要保留信息），只是不计入 chars。
    """
    from docx import Document  # 局部导入：查询模式不需要 docx

    doc = Document(str(docx_path))
    has_h1 = any(_heading_level(p) == 1 for p in doc.paragraphs)
    blocks = doc.iter_inner_content() if hasattr(doc, "iter_inner_content") else doc.paragraphs

    out: list[dict] = []
    title, paras, tables = "全文", [], []

    def flush() -> None:
        body = "\n".join(paras)
        text = "\n\n".join([body] + tables).strip() if tables else body.strip()
        out.append({"title": title, "text": text, "chars": len(body)})

    for blk in blocks:
        if hasattr(blk, "rows"):  # Table
            md, _ = _table_to_md(blk)
            if md:
                tables.append(md)
            continue
        text = getattr(blk, "text", "").strip()
        if not text:
            continue
        if has_h1 and _heading_level(blk) == 1:
            flush()
            title, paras, tables = text, [], []
        else:
            paras.append(text)
    flush()
    return out


# --------------------------------------------------------------------------
# 检索
# --------------------------------------------------------------------------

def _resolve_docx(library: Path, raw: str) -> Path | None:
    """指纹里存的是相对库根的 posix 路径；绝对路径（库外 docx）也兼容。"""
    if not raw:
        return None
    p = Path(raw)
    cand = p if p.is_absolute() else (library / p)
    return cand if cand.is_file() else None


def iter_entries(library: Path):
    """遍历指纹库里的全部 (项目, 章节) 条目，产出扁平记录。"""
    data = load_fingerprints(library)
    for proj in data.get("projects", []):
        docx = _resolve_docx(library, str(proj.get("docx") or ""))
        for ch in proj.get("chapters", []):
            yield {
                "project": proj.get("project") or "未命名项目",
                "date": _fmt_date(proj.get("date")),
                "version": proj.get("version") or "",
                "chapter": ch.get("title") or "",
                "chars": int(ch.get("chars") or 0),
                "shingles": len(ch.get("shingles") or []),
                "docx": docx,
            }


def advice(score: float, chars: int) -> str:
    if chars < 200:
        return "正文单薄，仅作结构参考"
    if score >= 0.85:
        return "高度可复用：替换专有信息与参数"
    if score >= 0.70:
        return "可部分复用：留框架，做法段重写"
    return "仅参考目录结构，正文勿直接用"


def search(library: Path, chapter: str, top: int, min_score: float) -> list[dict]:
    hits: list[dict] = []
    for e in iter_entries(library):
        score = title_score(chapter, e["chapter"])
        if score < min_score:
            continue
        hits.append({**e, "score": score, "advice": advice(score, e["chars"])})
    hits.sort(key=lambda h: (-h["score"], -h["chars"]))
    return hits[:top]


def chapter_catalog(library: Path) -> list[dict]:
    """按归一化标题聚合：哪些章节在多个历史项目里反复出现（批量导出的入口）。"""
    buckets: dict[str, dict] = {}
    for e in iter_entries(library):
        key = norm_heading(e["chapter"])
        if not key:
            continue
        b = buckets.setdefault(key, {"display": e["chapter"], "projects": set(), "chars": 0, "hits": []})
        b["projects"].add((e["project"], e["date"], e["version"]))
        b["chars"] = max(b["chars"], e["chars"])
        b["hits"].append(e)
    rows = [{
        "chapter": b["display"],
        "project_count": len(b["projects"]),
        "chars": b["chars"],
        "hits": b["hits"],
    } for b in buckets.values()]
    rows.sort(key=lambda r: (-r["project_count"], -r["chars"]))
    return rows


# --------------------------------------------------------------------------
# 导出
# --------------------------------------------------------------------------

def _pick_chapter(entry: dict, chapters: list[dict]) -> dict | None:
    target = max(chapters, key=lambda c: title_score(entry["chapter"], c["title"]))
    if title_score(entry["chapter"], target["title"]) < 0.5 or not target["text"]:
        return None
    return target


def _verify_note(entry: dict, target: dict) -> str:
    """指纹校验：确认导出的正文就是当初抽指纹的那一版。

    比的是**同名章节**的 chars，不是全篇 chars —— 拿全篇比章节会必然误报。
    这是复用最大的坑：库里记的是 A 版，docx 被人替换成 B 版，导出的文字与清单不符。
    """
    try:
        fp = extract_fingerprint(entry["docx"])
    except Exception:  # noqa: BLE001
        return "指纹校验：失败（按正文照导，务必人工核对版本）"
    want = norm_heading(target["title"])
    ref = next((int(c.get("chars") or 0) for c in fp.get("chapters", [])
                if norm_heading(c.get("title", "")) == want), None)
    if ref is None:
        return "指纹校验：指纹中无同名章节（按正文照导，务必人工核对版本）"
    delta = abs(ref - int(target["chars"]))
    if delta <= max(20, 0.05 * max(1, ref)):
        return "指纹校验：一致（导出正文与指纹同版本）"
    return f"指纹校验：不一致（指纹 {ref} 字 / 正文 {target['chars']} 字，docx 可能已替换，务必人工核对）"


def _render(entry: dict, target: dict, score: float, verify_note: str) -> str:
    head = HEADER_TEMPLATE.format(
        project=entry["project"], date=entry["date"], chapter=target["title"], score=score,
    )
    body = [
        head,
        "",
        f"# {target['title']}",
        "",
        f"> 来源项目：{entry['project']}（{entry['date']}"
        f"{' / ' + entry['version'] if entry.get('version') else ''}）"
        f"｜原始字数 {target['chars']}｜标题相似度 {score:.2f}",
        f"> {verify_note}",
        "",
        target["text"],
        "",
        "---",
        "*本文件由 scripts/reuse_from_archive.py 从历史成果库只读导出，原 docx 未被修改。*",
        "",
    ]
    return "\n".join(body)


def export_hits(library: Path, dest: Path, hits: list[dict], tag: str = "") -> tuple[list[str], list[str]]:
    written: list[str] = []
    skipped: list[str] = []
    dest.mkdir(parents=True, exist_ok=True)

    for i, e in enumerate(hits, 1):
        label = f"{e['project']} / {e['chapter']}"
        if not e.get("docx"):
            skipped.append(f"{label}（指纹指向的 docx 不存在）")
            continue
        try:
            chapters = iter_chapters(e["docx"])
        except Exception as exc:  # noqa: BLE001 - 单个坏文件不阻断整批导出
            skipped.append(f"{label}（docx 打开失败：{exc}）")
            continue

        target = _pick_chapter(e, chapters)
        if target is None:
            skipped.append(f"{label}（未定位到章节正文）")
            continue

        name = f"{i:02d}-{_safe_name(e['project'], 20)}-{_safe_name(tag or target['title'])}.md"
        (dest / name).write_text(
            _render(e, target, e["score"], _verify_note(e, target)), encoding="utf-8"
        )
        written.append(name)
    return written, skipped


def write_guard(dest: Path) -> Path:
    p = dest / GUARD_NAME
    p.write_text(GUARD_TEXT, encoding="utf-8")
    return p


def _inside(child: Path, parent: Path) -> bool:
    try:
        child.relative_to(parent)
        return True
    except ValueError:
        return False


# --------------------------------------------------------------------------
# 输出
# --------------------------------------------------------------------------

def print_table(hits: list[dict]) -> None:
    if not hits:
        return
    widths = (18, 30, 7, 7)
    print(_pad("历史项目", widths[0]) + _pad("章节", widths[1]) + _pad("字数", widths[2])
          + _pad("相似度", widths[3]) + "建议")
    print("-" * 100)
    for h in hits:
        print(_pad(h["project"], widths[0]) + _pad(h["chapter"], widths[1])
              + _pad(str(h["chars"]), widths[2]) + _pad(f"{h['score']:.2f}", widths[3]) + h["advice"])


def _overview(library: Path, as_json: bool = False) -> int:
    data = load_fingerprints(library)
    projects = data.get("projects", [])
    if not projects:
        print(f"[warn] 指纹库为空：{library}（先跑 scripts/archive_bid.py add/final 建库）", file=sys.stderr)
        if as_json:
            print(json.dumps({"library": str(library), "projects": 0, "recurring": []}, ensure_ascii=False))
        return 1
    total_chapters = sum(len(p.get("chapters") or []) for p in projects)
    rows = [r for r in chapter_catalog(library) if r["project_count"] >= BATCH_MIN_PROJECTS]
    if as_json:
        print(json.dumps({
            "library": str(library), "projects": len(projects), "chapters": total_chapters,
            "recurring": [{"chapter": r["chapter"], "project_count": r["project_count"],
                           "chars": r["chars"]} for r in rows[:10]],
        }, ensure_ascii=False, indent=1))
        return 0

    print(f"成果库：{library}")
    print(f"历史项目 {len(projects)} 个｜章节 {total_chapters} 个")
    if rows:
        print("\n跨项目高复现章节（≥2 个项目，可直接 --export 批量导出）：")
        for r in rows[:10]:
            print(f"  - {_pad(r['chapter'], 30)} {r['project_count']} 个项目 / 最长 {r['chars']} 字")
    return 0


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(
        prog="reuse_from_archive.py",
        description="存量标书复用：找可复用章节 + 导出带改写清单的 md（只读成果库）",
    )
    ap.add_argument("--library", required=True, help="成果库根目录（含 _fingerprints.json）")
    ap.add_argument("--chapter", help="目标章节标题（模糊匹配），如「质量保证体系」")
    ap.add_argument("--top", type=int, default=5, help="返回/导出的条数（默认 5）")
    ap.add_argument("--min-score", type=float, default=MIN_SCORE_DEFAULT,
                    help=f"标题相似度下限（默认 {MIN_SCORE_DEFAULT}）")
    ap.add_argument("--export", metavar="DIR", help="把匹配到的章节正文导出为该目录下的 md")
    ap.add_argument("--json", action="store_true", help="以 JSON 输出清单（便于下游脚本消费）")
    return ap


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    library = Path(args.library).expanduser()
    if not library.is_dir():
        print(f"[ERROR] 成果库根目录不存在：{library}", file=sys.stderr)
        return 2
    if args.top <= 0:
        print("[ERROR] --top 必须为正整数", file=sys.stderr)
        return 2

    dest = Path(args.export).expanduser() if args.export else None
    if dest is not None and _inside(dest.resolve(), library.resolve()):
        print(f"[ERROR] 导出目录不得位于成果库内：{dest}（成果库只读，导出物请放库外）", file=sys.stderr)
        return 2

    if not args.chapter and dest is None:
        return _overview(library, as_json=args.json)

    # ---- 检索 ----
    if args.chapter:
        hits = search(library, args.chapter, args.top, args.min_score)
        query = args.chapter
    else:
        # 批量模式：高频章逐个取最相似的一份
        catalog = [r for r in chapter_catalog(library) if r["project_count"] >= BATCH_MIN_PROJECTS]
        hits, query = [], None
        for row in catalog[:args.top]:
            best = max(row["hits"], key=lambda e: (e["chars"], e["project"]))
            # 批量模式的"相似度"是同标题匹配（恒 1.0），真正有意义的是跨项目复现数
            hits.append({**best, "score": 1.0,
                         "advice": f"跨 {row['project_count']} 个项目复现，优先复用但必须重写"})

    if not hits:
        msg = f"无匹配：{query}" if query else f"库里没有 ≥{BATCH_MIN_PROJECTS} 个项目共有的章节"
        print(f"[warn] {msg}（可调低 --min-score 或先归档更多项目）", file=sys.stderr)
        if args.json:
            print(json.dumps({"query": query, "count": 0, "items": []}, ensure_ascii=False, indent=1))
        return 1

    # ---- 导出 ----
    written: list[str] = []
    skipped: list[str] = []
    if dest is not None:
        dest.mkdir(parents=True, exist_ok=True)
        written, skipped = export_hits(library, dest, hits)
        if written:
            write_guard(dest)

    if args.json:
        payload = {
            "library": str(library),
            "chapter": query,
            "count": len(hits),
            "items": [{
                "project": h["project"], "date": h["date"], "version": h["version"],
                "chapter": h["chapter"], "chars": h["chars"],
                "score": round(h["score"], 4), "advice": h["advice"],
            } for h in hits],
        }
        if dest is not None:
            payload["export_dir"] = str(dest)
            payload["written"] = written
            payload["skipped"] = skipped
        print(json.dumps(payload, ensure_ascii=False, indent=1))
    else:
        print_table(hits)
        if dest is not None:
            print(f"\n已导出 {len(written)} 个章节 → {dest}")
            for w in written:
                print(f"  + {w}")
            for s in skipped:
                print(f"  - 跳过：{s}")
            if written:
                print(f"  复用守则：{dest / GUARD_NAME}（动笔前必读）")
        else:
            print("\n提示：加 --export <目录> 可把正文抽成带改写清单的 md。")

    return 0 if (dest is None or written) else 1


if __name__ == "__main__":
    sys.exit(main())
