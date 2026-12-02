# -*- coding: utf-8 -*-
"""章节编排：评分映射大纲门禁 → 章节任务包 → 每章独立答案文件 → 确定性合并。

为什么需要这一层
----------------
零配置模式此前把全篇答案写在**同一个** ``answers.jsonl``：多个 Agent 并发写同一个
文件会互相截断/覆盖（后写者赢），而且「哪一章没写」只能靠事后统计细分项数量猜。
本模块把写作粒度提升到**章**，并落到「一章一文件」：

    answers/<chapter_id>.json      ← 每个子 Agent 只写自己的文件（零冲突）
    merged.json                    ← 主 Agent 只读章节文件、确定性合并（不写章节文件）

四条硬约束（与本模块的对应实现）
--------------------------------
1. **禁止共写**：``task_file_path`` 一章一路径；合并只读章节文件，产物另存 ``merged.json``。
2. **确定性**：章节按 ``chapter_id`` 排序、JSON ``sort_keys=True``、内容里不写时间戳，
   同一输入重复合并**逐字节相同**（``replay_check`` 用 sha256 校验）。
3. **缺章可重试**：合并时比对「任务包 chapter_id 集合」与「已产出文件集合」，
   缺的进 ``retry`` 并给出 ``coverage``。
4. **零冲突 + 幂等**：不同 chapter_id 写不同文件；同一 chapter_id 重复
   ``write_answer`` 是**原子覆盖**（先写 ``.tmp`` 再 ``os.replace``），不会追加出两份。

与既有模块的关系：本模块**只读**复用 ``scripts/outline_gates.load_outline`` 的大纲
归一化口径（与大纲关卡同一把尺子），不修改 pipeline 任何既有模块，也不改
``pipeline/entry.py`` / ``registry.py``。接入方式见 ``scripts/agent_write.py`` 的
``chapter_plan`` / ``write_chapter_answer`` / ``merge_chapter_answers``。
"""
from __future__ import annotations

import hashlib
import json
import os
import re
from pathlib import Path
from typing import Any, Dict, List, Sequence, Tuple

__all__ = [
    "SCHEMA",
    "ANSWERS_DIRNAME",
    "MERGED_FILENAME",
    "SHORT_RATIO",
    "FAILURE_KINDS",
    "build_chapter_tasks",
    "build_chapter_brief",
    "outline_gate",
    "verify_score_mapping",
    "task_file_path",
    "write_answer",
    "read_answers",
    "scan_answers",
    "merge_answers",
    "coverage",
    "replay_check",
    "quality_report",
    "chapter_id_of",
]

SCHEMA = "chapter-answers/1"
ANSWERS_DIRNAME = "answers"
MERGED_FILENAME = "merged.json"

# 篇幅硬线：实际字数 < target_chars × SHORT_RATIO 即判 short（不足额交稿）。
SHORT_RATIO = 0.8
# 质检失败类型（固定顺序，保证 failures 输出确定）。
FAILURE_KINDS = ("duplicate", "bad_file", "missing", "short", "unmapped")

_SLUG_RE = re.compile(r"[^0-9A-Za-z\u4e00-\u9fff]+")
_CHAPTER_ID_RE = re.compile(r"^[A-Za-z0-9_\u4e00-\u9fff]+$")
_HEADING_NOISE = ("第", "章", "节")

# 页容量：**口径唯一来源 = constants**（`CHARS_PER_PAGE` 的 SSOT 守护测试
# `tests/test_t2_page_calibration.py` 会全仓扫描，凡出现
# `X_PER_PAGE = <数字字面量>` 一律判违规 —— 2026-10-27 实测踩到，故不留兜底常量）。
def _chars_per_page() -> float:
    """暗标 19 磅档的每页字符容量。

    `constants` 是本项目的必装模块（与 `parser.py` 同级的根模块，打包时随包分发），
    不存在"导入失败"的部署形态，因此**不做 try/except 兜底**：
    兜底值必然是一个违反 SSOT 的硬编码数字，比直接报错更危险。
    """
    from constants import chars_per_page  # noqa: PLC0415

    return float(chars_per_page("dark_19pt"))


# ────────────────────────────────────────────────────────────────
# ctx 读取（兼容 StageContext / dict / 任意带属性的 req）
# ────────────────────────────────────────────────────────────────
def _lookup(ctx: Any, *keys: str, default: Any = None) -> Any:
    """按 keys 顺序从 ctx（store / data / req / dict）取第一个非空值。"""
    if ctx is None:
        return default
    for key in keys:
        if isinstance(ctx, dict):
            val = ctx.get(key)
            if val is not None and val != "":
                return val
            continue
        getter = getattr(ctx, "get", None)
        if callable(getter):
            try:
                val = getter(key)
            except Exception:  # noqa: BLE001
                val = None
            if val is not None and val != "":
                return val
        data = getattr(ctx, "data", None)
        if isinstance(data, dict) and data.get(key) not in (None, ""):
            return data[key]
        req = getattr(ctx, "req", None)
        if req is not None:
            val = getattr(req, key, None)
            if val is not None and val != "":
                return val
    return default


def _score_items(ctx: Any) -> List[dict]:
    """评分项列表（``score_items`` 或 ``parse_result.score_items``）。"""
    items = _lookup(ctx, "score_items")
    if not items:
        pr = _lookup(ctx, "parse_result", "parsed")
        if isinstance(pr, dict):
            items = pr.get("score_items") or []
    out: List[dict] = []
    for it in items or []:
        if not isinstance(it, dict):
            continue
        name = str(it.get("name") or it.get("title") or "").strip()
        if not name:
            continue
        try:
            score = float(it.get("score") or 0.0)
        except (TypeError, ValueError):
            score = 0.0
        out.append({"name": name, "score": score})
    return out


def _outline_chapters(ctx: Any) -> List[dict]:
    """大纲章节列表（复用 outline_gates 的归一化：pages / words / declared）。

    返回 ``[{'title','pages','words','declared'}]``；无大纲时返回空列表，
    由调用方退化为「评分项即章节」。
    """
    raw = _lookup(ctx, "outline", "chapter_plan", "plan", "outline_path")
    if raw is None:
        return []
    if not isinstance(raw, (dict, list, tuple)):
        # 路径（md/docx/json）→ 交给同一把尺子解析
        try:
            from scripts.outline_gates import load_outline  # noqa: PLC0415

            raw = load_outline(raw)
        except Exception:  # noqa: BLE001
            return []
    chapters: List[dict] = []
    if isinstance(raw, (list, tuple)):
        seq = list(raw)
    else:
        seq = list(raw.get("chapters") or [])
    for c in seq:
        if not isinstance(c, dict):
            continue
        title = str(c.get("title") or c.get("name") or c.get("chapter") or "").strip()
        if not title:
            continue
        pages = c.get("pages", c.get("target_pages"))
        words = c.get("words", c.get("target_words"))
        declared = c.get("declared") or c.get("score_items") or []
        names: List[str] = []
        for d in declared or []:
            nm = d.get("name") if isinstance(d, dict) else d
            if nm:
                names.append(str(nm).strip())
        chapters.append({
            "title": title,
            "pages": float(pages) if isinstance(pages, (int, float)) and pages else None,
            "words": float(words) if isinstance(words, (int, float)) and words else None,
            "declared": names,
        })
    return chapters


# ────────────────────────────────────────────────────────────────
# chapter_id：稳定 slug（同输入 → 同 id；章节序号保证唯一）
# ────────────────────────────────────────────────────────────────
def chapter_id_of(index: int, title: str) -> str:
    """``(序号, 标题)`` → ``c01_施工部署``。序号从 1 起，标题仅保留汉字/字母/数字。"""
    slug = _SLUG_RE.sub("", title or "")[:20].strip("_")
    if not slug:
        slug = "chapter"
    return f"c{index:02d}_{slug}"


def _bigrams(text: str) -> set:
    s = re.sub(r"[^\u4e00-\u9fff0-9A-Za-z]", "", text or "")
    return {s[i:i + 2] for i in range(len(s) - 1)} or ({s} if s else set())


def _match_items(title: str, declared: Sequence[str],
                 items: Sequence[dict]) -> List[dict]:
    """把评分项映射到章节：显式声明优先，其次双向子串，最后 bigram Jaccard≥0.30。

    只做确定性的集合判断，不引入随机/排序抖动；结果保持评分项原始顺序。
    """
    declared_set = {d.strip() for d in declared if d and d.strip()}
    picked: List[dict] = []
    tb = _bigrams(title)
    for it in items:
        name = it["name"]
        hit = False
        if declared_set:
            if name in declared_set:
                hit = True
            else:
                hit = any(name in d or (len(d) >= 4 and d in name) for d in declared_set)
        if not hit:
            if name and (name in title or (len(title) >= 4 and title in name)):
                hit = True
        if not hit and tb:
            ib = _bigrams(name)
            if ib and len(tb & ib) / len(tb | ib) >= 0.30:
                hit = True
        if hit:
            picked.append(dict(it))
    return picked


def _requirements(title: str, score_items: Sequence[dict], target_chars: int) -> List[str]:
    reqs: List[str] = []
    if score_items:
        reqs.append("承接评分项：" + "、".join(
            f"{it['name']}（{it['score']:g} 分）" for it in score_items))
    else:
        reqs.append(f"承接评分项：（无显式映射）本章《{title}》须落实招标文件中与本章相关的技术要求")
    reqs.append(f"本章目标篇幅 ≈{target_chars} 字，可分 6–12 段，禁止为凑字重复。")
    reqs.append("术语：必须复用招标文件用词，不得替换为同义词；语序可按中文习惯调整。")
    reqs.append("禁写评标口径（分值/得分/评分标准/不得分）与占位符（示例/TODO/XXXX）。")
    return reqs


def _normalize_task(index: int, raw: dict) -> dict:
    """把外部传入/落盘再读回的任务包补齐成统一形状（不改 chapter_id）。"""
    title = str(raw.get("title") or "").strip() or f"第{index}章"
    cid = str(raw.get("chapter_id") or "").strip() or chapter_id_of(index, title)
    items: List[dict] = []
    for it in raw.get("score_items") or []:
        if isinstance(it, dict) and (it.get("name") or it.get("title")):
            items.append({
                "name": str(it.get("name") or it.get("title")).strip(),
                "score": float(it.get("score") or 0.0),
            })
    try:
        target_chars = int(raw.get("target_chars") or 0)
    except (TypeError, ValueError):
        target_chars = 0
    if target_chars <= 0:
        target_chars = int(round((raw.get("target_pages") or 12) * _chars_per_page()))
    reqs = [str(r) for r in (raw.get("requirements") or [])] or _requirements(title, items, target_chars)
    return {
        "chapter_id": cid,
        "title": title,
        "score_items": items,
        "target_chars": target_chars,
        "target_pages": raw.get("target_pages"),
        "requirements": reqs,
    }


def build_chapter_tasks(ctx: Any) -> List[dict]:
    """从大纲（优先）/ 评分映射（退化）生成章节任务包。

    若 ctx 里已带 ``chapter_tasks`` / ``tasks``（主 Agent 从 ``chapters.json`` 读回），
    则原样归一化后返回 —— 保证「派发时用的任务包」与「合并时用的任务包」是同一份。

    每个任务包字段：
        chapter_id   稳定 slug，如 ``c01_施工部署``（文件/排序的唯一键）
        title        章节标题
        score_items  映射到的评分项 ``[{'name','score'}]``
        target_chars 目标字数（有页预算按页×页容，有字预算按字预算）
        target_pages 目标页数（可能为 None）
        requirements 写作硬性要求（列表，确定性的纯文本）
    """
    prebuilt = _lookup(ctx, "chapter_tasks", "tasks")
    if isinstance(prebuilt, (list, tuple)) and prebuilt:
        return [_normalize_task(i, t) for i, t in enumerate(prebuilt, start=1)
                if isinstance(t, dict)]

    items = _score_items(ctx)
    chapters = _outline_chapters(ctx)
    cpp = _chars_per_page()
    total_pages = _lookup(ctx, "target_pages")
    try:
        total_pages = int(total_pages) if total_pages else 0
    except (TypeError, ValueError):
        total_pages = 0

    tasks: List[dict] = []

    if chapters:
        n = len(chapters)
        fallback_pages = (total_pages / n) if total_pages else 0.0
        for idx, ch in enumerate(chapters, start=1):
            pages = ch["pages"] or (fallback_pages or None)
            if ch["words"]:
                target_chars = int(round(ch["words"]))
            elif pages:
                target_chars = int(round(float(pages) * cpp))
            else:
                target_chars = int(round(12 * cpp))  # 无任何预算 → 12 页的保守默认
            mapped = _match_items(ch["title"], ch["declared"], items)
            tasks.append({
                "chapter_id": chapter_id_of(idx, ch["title"]),
                "title": ch["title"],
                "score_items": mapped,
                "target_chars": target_chars,
                "target_pages": round(float(pages), 2) if pages else None,
                "requirements": _requirements(ch["title"], mapped, target_chars),
            })
        return tasks

    # 退化路径：无大纲 → 一个评分项即一章（仍保持稳定 id 与排序）
    if not items:
        return []
    pages_total = total_pages or 150
    total_score = sum(it["score"] for it in items) or float(len(items))
    for idx, it in enumerate(items, start=1):
        share = (it["score"] / total_score) if total_score else 1.0 / len(items)
        pages = max(6.0, round(pages_total * share, 2))
        target_chars = int(round(pages * cpp))
        tasks.append({
            "chapter_id": chapter_id_of(idx, it["name"]),
            "title": it["name"],
            "score_items": [dict(it)],
            "target_chars": target_chars,
            "target_pages": pages,
            "requirements": _requirements(it["name"], [dict(it)], target_chars),
        })
    return tasks


# 单章 Brief 的「禁写」清单：与 `_requirements()` 同一口径的硬约束，逐条给子 Agent 看。
FORBIDDEN_ITEMS: Tuple[str, ...] = (
    "投标报价、单价、合价、费率、下浮率等任何商务金额（技术标不得出现）",
    "评标口径用语：分值／得分／评分标准／评审办法／不得分／扣分",
    "占位符与待办：示例／样例／TODO／待补充／待核实／XXXX／（此处省略）",
    "其它章节的专属内容（本章只写本章，跨章内容由主 Agent 合稿时统一）",
    "编造的资质名称、类似业绩、人员姓名、证书编号、设备型号",
)


def _must_cover(title: str, items: Sequence[dict]) -> List[str]:
    """本章必须覆盖的要点关键字（确定性：评分项词条 → 再落到标题）。"""
    out: List[str] = []
    for it in items:
        for part in re.split(r"[、，,／/；;与及和]", it["name"]):
            p = part.strip()
            if p and p not in out:
                out.append(p)
    # 标题本身也是要点（合稿/查重时按标题核对章节归属）
    if title and title not in out:
        out.insert(0, title)
    return out


def build_chapter_brief(task: dict) -> Dict[str, Any]:
    """单章任务书（Brief）：一个子 Agent 只读这一份，只写这一个 chapter_id。

    字段：
        chapter_id   稳定 slug（与任务包/答案文件同名）
        title        章节标题
        score_items  本章承接的评分项 ``[{'name','score'}]``（合稿后按此复核映射）
        target_chars 目标字数（质检按 ×``SHORT_RATIO`` 判 short）
        must_cover   必须覆盖的要点关键字（评分项词条 + 章节标题）
        forbidden    禁写清单（商务金额/评标口径/占位符/跨章内容/编造事实）
        requirements 写作硬性要求（继承任务包）
        target_pages 目标页数（可能为 None）
    """
    task = _normalize_task(1, task or {})
    return {
        "chapter_id": task["chapter_id"],
        "title": task["title"],
        "score_items": [dict(it) for it in task["score_items"]],
        "target_chars": int(task["target_chars"]),
        "must_cover": _must_cover(task["title"], task["score_items"]),
        "forbidden": list(FORBIDDEN_ITEMS),
        "requirements": list(task["requirements"]),
        "target_pages": task["target_pages"],
    }


def outline_gate(ctx: Any) -> Dict[str, Any]:
    """评分映射大纲门禁：有评分项没被任何章节承接 = 漏项（NO-GO）。

    仅在有**显式大纲**时判 NO-GO；退化路径（评分项即章节）天然全覆盖。
    """
    tasks = build_chapter_tasks(ctx)
    mapped = {it["name"] for t in tasks for it in t["score_items"]}
    all_items = [it["name"] for it in _score_items(ctx)]
    unmapped = [n for n in all_items if n not in mapped]
    has_outline = bool(_outline_chapters(ctx))
    verdict = "NO-GO" if (has_outline and unmapped) else "GO"
    orphan = [t["chapter_id"] for t in tasks if not t["score_items"]]
    return {
        "verdict": verdict,
        "n_chapters": len(tasks),
        "n_score_items": len(all_items),
        "unmapped_items": unmapped,
        "orphan_chapters": orphan,
        "task_ids": [t["chapter_id"] for t in tasks],
    }


def verify_score_mapping(ctx: Any, tasks: Sequence[dict] | None = None,
                         answers: Dict[str, dict] | None = None) -> Dict[str, Any]:
    """100% 评分映射复核：**每个评分项都必须被至少一个章节承接**。

    ``answers`` 给了**非空**字典时按「已产出」口径复核（承接该评分项的章节全都没交稿
    → 仍算漏项）；不给则只看承接关系（派发前的静态门禁口径）。
    无评分项时无从漏项，直接 ``ok=True``、``coverage=1.0``。

    Returns:
        dict: ``{ok, coverage, unmapped, mapped, n_score_items, n_mapped}``
        —— ``unmapped`` 非空即 ``ok=False``。
    """
    task_list = ([_normalize_task(i, t) for i, t in enumerate(tasks, start=1)]
                 if tasks else build_chapter_tasks(ctx))
    items = [it["name"] for it in _score_items(ctx)]
    if not items:
        return {"ok": True, "coverage": 1.0, "unmapped": [], "mapped": [],
                "n_score_items": 0, "n_mapped": 0}

    use = list(task_list)
    if answers:
        produced = {cid for cid, a in answers.items()
                    if cid != "_bad" and (a or {}).get("paragraphs")}
        use = [t for t in use if t["chapter_id"] in produced]

    mapped: List[str] = []
    for t in use:
        for it in t.get("score_items") or []:
            name = str(it.get("name") or "").strip()
            if name and name not in mapped:
                mapped.append(name)
    unmapped = [n for n in items if n not in mapped]
    n_mapped = len(items) - len(unmapped)
    return {
        "ok": not unmapped,
        "coverage": round(n_mapped / float(len(items)), 6),
        "unmapped": unmapped,
        "mapped": mapped,
        "n_score_items": len(items),
        "n_mapped": n_mapped,
    }


# ────────────────────────────────────────────────────────────────
# 章节答案文件：一章一路径、原子写、幂等覆盖
# ────────────────────────────────────────────────────────────────
def _answers_dir(work_dir: Any) -> Path:
    return Path(work_dir) / ANSWERS_DIRNAME


def task_file_path(work_dir: Any, chapter_id: str) -> Path:
    """章节答案文件路径：``<work_dir>/answers/<chapter_id>.json``。"""
    cid = str(chapter_id or "").strip()
    if not cid or not _CHAPTER_ID_RE.match(cid):
        raise ValueError(f"非法 chapter_id：{chapter_id!r}（只允许汉字/字母/数字/下划线）")
    return _answers_dir(work_dir) / f"{cid}.json"


def _dump_json(path: Path, payload: Any) -> None:
    """确定性 JSON 落盘：sort_keys、无时间戳、UTF-8、末尾换行。"""
    text = json.dumps(payload, ensure_ascii=False, sort_keys=True, indent=2) + "\n"
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(text, encoding="utf-8")
    os.replace(tmp, path)  # 原子替换 → 幂等覆盖，绝不追加


def _clean_paragraphs(value: Any) -> List[str]:
    out: List[str] = []
    for p in value or []:
        s = str(p).strip()
        if s:
            out.append(s)
    return out


def write_answer(work_dir: Any, chapter_id: str, payload: Any) -> str:
    """写一章答案（原子、幂等覆盖），返回文件路径。

    ``payload`` 可为：
      - dict：``{"paragraphs": [...]}``（可选 ``title`` / ``score_items`` / ``notes``）
      - list/tuple/str：直接当作正文段落

    同一 chapter_id 重复调用 = 覆盖（不是追加）；不同 chapter_id 写不同文件，零冲突。
    """
    path = task_file_path(work_dir, chapter_id)
    if isinstance(payload, dict):
        paras = _clean_paragraphs(payload.get("paragraphs") or payload.get("content"))
        body: Dict[str, Any] = {"chapter_id": str(chapter_id), "paragraphs": paras}
        if payload.get("title"):
            body["title"] = str(payload["title"])
        if payload.get("score_items"):
            body["score_items"] = payload["score_items"]
        if payload.get("notes"):
            body["notes"] = str(payload["notes"])
        if not paras:
            raise ValueError(f"{chapter_id}：paragraphs 为空，拒绝写入空章（会把缺章伪装成已产出）")
    else:
        paras = _clean_paragraphs([payload] if isinstance(payload, str) else payload)
        if not paras:
            raise ValueError(f"{chapter_id}：段落为空，拒绝写入")
        body = {"chapter_id": str(chapter_id), "paragraphs": paras}
    _dump_json(path, body)
    return str(path)


_COPY_SUFFIX_RE = re.compile(r"(?:\s*[\(（]\d+[\)）]|[-_\s]*(?:副本|拷贝|copy|bak|old))+$", re.I)


def _base_stem(stem: str) -> str:
    """归一化「副本/括号序号/后缀」形态的文件名主干（用于查同一章多份）。"""
    s = stem
    while True:
        new = _COPY_SUFFIX_RE.sub("", s)
        if new == s:
            return s
        s = new


def scan_answers(work_dir: Any) -> Dict[str, Any]:
    """扫描 ``answers/``（只读）：逐文件判结构，产出可用答案 + 坏文件 + 同章多份。

    这是质检与合稿的**同一把尺子**：坏文件的判定（结构不符）只在这里写一次，
    ``read_answers`` / ``merge_answers`` / ``quality_report`` 全部复用，避免
    「合稿认为有、质检认为坏」的双标。

    Returns:
        answers     ``{chapter_id: {'chapter_id','paragraphs','notes','file'}}``
                    —— 同一 chapter_id 多份时取文件名排序后**第一份**
        duplicates  ``[{'chapter_id', 'files'}]`` 同一章出现多份（硬失败）
        bad         ``[{'file', 'reason'}]`` 坏文件（硬失败）
        n_files     扫描到的 ``*.json`` 文件数
    """
    d = _answers_dir(work_dir)
    answers: Dict[str, dict] = {}
    files_by_cid: Dict[str, List[str]] = {}
    bad: List[dict] = []
    n_files = 0
    if d.is_dir():
        for p in sorted(d.glob("*.json"), key=lambda x: x.name):
            n_files += 1
            stem = p.stem
            if not _CHAPTER_ID_RE.match(stem):
                bad.append({"file": p.name, "reason": "文件名不是合法 chapter_id"})
                continue
            try:
                obj = json.loads(p.read_text(encoding="utf-8"))
            except Exception as exc:  # noqa: BLE001 — 坏文件不阻断，交给硬判定暴露
                bad.append({"file": p.name, "reason": f"JSON 解析失败（{type(exc).__name__}）"})
                continue
            if not isinstance(obj, dict):
                bad.append({"file": p.name, "reason": "结构不符：顶层不是 JSON 对象"})
                continue
            inner = str(obj.get("chapter_id") or "").strip()
            raw_paras = obj.get("paragraphs")
            if raw_paras is None:
                raw_paras = obj.get("content")
            if raw_paras is None:
                raw_paras = []
            if not isinstance(raw_paras, (list, tuple)):
                bad.append({"file": p.name, "reason": "结构不符：paragraphs 不是数组"})
                continue
            paras = _clean_paragraphs(raw_paras)
            if not paras:
                bad.append({"file": p.name, "reason": "结构不符：paragraphs 为空"})
                continue
            if inner and inner != stem and _CHAPTER_ID_RE.match(inner):
                # 文件名与内部 chapter_id 不一致 = 同一章的第二份（副本命名）→ 查重
                files_by_cid.setdefault(inner, []).append(p.name)
                continue
            files_by_cid.setdefault(_base_stem(stem), []).append(p.name)
            answers.setdefault(stem, {
                "chapter_id": stem,
                "paragraphs": paras,
                "notes": obj.get("notes"),
                "file": p.name,
            })

    duplicates = [
        {"chapter_id": cid, "files": sorted(set(names))}
        for cid, names in sorted(files_by_cid.items())
        if len(set(names)) > 1
    ]
    return {"answers": answers, "duplicates": duplicates, "bad": bad, "n_files": n_files}


def read_answers(work_dir: Any) -> Dict[str, dict]:
    """读回全部章节答案（按 chapter_id 升序），坏文件名显式记入 ``_bad``。"""
    scan = scan_answers(work_dir)
    out: Dict[str, dict] = dict(scan["answers"])
    if scan["bad"]:
        out["_bad"] = {"paragraphs": [],
                       "files": [b["file"] for b in scan["bad"]],
                       "reasons": {b["file"]: b["reason"] for b in scan["bad"]}}
    return out


# ────────────────────────────────────────────────────────────────
# 确定性合并
# ────────────────────────────────────────────────────────────────
def _merge_payload(tasks: Sequence[dict], produced: Dict[str, dict]) -> Tuple[dict, List[str], List[str]]:
    order = sorted(t["chapter_id"] for t in tasks)
    by_id = {t["chapter_id"]: t for t in tasks}
    chapters: Dict[str, dict] = {}
    for cid in order:
        if cid not in produced:
            continue
        t = by_id[cid]
        chapters[cid] = {
            "chapter_id": cid,
            "title": t["title"],
            "score_items": [dict(it) for it in t["score_items"]],
            "paragraphs": list(produced[cid]["paragraphs"]),
        }
    missing = [cid for cid in order if cid not in chapters]
    extra = sorted(cid for cid in produced if cid != "_bad" and cid not in by_id)
    payload = {
        "schema": SCHEMA,
        "order": order,
        "chapters": chapters,
        "n_chapters": len(chapters),
        "n_expected": len(order),
    }
    return payload, missing, extra


def _coverage_of(n_produced: int, n_total: int) -> float:
    if n_total <= 0:
        return 1.0
    return round(n_produced / float(n_total), 6)


def _chapter_stats(tasks: Sequence[dict], produced: Dict[str, dict]) -> Dict[str, dict]:
    """各章字数与目标字数的比例（只读、确定性）。"""
    by_id = {t["chapter_id"]: t for t in tasks}
    stats: Dict[str, dict] = {}
    for cid in sorted(by_id):
        if cid not in produced:
            continue
        paras = produced[cid]["paragraphs"]
        chars = sum(len(p) for p in paras)
        target = int(by_id[cid]["target_chars"] or 0)
        stats[cid] = {
            "chars": chars,
            "target_chars": target,
            "fill_ratio": round(chars / float(target), 3) if target else None,
        }
    return stats


def _evaluate(ctx: Any, tasks: Sequence[dict], scan: Dict[str, Any],
              short_ratio: float = SHORT_RATIO) -> Dict[str, Any]:
    """硬判定：五类失败任一条命中 → ``ok=False``（不做「warning 也算过」）。

    失败类型（``FAILURE_KINDS`` 顺序固定，输出确定）：
        duplicate  同一 chapter_id 多份答案文件（幂等失效的兜底）
        bad_file   JSON 解析失败 / 结构不符
        missing    任务包有、答案无
        short      实际字数 < ``target_chars × short_ratio``
        unmapped   评分项未被任何章节承接
    """
    produced = scan["answers"]
    task_ids = sorted(t["chapter_id"] for t in tasks)
    failures: List[dict] = []
    by_kind: Dict[str, List[Any]] = {k: [] for k in FAILURE_KINDS}

    for dup in scan["duplicates"]:
        by_kind["duplicate"].append(dup)
        failures.append({
            "kind": "duplicate",
            "chapter_id": dup["chapter_id"],
            "detail": "同一章节存在多份答案文件：" + "、".join(dup["files"]),
        })

    for b in scan["bad"]:
        by_kind["bad_file"].append(b)
        failures.append({
            "kind": "bad_file",
            "chapter_id": _base_stem(Path(b["file"]).stem),
            "detail": f"{b['file']}：{b['reason']}",
        })

    missing = [cid for cid in task_ids if cid not in produced]
    for cid in missing:
        by_kind["missing"].append(cid)
        failures.append({"kind": "missing", "chapter_id": cid,
                         "detail": "任务包有该章，answers/ 下无对应答案文件"})

    stats = _chapter_stats(tasks, produced)
    for cid in sorted(stats):
        st = stats[cid]
        if st["target_chars"] <= 0:
            continue
        if st["chars"] < st["target_chars"] * short_ratio:
            by_kind["short"].append(cid)
            failures.append({
                "kind": "short",
                "chapter_id": cid,
                "detail": f"{st['chars']} 字 < 目标 {st['target_chars']} × {short_ratio:g}"
                          f"（缺 {int(st['target_chars'] * short_ratio) - st['chars']} 字）",
            })

    mapping = verify_score_mapping(ctx, tasks, answers=None)
    for name in mapping["unmapped"]:
        by_kind["unmapped"].append(name)
        failures.append({"kind": "unmapped", "chapter_id": "",
                         "detail": f"评分项「{name}」未被任何章节承接"})

    return {
        "ok": not failures,
        "failures": failures,
        "details": {"by_kind": by_kind, "by_chapter": stats,
                    "score_mapping": mapping},
    }


def merge_answers(ctx: Any, work_dir: Any) -> Dict[str, Any]:
    """确定性合并章节答案 → ``<work_dir>/merged.json``。

    **失败语义（硬）**：五类硬失败任一命中，或 ``coverage < 1.0`` →
    ``status="FAILED"`` + ``failures[]``；调用方**必须**看 ``status``，
    不能只看 ``merged_path`` 是否存在（文件总是会写出来，供人排查）。

    Returns dict：
        merged_path  合并产物路径（无论如何都会写，便于比对缺哪章）
        status       ``"OK"`` / ``"FAILED"``（**同时写进 merged.json** 的 ``status``
                     字段，供下游 ``render`` 只凭这一份文件判定 0/3）
        ok           等价于 ``status == "OK"``
        failures     硬失败列表 ``[{'kind','chapter_id','detail'}]``
        coverage     已产出 / 任务总数（缺章时 < 1.0）
        missing      缺章的 chapter_id（升序）
        retry        需要重跑的 chapter_id（= missing，供主 Agent 派发）
        order        任务全集的 chapter_id 排序（与写入顺序无关）
        extra        不在任务包内的多余答案文件（不并入 merged，仅提示）
        digest       merged.json 字节的 sha256（replay 用）
    """
    tasks = build_chapter_tasks(ctx)
    scan = scan_answers(work_dir)
    payload, missing, extra = _merge_payload(tasks, scan["answers"])
    path = Path(work_dir) / MERGED_FILENAME
    cov = _coverage_of(payload["n_chapters"], payload["n_expected"])
    ev = _evaluate(ctx, tasks, scan)
    ok = bool(ev["ok"]) and cov >= 1.0
    # 判定必须先于落盘：`status` 是 merged.json 的**自描述字段**，下游 render 只凭这份
    # 文件就能知道合稿过没过（不必再跑一遍合并才能拿到 status）。仍然确定性：
    # status 是纯函数（无时间戳/无随机），同一输入两次写出的字节仍然相同。
    payload["status"] = "OK" if ok else "FAILED"
    _dump_json(path, payload)
    digest = hashlib.sha256(path.read_bytes()).hexdigest()
    return {
        "merged_path": str(path),
        "status": "OK" if ok else "FAILED",
        "ok": ok,
        "failures": ev["failures"],
        "coverage": cov,
        "missing": missing,
        "retry": list(missing),
        "order": payload["order"],
        "extra": extra,
        "digest": digest,
    }


def coverage(ctx: Any, work_dir: Any) -> float:
    """章节覆盖率 = 已产出章数 / 任务包章数（不落盘，缺章时 < 1.0）。"""
    tasks = build_chapter_tasks(ctx)
    produced = scan_answers(work_dir)["answers"]
    ids = {t["chapter_id"] for t in tasks}
    hit = len([cid for cid in produced if cid in ids])
    return _coverage_of(hit, len(ids))


def replay_check(ctx: Any, work_dir: Any) -> bool:
    """连续两次合并，merged.json 逐字节相同（sha256 相等）才算 replay 通过。"""
    first = merge_answers(ctx, work_dir)
    second = merge_answers(ctx, work_dir)
    return (
        first["digest"] == second["digest"]
        and first["order"] == second["order"]
        and first["missing"] == second["missing"]
    )


# ────────────────────────────────────────────────────────────────
# 质检：硬判定（五类失败）+ 跨章查重 + 篇幅核对（确定性，只读不写）
# ────────────────────────────────────────────────────────────────
def quality_report(ctx: Any, work_dir: Any,
                   short_ratio: float = SHORT_RATIO) -> Dict[str, Any]:
    """只读质检，**硬判定**：``{ok, failures[], details{}}``。

    注意区分两个「重复」：
      - ``failures`` 里 kind=``duplicate`` = **同一 chapter_id 多份答案文件**（幂等失效）；
      - 顶层 ``duplicates`` = **跨章正文段落重复**（内容问题，交付前须改写，进 details 计数）。

    Returns:
        ok          五类硬失败全不命中才 True
        failures    ``[{'kind','chapter_id','detail'}]``（顺序 = FAILURE_KINDS）
        details     ``{'by_kind': {...}, 'by_chapter': {...}, 'score_mapping': {...}}``
        （以下为可读明细，随硬判定一并给出）n_expected/n_produced/coverage/
        n_paragraphs/n_duplicates/duplicates/over_budget/under_budget/bad_files
    """
    tasks = build_chapter_tasks(ctx)
    scan = scan_answers(work_dir)
    produced = scan["answers"]
    ev = _evaluate(ctx, tasks, scan, short_ratio=short_ratio)
    by_id = {t["chapter_id"]: t for t in tasks}
    stats = ev["details"]["by_chapter"]

    seen: Dict[str, List[str]] = {}
    n_paras = 0
    for cid in sorted(produced):
        if cid not in by_id:
            continue
        paras = produced[cid]["paragraphs"]
        n_paras += len(paras)
        for p in paras:
            key = re.sub(r"\s+", "", p)
            if len(key) < 20:  # 短句（序号/标题）不算重复
                continue
            seen.setdefault(key, [])
            if cid not in seen[key]:
                seen[key].append(cid)

    duplicates = [
        {"text": text, "chapters": sorted(cids)}
        for text, cids in sorted(seen.items())
        if len(cids) > 1
    ]
    over = sorted(cid for cid, v in stats.items()
                  if v["fill_ratio"] is not None and v["fill_ratio"] > 1.15)
    under = list(ev["details"]["by_kind"]["short"])
    return {
        "ok": ev["ok"],
        "failures": ev["failures"],
        "details": {
            "by_kind": ev["details"]["by_kind"],
            "by_chapter": stats,
            "score_mapping": ev["details"]["score_mapping"],
            "duplicates": duplicates,
            "over_budget": over,
        },
        "n_expected": len(by_id),
        "n_produced": len(stats),
        "coverage": _coverage_of(len(stats), len(by_id)),
        "n_paragraphs": n_paras,
        "n_duplicates": len(duplicates),
        "duplicates": duplicates,
        "by_chapter": stats,
        "over_budget": over,
        "under_budget": under,
        "bad_files": [b["file"] for b in scan["bad"]],
        "duplicate_chapters": [d["chapter_id"] for d in scan["duplicates"]],
        "unmapped_items": list(ev["details"]["score_mapping"]["unmapped"]),
    }
