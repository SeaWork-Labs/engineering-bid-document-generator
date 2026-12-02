# -*- coding: utf-8 -*-
r"""标书成果归档（P0-3 废稿治理）+ 跨项目查重指纹库（P2-8 前置）。

## 为什么要有这个脚本

历史事故：431 页废稿与终稿**并列**躺在交付目录 8 小时，是全项目最大的单点风险。
根因不是"忘了删"，而是**没有地方能证明"最终版唯一"**。本脚本把这条约束变成可执行的
目录结构 + 可跑的 `verify`：

    <root>/<项目名>-<YYYYMMDD>/
        01-首次生成/          过程稿
        02-二次修改/
        ...
        90-历史最终版-<日期>/  被降级的旧终稿（人工降级）
        99-最终版/             ✓ 唯一
        _old/                 废稿（本机唯一可靠的"退出交付目录"通道）

## 本机硬约束：不要指望删除

本机 `os.remove` 被劫持为"移入回收站"且 fail-closed —— 删除可能静默失败。
因此**"移动即视为退出交付目录"**：本脚本**从不删除任何文件**，只做 `move`。
已被取代的旧终稿也是搬进 `_old/`，不是 `rm`。

## 两级目录与序号规则

- 一级：`<项目名>-<YYYYMMDD>`（同名项目按日期分目录，天然按项目隔离）
- 二级：`NN-<label>`，`NN` 两位零填充；`99` **保留给最终版**，`add` 自动跳过

## CLI

    python scripts/archive_bid.py init   --project "江汉区托育中心" --root <成果库根>
    python scripts/archive_bid.py add    --project ... --src <交付目录或文件> [--stage 01] [--label 首次生成]
    python scripts/archive_bid.py final  --project ... --src <交付目录>
    python scripts/archive_bid.py list   --project ...
    python scripts/archive_bid.py verify --project ...

    --root 省略时取环境变量 BID_ARCHIVE_ROOT，再退到 <cwd>/技术标成果库
    add/final 默认 move，加 --copy 保留源（仅调试用，正式交付不得用）

## 退出码

    0  成功 / verify 通过
    1  规则冲突或前置条件不满足（最终版不唯一、移动失败、stage 99、并列 docx …）
    2  参数错误

## 供其它模块复用（P2-8 跨项目查重直接 import）

    from archive_bid import extract_fingerprint, load_fingerprints
    fp = extract_fingerprint(r"...\某标书.docx")
    fp["chapters"][0]["simhash"]    # 64bit 十六进制
    fp["chapters"][0]["shingles"]   # 归一化后 3-gram 集合

指纹落盘：`<root>/_fingerprints.json`，`add`/`final` 时自动写入；抽取失败**只告警不阻断**归档
（归档是安全动作，指纹是增值信息 —— 不能让增值信息挡住安全动作）。
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import sys
import unicodedata
import zipfile
from datetime import datetime
from pathlib import Path

SCHEMA = "bid_fingerprints/1"
FINAL_DIR = "99-最终版"
FINAL_STAGE = "99"
HISTORY_PREFIX = "90-历史最终版"
OLD_DIR = "_old"
LOG_NAME = "_archive_log.jsonl"
FP_NAME = "_fingerprints.json"
DEFAULT_ROOT_NAME = "技术标成果库"

# 单章 shingle 上限：285k 字的终稿全量存会产出数 MB JSON，查重只需要覆盖度足够高的样本。
# 超限时按 shingle 的稳定哈希排序取样 —— 同一文本每次取样结果一致（可比对、可回归）。
MAX_SHINGLES = 5000
SHINGLE_K = 3

STAGE_RE = re.compile(r"^(\d{2})-")
PROJECT_DATE_RE = re.compile(r"^(?P<name>.+)-(?P<date>\d{8})$")

# 去停用词：中文虚词 + 英文功能词。做的是**子串剔除**（无分词器），口径见 normalize_text。
STOPWORDS = (
    "以及", "及其", "对于", "关于", "根据", "按照", "通过", "进行", "予以", "我们", "我司",
    "本项目", "工程", "的", "了", "和", "与", "及", "或", "在", "对", "为", "是", "有", "将",
    "并", "等", "中", "上", "下", "由", "以", "按", "其", "该", "本", "可", "应", "需", "须",
    "the", "and", "for", "with", "that", "this", "from", "are", "was", "will", "shall", "of",
    "to", "in", "on", "by", "as", "at", "is", "be",
)


class ArchiveError(Exception):
    """归档规则冲突 / 文件操作失败。CLI 层转成 rc=1 与可读提示。"""


# --------------------------------------------------------------------------
# 基础工具
# --------------------------------------------------------------------------

def _today() -> str:
    return datetime.now().strftime("%Y%m%d")


def _now() -> str:
    return datetime.now().isoformat(timespec="seconds")


def default_root() -> Path:
    env = os.environ.get("BID_ARCHIVE_ROOT")
    return Path(env) if env else Path.cwd() / DEFAULT_ROOT_NAME


def _resolve_root(raw: str | None) -> Path:
    return Path(raw).expanduser() if raw else default_root()


def _stage_no(name: str) -> int | None:
    m = STAGE_RE.match(name)
    return int(m.group(1)) if m else None


def find_project_dir(root: Path, project: str) -> Path:
    """定位项目目录 `<项目名>-<YYYYMMDD>`；同名多日期取最新，未初始化则报错。"""
    if not root.is_dir():
        raise ArchiveError(f"成果库根目录不存在：{root}（先跑 init）")
    hits = []
    for d in root.iterdir():
        if not d.is_dir() or d.name.startswith("_"):
            continue
        m = PROJECT_DATE_RE.match(d.name)
        if m and m.group("name") == project:
            hits.append(d)
    if not hits:
        raise ArchiveError(f"项目未归档：{project}（先跑 init --project {project!r}）")
    return max(hits, key=lambda p: p.name)


def stage_dirs(pdir: Path) -> list[Path]:
    return sorted(
        (d for d in pdir.iterdir() if d.is_dir() and _stage_no(d.name) is not None),
        key=lambda d: d.name,
    )


def final_dirs(pdir: Path) -> list[Path]:
    return [d for d in stage_dirs(pdir) if d.name.startswith(FINAL_STAGE)]


def next_stage_no(pdir: Path) -> int:
    """下一个可用序号：跳过 99，也不复用已占用的号。"""
    used = {_stage_no(d.name) for d in stage_dirs(pdir)}
    n = 1
    while n in used or n == int(FINAL_STAGE):
        n += 1
    return n


def log_event(root: Path, action: str, **fields) -> None:
    """每次操作追加一条 JSONL。日志写失败不阻断主流程（归档本身更重要）。"""
    rec = {"ts": _now(), "action": action}
    rec.update({k: v for k, v in fields.items() if v is not None})
    try:
        root.mkdir(parents=True, exist_ok=True)
        with (root / LOG_NAME).open("a", encoding="utf-8") as fh:
            fh.write(json.dumps(rec, ensure_ascii=False) + "\n")
    except OSError as exc:  # noqa: BLE001 - 日志失败不允许打断归档
        print(f"[warn] 日志写入失败：{exc}", file=sys.stderr)


def _move_or_copy(src: Path, dest: Path, copy: bool) -> list[str]:
    """把 src（文件或目录内容）放进 dest。默认 move —— 本机"移动即退出交付目录"。"""
    if not src.exists():
        raise ArchiveError(f"源路径不存在：{src}")
    items = [src] if src.is_file() else sorted(p for p in src.iterdir())
    if not items:
        raise ArchiveError(f"源目录为空：{src}")
    dest.mkdir(parents=True, exist_ok=True)

    moved: list[str] = []
    for it in items:
        target = dest / it.name
        if target.exists():
            raise ArchiveError(f"目标已存在，拒绝覆盖：{target}")
        try:
            if copy:
                shutil.copy2(it, target) if it.is_file() else shutil.copytree(it, target)
            else:
                shutil.move(str(it), str(target))
        except OSError as exc:
            done = f"（已处理 {len(moved)} 项：{', '.join(moved)}）" if moved else ""
            verb = "复制" if copy else "移动"
            raise ArchiveError(
                f"{verb}失败：{it.name} → {exc}{done}。"
                f"常见原因：文件被 Word 占用 / 无写权限。已中止，源文件保留在 {src}"
            ) from exc
        moved.append(it.name)
    return moved


# --------------------------------------------------------------------------
# 指纹：归一化 → 3-gram shingle → simhash64
# --------------------------------------------------------------------------

def normalize_text(text: str) -> str:
    """NFKC → 小写 → 去掉标点/空白 → 剔除停用词。

    只保留 `[0-9a-z\\u4e00-\\u9fff]`：标点、空白、全角符号一并消失，避免"改了标点就查不出重复"。
    停用词用子串剔除（本机无分词器），高频虚词不参与指纹，避免"的/和/在"把不同文本拉近。
    """
    t = unicodedata.normalize("NFKC", text).lower()
    t = re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "", t)
    for w in STOPWORDS:
        if w in t:
            t = t.replace(w, "")
    return t


def shingle_counts(text: str, k: int = SHINGLE_K) -> dict[str, int]:
    """归一化文本的 k-gram 频次表（字符级，中文无需分词）。"""
    norm = normalize_text(text)
    if not norm:
        return {}
    if len(norm) <= k:
        return {norm: 1}
    counts: dict[str, int] = {}
    for i in range(len(norm) - k + 1):
        s = norm[i:i + k]
        counts[s] = counts.get(s, 0) + 1
    return counts


def simhash64(counts: dict[str, int]) -> str:
    """64bit simhash，十六进制 16 位。分块哈希 = blake2b(digest_size=8)，无需第三方包。"""
    if not counts:
        return "0" * 16
    votes = [0] * 64
    for token, weight in counts.items():
        h = int.from_bytes(hashlib.blake2b(token.encode("utf-8"), digest_size=8).digest(), "big")
        for bit in range(64):
            votes[bit] += weight if (h >> bit) & 1 else -weight
    value = 0
    for bit in range(64):
        if votes[bit] > 0:
            value |= 1 << bit
    return f"{value:016x}"


def _sample_shingles(counts: dict[str, int], max_shingles: int) -> list[str]:
    """超限时按稳定哈希排序取样（同文本同结果，可回归）。"""
    keys = sorted(counts, key=lambda s: hashlib.blake2b(s.encode("utf-8"), digest_size=8).digest())
    return keys[:max_shingles]


def _sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _count_pages(path: Path) -> int:
    """先读 docProps/app.xml 的 Pages（Word 真实分页）；没有再数显式分页符。"""
    try:
        with zipfile.ZipFile(path) as zf:
            if "docProps/app.xml" in zf.namelist():
                m = re.search(r"<Pages>(\d+)</Pages>", zf.read("docProps/app.xml").decode("utf-8", "ignore"))
                if m and int(m.group(1)) > 0:
                    return int(m.group(1))
            doc = zf.read("word/document.xml").decode("utf-8", "ignore")
        return 1 + len(re.findall(r'<w:br[^>]*w:type="page"', doc))
    except (OSError, zipfile.BadZipFile, KeyError):
        return 0


def _heading_level(par) -> int:
    name = getattr(getattr(par, "style", None), "name", "") or ""
    m = re.match(r"^(?:Heading|标题)\s*(\d+)$", name.strip(), re.I)
    return int(m.group(1)) if m else 0


def extract_fingerprint(
    docx_path: str | Path,
    *,
    max_shingles: int = MAX_SHINGLES,
    k: int = SHINGLE_K,
) -> dict:
    """抽取一个 docx 的章节级指纹（P2-8 跨项目查重直接 import 本函数）。

    返回：
        {"docx": <绝对路径>, "sha256": str, "chars": int, "pages": int,
         "chapters": [{"title", "chars", "simhash", "shingles", "shingles_total"}]}

    - `chars`：段落 + 表格单元格文本字数
    - 章节：一级标题（Heading 1 / 标题 1）切分；无一级标题则整篇算一章「全文」
    - `simhash`：64bit 十六进制；`shingles`：归一化后 3-gram（最多 max_shingles 条）
    """
    path = Path(docx_path)
    if not path.is_file():
        raise FileNotFoundError(f"docx 不存在：{path}")

    from docx import Document  # 局部导入：不影响 CLI 启动速度

    doc = Document(str(path))
    buckets: list[tuple[str, list[str]]] = []
    cur_title, cur_lines = "全文", []
    has_h1 = any(_heading_level(p) == 1 for p in doc.paragraphs)

    for par in doc.paragraphs:
        text = par.text.strip()
        if not text:
            continue
        if has_h1 and _heading_level(par) == 1:
            if cur_lines or buckets:
                buckets.append((cur_title, cur_lines))
            cur_title, cur_lines = text, []
        else:
            cur_lines.append(text)
    buckets.append((cur_title, cur_lines))

    chapters = []
    for title, lines in buckets:
        body = "\n".join(lines)
        counts = shingle_counts(body, k=k)
        chapters.append({
            "title": title,
            "chars": len(body),
            "simhash": simhash64(counts),
            "shingles": _sample_shingles(counts, max_shingles),
            "shingles_total": len(counts),
        })

    table_chars = sum(len(c.text.strip()) for t in doc.tables for r in t.rows for c in r.cells)
    return {
        "docx": str(path.resolve()),
        "sha256": _sha256(path),
        "chars": sum(len(p.text.strip()) for p in doc.paragraphs) + table_chars,
        "pages": _count_pages(path),
        "chapters": chapters,
    }


# --------------------------------------------------------------------------
# 指纹库读写
# --------------------------------------------------------------------------

def fingerprints_path(root: Path) -> Path:
    return Path(root) / FP_NAME


def load_fingerprints(root: str | Path) -> dict:
    """读 `_fingerprints.json`；不存在/损坏都返回空库（查重侧照常启动）。"""
    p = fingerprints_path(Path(root))
    if not p.is_file():
        return {"schema": SCHEMA, "projects": []}
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        print(f"[warn] 指纹库无法解析，按空库处理：{p}", file=sys.stderr)
        return {"schema": SCHEMA, "projects": []}
    data.setdefault("schema", SCHEMA)
    data.setdefault("projects", [])
    return data


def save_fingerprints(root: str | Path, data: dict) -> Path:
    """原子写：先写 .tmp 再 replace，避免查重侧读到半截 JSON。"""
    p = fingerprints_path(Path(root))
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, p)
    return p


def upsert_fingerprint(
    root: Path,
    project: str,
    date: str,
    version: str,
    docx_path: Path,
    *,
    max_shingles: int = MAX_SHINGLES,
) -> dict | None:
    """抽取并写入某版本指纹。失败只告警、返回 None —— 不阻断归档。"""
    try:
        fp = extract_fingerprint(docx_path, max_shingles=max_shingles)
    except Exception as exc:  # noqa: BLE001 - 指纹是增值信息，不得挡住归档
        print(f"[warn] 指纹抽取失败（归档已继续）：{docx_path} → {exc}", file=sys.stderr)
        return None

    entry = {"project": project, "date": date, "version": version}
    try:
        rel = docx_path.resolve().relative_to(root.resolve())
        entry["docx"] = rel.as_posix()
    except ValueError:
        entry["docx"] = str(docx_path.resolve())
    entry.update({k: fp[k] for k in ("sha256", "chars", "pages", "chapters")})

    data = load_fingerprints(root)
    data["projects"] = [
        p for p in data["projects"]
        if not (p.get("project") == project and p.get("date") == date and p.get("version") == version)
    ]
    data["projects"].append(entry)
    save_fingerprints(root, data)
    return entry


def _pick_docx(dest: Path) -> Path | None:
    """归档目录里的主 docx：优先取字数最大的（废稿/过程稿不会被误当终稿抽指纹）。"""
    cands = sorted(dest.glob("*.docx"), key=lambda p: p.stat().st_size, reverse=True)
    if cands:
        return cands[0]
    nested = sorted(dest.rglob("*.docx"), key=lambda p: p.stat().st_size, reverse=True)
    return nested[0] if nested else None


# --------------------------------------------------------------------------
# 子命令
# --------------------------------------------------------------------------

def cmd_init(args) -> int:
    root = _resolve_root(args.root)
    pdir = root / f"{args.project}-{_today()}"
    created = not pdir.is_dir()
    pdir.mkdir(parents=True, exist_ok=True)
    log_event(root, "init", project=args.project, path=str(pdir), created=created)
    print(f"{'已创建' if created else '已存在'}：{pdir}")
    return 0


def cmd_add(args) -> int:
    root = _resolve_root(args.root)
    pdir = find_project_dir(root, args.project)

    if args.stage is None:
        stage = next_stage_no(pdir)
    else:
        if not re.fullmatch(r"\d{2}", str(args.stage)):
            raise ArchiveError(f"--stage 必须是两位数字：{args.stage}")
        stage = int(args.stage)
        if stage == int(FINAL_STAGE):
            raise ArchiveError("99 保留给最终版，请改用 `final` 子命令")
        if any(_stage_no(d.name) == stage for d in stage_dirs(pdir)):
            raise ArchiveError(f"序号 {stage:02d} 已被占用：{[d.name for d in stage_dirs(pdir) if _stage_no(d.name) == stage]}")

    label = args.label or f"阶段{stage:02d}"
    dest = pdir / f"{stage:02d}-{label}"
    if dest.exists():
        raise ArchiveError(f"目标目录已存在：{dest}")

    moved = _move_or_copy(Path(args.src), dest, copy=args.copy)
    log_event(root, "add", project=args.project, stage=f"{stage:02d}", src=args.src,
              dest=str(dest), mode="copy" if args.copy else "move", items=len(moved))

    docx = _pick_docx(dest)
    if docx:
        upsert_fingerprint(root, args.project, pdir.name[len(args.project) + 1:], dest.name, docx)
    else:
        print(f"[warn] {dest} 内没有 docx，跳过指纹", file=sys.stderr)

    print(f"{'已复制' if args.copy else '已移动'} {len(moved)} 项 → {dest}")
    return 0


def cmd_final(args) -> int:
    root = _resolve_root(args.root)
    pdir = find_project_dir(root, args.project)

    others = [d for d in final_dirs(pdir) if d.name != FINAL_DIR]
    if others:
        names = ", ".join(d.name for d in others)
        raise ArchiveError(
            f"最终版不唯一：已有 {names}。先把旧最终版降级为 "
            f"`{HISTORY_PREFIX}-{_today()}` 再执行 final"
        )

    dest = pdir / FINAL_DIR
    if dest.is_dir():
        # 重跑 final：旧终稿搬进 _old/，绝不删除（本机删除不可靠）
        stash = pdir / OLD_DIR / f"{FINAL_DIR}-{datetime.now().strftime('%Y%m%d-%H%M%S')}"
        stash.mkdir(parents=True, exist_ok=True)
        for item in sorted(dest.iterdir()):
            shutil.move(str(item), str(stash / item.name))
        print(f"旧终稿已移入：{stash}")
    else:
        dest.mkdir(parents=True, exist_ok=False)

    moved = _move_or_copy(Path(args.src), dest, copy=args.copy)
    log_event(root, "final", project=args.project, src=args.src, dest=str(dest),
              mode="copy" if args.copy else "move", items=len(moved))

    docx = _pick_docx(dest)
    if docx:
        upsert_fingerprint(root, args.project, pdir.name[len(args.project) + 1:], dest.name, docx)
    else:
        print(f"[warn] {dest} 内没有 docx，跳过指纹", file=sys.stderr)

    print(f"最终版已就位：{dest}（{len(moved)} 项）")
    return 0


def cmd_list(args) -> int:
    root = _resolve_root(args.root)
    pdir = find_project_dir(root, args.project)
    print(pdir)
    for d in stage_dirs(pdir):
        docxs = sorted(d.glob("*.docx"))
        mark = "  ← 最终版" if d.name == FINAL_DIR else ""
        size = f"，{sum(x.stat().st_size for x in docxs) // 1024} KB" if docxs else ""
        print(f"  {d.name}  [docx {len(docxs)}{size}]{mark}")
        for x in docxs:
            print(f"      - {x.name}")
    old = pdir / OLD_DIR
    if old.is_dir():
        print(f"  {OLD_DIR}/  [{len(list(old.iterdir()))} 项废稿]")
    log_event(root, "list", project=args.project, path=str(pdir))
    return 0


def cmd_verify(args) -> int:
    root = _resolve_root(args.root)
    pdir = find_project_dir(root, args.project)
    errors: list[str] = []

    finals = final_dirs(pdir)
    if not finals:
        errors.append(f"缺少最终版：{pdir} 下没有 {FINAL_STAGE}-* 目录")
    elif len(finals) > 1:
        errors.append("最终版不唯一：" + "、".join(d.name for d in finals))

    for d in stage_dirs(pdir):
        docxs = sorted(d.glob("*.docx"))
        if len(docxs) > 1:
            errors.append(f"交付目录并列多个 docx：{d.name} → " + "、".join(x.name for x in docxs))

    log_event(root, "verify", project=args.project, path=str(pdir),
              rc=1 if errors else 0, errors=errors or None)

    if errors:
        print(f"[FAIL] {args.project}")
        for e in errors:
            print(f"  - {e}")
        print(f"  修法：多余终稿降级为 `{HISTORY_PREFIX}-{_today()}`；并列 docx 移入 `{OLD_DIR}/`")
        return 1
    print(f"[OK] {args.project}：最终版唯一（{finals[0].name}），各阶段 docx 无并列")
    return 0


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def _root_parent() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(add_help=False)
    # default=SUPPRESS + 父子同注册：`--root` 放在子命令前后都生效，且不会被子解析器覆盖
    p.add_argument("--root", default=argparse.SUPPRESS, help="成果库根目录（默认 <cwd>/技术标成果库）")
    p.add_argument("--project", default=argparse.SUPPRESS, help="项目名（不含日期后缀）")
    return p


def build_parser() -> argparse.ArgumentParser:
    parent = _root_parent()
    ap = argparse.ArgumentParser(
        prog="archive_bid.py",
        description="标书成果归档 + 跨项目查重指纹库",
        parents=[parent],
    )
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("init", parents=[parent], help="创建 <项目名>-<YYYYMMDD>/")
    p.set_defaults(func=cmd_init)

    p = sub.add_parser("add", parents=[parent], help="过程稿入档（默认移动）")
    p.add_argument("--src", required=True, help="交付目录或单个文件")
    p.add_argument("--stage", help="两位序号；省略则自动取下一个（跳过 99）")
    p.add_argument("--label", help="目录语义标签，如 首次生成")
    p.add_argument("--copy", action="store_true", help="复制而非移动（调试用）")
    p.set_defaults(func=cmd_add)

    p = sub.add_parser("final", parents=[parent], help="标记 99-最终版（唯一）")
    p.add_argument("--src", required=True, help="交付目录或单个文件")
    p.add_argument("--copy", action="store_true", help="复制而非移动（调试用）")
    p.set_defaults(func=cmd_final)

    p = sub.add_parser("list", parents=[parent], help="列出项目归档")
    p.set_defaults(func=cmd_list)

    p = sub.add_parser("verify", parents=[parent], help="校验最终版唯一 / docx 不并列")
    p.set_defaults(func=cmd_verify)
    return ap


def main(argv: list[str] | None = None) -> int:
    ap = build_parser()
    args = ap.parse_args(argv)
    if not getattr(args, "project", None):
        ap.error("--project 必填")
    try:
        return args.func(args)
    except ArchiveError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        _safe_log(args, rc=1, error=str(exc))
        return 1


def _safe_log(args, **fields) -> None:
    try:
        log_event(_resolve_root(getattr(args, "root", None)), args.cmd, project=args.project, **fields)
    except OSError:
        pass


if __name__ == "__main__":
    sys.exit(main())
