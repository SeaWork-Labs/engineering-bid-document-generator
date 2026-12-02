# -*- coding: utf-8 -*-
"""排版度量模型（页容量 / 行高 / 段高）—— `estimate_pages` 与 `assembler` 共用。

## 为什么单独抽出来

「一段占多高、一页装多少」这份模型原先在两处各写一份：

| 位置 | 原写法 | 问题 |
|---|---|---|
| `scripts/estimate_pages.py` | `ls = pf.line_spacing if isinstance(pf.line_spacing, float) else 1.5` | 固定值行距返回 `Length` 不是 float → 判定失败 → 回落 1.5 |
| `assembler.py` | `para_count / 25.0`（假设 25 段 ≈ 1 页） | 与真实排版脱节 |

**同源不一致 + 口径错误** = 页数这把尺子系统性失真 1.5~1.6 倍
（实测：估算 360 → 真实渲染 576）。

现统一到本模块：**一处定义，两处引用**。

## 行距口径（关键）

`paragraph_format.line_spacing` 可能是三种形态，**语义完全不同**：

| 形态 | 含义 | 行高 |
|---|---|---|
| `None` | 未设置 | `size * 默认倍数` |
| `float` | **倍数**（如 1.5） | `size * 倍数` |
| `Length` | **绝对值**（固定值/最小值，如 28pt） | **直接取 `.pt`** ← 原先在这里判断失败 |

⚠️ 原先的 `isinstance(x, float)` 对 `Length` 返回 False → 一律回落 1.5 →
按 12 × 1.5 = **18pt/行** 计算，而本项目正文实际是**固定 28pt**
（`w:line="560" w:lineRule="exact"`）→ **系统性低报 28/18 = 1.556 倍**。
"""
from __future__ import annotations

import logging
import math
import os
import tempfile
import threading
import time

# ── 版心（A4，上下 25mm / 左右 30-26mm）──
MM = 2.8346
PAGE_H = 247.0 * MM          # 版心高 (pt) ≈ 700.1
PAGE_W = 436.5               # 版心宽 (pt)

CHAR_W_BODY = 12.0           # 小四中文字符宽 12pt
CHARS_PER_LINE = PAGE_W / CHAR_W_BODY      # ≈ 36.4 字/行

DEFAULT_MULT_BODY = 1.5      # 未设置行距时的正文倍数
DEFAULT_MULT_HEAD = 1.4      # 标题

# ── 字体自然单倍行高系数（T2-1，**必须实测标定**）──────────────────
#
# ⚠️ Word 的「N 倍行距」= N × **该字体的自然单倍行高**，**不是** N × 字号。
# 本函数原实现按 `size * ls` 算（12 × 1.5 = 18.0pt），**低报约 30%**：
#   宋体 12pt 的自然单倍行高 ≈ 15.56pt = **1.296 × 字号**，
#   故 1.5 倍行距实际行高 = 12 × 1.296 × 1.5 = **23.34pt**（而非 18.0pt）。
#
# 标定来源（Codex 实测，300/600/900 个单行段的最小文档，斜率法 + 真实渲染取页）：
#   | 行距设置     | 真实每页行数 | 实际行高 |
#   | 1.5 倍       | 30.00        | 23.34pt  |  ← 本项目 T7 后的正文
#   | 固定 28 磅   | 25.00        | 28.00pt  |
# 验证吻合度：估算 309 × (23.34 / 18.0) = 400.7，实测 404（差 0.8%）。
#
# ⚠️ 换字体 / 改字号 / 改版心后**必须重跑标定**，详见 ADR-016 与 ADR-017。
FONT_NATURAL_LINE_FACTOR = 1.296


def line_height_pt(pf, size: float, default_mult: float = DEFAULT_MULT_BODY) -> float:
    """段落**单行**高度（pt），正确处理三种 line_spacing 形态。

    pf: `paragraph_format`；size: 字号(pt)。

    三种形态：
      - `None`   → 未设置，按 `size × 自然倍数系数 × 默认倍数`
      - `float`  → **倍数**，行高 = `size × FONT_NATURAL_LINE_FACTOR × 倍数`
                   ⚠️ 不是 `size × 倍数` —— Word 的 N 倍 = N × 字体自然单倍行高
      - `Length` → **固定值**，直接取 `.pt`
    """
    ls = getattr(pf, "line_spacing", None)
    if ls is None:
        return size * FONT_NATURAL_LINE_FACTOR * default_mult
    if isinstance(ls, float):
        # 倍数：N × 字体自然单倍行高（不是 N × 字号）
        return size * FONT_NATURAL_LINE_FACTOR * ls
    # Length（固定值 / 最小值）：直接取磅值。
    # 最小值（atLeast）时实际行高可能更大（会被字体自然高度钳住），
    # 但取 .pt 已远优于回落倍数口径；若实测偏差 >5% 应按 ADR-017 重标定。
    try:
        return float(ls.pt)
    except Exception:  # noqa: BLE001 — 未知形态时退回倍数口径
        return size * FONT_NATURAL_LINE_FACTOR * default_mult


def para_height_pt(text: str, size: float, line_h: float,
                   space_before: float = 0.0, space_after: float = 0.0,
                   first_indent_chars: int = 2,
                   chars_per_line: float = CHARS_PER_LINE) -> float:
    """段落总高（pt）= 行数 × 行高 + 段前 + 段后。

    注意：`line_h` 是**已算好的单行高度**（由 `line_height_pt` 得），
    不是倍数 —— 否则固定值行距会被错误地再乘一次字号。
    """
    n = len(text or "")
    if n <= 0:
        # 空白段仍占一行（否则会低估空行/图片段）
        return space_before + space_after + line_h
    chars = n + (first_indent_chars or 0)
    lines = max(1, math.ceil(chars / chars_per_line))
    return lines * line_h + space_before + space_after


def first_run_size_pt(p, default: float = 12.0) -> float:
    """段落首个显式字号（pt）；无则 default。"""
    try:
        for r in p.runs:
            if r.font.size:
                return r.font.size.pt
    except Exception:  # noqa: BLE001
        pass
    return default


# ── 表格高度 ────────────────────────────────────────────────
CELL_PAD = 2.4        # 单元格上下边距合计(pt)
TABLE_GAP = 12.0      # 表格前后间距(pt)


def table_height_pt(table) -> float:
    """表格高度（pt）。

    原先（`scripts/estimate_pages.table_height`）只有 `max_lines * 10.5 * 1.15`，
    **漏了单元格边距与表格前后间距** → 18 个表格只算出 11.5 页（单表 0.64 页），
    而实测单表约 3 页。这是当年页数缺口的主因之一。
    """
    import math as _math

    total = 0.0
    for row in table.rows:
        max_lines = 1
        ncol = len(row.cells)
        col_w = PAGE_W / max(1, ncol)
        for cell in row.cells:
            txt = cell.text or ""
            chars = len(txt)
            size = 10.5
            try:
                for par in cell.paragraphs:
                    for r in par.runs:
                        if r.font.size:
                            size = r.font.size.pt
                            raise StopIteration
            except StopIteration:
                pass
            except Exception:  # noqa: BLE001
                pass
            per_line = max(1, int(col_w / size))
            max_lines = max(max_lines, _math.ceil(chars / per_line) if chars else 1)
        total += max_lines * 10.5 * 1.15 + CELL_PAD
    return total + TABLE_GAP


def estimate_doc_pages(doc) -> int:
    """估算整个 docx 的页数 —— **唯一实现**，两端共用。

    按 XML **顺序**遍历 body 的 `w:p` / `w:tbl`（交错），逐块调用
    `paragraph_block_height` / `table_height_pt`，并用 `place_block` 分页。

    ⚠️ 必须按 XML 顺序而非"先所有段、再所有表"：
    表格在文中的位置会影响分页结果，分开遍历会得到不同的页数。
    `scripts/estimate_pages.estimate` 与 `assembler.estimate_rendered_pages`
    现均委托本函数，避免同源不一致。

    F4（v9.15.1）：再叠加 `_fixed_overhead_pages()` —— 见该函数说明。
    """
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    total_h = 0.0
    pages = 1
    for child in doc.element.body.iterchildren():
        if child.tag.endswith('}p'):
            p = Paragraph(child, doc)
            try:
                pf = p.paragraph_format
                brk = False
                for r in p.runs:
                    if 'w:br' in r._element.xml and 'type="page"' in r._element.xml:
                        brk = True
                        break
                if brk or pf.page_break_before:
                    pages += 1
                    total_h = 0.0
            except Exception:  # noqa: BLE001
                pass
            total_h, pages = place_block(total_h, paragraph_block_height(p), pages)
        elif child.tag.endswith('}tbl'):
            total_h, pages = place_block(total_h, table_height_pt(Table(child, doc)), pages)
    return int(pages) + _fixed_overhead_pages(doc)


# ── F4（v9.15.1）：估算器的**固定开销**显式建模 ────────────────────
#
# 病灶：三个样本的估算全部**恰好低报 14 页**（59→73、306→320、313→327）。
# 这是**固定偏移、不是比例误差** —— 说明有东西根本没被建模，而不是模型精度不够。
#
# 根因：**目录（TOC 域）**。
#   生成器插入的是**空 TOC 域**（`w:fldChar` begin/instrText/end），文件里
#   **没有缓存条目**（实测 PAGEREF=0、TOC 样式段=0）——
#   它的实际页数只有 Word 打开并更新域之后才存在。
#   而 `estimate_doc_pages` 只看到一个「空 Normal 段落」（高度≈0），于是整块漏算。
#   一份 400+ 条目的目录 ≈ 10 页上下，正是那 14 页的主体。
#
# 建模方式（不靠百分比容差兜）：
#   开销 = 封面页 + 目录页（按**会进目录的标题条目数** ÷ 每页可排行数）+ 目录前分节留白
#   其中每页可排行数由版心高与正文字行高推出，不是拍脑袋常量。

COVER_PAGES = 1        # 封面（生成器固定插入 1 页）
TOC_TITLE_PAGES = 1    # 「目录」标题行 + 目录节与正文之间的分节留白
TOC_LINE_PT = 15.6     # 目录条目行高 ≈ 宋体 12pt 的自然单倍行高（见 FONT_NATURAL_LINE_FACTOR）

# 会进目录的标题样式（与 `文档格式增强` 的编号口径一致）：
# Heading N / 中文「标题 N」/ 外壳标题（技术标外壳套件按大纲级别 1 插入，同样纳入目录）
_TOC_STYLE_PREFIXES = ('Heading', '标题', '外壳标题')


def _count_toc_entries(doc) -> int:
    """统计会进目录的标题条目数（不依赖 TOC 域缓存 —— 生成器不写缓存）。"""
    n = 0
    for p in doc.paragraphs:
        name = (p.style.name or '')
        if name.startswith(_TOC_STYLE_PREFIXES):
            n += 1
    return n


def _fixed_overhead_pages(doc) -> int:
    """估算器漏掉的固定开销页数（封面 + 目录 + 目录前分节留白）。

    反向验证：去掉本函数（返回 0）→ 150 页小目标样本误差回到 >5%。
    """
    import math as _math

    lines_per_page = max(1, int(PAGE_H / TOC_LINE_PT))
    entries = _count_toc_entries(doc)
    toc_pages = _math.ceil(entries / lines_per_page) if entries else 0
    return COVER_PAGES + TOC_TITLE_PAGES + toc_pages


def place_block(total_h: float, h: float, pages: int, page_h: float = PAGE_H):
    """把一段（或一表）放入页面，返回 (新累计高度, 新页数)。

    纯累加 `total += h` 再 `pages += floor(total / PAGE_H)` 
    **完全没有分页损失**，会系统性低估（实测缺口 46 页 / +8.7%）。

    真实 Word 行为：一段在当前页剩余空间放不下时**整体推到下一页**，页尾因此留白。
      - 剩余空间够 → 放入；
      - 不够 → 翻页后放入（页尾留白 = 分页损失）；
      - 单块高度超过一整页（超长表/超长段）→ 允许跨页，按整除翻页。
    """
    import math as _math

    if h > page_h:
        pages += _math.floor((total_h + h) / page_h)
        return (total_h + h) % page_h, pages
    if total_h + h > page_h:
        pages += 1
        return h, pages
    return total_h + h, pages


def paragraph_block_height(p, default_size: float = 12.0) -> float:
    """单个段落（含段前段后）的高度（pt）—— 与 estimate_pages 完全同口径。"""
    text = (p.text or "").strip()
    pf = p.paragraph_format
    size = first_run_size_pt(p, default_size)
    bold = any(r.font.bold for r in p.runs) if p.runs else False
    mult = DEFAULT_MULT_HEAD if (bold and size >= 13) else DEFAULT_MULT_BODY
    lh = line_height_pt(pf, size, mult)
    sb = pf.space_before.pt if pf.space_before else 0
    sa = pf.space_after.pt if pf.space_after else 0
    fi = 0 if (bold and size >= 13) else (2 if pf.first_line_indent else 0)
    return para_height_pt(text, size, lh, sb, sa, fi)


# ══════════════════════════════════════════════════════════════════
# 真实渲染页数（Word COM 实测）—— 与版心模拟**估算**严格分开，不得混同
# ══════════════════════════════════════════════════════════════════
#
# 为什么必须有这一段：
#   本项目曾把「版心模拟估算值」当成真实页数用了 5 轮，而估算器系统性低报
#   1.5~1.6 倍（估算 360 vs 真实渲染 576）→「页数 ±10%」这条验收线**从未被真正校验过**。
#   故真实页数**只能**由 Word 实测（`ComputeStatistics(2)`）给出。
#
# 口径（依据 `tools/pdca_metrics.py:308` 的 T6）：
#   **真实渲染页数与估算值分开呈现，不得混同**。取不到时本模块返回 ``None``，
#   调用方必须如实显示「未提供 / 来源缺失」，**绝不可**用 `estimate_doc_pages()`
#   之类估算值顶替「真实渲染页数」这一格（估算值可以另起一格写「估算」）。
#
# ⚠️ 硬约束（2026-10-27 实测**更正**旧结论）：
#   1) **COM 可以重开**：正确执行 `doc.Close(False)` + `app.Quit()` 之后，同一进程
#      连续测多份文档均成功（实测连测 3 次：2.0s / 1.6s / 1.6s，页数一致）。
#      历史上「同进程开第 2 个文档必 com_error」是早期实现没有正确 Close/Quit
#      留下的假结论，**已作废**（当时据此写的"一次即死"护栏会制造假红灯：
#      一次测量之后，同进程的 pre_delivery_check 再也测不到页数）。
#      现在的保护改为**排队**——线程锁 + 跨进程文件锁，多项目并行时串行执行，
#      而不是直接判死。`_WORD_DOC_OPENED` 语义降级为「当前是否正在测量」（防重入）。
#   2) Word 12.0(2007) 的 COM 走 **win32com** 可用；PowerShell `New-Object -ComObject`
#      被安全策略拦 → 本实现**只走 win32com**，刻意不提供 PowerShell 回退通道。
#
# ⚠️ 收尾同理：本机 Word 自动化下 `doc.Close` 后 Word 常自行退出，随后 `app.Quit()`
#    会抛 `com_error(-2147023170, '远程过程调用失败。')` —— 这是**正常收尾路径**，
#    必须吞掉；同样也必须保证 `Quit` 被调用，避免留下 WINWORD.EXE 僵尸进程。

_log = logging.getLogger(__name__)

_WORD_DOC_OPENED = False     # 当前是否正在测量（防重入；测完即复位，不再"一次即死"）
_LAST_REAL_PAGE_ERROR = ""   # 最近一次失败原因（简短）；成功时为空串

#: Word 是单实例 COM Server，多进程同时 Dispatch 会互相抢实例（RPC 错误/文档被抢关）。
#: 用「线程锁 + 跨进程文件锁」双保险串行化，让并行任务**排队**而不是失败。
_COM_LOCK = threading.Lock()
_COM_LOCK_FILE = os.path.join(tempfile.gettempdir(), "bidgen_word_com.lock")
_COM_LOCK_TIMEOUT = 180.0    # 秒；超时后放行（记 WARNING，不阻塞任务）


def _acquire_process_lock(timeout: float = _COM_LOCK_TIMEOUT):
    """跨进程独占锁；成功返回文件句柄，超时/非 Windows 返回 ``None``。"""
    try:
        import msvcrt  # Windows only
    except ImportError:
        return None
    try:
        fh = open(_COM_LOCK_FILE, "a+b")
        fh.seek(0)
        if not fh.read(1):
            fh.write(b"\0")
            fh.flush()
        fh.seek(0)
    except OSError:
        return None

    deadline = time.time() + timeout
    while True:
        try:
            msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
            return fh
        except OSError:
            if time.time() >= deadline:
                fh.close()
                _log.warning(
                    "等待 Word COM 锁超时（%.0fs）—— 可能有其它进程长期占用，继续尝试测量",
                    timeout,
                )
                return None
            time.sleep(0.3)


def _release_process_lock(fh) -> None:
    if fh is None:
        return
    try:
        import msvcrt

        fh.seek(0)
        msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, 1)
    except Exception:  # noqa: BLE001 — 解锁失败不应影响测量结果
        pass
    finally:
        try:
            fh.close()
        except Exception:  # noqa: BLE001
            pass


class _word_com_slot:
    """Word COM 独占槽（上下文管理器）：线程锁 + 跨进程文件锁。

    用法::

        with _word_com_slot():
            app = win32com.client.Dispatch("Word.Application")
            ...
    """

    def __enter__(self):
        _COM_LOCK.acquire()
        self._fh = _acquire_process_lock()
        return self

    def __exit__(self, *exc_info):
        try:
            _release_process_lock(self._fh)
        finally:
            _COM_LOCK.release()
        return False


def last_real_page_error() -> str:
    """最近一次 :func:`real_page_count` 的失败原因（简短字符串）；成功返回 ``''``。

    用于把「拿不到」的原因留痕，便于排查 —— 注意「拿不到」不是「报错」。
    """
    return _LAST_REAL_PAGE_ERROR


def real_page_count_with_reason(docx_path) -> "tuple[int | None, str]":
    """取真实渲染页数，返回 ``(页数 | None, 失败原因)``；**绝不抛异常**。

    取到：``(n, "")``；取不到：``(None, "简短原因")``。
    原因同时写入 :func:`last_real_page_error` 与 logger。
    """
    global _WORD_DOC_OPENED, _LAST_REAL_PAGE_ERROR

    def _fail(reason: str) -> "tuple[None, str]":
        global _LAST_REAL_PAGE_ERROR
        _LAST_REAL_PAGE_ERROR = reason
        _log.info("真实渲染页数不可用：%s", reason)
        return None, reason

    # ① 重入保护：同一时刻只测一份（"排队"由 _word_com_slot 的锁负责，不是判死）
    if _WORD_DOC_OPENED:
        return _fail("上一次页数测量尚未结束（重入保护）")

    try:
        p = os.path.abspath(str(docx_path))
    except Exception as exc:  # noqa: BLE001
        return _fail(f"路径无效：{type(exc).__name__}")
    if not os.path.isfile(p):
        return _fail("文件不存在")

    # ② 仅 win32com（PowerShell COM 被安全策略拦，刻意不做回退）
    try:
        import win32com.client  # type: ignore
    except Exception as exc:  # noqa: BLE001
        return _fail(f"未安装 pywin32/win32com（{type(exc).__name__}）")

    # ③ 进入独占槽：多进程/多线程在此排队，谁先拿到锁谁先测
    with _word_com_slot():
        _WORD_DOC_OPENED = True
        app = None
        try:
            app = win32com.client.Dispatch("Word.Application")
            app.Visible = False
            app.DisplayAlerts = 0
            doc = app.Documents.Open(p, False, True)   # ConfirmConversions=False, ReadOnly=True
            try:
                # ⚠️ **必须先强制重新分页，再取页数**（2026-10-27 根因修复）。
                #
                # Word 打开文档后的分页是**异步**的：在后台分页完成前，
                # `ComputeStatistics(wdStatisticPages)` 返回的是**该文件上次保存时的分页结果**，
                # 而不是当前实际排版。实测同一份文件先后读到 **202 页**与 **151 页**，相差 51 页。
                #
                # 更麻烦的是：**只调一次 `Repaginate()` 也不够**。首次打开时文档还在加载，
                # 第一次 Repaginate 往往不完整（实测同一文件：首测 68 页、稍后再测 57 页）。
                # 所以这里**读两次取第二次**：第一次触发分页与域更新，第二次才读到稳定值。
                try:
                    doc.Repaginate()
                    doc.ComputeStatistics(2)       # 第一次：只为触发分页，结果丢弃
                    doc.Repaginate()
                except Exception as exc:  # noqa: BLE001 — 重排失败仍读数，但把情况记进原因
                    _log.debug("强制分页失败（继续读数，结果可能偏差）：%s", exc)
                n = int(doc.ComputeStatistics(2))      # 2 = wdStatisticPages（第二次：稳定值）
            finally:
                try:
                    doc.Close(False)
                except Exception:  # noqa: BLE001 — 文档可能已随 Word 自退而释放
                    pass
            if n <= 0:
                return _fail(f"Word 实测页数为 {n}（疑似异常值）")
            _LAST_REAL_PAGE_ERROR = ""
            return n, ""
        except Exception as exc:  # noqa: BLE001 — 任何 COM 失败都属「拿不到」
            return _fail(f"Word COM 取页数失败：{type(exc).__name__}: {exc}")
        finally:
            if app is not None:
                try:
                    app.Quit()
                except Exception:  # noqa: BLE001 — Word 已自退时 Quit 必抛 RPC，属正常收尾
                    pass
            _WORD_DOC_OPENED = False


def real_page_count(docx_path):
    """**真实渲染**页数（Word COM ``ComputeStatistics(2)``）；取不到返回 ``None``。

    诚实降级：没有 Word / 没有 pywin32 / 文档打不开 / COM 报错 —— 一律返回 ``None``，
    由调用方显示「未提供 / 来源缺失」。**绝不**抛异常、**绝不**用估算值顶替本格。
    """
    n, _reason = real_page_count_with_reason(docx_path)
    return n


def wps_page_count(docx_path, retries: int = 2):
    """用 **WPS** 实测页数（``KWps.Application``）；取不到返回 ``(None, 原因)``。

    ## 为什么要有它（2026-10-27 用户痛点）

    我们一路用 **Word COM** 测页数，而用户实际用 **WPS** 打开交付文件。
    只要两边渲染有差异，就会出现"我测 57 页、他看 80 页"的扯皮 —— 而且**双方都没错**。

    本机实测（WPS 12.1.0.29158）：本项目生成的文件 Word 与 WPS 页数**完全一致**
    （200 页档 146/146、60 页档 57/57）。但用户确实遇到过 WPS 撑开表格，
    所以正确做法不是"赌两边一样"，而是**两个引擎都测、把两个数都报出来**。

    ⚠️ WPS 的 COM 不如 Word 稳定：同一个实例连续开第二个文档会
    `AttributeError: KWps.Application.Documents`。因此每次调用都**新建实例**，finally 里 Quit。

    Returns:
        ``(页数 或 None, 失败原因)``
    """
    if os.name != "nt":
        return None, "非 Windows，无 WPS COM"

    last_err = ""
    for _ in range(max(1, retries)):
        app = None
        try:
            import win32com.client as win32

            app = win32.DispatchEx("KWps.Application")
            try:
                app.Visible = False
            except Exception:  # noqa: BLE001
                pass
            try:
                app.DisplayAlerts = 0
            except Exception:  # noqa: BLE001
                pass
            doc = app.Documents.Open(os.fspath(docx_path), False, True)
            try:
                # 与 Word 侧同样"读两次"：首次触发分页，第二次才是稳定值
                doc.Repaginate()
                doc.ComputeStatistics(2)
                doc.Repaginate()
                n = int(doc.ComputeStatistics(2))
            finally:
                try:
                    doc.Close(False)
                except Exception:  # noqa: BLE001
                    pass
            if n > 0:
                return n, ""
            last_err = f"WPS 实测页数为 {n}（疑似异常值）"
        except Exception as exc:  # noqa: BLE001 — WPS 未装 / COM 不可用都走这里
            last_err = f"{type(exc).__name__}: {exc}"
        finally:
            if app is not None:
                try:
                    app.Quit()
                except Exception:  # noqa: BLE001
                    pass
    return None, last_err


def dual_engine_pages(docx_path) -> dict:
    """**同时**用 Word 与 WPS 测页数，返回两个值 + 差异。

    Returns:
        ``{'word': int|None, 'wps': int|None, 'diff': int|None, 'note': str}``

    ``diff`` 只有在两边都测到时才给值。两个数不一致时 ``note`` 会明确写出来 ——
    报告里必须同时显示，不许只报一个让用户自己去找差异。
    """
    word_n, word_why = real_page_count_with_reason(docx_path)
    wps_n, wps_why = wps_page_count(docx_path)

    diff = None
    notes = []
    if word_n and wps_n:
        diff = wps_n - word_n
        if diff != 0:
            notes.append(
                f"Word {word_n} 页 / WPS {wps_n} 页，差 {diff:+d} 页"
                f"（{diff / word_n * 100:+.1f}%）—— 两个引擎渲染不一致，需查表格是否被撑开"
            )
    else:
        if word_n is None:
            notes.append(f"Word 未测到：{word_why}")
        if wps_n is None:
            notes.append(f"WPS 未测到：{wps_why}")
    return {"word": word_n, "wps": wps_n, "diff": diff, "note": "；".join(notes)}


#: 页数达标的默认容差（±5%）。比早期 ±15% 收紧：15% 在 200 页档意味着可以少 30 页，
#: 那已经不能叫"按页数交付"了。
#:
#: ⚠️ 本值**只用于展示「允许偏差 ±5%」这句话**，判定一律走
#: :func:`acceptance_window`（目标 ±10%）。历史上判定条件里同时存在
#: 「|偏差| ≤ tolerance」和「≥ 验收线」两套口径，两者在四舍五入处会打架
#: （58/60：偏差 −3.3% 在 ±5% 内，却低于旧验收线 59）→ 报告自相矛盾。
DEFAULT_PAGE_TOLERANCE = 0.05

#: 验收**下沿**系数：目标 × 0.90（200 页 → 180）。低于此值 `meets_acceptance=False`。
#:
#: ## 2026-10-28 由 0.99 放宽到 0.90（用户明确要求）
#: 旧口径 `目标×0.99` 在低页数档等于「几乎不许少」（60 → 59），
#: 而内容生成量在 55~78 之间随机波动，导致 58/60 判 FAIL 但实际只差 1 页。
#: 用户定为 **目标 ±10%**：58/60（−3.3%）与 201/200（+0.5%）都必须 PASS。
#: ⚠️ 放宽的是**验收判定**，不是生成质量 —— 生成侧仍按目标写，只是判定给了 ±10% 的工程容差。
ACCEPTANCE_RATIO = 0.90

#: 验收**上沿**系数：目标 × 1.10（200 页 → 220）。高于此值同样 `meets_acceptance=False`。
#: 为什么必须校验上沿：只判下限时「60 页目标出 78 页」会被判 PASS ——
#: 用户要的是"60 页左右的标书"，78 页是 +30%，排版/装订/页数限制全都对不上。
#: （±10% 下 60 档上沿 = 66，78 仍会被拦下。）
ACCEPTANCE_UPPER_RATIO = 1.10


def acceptance_window(target_pages) -> "tuple[int, int] | None":
    """目标页数 → 验收区间 ``(下沿, 上沿)``（闭区间）；无目标返回 ``None``。

    **全仓唯一的页数达标口径**（目标 ±10%）。
    200 → ``(180, 220)``；60 → ``(54, 66)``。

    ⚠️ 所有消费方（`generate_bid` 闭环 / `page_truth_stage` / `final_readiness` /
    `html_report` / `delivery_stage` / 测试）**必须调用本函数**，不得各自写系数 ——
    2026-10-27 踩过「HTML 自带 ±10%、page_truth 用 ±5%、闭环用 ±15%」三套口径
    互相打架，同一份产物在三处显示不同结论。

    取整口径统一用 `round`：判定与展示必须走同一个函数，否则会出现
    「验收线写 59、实测 59、却判未达标」这种自相矛盾（2026-10-27 实测踩到）。
    """
    try:
        t = int(target_pages)
    except (TypeError, ValueError):
        return None
    if t <= 0:
        return None
    return int(round(t * ACCEPTANCE_RATIO)), int(round(t * ACCEPTANCE_UPPER_RATIO))


def build_page_truth(docx_path, target_pages=None, tolerance: float = DEFAULT_PAGE_TOLERANCE) -> dict:
    """**全仓唯一的页数真源**。所有报告只准从这里取值。

    ## 为什么必须只测一次、只写一处

    早期是"谁需要谁自己测"：generator 内部闭环写 `<stem>_页数实测.json`、
    pipeline 的 ctx 另存一份 `rendered_pages`、HTML 报告再读一遍 ——
    于是同一个产物在不同报告里能出现 **210 PASS / 156 FAIL** 两个结论。
    用户看到的就是"你们自己都对不上"。

    现在：**在所有 docx 改写结束之后**（格式硬化 / 页码目录 / 去 AI 味 / 暗标明标 /
    元数据清洗全部完成），对本文件调用本函数一次，产出本对象，
    再同步写进 CLI 结果 JSON、`_页数实测.json`、评审报告、交付体检 HTML。

    ## 取值口径

    - ``word_pages`` / ``wps_pages``：两个引擎各自实测（读两次取稳定值）
    - ``primary_pages``：对外展示用。**优先 WPS**（用户实际用它打开），WPS 取不到才退 Word
    - ``status``：``PASS`` / ``FAIL`` / ``UNMEASURED``。
      **结构上不会与 ``meets_acceptance`` 冲突**：两者都由
      :func:`acceptance_window` 推出（PASS ⇔ measured ∧ 窗口内 ∧ 引擎差 ≤1）
    - ``acceptance_line`` / ``upper_line`` / ``acceptance_window``：验收区间
      目标 ±10%（200 → ``[180, 220]``，60 → ``[54, 66]``）
    - ``tolerance``：**仅用于展示**「允许偏差 ±5%」这句话，不参与判定
    - ``measured``：是否至少测到一个引擎的值（False 时 status 必为 UNMEASURED）
    - ``reason``：取不到或超差的具体原因，原样给报告展示
    - ``docx_sha256``：被测量的**就是这份文件**的指纹，防止"报告写 A、交付是 B"

    Args:
        docx_path: 最终交付 docx
        target_pages: 目标页数；``None`` 或 ≤0 时不做达标判定（status 仍给实测值）
        tolerance: 容差，默认 ±5%

    Returns:
        统一的页数字典（可直接 JSON 序列化）。
    """
    import hashlib

    from pathlib import Path

    p = Path(docx_path)
    sha = ""
    size = 0
    if p.is_file():
        h = hashlib.sha256()
        with open(p, "rb") as f:
            for chunk in iter(lambda: f.read(1 << 20), b""):
                h.update(chunk)
        sha = h.hexdigest()
        size = p.stat().st_size

    word_n, word_why = real_page_count_with_reason(docx_path)
    wps_n, wps_why = wps_page_count(docx_path)
    diff = (wps_n - word_n) if (word_n and wps_n) else None

    # 对外展示值：优先 WPS（用户视角），其次 Word
    primary = None
    primary_src = ""
    if wps_n:
        primary, primary_src = wps_n, "wps"
    elif word_n:
        primary, primary_src = word_n, "word"

    target = int(target_pages) if isinstance(target_pages, (int, float)) and target_pages > 0 else None
    status = "UNMEASURED"
    deviation = None
    meets = None
    reasons = []
    window = acceptance_window(target) if target else None
    lo, hi = window if window else (None, None)
    if primary is None:
        reasons.append(f"Word 未测到：{word_why}")
        reasons.append(f"WPS 未测到：{wps_why}")
    else:
        if word_n is None:
            reasons.append(f"Word 未测到：{word_why}")
        if wps_n is None:
            reasons.append(f"WPS 未测到：{wps_why}")
        if target:
            deviation = (primary - target) / target
            # ── 判定**只有一条**：落在验收区间 [下沿, 上沿] 内 ──
            # 历史 bug①：只判下限 → 60 页目标出 78 页也记 PASS（+30%）。
            # 历史 bug②：判定用 `abs(dev) <= tolerance`、展示用 `acceptance_line`，
            #            两套口径在取整处打架（58/60 判 PASS 但 meets=False）。
            # 现在 meets 与 status 都由 `acceptance_window` 这一个函数推出，
            # 结构上不可能冲突（见 tests/test_v1111_page_truth_bounds.py 的横扫用例）。
            meets = lo <= primary <= hi
            _engine_ok = (diff is None) or (abs(diff) <= 1)
            status = "PASS" if (bool(meets) and _engine_ok) else "FAIL"
            if status == "FAIL":
                if not _engine_ok:
                    reasons.append(f"两引擎页数差 {diff:+d} 页，超过允许的 1 页")
                elif primary < lo:
                    reasons.append(
                        f"实测 {primary} 页低于验收线 {lo} 页（下沿）"
                        f"（目标 {target} 页的 {ACCEPTANCE_RATIO:.0%}）"
                    )
                else:
                    reasons.append(
                        f"实测 {primary} 页高于验收线 {hi} 页（上沿）"
                        f"（目标 {target} 页的 {ACCEPTANCE_UPPER_RATIO:.0%}）"
                    )
        else:
            status = "PASS" if primary else "UNMEASURED"
        if diff is not None and abs(diff) > 1:
            reasons.append(
                f"两引擎差 {diff:+d} 页（Word {word_n} / WPS {wps_n}）—— 需查表格是否被撑开"
            )

    return {
        "target_pages": target,
        "word_pages": word_n,
        "wps_pages": wps_n,
        "primary_pages": primary,
        "primary_source": primary_src,
        "engine_diff": diff,
        "deviation": round(deviation, 4) if deviation is not None else None,
        "tolerance": tolerance,
        "acceptance_ratio": ACCEPTANCE_RATIO,
        "upper_ratio": ACCEPTANCE_UPPER_RATIO,
        "acceptance_line": lo,
        "upper_line": hi,
        "acceptance_window": [lo, hi] if window else None,
        "meets_acceptance": meets,
        "status": status,
        "measured": primary is not None,
        "reason": "；".join(dict.fromkeys(r for r in reasons if r)),
        "docx": p.name,
        "docx_path": str(p),
        "docx_sha256": sha,
        "docx_bytes": size,
        "measured_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "source": "final_artifact",
    }
