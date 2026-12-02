# -*- coding: utf-8 -*-
"""扫描件 OCR 阶段（2026-09-22 v10.1.1 新增；2026-10-09 起随包分发，单版全功能不分版）

用法（由 `parser.parse_tender` 内部调用，不直接对外）：

    from pipeline.ocr_stage import ocr_pdf
    rep = ocr_pdf("招标文件.pdf")
    blocks = rep["blocks"]          # 可直接喂 parser._analyze(blocks, bid_type)

## 为什么是 RapidOCR
`rapidocr_onnxruntime`（PaddleOCR 的 ONNX 版）：纯 Python wheel、**识别模型随该 pip 包
一起安装**（实测 3 个 ONNX 共 13.07 MB）、CPU 可跑，不占用用户的模型额度。
本机实测：中文正文**字符级相似度 98.97%**、**平均 7.5 秒/页**（A4 150–200 dpi，16 核 CPU）。

> ⚠️ **联网口径（2026-10-09 更正）**：**本技能的分发包内不含任何模型文件** —— 模型在
> `rapidocr-onnxruntime` 这个 pip 包里。**安装这一步必须联网**（约 171 MB）；
> **装好之后识别全程离线、调用零下载**。禁止写成「模型随包分发、首次识别无需联网」。

## 为什么用 pypdfium2 做 PDF→图片
- **纯 Python wheel，自带 pdfium 二进制**：不需要用户装 ImageMagick / Poppler / Ghostscript，
  与"零配置"产品范式一致（pdfplumber 0.11 的 `page.to_image()` 内部同样基于 pypdfium2，
  故两者依赖等价；本项目 pdfplumber 已是运行时依赖，pypdfium2 随其安装）。
- **逐页延迟渲染**：内存占用 O(1) 页，120 页文档不会一次性把整本图读进内存。
- 实测耗时对分辨率**几乎不敏感**（101 dpi 6.58s vs 288 dpi 8.48s），
  识别字数在 ≈144 dpi 后饱和，故默认 200 dpi 已足够，不必更高。

## 诚实性设计：suspect_marks
实测已知失效（**不是理论风险**）：★ 星号条款标记会丢（13 个中最少剩 10 个）、
分值数字可能被误读甚至**虚构**（实测把「50分」读成「150分」）、`㎡` 的上标会丢失。
这些恰恰是判废标与算权重的关键，因此本模块**主动把可疑行摘出来**交给上层披露，
而不是让它静默流进生成结果。

本模块只依赖标准库即可 import；`rapidocr_onnxruntime` / `pypdfium2` 均在**用到时**才导入，
因此**未安装 OCR 依赖**的环境下本模块仍可被 import，仅在真正调用时报明确错误
（报错会说明"不装也能用其余全部功能，只缺扫描件识别"，并给出安装命令）。

## 并发（v10.1.2）：为什么是**进程池**、以及**实测为什么默认不开**
扫描件 OCR 约 6–9 秒/页，120 页就是 15–18 分钟，故提供 `ocr_pdf(..., workers=N)`。
- **必须进程池**：RapidOCR 底层的 onnxruntime 会话**不是线程安全的**，多线程共用一个
  引擎会互相踩状态、结果错乱；进程池天然隔离。（页图序列化实测仅 0.005 秒/页，代价可忽略）
- **但实测并行是负收益，所以默认 `workers=1`（串行）**：单核 75.23s/页 vs 16 核 6.39s/页
  = 11.8× 线程加速，说明**一个 OCR 进程本来就吃满整机 CPU**；再开进程只会超订 CPU、
  把峰值内存翻倍（24 页样本：977MB → w2 1462MB → w4 2173MB）。
  详见 `_DEFAULT_OCR_WORKERS` 处的实测数据与三项排除证据，以及交付报告。
- **结果与串行逐字节一致**（已实测 `blocks` 全等）：页图仍由父进程按 `_PageSource`
  懒渲染（两条路径输入同一张图），`blocks` / `per_page_chars` / `failed_pages` / `ok_pages`
  全部按页序组装，与完成顺序无关。
- `progress` 回调在并行时**按完成顺序**触发（不再保证页号升序），但参数里的 `page_no`
  是真实页号；返回的报告里页序仍严格升序。

## 关键页失败 → 停止生成（v10.1.2，方案 §3 降级链）
`critical_page_report(ocr_report)` 判定"评分表/废标红线/资格要求"这三类内容所在页是否
可能整块丢失（含"引擎没报错但一个字没读出来"的真实失败形态），给出停/不停与可操作文案。
上层（CLI `--tender-file` 为扫描件时）据此阻断；判定规则与难点（循环依赖）见该函数注释。
"""
from __future__ import annotations

import logging
import os
import re
import time
from typing import Any, Callable, Dict, Iterator, List, Optional, Tuple

__all__ = ["ocr_pdf", "critical_page_report"]

log = logging.getLogger(__name__)

# ── 需人工复核的线索（实测来自 OCR 可行性验证报告 §3.3） ──────────────
_SUSPECT_PATTERNS: Tuple[Tuple[str, "re.Pattern[str]"], ...] = (
    # 星号 / 实质性要求标记：实测会丢（13 → 10），是废标级信息
    ('★', re.compile(r'[★☆]')),
    # 分值与评分类数字：实测出现过 50→150 的虚构分值
    ('分值', re.compile(r'\d+(?:\.\d+)?\s*分|分值')),
    # 单位（含上标 m²）：实测 ㎡ → m，上标丢失
    ('单位', re.compile(r'㎡|m²|M²|平方米|万㎡')),
)
_MAX_SUSPECT_MARKS = 20      # suspect_marks 最多保留条数
_MARK_SNIPPET = 80           # 每条摘要截断长度

# 页间标记格式：blocks 里每页起始插入一行，便于回溯"这条来自第几页"
_PAGE_MARK_FMT = '[第{page}页]'


def _collect_suspects(line: str, page_no: int, out: List[str]) -> None:
    """把命中 ★ / 分值 / 单位的行摘成一条待复核线索（最多 20 条）。"""
    if len(out) >= _MAX_SUSPECT_MARKS:
        return
    text = (line or '').strip()
    if not text:
        return
    tags = [tag for tag, rx in _SUSPECT_PATTERNS if rx.search(text)]
    if not tags:
        return
    out.append(f"[{'/'.join(tags)}] 第{page_no}页 {text[:_MARK_SNIPPET]}")


class _RapidOcrEngine:
    """RapidOCR 引擎薄封装：把 (box, text, score) 归一成 (text, score) 列表。"""

    def __init__(self) -> None:
        from rapidocr_onnxruntime import RapidOCR  # 延迟导入：未装 OCR 依赖时报明确错误，而非崩在 import 期

        self._engine = RapidOCR()
        try:
            import importlib.metadata as _md

            self.name = f'rapidocr-onnxruntime {_md.version("rapidocr_onnxruntime")}'
        except Exception:  # noqa: BLE001 — 版本号拿不到不影响识别
            self.name = 'rapidocr-onnxruntime'

    def run(self, image: Any) -> List[Tuple[str, float]]:
        """识别单页图，返回 [(text, score), ...]；无文本时返回 []。"""
        result, _elapse = self._engine(image)
        if not result:
            return []
        out: List[Tuple[str, float]] = []
        for row in result:
            try:
                out.append((str(row[1]), float(row[2])))
            except (IndexError, TypeError, ValueError):  # 非预期结构：跳过该框而非中断整页
                continue
        return out


def _load_engine() -> "_RapidOcrEngine":
    """延迟加载 OCR 引擎。

    引擎缺失时抛 RuntimeError（消息含安装指引）—— 由上层决定是"阻断"还是"忽略"。
    本函数是集成测试替换引擎层的**唯一入口**（monkeypatch `ocr_stage._load_engine`）。
    """
    try:
        import rapidocr_onnxruntime  # noqa: F401
    except ImportError as exc:  # pragma: no cover - 依赖缺失分支，CI 用 monkeypatch 覆盖
        raise RuntimeError(
            "未安装扫描件识别（OCR）依赖。本技能不装它也能正常使用"
            "（Word / 含文本层的 PDF 全部功能可用），仅扫描件无法识别。"
            "如需处理扫描件，请执行：pip install -r requirements-ocr.txt"
        ) from exc
    return _RapidOcrEngine()


# 记下"原装"引擎工厂：进程池可用性判断要拿它比对（见 _pool_viable）。
# 调用方（集成测试 / 嵌入场景）替换 _load_engine 后，子进程里仍是这个原装函数。
_DEFAULT_LOAD_ENGINE = _load_engine


class _PageSource:
    """PDF 逐页栅格化来源（延迟渲染，逐页产出）。

    优先 pypdfium2（自带 pdfium 二进制，无需系统装 ImageMagick/Poppler）；
    不可用时回退 pdfplumber.page.to_image（同样基于 pypdfium2）。
    `dpi` 换算成 pypdfium2 的 scale = dpi / 72。
    """

    def __init__(self, path: str, dpi: int = 200) -> None:
        if not path or not os.path.exists(path):
            raise RuntimeError(f'PDF 文件不存在: {path}')
        self._path = path
        self._dpi = int(dpi) if dpi and dpi > 0 else 200
        self._backend = ''
        self._pdf = None
        self._total = 0
        try:
            import pypdfium2 as _pdfium

            self._pdfium = _pdfium
            self._pdf = _pdfium.PdfDocument(path)
            self._total = len(self._pdf)
            self._backend = 'pypdfium2'
        except Exception:  # noqa: BLE001 — 回退 pdfplumber（其 to_image 亦依赖 pypdfium2）
            import pdfplumber

            self._pdf = pdfplumber.open(path)
            self._total = len(self._pdf.pages)
            self._backend = 'pdfplumber'

    # -- 上下文管理：保证底层句柄释放 ----------------------------------
    def __enter__(self) -> "_PageSource":
        return self

    def __exit__(self, *exc: Any) -> bool:
        self.close()
        return False

    def close(self) -> None:
        try:
            if self._pdf is not None and hasattr(self._pdf, 'close'):
                self._pdf.close()
        except Exception:  # noqa: BLE001
            pass
        self._pdf = None

    def __len__(self) -> int:
        return self._total

    @property
    def backend(self) -> str:
        return self._backend

    def __iter__(self) -> Iterator[Tuple[int, Any]]:
        """逐页产出 (page_no, RGB ndarray)，page_no 从 1 开始。"""
        import numpy as np

        if self._backend == 'pypdfium2':
            scale = max(0.1, self._dpi / 72.0)
            for idx in range(self._total):
                page = self._pdf[idx]
                pil = page.render(scale=scale).to_pil().convert('RGB')
                yield idx + 1, np.asarray(pil)
            return
        for idx, page in enumerate(self._pdf.pages):  # pragma: no cover - 回退分支
            pil = page.to_image(resolution=self._dpi).original.convert('RGB')
            yield idx + 1, np.asarray(pil)


# ── 并发识别（v10.1.2）──────────────────────────────────────────────
# ⚠️ **实测结论：本机（16 逻辑核）上并行是负收益，故默认串行（_DEFAULT_OCR_WORKERS=1）。**
# 数据（24 页样本，真模型 / 冷启动 / 进程树峰值 RSS，2026-09-23 实测）：
#   serial 121.18s(1.00×)  w2 131.28s(0.92×)  w4 170.03s(0.71×)
#   峰值内存 977MB → 1462MB(+485) → 2173MB(+1196)
# 根因（三项证据，排除了"模型加载开销吃收益"这个想当然的答案）：
#   ① 模型加载 **只要 0.51–1.51 秒**（+73MB），不是瓶颈；
#   ② 页图(11.06MB) pickle + 管道 **0.005 秒/页**，不是瓶颈；
#   ③ 逐页识别 **单核 75.23s vs 16 核 6.39s = 11.8× 线程加速** ——
#      单个 OCR 进程本来就吃满全部 16 核（onnxruntime 默认 intra_op 线程数=物理核数），
#      再开进程只会超订 CPU（w4 = 4×16 线程抢 16 核）并把内存翻倍。
# 所以 `workers>1` 只在"单进程吃不满机器"时才可能有用（例如 ORT 线程被外部限制、
# 或核数远超 ORT 的线程上限）；此时可用 `ocr_pdf(..., workers=N)` 显式开启。
_DEFAULT_OCR_WORKERS = 1   # 1 = 串行（实测最优）；>1 需显式指定
_POOL_MIN_PAGES = 8        # 显式 workers>1 时，低于该页数仍走串行：进程启动等固定开销摊不平
_MAX_PENDING_FACTOR = 2    # 父进程在途页数上限 = workers * 该系数（防页图堆积爆内存）


def _make_executor(max_workers: int) -> Any:
    """建进程池。单独成函数是为了给测试留接缝（monkeypatch 成内联执行器）。"""
    from concurrent.futures import ProcessPoolExecutor

    return ProcessPoolExecutor(max_workers=max_workers)


_DEFAULT_MAKE_EXECUTOR = _make_executor


def _pool_viable() -> bool:
    """进程池是否可用（Windows spawn 的模块级状态问题）。

    子进程是 spawn 出来的**新解释器**，看不到父进程里的 monkeypatch：
    若调用方替换过 `_load_engine`（集成测试 / 嵌入场景），子进程会去加载**真实** OCR
    引擎并失败 —— 此时必须老实走串行。调用方若显式替换了 `_make_executor`
    （测试注入内联执行器），视为已接管并发控制，直接放行。
    """
    if _make_executor is not _DEFAULT_MAKE_EXECUTOR:
        return True
    return _load_engine is _DEFAULT_LOAD_ENGINE


_worker_engine: Optional[Any] = None


def _get_worker_engine() -> Any:
    """子进程内**缓存**的引擎。

    实测加载只要 0.51–1.51 秒（不是并行亏损的原因），但**每页重建**仍是纯浪费
    （重复读 config、重复建 3 个 ORT session），故按进程缓存一份。
    仅用于进程池路径；串行路径保持原样直接 `_load_engine()`（行为一字不改）。
    """
    global _worker_engine
    if _worker_engine is None:
        _worker_engine = _load_engine()
    return _worker_engine


def _ocr_one_page(payload: Tuple[int, Any]) -> Tuple[int, List[str], str, str]:
    """子进程入口：识别一页。**绝不抛异常** —— 单页失败降级成 error 字符串。

    若在这里抛异常，`ProcessPoolExecutor` 不会终止整池，但会把异常在 `.result()`
    抛出；把它挡在子进程里，语义就与串行的"单页失败只记 failed_pages"完全一致。

    Returns:
        (page_no, lines, error, engine_name)
    """
    page_no, image = payload
    try:
        engine = _get_worker_engine()
    except Exception as exc:  # noqa: BLE001 — 引擎加载失败（如依赖缺失）
        return page_no, [], f'{type(exc).__name__}: {exc}', ''
    try:
        lines = [t for t, _score in engine.run(image)]
    except Exception as exc:  # noqa: BLE001 — 单页失败不中断整本
        return page_no, [], f'{type(exc).__name__}: {exc}', getattr(engine, 'name', '')
    return page_no, lines, '', getattr(engine, 'name', 'rapidocr-onnxruntime')


def ocr_pdf(path: str, *, dpi: int = 200, max_pages: int = 0,
            progress: Optional[Callable[[int, int, bool], None]] = None,
            workers: Optional[int] = None) -> Dict[str, Any]:
    """把图片型 PDF 逐页 OCR 成文本块，供 parser._analyze 复用。

    Args:
        path: 图片型（无文本层）PDF 路径。
        dpi: 栅格化分辨率，默认 200（实测 ≥144 dpi 后识别量饱和，更高只增耗时）。
        max_pages: 最多识别前 N 页；0 = 全部。
        progress: 可选回调 `progress(page_no, total, ok)` —— CLI 用来打进度。
            并行时**按完成顺序**触发（页号可能跳），返回的报告仍是升序页序。
        workers: 并行 worker 数。**默认 1 = 串行**（实测最优，见 `_DEFAULT_OCR_WORKERS`）；
            显式 `>1` 才建进程池，且页数不足 `_POOL_MIN_PAGES` 时仍自动退回串行。
            仅在"单个 OCR 进程吃不满机器"的环境里才可能提速。

    Returns:
        {
          'blocks':        List[str],   # 识别文本行（按页序，每页起始插 [第N页] 标记）
          'pages':         int,         # 实际尝试识别的页数
          'ok_pages':      int,         # 成功页数
          'failed_pages':  List[int],   # 失败页号（1-based），空列表=全成功
          'per_page_chars': List[int],  # 每页识别字符数（与页序对齐，失败页为 0）
          'engine':        str,         # 如 'rapidocr-onnxruntime 1.2.3'
          'elapsed_sec':   float,       # 识别总耗时（秒）
          'suspect_marks': List[str],   # ★/分值/单位 等需人工复核的线索（最多 20 条）
          'workers':       int,         # 实际使用的并行度（1 = 串行；便于上层披露）
        }

    Raises:
        RuntimeError: 未安装 OCR 引擎（消息含安装指引）或 PDF 不可读。
        单页识别失败**不会**中断整本，只记入 failed_pages。
    """
    w = _DEFAULT_OCR_WORKERS if workers is None else int(workers)
    if w > 1 and _pool_viable():
        try:
            report = _ocr_pdf_pooled(path, dpi=dpi, max_pages=max_pages,
                                     progress=progress, workers=w)
            if report is not None:   # None = 页数不足阈值，落到下面的串行
                return report
        except Exception as exc:  # noqa: BLE001 — 池级故障（worker 段错误等）
            # 整本**回退串行重跑**：丢弃池里已得结果重新算，保证"结果与串行一致"
            # 且绝不因并发基建故障中断整本。比逐页标失败更保守。
            log.warning('OCR 并行不可用（%s）：整本回退串行重跑', exc)
    return _ocr_pdf_serial(path, dpi=dpi, max_pages=max_pages, progress=progress)


def _ocr_pdf_serial(path: str, *, dpi: int = 200, max_pages: int = 0,
                    progress: Optional[Callable[[int, int, bool], None]] = None) -> Dict[str, Any]:
    """串行识别（v10.1.1 的原始实现，行为一字未改）。"""
    engine = _load_engine()
    t0 = time.time()
    blocks: List[str] = []
    per_page_chars: List[int] = []
    failed_pages: List[int] = []
    suspect_marks: List[str] = []
    ok_pages = 0

    limit = int(max_pages) if max_pages and max_pages > 0 else 0

    with _PageSource(path, dpi) as src:
        total_in_pdf = len(src)
        total = min(total_in_pdf, limit) if limit else total_in_pdf
        for page_no, image in src:
            if limit and page_no > limit:
                break
            try:
                lines = [t for t, _score in engine.run(image)]
            except Exception:  # noqa: BLE001 — 单页失败不中断整本
                failed_pages.append(page_no)
                per_page_chars.append(0)
                if progress:
                    _safe_progress(progress, page_no, total, False)
                continue

            ok_pages += 1
            per_page_chars.append(sum(len(x) for x in lines))
            blocks.append(_PAGE_MARK_FMT.format(page=page_no))
            for line in lines:
                blocks.append(line)
                _collect_suspects(line, page_no, suspect_marks)
            if progress:
                _safe_progress(progress, page_no, total, True)

    return {
        'blocks': blocks,
        'pages': len(per_page_chars),
        'ok_pages': ok_pages,
        'failed_pages': failed_pages,
        'per_page_chars': per_page_chars,
        'engine': getattr(engine, 'name', 'rapidocr-onnxruntime'),
        'elapsed_sec': round(time.time() - t0, 2),
        'suspect_marks': suspect_marks,
        'workers': 1,
    }


def _ocr_pdf_pooled(path: str, *, dpi: int, max_pages: int,
                    progress: Optional[Callable[[int, int, bool], None]],
                    workers: int) -> Optional[Dict[str, Any]]:
    """进程池并行识别；**结果与 `_ocr_pdf_serial` 逐项一致**。

    父进程负责：懒渲染页图（每次只持有一页）→ 派活 → 按**派发顺序**组装结果。
    子进程负责：加载自己那份模型（缓存）→ 识别一页。

    内存护栏：在途 future 数上限 `workers * _MAX_PENDING_FACTOR`。若不设上限，
    父进程会把整本页图（A4@200dpi ≈ 11.6MB/页 × 120 页 ≈ 1.4GB）一次性堆进队列。

    Returns:
        报告 dict；页数 < `_POOL_MIN_PAGES` 时返回 None（调用方改走串行）。
    """
    from concurrent.futures import FIRST_COMPLETED, wait

    t0 = time.time()
    with _PageSource(path, dpi) as src:
        total_in_pdf = len(src)
        limit = int(max_pages) if max_pages and max_pages > 0 else 0
        total = min(total_in_pdf, limit) if limit else total_in_pdf
        if total < _POOL_MIN_PAGES:
            return None

        order: List[int] = []                      # 派发顺序 == 串行的处理顺序（真实 PDF 即 1..N）
        got_lines: Dict[int, List[str]] = {}
        failed: List[int] = []
        engine_name = ''
        pending: Dict[Any, int] = {}
        max_pending = max(2, workers * _MAX_PENDING_FACTOR)
        ex = _make_executor(workers)
        try:
            for page_no, image in src:
                if limit and page_no > limit:
                    break
                order.append(page_no)
                pending[ex.submit(_ocr_one_page, (page_no, image))] = page_no
                if len(pending) >= max_pending:
                    done, _ = wait(list(pending), return_when=FIRST_COMPLETED)
                    engine_name = _gather_done(done, pending, got_lines, failed,
                                               progress, total) or engine_name
            while pending:                          # 收尾：清空剩余在途
                done, _ = wait(list(pending), return_when=FIRST_COMPLETED)
                engine_name = _gather_done(done, pending, got_lines, failed,
                                           progress, total) or engine_name
        finally:
            ex.shutdown(wait=True, cancel_futures=True)

    # ── 组装：严格按派发顺序（= 串行的顺序），故 per_page_chars / blocks 逐项对齐 ──
    failed_set = set(failed)
    blocks: List[str] = []
    per_page_chars: List[int] = []
    suspect_marks: List[str] = []
    ok_pages = 0
    for page_no in order:
        if page_no in failed_set:      # 失败页：记 0、不进 blocks（与串行同）
            per_page_chars.append(0)
            continue
        lines = got_lines.get(page_no, [])
        ok_pages += 1
        per_page_chars.append(sum(len(x) for x in lines))
        blocks.append(_PAGE_MARK_FMT.format(page=page_no))
        for line in lines:
            blocks.append(line)
            _collect_suspects(line, page_no, suspect_marks)

    return {
        'blocks': blocks,
        'pages': len(per_page_chars),
        'ok_pages': ok_pages,
        'failed_pages': sorted(failed),          # 串行天然升序，这里显式对齐
        'per_page_chars': per_page_chars,
        'engine': engine_name or 'rapidocr-onnxruntime',
        'elapsed_sec': round(time.time() - t0, 2),
        'suspect_marks': suspect_marks,
        'workers': workers,
    }


def _gather_done(done: Any, pending: Dict[Any, int], got_lines: Dict[int, List[str]],
                 failed: List[int],
                 progress: Optional[Callable[[int, int, bool], None]],
                 total: int) -> str:
    """收一批已完成的 future：登记结果 + 按**完成顺序**触发进度回调。

    Returns: 本批里拿到的引擎名（取不到则空串）。
    """
    engine_name = ''
    from concurrent.futures.process import BrokenProcessPool

    for fut in done:
        page_no = pending.pop(fut)
        try:
            pno, lines, err, name = fut.result()
        except BrokenProcessPool:
            # 子进程死亡（段错误/OOM）会让整池失效 —— 这不是"单页失败"，
            # 抛给上层整本回退串行重跑，而不是把在跑的页都标失败。
            raise
        except Exception as exc:  # noqa: BLE001 — 结果反序列化失败等：按该页失败处理
            pno, lines, err, name = page_no, [], f'{type(exc).__name__}: {exc}', ''
        if err:
            failed.append(pno)
            if progress:
                _safe_progress(progress, pno, total, False)
            continue
        got_lines[pno] = lines
        if name:
            engine_name = name
        if progress:
            _safe_progress(progress, pno, total, True)
    return engine_name


def _safe_progress(cb: Callable[[int, int, bool], None], page_no: int, total: int, ok: bool) -> None:
    """进度回调失败不得影响识别主流程。"""
    try:
        cb(page_no, total, ok)
    except Exception:  # noqa: BLE001
        pass


# ── 关键页判定与"未识别页"阻断（v10.1.2，OCR 方案 §3 降级链）────────────
# 为什么需要它：扫描件里"评分表/废标红线/资格要求"这三类内容直接决定标书骨架，
# 它们所在的页一旦没识别出来，硬跑只会得到一份没有骨架的废稿 —— 比报错更糟。
#
# ⚠️ 循环依赖（本任务的核心难点）：要判定某页是不是关键页，先得有它的文本；
#    而"关键页识别失败"恰恰意味着它**没有文本**。所以判定**完全不以关键页集合 K 为条件**，
#    只看"有多少页没拿到内容"这个可观测量。规则如下（**按序**，命中即停）：
#      ① 存在未识别页 且 占比 > 阈值(20%) → **停止（不论 K 是否为空）**：
#         若 K 非空 → 文件确实含评分/红线/资格内容，而这些页恰恰读不出来；
#         若 K 为空 → 也不能放行："没找到"只说明**读到的页里**没有，读不到的页里有没有，
#         没有文本就无从判断。**「K 为空」不是放行理由。**
#      ② 占比 > 硬上限(50%) → **停止（更重的一档）**：
#         读到的不到一半，"这份文件是否完整"本身就不成立。用户拿到的会是
#         「大半内容没读到、却看起来完整」的稿子，这比直接报错更糟。
#         ② 是 ① 的子集，单独留一档只是为了文案能说清"严重到什么程度"。
#      ③ 未触发 ①② → 继续。若存在未识别页，披露里必须**逐页列出**并写明
#         "无法判断这些页是否含评分/红线内容"；没有未识别页 → 正常（零回归）。
#    K 只用来把文案说得更准（① 里点名"第 X 页疑似评分表"，K 空时说明"没找到但也不能放行"），
#    **绝不参与停/不停的判定** —— 原则：**未识别页没有文本，你无法证明它不关键。**
#
# "未识别页"包含两类（都有实测依据）：
#   a) `failed_pages`：引擎抛异常（如缺依赖、图坏了）；
#   b) **`per_page_chars == 0` 的页**：引擎没报错但一个字都没读出来 ——
#      这才是坏扫描件在真实世界里的主要失败形态（RapidOCR 对模糊/倾斜页不抛异常，
#      只是返回空框）。故二者并集才是"这一页没拿到内容"。
#   注意阈值的另一面：招标文件里的**空白页/分隔页**同样会落进 (b)，
#   它们不是缺陷 —— 20% 这个量级足以把"个别空白页"与"大面积读不出来"分开。
_CRITICAL_PAGE_KINDS: Tuple[Tuple[str, Tuple[str, ...]], ...] = (
    # 评分类
    ('评分', ('评分', '分值', '得分', '扣分', '评标办法', '综合评估')),
    # 红线类（★/☆ 会丢，所以同时收"废标/否决"这类文字线索，不能只靠符号）
    ('红线', ('废标', '无效投标', '投标无效', '否决', '★', '☆')),
    # 资格类
    ('资格', ('资格审查', '资质要求', '合格投标人', '投标人资格')),
)

_CRITICAL_PAGE_MAX_RATIO = 0.2   # 未识别页占比阈值（依据见交付报告"阈值来历"）
# 硬上限：比 ① 更重的一档，用于把"严重到什么程度"说清楚（读到的不到一半 → 完整性不成立）。
# 判定上它是 ①（占比 > 20%）的子集，不再单独决定停/不停，只决定**文案口径**。
# 取 0.5 而非更小：招标文件里的空白页/分隔页同样落进"0 字符"，20% 档已能吸收
# 个别空白页；一旦过半读不出来，还指望"剩下的能拼出可用骨架"就不现实了。
_CRITICAL_PAGE_HARD_RATIO = 0.5

# 页间标记的严格匹配：只认形如 [第3页] 的整行，避免把正文里碰巧带方括号的行当成分页
_PAGE_MARK_RE = re.compile(r'^\[第\s*(\d+)\s*页\]$')

# 阻断/披露文案。都留成常量，便于用例逐字钉住措辞（这类文案是给用户看的，不许随手改）。
# 五个"头部"各自开头一句就说明是停还是继续 + 页码 + 占比 + 阈值，绝不含糊。
_CRIT_STOP_HEAD = (
    "[阻断] 扫描件识别有 {n} 页没读出内容（第 {pages} 页，占 {pct}，超过阈值 {thr}）。\n"
    "        这份文件**确实含**评分/红线/资格内容（第 {k} 页命中「{kinds}」），\n"
    "        但这 {n} 页没有文本，**无法证明**它们不含评分标准或废标红线 ——\n"
    "        大片页识别不出来时，「不知道有没有丢关键内容」本身就是不可交付状态，故停止生成。\n"
)
_CRIT_STOP_HEAD_NO_K = (
    "[阻断] 扫描件识别有 {n} 页没读出内容（第 {pages} 页，占 {pct}，超过阈值 {thr}）。\n"
    "        识别成功的页里**没有发现**评分/红线/资格内容，但这**不能说明整份文件没有** ——\n"
    "        没读出来的这几页究竟是不是评分表或废标红线所在，**没有文本就无从判断**。\n"
    "        「没找到」不是放行理由，故停止生成。\n"
)
_CRIT_STOP_HEAD_BLIND = (
    "[阻断] 扫描件识别有 {n} 页没读出内容（第 {pages} 页，占 {pct}，超过硬上限 {cap}）。\n"
    "        读到的内容不到一半，这份文件**没法当作完整招标文件使用** ——\n"
    "        没读出来的 {n} 页里究竟有什么（评分表？废标红线？资格要求？）我们无从判断，\n"
    "        硬生成只会得到一份「缺了大半、却看起来完整」的标书，比直接报错更糟，故停止生成。\n"
)
_CRIT_STOP_BLIND_K_NOTE = (
    "        另：识别成功的页里还命中「{kinds}」（第 {k} 页），更说明关键内容就在附近。\n"
)
_CRIT_ACTIONS = (
    "        请任选一种处理后重跑：\n"
    "        ① 单独提供第 {pages} 页的清晰截图或文本版；\n"
    "        ② 用扫描软件自带的「识别文字」把整份转成**可选中文本**的 PDF；\n"
    "        ③ 若第 {pages} 页确认是空白页/与本项目无关，请先把它从 PDF 里删掉再重跑。"
)
_CRIT_WARN_HEAD = (
    "[OCR 风险] 有 {n} 页没读出内容（第 {pages} 页，占 {pct}，未超阈值 {thr}），继续生成。\n"
    "        这些页没有文本，**无法判断**它们是否含评分标准/废标红线/资格要求 ——\n"
    "        请对照原扫描件人工核对第 {pages} 页后再使用本标书。"
)
_CRIT_HIGH_RISK_HEAD = (
    "[OCR 风险] 有 {n} 页没读出内容（第 {pages} 页，占 {pct}，未超阈值 {thr}），继续生成。\n"
    "        注意：识别成功的页里**没有发现**评分/红线/资格内容，关键内容可能整块落在\n"
    "        没识别出来的页上；请务必人工核对第 {pages} 页，确认没有漏掉评分表或废标红线。"
)


def _split_pages_from_blocks(blocks: Any) -> Dict[int, List[str]]:
    """把扁平的 `blocks` 还原成 {页号: [文本行]}（靠 `[第N页]` 标记切页）。

    标记是渲染侧插入的（见 `_PAGE_MARK_FMT`），用它才能把"关键词出现在哪一页"定位出来。
    标记之前的行（异常输入）直接丢弃，不猜。
    """
    out: Dict[int, List[str]] = {}
    cur: Optional[int] = None
    for raw in blocks or []:
        text = str(raw)
        m = _PAGE_MARK_RE.match(text.strip())
        if m:
            cur = int(m.group(1))
            out.setdefault(cur, [])
            continue
        if cur is not None:
            out[cur].append(text)
    return out


def _critical_kinds_of(text: str) -> Dict[str, List[str]]:
    """返回该页命中的关键内容类别 → 命中的词（空 dict = 这页不关键）。"""
    hits: Dict[str, List[str]] = {}
    for kind, words in _CRITICAL_PAGE_KINDS:
        got = [w for w in words if w in text]
        if got:
            hits[kind] = got
    return hits


def _fmt_pages(pages: List[int]) -> str:
    return '、'.join(str(p) for p in pages)


def critical_page_report(ocr_report: Optional[Dict[str, Any]], *,
                         max_ratio: float = _CRITICAL_PAGE_MAX_RATIO) -> Dict[str, Any]:
    """判定 OCR 结果里"关键页是否可能丢失"，给出停/不停与可操作文案。

    这是 OCR 方案 §3 降级链（**关键页失败 → 停止生成**）的落地实现，纯函数、无副作用，
    便于上层（CLI / stage）在任何拿到 `ocr_pdf` 报告的地方调用。

    Args:
        ocr_report: `ocr_pdf(...)` 的返回；None/空 dict 表示没走 OCR（→ 一律不停）。
        max_ratio: 未识别页占比阈值，默认 `_CRITICAL_PAGE_MAX_RATIO`（0.2）。

    Returns:
        {
          'pages': int,                    # 尝试识别的总页数
          'critical_pages': List[int],     # K：识别成功且命中评分/红线/资格的页（升序）
          'critical_kinds': {类别: [页号]},  # 便于文案说清"命中了什么"
          'engine_failed_pages': List[int],  # 引擎抛异常的页
          'empty_pages': List[int],        # 引擎没报错但一个字没读出来的页
          'unreadable_pages': List[int],   # 上两者并集（升序）= "这一页没拿到内容"
          'unreadable_ratio': float,       # 占比（0~1）
          'threshold': float,              # 本次用的占比阈值（默认 0.2）
          'hard_ratio': float,             # ① 的更重一档（默认 0.5，只决定文案口径）
          'stop': bool,                    # True = 必须停止生成
          'stop_by': str,                  # 停止依据：'' | 'critical_ratio' | 'blind_ratio' | 'hard_ratio'
          'reason': str,                   # 停止原因（不停时为 ''）
          'message': str,                  # 直接可打印的披露/阻断文案（无未识别页时为 ''）
        }

    判定规则（**不以关键页集合 K 为条件**，只看"有多少页没拿到内容"）：
        ① `存在未识别页 且 占比 > 阈值(20%)` → **停止**（stop_by='critical_ratio' / 'blind_ratio'）
           —— **不论 K 是否为空**：未识别页没有文本，无法证明它不含评分表/废标红线，
           「识别成功的页里没找到」不是放行理由。
        ② `占比 > 硬上限(50%)` → **停止**（stop_by='hard_ratio'）
           —— ① 的更重一档，单独留档只为把"严重到什么程度"说清楚。
        ③ 未触发 ①② → 继续；有未识别页则披露页码 + "无法判断…"（K 空时口径更强调"没找到≠不存在"）
        K 只用于把提示说得更准（点名疑似评分表所在页），**绝不参与停/不停的判定**。
    """
    rep = ocr_report or {}
    ratio_limit = float(max_ratio)
    if not (0.0 < ratio_limit <= 1.0):     # 非法阈值不许静默生效，退回默认
        ratio_limit = _CRITICAL_PAGE_MAX_RATIO

    pages_by_no = _split_pages_from_blocks(rep.get('blocks'))

    chars = list(rep.get('per_page_chars') or [])
    engine_failed = sorted({int(p) for p in (rep.get('failed_pages') or [])})

    if chars:
        total = int(rep.get('pages') or len(chars))
        empty = sorted(p for p, c in enumerate(chars, 1) if not c and p not in engine_failed)
    else:
        # 容忍缺字段：总页数优先取显式值，其次取出现过的最大的页号
        total = int(rep.get('pages') or (max(pages_by_no) if pages_by_no else 0))
        with_text = set(pages_by_no)
        empty = sorted(p for p in range(1, total + 1)
                       if p not in with_text and p not in engine_failed)

    # 越界页号（异常报告）不计入：否则占比会算成 >100%，把一个坏字段放大成"停止生成"
    if total > 0:
        engine_failed = [p for p in engine_failed if 1 <= p <= total]

    unreadable = sorted(set(engine_failed) | set(empty))

    kinds_hits: Dict[str, List[int]] = {}
    for page_no, lines in pages_by_no.items():
        if page_no in unreadable:
            continue
        for kind, _words in _critical_kinds_of('\n'.join(lines)).items():
            kinds_hits.setdefault(kind, []).append(page_no)
    for kind in kinds_hits:
        kinds_hits[kind] = sorted(set(kinds_hits[kind]))
    critical_pages = sorted({p for ps in kinds_hits.values() for p in ps})

    ratio = len(unreadable) / total if total else 0.0
    # 硬上限不得弱于可配阈值（调用方显式抬高阈值时，整体口径仍要一致生效）
    hard_limit = max(ratio_limit, _CRITICAL_PAGE_HARD_RATIO)

    stop_by = ''
    if ratio > hard_limit:
        stop_by = 'hard_ratio'                       # ② 读到的不到一半（① 的更重一档）
    elif unreadable and ratio > ratio_limit:
        # ① 超阈值即停，**与 K 是否为空无关**：未识别页没有文本 → 无法证明它不关键，
        #    故"识别成功的页里没找到关键内容"不能作为放行理由。
        stop_by = 'critical_ratio' if critical_pages else 'blind_ratio'
    stop = bool(stop_by)

    reason = ''
    message = ''
    if unreadable:
        kind_txt = '、'.join(f'{k}（{_fmt_pages(v)} 页）' for k, v in sorted(kinds_hits.items()))
        common = dict(n=len(unreadable), pages=_fmt_pages(unreadable),
                      pct=f'{ratio:.0%}', thr=f'{ratio_limit:.0%}',
                      cap=f'{hard_limit:.0%}',
                      k=_fmt_pages(critical_pages), kinds=kind_txt)
        if stop_by == 'hard_ratio':
            # 理由与 ① 明确区分：不是"命中关键内容"，而是"读到的太少，无法信任"
            reason = f'未识别页占比超过硬上限 {hard_limit:.0%}（读到的内容太少，不可交付）'
            message = _CRIT_STOP_HEAD_BLIND.format(**common)
            if critical_pages:
                message += _CRIT_STOP_BLIND_K_NOTE.format(**common)
            message += _CRIT_ACTIONS.format(**common)
        elif stop_by == 'critical_ratio':
            reason = '未识别页占比超阈，且文件确实含评分/红线/资格内容（无法排除关键内容丢失）'
            message = _CRIT_STOP_HEAD.format(**common) + _CRIT_ACTIONS.format(**common)
        elif stop_by == 'blind_ratio':
            reason = '未识别页占比超阈；识别成功的页里未发现关键内容，但无法排除关键内容就在未识别页上'
            message = _CRIT_STOP_HEAD_NO_K.format(**common) + _CRIT_ACTIONS.format(**common)
        elif critical_pages:
            message = _CRIT_WARN_HEAD.format(**common)
        else:
            message = _CRIT_HIGH_RISK_HEAD.format(**common)

    return {
        'pages': total,
        'critical_pages': critical_pages,
        'critical_kinds': {k: kinds_hits[k] for k in sorted(kinds_hits)},
        'engine_failed_pages': engine_failed,
        'empty_pages': empty,
        'unreadable_pages': unreadable,
        'unreadable_ratio': round(ratio, 4),
        'threshold': ratio_limit,
        'hard_ratio': hard_limit,
        'stop': stop,
        'stop_by': stop_by,
        'reason': reason,
        'message': message,
    }
