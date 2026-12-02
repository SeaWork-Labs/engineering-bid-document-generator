# -*- coding: utf-8 -*-
"""页数实测通道与标定样本库（从 `generator.py` 拆出，P2-2 增量第一步）。

## 为什么单独成模块

这 100 多行原本是 `generator.py`（2311 行）开头的一段模块级代码，与"章节怎么生成"
毫无关系，只服务一件事：**把 Word 实测页数取回来、并把每次实测记成标定样本**。
拆出来以后 `generator.py` 只管生成流程，这里只管"尺子"。

## 关于子进程：不是"必须"，而是"值得"

拆出来时顺手更正了一处**已失效的论证**。原注释写：

> 「`page_metrics` 有进程级单文档护栏，第 2 次调用直接返回 None，所以必须起子进程」

那个护栏在 v11.1（P1-6）已被修正——实测证明**正确 Close+Quit 后同进程可以连测多份**
（连测 3 次均成功）。旧护栏是早期实现没正确收尾留下的假结论，它会让"补偿后复测"
这一环永远静默跳过。

现在仍用子进程，理由换成了三条**确实成立**的：

1. **崩溃隔离**：Word 自动化偶发 COM 崩/RPC 断，子进程崩了父进程仍能继续出报告；
2. **超时保护**：`subprocess.run(timeout=…)` 能硬杀，同进程调用没法打断；
3. **不污染调用栈**：父进程的 COM 状态不被这次测量改写，
   生成之后同进程再跑 `pre_delivery_check`（第 1 项就是 COM 实测）不受影响。

## 样本库

`data/page_calibration_samples.json`，每次实测追加一条（target/actual/chars/…）。
用途：把 n=1 的页容标定逐步补成 n≥3 —— 单样本标定一换版式就过期。
"""
from __future__ import annotations

import json
import logging
import os
import statistics
import subprocess
import sys
from typing import Dict, List, Optional, Tuple

log = logging.getLogger(__name__)

#: 偏差率阈值（|实测-目标|/目标）；超过即触发补偿与告警
PAGE_CLOSURE_TOLERANCE = 0.15

#: 标定样本库路径（仓库 data/ 下）
CALIBRATION_SAMPLES_PATH = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "data", "page_calibration_samples.json",
)

#: 子进程取页数的脚本（每次实测起一个子进程，理由见模块 docstring）
_MEASURE_CHILD_CODE = r'''
import json, sys
sys.path.insert(0, sys.argv[1])
import page_metrics
n, reason = page_metrics.real_page_count_with_reason(sys.argv[2])
sys.stdout.write(json.dumps({"pages": n, "reason": reason}, ensure_ascii=False))
'''


def measure_real_pages_isolated(
    docx_path, timeout: int = 300
) -> Tuple[Optional[int], str]:
    """在**独立子进程**里取 Word 实测页数 → ``(页数 | None, 原因)``；绝不抛异常。

    取不到一律返回 ``(None, 原因)``，由调用方记 `UNMEASURED`，
    **绝不用估算值顶替**（那是本项目反复踩过的假绿灯）。

    为什么走子进程，见模块 docstring 的三条理由（崩溃隔离 / 超时 / 不污染调用栈）。
    """
    try:
        p = os.path.abspath(str(docx_path))
    except Exception as exc:  # noqa: BLE001
        return None, f"路径无效：{type(exc).__name__}"
    if not os.path.isfile(p):
        return None, "文件不存在"

    root = os.path.dirname(os.path.abspath(__file__))
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    try:
        proc = subprocess.run(
            [sys.executable, "-c", _MEASURE_CHILD_CODE, root, p],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=timeout, env=env, cwd=root,
        )
    except subprocess.TimeoutExpired:
        return None, f"子进程取页数超时（>{timeout}s）"
    except Exception as exc:  # noqa: BLE001
        return None, f"子进程启动失败：{type(exc).__name__}"

    out = (proc.stdout or "").strip()
    line = out.splitlines()[-1] if out else ""
    try:
        payload = json.loads(line)
    except Exception:  # noqa: BLE001
        err = (proc.stderr or "").strip().replace("\n", " ")[:200]
        return None, f"子进程无有效输出（rc={proc.returncode}）：{err or '空'}"
    pages = payload.get("pages")
    reason = str(payload.get("reason") or "")
    if pages is None:
        return None, reason or "子进程未取到页数"
    try:
        n = int(pages)
    except Exception:  # noqa: BLE001
        return None, f"子进程返回非法页数：{pages!r}"
    return (n, "") if n > 0 else (None, f"Word 实测页数为 {n}（疑似异常值）")


def _load_calibration_samples(path: Optional[str] = None) -> List[Dict]:
    """读标定样本库（JSON 数组）；文件缺失/损坏 → 空列表（不阻断生成）。"""
    path = os.fspath(path or CALIBRATION_SAMPLES_PATH)
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
    except FileNotFoundError:
        return []
    except Exception as exc:  # noqa: BLE001
        log.warning("标定样本库无法读取（%s）：本次按空库继续，原文件未覆盖", exc)
        return []
    if isinstance(data, dict):
        data = data.get("samples") or []
    return [s for s in data if isinstance(s, dict)] if isinstance(data, list) else []


def _append_calibration_sample(record: Dict, path: Optional[str] = None) -> bool:
    """把一次实测追加进标定样本库；失败只告警（标定数据缺失不得阻断交付）。"""
    path = os.fspath(path or CALIBRATION_SAMPLES_PATH)
    try:
        samples = _load_calibration_samples(path)
        samples.append(record)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(samples, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)      # 原子替换：避免写一半把历史样本库弄坏
        return True
    except Exception as exc:  # noqa: BLE001
        log.warning("标定样本写入失败（已忽略）：%s", exc)
        return False


#: 一个档位至少要有这么多条实测，才算"可查表"（n=1 只能当起点）
MIN_CALIBRATION_SAMPLES = 3
#: R² 低于此值说明样本太杂（版式/类型混在一起），结论不可信，回退常量
MIN_CALIBRATION_R2 = 0.6


def fit_model(samples: List[Dict], style_key: Optional[str] = None) -> Optional[Dict]:
    """最小二乘拟合 ``正文字符 = k × 页数 + b``，返回边际密度与固定开销。

    Args:
        samples: 标定样本（每条含 ``actual`` / ``chars`` / ``style``）
        style_key: 只统计该版式档位的样本；``None`` 表示不分档（全量）。

    ## 为什么必须分档（2026-10-27 审计后补）

    明标（`NormalFormatter`，1.5 倍行距）与暗标（`DarkFormatter`，14pt/固定 19 磅）
    两种版式每页装字量差近一倍。混在一起拟合，得到的既不是明标也不是暗标的密度，
    两边算出来都错。历史上样本的 `style` 一律写成 `dark_19pt`，其实跑的是明标 ——
    **标注错了比不标更糟**，所以现在由生成端按实际 formatter 写入 `style`。

    ## 为什么"字符/页"的中位数不能用

    实测样本按规模分层后差得离谱（本机 99 条）：页数 0–60 中位 **172**，60–120 中位 **435**。
    原因：封面、目录、附表、分页空白是**固定开销**，小文档里占比极高。

    改用线性模型 ``chars = k × pages + b``：
    - ``k``（slope）：**边际密度**，每多一页多装多少正文字 —— 稳定的版式属性
    - ``b``（intercept）：固定开销（负数）
    - ``fixed_pages = -b / k``
    """
    xs: List[float] = []
    ys: List[float] = []
    for s in samples:
        if style_key is not None and str(s.get("style") or "") != style_key:
            continue
        try:
            pages = float(s.get("actual") or 0)
            # ⚠️ 必须把表格字符算进来（2026-10-27 修正口径）。
            # 样本记录里本来就存了 `density = (chars + table_chars) / actual`，
            # 但这里早期只取 `chars` —— 而技术标里表格占比不小（附表/参数表），
            # 漏掉会导致密度被低估约 28%，预算随之偏低 → 生成量不够 → 实测页数远低于目标。
            chars = float(s.get("chars") or 0) + float(s.get("table_chars") or 0)
        except (TypeError, ValueError):
            continue
        if pages > 0 and chars > 0:
            xs.append(pages)
            ys.append(chars)
    if len(xs) < MIN_CALIBRATION_SAMPLES:
        return None

    n = len(xs)
    mx = sum(xs) / n
    my = sum(ys) / n
    var = sum((x - mx) ** 2 for x in xs)
    if var <= 0:
        return None
    k = sum((x - mx) * (y - my) for x, y in zip(xs, ys)) / var
    b = my - k * mx
    if k <= 0:
        return None

    ss_tot = sum((y - my) ** 2 for y in ys)
    ss_res = sum((y - (k * x + b)) ** 2 for x, y in zip(xs, ys))
    r2 = 1 - ss_res / ss_tot if ss_tot > 0 else 0.0

    return {
        "n": n,
        "slope": round(k, 1),
        "intercept": round(b, 1),
        "fixed_pages": round(-b / k, 1) if k else None,
        "r2": round(r2, 3),
        "pages_range": [int(min(xs)), int(max(xs))],
    }


def marginal_density(path: Optional[str] = None, style_key: Optional[str] = None) -> Optional[float]:
    """**实测**的边际密度（字/页）；样本不足或拟合太差时返回 ``None``。

    ``style_key`` 用于按版式档位分档统计（明标 / 暗标密度差近一倍，不可混算）。
    """
    model = fit_model(_load_calibration_samples(path), style_key=style_key)
    if not model or model["n"] < MIN_CALIBRATION_SAMPLES:
        return None
    if model["r2"] < MIN_CALIBRATION_R2:
        return None
    slope = model.get("slope")
    return float(slope) if slope and slope > 0 else None


def body_marginal_density(body_chars, table_chars, pages, fixed_pages) -> float:
    """**正文边际密度**（字/页）：补一页正文要写多少字。

    为什么不能用「(正文+表格) ÷ 总页数」这个平均值（2026-10-27 审计）：

    表格、固定附录（12 页）、封面+目录这几块页数**不随补写增长**。把它们放进分母，
    得到的是整份文档的平均密度（60 页档实测 **548 字/页**），而真正补写一段正文、
    页面被推下去一页的成本是**正文页密度**（同批实测 **596~903 字/页**）。
    两者差 1.5~1.6 倍，于是闭环两头都错：

    | 方向 | 用平均值算 | 实际 | 结果 |
    |---|---|---|---|
    | 不足（53 页 → 目标 60） | 补 7×548 ≈ 3.8k 字 | 要 7×763 ≈ 5.3k 字 | 只补到 **57 页**，差 2 页判 FAIL |
    | 超出（78 页 → 目标 60） | 削 18×548 ≈ 9.9k 字 | 要削 18×763 ≈ 13.7k 字 | 削完仍 **76 页**，压不回窗口 |

    这就是「60 页档怎么都落不进 [59, 63]」的直接原因 —— 补偿量系统性偏小，
    外层迭代只能靠"放大目标页数"硬冲，于是 53 → 68 → 78 一路冲出上限。

    Args:
        body_chars: 正文字符数（不含表格）
        table_chars: 表格字符数（只用于兜底口径，不参与分母）
        pages: 本次实测总页数
        fixed_pages: **不随补写增长**的页数（附表 + 固定附录 + 封面/目录）

    Returns:
        字/页；输入不成立时回退「整份文档平均密度」，再不行给 1.0（不抛异常）。
    """
    try:
        pages = int(pages)
        body = int(body_chars)
        fixed = max(0, int(fixed_pages or 0))
    except (TypeError, ValueError):
        return 1.0
    if pages <= 0:
        return 1.0
    grow_pages = pages - fixed
    if grow_pages < max(1, int(pages * 0.25)):
        # 固定开销估算得比实测页数还大、或占比高到不合理（>75%）→ 说明这份产物的
        # 固定页数估算与实测页数对不上（例如刚渲染完附表还没分页）。
        # 此时按正文摊会把密度吹成天文数字，退到整份文档平均：
        # 方向正确、量级有界，且绝不除零。
        total = body + int(table_chars or 0)
        return max(1.0, float(total) / pages) if total > 0 else 1.0
    return max(1.0, float(body) / grow_pages)


def count_docx_chars(path) -> int:
    """数 docx 的正文+表格字符数（XML 口径，**不重复计合并单元格**）。

    为什么不用 python-docx 遍历 `table.rows/cells`：合并单元格会被重复计数
    （本机实测差 62 字符）。直接解压 `word/document.xml` 数 ``w:t`` 才准。

    正则必须写成 ``<w:t(?:\\s[^>]*)?>`` —— 写成 ``<w:t[^>]*>`` 会把
    `w:tbl` / `w:tc` / `w:tr` / `w:tab` 一起匹配，实测虚高 12 倍。
    """
    import re
    import zipfile

    try:
        with zipfile.ZipFile(str(path)) as z:
            xml = z.read("word/document.xml").decode("utf-8", "ignore")
    except Exception:  # noqa: BLE001 — 读不到就算 0，由调用方决定是否相信
        return 0
    return sum(len(m) for m in re.findall(r"<w:t(?:\s[^>]*)?>(.*?)</w:t>", xml))


def effective_chars_per_page(style_key: str = "dark_19pt") -> float:
    """**全仓唯一**的页容密度入口：优先该档实测，回退该档常量。

    为什么必须只有一个入口（2026-10-27 审计发现）：

    改过一轮之后，仓库里同时存在**三把尺子**：
        `generator._chars_per_page()`   → 实测边际密度（对）
        `base/renderer.py` 章节字数闸门 → 常量 974（错，且是预算的 1.79 倍）
        别处残留的 790                   → default 档（错）

    后果很隐蔽：**章节字数闸门长期不生效**（阈值比实际需要高 79%，永远不触发），
    而 `renderer.py` 的注释还写着"已统一到同一入口"——注释与事实相反，比没注释更糟。

    分档逻辑：先用该档实测；该档样本不足时，**回退到该档常量**（而不是别的档的实测值）——
    否则明标项目会拿到暗标的 974，暗标项目会拿到明标的 542，两种都会系统性错位。
    """
    measured = marginal_density(style_key=style_key)
    if measured:
        return measured
    try:
        from constants import chars_per_page

        return float(chars_per_page(style_key))
    except Exception:  # noqa: BLE001 — 常量不可用时给一个保守兜底
        return 790.0
