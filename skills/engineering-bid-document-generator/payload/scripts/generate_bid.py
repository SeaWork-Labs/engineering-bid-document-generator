# -*- coding: utf-8 -*-
"""一键生成工程标书 CLI。

用法：
    python scripts/generate_bid.py --tender-file 招标文件.docx --name 项目名 \
        --duration 300 --work-content "施工内容概述" \
        [--bid-type construction] [--target-pages 300] [--output 标书.docx]

流程：解析招标文件（硬闸门）→ 生成 → 自检报告。

退出码：0 成功 ｜ 1 失败 ｜ 2 解析失败 ｜ 3 未启 LLM 且超页数上限
        ｜ 6 扫描件（无文本层）且 OCR 未产出文本（未装 OCR 依赖 / 引擎不可用 / 识别失败）→ 阻断
        ｜ 7 OCR 已产出报告，但「未读出内容的页」占比超阈（>20%；>50% 为更重一档）→ 停止生成
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
_SCRIPT_DIR = Path(__file__).resolve().parent
if str(_SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPT_DIR))

import _package_shim  # noqa: E402,F401  包结构垫片，必须最先导入

# OCR 关键页门禁（2026-10-09 起随包分发，不再分版）。
# ⚠️ 这个 ImportError 守卫现在是**纯防御性**的：`pipeline/ocr_stage.py` 只依赖标准库
#    即可 import（rapidocr / pypdfium2 都是函数内延迟导入），因此缺 OCR **依赖**并不会
#    让本行 import 失败 —— 真正缺依赖时会在调用时报明确错误（提示安装 requirements-ocr.txt）。
#    保留守卫是为了模块万一缺失时静默降级为「无门禁」，而不是让整个 CLI 崩在启动期。
try:
    from pipeline.ocr_stage import critical_page_report as _ocr_critical_page_report
except ImportError:      # 防御：模块缺失时降级（不该发生，包完整性由打包自检把关）
    _ocr_critical_page_report = None

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")


def _estimate_pages(path: str):
    """粗估 docx 页数：返回 (引擎口径, 按字数口径, 版心模拟口径, 段落数, 表格数, 总字数)。

    引擎口径=段落数/25+表格*2（其填充段较短时低估真实页数）；
    按字数口径=总字数/650（仿宋12pt、行距28磅、首行缩进2字符的常规页容量）；
    版心模拟口径（P2-2）=按 A4 版心 154×247mm、正文 12pt、每行约 36.4 字逐段累计高度，
    最贴近 Word/WPS 实际页码（见 scripts/estimate_pages.py）。
    """
    paras = tables = chars = 0
    engine = char_est = physical = None
    try:
        from docx import Document

        doc = Document(path)
        paras = len(doc.paragraphs)
        tables = len(doc.tables)
        chars = (sum(len(p.text) for p in doc.paragraphs)
                 + sum(len(c.text) for t in doc.tables for r in t.rows for c in r.cells))
        engine = round(paras / 25 + tables * 2, 1)
        # ⚠️ 2026-09-13（T3-1）：原为 `chars / 650` 硬编码（T7 前的固定 28 磅口径）。
        # T7 把行距改为 1.5 倍后密度约 790 字/页，650 已过期。现走唯一入口
        # chars_per_page（暗标版式 = 本项目默认版式），与 generator 同尺子。
        from constants import chars_per_page
        char_est = round(chars / chars_per_page("dark_19pt"), 1)
    except Exception:
        pass
    try:  # P2-2: 版心模拟口径（独立容错，失败不影响其余口径）
        import estimate_pages

        physical = estimate_pages.estimate(path)[0]
    except Exception:
        physical = None
    return engine, char_est, physical, paras, tables, chars


def _repeat_threshold(target_pages: int) -> float:
    """P0-3: 成稿文本重复率告警阈值（按目标页数缩放）。

    20 页模板实测重复率约 0.063、300 页病态重复约 0.148；固定阈值会在
    长文档的正常模板重复上误报，故按页数线性抬升，但仍低于病态重复值。
    """
    if target_pages <= 0:
        return 0.10
    return min(0.14, 0.10 + max(0, target_pages - 100) * 0.0002)


# FIX-2(B)：无 LLM 时可交付的页数上限。超过此上限纯模板填充会产出
# 高重复率套话正文（实测 300 页重复率 0.1474、评分覆盖率 29.2%），
# 明确阻断比交付垃圾更负责。可用 --allow-no-llm-overrun 显式覆盖。
NO_LLM_PAGE_LIMIT = 200

# 扫描件 OCR 披露（v10.1.1）：措辞为**产品口径固定文案，请勿改字**。
# 实测 OCR 会丢 ★ 标记（13 个中最少剩 10 个）、误读甚至虚构分值（50→150）、
# 丢单位上标（㎡→m），必须显式提示人工复核，不做"已识别"即"已正确"的暗示。
OCR_DISCLOSURE = ("[提示] 本文档由扫描件识别而来：★星号条款、分值、单位可能有误，"
                  "请对照原件人工复核。")
OCR_SUSPECT_PREVIEW = 5     # 待复核线索最多展示条数


def _emit_ocr_disclosure(ocr_report: dict) -> None:
    """收尾披露：扫描件识别来源 + 待人工复核线索（措辞固定，不改写）。

    不给"已识别 = 已正确"的暗示：★ 标记会丢、分值可能被误读（实测 50→150）、
    单位上标会丢，这些必须由用户对照原件核对。
    """
    if not ocr_report:
        return
    print(f"\n{OCR_DISCLOSURE}")
    marks = ocr_report.get("suspect_marks") or []
    if marks:
        print(f"[复核线索] 共 {len(marks)} 处含 ★/分值/单位，"
              f"以下展示前 {min(len(marks), OCR_SUSPECT_PREVIEW)} 条：")
        for m in marks[:OCR_SUSPECT_PREVIEW]:
            print(f"  - {m}")
    failed = ocr_report.get("failed_pages") or []
    if failed:
        pages_txt = '、'.join(str(p) for p in failed)
        print(f"[复核线索] 有 {len(failed)} 页未识别成功（第{pages_txt}页）；"
              "若其中含评分类内容，评分覆盖率会偏低。")


def _fill_caps_for_target(t: int) -> dict:
    """按目标页数**线性**推导四个填充预算键（所有档位通用，不设门槛）。

    ## 为什么必须覆盖 60 档（2026-10-27）

    旧写法是 `if args.target_pages >= 100:` 才设这四个键 —— 60 档整块跳过，
    generator 落到默认 `per_chapter_fill_cap = 8`（段/章）。
    而 60 档的正文预算 ≈40 页 ÷ 13 章 ≈1,700 字/章 ≈ **9.4 段/章**，
    正好被 8 段截断：**按预算写也写不满**，实测只出 53 页。
    ≥100 档拿到 `4×target`（300 页时 1200 段），永远不设限 ——
    两条分支的差别就是"能不能写到预算"。

    另：迭代改目标时（超上限压回 / 不足补偿）也必须一起重算，
    否则第二轮用的还是第一轮的预算 —— 这是同一个门槛在 `_new_target` 上的残留。
    """
    t = max(1, int(t))
    return {
        "per_chapter_fill_cap": max(120, t * 4),
        "global_fill_cap": max(600, t * 30),
        "fill_para_per_page": 24 if t >= 200 else 20,
        "llm_fill_call_budget": max(80, min(200, t * 2 // 3)),
    }


def main() -> int:
    # ⚠️ v12.0.0：**不在这里默认设 `BIDGEN_NO_CALIB_WRITE`**（曾设过，已撤销）。
    #
    # 用户的要求是「让**测试/E2E** 默认启用」，不是「让所有生成都禁写」。
    # 标定样本是**产品特性**（累积后页数拟合更准）—— 若在 CLI 入口默认关闭，
    # 用户每次真实生成都攒不下样本，等于把这个特性偷偷废掉了。
    #
    # 正确分工：
    #   - 测试：`conftest.py`（仓库根）默认设 → 不污染仓库；
    #   - E2E：命令行前显式 `BIDGEN_NO_CALIB_WRITE=1 python scripts/generate_bid.py ...`；
    #   - 生产（用户真实跑）：不设 → 正常累积标定样本。
    ap = argparse.ArgumentParser(description="一键生成工程标书")
    ap.add_argument("--tender-file", required=False, help="招标文件路径（.docx/.pdf）")
    ap.add_argument("--name", default=None, help="项目名称（缺省自动从招标文件提取）")
    ap.add_argument("--duration", type=int, default=None, help="工期日历天（缺省自动提取）")
    ap.add_argument("--work-content", default="", help="施工/服务内容概述")
    ap.add_argument("--bid-type", choices=("construction", "service"), default=None,
                    help="工程类型（缺省自动判断）")
    ap.add_argument("--target-pages", type=int, default=200, help="目标页数（默认200）")
    ap.add_argument("--output", default=None, help="输出 docx 路径（默认 技术标书_<项目名>.docx）")
    ap.add_argument("--area", type=float, default=0.0, help="建筑面积（m²）")
    ap.add_argument("--structure-type", default="", help="结构类型，如 框架/剪力墙/装修")
    ap.add_argument("--quality-target", default="合格", help="质量目标（默认 合格）")
    ap.add_argument("--divisions", nargs="*", default=[], help="分部分项工程列表")
    ap.add_argument("--dark-bid", action="store_true", help="暗标模式（匿名化）")
    ap.add_argument("--no-llm", action="store_true", help="禁用 LLM 扩写（纯本地模板）")
    ap.add_argument("--allow-no-llm-overrun", action="store_true",
                    help="无 LLM 且页数超过可交付上限时仍继续生成（默认阻断；仅自用/调试）")
    ap.add_argument("--strict", action="store_true",
                    help="严格模式：无 LLM 且重复率超阈值时阻断（退出码非 0）")
    ap.add_argument("--llm-workers", type=int, default=1,
                    help="LLM 扩写并发线程数（默认1=串行；提速需配合调高 llm_config rpm）")
    ap.add_argument("--parse-cache", default=None,
                    help="解析结果缓存 JSON 路径（存在则直接复用，避免重复解析）")
    ap.add_argument("--user-context", default=None, help="企业知识库 JSON 路径（默认 data/user_knowledge_base.json）")
    ap.add_argument("--allow-fallback", action="store_true", help="解析为空时仍继续生成（不推荐）")
    ap.add_argument("--non-interactive", action="store_true", help="跳过交互式提问（自动化/批量场景）")
    ap.add_argument("--json", action="store_true", help="输出 JSON 结果")
    # 专业模式：单独设置 API 凭据（落盘 data/llm_config.json），配一次后全自动高质量直连
    ap.add_argument("--set-llm", action="store_true",
                    help="配置 LLM API 凭据后退出（专业模式）。配合 --llm-api-key/--llm-base-url/--llm-model")
    ap.add_argument("--llm-api-key", default=None, help="API Key（--set-llm 时使用）")
    ap.add_argument("--llm-base-url", default=None, help="API Base URL（--set-llm 时使用，OpenAI 兼容端点）")
    ap.add_argument("--llm-model", default=None, help="模型名（--set-llm 时使用）")
    ap.add_argument("--llm-backend", choices=("cloud", "local"), default=None,
                    help="后端类型：cloud=云端 API（出网脱敏）/ local=本机 vLLM/Ollama（默认 cloud）")
    # 安全整改（v11.1）：复用本机他方凭据（~/.codex/config.toml、OPENAI_*）必须显式授权。
    # 默认关闭——等价于设置环境变量 BIDGEN_ALLOW_AUTO_CRED=1；本技能专属 BIDGEN_LLM_* 不受此限。
    ap.add_argument("--allow-auto-cred", action="store_true",
                    help="显式授权复用本机他方凭据（Codex/OPENAI_*）发模型请求；默认关闭。"
                         "等同于设置环境变量 BIDGEN_ALLOW_AUTO_CRED=1")
    args = ap.parse_args()

    # 显式授权开关传递：把 CLI 意图固化到环境变量，供 load_llm_config() 读取。
    if args.allow_auto_cred:
        os.environ["BIDGEN_ALLOW_AUTO_CRED"] = "1"

    # ---- 0a) --set-llm：单独设置 API 凭据（专业模式配置入口，配置后直接退出）----
    if args.set_llm:
        from bid_core.llm_client import write_llm_config
        _cfg_path = str(ROOT / "data" / "llm_config.json")
        _backend = args.llm_backend or "cloud"
        _path = write_llm_config(
            backend=_backend,
            api_key=args.llm_api_key,
            base_url=args.llm_base_url,
            model=args.llm_model,
            config_path=_cfg_path,
        )
        print(f"[配置] LLM 凭据已写入 {_path}")
        print(f"[配置] 后端={_backend} 模型={args.llm_model or '（沿用已有/默认）'}")
        print("[配置] 下次运行 generate_bid.py 将自动走 API 直连（专业模式）；"
              "如需回到零配置 Agent 执笔，删除该文件或清空 api_key 即可。")
        return 0

    # 非 --set-llm 模式：--tender-file 必需
    if not args.tender_file:
        ap.error("--tender-file 是必需的（除非使用 --set-llm 配置 API）")

    # ---- 0) 无 LLM 长文档提示（**不阻断**）----
    # 2026-10-27 用户明确：不分接口、不设警戒线 —— 用户要 300 页就必须能出 300 页。
    # 原实现在此 `return 3` 直接拒绝，等于替用户做了"你写不了这么久"的决定，已移除。
    # 保留一句提示，让用户知道"无 LLM 时正文靠模板填充、重复率可能偏高"，但不拦。
    if args.no_llm and args.target_pages >= NO_LLM_PAGE_LIMIT:
        print(f"[提示] 未启用 LLM：{args.target_pages} 页将由模板填充生成，"
              f"正文重复率可能偏高。需要更好质量可配置 LLM 凭据（去 --no-llm）。"
              f"本次继续生成，不阻断。", file=sys.stderr)

    # ---- 1) 解析硬闸门：先解析招标文件并输出评分项摘要 ----
    from bid_core.parser import parse_tender
    from bid_clean import clean_parse_result

    pr = None
    if args.parse_cache:
        cache_path = Path(args.parse_cache)
        if cache_path.is_file():
            try:
                pr = json.loads(cache_path.read_text(encoding="utf-8"))
                print(f"[解析] 命中缓存 {cache_path}")
            except Exception:
                pr = None
    if pr is None:
        pr = parse_tender(args.tender_file, bid_type=args.bid_type or "construction")
        if pr.get("_error"):
            print(f"[解析失败] {pr['_error']}", file=sys.stderr)
            return 2
        # 扫描件判定（OCR 方案第 1 步，2026-09-22）：无文本层时**明确阻断**。
        # 旧行为会静默产出 0 条评分项、继续生成一份没有骨架的废稿 —— 比报错更糟。
        # v10.1.1：若 OCR 已识别出文本（pr['ocr_report'] 非空），不再阻断，
        # 改为打印识别摘要并继续生成；识别质量由收尾的 OCR_DISCLOSURE 显式披露。
        tl = pr.get("text_layer") or {}
        ocr_rep = pr.get("ocr_report") or {}
        if tl.get("kind") == "scanned" and not ocr_rep:
            print(
                f"[阻断] 这份 PDF 判定为**扫描件**（图片型，无文本层）：共 {tl.get('pages')} 页，"
                f"其中有文本层的只有 {tl.get('text_pages')} 页。\n"
                "        本技能读不了图片里的文字，硬跑只会得到一份没有骨架的废稿，因此不继续。\n"
                "        请先做 OCR —— 用扫描软件自带的「识别文字」，或任意 OCR 工具 ——\n"
                "        转成**可选中文本**的 PDF 再重跑。判断方法：在 PDF 里划选一段文字，"
                "划不中就是扫描件。",
                file=sys.stderr)
            return 6
        if ocr_rep and tl.get("kind") in ("scanned", "mixed"):
            # ⚠️ 口径修正（2026-09-23 实测）：旧文案只报 ok_pages/pages，而 ok_pages 的语义是
            #    「没抛异常」—— 引擎对模糊/倾斜页常**不报错但一个字都没读出来**，那类页会被算作
            #    "识别成功"，于是对外宣称"已识别 4/4 页"，掩盖了整页丢失（实测踩到）。
            #    故这里补披露"其中 N 页无有效文本"（按 per_page_chars == 0 计）。
            # 更进一步（2026-09-23，独立验收指出）：写成"已识别 4/4 页，其中 1 页无有效文本"
            # 时主语仍是"4/4"，读者容易只记住前半句。故**主语直接改成"有有效文本的页数"**，
            # 并像 failed_pages 一样**给出无文本页的具体页号**（原先只给个数，用户无法定位）。
            _ppc = ocr_rep.get("per_page_chars") or []
            _blank_pages = [i + 1 for i, c in enumerate(_ppc) if not c]
            _engine = ocr_rep.get("engine")
            _elapsed = ocr_rep.get("elapsed_sec")
            if _blank_pages:
                _blank_txt = '、'.join(str(p) for p in _blank_pages)
                _eff = max(int(ocr_rep.get("ok_pages") or 0) - len(_blank_pages), 0)
                print(f"[OCR] 扫描件识别完成：**{_eff}/{ocr_rep.get('pages')} 页有有效文本**"
                      f"（第 {_blank_txt} 页无有效文本，请对照原件核对；"
                      f"引擎 {_engine}，耗时 {_elapsed}s）")
            else:
                print(f"[OCR] 扫描件识别完成：已识别 {ocr_rep.get('ok_pages')}/{ocr_rep.get('pages')} 页"
                      f"（引擎 {_engine}，耗时 {_elapsed}s）")
            _failed = ocr_rep.get("failed_pages") or []
            if _failed:
                _pages_txt = '、'.join(str(p) for p in _failed)
                print(f"[OCR] 注意：有 {len(_failed)} 页未识别成功（第{_pages_txt}页）；"
                      "若其中含评分表/废标红线，解析结果会不完整。")
        if tl.get("kind") == "mixed":
            no_text = int(tl.get("pages") or 0) - int(tl.get("text_pages") or 0)
            print(
                f"[提示] 该 PDF 为混合型：{tl.get('pages')} 页中有文本层 {tl.get('text_pages')} 页，"
                f"另有 {no_text} 页无文本层（可能是扫描页）。\n"
                "        若「评分标准」「资格要求」正好落在这些页上，解析结果会不完整 —— "
                "建议先确认这几页是否已包含在解析结果中。",
                file=sys.stderr)
        pr = clean_parse_result(pr)
        if args.parse_cache:
            try:
                Path(args.parse_cache).write_text(
                    json.dumps(pr, ensure_ascii=False, indent=1), encoding="utf-8")
                print(f"[解析] 已写入缓存 {args.parse_cache}")
            except Exception as exc:
                print(f"[提示] 解析缓存写入失败: {exc}")

    n_score = len(pr.get("score_items") or [])
    n_star = len(pr.get("star_clauses") or [])
    n_red = len(pr.get("red_line_clauses") or [])
    n_qual = len(pr.get("qualification_reqs") or [])
    if not (n_score or n_star or n_red or n_qual):
        if not args.allow_fallback:
            print("[解析失败] 未提取到评分项/星号/红线/资格要求。"
                  "若是扫描件 PDF 请先 OCR；如需强行按模板生成请加 --allow-fallback。", file=sys.stderr)
            return 2
        print("[警告] 解析为空，按 --allow-fallback 继续（将使用通用模板章节）")
    else:
        print(f"[解析] 评分项={n_score} 星号条款={n_star} 废标红线={n_red} 资格要求={n_qual}")

    # ---- 1.5 自动提取项目参数（名称/工期/类型），减少手工输入 ----
    from auto_extract import auto_extract_params

    auto = auto_extract_params(pr, args.tender_file)
    name = args.name or auto["name"]
    duration = args.duration or auto["duration"] or 300
    bid_type = args.bid_type or auto["bid_type"]
    if args.duration is None and not auto["duration"]:
        print(f"[提示] 未从招标文件提取到工期，按 300 日历天兜底；可加 --duration 指定")
    print(f"[参数] 项目={name} 工期={duration}天 类型={bid_type} 目标={args.target_pages}页")

    # ---- 1.55 OCR 关键页失败 → 停止生成（OCR 降级链；2026-10-09 起随包分发）----
    # 放在 KB 检查与「无 LLM 阻断」之前：**「不知道有没有丢需求」比「质量不够」更根本**，
    # 且此处在任何生成动作之前（`--parse-cache` 命中的缓存路径同样受这道闸门管）。
    # 退出码 7 与 6 区分：6 = 扫描件且 OCR 未产出任何文本（未装 OCR 依赖 / 引擎不可用 /
    # 识别失败），直接阻断；7 = OCR 已产出报告，但「没读出内容的页」占比超阈（>20%；
    # >50% 为更重一档）→ 停止生成 —— 后者的危险在于**稿子看起来是完整的**。
    if _ocr_critical_page_report is not None:
        _ocr_gate = _ocr_critical_page_report(pr.get("ocr_report") or {})
        if _ocr_gate.get("message"):
            print(_ocr_gate["message"], file=sys.stderr)
        if _ocr_gate.get("stop"):
            return 7

    # ---- 1.6 企业知识库检查（示例数据提醒；交互模式可引导填写） ----
    from pathlib import Path as _P
    kb_path = args.user_context or str(_P(__file__).resolve().parents[1] / "data" / "user_knowledge_base.json")
    try:
        kb_text = _P(kb_path).read_text(encoding="utf-8")
        if "示例建设集团" in kb_text:
            print("[提示] 企业知识库仍是示例数据（示例建设集团）。建议先填写真实公司资质/业绩，"
                  "否则资格响应与评分补强将使用占位内容（交付前必须替换）。")
    except Exception:
        pass

    # ---- 1.6 无 LLM 长文档提示（**不阻断**，2026-10-27 按用户要求移除警戒线）----
    if args.no_llm and args.target_pages >= NO_LLM_PAGE_LIMIT:
        print(f"[提示] 未启用 LLM：{args.target_pages} 页将由模板填充生成，"
              f"正文重复率可能偏高。需要更好质量可配置 LLM 凭据。本次继续生成。",
              file=sys.stderr)

    # ---- 2) 组装请求并生成 ----
    req = {
        "tender_file": args.tender_file,
        "name": name,
        "duration": duration,
        "area": args.area,
        "structure_type": args.structure_type,
        "work_content": args.work_content,
        "quality_target": args.quality_target,
        "divisions": list(args.divisions),
        "bid_type": bid_type,
        "target_pages": args.target_pages,
        "parse_result": pr,
        "is_dark_bid": args.dark_bid,
        "output_path": args.output,
        "enable_llm": not args.no_llm,
        "enable_llm_core": not args.no_llm,
        "llm_workers": args.llm_workers,
        "enable_llm_parse": False,
        # 质量门禁默认全开
        "enable_feasibility": True,
        "enable_risk_grading": True,
        "enable_mock_review": True,
        "enable_scoring_reinforce": True,
        "enable_knowledge_base": True,
        "enable_risk_report": True,
        "enable_scoring_matrix": True,
        "enable_consistency": True,
        "enable_dedup3d": True,
        "enable_kb_rag": True,
        "enable_docx_quality_gate": True,
        "enable_docx_sanitize": True,
        "enable_delivery": True,
        "enable_schedule_chart": True,
        "enable_charts": True,
        "enable_summary": True,
        # ── 交付物（2026-09-23 新增；2026-10-09 起**不再分版**）─────────
        # 总开关 + 6 个分项开关，全部默认开。`pro_stages` 随包分发（模块其实总是存在，
        # entry.py 的 try/except 只是防御性兜底；包完整性由 package_skill.py 的
        # REQUIRED_FEATURE_RELPATHS 正向自检把关）。
        "enable_pro_deliverables": True,
        "enable_pre_submit_review": True,   # 封标前审查（三级风险清单）
        "enable_redline_checklist": True,   # 废标红线自查清单
        "enable_standards_cite": True,      # 国标引用核对（只出报告，不改正文）
        "enable_dark_audit": True,          # 暗标残留自检（仅 is_dark_bid 时执行）
        "enable_package_split": True,       # 分包要求对照（仅检测到包结构时产出）
        "enable_html_report": True,         # HTML 交付体检报告
        "enable_real_page_count": True,     # 真实渲染页数（Word 实测；两版都有）
    }
    if args.user_context:
        req["knowledge_base_path"] = args.user_context

    # 页数→填充预算校准：按「目标页数×650字/页」估算需补充字数，折算填充段落与
    # LLM 调用预算（LLM 段约240字/段，模板段约70字/段），避免超发导致页数失控。
    #
    # ⚠️ 2026-10-27：**去掉 `if args.target_pages >= 100:` 门槛**。
    # 旧逻辑把 60 页档整段跳过 → 下面四个预算键全用默认值（偏小甚至缺省）
    # → 正文补不进去 → 实测目标 60 只出 53 页，外层迭代只好放大目标
    # （60→100），又冲到 78 页，两头不落地。
    # 这四个预算本就按 `target_pages` **线性**推导，小目标同样适用，没有跳过的理由。
    req.update(_fill_caps_for_target(args.target_pages))

    from pipeline.entry import generate_bid_document_pipeline

    # 用户原始目标：迭代过程中 `req["target_pages"]` 会被按比例放大/缩小，
    # 但**对外报告的目标永远是这一个**。否则会出现"用户要 60、报告写 75"的错位
    # （2026-10-27 实测踩到：第 1 轮 48 页 → 内部目标调 75 → 报告 target=75）。
    req["original_target_pages"] = args.target_pages

    # ---- 页数闭环（v11.1 · 挪到 pipeline 之后）----
    # 为什么必须在**这里**而不是 generation stage 内部：
    # pipeline 在生成之后还有若干 stage（格式套用、清理、体检）会**再写一次文件**，
    # stage 内部测到的页数与最终交付文件能差 10 页以上（实测 68 vs 57、212 vs 156）。
    # 在这之前闭环等于拿"半成品"做判定，必然误判 PASS。
    #
    # 策略：pipeline 跑完 → 读**权威页数**（page_truth，已在所有改写之后测过 Word+WPS）
    #      → 未落在 ±2% 内就调整目标页数**重跑完整 pipeline**（不复用任何 Document 对象）。
    #
    # 为什么是 ±2% 而不是报告里的 ±5%：±5% 在 200 页档等于允许少 10 页，
    # 而用户明确"200 页要做到 198"。迭代要更严，报告判定仍按 ±5%（见 page_metrics）。
    #
    # 为什么用"放大目标页数"而不是"改密度"：密度是内部估算，目标页数是用户能看见的量，
    # 按比例缩放更直接，也不依赖任何拟合值。
    # 停止条件直接**对齐验收区间**，而不是自己定一个容差：
    #   · 达标区间 = `page_metrics.acceptance_window(目标)` = 目标 ±10%（200 → [180, 220]）
    #   · 低于下限继续加量重跑；高于上限也压回来（超页同样不合交付预期）
    # 之所以不用「自己算的 ±2%」：那会与验收口径脱钩 ——
    # 实测踩到过：197 页落在某套自算容差内被判"达标停止"，但 `meets_acceptance=False`，
    # 报告自相矛盾。现在两边都调同一个函数，口径不可能再分叉。
    _MAX_ROUNDS = 3

    _t0_total = time.time()
    _rounds: list[dict] = []
    res: dict = {}
    for _att in range(_MAX_ROUNDS):
        t0 = time.time()
        res = generate_bid_document_pipeline(req)
        _round_sec = round(time.time() - t0, 1)
        if not res.get("success"):
            break
        _pt = res.get("page_truth") or {}
        _rp = _pt.get("primary_pages")
        _rounds.append({
            "round": _att + 1,
            "req_target": req["target_pages"],
            "actual": _rp,
            "word": _pt.get("word_pages"),
            "wps": _pt.get("wps_pages"),
            "seconds": _round_sec,
        })
        if not (_rp and args.target_pages):
            break
        _dev = (_rp - args.target_pages) / args.target_pages
        _label = (f"[页数闭环] 第 {_att + 1} 轮实测 {_rp} 页"
                  f"（Word {_pt.get('word_pages')} / WPS {_pt.get('wps_pages')}；"
                  f"目标 {args.target_pages}，偏差 {_dev:+.1%}）")
        # 验收区间**只准从 page_metrics.acceptance_window() 取**（目标 ±10%）。
        # 2026-10-28 之前这里写死 0.99 / 1.05，与 page_metrics 的 0.99/1.05 靠"抄一致"维持，
        # 一旦口径调整就两边打架。现在收敛为**单一真源调用**。
        from page_metrics import acceptance_window

        _win = acceptance_window(args.target_pages)
        _lo, _hi = (_win if _win else (args.target_pages, args.target_pages))
        if _lo <= _rp <= _hi:
            print(f"{_label} → 落在达标区间 [{_lo}, {_hi}] 内，达标", file=sys.stderr)
            break
        if _rp > _hi:
            # 超上限**也要压回来**（用户要的是"页数落在验收区间"，不是"只许加不许减"）。
            # 旧逻辑直接 break → 60 页目标出 78 页就再也回不来了。
            if _att + 1 >= _MAX_ROUNDS:
                print(f"{_label} → 超上限 {_hi} 且已到最大轮次 {_MAX_ROUNDS}，"
                      f"如实记 {_pt.get('status')}", file=sys.stderr)
                break
            _new_target = max(20, int(round(req["target_pages"] * args.target_pages / _rp)))
            print(f"{_label} → 超上限 {_hi}，把生成目标调到 {_new_target} 页重跑",
                  file=sys.stderr)
            req["target_pages"] = _new_target
            req.update(_fill_caps_for_target(_new_target))
            continue
        if _att + 1 >= _MAX_ROUNDS:
            print(f"{_label} → 未达下限 {_lo} 且已到最大轮次 {_MAX_ROUNDS}，如实记"
                  f"{_pt.get('status')}", file=sys.stderr)
            break

        # 下一轮生成目标：
        #   · 小目标档（<100 页）：**小步长递增**，不按比例跳
        #   · 第 1→2 轮：按比例（过原点假设）—— 只有一轮数据时只能这么估
        #   · 第 2→3 轮：用前两轮两点做**线性外推**（页数 ≈ k×目标 + b，b 就是固定开销），
        #     比纯比例准 —— 实测 200 页档纯比例给 280 只能出 192，外推给 ~293 才够
        #
        # ⚠️ 2026-10-27 实测：低页数段的生成量**非单调**，估算模型在这个区间不可靠。
        # 四次独立探测（同一份招标文件、同一组参数，只改 target）：
        #     req 60 → 58 页   req 64 → 65 页   req 72 → 58 页   req 76 → 76 页
        # 按比例跳（58 页 → 按 60/58 放大到 62）会撞进"死档"：72 只出 58，
        # 闭环三轮全在 58 附近打转。而 +4 小步长能稳定跨过死档（64 → 65）。
        if args.target_pages < 100 and _rp < args.target_pages:
            _new_target = req["target_pages"] + 4
        elif len(_rounds) == 1:
            _new_target = int(round(req["target_pages"] * args.target_pages / _rp))
        else:
            _r1, _r2 = _rounds[-2], _rounds[-1]
            _x1, _y1 = _r1["req_target"], _r1["actual"]
            _x2, _y2 = _r2["req_target"], _r2["actual"]
            _slope = ((_y2 - _y1) / (_x2 - _x1)) if (_x2 != _x1 and _y2 != _y1) else 0.0
            if _slope > 0.05:
                _new_target = int(round((args.target_pages - (_y1 - _slope * _x1)) / _slope))
            else:
                _new_target = int(round(_x2 * args.target_pages / _rp))
        _new_target = max(20, _new_target)
        print(f"{_label} → 把生成目标调为 {_new_target} 页，重跑完整 pipeline",
              file=sys.stderr)
        req["target_pages"] = _new_target
        req.update(_fill_caps_for_target(_new_target))
    elapsed = round(time.time() - _t0_total, 1)

    ok = bool(res.get("success"))
    result_path = res.get("output_file") or ""
    _est = _estimate_pages(result_path) if (ok and result_path) else (None, None, None, 0, 0, 0)
    engine_est, char_est, physical_est, paras, tables, total_chars = _est
    pipe = res.get("pipeline") or {}
    # ⚠️ 大小写必须归一：StageStatus.FAILED 的值是**小写** "failed"（见 pipeline/context.py），
    #    原先只比大写 "FAILED"/"BLOCKED" → 恒不匹配 → 交付物 Stage 崩了用户永远看不到
    #    （实测：管线日志有「Stage 失败: pre_submit_review」，而 CLI 输出 "failed_stages": []）。
    failed_stages = [n for n, s in pipe.items()
                     if str(s.get("status") or "").upper() in ("FAILED", "BLOCKED")]
    summary = res.get("summary") or {}

    # v10.1.1: 扫描件 OCR 报告（脱去 blocks 大字段，只保留可披露的摘要）
    _ocr = pr.get("ocr_report") or {}
    ocr_summary = None
    if _ocr:
        ocr_summary = {
            "pages": _ocr.get("pages"),
            "ok_pages": _ocr.get("ok_pages"),
            "failed_pages": _ocr.get("failed_pages") or [],
            "engine": _ocr.get("engine"),
            "elapsed_sec": _ocr.get("elapsed_sec"),
            "suspect_marks": (_ocr.get("suspect_marks") or [])[:OCR_SUSPECT_PREVIEW],
            "disclosure": OCR_DISCLOSURE,
        }

    report = {
        "success": ok,
        "message": res.get("message"),
        "output_file": result_path,
        "elapsed_sec": elapsed,
        "target_pages": args.target_pages,
        "estimated_pages": engine_est,
        "estimated_pages_by_chars": char_est,
        "estimated_pages_by_layout": physical_est,
        # 真实渲染页数（**单一真源**：pipeline 在所有 docx 改写之后测一次 Word+WPS）
        # ⚠️ 与上面三个 estimated_* 字段**分开呈现**：估算值不得冒充真实页数。
        # 键名保留 rendered_pages / pages_source 是为了兼容既有消费方，
        # 但值一律取自 page_truth，不再各自测量。
        "page_truth": res.get("page_truth"),
        "rendered_pages": res.get("rendered_pages"),
        "pages_source": res.get("pages_source"),
        "pages_source_reason": res.get("pages_source_reason"),
        "total_chars": total_chars,
        "paragraphs": paras,
        "tables": tables,
        "failed_stages": failed_stages,
        "risk_score": summary.get("risk_score"),
        "score_response_rate": summary.get("score_response_rate"),
        "risk_detection_rate": summary.get("risk_detection_rate"),
        "text_repeat_rate": summary.get("text_repeat_rate"),
        "draft_usability_rate": summary.get("draft_usability_rate"),
        "verdict": summary.get("verdict"),
        "ocr": ocr_summary,
    }
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print(f"\n[结果] success={ok} 耗时={elapsed}s")
        print(f"[结果] 输出文件: {result_path}")
        if engine_est is not None:
            print(f"[结果] 估算页数={engine_est}（引擎口径）/{char_est}（字数口径）"
                  f"/{physical_est if physical_est is not None else '—'}（版心模拟口径，最贴近实际页码）"
                  f" | 目标 {args.target_pages} | 段落={paras} 表格={tables} 字数={total_chars}")
        # ── 哈希守卫（CLI 侧，2026-10-27）────────────────────────────────
    # 真源里的 `docx_sha256` 必须是**磁盘上这份最终文件**的哈希。
    # 只要不等，说明测完之后文件又被改过 —— 页数结论作废，判 STALE，
    # **绝不允许打印 PASS**（历史上正是这里放过了"报告 59 / 磁盘 49"）。
    _pt_guard = res.get("page_truth") or {}
    if result_path and _pt_guard.get("docx_sha256"):
        try:
            import hashlib as _hashlib

            _h = _hashlib.sha256()
            with open(result_path, "rb") as _f:
                for _c in iter(lambda: _f.read(1 << 20), b""):
                    _h.update(_c)
            _disk_sha = _h.hexdigest()
            if _disk_sha != _pt_guard["docx_sha256"]:
                print(
                    f"[结果] ❌ STALE：页数真源 sha={_pt_guard['docx_sha256'][:12]}… "
                    f"≠ 磁盘 sha={_disk_sha[:12]}…（真源过期，页数结论作废）",
                    file=sys.stderr,
                )
                res["page_truth"] = {
                    **_pt_guard,
                    "status": "STALE",
                    "measured": False,
                    "meets_acceptance": False,
                    "reason": (f"页数真源哈希与磁盘最终文件不一致"
                               f"（真源 {_pt_guard['docx_sha256'][:12]}… / "
                               f"磁盘 {_disk_sha[:12]}…）—— 测后有步骤改写了文件"),
                    "disk_sha256": _disk_sha,
                }
        except Exception as _exc:  # noqa: BLE001 — 校验失败不阻断，但不会静默
            print(f"[结果] ⚠ 哈希校验异常：{type(_exc).__name__}: {_exc}", file=sys.stderr)

    # 页数：**唯一真源**（page_truth —— 在所有 docx 改写之后由 pipeline 测一次 Word+WPS）
        # 与上面的估算口径分开呈现，估算值不得冒充真实页数。
        _pt = res.get("page_truth") or {}
        if _pt.get("measured"):
            _pw, _pg = _pt.get("word_pages"), _pt.get("wps_pages")
            _diff = _pt.get("engine_diff")
            print(f"[结果] 真实渲染页数 = {_pt['primary_pages']} 页"
                  f"（来源 {str(_pt.get('primary_source') or '').upper()}；"
                  f"目标 {_pt.get('target_pages')} 页）")
            print(f"[结果] 双引擎：Word {_pw if _pw else '未测'} / "
                  f"WPS {_pg if _pg else '未测'}"
                  + (f"，差 {_diff:+d} 页" if _diff is not None else ""))
            _dev = _pt.get("deviation")
            _acc = _pt.get("acceptance_line")
            if _dev is not None:
                print(f"[结果] 达标判定：{_pt.get('status')}（偏差 {_dev:+.1%}；"
                      f"容差 ±{_pt.get('tolerance', 0) * 100:.0f}%；"
                      f"验收线 {_acc} 页 → "
                      f"{'达到' if _pt.get('meets_acceptance') else '未达到'}）")
            else:
                print(f"[结果] 达标判定：{_pt.get('status')}（未给目标页数，不做达标比较）")
            if _diff is not None and abs(_diff) > 1:
                print("[警告] 两引擎差 >1 页 —— 通常是表格在 WPS 里被撑开，"
                      "请检查 tblW / tblCellMar / 单元格段前后间距")
            if _pt.get("reason"):
                print(f"[结果] 页数说明：{_pt['reason']}")
            _sha = str(_pt.get("docx_sha256") or "")
            if _sha:
                print(f"[结果] 产物指纹：sha256={_sha[:16]}… "
                      f"{_pt.get('docx_bytes', 0) / 1024:.1f} KB")
        else:
            # 如实说明「拿不到」的原因，绝不拿估算值顶替
            _why = _pt.get("reason") or res.get("pages_source_reason") or "未知原因"
            _tail = "；上方估算值仅供参照，不等于真实页数" if engine_est is not None else ""
            print(f"[结果] 真实渲染页数：未提供（{_why}）{_tail}")
        if failed_stages:
            print(f"[警告] 失败 Stage: {failed_stages}")
        if summary:
            print(f"[自检] 评审风险={summary.get('risk_score')} 评分响应率={summary.get('score_response_rate')} "
                  f"风险检出率={summary.get('risk_detection_rate')} 重复率={summary.get('text_repeat_rate')} "
                  f"成稿可用度={summary.get('draft_usability_rate')} 结论={summary.get('verdict')}")
        print(f"[结果] {res.get('message')}")
        # v10.1.1: 扫描件识别来源披露（收尾醒目提示，措辞固定）
        _emit_ocr_disclosure(_ocr)

    # ---- 3) P1-4: 交付前自检（生成后追加，输出《自检报告.md》）----
    if ok and result_path:
        try:
            from selfcheck import generate_selfcheck_report
            sc = generate_selfcheck_report(
                pr, result_path, bid_type=bid_type, is_dark_bid=args.dark_bid,
                tender_name=os.path.basename(args.tender_file))
            print(f"[自检] 评分覆盖率 {sc['score_coverage_rate']}% "
                  f"({sc['weighted_score']}/{sc['total_score']} 分) | "
                  f"暗标违禁 {sc['dark_forbidden_hits']} 处")
            print(f"[自检] 报告: {sc['report_path']}")
            report["selfcheck"] = sc
        except Exception as exc:  # noqa: BLE001
            print(f"[警告] 自检生成失败: {exc}", file=sys.stderr)

    # ---- 4) P0-3: 成稿重复率门禁（无 LLM 默认降级+警告，--strict 阻断）----
    repeat = summary.get("text_repeat_rate")
    if isinstance(repeat, (int, float)):
        thr = _repeat_threshold(args.target_pages)
        if repeat > thr:
            msg = (f"成稿文本重复率 {repeat:.1%} 超过阈值 {thr:.1%}，"
                   f"长文档质量可能不足；请配置 LLM 凭据或降低 --target-pages。")
            if args.no_llm and args.strict:
                print(f"[阻断] {msg}", file=sys.stderr)
                return 1
            print(f"[{'警告' if args.no_llm else '提示'}] {msg}")

    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
