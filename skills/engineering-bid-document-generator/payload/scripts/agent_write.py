# -*- coding: utf-8 -*-
"""零配置 Agent 执笔流程（双模式之「零配置模式」）。

背景
----
工程标书生成器有两条生成路径（凭据自动路由）：
  1. 专业模式（API 直连）：配置 API key → generate_bid.py 全自动高质量生成。
  2. 零配置模式（Agent 执笔）：不配任何 key，用「当前会话模型」（界面上选的任意
     模型）对模板正文做定制化增强，把质量从模板天花板（约 31.7% 覆盖率）提到可交付。

零配置模式 = 现有模板引擎 + 界面模型增强，二者结合，不是互相替代：
  - 模板引擎照常跑，保证结构完整（封面/目录/附表/图表/自检/交付物）与基础覆盖；
  - 界面模型（Agent）只做「质量增强」：逐块重写正文，覆盖模板照顾不到的评分细分项。

落地 = 两遍法（复用现有 pipeline，不改动模板引擎的生成逻辑）：
  阶段一 emit   —— 注入「探针客户端」跑一遍 pipeline，收集每个内容块的写作 prompt
                  （prompts.jsonl，块级，id 用 variant），同时产出模板降级稿。
  阶段二 写正文 —— Agent 分批读 prompts.jsonl，逐块写正文 → answers.jsonl。
  阶段三 replay —— 注入「回放客户端」再跑一遍 pipeline，把 Agent 正文注入到 LLM
                  扩写位置；未增强的块自动回退模板。产出增强稿 + 自检。

为何块级粒度：现有 RichChapter 引擎按「内容块」（子主题）逐块调 llm_client.expand_section，
块级对齐引擎，variant（= block_title#fallback_seed）确定性、两遍一致，回放按 variant 匹配即可。
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
_SCRIPT_DIR = Path(__file__).resolve().parent
if str(_SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPT_DIR))

import _package_shim  # noqa: E402,F401  包结构垫片，必须最先导入

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")


# ────────────────────────────────────────────────────────────────
# 客户端：探针（收集 prompt）与回放（注入 Agent 正文）
# 二者都实现 llm_client.expand_section 接口，可被 pipeline 当作 llm_client 使用。
# ────────────────────────────────────────────────────────────────
class _BaseClient:
    """持有内部 LLMClient 实例用于 _build_prompt 复用（保证 prompt 口径一致）。"""

    def __init__(self, kb_path: str | None = None):
        from bid_core.llm_client import LLMClient, LLMConfig

        self._builder = LLMClient(LLMConfig(api_key="", kb_path=kb_path))
        self.config = self._builder.config  # backend 默认 local，避免 entry 误走 cloud 脱敏
        self.enabled = True


def _split_variant(variant: str, fallback_title: str = ""):
    """从 variant（{chapter}##{block_title}#{seed}）解析出 (chapter, block_title)。"""
    if "##" in variant:
        chapter, rest = variant.split("##", 1)
        block = rest.rsplit("#", 1)[0] if "#" in rest else rest
        return chapter, block
    return "", fallback_title


class ProbeClient(_BaseClient):
    """探针客户端：expand_section 记录 prompt 后返回 None，让 _emit_block 回退模板。"""

    def __init__(self, kb_path: str | None = None):
        super().__init__(kb_path)
        self.records: list[dict] = []

    def expand_section(self, section_title, bullet_points, project_ctx,
                       parse_result=None, variant=""):
        chapter, block = _split_variant(variant, section_title)
        prompt = self._builder._build_prompt(
            section_title, bullet_points or [], project_ctx, parse_result)
        self.records.append({
            "id": variant,
            "chapter": chapter,
            "block_title": block,
            "prompt": prompt,
        })
        return None  # 返回 None → 走模板，保证本遍产出模板降级稿


class ReplayClient(_BaseClient):
    """回放客户端：按 variant 从 answers 取 Agent 正文；缺则记录缺失块并回退模板。

    P1-4：注入时按单块字数上限截断并记录告警（防 Agent 超发爆页）；缺答案的块
    记录进 missing_blocks（不静默），由 cmd_replay 汇总进缺失清单报告。
    """

    def __init__(self, answers: dict[str, list[str]], kb_path: str | None = None,
                 max_chars_per_block: int = 1500):
        super().__init__(kb_path)
        self.answers = answers
        self.max_chars_per_block = max_chars_per_block
        self.missing_blocks: list[tuple[str, str]] = []          # (chapter, block_title)
        self.overbudget_blocks: list[tuple[str, int, int]] = []  # (block_title, chars, max)

    def expand_section(self, section_title, bullet_points, project_ctx,
                       parse_result=None, variant=""):
        paras = self.answers.get(variant)
        if not paras:
            chapter, block = _split_variant(variant, section_title)
            self.missing_blocks.append((chapter, block))
            return None  # 未增强 → 模板回退（保证结构完整）
        total = sum(len(p) for p in paras)
        if total > self.max_chars_per_block:
            truncated: list[str] = []
            acc = 0
            for p in paras:
                if acc + len(p) > self.max_chars_per_block:
                    break
                truncated.append(p)
                acc += len(p)
            self.overbudget_blocks.append((section_title, total, self.max_chars_per_block))
            paras = truncated or paras[:1]
        return "\n\n".join(paras)  # 段间空行，_emit_block 会按此切回段落


# ────────────────────────────────────────────────────────────────
# 请求组装（emit / replay 共用同一 req，保证两遍 variant 序列一致）
# ────────────────────────────────────────────────────────────────
def build_req(args, pr, auto: dict) -> dict:
    name = args.name or auto["name"]
    duration = args.duration or auto["duration"] or 300
    bid_type = args.bid_type or auto["bid_type"]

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
        "output_path": None,  # 由 emit/replay 各自设置
        # 关键：enable_llm 必须 True，否则 entry 会把 llm_client 置 None
        "enable_llm": True,
        "enable_llm_core": False,
        "enable_llm_parse": False,
        "llm_workers": 1,
        # 质量门禁 / 交付物默认全开（与 generate_bid.py 一致）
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
    }
    if args.user_context:
        req["knowledge_base_path"] = args.user_context
    # 页数→填充预算（与 generate_bid.py 一致，保证两遍行为一致）
    if args.target_pages >= 100:
        req["per_chapter_fill_cap"] = max(120, int(args.target_pages * 4))
        req["global_fill_cap"] = max(600, int(args.target_pages * 30))
        req["fill_para_per_page"] = 24 if args.target_pages >= 200 else 20
        req["llm_fill_call_budget"] = max(80, min(200, args.target_pages * 2 // 3))
    return req


def parse_tender_shared(args) -> dict:
    """解析招标文件（硬闸门），复用 parse-cache 若提供。"""
    from bid_core.parser import parse_tender
    from bid_clean import clean_parse_result

    pr = None
    if args.parse_cache and Path(args.parse_cache).is_file():
        try:
            pr = json.loads(Path(args.parse_cache).read_text(encoding="utf-8"))
            print(f"[解析] 命中缓存 {args.parse_cache}")
        except Exception:
            pr = None
    if pr is None:
        pr = parse_tender(args.tender_file, bid_type=args.bid_type or "construction")
        if pr.get("_error"):
            print(f"[解析失败] {pr['_error']}", file=sys.stderr)
            raise SystemExit(2)
        pr = clean_parse_result(pr)
        if args.parse_cache:
            Path(args.parse_cache).write_text(
                json.dumps(pr, ensure_ascii=False, indent=1), encoding="utf-8")
    n_score = len(pr.get("score_items") or [])
    n_red = len(pr.get("red_line_clauses") or [])
    if not (n_score or pr.get("star_clauses") or n_red or pr.get("qualification_reqs")):
        print("[解析失败] 未提取到评分项/星号/红线/资格要求。扫描件 PDF 请先 OCR。", file=sys.stderr)
        raise SystemExit(2)
    print(f"[解析] 评分项={n_score} 废标红线={n_red}")
    return pr


_DEMO_MARKS = ("示例", "演示", "样例", "DEMO", "某", "待", "此处", "TODO", "XXXX", "xxxx")


def check_demo_data(kb_path: str | None) -> list[str]:
    """P1-6：检查企业知识库是否仍为示例数据，返回占位项清单（交付前必须替换）。"""
    if not kb_path or not Path(kb_path).is_file():
        return ["未找到企业知识库（data/user_knowledge_base.json），资格响应/封面/承诺书将全部占位"]
    try:
        kb = json.loads(Path(kb_path).read_text(encoding="utf-8"))
    except Exception:
        return ["企业知识库 JSON 解析失败，需人工检查"]

    def _demo(v) -> bool:
        return bool(v) and any(k in str(v) for k in _DEMO_MARKS)

    issues: list[str] = []
    comp = kb.get("company") or {}
    cname = (comp.get("name") or "").strip()
    if not cname or _demo(cname):
        issues.append(f"公司名称「{cname or '（空）'}」为示例数据 → 封面/落款/承诺书/资质响应需替换为真实投标人")
    legal = comp.get("legal_person") or ""
    if legal and _demo(legal):
        issues.append(f"法定代表人「{legal}」疑似示例")
    quals = comp.get("qualifications") or []
    for q in quals:
        qn = (q.get("name") if isinstance(q, dict) else str(q)) or ""
        if _demo(qn):
            issues.append(f"资质「{qn}」疑似示例")
            break
    for p in (kb.get("key_personnel") or []):
        pn = (p.get("name") if isinstance(p, dict) else str(p)) or ""
        if _demo(pn):
            issues.append(f"关键人员「{pn}」疑似示例")
            break
    for s in (kb.get("similar_projects") or []):
        sn = (s.get("name") if isinstance(s, dict) else str(s)) or ""
        if _demo(sn):
            issues.append(f"类似业绩「{sn}」疑似示例")
            break
    return issues


def _warn_demo(kb_path: str | None, stage: str) -> None:
    """打印示例数据警告清单（阻断级，交付前必须处理）。"""
    issues = check_demo_data(kb_path)
    if not issues:
        return
    print(f"[{stage}][阻断] 企业知识库仍为示例数据，以下位置为占位，交付前必须人工替换：")
    for it in issues:
        print(f"  - {it}")
    print(f"[{stage}][阻断] 编辑 data/user_knowledge_base.json 填入真实公司/人员/业绩后重新运行。")


# ────────────────────────────────────────────────────────────────
# 细分项抽取 + 上下文构建 + 注入装配（P1 链路改造）
# ────────────────────────────────────────────────────────────────
def _extract_subitems(pr: dict) -> list[dict]:
    """从 parse_result 抽取评分细分项（第三把尺子的金标准源）。"""
    from scripts.coverage_score import split_sub_items, extract_keywords
    out = []
    for it in (pr.get("score_items") or []):
        name = it.get("name") or it.get("title") or ""
        score = float(it.get("score") or 0)
        desc = it.get("description") or ""
        for sub in split_sub_items(desc):
            out.append({
                "item": name, "score": score, "sub": sub,
                "keywords": extract_keywords(sub),
            })
    return out


def _build_ctx(req: dict, kb_path: str | None) -> dict:
    """从 req + 知识库构建 project_ctx（对齐 renderer._build_context 的关键字段）。"""
    name = req.get("name") or "本工程"
    area = req.get("area")
    dur = req.get("duration")
    struct = req.get("structure_type")
    divs = req.get("divisions") or []
    work = req.get("work_content") or ""
    brief = f"{area}㎡的{struct or '工程'}" if area else (struct or name)
    if work:
        brief += f"（{work}）"
    ctx = {
        "proj_brief": brief,
        "duration": f"{dur}天" if dur else None,
        "area": area,
        "structure_type": struct,
        "quality_target": req.get("quality_target"),
        "divisions": divs if isinstance(divs, list) else [divs],
        "company_name": "我司",
    }
    kb = None
    if kb_path and Path(kb_path).is_file():
        try:
            kb = json.loads(Path(kb_path).read_text(encoding="utf-8"))
        except Exception:
            kb = None
    if kb:
        comp = kb.get("company") or {}
        cname = (comp.get("name") or "").strip()
        if cname and not any(k in cname for k in _DEMO_MARKS):
            ctx["company_name"] = cname
        quals = comp.get("qualifications") or []
        ctx["quals_top"] = "、".join(
            (q.get("name") if isinstance(q, dict) else str(q)) for q in quals[:3] if q)
        pm = next((p for p in (kb.get("key_personnel") or [])
                   if isinstance(p, dict) and "经理" in (p.get("role") or "")), None)
        if pm:
            pname = (pm.get("name") or "").strip()
            ctx["pm_name"] = pname if not any(k in pname for k in _DEMO_MARKS) else None
            ctx["pm_cert"] = pm.get("cert")
        sims = kb.get("similar_projects") or []
        ctx["similar_top"] = (sims[0].get("name") if sims and isinstance(sims[0], dict) else "")
    return ctx


# ────────────────────────────────────────────────────────────────
# v11.0.0：零配置 emit 出网前实体脱敏（合规）
# ────────────────────────────────────────────────────────────────
#
# 问题（合规，非锦上添花）：零配置模式下 prompts.jsonl 会被交给「界面模型」
# 逐条写正文 —— 也就是说其中的**我方真实实体**（投标单位名/法定代表人/
# 项目经理及关键人员姓名/证书编号/类似业绩名）会离开本机。对外宣称「数据在
# 本机」只对本地端点成立，对零配置模式此前不成立。
#
# 做法：**复用** `llm_mask.Masker`（云端后端同一套实体口径与可逆占位符），
# emit 前把真实实体替换为占位符，映射表 `mask_map.json` 只存本机；replay 时
# 按映射表还原真值。**不另造一套口径**。
#
# 边界（如实告知）：本机制只遮蔽「我方实体」，**不遮蔽招标文件本身的内容**
# （项目名/评分项/红线/细分项原文）—— 那些是模型写正文所必需的输入，且非我方
# 私密信息。故「关键内容不出网」仅对「我方实体」成立。

def _masker_for_kb(kb_path: str | None):
    """从企业知识库构建脱敏 masker。

    - 知识库缺失 / 为**示例数据**（`_DEMO_MARKS`）→ 返回**空 masker**（不脱敏）：
      示例库里本就没有真实实体，遮蔽虚构数据无意义，且会让示例流程产物变形。
    - 否则复用 `Masker.from_user_context` 的实体口径（公司名/法定代表人/
      关键人员姓名与证书号/类似业绩名/资质名）。
    """
    from llm_mask import Masker

    if not kb_path or not Path(kb_path).is_file():
        return Masker()
    try:
        kb = json.loads(Path(kb_path).read_text(encoding="utf-8"))
    except Exception:
        return Masker()
    comp = kb.get("company") or {}
    cname = str(comp.get("name") or "")
    if not cname or any(k in cname for k in _DEMO_MARKS):
        return Masker()
    return Masker.from_user_context(kb)


def _unmask_answers(answers: dict, mask_map_path, no_mask: bool = False) -> dict:
    """replay：按本机映射表把 answers 里的占位符还原为**真值**。

    - `no_mask=True` 或映射表缺失/损坏 → 原样返回（与脱敏前行为一致）；
    - 只替换已知占位符，真值本身含占位符形态的极端情况不受影响。
    """
    if no_mask:
        return answers
    p = Path(mask_map_path)
    if not p.is_file():
        return answers
    try:
        mapping = json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return answers
    from llm_mask import Masker
    m = Masker.from_mapping(mapping)
    if not m.masked_count:
        return answers
    return {k: [m.unmask(x) for x in v] for k, v in answers.items()}



class _NullClient:
    """空客户端：expand_section 恒返回 None，让 pipeline 纯走模板（fill 回退）。"""
    enabled = True

    def expand_section(self, *a, **k):
        return None


def _load_answers(ans_path: str) -> dict:
    """读 answers.jsonl，按 sub_id 建索引。"""
    answers: dict[str, list[str]] = {}
    p = Path(ans_path)
    if not p.is_file():
        return answers
    for line in p.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            obj = json.loads(line)
        except Exception:
            continue
        sid = obj.get("id") or obj.get("variant")
        paras = obj.get("paragraphs") or []
        if sid and isinstance(paras, list):
            answers[sid] = [str(x).strip() for x in paras if str(x).strip()]
    return answers


# ────────────────────────────────────────────────────────────────
# T4-2：写作术语约束（提分靠「复用招标文件用词」，不是堆关键词）
# ────────────────────────────────────────────────────────────────
#
# 起因（G3 真实模型验收）：35 条细分项内容全写了，但模型用的是自然表述
# （雨季 / 大风 / 工艺要求 / 重点一），而评标人是**按招标文件用词逐条对照**打分的
# —— 术语一致性是标书场景的硬约束（本项目 C4 轮已确立过一次）。
#
# 因此 emit 必须把「本条要用哪些招标文件用词」显式交给写答案的模型。
#
# ⚠️ 为什么不硬性剔除「词序颠倒片段」（如 实施文明）：
#   ① 尺子（coverage_score）已支持**词序容忍**，正序/倒序都能判命中；
#   ② 若强行把「实施文明」写进术语表，模型为了照抄会产出不通顺的中文
#      —— 那是**用术语牺牲可读性**，得不偿失。
#   故改为：术语照给，语序允许按中文习惯调整，但**用词本身不得替换**。

def _terms_of_sub(sub: str, keywords: list) -> list:
    """本条细分项必须复用的招标文件专业用词。

    直接用 `extract_keywords` 的结果（已剔除泛词、评分体系用语与通用后缀），
    按长度降序，便于模型优先照顾长术语。
    """
    terms = [k for k in (keywords or []) if len(k) >= 2]
    return sorted(set(terms), key=lambda x: (-len(x), x))


def _TERM_RULE_PROMPT(terms: list) -> str:
    """拼接到写作 prompt 尾部的术语约束。"""
    if not terms:
        return ''
    joined = '、'.join(terms)
    return (
        "\n\n【术语要求（硬性，影响得分）】\n"
        f"本条必须复用的招标文件用词：{joined}\n"
        "1. 上述每一个词都要在本条正文中**自然使用**，写进完整句子里；\n"
        "   不得单独罗列成词条，也不得堆砌成没有信息量的句子。\n"
        "2. 术语一律**以招标文件用词为准**，不得自行替换成同义词。\n"
        "   例：招标文件写「季节性安全施工」，正文就写「季节性安全施工」，\n"
        "   不要只写「雨季措施」——雨季措施是**具体化内容**，需与术语同时出现。\n"
        "3. 中文语序可按习惯调整（如「实施文明」写作「文明实施」），\n"
        "   但构成术语的**字与词本身不得更换**。\n"
    )


def _strict_caliber_score(pr: dict, docx_path: str, anchor: bool):
    """严格口径：剥离点题句（「响应要点：…」）后复算细分项得分。

    为什么必须剥离：点题句里带着细分项关键词，留着再拿同一批关键词去比对，
    **等于自己测自己**（`_clean_anchor` 的 docstring 原文）。
    所以带点题句的默认形态分数必然虚高，不能作为内容质量的判据。

    Returns:
        dict | None —— 无点题句可剥（anchor=False 或正文里本来就没有）时返回 None，
        表示「当前打分即为严格口径」。
    """
    if not anchor:
        return None
    from scripts.coverage_score import load_chapters, score_document
    ch = load_chapters(docx_path)
    stripped, n_rm = [], 0
    for c in ch:
        keep = [p for p in c["paras"] if not p.strip().startswith("响应要点：")]
        n_rm += len(c["paras"]) - len(keep)
        stripped.append({"title": c["title"], "paras": keep})
    if n_rm == 0:
        return None
    return score_document(pr, docx_path, chapters=stripped)


# ────────────────────────────────────────────────────────────────
# 阶段一：emit —— 探针收集 prompt + 产出模板降级稿
# ────────────────────────────────────────────────────────────────
def cmd_emit(args) -> int:
    from auto_extract import auto_extract_params
    from bid_core.llm_client import LLMClient, LLMConfig

    pr = parse_tender_shared(args)
    auto = auto_extract_params(pr, args.tender_file)
    req = build_req(args, pr, auto)

    kb_path = args.user_context or str(ROOT / "data" / "user_knowledge_base.json")
    _warn_demo(kb_path, "emit")
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    # 1. 抽取评分细分项（P1 改造：不再跑 pipeline 收集 2597 块，直接抽 35 条细分项）
    subitems = _extract_subitems(pr)
    if not subitems:
        print("[emit][错误] 未抽到评分细分项，请检查招标文件评分项 description。", file=sys.stderr)
        return 2

    # 2. 构建 project_ctx + 逐条生成写作 prompt（复用 _build_prompt 保证口径一致）
    ctx = _build_ctx(req, kb_path)
    builder = LLMClient(LLMConfig(api_key="", kb_path=kb_path))
    prompts = []
    for si in subitems:
        prompt = builder._build_prompt(si["item"], [si["sub"]], ctx, pr)
        terms = _terms_of_sub(si["sub"], si["keywords"])
        prompts.append({
            "id": f"{si['item']}##{si['sub']}",
            "item": si["item"], "score": si["score"], "sub": si["sub"],
            "keywords": si["keywords"],
            # T4-2：显式列出本条必须复用的招标文件专业用词（模型写答案时照此用词）
            "terms": terms,
            "prompt": prompt + _TERM_RULE_PROMPT(terms),
        })

    # 3. 出网前实体脱敏（v11.0.0）：真实实体 → 占位符；映射表仅存本机
    mask_on = not getattr(args, "no_mask", False)
    masker = _masker_for_kb(kb_path) if mask_on else None
    masked_n = 0
    if masker is not None and masker.entity_count:
        for r in prompts:
            r["prompt"] = masker.mask(r["prompt"])
        masked_n = masker.masked_count

    # 4. 落盘 prompts.jsonl + plan.json
    prompts_file = out_dir / "prompts.jsonl"
    with prompts_file.open("w", encoding="utf-8") as f:
        for r in prompts:
            f.write(json.dumps(r, ensure_ascii=False) + "\n")

    mask_map_file = out_dir / "mask_map.json"
    if masked_n:
        # ⚠️ 映射表含真值，只存本机；**绝不**写进 prompts.jsonl / 不外发
        mask_map_file.write_text(
            json.dumps(masker.to_mapping(), ensure_ascii=False, indent=2),
            encoding="utf-8")
        print(f"[emit][脱敏] 已遮蔽 {masked_n} 类真实实体 → {mask_map_file}"
              f"（映射表仅存本机，请勿外发；replay 会按其还原真值）")
    elif mask_on:
        print("[emit][脱敏] 未发现可脱敏的真实实体（企业知识库缺失或为示例数据）")
    else:
        print("[emit][脱敏] 已按 --no-mask 关闭（prompts 内为真值，仅建议本地端点使用）")

    plan_payload = {
        "meta": {
            "name": req["name"],
            "bid_type": req["bid_type"],
            "target_pages": req["target_pages"],
            "duration": req["duration"],
            "tender_file": str(args.tender_file),
            "total_prompts": len(prompts),
        },
        "req": req,
        "prompts_file": str(prompts_file),
    }
    plan_file = out_dir / "plan.json"
    plan_file.write_text(json.dumps(plan_payload, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"[emit] 抽取 {len(subitems)} 条评分细分项，生成写作 prompt → {prompts_file}")
    print(f"[emit] plan.json → {plan_file}")
    print("[emit] 下一步：让 Agent（或子 agent）分批读 prompts.jsonl，逐条写正文到 answers.jsonl。")
    return 0


# ────────────────────────────────────────────────────────────────
# 阶段三：replay —— 回放注入 Agent 正文，产出增强稿 + 自检
# ────────────────────────────────────────────────────────────────
def cmd_replay(args) -> int:
    from pipeline.entry import generate_bid_document_pipeline
    from scripts.coverage_score import score_document

    plan_path = Path(args.plan)
    if not plan_path.is_file():
        print(f"[replay] 找不到 plan.json: {plan_path}", file=sys.stderr)
        return 2
    payload = json.loads(plan_path.read_text(encoding="utf-8"))
    req = payload.get("req") or {}
    meta = payload.get("meta") or {}
    if not req:
        print("[replay] plan.json 缺少 req 字段。", file=sys.stderr)
        return 2

    answers = _load_answers(args.answers)
    # v11.0.0：按本机映射表把 emit 阶段遮蔽的占位符还原为真值（产物须为真值）
    answers = _unmask_answers(answers, Path(plan_path).parent / "mask_map.json",
                              no_mask=getattr(args, "no_mask", False))
    kb_path = args.user_context or str(ROOT / "data" / "user_knowledge_base.json")
    _warn_demo(kb_path, "replay")

    # 0. 估算增强字数，动态调低模板 target（让"模板基底 + 增强"≈目标页数，防页数漂移）
    original_target = req.get("target_pages") or 150
    enh_chars = sum(len(seg) for pl in answers.values() for seg in pl)
    # ⚠️ 2026-09-13（T3-1）：此处原为 `enh_chars / 950.0` 硬编码。
    # 真实密度 ≈770–790 字/页（实测 250,729 字 / 320 页 = 783），除以 950 会
    # **系统性低报 ≈19%** → 模板基底目标被过高削减，成品反而偏薄。
    # 现统一引用 constants 的**唯一入口** chars_per_page（暗标版式 = 本项目默认版式）。
    # ⚠️ 不要再退回扁平 `CHARS_PER_PAGE`（default 档）：同一标里并存 790/974 两把尺子
    # 会让模板基底目标的削减量失准，成品页数系统性欠交。
    from constants import chars_per_page
    enh_pages = enh_chars / chars_per_page("dark_19pt")
    req["target_pages"] = max(60, int(original_target - enh_pages))
    print(f"[replay] 增强正文 {enh_chars} 字（≈{enh_pages:.0f} 页），"
          f"模板基底目标 {original_target}→{req['target_pages']} 页")

    # 1. 跑 pipeline 生成模板基底（空客户端 → 纯模板，fill 回退）
    out_dir = Path(plan_path).parent
    template_path = args.output or str(out_dir / f"技术标_{meta.get('name') or '增强稿'}.docx")
    req["output_path"] = template_path
    print(f"[replay] 已加载 {len(answers)} 条细分项正文，跑 pipeline 生成模板基底…")
    res = generate_bid_document_pipeline(req, llm_client_override=_NullClient())
    base_path = res.get("output_file") or req["output_path"]
    if not res.get("success"):
        print(f"[replay][警告] 模板基底生成失败：{res.get('message')}", file=sys.stderr)

    # 2. 注入细分项正文（删重复腾位 + 插入）
    #    --no-anchor：不写「响应要点：…」点题句。验收测量时用，避免第三把尺子
    #    拿点题句里的关键词自证（点题句默认开启，因为它利于评委按点给分）。
    _inject_subitems(base_path, answers, template_path,
                     anchor=not getattr(args, "no_anchor", False))

    # 3. 页数校验（用原始目标）
    pages = _count_pages(template_path)
    lo, hi = original_target * 0.9, original_target * 1.1
    page_ok = lo <= pages <= hi
    print(f"[replay] 页数 {pages:.1f}（目标 {original_target} ±10% = {lo:.0f}~{hi:.0f}）"
          f"{'✅' if page_ok else ' ⚠️ 超范围'}")

    # 4. 细分项覆盖率自检（第三把尺子）
    #
    # T4-3：两种口径**都报数**，但用途不同：
    #   - **严格口径（`--no-anchor`，剥离点题句）＝ 内容质量硬线**（验收 ≥54/60）。
    #     点题句（「响应要点：…」）携带细分项关键词，留着会让覆盖率**自我证明**，
    #     代码里 `_clean_anchor` 的 docstring 自己就写着这个问题。
    #   - **默认形态（带点题句）＝ 交付参考**（用户实际拿到的形态），一并报数，**不设线**。
    # 严格口径过了，默认形态只会更高；反之不成立。
    pr = req.get("parse_result") or {}
    score = score_document(pr, template_path)
    # T4-3：anchor 开启时才有点题句可剥离；关闭时当前打分即为严格口径
    _anchor_on = not getattr(args, "no_anchor", False)
    strict = _strict_caliber_score(pr, template_path, anchor=_anchor_on)
    print(f"[自检] 细分项响应率 {score['sub_rate']:.1f}%（{score['n_hit']}/{score['n_sub']}）"
          f" 折算得分 {score['score']:.2f}/{score['score_full']}（{score['score_pct']:.1f}%）"
          f"{'' if _anchor_on else '　[严格口径：未注入点题句]'}")
    if strict is not None:
        print(f"[自检] **严格口径**（剥离点题句后复算）折算得分 "
              f"{strict['score']:.2f}/{strict['score_full']}"
              f"（{strict['score_pct']:.1f}%） 响应率 {strict['sub_rate']:.1f}%"
              f"（{strict['n_hit']}/{strict['n_sub']}） —— **此线为内容质量硬线**")
    print(f"[自检] 命中来源分布 {score.get('hit_sources')}"
          f"（synonym/reordered/units 占比高 = 内容在但用词与招标文件不一致，应改写法而非放宽尺子）")

    # 5. 缺失清单（P1-4 适配到细分项粒度，不静默）
    subitems = _extract_subitems(pr)
    missing = [f"{si['item']}##{si['sub']}" for si in subitems
               if f"{si['item']}##{si['sub']}" not in answers]
    if missing:
        _write_subitem_missing(missing, template_path, meta.get("name") or "技术标")
        print(f"[replay][警告] {len(missing)}/{len(subitems)} 条细分项缺 answers，已回退模板。详见缺失清单。")
    return 0


def _write_subitem_missing(missing_ids: list[str], result_path: str, name: str) -> None:
    """把缺失细分项按章聚合，写入《零配置缺失清单.md》。"""
    out = Path(result_path).with_name(f"{name}_零配置缺失清单.md")
    by_item: dict[str, list[str]] = {}
    for sid in missing_ids:
        item, sub = sid.split("##", 1) if "##" in sid else (sid, "")
        by_item.setdefault(item or "(未归类)", []).append(sub)
    lines = ["# 零配置缺失清单（细分项未增强，回退模板）", "",
             f"> 生成稿：{result_path}", "",
             f"共 {len(missing_ids)} 条评分细分项缺 answers，已回退模板。", ""]
    for item, subs in by_item.items():
        lines.append(f"## {item}（{len(subs)} 条）")
        for s in subs:
            lines.append(f"- {s}")
        lines.append("")
    lines.append("建议：让 Agent 按 prompts.jsonl 补写缺失细分项，追加到 answers.jsonl 再 replay。")
    out.write_text("\n".join(lines), encoding="utf-8")
    print(f"[replay] 缺失清单 → {out}")


def _count_pages(docx_path: str) -> float:
    """成稿页数估算 —— 委托 `page_metrics.estimate_doc_pages`（与全项目同口径）。

    ⚠️ 2026-09-13（T3-1）：原实现是 `chars / 950.0` 硬编码，与
    `estimate_pages.py` / `assembler.estimate_rendered_pages()` 的口径**不一致**，
    导致 replay 自报页数系统性低报 ≈19%。

    实测危害（Codex）：300 页目标下 replay 自报 **266**（打印「⚠️ 超范围」），
    而 `estimate_pages` 报 **313**、真实渲染 **327** —— 使用者会误以为页数不够
    而去"补内容"，把真实页数推过 330 上限，**方向完全反了**。

    现统一走版心模拟口径（含行距形态、分页损失），与其它路径可对账。
    """
    from docx import Document
    from page_metrics import estimate_doc_pages
    return float(estimate_doc_pages(Document(docx_path)))


def _clean_anchor(sub: str, item: str = '') -> str:
    """把细分项原文清洗成可写进标书正文的中性点题句。

    v9.10.0 泛化修复：旧实现直接把招标文件的细分项原文包成「【…】」注入正文，
    两个硬伤：
    1. 评标口径泄漏 —— 原文常带"（需提供…未提供不得分。）"这类打分用语，
       写进技术标等于告诉评委"我在对着评分标准答题"，暗标场合是硬伤；
    2. 自证式测量 —— 细分项原文进正文后，coverage_score 再拿同一批关键词去
       比对，等于自己测自己，覆盖率天然 100%，掩盖真实响应质量。

    处理顺序：删含评标口径的括号段 → 删分值/档次片段 → 收敛标点 → 过短则退回
    评分项名 → 仍含评标口径则返回空（调用方跳过点题，直接接正文）。
    """
    import re as _re
    s = (sub or '').strip()
    if not s:
        return ''
    # 1) 删掉含评标口径的括号段（中英文括号/方括号）
    def _drop(m):
        inner = m.group(1) or ''
        return '' if _re.search(r'得分|不得分|扣分|分值|评分|评审|≤|＜|<', inner) else m.group(0)
    s = _re.sub(r'[（(]([^（）()]*)[）)]', _drop, s)
    s = _re.sub(r'[【\[]([^】\]]*)[】\]]', _drop, s)
    # 2) 删分值 / 档次片段
    s = _re.sub(r'\d+(?:\.\d+)?\s*分?\s*[＜<≤]\s*得分\s*[≤＜<]\s*\d+(?:\.\d+)?\s*分', '', s)
    s = _re.sub(r'(?:得|扣)\s*\d+(?:\.\d+)?\s*分', '', s)
    # 3) 收敛标点与空白
    s = _re.sub(r'\s+', '', s).replace('。', '')
    s = s.strip('；;，,。.、：:')
    # 4) 仍含评标口径 → 放弃点题
    if _re.search(r'得分|不得分|扣分|分值|评分标准|评审标准|≤|＜', s):
        return ''
    # 5) 过短则退回评分项名
    if len(s) < 6:
        s = (item or '').strip()
    if not s:
        return ''
    # 固定前缀：正文中自然（"响应要点：…"），验收测量时可按此前缀剔除点题段
    return f'响应要点：{s}'


def _inject_subitems(docx_path: str, answers: dict, output: str,
                     anchor: bool = True) -> None:
    """后处理注入：删各章重复段腾位，再插入细分项正文（P1 装配闭环）。

    anchor=False 时不写点题句，仅供验收纯净测量使用。
    """
    import re as _re
    from docx import Document
    from docx.text.paragraph import Paragraph
    from docx.oxml import OxmlElement

    doc = Document(docx_path)
    paras = [p for p in doc.paragraphs]
    bounds = []
    for i, p in enumerate(paras):
        st = p.style.name if p.style is not None else ''
        txt = p.text.strip()
        is_h1 = ('Heading 1' in st) or ('Heading' in st and _re.match(r'^[一二三四五六七八九十]+、', txt))
        if is_h1 and txt:
            bounds.append((i, txt))
    bounds.append((len(paras), '__END__'))

    by_item: dict[str, list[tuple[str, list[str]]]] = {}
    for sid, pl in answers.items():
        item = sid.split('##')[0] if '##' in sid else sid
        sub = sid.split('##')[1] if '##' in sid else ''
        by_item.setdefault(item, []).append((sub, pl))

    def make_after(anchor_p, text, bold=False):
        new_p = OxmlElement('w:p')
        anchor_p._p.addnext(new_p)
        para = Paragraph(new_p, anchor_p._parent)
        run = para.add_run(text)
        if bold:
            run.bold = True
        return para

    # v9.10.0 泛化：章节匹配
    # 旧逻辑 `if key in title` 要求**评分项名是章节标题的子串**。泛化验证中第二份
    # 招标文件的「总体施工组织布置及规划」在模板里章节名更短/不同，匹配失败 →
    # 该评分项 12 段正文**整段静默丢失**，而 coverage_score 因模板基底恰好含
    # 这些关键词仍报 100%，属于"丢内容却显示满分"。改为：双向子串 + 汉字 bigram
    # Jaccard 兜底，并把未匹配项显式告警（宁可吵，不可静默丢）。
    titles = [t for _, t in bounds[:-1]]

    def _bigrams(s: str) -> set:
        s = _re.sub(r'[^\u4e00-\u9fff]', '', s or '')
        return {s[i:i + 2] for i in range(len(s) - 1)} or {s}

    def _chapter_of(item: str):
        best_i, best_s = None, 0.0
        for i, t in enumerate(titles):
            if item and (item in t or (len(t) >= 5 and t in item)):
                return i, 1.0
            a, b = _bigrams(item), _bigrams(t)
            if not a or not b:
                continue
            s = len(a & b) / len(a | b)
            if s > best_s:
                best_i, best_s = i, s
        return (best_i, best_s) if best_s >= 0.30 else (None, 0.0)

    assign: dict[int, list] = {}
    for item, subs in by_item.items():
        ci, score = _chapter_of(item)
        if ci is None:
            print(f"[replay][警告] 评分项「{item}」未匹配到任何章节，"
                  f"其 {sum(len(p) for _, p in subs)} 段正文未注入（请核对章节标题）",
                  file=sys.stderr)
            continue
        assign.setdefault(ci, []).extend((item, s, p) for s, p in subs)

    for ci in sorted(assign, reverse=True):
        start, title = bounds[ci]
        end = bounds[ci + 1][0]
        subs = assign[ci]
        need = sum(len(seg) for _, _, pl in subs for seg in pl)
        seen = set()
        freed = 0
        for j in range(start + 1, end):
            t = paras[j].text.strip()
            if len(t) < 40:
                continue
            if t in seen:
                freed += len(t)
                paras[j]._p.getparent().remove(paras[j]._p)
                if freed >= need:
                    break
            else:
                seen.add(t)
        # 注意：局部变量不能叫 anchor —— 会遮蔽同名的 bool 形参，使 --no-anchor 失效
        cur = paras[end - 1] if end - 1 >= start else paras[start]
        for item, sub, pl in subs:
            if not pl:
                continue
            lead = _clean_anchor(sub, item) if anchor else ''
            if lead:                       # 原文含评标口径 → 不点题，直接接正文
                cur = make_after(cur, lead, bold=True)
            for seg in pl:
                if seg.strip():
                    cur = make_after(cur, seg)
    doc.save(output)


# ────────────────────────────────────────────────────────────────
# 章节编排入口（主 Agent 接线用；不写 pipeline/entry.py）
# ────────────────────────────────────────────────────────────────
#
# 链路：评分映射大纲门禁 → 章节任务包（chapters.json）→ 每章一个子 Agent 写
#      answers/<chapter_id>.json → 主 Agent 合并到 merged.json（只读章节文件）。
# 纪律：多个 Agent **禁止**共写同一文件；这里只提供「一章一路径、原子写」的入口。
def _chapter_ctx(pr: dict, target_pages: int = 150, outline=None,
                 chapter_tasks=None) -> dict:
    """把 parse_result / 大纲 / 已派发任务包装配成 chapter_orchestrator 的 ctx。"""
    ctx = {
        "score_items": list((pr or {}).get("score_items") or []),
        "parse_result": pr or {},
        "target_pages": target_pages,
    }
    if outline:
        ctx["outline"] = outline
    if chapter_tasks:
        ctx["chapter_tasks"] = chapter_tasks
    return ctx


def chapter_plan(pr: dict, target_pages: int = 150, outline=None) -> list[dict]:
    """评分映射大纲门禁 → 章节任务包列表（每包一章，含 chapter_id/评分项/字数）。"""
    from pipeline.chapter_orchestrator import build_chapter_tasks

    return build_chapter_tasks(_chapter_ctx(pr, target_pages, outline))


def chapter_briefs(pr: dict, target_pages: int = 150, outline=None,
                   chapter_tasks=None) -> list[dict]:
    """任务包 → 单章 Brief 列表（每个子 Agent 只拿自己那一份）。"""
    from pipeline.chapter_orchestrator import build_chapter_brief

    tasks = chapter_tasks or chapter_plan(pr, target_pages, outline)
    return [build_chapter_brief(t) for t in tasks]


def chapter_score_mapping(work_dir=None, pr: dict | None = None,
                          target_pages: int = 150, outline=None,
                          chapter_tasks=None) -> dict:
    """100% 评分映射复核：``{ok, coverage, unmapped, mapped, ...}``。

    给了 ``work_dir`` 且其中已有答案文件时按「已产出」口径复核（承接章未交稿也算漏项）。
    """
    from pipeline.chapter_orchestrator import (scan_answers, verify_score_mapping)

    ctx = _chapter_ctx(pr or {}, target_pages, outline, chapter_tasks)
    answers = scan_answers(work_dir)["answers"] if work_dir else None
    return verify_score_mapping(ctx, None, answers or None)


def chapter_gate(pr: dict, target_pages: int = 150, outline=None) -> dict:
    """大纲门禁判定：有评分项未被任何章节承接 → verdict=NO-GO。"""
    from pipeline.chapter_orchestrator import outline_gate

    return outline_gate(_chapter_ctx(pr, target_pages, outline))


def write_chapter_answer(work_dir, chapter_id: str, paragraphs, **extra) -> str:
    """子 Agent 只写自己那一章：``<work_dir>/answers/<chapter_id>.json``（原子、幂等）。"""
    from pipeline.chapter_orchestrator import write_answer

    payload = {"paragraphs": paragraphs}
    payload.update({k: v for k, v in extra.items() if v is not None})
    return write_answer(work_dir, chapter_id, payload)


def merge_chapter_answers(work_dir, pr: dict | None = None, target_pages: int = 150,
                          outline=None, chapter_tasks=None) -> dict:
    """主 Agent 确定性合并：返回 coverage / missing / retry / order / digest。

    ``work_dir/chapters.json`` 存在时优先用它作为任务包（派发与合并同一份），
    避免「合并时重新推导出不同 chapter_id」导致满篇缺章。
    """
    from pipeline.chapter_orchestrator import merge_answers

    if chapter_tasks is None:
        plan_file = Path(work_dir) / "chapters.json"
        if plan_file.is_file():
            try:
                chapter_tasks = json.loads(plan_file.read_text(encoding="utf-8"))
            except Exception:  # noqa: BLE001 — 坏文件退回按评分项推导
                chapter_tasks = None
        if chapter_tasks is None:
            plan_payload = Path(work_dir) / "plan.json"
            if pr is None and plan_payload.is_file():
                try:
                    pr = (json.loads(plan_payload.read_text(encoding="utf-8"))
                          .get("req") or {}).get("parse_result")
                except Exception:  # noqa: BLE001
                    pr = None
    return merge_answers(_chapter_ctx(pr or {}, target_pages, outline, chapter_tasks), work_dir)


def chapter_quality(work_dir, pr: dict | None = None, target_pages: int = 150,
                    outline=None, chapter_tasks=None) -> dict:
    """章节级**硬判定**质检：``{ok, failures[], details{}}``（duplicate/bad_file/
    missing/short/unmapped 任一命中 → ``ok=False``），另附覆盖率与跨章查重明细（只读）。"""
    from pipeline.chapter_orchestrator import quality_report

    if chapter_tasks is None:
        plan_file = Path(work_dir) / "chapters.json"
        if plan_file.is_file():
            try:
                chapter_tasks = json.loads(plan_file.read_text(encoding="utf-8"))
            except Exception:  # noqa: BLE001
                chapter_tasks = None
    return quality_report(_chapter_ctx(pr or {}, target_pages, outline, chapter_tasks), work_dir)


def cmd_chapters(args) -> int:
    """阶段 1.5：产出章节任务包 chapters.json + 单章 Brief briefs.json。"""
    pr = parse_tender_shared(args)
    outline = args.outline
    tasks = chapter_plan(pr, args.target_pages, outline)
    briefs = chapter_briefs(pr, args.target_pages, outline, chapter_tasks=tasks)
    gate = chapter_gate(pr, args.target_pages, outline)
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / "chapters.json"
    path.write_text(json.dumps(tasks, ensure_ascii=False, sort_keys=True, indent=2) + "\n",
                    encoding="utf-8")
    brief_file = out_dir / "briefs.json"
    brief_file.write_text(json.dumps(briefs, ensure_ascii=False, sort_keys=True, indent=2) + "\n",
                          encoding="utf-8")
    print(f"[chapters] 生成 {len(tasks)} 个章节任务包 → {path}")
    print(f"[chapters] 生成 {len(briefs)} 份单章 Brief → {brief_file}")
    print(f"[chapters] 大纲门禁：{gate['verdict']}"
          f"（章节 {gate['n_chapters']}／评分项 {gate['n_score_items']}"
          f"／未承接 {len(gate['unmapped_items'])}）")
    for it in gate["unmapped_items"]:
        print(f"  - 未承接评分项：{it}")
    print(f"[chapters] 下一步：**每章派一个子 Agent**，只写 {out_dir}/answers/<chapter_id>.json"
          f"（严禁共写同一文件）")
    return 2 if gate["verdict"] == "NO-GO" else 0


def cmd_merge(args) -> int:
    """阶段 2.5：主 Agent 合并（硬判定）+ 质检 + replay 校验。"""
    from pipeline.chapter_orchestrator import replay_check

    work_dir = Path(args.work_dir)
    tasks = None
    plan_file = work_dir / "chapters.json"
    if plan_file.is_file():
        try:
            tasks = json.loads(plan_file.read_text(encoding="utf-8"))
        except Exception:  # noqa: BLE001
            tasks = None
    res = merge_chapter_answers(work_dir, target_pages=args.target_pages,
                                chapter_tasks=tasks)
    quality = chapter_quality(work_dir, target_pages=args.target_pages,
                              chapter_tasks=tasks)
    stable = replay_check(_chapter_ctx({}, args.target_pages, chapter_tasks=tasks), work_dir)
    print(f"[merge] 状态 {res['status']}　章节覆盖 {res['coverage'] * 100:.1f}%"
          f"（{len(res['order']) - len(res['missing'])}/{len(res['order'])}）"
          f"→ {res['merged_path']}")
    if res["missing"]:
        print(f"[merge][缺章] {len(res['missing'])} 章需重派：{', '.join(res['missing'])}")
    if res["extra"]:
        print(f"[merge][多余] 不在任务包内的答案文件：{', '.join(res['extra'])}")
    if quality["duplicate_chapters"]:
        print(f"[merge][重份] 同一章存在多份答案文件：{', '.join(quality['duplicate_chapters'])}")
    if quality["bad_files"]:
        print(f"[merge][坏文件] {len(quality['bad_files'])} 个：{', '.join(quality['bad_files'])}")
    if quality["under_budget"]:
        print(f"[merge][篇幅] 未达 target×0.8 的章节：{', '.join(quality['under_budget'])}")
    if quality["unmapped_items"]:
        print(f"[merge][漏项] 评分项未被任何章节承接：{', '.join(quality['unmapped_items'])}")
    if quality["n_duplicates"]:
        print(f"[merge][查重] 跨章重复段落 {quality['n_duplicates']} 条（交付前需改写）")
    print(f"[merge] replay 一致性：{'PASS' if stable else 'FAIL'}")
    if not quality["ok"]:
        print(f"[merge][FAILED] 质检未通过，共 {len(quality['failures'])} 项硬失败；"
              f"按 chapter_id 重派（幂等覆盖），不要跳过缺章")
        for f in quality["failures"]:
            print(f"  - {f['kind']}　{f['detail']}")
    return 0 if (res["status"] == "OK" and quality["ok"] and stable) else 3


# ────────────────────────────────────────────────────────────────
# 阶段 3：render —— merged.json → 完整 docx（确定性装配，不另写排版）
# ────────────────────────────────────────────────────────────────
#
# 定位：本函数是**装配入口**，不是渲染器。它做三件事：
#   ① 把合并稿翻译成「章节清单」，交给既有装配链 `assembler.BidAssembler`；
#   ② 章节正文逐段落到既有排版层（`formatter.body()` = `content.py` 的 ContentMixin），
#      一个字的版式代码都不重写；
#   ③ 写盘后钉死 docx 里所有易变字段（zip 条目时间戳 / w:rsid / core.xml 时间），
#      使「同一 merged.json → 逐字节相同」成立。
#
# 为什么必须钉：python-docx 写盘时用**当前时间**做 zip 条目时间戳，实测两次渲染
# 相隔 2 秒 → 解包内容逐字节一致、但 zip 字节不同、sha256 不同。确定性是硬约束，
# 故写盘后统一重打包（顺序/压缩方式/时间戳全部固定）。
RENDER_EXIT_OK = 0
RENDER_EXIT_QUALITY = 3
RENDER_EXIT_INPUT = 4

_FIXED_ZIP_TIME = (1980, 1, 1, 0, 0, 0)
_FIXED_W3CDTF = "2000-01-01T00:00:00Z"
# 只清 rsid 一类**易变**属性；不动 w:paraId / w14:paraId 等内容标识
_RSID_ATTR_RE = re.compile(r'\s+w:rsid[A-Za-z]*="[^"]*"')
_W3CDTF_RE = re.compile(r"(<dcterms:(?:created|modified)\b[^>]*>)[^<]*(</dcterms:(?:created|modified)>)")


class RenderInputError(ValueError):
    """render 的输入不合法（缺文件 / JSON 坏 / 结构不符）→ 退出码 4。"""


def _norm_text(value: str) -> str:
    return re.sub(r"\s+", "", str(value or ""))


def _load_json(path: Path, what: str):
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError as exc:
        raise RenderInputError(f"找不到 {what}：{path}") from exc
    except Exception as exc:  # noqa: BLE001 — 坏 JSON 一律按输入非法处理
        raise RenderInputError(f"{what} 解析失败：{path}（{type(exc).__name__}）") from exc


def load_merged(work_dir) -> dict:
    """读并校验 ``<work_dir>/merged.json``（merge_answers 的产物）。"""
    from pipeline.chapter_orchestrator import SCHEMA

    path = Path(work_dir)
    if not path.is_dir():
        raise RenderInputError(f"工作目录不存在：{path}")
    merged = _load_json(path / "merged.json", "merged.json")
    if not isinstance(merged, dict):
        raise RenderInputError("merged.json 顶层不是 JSON 对象")
    schema = merged.get("schema")
    if schema and schema != SCHEMA:
        raise RenderInputError(f"merged.json schema={schema!r}，期望 {SCHEMA!r}")
    chapters = merged.get("chapters")
    if not isinstance(chapters, dict) or not chapters:
        raise RenderInputError("merged.json 里没有 chapters（未合稿或合稿产物为空）")
    for cid, ch in chapters.items():
        if not isinstance(ch, dict):
            raise RenderInputError(f"merged.json 章节 {cid} 不是 JSON 对象")
        paras = ch.get("paragraphs")
        if not isinstance(paras, list) or not [_norm_text(p) for p in paras if _norm_text(p)]:
            raise RenderInputError(f"merged.json 章节 {cid} 的 paragraphs 为空")
    return merged


def _merged_chapters(merged: dict) -> list[dict]:
    """按 ``order`` 排序返回章节（order 里没有的按 chapter_id 追加，保证不丢章）。"""
    chapters = merged.get("chapters") or {}
    order = [cid for cid in (merged.get("order") or []) if cid in chapters]
    for cid in sorted(chapters):
        if cid not in order:
            order.append(cid)
    out = []
    for cid in order:
        ch = chapters[cid]
        items = [{"name": str(it.get("name") or it.get("title") or "").strip(),
                  "score": float(it.get("score") or 0.0)}
                 for it in (ch.get("score_items") or []) if isinstance(it, dict)]
        out.append({
            "chapter_id": cid,
            "title": str(ch.get("title") or cid),
            "score_items": [it for it in items if it["name"]],
            "paragraphs": [str(p).strip() for p in (ch.get("paragraphs") or [])
                           if str(p).strip()],
        })
    return out


def _read_chapters_json(work_dir) -> list[dict] | None:
    plan_file = Path(work_dir) / "chapters.json"
    if not plan_file.is_file():
        return None
    try:
        tasks = json.loads(plan_file.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001 — 坏文件退回按 merged.json 自建任务
        return None
    return tasks if isinstance(tasks, list) and tasks else None


def _read_plan_req(work_dir) -> dict:
    plan_file = Path(work_dir) / "plan.json"
    if not plan_file.is_file():
        return {}
    try:
        payload = json.loads(plan_file.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return {}
    req = (payload or {}).get("req")
    return req if isinstance(req, dict) else {}


def _tasks_from_merged(chapters: list[dict]) -> list[dict]:
    """没有 chapters.json 时，用合并稿自建任务包（target_chars = 实写字数）。

    ⚠️ 这里**故意**把 target_chars 设成实写字数：render 阶段不该再判「篇幅不足」
    —— 篇幅硬线在合稿（``merge``）已判过一次，此处复判只会把「已通过合稿的稿子」
    再判失败，语义重复且误导。缺章/坏文件/漏项仍然照判。
    """
    tasks = []
    for ch in chapters:
        tasks.append({
            "chapter_id": ch["chapter_id"],
            "title": ch["title"],
            "score_items": [dict(it) for it in ch["score_items"]],
            "target_chars": sum(len(p) for p in ch["paragraphs"]),
            "target_pages": None,
            "requirements": [],
        })
    return tasks


def _render_ctx(work_dir, merged: dict) -> dict:
    """构造质检/映射复核用的 ctx（评分项全集优先取 plan.json 的 parse_result）。"""
    from pipeline.chapter_orchestrator import build_chapter_tasks

    chapters = _merged_chapters(merged)
    tasks = _read_chapters_json(work_dir)
    if tasks:
        ctx = {"chapter_tasks": tasks}
    else:
        ctx = {"chapter_tasks": _tasks_from_merged(chapters)}

    pr = _read_plan_req(work_dir).get("parse_result") or {}
    items = [it for it in (pr.get("score_items") or []) if isinstance(it, dict)]
    if not items:
        # 无 parse_result：以任务包承接的评分项为全集（派发前已过大纲门禁，
        # 因此「被承接集合」即「应有集合」；漏项仍由 verify_score_mapping 兜底）
        seen: list[dict] = []
        names = set()
        for t in build_chapter_tasks(ctx):
            for it in t.get("score_items") or []:
                nm = str(it.get("name") or "").strip()
                if nm and nm not in names:
                    names.add(nm)
                    seen.append({"name": nm, "score": float(it.get("score") or 0.0)})
        items = seen
    ctx["score_items"] = items
    if pr:
        ctx["parse_result"] = pr
    return ctx


def _has_answers(work_dir) -> bool:
    d = Path(work_dir) / "answers"
    return d.is_dir() and any(d.glob("*.json"))


def _normalize_docx(path) -> None:
    """钉死 docx 里的易变字段：zip 条目时间戳、``w:rsid*``、core.xml 的 created/modified。"""
    import zipfile

    src = Path(path)
    tmp = src.with_name(src.name + ".norm.tmp")
    with zipfile.ZipFile(src, "r") as zin, \
            zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            name = info.filename
            if name.startswith("word/") and name.endswith(".xml"):
                text = data.decode("utf-8")
                text = _RSID_ATTR_RE.sub("", text)
                data = text.encode("utf-8")
            elif name == "docProps/core.xml":
                text = data.decode("utf-8")
                text = _W3CDTF_RE.sub(lambda m: m.group(1) + _FIXED_W3CDTF + m.group(2), text)
                data = text.encode("utf-8")
            zi = zipfile.ZipInfo(name, date_time=_FIXED_ZIP_TIME)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            zi.internal_attr = info.internal_attr
            zi.create_system = 0
            zout.writestr(zi, data)
    tmp.replace(src)


def verify_chapters_once(chapters: list[dict], docx_path, spans: dict | None = None) -> dict:
    """校验「每章正文恰好出现一次」：逐段在成稿正文里计数，必须恒为 1。

    「正文」= docx 顶层段落（封面/目录/标题都在其中，但它们不是章节正文，
    不会与段落文本相撞；真撞上就说明确实写重了，属应当报错的情形）。

    ``spans``（``{chapter_id: (start, end)}``）给了就按**落盘后的实际段落**核对：
    暗标排版层（``DarkFormatter``）会过滤正文里的自称词，写入文本与源文本可能差一两个字，
    用源文本硬比会误报「正文缺失」。没给 spans 时按源文本核对（明标/单元测试口径）。
    """
    from docx import Document

    doc = Document(str(docx_path))
    all_text = [_norm_text(p.text) for p in doc.paragraphs]
    counts: dict[str, int] = {}
    for key in all_text:
        if key:
            counts[key] = counts.get(key, 0) + 1

    details: list[dict] = []
    bad: list[dict] = []
    for ch in chapters:
        span = (spans or {}).get(ch["chapter_id"])
        if span:
            occ = [t for t in all_text[span[0]:span[1]] if t]
        else:
            occ = [_norm_text(p) for p in ch["paragraphs"]]
        lost = [t for t in occ if counts.get(t, 0) == 0]
        multi = sorted({t: counts[t] for t in occ if counts.get(t, 0) > 1}.items())
        # 写入段落数必须等于源段落数（防止排版层「吞段」）
        ok = (not multi) and (not lost) and len(occ) == len(ch["paragraphs"])
        details.append({
            "chapter_id": ch["chapter_id"],
            "title": ch["title"],
            "n_paragraphs": len(occ),
            "ok": ok,
        })
        if not ok:
            bad.append({
                "chapter_id": ch["chapter_id"],
                "title": ch["title"],
                "duplicated": [{"text": t[:40], "count": n} for t, n in multi],
                "missing": [t[:40] for t in lost],
                "n_written": len(occ),
                "n_expected": len(ch["paragraphs"]),
            })
    return {"ok": not bad, "chapters": details, "violations": bad}


def render_merged(work_dir, out_path, target_pages=None) -> dict:
    """把 ``<work_dir>/merged.json`` 装配成完整 docx（确定性）。

    装配链（**全部复用，不新造排版**）：
        assembler.BidAssembler.assemble  —— 页数分配 / 目录 / 章节过渡 / 页数校验
        formatter（``content.py`` 的 ContentMixin）—— 标题与正文的真实版式
        premium_formatter / dark_formatter —— 明标美化 / 暗标匿名化

    Returns:
        dict: ``{ok, out, status, quality_ok, verify, pages, sha256, chapters}``
    """
    from assembler import BidAssembler
    from constants import chars_per_page

    work = Path(work_dir)
    merged = load_merged(work)
    chapters = _merged_chapters(merged)
    if not chapters:
        raise RenderInputError("merged.json 的 chapters 解析后为空")
    ctx = _render_ctx(work, merged)

    req = _read_plan_req(work)
    meta = merged.get("meta") or {}
    project_info = {
        "name": str(meta.get("name") or req.get("name") or "技术标"),
        "bid_type": str(req.get("bid_type") or "construction"),
        "is_dark_bid": bool(req.get("is_dark_bid") or meta.get("is_dark_bid")),
    }
    if meta.get("bid_date"):
        project_info["bid_date"] = str(meta["bid_date"])
    is_dark = project_info["is_dark_bid"]
    parse_result = {"score_items": list(ctx["score_items"])}

    total_chars = sum(len(p) for ch in chapters for p in ch["paragraphs"])
    if target_pages:
        target_pages = int(target_pages)
    else:
        # 缺省目标 = 正文自身页数 + 封面/目录/标题的固定开销（不留缺口 →
        # 装配器的「页数不足自动填充」不触发，成品就是合并稿本身）
        cpp = chars_per_page("dark_19pt" if is_dark else "default")
        target_pages = max(6, int(round(total_chars / cpp)) + 6)

    if is_dark:
        from dark_formatter import DarkFormatter

        fmt = DarkFormatter(is_dark_bid=True)
    else:
        from premium_formatter import PremiumFormatter

        fmt = PremiumFormatter()

    by_id = {ch["chapter_id"]: ch for ch in chapters}
    ch_infos: list[dict] = []
    for ch in chapters:
        weight = sum(it["score"] for it in ch["score_items"])
        ch_infos.append({
            "title": ch["title"],
            "keywords": [],
            "plan_info": {"score_weight": weight or 1.0},
            # 按 dict 身份回取正文：章名可能重名，只有 chapter_id 是唯一键
            "_chapter_id": ch["chapter_id"],
        })

    spans: dict[str, tuple] = {}

    def _render_chapter(ch_info, plan_info):
        cid = ch_info["_chapter_id"]
        start = len(fmt.doc.paragraphs)
        for para in by_id[cid]["paragraphs"]:
            fmt.body(para)
        # 记下落盘区间：校验时按**实际写入的段落**核对（暗标会过滤自称词，
        # 用源文本硬比会把「过滤」误判成「缺失」）
        spans[cid] = (start, len(fmt.doc.paragraphs))

    assembler = BidAssembler(
        fmt, project_info, ch_infos, [],
        target_pages=target_pages,
        parse_result=parse_result,
        bid_type=project_info["bid_type"],
    )

    def _page_numbers():
        if not is_dark:  # 与 generate_bid 一致：暗标不排页码
            fmt.add_page_numbers()

    assembler.assemble(
        render_chapter_func=_render_chapter,
        render_tables_func=lambda: None,   # 合并稿只含正文章节，无附表可装配
        before_render_func=lambda: fmt.add_cover_page(project_info),
        after_render_func=_page_numbers,
    )

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    fmt.save(str(out))
    _normalize_docx(out)

    status = merged.get("status")
    if status is None:
        # 老版 merged.json 没有 status：按「章数是否齐」推断，并显式提示
        status = "OK" if merged.get("n_chapters") == merged.get("n_expected") else "FAILED"
        print("[render][提示] merged.json 无 status 字段（旧版合稿产物），"
              f"按章数推断为 {status}")
    quality = None
    if _has_answers(work):
        from pipeline.chapter_orchestrator import quality_report

        quality = quality_report(ctx, work)
    else:
        print("[render][提示] 无 answers/ 目录，跳过章节质检（以 merged.json 的 status 为准）")

    verify = verify_chapters_once(chapters, out, spans=spans)
    ok = (status == "OK"
          and (quality is None or bool(quality.get("ok")))
          and verify["ok"])
    return {
        "ok": ok,
        "out": str(out),
        "status": status,
        "quality_ok": None if quality is None else bool(quality.get("ok")),
        "quality_failures": [] if quality is None else quality.get("failures", []),
        "verify": verify,
        "pages": assembler.estimate_rendered_pages(),
        "target_pages": target_pages,
        "n_chapters": len(chapters),
        "n_paragraphs": sum(len(ch["paragraphs"]) for ch in chapters),
        "sha256": hashlib.sha256(out.read_bytes()).hexdigest(),
    }


def cmd_render(args) -> int:
    """阶段 3：merged.json → 完整 docx（退出码 0/3/4）。"""
    try:
        res = render_merged(args.work_dir, args.out, args.target_pages)
    except RenderInputError as exc:
        print(f"[render][输入非法] {exc}", file=sys.stderr)
        return RENDER_EXIT_INPUT

    print(f"[render] 章节 {res['n_chapters']}／正文 {res['n_paragraphs']} 段"
          f"／目标 {res['target_pages']} 页／估算 {res['pages']} 页 → {res['out']}")
    print(f"[render] 合稿状态 {res['status']}　章节质检 "
          f"{'跳过' if res['quality_ok'] is None else ('PASS' if res['quality_ok'] else 'FAILED')}"
          f"　正文唯一性 {'PASS' if res['verify']['ok'] else 'FAILED'}")
    print(f"[render] sha256 {res['sha256']}")
    if not res["ok"]:
        if res["status"] != "OK":
            print("[render][FAILED] 合稿状态不是 OK —— 缺章/坏文件/篇幅不足，须按 chapter_id 重派",
                  file=sys.stderr)
        for f in res["quality_failures"]:
            print(f"  - 质检 {f['kind']}　{f['detail']}", file=sys.stderr)
        for v in res["verify"]["violations"]:
            if v["duplicated"]:
                dup_txt = "、".join(f"{d['text']}×{d['count']}" for d in v["duplicated"])
                print(f"  - 正文重复 {v['chapter_id']}：{dup_txt}", file=sys.stderr)
            if v["missing"]:
                print(f"  - 正文缺失 {v['chapter_id']}：{'、'.join(v['missing'])}", file=sys.stderr)
        return RENDER_EXIT_QUALITY
    return RENDER_EXIT_OK


# ────────────────────────────────────────────────────────────────
# 入口
# ────────────────────────────────────────────────────────────────
def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(description="工程标书生成器 · 零配置 Agent 执笔流程（模板+界面模型增强）")
    sub = ap.add_subparsers(dest="cmd", required=True)

    def _common(p):
        p.add_argument("--tender-file", required=True, help="招标文件路径（.docx/.pdf）")
        p.add_argument("--target-pages", type=int, default=200, help="目标页数（默认200）")
        p.add_argument("--name", default=None, help="项目名称（缺省自动提取）")
        p.add_argument("--duration", type=int, default=None, help="工期日历天")
        p.add_argument("--work-content", default="", help="施工/服务内容概述")
        p.add_argument("--bid-type", choices=("construction", "service"), default=None)
        p.add_argument("--area", type=float, default=0.0, help="建筑面积 m²")
        p.add_argument("--structure-type", default="", help="结构类型")
        p.add_argument("--quality-target", default="合格", help="质量目标")
        p.add_argument("--divisions", nargs="*", default=[], help="分部分项工程列表")
        p.add_argument("--dark-bid", action="store_true", help="暗标模式")
        p.add_argument("--user-context", default=None, help="企业知识库 JSON 路径")
        p.add_argument("--parse-cache", default=None, help="解析结果缓存 JSON 路径")
        p.add_argument("--no-mask", action="store_true",
                       help="关闭出网前实体脱敏（prompts 内为真值；仅建议本地端点使用）")

    p_emit = sub.add_parser("emit", help="第一遍：探针收集写作 prompt + 模板降级稿")
    _common(p_emit)
    p_emit.add_argument("--out-dir", default="agent_flow", help="输出目录（默认 agent_flow/）")
    p_emit.set_defaults(func=cmd_emit)

    p_replay = sub.add_parser("replay", help="第二遍：注入 Agent 正文，产出增强稿 + 自检")
    p_replay.add_argument("--plan", required=True, help="plan.json 路径（emit 阶段产出）")
    p_replay.add_argument("--answers", required=True, help="answers.jsonl 路径（Agent 写好的正文）")
    p_replay.add_argument("--output", default=None, help="输出 docx 路径")
    p_replay.add_argument("--user-context", default=None, help="企业知识库 JSON 路径")
    p_replay.add_argument("--no-anchor", action="store_true",
                          help="不写入「响应要点：…」点题句（验收纯净测量用，避免覆盖率自证）")
    p_replay.add_argument("--no-mask", action="store_true",
                          help="不按 mask_map.json 还原实体真值（须与 emit 的 --no-mask 一致）")
    p_replay.set_defaults(func=cmd_replay)

    p_chapters = sub.add_parser("chapters", help="生成章节任务包 chapters.json（子 Agent 分派用）")
    _common(p_chapters)
    p_chapters.add_argument("--out-dir", default="agent_flow", help="输出目录（默认 agent_flow/）")
    p_chapters.add_argument("--outline", default=None, help="大纲（md/docx/json），缺省按评分项切章")
    p_chapters.set_defaults(func=cmd_chapters)

    p_merge = sub.add_parser("merge", help="合并章节答案 + 缺章检查 + replay 校验 + 质检")
    p_merge.add_argument("--work-dir", default="agent_flow", help="工作目录（含 answers/）")
    p_merge.add_argument("--target-pages", type=int, default=200, help="目标页数（默认200）")
    p_merge.set_defaults(func=cmd_merge)

    p_render = sub.add_parser(
        "render", help="阶段 3：merged.json → 完整 docx（确定性装配，复用现有装配链）")
    p_render.add_argument("--work-dir", default="agent_flow", help="工作目录（含 merged.json）")
    p_render.add_argument("--out", required=True, help="输出 docx 路径")
    p_render.add_argument("--target-pages", type=int, default=None,
                          help="目标页数（缺省按合并稿字数推导；给了会在不足时触发既有页数填充）")
    p_render.set_defaults(func=cmd_render)

    return ap


def main() -> int:
    args = build_parser().parse_args()
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
