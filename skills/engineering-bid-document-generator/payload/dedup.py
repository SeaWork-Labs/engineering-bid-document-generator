"""
防重 / 差异化生成引擎 v7.3
========================
对标喜鹊标书 AI 的「防重机制（随机特征矩阵 + 唯一指纹）」与 WPS 的「内容雷同风险规避」。

解决的核心合规痛点：标书查重已成合规红线，多个投标人用同一通用模型易产出相似内容。
本引擎在不依赖外部大模型的前提下，提供两层差异化能力：

  1. 措辞差异化旋转（rotate）：基于「项目指纹」对正文中的通用动词/名词做同义词轮换，
     使同一招标项目、不同投标人（或不同次运行）产出的文字明显不同，降低字面雷同率。
     ——旋转池均为工程标书领域等价、专业度一致的同义表述，不改变语义与承诺。
  2. 全文原创性自查（compute_self_similarity）：统计全文中重复句子比例，供评审报告披露，
     让"原创性"可量化、可核查（对标喜鹊的"差异化生成"承诺有迹可循）。

纯标准库实现，零新依赖。默认每次运行使用随机指纹 ⇒ 同项目两次生成内容不同。
"""
from __future__ import annotations

import hashlib
import io
import os
import re
from typing import Dict, List, Optional, Sequence

# ── 同义词轮换池 ────────────────────────────────────────────────────────
# 键：模板正文中常用的工程术语；值：可等价替换的表述。
#
# ⚠️ 准入四原则（PDCA-C2 定，新增词必须逐条对照）：
#   1. **语义真等价** —— 替换后原意不得漂移。
#      反例（已移除）：「进度」→「施工节拍」使「施工进度计划」变
#      「施工施工节拍计划」（撞词）；「目标」→「导向」使「将目标分解到岗」
#      变「将导向分解到岗」（不通）。
#   2. **词性一致** —— 替换词必须能占据原词的句法位置。
#      反例（已移除）：「确保」→「守住」("守住全过程可控" 错)。
#   3. **位置单一**（最难守、也最容易被忽略的一条）——
#      同一个词若在模板中既作**名词**（X的落实）又作**动词**（落实X），
#      就无法用单一变体表覆盖，必须整键移除。
#      实测病句：「落实材料进场检验」→「落地见效材料进场检验」（不及物变体带宾语）、
#      「有效防范」→「见效防范」、「交底培训」→「作业以训促战」。
#   4. **不与上下文撞词** —— 「明确界面划分」→「划清界面划分」即撞词。
#
# 被移除的键及其原因（勿重新加入）：
#   落实 / 有效 / 培训 / 明确 / 保障 / 管控 / 组织 / 到位 / 做好 / 提高 /
#   控制 / 科学 / 合理 / 高效 / 统筹 / 响应 / 目标 / 进度 / 安全 / 风险 /
#   建立 / 制定 / 强化 / 闭环
#   —— 均为「名词/动词/形容词多位置混用」或「变体无法覆盖全部位置」。
#
# 保底防线：`Differentiator.rotate_safe()` 替换后自检，
# 命中「相邻重复词 / 已知病句 / 长度暴增」时**回退原文**。
SYNONYMS: Dict[str, List[str]] = {
    # ── 动词（位置稳定，作谓语）──────────────────────────
    # 注意：「实施」已移除 —— 它既是动词（实施X）又是名词（实施过程／X的实施），
    # 变体「开展／落地」填进名词位会产出「开展过程」这类病句。
    # 「标准」已移除 —— 高频出现在复合词「标准化」中，替换后变「准则化作业」。
    "开展": ["组织", "实施", "推进"],
    "推进": ["驱动", "深化", "稳步实施"],
    "加强": ["强化", "夯实", "做实"],
    "完善": ["健全", "补齐", "做优"],
    "优化": ["精进", "改良", "提质"],
    "提升": ["增强", "跃升", "提档升级"],
    "检查": ["核查", "巡检", "复核"],
    # ── 名词（位置稳定，作主语/宾语/定语）────────────────
    "措施": ["办法", "举措", "手段"],
    "机制": ["体系", "制度", "流程"],
    "资料": ["档案", "台账", "过程记录"],
    # 「技术」「质量」均已移除 —— 它们是**核心专业术语**（BIM技术应用／技术交底／
    # 质量管理／质量保证／质量控制），替换会破坏术语一致性。
    # 实测后果：正文「BIM技术应用」被改写成「BIM工艺应用」，而评分覆盖率
    # 的关键词是「技术应用」，导致该项被误判「未响应」（3 分）。
    # 属跨轮次交互缺陷：C2 引入替换时只校验语法，没校验术语一致性。
    "方案": ["策划", "专项安排"],
    # ── 形容词/副词（修饰位置固定）────────────────────────
    "全面": ["全方位", "全维度"],
    "严格": ["从严", "刚性"],
    "持续": ["长效", "常态化"],
    # 「管理」名词/动词两用，但「管控」「治理」同样两用，可安全互替；
    # 不带「集约管理」这类多字变体（作谓语时不通行）
    "管理": ["管控", "治理"],
}

# 已知病句模式：替换后若命中，视为本次替换失败，回退原文（rotate_safe 使用）
_ROTATE_BAD_PATTERNS = [
    re.compile(r'([\u4e00-\u9fff]{2})\1'),          # 相邻重复词：施工施工 / 保障保障
    re.compile(r'的(?:掷地有声|一抓到底|久久为功|压实|拔高)'),  # 名词补语位放动词性表述
]


def default_fingerprint(project_info: Optional[Dict] = None) -> str:
    """生成默认指纹：项目名 + 运行随机盐 ⇒ 同项目每次运行内容不同。

    传入固定 project_info 且不希望随机时，调用方应自行传入固定 fingerprint。
    """
    name = (project_info or {}).get('name') or 'bid'
    salt = os.urandom(4).hex()
    return f"{name}|{salt}"


class Differentiator:
    """基于指纹的差异化生成器。"""

    def __init__(self, fingerprint: Optional[str] = None, project_info: Optional[Dict] = None):
        self.fingerprint = fingerprint or default_fingerprint(project_info)
        self._sentences: List[str] = []

    # ── 措辞旋转 ──────────────────────────────────────────────────────
    def rotate(self, text: str, salt: str = "", protect: Optional[Sequence[str]] = None) -> str:
        """对文本做同义词轮换。同一（指纹+盐）下结果确定；不同则结果不同。

        仅替换 SYNONYMS 中的通用术语，不触碰公司名/人名/星号条款/数字，保证承诺不变。
        salt：逐段加盐（如章节标题+段落序号），使同一模板套话在不同出现处发散，
        从而降低全文逐字重复率（P0-②）。salt 缺省时行为与旧版一致（向后兼容）。

        protect（PDCA-C4 新增）：**不参与替换**的片段，通常是章节标题 / 评分项名。
        为什么必须保护：这些是**术语**，改动会破坏与招标文件的一致性。
        实测后果：正文把「施工进度计划及保障措施」改写成「…及保障举措」，
        而评分覆盖率的关键词正是前者 → 该项被误判「未响应」（6 分）。
        做法是先挖成占位符，替换完再原样填回。

        v8.5 修复（取自 v8.1_fixed）：原实现按字典序逐键 .replace 会「链式二次替换」——
        例如「机制」→「闭环」后，新出现的「闭环」又被「闭环」→「PDCA循环」二次替换，
        在「闭环管理机制」上产出重复病句。现改为基于原始文本的单次左→右扫描
        （regex.sub 回调），被替换出的文本不再二次扫描，杜绝链式重复，
        同时每个键仍按指纹+盐稳定选变体，差异化与确定性不变。
        """
        if not text:
            return text
        tokens: Dict[str, str] = {}
        working = text
        if protect:
            for frag in protect:
                if frag and frag in working:
                    key = f'\x00{len(tokens)}\x00'
                    tokens[key] = frag
                    working = working.replace(frag, key)
        out = self._rotate_core(working, salt)
        for key, frag in tokens.items():
            out = out.replace(key, frag)
        return out

    def _rotate_core(self, text: str, salt: str = "") -> str:
        """实际执行同义词替换（不含保护逻辑）。"""
        pattern = re.compile('|'.join(re.escape(k) for k in SYNONYMS))

        def _repl(m):
            term = m.group(0)
            variants = SYNONYMS[term]
            if not variants:
                return term
            return variants[self._pick(term, len(variants), salt)]

        return pattern.sub(_repl, text)

    def _pick(self, salt_key: str, n: int, salt: str = "") -> int:
        h = hashlib.md5(f"{self.fingerprint}::{salt_key}::{salt}".encode("utf-8")).digest()
        return int.from_bytes(h[:4], "big") % n

    # ── 安全轮换（PDCA-C2 新增：带自检与回退）─────────────────────────
    def rotate_safe(self, text: str, salt: str = "",
                    protect: Optional[Sequence[str]] = None) -> str:
        """`rotate()` 的安全包装：替换后自检，不合格则**回退原文**。

        为什么需要：`rotate()` 是词级无差别替换，词表再怎么清洗也可能有漏网之鱼，
        而一旦替换失败产出的就是**病句**（比重复更致命）。实测踩到的三类：
            「确保全过程可控」→「守住全过程可控」   （词性错）
            「将目标分解到岗」→「将导向分解到岗」   （语义漂移）
            「施工进度计划」→「施工施工节拍计划」   （撞词重复）

        protect 见 `rotate()`：用于保护章节标题/评分项名等**术语**不被替换。

        自检规则：
            1. 出现相邻重复词（如「施工施工」）→ 回退；
            2. 命中 `_ROTATE_BAD_PATTERNS` 已知病句 → 回退；
            3. 长度较原文膨胀 > 60% → 回退（替换词过长会让句子失衡）。

        宁可不轮换（回到原文，最多重复），也不产出病句。
        """
        if not text:
            return text
        try:
            out = self.rotate(text, salt=salt, protect=protect)
        except Exception:  # noqa: BLE001 — 轮换失败不应阻断生成
            return text
        if not out or out == text:
            return text
        for pat in _ROTATE_BAD_PATTERNS:
            if pat.search(out):
                return text
        if len(out) > len(text) * 1.6:
            return text
        return out

    # ── 句子收集与原创性自查 ──────────────────────────────────────────
    def add_sentence(self, sentence: str) -> None:
        s = (sentence or "").strip()
        if len(s) >= 10:  # 过短句子不计入，避免误判
            self._sentences.append(s)

    @property
    def sentences(self) -> List[str]:
        return list(self._sentences)

    def self_similarity(self) -> float:
        return compute_self_similarity(self._sentences)

    def report(self) -> Dict[str, object]:
        return {
            "fingerprint": self.fingerprint,
            "sentence_count": len(self._sentences),
            "self_similarity": round(self.self_similarity(), 4),
        }


def _norm(s: str) -> str:
    """归一化句子：去空白与标点，便于重复判定。"""
    return re.sub(r"[\s，。；;、：:,.!！?？()（）\[\]【】\"'\"'“”]", "", s or "")


def compute_self_similarity(sentences: Sequence[str]) -> float:
    """计算重复句子比例 ∈ [0,1]。

    仅对长度 ≥ 12 的归一化句子做精确重复判定（短句重复属正常，不计入），
    返回「重复句数 / 总句数」。值越低代表原创性越高、雷同风险越小。
    """
    normed = [_norm(s) for s in sentences if len(_norm(s)) >= 12]
    if not normed:
        return 0.0
    seen = set()
    dup = 0
    for n in normed:
        if n in seen:
            dup += 1
        else:
            seen.add(n)
    return dup / len(normed)


# ═══════════════════════════════════════════════════════════════════════════
# T5 · 三维查重引擎（文本层 SimHash / 结构层 / 元数据层 / 图像层可选 OCR）
# 纯标准库实现；图像层 OCR 为可选依赖（pytesseract），缺失则优雅跳过。
# ═══════════════════════════════════════════════════════════════════════════
def _char_shingles(text: str, k: int = 2) -> List[str]:
    """中文无空格，用字符 k-gram 切词（避免引入 jieba 依赖）。"""
    t = (text or "").strip()
    if len(t) < k:
        return [t] if t else []
    return [text[i:i + k] for i in range(len(text) - k + 1)]


def _hash64(token: str) -> int:
    """稳定的 64-bit 哈希（与平台/运行无关）。"""
    return int.from_bytes(hashlib.md5(token.encode("utf-8")).digest()[:8], "big")


class SimHash:
    """局部敏感哈希：用词频加权的 64-bit 指纹，近义文本汉明距离小。"""

    def __init__(self, bits: int = 64):
        self.bits = bits

    def fingerprint(self, text: str) -> int:
        counts: Dict[str, int] = {}
        for sh in _char_shingles(text):
            counts[sh] = counts.get(sh, 0) + 1
        vec = [0] * self.bits
        for tok, w in counts.items():
            h = _hash64(tok)
            for i in range(self.bits):
                if (h >> i) & 1:
                    vec[i] += w
                else:
                    vec[i] -= w
        fp = 0
        for i in range(self.bits):
            if vec[i] > 0:
                fp |= (1 << i)
        return fp

    @staticmethod
    def hamming(a: int, b: int) -> int:
        return (a ^ b).bit_count() if hasattr(int, "bit_count") else bin(a ^ b).count("1")


def simhash_self_similarity(sentences: Sequence[str], threshold: int = 3) -> float:
    """近义重复句比例 ∈ [0,1]：两两汉明距离 < threshold 视为近重复。

    比精确重复更宽容，能捕捉「换汤不换药」的雷同表述。
    """
    fps = [SimHash().fingerprint(s) for s in sentences if len(_norm(s)) >= 12]
    n = len(fps)
    if n < 2:
        return 0.0
    near = 0
    for i in range(n):
        for j in range(i + 1, n):
            if SimHash.hamming(fps[i], fps[j]) <= threshold:
                near += 1
    pairs = n * (n - 1) // 2
    return near / pairs if pairs else 0.0


def _split_sections(headings: Sequence[str]) -> List[List[str]]:
    """按一级/二级标题切分章节，返回每章的子标题 token 列表。"""
    sections: List[List[str]] = []
    cur: List[str] = []
    for h in headings:
        t = (h or "").strip()
        if not t:
            continue
        if _is_top_heading(h):
            if cur:
                sections.append(cur)
            cur = [t]
        else:
            cur.append(t)
    if cur:
        sections.append(cur)
    return sections


def _is_top_heading(text: str) -> bool:
    """粗判是否为章节大标题（用于切分，不依赖 docx style）。"""
    return bool(re.match(r"^\s*(第[一二三四五六七八九十\d]+[章节点节]|[0-9]+[\.\、]|\(\s*[0-9]+\s*\))", text or ""))


def structure_similarity(headings: Sequence[str]) -> float:
    """结构层相似度 ∈ [0,1]：章节子标题集合两两 Jaccard 的平均/最大值。

    反映「章节骨架是否高度雷同」——技术标常出现多章结构套同一个模板。
    单章或结构稀疏时返回 0（无可比性）。
    """
    sections = _split_sections(headings)
    if len(sections) < 2:
        return 0.0
    sets = [set(_char_shingles(" ".join(s), 3)) for s in sections]
    sets = [s for s in sets if s]
    if len(sets) < 2:
        return 0.0
    sims = []
    for i in range(len(sets)):
        for j in range(i + 1, len(sets)):
            u = sets[i] | sets[j]
            inter = sets[i] & sets[j]
            sims.append(len(inter) / len(u) if u else 0.0)
    return max(sims) if sims else 0.0


def metadata_leak(doc_path: str) -> Dict[str, object]:
    """元数据层：检出文档属性/编辑痕迹中可能泄漏身份的字段（暗标敏感）。

    纯 python-docx 读取 core_properties；返回 {leak: bool, fields: [...]}。
    """
    res: Dict[str, object] = {"leak": False, "fields": []}
    try:
        from docx import Document
        doc = Document(doc_path)
        cp = doc.core_properties
        fields = {}
        for f in ("author", "last_modified_by", "company", "title"):
            v = getattr(cp, f, None)
            if v:
                fields[f] = str(v)
        res["fields"] = fields
        res["leak"] = bool(fields)
    except Exception:  # noqa: BLE001
        res["leak"] = False
    return res


def ocr_self_similarity(doc_path: str) -> Optional[float]:
    """图像层（可选）：对文档内嵌图片做 OCR，计算 OCR 文本自相似率。

    依赖 pytesseract + PIL；任一缺失或无可 OCR 图片时返回 None（优雅跳过）。
    绝不抛异常，避免影响主流程。
    """
    try:
        import pytesseract  # type: ignore
        from PIL import Image  # type: ignore
    except Exception:  # noqa: BLE001
        return None
    try:
        from docx import Document
        from docx.oxml.ns import qn
        doc = Document(doc_path)
        texts: List[str] = []
        for rel in doc.part.rels.values():
            if "image" in rel.reltype:
                try:
                    blob = rel.target_part.blob
                    if not blob:
                        continue
                    img = Image.open(io.BytesIO(blob))
                    txt = pytesseract.image_to_string(img, lang="chi_sim+eng")
                    if txt.strip():
                        texts.append(txt)
                except Exception:  # noqa: BLE001
                    continue
        if len(texts) < 2:
            return None
        return simhash_self_similarity(texts)
    except Exception:  # noqa: BLE001
        return None


def compute_self_similarity_3d(doc_path: str) -> Dict[str, object]:
    """T5 主入口：对单份生成稿做三维（文本/结构/元数据）+ 可选图像层查重。

    Returns:
        {
          'status', 'text_self_similarity', 'simhash_self_similarity',
          'structure_similarity', 'metadata_leak', 'metadata_fields',
          'ocr_self_similarity', 'layers', 'markdown_path'
        }
    文本层默认开启；结构层/元数据层随文档结构自动计算；图像层仅 OCR 可用时产出。
    """
    try:
        from docx import Document
        doc = Document(doc_path)
    except Exception as exc:  # noqa: BLE001
        return {"status": "error", "error": str(exc)}

    sentences: List[str] = []
    headings: List[str] = []
    for p in doc.paragraphs:
        t = (p.text or "").strip()
        if not t:
            continue
        style = ""
        try:
            style = (p.style.name or "") if p.style else ""
        except Exception:
            style = ""
        if style.startswith("Heading") or _is_top_heading(t):
            headings.append(t)
        # 按中文句末标点切句
        for seg in re.split(r"[。！？；\n]", t):
            seg = seg.strip()
            if len(seg) >= 8:
                sentences.append(seg)

    text_sim = compute_self_similarity(sentences)
    sim_sim = simhash_self_similarity(sentences)
    struct_sim = structure_similarity(headings)
    meta = metadata_leak(doc_path)
    ocr_sim = ocr_self_similarity(doc_path)

    # 综合文本重复率：精确 + 近义，取较严重者（保守披露）
    text_layer = max(text_sim, sim_sim)

    out = {
        "status": "ok",
        "text_self_similarity": round(text_sim, 4),
        "simhash_self_similarity": round(sim_sim, 4),
        "structure_similarity": round(struct_sim, 4),
        "metadata_leak": bool(meta.get("leak")),
        "metadata_fields": meta.get("fields", {}),
        "ocr_self_similarity": (round(ocr_sim, 4) if ocr_sim is not None else None),
        "layers": {
            "text": round(text_layer, 4),
            "structure": round(struct_sim, 4),
            "metadata": bool(meta.get("leak")),
            "image": (round(ocr_sim, 4) if ocr_sim is not None else "未启用(OCR依赖缺失)"),
        },
    }
    return out
