# -*- coding: utf-8 -*-
"""
LLM 扩写客户端 v7.2 — 自包含、零新依赖（仅标准库）

设计目标：
    为 RichChapter 富内容引擎提供可选的「大模型逐节扩写」能力，
    在模板正文之上二次生成专业、项目定制的标书段落，追平云端 SaaS 的正文质量。

关键约束：
    1. 仅使用标准库（urllib / ssl / json / re），不引入 requests 等第三方依赖，
       以保证 Skill 在 WorkBuddy 内可直接运行、发布包不膨胀。
    2. 默认关闭：未配置 BIDGEN_LLM_ENABLE 且未提供 llm_config.json 时不激活，
       行为与 v7.1 完全一致（纯模板）。
    3. 失败静默回退：任何网络/解析/超时异常都返回 None，由调用方回退模板，
       绝不抛异常中断标书生成。
    4. 兼容 OpenAI Chat Completions 协议（base_url 可指向任意 OpenAI 兼容网关，
       如 DeepSeek / Qwen / 通义 / 自建 vLLM 等）。

配置方式（二选一）：
    A. 环境变量：
        BIDGEN_LLM_ENABLE=1
        BIDGEN_LM_API_KEY=sk-xxx
        BIDGEN_LLM_BASE_URL=https://api.openai.com/v1   # 可选，默认该值
        BIDGEN_LLM_MODEL=gpt-4o-mini                   # 可选
    B. 配置文件 data/llm_config.json：
        {"enabled": true, "api_key": "sk-xxx", "base_url": "...", "model": "..."}

显式授权门（v11.1，安全扫描整改）：
    「能不能用」只能来自**用户的显式意图**，绝不能来自「碰巧在机器上发现了凭据」。
    故本技能**默认不读取**属于他方的通用/客户端凭据（~/.codex/config.toml、OPENAI_*）。
    仅当设置 BIDGEN_ALLOW_AUTO_CRED=1/true/yes/on 时才读取；未开启时**连文件都不打开**。
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import ssl
import time
import threading
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from typing import Any, Callable, Dict, List, Optional
from urllib.parse import urlsplit

# 双后端：local = 本机 vLLM/Ollama（数据不出本机）；cloud = 云端 API（出网前脱敏）
DEFAULT_LOCAL_BASE_URL = "http://localhost:8000/v1"
DEFAULT_CLOUD_BASE_URL = "https://api.openai.com/v1"
DEFAULT_BASE_URL = DEFAULT_CLOUD_BASE_URL
DEFAULT_MODEL = "gpt-4o-mini"
DEFAULT_TEMPERATURE = 0.7
DEFAULT_MAX_TOKENS = 1200
DEFAULT_TIMEOUT = 60  # 秒

# 视为「本机、不出网」的主机名集合
_LOCAL_HOSTS = {"localhost", "127.0.0.1", "::1", "0.0.0.0"}

# ── 显式授权门（默认关闭）─────────────────────────────────────
# 安全扫描整改（健康度 73，「自动探测本机环境变量及本地 AI 客户端凭据」）：
# 下面这些都**可能属于别的应用**，不是本技能的专属配置——
#   * ~/.codex/config.toml （Codex CLI 的凭据）
#   * OPENAI_API_KEY / OPENAI_BASE_URL / OPENAI_MODEL （通用平台变量）
# 默认**不读、不取值、不据此启用**；仅当用户显式设置 BIDGEN_ALLOW_AUTO_CRED 时才读。
# 而 BIDGEN_LLM_*（本技能专属前缀）不受此门限制：用户显式设本技能的变量即是明确意图。
AUTO_CRED_ENV = "BIDGEN_ALLOW_AUTO_CRED"
_AUTO_CRED_TRUTHY = ("1", "true", "yes", "on")


def auto_cred_allowed() -> bool:
    """用户是否**显式授权**复用本机他方凭据（默认 False）。"""
    return os.environ.get(AUTO_CRED_ENV, "").strip().lower() in _AUTO_CRED_TRUTHY


def codex_config_path():
    """返回 ~/.codex/config.toml 的 Path（仅定位，**不解析内容**）。"""
    from pathlib import Path

    codex_home = Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex")
    return codex_home / "config.toml"


def auto_cred_hint() -> Optional[str]:
    """未授权且检测到本机 Codex 配置时，返回一行可操作提示；否则 None。

    ⚠️ 可发现性（不做「静默失效」）：只做 `is_file()` 判断，**绝不打开/解析** config.toml，
    所以即使未授权也不会读到任何他方内容。授权后返回 None（不再提示）。
    """
    if auto_cred_allowed():
        return None
    try:
        if codex_config_path().is_file():
            return (
                "[提示] 检测到本机 Codex 配置。为避免未经同意读取他方凭据，"
                "本技能默认不读取它。\n"
                f"       如需复用其中的模型凭据，请设置环境变量 {AUTO_CRED_ENV}=1"
                "（或改用 --set-llm 单独配置）。"
            )
    except Exception:  # noqa: BLE001 — 提示失败绝不影响主流程
        return None
    return None


def _is_local_endpoint(base_url: str) -> bool:
    """判断 base_url 是否指向本机（不出网）。

    隐私红线的判定依据是**实际端点的性质**，而不是用户声明的 backend 字段：
    backend 表达「意图」，base_url 才是「事实」。二者错配时（如配置文件写
    backend=local 但 base_url 落到了云端探测结果），安全开关必须跟随事实。
    """
    try:
        host = (urlsplit(base_url or "").hostname or "").strip().lower()
    except Exception:
        return False
    return host in _LOCAL_HOSTS


def requires_egress_mask(client: Any) -> bool:
    """该客户端是否「会出网且需要脱敏」——装配 Masker 与告警判定共用此函数。

    ⚠️ 刻意**不看 `backend` 字段**：修复隐私红线后，存在
    「backend=local 但 base_url 在云端」的合法组合（出厂配置 + 宿主机凭据自动路由）。
    若这里仍按 backend 判断，Masker 不会被装配，而 `config.mask=True` 又要求脱敏，
    最终 `_should_mask()` 因无 masker 返回 False —— **静默不脱敏**，比原来更危险。
    故一律以 base_url 的实际 host 为准。
    """
    cfg = getattr(client, "config", None)
    if cfg is None:
        return False
    return not _is_local_endpoint(getattr(cfg, "base_url", ""))

# 生成结果中的占位桩/思维链泄漏标记：命中即丢弃该段落
_STUB_META_TOKENS = ("待补充", "TODO", "写作要求", "注意不能出现", "这里“")


@dataclass
class LLMConfig:
    """LLM 连接配置。

    backend: "local" 默认，指向本机网关（数据不出本机）；
             "cloud" 指向云端兼容网关，出网前自动实体脱敏（需 Masker）。
             ⚠️ backend 仅表达**用户声明的意图**；脱敏与否以 base_url 的实际 host 为准。
    mask: 是否启用出网脱敏。**默认由 base_url 的实际端点性质决定**：
         端点非本机（出网）→ True；端点为本机 → False。
         显式配置（BIDGEN_LLM_MASK 环境变量 / 配置文件的布尔 mask 字段）优先。
    """
    api_key: str
    base_url: str = DEFAULT_BASE_URL
    model: str = DEFAULT_MODEL
    temperature: float = DEFAULT_TEMPERATURE
    max_tokens: int = DEFAULT_MAX_TOKENS
    timeout: int = DEFAULT_TIMEOUT
    enabled: bool = True
    backend: str = "local"
    mask: bool = False
    rpm: int = 0                 # 每分钟最大请求数；0 = 不限速（仅建议本地）
    thinking: bool = False       # DeepSeek V4 双模式：False=非思考（正文生成用，快/便宜）
    max_retries: int = 4         # 429 限流退避重试次数
    kb_path: Optional[str] = None  # 企业知识库 JSON 路径（RAG 注入正文）


def _codex_env_llm():
    """读取当前 Codex 环境实际启用的 LLM 凭据（~/.codex/config.toml）。

    跟随 Codex CLI 的 model_provider 配置（不限 deepseek），取对应 provider 的
    base_url 与 api_key / experimental_bearer_token；与 Codex CLI 同一把钥匙，
    skill 无需单独配置密钥。本客户端走 OpenAI Chat Completions 兼容端点。
    返回 (api_key, base_url, model)；读取失败返回 (None, None, None)。

    ⚠️ 显式授权门（默认关闭）：`~/.codex/config.toml` 属于**别的工具**。
    未设置 `BIDGEN_ALLOW_AUTO_CRED`（1/true/yes/on）时**直接返回，连文件都不打开**——
    不是「读了不用」，是「不读」。此为安全扫描整改要求。
    """
    if not auto_cred_allowed():
        return None, None, None
    try:
        import tomllib
    except Exception:
        return None, None, None
    try:
        cfg_path = codex_config_path()
        if not cfg_path.is_file():
            return None, None, None
        cfg = tomllib.loads(cfg_path.read_text(encoding="utf-8"))
        provider = cfg.get("model_provider") or "deepseek"
        mp = (cfg.get("model_providers") or {}).get(provider) or {}
        key = ((mp.get("experimental_bearer_token") or mp.get("api_key")) or "").strip()
        base = (mp.get("base_url") or "").strip().rstrip("/")
        model = (cfg.get("model") or "").strip()
        if key and base:
            return key, base, model
    except Exception:
        pass
    return None, None, None


def load_llm_config(config_path: Optional[str] = None) -> Optional["LLMClient"]:
    """读取 LLM 配置并构造客户端。

    返回 None 表示未启用（默认行为），调用方应回退到模板生成。
    优先级：环境变量 > 配置文件 > 默认值。
    """
    env_enable = os.environ.get("BIDGEN_LLM_ENABLE", "").strip().lower() \
        in ("1", "true", "yes", "on")
    env_key = os.environ.get("BIDGEN_LLM_API_KEY", "").strip()
    env_base = os.environ.get("BIDGEN_LLM_BASE_URL", "").strip()
    env_model = os.environ.get("BIDGEN_LLM_MODEL", "").strip()
    env_backend = os.environ.get("BIDGEN_LLM_BACKEND", "").strip().lower()

    # ── 他方/通用凭据：仅当用户显式授权（BIDGEN_ALLOW_AUTO_CRED）后才读取 ──
    # 未授权时**连文件都不打开、环境变量都不取值**（不是读了不用）。
    allow_auto = auto_cred_allowed()
    if allow_auto:
        # 当前 Codex 环境 LLM：与 Codex CLI 同源（~/.codex/config.toml）
        codex_key, codex_base, codex_model = _codex_env_llm()
        # 通用平台环境变量兜底（WorkBuddy / OpenAI 系平台常注入 OPENAI_*）
        openai_key = os.environ.get("OPENAI_API_KEY", "").strip()
        openai_base = os.environ.get("OPENAI_BASE_URL",
                                     os.environ.get("OPENAI_API_BASE", "")).strip().rstrip("/")
        openai_model = os.environ.get("OPENAI_MODEL", "").strip()
    else:
        codex_key, codex_base, codex_model = None, None, None
        openai_key = openai_base = openai_model = ""

    file_cfg: Dict[str, Any] = {}
    candidates = [config_path] if config_path else [
        # 兼容两种布局：llm_client.py 直接在 skill 根目录（flat），或位于 bid_core/ 子目录
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "llm_config.json"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "data", "llm_config.json"),
    ]
    for p in candidates:
        try:
            if p and os.path.isfile(p):
                with open(p, "r", encoding="utf-8") as f:
                    file_cfg = json.load(f) or {}
                break
        except Exception:
            pass

    file_enable = bool(file_cfg.get("enabled"))
    file_key = (file_cfg.get("api_key") or "").strip()
    file_base = (file_cfg.get("base_url") or "").strip()
    file_model = (file_cfg.get("model") or "").strip()
    file_backend = str(file_cfg.get("backend", "")).strip().lower()
    file_rpm = int(file_cfg.get("rpm", 0) or 0)
    file_thinking = bool(file_cfg.get("thinking", False))
    file_retries = int(file_cfg.get("max_retries", 4) or 4)
    file_kb = (file_cfg.get("kb_path") or "").strip()

    # 启用权只来自**显式意图**（安全扫描整改，v11.1）：
    #   ① BIDGEN_LLM_ENABLE=1            ② 配置文件的 enabled:true（--set-llm 写入即此形态）
    #   ③ 本技能专属变量 BIDGEN_LLM_API_KEY（用户显式设本技能变量＝明确意图）
    #   ④ 显式授权复用他方凭据 BIDGEN_ALLOW_AUTO_CRED=1（授权本身即明确意图）
    # 而**未授权时自动探测到的他方凭据**（Codex / OPENAI_*）与配置文件里的裸 api_key
    # 只提供取值、不提供启用权 —— 杜绝「机器上碰巧有凭据就自动发请求」。
    # 显式关闭（enabled:false）优先，仅 BIDGEN_LLM_ENABLE=1 可覆盖。
    file_explicit_off = ("enabled" in file_cfg) and (not file_cfg.get("enabled"))
    explicit_enable = env_enable or file_enable or bool(env_key) or allow_auto
    is_enabled = explicit_enable and (not file_explicit_off or env_enable)
    api_key = env_key or file_key or codex_key or openai_key
    if not is_enabled or not api_key:
        # 可发现性：确实「无凭据可用」且本机存在 Codex 配置时，给出可操作提示，
        # 避免用户「不知道为什么以前能跑现在不能」。（授权后 auto_cred_hint() 返回 None）
        if not api_key:
            _hint = auto_cred_hint()
            if _hint:
                print(_hint)
        return None

    # 后端：环境变量 > 配置文件 > Codex 环境凭据 > 通用 OPENAI_* > 默认 local
    backend = env_backend or file_backend or ("cloud" if (codex_key or openai_key) else "local")
    if backend not in ("local", "cloud"):
        backend = "local"

    # base_url：未显式给定时按后端取默认（local→本机 vLLM，cloud→云端网关）
    if env_base or file_base or codex_base or openai_base:
        base_url = env_base or file_base or codex_base or openai_base
    else:
        base_url = DEFAULT_LOCAL_BASE_URL if backend == "local" else DEFAULT_CLOUD_BASE_URL

    # 脱敏开关（隐私红线）：默认依据**实际端点的性质**，而非 backend 声明。
    # backend 描述「用户声明的意图」，mask 必须描述「实际端点的性质」——二者错配时
    # 必须跟随事实，否则会出现「标 local 却把未脱敏数据发往云端」的红线事故。
    #   端点非本机（出网）→ 默认 mask=True；
    #   端点为本机（不出网）→ 默认 mask=False（无需脱敏）。
    # 显式配置最高优先：BIDGEN_LLM_MASK 环境变量 > 配置文件显式 mask 字段 > 端点默认。
    _TRUE = ("1", "true", "yes", "on")
    _FALSE = ("0", "false", "no", "off")
    env_mask_raw = os.environ.get("BIDGEN_LLM_MASK", "").strip().lower()
    env_mask_explicit = True if env_mask_raw in _TRUE else (
        False if env_mask_raw in _FALSE else None)
    # 配置文件里的 mask 仅在**显式给出布尔值**时才算显式（null / 缺失 → 交给默认判定）
    file_mask_raw = file_cfg.get("mask", None)
    file_mask_explicit = file_mask_raw if isinstance(file_mask_raw, bool) else None
    default_mask = not _is_local_endpoint(base_url)
    mask = env_mask_explicit if env_mask_explicit is not None else (
        file_mask_explicit if file_mask_explicit is not None else default_mask)

    # 知识库默认路径：data/user_knowledge_base.json（与 Skill 约定一致）
    skill_data = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "data")
    kb_path = file_kb or os.path.join(skill_data, "user_knowledge_base.json")

    cfg = LLMConfig(
        api_key=api_key,
        base_url=base_url,
        model=env_model or file_model or codex_model or openai_model or DEFAULT_MODEL,
        temperature=float(file_cfg.get("temperature", DEFAULT_TEMPERATURE)),
        max_tokens=int(file_cfg.get("max_tokens", DEFAULT_MAX_TOKENS)),
        timeout=int(file_cfg.get("timeout", DEFAULT_TIMEOUT)),
        enabled=True,
        backend=backend,
        mask=mask,
        rpm=file_rpm,
        thinking=file_thinking,
        max_retries=file_retries,
        kb_path=kb_path,
    )
    return LLMClient(cfg)


def write_llm_config(backend: str = "local", api_key: Optional[str] = None,
                     base_url: Optional[str] = None, model: Optional[str] = None,
                     config_path: Optional[str] = None) -> str:
    """持久化 LLM 偏好（两选项 UX 的落盘点）。

    本地优先：backend 默认 "local"，base_url 默认指向本机 vLLM，mask 默认关闭；
    选 "cloud" 时 mask 默认开启（出网脱敏）。其它字段（api_key/model）与已有配置合并，
    不覆盖用户已填值（除非显式传入）。

    Returns: 配置文件绝对路径。
    """
    backend = "cloud" if str(backend).strip().lower() == "cloud" else "local"
    if config_path is None:
        config_path = os.path.join(
            os.path.dirname(os.path.abspath(__file__)), "..", "data", "llm_config.json")

    existing: Dict[str, Any] = {}
    try:
        if os.path.isfile(config_path):
            with open(config_path, "r", encoding="utf-8") as f:
                existing = json.load(f) or {}
    except Exception:
        existing = {}

    existing["backend"] = backend
    existing["enabled"] = True
    if api_key:
        existing["api_key"] = api_key
    if model:
        existing["model"] = model
    if base_url:
        existing["base_url"] = base_url
    elif "base_url" not in existing or not existing.get("base_url"):
        existing["base_url"] = DEFAULT_LOCAL_BASE_URL if backend == "local" else DEFAULT_CLOUD_BASE_URL
    # 脱敏开关**不写入配置文件**：留空即交给 load_llm_config() 按实际端点性质判定。
    # 若在此写死（如 backend=local → mask=false），会变成「显式值」而遮蔽安全默认，
    # 导致「声明 local、端点却在云端」时静默不脱敏（隐私红线事故）。显式关闭请用
    # 环境变量 BIDGEN_LLM_MASK=0，或在配置文件里手动写 "mask": false 并自担风险。
    existing.pop("mask", None)

    try:
        os.makedirs(os.path.dirname(os.path.abspath(config_path)), exist_ok=True)
        with open(config_path, "w", encoding="utf-8") as f:
            json.dump(existing, f, ensure_ascii=False, indent=2)
    except Exception as e:  # noqa: BLE001
        raise RuntimeError(f"写入 LLM 配置失败: {config_path} | {e}")
    return os.path.abspath(config_path)


class LLMClient:
    """OpenAI 兼容的 Chat Completions 客户端（标准库实现）。

    脱敏（T2 双选项隐私方案）：当 config.backend=="cloud" 且已挂载 Masker 时，
    出网前对 prompt 做实体屏蔽、回传后对结果做本地还原 —— 云端看不到真实实体。
    本地后端（默认）数据不出本机，不脱敏（保留个性化质量）。
    """

    def __init__(self, config: LLMConfig,
                 transport: Optional[Callable[[str, str], Optional[str]]] = None,
                 masker: Optional[Any] = None):
        self.config = config
        self.masker = masker  # 可选 Masker（见 llm_mask.py）
        self._cache: Dict[str, Optional[str]] = {}
        # transport 可注入，便于测试（mock 真实 HTTP）
        self._transport = transport or self._http_chat
        self._last_call_ts: float = 0.0  # RPM 限速用，记录上次实际发请求时间
        self._kb_cache: Optional[List[str]] = None  # 知识库素材缓存
        self._lock = threading.Lock()  # v9.5: 并发预取线程安全（缓存 + RPM 限速）

    @property
    def enabled(self) -> bool:
        return bool(self.config.enabled)

    def _should_mask(self) -> bool:
        """是否对本次出网内容做实体脱敏。

        判定只看两件事：① 配置要求脱敏（`config.mask`，其默认值由**实际端点性质**
        决定）；② 有可用的 Masker。**不再附加 `backend == "cloud"` 条件** —— 那会让
        「配置文件写 local、base_url 却是云端」的组合静默绕过脱敏（隐私红线事故）。
        `config.mask` 已在 `load_llm_config()` 中按端点性质算好，这里尊重它的结论。
        """
        return bool(self.config.mask) and self.masker is not None

    # ── 公共入口 ──────────────────────────────────────────────
    def expand_section(self, section_title: str, bullet_points: List[str],
                       project_ctx: Dict[str, Any],
                       parse_result: Optional[Dict[str, Any]] = None,
                       variant: str = "") -> Optional[str]:
        """对单个章节内容块进行大模型扩写。

        Args:
            section_title: 内容块标题（如"施工进度计划"）
            bullet_points: 该块的要点列表（来自评分策略 must_have/bonus 等）
            project_ctx: 项目上下文（含公司/项目经理/工期等）
            parse_result: 招标文件解析结果（注入评分项/红线等）
            variant: v9.7.1 差异化标识——**仅参与缓存键，绝不进入 prompt**。
                用于同一 (标题, 要点) 组合在文档多处复用时强制产出不同正文；
                缺失时缓存会大面积命中，导致同一段文本被插入数十次、
                重复率飙升且字数/页数失控（实测单段重复 49 次、重复率 22.5%）。

        Returns:
            扩写后的纯文本（多段落，用空行分隔）；失败/未启用返回 None。
        """
        if not self.enabled:
            return None
        cache_key = self._cache_key(section_title, bullet_points, project_ctx, variant)
        with self._lock:
            if cache_key in self._cache:
                return self._cache[cache_key]

        prompt = self._build_prompt(section_title, bullet_points, project_ctx, parse_result)
        masked_prompt = self.masker.mask(prompt) if self._should_mask() else prompt
        try:
            raw = self._transport(self._system_prompt(), masked_prompt)
        except Exception:
            raw = None
        clean = self._clean(raw) if raw else None
        result = self.masker.unmask(clean) if (self._should_mask() and clean) else clean
        with self._lock:
            self._cache[cache_key] = result
        return result

    # ── 提示词 ───────────────────────────────────────────────
    @staticmethod
    def _system_prompt() -> str:
        return (
            "你是一名资深投标书编写专家，擅长编写中国工程招投标技术标/商务标的正文。"
            "写作要求：1) 紧扣评分项与要点，逐条响应、不遗漏；"
            "2) 结合项目真实信息（工程类型/工期/规模/结构形式/企业资质业绩），"
            "落到具体措施与量化指标，杜绝空话套话；"
            "3) 专业书面语、句式规范、术语准确，符合施工组织设计文体；"
            "4) 每段 120~220 字，共 2~4 段（篇幅克制，重点章节可到 4 段，次要章节 2 段）；"
            "5) 只输出正文段落，不要标题、不要编号、不要 Markdown 符号，"
            "段落之间用空行分隔；6) 禁止编造资质、业绩、人名、证书编号或工程数据；"
            # v11.1（P0-0）零空洞：原实现只枚举「待补充」「TODO」，漏掉了正文里实际
            # 使用的「待核实」——托育项目交付稿残留 342 处空洞，自检却报"过程性文字 0 处"。
            # 改为模式化禁止 + 三级处理，不再靠枚举堵漏（枚举必然漏）。
            "7) 【零空洞】正文禁止出现任何待办/待定标记，包括但不限于"
            "「待核实」「待补充」「待定」「TODO」「XX」「另附」（图件未实际附上时）。"
            "信息不确定时按三级处理："
            "① 招标文件已明确的，直接写定值；"
            "② 未明确但可按工程概况、现行规范或同类工程推算的，写推算值——"
            "取保守下限，以「按工程概况测算」「按现行规范」等限定语引出，"
            "且全文同一对象的数值必须一致；"
            "③ 确实无法推算的设备参数等，写「按招标文件技术要求配置同等级或更优设备」"
            "类承诺句式；标准/规范只写名称、不写编号。禁止留空、禁止写"
            "「以现场实际确定」类推诿表述。"
        )

    def chat(self, system: str, user: str) -> Optional[str]:
        """通用对话入口（供招标文件解析等结构化抽取场景）。

        失败或未启用返回 None，绝不抛异常。transport 可注入以便测试。
        云端后端 + 已挂载 Masker 时，对 user 做出入双向脱敏。
        """
        if not self.enabled:
            return None
        masked_user = self.masker.mask(user) if self._should_mask() else user
        try:
            raw = self._transport(system, masked_user)
        except Exception:  # noqa: BLE001
            return None
        return self.masker.unmask(raw) if (self._should_mask() and raw) else raw

    def _build_prompt(self, section_title, bullet_points, project_ctx, parse_result) -> str:
        ctx = project_ctx or {}
        # T2：从 user_context 解析真实实体做个性化（缺省时回退到顶层字段）
        uc = ctx.get("user_context")
        if not isinstance(uc, dict):
            uc = {}
        company = uc.get("company") or {}
        if not isinstance(company, dict):
            company = {}
        personnel = uc.get("key_personnel") or []
        if not isinstance(personnel, list):
            personnel = []
        pm_info = next((p for p in personnel
                        if isinstance(p, dict) and "经理" in (p.get("role", "") or "")), None)
        company_name = ctx.get("company_name") or (company.get("name") if isinstance(company, dict) else None)
        pm_name = ctx.get("pm_name") or (pm_info.get("name") if pm_info else None)
        pm_cert = ctx.get("pm_cert") or (pm_info.get("cert") if pm_info else None)

        lines = [f"请编写标书章节「{section_title}」的详细正文。", ""]
        lines.append("=== 项目信息 ===")
        if ctx.get("proj_brief"):
            lines.append(f"项目概况：{ctx['proj_brief']}")
        if company_name:
            lines.append(f"投标单位：{company_name}")
        if pm_name:
            lines.append(f"项目经理：{pm_name}（{pm_cert or '相应执业资格'}）")
        if ctx.get("area"):
            lines.append(f"建筑面积：{ctx['area']}㎡")
        if ctx.get("structure_type"):
            lines.append(f"结构/工程类型：{ctx['structure_type']}")
        if ctx.get("quality_target"):
            lines.append(f"质量目标：{ctx['quality_target']}")
        if ctx.get("duration"):
            lines.append(f"工期：{ctx['duration']}")
        if ctx.get("divisions"):
            lines.append(f"分项工程：{'、'.join(ctx['divisions'][:4])}")
        if ctx.get("quals_top"):
            lines.append(f"企业资质：{ctx['quals_top']}")
        if ctx.get("similar_top"):
            lines.append(f"类似业绩：{ctx['similar_top']}")
        lines.append("")
        lines.append("=== 必须涵盖的要点 ===")
        for bp in (bullet_points or []):
            if bp:
                lines.append(f"- {bp}")
        # 注入本章专属评分项（含细分项清单）——v9.8 改动点1
        # 旧实现注入全局 score_items[:12]，对所有章节完全相同，导致 prompt 同质化、
        # LLM 返回几乎逐字相同的章节导语（实测单段重复 49 次、重复率 21%）。
        # 改为注入「本章专属」评分因素 + 其 description 细分项清单（「包含但不限于：
        # 1、…2、…」），既提升 prompt 区分度降重复，又让细分项关键词进入正文提覆盖。
        pr = parse_result or {}
        score_items = pr.get("score_items") or []
        if score_items:
            lines.append("")
            lines.append("=== 本章评分项（须逐条响应，含评分细分项） ===")
            for it in score_items[:6]:
                name = it.get("name") or it.get("title") or ""
                score = it.get("score") or it.get("weight") or ""
                if not name:
                    continue
                if score:
                    lines.append(f"- {name}（{score}分）")
                else:
                    lines.append(f"- {name}")
                desc = (it.get("description") or "").strip()
                if desc:
                    # 细分项清单：截断到合理长度，避免 prompt 爆炸
                    lines.append(f"  评分细分项：{desc[:800]}")
        # ── 废标/红线条款（须避免触发）——全量注入，不再只取前 10 条 ──
        red = pr.get("red_line_clauses") or []
        disq = pr.get("disqualify_clauses") or []
        clauses = [c.get("content") if isinstance(c, dict) else c for c in (red + disq)]
        clauses = [str(c).strip() for c in clauses if c]
        clause_lines = []
        for c in clauses:
            if len(c) > 220:
                c = c[:220] + "…"
            clause_lines.append(f"- {c}")
        if clause_lines:
            lines.append("")
            lines.append("=== 废标/红线条款（须避免触发） ===")
            lines.extend(clause_lines)

        # ── 强制条款/资格要求（须正面响应，不得遗漏）——星号条款过滤 + 资格要求 ──
        _STAR_NOISE = ('符合第二章', '投标人须知', '评审标准', '资格评审', '响应性评审',
                       '使用说明', '示范文本', '编制', '前附表', '规定', '第二章')
        resp_lines = []
        stars = pr.get("star_clauses") or []
        for s in stars:
            if isinstance(s, dict):
                content = (s.get("content") or "").strip()
                sev = s.get("severity") or ""
            else:
                content = (s or "").strip()
                sev = ""
            if not content:
                continue
            # 只注入实质强制条款：critical 级、非引用型、含强制响应词
            if sev == "critical" and not any(k in content for k in _STAR_NOISE) \
                    and re.search(r"资质|保证金|许可证|须具备|必须提交|必须具备|安全生产许可|业绩|人员|证书|机械设备", content):
                if len(content) > 220:
                    content = content[:220] + "…"
                resp_lines.append(f"- {content}")
            if len(resp_lines) >= 8:
                break
        quals = pr.get("qualification_reqs") or []
        for q in quals:
            content = (q.get("content") if isinstance(q, dict) else q) or ""
            content = content.strip()
            if content and not any(content in rl for rl in resp_lines):
                resp_lines.append(f"- {content}")
            if len(resp_lines) >= 10:
                break
        if resp_lines:
            lines.append("")
            lines.append("=== 强制条款/资格要求（须正面响应，不得遗漏） ===")
            lines.extend(resp_lines)

        lines.append("")
        # 注入企业知识库真实素材（RAG）：让正文不再是空话，而是融入真实业绩/工艺/设备
        kb_items = self._load_kb()
        if kb_items:
            lines.append("=== 企业知识库真实素材（须自然融入正文，不得编造） ===")
            for it in kb_items:
                lines.append(f"- {it}")
            lines.append("")
        lines.append("=== 写作规范 ===")
        lines.append("- 紧扣上述评分项/要点逐条响应：重点章节充分展开，次要章节简洁")
        lines.append("- 引用项目真实信息，落到具体措施与量化指标，避免空话套话")
        lines.append("- 每段 120~220 字，全章节 2~4 段；篇幅克制，专业书面语、术语准确")
        lines.append("- 禁止编造企业资质、业绩、人员姓名、证书编号或工程数据；"
                     "不确定的具体数字用「按招标文件及现场实际情况确定」表述，"
                     "禁止使用「待补充」「TODO」等占位符")
        lines.append("")
        lines.append("请直接输出正文段落（2~4 段，段落间空行，不要标题与编号）。")
        return "\n".join(lines)

    # ── 速率限制 ─────────────────────────────────────────────
    def _rate_gate(self) -> None:
        """RPM 限速：保证相邻请求间隔 ≥ 60/rpm 秒（仅当 rpm>0）。"""
        with self._lock:
            rpm = self.config.rpm
            if not rpm or rpm <= 0:
                return
            min_interval = 60.0 / rpm
            now = time.monotonic()
            wait = min_interval - (now - self._last_call_ts)
            if wait > 0:
                time.sleep(wait)
            self._last_call_ts = time.monotonic()

    # ── HTTP（标准库） ───────────────────────────────────────
    def _build_payload(self, system: str, user: str) -> Dict[str, Any]:
        """构造 OpenAI 兼容请求体（独立出来便于单测，如 non-thinking 标志）。"""
        payload: Dict[str, Any] = {
            "model": self.config.model,
            "messages": [
                {"role": "system", "content": system},
                {"role": "user", "content": user},
            ],
            "temperature": self.config.temperature,
            "max_tokens": self.config.max_tokens,
        }
        # 注意：DeepSeek V4 的 OpenAI 兼容接口不接受顶层 "thinking" 字段（会 400）。
        # 是否思考由 API 默认行为决定（默认开启 reasoning，但最终答案仍落在 content）；
        # 如需关闭思考以省 token，应使用各提供商的专有参数，不在本通用客户端内硬编码。
        return payload

    def _http_chat(self, system: str, user: str) -> Optional[str]:
        url = self.config.base_url.rstrip("/") + "/chat/completions"
        payload = self._build_payload(system, user)
        data = json.dumps(payload).encode("utf-8")
        for attempt in range(max(1, self.config.max_retries)):
            self._rate_gate()
            req = urllib.request.Request(url, data=data, method="POST")
            req.add_header("Content-Type", "application/json")
            req.add_header("Authorization", f"Bearer {self.config.api_key}")
            try:
                ctx = ssl.create_default_context()
                with urllib.request.urlopen(req, timeout=self.config.timeout, context=ctx) as resp:
                    body = resp.read().decode("utf-8")
                obj = json.loads(body)
                msg = obj["choices"][0]["message"]
                # 只取 content；reasoning_content（思考链）绝不能写入标书正文
                content = msg.get("content") or ""
                return content or None
            except urllib.error.HTTPError as e:
                if e.code == 429:
                    # 限流：指数退避后重试（不抛异常，遵守失败静默契约）
                    backoff = min(2 ** attempt, 30)
                    time.sleep(backoff)
                    continue
                return None
            except Exception:
                return None
        return None

    # ── 知识库（RAG 注入） ───────────────────────────────────
    def _load_kb(self) -> List[str]:
        """读取企业知识库 JSON，提取可融入正文的真实素材（业绩/工艺/设备/资质）。"""
        if self._kb_cache is not None:
            return self._kb_cache
        items: List[str] = []
        path = self.config.kb_path
        if not path or not os.path.isfile(path):
            self._kb_cache = items
            return items
        try:
            with open(path, "r", encoding="utf-8") as f:
                kb = json.load(f) or {}
            # 兼容多种结构：直接字符串列表、或含 achievements/projects/equipment 等键
            if isinstance(kb, list):
                items = [str(x) for x in kb if x]
            elif isinstance(kb, dict):
                for key in ("achievements", "projects", "similar_projects",
                            "equipment", "process", "technologies", "qualifications"):
                    val = kb.get(key)
                    if isinstance(val, list):
                        items.extend(str(x) for x in val if x)
                    elif val:
                        items.append(str(val))
                # 兜底：把任意短字符串值也收进来
                if not items:
                    for v in kb.values():
                        if isinstance(v, str) and len(v) < 200:
                            items.append(v)
        except Exception:
            items = []
        # 去重 + 截断，避免 prompt 爆炸
        seen = set()
        uniq = []
        for it in items:
            s = it.strip()
            if s and s not in seen:
                seen.add(s)
                uniq.append(s)
        self._kb_cache = uniq[:20]
        return self._kb_cache

    # ── 工具 ─────────────────────────────────────────────────
    @staticmethod
    def _clean(text: Optional[str]) -> Optional[str]:
        if not text:
            return None
        t = text.strip()
        # 去掉 ``` 代码围栏
        if t.startswith("```"):
            t = t.split("\n", 1)[-1] if "\n" in t else t[3:]
        if t.endswith("```"):
            t = t[:-3]
        t = t.strip()
        # 去掉行首 Markdown 标题符号与加粗符号，保留纯文本
        t = re.sub(r'(?m)^#{1,6}\s*', '', t)
        t = t.replace("**", "")
        # 过滤含占位桩/写作要求的段落（防思维链泄漏）
        paras = [p.strip() for p in re.split(r"\n\s*\n", t) if p.strip()]
        paras = [p for p in paras if not any(tok in p for tok in _STUB_META_TOKENS)]
        # 保留段落间空行（双换行），供下游按段结构写入 docx 段落
        return "\n\n".join(paras) if paras else None

    @staticmethod
    def _cache_key(section_title, bullet_points, project_ctx, variant: str = "") -> str:
        """缓存键。

        v9.7.1：variant 参与哈希但**不进 prompt**（避免污染正文）。
        分隔符 "||variant||" 防止 (标题,要点) 拼接后与 variant 产生歧义碰撞。
        """
        h = hashlib.md5()
        h.update((section_title or "").encode("utf-8"))
        h.update(json.dumps(bullet_points or [], ensure_ascii=False).encode("utf-8"))
        h.update(json.dumps(project_ctx or {}, ensure_ascii=False, sort_keys=True).encode("utf-8"))
        if variant:
            h.update(b"||variant||")
            h.update(variant.encode("utf-8"))
        return h.hexdigest()
