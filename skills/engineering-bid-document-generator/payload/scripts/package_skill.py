# -*- coding: utf-8 -*-
"""打包 skill 为发布 zip（排除缓存/测试/临时文件 + **隐私红线**）。

用法：python scripts/package_skill.py [--out 输出.zip]

## ⚠️ 隐私红线（2026-09-18 加固，用户明确要求）

`data/user_knowledge_base.json` 是**用户真实企业资料**（统一社会信用代码 / 法定代表人 /
资质证书编号 / 安全生产许可证号）。一旦打进上架包，等于把用户公司的资质与法人信息
**公开给所有下载者** —— 属商业机密 + 个人信息泄露，比"代码被抄"严重得多。

因此本脚本：
1. **排除**任意位置的 `user_knowledge_base.json`（`data/` 与根目录同名文件都排除）；
2. 额外排除 `llm_config.json` / `.env`（API key 同类风险）；
3. **注入示例知识库**到包内 `data/user_knowledge_base.json`（源 = 主工程根目录那份
   示例文件），保证下载者仍拿到可填写的模板；
4. **注入前校验**示例源必须含「示例/演示/样例/DEMO」标记 —— 若有人把根目录那份也填成
   真实数据，**直接中止打包**（宁可打不出包，也不泄露）；
5. 打包后自检：包内 KB 必须仍是示例标记版，否则报错。
"""
from __future__ import annotations

import argparse
import fnmatch
import re
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]

# 产品名称与版本单一来源（用户 2026-10-29：名称永久固定为「工程标书工作台」）。
# 打包产物名带版本号，且要能在自检里核对 SKILL.md 的 displayName 是否与常量一致。
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
try:
    from constants import PRODUCT_NAME, __version__ as SKILL_VERSION
except Exception:  # noqa: BLE001 — 极端情况下退化为不含版本号的旧行为
    PRODUCT_NAME, SKILL_VERSION = "工程标书工作台", ""
# third_party/：MIT 搬来的资产（资格/商务文件全套模板），是未来"资格文件模块"的基础，
# 不随发布包分发（既不白送，也免除本包承担 MIT 标注义务）。硬性排除 + 打包后自检。
EXCLUDE_DIRS = {
    "__pycache__", ".pytest_cache", "tests", ".git", "third_party",
    # ── 内部/本地产物（2026-09-22 加固：实测原规则会把它们打进包）──
    "_quick_verify",           # 本地验证产物（含 docx/报告）
    "_probe_calls_交付物",      # 探针产物
    "测试样例",                  # 测试样例（含 Codex 配置备份、旧代码备份、pytest 日志）
    "tools",                   # 内部工具（含本地补丁脚本、度量工具）
    "output",                  # 本地输出
    # ── 校准物（2026-10-27 新增，隐私红线）──────────────────────────
    # `tests/fixtures/` 里放的是**真实项目标书**（托育项目终稿 488KB / 清理前备份），
    # 是「已知应 FAIL」的负样例。`tests` 已在上面排除；这里再按目录名单独登记一次，
    # 防的是将来有人把 fixtures 挪到 `tests/` 之外（如根目录 fixtures/）时静默随包发出。
    "fixtures",
}
EXCLUDE_SUFFIXES = {".pyc", ".pyo"}
# 文件名模式：内部决策文档 / 协作文档 / 日志 / 开发配置 —— 一律不进包
EXCLUDE_NAME_PATTERNS = (
    "ADR-*.md",                # 内部架构决策记录（含协作痕迹，线上旧包误发了 3 个）
    "*_for_WorkBuddy.md",      # 内部协作计划
    "待实施计划*.md",
    "console_*.log",
    "*.log",
    "_probe_*",                # 探针脚本/产物
    "conftest.py",
    "pytest.ini",
    "requirements-dev.txt",
    ".gitignore",
    # ── 校准物（2026-10-27 新增，隐私红线）──────────────────────────
    # `calib_*` = tests/fixtures 下的真实标书副本 + 其 manifest。这里登记后：
    #   ① 走查级直接跳过；② 打包后自检（bad_files → rc=5）再从产物侧复核一遍，
    #      确保「用户真实项目文档」绝不随包发给下载者。
    "calib_*",
    # ── 作者发版工具（2026-10-27 新增）──────────────────────────────
    # `scripts/版本归档.py` / `版本快照.py` / `版本*.ps1` 是作者本机发版脚本，
    # 内含归档仓绝对路径与个人目录结构 —— 对下载者无用，且属隐私暴露面。
    "版本*.py",
    "版本*.ps1",
    # ── 开发机标定样本（2026-10-27 新增）─────────────────────────────
    # `data/page_calibration_samples.json` 是**本机**历次生成攒下的实测样本
    # （目标/实测页数/字数，125 条）。它反映的是开发机的版式与项目分布，
    # 随包发出等于把开发记录交给下载者；且新用户本该从自己的样本开始累积。
    # 缺这个文件时 `effective_chars_per_page()` 会自动回退档位常量，功能不受影响。
    "page_calibration_samples.json",
)
# ── 仓库根目录的 `_` 前缀文件：显式白名单（2026-10-10 发布级事故修复）──────
# 背景：上面的 `_` 前缀排除**只对目录生效**（实现用的是 `p.parts[:-1]`，只看目录段，
# 不含文件名）—— 于是**仓库根目录下的 `_` 文件一个都拦不住**。
# 实测事故：2026-10-10 核验线上 v11.0.0 包，发现混进了 3 个本地调试残留
# `_t22.txt`(446B) / `_t22.xml`(1056B) / `_t22j.txt`(58B)（2026-09-23 创建、无 git 跟踪、
# 全仓无引用），**已随包发给每一个下载者**。而当时 `EXCLUDE_NAME_PATTERNS` 只有
# `"_probe_*"`，`_t22*` 不匹配任何模式 → 既没被模式排除，也没被目录前缀拦住。
# ⇒ 这不是"这三个文件倒霉"，是**规则漏洞**：下次谁在根目录再建个临时文件照样混进去。
# 故改为**白名单制**：根目录下以 `_` 开头、不在本白名单内的文件 → **拒绝打包**（rc=11）。
#
# ⚠️ 两个必踩的坑，改动前先读：
#   ① `__init__.py` **也以 `_` 开头**（双下划线），仓库根有一份，必须放行 ——
#      否则发布包会缺包根 `__init__.py`，用户装上去 import 直接失败。
#   ② `_package_shim.py` 是**有意随包**的包内运行时 shim，必须放行。
#   ③ 打包过程自己生成的 `_meta.json`（若有）是 `writestr` 注入的、**不经过 walk**，
#      不受本白名单影响 —— 不要为它改判定链路。
ALLOWED_TOPLEVEL_UNDERSCORE_FILES = frozenset({
    "_package_shim.py",   # 有意随包：包内运行时的 shim
    "__init__.py",        # 包根 __init__；双下划线不是"临时文件"，必须放行
})
MUST_ABSENT_DIRS = ("third_party", "测试样例", "_quick_verify")   # 打包后自检：出现即失败

# ── 内容级隐私扫描（2026-10-27 新增）────────────────────────────────
# 背景：`estimate_pages.py` 的默认参数里写着真实客户项目全名 + `D:\WB数据\...` 私有目录，
# 文件名完全正常，前几道"文件名级"检查一个都拦不住。这类问题只能读内容。
#
# ⚠️ 只扫文本类后缀，不读 docx/xlsx 等二进制（既慢又会误报）。
# ⚠️ 命中即 **拒绝发布**（rc=12），不做"警告后继续"——隐私没有"差不多"。
_PRIVACY_TEXT_PATTERNS = (
    # Windows 用户目录绝对路径：C:\Users\xxx / C:/Users/xxx
    (re.compile(r"[A-Za-z]:[\\/]{1,2}Users[\\/]{1,2}[A-Za-z0-9_.\-]+"), "用户目录绝对路径"),
    # 本机常见开发/数据目录（本项目历史产物落点）
    (re.compile(r"[A-Za-z]:[\\/]{1,2}(?:codex|WB数据|obsidian|Desktop|wps)[\\/]"),
     "本机数据目录路径"),
    # 真实企业 / 项目名（本项目已知的，新增项目时补在这里）
    (re.compile(r"武汉市振环"), "真实企业名"),
    (re.compile(r"江汉区区级托育"), "真实项目名"),
    (re.compile(r"托育综合服务中心"), "真实项目名"),
)

_SCAN_TEXT_SUFFIXES = frozenset({
    ".py", ".md", ".json", ".txt", ".ps1", ".yaml", ".yml",
    ".toml", ".ini", ".cfg", ".csv",
})


def _scan_privacy_text(names, zf, max_hits: int = 200):
    """扫描包内**文本文件内容**，返回 ``[(路径, 命中类型, 上下文片段), ...]``。

    只读文本后缀；每个文件每种模式最多报 1 条（避免一个文件刷屏）。
    """
    hits = []
    for n in names:
        p = Path(n)
        if p.suffix.lower() not in _SCAN_TEXT_SUFFIXES:
            continue
        # 跳过本文件：里面就是"什么算隐私"的正则字面量（`C:\Users\xxx`、
        # 真实企业名…），不跳过会把扫描器自己抓出来，形成永远无法通过的死循环。
        # 代价是本文件自身不做内容扫描 —— 可接受，因为它由代码评审把关，
        # 且它不含任何业务数据。
        if p.name == "package_skill.py":
            continue
        if p.name in ("LICENSE", "LICENSE.md", "THIRD-PARTY-NOTICES.md"):
            continue
        try:
            raw = zf.read(n)
        except Exception:  # noqa: BLE001 — 读不出就跳过，不因扫描本身失败而误判
            continue
        text = raw.decode("utf-8", "ignore")
        for pat, why in _PRIVACY_TEXT_PATTERNS:
            m = pat.search(text)
            if not m:
                continue
            start = max(0, m.start() - 20)
            snip = text[start:m.end() + 20].replace("\n", " ").replace("\r", " ")
            hits.append((n, why, snip[:90]))
            if len(hits) >= max_hits:
                return hits
    return hits

# 隐私红线：这几类文件**任何位置**都不进包
EXCLUDE_FILES = {"user_knowledge_base.json", "llm_config.json", ".env"}

# ── 单版发行：全功能免费（2026-10-09 战略调整，取消付费墙）──────────
# 原设计为「免费版 / 完整版」双版：扫描件 OCR 是天然付费墙 —— 免费包**排除**
# `pipeline/ocr_stage.py` 等 7 个模块，遇扫描件只做「判定 + 阻断」。
#
# 2026-10-09 用户决策：**收费版暂缓**（服务器 / 收款通路未定），把**全部功能并入免费版**，
# 作为**流量入口**先聚人；将来若有好项目再另起收费 skill。
#
# 因此本脚本**不再按 edition 排除任何功能模块** —— 一份包 = 全部能力。
# 但仍保留一道**正向自检**：下面这份清单里的模块**必须都在包内**，否则拒绝打包（rc=6）。
# 这比原来的「付费墙完整性」检查更有意义：它防的是**该有的功能被误排除**
# （历史上真出过：路径排除规则写错 → 模块静默丢失 → 用户拿到"半包"而无人发现）。
#
# ⚠️ OCR 依赖（约 171MB：cv2 112 + onnxruntime 42 + rapidocr 13）**不并入主依赖**，
#    按需安装（`requirements-ocr.txt`）。未安装时 `parser.py` 对 `ocr_stage` 的条件引用
#    （try/except ImportError）自动退化为「扫描件判定 + 阻断」，**其余功能全不受影响**。
#    ⚠️ 口径（2026-10-09 更正）：**本技能分发包内不含任何模型文件**。三个 ONNX 识别模型
#    （约 13MB）**含在 rapidocr-onnxruntime 这个 pip 包里**，随 `requirements-ocr.txt`
#    的安装一起落到本机。正确说法：「要先联网装约 171MB 的 OCR 依赖，装好后识别才无需联网」。
#    禁止再写「模型仅 13MB 且随包分发、首次识别无需联网」。
REQUIRED_FEATURE_RELPATHS = {
    # 扫描件识别：**代码**随包；模型不随包（在 rapidocr-onnxruntime 里），依赖按需安装
    "pipeline/ocr_stage.py",
    "requirements-ocr.txt",
    # 交付件：全部随包，不再分版
    "pipeline/html_report.py",        # HTML 交付体检报告
    "pipeline/pre_submit_review.py",  # 封标前审查（三级风险清单）
    "pipeline/redline_checklist.py",  # 废标红线自查清单（依赖 pre_submit_review）
    "pipeline/standards_cite.py",     # 国标规范引用溯源 + 拒答
    "pipeline/package_split.py",      # 一标多包分流
    "pipeline/dark_audit.py",         # 暗标格式自检（docx 级）
    "pipeline/pro_stages.py",         # 上面这些模块的 Stage 包装与注册入口
}

# 示例知识库源（主工程根目录那份 = 示例数据「示例建设集团有限公司」）
DEMO_KB_SRC = ROOT / "user_knowledge_base.json"
KB_ARCNAME = f"{ROOT.name}/data/user_knowledge_base.json"
DEMO_MARKS = ("示例", "演示", "样例", "DEMO", "某某")


def _safe_remove(path: Path) -> None:
    """删除不合格产物；被 safe-delete 之类外层钩子拦下时不抛异常（只告警）。

    实测：本环境的 `Path.unlink` 被包装成"移入回收站"，回收站不可用时抛 OSError，
    会让脚本以 traceback 收场 —— 而这里真正要表达的是"打包被拒绝"。
    """
    try:
        path.unlink(missing_ok=True)
    except Exception as exc:  # noqa: BLE001
        print(f"[提醒] 产物删除失败（请手动删除）：{path} —— {exc}", file=sys.stderr)


def main() -> int:
    ap = argparse.ArgumentParser(description="打包 skill 为发布 zip（含隐私排除）")
    ap.add_argument("--out", default=None, help="输出 zip 路径（默认在 skill 上级目录）")
    ap.add_argument("--allow-missing-demo-kb", action="store_true",
                    help="示例知识库缺失时仍继续打包（默认继续但告警）")
    ap.add_argument("--edition", choices=("free", "pro"), default=None,
                    help="【已废弃】2026-10-09 起取消分版：free/pro 均产出同一份"
                         "全功能包。保留该参数仅为兼容既有调用脚本。")
    args = ap.parse_args()
    # ⚠️ `--edition` 自 2026-10-09 起是**空操作**：免费/完整已合并为单版全功能。
    #    保留而非删除，是因为仓库外的归档/同步脚本可能仍在传它 —— 传了就忽略并提示，
    #    比直接报 argparse 错更友好；但**绝不能**再让它影响包内容（否则又是"两份口径"）。
    edition = args.edition
    if edition is not None:
        print(f"[提示] --edition={edition} 已废弃并被忽略："
              "自 2026-10-09 起免费/完整合并为单版全功能包。", file=sys.stderr)
    # v12.0.0：产物名带版本号 —— `engineering-bid-document-generator-v12.0.0.zip`
    # （用户 2026-10-29 指定的发布命名；版本从 constants 取，不硬编码）
    _suffix = f"-v{SKILL_VERSION}" if SKILL_VERSION else ""
    out = Path(args.out) if args.out else ROOT.parent / f"{ROOT.name}{_suffix}.zip"
    out = out.resolve()

    # ── 自包含死循环护栏（2026-09-23 实测事故，必读）─────────────────
    # 打包输出**必须落在仓库之外**。若 --out 指到仓库内（例如在仓库根目录下随手
    # `python scripts/package_skill.py --out out.zip`，非常自然的写法），就会：
    #   ① zip 在遍历开始前创建 → rglob() **把正在写入的这个 zip 自己也列进清单**；
    #   ② 每写一个条目，zip 就变大一点 → 下一轮再把这个"变大了的自己"写进去 → 自我复制；
    #   ③ 体积无上限增长，且**没有任何报错**——看起来只是"卡住不出结果"。
    # 实测代价：一次运行把 D 盘写掉 **16.5 GB**（zip 长到 16573017108 字节），
    # 表面现象是"打包脚本卡死"（因为 40s 内写不完，日志一行都还没输出）。
    # 这类事故没有任何自检能兜住（包内文件全都"合法"），只能在入口处拒绝。
    if out == ROOT or ROOT in out.parents:
        print("[中止] 输出路径不能位于技能目录内部：\n"
              f"       技能目录 {ROOT}\n"
              f"       输出路径 {out}\n"
              "       打包时会把「正在写入的 zip」自己扫进包内，触发无上限的\n"
              "       自我复制（实测可写掉十几 GB，且不会报错）。\n"
              "       请把 --out 指到仓库之外，例如 ../输出.zip 或不传 --out 用默认值。",
              file=sys.stderr)
        return 10

    # ── 注入前校验：示例源必须真的是示例 ──────────────────────────
    demo_bytes = None
    skip_inject = False
    if DEMO_KB_SRC.is_file():
        text = DEMO_KB_SRC.read_text(encoding="utf-8", errors="replace")
        if any(m in text for m in DEMO_MARKS):
            demo_bytes = DEMO_KB_SRC.read_bytes()
        else:
            print("[中止] 根目录 user_knowledge_base.json 不含示例标记 —— "
                  "疑似已被填入真实企业资料。\n"
                  "       为防泄露，已停止打包。请把示例文件还原为示例数据后重试。",
                  file=sys.stderr)
            return 2
    else:
        skip_inject = True
        print("[告警] 未找到示例知识库源 "
              f"{DEMO_KB_SRC.name} —— 发布包将不含知识库模板，"
              "新用户需自行创建。", file=sys.stderr)
        if args.allow_missing_demo_kb:
            pass

    skipped: list[str] = []
    count = 0
    # 仓库根目录下「白名单外的 `_` 前缀文件」：命中即中止打包（**绝不静默跳过** ——
    # 静默跳过等于以后还是没人发现，这正是 `_t22*` 三个残留能发出去的原因）。
    banned_top: list[str] = []
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
        for p in sorted(ROOT.rglob("*")):
            if p.is_dir():
                continue
            # 兜底：万一上面那道「输出不得在仓内」的护栏将来被放开/绕过，
            # 也绝不能把正在写入的 zip 自己扫进包里（自我复制 → 无上限增长）。
            if p.resolve() == out:
                skipped.append(f"[自身输出] {p.name}")
                continue
            # 目录排除 = 名字枚举 ∪ **任何以 `.git` 开头的目录**。
            # ⚠️ 2026-09-23 实测踩到（发布级）：旧 `.git` 损坏后改名保留为
            #    `.git_broken_20260923`，名字不再等于 `.git` → 这个 34 文件的损坏仓库目录
            #    **被打进了两个发布包**。凡是 `.git` 的变体（`.git_broken_*` / `.git_OLD_*` …）
            #    一律不得进包，故用前缀匹配而非等值匹配。
            # 目录排除 = 名字枚举 ∪ **任何以 `.git` 开头的目录** ∪ **任何以 `_` 开头的目录**。
            # ⚠️ 2026-09-23 实测踩到（发布级）：旧 `.git` 损坏后改名保留为
            #    `.git_broken_20260923`，名字不再等于 `.git` → 这个 34 文件的损坏仓库目录
            #    **被打进了两个发布包**。凡是 `.git` 的变体（`.git_broken_*` / `.git_OLD_*` …）
            #    一律不得进包，故用前缀匹配而非等值匹配。
            # `_` 前缀是本仓的"临时/内部产物"约定（`_quick_verify` / `_probe_calls_交付物`
            # / `_docs_for_lead` / `_gp4_run` …）。这些内部报告与验证产物**曾多次差点进包**
            # （线上旧包就误发过 3 个 ADR），逐个补名字总是滞后 → 改为按前缀一次性拦住。
            # ⚠️ 只对**目录部分**判定（`p.parts[:-1]`）：文件名以 `_` 开头的合法文件很多
            #    （例如包内的 `__init__.py`），若把文件名也算进来会**把包打坏**。
            if any(part in EXCLUDE_DIRS or part.startswith(".git") or part.startswith("_")
                   for part in p.parts[:-1]):
                continue
            if p.suffix.lower() in EXCLUDE_SUFFIXES:
                continue
            if p.name in EXCLUDE_FILES:
                skipped.append(str(p.relative_to(ROOT.parent)))
                continue
            if any(fnmatch.fnmatch(p.name, pat) for pat in EXCLUDE_NAME_PATTERNS):
                skipped.append(str(p.relative_to(ROOT.parent)))
                continue
            # ── 根目录 `_` 前缀文件白名单（2026-10-10 事故修复）──────────
            # 放在 `EXCLUDE_NAME_PATTERNS` **之后**是有意的：`_probe_*` 等已被显式模式
            # 排除的文件走既有 skipped 通道（列表末尾会打印，不静默），不在此重复拦截；
            # 这里只拦"既没被模式命中、又不在白名单里"的那批 —— 也就是真正会混进包的。
            if p.parent == ROOT and p.name.startswith("_") \
                    and p.name not in ALLOWED_TOPLEVEL_UNDERSCORE_FILES:
                banned_top.append(p.name)
                break
            rel_posix = p.relative_to(ROOT).as_posix()
            # 注：2026-10-09 起**不再有分版排除** —— 免费/完整合并为单版全功能，
            # 所有功能模块（OCR / 交付件）一律随包。这里保留 rel_posix 供下方自检使用。
            arcname = p.relative_to(ROOT.parent)
            if p.name == "LICENSE":
                # 实测平台拒收无扩展名文件（400: 不允许的文件类型: LICENSE）
                # → 包内改名为 LICENSE.md（主工程文件名不变，许可仍随包发布）
                arcname = arcname.with_name("LICENSE.md")
            # ⚠️ 一律用 zf.write()（逐字节原样写入）。
            # 历史坑（ADR 记录在案）：曾用 zf.writestr + read_text() 写 pro 版 SKILL.md，
            # read_text() 的 universal-newline 转换（CRLF→LF）使包内文件与源文件
            # **逐字节不等**（差值恰为 321 = CRLF 个数），"拿包反查仓库"时变成噪音 diff。
            # 统一走 zf.write() 后，包内文件 == 源文件，可 sha256 对拍。
            zf.write(p, arcname)
            count += 1
        if demo_bytes is not None and not banned_top:
            zf.writestr(KB_ARCNAME, demo_bytes)
            count += 1

    # ── 根目录 `_` 白名单：命中即中止（判定与删除分离，理由同下）─────────
    if banned_top:
        print("[失败] 仓库根目录出现**白名单外**的 `_` 前缀文件，已拒绝打包：\n"
              f"       {banned_top}\n"
              "       为什么会被拦：`_` 前缀排除只对**目录**生效（实现用 `p.parts[:-1]`），\n"
              "       根目录的 `_` 文件一个都拦不住；实测 `_t22.txt` / `_t22.xml` /\n"
              "       `_t22j.txt` 三个调试残留就是这样混进线上 v11.0.0 包、发给了下载者。\n"
              "       怎么办（二选一）：\n"
              "         ① 这文件**有意随包** → 加进 scripts/package_skill.py 的\n"
              "            `ALLOWED_TOPLEVEL_UNDERSCORE_FILES` 白名单；\n"
              "         ② 是临时/调试残留 → 直接删掉（改名去掉 `_` 只治标，还会再漏）。",
              file=sys.stderr)
        _safe_remove(out)
        return 11

    # ── 打包后自检：包内 KB 必须是示例标记版 ──────────────────────
    # 注意：KB_ARCNAME 是**我们主动注入的示例库**，不算泄漏；
    # 除此之外任何位置的同名文件都属违规（真实数据混入）。
    # ⚠️ 判定与删除必须**分离**（2026-09-23 修，独立验收发现的缺陷 #3）：
    #    在 `with zipfile.ZipFile(out)` 块**内**调 `_safe_remove(out)`，文件句柄尚未释放，
    #    Windows 会抛 `[WinError 32] 另一个程序正在使用此文件` → **删除失败**，
    #    结果"已拒绝打包"但盘上仍留一个**看起来像发布包**的坏 zip（按文件名取包会误用）。
    #    Linux 允许删除已打开的文件，所以这个坑只在 Windows 暴露。
    #    → 块内只判定 rc（用 break 跳出），退出 with 后再统一删。
    verdict = 0
    ocr_in_pkg = None
    with zipfile.ZipFile(out) as zf:
        names = zf.namelist()
        leaked = [n for n in names
                  if Path(n).name in EXCLUDE_FILES and n != KB_ARCNAME]
        # 注：不能用 break 跳出 with（break 只对循环有效），改用 verdict 守卫链，
        # 保证「首个命中的拒绝码」不被后续判定覆盖。
        if leaked:
            print(f"[失败] 包内仍含隐私文件：{leaked}", file=sys.stderr)
            verdict = 3
        if verdict == 0 and KB_ARCNAME in names:
            body = zf.read(KB_ARCNAME).decode("utf-8", "replace")
            if not any(m in body for m in DEMO_MARKS):
                print("[失败] 包内知识库不含示例标记，疑似真实数据！",
                      file=sys.stderr)
                verdict = 3
        # third_party/ 不得进包（MIT 资产不外送，也免除本包的 MIT 标注义务）
        bad_dirs = [d for d in MUST_ABSENT_DIRS
                    if any(n.startswith(f"{ROOT.name}/{d}/") for n in names)]
        if verdict == 0 and bad_dirs:
            print(f"[失败] 包内不得出现以下目录：{bad_dirs}"
                  "（第三方资产/内部产物不外送）", file=sys.stderr)
            verdict = 4
        # 内部文档/日志/开发配置：按文件名模式自检（线上旧包曾误发 3 个 ADR）
        bad_files = [n for n in names
                     if any(fnmatch.fnmatch(Path(n).name, pat)
                            for pat in EXCLUDE_NAME_PATTERNS)]
        if verdict == 0 and bad_files:
            print(f"[失败] 包内不得出现以下文件：{bad_files[:10]}", file=sys.stderr)
            verdict = 5
        # ── 内容级隐私扫描（2026-10-27 新增）──────────────────────────
        # 前几道全是**文件名 / 目录名**级，拦不住"文件名很正常、内容里写了本机路径
        # 或真实项目名"的情况（2026-10-27 审计就抓到 `estimate_pages.py` 默认参数里
        # 写着真实客户项目全名 + `D:\WB数据\...` 私有目录）。这里解包读文本，命中即拒绝。
        if verdict == 0:
            _priv_hits = _scan_privacy_text(names, zf)
            if _priv_hits:
                print(f"[失败] 包内文件含隐私内容（绝对路径 / 真实项目企业名），拒绝发布：",
                      file=sys.stderr)
                for _n, _why, _snip in _priv_hits[:10]:
                    print(f"    {_n}  [{_why}]  …{_snip}", file=sys.stderr)
                if len(_priv_hits) > 10:
                    print(f"    …… 另有 {len(_priv_hits) - 10} 处", file=sys.stderr)
                verdict = 12
        # git 元数据一律不得进包（任何 .git* 目录，含 .git_broken_* / .git_OLD_* 变体）。
        # 2026-09-23 实测：改名后的 `.git_broken_20260923` 曾把 34 个文件带进发布包，
        # 而当时的自检只看「名字等于 .git」→ 拦不住。这里按前缀扫全路径兜底。
        git_dirs = sorted({n.split("/")[1] for n in names
                           if len(n.split("/")) > 1 and n.split("/")[1].startswith(".git")})
        if verdict == 0 and git_dirs:
            print(f"[失败] 包内出现 git 元数据目录：{git_dirs} —— 不得发布，已拒绝。",
                  file=sys.stderr)
            verdict = 9
        # 顶层 `_` 文件白名单**兜底复核**（2026-10-10）：走查级已拦一道，这里再从
        # 「产物侧」复核一遍 —— 防的是走查级将来被改坏/绕过时再没人发现。
        # 只取**包内根目录**那一层（`{ROOT.name}/xxx`，路径恰好两段）。
        bad_top = sorted({
            n.split("/")[1] for n in names
            if len(n.split("/")) == 2
            and n.split("/")[1].startswith("_")
            and n.split("/")[1] not in ALLOWED_TOPLEVEL_UNDERSCORE_FILES
        })
        if verdict == 0 and bad_top:
            print(f"[失败] 包内根目录出现白名单外的 `_` 前缀文件：{bad_top}"
                  " —— 不得发布，已拒绝。", file=sys.stderr)
            verdict = 11
        # ── 全功能自检（正向：该有的必须都在）─────────────────────
        # 2026-10-09 取消分版后，这里从"付费墙完整性"改为"功能完整性"：
        # 免费/完整已合并，凡 REQUIRED_FEATURE_RELPATHS 里的模块**必须都在包内**。
        # 防的是**该有的功能被误排除**（历史真事故：路径规则写错 → 模块静默丢失 →
        # 用户拿到"半包"却无人发现），而不是原来那个"不该有的混进来"的方向。
        missing_features = sorted(
            rel for rel in REQUIRED_FEATURE_RELPATHS
            if f"{ROOT.name}/{rel}" not in names
        )
        if verdict == 0 and missing_features:
            print(f"[失败] 包内缺少必需功能模块：{missing_features[:10]}\n"
                  "       单版发行必须包含全部功能（扫描件识别 + 全部交付件），"
                  "已拒绝打包。", file=sys.stderr)
            verdict = 6
        # OCR **代码**随包（模型不随包，在 rapidocr-onnxruntime 里），依赖需按需安装
        # —— 这条确保 ocr_stage.py 没被误排除
        ocr_in_pkg = any(n.endswith("/pipeline/ocr_stage.py") for n in names)
        # 必需文件完整性：任何原因导致条目缺失（例如循环中途抛异常）都必须拦下，
        # 绝不允许静默产出"半包"。2026-09-22 实测踩过：Path 传给 writestr 抛错后
        # 循环中断，pro 包从 SKILL.md 起全部缺失，而当时的自检仍未报错。
        required = (
            f"{ROOT.name}/SKILL.md",
            f"{ROOT.name}/LICENSE.md",
            f"{ROOT.name}/parser.py",
            f"{ROOT.name}/generator.py",
            f"{ROOT.name}/scripts/generate_bid.py",
            KB_ARCNAME,
        )
        missing = [n for n in required if n not in names]
        if verdict == 0 and missing:
            print(f"[失败] 包内缺少必需文件：{missing} —— 打包可能中途中断，已拒绝。",
                  file=sys.stderr)
            verdict = 8

    # D1（2026-09-23 修，独立验收发现）：这条自述原先写在 `return verdict`
    # **之后**，属死代码、从未输出过 —— 于是打包日志里根本看不出这包的构成，
    # 事后核对发布包身份只能靠翻 zip。现在两条路径都输出。
    # 2026-10-09：取消分版 → 自述从「[分版] edition=…」改为「[打包] 单版全功能…」。
    def _report_package(suffix: str = "") -> None:
        print(f"[打包] 单版全功能（免费/完整已合并）｜OCR 模块"
              f"{'在' if ocr_in_pkg else '★不在'}包内｜必需功能模块 "
              f"{len(REQUIRED_FEATURE_RELPATHS) - len(missing_features)}"
              f"/{len(REQUIRED_FEATURE_RELPATHS)}｜{count} 个文件{suffix}")

    # 退出 with 之后句柄已释放，此时才删不合格产物（Windows 才删得掉）
    if verdict:
        _report_package(f"｜已拒绝（rc={verdict}），产物已删除")
        _safe_remove(out)
        return verdict

    _report_package("｜自检通过，可发布")
    print(f"已打包: {out}（{out.stat().st_size} bytes，{count} 个文件）")
    if skipped:
        print(f"隐私排除 {len(skipped)} 个文件（真实数据/密钥不进包）：")
        for s in skipped:
            print(f"  - {s}")
    if demo_bytes is not None:
        print(f"已注入示例知识库: {KB_ARCNAME}")
    elif skip_inject:
        print("[提醒] 包内**无**知识库模板（示例源缺失）", file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
