"""字体白名单与默认值 — formatter 共享常量。

拆分自原 formatter.py v7.0。
所有字体安全降级逻辑集中在此处，便于维护和扩展。

v12.0.0 起兼任**版本单一来源**与**运行开关**（见文件末尾）。
"""
import os

# ══════════════════════════════════════════════════════════════════
# 版本单一来源（用户 2026-10-28 明确要求）
#
# 之前版本号散落三处：`SKILL.md` front-matter、HTML 报告页脚、打包脚本各写一份。
# 发版时极易漏改 —— 实测 v11.1.0 时 SKILL.md 写 11.1.0、HTML 页脚写 v11.1.0、
# 打包产物名却还是上一版。
#
# **唯一真源在这里。** 其余位置一律 `from constants import __version__`，
# 或由脚本在打包时注入，禁止再硬编码。
# ══════════════════════════════════════════════════════════════════
__version__ = "12.0.0"
VERSION = __version__

# ══════════════════════════════════════════════════════════════════
# 产品名称单一来源（用户 2026-10-29 指令：名称**永久固定**）
#
# 「工程标书工作台」是唯一对外名称。以下位置一律从这里取，禁止硬编码：
#   - 技术偏离表落款、废标红线自查清单落款
#   - SKILL frontmatter 的 `displayName`（打包脚本注入）
#   - README / 合规说明 / 商品页文案
#
# 上一版的两个旧名（见 CHANGELOG 历史版本记录）**一律停用**，
# 不得再出现在任何当前文案、落款、页面标题、安装显示名里；
# 历史记录如确需保留，必须显式标注"非当前名称"。
#
# ⚠️ `name` / `slug` / 工程目录名 **保持不变**（engineering-bid-document-generator），
# 只改显示名 —— 改名会打断已装用户的路径与平台索引。
# ══════════════════════════════════════════════════════════════════
PRODUCT_NAME = "工程标书工作台"
PRODUCT_NAME_SHORT = PRODUCT_NAME  # 无副标题形态，标题与落款统一用它



# 标题字体白名单
HEADING_FONTS: dict[str, str] = {
    '黑体': '黑体',
    '宋体': '宋体',
    '微软雅黑': '微软雅黑',
    '楷体': '楷体',
    '华文仿宋': '华文仿宋',
    '仿宋': '仿宋',
}

# 正文字体白名单
BODY_FONTS: dict[str, str] = {
    '仿宋': '仿宋',
    '仿宋_GB2312': '仿宋_GB2312',
    '宋体': '宋体',
    '微软雅黑': '微软雅黑',
    '楷体': '楷体',
    '黑体': '黑体',
}

DEFAULT_HEADING_FONT = '黑体'
DEFAULT_BODY_FONT = '仿宋'

# 字数预算闭环的页容口径（每页字数）。
#
# ⚠️ 这个常量**也是"尺子"** —— 它与页数模型一起决定"要不要继续填充"。
# 历史上两次取值都用错了基准：
#   ① 950 —— 在**固定 28 磅**行距下估的；而当时真实是 576 页 / 289,811 字
#      = **503 字/页** → 高估 1.9 倍；
#   ② 1030 —— 按**估算器自己的** chars_per_page(1055.8) 校出来的。
#      **用尺子校尺子不成立**，且当时尺子本身低报 30%（倍数行高系数错）。
#
# 本次按**真实渲染基准**重校（ADR-017 标定配方）：
#   `quick_300p.docx`（1.5 倍行距 / 宋体 12pt / 版心 154×247mm）
#     总字数 326,228 ÷ 真实渲染 **404 页** ≈ **805 字/页**
# 取值 **790**（略低于实测值，瞄准目标 300 页并居中偏上）：
#   300 × 790 = 237,000 字 → 237,000 ÷ 805 ≈ **294 页**（落在双向窗口 270–330 内）。
# ⚠️ 刻意**不取更高**：上限超页可裁，**下限不足直接废标**，
#    故宁可落在 300 附近偏高，也不要压到 270 以下。
#
# ⚠️ 改行距 / 字号 / 边距 / 字体后，本值**必须按 ADR-017 重跑标定**，
#    否则尺子与产物不同步（本轮已第三次同型复发）。
CHARS_PER_PAGE = 790

#: 独立运行 `base` 包（constants 不可见）时的回退值。
#: 与上面的取值**必须一致** —— 由 `tests/test_t2_chars_per_page.py` 断言守护，
#: 防止再次出现"同一个量在不同文件里各写一份"的漂移（ADR-016）。
CHARS_PER_PAGE_FALLBACK = 790

#: 版式档位 → 页容（字/页）。**同一把尺子的多个刻度**，非多个权威值。
#:
#: 为什么用 dict 而不是并列常量（如 `CHARS_PER_PAGE_DARK = 974.0`）：
#:   `tools/check_no_hardcoded_density.py`（规则 1）做 **AST 全仓扫描**，
#:   凡 `<名字含 CHARS_PER_PAGE> = <数字字面量>` 一律判违规（constants.py 除外），
#:   并列常量会把"合法档位"和"漏网硬编码"混成同一形状，扫描器无法区分。
#:   本表的值是 **Dict 字面量**，`_is_number` 对其返回 None → 不触发规则 1，
#:   从而在不放宽扫描规则的前提下表达多档口径。
#:   （`tests/test_t2_page_calibration.py` 同时断言：所有含 CHARS_PER_PAGE
#:     的常量仍定义在本文件内，防止档位被挪到别处变成第二权威源。）
#:
#: 各档口径与证据强度：
#:   - ``default``：1.5 倍行距 / 宋体 12pt，326,228 字 ÷ 404 页（ADR-017 实测）。
#:     取值与上面的 `CHARS_PER_PAGE` **同源**（直接引用，不复制数字）。
#:   - ``dark_19pt``：暗标版式（宋体四号 14pt + 固定行距 19 磅 + 无页眉页脚），
#:     285,389 字 ÷ 293 页 ≈ 974。⚠️ **样本 n=1**（单份招标文件成稿），
#:     置信度低于 default 档，后续每有新的真实成稿都应重算并更新此处。
#:     字数口径来自 docx XML 的 `w:t` 去重计数（非估算器自报），
#:     页数为 Word 真实渲染页数 —— 分子分母都不来自本项目的估算器。
CHARS_PER_PAGE_BY_STYLE: dict[str, float] = {
    "default": CHARS_PER_PAGE,
    "dark_19pt": 974.0,
}


def chars_per_page(style_key: str = "default") -> float:
    """按版式档位取页容（字/页）；未知档位回退 ``default``，不抛异常。

    新档**不需要**配 `_FALLBACK`：回退语义统一由本函数承担，
    避免再出现"一个档位两份取值"的漂移（旧 `CHARS_PER_PAGE_FALLBACK`
    是为 `base` 包独立运行保留的历史兼容，故原样不动）。
    """
    return float(CHARS_PER_PAGE_BY_STYLE.get(style_key, CHARS_PER_PAGE))


def safe_heading_font(name: str | None) -> str:
    """安全获取标题字体，不在白名单则降级到默认。"""
    if name and name in HEADING_FONTS:
        return name
    return DEFAULT_HEADING_FONT


def safe_body_font(name: str | None) -> str:
    """安全获取正文字体，不在白名单则降级到默认。"""
    if name and name in BODY_FONTS:
        return name
    return DEFAULT_BODY_FONT


# ══════════════════════════════════════════════════════════════════
# 标定样本写入开关（用户 2026-10-28 要求）
#
# 背景：`page_closure` 每实测一次就向 `data/page_calibration_samples.json`
# 追加一条记录。这是**产品特性**（累积标定样本，用于后续拟合），
# 但在测试与 E2E 场景下会污染仓库 —— 实测 v12 三轮 E2E 写进去 183 行，
# 被误随 commit 提交。
#
# 用法：`BIDGEN_NO_CALIB_WRITE=1` → 跳过写入。
# 测试与 E2E **默认启用**（见 `tests/conftest.py` 与 `scripts/generate_bid.py`），
# 生产运行不设置该变量 → 行为不变。
# ══════════════════════════════════════════════════════════════════
CALIB_WRITE_ENV = "BIDGEN_NO_CALIB_WRITE"

_FALSY = frozenset({"", "0", "false", "no", "off"})


def calib_write_disabled() -> bool:
    """当前进程是否禁止写标定样本库。"""
    return os.environ.get(CALIB_WRITE_ENV, "").strip().lower() not in _FALSY
