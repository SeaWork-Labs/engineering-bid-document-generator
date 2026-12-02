# -*- coding: utf-8 -*-
"""设计建议书深度核对表 —— 「依据」列自动填充助手（P4-3）。

从招标评分表里抽取**与设计相关**的评分项，生成一张「评分项 → 建议填入的核对维度」
对照表，供总包抄进 ``templates/设计建议书深度核对表.md`` 的「依据」列。

设计原则（重要）：
* **只搬运，不编造**。抽取结果全部来自评分表原文（``name`` / ``score`` 原文命中），
  条款号、分值、评分标准均为原文截取；抽不到就输出空表 + 明确提示，
  绝不用"常见条款"凑数。
* **不修改模板**。``--merge`` 只生成**新文件**（模板正文 + 附录），目标路径若已存在则拒绝写入，
  避免覆盖他人正在编辑的模板。

CLI::

    # 1) 只看抽到了什么（打印 Markdown 表到 stdout）
    python scripts/gen_design_checklist.py 评分标准.docx

    # 2) 落到文件
    python scripts/gen_design_checklist.py 评分标准.docx -o 设计依据候选.md

    # 3) 生成「核对表 + 附录」的整份新文件（模板不被改动）
    python scripts/gen_design_checklist.py 评分标准.docx \\
        --merge templates/设计建议书深度核对表.md -o 本项目核对表_已附依据.md

退出码：0 = 抽到 ≥1 条；2 = 一条都没抽到（已如实提示，需人工补依据列）；1 = 输入/参数错误。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import datetime
from pathlib import Path

_ROOT_DIR = Path(__file__).resolve().parents[1]
if str(_ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(_ROOT_DIR))

import _package_shim  # noqa: E402,F401  —— 扁平化模块 → bid_core/bid_technical 虚拟包

from scoring_strategy import parse_score_items  # noqa: E402

# ────────────────────────────────────────────────────────────────
# 1. 抽取口径
# ────────────────────────────────────────────────────────────────

#: 命中即视为"与设计相关"的关键词（按需求指定的 5 个，不做扩展以免噪声）。
DESIGN_KEYWORDS: tuple[str, ...] = ('设计', '方案', '图纸', '深化', '专项')

#: 评分项名称 → 核对表维度的建议归属。按顺序匹配，先命中先得。
#: 只影响「建议填入哪一行」，不改变是否被抽取。
DIMENSION_HINTS: tuple[tuple[tuple[str, ...], str], ...] = (
    (('图纸', '大样', '节点'), '3.6 图纸深度'),
    (('比选', '优化', '技术方案', '设计方案', '实施方案'), '3.3 方案比选'),
    (('深化',), '3.4 专业协同'),
    (('专项',), '3.9 评分项对应性'),
    (('勘察', '踏勘', '现状', '检测'), '3.2 现状调查与勘测深度'),
    (('造价', '估算', '投资', '工程量', '清单'), '3.5 工程量与造价估算'),
    (('施工', '工艺', '工序', '组织'), '3.7 施工可行性'),
    (('成果', '文件', '资料', '完整性'), '3.8 交付成果清单'),
    (('设计',), '3.1 设计依据与规范适用性'),
)

#: 评分标准摘要的最大字数（表格要能看，不要把整页塞进一格）。
_CRITERIA_PREVIEW = 90

#: 摘要尾部残留的下一条序号（"…完整。 4、" "… 十二."）。
_TRAILING_ITEM_NO = re.compile(r'\s*[\d一二三四五六七八九十]{1,3}\s*[、.．]\s*$')

#: 抽取结果的排序键（高权重在前，让总包先看分值大的项）。
_SORT_DESC = True


def _hit_keywords(item: dict) -> list[str]:
    """返回该评分项命中的设计关键词（按 DESIGN_KEYWORDS 顺序）。"""
    haystack = f"{item.get('name', '')} {item.get('criteria', '')}"
    return [kw for kw in DESIGN_KEYWORDS if kw in haystack]


def is_design_related(item: dict) -> bool:
    """评分项是否与设计相关：名称或评分标准描述中出现任一设计关键词。"""
    return bool(_hit_keywords(item))


def suggest_dimension(name: str) -> str:
    """按评分项名称给出建议归属的核对表维度；判断不出返回「待人工归类」。"""
    for keywords, dimension in DIMENSION_HINTS:
        if any(kw in name for kw in keywords):
            return dimension
    return '待人工归类'


def select_design_items(items: list[dict]) -> list[dict]:
    """从全部评分项中筛出设计相关项，并补充命中关键词与建议维度。"""
    picked: list[dict] = []
    for item in items:
        if not is_design_related(item):
            continue
        enriched = dict(item)
        enriched['matched'] = _hit_keywords(item)
        enriched['dimension'] = suggest_dimension(str(item.get('name', '')))
        picked.append(enriched)
    picked.sort(key=lambda x: float(x.get('score') or 0), reverse=_SORT_DESC)
    return picked


# ────────────────────────────────────────────────────────────────
# 2. 输入读取（docx / txt / md / json）
# ────────────────────────────────────────────────────────────────

def read_docx_text(path: Path) -> str:
    """读取 docx 全部段落 + 表格单元格文本（评分表多半在表格里）。"""
    from docx import Document  # 延迟导入：只用 docx 输入时才需要

    document = Document(str(path))
    lines: list[str] = [p.text.strip() for p in document.paragraphs if p.text.strip()]
    for table in document.tables:
        for row in table.rows:
            cells = [c.text.strip() for c in row.cells]
            # 同一行重复单元格（合并单元格）只保留一次
            deduped = [c for i, c in enumerate(cells) if c and (i == 0 or c != cells[i - 1])]
            if deduped:
                lines.append(' '.join(deduped))
    return '\n'.join(lines)


def read_plain_text(path: Path) -> str:
    """读取纯文本（UTF-8 优先，失败回退 GBK——招标文件手抄件常见）。"""
    raw = path.read_bytes()
    for encoding in ('utf-8-sig', 'utf-8', 'gb18030'):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode('utf-8', errors='replace')


def read_json_items(path: Path) -> list[dict]:
    """读取评分项 JSON（``[{name, score, criteria}]`` 或 ``{"items": [...]}``）。"""
    data = json.loads(read_plain_text(path))
    if isinstance(data, dict):
        data = data.get('items') or data.get('score_items') or data.get('data') or []
    if not isinstance(data, list):
        raise ValueError('JSON 结构不认识：需要评分项数组，或 {"items": [...]}')
    items: list[dict] = []
    for row in data:
        if not isinstance(row, dict):
            continue
        name = str(row.get('name') or row.get('title') or '').strip()
        if not name:
            continue
        items.append({
            'name': name,
            'score': float(row.get('score') or 0),
            'raw': str(row.get('raw') or name),
            'criteria': str(row.get('criteria') or row.get('desc') or '').strip(),
            'bands': row.get('bands') or {},
        })
    return items


def load_score_items(path: Path) -> list[dict]:
    """按扩展名选择读取方式，统一返回 ``parse_score_items`` 形状的列表。"""
    suffix = path.suffix.lower()
    if suffix == '.json':
        return read_json_items(path)
    if suffix == '.docx':
        text = read_docx_text(path)
    elif suffix in ('.txt', '.md'):
        text = read_plain_text(path)
    elif suffix == '.doc':
        raise ValueError('不支持 .doc 旧格式，请先另存为 .docx')
    elif suffix == '.pdf':
        raise ValueError('不支持直接读 PDF，请先转文本或将评分表复制为 .txt')
    else:
        raise ValueError(f'不认识的文件类型：{suffix}')
    return parse_score_items(text)


# ────────────────────────────────────────────────────────────────
# 3. 输出
# ────────────────────────────────────────────────────────────────

def _preview(text: str, limit: int = _CRITERIA_PREVIEW) -> str:
    """压缩评分标准描述为单元格可读的一行。

    ``parse_score_items`` 的 criteria 会带到下一条的序号（"…完整。 4、"），
    这里剥掉尾部序号残留，避免摘要看起来像串行。
    """
    flat = ' '.join(str(text).split())
    flat = _TRAILING_ITEM_NO.sub('', flat)
    if not flat:
        return '（原文未给出评分标准描述）'
    flat = flat.replace('|', '／')
    return flat if len(flat) <= limit else flat[:limit] + '…'


def render_table(items: list[dict], source: str) -> str:
    """渲染「评分项 → 依据」候选表（Markdown）。空结果也输出空表头。"""
    stamp = datetime.now().strftime('%Y-%m-%d %H:%M')
    lines = [
        '## 附：设计相关评分项依据对照（自动抽取）',
        '',
        f'- 来源文件：`{source}`',
        f'- 抽取时间：{stamp}',
        f'- 抽取口径：评分项名称或评分标准中含「{" / ".join(DESIGN_KEYWORDS)}」',
        f'- 命中条数：**{len(items)}** 条',
        '',
    ]
    if not items:
        lines += [
            '> ⚠️ **未从该文件中识别到设计相关评分项。**',
            '>',
            '> 可能原因：① 评分表是扫描件/图片（无文字层）；② 评分项未按「XXX（N分）」格式书写；',
            '> ③ 本文件不含评分标准章节。',
            '>',
            '> **请手工补充「依据」列**（条款号 / 评分项名称及分值），本工具不代为填写，以免出现不存在的条款。',
            '',
        ]

    lines += [
        '| 序号 | 评分项（原文） | 分值 | 评分标准摘要（原文截取） | 命中关键词 | 建议填入核对表 |',
        '|---|---|---|---|---|---|',
    ]
    for idx, item in enumerate(items, start=1):
        lines.append(
            f"| {idx} | {str(item.get('name', '')).replace('|', '／')} "
            f"| {item.get('score', 0):g} "
            f"| {_preview(item.get('criteria', ''))} "
            f"| {'、'.join(item.get('matched') or [])} "
            f"| {item.get('dimension', '待人工归类')} |"
        )
    if items:
        lines += [
            '',
            '> 使用方式：把「评分项（原文）」与「分值」原样抄进核对表对应行的「依据」列，',
            '> 例如 `评分项「设计方案」（8 分）`；**摘要列仅供定位，正式引用请回查招标文件原文条款号**。',
            '',
        ]
    return '\n'.join(lines)


def render_merged(template_path: Path, appendix: str) -> str:
    """模板正文 + 附录（模板本身不写回磁盘）。"""
    body = read_plain_text(template_path)
    return body.rstrip() + '\n\n---\n\n' + appendix


def print_summary(items: list[dict], stream=None) -> None:
    """在 stderr 打一行人读结论（便于管道把 stdout 直接重定向）。"""
    stream = stream or sys.stderr  # 运行时取，避免绑定到 import 时的 stderr
    if items:
        total = sum(float(i.get('score') or 0) for i in items)
        print(f'[OK] 命中设计相关评分项 {len(items)} 条，合计 {total:g} 分', file=stream)
    else:
        print('[WARN] 未识别到设计相关评分项，请手工补充依据列（未编造任何条款）', file=stream)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description='从招标评分表抽取设计相关评分项，生成核对表「依据」列候选',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='示例：python scripts/gen_design_checklist.py 评分标准.docx -o 依据候选.md',
    )
    parser.add_argument('source', help='评分表文件（.docx / .txt / .md / .json）')
    parser.add_argument('-o', '--out', help='输出文件（.md）；省略则打印到 stdout')
    parser.add_argument('--merge', metavar='TEMPLATE',
                        help='与核对表模板合并，生成整份新文件（需配合 -o）')
    parser.add_argument('--json', action='store_true', help='以 JSON 输出抽取结果（机器对接）')
    args = parser.parse_args(argv)

    source = Path(args.source)
    if not source.exists():
        print(f'[ERROR] 文件不存在：{source}', file=sys.stderr)
        return 1

    try:
        items = load_score_items(source)
    except Exception as exc:  # 读取/解析失败一律如实报错，不静默兜底
        print(f'[ERROR] 读取评分表失败：{exc}', file=sys.stderr)
        return 1

    picked = select_design_items(items)

    if args.json:
        payload = {
            'source': str(source),
            'total_items': len(items),
            'matched_count': len(picked),
            'items': picked,
        }
        text = json.dumps(payload, ensure_ascii=False, indent=2)
    else:
        appendix = render_table(picked, str(source))
        if args.merge:
            template = Path(args.merge)
            if not template.exists():
                print(f'[ERROR] 模板不存在：{template}', file=sys.stderr)
                return 1
            text = render_merged(template, appendix)
        else:
            text = appendix

    if args.out:
        out = Path(args.out)
        if out.exists():
            # 防覆盖：他人在并行改同名文件的风险高于便利性
            print(f'[ERROR] 输出文件已存在，拒绝覆盖：{out}（请换名或先删除）', file=sys.stderr)
            return 1
        out.write_text(text, encoding='utf-8')
        print(f'[OK] 已写入 {out}', file=sys.stderr)
    else:
        print(text)

    print_summary(picked)
    return 0 if picked else 2


if __name__ == '__main__':
    raise SystemExit(main())
