"""OOXML 元素操作辅助函数。

拆分自原 formatter.py v7.0。
集中管理底层 XML 元素创建，避免业务方法被 OOXML 细节淹没。
"""
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def make_border_element(
    tag: str,
    val: str = 'single',
    sz: str = '4',
    space: str = '0',
    color: str = 'auto',
):
    """创建 OOXML border 元素。

    Args:
        tag: 边框标签名（如 'w:top', 'w:bottom', 'w:insideV'）
        val: 边框样式（'single' / 'none' / 'dashed' 等）
        sz: 边框粗细（单位 1/8 pt，'12' = 1.5pt）
        space: 边框与文字距离（pt）
        color: 颜色（'auto' 或十六进制 RGB）

    Returns:
        OxmlElement: 配置好的边框元素
    """
    border = OxmlElement(tag)
    border.set(qn('w:val'), val)
    border.set(qn('w:sz'), sz)
    border.set(qn('w:space'), space)
    border.set(qn('w:color'), color)
    return border


def make_shading_element(fill: str = 'F2F2F2', val: str = 'clear') -> OxmlElement:
    """创建单元格底纹元素。"""
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), val)
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)
    return shd


def set_fixed_table_layout(tbl_pr) -> None:
    """设置表格为固定列宽布局。"""
    tbl_layout = OxmlElement('w:tblLayout')
    tbl_layout.set(qn('w:type'), 'fixed')
    tbl_pr.append(tbl_layout)


#: OOXML CT_TblPr 子元素的**规范顺序**（ECMA-376 Part 1, 17.4.60）。
#: Word 对顺序错乱有容错，WPS 不一定有 —— 所以不能靠容错，要按规范排。
_TBLPR_ORDER = (
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual",
    "tblStyleRowBandSize", "tblStyleColBandSize",
    "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd",
    "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription",
)


def reorder_tbl_pr(tbl_pr) -> bool:
    """把 ``w:tblPr`` 的子元素按 OOXML 规范顺序重排；返回是否发生移动。

    为什么要排：Word 读 `tblPr` 是按**顺序敏感**的 schema 解析的，乱序时它会容错跳过，
    但 WPS 的处理更严格 —— 顺序不对可能导致某个属性被忽略（如 `tblW` 被跳过 → 表格按
    autofit 重算 → 撑开）。既然要做跨 Office，就不能依赖"Word 能容错"。
    """
    from docx.oxml.ns import qn as _qn

    if tbl_pr is None:
        return False
    children = list(tbl_pr)
    if not children:
        return False

    def _rank(el) -> int:
        tag = el.tag.split("}")[-1] if "}" in el.tag else el.tag
        try:
            return _TBLPR_ORDER.index(tag)
        except ValueError:
            return len(_TBLPR_ORDER)   # 未知元素排最后，保持相对顺序

    ordered = sorted(children, key=_rank)
    if [id(x) for x in ordered] == [id(x) for x in children]:
        return False
    for el in children:
        tbl_pr.remove(el)
    for el in ordered:
        tbl_pr.append(el)
    return True


def harden_tables_for_cross_office(doc, cell_margin_twips: int = 28) -> dict:
    """把文档里所有表格固化成 **Word / WPS 都不会重排**的形态。

    ## 为什么必须做（2026-10-27 用户反馈的痛点）

    用户实际用 **WPS** 打开标书，而表格在 WPS 里容易"撑开"——行变高、换行增多，
    于是同一份 docx 在 WPS 里显示的页数**明显多于 Word**。我们一路用 Word COM 测页数，
    测出来是准的，但用户看到的是 WPS 的页数 → 双方永远对不上。

    撑开的三个主因，本函数逐个补齐：

    1. **`w:tblW` 未设**：只有 `tblGrid` 时，WPS 会按列宽之和重新推算表宽，
       一旦与版心不符就横向溢出、触发更多换行。→ 统一钉成 `100% pct`。
    2. **`w:tblCellMar` 用默认值**（左右各 108 twips ≈ 0.19cm）：6 列表格每列被吃掉
       **0.38cm**，有效文字宽度大幅缩水，长句被迫换行 → 行高增加。
       → 收紧到 28 twips（≈0.05cm，仍保留可读的呼吸感）。
    3. **单元格内段落带 `space_before/after` 或放大行距**：每段多出 3–6pt，
       一页 20 行就是 60–120pt ≈ 2–4 行。→ 清零段前段后、行距回单倍。
    4. 顺带把 `w:tblInd` 归零（避免表格被额外缩进而缩窄）。

    Returns:
        ``{'tables': 处理表格数, 'cells': 处理单元格数, 'paras': 清零段落数,
           'changed': 实际发生改动的属性数}``

        ``changed == 0`` 表示文档已是加固后的形态（幂等），调用方**不必再保存**，
        避免为了"走个流程"把文件重写一遍。
    """
    from docx.oxml.ns import qn as _qn
    from docx.shared import Pt

    stats = {"tables": 0, "cells": 0, "paras": 0, "changed": 0}

    def _set_attr(el, attr, want) -> bool:
        """仅在值不同时才写，返回是否真的改了。"""
        cur = el.get(_qn(attr))
        if cur == want:
            return False
        el.set(_qn(attr), want)
        return True

    for tbl in doc.tables:
        try:
            tbl_el = tbl._tbl
            tbl_pr = tbl_el.tblPr
            if tbl_pr is None:
                tbl_pr = OxmlElement("w:tblPr")
                tbl_el.insert(0, tbl_pr)
                stats["changed"] += 1

            # ── 1) 表宽钉死 100%（pct 以 1/50 百分比计，5000 = 100%）
            tbl_w = tbl_pr.find(_qn("w:tblW"))
            if tbl_w is None:
                tbl_w = OxmlElement("w:tblW")
                tbl_pr.insert(0, tbl_w)
                stats["changed"] += 1
            if _set_attr(tbl_w, "w:type", "pct"):
                stats["changed"] += 1
            if _set_attr(tbl_w, "w:w", "5000"):
                stats["changed"] += 1

            # ── 2) 固定布局
            if tbl_pr.find(_qn("w:tblLayout")) is None:
                set_fixed_table_layout(tbl_pr)
                stats["changed"] += 1

            # ── 3) 单元格边距收紧（只在缺失或值不同时重建）
            mar = tbl_pr.find(_qn("w:tblCellMar"))
            _want = {"top": "0", "left": str(cell_margin_twips),
                     "bottom": "0", "right": str(cell_margin_twips)}
            _need = mar is None
            if not _need:
                for side, w in _want.items():
                    el = mar.find(_qn(f"w:{side}"))
                    if el is None or el.get(_qn("w:w")) != w:
                        _need = True
                        break
            if _need:
                if mar is not None:
                    tbl_pr.remove(mar)
                mar = OxmlElement("w:tblCellMar")
                for side in ("top", "left", "bottom", "right"):
                    el = OxmlElement(f"w:{side}")
                    el.set(_qn("w:w"), _want[side])
                    el.set(_qn("w:type"), "dxa")
                    mar.append(el)
                tbl_pr.append(mar)
                stats["changed"] += 1

            # ── 4) 表格缩进归零
            ind = tbl_pr.find(_qn("w:tblInd"))
            if ind is None:
                ind = OxmlElement("w:tblInd")
                ind.set(_qn("w:w"), "0")
                ind.set(_qn("w:type"), "dxa")
                tbl_pr.append(ind)
                stats["changed"] += 1
            else:
                if _set_attr(ind, "w:w", "0"):
                    stats["changed"] += 1

            # ── 6) 最后按 OOXML 规范重排 tblPr 子元素顺序（WPS 不容错）
            if reorder_tbl_pr(tbl_pr):
                stats["changed"] += 1

            stats["tables"] += 1

            # ── 5) 单元格内段落：清零段前段后、行距单倍
            for row in tbl.rows:
                for cell in row.cells:
                    stats["cells"] += 1
                    for p in cell.paragraphs:
                        pf = p.paragraph_format
                        if pf.space_before is not None and pf.space_before != Pt(0):
                            stats["changed"] += 1
                        elif pf.space_before is None:
                            pass
                        if pf.space_after is not None and pf.space_after != Pt(0):
                            stats["changed"] += 1
                        if pf.line_spacing != 1.0:
                            stats["changed"] += 1
                        pf.space_before = Pt(0)
                        pf.space_after = Pt(0)
                        pf.line_spacing = 1.0
                        stats["paras"] += 1
        except Exception:  # noqa: BLE001 — 单张表处理失败不影响其它表
            continue

    return stats


def set_table_grid(tbl, col_widths_emu: list) -> None:
    """设置表格列宽（EMU 单位）。

    Args:
        tbl: 表格 _tbl 元素
        col_widths_emu: 每列宽度列表（EMU 单位）
    """
    new_grid = OxmlElement('w:tblGrid')
    for w in col_widths_emu:
        grid_col = OxmlElement('w:gridCol')
        # EMU → twips 近似换算
        grid_col.set(qn('w:w'), str(int(w / 914.4 * 1440)))
        new_grid.append(grid_col)
    # 移除旧 tblGrid
    for old_grid in tbl.findall(qn('w:tblGrid')):
        tbl.remove(old_grid)
    tbl.insert(1, new_grid)
