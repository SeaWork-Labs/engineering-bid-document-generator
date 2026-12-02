"""DarkFormatter — 暗标格式化引擎 v7.0。

继承 NormalFormatter，覆写需要过滤身份信息的方法。

暗标核心要求：
1. 不得出现投标人名称/标识 → 过滤身份信息
2. 不得有页眉页脚（含公司名） → 生成后清除
3. 全文格式统一（字体/字号/行距一致） → 强制覆盖
4. 不得有封面（或封面不含身份信息） → 简化封面
5. 不得有页码 → 不添加页码
"""
import re

from docx.shared import Pt, RGBColor
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

from normal_formatter import NormalFormatter
from premium_formatter import PremiumFormatter


class DarkFormatter(PremiumFormatter):
    """暗标格式 v7.0（继承 PremiumFormatter，共享表格美化）。"""

    # P0-2: 自称词 → 安全词。暗标不得出现投标人身份，但也不应把自称打成 *** 破坏语义。
    # 规则：我方/本公司/我公司/我单位/本企业/本团体 → 投标人；投标人/投标单位 → 本投标人。
    _SAFE_WORD_MAP: dict[str, str] = {
        '投标单位': '本投标人',
        '投标人': '本投标人',
        '本公司': '投标人',
        '我公司': '投标人',
        '我单位': '投标人',
        '本企业': '投标人',
        '本团体': '投标人',
        '我方': '投标人',
    }

    DEFAULT_FILTER_WORDS: list[str] = [
        '投标人', '投标单位', '本公司', '我公司', '我方',
        '我单位', '本企业', '本团体',
    ]

    # v7.5: 标题前导序号 → 匿名标记（防止"记号废标"）
    # 匹配：1.1.1 / 2.3 / 第X章 / 第X节 / 一二三… 、 等层级编号
    _HEADING_PREFIX = re.compile(
        r'^\s*(?:(?:\d+\.)+\d+|\d+|[一二三四五六七八九十百千零]+[、.．]?|'
        r'第[一二三四五六七八九十百千零0-9]+[章节目节部分])\s*'
    )

    def __init__(self, *args, is_dark_bid: bool = True, filter_words: list | None = None,
                 heading_marker: str = '', **kwargs):
        super().__init__(*args, **kwargs)
        self.is_dark_bid = is_dark_bid
        self._filter_words = list(self.DEFAULT_FILTER_WORDS)
        if filter_words:
            self._filter_words.extend(filter_words)
        # 暗标标题匿名标记（可配置，如 '●' / '§' / '—'）；v9.7.1 默认空 = 不加装饰符
        self._heading_marker = heading_marker or ''
        # P0-2: 暗标过滤告警计数 + G-1 第三方单位泛化表
        self._dark_warnings: list[str] = []
        self._third_party_entities: list[str] = []
        self._word_re = None
        self._third_party_re = None
        self._rebuild_word_re()

    @property
    def dark_filter_count(self) -> int:
        """暗标过滤命中次数（自称词替换 + 第三方单位泛化）。"""
        return len(self._dark_warnings)

    def _rebuild_word_re(self) -> None:
        words = sorted(set(self._filter_words), key=len, reverse=True)
        self._word_re = re.compile('|'.join(re.escape(w) for w in words)) if words else None

    def _rebuild_third_party_re(self) -> None:
        if not self._third_party_entities:
            self._third_party_re = None
            return
        names = sorted(set(self._third_party_entities), key=len, reverse=True)
        self._third_party_re = re.compile('|'.join(re.escape(n) for n in names))

    def set_filter_words(self, words: list[str]) -> None:
        """设置额外过滤词表。"""
        self._filter_words.extend(words)
        self._rebuild_word_re()

    def set_third_party_entities(self, entities: list[str]) -> None:
        """G-1: 设置第三方专有单位名称（来自 parse_result），暗标渲染时泛化为中性词。"""
        self._third_party_entities.extend(entities or [])
        self._rebuild_third_party_re()

    def _filter_text(self, text: str) -> str:
        """过滤身份信息（P0-2：替换为安全词，不再打 *** 破坏语义）。"""
        if not text:
            return text
        if self._word_re:
            text = self._word_re.sub(self._replace_self_word, text)
        if self._third_party_re:
            text = self._third_party_re.sub(self._replace_third_party, text)
        return text

    def _replace_self_word(self, m) -> str:
        word = m.group(0)
        self._dark_warnings.append(word)
        return self._SAFE_WORD_MAP.get(word, '投标人')

    def _replace_third_party(self, m) -> str:
        name = m.group(0)
        gen = self._generalize_entity(name)
        if gen:
            self._dark_warnings.append(name)
            return gen
        return name

    @staticmethod
    def _generalize_entity(name: str) -> str | None:
        """第三方单位名 → 中性泛化词（暗标不得出现具体单位全称）。"""
        if not name or len(name) < 4:
            return None
        if '街道办事处' in name or name.endswith('街道'):
            return '建设单位'
        if '铁路' in name and ('局' in name or '集团' in name):
            return '铁路相关管理单位'
        if '人民政府' in name:
            return '政府主管部门'
        if '集团' in name or '有限公司' in name or name.endswith('公司'):
            return '相关单位'
        if '设计院' in name or '研究院' in name:
            return '设计单位'
        if '监理' in name:
            return '监理单位'
        if name.endswith('局') or name.endswith('委员会'):
            return '相关管理单位'
        return None

    def body(self, *args) -> None:
        """过滤后再输出。"""
        text = ''.join(str(a) for a in args)
        filtered = self._filter_text(text)
        NormalFormatter.body(self, filtered)

    def body_list(self, items: list) -> None:
        """过滤后再输出。"""
        for i, text in enumerate(items, 1):
            self.body(f"{i}、{text}")

    def body_bold(self, text: str) -> None:
        """过滤后加粗输出。"""
        filtered = self._filter_text(text)
        NormalFormatter.body_bold(self, filtered)

    def table(self, headers: list, rows: list) -> None:
        """表格也要过滤（继承宽表格自动适配）。"""
        filtered_headers = [self._filter_text(h) for h in headers]
        filtered_rows = [[self._filter_text(str(v)) for v in row] for row in rows]
        NormalFormatter.table(self, filtered_headers, filtered_rows)

    def add_professional_table(
        self,
        table_num: str,
        table_title: str,
        headers: list,
        rows: list,
    ) -> None:
        """三线表也要过滤。"""
        filtered_num = self._filter_text(table_num)
        filtered_title = self._filter_text(table_title)
        filtered_headers = [self._filter_text(h) for h in headers]
        filtered_rows = [[self._filter_text(str(v)) for v in row] for row in rows]
        NormalFormatter.add_professional_table(
            self, filtered_num, filtered_title, filtered_headers, filtered_rows
        )

    def add_note_box(self, text: str, bg_color: str = 'F2F2F2', border_color: str = 'CCCCCC') -> None:
        """注意事项框也要过滤。"""
        filtered = self._filter_text(text)
        NormalFormatter.add_note_box(self, filtered, bg_color, border_color)

    def add_cover_page(self, project_info: dict) -> None:
        """暗标封面：只有项目名称，不含投标人信息。"""
        name = project_info.get('name', '本项目')
        bid_type = project_info.get('bid_type', 'construction')
        type_label = '施工组织设计' if bid_type == 'construction' else '服务方案'

        for _ in range(8):
            p = self.doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)

        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(name)
        r.font.name = self.heading_font
        r.font.size = Pt(26)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)
        r._element.rPr.rFonts.set(qn('w:eastAsia'), self.heading_font)

        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(type_label)
        r.font.name = self.heading_font
        r.font.size = Pt(36)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)
        r._element.rPr.rFonts.set(qn('w:eastAsia'), self.heading_font)

        self.doc.add_page_break()

    def add_page_numbers(self) -> None:
        """暗标模式不添加页码。"""
        pass

    def add_header_footer(self, project_name: str | None = None, chapter_name: str | None = None) -> None:
        """暗标模式不添加页眉页脚。"""
        pass

    def save(self, path: str) -> None:
        """保存前清除页眉页脚、统一格式 —— **只在内存里做一次，只写盘一次**。

        ## 2026-10-28 合并两次全文档写盘

        旧实现是：
        ```
        super().save(path)                    # 第 1 次：整份文档写盘
        self._post_process_dark_bid(path)     # 里面 Document(path) 重新打开
                                              # → 遍历全部段落/表格 → doc.save(path) 第 2 次
        ```
        同一份文档被完整序列化两次。200+ 页的标书在 Word COM 上要 10~20 秒，
        且第二次写盘会把第一次的清空结果再覆盖一遍（幂等，但纯属浪费）。

        现在改成：**在 `self.doc` 上直接后处理，最后 `super().save()` 一次落盘**。
        """
        self._post_process_dark_bid(self.doc)
        super().save(path)

    def _post_process_dark_bid(self, doc) -> None:
        """暗标后处理 v7.0 - 修复格式覆盖问题（**在给定 doc 上原地改，不负责保存**）。

        之前的问题：任何 < 12pt 的字号都被强制改为 14pt，导致标题字号层级被破坏
        修复策略：
        - 标题（Heading 1-4）保留原始字号层级
        - 正文确保 >= 14pt（四号字）
        - 清除所有非黑色
        - 统一页边距

        ⚠️ 2026-10-28：入参由 `path` 改为 `doc` 对象。旧版内部 `Document(path)`
        重新打开文件，等于把同一份文档读写两遍（见 `save()` 的说明）。
        """
        from docx.shared import Pt, Cm

        # 1. 清除所有页眉页脚
        for section in doc.sections:
            header = section.header
            header.is_linked_to_previous = False
            for para in header.paragraphs:
                para.clear()
            footer = section.footer
            footer.is_linked_to_previous = False
            for para in footer.paragraphs:
                para.clear()

        # 2. 强制格式统一（v5.0修复：区分标题和正文）
        for para in doc.paragraphs:
            is_heading = para.style and 'Heading' in str(para.style.name)

            # v7.5: 暗标标题序号匿名化——将前导层级编号重写为标记，
            # 规避评委依据固定序号判定"记号"导致废标（钛投标/链企同款能力）。
            # v9.7.1: marker 为空时不做匿名化替换——否则会把「一、」等编号删掉
            # 并留下前导空格（实测 sub(' ', '一、xxx') -> ' xxx'）。
            if is_heading and para.runs and self._heading_marker:
                new_text = self._HEADING_PREFIX.sub(
                    f'{self._heading_marker} ', para.runs[0].text
                )
                if new_text != para.runs[0].text:
                    para.runs[0].text = new_text

            for run in para.runs:
                if is_heading:
                    # 标题：只统一颜色为黑色，保留字号层级
                    if run.font.color and run.font.color.rgb and run.font.color.rgb != (0, 0, 0):
                        run.font.color.rgb = RGBColor(0, 0, 0)
                    run.font.name = self.heading_font
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), self.heading_font)
                else:
                    # 正文：确保字号不小于14pt，字体统一
                    if run.font.size and run.font.size < Pt(14):
                        run.font.size = Pt(16)
                    elif run.font.size and run.font.size < Pt(16) and not run.font.bold:
                        run.font.size = Pt(16)
                    if run.font.color and run.font.color.rgb and run.font.color.rgb != (0, 0, 0):
                        run.font.color.rgb = RGBColor(0, 0, 0)
                    if not run.font.bold:
                        run.font.name = self.body_font
                        run._element.rPr.rFonts.set(qn('w:eastAsia'), self.body_font)

        # ⚠️ 此处**不保存**：后处理只改内存对象，落盘统一由 `save()` 的
        # `super().save(path)` 完成（2026-10-28 合并两次写盘）。
