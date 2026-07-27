"""Word 文档构建助手：封装中文排版所需的字体、样式、目录域和表格样式。"""

import unicodedata

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

BODY_LATIN = "Times New Roman"
BODY_EAST = "宋体"
HEAD_LATIN = "Arial"
HEAD_EAST = "微软雅黑"
MONO_LATIN = "Consolas"
MONO_EAST = "宋体"

# 正文宽度 16cm、等宽字体 8.5pt 下每行约可容纳 95 个等宽字符位，留出安全余量。
CODE_MAX_COLUMNS = 92

ACCENT = RGBColor(0x1F, 0x3B, 0x5C)
HEADER_FILL = "1F3B5C"
ZEBRA_FILL = "F2F5F9"
CODE_FILL = "F5F5F5"


def has_cjk(text):
    return any("\u4e00" <= ch <= "\u9fff" or "\u3000" <= ch <= "\u303f" for ch in text)


def display_width(text):
    """按等宽字符位计算显示宽度，中日韩全角字符占两位。"""
    return sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1 for ch in text)


def _set_run_font(run, latin, east, size=None, bold=None, color=None):
    run.font.name = latin
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), latin)
    rfonts.set(qn("w:hAnsi"), latin)
    rfonts.set(qn("w:eastAsia"), east)
    if size is not None:
        run.font.size = size
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color


def _shade(element, fill):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    element.append(shd)


def _field(paragraph, instruction, placeholder=""):
    """插入 Word 域代码，例如 TOC 或 PAGE。"""
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruction
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for node in (begin, instr, sep):
        run._element.append(node)
    if placeholder:
        holder = paragraph.add_run(placeholder)
        _set_run_font(holder, BODY_LATIN, BODY_EAST, Pt(10.5))
    paragraph.add_run()._element.append(end)
    return paragraph


class SpecDocument:
    """按章节顺序写入内容的文档构建器，自动维护图表编号。"""

    def __init__(self):
        self.doc = Document()
        self._table_seq = {}
        self._chapter = 0
        self._configure_page()
        self._configure_styles()

    # ---------- 基础排版 ----------

    def _configure_page(self, section=None):
        section = section or self.doc.sections[0]
        section.orientation = WD_ORIENT.PORTRAIT
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)

    def _configure_styles(self):
        normal = self.doc.styles["Normal"]
        normal.font.size = Pt(10.5)
        rpr = normal.element.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.append(rfonts)
        rfonts.set(qn("w:ascii"), BODY_LATIN)
        rfonts.set(qn("w:hAnsi"), BODY_LATIN)
        rfonts.set(qn("w:eastAsia"), BODY_EAST)
        pf = normal.paragraph_format
        pf.line_spacing = 1.45
        pf.space_after = Pt(6)

        sizes = {"Heading 1": 18, "Heading 2": 15, "Heading 3": 13, "Heading 4": 11.5}
        for name, size in sizes.items():
            style = self.doc.styles[name]
            style.font.size = Pt(size)
            style.font.bold = True
            style.font.color.rgb = ACCENT
            srpr = style.element.get_or_add_rPr()
            srfonts = srpr.find(qn("w:rFonts"))
            if srfonts is None:
                srfonts = OxmlElement("w:rFonts")
                srpr.append(srfonts)
            srfonts.set(qn("w:ascii"), HEAD_LATIN)
            srfonts.set(qn("w:hAnsi"), HEAD_LATIN)
            srfonts.set(qn("w:eastAsia"), HEAD_EAST)
            style.paragraph_format.space_before = Pt(14 if size >= 15 else 10)
            style.paragraph_format.space_after = Pt(6)
            style.paragraph_format.line_spacing = 1.2

    def footer_page_number(self):
        footer = self.doc.sections[0].footer
        para = footer.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _field(para, " PAGE ", "1")
        return self

    # ---------- 内容块 ----------

    def cover(self, title, subtitle, meta_rows):
        for _ in range(3):
            self.doc.add_paragraph()
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_run_font(p.add_run(title), HEAD_LATIN, HEAD_EAST, Pt(30), True, ACCENT)
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_run_font(p.add_run(subtitle), HEAD_LATIN, HEAD_EAST, Pt(13), False, RGBColor(0x60, 0x6A, 0x76))
        self.doc.add_paragraph()
        self.doc.add_paragraph()
        self.table(["项目", "内容"], meta_rows, widths=[4.0, 10.0], caption=None)
        self.page_break()
        return self

    def toc(self, title="目 录"):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_run_font(p.add_run(title), HEAD_LATIN, HEAD_EAST, Pt(20), True, ACCENT)
        holder = self.doc.add_paragraph()
        _field(holder, r' TOC \o "1-3" \h \z \u ', "（在 Word 中按 F9 或右键“更新域”生成目录）")
        self.page_break()
        return self

    def page_break(self):
        self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        return self

    def h1(self, text):
        self._chapter += 1
        self.doc.add_heading(text, level=1)
        return self

    def h2(self, text):
        self.doc.add_heading(text, level=2)
        return self

    def h3(self, text):
        self.doc.add_heading(text, level=3)
        return self

    def p(self, text, indent_first=True):
        para = self.doc.add_paragraph()
        if indent_first:
            para.paragraph_format.first_line_indent = Pt(21)
        self._rich(para, text)
        return self

    def bullets(self, items, level=0):
        for item in items:
            para = self.doc.add_paragraph(style="List Bullet")
            para.paragraph_format.left_indent = Pt(21 + 18 * level)
            para.paragraph_format.space_after = Pt(3)
            self._rich(para, item)
        return self

    def numbered(self, items):
        """自行编号而不使用 Word 的 List Number 样式，避免相邻列表被合并为一个连续序列。"""
        for idx, item in enumerate(items, 1):
            para = self.doc.add_paragraph()
            para.paragraph_format.left_indent = Pt(35)
            para.paragraph_format.first_line_indent = Pt(-14)
            para.paragraph_format.space_after = Pt(3)
            _set_run_font(para.add_run(f"{idx}. "), BODY_LATIN, BODY_EAST, Pt(10.5), bold=True)
            self._rich(para, item)
        return self

    def _rich(self, para, text, size=Pt(10.5), color=None):
        """支持用 ** 包裹加粗片段。"""
        for idx, chunk in enumerate(text.split("**")):
            if not chunk:
                continue
            _set_run_font(para.add_run(chunk), BODY_LATIN, BODY_EAST, size, idx % 2 == 1, color)

    def code(self, text, caption=None):
        lines = text.strip("\n").split("\n")
        too_wide = [(display_width(l), l) for l in lines if display_width(l) > CODE_MAX_COLUMNS]
        if too_wide:
            widest, sample = max(too_wide)
            raise ValueError(
                f"代码块存在 {len(too_wide)} 行超过 {CODE_MAX_COLUMNS} 字符位，会在 Word 中折行；"
                f"最宽 {widest} 位：{sample.strip()[:60]}"
            )
        # 含中文的示意图必须用宋体作西文字体：宋体西文半角、中文全角，宽度严格 1:2，
        # 制表符号才能对齐；纯 ASCII 的代码块用 Consolas 可读性更好。
        latin = MONO_EAST if has_cjk(text) else MONO_LATIN
        for line in lines:
            para = self.doc.add_paragraph()
            para.paragraph_format.left_indent = Pt(8)
            para.paragraph_format.space_after = Pt(0)
            para.paragraph_format.line_spacing = 1.05
            _shade(para._p.get_or_add_pPr(), CODE_FILL)
            _set_run_font(para.add_run(line if line else " "), latin, MONO_EAST, Pt(8.5))
        if caption:
            self._caption(caption, prefix="代码")
        self.doc.add_paragraph().paragraph_format.space_after = Pt(0)
        return self

    def image(self, path, width_cm=16.0, caption=None):
        para = self.doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.space_before = Pt(6)
        para.paragraph_format.space_after = Pt(2)
        para.add_run().add_picture(str(path), width=Cm(width_cm))
        if caption:
            self._caption(caption, prefix="图")
        return self

    def landscape_figure(self, path, width_cm, caption=None):
        """把宽幅图单独放在一个横向页上，按设计尺寸原样呈现，避免缩放后字迹难辨。"""
        land = self.doc.add_section(WD_SECTION.NEW_PAGE)
        land.orientation = WD_ORIENT.LANDSCAPE
        land.page_width = Cm(29.7)
        land.page_height = Cm(21.0)
        land.top_margin = Cm(1.6)
        land.bottom_margin = Cm(1.4)
        land.left_margin = Cm(1.8)
        land.right_margin = Cm(1.8)
        self.image(path, width_cm, caption)
        self._configure_page(self.doc.add_section(WD_SECTION.NEW_PAGE))
        return self

    def table(self, header, rows, widths=None, caption="", align_center_cols=()):
        table = self.doc.add_table(rows=1, cols=len(header))
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        for idx, name in enumerate(header):
            cell = table.rows[0].cells[idx]
            cell.text = ""
            para = cell.paragraphs[0]
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.paragraph_format.space_after = Pt(2)
            _set_run_font(para.add_run(str(name)), HEAD_LATIN, HEAD_EAST, Pt(9.5), True, RGBColor(0xFF, 0xFF, 0xFF))
            _shade(cell._tc.get_or_add_tcPr(), HEADER_FILL)
        for r_i, row in enumerate(rows):
            cells = table.add_row().cells
            for c_i, value in enumerate(row):
                cell = cells[c_i]
                cell.text = ""
                para = cell.paragraphs[0]
                para.paragraph_format.space_after = Pt(2)
                para.paragraph_format.line_spacing = 1.15
                if c_i in align_center_cols:
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                self._rich(para, str(value), size=Pt(9))
                if r_i % 2 == 1:
                    _shade(cell._tc.get_or_add_tcPr(), ZEBRA_FILL)
        if widths:
            for row in table.rows:
                for idx, width in enumerate(widths):
                    row.cells[idx].width = Cm(width)
        if caption:
            self._caption(caption, prefix="表")
        return self

    def _caption(self, text, prefix="表"):
        chapter = max(self._chapter, 1)
        seq_key = (prefix, chapter)
        self._table_seq[seq_key] = self._table_seq.get(seq_key, 0) + 1
        para = self.doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.space_before = Pt(3)
        label = f"{prefix} {chapter}-{self._table_seq[seq_key]}　{text}"
        _set_run_font(para.add_run(label), BODY_LATIN, BODY_EAST, Pt(9), False, RGBColor(0x60, 0x6A, 0x76))
        return self

    def note(self, text):
        para = self.doc.add_paragraph()
        para.paragraph_format.left_indent = Pt(14)
        _shade(para._p.get_or_add_pPr(), ZEBRA_FILL)
        self._rich(para, "说明：" + text, size=Pt(9.5))
        return self

    def save(self, path):
        self.doc.save(path)
        return path
