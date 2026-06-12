#!/usr/bin/env python3
"""
Markdown → Word (.docx) 转换器
支持：党政机关公文格式、学术论文、商务报告、简洁风格
用法：
  python markdown_to_docx.py input.md -o output.docx
  python markdown_to_docx.py -i                    # 交互模式
  Get-Clipboard | python markdown_to_docx.py - -o out.docx  # 管道
"""

import re
import sys
import argparse
from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm, Mm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml


# ─────────────────────────────────────────────────────────────
# 风格预设
# ─────────────────────────────────────────────────────────────

STYLES = {
    "gov": {
        "name": "党政机关公文格式 (GB/T 9704)",
        "page": {"width": Mm(210), "height": Mm(297),
                 "top": Mm(37), "bottom": Mm(35),
                 "left": Mm(28), "right": Mm(26)},
        "line_spacing": {"rule": WD_LINE_SPACING.EXACTLY, "val": Pt(28)},
        "body_font": {"cn": "仿宋", "en": "FangSong", "size": Pt(16)},
        "title_font": {"cn": "小标宋", "en": "FZXiaoBiaoSong-B05S", "size": Pt(22)},
        "h1_font": {"cn": "黑体", "en": "SimHei", "size": Pt(16)},
        "h2_font": {"cn": "楷体", "en": "KaiTi", "size": Pt(16)},
        "h3_font": {"cn": "仿宋", "en": "FangSong", "size": Pt(16), "bold": True},
        "h4_font": {"cn": "仿宋", "en": "FangSong", "size": Pt(16)},
        "code_font": {"cn": "仿宋", "en": "Courier New", "size": Pt(14)},
        "page_number": {"font": "宋体", "size": Pt(14), "format": "— {n} —"},
        "body_indent": True,
        "body_color": RGBColor(0, 0, 0),
        "heading_numbers": ["一、", "（一）", "1.", "(1)"],
    },
    "academic": {
        "name": "学术论文",
        "page": {"width": Mm(210), "height": Mm(297),
                 "top": Mm(25.4), "bottom": Mm(25.4),
                 "left": Mm(31.7), "right": Mm(31.7)},
        "line_spacing": {"rule": WD_LINE_SPACING.ONE_POINT_FIVE, "val": None},
        "body_font": {"cn": "宋体", "en": "Times New Roman", "size": Pt(12)},
        "title_font": {"cn": "黑体", "en": "SimHei", "size": Pt(22)},
        "h1_font": {"cn": "黑体", "en": "SimHei", "size": Pt(16)},
        "h2_font": {"cn": "黑体", "en": "SimHei", "size": Pt(14)},
        "h3_font": {"cn": "黑体", "en": "SimHei", "size": Pt(12), "bold": True},
        "h4_font": {"cn": "宋体", "en": "Times New Roman", "size": Pt(12), "bold": True},
        "code_font": {"cn": "宋体", "en": "Courier New", "size": Pt(10)},
        "page_number": {"font": "宋体", "size": Pt(10.5), "format": "{n}"},
        "body_indent": True,
        "body_color": RGBColor(0, 0, 0),
    },
    "business": {
        "name": "商务报告",
        "page": {"width": Mm(210), "height": Mm(297),
                 "top": Mm(25.4), "bottom": Mm(25.4),
                 "left": Mm(31.7), "right": Mm(31.7)},
        "line_spacing": {"rule": WD_LINE_SPACING.ONE_POINT_FIVE, "val": None},
        "body_font": {"cn": "微软雅黑", "en": "Calibri", "size": Pt(11)},
        "title_font": {"cn": "微软雅黑", "en": "Calibri", "size": Pt(22)},
        "h1_font": {"cn": "微软雅黑", "en": "Calibri", "size": Pt(18)},
        "h2_font": {"cn": "微软雅黑", "en": "Calibri", "size": Pt(14)},
        "h3_font": {"cn": "微软雅黑", "en": "Calibri", "size": Pt(12), "bold": True},
        "h4_font": {"cn": "微软雅黑", "en": "Calibri", "size": Pt(11), "bold": True},
        "code_font": {"cn": "微软雅黑", "en": "Consolas", "size": Pt(9)},
        "page_number": {"font": "Calibri", "size": Pt(9), "format": "{n}"},
        "body_indent": False,
        "body_color": RGBColor(0x33, 0x33, 0x33),
    },
    "minimal": {
        "name": "简洁风格",
        "page": {"width": Mm(210), "height": Mm(297),
                 "top": Mm(25), "bottom": Mm(25),
                 "left": Mm(25), "right": Mm(25)},
        "line_spacing": {"rule": WD_LINE_SPACING.ONE_POINT_FIVE, "val": None},
        "body_font": {"cn": "等线", "en": "DengXian", "size": Pt(11)},
        "title_font": {"cn": "等线", "en": "DengXian", "size": Pt(22)},
        "h1_font": {"cn": "等线", "en": "DengXian", "size": Pt(16)},
        "h2_font": {"cn": "等线", "en": "DengXian", "size": Pt(14)},
        "h3_font": {"cn": "等线", "en": "DengXian", "size": Pt(12), "bold": True},
        "h4_font": {"cn": "等线", "en": "DengXian", "size": Pt(11), "bold": True},
        "code_font": {"cn": "等线", "en": "Consolas", "size": Pt(9)},
        "page_number": {"font": "DengXian", "size": Pt(9), "format": "{n}"},
        "body_indent": False,
        "body_color": RGBColor(0x33, 0x33, 0x33),
    },
}


# ─────────────────────────────────────────────────────────────
# 工具函数
# ─────────────────────────────────────────────────────────────

def set_run_font(run, font_cfg, bold=False, italic=False, color=None):
    """设置 run 的字体（中英文分开设置）"""
    rpr = run._r.get_or_add_rPr()
    rfonts = parse_xml(
        f'<w:rFonts {nsdecls("w")} '
        f'w:ascii="{font_cfg["en"]}" '
        f'w:hAnsi="{font_cfg["en"]}" '
        f'w:eastAsia="{font_cfg["cn"]}"/>'
    )
    existing = rpr.find(qn('w:rFonts'))
    if existing is not None:
        rpr.remove(existing)
    rpr.insert(0, rfonts)

    run.font.size = font_cfg["size"]
    if bold or font_cfg.get("bold"):
        run.font.bold = True
    if italic:
        run.font.italic = True
    if color:
        run.font.color.rgb = color


def set_paragraph_spacing(para, style_cfg):
    """设置段落行距"""
    pf = para.paragraph_format
    ls = style_cfg["line_spacing"]
    pf.line_spacing_rule = ls["rule"]
    if ls["val"] is not None:
        pf.line_spacing = ls["val"]


def add_page_number(section, style_cfg):
    """添加页码（底部居中）"""
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    fmt = style_cfg["page_number"]["format"]
    font_cfg = {"cn": style_cfg["page_number"]["font"],
                "en": style_cfg["page_number"]["font"],
                "size": style_cfg["page_number"]["size"]}

    # 添加 "— " 前缀
    if "{n}" in fmt:
        parts = fmt.split("{n}")
        if parts[0]:
            run = p.add_run(parts[0])
            set_run_font(run, font_cfg)
        # 插入页码域
        fldChar1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
        run1 = p.add_run()
        run1._r.append(fldChar1)
        set_run_font(run1, font_cfg)

        instrText = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>')
        run2 = p.add_run()
        run2._r.append(instrText)
        set_run_font(run2, font_cfg)

        fldChar2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
        run3 = p.add_run()
        run3._r.append(fldChar2)
        set_run_font(run3, font_cfg)

        if parts[1]:
            run = p.add_run(parts[1])
            set_run_font(run, font_cfg)


def add_red_line(doc):
    """添加红线（公文格式）"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="12" w:space="1" w:color="FF0000"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)
    return p


# ─────────────────────────────────────────────────────────────
# Markdown 解析器
# ─────────────────────────────────────────────────────────────

class MarkdownParser:
    """解析 Markdown 文本为结构化块"""

    def __init__(self):
        self.blocks = []

    def parse(self, text):
        """解析 markdown 文本，返回块列表"""
        self.blocks = []
        lines = text.split('\n')
        i = 0

        while i < len(lines):
            line = lines[i]

            # 空行
            if line.strip() == '':
                i += 1
                continue

            # 代码块
            if line.strip().startswith('```'):
                lang = line.strip()[3:].strip()
                code_lines = []
                i += 1
                while i < len(lines) and not lines[i].strip().startswith('```'):
                    code_lines.append(lines[i])
                    i += 1
                i += 1  # skip closing ```
                self.blocks.append(('code', '\n'.join(code_lines), lang))
                continue

            # 标题
            m = re.match(r'^(#{1,4})\s+(.*)', line)
            if m:
                level = len(m.group(1))
                self.blocks.append(('heading', m.group(2).strip(), level))
                i += 1
                continue

            # 水平线
            if re.match(r'^[-*_]{3,}\s*$', line.strip()):
                self.blocks.append(('hr', '', 0))
                i += 1
                continue

            # 引用块
            if line.strip().startswith('>'):
                quote_lines = []
                while i < len(lines) and lines[i].strip().startswith('>'):
                    quote_lines.append(re.sub(r'^>\s?', '', lines[i]))
                    i += 1
                self.blocks.append(('quote', '\n'.join(quote_lines), 0))
                continue

            # 表格
            if '|' in line and i + 1 < len(lines) and re.match(r'^[\s|:-]+$', lines[i + 1]):
                table_lines = []
                while i < len(lines) and '|' in lines[i]:
                    table_lines.append(lines[i])
                    i += 1
                self.blocks.append(('table', table_lines, 0))
                continue

            # 无序列表
            m = re.match(r'^(\s*)([-*+])\s+(.*)', line)
            if m:
                list_items = []
                while i < len(lines):
                    m2 = re.match(r'^(\s*)([-*+])\s+(.*)', lines[i])
                    if m2:
                        indent = len(m2.group(1))
                        list_items.append((indent, m2.group(3)))
                        i += 1
                    elif lines[i].strip() == '':
                        i += 1
                        break
                    else:
                        break
                self.blocks.append(('ul', list_items, 0))
                continue

            # 有序列表
            m = re.match(r'^(\s*)(\d+[.)]\s+)(.*)', line)
            if m:
                list_items = []
                while i < len(lines):
                    m2 = re.match(r'^(\s*)(\d+[.)]\s+)(.*)', lines[i])
                    if m2:
                        indent = len(m2.group(1))
                        list_items.append((indent, m2.group(3)))
                        i += 1
                    elif lines[i].strip() == '':
                        i += 1
                        break
                    else:
                        break
                self.blocks.append(('ol', list_items, 0))
                continue

            # 普通段落（合并连续非空行）
            para_lines = []
            while i < len(lines) and lines[i].strip() != '':
                # 避免吃掉代码块、标题等
                if (lines[i].strip().startswith('#') or
                    lines[i].strip().startswith('```') or
                    lines[i].strip().startswith('>') or
                    re.match(r'^[-*_]{3,}\s*$', lines[i].strip())):
                    break
                # 检查是否是表格分隔行
                if '|' in lines[i] and i + 1 < len(lines) and re.match(r'^[\s|:-]+$', lines[i + 1]):
                    break
                para_lines.append(lines[i])
                i += 1
            if para_lines:
                self.blocks.append(('paragraph', ' '.join(para_lines), 0))

        return self.blocks


# ─────────────────────────────────────────────────────────────
# 内联格式化
# ─────────────────────────────────────────────────────────────

def add_inline_formatting(paragraph, text, font_cfg, color=None, base_bold=False, base_italic=False):
    """解析行内格式（粗体、斜体、行内代码）并添加到段落"""
    # 模式：行内代码 | 粗斜体 | 粗体 | 斜体
    pattern = re.compile(
        r'(`[^`]+`)'           # 行内代码
        r'|(\*\*\*(.+?)\*\*\*)'  # 粗斜体
        r'|(\*\*(.+?)\*\*)'      # 粗体
        r'|(\*(.+?)\*)'          # 斜体
    )

    last_end = 0
    for m in pattern.finditer(text):
        # 添加匹配前的普通文本
        if m.start() > last_end:
            run = paragraph.add_run(text[last_end:m.start()])
            set_run_font(run, font_cfg, bold=base_bold, italic=base_italic, color=color)

        if m.group(1):  # 行内代码
            code_text = m.group(1)[1:-1]
            run = paragraph.add_run(code_text)
            code_font = {**font_cfg, "en": "Consolas", "cn": font_cfg.get("cn", "仿宋")}
            set_run_font(run, code_font, bold=False, italic=False, color=color)
            # 添加底纹
            rpr = run._r.get_or_add_rPr()
            shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="F0F0F0"/>')
            rpr.append(shd)

        elif m.group(2):  # 粗斜体
            run = paragraph.add_run(m.group(3))
            set_run_font(run, font_cfg, bold=True, italic=True, color=color)

        elif m.group(4):  # 粗体
            run = paragraph.add_run(m.group(5))
            set_run_font(run, font_cfg, bold=True, italic=base_italic, color=color)

        elif m.group(6):  # 斜体
            run = paragraph.add_run(m.group(7))
            set_run_font(run, font_cfg, bold=base_bold, italic=True, color=color)

        last_end = m.end()

    # 添加剩余文本
    if last_end < len(text):
        run = paragraph.add_run(text[last_end:])
        set_run_font(run, font_cfg, bold=base_bold, italic=base_italic, color=color)


# ─────────────────────────────────────────────────────────────
# 文档生成器
# ─────────────────────────────────────────────────────────────

class DocxGenerator:
    """将解析后的 Markdown 块生成 Word 文档"""

    def __init__(self, style_name="gov"):
        self.style_cfg = STYLES.get(style_name, STYLES["gov"])
        self.doc = Document()
        self._setup_page()
        self._setup_styles()

    def _setup_page(self):
        """设置页面尺寸和页边距"""
        section = self.doc.sections[0]
        page = self.style_cfg["page"]
        section.page_width = page["width"]
        section.page_height = page["height"]
        section.top_margin = page["top"]
        section.bottom_margin = page["bottom"]
        section.left_margin = page["left"]
        section.right_margin = page["right"]

    def _setup_styles(self):
        """设置文档默认样式"""
        style = self.doc.styles['Normal']
        font = style.font
        body = self.style_cfg["body_font"]
        font.size = body["size"]
        font.name = body["en"]
        style.element.rPr.rFonts.set(qn('w:eastAsia'), body["cn"])

        pf = style.paragraph_format
        ls = self.style_cfg["line_spacing"]
        pf.line_spacing_rule = ls["rule"]
        if ls["val"] is not None:
            pf.line_spacing = ls["val"]

        # 设置文档默认字体
        doc_defaults = self.doc.styles.element.find(qn('w:docDefaults'))
        if doc_defaults is not None:
            rpr_default = doc_defaults.find(qn('w:rPrDefault'))
            if rpr_default is not None:
                rpr = rpr_default.find(qn('w:rPr'))
                if rpr is not None:
                    rfonts = rpr.find(qn('w:rFonts'))
                    if rfonts is not None:
                        rfonts.set(qn('w:ascii'), body["en"])
                        rfonts.set(qn('w:hAnsi'), body["en"])
                        rfonts.set(qn('w:eastAsia'), body["cn"])

        # 添加页码
        add_page_number(self.doc.sections[0], self.style_cfg)

    def generate(self, blocks):
        """将块列表生成为文档内容"""
        # 公文格式：添加红线（在标题前）
        if self.style_cfg.get("heading_numbers"):
            add_red_line(self.doc)

        for block_type, content, extra in blocks:
            if block_type == 'heading':
                self._add_heading(content, extra)
            elif block_type == 'paragraph':
                self._add_paragraph(content)
            elif block_type == 'ul':
                self._add_list(content, ordered=False)
            elif block_type == 'ol':
                self._add_list(content, ordered=True)
            elif block_type == 'code':
                self._add_code_block(content, extra)
            elif block_type == 'quote':
                self._add_quote(content)
            elif block_type == 'table':
                self._add_table(content)
            elif block_type == 'hr':
                self._add_hr()

    def _add_heading(self, text, level):
        """添加标题"""
        if level == 1:
            font_cfg = self.style_cfg["title_font"]
            alignment = WD_ALIGN_PARAGRAPH.CENTER
        else:
            font_key = f"h{min(level - 1, 4)}_font"
            font_cfg = self.style_cfg.get(font_key, self.style_cfg["body_font"])
            alignment = WD_ALIGN_PARAGRAPH.LEFT

        para = self.doc.add_paragraph()
        para.alignment = alignment
        set_paragraph_spacing(para, self.style_cfg)
        para.paragraph_format.space_before = Pt(12)
        para.paragraph_format.space_after = Pt(6)

        add_inline_formatting(para, text, font_cfg, base_bold=font_cfg.get("bold", level <= 2))

        # 公文格式：为标题添加编号样式提示
        if self.style_cfg.get("heading_numbers") and level >= 2:
            # 检查文本是否已有编号
            has_number = re.match(r'^(一|二|三|四|五|六|七|八|九|十|[（(]\s*[一二三四五六七八九十]\s*[)）]|\d+[.)])', text)
            if not has_number:
                numbering = self.style_cfg["heading_numbers"]
                if level - 2 < len(numbering):
                    run = para.runs[0] if para.runs else para.add_run()
                    # 在文本前插入编号（不修改原始文本）

    def _add_paragraph(self, text):
        """添加正文段落"""
        para = self.doc.add_paragraph()
        set_paragraph_spacing(para, self.style_cfg)
        para.paragraph_format.space_after = Pt(0)

        # 公文格式：首行缩进2字符
        if self.style_cfg.get("body_indent"):
            para.paragraph_format.first_line_indent = Pt(32)  # 16pt × 2

        add_inline_formatting(para, text, self.style_cfg["body_font"],
                            color=self.style_cfg.get("body_color"))

    def _add_list(self, items, ordered=False):
        """添加列表"""
        for i, (indent, text) in enumerate(items):
            para = self.doc.add_paragraph()
            set_paragraph_spacing(para, self.style_cfg)
            para.paragraph_format.space_after = Pt(0)

            # 缩进
            base_indent = Pt(32) if self.style_cfg.get("body_indent") else Pt(0)
            level_indent = Pt(indent // 2 * 16) if indent > 0 else Pt(0)
            para.paragraph_format.left_indent = base_indent + level_indent

            # 列表标记
            if ordered:
                marker = f"{i + 1}. "
            else:
                marker = "• " if indent == 0 else "◦ " if indent <= 2 else "▪ "

            run = para.add_run(marker)
            set_run_font(run, self.style_cfg["body_font"])

            add_inline_formatting(para, text, self.style_cfg["body_font"],
                                color=self.style_cfg.get("body_color"))

    def _add_code_block(self, code, lang):
        """添加代码块"""
        para = self.doc.add_paragraph()
        para.paragraph_format.space_before = Pt(6)
        para.paragraph_format.space_after = Pt(6)
        para.paragraph_format.left_indent = Pt(32)

        # 代码块背景
        pPr = para._p.get_or_add_pPr()
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="F5F5F5"/>')
        pPr.append(shd)

        # 代码块边框
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="4" w:space="4" w:color="CCCCCC"/>'
            f'<w:left w:val="single" w:sz="4" w:space="4" w:color="CCCCCC"/>'
            f'<w:bottom w:val="single" w:sz="4" w:space="4" w:color="CCCCCC"/>'
            f'<w:right w:val="single" w:sz="4" w:space="4" w:color="CCCCCC"/>'
            f'</w:pBdr>'
        )
        pPr.append(pBdr)

        # 代码内容
        code_font = self.style_cfg["code_font"]
        for j, line in enumerate(code.split('\n')):
            if j > 0:
                run = para.add_run()
                run.add_break()
            run = para.add_run(line)
            set_run_font(run, code_font)

    def _add_quote(self, text):
        """添加引用块"""
        for line in text.split('\n'):
            para = self.doc.add_paragraph()
            set_paragraph_spacing(para, self.style_cfg)
            para.paragraph_format.left_indent = Pt(48)
            para.paragraph_format.space_after = Pt(0)

            # 左边框
            pPr = para._p.get_or_add_pPr()
            pBdr = parse_xml(
                f'<w:pBdr {nsdecls("w")}>'
                f'<w:left w:val="single" w:sz="12" w:space="4" w:color="CCCCCC"/>'
                f'</w:pBdr>'
            )
            pPr.append(pBdr)

            add_inline_formatting(para, line, self.style_cfg["body_font"],
                                color=RGBColor(0x66, 0x66, 0x66))

    def _add_table(self, table_lines):
        """添加表格"""
        # 解析表格
        rows = []
        for line in table_lines:
            # 跳过分隔行
            if re.match(r'^[\s|:-]+$', line.strip()):
                continue
            cells = [c.strip() for c in line.strip('|').split('|')]
            rows.append(cells)

        if not rows:
            return

        num_cols = max(len(r) for r in rows)
        table = self.doc.add_table(rows=len(rows), cols=num_cols)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        # 设置表格样式
        table.style = 'Table Grid'

        for i, row_data in enumerate(rows):
            for j, cell_text in enumerate(row_data):
                if j < num_cols:
                    cell = table.cell(i, j)
                    cell.text = ''
                    para = cell.paragraphs[0]
                    add_inline_formatting(para, cell_text, self.style_cfg["body_font"],
                                        color=self.style_cfg.get("body_color"))

                    # 表头加粗
                    if i == 0:
                        for run in para.runs:
                            run.font.bold = True

    def _add_hr(self):
        """添加水平线"""
        para = self.doc.add_paragraph()
        para.paragraph_format.space_before = Pt(6)
        para.paragraph_format.space_after = Pt(6)

        pPr = para._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:bottom w:val="single" w:sz="6" w:space="1" w:color="999999"/>'
            f'</w:pBdr>'
        )
        pPr.append(pBdr)

    def save(self, path):
        """保存文档"""
        self.doc.save(path)
        return path


# ─────────────────────────────────────────────────────────────
# CLI
# ─────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Markdown → Word 转换器",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  %(prog)s article.md                     # 公文格式，默认输出 article.docx
  %(prog)s article.md --style academic    # 学术论文格式
  %(prog)s -i                             # 交互模式，粘贴内容后 Ctrl+Z
  cat input.md | %(prog)s - -o out.docx   # 管道输入

可用样式:
  gov       党政机关公文格式 (GB/T 9704) [默认]
  academic  学术论文
  business  商务报告
  minimal   简洁风格
        """
    )
    parser.add_argument("input", nargs="?", default="-",
                        help="输入文件路径，或 '-' 表示从 stdin 读取")
    parser.add_argument("-o", "--output", help="输出 .docx 文件路径")
    parser.add_argument("-s", "--style", default="gov",
                        choices=list(STYLES.keys()),
                        help="样式预设 (默认: gov)")
    parser.add_argument("-i", "--interactive", action="store_true",
                        help="交互模式：粘贴 Markdown 内容")
    parser.add_argument("--list-styles", action="store_true",
                        help="列出所有可用样式")

    args = parser.parse_args()

    if args.list_styles:
        print("可用样式：")
        for name, cfg in STYLES.items():
            print(f"  {name:12s} {cfg['name']}")
        return

    # 读取输入
    if args.interactive:
        print("请粘贴 Markdown 内容，完成后按 Ctrl+Z (Windows) 或 Ctrl+D (Mac/Linux) 结束：")
        text = sys.stdin.read()
    elif args.input == "-":
        text = sys.stdin.read()
    else:
        input_path = Path(args.input)
        if not input_path.exists():
            print(f"错误：文件不存在 {input_path}", file=sys.stderr)
            sys.exit(1)
        text = input_path.read_text(encoding="utf-8")

    if not text.strip():
        print("错误：输入内容为空", file=sys.stderr)
        sys.exit(1)

    # 确定输出路径
    if args.output:
        output_path = Path(args.output)
    elif args.input != "-":
        output_path = Path(args.input).with_suffix('.docx')
    else:
        output_path = Path("output.docx")

    # 解析并生成
    md = MarkdownParser()
    blocks = md.parse(text)

    gen = DocxGenerator(style_name=args.style)
    gen.generate(blocks)
    gen.save(str(output_path))

    print(f"[OK] 已生成: {output_path}")
    print(f"  样式: {STYLES[args.style]['name']}")
    print(f"  块数: {len(blocks)}")


if __name__ == "__main__":
    main()
