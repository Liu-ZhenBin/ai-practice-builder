#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
将 AI 实践提示词 Markdown 转换为带格式的 Word 文档

使用方法：
1. 修改下方 SRC 和 DST 路径
2. 安装依赖：pip install python-docx
3. 运行：python md_to_docx.py

支持的 Markdown 元素：
- 标题（# 到 ######）
- 引用块（>）
- 表格（| ... |）
- 项目符号（- ）
- 粗体（**text**）
- 分割线（---）
- 普通段落
"""
import re
from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ============ 用户配置区 ============
SRC = Path(r"input.md")   # Markdown 源文件路径
DST = Path(r"output.docx")  # 输出 Word 文件路径
# ====================================


def set_cell_shading(cell, fill_hex):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill_hex)
    tc_pr.append(shd)


def add_runs_with_bold(paragraph, text):
    parts = re.split(r'(\*\*[^*]+\*\*)', text)
    for part in parts:
        if not part:
            continue
        if part.startswith('**') and part.endswith('**'):
            run = paragraph.add_run(part[2:-2])
            run.bold = True
        else:
            paragraph.add_run(part)


def style_run(run, font_name='微软雅黑', size=None, bold=False, color=None):
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
    if size is not None:
        run.font.size = Pt(size)
    run.bold = bold
    if color is not None:
        run.font.color.rgb = RGBColor(*color)


def add_heading(doc, text, level):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run(text)
    sizes = {1: 20, 2: 16, 3: 13, 4: 12}
    colors = {1: (0x1F, 0x4E, 0x79), 2: (0x2E, 0x75, 0xB6), 3: (0x33, 0x66, 0x99), 4: (0x40, 0x40, 0x40)}
    style_run(run, size=sizes.get(level, 12), bold=True, color=colors.get(level, (0x40, 0x40, 0x40)))


def add_quote_block(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    p_pr = p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), 'F2F2F2')
    p_pr.append(shd)
    add_runs_with_bold(p, text)
    for run in p.runs:
        style_run(run, size=10, color=(0x55, 0x55, 0x55))


def add_bullet(doc, text):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(2)
    add_runs_with_bold(p, text)
    for run in p.runs:
        style_run(run, size=11)


def add_normal(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    add_runs_with_bold(p, text)
    for run in p.runs:
        style_run(run, size=11)


def parse_table(lines, start_idx):
    rows = []
    i = start_idx
    while i < len(lines) and '|' in lines[i] and lines[i].strip():
        rows.append(lines[i])
        i += 1
    parsed = []
    for r in rows:
        cells = [c.strip() for c in r.strip().strip('|').split('|')]
        if all(re.match(r'^:?-+:?$', c) or c == '' for c in cells):
            continue
        parsed.append(cells)
    return parsed, i


def add_table(doc, rows):
    if not rows:
        return
    n_cols = max(len(r) for r in rows)
    table = doc.add_table(rows=len(rows), cols=n_cols)
    table.style = 'Light Grid Accent 1'
    for i, row in enumerate(rows):
        for j in range(n_cols):
            cell = table.cell(i, j)
            text = row[j] if j < len(row) else ''
            cell.text = ''
            p = cell.paragraphs[0]
            run = p.add_run(text)
            style_run(run, size=10, bold=(i == 0), color=(0xFF, 0xFF, 0xFF) if i == 0 else (0x20, 0x20, 0x20))
            if i == 0:
                set_cell_shading(cell, '2E75B6')
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def main():
    md_text = SRC.read_text(encoding='utf-8')
    lines = md_text.split('\n')

    doc = Document()
    style = doc.styles['Normal']
    style.font.name = '微软雅黑'
    style.font.size = Pt(11)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

    for section in doc.sections:
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(2.2)
        section.right_margin = Cm(2.2)

    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip():
            i += 1
            continue
        m = re.match(r'^(#{1,6})\s+(.*)$', line)
        if m:
            level = len(m.group(1))
            add_heading(doc, m.group(2).strip(), level)
            i += 1
            continue
        if line.strip() in ('---', '***', '___'):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(6)
            p_pr = p._p.get_or_add_pPr()
            p_borders = OxmlElement('w:pBdr')
            bottom = OxmlElement('w:bottom')
            bottom.set(qn('w:val'), 'single')
            bottom.set(qn('w:sz'), '6')
            bottom.set(qn('w:space'), '1')
            bottom.set(qn('w:color'), 'BFBFBF')
            p_borders.append(bottom)
            p_pr.append(p_borders)
            i += 1
            continue
        if line.startswith('> '):
            quote_lines = []
            while i < len(lines) and lines[i].startswith('> '):
                quote_lines.append(lines[i][2:])
                i += 1
            add_quote_block(doc, ' '.join(quote_lines))
            continue
        if '|' in line and i + 1 < len(lines) and '---' in lines[i + 1]:
            rows, end_idx = parse_table(lines, i)
            add_table(doc, rows)
            i = end_idx
            continue
        if line.startswith('- '):
            add_bullet(doc, line[2:])
            i += 1
            continue
        add_normal(doc, line)
        i += 1

    doc.save(str(DST))
    print(f"OK: {DST}")


if __name__ == '__main__':
    main()
