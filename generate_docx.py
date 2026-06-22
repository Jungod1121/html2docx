#!/usr/bin/env python3
"""
HTML → DOCX 课程报告生成器（可参数化复用版）
============================================
用法：
  1. 直接运行（使用底部 main() 中的默认配置）
     python3 generate_docx.py

  2. 作为模块导入
     from generate_docx import convert_html_to_docx
     convert_html_to_docx(
         html_path="report.html",
         output_path="report.docx",
         figures_dir="figures/",
         course_name="考试科目：飞行器控制原理",
         course_code="课程编号：U01M11213",
         report_title="飞行器控制原理",
         report_subtitle="课程大作业报告",
         description="...",
         student_info=[("姓　　名", "黄奕钧"), ...],
     )

格式规范: 黑体标题 + 宋体正文 + Word Heading 样式 + OMML 原生公式 + 双节页码
"""

import re, os, sys
from pathlib import Path
from bs4 import BeautifulSoup, NavigableString, Tag, Comment
from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from lxml import etree

# 自研 OMML 转换器（同目录）
sys.path.insert(0, str(Path(__file__).parent))
from mml2omml import latex_to_omml

# ============ 字体字号 ============
SZ_TITLE   = Pt(16)      # 三号
SZ_H1      = Pt(16)      # 三号
SZ_H2      = Pt(14)      # 四号
SZ_H3      = Pt(12)      # 小四
SZ_BODY    = Pt(12)      # 小四 — 正文
SZ_TABLE   = Pt(9)       # 小五 — 表格
SZ_CAPTION = Pt(9)       # 小五 — 图注
SZ_TOC     = Pt(12)      # 小四 — 目录条目

FONT_HEITI  = "黑体"
FONT_SONGTI = "宋体"
FONT_MONO   = "Courier New"

# ============ 全局统计 ============
_formula_ok = 0
_formula_fail = 0
_failed_list = []


# ============ 文本工具 ============

def _extract_math_spans(text):
    """拆分 LaTeX 数学块：\(...\) 行内 / \[...\] 块级。"""
    spans = []
    last = 0
    for m in re.finditer(r'(\\\((.+?)\\\))|(\\\[(.+?)\\])', text, re.DOTALL):
        s, e = m.span()
        if s > last:
            spans.append(('text', text[last:s]))
        if m.group(1):
            spans.append(('inline', m.group(2)))
        elif m.group(3):
            spans.append(('block', m.group(4)))
        last = e
    if last < len(text):
        spans.append(('text', text[last:]))
    return spans


def _clean_plain_text(text):
    """轻量清理纯文本中的 LaTeX 残留标记。"""
    t = text
    reps = [
        (r'\alpha', 'α'), (r'\beta', 'β'), (r'\gamma', 'γ'),
        (r'\delta', 'δ'), (r'\epsilon', 'ε'), (r'\eta', 'η'),
        (r'\theta', 'θ'), (r'\phi', 'φ'), (r'\psi', 'ψ'),
        (r'\omega', 'ω'), (r'\tau', 'τ'), (r'\sigma', 'σ'),
        (r'\Phi', 'Φ'), (r'\Theta', 'Θ'), (r'\Psi', 'Ψ'),
        (r'\Omega', 'Ω'), (r'\Delta', 'Δ'), (r'\Sigma', 'Σ'),
        (r'\times', '×'), (r'\cdot', '·'), (r'\pm', '±'),
        (r'\approx', '≈'), (r'\leq', '≤'), (r'\geq', '≥'),
        (r'\neq', '≠'), (r'\propto', '∝'),
        (r'\partial', '∂'), (r'\infty', '∞'),
        (r'\rightarrow', '→'), (r'\leftarrow', '←'),
        (r'\Rightarrow', '⇒'), (r'\angle', '∠'),
        (r'\circ', '°'), (r'\prime', '′'),
        (r'\sin', 'sin'), (r'\cos', 'cos'), (r'\tan', 'tan'),
        (r'\arctan', 'arctan'), (r'\arcsin', 'arcsin'),
        (r'\\,', ''), (r'\\;', ' '),
        (r'\{', ''), (r'\}', ''),
    ]
    for pat, rep in reps:
        t = t.replace(pat, rep)
    t = re.sub(r'\\[a-zA-Z]+', '', t)
    t = re.sub(r'\s+', ' ', t).strip()
    return t


# ============ OMML 公式插入 ============

def _try_insert_omml(para, latex_src, block=False):
    """LaTeX → OMML → 插入段落。失败时回退为纯文本。"""
    global _formula_ok, _formula_fail, _failed_list
    try:
        omml = latex_to_omml(latex_src, block=block)
        if omml is not None:
            para._element.append(omml)
            _formula_ok += 1
            return True
    except Exception:
        pass
    _formula_fail += 1
    _failed_list.append(latex_src[:80])
    clean = _clean_plain_text(latex_src)
    if clean:
        r = para.add_run(f'[{clean}]')
        r.font.size = Pt(10)
        r.font.name = FONT_MONO
    return False


# ============ 文档辅助 ============

def _set_run(r, font, size, bold=False, italic=False, color=None):
    r.font.name = font
    r._element.rPr.rFonts.set(qn('w:eastAsia'), font)
    r.font.size = size
    r.bold = bold
    r.italic = italic
    if color:
        r.font.color.rgb = RGBColor(*color)


def _sp(para, before=0, after=0, ls=1.5):
    pf = para.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = ls


def _indent(para, n=2):
    para.paragraph_format.first_line_indent = int(SZ_BODY.pt * n * 12700)


def mkp(doc, text="", font=FONT_SONGTI, size=SZ_BODY, bold=False,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY, b4=0, af=0, ls=1.5, indent=0):
    """快捷创建纯文本段落。"""
    p = doc.add_paragraph()
    if text:
        r = p.add_run(text)
        _set_run(r, font, size, bold=bold)
    else:
        p.clear()
    p.alignment = align
    _sp(p, b4, af, ls)
    if indent > 0:
        p.paragraph_format.first_line_indent = int(size.pt * indent * 12700)
    return p


# ============ 封面生成 ============

def _build_cover_page(doc, course_name, course_code, report_title, report_subtitle,
                      description, student_info, date_str):
    """生成标准课程报告封面（无边框表格对齐学生信息）。"""
    for _ in range(2):
        mkp(doc, "", align=WD_ALIGN_PARAGRAPH.CENTER, ls=1.5)

    mkp(doc, course_name, FONT_HEITI, Pt(14), bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER, b4=6, af=6)
    mkp(doc, course_code, FONT_HEITI, Pt(14), bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER, b4=0, af=0)

    for _ in range(3):
        mkp(doc, "", align=WD_ALIGN_PARAGRAPH.CENTER, ls=1.5)

    mkp(doc, report_title, FONT_HEITI, Pt(22), bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER, b4=12, af=6)
    mkp(doc, report_subtitle, FONT_HEITI, Pt(22), bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER, b4=6, af=24)
    if description:
        mkp(doc, description, FONT_SONGTI, Pt(12),
            align=WD_ALIGN_PARAGRAPH.CENTER, b4=0, af=0)

    for _ in range(3):
        mkp(doc, "", align=WD_ALIGN_PARAGRAPH.CENTER, ls=1.5)

    # 学生信息 — 无边框 2 列表格
    n_rows = len(student_info)
    tbl = doc.add_table(rows=n_rows, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for cell in tbl.columns[0].cells:
        cell.width = Cm(3.6)
    for cell in tbl.columns[1].cells:
        cell.width = Cm(5.0)

    for row in tbl.rows:
        for cell in row.cells:
            for cp in cell.paragraphs:
                _sp(cp, 3, 3, 2.5)
            tc_pr = cell._element.get_or_add_tcPr()
            tc_borders = parse_xml(f'<w:tcBorders {nsdecls("w")}>'
                '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
                '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
                '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
                '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
                '</w:tcBorders>')
            tc_pr.append(tc_borders)

    for i, (label, value) in enumerate(student_info):
        cell_l = tbl.cell(i, 0)
        cell_l.paragraphs[0].clear()
        _sp(cell_l.paragraphs[0], 3, 3, 2.5)
        cell_l.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rl = cell_l.paragraphs[0].add_run(label)
        _set_run(rl, FONT_HEITI, Pt(14), bold=True)

        cell_r = tbl.cell(i, 1)
        cell_r.paragraphs[0].clear()
        _sp(cell_r.paragraphs[0], 3, 3, 2.5)
        cell_r.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
        rr = cell_r.paragraphs[0].add_run("　" + value)
        _set_run(rr, FONT_SONGTI, Pt(14))


# ============ 标题样式配置 ============

def _configure_heading_styles(doc):
    """修改 Word 内置 Heading 1/2/3 样式为规范字体（黑色）。"""
    for lvl, (name, size) in [
        (1, (FONT_HEITI, SZ_H1)),
        (2, (FONT_HEITI, SZ_H2)),
        (3, (FONT_HEITI, SZ_H3)),
    ]:
        style = doc.styles[f'Heading {lvl}']
        style.font.name = name
        style._element.rPr.rFonts.set(qn('w:eastAsia'), name)
        style.font.size = size
        style.font.bold = True
        style.font.color.rgb = RGBColor(0, 0, 0)  # 强制黑色，覆盖 Word 默认蓝色主题
        style.paragraph_format.line_spacing = 1.5
        style.paragraph_format.space_before = Pt(24 if lvl == 1 else 16 if lvl == 2 else 10)
        style.paragraph_format.space_after = Pt(12 if lvl == 1 else 8 if lvl == 2 else 4)


def _fmt_heading(para, font, size, align, before, after):
    """微调 add_heading 后的段落属性。"""
    para.alignment = align
    _sp(para, before, after, 1.5)
    for r in para.runs:
        _set_run(r, font, size, bold=True)


# ============ 页码 ============

def _setup_page_numbers(doc):
    """目录节罗马数字，正文节阿拉伯数字。"""
    # 目录节
    s0 = doc.sections[-2]
    f0 = s0.footer
    f0.is_linked_to_previous = False
    fp = f0.paragraphs[0] if f0.paragraphs else f0.add_paragraph()
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for xml in [
        f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>',
        f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE \\* ROMAN </w:instrText>',
        f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>',
    ]:
        fp.add_run()._r.append(parse_xml(xml))

    # 正文节
    s1 = doc.sections[-1]
    f1 = s1.footer
    f1.is_linked_to_previous = False
    fp1 = f1.paragraphs[0] if f1.paragraphs else f1.add_paragraph()
    fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for xml in [
        f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>',
        f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>',
        f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>',
    ]:
        fp1.add_run()._r.append(parse_xml(xml))


# ============ HTML 元素处理器 ============

def _walk_html(para, el):
    """递归处理 HTML 元素，追加 text runs 或 OMML 公式。"""
    for child in el.children:
        if isinstance(child, Comment):
            continue
        if isinstance(child, NavigableString):
            t = str(child)
            if t.strip():
                _add_text_math(para, t)
            continue
        if not isinstance(child, Tag):
            continue
        tag = child.name
        if tag in ('b', 'strong'):
            _add_text_math(para, child.get_text(), bold=True)
        elif tag == 'code':
            r = para.add_run(child.get_text())
            _set_run(r, FONT_MONO, Pt(10))
        elif tag == 'br':
            para.add_run('\n')
        elif tag in ('span', 'a', 'em', 'i'):
            _add_text_math(para, child.get_text(), italic=(tag in ('em', 'i')))
        elif tag in ('sub', 'sup'):
            r = para.add_run(_clean_plain_text(child.get_text()))
            _set_run(r, FONT_SONGTI, Pt(8))
        else:
            _walk_html(para, child)


def _add_text_math(para, text, bold=False, italic=False):
    """添加含数学公式的文本。"""
    for typ, content in _extract_math_spans(text):
        if typ == 'text':
            c = _clean_plain_text(content)
            if c:
                r = para.add_run(c)
                _set_run(r, FONT_SONGTI, SZ_BODY, bold=bold, italic=italic)
        elif typ == 'inline':
            _try_insert_omml(para, content, block=False)
        elif typ == 'block':
            _try_insert_omml(para, content, block=True)


def _add_body_para(doc, p_el, indent=True):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _sp(p, 0, 0, 1.5)
    if indent:
        _indent(p, 2)
    _walk_html(p, p_el)
    return p


def _add_list(doc, list_el, ordered=False):
    lis = list_el.find_all('li', recursive=False) or list_el.find_all('li')
    for i, li in enumerate(lis, 1):
        prefix = f"{i}. " if ordered else "• "
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _sp(p, 0, 0, 1.5)
        p.paragraph_format.left_indent = Cm(0.8)
        r = p.add_run(prefix)
        _set_run(r, FONT_SONGTI, SZ_BODY)
        _add_text_math(p, li.get_text(strip=True))


def _add_table(doc, table_el):
    rows = table_el.find_all('tr')
    if not rows:
        return
    nc = max(len(row.find_all(['td', 'th'])) for row in rows)
    if nc == 0:
        return
    tbl = doc.add_table(rows=len(rows), cols=nc)
    tbl.style = 'Table Grid'
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    for i, row in enumerate(rows):
        cells = row.find_all(['td', 'th'])
        for j, cell in enumerate(cells):
            if j >= nc:
                break
            raw = cell.get_text(strip=True)
            c = tbl.cell(i, j)
            for cp in c.paragraphs:
                cp.clear()
            cp = c.paragraphs[0]
            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cp.paragraph_format.line_spacing = 1.2
            cp.paragraph_format.space_before = Pt(2)
            cp.paragraph_format.space_after = Pt(2)

            is_th = cell.name == 'th'
            for typ, content in _extract_math_spans(raw):
                if typ == 'text':
                    ct = _clean_plain_text(content)
                    if ct:
                        r = cp.add_run(ct)
                        _set_run(r, FONT_HEITI if is_th else FONT_SONGTI, SZ_TABLE, bold=is_th)
                else:
                    _try_insert_omml(cp, content, block=False)

            if is_th:
                shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="1E3A5F" w:val="clear"/>')
                c._element.get_or_add_tcPr().append(shd)
                for r in cp.runs:
                    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    sp = mkp(doc, "", ls=1.0)


def _add_img(doc, src, figures_dir, width=Inches(5.2)):
    filename = Path(src).name
    fp = figures_dir / filename
    if fp.exists():
        try:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _sp(p, 4, 0, 1.0)
            p.add_run().add_picture(str(fp), width=width)
        except Exception as e:
            print(f"  [WARN] img fail {filename}: {e}")
    else:
        print(f"  [WARN] img missing: {filename}")


def _add_figure_div(doc, fig_div, figures_dir):
    img = fig_div.find('img')
    cap = fig_div.find('div', class_='caption')
    if img:
        _add_img(doc, img.get('src', ''), figures_dir)
    if cap:
        mkp(doc, _clean_plain_text(cap.get_text(strip=True)), FONT_SONGTI, SZ_CAPTION,
            align=WD_ALIGN_PARAGRAPH.CENTER, b4=2, af=8, ls=1.2)


def _add_two_col(doc, div_el, figures_dir):
    for fig in div_el.find_all('div', class_='figure'):
        _add_figure_div(doc, fig, figures_dir)


def _add_note(doc, text, kind="note"):
    icon = "▸ " if kind == "info" else "⚠ "
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _sp(p, 4, 4, 1.3)
    p.paragraph_format.left_indent = Cm(0.6)
    r = p.add_run(icon)
    _set_run(r, FONT_SONGTI, Pt(10), bold=True)
    _add_text_math(p, text)


def _add_signal_flow(doc, text):
    p = mkp(doc, "", FONT_MONO, Pt(9), align=WD_ALIGN_PARAGRAPH.CENTER, b4=6, af=6, ls=1.5)
    p.paragraph_format.left_indent = Cm(0.3)
    p.paragraph_format.right_indent = Cm(0.3)
    _add_text_math(p, text)


def _add_math_block(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _sp(p, 10, 10, 1.5)
    for typ, content in _extract_math_spans(text):
        if typ in ('inline', 'block'):
            _try_insert_omml(p, content, block=True)
        else:
            ct = _clean_plain_text(content)
            if ct.strip():
                r = p.add_run(ct)
                _set_run(r, FONT_SONGTI, SZ_BODY)


# ============ 主转换函数 ============

def convert_html_to_docx(
    html_path,
    output_path,
    figures_dir,
    course_name="",
    course_code="",
    report_title="",
    report_subtitle="",
    description="",
    student_info=None,
    date_str="",
):
    """
    将 HTML 报告转换为标准 DOCX 文件。

    Parameters
    ----------
    html_path : str or Path     — 输入 HTML 文件路径
    output_path : str or Path   — 输出 DOCX 文件路径
    figures_dir : str or Path   — 图片目录（HTML 中 <img src="figures/xxx.png"> 的根目录）
    course_name : str           — 封面：考试科目
    course_code : str           — 封面：课程编号
    report_title : str          — 封面：报告主标题
    report_subtitle : str       — 封面：报告副标题
    description : str           — 封面：副标题下的描述行
    student_info : list[tuple]  — 封面：[(标签, 值), ...]
    date_str : str              — 封面：日期
    """
    global _formula_ok, _formula_fail

    html_path = Path(html_path)
    output_path = Path(output_path)
    figures_dir = Path(figures_dir)

    print(f"📖 读取 HTML: {html_path}")
    with open(html_path, 'r', encoding='utf-8') as f:
        soup = BeautifulSoup(f.read(), 'lxml')
    body = soup.find('body')
    if not body:
        print("❌ 未找到 <body>")
        return

    doc = Document()

    # 默认样式
    sty = doc.styles['Normal']
    sty.font.name = FONT_SONGTI
    sty._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_SONGTI)
    sty.font.size = SZ_BODY
    sty.paragraph_format.line_spacing = 1.5

    # A4 页面
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(2.54)
        sec.bottom_margin = Cm(2.54)
        sec.left_margin = Cm(3.18)
        sec.right_margin = Cm(3.18)

    _configure_heading_styles(doc)

    # 收集 body 子元素
    children = [c for c in body.children if isinstance(c, Tag)]

    for el in children:
        tag = el.name
        cls = el.get('class', [])

        # ==== div.cover ====
        if tag == 'div' and 'cover' in cls:
            _build_cover_page(doc, course_name, course_code, report_title,
                              report_subtitle, description,
                              student_info or [], date_str)
            doc.add_page_break()
            continue

        # ==== hr ====
        if tag == 'hr':
            mkp(doc, "", ls=1.0)
            continue

        # ==== div.toc ====
        if tag == 'div' and 'toc' in cls:
            mkp(doc, "目  录", FONT_HEITI, SZ_H1, bold=True,
                align=WD_ALIGN_PARAGRAPH.CENTER, b4=24, af=24)

            # Word TOC 域（打开后右键→更新域→更新整个目录）
            toc_p = doc.add_paragraph()
            toc_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            _sp(toc_p, 0, 12, 1.8)
            for run_xml in [
                f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>',
                f'<w:instrText {nsdecls("w")} xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText>',
                f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>',
            ]:
                r = toc_p.add_run()
                r._r.append(parse_xml(run_xml))
            rt = toc_p.add_run('（打开文档后，右键点击此处 → 更新域 → 更新整个目录）')
            _set_run(rt, FONT_SONGTI, Pt(9), italic=True)
            re = toc_p.add_run()
            re._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))

            # 静态目录条目（TOC 域覆盖前保底可见）
            ol = el.find('ol')
            if ol:
                for li in ol.find_all('li', recursive=False):
                    a = li.find('a')
                    t = a.get_text(strip=True) if a else li.get_text(strip=True)
                    mkp(doc, t, FONT_SONGTI, SZ_TOC, b4=3, af=3, ls=1.8)

            doc.add_section()
            for sec in doc.sections:
                sec.page_width = Cm(21.0)
                sec.page_height = Cm(29.7)
                sec.top_margin = Cm(2.54)
                sec.bottom_margin = Cm(2.54)
                sec.left_margin = Cm(3.18)
                sec.right_margin = Cm(3.18)
            _setup_page_numbers(doc)
            continue

        # ==== h2 → Heading 1 ====
        if tag == 'h2':
            p = doc.add_heading(el.get_text(strip=True), level=1)
            _fmt_heading(p, FONT_HEITI, SZ_H1, WD_ALIGN_PARAGRAPH.LEFT, 24, 12)
            continue

        # ==== h3 → Heading 2 ====
        if tag == 'h3':
            parent_cls = el.parent.get('class', []) if el.parent and hasattr(el.parent, 'get') else []
            if 'toc' in parent_cls:
                continue
            p = doc.add_heading(el.get_text(strip=True), level=2)
            _fmt_heading(p, FONT_HEITI, SZ_H2, WD_ALIGN_PARAGRAPH.LEFT, 16, 8)
            continue

        # ==== h4 → Heading 3 ====
        if tag == 'h4':
            p = doc.add_heading(el.get_text(strip=True), level=3)
            _fmt_heading(p, FONT_HEITI, SZ_H3, WD_ALIGN_PARAGRAPH.LEFT, 10, 4)
            continue

        # ==== p ====
        if tag == 'p':
            t = el.get_text(strip=True)
            if not t:
                continue
            parent_cls = el.parent.get('class', []) if el.parent and hasattr(el.parent, 'get') else []
            if 'cover' in parent_cls:
                continue
            _add_body_para(doc, el)
            continue

        # ==== ul ====
        if tag == 'ul':
            _add_list(doc, el, ordered=False)
            continue

        # ==== ol ====
        if tag == 'ol':
            parent_cls = el.parent.get('class', []) if el.parent and hasattr(el.parent, 'get') else []
            if 'toc' in parent_cls:
                continue
            _add_list(doc, el, ordered=True)
            continue

        # ==== table ====
        if tag == 'table':
            _add_table(doc, el)
            continue

        # ==== div containers ====
        if tag == 'div':
            if 'cover' in cls or 'toc' in cls:
                continue
            if 'note' in cls:
                _add_note(doc, el.get_text(strip=True), "note")
            elif 'info' in cls:
                _add_note(doc, el.get_text(strip=True), "info")
            elif 'signal-flow' in cls:
                _add_signal_flow(doc, el.get_text(strip=True))
            elif 'math-block' in cls:
                _add_math_block(doc, el.get_text(strip=True))
            elif 'two-col' in cls:
                _add_two_col(doc, el, figures_dir)
            elif 'figure' in cls:
                _add_figure_div(doc, el, figures_dir)
            continue

    # 保存
    print(f"💾 保存至: {output_path}")
    doc.save(str(output_path))
    print(f"✅ 完成 — {len(doc.paragraphs)}段 {len(doc.tables)}表 {len(doc.sections)}节")
    print(f"   公式: {_formula_ok} OMML 成功", end='')
    if _formula_fail > 0:
        print(f", {_formula_fail} 回退")
    else:
        print()


# ============ 直接运行 ============

if __name__ == "__main__":
    # 修改以下参数适配你的报告
    convert_html_to_docx(
        html_path="报告.html",
        output_path="报告.docx",
        figures_dir="figures",
        course_name="考试科目：飞行器控制原理",
        course_code="课程编号：U01M11213",
        report_title="飞行器控制原理",
        report_subtitle="课程大作业报告",
        description="电传飞控系统 · L1 导引律 · 四旋翼建模与控制 · PID 对比 · 轨迹跟踪",
        student_info=[
            ("姓　　名", "黄奕钧"),
            ("学　　号", "2023300034"),
            ("班　　级", "HC002302"),
            ("专　　业", "飞行器设计与工程"),
            ("日　　期", "2026 年 6 月"),
        ],
    )
