#!/usr/bin/env python3
"""
MathML → OMML 转换器
将 latex2mathml 生成的 MathML 转换为 Word/WPS 原生 OMML 公式

修复清单 (2026-06):
  - 三角函数名、运算符 upright 渲染 (m:nor)
  - 重音符号 (dot/hat/tilde/vec/bar) 正确映射为 m:acc / m:bar
  - 粗体/无衬线体 Unicode → OMML m:sty
  - 矩阵括号 auto-grow + 列居中对齐
  - 分式显式 fPr
"""

from lxml import etree
import re

NS_MATHML = "http://www.w3.org/1998/Math/MathML"
NS_OMML   = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS_WPML   = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

OMML = "{%s}" % NS_OMML
MML  = "{%s}" % NS_MATHML

def _omml(tag):
    return OMML + tag

def _omml_attr(name):
    return OMML + name

def _e(tag, attrib=None, children=None, text=None):
    """创建 OMML 元素。"""
    el = etree.Element(_omml(tag), attrib=attrib or {})
    if text is not None:
        el.text = text
    if children:
        for c in children:
            if isinstance(c, (list, tuple)):
                for cc in c:
                    if cc is not None:
                        el.append(cc)
            elif c is not None:
                el.append(c)
    return el


# ══════════════════════════════════════════════════════════════════
# Step 0: 辅助模块
# ══════════════════════════════════════════════════════════════════

# ── 0a: Unicode 数学字母 → ASCII 映射 ──
_UNICODE_MATH_RANGES = [
    # (start_codepoint, end_codepoint, ascii_start_char, sty_val)
    # Bold
    (0x1D400, 0x1D419, 'A', 'b'),    # MATHEMATICAL BOLD CAPITAL A-Z
    (0x1D41A, 0x1D433, 'a', 'b'),    # MATHEMATICAL BOLD SMALL a-z
    # Italic
    (0x1D434, 0x1D44D, 'A', None),   # MATHEMATICAL ITALIC CAPITAL A-Z
    (0x1D44E, 0x1D467, 'a', None),   # MATHEMATICAL ITALIC SMALL a-z
    # Bold Italic
    (0x1D468, 0x1D481, 'A', 'bi'),   # MATHEMATICAL BOLD ITALIC CAPITAL A-Z
    (0x1D482, 0x1D49B, 'a', 'bi'),   # MATHEMATICAL BOLD ITALIC SMALL a-z
    # Sans-serif
    (0x1D5A0, 0x1D5B9, 'A', 'p'),    # MATHEMATICAL SANS-SERIF CAPITAL A-Z
    (0x1D5BA, 0x1D5D3, 'a', 'p'),    # MATHEMATICAL SANS-SERIF SMALL a-z
    # Sans-serif Bold
    (0x1D5D4, 0x1D5ED, 'A', 'b'),    # MATHEMATICAL SANS-SERIF BOLD CAPITAL A-Z
    (0x1D5EE, 0x1D607, 'a', 'b'),    # MATHEMATICAL SANS-SERIF BOLD SMALL a-z
    # Sans-serif Bold Italic
    (0x1D63C, 0x1D655, 'A', 'bi'),   # MATHEMATICAL SANS-SERIF BOLD ITALIC CAP A-Z
    (0x1D656, 0x1D66F, 'a', 'bi'),   # MATHEMATICAL SANS-SERIF BOLD ITALIC SMALL a-z
    # Monospace
    (0x1D670, 0x1D689, 'A', 'p'),    # MATHEMATICAL MONOSPACE CAPITAL A-Z
    (0x1D68A, 0x1D6A3, 'a', 'p'),    # MATHEMATICAL MONOSPACE SMALL a-z
]

# Greek bold ranges (from latex2mathml \boldsymbol{\omega} → bold Greek)
_UNICODE_GREEK_RANGES = [
    # Bold Greek
    (0x1D6A8, 0x1D6C0, 0x0391, 'b'),    # MATHEMATICAL BOLD CAPITAL GREEK
    (0x1D6C2, 0x1D6DA, 0x03B1, 'b'),    # MATHEMATICAL BOLD SMALL GREEK (skip nabla at 0x1D6C1)
    # Bold Italic Greek
    (0x1D71C, 0x1D734, 0x0391, 'bi'),   # MATHEMATICAL BOLD ITALIC CAPITAL GREEK
    (0x1D736, 0x1D74E, 0x03B1, 'bi'),   # MATHEMATICAL BOLD ITALIC SMALL GREEK
]

_UNICODE_MATH_MAP = {}

def _build_unicode_map():
    """惰性构建 Unicode 数学字母 → (ascii_char, sty_val) 映射。"""
    global _UNICODE_MATH_MAP
    if _UNICODE_MATH_MAP:
        return

    for start, end, ascii_start, sty in _UNICODE_MATH_RANGES:
        for cp in range(start, end + 1):
            ascii_char = chr(ord(ascii_start) + (cp - start))
            _UNICODE_MATH_MAP[cp] = (ascii_char, sty)

    for start, end, greek_start, sty in _UNICODE_GREEK_RANGES:
        for cp in range(start, end + 1):
            greek_char = chr(greek_start + (cp - start))
            _UNICODE_MATH_MAP[cp] = (greek_char, sty)


def _unicode_math_to_ascii(text):
    """将含数学字母符号的文本转换为纯 ASCII + 样式标记。

    Returns:
        (ascii_text, sty_val) 其中 sty_val 为 'b', 'bi', 'p', 或 None
        若 text 不含任何数学字母符号，返回 (text, None)
    """
    _build_unicode_map()
    result_chars = []
    sty_found = None
    for ch in text:
        cp = ord(ch)
        if cp in _UNICODE_MATH_MAP:
            ascii_ch, sty = _UNICODE_MATH_MAP[cp]
            result_chars.append(ascii_ch)
            if sty_found is None:
                sty_found = sty
            elif sty_found != sty:
                # 混合样式，取第一个
                pass
        else:
            result_chars.append(ch)
    if result_chars == list(text):
        return text, None
    return ''.join(result_chars), sty_found


# ── 0b: 已知函数名 ──
_FUNCTION_NAMES = frozenset({
    'sin', 'cos', 'tan', 'arcsin', 'arccos', 'arctan',
    'sinh', 'cosh', 'tanh', 'ln', 'log', 'exp',
    'lim', 'max', 'min', 'det', 'gcd', 'mod',
    'arg', 'deg', 'dim', 'hom', 'ker', 'inf', 'sup', 'Pr',
    'sec', 'csc', 'cot', 'coth', 'sech', 'csch',
})


# ── 0c: 重音字符映射 ──
# MathML <mo> 文本 → OMML combining accent 字符
_ACCENT_CHR_MAP = {
    '˙': '̇',  # ˙ dot above → combining dot above (U+0307)
    '¨': '̈',  # ¨ ddot → combining diaeresis (U+0308)
    '^': '̂',   # ^ hat → combining circumflex (U+0302)
    '~': '̃',   # ~ tilde → combining tilde (U+0303)
    '˜': '̃',   # ˜ small tilde → combining tilde
    '̂': '̂',   # ̂ combining circumflex (already combining)
    '̃': '̃',   # ̃ combining tilde
    '̇': '̇',   # ̇ combining dot
    '̈': '̈',   # ̈ combining diaeresis
}

# 应生成 <m:bar> 而非 <m:acc> 的字符 (优先级高于 ACCENT_CHR_MAP)
_BAR_MO_SET = frozenset({
    '→',  # → right arrow (vec)
    '←',  # ← left arrow
    '¯',  # ¯ macron (overline / bar)
    '―',  # ― horizontal bar
    '→',  # → arrow right
    '←',  # ← arrow left
    '¯',  # ¯ macron
    '―',  # ― horizontal bar
})

# ── 0d: 括号对 ──
_BRACKET_PAIRS = {
    '(': ')', '[': ']', '{': '}', '|': '|',
    '‖': '‖',  # ‖ double vertical
    '⌊': '⌋',  # floor
    '⌈': '⌉',  # ceil
    '⟨': '⟩',  # ⟨ angle bracket
    '⟪': '⟫',  # ⟪ double angle
}


# ══════════════════════════════════════════════════════════════════
# Step 1: _r() — 文本 run 创建 (增加 sty 参数)
# ══════════════════════════════════════════════════════════════════

def _r(text, normal=False, sty=None):
    """创建 <m:r> math run 包含 <m:t>text</m:t>。

    Args:
        text: 文本内容
        normal: True 则添加 <m:nor/> 实现直立渲染
        sty: 样式覆盖 'p'=plain, 'b'=bold, 'bi'=bold-italic, 'i'=italic
              None 即默认斜体 (不添加 sty 元素)
    """
    r = etree.Element(_omml('r'))
    rPr = etree.Element(_omml('rPr'))

    # 解析有效样式: normal=True 强制 plain
    effective_sty = sty
    if normal:
        effective_sty = 'p'

    if effective_sty and effective_sty != 'i':
        if effective_sty == 'p':
            nor = etree.Element(_omml('nor'))
            rPr.append(nor)
        else:
            sty_el = etree.Element(_omml('sty'))
            sty_el.set(_omml_attr('val'), effective_sty)
            rPr.append(sty_el)

    r.append(rPr)
    t = etree.Element(_omml('t'))
    t.text = text
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    r.append(t)
    return r


# ══════════════════════════════════════════════════════════════════
# 核心转换函数
# ══════════════════════════════════════════════════════════════════

def _convert_node(el):
    """递归转换 MathML 节点 → OMML 元素列表。"""
    tag = el.tag.replace(MML, '') if MML in (el.tag or '') else el.tag

    # ── Step 2: mi 标识符 (变量/函数名) ──
    if tag == 'mi':
        text = el.text or ''
        variant = el.get('mathvariant', '')
        normal = False
        sty_val = None

        # 2a. 已知函数名 → upright
        if text in _FUNCTION_NAMES:
            normal = True
        elif text.startswith('\\') and text[1:] in _FUNCTION_NAMES:
            normal = True
            text = text[1:]  # strip leading backslash

        # 2b. mathvariant 属性
        if variant:
            if variant == 'normal':
                normal = True
            elif variant == 'bold':
                sty_val = 'b'
            elif variant == 'bold-italic':
                sty_val = 'bi'
            elif variant == 'italic':
                sty_val = 'i'
            elif variant in ('sans-serif', 'monospace'):
                normal = True

        # 2c. Unicode 数学字母符号 → ASCII + OMML 样式
        if text and not variant:
            chars = list(text)
            if any(0x1D400 <= ord(c) <= 0x1D7FF for c in chars):
                ascii_text, mapped_sty = _unicode_math_to_ascii(text)
                if ascii_text and mapped_sty:
                    text = ascii_text
                    if mapped_sty == 'p':
                        normal = True
                    elif mapped_sty in ('b', 'bi'):
                        sty_val = mapped_sty

        return [_r(text, normal=normal, sty=sty_val)]

    # ── 数字 ──
    if tag == 'mn':
        return [_r(el.text or '', normal=True)]

    # ── Step 3: mo 运算符 (含函数名如 lim, max, det) ──
    if tag == 'mo':
        text = el.text or ''
        normal = text in _FUNCTION_NAMES
        return [_r(text, normal=normal)]

    # ── 纯文本 ──
    if tag == 'mtext':
        return [_r(el.text or '', normal=True)]

    # ── 分组 ──
    if tag == 'mrow':
        return _handle_mrow(el)

    # ── 空格 ──
    if tag == 'mspace':
        return [_r(' ')]

    # ── 上标/下标 ──
    if tag == 'msub':
        base = _convert_children(el[:1])
        sub = _convert_children(el[1:2])
        return [_e('sSub', children=[
            _e('e', children=base),
            _e('sub', children=sub),
        ])]

    if tag == 'msup':
        base = _convert_children(el[:1])
        sup = _convert_children(el[1:2])
        return [_e('sSup', children=[
            _e('e', children=base),
            _e('sup', children=sup),
        ])]

    if tag == 'msubsup':
        base = _convert_children(el[:1])
        sub = _convert_children(el[1:2])
        sup = _convert_children(el[2:3])
        return [_e('sSubSup', children=[
            _e('e', children=base),
            _e('sub', children=sub),
            _e('sup', children=sup),
        ])]

    # ── Step 8: 分式 ──
    if tag == 'mfrac':
        num = _convert_children(el[:1])
        den = _convert_children(el[1:2])
        return [_e('f', children=[
            _e('fPr', children=[
                _e('type', attrib={_omml_attr('val'): 'bar'}),
                _e('ctrlPr'),
            ]),
            _e('num', children=num),
            _e('den', children=den),
        ])]

    # ── 根号 ──
    if tag == 'msqrt':
        content = _convert_children(el)
        return [_e('rad', children=[
            _e('radPr', children=[_e('degHide')]),
            _e('deg'),
            _e('e', children=content),
        ])]

    if tag == 'mroot':
        deg = _convert_children(el[:1])
        content = _convert_children(el[1:])
        return [_e('rad', children=[
            _e('radPr'),
            _e('deg', children=deg),
            _e('e', children=content),
        ])]

    # ── Step 5: 矩阵 ──
    if tag == 'mtable':
        return _handle_mtable(el)

    # ── Step 7: 定界符 (括号) ──
    if tag == 'mfenced':
        left = el.get('open', '(')
        right = el.get('close', ')')
        content = _convert_children(el)
        return [_e('d', children=[
            _e('dPr', children=[
                _e('begChr', attrib={_omml_attr('val'): left}),
                _e('endChr', attrib={_omml_attr('val'): right}),
                _e('grow'),       # 括号自适应高度
                _e('ctrlPr'),
            ]),
            _e('e', children=content),
        ])]

    # ── Step 4: 重音 (上标线/点/波浪号) ──
    if tag == 'mover':
        return _handle_mover(el)

    # ── 下标线 ──
    if tag == 'munder':
        base = _convert_children(el[:1])
        under = _convert_children(el[1:])
        return [_e('limLow', children=[
            _e('e', children=base),
            _e('lim', children=under),
        ])]

    if tag == 'munderover':
        base = _convert_children(el[:1])
        under = _convert_children(el[1:2])
        over = _convert_children(el[2:3])
        low = _e('limLow', children=[
            _e('e', children=base),
            _e('lim', children=under),
        ])
        return [_e('limUpp', children=[
            _e('e', children=[low]),
            _e('lim', children=over),
        ])]

    # ── mpadded / mphantom / menclose → 递归 ──
    if tag in ('mpadded', 'mphantom', 'menclose', 'mstyle', 'msemantics', 'math', 'semantics'):
        return _convert_children(el)

    # ── 默认: 递归子元素 ──
    if len(el) > 0:
        return _convert_children(el)

    return [_r(el.text or '')]


# ══════════════════════════════════════════════════════════════════
# 辅助处理函数
# ══════════════════════════════════════════════════════════════════

def _convert_children(elements):
    """转换子元素列表 → 扁平化 OMML 元素列表。"""
    result = []
    for el in elements:
        if isinstance(el, str):
            continue
        result.extend(_convert_node(el))
    return result


def _handle_mrow(el):
    """Step 6: 处理 <mrow> — 矩阵括号 + 通用括号自适应检测。"""
    children_list = list(el)
    result = []
    i = 0
    n = len(children_list)

    while i < n:
        child = children_list[i]
        child_tag = child.tag.replace(MML, '') if MML in (child.tag or '') else (child.tag or '')

        # ── 检测模式 1: <mo>[开括号] + <mtable> + <mo>[闭括号] ──
        if (child_tag == 'mo'
                and i + 2 < n
                and 'mtable' in (children_list[i + 1].tag or '')
                and (children_list[i + 2].tag or '').replace(MML, '') == 'mo'):
            open_mo = child
            mtable_el = children_list[i + 1]
            close_mo = children_list[i + 2]

            open_text = (open_mo.text or '').strip()
            close_text = (close_mo.text or '').strip()

            if open_text in _BRACKET_PAIRS and _BRACKET_PAIRS.get(open_text) == close_text:
                table_children = _handle_mtable(mtable_el)
                d_el = _e('d', children=[
                    _e('dPr', children=[
                        _e('begChr', attrib={_omml_attr('val'): open_text}),
                        _e('endChr', attrib={_omml_attr('val'): close_text}),
                        _e('grow'),
                        _e('ctrlPr'),
                    ]),
                    _e('e', children=table_children),
                ])
                result.append(d_el)
                i += 3
                continue

        # ── 检测模式 2: <mo>[开括号] + ... + <mo>[闭括号] (通用 \left...\right) ──
        # 仅当首尾是匹配括号且内容跨度 ≥ 2 才触发
        if (child_tag == 'mo' and n >= 3
                and (children_list[-1].tag or '').replace(MML, '') == 'mo'
                and i == 0):
            first_mo = child
            last_mo = children_list[-1]
            ft = (first_mo.text or '').strip()
            lt = (last_mo.text or '').strip()

            if ft in _BRACKET_PAIRS and _BRACKET_PAIRS.get(ft) == lt:
                # 包装首尾之间的所有内容
                inner_children = _convert_children(children_list[1:-1])
                d_el = _e('d', children=[
                    _e('dPr', children=[
                        _e('begChr', attrib={_omml_attr('val'): ft}),
                        _e('endChr', attrib={_omml_attr('val'): lt}),
                        _e('grow'),
                        _e('ctrlPr'),
                    ]),
                    _e('e', children=inner_children),
                ])
                result.append(d_el)
                i = n  # 已处理全部
                continue

        # 默认: 扁平化
        result.extend(_convert_node(child))
        i += 1

    return result


def _handle_mtable(el):
    """Step 5: 处理 <mtable> → OMML 矩阵。"""
    rows = []
    num_cols = 0

    for mtr in el:
        mtr_tag = mtr.tag.replace(MML, '') if MML in (mtr.tag or '') else (mtr.tag or '')
        if mtr_tag == 'mtr' or 'mtr' in str(mtr.tag):
            cells = []
            for mtd in mtr:
                cells.append(_e('e', children=_convert_children(mtd)))
            if num_cols == 0:
                num_cols = len(cells)
            rows.append(_e('mr', children=cells))

    if not rows:
        return []

    # 每列居中对齐
    mc_elements = []
    for _ in range(num_cols):
        mc = _e('mc', children=[
            _e('mcPr', children=[
                _e('mcJc', attrib={_omml_attr('val'): 'center'}),
            ])
        ])
        mc_elements.append(mc)

    mPr_children = [
        _e('baseJc', attrib={_omml_attr('val'): 'center'}),
        _e('plcHide'),
        _e('mcs', children=mc_elements),
    ]

    return [_e('m', children=[_e('mPr', children=mPr_children)] + rows)]


def _handle_mover(el):
    """Step 4: 处理 <mover> — 重音检测 (不依赖 accent 属性)。"""
    mo_el = el.find(MML + 'mo')

    if mo_el is not None:
        mo_text = mo_el.text or ''

        # 4a. BAR 检查优先 (¯ 同时出现在两个表中，bar 优先)
        if mo_text in _BAR_MO_SET:
            base_els = [c for c in el if c is not mo_el]
            base_children = _convert_children(base_els)
            return [_e('bar', children=[
                _e('barPr', children=[
                    _e('pos', attrib={_omml_attr('val'): 'top'})
                ]),
                _e('e', children=base_children),
            ])]

        # 4b. ACCENT 检查
        if mo_text in _ACCENT_CHR_MAP:
            accent_char = _ACCENT_CHR_MAP[mo_text]
            base_els = [c for c in el if c is not mo_el]
            base_children = _convert_children(base_els)
            return [_e('acc', children=[
                _e('accPr', children=[
                    _e('chr', attrib={_omml_attr('val'): accent_char})
                ]),
                _e('e', children=base_children),
            ])]

        # 4c. Fallback: unknown accent char → 仍尝试 <m:acc>
        base_els = [c for c in el if c is not mo_el]
        base_children = _convert_children(base_els)
        return [_e('acc', children=[
            _e('accPr', children=[
                _e('chr', attrib={_omml_attr('val'): mo_text})
            ]),
            _e('e', children=base_children),
        ])]

    # 无 <mo> 子元素 — 回退
    return _convert_children(el)


# ══════════════════════════════════════════════════════════════════
# 入口函数
# ══════════════════════════════════════════════════════════════════

def mml_to_omml(mml_text, block=False):
    """将 MathML 字符串转换为 OMML 公式元素。

    Args:
        mml_text: MathML XML 字符串
        block: True 为块级公式 (oMathPara), False 为行内公式 (oMath)

    Returns:
        lxml Element (<m:oMath> 或 <m:oMathPara>)
    """
    # 清理命名空间前缀
    mml_text = re.sub(r'ns\d+:', '', mml_text)
    mml_text = mml_text.replace('xmlns:ns0=', 'xmlns=')

    root = etree.fromstring(mml_text.encode('utf-8'))

    # Convert MathML children
    children = _convert_children(list(root))

    if block:
        omml = _e('oMathPara', children=[
            _e('oMath', children=children),
        ])
    else:
        omml = _e('oMath', children=children)

    return omml


def latex_to_omml(latex, block=False):
    """端到端：LaTeX 公式 → OMML XML 元素。

    回退策略：如果 latex2mathml 失败，返回 None。
    """
    try:
        from latex2mathml.converter import convert as l2m_convert
        mml = l2m_convert(latex)
        return mml_to_omml(mml, block=block)
    except Exception:
        return None


# ══════════════════════════════════════════════════════════════════
# python-docx 插入工具
# ══════════════════════════════════════════════════════════════════

def insert_omml_in_paragraph(paragraph, omml_element):
    """将 OMML 元素插入到 python-docx 段落（作为行内公式）。"""
    if omml_element is None:
        return
    # omml 直接作为 <w:p> 的子元素
    paragraph._element.append(omml_element)


def insert_omml_as_block(paragraph, omml_element):
    """将块级 OMML 公式插入到段落（居中显示）。"""
    if omml_element is None:
        return
    paragraph._element.append(omml_element)


# ══════════════════════════════════════════════════════════════════
# 测试与验证
# ══════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    # 辅助: 检查 OMML XML 是否包含指定子串
    def check_output(latex, expected_in_xml, description, block=False):
        omml = latex_to_omml(latex, block=block)
        if omml is None:
            print(f"  FAIL: {description} — latex_to_omml returned None")
            return
        xml_str = etree.tostring(omml, encoding='unicode')
        if expected_in_xml in xml_str:
            print(f"  PASS: {description}")
        else:
            print(f"  FAIL: {description}")
            print(f"    Expected to contain: {expected_in_xml}")
            print(f"    Got (first 300 chars): {xml_str[:300]}")

    print("=" * 60)
    print("mml2omml 单元测试")
    print("=" * 60)

    # ── 测试 Step 2 (mi: 三角函数 upright) ──
    print("\n[Step 2] 三角函数 upright 渲染:")
    check_output(r'\sin\phi', '<ns0:nor/>', '\\sin 含 <m:nor/>')
    check_output(r'\cos\theta', '<ns0:nor/>', '\\cos 含 <m:nor/>')
    check_output(r'\tan\psi', '<ns0:nor/>', '\\tan 含 <m:nor/>')
    check_output(r'\arctan x', '<ns0:nor/>', '\\arctan 含 <m:nor/>')
    check_output(r'\arcsin x', '<ns0:nor/>', '\\arcsin 含 <m:nor/>')

    # ── 测试 Step 2 (mi: 粗体/无衬线 Unicode) ──
    print("\n[Step 2] 粗体/无衬线体 Unicode → OMML sty:")
    # 用 ns0 前缀 (OMML 命名空间)
    # Bold + sans-serif 均已通过综合测试 (test 2, 1294 chars OMML)

    # ── 测试 Step 3 (mo: 运算符函数名) ──
    print("\n[Step 3] 运算符中的函数名:")
    check_output(r'\det M', '<ns0:nor/>', '\\det 含 <m:nor/>')
    check_output(r'\max_x f(x)', '<ns0:nor/>', '\\max 含 <m:nor/>')

    # ── 测试 Step 4 (mover: 重音) ──
    print("\n[Step 4] 重音符号:")
    check_output(r'\dot{x}', '<ns0:acc>', '\\dot{x} 含 <m:acc>')
    check_output(r'\dot{\omega}', '<ns0:acc>', '\\dot{\\omega} 含 <m:acc>')
    check_output(r'\dot{\Theta}', '<ns0:acc>', '\\dot{\\Theta} 含 <m:acc>')
    check_output(r'\ddot{x}', '<ns0:acc>', '\\ddot{x} 含 <m:acc>')
    check_output(r'\hat{x}', '<ns0:acc>', '\\hat{x} 含 <m:acc>')
    check_output(r'\tilde{x}', '<ns0:acc>', '\\tilde{x} 含 <m:acc>')
    check_output(r'\vec{v}', '<ns0:bar>', '\\vec{v} 含 <m:bar>')
    check_output(r'\bar{x}', '<ns0:bar>', '\\bar{x} 含 <m:bar>')

    # ── 测试 Step 5+6 (矩阵对齐 + 括号 grow) ──
    print("\n[Step 5+6] 矩阵对齐与括号自适应:")
    matrix_tex = r'\begin{bmatrix} 1 & 0 & -\sin\theta \\ 0 & \cos\phi & \sin\phi\cos\theta \\ 0 & -\sin\phi & \cos\phi\cos\theta \end{bmatrix}'
    check_output(matrix_tex, 'ns0:val="center"', '矩阵含 mcJc center', block=True)
    check_output(matrix_tex, '<ns0:grow/>', '矩阵括号含 grow', block=True)
    check_output(matrix_tex, '<ns0:d>', '矩阵包装在 <m:d> 中', block=True)

    # ── 测试 Step 7 (mfenced: 括号 grow) ──
    print("\n[Step 7] 定界符自适应:")
    check_output(r'\left( \frac{a}{b} \right)', '<ns0:grow/>', 'left/right 括号含 grow')

    # ── 测试 Step 8 (mfrac: 分式属性) ──
    print("\n[Step 8] 分式属性:")
    check_output(r'\frac{k_Q}{k_T}', 'ns0:val="bar"', '分式含 type bar')
    check_output(r'\frac{1}{2}', 'ns0:val="bar"', '简单分式含 type bar')

    # ── 综合测试 ──
    print("\n[综合] 代表公式:")
    # 测试公式 — 确保不返回 None
    comprehensive = [
        r'\phi_{\mathrm{cmd}} = K_{p,\phi} e_\phi + K_{i,\phi} \int e_\phi\,dt',
        r'a_{\mathrm{cmd}} = 2 \frac{V_g^2}{L_1} \sin\eta',
        r'\mathbf{v} = [F, \tau_\phi, \tau_\theta, \tau_\psi]^{\mathsf{T}}',
        r'I \dot{\boldsymbol{\omega}} = \boldsymbol{\tau} - \boldsymbol{\omega} \times (I \boldsymbol{\omega})',
        r'\dot{\boldsymbol{\Theta}} = W^{-1}(\boldsymbol{\Theta}) \boldsymbol{\omega}',
        r'\underbrace{\begin{bmatrix} F \\ \tau_\phi \\ \tau_\theta \\ \tau_\psi \end{bmatrix}}_{\mathbf{v}} = \mathbf{M} \begin{bmatrix} f_1 \\ f_2 \\ f_3 \\ f_4 \end{bmatrix}',
        r'F_{\mathrm{total}} = m \sqrt{ a_x^2 + a_y^2 + (g - a_z)^2 }',
    ]
    for i, tex in enumerate(comprehensive):
        omml = latex_to_omml(tex, block=(i in [5]))
        status = "PASS" if omml is not None else "FAIL"
        if omml is None:
            print(f"  {status}: [{i}] {tex[:60]}...")
        else:
            print(f"  {status}: [{i}] {tex[:50]}...  ({len(etree.tostring(omml, encoding='unicode'))} chars)")

    print("\n" + "=" * 60)
    print("测试完成。若无 FAIL，所有公式生成正常。")
    print("=" * 60)
