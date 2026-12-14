"""把 LaTeX 数学公式转换成 Word 原生 OMML（m:oMath / m:oMathPara）。

纯 Python 实现，除 python-docx 已依赖的 lxml 外不引入额外依赖。
支持常见的学术报告与课程论文公式语法：
  - 上下标、撇号（s' / f''）、分式（\\frac / \\dfrac / \\tfrac / \\binom）、根式（\\sqrt[n]{x}）
  - 希腊字母、数学运算符、黑板粗体（\\mathbb）、花体（\\mathcal）
  - 大型运算符（\\sum / \\prod / \\int / \\bigcup 等）与极限风格算子（\\lim / \\max / \\min / \\arg\\max 等）
  - 自适应括号（\\left...\\right）、重音与上下划线（\\hat / \\bar / \\vec / \\overline / \\underbrace 等）
  - 文本与字体样式（\\text / \\mathrm / \\mathbf / \\boldsymbol / \\bm / \\operatorname）
  - 环境（cases / pmatrix / bmatrix / Bmatrix / vmatrix / Vmatrix / matrix / aligned / align / gathered）
  - 独立公式编号（\\tag{1} 或行尾 (1)）
"""
from __future__ import annotations

import re
from lxml import etree

M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
XML_NS = 'http://www.w3.org/XML/1998/namespace'
NSMAP = {'m': M_NS, 'w': W_NS}


def _m(tag):
    return f'{{{M_NS}}}{tag}'


def _w(tag):
    return f'{{{W_NS}}}{tag}'


# --------------------------------------------------------------------------
# LaTeX 符号表
# --------------------------------------------------------------------------

GREEK = {
    'alpha': 'α', 'beta': 'β', 'gamma': 'γ', 'delta': 'δ',
    'epsilon': 'ϵ', 'varepsilon': 'ε', 'zeta': 'ζ', 'eta': 'η',
    'theta': 'θ', 'vartheta': 'ϑ', 'iota': 'ι', 'kappa': 'κ',
    'lambda': 'λ', 'mu': 'μ', 'nu': 'ν', 'xi': 'ξ',
    'pi': 'π', 'varpi': 'ϖ', 'rho': 'ρ', 'varrho': 'ϱ',
    'sigma': 'σ', 'varsigma': 'ς', 'tau': 'τ', 'upsilon': 'υ',
    'phi': 'ϕ', 'varphi': 'φ', 'chi': 'χ', 'psi': 'ψ', 'omega': 'ω',
    'Gamma': 'Γ', 'Delta': 'Δ', 'Theta': 'Θ', 'Lambda': 'Λ',
    'Xi': 'Ξ', 'Pi': 'Π', 'Sigma': 'Σ', 'Upsilon': 'Υ',
    'Phi': 'Φ', 'Psi': 'Ψ', 'Omega': 'Ω',
}

SYMBOLS = {
    # 关系与运算
    'times': '×', 'cdot': '·', 'div': '÷', 'pm': '±', 'mp': '∓',
    'ast': '∗', 'star': '⋆', 'circ': '∘', 'bullet': '∙', 'odot': '⊙',
    'oplus': '⊕', 'ominus': '⊖', 'otimes': '⊗', 'oslash': '⊘',
    'leq': '≤', 'le': '≤', 'geq': '≥', 'ge': '≥', 'neq': '≠', 'ne': '≠',
    'approx': '≈', 'equiv': '≡', 'sim': '∼', 'simeq': '≃', 'cong': '≅',
    'propto': '∝', 'll': '≪', 'gg': '≫', 'prec': '≺', 'succ': '≻',
    'preceq': '⪯', 'succeq': '⪰', 'triangleq': '≜', 'doteq': '≐',
    'in': '∈', 'notin': '∉', 'ni': '∋', 'subset': '⊂', 'supset': '⊃',
    'subseteq': '⊆', 'supseteq': '⊇', 'subsetneq': '⊊', 'supsetneq': '⊋',
    'cup': '∪', 'cap': '∩', 'setminus': '∖', 'emptyset': '∅', 'varnothing': '∅',
    'land': '∧', 'wedge': '∧', 'lor': '∨', 'vee': '∨', 'neg': '¬', 'lnot': '¬',
    'forall': '∀', 'exists': '∃', 'nexists': '∄', 'therefore': '∴', 'because': '∵',
    'perp': '⊥', 'parallel': '∥', 'angle': '∠', 'triangle': '△',
    'mid': '∣', 'nmid': '∤', 'vdash': '⊢', 'models': '⊨',
    # 箭头
    'to': '→', 'rightarrow': '→', 'leftarrow': '←', 'gets': '←',
    'leftrightarrow': '↔', 'Rightarrow': '⇒', 'Leftarrow': '⇐',
    'Leftrightarrow': '⇔', 'iff': '⇔', 'implies': '⇒', 'impliedby': '⇐',
    'mapsto': '↦', 'longrightarrow': '⟶', 'longleftarrow': '⟵',
    'longleftrightarrow': '⟷', 'Longrightarrow': '⟹', 'Longleftarrow': '⟸',
    'Longleftrightarrow': '⟺', 'uparrow': '↑', 'downarrow': '↓',
    'updownarrow': '↕', 'nearrow': '↗', 'searrow': '↘', 'swarrow': '↙', 'nwarrow': '↖',
    # 微积分与特殊符号
    'infty': '∞', 'partial': '∂', 'nabla': '∇', 'ell': 'ℓ', 'hbar': 'ℏ',
    'Re': 'ℜ', 'Im': 'ℑ', 'aleph': 'ℵ', 'wp': '℘', 'top': '⊤', 'bot': '⊥',
    'dagger': '†', 'ddagger': '‡', 'prime': '′', 'degree': '°',
    'cdots': '⋯', 'ldots': '…', 'dots': '…', 'vdots': '⋮', 'ddots': '⋱',
    'colon': ':', 'vert': '|', 'Vert': '‖', 'backslash': '\\',
    'langle': '⟨', 'rangle': '⟩', 'lfloor': '⌊', 'rfloor': '⌋',
    'lceil': '⌈', 'rceil': '⌉', 'lbrace': '{', 'rbrace': '}',
    'checkmark': '✓',
    # 转义字符与间距
    '{': '{', '}': '}', '|': '‖', '%': '%', '_': '_', '&': '&', '$': '$', '#': '#',
    ',': '\u2009', ';': '\u2005', ':': '\u2005', ' ': ' ', '!': '',
    'quad': '\u2001', 'qquad': '\u2001\u2001', 'enspace': '\u2002', 'thinspace': '\u2009',
}

# 大型运算符 -> (Unicode 符号, 默认上下限位置)
NARY_OPS = {
    'sum': ('∑', 'undOvr'),
    'prod': ('∏', 'undOvr'),
    'coprod': ('∐', 'undOvr'),
    'int': ('∫', 'subSup'),
    'iint': ('∬', 'subSup'),
    'iiint': ('∭', 'subSup'),
    'oint': ('∮', 'subSup'),
    'bigcup': ('⋃', 'undOvr'),
    'bigcap': ('⋂', 'undOvr'),
    'bigoplus': ('⨁', 'undOvr'),
    'bigotimes': ('⨂', 'undOvr'),
    'bigvee': ('⋁', 'undOvr'),
    'bigwedge': ('⋀', 'undOvr'),
    'bigsqcup': ('⨆', 'undOvr'),
    'biguplus': ('⨄', 'undOvr'),
}

# 直立函数名
UPRIGHT_FUNCS = {
    'sin', 'cos', 'tan', 'cot', 'sec', 'csc',
    'arcsin', 'arccos', 'arctan', 'sinh', 'cosh', 'tanh', 'coth',
    'log', 'ln', 'lg', 'exp', 'det', 'dim', 'gcd', 'lcm', 'hom', 'ker',
    'deg', 'mod', 'bmod', 'Pr', 'arg', 'diag', 'rank', 'tr', 'trace',
    'var', 'Var', 'Cov', 'cov', 'corr', 'Corr', 'sign', 'sgn', 'clip', 'softmax',
}

# 下标放正下方的极限风格算子（显示模式下用 limLow）
LIMIT_FUNCS = {
    'lim': 'lim', 'limsup': 'lim sup', 'liminf': 'lim inf',
    'max': 'max', 'min': 'min', 'sup': 'sup', 'inf': 'inf',
    'argmax': 'arg max', 'argmin': 'arg min',
    'arg max': 'arg max', 'arg min': 'arg min',
}

# 重音符 -> Unicode 组合重音字符
ACCENTS = {
    'hat': '\u0302', 'widehat': '\u0302',
    'tilde': '\u0303', 'widetilde': '\u0303',
    'bar': '\u0304',
    'vec': '\u20D7',
    'dot': '\u0307', 'ddot': '\u0308',
    'acute': '\u0301', 'grave': '\u0300',
    'check': '\u030C', 'breve': '\u0306',
}

# 黑板粗体（\mathbb）
BLACKBOARD = {
    'A': '𝔸', 'B': '𝔹', 'C': 'ℂ', 'D': '𝔻', 'E': '𝔼', 'F': '𝔽', 'G': '𝔾',
    'H': 'ℍ', 'I': '𝕀', 'J': '𝕁', 'K': '𝕂', 'L': '𝕃', 'M': '𝕄', 'N': 'ℕ',
    'O': '𝕆', 'P': 'ℙ', 'Q': 'ℚ', 'R': 'ℝ', 'S': '𝕊', 'T': '𝕋', 'U': '𝕌',
    'V': '𝕍', 'W': '𝕎', 'X': '𝕏', 'Y': '𝕐', 'Z': 'ℤ',
    '0': '𝟘', '1': '𝟙', '2': '𝟚',
}

# 花体（\mathcal）
CALLIGRAPHIC = {
    'A': '𝒜', 'B': 'ℬ', 'C': '𝒞', 'D': '𝒟', 'E': 'ℰ', 'F': 'ℱ', 'G': '𝒢',
    'H': 'ℋ', 'I': 'ℐ', 'J': '𝒥', 'K': '𝒦', 'L': 'ℒ', 'M': 'ℳ', 'N': '𝒩',
    'O': '𝒪', 'P': '𝒫', 'Q': '𝒬', 'R': 'ℛ', 'S': '𝒮', 'T': '𝒯', 'U': '𝒰',
    'V': '𝒱', 'W': '𝒲', 'X': '𝒳', 'Y': '𝒴', 'Z': '𝒵',
}

# 忽略的排版提示命令（无参数）
IGNORED_NOARG = {
    'displaystyle', 'textstyle', 'scriptstyle', 'scriptscriptstyle',
    'limits', 'nolimits', 'notag', 'nonumber',
    'big', 'Big', 'bigg', 'Bigg',
    'bigl', 'Bigl', 'biggl', 'Biggl',
    'bigr', 'Bigr', 'biggr', 'Biggr',
    'bigm', 'Bigm', 'biggm', 'Biggm',
    'mathopen', 'mathclose', 'mathrel', 'mathbin', 'mathord', 'mathinner',
}

# 矩阵环境对应的括号
MATRIX_DELIMS = {
    'pmatrix': ('(', ')'),
    'bmatrix': ('[', ']'),
    'Bmatrix': ('{', '}'),
    'vmatrix': ('|', '|'),
    'Vmatrix': ('‖', '‖'),
    'matrix': ('', ''),
    'smallmatrix': ('', ''),
}

DELIM_MAP = {
    '(': '(', ')': ')', '[': '[', ']': ']', '|': '|', '/': '/',
    '{': '{', '}': '}', '.': '',
    '\\{': '{', '\\}': '}', '\\|': '‖', '\\vert': '|', '\\Vert': '‖',
    '\\lbrace': '{', '\\rbrace': '}',
    '\\langle': '⟨', '\\rangle': '⟩',
    '\\lfloor': '⌊', '\\rfloor': '⌋',
    '\\lceil': '⌈', '\\rceil': '⌉',
    '\\backslash': '\\',
}


# --------------------------------------------------------------------------
# 公式编号提取
# --------------------------------------------------------------------------

TAG_PATTERN = re.compile(r'\\tag(\*?)\{([^{}]+)\}')


def extract_tag(latex):
    """提取 \\tag{...} 或 \\tag*{...}，返回 (去掉 tag 后的公式, 编号字符串或 None)。"""
    match = TAG_PATTERN.search(latex)
    if not match:
        return latex.strip(), None
    starred, content = match.group(1), match.group(2).strip()
    cleaned = (latex[:match.start()] + latex[match.end():]).strip()
    label = content if starred else f'({content})'
    return cleaned, label


# --------------------------------------------------------------------------
# 词法分析
# --------------------------------------------------------------------------

def tokenize(latex):
    """把 LaTeX 源码切成 (kind, value) 记号流。"""
    tokens = []
    index = 0
    length = len(latex)
    while index < length:
        ch = latex[index]
        if ch in ' \t\r\n':
            if not tokens or tokens[-1][0] != 'SPACE':
                tokens.append(('SPACE', ' '))
            index += 1
            continue
        if ch == '\\':
            if index + 1 >= length:
                tokens.append(('CHAR', '\\'))
                index += 1
                continue
            nxt = latex[index + 1]
            if nxt == '\\':
                tokens.append(('NEWLINE', '\\\\'))
                index += 2
            elif nxt.isalpha():
                end = index + 2
                while end < length and latex[end].isalpha():
                    end += 1
                cmd = latex[index + 1:end]
                # 处理 \operatorname* 等带星号变体
                if cmd in ('operatorname', 'tag') and end < length and latex[end] == '*':
                    cmd += '*'
                    end += 1
                tokens.append(('CMD', cmd))
                index = end
            else:
                tokens.append(('CMD', nxt))
                index += 2
            continue
        if ch in '{}[]^_&\'':
            tokens.append((ch, ch))
            index += 1
            continue
        tokens.append(('CHAR', ch))
        index += 1
    return tokens


# --------------------------------------------------------------------------
# 递归下降解析 -> 直接构建 OMML 节点
# --------------------------------------------------------------------------

class MathParseError(Exception):
    """LaTeX 公式解析失败。"""


class OmmlCompiler:
    def __init__(self, tokens, size_pt=12.0, display=False, font='Cambria Math', cjk_font='宋体'):
        self.tokens = tokens
        self.pos = 0
        self.size_pt = size_pt
        self.display = display
        self.font = font
        self.cjk_font = cjk_font

    # -- 记号游标（默认跳过普通空白，仅 \text 等原样文本参数保留空格）--

    def _skip_spaces(self):
        while self.pos < len(self.tokens) and self.tokens[self.pos][0] == 'SPACE':
            self.pos += 1

    def peek(self, offset=0):
        idx = self.pos
        seen = 0
        while idx < len(self.tokens):
            if self.tokens[idx][0] != 'SPACE':
                if seen == offset:
                    return self.tokens[idx]
                seen += 1
            idx += 1
        return None

    def advance(self):
        self._skip_spaces()
        tok = self.tokens[self.pos]
        self.pos += 1
        return tok

    def match(self, kind, value=None):
        self._skip_spaces()
        if self.pos >= len(self.tokens):
            return False
        tok = self.tokens[self.pos]
        if tok[0] != kind:
            return False
        if value is not None and tok[1] != value:
            return False
        self.pos += 1
        return True

    # -- OMML 底层构造辅助 --

    def _w_rpr(self):
        rpr = etree.Element(_w('rPr'))
        rfonts = etree.SubElement(rpr, _w('rFonts'))
        rfonts.set(_w('ascii'), self.font)
        rfonts.set(_w('hAnsi'), self.font)
        rfonts.set(_w('cs'), self.font)
        rfonts.set(_w('eastAsia'), self.cjk_font)
        color = etree.SubElement(rpr, _w('color'))
        color.set(_w('val'), '000000')
        half_pt = str(int(round(self.size_pt * 2)))
        sz = etree.SubElement(rpr, _w('sz'))
        sz.set(_w('val'), half_pt)
        sz_cs = etree.SubElement(rpr, _w('szCs'))
        sz_cs.set(_w('val'), half_pt)
        return rpr

    def _ctrl_pr(self):
        ctrl = etree.Element(_m('ctrlPr'))
        ctrl.append(self._w_rpr())
        return ctrl

    def _run(self, text, style=None, normal_text=False):
        """建一个 <m:r> 节点。

        style 可选：None（默认：字母斜体、数字和符号正体）、'p'（正体）、
        'b'（粗正体）、'bi'（粗斜体）、'i'（斜体）。
        normal_text=True 用于 \\text{...}，允许保留空格和中文。
        """
        r = etree.Element(_m('r'))
        if normal_text or style:
            mrpr = etree.SubElement(r, _m('rPr'))
            if normal_text:
                etree.SubElement(mrpr, _m('nor'))
            if style:
                sty = etree.SubElement(mrpr, _m('sty'))
                sty.set(_m('val'), style)
        r.append(self._w_rpr())
        t = etree.SubElement(r, _m('t'))
        t.set(f'{{{XML_NS}}}space', 'preserve')
        t.text = text
        return r

    def _elem_box(self, tag, nodes):
        box = etree.Element(_m(tag))
        for node in nodes:
            box.append(node)
        return box

    def _delim(self, beg, end, inner_nodes):
        d = etree.Element(_m('d'))
        dpr = etree.SubElement(d, _m('dPr'))
        beg_el = etree.SubElement(dpr, _m('begChr'))
        beg_el.set(_m('val'), beg)
        end_el = etree.SubElement(dpr, _m('endChr'))
        end_el.set(_m('val'), end)
        dpr.append(self._ctrl_pr())
        d.append(self._elem_box('e', inner_nodes))
        return d

    def _frac(self, num_nodes, den_nodes, no_bar=False):
        f = etree.Element(_m('f'))
        fpr = etree.SubElement(f, _m('fPr'))
        if no_bar:
            t = etree.SubElement(fpr, _m('type'))
            t.set(_m('val'), 'noBar')
        fpr.append(self._ctrl_pr())
        f.append(self._elem_box('num', num_nodes))
        f.append(self._elem_box('den', den_nodes))
        return f

    def _rad(self, inner_nodes, deg_nodes=None):
        rad = etree.Element(_m('rad'))
        rpr = etree.SubElement(rad, _m('radPr'))
        if not deg_nodes:
            dh = etree.SubElement(rpr, _m('degHide'))
            dh.set(_m('val'), '1')
        rpr.append(self._ctrl_pr())
        rad.append(self._elem_box('deg', deg_nodes or []))
        rad.append(self._elem_box('e', inner_nodes))
        return rad

    def _script(self, base_nodes, sub_nodes=None, sup_nodes=None):
        if sub_nodes is not None and sup_nodes is not None:
            el = etree.Element(_m('sSubSup'))
            pr = etree.SubElement(el, _m('sSubSupPr'))
            pr.append(self._ctrl_pr())
            el.append(self._elem_box('e', base_nodes))
            el.append(self._elem_box('sub', sub_nodes))
            el.append(self._elem_box('sup', sup_nodes))
            return el
        if sub_nodes is not None:
            el = etree.Element(_m('sSub'))
            pr = etree.SubElement(el, _m('sSubPr'))
            pr.append(self._ctrl_pr())
            el.append(self._elem_box('e', base_nodes))
            el.append(self._elem_box('sub', sub_nodes))
            return el
        el = etree.Element(_m('sSup'))
        pr = etree.SubElement(el, _m('sSupPr'))
        pr.append(self._ctrl_pr())
        el.append(self._elem_box('e', base_nodes))
        el.append(self._elem_box('sup', sup_nodes))
        return el

    def _lim_low(self, base_nodes, lim_nodes):
        el = etree.Element(_m('limLow'))
        pr = etree.SubElement(el, _m('limLowPr'))
        pr.append(self._ctrl_pr())
        el.append(self._elem_box('e', base_nodes))
        el.append(self._elem_box('lim', lim_nodes))
        return el

    def _lim_upp(self, base_nodes, lim_nodes):
        el = etree.Element(_m('limUpp'))
        pr = etree.SubElement(el, _m('limUppPr'))
        pr.append(self._ctrl_pr())
        el.append(self._elem_box('e', base_nodes))
        el.append(self._elem_box('lim', lim_nodes))
        return el

    def _nary(self, char, lim_loc, sub_nodes, sup_nodes, body_nodes):
        el = etree.Element(_m('nary'))
        pr = etree.SubElement(el, _m('naryPr'))
        chr_el = etree.SubElement(pr, _m('chr'))
        chr_el.set(_m('val'), char)
        loc_el = etree.SubElement(pr, _m('limLoc'))
        loc_el.set(_m('val'), lim_loc)
        grow = etree.SubElement(pr, _m('grow'))
        grow.set(_m('val'), '1')
        if not sub_nodes:
            sh = etree.SubElement(pr, _m('subHide'))
            sh.set(_m('val'), '1')
        if not sup_nodes:
            ph = etree.SubElement(pr, _m('supHide'))
            ph.set(_m('val'), '1')
        pr.append(self._ctrl_pr())
        el.append(self._elem_box('sub', sub_nodes or []))
        el.append(self._elem_box('sup', sup_nodes or []))
        el.append(self._elem_box('e', body_nodes or []))
        return el

    def _acc(self, accent_char, inner_nodes):
        el = etree.Element(_m('acc'))
        pr = etree.SubElement(el, _m('accPr'))
        chr_el = etree.SubElement(pr, _m('chr'))
        chr_el.set(_m('val'), accent_char)
        pr.append(self._ctrl_pr())
        el.append(self._elem_box('e', inner_nodes))
        return el

    def _bar(self, pos, inner_nodes):
        el = etree.Element(_m('bar'))
        pr = etree.SubElement(el, _m('barPr'))
        p = etree.SubElement(pr, _m('pos'))
        p.set(_m('val'), pos)
        pr.append(self._ctrl_pr())
        el.append(self._elem_box('e', inner_nodes))
        return el

    def _group_chr(self, char, pos, vert_jc, inner_nodes):
        el = etree.Element(_m('groupChr'))
        pr = etree.SubElement(el, _m('groupChrPr'))
        c = etree.SubElement(pr, _m('chr'))
        c.set(_m('val'), char)
        p = etree.SubElement(pr, _m('pos'))
        p.set(_m('val'), pos)
        v = etree.SubElement(pr, _m('vertJc'))
        v.set(_m('val'), vert_jc)
        pr.append(self._ctrl_pr())
        el.append(self._elem_box('e', inner_nodes))
        return el

    def _matrix(self, rows, col_align='center'):
        ncols = max((len(r) for r in rows), default=1)
        m = etree.Element(_m('m'))
        mpr = etree.SubElement(m, _m('mPr'))
        mcs = etree.SubElement(mpr, _m('mcs'))
        mc = etree.SubElement(mcs, _m('mc'))
        mcpr = etree.SubElement(mc, _m('mcPr'))
        cnt = etree.SubElement(mcpr, _m('count'))
        cnt.set(_m('val'), str(ncols))
        jc = etree.SubElement(mcpr, _m('mcJc'))
        jc.set(_m('val'), col_align)
        mpr.append(self._ctrl_pr())
        for row in rows:
            mr = etree.SubElement(m, _m('mr'))
            for col_idx in range(ncols):
                cell = row[col_idx] if col_idx < len(row) else []
                mr.append(self._elem_box('e', cell))
        return m

    # -- 文本参数读取（给 \text, \mathbb, \begin 等使用）--

    def _read_raw_brace_text(self):
        """从原始文本级读一个 {...} 或单字符参数（保留 \\text{...} 内部空格）。"""
        if self.match('{'):
            parts = []
            depth = 1
            while self.pos < len(self.tokens) and depth > 0:
                kind, val = self.tokens[self.pos]
                self.pos += 1
                if kind == '{':
                    depth += 1
                    parts.append('{')
                elif kind == '}':
                    depth -= 1
                    if depth > 0:
                        parts.append('}')
                elif kind == 'SPACE':
                    parts.append(' ')
                elif kind == 'CMD':
                    if val in SYMBOLS:
                        parts.append(SYMBOLS[val])
                    elif val in GREEK:
                        parts.append(GREEK[val])
                    else:
                        parts.append(val)
                else:
                    parts.append(val)
            return ''.join(parts)
        tok = self.peek()
        if tok is None:
            return ''
        kind, val = self.advance()
        if kind == 'CMD':
            return SYMBOLS.get(val, GREEK.get(val, val))
        return val

    def _read_delim_token(self):
        tok = self.peek()
        if tok is None:
            return ''
        kind, val = self.advance()
        if kind == 'CMD':
            key = '\\' + val
            return DELIM_MAP.get(key, SYMBOLS.get(val, ''))
        return DELIM_MAP.get(val, val)

    def _read_optional_bracket_arg(self):
        if not self.match('['):
            return None
        nodes = self.parse_sequence(stop_kinds={']'})
        self.match(']')
        return nodes

    def _read_arg(self):
        """读一个命令参数：{...} 或单个原子。"""
        if self.match('{'):
            nodes = self.parse_sequence(stop_kinds={'}'})
            self.match('}')
            return nodes
        atom = self.parse_atom(allow_scripts=False)
        return atom

    # -- 语法规则 --

    def parse_sequence(self, stop_kinds=None, stop_cmds=None):
        stop_kinds = stop_kinds or set()
        stop_cmds = stop_cmds or set()
        nodes = []
        while True:
            tok = self.peek()
            if tok is None or tok[0] in stop_kinds:
                break
            if tok[0] == 'CMD' and tok[1] in stop_cmds:
                break
            nodes.extend(self.parse_item())
        return nodes

    def _is_nary_stop(self, tok):
        """判断 n-ary 运算符的被加数/被积表达式何时结束。"""
        if tok is None:
            return True
        kind, val = tok
        if kind in ('}', ']', '&', 'NEWLINE'):
            return True
        if kind == 'CMD' and val in ('right', 'end'):
            return True
        if kind == 'CHAR' and val in ('=', '+', '-', ',', ';', '<', '>'):
            return True
        if kind == 'CMD' and val in (
            'leq', 'le', 'geq', 'ge', 'neq', 'ne', 'approx', 'equiv', 'sim',
            'to', 'rightarrow', 'Rightarrow', 'implies', 'iff', 'pm', 'mp',
        ):
            return True
        return False

    def parse_item(self):
        """解析一个项（含大型运算符、极限风格算子、以及普通原子加挂上下标）。"""
        tok = self.peek()
        if tok is None:
            return []

        # 大型运算符：\sum, \prod, \int 等
        if tok[0] == 'CMD' and tok[1] in NARY_OPS:
            self.advance()
            char, default_loc = NARY_OPS[tok[1]]
            lim_loc = default_loc if self.display else 'subSup'
            # 尊重显式 \limits / \nolimits
            while self.peek() and self.peek()[0] == 'CMD' and self.peek()[1] in ('limits', 'nolimits'):
                hint = self.advance()[1]
                lim_loc = 'undOvr' if hint == 'limits' else 'subSup'
            sub_nodes, sup_nodes = self._parse_scripts()
            # 捕获后续同一项作为 nary 的 <m:e>（让符号按被加数高度自动伸缩）
            body_nodes = []
            while self.pos < len(self.tokens) and not self._is_nary_stop(self.peek()):
                body_nodes.extend(self.parse_item())
            return [self._nary(char, lim_loc, sub_nodes, sup_nodes, body_nodes)]

        # \arg\max / \arg\min 组合
        if (tok[0] == 'CMD' and tok[1] == 'arg'
                and self.peek(1) and self.peek(1)[0] == 'CMD'
                and self.peek(1)[1] in ('max', 'min')):
            self.advance()
            second = self.advance()[1]
            return self._finish_limit_op(f'arg {second}')

        # 极限风格算子：\lim, \max, \min, \sup, \inf, \argmax, \argmin
        if tok[0] == 'CMD' and tok[1] in LIMIT_FUNCS:
            cmd = self.advance()[1]
            return self._finish_limit_op(LIMIT_FUNCS[cmd])

        # \operatorname*{...}
        if tok[0] == 'CMD' and tok[1] == 'operatorname*':
            self.advance()
            name = self._read_raw_brace_text()
            return self._finish_limit_op(name)

        return self.parse_atom(allow_scripts=True)

    def _finish_limit_op(self, label):
        use_under = self.display
        while self.peek() and self.peek()[0] == 'CMD' and self.peek()[1] in ('limits', 'nolimits'):
            hint = self.advance()[1]
            use_under = (hint == 'limits')
        base = [self._run(label, style='p')]
        sub_nodes, sup_nodes = self._parse_scripts()
        if sub_nodes is None and sup_nodes is None:
            return base
        if use_under:
            node = base[0]
            if sub_nodes is not None:
                node = self._lim_low([node], sub_nodes)
            if sup_nodes is not None:
                node = self._lim_upp([node], sup_nodes)
            return [node]
        return [self._script(base, sub_nodes, sup_nodes)]

    def _parse_scripts(self):
        """读取紧跟在原子后面的撇号（'）、下标（_）和上标（^）。"""
        sub_nodes = None
        sup_nodes = None
        primes = 0
        while True:
            tok = self.peek()
            if tok is None:
                break
            if tok[0] == "'":
                self.advance()
                primes += 1
            elif tok[0] == '_':
                self.advance()
                sub_nodes = self._read_arg()
            elif tok[0] == '^':
                self.advance()
                sup_nodes = self._read_arg()
            else:
                break
        if primes:
            prime_run = self._run('′' * primes)
            if sup_nodes is None:
                sup_nodes = [prime_run]
            else:
                sup_nodes = [prime_run] + sup_nodes
        return sub_nodes, sup_nodes

    def parse_atom(self, allow_scripts=True):
        tok = self.peek()
        if tok is None:
            return []
        kind, val = tok

        is_group_chr = False
        group_chr_pos = None

        if kind == '{':
            self.advance()
            base = self.parse_sequence(stop_kinds={'}'})
            self.match('}')
        elif kind == 'CMD':
            self.advance()
            base, is_group_chr, group_chr_pos = self._parse_command(val)
        elif kind == 'CHAR':
            self.advance()
            # 连续数字合并成一个 run，更干净
            if val.isdigit():
                digits = [val]
                while (self.peek() and self.peek()[0] == 'CHAR'
                       and (self.peek()[1].isdigit()
                            or (self.peek()[1] == '.' and self.peek(1)
                                and self.peek(1)[0] == 'CHAR' and self.peek(1)[1].isdigit()))):
                    digits.append(self.advance()[1])
                base = [self._run(''.join(digits))]
            else:
                # ASCII 减号转成数学负号 U+2212，渲染间距更规范
                text = '−' if val == '-' else val
                base = [self._run(text)]
        elif kind in ('[', ']'):
            self.advance()
            base = [self._run(val)]
        elif kind == "'":
            self.advance()
            base = [self._run('′')]
        elif kind == '&':
            self.advance()
            base = [self._run('&')]
        elif kind == 'NEWLINE':
            self.advance()
            base = []
        else:
            # 意外的 _ 或 ^ 单独出现时避免死循环
            self.advance()
            base = [self._run(val)]

        if not allow_scripts or not base:
            return base

        sub_nodes, sup_nodes = self._parse_scripts()
        if sub_nodes is None and sup_nodes is None:
            return base

        # \underbrace{...}_{说明} 用 limLow，\overbrace{...}^{说明} 用 limUpp
        if is_group_chr:
            node = base[0]
            if sub_nodes is not None:
                node = self._lim_low([node], sub_nodes)
            if sup_nodes is not None:
                node = self._lim_upp([node], sup_nodes)
            return [node]

        return [self._script(base, sub_nodes, sup_nodes)]

    def _parse_command(self, cmd):
        # 忽略的排版修饰符
        if cmd in IGNORED_NOARG:
            return [], False, None

        # \color{red} 等跳过第一个参数
        if cmd in ('color', 'textcolor'):
            self._read_raw_brace_text()
            if cmd == 'textcolor':
                return self._read_arg(), False, None
            return [], False, None

        if cmd in ('hspace', 'vspace', 'kern', 'mkern'):
            self._read_raw_brace_text()
            return [self._run(' ', normal_text=True)], False, None

        # 分式与二项式
        if cmd in ('frac', 'dfrac', 'tfrac', 'cfrac'):
            num = self._read_arg()
            den = self._read_arg()
            return [self._frac(num, den)], False, None

        if cmd in ('binom', 'dbinom', 'tbinom'):
            num = self._read_arg()
            den = self._read_arg()
            return [self._delim('(', ')', [self._frac(num, den, no_bar=True)])], False, None

        # 根式
        if cmd == 'sqrt':
            deg = self._read_optional_bracket_arg()
            body = self._read_arg()
            return [self._rad(body, deg)], False, None

        # 自适应括号 \left ... \right
        if cmd == 'left':
            beg = self._read_delim_token()
            inner = self.parse_sequence(stop_cmds={'right'})
            end = ''
            if self.match('CMD', 'right'):
                end = self._read_delim_token()
            return [self._delim(beg, end, inner)], False, None

        # 重音符
        if cmd in ACCENTS:
            inner = self._read_arg()
            return [self._acc(ACCENTS[cmd], inner)], False, None

        # 上下划线
        if cmd == 'overline':
            return [self._bar('top', self._read_arg())], False, None
        if cmd == 'underline':
            return [self._bar('bot', self._read_arg())], False, None

        # 上下大括号
        if cmd == 'underbrace':
            return [self._group_chr('⏟', 'bot', 'top', self._read_arg())], True, 'bot'
        if cmd == 'overbrace':
            return [self._group_chr('⏞', 'top', 'bot', self._read_arg())], True, 'top'

        # \overset{上}{下} / \underset{下}{上} / \stackrel{上}{下}
        if cmd in ('overset', 'stackrel'):
            top = self._read_arg()
            base = self._read_arg()
            return [self._lim_upp(base, top)], False, None
        if cmd == 'underset':
            bot = self._read_arg()
            base = self._read_arg()
            return [self._lim_low(base, bot)], False, None

        # 文本与字体样式
        if cmd in ('text', 'textrm', 'mbox', 'hbox'):
            raw = self._read_raw_brace_text()
            return [self._run(raw, normal_text=True)], False, None

        if cmd in ('mathrm', 'operatorname', 'mathsf', 'mathtt'):
            raw = self._read_raw_brace_text()
            return [self._run(raw, style='p')], False, None

        if cmd in ('mathbf', 'textbf', 'bf'):
            raw = self._read_raw_brace_text()
            return [self._run(raw, style='b')], False, None

        if cmd in ('boldsymbol', 'bm'):
            # 对 \boldsymbol{\theta} 保留希腊字母
            raw = self._read_raw_brace_text()
            return [self._run(raw, style='bi')], False, None

        if cmd == 'mathit':
            raw = self._read_raw_brace_text()
            return [self._run(raw, style='i')], False, None

        if cmd == 'mathbb':
            raw = self._read_raw_brace_text()
            mapped = ''.join(BLACKBOARD.get(ch, ch) for ch in raw)
            return [self._run(mapped, style='p')], False, None

        if cmd == 'mathcal':
            raw = self._read_raw_brace_text()
            mapped = ''.join(CALLIGRAPHIC.get(ch, ch) for ch in raw)
            return [self._run(mapped, style='p')], False, None

        # 环境：\begin{env} ... \end{env}
        if cmd == 'begin':
            env = self._read_raw_brace_text().strip()
            return self._parse_environment(env), False, None

        # 直立函数名
        if cmd in UPRIGHT_FUNCS:
            return [self._run(cmd, style='p')], False, None

        # 希腊字母
        if cmd in GREEK:
            return [self._run(GREEK[cmd])], False, None

        # 符号表
        if cmd in SYMBOLS:
            sym = SYMBOLS[cmd]
            return ([self._run(sym)] if sym else []), False, None

        # 未识别命令：不崩溃，按正体文本保留名称
        return [self._run(cmd, style='p')], False, None

    def _parse_environment(self, env):
        # array 环境后面通常跟着列格式 {cc}，先消费掉
        if env == 'array':
            self._read_raw_brace_text()

        # 把环境内部按 \\ 拆行，按 & 拆列
        rows = [[[]]]
        while True:
            tok = self.peek()
            if tok is None:
                break
            if tok[0] == 'CMD' and tok[1] == 'end':
                self.advance()
                self._read_raw_brace_text()
                break
            if tok[0] == 'NEWLINE':
                self.advance()
                # 跳过可选行距参数如 \\[4pt]
                if self.peek() and self.peek()[0] == '[':
                    self._read_optional_bracket_arg()
                rows.append([[]])
                continue
            if tok[0] == '&':
                self.advance()
                rows[-1].append([])
                continue
            rows[-1][-1].extend(self.parse_item())

        # 去掉末尾因尾随 \\ 产生的空行
        while len(rows) > 1 and all(not cell for cell in rows[-1]):
            rows.pop()

        if env in ('cases', 'dcases'):
            return [self._delim('{', '', [self._matrix(rows, col_align='left')])]

        if env in MATRIX_DELIMS:
            beg, end = MATRIX_DELIMS[env]
            mat = self._matrix(rows, col_align='center')
            if beg or end:
                return [self._delim(beg, end, [mat])]
            return [mat]

        if env == 'array':
            return [self._matrix(rows, col_align='center')]

        # aligned / align / align* / split / gathered / gather -> eqArr
        eq_arr = etree.Element(_m('eqArr'))
        pr = etree.SubElement(eq_arr, _m('eqArrPr'))
        pr.append(self._ctrl_pr())
        for row in rows:
            line_nodes = []
            for col_idx, cell in enumerate(row):
                if col_idx > 0:
                    line_nodes.append(self._run('&'))
                line_nodes.extend(cell)
            eq_arr.append(self._elem_box('e', line_nodes))
        return [eq_arr]


# --------------------------------------------------------------------------
# 对外入口
# --------------------------------------------------------------------------

def latex_to_omath(latex, size_pt=12.0, display=False, config=None):
    """把 LaTeX 字符串转成 <m:oMath> 元素。"""
    math_cfg = (config or {}).get('math', {})
    fonts_cfg = (config or {}).get('fonts', {})
    font = math_cfg.get('font', 'Cambria Math')
    cjk_font = fonts_cfg.get('cjk', '宋体')

    cleaned = (latex or '').strip()
    if not cleaned:
        raise MathParseError('空公式')

    tokens = tokenize(cleaned)
    compiler = OmmlCompiler(tokens, size_pt=size_pt, display=display, font=font, cjk_font=cjk_font)
    nodes = compiler.parse_sequence()
    if not nodes:
        raise MathParseError(f'未能解析公式：{cleaned!r}')

    omath = etree.Element(_m('oMath'), nsmap=NSMAP)
    for node in nodes:
        omath.append(node)
    return omath


def latex_to_omath_para(latex, size_pt=12.0, config=None):
    """把独立公式 LaTeX 转成居中的 <m:oMathPara> 元素。"""
    omath = latex_to_omath(latex, size_pt=size_pt, display=True, config=config)
    para = etree.Element(_m('oMathPara'), nsmap=NSMAP)
    pr = etree.SubElement(para, _m('oMathParaPr'))
    jc = etree.SubElement(pr, _m('jc'))
    jc.set(_m('val'), 'center')
    para.append(omath)
    return para
