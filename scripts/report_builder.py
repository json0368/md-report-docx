"""把 Markdown 报告转换成 Word 文档。

支持的 Markdown 语法见 references/config.md；不支持的语法不会报错，
会按普通正文处理。转换结果与旧脚本逐项对齐（同样的边框、边距、字体、
分页规则），另外补上了无序列表、引用、分隔线、斜体、删除线和行内代码等宽字体。
"""
from __future__ import annotations

import re
from pathlib import Path
from urllib.parse import unquote

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Cm, Pt
from PIL import Image

import math_omml
import report_style as rs

# 行内标记：
#   1. 反引号 `...` 放最前，保护内部的下划线、星号、$ 和 [1] 不被误解析；
#   2. 行内公式 $...$ 要求紧贴内容（首尾不挨空白），避免误伤 $100 和 $200；
#   3. 超链接 [文字](url) 放在引用 [1] 之前；
#   4. 长的强调标记（*** / **）放在短标记（*）之前。
INLINE_PATTERN = re.compile(
    r'(`[^`]+`'
    r'|(?<![\\$])\$(?![\s$])(?:\\.|[^$\n\\])+?(?<![\s\\])\$(?![\d$])'
    r'|\[[^\]]+\]\([^)]+\)'
    r'|\*\*\*[^*]+\*\*\*'
    r'|\*\*[^*]+\*\*'
    r'|~~[^~]+~~'
    r'|(?<![\\`])\[[1-9]\d*(?:\s*[,，\-–—]\s*[1-9]\d*)*\](?!\()'
    r'|(?<![企试意地代发列外\\`])(?:图|表)\s*\d+(?:[.\-]\d+)?(?!\d)'
    r'|\*[^*\n]+\*'
    r'|(?<![\w`])_[^_\n]+_(?![\w`]))'
)

CITATION_PATTERN = re.compile(r'^\[[1-9]\d*(?:\s*[,，\-–—]\s*[1-9]\d*)*\]$')
CAPTION_NUM_PATTERN = re.compile(r'^(图|表)\s*(\d+(?:[.\-]\d+)?)')
FIG_TAB_MENTION_PATTERN = re.compile(r'^(图|表)\s*(\d+(?:[.\-]\d+)?)$')
INLINE_MATH_PATTERN = re.compile(r'^\$(.+)\$$')
SINGLE_LINE_MATH_PATTERN = re.compile(
    r'^\$\$(.+?)\$\$(?:\s*[\(（]([^()（）]+)[\)）])?\s*$'
)
CLOSING_MATH_PATTERN = re.compile(
    r'^\$\$(?:\s*[\(（]([^()（）]+)[\)）])?\s*$'
)
NUMERIC_CELL_PATTERN = re.compile(
    r'^[+\-−±~<>≤≥]?\s*\d[\d,]*(?:\.\d+)?'
    r'(?:\s*(?:±|\+/-|[–—\-/~×x])\s*\d[\d,]*(?:\.\d+)?)?'
    r'(?:\s*(?:%|‰|ms|s|min|h|Hz|kHz|MHz|GHz|FPS|KB|MB|GB|TB|pt|cm|mm|px|步|帧|万|亿|次|局|分|个|项))?$'
)

HEADING_PATTERN = re.compile(r'^(#{2,4}) (.+)$')
IMAGE_PATTERN = re.compile(r'^!\[([^\]]*)\]\(([^)]+)\)$')
BULLET_PATTERN = re.compile(r'^(\s*)[-*+] +(.*)$')
RULE_PATTERN = re.compile(r'^(-{3,}|\*{3,}|_{3,})$')
SEPARATOR_PATTERN = re.compile(r'^[\s:\-|]+$')


def is_numeric_cell(value):
    """判断表格单元格是不是数值/统计量，用于自动居中。"""
    text = (value or '').strip()
    for token in ('**', '`', '~~'):
        text = text.replace(token, '')
    text = text.strip()
    return bool(text and NUMERIC_CELL_PATTERN.fullmatch(text))


def expand_citation_numbers(citation_text):
    """把 [1,8,9] 或 [1-3] 展开成整数集合，用于自检核对。"""
    inner = citation_text.strip()[1:-1]
    numbers = set()
    for part in re.split(r'[,，]', inner):
        part = part.strip()
        if not part:
            continue
        rng = re.split(r'[\-–—]', part)
        if len(rng) == 2 and rng[0].strip().isdigit() and rng[1].strip().isdigit():
            start, end = int(rng[0].strip()), int(rng[1].strip())
            if start <= end and end - start <= 100:
                numbers.update(range(start, end + 1))
        elif part.isdigit():
            numbers.add(int(part))
    return numbers


def make_bookmark_name(kind, num_str):
    """生成合法的 Word 书签名（仅 ASCII 字母、数字、下划线，且区分 3-1 与 3.1）。"""
    safe = str(num_str).strip().replace('-', '_').replace('.', 'd')
    prefix = {'ref': 'ref', 'figure': 'fig', 'table': 'tab'}[kind]
    return f'{prefix}_{safe}'[:40]


def split_row(line):
    """拆一行表格，处理转义的竖线。"""
    text = line.strip()
    if text.startswith('|'):
        text = text[1:]
    if text.endswith('|') and not text.endswith('\\|'):
        text = text[:-1]
    return [cell.replace('\\|', '|').strip() for cell in re.split(r'(?<!\\)\|', text)]


def is_separator_row(line):
    text = line.strip()
    return '-' in text and bool(SEPARATOR_PATTERN.match(text))


class ReportBuilder:
    def __init__(self, config, source_path):
        self.config = config
        self.source_path = Path(source_path).resolve()
        self.source_dir = self.source_path.parent
        captions = config['captions']
        # patterns 是旧配置里的通用列表，图和表都并入，保证老配置照旧可用。
        legacy = captions['patterns']
        self.figure_captions = [re.compile(p) for p in captions['figure_patterns'] + legacy]
        self.table_captions = [re.compile(p) for p in captions['table_patterns'] + legacy]
        self.reference_pattern = re.compile(config['references']['pattern'])
        self.number_pattern = re.compile(config['lists']['number_pattern'])
        self.code_languages = []
        self.warnings = []
        self.cited_numbers = set()
        self.reference_numbers = set()
        self.math_count = 0
        self.has_cover_section = False
        self._next_bookmark_id = 1
        self.placed_bookmarks = set()
        self.available_refs = set()
        self.available_figures = {}
        self.available_tables = {}

        self.document = Document()
        self.section = rs.apply_page(self.document, config)
        rs.define_styles(self.document, config)
        rs.enable_field_updates(self.document)
        rs.enable_math_settings(self.document, config)
        rs.apply_metadata(self.document, config)

    # ------------------------------------------------------------------
    # 行内标记
    # ------------------------------------------------------------------

    def _effective_size(self, paragraph, size):
        if size:
            return float(size)
        if paragraph.style and paragraph.style.font and paragraph.style.font.size:
            return float(paragraph.style.font.size.pt)
        return float(self.config['sizes']['body'])

    def add_run(self, paragraph, text, bold=False, italic=False, strike=False,
                mono=False, size=None, superscript=False, shading=''):
        run = paragraph.add_run(text)
        run.bold = bold
        run.italic = italic
        if strike:
            run.font.strike = True
        if superscript:
            run.font.superscript = True
        rpr = run._element.get_or_add_rPr()
        rs.set_run_fonts(rpr, self.config, bold, mono)
        if size:
            run.font.size = Pt(size)
        if shading:
            shd = OxmlElement('w:shd')
            shd.set(qn('w:val'), 'clear')
            shd.set(qn('w:color'), 'auto')
            shd.set(qn('w:fill'), shading)
            rpr.append(shd)
        return run

    def add_inline_code(self, paragraph, text, bold=False, size=None):
        """行内代码：按 inline_code 配置渲染（默认与正文对齐、无反引号、无底纹）。"""
        ic = self.config.get('inline_code', {})
        mono = ic.get('font', 'latin') == 'mono'
        ic_size = ic.get('size', 'inherit')
        resolved_size = size if ic_size in ('inherit', None, '') else float(ic_size)
        shading = ic.get('shading', '') or ''
        return self.add_run(
            paragraph, text, bold=bold, mono=mono, size=resolved_size, shading=shading,
        )

    def add_inline_math(self, paragraph, expr, size=None):
        """行内数学公式：$...$ 转成 Word 原生 <m:oMath>。"""
        if not self.config.get('math', {}).get('enabled', True):
            self.add_run(paragraph, f'${expr}$', size=size)
            return
        pt = self._effective_size(paragraph, size)
        try:
            omath = math_omml.latex_to_omath(expr, size_pt=pt, display=False, config=self.config)
            paragraph._p.append(omath)
            self.math_count += 1
        except Exception as error:
            self.warnings.append(f'行内公式转换失败，已回退原文：{expr!r}（{error}）')
            self.add_run(paragraph, f'${expr}$', size=size)

    def add_bookmark(self, paragraph, name):
        """在段落起止位置插入 Word 内部书签，重复书签名自动跳过。"""
        if not name or name in self.placed_bookmarks:
            return
        self.placed_bookmarks.add(name)
        bm_id = str(self._next_bookmark_id)
        self._next_bookmark_id += 1
        start = OxmlElement('w:bookmarkStart')
        start.set(qn('w:id'), bm_id)
        start.set(qn('w:name'), name)
        end = OxmlElement('w:bookmarkEnd')
        end.set(qn('w:id'), bm_id)
        p_el = paragraph._p
        ppr = p_el.find(qn('w:pPr'))
        if ppr is not None:
            ppr.addnext(start)
        else:
            p_el.insert(0, start)
        p_el.append(end)

    def _build_link_rpr(self, bold=False, size=None, superscript=False, no_underline=True):
        """构造符合 OOXML 顺序的超链接 rPr（纯黑、无下划线，不触发默认蓝字）。"""
        fonts = self.config['fonts']
        rpr = OxmlElement('w:rPr')
        rfonts = OxmlElement('w:rFonts')
        for attr in ('ascii', 'hAnsi', 'cs'):
            rfonts.set(qn('w:' + attr), fonts['latin'])
        rfonts.set(qn('w:eastAsia'), fonts['cjk_bold'] if bold else fonts['cjk'])
        rpr.append(rfonts)
        if bold:
            rpr.append(OxmlElement('w:b'))
        color = OxmlElement('w:color')
        color.set(qn('w:val'), '000000')
        rpr.append(color)
        if size:
            half_pt = str(int(round(float(size) * 2)))
            for tag in ('w:sz', 'w:szCs'):
                sz = OxmlElement(tag)
                sz.set(qn('w:val'), half_pt)
                rpr.append(sz)
        if no_underline:
            u = OxmlElement('w:u')
            u.set(qn('w:val'), 'none')
            rpr.append(u)
        if superscript:
            va = OxmlElement('w:vertAlign')
            va.set(qn('w:val'), 'superscript')
            rpr.append(va)
        lang = OxmlElement('w:lang')
        lang.set(qn('w:val'), 'en-US')
        lang.set(qn('w:eastAsia'), 'zh-CN')
        rpr.append(lang)
        return rpr

    def add_hyperlink(self, paragraph, label, target, bold=False, size=None):
        hyperlink = OxmlElement('w:hyperlink')
        hyperlink.set(qn('r:id'), paragraph.part.relate_to(target, RT.HYPERLINK, is_external=True))
        element = OxmlElement('w:r')
        element.append(self._build_link_rpr(bold=bold, size=size, no_underline=False))
        text = OxmlElement('w:t')
        text.set(qn('xml:space'), 'preserve')
        text.text = label
        element.append(text)
        hyperlink.append(element)
        paragraph._p.append(hyperlink)

    def add_internal_hyperlink(self, paragraph, label, anchor, bold=False, size=None,
                               superscript=False):
        """插入指向文档内部书签的纯黑无下划线超链接。"""
        hyperlink = OxmlElement('w:hyperlink')
        hyperlink.set(qn('w:anchor'), anchor)
        hyperlink.set(qn('w:history'), '1')
        element = OxmlElement('w:r')
        element.append(
            self._build_link_rpr(bold=bold, size=size, superscript=superscript, no_underline=True)
        )
        text = OxmlElement('w:t')
        text.set(qn('xml:space'), 'preserve')
        text.text = label
        element.append(text)
        hyperlink.append(element)
        paragraph._p.append(hyperlink)

    def add_citation(self, paragraph, citation_text, bold=False, size=None):
        """渲染正文文献引用（支持上标与点击跳转到对应参考文献条目）。"""
        self.cited_numbers.update(expand_citation_numbers(citation_text))
        use_sup = self.config.get('references', {}).get('superscript_citations', True)
        link_enabled = self.config.get('cross_references', {}).get('citations', True)
        if not link_enabled or not self.available_refs:
            self.add_run(paragraph, citation_text, bold=bold, size=size, superscript=use_sup)
            return

        # 单个编号如 [1]：整块做成跳转链接，点击面积更友好
        single = re.fullmatch(r'\[(\d+)\]', citation_text)
        if single:
            num = int(single.group(1))
            if num in self.available_refs:
                self.add_internal_hyperlink(
                    paragraph, citation_text, make_bookmark_name('ref', num),
                    bold=bold, size=size, superscript=use_sup,
                )
            else:
                self.add_run(paragraph, citation_text, bold=bold, size=size, superscript=use_sup)
            return

        # 多个或区间引用如 [2,3]、[1-3]：每个存在的编号各自跳到对应参考文献
        for piece in re.split(r'(\d+)', citation_text):
            if not piece:
                continue
            if piece.isdigit() and int(piece) in self.available_refs:
                self.add_internal_hyperlink(
                    paragraph, piece, make_bookmark_name('ref', int(piece)),
                    bold=bold, size=size, superscript=use_sup,
                )
            else:
                self.add_run(paragraph, piece, bold=bold, size=size, superscript=use_sup)

    def add_inline(self, paragraph, text, bold=False, size=None,
                   allow_citations=True, allow_cross_refs=True):
        link_fig_tab = (
            allow_cross_refs
            and self.config.get('cross_references', {}).get('figures_and_tables', True)
            and (self.available_figures or self.available_tables)
        )
        for part in INLINE_PATTERN.split(text or ''):
            if not part:
                continue
            if part.startswith('`') and part.endswith('`') and len(part) > 2:
                self.add_inline_code(paragraph, part[1:-1], bold=bold, size=size)
                continue

            math_match = INLINE_MATH_PATTERN.fullmatch(part)
            if math_match:
                self.add_inline_math(paragraph, math_match.group(1), size=size)
                continue

            link = re.fullmatch(r'\[([^\]]+)\]\(([^)]+)\)', part)
            if link:
                self.add_hyperlink(paragraph, link.group(1), link.group(2), bold, size)
                continue

            if allow_citations and CITATION_PATTERN.fullmatch(part):
                self.add_citation(paragraph, part, bold=bold, size=size)
                continue

            if link_fig_tab:
                mention = FIG_TAB_MENTION_PATTERN.fullmatch(part)
                if mention:
                    kind_ch, num_str = mention.group(1), mention.group(2)
                    lookup = self.available_figures if kind_ch == '图' else self.available_tables
                    anchor = lookup.get(num_str)
                    if anchor:
                        self.add_internal_hyperlink(paragraph, part, anchor, bold=bold, size=size)
                        continue

            is_bold, is_italic, is_strike = bold, False, False
            if part.startswith('***') and part.endswith('***') and len(part) > 6:
                part, is_bold, is_italic = part[3:-3], True, True
            elif part.startswith('**') and part.endswith('**') and len(part) > 4:
                part, is_bold = part[2:-2], True
            elif part.startswith('~~') and part.endswith('~~') and len(part) > 4:
                part, is_strike = part[2:-2], True
            elif part.startswith('*') and part.endswith('*') and len(part) > 2:
                part, is_italic = part[1:-1], True
            elif part.startswith('_') and part.endswith('_') and len(part) > 2:
                part, is_italic = part[1:-1], True

            # 还原转义美元符号 \$ -> $
            if '\\$' in part:
                part = part.replace('\\$', '$')
            self.add_run(paragraph, part, is_bold, is_italic, is_strike, False, size)

    # ------------------------------------------------------------------
    # 段落级结构
    # ------------------------------------------------------------------

    def flush(self, buffer):
        if not buffer:
            return
        paragraph = self.document.add_paragraph()
        self.add_inline(paragraph, ' '.join(buffer))
        buffer.clear()

    def previous_has_drawing(self):
        for paragraph in reversed(self.document.paragraphs):
            if paragraph.text.strip():
                return bool(paragraph._p.findall('.//' + qn('w:drawing')))
            if paragraph._p.findall('.//' + qn('w:drawing')):
                return True
        return False

    def next_starts_table(self, lines, index):
        """这一行之后（跳过空行）的第一个非空行是不是表格。"""
        following = index + 1
        while following < len(lines) and not lines[following].strip():
            following += 1
        return following < len(lines) and lines[following].strip().startswith('|')

    def caption_kind(self, lines, index):
        """判断这一行是不是题注，返回 'figure' / 'table' / None。

        图题注写在图片下面，表题注写在表格上面。题注必须贴着图或表——正文里
        出现的「图 3-1」「表 3-1」正是靠这一条才不会被误判成题注。
        """
        text = lines[index].strip()
        captions = self.config['captions']
        after_image = self.previous_has_drawing()
        before_table = self.next_starts_table(lines, index)
        if (any(pattern.match(text) for pattern in self.figure_captions)
                and (after_image or not captions['require_preceding_image'])):
            return 'figure'
        if (any(pattern.match(text) for pattern in self.table_captions)
                and (before_table or not captions['require_following_table'])):
            return 'table'
        return None

    def _render_default_cover(self, title_text, subtitle_text):
        marker = self.config['cover']['break_before']
        text = title_text
        if marker and marker in text:
            text = text.replace(marker, '\n' + marker, 1)
        paragraph = self.document.add_paragraph(style='Title')
        if self.config['cover'].get('toc_page_break', True):
            paragraph.paragraph_format.space_before = Pt(120)
        self.add_inline(paragraph, text, True)
        if subtitle_text:
            subtitle = self.document.add_paragraph(style='Subtitle')
            subtitle.paragraph_format.space_before = Pt(12)
            self.add_inline(subtitle, subtitle_text)

    def _render_scnu_lab_cover(self, title_text, subtitle_text):
        """复刻华南师范大学《本科学生实验（实践）报告》封面。"""
        fields = self.config['cover'].get('fields', {}) or {}
        banner_path = Path(__file__).resolve().parent.parent / 'assets' / 'scnu_lab_banner.png'

        if banner_path.is_file():
            p_img = rs.blank_paragraph(self.document, self.config, space_before=6, space_after=44)
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.line_spacing = 1.0
            banner_w = min(14.2, rs.content_width_cm(self.config))
            p_img.add_run().add_picture(str(banner_path), width=Cm(banner_w))
        else:
            self.warnings.append(f'找不到封面横幅图片：{banner_path}')
            p_fallback = rs.blank_paragraph(self.document, self.config, space_before=24, space_after=36)
            p_fallback.alignment = WD_ALIGN_PARAGRAPH.CENTER
            self.add_run(p_fallback, '华南师范大学\n本科学生实验（实践）报告', bold=True, size=22.0)

        department = fields.get('department', '')
        p_dept = rs.blank_paragraph(self.document, self.config, space_before=0, space_after=48)
        p_dept.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_dept.paragraph_format.line_spacing = 1.3
        self.add_run(p_dept, f'院\u3000\u3000系：{department}', bold=False, size=18.0)

        course = fields.get('course', '') or subtitle_text
        project = fields.get('project', '') or title_text
        rows = [
            ('实验课程：', course),
            ('实验项目：', project),
            ('指导老师：', fields.get('instructor', '')),
            ('开课时间：', fields.get('term', '')),
            ('专\u3000\u3000业：', fields.get('major', '')),
            ('班\u3000\u3000级：', fields.get('class_name', '')),
            ('学生姓名：', fields.get('student', '')),
            ('学\u3000\u3000号：', fields.get('student_id', '')),
        ]
        for label, value in rows:
            p = rs.blank_paragraph(self.document, self.config, space_before=6, space_after=6, line_spacing=1.35)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            # 左缩进 6.0cm + 悬挂缩进 -2.5cm：标签起始在 3.5cm，超长项目名折行后对齐冒号后
            p.paragraph_format.left_indent = Cm(6.0)
            p.paragraph_format.first_line_indent = Cm(-2.5)
            self.add_run(p, label, bold=False, size=14.0)
            if value:
                self.add_run(p, value, bold=False, size=14.0)

    def _start_body_section(self):
        """分节进入正文：正文从第 1 页开始编页码，与封面/目录页脚完全解耦。"""
        body_section = self.document.add_section(WD_SECTION.NEW_PAGE)
        rs.apply_section_page(body_section, self.config)
        body_section.different_first_page_header_footer = False
        body_section.header.is_linked_to_previous = False
        body_section.first_page_header.is_linked_to_previous = False
        body_section.footer.is_linked_to_previous = False
        body_section.first_page_footer.is_linked_to_previous = False
        rs.add_page_number_footer(body_section, self.config, start=1)
        self.section = body_section
        self.has_cover_section = True

    def add_cover(self, lines, index):
        cover_cfg = self.config['cover']
        title_text = lines[index][2:].strip()
        index += 1

        subtitle_text = ''
        if cover_cfg['subtitle_from_next_line']:
            probe = index
            while probe < len(lines) and not lines[probe].strip():
                probe += 1
            if probe < len(lines):
                candidate = lines[probe].strip()
                # 不误把二级标题、列表、表格、代码块或公式当副标题
                if not candidate.startswith(('#', '|', '```', '$$', '>', '-', '*', '+')):
                    subtitle_text = candidate
                    index = probe + 1

        template = (cover_cfg.get('template') or '').strip().lower()
        footer_font = None
        footer_bold = True
        if template == 'scnu_lab':
            self._render_scnu_lab_cover(title_text, subtitle_text)
            footer_text = cover_cfg.get('footer_text', '') or '华南师范大学教务处'
            # 原模板页脚为华文新魏、三号（16pt）加粗
            footer_font = '华文新魏'
            footer_bold = True
        else:
            if template and template != 'default':
                self.warnings.append(f'不认识的封面模板 {template!r}，已退回默认封面。')
            self._render_default_cover(title_text, subtitle_text)
            footer_text = cover_cfg.get('footer_text', '') or ''

        # 封面与目录所在节：首页仅放封面页脚（可为空），目录页页脚留空，均不显示页码。
        rs.set_cover_footer(
            self.document.sections[-1], self.config, footer_text,
            size_pt=16.0, bold=footer_bold, font_name=footer_font,
        )

        toc_title = cover_cfg['toc_title']
        if toc_title:
            heading = rs.blank_paragraph(self.document, self.config, space_after=8)
            heading.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if cover_cfg.get('toc_page_break', True):
                heading.paragraph_format.page_break_before = True
            self.add_inline(heading, toc_title, True, self.config['sizes']['h1'])
            self.add_toc_field()

        # 封面/目录结束后立即分节，让正文独立成节并从第 1 页开始编页码。
        if self.config['headings'].get('page_break_level1', True):
            self._start_body_section()
        return index

    def add_toc_field(self):
        paragraph = rs.blank_paragraph(self.document, self.config)
        run = paragraph.add_run()
        rs.set_run_fonts(run._element.get_or_add_rPr(), self.config)
        begin = OxmlElement('w:fldChar')
        begin.set(qn('w:fldCharType'), 'begin')
        instruction = OxmlElement('w:instrText')
        instruction.set(qn('xml:space'), 'preserve')
        instruction.text = ' TOC \\o "1-2" \\h \\z \\u '
        separate = OxmlElement('w:fldChar')
        separate.set(qn('w:fldCharType'), 'separate')
        placeholder = OxmlElement('w:t')
        placeholder.text = self.config['cover']['toc_title'] or '目录'
        end = OxmlElement('w:fldChar')
        end.set(qn('w:fldCharType'), 'end')
        run._r.extend([begin, instruction, separate, placeholder, end])

    def add_heading(self, level, text, first_body):
        paragraph = self.document.add_paragraph(style=f'Heading {level}')
        headings = self.config['headings']
        break_here = False
        if first_body and headings['page_break_level1'] and not self.has_cover_section:
            # 只有前面存在非封面前置内容且未分节时才手动分页，避免空白页。
            if any(p.text.strip() for p in self.document.paragraphs[:-1]):
                break_here = True
        elif level == 1 and any(text.startswith(prefix) for prefix in headings['page_break_prefixes']):
            break_here = True
        if break_here:
            paragraph.paragraph_format.page_break_before = True
        self.add_inline(paragraph, text, True, allow_citations=False, allow_cross_refs=False)

    def add_code_block(self, lines, index):
        # 围栏可以带缩进：写在有序/无序列表项里的代码块，围栏和内容一起缩进若干个空格。
        # 结束围栏同样带缩进，所以按 strip 后的结果判断围栏；内容按开启围栏的缩进量
        # 整体去缩进，否则每一行都会多出一截空白。
        fence = lines[index]
        indent = len(fence) - len(fence.lstrip())
        language = fence.strip()[3:].strip()
        self.code_languages.append(language)
        index += 1
        while index < len(lines) and not lines[index].strip().startswith('```'):
            text = lines[index]
            if indent and text[:indent].strip() == '':
                text = text[indent:]
            paragraph = self.document.add_paragraph(style='Report Code')
            run = paragraph.add_run(text or ' ')
            rs.set_run_fonts(run._element.get_or_add_rPr(), self.config,
                             mono=self.config['code']['font'] == 'mono')
            run.font.size = Pt(self.config['sizes']['code'])
            paragraph.paragraph_format.keep_with_next = False
            if (self.config['code']['keep_with_next_for_text'] and language == 'text'
                    and index + 1 < len(lines) and lines[index + 1].startswith(' ')):
                paragraph.paragraph_format.keep_with_next = True
            index += 1
        index += 1
        gap = rs.blank_paragraph(self.document, self.config, line_spacing=Pt(4))
        gap.paragraph_format.space_after = Pt(2)
        gap.add_run().font.size = Pt(4)
        return index

    def add_math_block(self, lines, index):
        """解析 $$...$$ 独立公式块（支持单行/多行、\\tag{1} 或行尾 (1) 编号）。"""
        stripped = lines[index].strip()
        trailing_tag = None
        single = SINGLE_LINE_MATH_PATTERN.match(stripped)
        if single:
            raw_expr = single.group(1).strip()
            if single.group(2):
                trailing_tag = f'({single.group(2).strip()})'
            index += 1
        else:
            body_lines = []
            first_rest = stripped[2:].strip()
            if first_rest:
                body_lines.append(first_rest)
            index += 1
            while index < len(lines):
                cur = lines[index].strip()
                closing = CLOSING_MATH_PATTERN.match(cur)
                if closing:
                    if closing.group(1):
                        trailing_tag = f'({closing.group(1).strip()})'
                    index += 1
                    break
                if cur.endswith('$$'):
                    left = cur[:-2].strip()
                    if left:
                        body_lines.append(left)
                    index += 1
                    break
                body_lines.append(lines[index])
                index += 1
            raw_expr = '\n'.join(body_lines).strip()

        expr, tag_label = math_omml.extract_tag(raw_expr)
        if not tag_label and trailing_tag:
            tag_label = trailing_tag

        math_cfg = self.config.get('math', {})
        space_before = math_cfg.get('space_before', 4.0)
        space_after = math_cfg.get('space_after', 4.0)
        body_size = self.config['sizes']['body']

        if not math_cfg.get('enabled', True):
            p = rs.blank_paragraph(
                self.document, self.config,
                space_before=space_before, space_after=space_after, line_spacing=1.25,
            )
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            self.add_run(p, f'$${raw_expr}$$', size=body_size)
            return index

        try:
            omath_para = math_omml.latex_to_omath_para(expr, size_pt=body_size, config=self.config)
            self.math_count += 1
        except Exception as error:
            self.warnings.append(f'独立公式转换失败，已回退原文：{expr!r}（{error}）')
            p = rs.blank_paragraph(
                self.document, self.config,
                space_before=space_before, space_after=space_after, line_spacing=1.25,
            )
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            self.add_run(p, f'$${raw_expr}$$', size=body_size)
            return index

        if not tag_label:
            p = rs.blank_paragraph(
                self.document, self.config,
                space_before=space_before, space_after=space_after, line_spacing=1.25,
            )
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p._p.append(omath_para)
            return index

        # 带编号的独立公式：三列无框布局表（左空占位、中公式居中、右编号右对齐）
        total_w = rs.content_width_cm(self.config)
        num_w = min(float(math_cfg.get('number_width_cm', 1.6)), total_w * 0.2)
        mid_w = round(total_w - 2 * num_w, 4)
        widths = [num_w, mid_w, num_w]

        table = self.document.add_table(rows=1, cols=3)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        props = table._tbl.tblPr

        borders = OxmlElement('w:tblBorders')
        for name in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            border = OxmlElement('w:' + name)
            border.set(qn('w:val'), 'none')
            borders.append(border)
        props.append(borders)

        margins = OxmlElement('w:tblCellMar')
        for side, value in (
            ('top', int(round(space_before * 20))),
            ('bottom', int(round(space_after * 20))),
            ('left', 0),
            ('right', 0),
        ):
            item = OxmlElement('w:' + side)
            item.set(qn('w:w'), str(value))
            item.set(qn('w:type'), 'dxa')
            margins.append(item)
        props.append(margins)

        row = table.rows[0]
        row._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
        for column, width in zip(table.columns, widths):
            column.width = Cm(width)
        for cell, width in zip(row.cells, widths):
            cell.width = Cm(width)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.2

        mid_p = row.cells[1].paragraphs[0]
        mid_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        mid_p._p.append(omath_para)

        num_p = row.cells[2].paragraphs[0]
        num_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        self.add_run(num_p, tag_label, size=body_size)
        return index

    def add_table(self, rows):
        config = self.config
        tables = config['tables']
        widths = rs.table_widths(rows, config)
        columns = len(rows[0])
        style_mode = tables.get('style', 'three_line')
        header_fill = tables.get('header_fill', 'F2F2F2') or ''

        table = self.document.add_table(rows=0, cols=columns)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        props = table._tbl.tblPr

        borders = OxmlElement('w:tblBorders')
        if style_mode == 'three_line':
            line_color = tables.get('border_color', '000000')
            for name in ('top', 'bottom'):
                border = OxmlElement('w:' + name)
                border.set(qn('w:val'), 'single')
                border.set(qn('w:sz'), '12')
                border.set(qn('w:space'), '0')
                border.set(qn('w:color'), line_color)
                borders.append(border)
            for name in ('left', 'right', 'insideH', 'insideV'):
                border = OxmlElement('w:' + name)
                border.set(qn('w:val'), 'none')
                borders.append(border)
        else:
            line_color = tables.get('grid_border_color', tables.get('border_color', 'D9D9D9'))
            for name in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
                border = OxmlElement('w:' + name)
                border.set(qn('w:val'), 'single')
                border.set(qn('w:sz'), '5')
                border.set(qn('w:color'), line_color)
                borders.append(border)
        props.append(borders)

        margins = OxmlElement('w:tblCellMar')
        for side, value in (('top', 60), ('bottom', 60), ('left', 80), ('right', 80)):
            item = OxmlElement('w:' + side)
            item.set(qn('w:w'), str(value))
            item.set(qn('w:type'), 'dxa')
            margins.append(item)
        props.append(margins)

        for column, width in zip(table.columns, widths):
            column.width = Cm(width)

        center_values = set(tables['center_values'])
        data_row_count = max(len(rows) - 1, 0)
        keep_whole = data_row_count <= int(tables.get('keep_together_max_rows', 10))
        three_line_color = tables.get('border_color', '000000')

        for row_index, values in enumerate(rows):
            row = table.add_row()
            row_props = row._tr.get_or_add_trPr()
            row_props.append(OxmlElement('w:cantSplit'))
            if row_index == 0:
                row_props.append(OxmlElement('w:tblHeader'))
            for index, value in enumerate(values):
                cell = row.cells[index]
                cell.width = Cm(widths[index])
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                tc_pr = cell._tc.get_or_add_tcPr()
                if row_index == 0:
                    if header_fill:
                        shading = OxmlElement('w:shd')
                        shading.set(qn('w:fill'), header_fill)
                        tc_pr.append(shading)
                    if style_mode == 'three_line':
                        tc_borders = OxmlElement('w:tcBorders')
                        bottom = OxmlElement('w:bottom')
                        bottom.set(qn('w:val'), 'single')
                        bottom.set(qn('w:sz'), '6')
                        bottom.set(qn('w:space'), '0')
                        bottom.set(qn('w:color'), three_line_color)
                        tc_borders.append(bottom)
                        tc_pr.append(tc_borders)
                paragraph = cell.paragraphs[0]
                paragraph.style = 'Report Table'
                if keep_whole:
                    paragraph.paragraph_format.keep_with_next = row_index < len(rows) - 1
                else:
                    paragraph.paragraph_format.keep_with_next = row_index < 2
                paragraph.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
                if (row_index == 0 or value in center_values
                        or is_numeric_cell(value)):
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                self.add_inline(paragraph, value, row_index == 0, config['sizes']['table'])

        gap = rs.blank_paragraph(self.document, self.config, line_spacing=Pt(4))
        gap.paragraph_format.space_after = Pt(2)
        gap.add_run().font.size = Pt(4)

    def resolve_image(self, raw):
        candidate = unquote(raw.strip().strip('<>'))
        options = [self.source_dir / candidate, Path(candidate), self.source_dir / Path(candidate).name]
        for option in options:
            if option.is_file():
                return option
        return None

    def add_image(self, raw, has_caption, caption_text=None):
        path = self.resolve_image(raw)
        if path is None:
            self.warnings.append(f'找不到图片：{raw}')
            paragraph = self.document.add_paragraph()
            self.add_inline(paragraph, f'[缺失图片：{raw}]', allow_cross_refs=False)
            return
        with Image.open(path) as image:
            ratio = image.height / image.width
        images = self.config['images']
        max_width = images['max_width_cm'] or rs.content_width_cm(self.config)
        width = min(max_width, images['max_height_cm'] / ratio)
        paragraph = rs.blank_paragraph(self.document, self.config, space_before=6)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.keep_with_next = bool(has_caption)
        paragraph.paragraph_format.line_spacing = 1
        paragraph.add_run().add_picture(str(path), width=Cm(width))
        # 图题注在图片下方，把书签挂在图片段落上，点击「图 X」会直接定位到图片顶部。
        if has_caption and caption_text:
            cap_match = CAPTION_NUM_PATTERN.match(caption_text.strip())
            if cap_match and cap_match.group(1) == '图':
                self.add_bookmark(paragraph, make_bookmark_name('figure', cap_match.group(2)))

    def add_caption(self, text, keep_with_next=False, bold=False, kind=None):
        # 表题注写在表格上面，要跟着下面的表格走，否则容易被留在上一页页脚处。
        paragraph = self.document.add_paragraph(style='Caption')
        paragraph.paragraph_format.keep_with_next = bool(keep_with_next)
        self.add_inline(
            paragraph, text, bold=bold, size=self.config['sizes']['caption'],
            allow_citations=False, allow_cross_refs=False,
        )
        cap_match = CAPTION_NUM_PATTERN.match(text.strip())
        if cap_match and kind in ('figure', 'table'):
            self.add_bookmark(paragraph, make_bookmark_name(kind, cap_match.group(2)))

    def add_reference(self, text):
        paragraph = self.document.add_paragraph(style='Report Reference')
        ref_match = re.match(r'^\[(\d+)\]', text)
        if ref_match:
            num = int(ref_match.group(1))
            self.reference_numbers.add(num)
            self.add_bookmark(paragraph, make_bookmark_name('ref', num))
        self.add_inline(
            paragraph, text, size=self.config['sizes']['reference'],
            allow_citations=False, allow_cross_refs=False,
        )

    def add_numbered(self, text):
        paragraph = self.document.add_paragraph()
        fmt = paragraph.paragraph_format
        indent = self.config['lists']['number_hanging_indent_cm']
        fmt.left_indent = Cm(indent)
        fmt.first_line_indent = Cm(-indent)
        fmt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        self.add_inline(paragraph, text)

    def bullet_level(self, line):
        match = BULLET_PATTERN.match(line)
        if not match:
            return None
        indent = len(match.group(1).replace('\t', '    '))
        level = 0 if indent < 2 else (1 if indent < 4 else 2)
        chars = self.config['lists']['bullet_chars']
        return min(level, len(chars) - 1), match.group(2)

    def add_bullet(self, text, level):
        config = self.config
        indent = config['lists']['bullet_indent_cm']
        paragraph = self.document.add_paragraph()
        fmt = paragraph.paragraph_format
        fmt.left_indent = Cm(indent * (level + 1))
        fmt.first_line_indent = Cm(-indent)
        fmt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        fmt.tab_stops.add_tab_stop(Cm(indent * (level + 1)), WD_TAB_ALIGNMENT.LEFT)
        marker = config['lists']['bullet_chars'][level]
        self.add_inline(paragraph, f'{marker}\t{text}')

    def add_quote(self, text):
        paragraph = self.document.add_paragraph()
        fmt = paragraph.paragraph_format
        indent = self.config['lists']['quote_indent_cm']
        fmt.left_indent = Cm(indent)
        fmt.first_line_indent = Pt(0)
        self.paragraph_border(paragraph, 'left', 'BFBFBF', 12)
        self.add_inline(paragraph, text)

    def add_rule(self):
        paragraph = rs.blank_paragraph(self.document, self.config, space_before=6, space_after=6)
        self.paragraph_border(paragraph, 'bottom', 'BFBFBF', 6)

    def paragraph_border(self, paragraph, edge, color, size):
        ppr = paragraph._p.get_or_add_pPr()
        borders = ppr.find(qn('w:pBdr'))
        if borders is None:
            borders = OxmlElement('w:pBdr')
            ppr.append(borders)
        border = OxmlElement('w:' + edge)
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), str(size))
        border.set(qn('w:space'), '4')
        border.set(qn('w:color'), color)
        borders.append(border)

    # ------------------------------------------------------------------
    # 预扫描交叉引用目标 & 主循环
    # ------------------------------------------------------------------

    def prescan_targets(self, lines):
        """预扫描全文中真实存在的参考文献和图/表题注，确保只为存在的目标生成内部链接。"""
        self.available_refs.clear()
        self.available_figures.clear()
        self.available_tables.clear()

        captions = self.config['captions']
        index = 0
        prev_was_image = False
        while index < len(lines):
            stripped = lines[index].strip()
            if not stripped:
                index += 1
                continue
            if stripped.startswith('```'):
                prev_was_image = False
                index += 1
                while index < len(lines) and not lines[index].strip().startswith('```'):
                    index += 1
                index += 1
                continue
            if stripped.startswith('$$'):
                prev_was_image = False
                if SINGLE_LINE_MATH_PATTERN.match(stripped):
                    index += 1
                else:
                    index += 1
                    while index < len(lines):
                        cur = lines[index].strip()
                        index += 1
                        if CLOSING_MATH_PATTERN.match(cur) or cur.endswith('$$'):
                            break
                continue
            img_match = IMAGE_PATTERN.match(stripped)
            if img_match:
                prev_was_image = self.resolve_image(img_match.group(2)) is not None
                index += 1
                continue
            if self.reference_pattern.match(stripped):
                ref_match = re.match(r'^\[(\d+)\]', stripped)
                if ref_match:
                    self.available_refs.add(int(ref_match.group(1)))
                prev_was_image = False
                index += 1
                continue

            # 题注识别（与 build 主循环保持完全相同的贴近图/表条件）
            if (any(p.match(stripped) for p in self.figure_captions)
                    and (prev_was_image or not captions['require_preceding_image'])):
                cap = CAPTION_NUM_PATTERN.match(stripped)
                if cap and cap.group(1) == '图':
                    self.available_figures.setdefault(
                        cap.group(2), make_bookmark_name('figure', cap.group(2)),
                    )
            elif (any(p.match(stripped) for p in self.table_captions)
                  and (self.next_starts_table(lines, index) or not captions['require_following_table'])):
                cap = CAPTION_NUM_PATTERN.match(stripped)
                if cap and cap.group(1) == '表':
                    self.available_tables.setdefault(
                        cap.group(2), make_bookmark_name('table', cap.group(2)),
                    )
            prev_was_image = False
            index += 1

    def build(self, lines):
        self.prescan_targets(lines)
        config = self.config
        index = 0
        first_body = True
        buffer = []
        while index < len(lines):
            line = lines[index]
            stripped = line.strip()
            if not stripped:
                self.flush(buffer)
                index += 1
                continue
            if stripped.startswith('```'):
                self.flush(buffer)
                index = self.add_code_block(lines, index)
                continue
            if stripped.startswith('$$'):
                self.flush(buffer)
                index = self.add_math_block(lines, index)
                continue
            if stripped.startswith('# '):
                self.flush(buffer)
                index = self.add_cover(lines, index)
                continue
            heading = HEADING_PATTERN.match(stripped)
            if heading:
                self.flush(buffer)
                self.add_heading(len(heading.group(1)) - 1, heading.group(2), first_body)
                first_body = False
                index += 1
                continue
            if stripped.startswith('|'):
                self.flush(buffer)
                index = self.add_table_block(lines, index)
                continue
            image = IMAGE_PATTERN.match(stripped)
            if image:
                self.flush(buffer)
                following = index + 1
                while following < len(lines) and not lines[following].strip():
                    following += 1
                caption_text = lines[following].strip() if following < len(lines) else ''
                has_caption = bool(caption_text and any(
                    p.match(caption_text) for p in self.figure_captions
                ))
                self.add_image(image.group(2), has_caption, caption_text if has_caption else None)
                index += 1
                continue
            if RULE_PATTERN.match(stripped):
                self.flush(buffer)
                self.add_rule()
                index += 1
                continue
            bullet = self.bullet_level(line)
            if bullet:
                self.flush(buffer)
                self.add_bullet(bullet[1], bullet[0])
                index += 1
                continue
            if self.number_pattern.match(stripped):
                self.flush(buffer)
                self.add_numbered(stripped)
                index += 1
                continue
            if self.reference_pattern.match(stripped):
                self.flush(buffer)
                self.add_reference(stripped)
                index += 1
                continue
            if stripped.startswith('>'):
                self.flush(buffer)
                self.add_quote(stripped.lstrip('>').strip())
                index += 1
                continue
            kind = self.caption_kind(lines, index)
            if kind:
                self.flush(buffer)
                table_bold = (
                    kind == 'table'
                    and self.config['captions'].get('table_bold', True)
                )
                self.add_caption(
                    stripped, keep_with_next=(kind == 'table'), bold=table_bold, kind=kind,
                )
                index += 1
                continue
            buffer.append(stripped)
            index += 1
        self.flush(buffer)
        if not self.has_cover_section:
            rs.add_page_number_footer(self.document.sections[0], self.config, start=1)
        return self.document

    def add_table_block(self, lines, index):
        rows = []
        while index < len(lines) and lines[index].strip().startswith('|'):
            stripped = lines[index].strip()
            if is_separator_row(stripped):
                index += 1
                continue
            rows.append(split_row(stripped))
            index += 1
        if not rows:
            return index
        columns = max(len(row) for row in rows)
        if any(len(row) != columns for row in rows):
            self.warnings.append(f'表格列数不一致（最多 {columns} 列），已按最多列补齐。')
        normalized = [row + [''] * (columns - len(row)) for row in rows]
        self.add_table(normalized)
        return index


def build_document(markdown_path, config):
    source = Path(markdown_path).resolve()
    lines = source.read_text(encoding='utf-8').splitlines()
    builder = ReportBuilder(config, source)
    document = builder.build(lines)
    return document, builder
