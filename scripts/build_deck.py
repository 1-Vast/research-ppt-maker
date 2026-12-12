#!/usr/bin/env python3
"""Build a paper-explanation deck in the ivory-and-clay house style from a JSON spec.

Layouts and scientific data fields are documented in references/deck-spec.md. Text is measured with the installed fonts so blocks
stack instead of overlapping; text that still does not fit is shrunk to a floor
size and reported. The deck still needs full rendering and visual review.
"""
from __future__ import annotations

import argparse
import io
import json
import math
import os
import re
import sys
from decimal import Decimal
from functools import lru_cache
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_MARK
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from scientific_spec import audit_spec, first_change, result_data

W, H = 13.333, 7.5            # 16:9 canvas in inches
MX = 0.65                     # side margin
BOTTOM = 6.72                 # lowest edge of body content; the footer sits below
FLOOR = 13                    # smallest body size before a slide is reported as overfull

C = dict(canvas='FAF9F5', panel='F0EEE6', white='FFFFFF', hair='E0DDD3',
         ink='141413', ink2='3D3C38', muted='7A786F', faint='BDB9AE',
         clay='D97757', clay_deep='B5583A', clay_tint='F6E7DE',
         slate='5E7A94', olive='6B7F4E')

# The diagram and its key use the same encodings. These colours describe local
# relationships, not universal claims such as "blue = prior work".
GRAPH_EDGES = {
    'flow': dict(color='slate', dash=None, width=1.25, zh='数据流', en='Data flow'),
    'supervision': dict(color='clay_deep', dash=MSO_LINE_DASH_STYLE.DASH, width=1.25,
                        zh='训练监督', en='Supervision'),
    'feedback': dict(color='olive', dash=MSO_LINE_DASH_STYLE.DASH_DOT, width=1.25,
                     zh='状态反馈', en='State feedback'),
}
GRAPH_NODES = {
    'input': dict(fill='white', border='hair', zh='输入', en='Input'),
    'operation': dict(fill='panel', border='hair', zh='计算模块', en='Operation'),
    'output': dict(fill='clay_tint', border='hair', zh='输出', en='Output'),
}

FONT_DIRS = [Path(os.environ.get('WINDIR', 'C:/Windows')) / 'Fonts',
             Path(os.environ.get('LOCALAPPDATA', '~')).expanduser() / 'Microsoft/Windows/Fonts',
             Path('/Library/Fonts'), Path.home() / 'Library/Fonts', Path('/System/Library/Fonts'),
             Path('/usr/share/fonts'), Path('/usr/local/share/fonts'),
             Path.home() / '.local/share/fonts', Path.home() / '.fonts']
# role -> candidates (PowerPoint face, regular file, bold file, variable instance, collection index)
FONT_STACKS = {
    'serif': [('Noto Serif SC SemiBold', 'NotoSerifSC-VF.ttf', None, 'SemiBold', 0),
              ('STZhongsong', 'STZHONGS.TTF', None, None, 0), ('SimSun', 'simsun.ttc', None, None, 0),
              ('Noto Serif CJK SC', 'NotoSerifCJK-Regular.ttc', 'NotoSerifCJK-Bold.ttc', None, 2)],
    'serif_text': [('Noto Serif SC', 'NotoSerifSC-VF.ttf', None, 'Regular', 0),
                   ('STSong', 'STSONG.TTF', None, None, 0), ('SimSun', 'simsun.ttc', None, None, 0),
                   ('Noto Serif CJK SC', 'NotoSerifCJK-Regular.ttc', 'NotoSerifCJK-Bold.ttc', None, 2)],
    'sans': [('Microsoft YaHei', 'msyh.ttc', 'msyhbd.ttc', None, 0), ('DengXian', 'Deng.ttf', 'Dengb.ttf', None, 0),
             ('PingFang SC', 'PingFang.ttc', 'PingFang.ttc', None, 0),
             ('Noto Sans CJK SC', 'NotoSansCJK-Regular.ttc', 'NotoSansCJK-Bold.ttc', None, 2)],
    'math': [('Cambria Math', 'cambria.ttc', None, None, 1),
             ('DejaVu Math TeX Gyre', 'DejaVuMathTeXGyre.ttf', None, None, 0)],
}

LABELS = {
    'zh': dict(background='研究背景', method='方法框架', innovation='方法创新', evidence='实验结果',
               q_background='研究背景', q_method='方法框架',
               q_innovation='方法创新', q_evidence='实验结果',
               context='研究场景', example='例', prior='已有工作', did='进展', limit='不足',
               gap='研究需求', question='研究问题', approach='本文思路', idea='核心想法', first_page='原文首页',
               innov='创新点', before='已有方法', after='本文改进', why='主要作用', boundary='证据边界'),
    'en': dict(background='Context', method='Method', innovation='Novelty', evidence='Evidence',
               q_background='Why this work', q_method='How it works',
               q_innovation="What's new", q_evidence='What the evidence shows',
               context='Setting', example='Example', prior='Prior work', did='Achieved', limit='Limit',
               gap='Open problem', question='This paper asks', approach='This paper proposes', idea='Core idea', first_page='First page',
               innov='Change', before='Before', after='This paper', why='Why it helps', boundary='Limits'),
}

for labels, names in zip(LABELS.values(), (
    ('核心机制', '模型架构', '分阶段训练', '实验结果', '任务定义', '算例推演'),
    ('Mechanism', 'Architecture', 'Training stages', 'Experiments', 'Tasks', 'Worked example'),
)):
    for key, name in zip(('mechanism', 'architecture', 'training', 'experiment', 'tasks', 'walkthrough'), names):
        labels[key] = labels['q_' + key] = name


BOLD = re.compile(r'\*\*(.+?)\*\*')
INLINE = re.compile(r'_\{(.+?)\}|\^\{(.+?)\}|~\{(.+?)\}')
SCRIPTS = {1: 'sub', 2: 'sup', 3: 'small'}
SCALE = {'': 1.0, 'sub': 0.66, 'sup': 0.66, 'small': 0.75}
TOKEN = re.compile(r"[A-Za-z0-9\u00C0-\u024F\u0370-\u03FF.,:;!?%+\-_/'\"()\[\]=<>|~&*#@$]+ ?| +|.", re.S)
NO_LINE_START = set('，。、；：！？）》」』】,.;:!?)]}%’”')


def rgb(name: str) -> RGBColor:
    return RGBColor.from_string(C.get(name, name))


def runs_of(text: str) -> list[tuple[str, bool, str]]:
    """Split markup into (text, bold, script) runs: **bold**, _{sub}, ^{sup}, ~{small grey}."""
    out = []
    for i, part in enumerate(BOLD.split(text)):  # odd parts were inside ** **
        pos = 0
        for m in INLINE.finditer(part):
            out.append((part[pos:m.start()], i % 2 == 1, ''))
            out.append((m.group(m.lastindex), i % 2 == 1, SCRIPTS[m.lastindex]))
            pos = m.end()
        out.append((part[pos:], i % 2 == 1, ''))
    return [run for run in out if run[0]]


def paras(content) -> list[str]:
    items = content if isinstance(content, list) else [content]
    return [line for item in items if item is not None for line in str(item).split('\n')]


@lru_cache(maxsize=64)
def find_font_file(name: str | None) -> Path | None:
    for folder in FONT_DIRS if name else []:
        if (folder / name).is_file():
            return folder / name
        if folder.is_dir():
            match = next(folder.rglob(name), None)
            if match is not None:
                return match
    return None


def strip_style(shape) -> None:
    """Drop the theme style so shapes get no inherited outline or shadow."""
    style = shape._element.find(qn('p:style'))
    if style is not None:
        shape._element.remove(style)


def first_page_png(pdf: Path, page: int = 0, zoom: float = 2.0) -> bytes:
    try:
        import pymupdf
    except ImportError:
        import fitz as pymupdf
    with pymupdf.open(pdf) as doc:
        return doc[page].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False).tobytes('png')


class Fonts:
    """Pick the first installed font per role and measure text with it."""

    def __init__(self):
        self.face, self.chosen, self.cache = {}, {}, {}
        self.estimated_roles = set()
        for role, stack in FONT_STACKS.items():
            pick = next((c for c in stack if find_font_file(c[1])), None)
            self.face[role], self.chosen[role] = (pick or stack[0])[0], pick

    def width(self, text: str, role: str, bold: bool, size: float) -> float:
        font = self._load(role, bold)
        if font is None:  # no font file: CJK ~1 em, Latin ~0.56 em
            self.estimated_roles.add(role)
            return size * sum(1.0 if ord(ch) >= 0x2E80 else 0.56 for ch in text)
        return font.getlength(text) * size / 100

    def _load(self, role: str, bold: bool):
        key = (role, bold)
        if key not in self.cache:
            self.cache[key] = None
            pick = self.chosen.get(role)
            if pick:
                _, regular, bold_file, instance, index = pick
                try:
                    from PIL import ImageFont
                    font_path = find_font_file(bold_file) if bold and bold_file else None
                    font = ImageFont.truetype(str(font_path or find_font_file(regular)), 100, index=index)
                    if instance:
                        font.set_variation_by_name(instance)
                    self.cache[key] = font
                except Exception:
                    pass
        return self.cache[key]


class Deck:
    def __init__(self, spec: dict, base: Path):
        self.spec, self.base = spec, base
        self.L = LABELS[spec.get('lang', 'zh')]
        self.lang_tag = 'en-US' if spec.get('lang') == 'en' else 'zh-CN'  # enables CJK line-break rules
        self.fonts = Fonts()
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(W), Inches(H)
        self.warnings: list[str] = []
        self.page, self.cite, self.group = 0, spec.get('cite', ''), []
        self.group_start = 0
        self.compact_text = spec.get('compact_text', False)

    # ---------- primitives ----------
    def preferred_size(self, size: float, floor: float = FLOOR) -> float:
        return max(floor, size - 1.5) if self.compact_text else size

    def warn(self, message: str) -> None:
        self.warnings.append(f'slide {self.page}: {message}')

    def path(self, value: str) -> Path:
        p = Path(value)
        return p if p.is_absolute() else self.base / p

    def lines(self, para: str, role: str, size: float, width: float) -> int:
        limit, count, cur = width * 72 * 0.97, 1, 0.0
        for text, bold, script in runs_of(para):
            s = size * SCALE[script]
            for tok in TOKEN.findall(text):
                w = self.fonts.width(tok, role, bold, s)
                if w > limit and len(tok) > 1:  # PowerPoint breaks overlong tokens by character
                    for ch in tok:
                        cw = self.fonts.width(ch, role, bold, s)
                        count, cur = (count + 1, cw) if cur + cw > limit and cur else (count, cur + cw)
                elif cur + w <= limit or cur == 0 or tok[0] in NO_LINE_START:
                    cur += w
                else:
                    count, cur = count + 1, self.fonts.width(tok.lstrip(), role, bold, s)
        return count

    def height(self, content, size, width, role='sans', line=1.38, gap=0.45) -> float:
        ps = paras(content)
        n = sum(self.lines(p, role, size, width) for p in ps)
        return (n * size * line + max(0, len(ps) - 1) * gap * size) / 72

    def text(self, slide, x, y, w, content, size, role='sans', color='ink2', line=1.38, gap=0.45,
             align='l', emph=None, bold=False, spacing=None, h=None, anchor='t', draw=True) -> float:
        """Add a frameless text box; returns its measured height in inches."""
        height = self.height(content, size, w, role, line, gap)
        if not draw:
            return height
        box_h = height if h is None else h
        if box_h < height - 0.01:
            self.warn(f'text box clips measured text ({height:.2f} in in {box_h:.2f} in): {str(content)[:45]}')
        if min(x, y) < -0.01 or x + w > W + 0.01 or y + box_h > H + 0.01:
            self.warn(f'text box exceeds slide bounds: {str(content)[:45]}')
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(box_h))
        tf = box.text_frame
        tf.word_wrap, tf.auto_size = True, MSO_AUTO_SIZE.NONE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = dict(t=MSO_ANCHOR.TOP, m=MSO_ANCHOR.MIDDLE, b=MSO_ANCHOR.BOTTOM)[anchor]
        for i, ptext in enumerate(paras(content)):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = dict(l=PP_ALIGN.LEFT, c=PP_ALIGN.CENTER, r=PP_ALIGN.RIGHT)[align]
            p.line_spacing = Pt(size * line)
            p._p.get_or_add_pPr().set('hangingPunct', '1')
            if i:
                p.space_before = Pt(size * gap)
            for run_text, run_bold, script in runs_of(ptext):
                run = p.add_run()
                run.text = run_text
                tone = 'muted' if script == 'small' else emph if run_bold and emph else color
                self.style_run(run, role, size * (SCALE[script] if script == 'small' else 1), tone,
                               bold or run_bold, script, spacing)
        return height

    def style_run(self, run, role, size, color, bold=False, script='', spacing=None) -> None:
        font = run.font
        font.size, font.bold = Pt(size), bold
        font.color.rgb = rgb(color)
        rpr = run._r.get_or_add_rPr()
        rpr.set('lang', self.lang_tag)
        if script in ('sub', 'sup'):
            rpr.set('baseline', '-25000' if script == 'sub' else '30000')
        if spacing:
            rpr.set('spc', str(int(spacing * 100)))
        face = self.fonts.face[role]
        for tag, value in (('a:latin', face), ('a:ea', self.fonts.face['sans'] if role == 'math' else face),
                           ('a:cs', face)):
            el = rpr.find(qn(tag))
            (el if el is not None else etree.SubElement(rpr, qn(tag))).set('typeface', value)

    def fit(self, content, w, max_h, size, floor, label, keep_lines=False, **kw) -> tuple[float, float]:
        """Largest size (0.5 pt steps, not below floor) whose text fits max_h.

        keep_lines: shrink until every hand-broken line stays on one line (titles).
        """
        role, manual = kw.get('role', 'sans'), keep_lines and len(paras(content)) > 1
        while True:
            h = self.height(content, size, w, **kw)
            unbroken = not manual or all(self.lines(p, role, size, w) == 1 for p in paras(content))
            if (h <= max_h and unbroken) or size <= floor:
                break
            size -= 0.5
        if h > max_h + 0.01:
            self.warn(f'{label} needs {h:.2f} in but has {max_h:.2f} in at {size} pt')
        if not unbroken:
            self.warn(f'{label} still wraps a manually broken line at {size} pt')
        return size, h

    def largest(self, measures, size, avail, label, floor=FLOOR) -> float:
        """One body size for several blocks: the largest at which every measure(size) fits avail."""
        measures = measures if isinstance(measures, list) else [measures]
        while any(m(size) > avail + 0.005 for m in measures) and size > floor:
            size -= 0.5
        over = max(m(size) for m in measures) - avail
        if over > 0.01:
            self.warn(f'{label} overflows by {over:.2f} in even at {size} pt; cut text')
        return size

    def rect(self, slide, x, y, w, h, fill=None, line=None, lw=0.75, radius=0.0):
        kind = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
        shape = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
        strip_style(shape)
        if radius:
            shape.adjustments[0] = min(0.5, radius / min(w, h))
        if fill:
            shape.fill.solid()
            shape.fill.fore_color.rgb = rgb(fill)
        else:
            shape.fill.background()
        if line:
            shape.line.color.rgb, shape.line.width = rgb(line), Pt(lw)
        else:
            shape.line.fill.background()
        return shape

    def line(self, slide, x1, y1, x2, y2, color='hair', lw=0.75, head=False, dash=None):
        conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        strip_style(conn)
        conn.line.color.rgb, conn.line.width = rgb(color), Pt(lw)
        if dash is not None:
            conn.line.dash_style = dash
        if head:
            etree.SubElement(conn.line._get_or_add_ln(), qn('a:tailEnd'), type='triangle', w='med', len='med')
        return conn

    def badge(self, slide, x, y, d, label, fill='clay'):
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d))
        strip_style(dot)
        dot.fill.solid()
        dot.fill.fore_color.rgb = rgb(fill)
        dot.line.fill.background()
        tf = dot.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = str(label)
        self.style_run(run, 'serif', d * 72 * 0.46, 'white')

    def picture(self, slide, data: bytes, x, y, w, h, valign='m', border=None, shadow=False):
        from PIL import Image
        with Image.open(io.BytesIO(data)) as im:
            iw, ih = im.size
        scale = min(w / iw, h / ih)
        pw, ph = iw * scale, ih * scale
        px, py = x + (w - pw) / 2, y + ((h - ph) / 2 if valign == 'm' else 0)
        pic = slide.shapes.add_picture(io.BytesIO(data), Inches(px), Inches(py), Inches(pw), Inches(ph))
        if border:
            pic.line.color.rgb, pic.line.width = rgb(border), Pt(0.75)
        if shadow:
            effects = etree.SubElement(pic._element.spPr, qn('a:effectLst'))
            shade = etree.SubElement(effects, qn('a:outerShdw'), blurRad='165100', dist='50800',
                                     dir='5400000', algn='t', rotWithShape='0')
            colour = etree.SubElement(shade, qn('a:srgbClr'), val=C['ink'])
            etree.SubElement(colour, qn('a:alpha'), val='16000')
        return px, py, pw, ph

    def image_bytes(self, value) -> bytes:
        p = self.path(value)
        return first_page_png(p) if p.suffix.lower() == '.pdf' else p.read_bytes()

    # ---------- page furniture ----------
    def new_slide(self):
        self.page += 1
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = rgb('canvas')
        return slide

    def chrome(self, slide, sd: dict, layout: str) -> float:
        """Draw tracker, eyebrow, title and footer; return the top of the body area."""
        L = self.L
        if len(self.group) > 5 or len(self.group) != len(set(self.group)):
            tracker = f'**{self.page - self.group_start:02d} / {len(self.group):02d}**'
            self.text(slide, W - MX - 2, 0.44, 2, tracker, 10.5, color='faint',
                      emph='clay_deep', align='r', line=1.2)
        elif len(self.group) > 1:
            names = [f'**{L[k]}**' if k == layout else L[k] for k in self.group]
            self.text(slide, W - MX - 5.2, 0.44, 5.2, '　·　'.join(names), 10.5, color='faint',
                      emph='clay_deep', align='r', line=1.2)
        self.text(slide, MX, 0.44, 7.0, sd.get('eyebrow', L['q_' + layout]), 12, color='clay_deep',
                  spacing=1.2, line=1.2)
        size, h = self.fit(sd['title'], W - 2 * MX, 0.95, self.preferred_size(28, 23), 23, 'title', keep_lines=True,
                           role='serif', line=1.18, gap=0)
        self.text(slide, MX, 0.78, W - 2 * MX, sd['title'], size, role='serif', color='ink', line=1.18, gap=0)
        self.line(slide, MX, 7.0, W - MX, 7.0)
        source = sd.get('source', self.cite)
        if source:
            source_w = W - 2 * MX - 1.2
            fs, _ = self.fit(source, source_w, 0.23, 10, 9, 'source footer', line=1.2)
            self.text(slide, MX, 7.09, source_w, source, fs, color='muted', line=1.2)
        self.text(slide, W - MX - 1, 7.07, 1, f'{self.page:02d}', 11, role='serif', color='muted',
                  align='r', line=1.2)
        return 0.78 + h + 0.36

    def label(self, slide, x, y, w, text, color='clay_deep', draw=True) -> float:
        return self.text(slide, x, y, w, text, 12, color=color, spacing=1.2, line=1.2, draw=draw) + 0.1

    # ---------- layouts ----------
    def cover(self, sd: dict) -> None:
        slide, L = self.new_slide(), self.L
        self.cite = sd.get('cite', self.cite)
        px = 8.15
        self.rect(slide, px, 0, W - px, H, 'panel')
        if sd.get('first_page'):
            x, y, w, h = self.picture(slide, self.image_bytes(sd['first_page']), px + 0.6, 0.6,
                                      W - px - 1.2, 6.0, border='hair', shadow=True)
            self.text(slide, px + 0.3, y + h + 0.16, W - px - 0.6, sd.get('first_page_caption', L['first_page']),
                      10, color='muted', align='c', line=1.2)
        else:
            self.warn('cover has no first_page; add the paper first-page screenshot or PDF')
        x, w, y = 0.8, px - 1.45, 1.0
        if sd.get('eyebrow'):
            y += self.text(slide, x, y, w, sd['eyebrow'], 12, color='clay_deep', spacing=1.2, line=1.2) + 0.3
        size, h = self.fit(sd['title'], w, 2.45, self.preferred_size(36, 28), 28, 'cover title', keep_lines=True, role='serif',
                           line=1.16, gap=0)
        y += self.text(slide, x, y, w, sd['title'], size, role='serif', color='ink', line=1.16, gap=0) + 0.24
        if sd.get('original_title'):
            y += self.text(slide, x, y, w, sd['original_title'], 16, role='serif_text', line=1.3) + 0.18
        meta = [t for t in (sd.get('authors'), sd.get('affiliation')) if t]
        if meta:
            y += self.text(slide, x, y, w, meta, 12, color='muted', line=1.4, gap=0.2)
        if sd.get('idea'):
            size, h = self.fit(sd['idea'], w, 1.9, self.preferred_size(18, 15), 15, 'cover idea', line=1.5)
            top = 6.75 - h
            label_top = top - 0.12 - 12 * 1.2 / 72
            if label_top - 0.2 < y + 0.25:
                self.warn('cover idea collides with the title block; shorten title or idea')
            self.line(slide, x, label_top - 0.2, x + 0.5, label_top - 0.2, 'clay', 2)
            self.label(slide, x, label_top, w, L['idea'])
            self.text(slide, x, top, w, sd['idea'], size, color='ink', line=1.5, emph='clay_deep')

    def background(self, sd: dict) -> None:
        slide, L = self.new_slide(), self.L
        top = self.chrome(slide, sd, 'background')
        avail = BOTTOM - top
        ax, aw, bx, bw = MX, 3.45, 4.5, 4.5
        cx = bx + bw + 0.4
        cw, inner = W - MX - cx, W - MX - cx - 0.6
        ctx, prior, gap = sd.get('context', {}), sd.get('prior', []), sd.get('gap', {})
        example = [f"**{ctx.get('example_label', L['example'])}**", ctx['example']] if ctx.get('example') else None

        def context(z, draw=False):
            y = top + self.label(slide, ax, top, aw, ctx.get('label', L['context']), draw=draw)
            y += self.text(slide, ax, y, aw, ctx.get('text', ''), z, draw=draw)
            if example:
                eh = self.text(slide, 0, 0, aw - 0.36, example, z - 1.5, line=1.4, gap=0.25, draw=False) + 0.36
                y = max(y + 0.25, BOTTOM - eh) if draw else y + 0.25  # pin the example to the bottom edge
                if draw:
                    self.rect(slide, ax, y, aw, eh, 'panel', radius=0.06)
                    self.text(slide, ax + 0.18, y + 0.18, aw - 0.36, example, z - 1.5, line=1.4, gap=0.25,
                              emph='ink')
                y += eh
            return y - top

        def prior_col(z, draw=False):
            y = top + self.label(slide, bx, top, bw, sd.get('prior_label', L['prior']), color='slate', draw=draw)
            for i, item in enumerate(prior):
                if i:
                    if draw:
                        self.line(slide, bx, y + 0.12, bx + bw, y + 0.12)
                    y += 0.24
                start = y
                head = f"**{item['name']}**" + (f"　~{{{item['cite']}}}" if item.get('cite') else '')
                y += self.text(slide, bx + 0.2, y, bw - 0.2, head, z + 0.5, color='ink', line=1.3,
                               draw=draw) + 0.06
                body = [f"**{L['did']}**　{item['did']}" if item.get('did') else None,
                        f"**{L['limit']}**　{item['limit']}" if item.get('limit') else None]
                y += self.text(slide, bx + 0.2, y, bw - 0.2, [b for b in body if b], z - 1, line=1.38,
                               gap=0.3, emph='ink', draw=draw)
                if draw:
                    self.rect(slide, bx, start + 0.04, 0.04, y - start - 0.04, 'slate')
            return y - top

        def gap_col(z, draw=False, y0=0.0):
            y = y0 + self.label(slide, cx + 0.3, y0, inner, gap.get('label', L['gap']), draw=draw)
            y += self.text(slide, cx + 0.3, y, inner, gap.get('text', ''), z + 2.5, role='serif_text',
                           color='ink', line=1.45, emph='clay_deep', draw=draw)
            response = gap.get('approach') or gap.get('question')
            if response:
                y += 0.28
                y += self.label(slide, cx + 0.3, y, inner, L['approach'] if gap.get('approach') else L['question'], draw=draw)
                y += self.text(slide, cx + 0.3, y, inner, response, z - 0.5, color='ink', line=1.42,
                               draw=draw)
            return y - y0 + 0.6

        z = self.largest([context, prior_col, gap_col], self.preferred_size(15.5), avail, 'background columns')
        self.rect(slide, cx, top, cw, avail, 'clay_tint', radius=0.05)  # gap panel spans the body height
        self.rect(slide, cx, top, 0.06, avail, 'clay')
        mid = top + min(avail, max(context(z), prior_col(z))) / 2  # arrows sit beside the content
        for gx in (ax + aw + (bx - ax - aw) / 2, bx + bw + 0.2):
            self.line(slide, gx - 0.13, mid, gx + 0.13, mid, 'clay', 1.5, head=True)
        context(z, True)
        prior_col(z, True)
        gap_col(z, True, top + 0.3 + max(0, (avail - gap_col(z)) / 2))

    def _steps_row(self, slide, steps, x, y, w, z, draw=False, card_h=None) -> float:
        n, gapw, pad, d = len(steps), 0.42, 0.16, 0.3
        cw = (w - gapw * (n - 1)) / n
        heights = []
        for i, step in enumerate(steps):
            cx = x + i * (cw + gapw)
            name_w = cw - 2 * pad - d - 0.12
            nh = max(d, self.height(f"**{step['name']}**", z + 0.5, name_w, line=1.25))
            dh = self.height(step.get('text', ''), z, cw - 2 * pad, line=1.36)
            heights.append(pad + nh + 0.08 + dh + pad)
            if draw:
                key = step.get('key')
                self.rect(slide, cx, y, cw, card_h, 'clay_tint' if key else 'white',
                          line='clay' if key else 'hair', lw=1.25 if key else 0.75, radius=0.07)
                self.badge(slide, cx + pad, y + pad, d, step.get('badge', i + 1))
                self.text(slide, cx + pad + d + 0.12, y + pad + max(0, (d - nh) / 2), name_w,
                          f"**{step['name']}**", z + 0.5, color='ink', line=1.25, emph='ink')
                self.text(slide, cx + pad, y + pad + nh + 0.08, cw - 2 * pad, step.get('text', ''), z,
                          line=1.36, emph='ink')
                if i < n - 1:
                    self.line(slide, cx + cw + 0.08, y + pad + d / 2, cx + cw + gapw - 0.08, y + pad + d / 2,
                              'muted', 1.25, head=True)
        return max(heights)

    def _formula(self, slide, f: dict, x, y, w, draw=False) -> float:
        stacked = w < 7  # narrow panels put the note under the formula instead of beside it
        fw = w if stacked else w * 0.5
        nw = w - 0.5 if stacked else w - fw - 0.5
        fh = self.height(f['text'], 18, fw - 0.5, role='math', line=1.3)
        nh = self.height(f.get('note', ''), 13.5, nw, line=1.42) if f.get('note') else 0
        h = (fh + (nh + 0.14 if nh else 0) if stacked else max(fh, nh)) + 0.38
        if draw:
            self.rect(slide, x, y, w, h, 'panel', radius=0.06)
            fy = y + 0.19 if stacked else y + (h - fh) / 2
            self.text(slide, x + 0.25, fy, fw - 0.5, f['text'], 18, role='math', color='ink', line=1.3)
            if nh:
                nx, ny = (x + 0.25, fy + fh + 0.14) if stacked else (x + fw + 0.25, y + (h - nh) / 2)
                if not stacked:
                    self.line(slide, x + fw, y + 0.18, x + fw, y + h - 0.18, 'faint')
                self.text(slide, nx, ny, nw, f['note'], 13.5, line=1.42, emph='ink')
        return h

    def method(self, sd: dict) -> None:
        slide = self.new_slide()
        y = self.chrome(slide, sd, 'method')
        if sd.get('lede'):
            size, h = self.fit(sd['lede'], W - 2 * MX, 0.9, self.preferred_size(17, 15), 15, 'method lede', role='serif_text', line=1.42)
            y += self.text(slide, MX, y, W - 2 * MX, sd['lede'], size, role='serif_text', color='ink',
                           line=1.42, emph='clay_deep') + 0.28
        lanes = sd.get('lanes') or [dict(steps=sd.get('steps', []))]
        if sd.get('figure'):
            self._method_figure(slide, sd, lanes, y)
            return
        fh = self._formula(slide, sd['formula'], MX, 0, W - 2 * MX) if sd.get('formula') else 0
        area = BOTTOM - y - (fh + 0.28 if fh else 0)
        lw = 0.95 if any(lane.get('label') for lane in lanes) else 0
        rows_w = W - 2 * MX - lw

        def total(z):
            return sum(self._steps_row(slide, ln['steps'], 0, 0, rows_w, z) for ln in lanes) + \
                0.26 * (len(lanes) - 1)

        z = self.largest(total, self.preferred_size(14.5), area, 'method steps')
        ry = y + max(0, (area - total(z)) / 2)
        for lane in lanes:
            rh = self._steps_row(slide, lane['steps'], 0, 0, rows_w, z)
            if lane.get('label'):
                self.text(slide, MX, ry, lw - 0.15, f"**{lane['label']}**", 13, color='muted', emph='ink2',
                          h=rh, anchor='m', line=1.3)
            self._steps_row(slide, lane['steps'], MX + lw, ry, rows_w, z, True, card_h=rh)
            ry += rh + 0.26
        if fh:
            self._formula(slide, sd['formula'], MX, BOTTOM - fh, W - 2 * MX, True)

    def _method_figure(self, slide, sd, lanes, y) -> None:
        fig = sd['figure']
        fx, fw = MX, 6.55
        sx = fx + fw + 0.45
        sw = W - MX - sx
        cap_h = self.text(slide, fx, 0, fw, fig.get('caption', ''), 10.5, color='muted', line=1.3,
                          draw=False) if fig.get('caption') else 0
        px, py, pw, ph = self.picture(slide, self.image_bytes(fig['path']), fx, y, fw,
                                      BOTTOM - y - cap_h - 0.12, valign='t', border='hair')
        if fig.get('caption'):
            self.text(slide, fx, py + ph + 0.12, fw, fig['caption'], 10.5, color='muted', line=1.3)
        steps = [s for lane in lanes for s in lane['steps']]
        fh = self._formula(slide, sd['formula'], sx, 0, sw) if sd.get('formula') else 0
        d = 0.3

        def column(z, draw=False):
            yy = y
            for i, step in enumerate(steps):
                if i:
                    if draw:
                        self.line(slide, sx, yy + 0.13, W - MX, yy + 0.13)
                    yy += 0.26
                if draw:
                    self.badge(slide, sx, yy, d, step.get('badge', i + 1), 'clay' if step.get('key') else 'ink2')
                nh = self.text(slide, sx + d + 0.15, yy + 0.02, sw - d - 0.15, f"**{step['name']}**", z + 0.5,
                               color='ink', emph='ink', line=1.25, draw=draw)
                yy += max(d, nh) + 0.06
                yy += self.text(slide, sx + d + 0.15, yy, sw - d - 0.15, step.get('text', ''), z, line=1.38,
                                emph='ink', draw=draw)
            return yy - y

        z = self.largest(column, self.preferred_size(14.5), BOTTOM - y - (fh + 0.28 if fh else 0), 'method steps')
        column(z, True)
        if fh:
            self._formula(slide, sd['formula'], sx, BOTTOM - fh, sw, True)

    def innovation(self, sd: dict) -> None:
        slide, L = self.new_slide(), self.L
        top = self.chrome(slide, sd, 'innovation')
        c1, w1, c2, w2 = MX, 2.1, 3.0, 3.25  # the "this paper" column carries the most text
        c3 = c2 + w2 + 0.5
        w3 = W - MX - c3
        items = sd.get('items', [])
        summary_h = self.height(sd['summary'], 15.5, W - 2 * MX, role='serif_text', line=1.4) + 0.3 \
            if sd.get('summary') else 0
        head_h = 12 * 1.2 / 72 + 0.2

        def rows(z, draw=False):
            y = top + head_h
            for i, item in enumerate(items):
                body3 = [b for b in (item.get('after'), f"**{L['why']}**　{item['why']}" if item.get('why') else None)
                         if b]
                rh = 0.3 + max(0.4 + self.height(f"**{item['name']}**", z + 1.5, w1, line=1.3),
                                self.height(item.get('before', ''), z, w2, line=1.4),
                                self.height(body3, z, w3 - 0.5, line=1.4, gap=0.4))
                if draw:
                    self.text(slide, c1, y + 0.16, w1, f'{i + 1:02d}', 20, role='serif', color='clay', line=1.0)
                    self.text(slide, c1, y + 0.56, w1, f"**{item['name']}**", z + 1.5, color='ink', emph='ink',
                              line=1.3)
                    self.text(slide, c2, y + 0.16, w2, item.get('before', ''), z, line=1.4, emph='ink')
                    self.line(slide, c2 + w2 + 0.1, y + rh / 2, c3 - 0.1, y + rh / 2, 'clay', 1.5, head=True)
                    self.text(slide, c3 + 0.25, y + 0.16, w3 - 0.5, body3, z, color='ink', line=1.4, gap=0.4,
                              emph='clay_deep')
                    if i < len(items) - 1:
                        self.line(slide, c1, y + rh, c2 + w2, y + rh)
                        self.line(slide, c3 + 0.25, y + rh, W - MX - 0.25, y + rh, 'white', 1)
                y += rh
            return y - top

        z = self.largest(rows, self.preferred_size(15), BOTTOM - top - summary_h, 'innovation rows')
        body_h = rows(z)
        self.rect(slide, c3, top - 0.08, w3, body_h + 0.16, 'clay_tint', radius=0.05)
        self.label(slide, c1, top, w1, L['innov'], color='muted')
        self.label(slide, c2, top, w2, L['before'], color='slate')
        self.label(slide, c3 + 0.25, top + 0.04, w3 - 0.5, L['after'])
        rows(z, True)
        if sd.get('summary'):
            y = top + body_h + 0.3
            self.line(slide, MX, y + 0.02, MX + 0.5, y + 0.02, 'clay', 2)
            self.text(slide, MX, y + 0.16, W - 2 * MX, sd['summary'], 15.5, role='serif_text', color='ink',
                      line=1.4, emph='clay_deep')

    def _table(self, slide, spec, x, y, w, row_h) -> float:
        cols, rows = spec['columns'], spec['rows']
        size = self.preferred_size(min(16, max(FLOOR, row_h * 72 / 2.3)))  # taller rows get larger, easier-to-read figures
        hot = spec.get('highlight_row')
        widths = spec.get('widths') or [2.2] + [1] * (len(cols) - 1)
        if len(widths) != len(cols) or any(value <= 0 for value in widths):
            raise ValueError('table widths must have one positive value per column')
        frame = slide.shapes.add_table(len(rows) + 1, len(cols), Inches(x), Inches(y), Inches(w),
                                       Inches(row_h * (len(rows) + 1)))
        table = frame.table
        tbl_pr = table._tbl.tblPr
        tbl_pr.set('firstRow', '0')
        tbl_pr.set('bandRow', '0')
        style_id = tbl_pr.find(qn('a:tableStyleId'))
        if style_id is None:
            style_id = etree.SubElement(tbl_pr, qn('a:tableStyleId'))
        style_id.text = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'  # "No Style, No Grid"
        for j, cwid in enumerate(widths):
            table.columns[j].width = Inches(w * cwid / sum(widths))
        last = len(rows)
        for i in range(last + 1):
            table.rows[i].height = Inches(row_h)
            for j in range(len(cols)):
                cell = table.cell(i, j)
                cell.margin_left = cell.margin_right = Inches(0.1)
                cell.margin_top = cell.margin_bottom = Inches(0.02)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                lit = i > 0 and (i - 1 == hot or (i - 1, j) in spec.get('highlight_cells', ()))
                tc_pr = cell._tc.get_or_add_tcPr()
                rules = {'T': ('ink', 1.25) if i == 0 else None,  # booktabs: top, mid and bottom rules
                         'B': ('ink', 1.25) if i == last else ('ink2', 0.75) if i == 0 else ('hair', 0.5)}
                for pos, side in enumerate('LRTB'):
                    rule = rules.get(side)
                    ln = etree.Element(qn(f'a:ln{side}'), w=str(int((rule[1] if rule else 0) * 12700)))
                    if rule:
                        etree.SubElement(etree.SubElement(ln, qn('a:solidFill')), qn('a:srgbClr'), val=C[rule[0]])
                    else:
                        etree.SubElement(ln, qn('a:noFill'))
                    tc_pr.insert(pos, ln)
                if lit:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = rgb('clay_tint')
                else:
                    cell.fill.background()
                p = cell.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
                cell.text_frame.word_wrap = True
                cell.text_frame.auto_size = MSO_AUTO_SIZE.NONE
                cell_size = max(FLOOR, size - 1.5) if i == 0 else size
                p.line_spacing = Pt(cell_size * 1.15)
                p.space_before = p.space_after = Pt(0)
                run = p.add_run()
                run.text = str(cols[j] if i == 0 else rows[i - 1][j])
                measured_text = f'**{run.text}**' if i == 0 or lit else run.text
                required = self.height(measured_text, cell_size, w * widths[j] / sum(widths) - 0.20,
                                       line=1.15, gap=0)
                if required > row_h - 0.04 + 0.01:
                    self.warn(f'table cell ({i}, {j}) needs {required:.2f} in but has {row_h - 0.04:.2f} in; '
                              'widen the column, shorten its label or split the exhibit')
                if i == 0:
                    self.style_run(run, 'sans', cell_size, 'muted', bold=True)
                else:
                    self.style_run(run, 'sans', size, 'clay_deep' if lit else 'ink2', bold=lit)
        return row_h * (len(rows) + 1)

    def _chart(self, slide, spec, x, y, w, h, *, show_metric=True) -> None:
        categories, values = spec.get('categories'), spec.get('values')
        if not isinstance(categories, (list, tuple)) or not categories or not isinstance(values, (list, tuple)):
            raise ValueError('chart categories and values must be nonempty lists')
        if len(categories) != len(values):
            raise ValueError('chart categories and values must have equal lengths')
        if any(not isinstance(label, str) or not label.strip() for label in categories):
            raise ValueError('chart categories must be nonempty text labels')
        if len({label.strip() for label in categories}) != len(categories):
            raise ValueError('chart categories must be unique; give each comparison a distinct label')
        if any(isinstance(value, bool) or not isinstance(value, (int, float, Decimal)) or
               not math.isfinite(value) for value in values):
            raise ValueError('chart values must be finite numbers, not booleans')
        if spec.get('highlight') is not None and spec['highlight'] not in categories:
            raise ValueError('chart highlight must name an existing category')
        if spec.get('zero_origin', True) is not True:
            raise ValueError('built-in bars require a zero origin; use a separately verified chart for another scale')
        metric_label = spec.get('metric_label', spec.get('series', ''))
        if not isinstance(metric_label, str):
            raise ValueError('chart metric_label / series must be text')
        if any(value < 0 for value in spec['values']):
            raise ValueError('the built-in bars renderer supports nonnegative values only; '
                             'use a table or a separately verified signed chart for negative metrics')
        if show_metric and metric_label.strip():
            label_h = self.text(slide, x, y, w, f'**{metric_label}**', 13, line=1.18, gap=0)
            y, h = y + label_h + 0.10, h - label_h - 0.10
            if h < 0.70:
                raise ValueError('chart metric label leaves no room for bars; split the exhibit')
        data = CategoryChartData()
        data.categories = spec['categories']
        data.add_series(spec.get('series', ''), spec['values'])
        chart = slide.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(x), Inches(y), Inches(w), Inches(h),
                                       data).chart
        chart.has_legend = chart.has_title = False
        plot = chart.plots[0]
        plot.gap_width, plot.vary_by_categories, plot.has_data_labels = 55, False, True
        labels = plot.data_labels
        labels.number_format, labels.number_format_is_linked = spec.get('number_format', 'General'), False
        labels.position = XL_LABEL_POSITION.OUTSIDE_END
        for i, cat in enumerate(spec['categories']):
            fill = plot.series[0].points[i].format.fill
            fill.solid()
            fill.fore_color.rgb = rgb('clay' if cat == spec.get('highlight') else 'faint')
        axis = chart.category_axis
        axis.reverse_order, axis.major_tick_mark = True, XL_TICK_MARK.NONE
        axis.format.line.color.rgb = rgb('hair')
        # Bar length encodes magnitude. Auto-minimum with a hidden axis can make
        # 0.8 look several times larger than 0.7, even though data labels are right.
        high = float(max(spec['values']))
        pad = max(0.01, high * 0.16)
        chart.value_axis.minimum_scale = 0.0
        chart.value_axis.maximum_scale = high + pad
        chart.value_axis.visible = False
        chart.value_axis.has_major_gridlines = False
        chart.font.size, chart.font.color.rgb = Pt(13), rgb('ink2')
        chart.font.name = self.fonts.face['sans']
        etree.SubElement(chart.font._rPr, qn('a:ea')).set('typeface', self.fonts.face['sans'])

    def evidence(self, sd: dict) -> None:
        slide, L = self.new_slide(), self.L
        top = self.chrome(slide, sd, 'evidence')
        vx, vw = MX, 7.0
        rx = vx + vw + 0.5
        rw = W - MX - rx
        cap = sd.get('caption', '')
        cap_h = self.text(slide, vx, 0, vw, cap, 10.5, color='muted', line=1.35, draw=False) + 0.14 if cap else 0
        room = BOTTOM - top - cap_h
        if sd.get('table'):
            n = len(sd['table']['rows']) + 1
            vh = self._table(slide, sd['table'], vx, top, vw, min(0.6, max(0.4, room / n)))
            cap_y = top + vh + 0.14
        elif sd.get('chart'):
            self._chart(slide, sd['chart'], vx, top, vw, room)
            cap_y = top + room + 0.14
        elif sd.get('figure'):
            _, py, _, ph = self.picture(slide, self.image_bytes(sd['figure']), vx, top, vw, room, valign='t',
                                        border='hair')
            cap_y = py + ph + 0.14
        else:
            cap_y = top
            self.warn('evidence slide has no table, chart or figure')
        if cap:
            self.text(slide, vx, cap_y, vw, cap, 10.5, color='muted', line=1.35)
        points, boundary = sd.get('points', []), sd.get('boundary')
        note = [f"**{L['boundary']}**", boundary] if boundary else None

        def column(z, draw=False):
            y = top
            for i, point in enumerate(points):
                if i:
                    if draw:
                        self.line(slide, rx, y + 0.14, W - MX, y + 0.14)
                    y += 0.28
                if draw:
                    self.text(slide, rx, y, 0.5, f'{i + 1:02d}', 17, role='serif', color='clay', line=1.1)
                y += self.text(slide, rx + 0.55, y, rw - 0.55, point, z, line=1.42, emph='ink', draw=draw)
            if note:
                bh = self.text(slide, 0, 0, rw - 0.4, note, z - 1.5, line=1.4, gap=0.25, draw=False) + 0.36
                if draw:
                    self.rect(slide, rx, BOTTOM - bh, rw, bh, 'panel', radius=0.06)
                    self.text(slide, rx + 0.2, BOTTOM - bh + 0.18, rw - 0.4, note, z - 1.5, line=1.4, gap=0.25,
                              emph='ink')
                y += 0.3 + bh
            return y - top

        column(self.largest(column, self.preferred_size(15), BOTTOM - top, 'evidence column'), True)

    def _science_frame(self, sd, layout):
        slide = self.new_slide()
        science = sd['science']
        if 'source' not in sd:
            sources = {e['id']: e['source'] for e in self.spec['research']['evidence']}
            source_ids = list(science['evidence_ids'])
            if layout == 'training':
                source_ids.extend(e for stage in sd['stages'] for e in stage['evidence_ids'])
            if layout == 'tasks':
                selected = set(science['task_ids'])
                source_ids.extend(e for task in self.spec['research']['tasks'] if task['id'] in selected
                                  for e in task['training_evidence_ids'])
            if layout == 'experiment':
                selected = {panel['experiment_id'] for panel in sd['panels']}
                source_ids.extend(e for exp in self.spec['research']['experiments']
                                  if exp['id'] in selected for e in exp['evidence_ids'])
            source_ids = dict.fromkeys(source_ids)
            sd = dict(sd, source=' · '.join(sources[k] for k in source_ids))
        top = self.chrome(slide, sd, layout)
        w = W - 2 * MX
        lead = sd.get('lede', science['takeaway'])
        size, h = self.fit(lead, w, 0.57, 16, FLOOR, 'scientific lead')
        self.text(slide, MX, top - 0.12, w, lead, size)
        bottom = BOTTOM
        if sd.get('boundary'):
            size, h_note = self.fit(sd['boundary'], w, 0.47, 13, FLOOR, 'scope note')
            bottom -= h_note + 0.17
            self.text(slide, MX, bottom + 0.17, w, sd['boundary'], size, color='muted')
        return slide, top + h + 0.02, bottom, w

    def walkthrough(self, sd):
        """Compare one example in two aligned columns and expose the first change."""
        zh = self.lang_tag == 'zh-CN'
        prefix = '示意算例' if zh else 'Illustrative example'
        # A prediction reuses the upcoming example. Hidden answers never enter its shapes.
        slides = self.spec["slides"]
        pair = [sd]
        if 'show_steps' in sd:
            pair = [sd, slides[self.page + 1]]
        elif self.page and 'show_steps' in slides[self.page - 1]:
            pair = [slides[self.page - 1], sd]
        example = pair[-1]
        frame = dict(sd, lede=f"**{prefix}**    {example['given']}")
        slide, top, bottom, w = self._science_frame(frame, 'walkthrough')
        steps = example['steps']
        change = first_change(steps)
        takeaway = sd['science']['takeaway']
        fits = [self.fit(p['science']['takeaway'], w - .28, .72, 17, 14, 'example takeaway', line=1.3)
                for p in pair]
        size = fits[0 if 'show_steps' in sd else -1][0]
        h = max(height for _, height in fits)
        self.line(slide, MX, bottom - h, MX, bottom, 'clay', 3)
        self.text(slide, MX + .28, bottom - h, w - .28, takeaway, size, color='ink',
                  emph='clay_deep', line=1.3)
        heading = ['步骤' if zh else 'Step', example['left_label'], example['right_label'], '原因' if zh else 'Why']
        widths = [w * ratio for ratio in (.18, .235, .235, .35)]
        header_h = .49
        row_h = (bottom - h - .32 - top - header_h) / len(steps)
        if row_h < .42:
            self.warn('example has too little space for the steps')
            return
        for i, cells in enumerate([heading] + [[s[k] for k in ('name', 'left', 'right', 'why')] for s in steps]):
            y = top if not i else top + header_h + (i-1)*row_h
            height = row_h if i else header_h
            if i > sd.get('show_steps', len(steps)):
                if i == sd['show_steps'] + 1:
                    self.text(slide, MX, y, w, '你会怎样选？' if zh else 'What would you do next?', 17,
                              color='clay_deep', align='c', h=height, anchor='m')
                continue
            focus = i == change + 1
            if focus:
                self.rect(slide, MX, y, w, height, fill='clay_tint')
            self.line(slide, MX, y+height, MX+w, y+height, 'hair' if i else 'faint')
            x = MX
            for j, (value, width) in enumerate(zip(cells, widths)):
                centered = j in (1, 2)
                tone = 'clay_deep' if focus and j in (0, 2) else 'ink' if i else 'muted'
                fs, _ = self.fit(value, width-.24, height-.07, 15 if not i or j == 3 else 17,
                                 FLOOR, 'example cell', line=1.25)
                self.text(slide, x+.12, y, width-.24, value, fs, color=tone, bold=not i or (focus and j < 3),
                          line=1.25, align='c' if centered else 'l', h=height, anchor='m')
                x += width

    def mechanism(self, sd):
        self._graph(sd, 'mechanism')

    def architecture(self, sd):
        self._graph(sd, 'architecture')

    def _graph_legend(self, slide, sd, x, y, w, *, draw=True):
        """Measure and draw only the encodings used in this graph, at readable size."""
        language = 'en' if self.spec.get('lang') == 'en' else 'zh'
        labels = sd.get('legend_labels', {})
        edge_kinds = {edge.get('kind', 'flow') for edge in sd['edges']}
        node_kinds = {node.get('kind', 'operation') for node in sd['nodes']}
        items = [(key, style, 'line') for key, style in GRAPH_EDGES.items() if key in edge_kinds]
        items += [(key, style, 'node') for key, style in GRAPH_NODES.items()
                  if key in node_kinds and (len(node_kinds) > 1 or key in labels)]
        sample_w, text_gap, item_gap, row_gap = 0.48, 0.11, 0.32, 0.10
        size, offset, row_y, row_h = 13, 0.0, 0.0, 0.0
        for key, style, kind in items:
            label = labels.get(key, style[language])
            natural_w = max(sum(self.fonts.width(text, 'sans', bold, size * SCALE[script])
                                for text, bold, script in runs_of(paragraph))
                            for paragraph in paras(label)) / 72
            label_w = min(max(0.25, natural_w / 0.97 + 0.04), min(3.6, w - sample_w - text_gap))
            item_w = sample_w + text_gap + label_w
            label_h = self.height(label, size, label_w, line=1.18, gap=0)
            item_h = max(0.20, label_h)
            if offset and offset + item_w > w + 0.005:
                row_y += row_h + row_gap
                offset, row_h = 0.0, 0.0
            if draw:
                sx, sy = x + offset, y + row_y
                if kind == 'line':
                    self.line(slide, sx, sy + item_h / 2, sx + sample_w, sy + item_h / 2,
                              style['color'], style['width'], head=True, dash=style['dash'])
                else:
                    self.rect(slide, sx, sy + (item_h - 0.18) / 2, sample_w, 0.18,
                              fill=style['fill'], line=style['border'])
                self.text(slide, sx + sample_w + text_gap, sy + (item_h - label_h) / 2,
                          label_w, label, size, line=1.18, gap=0)
            offset += item_w + item_gap
            row_h = max(row_h, item_h)
        return row_y + row_h

    def _graph(self, sd, layout):
        slide, top, bottom, w = self._science_frame(sd, layout)
        nodes = sd['nodes']
        legend_h = self._graph_legend(slide, sd, MX, 0, w, draw=False)
        self._graph_legend(slide, sd, MX, bottom - legend_h, w)
        bottom -= legend_h + 0.16
        formula, formula_h = None, 0
        if sd.get('formula'):
            spec = sd['formula']
            legend = '   '.join(f"{s['id']} · {s['meaning']}" for s in spec['symbols'])
            formula = dict(spec, note=spec['note'] + '\n' + legend)
            formula_h = self._formula(slide, formula, MX, 0, w)
            bottom -= formula_h + 0.25

        rows, cols = sorted({n['row'] for n in nodes}), sorted({n['col'] for n in nodes})
        dx, dy = 0.33, 0.29
        cell_w = (w - dx * (len(cols) - 1)) / len(cols)
        cell_h = min(1.50, (bottom - top - dy * (len(rows) - 1)) / len(rows))
        if cell_h <= 0.35:
            self.warn('diagram has no room for its nodes')
            return
        if formula:
            formula_top = top + len(rows) * cell_h + (len(rows) - 1) * dy + 0.25
            self._formula(slide, formula, MX, formula_top, w, draw=True)
        positions = {
            n['id']: (MX + cols.index(n['col']) * (cell_w + dx),
                      top + rows.index(n['row']) * (cell_h + dy))
            for n in nodes
        }
        drawn_segments, drawn_routes = [], set()
        for edge in sd['edges']:
            kind = edge.get('kind', 'flow')
            style = GRAPH_EDGES[kind]
            color, dash = style['color'], style['dash']
            x1, y1 = positions[edge['from']]
            x2, y2 = positions[edge['to']]
            if x1 == x2:
                y1, y2 = (y1 + cell_h, y2) if y1 < y2 else (y1, y2 + cell_h)
                segments = [(x1 + cell_w / 2, y1, x2 + cell_w / 2, y2)]
            else:
                x1, x2 = (x1 + cell_w, x2) if x1 < x2 else (x1, x2 + cell_w)
                mid = (x1 + x2) / 2
                y1, y2 = y1 + cell_h / 2, y2 + cell_h / 2
                if y1 == y2:
                    segments = [(x1, y1, x2, y2)]
                else:
                    segments = [(x1, y1, mid, y1), (mid, y1, mid, y2), (mid, y2, x2, y2)]
            route = tuple(segments)
            if route in drawn_routes:
                self.warn(f"edge {edge['from']} → {edge['to']} shares the complete route of another edge; separate its meaning visually")
            drawn_routes.add(route)
            for j, segment in enumerate(segments):
                ax, ay, bx, by = segment
                for node_id, (nx, ny) in positions.items():
                    if node_id in (edge['from'], edge['to']):
                        continue
                    horizontal = ay == by and ny < ay < ny + cell_h and max(min(ax, bx), nx) < min(max(ax, bx), nx + cell_w)
                    vertical = ax == bx and nx < ax < nx + cell_w and max(min(ay, by), ny) < min(max(ay, by), ny + cell_h)
                    if horizontal or vertical:
                        self.warn(f"edge {edge['from']} → {edge['to']} crosses node {node_id}; rearrange nodes or use a custom route")
                # Opposite arrows on the same segment would hide feedback under a forward edge.
                if (bx, by, ax, ay) in drawn_segments:
                    self.warn(f"edge {edge['from']} → {edge['to']} overlaps an opposite arrow; use a separate route")
                drawn_segments.append(segment)
                self.line(slide, ax, ay, bx, by, color, style['width'], head=j == len(segments) - 1, dash=dash)
        for node in nodes:
            x, y = positions[node['id']]
            style = GRAPH_NODES[node.get('kind', 'operation')]
            self.rect(slide, x, y, cell_w, cell_h, fill=style['fill'], line=style['border'])
            detail = node.get('detail', '')
            content = [f"**{node['label']}**"] + ([detail] if detail else [])
            size, h = self.fit(content, cell_w - 0.24, cell_h - 0.17, 15, FLOOR, node['id'], gap=0.18)
            self.text(slide, x + 0.12, y + max(0.08, (cell_h - h) / 2), cell_w - 0.24,
                      content, size, gap=0.18, align='c')

    def tasks(self, sd):
        """Explain the task-specific readout without presenting it as the state transition."""
        slide, top, bottom, w = self._science_frame(sd, 'tasks')
        task_by_id = {task['id']: task for task in self.spec['research']['tasks']}
        modules = {module['id']: module['label'] for module in self.spec['research']['modules']}
        selected = [task_by_id[key] for key in sd['science']['task_ids']]
        cw = (w - 0.30 * (len(selected) - 1)) / len(selected)
        english = self.spec.get('lang') == 'en'
        labels = ('Given', 'Readout', 'Predict', 'Prediction unit', 'Comparison unit', 'Uses', 'Head training', 'Scope') if english else (
            '已知输入', '转换方式', '预测输出', '预测单位', '比较单位', '使用模块', '读出训练', '输出含义')
        for i, task in enumerate(selected):
            content = [f"**{task.get('label', task['target'])}**"]
            rows = [(labels[0], task['input']), (labels[1], task['readout']), (labels[2], task['output'])]
            for key, label in (('prediction_unit', labels[3]), ('comparison_unit', labels[4])):
                if task.get(key):
                    rows.append((label, task[key]))
            rows.append((labels[5], ' / '.join(modules[key] for key in task['module_ids'])))
            if task.get('head_training'):
                rows.append((labels[6], task['head_training']))
            rows.append((labels[7], task['claim_scope']))
            content.extend(f'**{label}**  {value}' for label, value in rows)
            size, _ = self.fit(content, cw - 0.40, bottom - top - 0.40, 15, FLOOR, task['id'], gap=0.22)
            x = MX + i * (cw + 0.30)
            self.rect(slide, x, top, cw, bottom - top, fill='panel', line='hair')
            self.text(slide, x + 0.20, top + 0.20, cw - 0.40, content, size, gap=0.22)

    def training(self, sd):
        slide, top, bottom, w = self._science_frame(sd, 'training')
        if self.spec.get('lang') == 'en':
            labels = ('Data', 'Supervision', 'Updates', 'Frozen', 'Inherits')
        else:
            labels = ('数据', '监督', '更新', '冻结', '继承')
        stage_names = {stage['id']: stage['label'] for page in self.spec['slides']
                       if page.get('layout') == 'training' for stage in page['stages']}
        stages = sd['stages']
        rich = any('learning' in stage for stage in stages)
        columns = min(2, len(stages)) if rich else len(stages)
        nrows = (len(stages) + columns - 1) // columns
        cw = (w - 0.25 * (columns - 1)) / columns
        max_card_h = (bottom - top - 0.25 * (nrows - 1)) / nrows
        module_names = {module['id']: module['label'] for module in self.spec['research']['modules']}
        english = self.spec.get('lang') == 'en'
        cards = []
        for stage in stages:
            inherits = stage.get('inherits', [])
            if 'learning' in stage:
                learning = stage['learning']
                none = 'None' if english else '无'
                rows = [
                    ('Data' if english else '数据', stage['data']),
                    ('Given → target' if english else '输入 → 目标', learning['input'] + ' → ' + learning['target']),
                    ('Loss' if english else '优化目标', learning['loss']),
                    ('Updates' if english else '更新参数', ' / '.join(module_names[key] for key in learning['trainable_module_ids']) or none),
                    ('Frozen' if english else '固定参数', ' / '.join(module_names[key] for key in learning['frozen_module_ids']) or none),
                ]
                if learning.get('prediction'):
                    rows[1:2] = [('Input' if english else '输入', learning['input']),
                                 ('Prediction' if english else '模型预测', learning['prediction']),
                                 ('Supervision' if english else '真实监督', learning['target'])]
                action = learning['action']
                if action['mode'] == 'conditioned':
                    rows.append(('Action' if english else '动作条件', action['representation'] + '；' + action['injection']))
                else:
                    rows.append(('Action' if english else '动作条件', 'Not used in this stage' if english else '本阶段不使用动作'))
                if learning.get('rollout'):
                    rollout = learning['rollout']
                    modes = {'single_step': ('single step', '单步'), 'teacher_forced': ('observed intermediate state', '实测中间态'),
                             'free_running': ('predicted intermediate state', '预测中间态'), 'mixed': ('mixed', '混合展开')}
                    mode = modes[rollout['mode']][0 if english else 1]
                    rows.append(('Rollout' if english else '状态展开', mode + ' · ' + rollout['state_source']))
                rows.append(('Sample / split' if english else '样本 / 划分', learning['sample_unit'] + ' / ' + learning['split_unit']))
                if inherits:
                    rows.append((labels[-1], ' / '.join(stage_names[key] for key in inherits)))
                content = [f"**{stage['label']}**"] + [f'**{label}**  {value}' for label, value in rows]
            else:
                items = [stage[key] for key in ('data', 'supervision', 'updates', 'frozen')]
                if inherits:
                    items.append(' / '.join(stage_names[key] for key in inherits))
                content = [f"**{stage['label']}**"] + [f'**{label}**  {item}' for label, item in zip(labels, items)]
            size, h = self.fit(content, cw - 0.32, max_card_h - 0.40, 15, FLOOR, stage['id'], gap=0.20)
            cards.append((content, size, h))
        card_h = max(h for _, _, h in cards) + 0.40
        for i, (stage, (content, size, _)) in enumerate(zip(stages, cards)):
            x, y = MX + (i % columns) * (cw + 0.25), top + (i // columns) * (card_h + 0.25)
            self.rect(slide, x, y, cw, card_h, fill='panel', line='hair')
            self.text(slide, x + 0.16, y + 0.20, cw - 0.32, content, size, gap=0.20)
            if i % columns and stages[i - 1]['id'] in stage.get('inherits', []):
                mid = y + card_h / 2
                self.line(slide, x - 0.25, mid, x, mid, 'olive', 1.25, head=True)

    def _differences(self, slide, panel, exp, names, values, x, y, w, h):
        """Keep raw values beside signed improvements using a shared symmetric scale."""
        zh = self.lang_tag == 'zh-CN'
        methods = exp['comparisons']
        base = next(i for i, m in enumerate(methods) if m['id'] == panel['baseline'])
        others = [i for i in range(len(methods)) if i != base]
        sign = 1 if exp['metric']['direction'] == 'maximize' else -1
        gains = [[(row[i] - row[base]) * sign for i in others] for row in values]
        limit = max(abs(g) for row in gains for g in row) or Decimal(1)
        digits = max(panel.get('precision', 3), max(-v.as_tuple().exponent for r in values for v in r))
        if digits > 8:
            raise ValueError('Rescale the metric so paired changes can be shown within eight decimals')
        fmt = f'.{digits}f'
        rh = h / (len(names) + 1)
        if rh < .37:
            self.warn('paired differences are too dense')
            return
        label_w = w * .14
        bw = w * .14
        col = (w - label_w - bw) / len(others)
        def cell(left, row, width, text, tone='ink', bold=False):
            size, _ = self.fit(text, width-.08, rh-.04, 15, FLOOR, 'difference label',
                               line=1.15, keep_lines=True)
            self.text(slide, left+.04, y+row*rh, width-.08, text, size, color=tone, bold=bold,
                      align='c', h=rh, anchor='m', line=1.15)
        cell(x, 0, label_w, panel.get('row_header', '分组' if zh else 'Group'), 'muted')
        cell(x+label_w, 0, bw, methods[base]['label'], bold=True)
        for r, (name, row) in enumerate(zip(names, values), 1):
            self.line(slide, x, y+r*rh, x+w, y+r*rh)
            cell(x, r, label_w, name)
            cell(x+label_w, r, bw, format(row[base], fmt))
        for j, index in enumerate(others):
            left = x + label_w + bw + j*col
            raw, radius = col*.36, col*.20
            zero = left+raw+radius+.04
            self.line(slide, left, y, left, y+h)
            cell(left, 0, raw, methods[index]['label'], bold=True)
            cell(zero-radius, 0, radius*2, '变差  0  改善' if zh else 'Worse  0  Better', 'muted')
            cell(left+col*.78, 0, col*.22, '差值' if zh else 'Gain', 'muted')
            self.line(slide, zero, y+rh, zero, y+h, 'faint', 1.4)
            for r, (row, delta) in enumerate(zip(values, gains), 1):
                cell(left, r, raw, format(row[index], fmt))
                g = delta[j]
                tone = 'slate' if g > 0 else 'clay_deep' if g < 0 else 'muted'
                length = float(abs(g)/limit)*radius
                if length:
                    self.rect(slide, zero if g > 0 else zero-length, y+(r+.5)*rh-.08, length, .16, tone)
                cell(left+col*.78, r, col*.22, format(g, '+'+fmt) if g else format(0, fmt), tone, True)

    def experiment(self, sd):
        slide, top, bottom, w = self._science_frame(sd, 'experiment')
        experiments = {e['id']: e for e in self.spec['research']['experiments']}
        tasks = {task['id']: task for task in self.spec['research'].get('tasks', [])}
        gap = 0.31
        panels = sd['panels']
        pw = (w - gap * (len(panels) - 1)) / len(panels)
        experiment_ids = {p['experiment_id'] for p in panels}
        common_protocol = len(experiment_ids) == 1
        if common_protocol:
            common = experiments[panels[0]['experiment_id']]
            english = self.spec.get('lang') == 'en'
            context = [f"{common['dataset']} · {common['split']}",
                       ('Train: ' if english else '训练：') + common['training_inputs'] +
                       ('; Test: ' if english else '；测试：') + common['test_inputs'] + ' → ' + common['target']]
            units = [common[key] for key in ('sample_unit', 'split_unit', 'evaluation_unit') if common.get(key)]
            if units:
                context.append(('Sample / split / evaluation: ' if english else '样本 / 划分 / 评价：') + ' / '.join(units))
            size, context_h = self.fit(context, w - 0.30, 0.96, 13, FLOOR, 'shared experiment protocol', gap=0.10)
            self.text(slide, MX + 0.15, top, w - 0.30, context, size, gap=0.10)
            top += context_h + 0.12
            steps = common.get('protocol', [])
            if steps:
                box_w = (w - 0.22 * (len(steps) - 1)) / len(steps)
                if box_w <= 0.30:
                    raise ValueError('too many protocol steps for one row; split the experiment explanation')
                measured = [self.fit(step, box_w - 0.20, 0.60, 14, FLOOR, 'experiment timeline', gap=0)
                            for step in steps]
                box_h = max(height for _, height in measured) + 0.18
                for j, (step, (size, height)) in enumerate(zip(steps, measured)):
                    sx = MX + j * (box_w + 0.22)
                    self.rect(slide, sx, top, box_w, box_h, fill='panel', line='hair')
                    self.text(slide, sx + 0.10, top + (box_h - height) / 2, box_w - 0.20,
                              step, size, gap=0, align='c')
                    if j:
                        self.line(slide, sx - 0.22, top + box_h / 2, sx, top + box_h / 2,
                                  'olive', 1.25, head=True)
                top += box_h + 0.20
        english = self.spec.get('lang') == 'en'
        for i, panel in enumerate(panels):
            exp = experiments[panel['experiment_id']]
            keys, names, values, targets, best, means, derived = result_data(exp, exp['id'])
            metric = exp['metric']
            direction = {'minimize': '↓', 'maximize': '↑',
                         'target_match': 'closer to observed' if english else '接近实测'}[metric['direction']]
            precision = panel.get('precision', 3)
            # Preserve distinguishable source values when a requested display precision would hide their order.
            # This is a numeric display rule, not a statistical significance test.
            def hidden_order(digits):
                def order(a, b):
                    return (a > b) - (a < b)
                for row, target in zip(values, targets):
                    shown = [Decimal(format(value, f'.{digits}f')) for value in row]
                    if target is not None:
                        shown_target = Decimal(format(target, f'.{digits}f'))
                        original_scores = [abs(value - target) for value in row]
                        shown_scores = [abs(value - shown_target) for value in shown]
                    else:
                        original_scores, shown_scores = row, shown
                    if any(order(a, b) != order(shown_scores[j], shown_scores[k])
                           for j, a in enumerate(original_scores)
                           for k, b in enumerate(original_scores) if j < k):
                        return True
                return False
            if panel['view'] == 'table' and hidden_order(precision):
                source_values = [value for row in values for value in row] + [target for target in targets if target is not None]
                source_precision = max(max(0, -value.as_tuple().exponent) for value in source_values)
                precision = max(precision, min(8, source_precision))
            fmt = f'.{precision}f'
            x = MX + i * (pw + gap)
            head = panel.get('heading', exp['question'])
            protocol = [f'**{head}**', f"{exp['dataset']} · {exp['split']}",
                        ('Train  ' if english else '训练  ') + exp['training_inputs'],
                        ('Test  ' if english else '测试  ') + exp['test_inputs'] + ' → ' + exp['target']]
            if common_protocol:
                protocol = [f'**{head}**']
            if i == 0 or exp['id'] != panels[i - 1]['experiment_id']:
                if exp.get('task_id') and not common_protocol:
                    task = tasks[exp['task_id']]
                    protocol.insert(1, ('Task  ' if english else '任务  ') + task.get('label', task['target']))
                units = [(label, exp[key]) for key, label in (
                    ('sample_unit', 'Sample' if english else '样本'),
                    ('split_unit', 'Split unit' if english else '划分单位'),
                    ('evaluation_unit', 'Evaluation' if english else '评价单位')) if exp.get(key)]
                if units and not common_protocol:
                    protocol.append('；'.join(f'{label}：{value}' for label, value in units))
                protocol.extend(f"{c['label']} · {c['controlled_change']}" for c in exp['comparisons']
                                if 'controlled_change' in c)
            else:
                protocol = [f'**{head}**']
            if len(experiment_ids) > 1 and exp.get('protocol'):
                protocol.append(' → '.join(exp['protocol']))
            aggregation = ''
            if panel['view'] == 'bars':
                weighted = exp.get('aggregation') == 'weighted'
                aggregation = (' · weighted mean' if weighted else ' · row mean') if english else (
                    ' · 加权均值' if weighted else ' · 等权均值')
            protocol.append(f"{metric['name']}  {direction}{aggregation}")
            if metric.get('meaning') and (not common_protocol or i == 0):
                protocol.append(metric['meaning'])
            if panel['view'] == 'table' and hidden_order(precision):
                protocol.append('Ranking uses source precision; rounded values cannot express the full ordering.' if english else
                                '高亮按源精度比较；显示值不能完整表达源值排序。')
            size, h = self.fit(protocol, pw - 0.28, (bottom - top) * 0.59, 14, FLOOR, exp['id'], gap=0.11)
            self.rect(slide, x, top, pw, bottom - top, fill='white', line='hair')
            self.text(slide, x + 0.14, top + 0.10, pw - 0.28, protocol, size, gap=0.11)
            y = top + h + 0.21
            if panel.get('show_derived') and derived:
                labels = {c['id']: c['label'] for c in exp['comparisons']}
                lines = []
                for claim, value in derived:
                    kind = claim['kind']
                    rendered = format(value, '.1%') if kind == 'relative_improvement' else format(value, fmt)
                    if kind == 'best_rows':
                        rendered = f'{value}/{len(names)}'
                    label = claim.get('label', labels[claim['method']] + ' · ' + kind)
                    lines.append(f'{label}  {rendered}')
                size, sh = self.fit(lines, pw - 0.28, 0.77, 13, FLOOR, 'derived metrics', gap=0.10)
                self.text(slide, x + 0.14, bottom - sh - 0.10, pw - 0.28, lines, size, gap=0.10)
            else:
                sh = 0
            room = bottom - 0.17 - sh - y
            if room < 0.7:
                self.warn(f"{exp['id']} has no room for its result exhibit")
                continue
            if panel['view'] == 'differences':
                self._differences(slide, panel, exp, names, values, x+.14, y, pw-.28, room)
            elif panel['view'] == 'bars':
                proposed = next((c['label'] for c in exp['comparisons'] if c['role'] == 'proposed'), None)
                chart = dict(categories=[c['label'] for c in exp['comparisons']],
                             values=[float(means[k]) for k in keys], highlight=proposed,
                             series=metric['name'], number_format='0' + ('.' + '0' * precision if precision else ''),
                             zero_origin=True)
                self._chart(slide, chart, x + 0.14, y, pw - 0.28, room, show_metric=False)
            else:
                columns = [panel.get('row_header', 'Dataset' if english else '数据集')] + [
                    c['label'] for c in exp['comparisons']]
                rows = [[name] + [format(v, fmt) for v in row] for name, row in zip(names, values)]
                if metric['direction'] == 'target_match':
                    columns.append('Observed' if english else '实测')
                    for row, target in zip(rows, targets):
                        row.append(format(target, fmt))
                cells = {(r, c + 1) for r, winners in enumerate(best) for c in winners}
                rh = min(0.49, room / (len(rows) + 1))
                if rh < 0.35:
                    self.warn(f"{exp['id']} result rows are too dense")
                self._table(slide, dict(columns=columns, rows=rows, highlight_cells=cells),
                            x + 0.14, y, pw - 0.28, rh)

    # ---------- build ----------
    def build(self, out: Path, *, strict_layout=False) -> None:
        slides = self.spec['slides']
        audit_spec(self.spec, slides)
        for i, sd in enumerate(slides):
            layout = sd.get('layout')
            if layout not in ('cover', 'background', 'method', 'innovation', 'evidence',
                              'mechanism', 'architecture', 'training', 'experiment', 'tasks', 'walkthrough'):
                raise ValueError(f'slide {i + 1}: unknown layout {layout!r}')
            if layout == 'cover' or i == 0:
                end = next((j for j in range(i + 1, len(slides)) if slides[j].get('layout') == 'cover'), len(slides))
                self.group_start = i + int(layout == 'cover')
                self.group = [s['layout'] for s in slides[i:end] if s['layout'] != 'cover']
            getattr(self, layout)(sd)
            if 'speaker_notes' in sd:
                self.prs.slides[-1].notes_slide.notes_text_frame.text = sd['speaker_notes']
        if self.fonts.estimated_roles:
            self.warn('font files unavailable for measurement: ' + ', '.join(sorted(self.fonts.estimated_roles)) +
                      '; install matching fonts before strict layout validation')
        if strict_layout and self.warnings:
            raise ValueError('Layout checks failed:\n' + '\n'.join(self.warnings))
        out.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(out)


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('spec', type=Path, help='deck spec JSON (references/deck-spec.md)')
    parser.add_argument('-o', '--output', type=Path, help='output .pptx (default: spec "output")')
    parser.add_argument('--strict-layout', action='store_true', help='block saving when layout warnings remain')
    args = parser.parse_args(argv)
    spec = json.loads(args.spec.read_text(encoding='utf-8'))
    base = args.spec.resolve().parent
    out = args.output or (base / spec['output'] if spec.get('output') else None)
    if out is None:
        parser.error('give -o or an "output" field in the spec')
    deck = Deck(spec, base)
    try:
        deck.build(out.resolve(), strict_layout=args.strict_layout)
    except (KeyError, TypeError, ValueError) as exc:
        parser.exit(1, f'Build failed: {exc}\n')
    fonts = ', '.join(f'{role}={face}' + ('' if deck.fonts.chosen[role] else ' (not installed)')
                      for role, face in deck.fonts.face.items())
    print(f'Saved {deck.page} slides: {out.resolve()}\nFonts: {fonts}')
    for message in deck.warnings:
        print(f'WARNING {message}')
    return 0


if __name__ == '__main__':
    raise SystemExit(main(sys.argv[1:]))
