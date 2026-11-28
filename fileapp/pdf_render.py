"""Conversor DOCX -> PDF próprio do FileApp (não precisa do Microsoft Word).

Mantém o conteúdo e a formatação mais comum: títulos, negrito, itálico,
sublinhado, tamanho e cor de fonte, alinhamento, recuos, espaçamento,
listas, tabelas, imagens, quebras de página e tamanho/margens da página.
"""

from __future__ import annotations

import io
import os
from xml.sax.saxutils import escape

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.table import Table as _DocxTable
from docx.text.paragraph import Paragraph as _DocxParagraph

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (Image, PageBreak, Paragraph, SimpleDocTemplate,
                                Spacer, Table, TableStyle)

from .core import _iter_blocks

EMU_PER_PT = 12700

# Arquivos de fonte do Windows: (normal, negrito, itálico, negrito+itálico)
_WIN_FONTS = {
    "arial": ("arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf"),
    "calibri": ("calibri.ttf", "calibrib.ttf", "calibrii.ttf", "calibriz.ttf"),
    "cambria": ("cambria.ttc", "cambriab.ttf", "cambriai.ttf", "cambriaz.ttf"),
    "times new roman": ("times.ttf", "timesbd.ttf", "timesi.ttf", "timesbi.ttf"),
    "verdana": ("verdana.ttf", "verdanab.ttf", "verdanai.ttf", "verdanaz.ttf"),
    "georgia": ("georgia.ttf", "georgiab.ttf", "georgiai.ttf", "georgiaz.ttf"),
    "tahoma": ("tahoma.ttf", "tahomabd.ttf", "tahoma.ttf", "tahomabd.ttf"),
    "segoe ui": ("segoeui.ttf", "segoeuib.ttf", "segoeuii.ttf", "segoeuiz.ttf"),
    "courier new": ("cour.ttf", "courbd.ttf", "couri.ttf", "courbi.ttf"),
    "aptos": ("aptos.ttf", "aptos-bold.ttf", "aptos-italic.ttf", "aptos-bold-italic.ttf"),
}
# Fontes livres comuns no Linux, usadas só quando não estamos no Windows
_LINUX_FALLBACK = (
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Oblique.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-BoldOblique.ttf",
)

_registered: dict[str, str | None] = {}


def _font_dirs():
    windir = os.environ.get("WINDIR", r"C:\Windows")
    dirs = [os.path.join(windir, "Fonts")]
    local = os.environ.get("LOCALAPPDATA")
    if local:
        dirs.append(os.path.join(local, "Microsoft", "Windows", "Fonts"))
    return dirs


def _find(fname):
    for d in _font_dirs():
        p = os.path.join(d, fname)
        if os.path.exists(p):
            return p
    return None


def _register_family(key: str, files) -> bool:
    paths = [f if os.path.isabs(f) else _find(f) for f in files]
    if not paths[0] or not os.path.exists(paths[0]):
        return False
    paths = [p if p and os.path.exists(p) else paths[0] for p in paths]
    names = [f"FA-{key}", f"FA-{key}-B", f"FA-{key}-I", f"FA-{key}-BI"]
    try:
        for n, p in zip(names, paths):
            pdfmetrics.registerFont(TTFont(n, p))
    except Exception:
        return False
    pdfmetrics.registerFontFamily(names[0], normal=names[0], bold=names[1],
                                  italic=names[2], boldItalic=names[3])
    return True


def _font_for(name: str | None) -> str:
    """Nome de fonte registrada no reportlab para o nome usado no Word."""
    key = (name or "").strip().lower()
    if key in _registered and _registered[key]:
        return _registered[key]
    if key in _WIN_FONTS and key not in _registered:
        _registered[key] = f"FA-{key}" if _register_family(key, _WIN_FONTS[key]) else None
        if _registered[key]:
            return _registered[key]
    return _default_font()


def _default_font() -> str:
    if "__default__" in _registered:
        return _registered["__default__"]
    for key in ("calibri", "arial", "segoe ui"):
        if _register_family(key, _WIN_FONTS[key]):
            _registered[key] = f"FA-{key}"
            _registered["__default__"] = f"FA-{key}"
            return f"FA-{key}"
    if _register_family("dejavu", _LINUX_FALLBACK):
        _registered["__default__"] = "FA-dejavu"
        return "FA-dejavu"
    _registered["__default__"] = "Helvetica"
    return "Helvetica"


# ---------------------------------------------------------------------------
# Propriedades herdadas de estilo
# ---------------------------------------------------------------------------

def _style_chain(style):
    while style is not None:
        yield style
        style = style.base_style


def _run_prop(run, para, attr):
    val = getattr(run.font, attr)
    if val is not None:
        return val
    if run.style is not None:
        for st in _style_chain(run.style):
            v = getattr(st.font, attr, None)
            if v is not None:
                return v
    for st in _style_chain(para.style):
        v = getattr(st.font, attr, None)
        if v is not None:
            return v
    return None


def _para_fmt(para, attr):
    v = getattr(para.paragraph_format, attr)
    if v is not None:
        return v
    for st in _style_chain(para.style):
        v = getattr(st.paragraph_format, attr, None)
        if v is not None:
            return v
    return None


_ALIGN = {
    WD_ALIGN_PARAGRAPH.CENTER: TA_CENTER,
    WD_ALIGN_PARAGRAPH.RIGHT: TA_RIGHT,
    WD_ALIGN_PARAGRAPH.JUSTIFY: TA_JUSTIFY,
    WD_ALIGN_PARAGRAPH.DISTRIBUTE: TA_JUSTIFY,
}


class _Renderer:
    def __init__(self, document):
        self.document = document
        normal = document.styles["Normal"] if "Normal" in [s.name for s in document.styles] else None
        self.base_size = 11.0
        self.base_font = None
        if normal is not None:
            if normal.font.size:
                self.base_size = normal.font.size.pt
            self.base_font = normal.font.name
        if not self.base_font:
            self.base_font = self._theme_font()
        self.list_counters: dict[tuple, int] = {}
        self.content_width = 6.5 * inch

    def _theme_font(self):
        try:
            rpr = self.document.styles.element.find(qn("w:docDefaults"))
            fonts = rpr.find(".//" + qn("w:rFonts"))
            if fonts is not None:
                return fonts.get(qn("w:ascii"))
        except Exception:
            pass
        return None

    # -- texto -------------------------------------------------------------
    def _run_markup(self, run, para):
        text = ""
        for child in run._r.iterchildren():
            tag = child.tag
            if tag == qn("w:t"):
                text += escape(child.text or "")
            elif tag == qn("w:tab"):
                text += "&nbsp;&nbsp;&nbsp;&nbsp;"
            elif tag in (qn("w:br"), qn("w:cr")):
                if child.get(qn("w:type")) not in ("page", "column"):
                    text += "<br/>"
        if not text:
            return ""
        bold = _run_prop(run, para, "bold")
        italic = _run_prop(run, para, "italic")
        underline = _run_prop(run, para, "underline")
        strike = _run_prop(run, para, "strike")
        size = _run_prop(run, para, "size")
        name = _run_prop(run, para, "name")
        color = None
        try:
            if run.font.color is not None and run.font.color.type is not None and run.font.color.rgb is not None:
                color = str(run.font.color.rgb)
        except Exception:
            color = None
        superscript = _run_prop(run, para, "superscript")
        subscript = _run_prop(run, para, "subscript")

        attrs = []
        if name and name.lower() != (self.base_font or "").lower():
            attrs.append(f'name="{_font_for(name)}"')
        if size is not None:
            attrs.append(f'size="{size.pt:.1f}"')
        if color and color not in ("000000", "auto"):
            attrs.append(f'color="#{color}"')
        if attrs:
            text = f"<font {' '.join(attrs)}>{text}</font>"
        if bold:
            text = f"<b>{text}</b>"
        if italic:
            text = f"<i>{text}</i>"
        if underline:
            text = f"<u>{text}</u>"
        if strike:
            text = f"<strike>{text}</strike>"
        if superscript:
            text = f"<super>{text}</super>"
        elif subscript:
            text = f"<sub>{text}</sub>"
        return text

    def _images_in(self, element):
        out = []
        for blip in element.iter(qn("a:blip")):
            rid = blip.get(qn("r:embed"))
            if not rid:
                continue
            try:
                part = self.document.part.related_parts[rid]
                blob = part.blob
            except Exception:
                continue
            # tamanho a partir do wp:extent mais próximo
            cx = cy = None
            node = blip
            while node is not None:
                ext = node.find(qn("wp:extent"))
                if ext is not None:
                    cx, cy = int(ext.get("cx")), int(ext.get("cy"))
                    break
                node = node.getparent()
            try:
                img = Image(io.BytesIO(blob))
                if cx and cy:
                    w, h = cx / EMU_PER_PT, cy / EMU_PER_PT
                else:
                    w, h = img.imageWidth * 0.75, img.imageHeight * 0.75
                maxw = self.content_width
                if w > maxw:
                    h, w = h * maxw / w, maxw
                img.drawWidth, img.drawHeight = w, h
                out.append(img)
            except Exception:
                continue
        return out

    def _list_prefix(self, para):
        ppr = para._p.pPr
        numpr = ppr.numPr if ppr is not None else None
        if numpr is None:
            # lista definida pelo estilo
            for st in _style_chain(para.style):
                sppr = st.element.pPr
                if sppr is not None and sppr.numPr is not None:
                    numpr = sppr.numPr
                    break
        if numpr is None or numpr.numId is None:
            return None, 0
        num_id = numpr.numId.val
        ilvl = numpr.ilvl.val if numpr.ilvl is not None else 0
        if num_id == 0:
            return None, 0
        fmt, text = self._num_format(num_id, ilvl)
        key = (num_id, ilvl)
        # zera os níveis mais profundos quando volta a um nível superior
        for k in list(self.list_counters):
            if k[0] == num_id and k[1] > ilvl:
                del self.list_counters[k]
        self.list_counters[key] = self.list_counters.get(key, 0) + 1
        n = self.list_counters[key]
        if fmt == "bullet":
            return "•", ilvl
        if fmt in ("lowerLetter", "upperLetter"):
            s = chr(ord("a") + (n - 1) % 26)
            s = s.upper() if fmt == "upperLetter" else s
        elif fmt in ("lowerRoman", "upperRoman"):
            s = _roman(n)
            s = s.lower() if fmt == "lowerRoman" else s
        else:
            s = str(n)
        if text and "%" in text:
            import re
            return re.sub(r"%\d", s, text, count=1).replace("%", ""), ilvl
        return s + ".", ilvl

    def _num_format(self, num_id, ilvl):
        try:
            numbering = self.document.part.numbering_part.element
        except Exception:
            return "bullet", None
        for num in numbering.findall(qn("w:num")):
            if num.get(qn("w:numId")) == str(num_id):
                an = num.find(qn("w:abstractNumId"))
                if an is None:
                    break
                aid = an.get(qn("w:val"))
                for absn in numbering.findall(qn("w:abstractNum")):
                    if absn.get(qn("w:abstractNumId")) == aid:
                        for lvl in absn.findall(qn("w:lvl")):
                            if lvl.get(qn("w:ilvl")) == str(ilvl):
                                f = lvl.find(qn("w:numFmt"))
                                t = lvl.find(qn("w:lvlText"))
                                return (f.get(qn("w:val")) if f is not None else "decimal",
                                        t.get(qn("w:val")) if t is not None else None)
        return "bullet", None

    def paragraph(self, para, in_table=False):
        flow = []
        if _para_fmt(para, "page_break_before") and not in_table:
            flow.append(PageBreak())

        size = self.base_size
        for st in _style_chain(para.style):
            if st.font.size is not None:
                size = st.font.size.pt
                break
        style_font = None
        for st in _style_chain(para.style):
            if st.font.name:
                style_font = st.font.name
                break
        font = _font_for(style_font or self.base_font)
        text_color = colors.black
        for st in _style_chain(para.style):
            try:
                if st.font.color is not None and st.font.color.rgb is not None:
                    text_color = colors.HexColor("#" + str(st.font.color.rgb))
                    break
            except Exception:
                continue

        markup_parts = []
        page_break_after = False
        for child in para._p.iterchildren():
            if child.tag == qn("w:r"):
                from docx.text.run import Run
                run = Run(child, para)
                markup_parts.append(self._run_markup(run, para))
                for br in child.findall(qn("w:br")):
                    if br.get(qn("w:type")) == "page":
                        page_break_after = True
            elif child.tag == qn("w:hyperlink"):
                from docx.text.run import Run
                for r in child.findall(qn("w:r")):
                    markup_parts.append(self._run_markup(Run(r, para), para))
        markup = "".join(markup_parts)

        align = _ALIGN.get(_para_fmt(para, "alignment"), TA_LEFT)
        left = _para_fmt(para, "left_indent")
        right = _para_fmt(para, "right_indent")
        first = _para_fmt(para, "first_line_indent")
        before = _para_fmt(para, "space_before")
        after = _para_fmt(para, "space_after")
        line = _para_fmt(para, "line_spacing")

        left_pt = left.pt if left is not None else 0
        prefix, level = self._list_prefix(para)
        bullet_kwargs = {}
        if prefix:
            indent = max(left_pt, 18 * (level + 1))
            left_pt = indent
            bullet_kwargs = {"bulletText": prefix, "bulletIndent": indent - 14,
                             "bulletFontName": font, "bulletFontSize": size}

        leading = size * 1.2
        if line is not None:
            if isinstance(line, float):
                leading = size * 1.2 * line
            else:
                leading = max(line.pt, size)
        style_name = (para.style.name or "").lower() if para.style is not None else ""
        is_heading = style_name.startswith(("heading", "título", "titulo", "title"))

        pstyle = ParagraphStyle(
            name="p",
            fontName=font,
            fontSize=size,
            textColor=text_color,
            leading=leading,
            alignment=align,
            leftIndent=left_pt,
            rightIndent=right.pt if right is not None else 0,
            firstLineIndent=first.pt if (first is not None and not prefix) else 0,
            spaceBefore=before.pt if before is not None else (12 if is_heading and not in_table else 0),
            spaceAfter=after.pt if after is not None else (0 if in_table else 6),
            **bullet_kwargs,
        )
        if is_heading and "<b>" not in markup and markup:
            markup = f"<b>{markup}</b>"
        if markup.strip():
            try:
                flow.append(Paragraph(markup, pstyle))
            except Exception:
                flow.append(Paragraph(escape(para.text), pstyle))
        elif not in_table:
            flow.append(Spacer(1, leading))
        for img in self._images_in(para._p):
            img.hAlign = {TA_CENTER: "CENTER", TA_RIGHT: "RIGHT"}.get(align, "LEFT")
            flow.append(img)
        if page_break_after and not in_table:
            flow.append(PageBreak())
        return flow

    def table(self, table, width):
        rows = []
        seen = []
        ncols = max((len(r.cells) for r in table.rows), default=0)
        if ncols == 0:
            return []
        spans = []
        for ri, row in enumerate(table.rows):
            cells = row.cells
            out_row = []
            prev = None
            start = 0
            for ci in range(ncols):
                cell = cells[ci] if ci < len(cells) else None
                if cell is not None and prev is not None and cell._tc is prev._tc:
                    out_row.append("")
                    continue
                if prev is not None and ci - 1 > start:
                    spans.append(("SPAN", (start, ri), (ci - 1, ri)))
                start = ci
                prev = cell
                out_row.append(self._cell(cell, width / ncols) if cell is not None else "")
            if prev is not None and ncols - 1 > start:
                spans.append(("SPAN", (start, ri), (ncols - 1, ri)))
            rows.append(out_row)
        col_w = self._col_widths(table, ncols, width)
        t = Table(rows, colWidths=col_w, repeatRows=0, hAlign="LEFT")
        t.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#808080")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ] + spans + self._shading(table, ncols)))
        return [t, Spacer(1, 6)]

    def _shading(self, table, ncols):
        cmds = []
        for ri, row in enumerate(table.rows):
            for ci, cell in enumerate(row.cells[:ncols]):
                tcpr = cell._tc.tcPr
                if tcpr is None:
                    continue
                shd = tcpr.find(qn("w:shd"))
                if shd is not None:
                    fill = shd.get(qn("w:fill"))
                    if fill and fill.lower() not in ("auto", "ffffff"):
                        try:
                            cmds.append(("BACKGROUND", (ci, ri), (ci, ri), colors.HexColor("#" + fill)))
                        except Exception:
                            pass
        return cmds

    def _col_widths(self, table, ncols, width):
        try:
            grid = table._tbl.tblGrid
            ws = [int(gc.get(qn("w:w"))) / 20 for gc in grid.findall(qn("w:gridCol"))]
            if len(ws) == ncols and all(w > 0 for w in ws):
                total = sum(ws)
                if total > width:
                    ws = [w * width / total for w in ws]
                return ws
        except Exception:
            pass
        return [width / ncols] * ncols

    def _cell(self, cell, width):
        saved = self.content_width
        self.content_width = max(width - 8, 20)
        flow = []
        for block in _iter_blocks(cell):
            if isinstance(block, _DocxParagraph):
                flow.extend(self.paragraph(block, in_table=True))
            else:
                flow.extend(self.table(block, self.content_width))
        self.content_width = saved
        return flow or ""

    def body(self, container, width):
        self.content_width = width
        flow = []
        for block in _iter_blocks(container):
            if isinstance(block, _DocxParagraph):
                flow.extend(self.paragraph(block))
            else:
                flow.extend(self.table(block, width))
        return flow


def _roman(n: int) -> str:
    vals = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"),
            (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")]
    out = ""
    for v, s in vals:
        while n >= v:
            out += s
            n -= v
    return out


def render_docx_to_pdf(src: str, dst: str) -> None:
    document = docx.Document(src)
    section = document.sections[0]
    page_w = section.page_width.pt if section.page_width else 595.3
    page_h = section.page_height.pt if section.page_height else 841.9
    lm = section.left_margin.pt if section.left_margin is not None else 72
    rm = section.right_margin.pt if section.right_margin is not None else 72
    tm = section.top_margin.pt if section.top_margin is not None else 72
    bm = section.bottom_margin.pt if section.bottom_margin is not None else 72

    renderer = _Renderer(document)
    width = page_w - lm - rm
    story = renderer.body(document, width)
    if not story:
        story = [Spacer(1, 1)]

    header_flow = footer_flow = None
    try:
        if not section.header.is_linked_to_previous or section.header.paragraphs:
            header_flow = [p for p in renderer.body(section.header, width) if not isinstance(p, (Spacer, PageBreak))]
        footer_flow = [p for p in renderer.body(section.footer, width) if not isinstance(p, (Spacer, PageBreak))]
    except Exception:
        pass

    def on_page(canvas, doc):
        canvas.saveState()
        if header_flow:
            y = page_h - max(section.header_distance.pt if section.header_distance else 36, 18)
            for f in header_flow:
                w, h = f.wrap(width, tm)
                f.drawOn(canvas, lm, y - h)
                y -= h
        if footer_flow:
            y = max(section.footer_distance.pt if section.footer_distance else 36, 18)
            total = sum(f.wrap(width, bm)[1] for f in footer_flow)
            y += total
            for f in footer_flow:
                w, h = f.wrap(width, bm)
                f.drawOn(canvas, lm, y - h)
                y -= h
        canvas.restoreState()

    title = document.core_properties.title or os.path.splitext(os.path.basename(src))[0]
    pdf = SimpleDocTemplate(dst, pagesize=(page_w, page_h), leftMargin=lm, rightMargin=rm,
                            topMargin=tm, bottomMargin=bm, title=title,
                            author=document.core_properties.author or "", creator="FileApp")
    pdf.build(story, onFirstPage=on_page, onLaterPages=on_page)
