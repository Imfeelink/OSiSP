#!/usr/bin/env python3
"""Render report/Lab_4_Kryshalovich.docx to PDF with ReportLab.

Word's PDF export is not available in some environments, so this script reads
the DOCX (paragraphs, tables, images) and lays it out with ReportLab. TOC page
numbers are computed for the PDF layout by multiBuild.

Usage (from the lab root):
    python report/generate_pdf.py
Requirements: reportlab (pip install reportlab)
"""

from __future__ import annotations

import html
import io
from pathlib import Path

from docx import Document
from docx.document import Document as _Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table as DocxTable
from docx.text.paragraph import Paragraph as DocxParagraph

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    BaseDocTemplate, Frame, Image as RLImage, KeepTogether, PageBreak,
    PageTemplate, Paragraph, Spacer, Table, TableStyle,
)
from reportlab.platypus.tableofcontents import TableOfContents
from reportlab.lib.utils import ImageReader

ROOT = Path(__file__).resolve().parent.parent
DOCX = ROOT / "report" / "Lab_4_Kryshalovich.docx"
PDF = ROOT / "report" / "Lab_4_Kryshalovich.pdf"

PAGE_W, PAGE_H = A4
LEFT = 30 * mm
RIGHT = 15 * mm
TOP = 20 * mm
BOTTOM = 20 * mm
CONTENT_W = PAGE_W - LEFT - RIGHT

FONTS_DIR = Path(r"C:\Windows\Fonts")


def register_fonts():
    def tt(name, filename):
        path = FONTS_DIR / filename
        if not path.exists():
            raise SystemExit(f"Font not found: {path}")
        pdfmetrics.registerFont(TTFont(name, str(path)))

    tt("TNR", "times.ttf")
    tt("TNR-Bold", "timesbd.ttf")
    tt("TNR-Italic", "timesi.ttf")
    tt("TNR-BoldItalic", "timesbi.ttf")
    pdfmetrics.registerFontFamily("TNR", normal="TNR", bold="TNR-Bold",
                                  italic="TNR-Italic", boldItalic="TNR-BoldItalic")
    tt("Courier", "cour.ttf")
    tt("Courier-Bold", "courbd.ttf")
    tt("Courier-Italic", "couri.ttf")
    tt("Courier-BoldItalic", "courbi.ttf")
    pdfmetrics.registerFontFamily("Courier", normal="Courier", bold="Courier-Bold",
                                  italic="Courier-Italic", boldItalic="Courier-BoldItalic")


STYLE_BODY = ParagraphStyle(
    "Body", fontName="TNR", fontSize=14, leading=18, alignment=TA_JUSTIFY,
    firstLineIndent=12.5 * mm, spaceBefore=0, spaceAfter=0,
)
STYLE_CENTER = ParagraphStyle(
    "Center", parent=STYLE_BODY, alignment=TA_CENTER, firstLineIndent=0,
)
STYLE_CENTER_BOLD = ParagraphStyle(
    "CenterBold", parent=STYLE_CENTER, fontName="TNR-Bold",
)
STYLE_TITLE = ParagraphStyle(
    "TitleCenter", parent=STYLE_CENTER, fontName="TNR-Bold", fontSize=16, leading=20,
)
STYLE_CAPTION = ParagraphStyle(
    "Caption", parent=STYLE_CENTER, fontSize=12, leading=15,
)
STYLE_H1 = ParagraphStyle(
    "Heading1", fontName="TNR-Bold", fontSize=14, leading=18, alignment=TA_LEFT,
    spaceBefore=12, spaceAfter=6, keepWithNext=1,
)
STYLE_H2 = ParagraphStyle(
    "Heading2", fontName="TNR-Bold", fontSize=14, leading=18, alignment=TA_LEFT,
    spaceBefore=8, spaceAfter=6, keepWithNext=1,
)
STYLE_CODE = ParagraphStyle(
    "Code", fontName="Courier", fontSize=7.5, leading=9.0, alignment=TA_LEFT,
    firstLineIndent=0, leftIndent=0, spaceBefore=0, spaceAfter=6,
)
STYLE_TABLE_CELL = ParagraphStyle(
    "Cell", fontName="TNR", fontSize=8.5, leading=10.0, alignment=TA_LEFT,
)
STYLE_TABLE_HEAD = ParagraphStyle(
    "CellHead", parent=STYLE_TABLE_CELL, fontName="TNR-Bold", alignment=TA_CENTER,
)


class ReportDoc(BaseDocTemplate):
    def __init__(self, filename, **kw):
        super().__init__(filename, pagesize=A4,
                         leftMargin=LEFT, rightMargin=RIGHT,
                         topMargin=TOP, bottomMargin=BOTTOM, **kw)
        frame = Frame(LEFT, BOTTOM, CONTENT_W, PAGE_H - TOP - BOTTOM,
                      leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0,
                      id="normal")
        self.addPageTemplates([PageTemplate(id="main", frames=[frame], onPage=self.on_page)])

    def on_page(self, canvas, doc):
        if doc.page > 1:
            canvas.saveState()
            canvas.setFont("TNR", 12)
            canvas.drawRightString(PAGE_W - RIGHT, 12 * mm, str(doc.page))
            canvas.restoreState()

    def afterFlowable(self, flowable):
        if isinstance(flowable, Paragraph):
            name = flowable.style.name
            if name == "Heading1":
                self.notify("TOCEntry", (0, flowable.getPlainText(), self.page))
            elif name == "Heading2":
                self.notify("TOCEntry", (1, flowable.getPlainText(), self.page))


def iter_block_items(parent):
    if isinstance(parent, _Document):
        parent_elm = parent.element.body
    else:
        parent_elm = parent._tc
    for child in parent_elm.iterchildren():
        if isinstance(child, CT_P):
            yield DocxParagraph(child, parent)
        elif isinstance(child, CT_Tbl):
            yield DocxTable(child, parent)


def escape_text(s: str) -> str:
    return html.escape(s, quote=False)


def has_page_break(paragraph) -> bool:
    for br in paragraph._p.iter(qn("w:br")):
        if br.get(qn("w:type")) == "page":
            return True
    return False


def first_run_info(paragraph):
    runs = paragraph.runs
    if not runs:
        return None, 14.0, False
    font = runs[0].font
    name = font.name
    size = font.size.pt if font.size is not None else 14.0
    bold = bool(runs[0].bold)
    return name, size, bold


def make_paragraph(paragraph, toc_state, toc_flowable):
    style_name = (paragraph.style.name or "").lower()
    text = paragraph.text
    page_break = bool(paragraph.paragraph_format.page_break_before)

    # Пропускаем старые элементы оглавления из DOCX: PDF-оглавление строится
    # заново через TableOfContents и multiBuild.
    if style_name.startswith("toc"):
        return []

    if style_name == "heading 1" or style_name == "heading 2":
        level = 1 if style_name == "heading 1" else 2
        out = []
        if page_break:
            out.append(PageBreak())
        out.append(Paragraph(escape_text(text), STYLE_H1 if level == 1 else STYLE_H2))
        return out

    if has_page_break(paragraph):
        if not text.strip():
            return [PageBreak()]
        return [PageBreak(), Paragraph(escape_text(text), STYLE_BODY)]

    # "СОДЕРЖАНИЕ" — заголовок страницы оглавления.
    if text.strip() == "СОДЕРЖАНИЕ":
        out = [Paragraph(escape_text(text), STYLE_CENTER_BOLD)]
        if not toc_state["inserted"]:
            out.append(toc_flowable)
            toc_state["inserted"] = True
        return out

    name, size, bold = first_run_info(paragraph)
    if name == "Courier New":
        return [make_code(paragraph, size)]

    if not text.strip():
        return [Spacer(1, 18)]

    align = paragraph.alignment
    if align == WD_ALIGN_PARAGRAPH.CENTER:
        if size >= 15:
            style = STYLE_TITLE
        elif bold:
            style = STYLE_CENTER_BOLD
        elif size <= 12.5:
            style = STYLE_CAPTION
        else:
            style = STYLE_CENTER
        return [Paragraph(escape_text(text), style)]

    if align == WD_ALIGN_PARAGRAPH.RIGHT:
        return [Paragraph(escape_text(text), ParagraphStyle(
            "Right", parent=STYLE_BODY, alignment=TA_RIGHT, firstLineIndent=0))]

    if bold:
        return [Paragraph(f"<b>{escape_text(text)}</b>", STYLE_BODY)]
    return [Paragraph(escape_text(text), STYLE_BODY)]


def make_code(paragraph, font_size):
    text = paragraph.text.replace("\r\n", "\n").replace("\r", "\n")
    size = float(font_size) if font_size else 7.5
    style = ParagraphStyle(
        "CodeDynamic", parent=STYLE_CODE, fontSize=size, leading=size * 1.18,
    )
    # Параметр ширины: символ Courier примерно 0.6 * размера шрифта.
    max_chars = max(55, int(CONTENT_W / (size * 0.60)) - 1)
    chunks = []
    for line in text.split("\n"):
        line = line.replace("\t", "    ")
        if len(line) <= max_chars:
            chunks.append(line)
        else:
            for i in range(0, len(line), max_chars):
                chunks.append(line[i:i + max_chars])
    rendered = []
    for line in chunks:
        esc = escape_text(line)
        # Неразрывные пробелы сохраняют отступы; длинные строки уже разбиты.
        esc = esc.replace(" ", "\u00a0")
        rendered.append(esc if esc else "\u00a0")
    return Paragraph("<br/>".join(rendered), style)


def make_table(docx_table: DocxTable) -> Table:
    data = []
    for row in docx_table.rows:
        line = []
        for cell in row.cells:
            t = cell.text.strip()
            line.append(t)
        data.append(line)

    ncols = max(len(r) for r in data) if data else 0
    # Ширины из DOCX, если они заданы; иначе пропорционально длине текста.
    raw_widths = []
    if docx_table.rows:
        for cell in docx_table.rows[0].cells:
            w = cell.width
            raw_widths.append(w.pt if w is not None else 0.0)
    if ncols and all(w > 0 for w in raw_widths) and sum(raw_widths) > 0:
        scale = CONTENT_W / sum(raw_widths)
        widths = [w * scale for w in raw_widths]
    else:
        maxlens = [max(len(row[i]) if i < len(row) else 0 for row in data)
                   for i in range(ncols)]
        weights = [max(4, min(35, x)) for x in maxlens]
        scale = CONTENT_W / sum(weights)
        widths = [w * scale for w in weights]

    table_data = []
    for r_idx, row in enumerate(data):
        cells = []
        for c_idx in range(ncols):
            txt = row[c_idx] if c_idx < len(row) else ""
            if r_idx == 0:
                cells.append(Paragraph(escape_text(txt), STYLE_TABLE_HEAD))
            else:
                cells.append(Paragraph(escape_text(txt), STYLE_TABLE_CELL))
        table_data.append(cells)

    t = Table(table_data, colWidths=widths, repeatRows=1, hAlign="CENTER")
    t.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9E2F3")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))
    return t


def make_image(docx_doc, paragraph):
    images = []
    for blip in paragraph._p.xpath(".//a:blip"):
        rid = blip.get(qn("r:embed"))
        if not rid:
            continue
        part = docx_doc.part.related_parts.get(rid)
        if part is None:
            continue
        img = RLImage(io.BytesIO(part.blob))
        iw, ih = img.imageWidth, img.imageHeight
        w = CONTENT_W
        h = ih * w / iw
        # Не даём одному изображению занять больше половины страницы по высоте.
        max_h = (PAGE_H - TOP - BOTTOM) * 0.72
        if h > max_h:
            h = max_h
            w = iw * h / ih
        img.drawWidth = w
        img.drawHeight = h
        images.append(img)
    return images


def build_pdf():
    register_fonts()
    docx_doc = Document(str(DOCX))

    toc = TableOfContents()
    # Компактные стили: 32 пункта оглавления должны помещаться на одной странице.
    toc.levelStyles = [
        ParagraphStyle("TOC0", fontName="TNR", fontSize=11, leading=13,
                       leftIndent=0, firstLineIndent=0, spaceBefore=1),
        ParagraphStyle("TOC1", fontName="TNR", fontSize=10, leading=12,
                       leftIndent=18, firstLineIndent=0, spaceBefore=0),
    ]

    story = []
    toc_state = {"inserted": False}
    blocks = list(iter_block_items(docx_doc))
    i = 0
    while i < len(blocks):
        block = blocks[i]
        if isinstance(block, DocxParagraph):
            if block.style.name.lower().startswith("toc"):
                i += 1
                continue

            # Изображение: объединяем с подписью, если она идёт следующей.
            imgs = make_image(docx_doc, block)
            if imgs:
                flow = list(imgs)
                if i + 1 < len(blocks):
                    nxt = blocks[i + 1]
                    if (isinstance(nxt, DocxParagraph) and
                            nxt.text.strip().startswith("Рисунок ")):
                        flow.append(Paragraph(escape_text(nxt.text.strip()), STYLE_CAPTION))
                        i += 1
                story.append(KeepTogether(flow))
                i += 1
                continue

            story.extend(make_paragraph(block, toc_state, toc))
        elif isinstance(block, DocxTable):
            story.append(make_table(block))
            story.append(Spacer(1, 6))
        i += 1

    doc = ReportDoc(str(PDF))
    doc.multiBuild(story)
    print("Saved", PDF)


if __name__ == "__main__":
    build_pdf()
