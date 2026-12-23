#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""ساخت نسخهٔ Word گزارش پژوهش بازار و تشخیص روابط عمومی رایتل.

ورودی‌ها:
  _rightel/RIGHTEL_RESEARCH_WORKING_DOSSIER_2026-10-21.md   متن اصلی (Markdown)
  _rightel/RIGHTEL_SOURCE_REGISTER_2026-10-21.csv            دفتر منابع (۱۱۹ ردیف)
  _rightel/assets/*.png                                      نمودارها

خروجی:
  _rightel/RIGHTEL_RESEARCH_REPORT_2026-10-21.docx

اجرا:
  .venv/bin/python _rightel/build_report.py

نکته‌ها:
  * قلم Vazirmatn (SIL OFL) در خود سند جاسازی می‌شود تا رندر روی هر رایانه
    یکسان باشد؛ در صورت نبودِ فایل‌های قلم، سند بدون جاسازی ساخته می‌شود.
  * چیدمان راست‌به‌چپ در سطح سند، پاراگراف و run اعمال می‌شود.
"""
from __future__ import annotations

import csv
import re
import shutil
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

HERE = Path(__file__).resolve().parent
SOURCE = HERE / "RIGHTEL_RESEARCH_WORKING_DOSSIER_2026-10-21.md"
REGISTER = HERE / "RIGHTEL_SOURCE_REGISTER_2026-10-21.csv"
ASSETS = HERE / "assets"
OUTPUT = HERE / "RIGHTEL_RESEARCH_REPORT_2026-10-21.docx"
FONT_DIR = HERE / "fonts"

FONT = "Vazirmatn"
NAVY = "17365D"
TEAL = "167D8D"
GOLD = "C9A227"
PALE = "EAF3F5"
PALE_BLUE = "EAF0F7"
STRIPE = "F5F8FA"
INK = "263746"
MUTED = "5C6B78"
LINK = "0B6E7C"

# ثابت و قطعی تا ساختِ سند بازتولیدپذیر بماند
FONT_GUIDS = {
    "Vazirmatn-Regular.ttf": "{7C1E2A44-9B3D-4F60-8A15-2D6E0C93B4F1}",
    "Vazirmatn-Bold.ttf": "{3F9A55D2-16C8-4E37-B0A9-58D2E47C6B03}",
}

# نمودارها با «سطحِ تیتر» و «پیشوندِ متن» تطبیق می‌خورند تا تیترهای هم‌شماره
# در سطوحِ پایین‌تر (مثل «۱۰) روابط عمومی رویداد و تجربه») اشتباه گرفته نشوند.
CHART_ANCHORS = {
    (3, "۶.۹)"): ["chart_market_share.png"],
    (3, "۶.۱۰)"): ["chart_frequency_auction.png"],
    (3, "۶.۱۱)"): ["chart_capex_ratio.png"],
    (3, "۶.۱۴)"): ["chart_complaint_response.png", "chart_complaint_trend.png"],
    (2, "۱۰) ممیزی منابع"): ["chart_register_structure.png"],
}


# --------------------------------------------------------------------------
# ابزارهای XML
# --------------------------------------------------------------------------
def set_run_font(run, size=None, bold=None, color=None, italic=None, name=FONT):
    run.font.name = name
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    if italic is not None:
        run.italic = italic
    rpr = run._element.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{attr}"), name)
    if rpr.find(qn("w:rtl")) is None:
        rpr.append(OxmlElement("w:rtl"))
    return run


def set_rtl(paragraph, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY):
    paragraph.alignment = alignment
    ppr = paragraph._p.get_or_add_pPr()
    if ppr.find(qn("w:bidi")) is None:
        ppr.append(OxmlElement("w:bidi"))
    if ppr.find(qn("w:widowControl")) is None:
        ppr.append(OxmlElement("w:widowControl"))
    for run in paragraph.runs:
        set_run_font(run)
    return paragraph


def add_hyperlink(paragraph, text, url, size=None):
    rel = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), rel)
    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{attr}"), FONT)
    rpr.append(fonts)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), LINK)
    rpr.append(color)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    rpr.append(underline)
    size_el = OxmlElement("w:sz")
    size_el.set(qn("w:val"), str(int((size or 12.5) * 2)))
    rpr.append(size_el)
    rpr.append(OxmlElement("w:rtl"))
    run.append(rpr)
    text_node = OxmlElement("w:t")
    text_node.text = text
    run.append(text_node)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)
    return hyperlink


INLINE_RE = re.compile(
    r"(\*\*.+?\*\*"                       # بولد
    r"|`[^`\n]+`"                          # کد تک‌خطی
    r"|\[[^\]]*R\d+[^\]]*\]"               # نشانگر ارجاع [R001, R002]
    r"|\*[^*\n]+\*"                        # ایتالیک
    r"|https?://[^\s،؛)\]]+)"              # نشانی
)

URL_TRAIL = ".,;:،؛)]}»«"


def add_inline(paragraph, text, base_size=12.5, bold_color=NAVY, code_size=None):
    """متن Markdown درون‌خطی را به runهای Word تبدیل می‌کند."""
    for part in INLINE_RE.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            set_run_font(paragraph.add_run(part[2:-2]), size=base_size, bold=True,
                         color=bold_color)
        elif part.startswith("`") and part.endswith("`") and len(part) > 2:
            set_run_font(paragraph.add_run(part[1:-1]), size=code_size or base_size - 0.8,
                         color=TEAL, name="Consolas")
        elif part.startswith("[") and part.endswith("]") and "R" in part:
            set_run_font(paragraph.add_run(part), size=base_size - 1.4, bold=True,
                         color=TEAL)
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            set_run_font(paragraph.add_run(part[1:-1]), size=base_size, italic=True,
                         color=INK)
        elif part.startswith("http"):
            url = part.rstrip(URL_TRAIL)
            suffix = part[len(url):]
            add_hyperlink(paragraph, url, url, size=base_size - 0.4)
            if suffix:
                set_run_font(paragraph.add_run(suffix), size=base_size)
        else:
            set_run_font(paragraph.add_run(part), size=base_size)


def set_cell_shading(cell, fill):
    tcpr = cell._tc.get_or_add_tcPr()
    shd = tcpr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tcpr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=70, start=90, bottom=70, end=90):
    tcpr = cell._tc.get_or_add_tcPr()
    margins = tcpr.first_child_found_in("w:tcMar")
    if margins is None:
        margins = OxmlElement("w:tcMar")
        tcpr.append(margins)
    for name, val in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = margins.find(qn(f"w:{name}"))
        if node is None:
            node = OxmlElement(f"w:{name}")
            margins.append(node)
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")


def repeat_table_header(row):
    trpr = row._tr.get_or_add_trPr()
    node = OxmlElement("w:tblHeader")
    node.set(qn("w:val"), "true")
    trpr.append(node)


def set_table_rtl(table):
    tblpr = table._tbl.tblPr
    if tblpr.find(qn("w:bidiVisual")) is None:
        tblpr.append(OxmlElement("w:bidiVisual"))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True


def split_table_row(line):
    stripped = line.strip()
    if stripped.startswith("|"):
        stripped = stripped[1:]
    if stripped.endswith("|"):
        stripped = stripped[:-1]
    return [c.strip() for c in stripped.split("|")]


def is_separator_row(cells):
    return bool(cells) and all(re.fullmatch(r":?-{2,}:?", c.replace(" ", "")) for c in cells)


def add_markdown_table(document, rows):
    if not rows:
        return
    width = max(len(r) for r in rows)
    size = 9.6 if width <= 4 else (9.0 if width == 5 else 8.4)
    table = document.add_table(rows=0, cols=width)
    table.style = "Table Grid"
    set_table_rtl(table)
    for row_index, values in enumerate(rows):
        cells = table.add_row().cells
        if row_index == 0:
            repeat_table_header(table.rows[-1])
        for column, cell in enumerate(cells):
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_margins(cell)
            value = values[column] if column < len(values) else ""
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.08
            add_inline(paragraph, value, base_size=size,
                       bold_color="FFFFFF" if row_index == 0 else NAVY)
            set_rtl(paragraph, WD_ALIGN_PARAGRAPH.RIGHT)
            if row_index == 0:
                set_cell_shading(cell, NAVY)
                for run in paragraph.runs:
                    set_run_font(run, size=size + 0.9, bold=True, color="FFFFFF")
            elif row_index % 2 == 0:
                set_cell_shading(cell, STRIPE)
    spacer = document.add_paragraph()
    spacer.paragraph_format.space_after = Pt(2)
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.line_spacing = 1.0


def add_callout(document, text, label=None, fill=PALE, accent=TEAL):
    p = document.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.06)
    p.paragraph_format.right_indent = Inches(0.06)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(9)
    p.paragraph_format.keep_together = True
    ppr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    ppr.append(shd)
    borders = OxmlElement("w:pBdr")
    for side in ("top", "bottom", "left", "right"):
        edge = OxmlElement(f"w:{side}")
        edge.set(qn("w:val"), "single")
        edge.set(qn("w:sz"), "18" if side == "left" else "4")
        edge.set(qn("w:space"), "6")
        edge.set(qn("w:color"), accent if side == "left" else "D6E3E8")
        borders.append(edge)
    ppr.append(borders)
    if label:
        add_inline(p, f"{label} ـ ", base_size=11.8, bold_color=NAVY)
        if p.runs:
            p.runs[-1].bold = True
    add_inline(p, text, base_size=11.8)
    set_rtl(p)
    return p


def add_page_field(paragraph):
    run = paragraph.add_run()
    set_run_font(run, size=9.5, color=MUTED)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    result = OxmlElement("w:t")
    result.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for node in (begin, instr, separate, result, end):
        run._r.append(node)


def add_header_footer(section):
    section.different_first_page_header_footer = True
    header = section.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    header.paragraph_format.space_after = Pt(4)
    add_inline(header, "پروندهٔ پژوهش بازار و تشخیص روابط عمومی  |  رایتل (RighTel)",
               base_size=9.8, bold_color=MUTED)
    set_rtl(header, WD_ALIGN_PARAGRAPH.RIGHT)
    ppr = header._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "8")
    bottom.set(qn("w:space"), "5")
    bottom.set(qn("w:color"), TEAL)
    pbdr.append(bottom)
    ppr.append(pbdr)

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.paragraph_format.space_before = Pt(3)
    add_inline(footer, "قطع شواهد: ۲۱ اکتبر ۲۰۲۶ UTC   •   صفحهٔ ", base_size=9.3,
               bold_color=MUTED)
    add_page_field(footer)
    set_rtl(footer, WD_ALIGN_PARAGRAPH.CENTER)


def configure_styles(document):
    normal = document.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(12.5)
    normal.font.color.rgb = RGBColor.from_string(INK)
    rpr = normal._element.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{attr}"), FONT)
    normal.paragraph_format.space_after = Pt(7)
    normal.paragraph_format.line_spacing = 1.32
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    specs = {
        "Title": (28, NAVY, True),
        "Subtitle": (16, TEAL, False),
        "Heading 1": (18, NAVY, True),
        "Heading 2": (14.5, TEAL, True),
        "Heading 3": (12.8, NAVY, True),
    }
    for name, (size, color, bold) in specs.items():
        style = document.styles[name]
        style.font.name = FONT
        style.font.size = Pt(size)
        style.font.bold = bold
        style.font.color.rgb = RGBColor.from_string(color)
        srpr = style._element.get_or_add_rPr()
        sfonts = srpr.find(qn("w:rFonts"))
        if sfonts is None:
            sfonts = OxmlElement("w:rFonts")
            srpr.insert(0, sfonts)
        for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
            sfonts.set(qn(f"w:{attr}"), FONT)
        style.paragraph_format.space_before = Pt(16 if name.startswith("Heading") else 0)
        style.paragraph_format.space_after = Pt(7)
        style.paragraph_format.keep_with_next = True
        style.paragraph_format.keep_together = True
        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    for name in ("List Bullet", "List Number"):
        style = document.styles[name]
        style.font.name = FONT
        style.font.size = Pt(12.2)
        srpr = style._element.get_or_add_rPr()
        sfonts = srpr.find(qn("w:rFonts"))
        if sfonts is None:
            sfonts = OxmlElement("w:rFonts")
            srpr.insert(0, sfonts)
        for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
            sfonts.set(qn(f"w:{attr}"), FONT)
        style.paragraph_format.space_after = Pt(4)
        style.paragraph_format.line_spacing = 1.26
        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


# --------------------------------------------------------------------------
# اجزای سند
# --------------------------------------------------------------------------
def add_cover(document, title, stats):
    p = document.add_paragraph()
    p.paragraph_format.space_before = Pt(46)
    p.paragraph_format.space_after = Pt(16)
    add_inline(p, "گزارش پژوهشی  |  پروندهٔ رایتل", base_size=13.5, bold_color=TEAL)
    set_rtl(p, WD_ALIGN_PARAGRAPH.CENTER)
    for run in p.runs:
        set_run_font(run, size=13.5, bold=True, color=TEAL)

    p = document.add_paragraph(style="Title")
    p.paragraph_format.space_before = Pt(28)
    p.paragraph_format.space_after = Pt(12)
    add_inline(p, title, base_size=27, bold_color=NAVY)
    set_rtl(p, WD_ALIGN_PARAGRAPH.CENTER)

    p = document.add_paragraph(style="Subtitle")
    p.paragraph_format.space_after = Pt(26)
    add_inline(p, "هوشمندی روابط عمومی، شواهد بازار و غربالِ آمادگیِ تجاری",
               base_size=16, bold_color=TEAL)
    set_rtl(p, WD_ALIGN_PARAGRAPH.CENTER)

    p = document.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    add_inline(p, "تاریخ قطع شواهد: ۲۱ اکتبر ۲۰۲۶ UTC", base_size=13, bold_color=INK)
    set_rtl(p, WD_ALIGN_PARAGRAPH.CENTER)
    for run in p.runs:
        set_run_font(run, size=13, bold=True, color=INK)

    p = document.add_paragraph()
    p.paragraph_format.space_after = Pt(26)
    add_inline(p, "نسخهٔ Word همراه با دفتر منابع و نمودارها", base_size=12,
               bold_color=MUTED)
    set_rtl(p, WD_ALIGN_PARAGRAPH.CENTER)

    table = document.add_table(rows=1, cols=1)
    set_table_rtl(table)
    cell = table.cell(0, 0)
    set_cell_shading(cell, PALE_BLUE)
    set_cell_margins(cell, top=190, start=230, bottom=190, end=230)

    p = cell.paragraphs[0]
    add_inline(p, "وضعیت سند و معیارها", base_size=13, bold_color=NAVY)
    set_rtl(p, WD_ALIGN_PARAGRAPH.RIGHT)
    for run in p.runs:
        set_run_font(run, size=13, bold=True, color=NAVY)

    p = cell.add_paragraph()
    add_inline(p,
               "گزارش تحلیلیِ دامنه‌مند و ناقص است: نه تحلیل سهام و نه قیمت‌گذاری. "
               "آستانهٔ «۱۰۰ منبعِ مستقلِ تأییدشده» محقق نشده و هیچ تماس، پیام، فرم، "
               "ورود به سامانه یا آزمون تعاملی انجام نشده است.", base_size=12.2)
    set_rtl(p)

    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    add_inline(p, "  |  ".join(stats), base_size=11.8, bold_color=TEAL)
    set_rtl(p)

    p = document.add_paragraph()
    p.paragraph_format.space_before = Pt(26)
    add_inline(p, "قلمِ به‌کاررفته: Vazirmatn (پروانهٔ SIL OFL) — در همین سند جاسازی شده است.",
               base_size=10.5, bold_color=MUTED)
    set_rtl(p, WD_ALIGN_PARAGRAPH.CENTER)
    document.add_page_break()


def add_contents(document, entries):
    p = document.add_paragraph(style="Heading 1")
    add_inline(p, "فهرست بخش‌ها", base_size=18, bold_color=NAVY)
    set_rtl(p)
    for level, text in entries:
        p = document.add_paragraph()
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.space_before = Pt(5 if level == 1 else 0)
        p.paragraph_format.right_indent = Inches(0.0 if level == 1 else 0.30)
        p.paragraph_format.left_indent = Inches(0.0 if level == 1 else 0.06)
        p.paragraph_format.line_spacing = 1.08
        add_inline(p, text, base_size=12 if level == 1 else 10.8,
                   bold_color=NAVY if level == 1 else MUTED)
        set_rtl(p, WD_ALIGN_PARAGRAPH.RIGHT)
        if level == 1:
            for run in p.runs:
                set_run_font(run, size=12, bold=True, color=NAVY)
    p = document.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    add_inline(p, "در Word می‌توان از پنل Navigation برای پیمایش استفاده کرد؛ "
                  "همهٔ عنوان‌ها با سبک‌های Heading ساخته شده‌اند.", base_size=10.5,
               bold_color=MUTED)
    set_rtl(p)
    document.add_page_break()


def add_meta_callout(document, pairs):
    """کادرِ یادداشت روش با برچسب‌های بولد."""
    p = document.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.06)
    p.paragraph_format.right_indent = Inches(0.06)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(10)
    p.paragraph_format.keep_together = True
    ppr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), PALE)
    ppr.append(shd)
    borders = OxmlElement("w:pBdr")
    for side in ("top", "bottom", "left", "right"):
        edge = OxmlElement(f"w:{side}")
        edge.set(qn("w:val"), "single")
        edge.set(qn("w:sz"), "18" if side == "left" else "4")
        edge.set(qn("w:space"), "6")
        edge.set(qn("w:color"), TEAL if side == "left" else "D6E3E8")
        borders.append(edge)
    ppr.append(borders)
    for index, (label, value) in enumerate(pairs):
        if index:
            p.add_run().add_break()
        set_run_font(p.add_run(f"{label}: "), size=11.6, bold=True, color=NAVY)
        add_inline(p, value, base_size=11.6)
    set_rtl(p)
    return p


def add_chart(document, filename, caption):
    path = ASSETS / filename
    if not path.is_file():
        print(f"  ! chart missing: {filename}")
        return
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(str(path), width=Inches(6.35))
    cap = document.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_before = Pt(0)
    cap.paragraph_format.space_after = Pt(12)
    add_inline(cap, caption, base_size=10, bold_color=MUTED)
    set_rtl(cap, WD_ALIGN_PARAGRAPH.CENTER)


def render_markdown(document, lines, start=0):
    """بدنهٔ Markdown را به سند Word تبدیل می‌کند."""
    index = start
    total = len(lines)
    while index < total:
        raw = lines[index]
        text = raw.strip()
        if not text:
            index += 1
            continue
        if text.startswith("|"):
            rows = []
            while index < total and lines[index].strip().startswith("|"):
                cells = split_table_row(lines[index])
                if not is_separator_row(cells):
                    rows.append(cells)
                index += 1
            add_markdown_table(document, rows)
            continue
        heading = re.match(r"^(#{1,4})\s+(.*)$", text)
        if heading:
            level = len(heading.group(1))
            title = heading.group(2)
            if level == 1:
                index += 1
                continue
            p = document.add_paragraph(style=f"Heading {min(level - 1, 3)}")
            add_inline(p, title, base_size={2: 18, 3: 14.5, 4: 12.8}[level],
                       bold_color=NAVY)
            set_rtl(p, WD_ALIGN_PARAGRAPH.RIGHT)
            for (anchor_level, anchor), charts in CHART_ANCHORS.items():
                if level == anchor_level and title.startswith(anchor):
                    for chart in charts:
                        add_chart(document, chart,
                                  f"نمودارِ پیوستِ بخش «{title.split(')')[0].strip()}»")
            index += 1
            continue
        bullet = re.match(r"^[-*]\s+(.*)$", text)
        if bullet:
            p = document.add_paragraph(style="List Bullet")
            add_inline(p, bullet.group(1))
            set_rtl(p)
            index += 1
            continue
        numbered = re.match(r"^\d+[.)]\s+(.*)$", text)
        if numbered:
            p = document.add_paragraph(style="List Number")
            add_inline(p, numbered.group(1))
            set_rtl(p)
            index += 1
            continue
        p = document.add_paragraph()
        p.paragraph_format.first_line_indent = Inches(0.17)
        p.paragraph_format.space_after = Pt(8)
        add_inline(p, text)
        set_rtl(p)
        index += 1


def load_register():
    with REGISTER.open(encoding="utf-8-sig", newline="") as handle:
        return list(csv.DictReader(handle))


# --- برچسب‌های فارسیِ نقشِ منبع --------------------------------------------
TYPE_RULES = [
    ("cra", "گزارشِ ثانویهٔ رگولاتوری (CRA)"),
    ("regulator", "بازتابِ سندِ رگولاتوری"),
    ("technical standard", "استانداردِ فنی (سندِ مرجع)"),
    ("peer-reviewed", "مقالهٔ دانشگاهیِ داوری‌شده"),
    ("company report pdf", "گزارشِ رسمیِ شرکت (سندِ اولیه)"),
    ("annual-results", "گزارشِ نتایجِ سالانهٔ شرکت"),
    ("sustainability", "گزارش/پایگاهِ پایداریِ شرکت"),
    ("job board", "آگهیِ استخدام (پایگاهِ شغلی)"),
    ("job-listing", "بازنشرِ آگهیِ استخدام"),
    ("job-market", "گزارشِ بازارِ کار"),
    ("registry directory", "فهرستِ ثبتیِ صنفی"),
    ("platform profile", "صفحهٔ شبکهٔ اجتماعیِ شرکت"),
    ("consumer guide", "راهنمایِ خریدارِ مصرف‌کننده"),
    ("consumer price", "مقایسهٔ قیمتِ مصرف‌کننده"),
    ("consumer price comparison", "مقایسهٔ قیمتِ مصرف‌کننده"),
    ("award coverage", "پوششِ خبریِ جایزه (منتسب به شرکت)"),
    ("press conference", "گزارشِ نشستِ خبری"),
    ("joint operator statement", "بیانیهٔ مشترکِ اپراتور"),
    ("post-cutoff", "سرنخِ پس از تاریخِ قطع (قرنطینه)"),
    ("primary target", "منبعِ اولیهٔ هدف — بازیابی نشد"),
    ("primary comparator", "منبعِ اولیهٔ مقایسه"),
    ("archive", "آرشیوِ اخبارِ شرکت"),
    ("managed", "مدیریتِ محتوایِ شرکت"),
    ("vendor product page", "صفحهٔ محصولِ عرضه‌کننده (منبعِ خوداظهار)"),
    ("official product page", "صفحهٔ رسمیِ محصول"),
    ("official owned service-process", "صفحهٔ رسمیِ فرایندِ خدمت"),
    ("official company page", "صفحهٔ رسمیِ شرکت"),
    ("company-owned page", "صفحهٔ شرکت (منبعِ خوداظهار)"),
    ("company release", "بیانیهٔ شرکت (منبعِ خوداظهار)"),
    ("company news release", "بیانیهٔ خبریِ شرکت (منبعِ خوداظهار)"),
    ("company pr republished", "بازنشرِ بیانیهٔ روابط عمومیِ شرکت"),
    ("company-owned", "منبعِ خوداظهارِ شرکت"),
    ("pr-derived", "خبرِ برگرفته از روابط عمومیِ شرکت"),
    ("pr re-publication", "بازنشرِ متنِ روابط عمومی"),
    ("press-release re-publication", "بازنشرِ بیانیهٔ مطبوعاتی"),
    ("secondary report of company pr", "گزارشِ ثانویه از بیانیهٔ شرکت"),
    ("secondary publication explicitly sourced to rightel pr",
     "بازنشرِ ثانویه با انتسابِ صریح به روابط عمومیِ رایتل"),
    ("text explicitly attributed to rightel pr",
     "انتشارِ رسانه‌ای با انتسابِ صریح به روابط عمومیِ رایتل"),
    ("re-publication", "بازنشر"),
    ("republication", "بازنشر"),
    ("secondary publication of competitor",
     "بازنشرِ اطلاعیهٔ شرکتِ رقیب"),
    ("secondary report of a codal notice", "گزارشِ ثانویه از اطلاعیهٔ کدال"),
    ("secondary industry-press report of a codal call", "گزارشِ رسانه‌ای از فراخوانِ کدال"),
    ("republication of a stock-exchange regulation", "بازنشرِ مقرراتِ بورس"),
    ("news agency report of an agm", "خبرِ مجمعِ عمومیِ سالانه"),
    ("management interview", "مصاحبهٔ مدیریتی"),
    ("interview with the regulator", "مصاحبه با مدیرکلِ رگولاتوری"),
    ("interview", "مصاحبه"),
    ("daily news digest", "خلاصهٔ روزنامهٔ خبری"),
    ("headline only", "فقط تیتر"),
    ("analytical article", "مقالهٔ تحلیلی"),
    ("editorial", "سردبیری / تحلیلِ تطبیقی"),
    ("industry media", "رسانهٔ تخصصیِ صنعت"),
    ("media report", "گزارشِ رسانه‌ای"),
    ("media re-publication", "بازنشرِ رسانه‌ای"),
    ("industry-association", "گزارشِ انجمنِ صنفی / زمینهٔ فنی"),
    ("third-party trade write-up", "مقالهٔ تخصصیِ شخصِ ثالث دربارهٔ محصولِ اپراتور"),
    ("official statement republished", "بازنشرِ بیانیهٔ رسمی"),
    ("secondary report / reproduced official complaint data",
     "گزارشِ ثانویه از دادهٔ رسمیِ شکایات"),
    ("secondary report of published financial statements",
     "گزارشِ ثانویه از صورت‌های مالیِ منتشرشده"),
    ("secondary report of a ministry announcement", "گزارشِ ثانویه از اطلاعیهٔ وزارت"),
    ("secondary report quoting the industrial partner",
     "گزارشِ ثانویه با نقلِ مستقیم از شریکِ صنعتی"),
    ("secondary report of operator statements", "گزارشِ ثانویه از اظهاراتِ اپراتور"),
    ("secondary report of audited statements", "گزارشِ ثانویه از صورت‌های حسابرسی‌شده"),
    ("secondary report of a commission decision", "گزارشِ ثانویه از تصمیمِ کمیسیون"),
    ("secondary report of an operator service page", "گزارشِ ثانویه از صفحهٔ خدمتِ اپراتور"),
    ("secondary report", "گزارشِ ثانویه"),
    ("secondary interpretation", "تفسیرِ ثانویه"),
    ("secondary media report", "گزارشِ ثانویهٔ رسانه‌ای"),
    ("secondary report of", "گزارشِ ثانویه از"),
    ("secondary", "گزارشِ ثانویه"),
]


def source_type_fa(value: str) -> str:
    low = value.strip().lower()
    for needle, label in TYPE_RULES:
        if needle in low:
            return label
    return "گزارشِ ثانویه"


READ_RULES = [
    ("yes", "مستقیم خوانده شد"),
    ("no", "مستقیم خوانده نشد"),
    ("partial", "خواندنِ جزئی"),
    ("not retrieved", "بازیابی نشد"),
    ("indexed", "فقط متنِ نمایه‌شده"),
    ("title only", "فقط عنوان"),
]


def read_status_fa(value: str) -> str:
    low = value.strip().lower()
    for needle, label in READ_RULES:
        if low.startswith(needle):
            return label
    return "نامشخص"


CUTOFF_RULES = [
    ("quarantined-post-cutoff", "قرنطینه: پس از تاریخِ قطع"),
    ("quarantine-dynamic", "قرنطینه: صفحهٔ پویا"),
    ("stale-context-only", "فقط زمینهٔ کهنه"),
    ("within-cutoff-historical", "درونِ بازهٔ زمانی، با ماهیتِ تاریخی"),
    ("within-cutoff", "درونِ بازهٔ زمانی"),
    ("historical", "تاریخی"),
    ("open", "باز"),
]


def cutoff_status_fa(value: str) -> str:
    low = value.strip().lower()
    for needle, label in CUTOFF_RULES:
        if low.startswith(needle):
            return label
    return "درونِ بازهٔ زمانی"


def append_source_register(document, rows):
    document.add_page_break()
    p = document.add_paragraph(style="Heading 1")
    add_inline(p, "پیوست الف ـ دفتر منابع تفصیلی", base_size=18, bold_color=NAVY)
    set_rtl(p)
    add_callout(
        document,
        f"این دفتر {len(rows)} ردیف دارد و با ۱۱۹ نشانیِ یکتای نرمال‌شده مطابقت می‌کند؛ "
        "اما ردیف‌ها معادلِ منابعِ مستقل نیستند. بازنشرها، نقل‌قول‌های روابط عمومی و "
        "گزارش‌های یک رویداد در یک خوشهٔ استقلال می‌نشینند. ستونِ «جایگاهِ شمارشی» "
        "همین تفکیک را صریح می‌کند و باید هنگام هر نقل رعایت شود.",
        "قاعدهٔ خواندن")
    add_callout(
        document,
        "برچسب‌های «نقشِ منبع»، «وضعیتِ خواندن» و «وضعیتِ قطع» به فارسی افزوده شده‌اند، "
        "اما متنِ «دامنهٔ شاهد» و «محدودیت» عیناً و به انگلیسی از دفتر منابع نقل شده است "
        "تا امکانِ تطبیقِ ماشینی با فایلِ CSV و جلوگیری از تحریفِ کنترل‌شدهٔ شواهد "
        "حفظ شود. کلیدِ خوشهٔ استقلال نیز همان شناسهٔ فنیِ دفتر است.",
        "زبانِ پیوست",
        fill=PALE_BLUE, accent=NAVY)

    for row in rows:
        sid = row["source_id"]
        p = document.add_paragraph(style="Heading 2")
        p.paragraph_format.space_before = Pt(11)
        p.paragraph_format.space_after = Pt(3)
        add_inline(p, f"{sid} ـ {row['title']}", base_size=13.4, bold_color=NAVY)
        set_rtl(p, WD_ALIGN_PARAGRAPH.RIGHT)

        meta = "  |  ".join(filter(None, [
            row["publisher"],
            row["publication_date"],
            f"نقشِ منبع: {source_type_fa(row['source_type'])}",
        ]))
        p = document.add_paragraph()
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.12
        add_inline(p, meta, base_size=10.4, bold_color=TEAL)
        set_rtl(p)

        for label, value in (("نشانی", row["url"]),
                             ("دامنهٔ شاهد", row["evidence_scope"]),
                             ("محدودیت", row["limitations"])):
            if not value.strip():
                continue
            p = document.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.14
            if label == "نشانی":
                set_run_font(p.add_run("نشانی: "), size=10.4, bold=True, color=NAVY)
                add_hyperlink(p, value, value, size=10.0)
            else:
                set_run_font(p.add_run(f"{label}: "), size=10.4, bold=True, color=NAVY)
                add_inline(p, value, base_size=10.4)
            set_rtl(p)

        p = document.add_paragraph()
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = 1.12
        set_run_font(p.add_run("کلیدِ خوشه: "), size=9.9, bold=True, color=NAVY)
        set_run_font(p.add_run(row["independence_cluster"]), size=9.9, color=MUTED)
        set_run_font(p.add_run("   |   وضعیتِ خواندن: "), size=9.9, bold=True, color=NAVY)
        set_run_font(p.add_run(read_status_fa(row["directly_read"])), size=9.9, color=MUTED)
        set_run_font(p.add_run("   |   وضعیتِ قطع: "), size=9.9, bold=True, color=NAVY)
        set_run_font(p.add_run(cutoff_status_fa(row["cutoff_status"])), size=9.9, color=MUTED)
        set_rtl(p)


# --------------------------------------------------------------------------
# جاسازی قلم
# --------------------------------------------------------------------------
def obfuscate(font_bytes: bytes, guid: str) -> bytes:
    """ECMA-376 §17.8.1 — XOR نخستین ۳۲ بایت با کلیدِ وارونه."""
    key = bytes.fromhex(guid.strip("{}").replace("-", ""))[::-1]
    data = bytearray(font_bytes)
    for i in range(min(32, len(data))):
        data[i] ^= key[i % 16]
    return bytes(data)


def embed_fonts(docx_path: Path):
    faces = []
    for filename, guid in FONT_GUIDS.items():
        path = FONT_DIR / filename
        if not path.is_file():
            print(f"  ! font file missing: {path.name}")
            continue
        faces.append((filename, guid, path.read_bytes()))
    if not faces:
        print("  ! no font files found; DOCX written without embedded fonts")
        return False

    tmp = docx_path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(docx_path) as zin:
        items = {name: zin.read(name) for name in zin.namelist()}

    # ۱) افزودنِ بخش‌های قلم
    rels_name = "word/_rels/fontTable.xml.rels"
    rels = items.get(rels_name, b"").decode("utf-8")
    if not rels:
        rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
                'relationships"/>')
    # قالبِ پیش‌فرضِ python-docx عنصرِRelationships را self-closing می‌سازد
    self_closing = re.search(r"<Relationships\b[^>]*/>", rels)
    if self_closing:
        rels = rels.replace(self_closing.group(0), self_closing.group(0)[:-2] + "></Relationships>")
    entries = []
    existing_ids = [int(m) for m in re.findall(r'Id="rId(\d+)"', rels)]
    next_id = max(existing_ids) + 1 if existing_ids else 1
    for index, (filename, guid, data) in enumerate(faces, 1):
        part = f"word/fonts/font{index}.odttf"
        items[part] = obfuscate(data, guid)
        rid = f"rId{next_id}"
        next_id += 1
        slot = "embedBold" if "Bold" in filename else "embedRegular"
        entries.append((slot, guid, rid, part))
        rels = rels.replace(
            "</Relationships>",
            f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/'
            f'officeDocument/2006/relationships/font" Target="fonts/font{index}.odttf"/>'
            "</Relationships>")
    items[rels_name] = rels.encode("utf-8")

    # ۲) به‌روزرسانیِ fontTable.xml
    ft = items.get("word/fontTable.xml", b"").decode("utf-8")
    if "xmlns:r=" not in ft:
        ft = ft.replace("<w:fonts ", '<w:fonts xmlns:r="http://schemas.openxmlformats.org/'
                                  'officeDocument/2006/relationships" ', 1)
    embeds = []
    for slot, guid, rid, _ in entries:
        embeds.append(f'<w:{slot} r:id="{rid}" w:fontKey="{guid}" w:subsetted="0"/>')
    block = (f'<w:font w:name="{FONT}">'
             f'<w:altName w:val="Tahoma"/>'
             f'<w:charset w:val="00"/>'
             f'<w:family w:val="swiss"/>'
             f'<w:pitch w:val="variable"/>'
             f'{"".join(embeds)}'
             f'</w:font>')
    ft = ft.replace("</w:fonts>", block + "</w:fonts>")
    items["word/fontTable.xml"] = ft.encode("utf-8")

    # ۳) تنظیماتِ جاسازی
    settings = items.get("word/settings.xml", b"").decode("utf-8")
    if "<w:embedTrueTypeFonts/>" not in settings:
        settings = settings.replace("</w:settings>",
                                    "<w:embedTrueTypeFonts/>"
                                    '<w:saveSubsetFonts w:val="0"/>'
                                    "</w:settings>")
    items["word/settings.xml"] = settings.encode("utf-8")

    # ۴) نوعِ محتوا
    ct = items["[Content_Types].xml"].decode("utf-8")
    if "obfuscatedFont" not in ct:
        ct = ct.replace("<Types ", "<Types ", 1)
        ct = re.sub(r"(<Types[^>]*>)",
                    r'\1<Default Extension="odttf" ContentType="application/vnd.'
                    r'openxmlformats-officedocument.obfuscatedFont"/>', ct, count=1)
    items["[Content_Types].xml"] = ct.encode("utf-8")

    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, payload in items.items():
            zout.writestr(name, payload)
    shutil.move(str(tmp), str(docx_path))
    print(f"  embedded fonts: {', '.join(f for f, _, _ in faces)}")
    return True


# --------------------------------------------------------------------------
def build():
    if not SOURCE.is_file() or not REGISTER.is_file():
        raise FileNotFoundError("متن گزارش یا دفتر منابع یافت نشد.")

    lines = SOURCE.read_text(encoding="utf-8").splitlines()
    title = next((re.match(r"^#\s+(.*)$", l.strip()).group(1)
                  for l in lines if re.match(r"^#\s+", l.strip())),
                 "پروندهٔ پژوهش بازار و تشخیص روابط عمومی: رایتل")

    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.82)
    section.bottom_margin = Inches(0.74)
    section.left_margin = Inches(0.85)
    section.right_margin = Inches(0.85)
    section.header_distance = Inches(0.36)
    section.footer_distance = Inches(0.34)
    configure_styles(document)
    add_header_footer(section)

    stats = ["۱۱۹ ردیف منبع", "۸۴ خوشهٔ استقلال", "۸۱ منبعِ مستقیم‌خوانده‌شده",
             "۳۶٬۳۲۸ توکن متن", "۱۲ بخش تحلیلی"]
    add_cover(document, title, stats)

    entries = []
    for line in lines:
        m = re.match(r"^(#{2,3})\s+(.*)$", line.strip())
        if m:
            entries.append((len(m.group(1)) - 1, m.group(2)))
    add_contents(document, entries)

    # متنِ روش‌شناختیِ آغازین به‌صورت callout می‌آید
    start = next((i for i, l in enumerate(lines)
                  if l.strip().startswith("## ۱) خلاصهٔ اجرایی")), 0)
    meta_pairs = []
    for line in lines[:start]:
        m = re.match(r"^\*\*(.+?)\*\*\s*(.*)$", line.strip())
        if m:
            meta_pairs.append((m.group(1).rstrip(":"), m.group(2)))
    if meta_pairs:
        add_meta_callout(document, meta_pairs)

    render_markdown(document, lines, start)
    append_source_register(document, load_register())

    document.core_properties.title = title
    document.core_properties.subject = ("ارزیابی شواهد عمومی، هوشمندی روابط عمومی و "
                                        "غربال آمادگی تجاری رایتل؛ قطع شواهد ۲۱ اکتبر ۲۰۲۶")
    document.core_properties.author = "پروندهٔ پژوهشی رایتل"
    document.core_properties.keywords = ("رایتل، RighTel، روابط عمومی، هوشمندی ارتباطات، "
                                         "شکایات ۱۹۵، 5G، دفتر منابع")
    document.core_properties.category = "گزارش پژوهشی"
    document.core_properties.comments = ("گزارش تحلیلیِ دامنه‌مند و ناقص؛ شمار ردیف‌های "
                                         "دفتر منابع معادل شمار منابع مستقل نیست.")

    settings = document.settings.element
    if settings.find(qn("w:updateFields")) is None:
        node = OxmlElement("w:updateFields")
        node.set(qn("w:val"), "true")
        settings.append(node)

    document.save(OUTPUT)
    embed_fonts(OUTPUT)

    built = Document(OUTPUT)
    words = sum(len(p.text.split()) for p in built.paragraphs)
    for table in built.tables:
        for row in table.rows:
            for cell in row.cells:
                words += len(cell.text.split())
    print(f"Saved: {OUTPUT.name} ({OUTPUT.stat().st_size:,} bytes)")
    print(f"paragraphs={len(built.paragraphs):,}  tables={len(built.tables):,}  "
          f"words≈{words:,}")


if __name__ == "__main__":
    build()
