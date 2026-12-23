"""Generate paired Office files whose content is identical but formatting differs.

Used by test/style-check.ts to exercise Word/Excel formatting comparisons.
Run from the project root with the bundled Python that has python-docx/openpyxl.
"""

import re
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from openpyxl import Workbook
from openpyxl.styles import Color, Font, PatternFill


ROOT = Path(__file__).resolve().parent


def set_paragraph_shading(paragraph, fill: str) -> None:
    properties = paragraph._p.get_or_add_pPr()
    for old in properties.findall(qn("w:shd")):
        properties.remove(old)
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill)
    properties.append(shading)


def set_cell_shading(cell, fill: str) -> None:
    properties = cell._tc.get_or_add_tcPr()
    for old in properties.findall(qn("w:shd")):
        properties.remove(old)
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill)
    properties.append(shading)


def make_word(path: Path, changed: bool) -> None:
    document = Document()
    document.add_paragraph("Plain paragraph stays unchanged")

    paragraph = document.add_paragraph()
    paragraph.add_run("Font family changes").font.name = "Arial" if changed else "Calibri"

    paragraph = document.add_paragraph()
    run = paragraph.add_run("Font size changes")
    run.font.size = Pt(18 if changed else 11)

    paragraph = document.add_paragraph()
    paragraph.add_run("Bold changes").bold = changed

    paragraph = document.add_paragraph()
    paragraph.add_run("Italic changes").italic = changed

    paragraph = document.add_paragraph()
    paragraph.add_run("Underline changes").underline = changed

    paragraph = document.add_paragraph()
    paragraph.add_run("Strike changes").font.strike = changed

    paragraph = document.add_paragraph()
    run = paragraph.add_run("Text color changes")
    run.font.color.rgb = RGBColor(0xFF, 0, 0) if changed else RGBColor(0, 0, 0)

    paragraph = document.add_paragraph()
    run = paragraph.add_run("Highlight changes")
    if changed:
        run.font.highlight_color = WD_COLOR_INDEX.YELLOW

    paragraph = document.add_paragraph("Paragraph shading changes")
    if changed:
        set_paragraph_shading(paragraph, "FFFF00")

    paragraph = document.add_paragraph(style="List Bullet")
    run = paragraph.add_run("List item color changes")
    run.font.color.rgb = RGBColor(0xFF, 0, 0) if changed else RGBColor(0, 0, 0)

    table = document.add_table(rows=1, cols=1)
    table.style = "Table Grid"
    cell = table.cell(0, 0)
    paragraph = cell.paragraphs[0]
    paragraph.add_run("Table fill changes").font.color.rgb = RGBColor(0, 0, 0)
    if changed:
        set_cell_shading(cell, "FFFF00")

    table = document.add_table(rows=1, cols=1)
    table.style = "Table Grid"
    cell = table.cell(0, 0)
    paragraph = cell.paragraphs[0]
    run = paragraph.add_run("Table font color changes")
    run.font.color.rgb = RGBColor(0xFF, 0, 0) if changed else RGBColor(0, 0, 0)

    document.save(path)


def make_excel(path: Path, changed: bool) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "样式对比"

    values = [
        "Font family changes",
        "Font size changes",
        "Bold changes",
        "Italic changes",
        "Underline changes",
        "Strike changes",
        "Text color changes",
        "Fill changes",
    ]
    for column, value in enumerate(values, start=1):
        sheet.cell(row=1, column=column, value=value)

    if changed:
        sheet["A1"].font = Font(name="Arial", size=11)
        sheet["B1"].font = Font(name="Calibri", size=18)
        sheet["C1"].font = Font(name="Calibri", size=11, bold=True)
        sheet["D1"].font = Font(name="Calibri", size=11, italic=True)
        sheet["E1"].font = Font(name="Calibri", size=11, underline="single")
        sheet["F1"].font = Font(name="Calibri", size=11, strike=True)
        sheet["G1"].font = Font(name="Calibri", size=11, color="FFFF0000")
        sheet["H1"].fill = PatternFill("solid", fgColor="FFFFFF00")
    else:
        sheet["A1"].font = Font(name="Calibri", size=11)
        sheet["B1"].font = Font(name="Calibri", size=11)
        sheet["C1"].font = Font(name="Calibri", size=11)
        sheet["D1"].font = Font(name="Calibri", size=11)
        sheet["E1"].font = Font(name="Calibri", size=11)
        sheet["F1"].font = Font(name="Calibri", size=11)
        sheet["G1"].font = Font(name="Calibri", size=11, color="FF000000")

    sheet["A2"] = "Unchanged row"
    sheet["C2"].fill = PatternFill(
        "solid", fgColor="FF00FF00" if changed else "FFFF0000"
    )
    workbook.save(path)


def make_word_style_definitions(path: Path, changed: bool) -> None:
    document = Document()
    document.add_paragraph("Plain paragraph stays unchanged")

    paragraph_style = document.styles.add_style(
        "ParagraphStyleProbe", WD_STYLE_TYPE.PARAGRAPH
    )
    paragraph_style.font.name = "Arial" if changed else "Calibri"
    paragraph_style.font.color.rgb = (
        RGBColor(0xFF, 0, 0) if changed else RGBColor(0, 0, 0)
    )
    document.add_paragraph(
        "Paragraph style definition changes", style="ParagraphStyleProbe"
    )

    character_style = document.styles.add_style(
        "CharacterStyleProbe", WD_STYLE_TYPE.CHARACTER
    )
    character_style.font.color.rgb = (
        RGBColor(0, 0x80, 0) if changed else RGBColor(0, 0, 0xFF)
    )
    paragraph = document.add_paragraph()
    paragraph.add_run("Character style definition changes").style = (
        "CharacterStyleProbe"
    )

    table = document.add_table(rows=1, cols=1)
    table.style = "Light Shading Accent 1" if changed else "Table Grid"
    table.cell(0, 0).text = "Table style changes"

    document.save(path)


def make_excel_row_column_styles(path: Path, changed: bool) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "RowColumnStyles"
    sheet["A1"] = "Row style cell"
    sheet["B2"] = "Column style cell"
    color = "FF00FF00" if changed else "FFFF0000"
    sheet.row_dimensions[1].fill = PatternFill("solid", fgColor=color)
    sheet.column_dimensions["B"].fill = PatternFill("solid", fgColor=color)
    workbook.save(path)


def rewrite_theme(source: Path, destination: Path, transform) -> None:
    with zipfile.ZipFile(source) as input_zip, zipfile.ZipFile(
        destination, "w", zipfile.ZIP_DEFLATED
    ) as output_zip:
        for item in input_zip.infolist():
            data = input_zip.read(item.filename)
            if item.filename in (
                "word/theme/theme1.xml",
                "xl/theme/theme1.xml",
            ):
                data = transform(data.decode("utf-8")).encode("utf-8")
            output_zip.writestr(item, data)


def change_accent1(text: str) -> str:
    return re.sub(
        r'(<a:accent1>\s*<a:srgbClr val=")[0-9A-Fa-f]{6}',
        r"\g<1>00AA00",
        text,
    )


def change_accent2(text: str) -> str:
    return re.sub(
        r'(<a:accent2>\s*<a:srgbClr val=")[0-9A-Fa-f]{6}',
        r"\g<1>0000AA",
        text,
    )


def change_word_minor_font(text: str) -> str:
    return re.sub(
        r'(<a:minorFont>\s*<a:latin typeface=")[^"]+(")',
        r"\g<1>Arial\g<2>",
        text,
    )


def make_word_theme() -> None:
    base = ROOT / "word-theme-base.docx"
    document = Document()

    color_style = document.styles.add_style(
        "ThemeColorProbe", WD_STYLE_TYPE.PARAGRAPH
    )
    color_style.font.name = "Calibri"
    properties = color_style.element.get_or_add_rPr()
    color = OxmlElement("w:color")
    color.set(qn("w:themeColor"), "accent1")
    properties.append(color)
    document.add_paragraph("Theme color changes", style="ThemeColorProbe")

    font_style = document.styles.add_style(
        "ThemeFontProbe", WD_STYLE_TYPE.PARAGRAPH
    )
    properties = font_style.element.get_or_add_rPr()
    fonts = OxmlElement("w:rFonts")
    fonts.set(qn("w:asciiTheme"), "minorHAnsi")
    fonts.set(qn("w:hAnsiTheme"), "minorHAnsi")
    properties.append(fonts)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "000000")
    properties.append(color)
    document.add_paragraph("Theme font changes", style="ThemeFontProbe")

    document.save(base)
    rewrite_theme(base, ROOT / "word-theme-color-changed.docx", change_accent1)
    rewrite_theme(base, ROOT / "word-theme-font-changed.docx", change_word_minor_font)


def make_excel_theme() -> None:
    base = ROOT / "excel-theme-base.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "ThemeColors"
    sheet["A1"] = "Theme accent1 font"
    sheet["A1"].font = Font(color=Color(theme=4))
    sheet["B1"] = "Theme accent2 fill"
    sheet["B1"].fill = PatternFill("solid", fgColor=Color(theme=5))
    sheet["C1"] = "Unchanged"
    workbook.save(base)
    rewrite_theme(
        base,
        ROOT / "excel-theme-changed.xlsx",
        lambda text: change_accent2(change_accent1(text)),
    )


def main() -> None:
    make_word(ROOT / "word-style-base.docx", False)
    make_word(ROOT / "word-style-changed.docx", True)
    make_excel(ROOT / "excel-style-base.xlsx", False)
    make_excel(ROOT / "excel-style-changed.xlsx", True)
    make_word_style_definitions(ROOT / "word-style-defs-base.docx", False)
    make_word_style_definitions(ROOT / "word-style-defs-changed.docx", True)
    make_excel_row_column_styles(ROOT / "excel-style-rowcol-base.xlsx", False)
    make_excel_row_column_styles(ROOT / "excel-style-rowcol-changed.xlsx", True)
    make_word_theme()
    make_excel_theme()


if __name__ == "__main__":
    main()
