from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parents[2]
SAMPLE = ROOT / "sample"
SAMPLE.mkdir(exist_ok=True)


def make_banner() -> Path:
    width, height = 960, 320
    image = Image.new("RGB", (width, height), "#1f3a5f")
    pixels = image.load()
    for y in range(height):
        for x in range(width):
            t = x / (width - 1)
            u = y / (height - 1)
            r = int(31 + 12 * t + 8 * u)
            g = int(58 + 36 * t + 18 * u)
            b = int(95 + 55 * t + 30 * u)
            pixels[x, y] = (r, g, b)

    draw = ImageDraw.Draw(image)
    draw.rounded_rectangle((42, 42, 918, 278), radius=24, outline="#7fa8d9", width=3)
    draw.ellipse((760, 86, 884, 210), fill="#217346")
    draw.rectangle((792, 112, 858, 150), outline="#ffffff", width=5)
    draw.line((798, 131, 822, 131), fill="#ffffff", width=5)
    draw.line((798, 141, 840, 141), fill="#ffffff", width=5)
    try:
        font_big = ImageFont.truetype(r"C:\Windows\Fonts\segoeuib.ttf", 64)
        font_small = ImageFont.truetype(r"C:\Windows\Fonts\segoeui.ttf", 28)
    except OSError:
        font_big = ImageFont.load_default()
        font_small = ImageFont.load_default()
    draw.text((84, 86), "OFFICE VIEWER", fill="#ffffff", font=font_big)
    draw.text(
        (88, 176),
        "Word & Excel preview inside Visual Studio Code",
        fill="#cfe0f5",
        font=font_small,
    )

    target = SAMPLE / "banner.png"
    image.save(target)
    return target


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    rel_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), rel_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(color)
    r_pr.append(underline)
    new_run.append(r_pr)
    text_element = OxmlElement("w:t")
    text_element.text = text
    new_run.append(text_element)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_table(document: Document) -> None:
    rows = [
        ("模块", "负责人", "当前进度", "状态"),
        ("Word 预览", "邱大旺", "95%", "已完成联调"),
        ("Excel 预览", "林晓", "88%", "测试中"),
        ("导出与打印", "周宁", "60%", "排期确认"),
    ]
    table = document.add_table(rows=len(rows), cols=4)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ["模块", "负责人", "当前进度", "状态"]
    for row_index, row in enumerate(rows):
        for cell_index, value in enumerate(row):
            cell = table.cell(row_index, cell_index)
            cell.text = ""
            paragraph = cell.paragraphs[0]
            run = paragraph.add_run(value)
            if row_index == 0:
                run.bold = True
    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    for row in table.rows:
        for index, cell in enumerate(row.cells):
            cell.width = Inches([1.6, 1.2, 1.1, 1.5][index])


def main() -> None:
    banner = make_banner()
    document = Document()

    normal = document.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")

    core = document.core_properties
    core.title = "Office Viewer 示例文档"
    core.author = "Office Viewer"

    document.add_heading("Office Viewer 示例文档", level=0)
    document.add_paragraph(
        "一个用于在 VS Code 中直接查看 Word 与 Excel 文件的扩展",
        style="Subtitle",
    )

    document.add_heading("1. 功能概览", level=1)
    paragraph = document.add_paragraph("这个示例文档覆盖了日常报告里最常见的排版元素：")
    paragraph.add_run("标题、正文").bold = True
    paragraph.add_run("、")
    paragraph.add_run("加粗、斜体、下划线").italic = True
    paragraph.add_run("、项目列表、表格、图片和超链接。预览器会把它们转换为语义化 HTML，再以纸张样式呈现。")
    paragraph.add_run(" 这是一段额外加粗并带下划线的重点说明。").bold = True
    paragraph.add_run(" 以及删除线示例。").underline = True

    document.add_paragraph("支持 .docx 的完整富文本内容转换。", style="List Bullet")
    document.add_paragraph("支持 .doc 旧格式的纯文本提取（带提示）。", style="List Bullet")
    document.add_paragraph("支持 .xlsx / .xlsm / .xlsb / .xls 的多工作表预览。", style="List Bullet")

    document.add_heading("2. 使用步骤", level=1)
    document.add_paragraph("在资源管理器中双击文件即可打开。", style="List Number")
    document.add_paragraph("在工具栏中可以选择「用默认应用打开」或重新加载。", style="List Number")
    document.add_paragraph("Word 文档支持目录、缩放与适合宽度。", style="List Number")

    document.add_heading("2.1 图片与超链接", level=2)
    document.add_picture(str(banner), width=Inches(6.2))
    document.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

    paragraph = document.add_paragraph("访问 ")
    add_hyperlink(paragraph, "项目主页", "https://example.com/office-viewer")
    paragraph.add_run(" 了解更多信息。")

    document.add_heading("2.2 项目进度", level=2)
    add_table(document)

    document.add_heading("3. 已知限制", level=1)
    document.add_paragraph(
        "预览器专注于阅读体验：不修改原始文件，也不执行宏。复杂的分栏、精确分页、页眉页脚和批注不会完整呈现。"
    )
    quote = document.add_paragraph(
        "提示：如需完整保真或编辑内容，请使用「用默认应用打开」。",
    )
    quote.style = "Intense Quote"

    document.add_heading("4. 技术说明", level=2)
    document.add_paragraph(
        "本扩展通过自定义编辑器（Custom Editor）注册 .docx / .doc / .xlsx / .xlsm / .xlsb / .xls 文件，"
        "解析完全在本地完成，不会上传任何数据。"
    )

    target = SAMPLE / "demo.docx"
    document.save(target)
    print(f"wrote {target} ({target.stat().st_size} bytes)")

    # A second revision used by the Git diff tests.
    for paragraph in document.paragraphs:
        if paragraph.text == "Office Viewer 示例文档" and paragraph.runs:
            paragraph.runs[0].text = "Office Viewer 示例文档（v2 修订）"
            break
    document.add_paragraph("本段为 v2 新增内容，用于验证 Git HEAD 与工作区之间的差异。")
    variant = SAMPLE / "demo-v2.docx"
    document.save(variant)
    print(f"wrote {variant} ({variant.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
