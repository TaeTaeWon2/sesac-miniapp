"""상품 리뷰 보고서 초안을 네 가지 파일 형식으로 내보냅니다."""

from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from xml.sax.saxutils import escape

from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


REPORT_TITLE = "큐텐재팬 상품·리뷰 보고서 초안"
INK = "182C43"
ACCENT = "146C64"
PALE = "E8F3F1"
PDF_FONT = "NanumGothic"
pdfmetrics.registerFont(TTFont(PDF_FONT, Path(__file__).parent / "data/fonts/NanumGothic-Regular.ttf"))


@dataclass(frozen=True)
class ReportSection:
    title: str
    columns: tuple[str, ...]
    rows: tuple[tuple[str | int, ...], ...]


def _pdf(sections: tuple[ReportSection, ...]) -> bytes:
    output = BytesIO()
    document = SimpleDocTemplate(
        output, pagesize=A4, title=REPORT_TITLE, leftMargin=40, rightMargin=40,
        topMargin=40, bottomMargin=40,
    )
    body = ParagraphStyle(
        "body", fontName=PDF_FONT, fontSize=10, leading=15, textColor=colors.HexColor(f"#{INK}"),
        wordWrap="CJK",
    )
    title = ParagraphStyle("title", parent=body, fontSize=21, leading=30, spaceAfter=12)
    heading = ParagraphStyle("heading", parent=body, fontSize=13, leading=19, keepWithNext=True)
    story = [Paragraph(REPORT_TITLE, title)]
    for section in sections:
        story.append(Paragraph(escape(section.title), heading))
        ratios = {
            1: (1,), 2: (0.24, 0.76), 3: (0.18, 0.14, 0.68), 5: (0.19, 0.10, 0.10, 0.10, 0.51),
        }[len(section.columns)]
        rows = [
            [Paragraph(escape(str(value)), body) for value in row]
            for row in (section.columns, *section.rows)
        ]
        table = Table(rows, colWidths=[document.width * ratio for ratio in ratios], repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(f"#{PALE}")),
            ("LINEBELOW", (0, 0), (-1, 0), 0.5, colors.HexColor(f"#{ACCENT}")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ]))
        story.extend((table, Spacer(1, 12)))
    document.build(story)
    return output.getvalue()


def _word(sections: tuple[ReportSection, ...]) -> bytes:
    document = Document()
    document.core_properties.title = REPORT_TITLE
    document.add_heading(REPORT_TITLE, 0)
    for section in sections:
        document.add_heading(section.title, level=1)
        if len(section.columns) == 1:
            for (value,) in section.rows:
                document.add_paragraph(str(value))
            continue
        table = document.add_table(rows=1, cols=len(section.columns), style="Light Shading Accent 1")
        for cell, title in zip(table.rows[0].cells, section.columns):
            cell.text = title
        for row in section.rows:
            for cell, value in zip(table.add_row().cells, row):
                cell.text = str(value)
    output = BytesIO()
    document.save(output)
    return output.getvalue()


def _excel(sections: tuple[ReportSection, ...]) -> bytes:
    workbook = Workbook()
    workbook.remove(workbook.active)
    workbook.properties.title = REPORT_TITLE
    for section in sections:
        sheet = workbook.create_sheet(section.title)
        sheet.sheet_view.showGridLines = False
        sheet.freeze_panes = "A3"
        sheet.append([REPORT_TITLE])
        sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(section.columns))
        sheet["A1"].font = Font(bold=True, size=15, color=INK)
        sheet.row_dimensions[1].height = 28
        sheet.append(section.columns)
        for cell in sheet[2]:
            cell.font = Font(bold=True, color=INK)
            cell.fill = PatternFill("solid", fgColor=PALE)
        widths = {1: (88,), 2: (24, 82), 3: (16, 14, 80), 5: (22, 11, 11, 11, 78)}[len(section.columns)]
        for index, width in enumerate(widths, start=1):
            sheet.column_dimensions[get_column_letter(index)].width = width
        for row_index, row in enumerate(section.rows, start=3):
            sheet.row_dimensions[row_index].height = 44
            for col_index, value in enumerate(row, start=1):
                cell = sheet.cell(row_index, col_index, value)
                cell.alignment = Alignment(wrap_text=True, vertical="center")
                if isinstance(value, str):
                    cell.data_type = "s"
                    if value.startswith("https://"):
                        cell.hyperlink = value
                        cell.style = "Hyperlink"
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def _presentation(sections: tuple[ReportSection, ...]) -> bytes:
    deck = Presentation()
    deck.core_properties.title = REPORT_TITLE
    deck.slide_width, deck.slide_height = Inches(13.33), Inches(7.5)
    for section in sections:
        for offset in range(0, len(section.rows), 4):
            slide = deck.slides.add_slide(deck.slide_layouts[6])
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = RGBColor.from_string("F5F9F8")
            kicker = slide.shapes.add_textbox(Inches(0.7), Inches(0.4), Inches(12), Inches(0.35))
            kicker.text_frame.text = REPORT_TITLE
            kicker.text_frame.paragraphs[0].font.color.rgb = RGBColor.from_string(ACCENT)
            title = slide.shapes.add_textbox(Inches(0.7), Inches(0.9), Inches(12), Inches(0.75))
            title.text_frame.text = f"{section.title} (계속)" if offset else section.title
            title_font = title.text_frame.paragraphs[0].font
            title_font.size = Pt(34)
            title_font.bold = True
            title_font.color.rgb = RGBColor.from_string(INK)
            for index, row in enumerate(section.rows[offset:offset + 4]):
                textbox = slide.shapes.add_textbox(
                    Inches(0.7), Inches(1.9 + 1.3 * index), Inches(11.9), Inches(1.2),
                )
                frame = textbox.text_frame
                frame.word_wrap = True
                paragraph = frame.paragraphs[0]
                paragraph.font.size = Pt(17)
                paragraph.font.color.rgb = RGBColor.from_string(INK)
                if len(row) == 2 and str(row[1]).startswith("https://"):
                    paragraph.text = f"{row[0]}  "
                    link = paragraph.add_run()
                    link.text = "출처 열기"
                    link.hyperlink.address = row[1]
                else:
                    paragraph.text = "  ·  ".join(
                        f"{column} {value}건" if isinstance(value, int) else str(value)
                        for column, value in zip(section.columns, row)
                    )
    output = BytesIO()
    deck.save(output)
    return output.getvalue()


REPORT_FORMATS = (
    ("PDF", "pdf", "application/pdf", _pdf),
    ("PPT", "pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation", _presentation),
    ("Excel", "xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", _excel),
    ("Word", "docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", _word),
)
