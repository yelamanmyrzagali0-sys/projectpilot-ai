from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "USER_GUIDE.md"
OUTPUT = ROOT / "ProjectPilot-AI-User-Guide.docx"

BODY_FONT = "Arial"
MONO_FONT = "Consolas"
BLACK = RGBColor(0, 0, 0)
MUTED = RGBColor(82, 91, 105)
NAVY = "163F53"
LIGHT_BLUE = "EDF5F7"
PALE_GRAY = "F6F7F9"
BORDER = "D9D9D9"


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=80, start=100, bottom=80, end=100) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for margin, value in (
        ("top", top),
        ("start", start),
        ("bottom", bottom),
        ("end", end),
    ):
        node = tc_mar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_table_borders(table) -> None:
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = f"w:{edge}"
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "4")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), BORDER)


def repeat_table_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def remove_paragraph_borders(paragraph_element) -> None:
    p_pr = paragraph_element.get_or_add_pPr()
    border = p_pr.find(qn("w:pBdr"))
    if border is not None:
        p_pr.remove(border)


def set_repeat_table_rows(table) -> None:
    repeat_table_header(table.rows[0])


def set_font(run, name: str = BODY_FONT, size: float | None = None, bold=None) -> None:
    run.font.name = name
    run._element.get_or_add_rPr().rFonts.set(qn("w:ascii"), name)
    run._element.get_or_add_rPr().rFonts.set(qn("w:hAnsi"), name)
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), name)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold


def set_paragraph(
    paragraph,
    *,
    before: float = 0,
    after: float = 5,
    line: float = 1.12,
    keep_with_next: bool = False,
) -> None:
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = line
    paragraph.paragraph_format.keep_with_next = keep_with_next


def add_page_number(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = paragraph.add_run("Страница ")
    set_font(run, size=8.5)
    fld_char_begin = OxmlElement("w:fldChar")
    fld_char_begin.set(qn("w:fldCharType"), "begin")
    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = "PAGE"
    fld_char_end = OxmlElement("w:fldChar")
    fld_char_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_char_begin)
    run._r.append(instr_text)
    run._r.append(fld_char_end)


def configure_document(document: Document) -> None:
    section = document.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(0.72)
    section.bottom_margin = Inches(0.68)
    section.left_margin = Inches(0.78)
    section.right_margin = Inches(0.78)
    section.header_distance = Inches(0.3)
    section.footer_distance = Inches(0.32)
    section.different_first_page_header_footer = True

    styles = document.styles
    normal = styles["Normal"]
    normal.font.name = BODY_FONT
    normal._element.rPr.rFonts.set(qn("w:ascii"), BODY_FONT)
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), BODY_FONT)
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor(29, 36, 46)
    normal.paragraph_format.space_after = Pt(5)
    normal.paragraph_format.line_spacing = 1.12

    for style_name, size, before, after in (
        ("Heading 1", 16, 8, 9),
        ("Heading 2", 12.5, 9, 6),
        ("Heading 3", 11, 7, 4),
    ):
        style = styles[style_name]
        style.font.name = BODY_FONT
        style._element.rPr.rFonts.set(qn("w:ascii"), BODY_FONT)
        style._element.rPr.rFonts.set(qn("w:hAnsi"), BODY_FONT)
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = BLACK
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.keep_with_next = True

    title = styles["Title"]
    title.font.name = BODY_FONT
    title._element.rPr.rFonts.set(qn("w:ascii"), BODY_FONT)
    title._element.rPr.rFonts.set(qn("w:hAnsi"), BODY_FONT)
    title.font.size = Pt(24)
    title.font.bold = True
    title.font.color.rgb = BLACK
    title.paragraph_format.space_after = Pt(12)
    remove_paragraph_borders(title._element)

    for list_style_name in ("List Bullet", "List Number"):
        style = styles[list_style_name]
        style.font.name = BODY_FONT
        style._element.rPr.rFonts.set(qn("w:ascii"), BODY_FONT)
        style._element.rPr.rFonts.set(qn("w:hAnsi"), BODY_FONT)
        style.font.size = Pt(10.5)
        style.paragraph_format.space_after = Pt(3)
        style.paragraph_format.line_spacing = 1.08

    footer = section.footer
    footer_paragraph = footer.paragraphs[0]
    footer_paragraph.paragraph_format.space_after = Pt(0)
    add_page_number(footer_paragraph)


def add_cover(document: Document) -> None:
    for _ in range(4):
        document.add_paragraph()

    paragraph = document.add_paragraph(style="Title")
    remove_paragraph_borders(paragraph._p)
    run = paragraph.add_run("ProjectPilot AI руководство пользователя")
    set_font(run, size=25, bold=True)
    run.font.color.rgb = BLACK
    paragraph.paragraph_format.space_after = Pt(14)

    subtitle = document.add_paragraph()
    subtitle_run = subtitle.add_run(
        "Пошаговая инструкция по проверке документов, чертежей, "
        "проектной идеи и подготовке задач"
    )
    set_font(subtitle_run, size=12.5)
    subtitle_run.font.color.rgb = MUTED
    subtitle.paragraph_format.space_after = Pt(22)

    for label, value in (
        ("Версия", "1.2"),
        ("Дата", "2 декабря 2026 года"),
        ("Назначение", "Учебный проект, подготовка к защите и демонстрация платформы"),
    ):
        paragraph = document.add_paragraph()
        label_run = paragraph.add_run(f"{label}: ")
        set_font(label_run, size=10.5, bold=True)
        value_run = paragraph.add_run(value)
        set_font(value_run, size=10.5)
        paragraph.paragraph_format.space_after = Pt(3)

    document.add_page_break()


def add_contents(document: Document) -> None:
    document.add_paragraph("Содержание", style="Heading 1")
    contents = [
        "Начните здесь",
        "Назначение платформы",
        "Что важно знать до начала",
        "Общий маршрут работы",
        "Подготовка к работе",
        "Главная",
        "Раздел Документы",
        "Раздел Чертежи",
        "ИИ-помощник: оценка проекта",
        "ИИ-помощник: ответы по базе знаний",
        "ИИ-помощник: завершение задачи",
        "Раздел Задачи",
        "Какие данные передаются между разделами",
        "Полный пример для учебного проекта",
        "Какие результаты можно получить",
        "Что проверить перед защитой",
        "Частые проблемы",
        "Ограничения текущей версии",
        "Краткая инструкция для демонстрации",
    ]
    for index, item in enumerate(contents, start=1):
        add_manual_number(document, index, item, after=2, line=1.05)
    document.add_page_break()


def add_inline_runs(paragraph, text: str, size: float = 10.5) -> None:
    position = 0
    pattern = re.compile(r"(\*\*.+?\*\*|`.+?`)")
    for match in pattern.finditer(text):
        if match.start() > position:
            run = paragraph.add_run(text[position : match.start()])
            set_font(run, size=size)
        token = match.group(0)
        if token.startswith("**"):
            run = paragraph.add_run(token[2:-2])
            set_font(run, size=size, bold=True)
        else:
            run = paragraph.add_run(token[1:-1])
            set_font(run, name=MONO_FONT, size=max(8.5, size - 0.7))
            run.font.color.rgb = RGBColor(45, 66, 82)
        position = match.end()
    if position < len(text):
        run = paragraph.add_run(text[position:])
        set_font(run, size=size)


def add_manual_number(
    document: Document,
    number: int,
    text: str,
    *,
    after: float = 2.5,
    line: float = 1.08,
):
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.left_indent = Inches(0.32)
    paragraph.paragraph_format.first_line_indent = Inches(-0.22)
    set_paragraph(paragraph, after=after, line=line)
    add_inline_runs(paragraph, f"{number}. {text}")
    return paragraph


def parse_blocks(markdown: str):
    lines = markdown.splitlines()
    blocks = []
    index = 1
    paragraph_lines: list[str] = []

    def flush_paragraph() -> None:
        nonlocal paragraph_lines
        if paragraph_lines:
            blocks.append(("paragraph", " ".join(part.strip() for part in paragraph_lines)))
            paragraph_lines = []

    while index < len(lines):
        line = lines[index]
        stripped = line.strip()
        if not stripped:
            flush_paragraph()
            index += 1
            continue

        if stripped.startswith("```"):
            flush_paragraph()
            code_lines = []
            index += 1
            while index < len(lines) and not lines[index].strip().startswith("```"):
                code_lines.append(lines[index])
                index += 1
            blocks.append(("code", "\n".join(code_lines)))
            index += 1
            continue

        if stripped.startswith("|"):
            flush_paragraph()
            table_lines = []
            while index < len(lines) and lines[index].strip().startswith("|"):
                table_lines.append(lines[index].strip())
                index += 1
            rows = []
            for line_number, table_line in enumerate(table_lines):
                if line_number == 1 and re.match(r"^\|?[\s:|-]+\|?$", table_line):
                    continue
                cells = [cell.strip() for cell in table_line.strip("|").split("|")]
                rows.append(cells)
            if rows:
                blocks.append(("table", rows))
            continue

        heading_match = re.match(r"^(#{1,3})\s+(.+)$", stripped)
        if heading_match:
            flush_paragraph()
            blocks.append(("heading", len(heading_match.group(1)), heading_match.group(2)))
            index += 1
            continue

        bullet_match = re.match(r"^[-*]\s+(.+)$", stripped)
        if bullet_match:
            flush_paragraph()
            items = []
            current_text = bullet_match.group(1)
            index += 1
            while index < len(lines):
                candidate = lines[index].strip()
                match = re.match(r"^[-*]\s+(.+)$", candidate)
                if match:
                    items.append(current_text)
                    current_text = match.group(1)
                    index += 1
                    continue
                if not candidate:
                    break
                if candidate.startswith(("#", "|", "```")) or re.match(
                    r"^\d+\.\s+", candidate
                ):
                    break
                current_text += " " + candidate
                index += 1
            items.append(current_text)
            blocks.append(("bullets", items))
            continue

        number_match = re.match(r"^\d+\.\s+(.+)$", stripped)
        if number_match:
            flush_paragraph()
            items = []
            current_number = int(number_match.group(0).split(".", 1)[0])
            current_text = number_match.group(1)
            index += 1
            while index < len(lines):
                candidate = lines[index].strip()
                match = re.match(r"^(\d+)\.\s+(.+)$", candidate)
                if match:
                    items.append((current_number, current_text))
                    current_number = int(match.group(1))
                    current_text = match.group(2)
                    index += 1
                    continue
                if not candidate:
                    break
                if candidate.startswith(("#", "|", "-", "*", "```")):
                    break
                current_text += " " + candidate
                index += 1
            items.append((current_number, current_text))
            blocks.append(("numbers", items))
            continue

        paragraph_lines.append(line)
        index += 1

    flush_paragraph()
    return blocks


def add_table(document: Document, rows: list[list[str]]) -> None:
    if not rows:
        return
    column_count = len(rows[0])
    table = document.add_table(rows=len(rows), cols=column_count)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)
    set_repeat_table_rows(table)

    if column_count == 2:
        widths = [1.55, 5.25]
    elif column_count == 3:
        widths = [1.05, 2.45, 3.3]
    else:
        widths = [0.95, 1.4, 2.2, 2.25]
    widths = widths[:column_count]
    if sum(widths) != 6.8:
        widths[-1] += 6.8 - sum(widths)

    for column_index, width in enumerate(widths):
        table.columns[column_index].width = Inches(width)

    for row_index, values in enumerate(rows):
        for column_index, value in enumerate(values):
            cell = table.cell(row_index, column_index)
            cell.width = Inches(widths[column_index])
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_margins(cell)
            cell.text = value
            for paragraph in cell.paragraphs:
                set_paragraph(paragraph, before=0, after=0, line=1.04)
                if column_count == 4 and column_index == 0:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                else:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
                paragraph.clear()
                add_inline_runs(paragraph, value, size=9.2)
                for run in paragraph.runs:
                    set_font(run, size=9.2, bold=row_index == 0)
                    if row_index == 0:
                        run.font.color.rgb = RGBColor(255, 255, 255)
            if row_index == 0:
                set_cell_shading(cell, NAVY)
            elif row_index % 2 == 0:
                set_cell_shading(cell, LIGHT_BLUE)
            else:
                set_cell_shading(cell, "FFFFFF")

    document.add_paragraph().paragraph_format.space_after = Pt(1)


def add_code_block(document: Document, code: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.left_indent = Inches(0.18)
    paragraph.paragraph_format.right_indent = Inches(0.18)
    paragraph.paragraph_format.space_before = Pt(2)
    paragraph.paragraph_format.space_after = Pt(7)
    paragraph.paragraph_format.line_spacing = 1
    run = paragraph.add_run(code)
    set_font(run, name=MONO_FONT, size=8.8)
    run.font.color.rgb = RGBColor(42, 52, 65)
    p_pr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), PALE_GRAY)
    p_pr.append(shd)


def build_document() -> None:
    markdown = SOURCE.read_text(encoding="utf-8")
    document = Document()
    configure_document(document)
    add_cover(document)
    add_contents(document)

    page_break_headings: set[str] = set()

    blocks = parse_blocks(markdown)
    for index, block in enumerate(blocks):
        kind = block[0]
        next_kind = blocks[index + 1][0] if index + 1 < len(blocks) else ""
        if kind == "heading":
            level = block[1]
            text = block[2]
            if text == "ProjectPilot AI: руководство пользователя":
                continue
            if level == 2:
                paragraph = document.add_paragraph(text, style="Heading 1")
                paragraph.paragraph_format.page_break_before = text in page_break_headings
            elif level == 3:
                paragraph = document.add_paragraph(text, style="Heading 2")
            else:
                paragraph = document.add_paragraph(text, style="Heading 3")
            paragraph.paragraph_format.keep_with_next = True
            continue
        if kind == "paragraph":
            text = block[1]
            if text in {"Версия 1.2", "Дата: 2 декабря 2026 года"}:
                continue
            paragraph = document.add_paragraph()
            set_paragraph(paragraph)
            if next_kind in {"bullets", "numbers"}:
                paragraph.paragraph_format.keep_with_next = True
            add_inline_runs(paragraph, text)
            continue
        if kind == "bullets":
            items = block[1]
            for item_index, item in enumerate(items):
                paragraph = document.add_paragraph(style="List Bullet")
                set_paragraph(paragraph, after=2.5, line=1.08)
                paragraph.paragraph_format.keep_with_next = (
                    len(items) - 3 <= item_index < len(items) - 1
                )
                add_inline_runs(paragraph, item)
            continue
        if kind == "numbers":
            items = block[1]
            for item_index, (number, item) in enumerate(items):
                paragraph = add_manual_number(document, number, item)
                paragraph.paragraph_format.keep_with_next = (
                    len(items) - 3 <= item_index < len(items) - 1
                )
            continue
        if kind == "table":
            add_table(document, block[1])
            continue
        if kind == "code":
            add_code_block(document, block[1])

    document.core_properties.title = "ProjectPilot AI руководство пользователя"
    document.core_properties.subject = (
        "Инструкция по работе с документами, чертежами, ИИ-помощником и CRM"
    )
    document.core_properties.author = "ProjectPilot AI"
    document.core_properties.keywords = (
        "ProjectPilot AI, руководство, документы, чертежи, CRM, Streamlit"
    )
    document.save(OUTPUT)
    print(OUTPUT)


if __name__ == "__main__":
    build_document()
