"""Шаг 4. Сборка документа Word: разметка отчета превращается в оформленный .docx.

Два прохода: первый строит документ с оглавлением без номеров, конвертирует его в PDF,
находит страницы заголовков и второй раз собирает документ с настоящими номерами страниц.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from _common import workspace

CAPTION_RE = re.compile(r"^Таблица\s+\d+\.")
HEADING_RE = re.compile(r"^(#{1,3})\s+(.*)$")

INK = "1F3864"
LIGHT = "F2F5FA"
RULE = "C9D3E3"
GREY = "595959"

WIDTHS_7 = (1.2, 4.6, 1.3, 2.8, 2.35, 2.35, 2.4)
TEXT_WIDTH_CM = 17.0


def plain(text: str) -> str:
    return text.replace("`", "").replace("**", "")


def set_style_font(style, size: float, bold: bool = False, italic: bool = False,
                   color: str | None = None) -> None:
    style.font.name = "Times New Roman"
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.italic = italic
    if color:
        style.font.color.rgb = RGBColor.from_string(color)
    rpr = style.element.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.append(fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        fonts.set(qn(attr), "Times New Roman")


def bottom_rule(paragraph, color: str = INK, size: int = 8, space: int = 6,
                position: str = "bottom") -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    element = OxmlElement(f"w:{position}")
    element.set(qn("w:val"), "single")
    element.set(qn("w:sz"), str(size))
    element.set(qn("w:space"), str(space))
    element.set(qn("w:color"), color)
    borders.append(element)
    p_pr.append(borders)


def field(paragraph, instruction: str, placeholder: str = "") -> None:
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruction
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = placeholder
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for element in (begin, instr, separate, text, end):
        run._r.append(element)


def shade(cell, fill: str) -> None:
    cell_properties = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    cell_properties.append(shd)


def table_borders(table, color: str = RULE, size: int = 4) -> None:
    properties = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), str(size))
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)
        borders.append(element)
    properties.append(borders)


def fixed_layout(table) -> None:
    properties = table._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    properties.append(layout)


def cell_margins(table, left: int = 70, right: int = 70, top: int = 30, bottom: int = 30) -> None:
    properties = table._tbl.tblPr
    margins = OxmlElement("w:tblCellMar")
    for edge, value in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:w"), str(value))
        element.set(qn("w:type"), "dxa")
        margins.append(element)
    properties.append(margins)


def repeat_header(row) -> None:
    properties = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    properties.append(header)


def prepare(document: Document) -> None:
    section = document.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.header_distance = Cm(1)
    section.footer_distance = Cm(1)
    section.different_first_page_header_footer = True

    normal = document.styles["Normal"]
    set_style_font(normal, 12)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    normal.paragraph_format.first_line_indent = Cm(1.25)
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_after = Pt(6)

    heading_1 = document.styles["Heading 1"]
    set_style_font(heading_1, 15, bold=True)
    heading_1.paragraph_format.first_line_indent = Cm(0)
    heading_1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    heading_1.paragraph_format.space_before = Pt(0)
    heading_1.paragraph_format.space_after = Pt(16)
    heading_1.paragraph_format.keep_with_next = True
    heading_1.paragraph_format.page_break_before = True

    heading_2 = document.styles["Heading 2"]
    set_style_font(heading_2, 13, bold=True, color=INK)
    heading_2.paragraph_format.first_line_indent = Cm(0)
    heading_2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    heading_2.paragraph_format.space_before = Pt(14)
    heading_2.paragraph_format.space_after = Pt(8)
    heading_2.paragraph_format.keep_with_next = True

    heading_3 = document.styles["Heading 3"]
    set_style_font(heading_3, 12, bold=True, italic=True, color=INK)
    heading_3.paragraph_format.first_line_indent = Cm(0)
    heading_3.paragraph_format.space_before = Pt(10)
    heading_3.paragraph_format.space_after = Pt(6)
    heading_3.paragraph_format.keep_with_next = True

    bullet = document.styles["List Bullet"]
    set_style_font(bullet, 12)
    bullet.paragraph_format.first_line_indent = Cm(0)
    bullet.paragraph_format.space_after = Pt(3)

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.paragraph_format.first_line_indent = Cm(0)
    prefix = footer.add_run("— ")
    field(footer, "PAGE", "1")
    suffix = footer.add_run(" —")
    for run in (prefix, suffix):
        run.font.size = Pt(9)
        run.font.name = "Times New Roman"
        run.font.color.rgb = RGBColor.from_string(GREY)
    for run in footer.runs:
        run.font.size = Pt(9)
        run.font.name = "Times New Roman"
        run.font.color.rgb = RGBColor.from_string(GREY)


def add_paragraph(document: Document, text: str, *, center: bool = False, bold: bool = False,
                  italic: bool = False, size: float | None = None, indent: bool = True,
                  color: str | None = None, space_before: float = 0, space_after: float | None = None):
    paragraph = document.add_paragraph()
    run = paragraph.add_run(plain(text))
    run.bold = bold
    run.italic = italic
    if size:
        run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    paragraph.paragraph_format.first_line_indent = Cm(1.25 if indent else 0)
    paragraph.paragraph_format.space_before = Pt(space_before)
    if space_after is not None:
        paragraph.paragraph_format.space_after = Pt(space_after)
    if center:
        paragraph.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    return paragraph


def add_cover(document: Document, lines: list[str]) -> None:
    title = lines[0] if lines else "ОТЧЕТ ОБ ОЦЕНКЕ"
    subtitle = lines[1] if len(lines) > 1 else ""
    body = [line for line in lines[2:] if line]

    paragraph = add_paragraph(document, title, center=True, bold=True, size=26, indent=False,
                              space_before=150, space_after=8)
    bottom_rule(paragraph, color=INK, size=12, space=10)
    if subtitle:
        add_paragraph(document, subtitle, center=True, italic=True, size=14, indent=False,
                      color=INK, space_before=10)

    index = 0
    for line in body:
        if line.startswith("Дата"):
            break
        add_paragraph(document, line, center=True, size=13, indent=False,
                      space_before=110 if index == 0 else 6, space_after=4)
        index += 1

    dates = [line for line in body if line.startswith("Дата")]
    for line in dates:
        add_paragraph(document, line, center=True, size=12, indent=False, space_before=14,
                      space_after=2)

    city = [line for line in body if line.startswith("г. ")]
    if city:
        paragraph = add_paragraph(document, city[0], center=True, size=12, indent=False,
                                  space_before=180)
        bottom_rule(paragraph, color=RULE, size=6, space=1, position="top")


def add_toc(document: Document, headings: list[tuple[int, str]], pages: dict[str, int]) -> None:
    title = document.add_paragraph()
    title.paragraph_format.first_line_indent = Cm(0)
    title.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(14)
    paragraph = title.add_run("СОДЕРЖАНИЕ")
    paragraph.bold = True
    paragraph.font.size = Pt(15)
    bottom_rule(title, color=INK, size=8, space=6)

    for level, text in headings:
        line = document.add_paragraph()
        line.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        line.paragraph_format.first_line_indent = Cm(0)
        line.paragraph_format.left_indent = Cm(0 if level == 1 else 0.8)
        line.paragraph_format.space_after = Pt(2)
        line.paragraph_format.line_spacing = 1.0
        line.paragraph_format.tab_stops.add_tab_stop(
            Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        run = line.add_run(text)
        run.bold = level == 1
        run.font.size = Pt(11.5 if level == 1 else 10.5)
        run2 = line.add_run("\t" + str(pages.get(text, "—")))
        run2.bold = level == 1
        run2.font.size = Pt(11.5 if level == 1 else 10.5)


def add_caption(document: Document, text: str) -> None:
    paragraph = document.add_paragraph()
    run = paragraph.add_run(text)
    run.italic = True
    run.font.size = Pt(10.5)
    run.font.color.rgb = RGBColor.from_string(GREY)
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.keep_with_next = True
    paragraph.paragraph_format.space_before = Pt(10)
    paragraph.paragraph_format.space_after = Pt(4)


def column_widths(rows: list[list[str]]) -> list[float]:
    width = max(len(row) for row in rows)
    weights = []
    for position in range(width):
        longest = max((len(row[position]) if position < len(row) else 0) for row in rows)
        weights.append(max(6, min(42, longest)))
    total = sum(weights)
    widths = [TEXT_WIDTH_CM * weight / total for weight in weights]
    return [max(1.6, item) for item in widths]


def add_table(document: Document, rows: list[list[str]]) -> None:
    width = max(len(row) for row in rows)
    table = document.add_table(rows=0, cols=width)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    fixed_layout(table)
    table_borders(table)
    cell_margins(table)
    widths = list(WIDTHS_7) if width == 7 else column_widths(rows)
    for column, size in zip(table.columns, widths):
        column.width = Cm(size)
    for index, values in enumerate(rows):
        values = [plain(value) for value in values]
        banner = width > 2 and values[0].strip() and not any(value.strip() for value in values[1:])
        cells = table.add_row().cells
        if banner:
            merged = cells[0].merge(cells[-1])
            merged.text = ""
            shade(merged, "E9EFF9")
            paragraph = merged.paragraphs[0]
            paragraph.paragraph_format.first_line_indent = Cm(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.0
            run = paragraph.add_run(values[0])
            run.bold = True
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor.from_string(INK)
            continue
        for position in range(width):
            text = values[position] if position < len(values) else ""
            cell = cells[position]
            cell.text = ""
            cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            cell.width = Cm(widths[position])
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.first_line_indent = Cm(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.0
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            run = paragraph.add_run(text)
            run.font.size = Pt(8.5)
            if index == 0:
                shade(cell, INK)
                run.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            elif index % 2 == 0:
                shade(cell, LIGHT)
    if len(table.rows):
        repeat_header(table.rows[0])


def split_row(line: str) -> list[str]:
    body = line.strip()
    if body.startswith("|"):
        body = body[1:]
    if body.endswith("|"):
        body = body[:-1]
    cells = re.split(r"(?<!\\)\|", body)
    return [cell.replace("\\|", "|").strip() for cell in cells]


def is_separator(line: str) -> bool:
    return bool(re.match(r"^\|?[\s:\-|]+\|?$", line)) and "-" in line


def collect(md_text: str) -> tuple[list[tuple[int, str]], list[str]]:
    headings: list[tuple[int, str]] = []
    cover: list[str] = []
    in_cover = False
    for raw in md_text.splitlines():
        line = raw.strip()
        if line == "<!--cover-->":
            in_cover = True
            continue
        if line == "<!--/cover-->":
            in_cover = False
            continue
        if in_cover and line:
            cover.append(line)
            continue
        match = HEADING_RE.match(line)
        if match:
            level = len(match.group(1))
            if level <= 2:
                headings.append((level, match.group(2).strip()))
    return headings, cover


def build(md_path: Path, docx_path: Path, pages: dict[str, int]) -> tuple[int, int]:
    text = md_path.read_text(encoding="utf-8")
    headings, cover = collect(text)
    document = Document()
    prepare(document)
    add_cover(document, cover)
    document.add_page_break()
    add_toc(document, headings, pages)

    lines = text.splitlines()
    index = 0
    paragraph_buffer: list[str] = []
    in_cover = False
    state = {"after_table": False}

    def flush() -> None:
        if paragraph_buffer:
            add_paragraph(document, " ".join(paragraph_buffer).strip(),
                          space_before=10 if state["after_table"] else 0)
            paragraph_buffer.clear()
            state["after_table"] = False

    while index < len(lines):
        line = lines[index]
        stripped = line.strip()

        if stripped == "<!--cover-->":
            flush()
            in_cover = True
            index += 1
            continue
        if stripped == "<!--/cover-->":
            in_cover = False
            index += 1
            continue
        if in_cover:
            index += 1
            continue
        if not stripped:
            flush()
            index += 1
            continue

        heading = HEADING_RE.match(stripped)
        if heading:
            flush()
            paragraph = document.add_heading(heading.group(2).strip(), level=len(heading.group(1)))
            if len(heading.group(1)) == 1:
                bottom_rule(paragraph)
            index += 1
            continue

        if stripped.startswith("|"):
            flush()
            block: list[str] = []
            while index < len(lines) and lines[index].strip().startswith("|"):
                block.append(lines[index].strip())
                index += 1
            rows = [split_row(row) for row in block if not is_separator(row)]
            if rows:
                add_table(document, rows)
                state["after_table"] = True
            continue

        if CAPTION_RE.match(stripped):
            flush()
            add_caption(document, stripped)
            index += 1
            continue

        if stripped.startswith("- "):
            flush()
            paragraph = document.add_paragraph(stripped[2:].strip(), style="List Bullet")
            paragraph.paragraph_format.first_line_indent = Cm(0)
            index += 1
            continue

        paragraph_buffer.append(stripped)
        index += 1

    flush()
    document.save(docx_path)
    return len(document.paragraphs), len(document.tables)


def find_soffice() -> str | None:
    for name in ("soffice", "libreoffice"):
        path = shutil.which(name)
        if path:
            return path
    for candidate in ("C:/Program Files/LibreOffice/program/soffice.exe",
                      "/Applications/LibreOffice.app/Contents/MacOS/soffice",
                      "/usr/bin/libreoffice"):
        if Path(candidate).exists():
            return candidate
    return None


def _norm(text: str) -> str:
    return re.sub(r"[^0-9a-zа-яё]+", "", text.lower())


def page_of_headings(pdf_path: Path, headings: list[tuple[int, str]]) -> dict[str, int]:
    import fitz

    document = fitz.open(pdf_path)
    toc_pages = set()
    for number in range(min(5, document.page_count)):
        text = document[number].get_text()
        if len(re.findall(r"\.{5,}", text)) >= 5:
            toc_pages.add(number)

    found: dict[str, int] = {}
    for number in range(document.page_count):
        if number in toc_pages:
            continue
        text = _norm(document[number].get_text())
        for _, title in headings:
            if title in found:
                continue
            if _norm(title) and _norm(title) in text:
                found[title] = number + 1
    return found


def main() -> int:
    parser = argparse.ArgumentParser(description="Сборка .docx из собранного текста")
    parser.add_argument("--root", default=None)
    parser.add_argument("--text", default=None)
    parser.add_argument("--out", default=None)
    parser.add_argument("--measure", action="store_true",
                        help="два прохода: определить страницы заголовков и вписать их в оглавление")
    parser.add_argument("--toc-map", default=None, help="JSON с номерами страниц заголовков")
    args = parser.parse_args()

    ws = workspace(Path(args.root).resolve() if args.root else Path.cwd())
    text_path = Path(args.text) if args.text else ws["assembled"]
    out = Path(args.out) if args.out else ws["docx"]
    map_path = Path(args.toc_map) if args.toc_map else ws["results"] / "Отчет_оглавление.json"
    if not text_path.exists():
        raise SystemExit(f"Нет собранного текста: {text_path}. Сначала 02_assemble.py")

    pages: dict[str, int] = {}
    if map_path.exists():
        pages = {key: int(value) for key, value in
                 json.loads(map_path.read_text(encoding="utf-8")).items()}

    paragraphs, tables = build(text_path, out, pages)

    if args.measure:
        soffice = find_soffice()
        if not soffice:
            print("LibreOffice не найден: оглавление собрано без номеров страниц")
        else:
            work = Path(tempfile.gettempdir()) / f"sborka_lo_{os.getpid()}"
            shutil.rmtree(work, ignore_errors=True)
            work.mkdir(parents=True, exist_ok=True)
            profile = work / "profile"
            first = work / "pass1.docx"
            build(text_path, first, {})
            subprocess.run(
                [soffice, f"-env:UserInstallation={profile.as_uri()}", "--headless",
                 "--convert-to", "pdf", "--outdir", str(work), str(first)],
                check=False, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300,
            )
            pdf = work / "pass1.pdf"
            headings, _ = collect(text_path.read_text(encoding="utf-8"))
            if not pdf.exists():
                print("PDF не собран: оглавление осталось без номеров страниц")
            else:
                pages = page_of_headings(pdf, headings)
                map_path.write_text(json.dumps(pages, ensure_ascii=False, indent=1),
                                    encoding="utf-8")
                paragraphs, tables = build(text_path, out, pages)
                print(f"Оглавление: страницы найдены для {len(pages)} заголовков из {len(headings)}")
                subprocess.run(
                    [soffice, f"-env:UserInstallation={profile.as_uri()}", "--headless",
                     "--convert-to", "pdf", "--outdir", str(work), str(out.resolve())],
                    check=False, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300,
                )
                final_pdf = work / (out.stem + ".pdf")
                if final_pdf.exists():
                    shutil.copyfile(final_pdf, out.with_suffix(".pdf"))
                    print(f"PDF для печати: {out.with_suffix('.pdf')}")
            shutil.rmtree(work, ignore_errors=True)

    print(f"Документ: {out} ({out.stat().st_size} байт, абзацев: {paragraphs}, таблиц: {tables})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
