#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Шаг 3. Текст отчета и тексты норм в Markdown.

Основной режим — `report`: страницы отчета в Markdown с маркером [СТРАНИЦА N]
перед каждой страницей по номерам исходного PDF; таблицы остаются таблицами.
Результат: `Склад/Результаты/Отчет_текст.md`.

Режим `norms` — тем же способом переводит в текст файлы папки «Нормы»:
`Склад/Результаты/Нормы/<имя>.md`.

Ключи:
  report --pdf --out
  norms  --norms-dir --out-dir
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import pdfplumber

from _common import (
    NORMS_DIR,
    NORMS_MD_DIR,
    PAGE_RE,
    PDF,
    REPORT_MD,
    TABLES_MD,
    compress_pages,
    journal,
    md_cell,
    md_table,
    rel,
    ru_int,
    setup,
)


# ---------------------------------------------------------------------------
# Страница PDF: текст и таблицы в порядке чтения
# ---------------------------------------------------------------------------

def clean_cell(value: str | None) -> str:
    return md_cell(value or "")


def page_elements(page: pdfplumber.page.Page) -> tuple[list[tuple[float, str, str]], list[list[list[str]]]]:
    """Элементы страницы [(верх, вид, текст)] и распознанные таблицы."""
    tables: list[tuple[tuple[float, float, float, float], list[list[str]]]] = []
    try:
        found = page.find_tables()
    except Exception:
        found = []
    for t in found:
        try:
            data = t.extract()
        except Exception:
            continue
        if not data:
            continue
        box = t.bbox
        area = max(0.0, (box[2] - box[0])) * max(0.0, (box[3] - box[1]))
        if area <= 0:
            continue
        tables.append((box, [[clean_cell(c) for c in row] for row in data]))

    # вложенные таблицы не выводим отдельно: их текст уже в ячейке внешней
    kept: list[tuple[tuple[float, float, float, float], list[list[str]]]] = []
    for box, data in tables:
        area = max(1.0, (box[2] - box[0]) * (box[3] - box[1]))
        nested = False
        for other, _ in tables:
            if other == box:
                continue
            other_area = max(1.0, (other[2] - other[0]) * (other[3] - other[1]))
            inter = max(0.0, min(box[2], other[2]) - max(box[0], other[0])) * max(
                0.0, min(box[3], other[3]) - max(box[1], other[1])
            )
            if inter / area > 0.8 and other_area > area:
                nested = True
                break
        if not nested:
            kept.append((box, data))

    def inside_table(x: float, y: float) -> bool:
        for box, _ in kept:
            if box[0] - 2 <= x <= box[2] + 2 and box[1] - 2 <= y <= box[3] + 2:
                return True
        return False

    words = []
    for w in page.extract_words(x_tolerance=2, y_tolerance=3, keep_blank_chars=False):
        x = (w["x0"] + w["x1"]) / 2
        y = (w["top"] + w["bottom"]) / 2
        if not inside_table(x, y):
            words.append(w)

    # строки: слова с близким верхом
    words.sort(key=lambda w: (round(w["top"], 1), w["x0"]))
    lines: list[dict] = []
    for w in words:
        if lines and abs(w["top"] - lines[-1]["top"]) <= 2.5:
            lines[-1]["words"].append(w)
        else:
            lines.append({"top": w["top"], "words": [w]})
    for line in lines:
        line["words"].sort(key=lambda w: w["x0"])
        line["text"] = " ".join(w["text"] for w in line["words"])
        line["x0"] = line["words"][0]["x0"]
        line["bottom"] = max(w["bottom"] for w in line["words"])
        line["height"] = max(w["bottom"] - w["top"] for w in line["words"])

    paragraphs: list[dict] = []
    for line in lines:
        if paragraphs:
            prev = paragraphs[-1]
            gap = line["top"] - prev["bottom"]
            if -1.0 <= gap <= max(2.0, 0.35 * prev["height"]):
                sep = "" if prev["text"].endswith(("\u00ad", "-")) else " "
                prev["text"] = prev["text"] + sep + line["text"]
                prev["bottom"] = line["bottom"]
                prev["height"] = max(prev["height"], line["height"])
                continue
        paragraphs.append(
            {
                "top": line["top"],
                "bottom": line["bottom"],
                "height": line["height"],
                "text": line["text"],
            }
        )

    elements: list[tuple[float, str, str]] = [(p["top"], "text", p["text"]) for p in paragraphs]
    for box, data in kept:
        table_md = md_table(data)
        if table_md:
            elements.append((box[1], "table", table_md))
    elements.sort(key=lambda e: (e[0], 0 if e[1] == "text" else 1))
    return elements, [data for _, data in kept]


def table_flags(data: list[list[str]]) -> list[str]:
    """Признаки сбоя распознавания таблицы: по ним таблица проверяется глазами."""
    rows = [[(c or "").strip() for c in r] for r in data]
    rows = [r for r in rows if any(r)]
    if not rows:
        return ["пустая таблица"]
    flags: list[str] = []
    ncols = max(len(r) for r in rows)
    if ncols <= 1:
        flags.append("одна колонка")
    if len(rows) < 2:
        flags.append("нет строк данных")
    header = " ".join(rows[0]).strip()
    if len(re.sub(r"\W", "", header)) < 3:
        flags.append("шапка не читается")
    if any(not any(r) for r in rows[1:]):
        flags.append("пустая строка")
    cells = [c for r in rows for c in r if c]
    if cells and not any(any(ch.isdigit() for ch in c) for c in cells) and len(rows) > 3:
        flags.append("нет чисел")
    return flags


def page_markdown(page: pdfplumber.page.Page) -> tuple[str, int, list[list[list[str]]]]:
    """Markdown одной страницы, число знаков и таблицы страницы."""
    elements, tables = page_elements(page)
    blocks: list[str] = []
    chars = 0
    for _, kind, text in elements:
        if not text.strip():
            continue
        blocks.append(text.strip())
        chars += len(re.sub(r"[|\\-]", "", text))
    return "\n\n".join(blocks), chars, tables


# ---------------------------------------------------------------------------
# Нормы: docx
# ---------------------------------------------------------------------------

def docx_markdown(path: Path) -> tuple[str, int, int]:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = Document(str(path))
    blocks: list[str] = []
    chars = 0
    n_tables = 0
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            p = Paragraph(child, doc)
            text = (p.text or "").strip()
            if not text:
                continue
            style = (p.style.name if p.style is not None else "") or ""
            level = re.search(r"(\d)", style)
            if style.lower().startswith(("heading", "заголовок")) and level:
                text = "#" * min(6, int(level.group(1))) + " " + text
            blocks.append(text)
            chars += len(text)
        elif child.tag == qn("w:tbl"):
            table = Table(child, doc)
            rows = []
            for row in table.rows:
                rows.append([clean_cell(cell.text) for cell in row.cells])
            table_md = md_table(rows)
            if table_md:
                blocks.append(table_md)
                n_tables += 1
                chars += sum(len(c) for r in rows for c in r)
    return "\n\n".join(blocks), chars, n_tables


def pdf_markdown(path: Path) -> tuple[str, int, int, int]:
    parts: list[str] = []
    chars = 0
    n_tables = 0
    empty: list[int] = []
    with pdfplumber.open(str(path)) as pdf:
        for i, page in enumerate(pdf.pages, 1):
            body, c, tables = page_markdown(page)
            chars += c
            n_tables += len(tables)
            if not body:
                empty.append(i)
                body = "> Страница без текстового слоя: сведения сверяются по изображению страницы."
            parts.append(f"[СТРАНИЦА {i}]\n\n{body}")
    return "\n\n".join(parts), chars, n_tables, len(pdf.pages)


def write_tables_index(path: Path, pdf: Path, tables: list[dict]) -> None:
    """Индекс распознанных таблиц: номер, страница, шапка, флаги качества."""
    flagged = [t for t in tables if t["flags"]]
    lines = [
        "# Индекс таблиц отчета",
        "",
        f"> Источник: `{rel(pdf)}`. Таблиц: {len(tables)}; с признаками сбоя: {len(flagged)}.",
        "> Номер `Т-NN` — сквозной по отчету; ссылка на таблицу в тексте разбора дается "
        "парой «таблица Т-NN, стр. N».",
        "> Флаги (одна колонка, нет строк данных, шапка не читается, пустая строка, нет "
        "чисел) означают, что таблица распознана с потерей структуры: ее читают по снимку "
        "страницы, а числа в расчет берутся только после сверки глазами.",
        "",
        md_table(
            [["Номер", "Страница", "Строк", "Столбцов", "Шапка", "Флаги"]]
            + [
                [
                    t["num"],
                    str(t["page"]),
                    str(t["rows"]),
                    str(t["cols"]),
                    t["header"][:80],
                    ", ".join(t["flags"]),
                ]
                for t in tables
            ]
        ),
        "",
    ]
    if flagged:
        lines += [
            "## Таблицы с признаками сбоя",
            "",
            "| Номер | Страница | Флаги | Начало шапки |",
            "| --- | --- | --- | --- |",
        ]
        lines += [
            f"| {t['num']} | {t['page']} | {', '.join(t['flags'])} | {md_cell(t['header'][:60])} |"
            for t in flagged
        ]
        lines.append("")
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines), encoding="utf-8")


# ---------------------------------------------------------------------------
# Команды
# ---------------------------------------------------------------------------

def run_report(args: argparse.Namespace) -> int:
    pdf_path = Path(args.pdf)
    if not pdf_path.exists():
        print(f"Нет файла отчета: {rel(pdf_path)}", file=sys.stderr)
        return 2

    pages: list[str] = []
    total_chars = 0
    total_tables = 0
    empty: list[int] = []
    tables_index: list[dict] = []
    with pdfplumber.open(str(pdf_path)) as pdf:
        total_pages = len(pdf.pages)
        for i, page in enumerate(pdf.pages, 1):
            body, chars, tables = page_markdown(page)
            total_chars += chars
            for data in tables:
                rows = [[(c or "").strip() for c in r] for r in data]
                rows = [r for r in rows if any(r)]
                total_tables += 1
                tables_index.append(
                    {
                        "num": f"Т-{total_tables:02d}",
                        "page": i,
                        "rows": len(rows),
                        "cols": max((len(r) for r in rows), default=0),
                        "header": " | ".join(rows[0]) if rows else "",
                        "flags": table_flags(data),
                    }
                )
            if not body:
                empty.append(i)
                body = (
                    "> Страница без текстового слоя. Сведения с этой страницы сверяются "
                    "по изображению «" + f"{pdf_path.stem}_с{i}.png" + "» (сверить по изображению)."
                )
            pages.append(f"[СТРАНИЦА {i}]\n\n{body}")

    header = [
        f"> Источник: `{rel(pdf_path)}`. Маркер [СТРАНИЦА N] — страница N исходного PDF.",
        f"> Страниц: {total_pages}; таблиц: {total_tables}; знаков: {total_chars} "
        f"({ru_int(total_chars)}).",
    ]
    if empty:
        header.append(
            f"> Страницы без текста: {compress_pages(empty)} — сверять по изображениям "
            f"`{pdf_path.stem}_сN.png` в «Склад/Результаты» (шаг 5)."
        )
    text = "\n".join(header) + "\n\n" + "\n\n".join(pages) + "\n"

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(text, encoding="utf-8")
    print(f"Записано: {rel(out)}")
    n_marks = sum(1 for line in text.splitlines() if PAGE_RE.match(line.strip()))
    print(f"Страниц: {total_pages}; маркеров [СТРАНИЦА N]: {n_marks}")
    print(f"Таблиц: {total_tables}; знаков: {ru_int(total_chars)}")
    if empty:
        print(f"Страницы без текста: {compress_pages(empty)}")

    flagged = [t for t in tables_index if t["flags"]]
    if tables_index and not args.no_tables:
        index_path = Path(args.tables)
        write_tables_index(index_path, pdf_path, tables_index)
        print(f"Индекс таблиц: {rel(index_path)} (таблиц {len(tables_index)}, "
              f"с признаками сбоя {len(flagged)})")
        if flagged:
            print("Проверить по снимку до взятия чисел:")
            for t in flagged:
                print(f"  {t['num']} стр. {t['page']}: {', '.join(t['flags'])}")

    journal(
        "3. Текст отчета",
        "03_markdown.py report",
        {"pdf": rel(pdf_path), "out": rel(out), "tables": None if args.no_tables else rel(args.tables)},
        f"страниц {total_pages}, таблиц {total_tables} (со сбоями {len(flagged)}), "
        f"знаков {ru_int(total_chars)}, без текста {len(empty)}",
    )
    return 0


def run_norms(args: argparse.Namespace) -> int:
    norms_dir = Path(args.norms_dir)
    out_dir = Path(args.out_dir)
    if not norms_dir.exists():
        print(f"Нет папки норм: {rel(norms_dir)}", file=sys.stderr)
        return 2
    files = [p for p in sorted(norms_dir.iterdir()) if p.is_file() and p.suffix.lower() in (".docx", ".pdf", ".txt", ".md")]
    if not files:
        print(f"В папке {rel(norms_dir)} нет файлов docx, pdf, txt, md", file=sys.stderr)
        return 2

    out_dir.mkdir(parents=True, exist_ok=True)
    done = 0
    for path in files:
        suffix = path.suffix.lower()
        try:
            if suffix == ".docx":
                body, chars, n_tables = docx_markdown(path)
                note = "docx, страниц в файле нет"
                pages_note = ""
            elif suffix == ".pdf":
                body, chars, n_tables, n_pages = pdf_markdown(path)
                note = f"pdf, страниц: {n_pages}"
                pages_note = " Маркер [СТРАНИЦА N] — страница N исходного PDF."
            else:
                body = path.read_text(encoding="utf-8", errors="replace").strip()
                chars = len(body)
                n_tables = body.count("\n| ---")
                note = suffix.lstrip(".")
                pages_note = ""
        except Exception as exc:  # noqa: BLE001
            print(f"Не разобран {rel(path)}: {exc}", file=sys.stderr)
            continue
        if not body.strip():
            print(f"Пустой текст: {rel(path)}", file=sys.stderr)
            continue
        header = [
            f"> Источник: `{rel(path)}`. Формат: {note}.{pages_note}",
            f"> Таблиц: {n_tables}; знаков: {chars} ({ru_int(chars)}).",
        ]
        target = out_dir / (path.stem + ".md")
        target.write_text("\n".join(header) + "\n\n" + body + "\n", encoding="utf-8")
        print(f"  {rel(path)} → {rel(target)} ({ru_int(chars)} знаков, таблиц {n_tables})")
        done += 1
    print(f"\nПереведено файлов: {done} из {len(files)} в {rel(out_dir)}/")
    journal(
        "4. Тексты норм",
        "03_markdown.py norms",
        {"norms-dir": rel(norms_dir), "out-dir": rel(out_dir)},
        f"файлов {done} из {len(files)}",
    )
    return 0 if done else 1


def main() -> int:
    setup()
    ap = argparse.ArgumentParser(description="Текст отчета и норм в Markdown")
    ap.add_argument("mode", choices=["report", "norms"])
    ap.add_argument("--pdf", default=str(PDF))
    ap.add_argument("--out", default=str(REPORT_MD))
    ap.add_argument("--tables", default=str(TABLES_MD), help="индекс таблиц отчета")
    ap.add_argument("--no-tables", action="store_true", help="не писать индекс таблиц")
    ap.add_argument("--norms-dir", default=str(NORMS_DIR))
    ap.add_argument("--out-dir", default=str(NORMS_MD_DIR))
    args = ap.parse_args()
    return run_report(args) if args.mode == "report" else run_norms(args)


if __name__ == "__main__":
    raise SystemExit(main())
