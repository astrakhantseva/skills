"""Сверка чисел собранного отчета с расчетным файлом: у каждого числа должен быть адрес."""

from __future__ import annotations

import re
from pathlib import Path

from _common import fmt_cell, open_book, sheet_rows

NUMBER_RE = re.compile(r"(?<![\d.,:])(\d[\d \u00a0]*(?:[.,]\d+)?)(\s?%?)(?![\d:])")
DATE_RE = re.compile(r"\d{1,2}\.\d{1,2}\.\d{2,4}")
CADASTRE_RE = re.compile(r"\d{2}:\d{2}:\d{6,7}:\d+")
CLAUSE_BEFORE = re.compile(
    r"(?:п\.|пп\.|пункт[а-я]*|ст\.|стать[а-я]*|ч\.|част[а-я]*|№|раздел[а-я]*|гл\.|рис\.|"
    r"табл\.|Таблица|ФСО\s*[IVX0-9]*|д\.|литер[а]?|корп\.?|стр\.|ОГРН|ИНН|КПП|КУВИ|ОКПО|ОКАТО)\s*:?\s*$"
)
RANGE_BEFORE = re.compile(r"\d\s*[-–—]\s*$")
RANGE_AFTER = re.compile(r"^\s*[-–—]\s*\d")
PAGES_AFTER = re.compile(r"^\s?с\.")


def normalize(raw: str) -> str:
    text = raw.replace("\u00a0", " ").replace(" ", "").replace(",", ".")
    text = text.replace("%", "")
    return text.rstrip(".")


def allowed_values(book) -> set[str]:
    """Все числа книги расчета в разных округлениях — для разряда «совпадает с расчетом»."""
    values: set[str] = set()
    for ws in book.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if not isinstance(value, (int, float)) or isinstance(value, bool):
                    continue
                values.add(normalize(fmt_cell(value, cell.number_format)))
                for digits in range(0, 5):
                    values.add(normalize(f"{float(value):.{digits}f}"))
                    values.add(normalize(f"{float(value) * 100:.{digits}f}"))
    return values


def spans_from_entries(entries: list[dict]) -> list[tuple[int, int, str]]:
    spans = []
    for entry in entries:
        start, end = int(entry["start"]), int(entry["end"])
        if end > start:
            spans.append((start, end, str(entry.get("address") or "")))
    return sorted(spans)


def audit(text: str, entries: list[dict], book) -> dict:
    spans = spans_from_entries(entries)
    dates = [(m.start(), m.end()) for m in DATE_RE.finditer(text)]
    cadastres = [(m.start(), m.end()) for m in CADASTRE_RE.finditer(text)]
    allowed = allowed_values(book)
    errors: list[dict] = []
    warnings: list[dict] = []
    covered = 0

    def inside(ranges, position):
        for start, end in ranges:
            if start <= position < end:
                return True
        return False

    for match in NUMBER_RE.finditer(text):
        start, end = match.span(1)
        if inside([(s, e) for s, e, _ in spans], start):
            covered += 1
            continue
        if inside(dates, start) or inside(cadastres, start):
            continue
        raw = match.group(1).strip()
        if not raw:
            continue
        line_start = text.rfind("\n", 0, start) + 1
        prefix = text[line_start:start]
        if re.fullmatch(r"#{1,3}\s*", prefix):
            continue
        if text[max(0, start - 2):start] == "| " and text[end:end + 2] == " |":
            continue
        before = text[max(0, start - 24):start]
        if RANGE_BEFORE.search(before):
            continue
        if RANGE_AFTER.match(text[end:end + 4]):
            continue
        if CLAUSE_BEFORE.search(before):
            continue
        value = normalize(raw)
        if not value:
            continue
        try:
            numeric = float(value)
        except ValueError:
            continue
        if numeric.is_integer() and 0 <= numeric <= 31:
            continue
        if numeric.is_integer() and 1900 <= numeric <= 2100:
            continue
        line = text.count("\n", 0, start) + 1
        record = {"line": line, "raw": match.group(0).strip(), "value": value}
        if " " not in raw.strip() and re.fullmatch(r"\d{7,}", raw.strip()):
            continue
        if PAGES_AFTER.match(text[end:end + 4]):
            continue
        if value in allowed:
            warnings.append(record)
        else:
            errors.append(record)
    return {
        "errors": errors,
        "warnings": warnings,
        "covered": covered,
        "numbers_total": len(NUMBER_RE.findall(text)),
    }


def render_report(result: dict, source: str) -> str:
    lines = [
        "# Сверка чисел собранного отчета",
        "",
        f"> Текст: `{source}`. Число с адресом — взято токеном `{{calc:Лист!Ячейка}}` или "
        "таблицей расчета. Число без адреса проверяется отдельно.",
        "",
        f"- чисел в тексте: {result['numbers_total']};",
        f"- с адресом в расчетном файле: {result['covered']};",
        f"- без адреса, но совпадает с расчетом (предупреждение): {len(result['warnings'])};",
        f"- без адреса и не найдено в расчете (ошибка): {len(result['errors'])}.",
        "",
    ]
    if result["errors"]:
        lines += ["## Ошибки: числа не из расчета", "",
                  "| Строка | Число | Значение |", "| --- | --- | --- |"]
        lines += [f"| {item['line']} | {item['raw']} | {item['value']} |" for item in result["errors"]]
        lines.append("")
    if result["warnings"]:
        lines += ["## Предупреждения: число из расчета, но введено без адреса", "",
                  "| Строка | Число |", "| --- | --- |"]
        lines += [f"| {item['line']} | {item['raw']} |" for item in result["warnings"]]
        lines.append("")
    if not result["errors"] and not result["warnings"]:
        lines += ["Замечаний нет: каждое число текста имеет адрес в расчетном файле.", ""]
    return "\n".join(lines)


def load_text_and_entries(md_path: Path, numbers_path: Path) -> tuple[str, list[dict]]:
    text = md_path.read_text(encoding="utf-8")
    import json
    entries = json.loads(numbers_path.read_text(encoding="utf-8"))["entries"]
    return text, entries


def run(md_path: Path, numbers_path: Path, calc_path: Path) -> dict:
    text, entries = load_text_and_entries(md_path, numbers_path)
    book = open_book(calc_path)
    return audit(text, entries, book)
