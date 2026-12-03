"""Общие функции навыка sborka-otcheta: пути, книга расчета, форматы чисел, сумма прописью, таблицы."""

from __future__ import annotations

import json
import re
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import openpyxl

CALC_NAME = "Расчетный файл по складу.xlsx"
SHEET_FIRST_ROW = 4

_UNITS_M = ["", "ОДИН", "ДВА", "ТРИ", "ЧЕТЫРЕ", "ПЯТЬ", "ШЕСТЬ", "СЕМЬ", "ВОСЕМЬ", "ДЕВЯТЬ"]
_UNITS_F = ["", "ОДНА", "ДВЕ", "ТРИ", "ЧЕТЫРЕ", "ПЯТЬ", "ШЕСТЬ", "СЕМЬ", "ВОСЕМЬ", "ДЕВЯТЬ"]
_TEENS = ["ДЕСЯТЬ", "ОДИННАДЦАТЬ", "ДВЕНАДЦАТЬ", "ТРИНАДЦАТЬ", "ЧЕТЫРНАДЦАТЬ",
          "ПЯТНАДЦАТЬ", "ШЕСТНАДЦАТЬ", "СЕМНАДЦАТЬ", "ВОСЕМНАДЦАТЬ", "ДЕВЯТНАДЦАТЬ"]
_TENS = ["", "", "ДВАДЦАТЬ", "ТРИДЦАТЬ", "СОРОК", "ПЯТЬДЕСЯТ", "ШЕСТЬДЕСЯТ",
         "СЕМЬДЕСЯТ", "ВОСЕМЬДЕСЯТ", "ДЕВЯНОСТО"]
_HUNDREDS = ["", "СТО", "ДВЕСТИ", "ТРИСТА", "ЧЕТЫРЕСТА", "ПЯТЬСОТ", "ШЕСТЬСОТ",
             "СЕМЬСОТ", "ВОСЕМЬСОТ", "ДЕВЯТЬСОТ"]


def skill_dir() -> Path:
    return Path(__file__).resolve().parent.parent


def resolve_root(argument: str | None) -> Path:
    return Path(argument).resolve() if argument else Path.cwd()


def workspace(base: Path) -> dict[str, Path]:
    res = base / "Склад" / "Результаты"
    return {
        "base": base,
        "results": res,
        "calc": res / CALC_NAME,
        "text": res / "Отчет_текст.md",
        "map": res / "Карта_отчета.md",
        "registry": res / "Реестр_реквизитов.md",
        "parts": res / "Части_отчета",
        "skeleton": skill_dir() / "data" / "skeleton.json",
        "plan": res / "План_сборки.md",
        "assembled": res / "Отчет_сборка.md",
        "numbers": res / "Отчет_числа.json",
        "docx": res / "Отчет.docx",
    }


def load_skeleton(path: Path) -> dict:
    return json.loads(path.read_text(encoding="utf-8"))


def open_book(path: Path):
    if not path.exists():
        raise SystemExit(f"Нет расчетного файла: {path}")
    return openpyxl.load_workbook(path, data_only=True)


def cell_address(text: str) -> tuple[str, str]:
    """'Согласование!D19' -> ('Согласование', 'D19')."""
    if "!" not in text:
        raise SystemExit(f"Адрес ячейки без листа: {text}")
    sheet, addr = text.split("!", 1)
    return sheet.strip(), addr.strip().upper()


def get_cell(book, address: str):
    sheet, addr = cell_address(address)
    if sheet not in book.sheetnames:
        raise SystemExit(f"В книге нет листа «{sheet}»")
    return book[sheet][addr]


def _decimals_from_format(fmt: str | None) -> int | None:
    if not fmt or "General" in fmt:
        return None
    match = re.search(r"\.(0+)", fmt)
    return len(match.group(1)) if match else 0


def fmt_cell(value, number_format: str | None = "General") -> str:
    """Число в виде, принятом в отчете: разряды через пробел, десятичная запятая."""
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    if isinstance(value, bool):
        return "да" if value else "нет"
    if not isinstance(value, (int, float)):
        return str(value)

    percent = "%" in (number_format or "")
    decimals = _decimals_from_format(number_format)
    if decimals is None:
        if float(value).is_integer():
            return str(int(value))
        text = f"{float(value):.4f}".rstrip("0").rstrip(".")
        return text.replace(".", ",")

    scaled = float(value) * (100 if percent else 1)
    quant = Decimal(scaled).quantize(Decimal(1).scaleb(-decimals), rounding=ROUND_HALF_UP)
    text = f"{quant:.{decimals}f}"
    integer, _, fraction = text.partition(".")
    negative = integer.startswith("-")
    integer = integer.lstrip("-")
    integer = f"{int(integer):,}".replace(",", " ")
    out = integer + ("," + fraction if decimals else "")
    return ("-" if negative else "") + out + ("%" if percent else "")


def plain_number(value) -> str:
    """Число без единиц: для сверки и поиска."""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return fmt_cell(value, "General")


def _triple(number: int, feminine: bool) -> list[str]:
    words: list[str] = []
    hundreds, rest = divmod(number, 100)
    if hundreds:
        words.append(_HUNDREDS[hundreds])
    if 10 <= rest <= 19:
        words.append(_TEENS[rest - 10])
        return words
    tens, units = divmod(rest, 10)
    if tens:
        words.append(_TENS[tens])
    if units:
        words.append((_UNITS_F if feminine else _UNITS_M)[units])
    return words


def _scale_form(number: int, forms: tuple[str, str, str]) -> str:
    tail = number % 100
    if 11 <= tail <= 14:
        return forms[2]
    tail %= 10
    if tail == 1:
        return forms[0]
    if 2 <= tail <= 4:
        return forms[1]
    return forms[2]


def rub_words(value) -> str:
    """Сумма прописью без слова «рублей»: 2000000 -> ДВА МИЛЛИОНА."""
    number = int(round(float(value)))
    if number == 0:
        return "НОЛЬ"
    groups: list[int] = []
    rest = abs(number)
    while rest > 0:
        groups.append(rest % 1000)
        rest //= 1000
    scales = {
        1: ("ТЫСЯЧА", "ТЫСЯЧИ", "ТЫСЯЧ", True),
        2: ("МИЛЛИОН", "МИЛЛИОНА", "МИЛЛИОНОВ", False),
        3: ("МИЛЛИАРД", "МИЛЛИАРДА", "МИЛЛИАРДОВ", False),
    }
    parts: list[str] = []
    for index in range(len(groups) - 1, -1, -1):
        group = groups[index]
        if group == 0:
            continue
        if index == 0:
            words = _triple(group, False)
        else:
            one, few, many, feminine = scales[index]
            words = _triple(group, feminine)
            words.append(_scale_form(group, (one, few, many)))
        parts.append(" ".join(words))
    text = " ".join(parts)
    return ("МИНУС " + text) if number < 0 else text


def sheet_rows(ws, first_row: int, last_row: int, ncols: int = 7) -> list[list[str]]:
    banners = {
        rng.min_row
        for rng in ws.merged_cells.ranges
        if rng.min_row == rng.max_row and rng.min_col == 1 and rng.max_col >= ncols
    }
    rows: list[list[str]] = []
    for row in range(first_row, last_row + 1):
        cells = [ws.cell(row, col) for col in range(1, ncols + 1)]
        if row in banners:
            rows.append([fmt_cell(cells[0].value, cells[0].number_format)] + [""] * (ncols - 1))
            continue
        values = [fmt_cell(cell.value, cell.number_format) for cell in cells]
        if not any(values):
            continue
        rows.append(values)
    return rows


def md_table(rows: list[list[str]]) -> str:
    if not rows:
        return ""
    width = max(len(row) for row in rows)
    rows = [row + [""] * (width - len(row)) for row in rows]

    def escape(text: str) -> str:
        return text.replace("|", "\\|").replace("\n", " ").strip()

    lines = [
        "| " + " | ".join(escape(x) for x in rows[0]) + " |",
        "| " + " | ".join("---" for _ in rows[0]) + " |",
    ]
    for row in rows[1:]:
        lines.append("| " + " | ".join(escape(x) for x in row) + " |")
    return "\n".join(lines)


def table_bounds(ws, ncols: int = 7) -> tuple[int, int]:
    """Границы расчетной таблицы листа: от шапки «№» до блока «Сверка»."""
    first = SHEET_FIRST_ROW
    last = ws.max_row
    for row in range(first, ws.max_row + 1):
        value = ws.cell(row, 1).value
        if isinstance(value, str) and re.match(r"^\d+\.", value.strip()) and "верк" in value:
            last = row - 1
            break
    return first, last
