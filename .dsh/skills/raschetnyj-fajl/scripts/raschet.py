#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Расчетный файл по отчету об оценке недвижимости.

Команды:
  extract  — собрать и проверить реестр исходных чисел по тексту отчета;
  build    — записать книгу Excel формулами по модели;
  recalc   — пересчитать книгу в LibreOffice;
  check    — проверить веса, пустые ссылки, числа вместо формул,
             ссылки расчетных ячеек на числа отчета, флаги расхождений,
             режим переключателя, дубли входов, формулы вне карты сборки
             и высоту строк.

Пути по умолчанию:
  модель   — .dsh/skills/raschetnyj-fajl/data/model.json
  отчет    — Склад/Результаты/Отчет_текст.md (текст от навыка razbor-otcheta)
  книга    — Склад/Результаты/Расчетный файл по складу.xlsx
"""
from __future__ import annotations

import argparse
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.properties import PageSetupProperties

try:  # высота строк считается по ширине текста; без Pillow — по числу знаков
    from PIL import ImageFont
except Exception:  # pragma: no cover
    ImageFont = None

SKILL_DIR = Path(__file__).resolve().parent.parent
DEFAULT_MODEL = SKILL_DIR / "data" / "model.json"
DEFAULT_OUT = Path("Склад/Результаты/Расчетный файл по складу.xlsx")
DEFAULT_REPORT = Path("Склад/Результаты/Отчет_текст.md")

# листы, которые собирает навык; все прочие в готовой книге принадлежат другим навыкам
BOOK_SHEETS = ("Вход", "Продажа", "Аренда", "Расчет", "Согласование", "_meta")
# лист аналогов рассчитан на три колонки E–G
ANALOG_COUNT = 3

# ---------------------------------------------------------------------------
# Общие помощники
# ---------------------------------------------------------------------------

FONT = "Calibri"
CLR_HEADER = "1F4E79"
CLR_SECTION = "D9E2F3"
CLR_INPUT = "FFF2CC"
CLR_REPORT = "E7E6E6"
CLR_CHECK = "E2EFDA"
CLR_BAD = "F8CBAD"
CLR_WHITE = "FFFFFF"

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def norm_variants(text: str) -> list[str]:
    """Варианты нормализации текста: переносы, дефисы, пробелы."""
    if text is None:
        return [""]
    s = str(text).replace("\u00a0", " ").replace("ё", "е").replace("Ё", "Е")
    s = s.replace("–", "-").replace("—", "-").replace("−", "-")
    a = re.sub(r"-\s*\n\s*", "", s)
    b = re.sub(r"-\s*\n\s*", "-", s)
    c = s
    out = []
    for x in (a, b, c):
        x = re.sub(r"\s+", " ", x).strip()
        out.append(x)
    return out


def norm(text: str) -> str:
    return norm_variants(text)[0]


def split_pages(report_text: str) -> dict[int, str]:
    parts = re.split(r"\[СТРАНИЦА\s+(\d+)\]", report_text)
    pages: dict[int, str] = {}
    for i in range(1, len(parts), 2):
        pages[int(parts[i])] = parts[i + 1]
    return pages


def parse_number(token: str) -> float | None:
    t = token.strip().replace("\u00a0", " ").replace(" ", "")
    percent = t.endswith("%")
    t = t.rstrip("%").replace(",", ".")
    t = re.sub(r"[^0-9.+-]", "", t)
    if not t or t in {"+", "-", ".", "-.", "+."}:
        return None
    try:
        v = float(t)
    except ValueError:
        return None
    if percent:
        v /= 100.0
    return v


NUMBER_TOKEN = re.compile(r"[-+]?\d[\d\s\u00a0]*(?:[.,]\d+)?\s*%?")


def extract_closest_number(text: str, target: float) -> tuple[float | None, str | None]:
    best = None
    best_token = None
    best_diff = float("inf")
    for m in NUMBER_TOKEN.finditer(text or ""):
        token = m.group(0)
        v = parse_number(token)
        if v is None:
            continue
        d = abs(v - target)
        if d < best_diff:
            best_diff = d
            best = v
            best_token = token
    return best, best_token


def resolve(value: Any, registry: "InputRegistry") -> Any:
    """Подставить {{ID}} в ссылки на лист «Вход»."""
    if not isinstance(value, str):
        return value
    def repl(m: re.Match) -> str:
        key = m.group(1)
        if key == "ACTIVE_RATE":
            return "'Вход'!$D$8"
        if key == "STEP":
            return "'Вход'!$D$9"
        if key == "MANUAL_RATE":
            return "'Вход'!$D$6"
        row = registry.rows.get(key)
        if row is None:
            raise KeyError(f"Неизвестный вход: {key}")
        return f"'Вход'!$F${row}"
    return re.sub(r"\{\{([A-Z0-9_]+)\}\}", repl, value)


def formula_or_number(value: Any, registry: "InputRegistry") -> str | int | float:
    """В расчетной ячейке число записывается формулой =число."""
    v = resolve(value, registry)
    if isinstance(v, str):
        if v.startswith("="):
            return v
        if re.fullmatch(r"[-+]?\d+(?:[.,]\d+)?", v.strip()):
            return "=" + v.strip().replace(",", ".")
        return "=" + v
    if isinstance(v, bool):
        return "=" + ("1" if v else "0")
    if isinstance(v, (int, float)):
        return "=" + repr(float(v)) if isinstance(v, float) else "=" + str(v)
    return "=" + str(v)


# ---------------------------------------------------------------------------
# Стили
# ---------------------------------------------------------------------------

def style_header(ws, row: int, first_col: int, last_col: int) -> None:
    for c in range(first_col, last_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = Font(name=FONT, bold=True, color=CLR_WHITE, size=10)
        cell.fill = PatternFill("solid", fgColor=CLR_HEADER)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[row].height = 42


def style_section(ws, row: int, first_col: int, last_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=first_col, end_row=row, end_column=last_col)
    cell = ws.cell(row=row, column=first_col, value=title)
    cell.font = Font(name=FONT, bold=True, size=10, color=CLR_HEADER)
    cell.fill = PatternFill("solid", fgColor=CLR_SECTION)
    cell.alignment = Alignment(horizontal="left", vertical="center")
    for c in range(first_col, last_col + 1):
        ws.cell(row=row, column=c).border = BORDER
    ws.row_dimensions[row].height = 22


def style_row(ws, row: int, first_col: int, last_col: int, fill: str | None = None,
              bold: bool = False, wrap: bool = False) -> None:
    for c in range(first_col, last_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.border = BORDER
        cell.font = Font(name=FONT, size=10, bold=bold)
        cell.alignment = Alignment(vertical="top", wrap_text=wrap)
        if fill:
            cell.fill = PatternFill("solid", fgColor=fill)


def setup_print(ws, last_row: int, last_col: int, title_rows: str | None = None) -> None:
    """Печать: альбомная A4, вписать по ширине, повторять шапку."""
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4
    ws.print_area = f"A1:{get_column_letter(last_col)}{last_row}"
    if title_rows:
        ws.print_title_rows = title_rows
    ws.sheet_view.zoomScale = 85


def set_widths(ws, widths: dict[str, int]) -> None:
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


# ---------------------------------------------------------------------------
# Оформление книги: единый стиль, читаемые строки, печать
# ---------------------------------------------------------------------------

D_NAVY = "1F3864"
D_BLUE = "2E5496"
D_BAND = "E9EFF9"
D_ZEBRA = "F7FAFD"
D_INPUT = "FFF4CC"
D_REPORT = "EFEFEF"
D_GRID = "C9D3E3"
D_INK = "1F1F1F"
D_MUTED = "667085"
D_TOTAL = "FFE699"
D_GOOD = "E2EFDA"
D_WARN = "FFF2CC"
D_BAD = "F8CBAD"
D_SWITCH = "DDEBF7"

D_WIDTHS = {
    "vhod": {"A": 4.5, "B": 19, "C": 14, "D": 42, "E": 10, "F": 12.5, "G": 12.5,
             "H": 9.5, "I": 9, "J": 9, "K": 14, "L": 60, "M": 5.5, "N": 16, "O": 8, "P": 34},
    "analog": {"A": 4.5, "B": 40, "C": 13, "D": 14.5, "E": 14, "F": 14, "G": 14,
               "H": 26, "I": 11, "J": 12.5, "K": 7, "L": 6.5},
    "calc": {"A": 4.5, "B": 52, "C": 9, "D": 15, "E": 14, "F": 8.5, "G": 9.5,
             "H": 10, "I": 12.5, "J": 30, "K": 8, "L": 6.5, "M": 36},
    "recon": {"A": 4.5, "B": 52, "C": 9, "D": 15, "E": 14, "F": 8.5, "G": 9.5,
              "H": 10, "I": 12.5, "J": 30, "K": 8, "L": 6.5, "M": 36},
}

D_TITLES = {
    "vhod": "РАСЧЕТНЫЙ ФАЙЛ — ВХОД",
    "sale": "ПРОДАЖА — СРАВНИТЕЛЬНЫЙ ПОДХОД",
    "rent": "АРЕНДА — АРЕНДНЫЕ СТАВКИ",
    "calc": "РАСЧЕТ — ДОХОДНЫЙ ПОДХОД",
    "recon": "СОГЛАСОВАНИЕ — СТОИМОСТЬ ОБЪЕКТА",
}

D_NOTES = {
    "vhod": ("Желтая ячейка — значение, которое можно править.   Серая — число из отчета, только для сверки.   "
             "Зеленая, янтарная, красная — флаг сверки.   Каждое исходное число внесено один раз, рядом цитата и страница."),
    "analog": ("Все числа в колонках «Аналог 1–3» — формулы от исходных данных.   "
               "Блок «Сверка» внизу листа показывает, сходится ли расчет с отчетом."),
    "calc": ("Колонка D — формулы доходного подхода, E — число из отчета, I — флаг сверки.   "
             "Сравнительный подход — лист «Продажа», согласование — лист «Согласование»."),
    "recon": ("Колонка D — формулы согласования, E — число из отчета, I — флаг сверки.   "
              "Сравнительный подход — лист «Продажа», доходный — лист «Расчет»."),
}

_D_GRID_SIDE = Side(style="thin", color=D_GRID)
_D_BOX = Border(left=_D_GRID_SIDE, right=_D_GRID_SIDE, top=_D_GRID_SIDE, bottom=_D_GRID_SIDE)
_FONT_CACHE: dict[tuple, Any] = {}


def d_fill(color: str) -> PatternFill:
    return PatternFill("solid", fgColor=color)


def d_merge(ws, r1: int, c1: int, r2: int, c2: int) -> None:
    for m in list(ws.merged_cells.ranges):
        if not (m.max_row < r1 or m.min_row > r2 or m.max_col < c1 or m.min_col > c2):
            ws.unmerge_cells(str(m))
    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)


def _pil_font(pt: float, bold: bool):
    if ImageFont is None:
        return None
    key = (round(float(pt), 1), bool(bold))
    if key not in _FONT_CACHE:
        path = r"C:\Windows\Fonts\calibrib.ttf" if bold else r"C:\Windows\Fonts\calibri.ttf"
        try:
            _FONT_CACHE[key] = ImageFont.truetype(path, max(6, int(round(pt * 96 / 72))))
        except Exception:
            _FONT_CACHE[key] = None
    return _FONT_CACHE[key]


def _text_lines(text: Any, width_px: int, pt: float, bold: bool = False) -> int:
    """Сколько строк займет текст при переносе по словам в заданной ширине."""
    s = str(text)
    font = _pil_font(pt, bold)
    if font is None:
        per = max(8, int(width_px / (pt * 0.55)))
        return max(1, sum(max(1, -(-len(p) // per)) for p in s.split("\n")))
    out = 0
    for para in s.split("\n"):
        line = ""
        for word in para.split(" "):
            cand = word if not line else line + " " + word
            if font.getlength(cand) <= width_px:
                line = cand
                continue
            if line:
                out += 1
                line = ""
            w = word
            while font.getlength(w) > width_px and len(w) > 1:
                lo, hi = 1, len(w)
                while lo < hi:
                    mid = (lo + hi + 1) // 2
                    if font.getlength(w[:mid]) <= width_px:
                        lo = mid
                    else:
                        hi = mid - 1
                out += 1
                w = w[lo:]
            line = w
        out += 1
    return max(1, out)


def d_head(ws, kind: str, subject: str, last_col: int) -> None:
    """Шапка листа: название, объект, памятка по чтению."""
    for m in list(ws.merged_cells.ranges):
        if m.min_row <= 3:
            ws.unmerge_cells(str(m))
    d_merge(ws, 1, 1, 1, last_col)
    d_merge(ws, 2, 1, 2, last_col)
    d_merge(ws, 3, 1, 3, last_col)
    c = ws.cell(row=1, column=1, value=D_TITLES[kind])
    c.font = Font(name=FONT, size=15, bold=True, color="FFFFFF")
    c.fill = d_fill(D_NAVY)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c = ws.cell(row=2, column=1, value=subject)
    c.font = Font(name=FONT, size=8.5, italic=True, color="FFFFFF")
    c.fill = d_fill(D_BLUE)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
    c = ws.cell(row=3, column=1, value=D_NOTES.get(kind) or D_NOTES["analog"])
    c.font = Font(name=FONT, size=8, italic=True, color=D_MUTED)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)


def d_header_row(ws, row: int, last_col: int, color: str = D_NAVY) -> None:
    for c in range(1, last_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = d_fill(color)
        cell.font = Font(name=FONT, size=8.5, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(left=Side(style="thin", color="FFFFFF"),
                             right=Side(style="thin", color="FFFFFF"),
                             top=_D_GRID_SIDE, bottom=Side(style="medium", color="FFFFFF"))


def d_sections(ws, last_row: int, last_col: int) -> set[int]:
    rows = set()
    for m in ws.merged_cells.ranges:
        if m.min_col == 1 and m.max_col >= last_col and 4 <= m.min_row <= last_row:
            rows.add(m.min_row)
    for r in rows:
        for c in range(1, last_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = d_fill(D_BAND)
            cell.font = Font(name=FONT, size=9.5, bold=True, color=D_NAVY)
            cell.border = Border(top=_D_GRID_SIDE, bottom=Side(style="thin", color=D_BLUE))
            if c == 1:
                cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    return rows


def d_rows(ws, last_row: int, last_col: int, header_rows: set[int], sections: set[int]) -> int:
    """Зебра, рамки, базовые шрифты. Возвращает число строк данных."""
    n = 0
    for r in range(4, last_row + 1):
        if r in header_rows or r in sections:
            n = 0
            continue
        if all(ws.cell(row=r, column=c).value in (None, "") for c in range(1, last_col + 1)):
            continue
        n += 1
        for c in range(1, last_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = _D_BOX
            if n % 2 == 0:
                cell.fill = d_fill(D_ZEBRA)
            if c == 1:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.font = Font(name=FONT, size=8, color=D_MUTED)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
                cell.font = Font(name=FONT, size=9, color=D_INK)
    return n


D_FLAG_MARKS = {"совпадает": (D_GOOD, "1E6B34"), "учебное допущение": (D_WARN, "7F6000"),
                "расхождение": (D_BAD, "9C0006"), "не применимо": ("F2F2F2", "666666")}


def d_flag_column(ws, col: int, first_row: int, last_row: int) -> None:
    """Цвет флага сверки: зеленый, янтарный, красный, серый — по значению."""
    if last_row < first_row:
        return
    rng = f"{get_column_letter(col)}{first_row}:{get_column_letter(col)}{last_row}"
    for value, (bg, fg) in D_FLAG_MARKS.items():
        ws.conditional_formatting.add(rng, CellIsRule(
            operator="equal", formula=[f'"{value}"'], fill=d_fill(bg),
            font=Font(name=FONT, size=8.5, bold=True, color=fg)))


def _fit_layout(ws, widths: dict[str, int]):
    """Ширины, объединенные ячейки и их суммарная ширина — общая основа для d_fit и проверки."""
    last_col = len(widths)
    wl = {c: widths.get(get_column_letter(c), 8.43) for c in range(1, last_col + 1)}
    covered: set[tuple[int, int]] = set()
    merged_width: dict[tuple[int, int], float] = {}
    for m in ws.merged_cells.ranges:
        for rr in range(m.min_row, m.max_row + 1):
            for cc in range(m.min_col, m.max_col + 1):
                if (rr, cc) != (m.min_row, m.min_col):
                    covered.add((rr, cc))
        merged_width[(m.min_row, m.min_col)] = sum(wl.get(c, 8.43) for c in range(m.min_col, m.max_col + 1))
    return wl, covered, merged_width, last_col


def _row_need(ws, r: int, wl, covered, merged_width, last_col: int) -> float:
    """Высота, нужная строке по самому длинному тексту."""
    need = 17.0
    for c in range(1, last_col + 1):
        if (r, c) in covered:
            continue
        cell = ws.cell(row=r, column=c)
        value = cell.value
        if value in (None, "") or isinstance(value, (int, float)) or cell.data_type == "f":
            continue
        width = merged_width.get((r, c), wl.get(c, 8.43))
        pt = cell.font.sz or 9
        lines = _text_lines(value, max(24, int(round(width * 7)) + 5 - 9), pt, bool(cell.font.bold))
        need = max(need, lines * pt * 1.35 + 4)
    return min(need, 170)


def d_fit(ws, widths: dict[str, int], header_rows: set[int], last_row: int) -> None:
    """Высота строки — по числу строк самого длинного текста в ней."""
    wl, covered, merged_width, last_col = _fit_layout(ws, widths)
    for r in range(1, last_row + 1):
        if r == 1:
            ws.row_dimensions[r].height = 30
            continue
        if r == 2:
            ws.row_dimensions[r].height = 19
            continue
        if r == 3:
            ws.row_dimensions[r].height = 17
            continue
        if r in header_rows:
            ws.row_dimensions[r].height = 32
            continue
        ws.row_dimensions[r].height = round(_row_need(ws, r, wl, covered, merged_width, last_col), 1)


def d_print(ws, titles: str, tab_color: str) -> None:
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.print_title_rows = titles
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.45
    ws.page_margins.bottom = 0.45
    ws.oddFooter.left.text = "Расчетный файл по складу"
    ws.oddFooter.left.size = 8
    ws.oddFooter.center.text = "&A"
    ws.oddFooter.center.size = 8
    ws.oddFooter.right.text = "Стр. &P из &N"
    ws.oddFooter.right.size = 8
    ws.sheet_properties.tabColor = tab_color


def fmt_by_precision(precision: float | None) -> str:
    """Формат числа по его последнему значащему разряду."""
    if not precision:
        return "0.#####"
    p = float(precision)
    if p >= 1:
        return "#,##0"
    if p >= 0.1:
        return "#,##0.0"
    if p >= 0.01:
        return "#,##0.00"
    if p >= 0.001:
        return "0.000"
    if p >= 0.0001:
        return "0.0000"
    return "0.#####"


def fmt_by_label(label: str) -> str:
    """Формат чисел в блоке сверки по названию показателя."""
    text = str(label).lower()
    if "процентных" in text or "вес аналога" in text or "вариации" in text:
        return "0.00%"
    if "цена" in text or "стоимость" in text:
        return "#,##0"
    return "General"


def fmt_row_sale(label: str) -> str | None:
    """Формат чисел строки сравнительного/доходного листа."""
    text = str(label)
    if text.startswith("Общая площадь") or text.startswith("Площадь земельного участка"):
        return "#,##0.00"
    if text.startswith("Цена предложения"):
        return "#,##0"
    if text.startswith("Коэффициент"):
        return "0.0000"
    if text.startswith("Корректировка, %") or text.startswith("Сумма процентных"):
        return "0.00%"
    if text.startswith("1/(1+Si)") or text.startswith("Сумма 1/(1+Si)"):
        return "0.00000"
    if text.startswith("Весовой коэффициент") or text.startswith("Коэффициент вариации"):
        return "0.00%"
    if text.startswith("Средневзвешенное") or text.startswith("Вклад"):
        return "#,##0"
    if text.startswith("Корректировка, руб.") or text.startswith("Скорректированная цена"):
        return "#,##0"
    return None


def design_vhod(ws, registry: "InputRegistry") -> None:
    widths = D_WIDTHS["vhod"]
    last_col, last_row = 16, ws.max_row
    set_widths(ws, widths)
    d_head(ws, "vhod", registry.subject, last_col)
    d_header_row(ws, registry.header_row, last_col)
    sections = d_sections(ws, last_row, last_col)
    d_rows(ws, last_row, last_col, {registry.header_row}, sections)

    # параметры правки
    for r in range(5, 11):
        label = ws.cell(row=r, column=1)
        label.font = Font(name=FONT, size=9, bold=True, color=D_NAVY)
        label.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
        value = ws.cell(row=r, column=4)
        value.font = Font(name=FONT, size=11, bold=True, color=D_BLUE)
        value.alignment = Alignment(horizontal="center", vertical="center")
        quote = ws.cell(row=r, column=5)
        quote.font = Font(name=FONT, size=8, color=D_MUTED)
        quote.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        note = ws.cell(row=r, column=12)
        note.font = Font(name=FONT, size=8, color=D_MUTED)
        note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws["D5"].fill = d_fill(D_SWITCH)
    ws["D6"].fill = d_fill(D_INPUT)
    ws["D9"].fill = d_fill(D_INPUT)
    for coord in ("D7", "D8", "D10"):
        ws[coord].fill = d_fill(D_REPORT)
    for coord, fmt in (("D6", "#,##0"), ("D7", "#,##0.00"), ("D8", "#,##0.00"),
                       ("D9", "#,##0"), ("D10", "#,##0")):
        ws[coord].number_format = fmt

    # строки входов
    for r in range(13, last_row + 1):
        cell = ws.cell(row=r, column=6)
        if cell.value is None:
            continue
        fmt = fmt_by_precision(ws.cell(row=r, column=9).value)
        for c in (6, 7):
            ws.cell(row=r, column=c).number_format = fmt
        cell.fill = d_fill(D_INPUT)
        cell.font = Font(name=FONT, size=9.5, bold=True, color=D_NAVY)
        cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        report = ws.cell(row=r, column=7)
        report.fill = d_fill(D_REPORT)
        report.font = Font(name=FONT, size=9, color=D_MUTED)
        report.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        for c in (8, 9, 10):
            ws.cell(row=r, column=c).alignment = Alignment(horizontal="right", vertical="center", indent=1)
        ws.cell(row=r, column=11).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        quote = ws.cell(row=r, column=12)
        quote.font = Font(name=FONT, size=8, color="333333")
        quote.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
        ws.cell(row=r, column=13).alignment = Alignment(horizontal="center", vertical="center")
        table = ws.cell(row=r, column=14)
        table.font = Font(name=FONT, size=8.5, color=D_MUTED)
        table.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws.cell(row=r, column=15).alignment = Alignment(horizontal="center", vertical="center")
        note = ws.cell(row=r, column=16)
        note.font = Font(name=FONT, size=8, color=D_MUTED)
        note.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)

    d_flag_column(ws, 11, 13, last_row)
    d_fit(ws, widths, {registry.header_row}, last_row)
    d_print(ws, "1:3,12:12", D_NAVY)
    ws.freeze_panes = "C13"


def design_analog(ws, kind: str, subject: str, verif_header: int | None, band_row: int | None) -> None:
    widths = D_WIDTHS["analog"]
    last_col, last_row = 12, ws.max_row
    set_widths(ws, widths)
    d_head(ws, kind, subject, last_col)
    headers = {4}
    if verif_header:
        headers.add(verif_header)
    for r in headers:
        d_header_row(ws, r, last_col)
    sections = d_sections(ws, last_row, last_col)
    d_rows(ws, last_row, last_col, headers, sections)

    for r in range(5, last_row + 1):
        if r in headers or r in sections or (verif_header and r > verif_header):
            continue
        label = str(ws.cell(row=r, column=2).value or "")
        source_row = label.startswith("Источник информации")
        for c in (4, 5, 6, 7):
            cell = ws.cell(row=r, column=c)
            value = cell.value
            numeric = isinstance(value, (int, float)) or (isinstance(value, str) and value.startswith("="))
            if numeric:
                cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
                cell.font = Font(name=FONT, size=9, color=D_INK,
                                 bold=label.startswith("Скорректированная цена") or label.startswith("Цена предложения"))
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
                cell.font = Font(name=FONT, size=(7 if source_row else 9), color=D_INK)
        ref = ws.cell(row=r, column=8)
        ref.font = Font(name=FONT, size=8, italic=True, color=D_MUTED)
        ref.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        for c in (9, 10, 11, 12):
            cell = ws.cell(row=r, column=c)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if c in (10, 11):
                cell.font = Font(name=FONT, size=8, color=D_MUTED)
        fmt = fmt_row_sale(label)
        if fmt:
            for c in (5, 6, 7):
                ws.cell(row=r, column=c).number_format = fmt

    if verif_header:
        # блок сверки: подпись в объединенных A:B, значения C..J
        for c in range(1, last_col + 1):
            ws.cell(row=verif_header, column=c).fill = d_fill(D_BLUE)
            ws.cell(row=verif_header, column=c).font = Font(name=FONT, size=8.5, bold=True, color="FFFFFF")
        for r in range(verif_header + 1, last_row + 1):
            label = str(ws.cell(row=r, column=1).value or "")
            if not label:
                continue
            lead = ws.cell(row=r, column=1)
            lead.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
            lead.font = Font(name=FONT, size=9, color=D_INK)
            fmt = fmt_by_label(label)
            for c in (3, 4, 5):
                cell = ws.cell(row=r, column=c)
                cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
                cell.number_format = fmt
            for c in (6, 7):
                cell = ws.cell(row=r, column=c)
                cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
                cell.number_format = "General"
            for c in (8, 9, 10):
                ws.cell(row=r, column=c).alignment = Alignment(horizontal="center", vertical="center")
        if band_row:
            ws.row_breaks.append(Break(id=band_row - 1))

    d_flag_column(ws, 8, (verif_header + 1) if verif_header else last_row + 1, last_row)
    d_fit(ws, widths, headers, last_row)
    d_print(ws, "1:4", D_BLUE)
    ws.freeze_panes = "C5"


def design_calc(ws, subject: str) -> None:
    widths = D_WIDTHS["calc"]
    last_col, last_row = 13, ws.max_row
    set_widths(ws, widths)
    d_head(ws, "calc", subject, last_col)
    d_header_row(ws, 4, last_col)
    sections = d_sections(ws, last_row, last_col)
    d_rows(ws, last_row, last_col, {4}, sections)

    for r in range(5, last_row + 1):
        if r in sections:
            continue
        label = str(ws.cell(row=r, column=2).value or "")
        for c in range(1, last_col + 1):
            cell = ws.cell(row=r, column=c)
            value = cell.value
            if c == 4:
                cell.fill = d_fill("FFFFFF")
                if isinstance(value, str) and value.startswith("="):
                    cell.font = Font(name=FONT, size=10, bold=True, color=D_NAVY)
                    cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
                else:
                    cell.font = Font(name=FONT, size=9, italic=True, color=D_MUTED)
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif c == 5:
                cell.fill = d_fill(D_REPORT)
                cell.font = Font(name=FONT, size=9, color=D_MUTED)
                cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
            elif c in (6, 7, 8):
                cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
            elif c == 9:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c == 10:
                cell.font = Font(name=FONT, size=8, color=D_MUTED)
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
            elif c in (11, 12):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c == 13:
                cell.font = Font(name=FONT, size=8, color=D_MUTED)
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        if label.startswith("Аналог") and "вес" in label:
            for c in (4, 5):
                ws.cell(row=r, column=c).number_format = "0.00%"
        if label.startswith("Итоговая стоимость") or label.startswith("Средневзвешенная стоимость"):
            total = label.startswith("Итоговая")
            for c in range(1, last_col + 1):
                cell = ws.cell(row=r, column=c)
                cell.fill = d_fill(D_TOTAL)
                cell.font = Font(name=FONT, size=(11.5 if total else 9.5), bold=True, color="7F3F00")
                cell.border = Border(left=_D_GRID_SIDE, right=_D_GRID_SIDE,
                                     top=Side(style="medium", color=D_NAVY),
                                     bottom=Side(style="medium", color=D_NAVY))

    d_flag_column(ws, 9, 5, last_row)
    d_fit(ws, widths, {4}, last_row)
    d_print(ws, "1:4", "C00000")
    ws.freeze_panes = "C5"


def design_recon(ws, subject: str) -> None:
    widths = D_WIDTHS["recon"]
    last_col, last_row = 13, ws.max_row
    set_widths(ws, widths)
    d_head(ws, "recon", subject, last_col)
    d_header_row(ws, 4, last_col)
    sections = d_sections(ws, last_row, last_col)
    d_rows(ws, last_row, last_col, {4}, sections)

    for r in range(5, last_row + 1):
        if r in sections:
            continue
        label = str(ws.cell(row=r, column=2).value or "")
        for c in range(1, last_col + 1):
            cell = ws.cell(row=r, column=c)
            value = cell.value
            if c == 4:
                cell.fill = d_fill("FFFFFF")
                if isinstance(value, str) and value.startswith("="):
                    cell.font = Font(name=FONT, size=10, bold=True, color=D_NAVY)
                    cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
                else:
                    cell.font = Font(name=FONT, size=9, italic=True, color=D_MUTED)
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif c == 5:
                cell.fill = d_fill(D_REPORT)
                cell.font = Font(name=FONT, size=9, color=D_MUTED)
                cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
            elif c in (6, 7, 8):
                cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
            elif c == 9:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c == 10:
                cell.font = Font(name=FONT, size=8, color=D_MUTED)
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
            elif c in (11, 12):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c == 13:
                cell.font = Font(name=FONT, size=8, color=D_MUTED)
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        if label.startswith("Итоговая стоимость") or label.startswith("Средневзвешенная стоимость"):
            total = label.startswith("Итоговая")
            for c in range(1, last_col + 1):
                cell = ws.cell(row=r, column=c)
                cell.fill = d_fill(D_TOTAL)
                cell.font = Font(name=FONT, size=(11.5 if total else 9.5), bold=True, color="7F3F00")
                cell.border = Border(left=_D_GRID_SIDE, right=_D_GRID_SIDE,
                                     top=Side(style="medium", color=D_NAVY),
                                     bottom=Side(style="medium", color=D_NAVY))

    d_flag_column(ws, 9, 5, last_row)
    d_fit(ws, widths, {4}, last_row)
    d_print(ws, "1:4", "375623")
    ws.freeze_panes = "C5"


# ---------------------------------------------------------------------------
# Реестр входов
# ---------------------------------------------------------------------------

class InputRegistry:
    def __init__(self, model: dict):
        self.model = model
        self.rows: dict[str, int] = {}
        self.meta_rows: list[dict] = []
        self.ws = None
        meta = model.get("meta", {})
        parts = []
        if meta.get("object"):
            parts.append(str(meta["object"]))
        if meta.get("valuation_date"):
            parts.append(f"дата оценки {meta['valuation_date']}")
        if meta.get("report"):
            parts.append(f"источник: {meta['report']}")
        self.subject = "   ·   ".join(parts)

    def write(self, wb: Workbook) -> None:
        ws = wb.active
        ws.title = "Вход"
        self.ws = ws
        ws.sheet_view.showGridLines = False
        set_widths(ws, {"A": 5, "B": 18, "C": 20, "D": 46, "E": 12, "F": 15, "G": 15,
                        "H": 11, "I": 9, "J": 10, "K": 17, "L": 70, "M": 7, "N": 18, "O": 10, "P": 40})

        ws.merge_cells("A1:P1")
        c = ws["A1"]
        c.value = "ВХОД — исходные числа отчета об оценке"
        c.font = Font(name=FONT, bold=True, size=14, color=CLR_HEADER)
        c.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 26
        ws.merge_cells("A2:P2")
        c = ws["A2"]
        c.value = ("Каждое исходное число внесено один раз; столбец «Число из отчета» — только для сверки. "
                   "Желтые ячейки правятся, серые — нет.")
        c.font = Font(name=FONT, italic=True, size=9, color="404040")
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[2].height = 28

        # Параметры правки
        style_section(ws, 4, 1, 16, "Параметры правки и переключатели")
        controls = self.model.get("controls", {})
        step_ctl = controls.get("step", {})
        step_assumed = bool(step_ctl.get("assumption"))
        step_label = "Шаг округления итога, руб."
        if step_assumed:
            step_label += " (учебное допущение)"
        rows = [
            (5, "switch", "Переключатель ставки аренды", controls.get("switch", {}).get("value", "расчетная"),
             controls.get("switch", {}).get("quote", ""), controls.get("switch", {}).get("page", ""), "23",
             "расчетная — по листу «Аренда»; ручная — ячейка D6"),
            (6, "manual_rate", "Ручная ставка аренды, руб./кв.м/мес", controls.get("manual_rate", {}).get("value", 250),
             controls.get("manual_rate", {}).get("quote", ""), controls.get("manual_rate", {}).get("page", ""), "23",
             "правится вручную"),
            (7, "calc_rate", "Расчетная ставка по аналогам аренды, руб./кв.м/мес", None,
             "Расчет по листу «Аренда»", "", "23", "формула, не правится"),
            (8, "active_rate", "Действующая ставка аренды, руб./кв.м/мес", None,
             "Используется в доходном подходе", "", "23", "формула выбора"),
            (9, "step", step_label, step_ctl.get("value", 100000),
             ("Шаг в отчете не указан: учебное допущение" if step_assumed
              else step_ctl.get("quote", "")),
             ("" if step_assumed else step_ctl.get("page", "")), "28",
             ("итог округляется до этого шага; шаг в отчете не указан — учебное допущение"
              if step_assumed else "итог округляется до этого шага")),
            (10, "tol", "Допуск итога, руб.", None, "Половина принятого шага", "", "28",
             "формула, не правится"),
        ]
        for r, key, label, value, quote, page, clause, note in rows:
            ws.cell(row=r, column=1, value=label).font = Font(name=FONT, bold=True, size=10)
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
            ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
            ws.merge_cells(start_row=r, start_column=12, end_row=r, end_column=16)
            ws.cell(row=r, column=1).alignment = Alignment(vertical="center", wrap_text=True)
            ws.cell(row=r, column=4, value=value)
            ws.cell(row=r, column=5, value=quote).alignment = Alignment(vertical="center", wrap_text=True)
            ws.cell(row=r, column=10, value=page)
            ws.cell(row=r, column=11, value=clause)
            ws.cell(row=r, column=12, value=note).alignment = Alignment(vertical="center", wrap_text=True)
            style_row(ws, r, 1, 16, fill=None, wrap=True)
            ws.row_dimensions[r].height = 30

        # формулы переключателя
        ws["D7"] = "=Аренда!E_RESULT"
        ws["D8"] = '=IF(D5="расчетная",D7,D6)'
        ws["D10"] = "=D9/2"
        ws["D5"].fill = PatternFill("solid", fgColor="DDEBF7")
        ws["D6"].fill = PatternFill("solid", fgColor=CLR_INPUT)
        ws["D9"].fill = PatternFill("solid", fgColor=CLR_INPUT)
        ws["D7"].fill = PatternFill("solid", fgColor=CLR_REPORT)
        ws["D8"].fill = PatternFill("solid", fgColor=CLR_REPORT)
        ws["D10"].fill = PatternFill("solid", fgColor=CLR_REPORT)
        for coord in ("D5", "D6", "D9"):
            ws[coord].font = Font(name=FONT, bold=True, size=11)
            ws[coord].alignment = Alignment(horizontal="center", vertical="center")
        for coord in ("D7", "D8", "D10"):
            ws[coord].font = Font(name=FONT, size=11)
            ws[coord].alignment = Alignment(horizontal="center", vertical="center")
        ws["D9"].number_format = "#,##0"
        ws["D10"].number_format = "#,##0"
        ws["D7"].number_format = "#,##0.00"
        ws["D8"].number_format = "#,##0.00"

        dv = DataValidation(type="list", formula1='"расчетная,ручная"', allow_blank=False)
        dv.error = "Выберите «расчетная» или «ручная»"
        dv.errorTitle = "Ставка аренды"
        ws.add_data_validation(dv)
        dv.add(ws["D5"])

        # Шапка таблицы входов
        header_row = 12
        headers = ["№", "Код", "Блок", "Показатель", "Ед. изм.", "Значение (вход)",
                   "Число из отчета", "Разница", "Последний разряд", "Допуск", "Флаг",
                   "Цитата", "Стр.", "Таблица", "Пункт ФСО 7", "Примечание"]
        for i, h in enumerate(headers, start=1):
            ws.cell(row=header_row, column=i, value=h)
        style_header(ws, header_row, 1, len(headers))

        # Секции и строки
        r = header_row + 1
        n = 0
        current_section = None
        for item in self.model["inputs"]:
            sec = item.get("section", "")
            if sec != current_section:
                style_section(ws, r, 1, 16, sec)
                r += 1
                current_section = sec
            n += 1
            self.rows[item["id"]] = r
            assumed = bool(item.get("assumption"))
            note = item.get("note", "")
            if assumed and "учебное допущение" not in note.lower():
                note = ("Учебное допущение: " + note) if note else "Учебное допущение"
            ws.cell(row=r, column=1, value=n)
            ws.cell(row=r, column=2, value=item["id"])
            ws.cell(row=r, column=3, value=sec)
            ws.cell(row=r, column=4, value=item["label"])
            ws.cell(row=r, column=5, value=item.get("unit", ""))
            if item.get("formula"):
                ws.cell(row=r, column=6, value=item["formula"])
            else:
                ws.cell(row=r, column=6, value=item["value"])
            ws.cell(row=r, column=9, value=item.get("precision"))
            if assumed:
                # шага в отчете нет: столбец числа из отчета остается пустым,
                # разница и допуск не считаются, флаг помечает учебное допущение
                ws.cell(row=r, column=11, value="учебное допущение")
            else:
                ws.cell(row=r, column=7, value=item.get("report_value", item["value"]))
                ws.cell(row=r, column=8, value=f"=F{r}-G{r}")
                ws.cell(row=r, column=10, value=f"=I{r}/2")
                ws.cell(row=r, column=11,
                        value=f'=IF(ABS(H{r})<=J{r},"совпадает","расхождение")')
            ws.cell(row=r, column=12, value=item.get("quote", ""))
            ws.cell(row=r, column=13, value=item.get("page", ""))
            ws.cell(row=r, column=14, value=item.get("table", ""))
            ws.cell(row=r, column=15, value=item.get("clause", ""))
            ws.cell(row=r, column=16, value=note)
            style_row(ws, r, 1, 16, wrap=True)
            ws.cell(row=r, column=6).fill = PatternFill(
                "solid", fgColor=CLR_REPORT if item.get("registry_ref") else CLR_INPUT)
            ws.cell(row=r, column=6).font = Font(name=FONT, size=10, bold=True)
            ws.cell(row=r, column=7).fill = PatternFill("solid", fgColor=CLR_REPORT)
            ws.cell(row=r, column=8).number_format = "0.########"
            ws.cell(row=r, column=9).number_format = "0.########"
            ws.cell(row=r, column=10).number_format = "0.########"
            ws.cell(row=r, column=6).number_format = "0.########"
            ws.cell(row=r, column=7).number_format = "0.########"
            if assumed:
                ws.cell(row=r, column=11).font = Font(name=FONT, size=9, italic=True, color="7F6000")
            ws.row_dimensions[r].height = 34
            self.meta_rows.append({
                "row": r, "quote": item.get("quote", ""), "page": item.get("page", ""),
                "clause": item.get("clause", ""), "id": item["id"],
                "assumption": assumed,
            })
            r += 1
        last = r - 1
        ws.freeze_panes = f"A{header_row + 1}"
        ws.auto_filter.ref = f"A{header_row}:P{last}"
        ws.conditional_formatting.add(f"K{header_row + 1}:K{last}",
                                      CellIsRule(operator="equal", formula=['"расхождение"'],
                                                 fill=PatternFill("solid", fgColor=CLR_BAD)))
        self.last_row = last
        self.header_row = header_row


# ---------------------------------------------------------------------------
# Лист «Продажа» / «Аренда»
# ---------------------------------------------------------------------------

def _write_value(ws, row: int, col: int, value: Any, registry: InputRegistry) -> None:
    v = resolve(value, registry)
    if isinstance(v, str):
        if v.startswith("="):
            ws.cell(row=row, column=col, value=v)
        elif re.fullmatch(r"[-+]?\d+(?:[.,]\d+)?", v.strip()):
            ws.cell(row=row, column=col, value=float(v.strip().replace(",", ".")))
        elif re.fullmatch(r"'(?:[^']+)'!\$?[A-Z]{1,3}\$?\d+", v) or \
             re.fullmatch(r"[A-Za-zА-Яа-яЁё0-9_]+!\$?[A-Z]{1,3}\$?\d+", v):
            ws.cell(row=row, column=col, value="=" + v)
        else:
            ws.cell(row=row, column=col, value=v)
    else:
        ws.cell(row=row, column=col, value=v)


ANALOG_REF_KEYS = {
    "sale": ("source", "address", "area", "land", "price", "rate", "summary", "eon", "oks", "cv"),
    "rent": ("source", "address", "area", "rent", "rate", "summary", "cv"),
}
VERIF_PAGE_KEYS = {
    "sale": ("rates", "adjusted", "sum_percent", "weights", "average", "cv", "eon", "oks"),
    "rent": ("rates", "adjusted", "sum_percent", "weights", "average", "cv"),
}


def analog_refs(data: dict, kind: str) -> dict:
    """Таблицы и страницы отчета для строк листа аналогов берутся из модели, не из кода."""
    refs = data.get("refs")
    if not isinstance(refs, dict):
        raise SystemExit(f"model.json: у раздела {kind} нет объекта refs — "
                         "таблицы и страницы отчета задаются моделью, а не скриптом")
    for key in ANALOG_REF_KEYS[kind]:
        item = refs.get(key)
        if not isinstance(item, dict) or "table" not in item or "page" not in item:
            raise SystemExit(f"model.json: заполните {kind}.refs.{key} полями table и page")
    pages = refs.get("verif_pages")
    if not isinstance(pages, dict):
        raise SystemExit(f"model.json: заполните {kind}.refs.verif_pages — страницы блока сверки")
    for key in VERIF_PAGE_KEYS[kind]:
        if key not in pages:
            raise SystemExit(f"model.json: заполните {kind}.refs.verif_pages.{key}")
    if not data.get("object_address") or not data.get("object_source"):
        raise SystemExit(f"model.json: заполните {kind}.object_address и {kind}.object_source")
    return refs


def build_analog_sheet(wb: Workbook, model: dict, registry: InputRegistry,
                       kind: str) -> dict:
    """kind = sale | rent."""
    data = model[kind]
    title = "ПРОДАЖА — сравнительный подход" if kind == "sale" else "АРЕНДА — арендные ставки"
    ws = wb.create_sheet(data["sheet"])
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 5, "B": 48, "C": 10, "D": 17, "E": 14, "F": 14, "G": 14,
                    "H": 40, "I": 13, "J": 18, "K": 10, "L": 10})
    ws.merge_cells("A1:L1")
    c = ws["A1"]
    c.value = title
    c.font = Font(name=FONT, bold=True, size=14, color=CLR_HEADER)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 26
    ws.merge_cells("A2:L2")
    c = ws["A2"]
    c.value = ("Аналоги, все корректировки с таблицей и страницей справочника и таблицей и страницей отчета; "
               "скорректированные цены, веса и коэффициент вариации — формулами.")
    c.font = Font(name=FONT, italic=True, size=9, color="404040")
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 28

    header_row = 4
    headers = ["№", "Элемент сравнения", "Ед. изм.", "Оцениваемый объект",
               "Аналог 1", "Аналог 2", "Аналог 3",
               "Таблица справочника", "Стр. справочника", "Таблица отчета",
               "Стр. отчета", "Пункт ФСО 7"]
    for i, h in enumerate(headers, start=1):
        ws.cell(row=header_row, column=i, value=h)
    style_header(ws, header_row, 1, 12)

    r = header_row + 1
    num = 0

    def row(label: str, unit: str, values: list[Any], ref_table: str = "", ref_page: str = "",
            report_table: str = "", report_page: Any = "", clause: str = "22",
            fill: str | None = None, bold: bool = False) -> int:
        nonlocal r, num
        num += 1
        ws.cell(row=r, column=1, value=num)
        ws.cell(row=r, column=2, value=label)
        ws.cell(row=r, column=3, value=unit)
        for j, v in enumerate(values):
            _write_value(ws, r, 4 + j, v, registry)
        ws.cell(row=r, column=8, value=ref_table)
        ws.cell(row=r, column=9, value=ref_page)
        ws.cell(row=r, column=10, value=report_table)
        ws.cell(row=r, column=11, value=report_page)
        ws.cell(row=r, column=12, value=clause)
        style_row(ws, r, 1, 12, fill=fill, bold=bold, wrap=True)
        long_meta = len(str(ref_table)) > 32 or len(str(report_table)) > 18
        ws.row_dimensions[r].height = 48 if label in ("Источник информации", "Адрес объекта") else (36 if long_meta else 26)
        r += 1
        return r - 1

    # Исходные данные
    style_section(ws, r, 1, 12, "1. Объекты-аналоги: исходные данные")
    r += 1
    header_data_row = r
    refs = analog_refs(data, kind)
    pages = refs["verif_pages"]

    def report_ref(key: str) -> tuple[str, Any]:
        return refs[key]["table"], refs[key]["page"]

    obj_addr = str(data["object_address"])
    obj_src = str(data["object_source"])
    row("Источник информации", "", [obj_src] + [a["source"] for a in data["analogs"]],
        report_table=report_ref("source")[0], report_page=report_ref("source")[1],
        clause="22" if kind == "sale" else "23")
    row("Адрес объекта", "", [obj_addr] + [a["address"] for a in data["analogs"]],
        report_table=report_ref("address")[0], report_page=report_ref("address")[1],
        clause="22" if kind == "sale" else "23")
    area_row = row("Общая площадь, кв.м", "кв. м", ["", "", "", ""],
                   report_table=report_ref("area")[0], report_page=report_ref("area")[1],
                   clause="22" if kind == "sale" else "23")
    # заполнить площади и цены явно
    if kind == "sale":
        _write_value(ws, area_row, 4, "{{I_AREA}}", registry)
        for j, aid in enumerate(("I_S1_AREA", "I_S2_AREA", "I_S3_AREA"), start=5):
            _write_value(ws, area_row, j, "{{%s}}" % aid, registry)
        land_row = row("Площадь земельного участка, кв.м", "кв. м", ["", "", "", ""],
                       report_table=report_ref("land")[0], report_page=report_ref("land")[1],
                       clause="22")
        _write_value(ws, land_row, 4, "{{I_LAND}}", registry)
        for j, aid in enumerate(("I_S1_LAND", "I_S2_LAND", "I_S3_LAND"), start=5):
            _write_value(ws, land_row, j, "{{%s}}" % aid, registry)
        price_row = row("Цена предложения, руб.", "руб.", ["", "", "", ""],
                        report_table=report_ref("price")[0], report_page=report_ref("price")[1],
                        clause="22")
        for j, aid in enumerate(("I_S1_PRICE", "I_S2_PRICE", "I_S3_PRICE"), start=5):
            _write_value(ws, price_row, j, "{{%s}}" % aid, registry)
        rate_row = row("Цена предложения, руб./кв.м", "руб.", ["", "", "", ""],
                       report_table=report_ref("rate")[0], report_page=report_ref("rate")[1],
                       clause="22")
        for j, col in enumerate(("E", "F", "G"), start=5):
            ws.cell(row=rate_row, column=j, value=f"=ROUND({col}{price_row}/{col}{area_row},0)")
    else:
        _write_value(ws, area_row, 4, "{{I_AREA}}", registry)
        for j, aid in enumerate(("I_R1_AREA", "I_R2_AREA", "I_R3_AREA"), start=5):
            _write_value(ws, area_row, j, "{{%s}}" % aid, registry)
        rent_row = row("Арендная плата, руб./мес.", "руб./мес", ["", "", "", ""],
                       report_table=report_ref("rent")[0], report_page=report_ref("rent")[1],
                       clause="23")
        for j, aid in enumerate(("I_R1_RENT", "I_R2_RENT", "I_R3_RENT"), start=5):
            _write_value(ws, rent_row, j, "{{%s}}" % aid, registry)
        rate_row = row("Арендная ставка, руб./кв.м/мес", "руб./кв.м/мес", ["", "", "", ""],
                       report_table=report_ref("rate")[0], report_page=report_ref("rate")[1],
                       clause="23")
        for j, col in enumerate(("E", "F", "G"), start=5):
            ws.cell(row=rate_row, column=j, value=f"=ROUND({col}{rent_row}/{col}{area_row},0)")

    # Корректировки
    style_section(ws, r, 1, 12, "2. Корректировки")
    r += 1
    prev_row = rate_row
    pct_rows: list[int] = []
    excluded_rows: set[int] = set()
    coef_rows: list[int] = []

    for adj in data["adjustments"]:
        # В data/model.json для элемента сравнения задано четыре значения (объект и три аналога)
        # либо три (только аналоги, например торг). Значения пишутся с колонки D, поэтому
        # при трех значениях впереди остается пустая ячейка объекта.
        texts = list(adj.get("texts", []))
        if len(texts) < 4:
            texts = [""] * (4 - len(texts)) + texts
        row(adj["label"], "", texts, ref_table=adj.get("ref_table", ""),
            ref_page=adj.get("ref_page", ""), report_table=adj.get("report_table", ""),
            report_page=adj.get("report_page", ""), clause=adj.get("clause", "22"))
        kind_adj = adj.get("kind", "zero")
        coef_row = None
        if kind_adj == "ratio":
            coef_row = row(adj.get("coef_label", "Коэффициент корректировки"), "к-т",
                           ["", "", "", ""], ref_table=adj.get("ref_table", ""),
                           ref_page=adj.get("ref_page", ""), report_table=adj.get("report_table", ""),
                           report_page=adj.get("report_page", ""), clause=adj.get("clause", "22"))
            coef_rows.append(coef_row)
            _write_value(ws, coef_row, 4, formula_or_number(adj["object_coef"], registry), registry)
            for j, v in enumerate(adj["analog_coefs"], start=5):
                _write_value(ws, coef_row, j, formula_or_number(v, registry), registry)
            for j in range(4, 8):
                ws.cell(row=coef_row, column=j).number_format = "0.0000"
        pct_row = row("Корректировка, %", "%", ["", "", "", ""],
                      ref_table=adj.get("ref_table", ""), ref_page=adj.get("ref_page", ""),
                      report_table=adj.get("report_table", ""), report_page=adj.get("report_page", ""),
                      clause=adj.get("clause", "22"))
        pct_rows.append(pct_row)
        if adj.get("exclude"):
            excluded_rows.add(pct_row)
        if kind_adj == "ratio":
            shares = adj.get("shares") or ["1", "1", "1"]
            for j, col in enumerate(("E", "F", "G")):
                share = resolve(shares[j], registry)
                formula = f"=ROUND((D{coef_row}/{col}{coef_row}-1)*({share}),4)"
                ws.cell(row=pct_row, column=5 + j, value=formula)
        elif kind_adj == "direct":
            for j, f in enumerate(adj.get("percent_formulas", ["0", "0", "0"])):
                ws.cell(row=pct_row, column=5 + j, value=formula_or_number(f, registry))
        else:
            for j in range(5, 8):
                ws.cell(row=pct_row, column=j, value="=0")
        for j in range(5, 8):
            ws.cell(row=pct_row, column=j).number_format = "0.00%"
        rub_row = row("Корректировка, руб.", "руб.", ["", "", "", ""],
                      report_table=adj.get("report_table", ""), report_page=adj.get("report_page", ""),
                      clause=adj.get("clause", "22"))
        for j, col in enumerate(("E", "F", "G"), start=5):
            ws.cell(row=rub_row, column=j, value=f"=ROUND({col}{prev_row}*{col}{pct_row},0)")
            ws.cell(row=rub_row, column=j).number_format = "#,##0"
        adj_row = row("Скорректированная цена, руб./кв.м", "руб.", ["", "", "", ""],
                      report_table=adj.get("report_table", ""), report_page=adj.get("report_page", ""),
                      clause=adj.get("clause", "22"))
        for j, col in enumerate(("E", "F", "G"), start=5):
            ws.cell(row=adj_row, column=j, value=f"={col}{prev_row}+{col}{rub_row}")
            ws.cell(row=adj_row, column=j).number_format = "#,##0"
        prev_row = adj_row

    # Результаты
    style_section(ws, r, 1, 12, "3. Согласование скорректированных цен")
    r += 1
    included = [x for x in pct_rows if x not in excluded_rows]
    sum_row = row("Сумма процентных корректировок без учета торга (Si), %/100", "%", ["", "", "", ""],
                  report_table=report_ref("summary")[0],
                  report_page=report_ref("summary")[1], clause="22" if kind == "sale" else "23")
    for j, col in enumerate(("E", "F", "G"), start=5):
        parts = ",".join(f"ABS({col}{x})" for x in included)
        ws.cell(row=sum_row, column=j, value=f"=SUM({parts})")
        ws.cell(row=sum_row, column=j).number_format = "0.00%"
    inv_row = row("1/(1+Si)", "к-т", ["", "", "", ""],
                  report_table=report_ref("summary")[0],
                  report_page=report_ref("summary")[1], clause="22" if kind == "sale" else "23")
    inv_prec = int(data.get("inv_precision", 5))
    for j, col in enumerate(("E", "F", "G"), start=5):
        ws.cell(row=inv_row, column=j, value=f"=ROUND(1/(1+{col}{sum_row}),{inv_prec})")
        ws.cell(row=inv_row, column=j).number_format = "0." + "0" * inv_prec
    total_inv_row = row("Сумма 1/(1+Si)", "к-т", ["", "", "", ""],
                        report_table=report_ref("summary")[0],
                        report_page=report_ref("summary")[1], clause="22" if kind == "sale" else "23")
    ws.cell(row=total_inv_row, column=5, value=f"=SUM(E{inv_row}:G{inv_row})")
    ws.cell(row=total_inv_row, column=5).number_format = "0.000000"
    weights_row = row("Весовой коэффициент", "доля", ["", "", "", ""],
                      report_table=report_ref("summary")[0],
                      report_page=report_ref("summary")[1], clause="22" if kind == "sale" else "23")
    prec = int(data.get("weights_precision", 4))
    for j, col in enumerate(("E", "F", "G"), start=5):
        ws.cell(row=weights_row, column=j, value=f"=ROUND({col}{inv_row}/$E${total_inv_row},{prec})")
        ws.cell(row=weights_row, column=j).number_format = "0.00%"
    weights_sum_row = row("Сумма весов", "доля", ["", "", "", ""],
                          report_table="—", report_page="", clause="28")
    ws.cell(row=weights_sum_row, column=5, value=f"=SUM(E{weights_row}:G{weights_row})")
    ws.cell(row=weights_sum_row, column=5).number_format = "0.0000%"
    contrib_row = row("Вклад в стоимость, руб./кв.м", "руб.", ["", "", "", ""],
                      report_table=report_ref("summary")[0],
                      report_page=report_ref("summary")[1], clause="22" if kind == "sale" else "23")
    for j, col in enumerate(("E", "F", "G"), start=5):
        ws.cell(row=contrib_row, column=j, value=f"=ROUND({col}{prev_row}*{col}{weights_row},0)")
        ws.cell(row=contrib_row, column=j).number_format = "#,##0"
    avg_row = row("Средневзвешенное значение (цена 1 кв.м)", "руб.", ["", "", "", ""],
                  report_table=report_ref("summary")[0],
                  report_page=report_ref("summary")[1], clause="22" if kind == "sale" else "23")
    ws.cell(row=avg_row, column=5, value=f"=SUM(E{contrib_row}:G{contrib_row})")
    ws.cell(row=avg_row, column=5).number_format = "#,##0"
    result_row = avg_row
    if kind == "sale":
        eon_row = row("Рыночная стоимость ЕОН, руб.", "руб.", ["", "", "", ""],
                      report_table=report_ref("eon")[0], report_page=report_ref("eon")[1],
                      clause="22")
        ws.cell(row=eon_row, column=5, value=f"=ROUND(E{avg_row}*Вход!$F${registry.rows['I_AREA']},0)")
        ws.cell(row=eon_row, column=5).number_format = "#,##0"
        oks_row = row("Рыночная стоимость ОКС, руб.", "руб.", ["", "", "", ""],
                      report_table=report_ref("oks")[0], report_page=report_ref("oks")[1],
                      clause="22")
        ws.cell(row=oks_row, column=5, value=f"=ROUND(E{eon_row}*(1-Вход!$F${registry.rows['I_LAND_SHARE']}),0)")
        ws.cell(row=oks_row, column=5).number_format = "#,##0"
    cv_row = row("Коэффициент вариации", "%", ["", "", "", ""],
                 report_table=report_ref("cv")[0], report_page=report_ref("cv")[1],
                 clause="22" if kind == "sale" else "23")
    ws.cell(row=cv_row, column=5, value=f"=STDEV(E{prev_row}:G{prev_row})/AVERAGE(E{prev_row}:G{prev_row})")
    ws.cell(row=cv_row, column=5).number_format = "0.00%"

    # Блок сверки: подпись показателя в объединенных A:B, значения C..J
    r += 1
    band_row = r
    style_section(ws, r, 1, 12, "4. Сверка результатов листа с отчетом")
    r += 1
    verif_header = r
    d_merge(ws, r, 1, r, 2)
    ws.cell(row=r, column=1, value="Показатель")
    for i, h in enumerate(["Расчет", "Отчет", "Разница", "Последний разряд",
                           "Допуск", "Флаг", "Пункт ФСО 7", "Стр."], start=3):
        ws.cell(row=r, column=i, value=h)
    style_header(ws, r, 1, 10)
    r += 1
    verif_start = r

    rep = data.get("report", {})
    prec_map = {
        "price_sqm": 1, "adjusted": rep.get("precision_adjusted", 1),
        "sum_percent": rep.get("precision_percent", 0.0001),
        "weights": rep.get("precision_weight", 0.0001),
        "average": rep.get("precision_average", 1),
        "cv": rep.get("precision_cv", 0.0001),
    }
    if kind == "sale":
        prec_map["eon"] = rep.get("precision_eon", 1)
        prec_map["oks"] = rep.get("precision_oks", 1)

    def verif_row(label: str, calc: str, report_value: Any, precision: Any, page: Any) -> None:
        nonlocal r
        d_merge(ws, r, 1, r, 2)
        ws.cell(row=r, column=1, value=label)
        ws.cell(row=r, column=3, value=calc)
        ws.cell(row=r, column=4, value=report_value)
        ws.cell(row=r, column=5, value=f"=ROUND(C{r}-D{r},6)")
        ws.cell(row=r, column=6, value=precision)
        ws.cell(row=r, column=7, value=f"=ROUND(F{r}/2,6)")
        ws.cell(row=r, column=8, value=f'=IF(ABS(E{r})<=G{r},"совпадает","расхождение")')
        ws.cell(row=r, column=9, value="22" if kind == "sale" else "23")
        ws.cell(row=r, column=10, value=page)
        r += 1

    for j, a in enumerate(data["analogs"]):
        col = ("E", "F", "G")[j]
        rep_sqm = a.get("report_rate" if kind == "rent" else "report_price_sqm")
        verif_row(f"{a['name']}: цена 1 кв.м", f"={col}{rate_row}", rep_sqm,
                  a.get("precision_rate" if kind == "rent" else "precision_price_sqm", 1),
                  pages["rates"])
    for j, a in enumerate(data["analogs"]):
        col = ("E", "F", "G")[j]
        verif_row(f"{a['name']}: скорректированная цена", f"={col}{prev_row}", rep["adjusted"][j],
                  prec_map["adjusted"], pages["adjusted"])
    # суммы %, веса, среднее, CV, EON/OKS
    extra = [
        ("Сумма процентных корректировок, аналог 1", f"=E{sum_row}", rep["sum_percent"][0], "sum_percent", pages["sum_percent"]),
        ("Сумма процентных корректировок, аналог 2", f"=F{sum_row}", rep["sum_percent"][1], "sum_percent", pages["sum_percent"]),
        ("Сумма процентных корректировок, аналог 3", f"=G{sum_row}", rep["sum_percent"][2], "sum_percent", pages["sum_percent"]),
        ("Вес аналога 1", f"=E{weights_row}", rep["weights"][0], "weights", pages["weights"]),
        ("Вес аналога 2", f"=F{weights_row}", rep["weights"][1], "weights", pages["weights"]),
        ("Вес аналога 3", f"=G{weights_row}", rep["weights"][2], "weights", pages["weights"]),
        ("Средневзвешенная цена 1 кв.м", f"=E{avg_row}", rep["average"], "average", pages["average"]),
        ("Коэффициент вариации", f"=E{cv_row}", rep["cv"], "cv", pages["cv"]),
    ]
    if kind == "sale":
        extra += [
            ("Рыночная стоимость ЕОН", f"=E{eon_row}", rep["eon"], "eon", pages["eon"]),
            ("Рыночная стоимость ОКС", f"=E{oks_row}", rep["oks"], "oks", pages["oks"]),
        ]
    for label, formula, report_value, prec_key, page in extra:
        verif_row(label, formula, report_value, prec_map[prec_key], page)
    verif_end = r - 1
    ws.conditional_formatting.add(f"H{verif_start}:H{verif_end}",
                                  CellIsRule(operator="equal", formula=['"расхождение"'],
                                             fill=PatternFill("solid", fgColor=D_BAD)))
    ws.freeze_panes = "C5"

    # расчетные ячейки для check
    calc_ranges = []
    # строки исходных данных
    calc_ranges.append(f"D{area_row}:G{area_row}")
    if kind == "sale":
        calc_ranges.append(f"D{land_row}:G{land_row}")
        calc_ranges.append(f"E{price_row}:G{price_row}")
    else:
        calc_ranges.append(f"E{rent_row}:G{rent_row}")
    calc_ranges.append(f"E{rate_row}:G{rate_row}")
    for cr in coef_rows:
        calc_ranges.append(f"D{cr}:G{cr}")
    for pr in pct_rows:
        calc_ranges.append(f"E{pr}:G{pr}")
        calc_ranges.append(f"E{pr+1}:G{pr+1}")
        calc_ranges.append(f"E{pr+2}:G{pr+2}")
    calc_ranges += [f"E{sum_row}:G{sum_row}", f"E{inv_row}:G{inv_row}",
                    f"E{total_inv_row}:G{total_inv_row}", f"E{weights_row}:G{weights_row}",
                    f"E{weights_sum_row}:G{weights_sum_row}", f"E{contrib_row}:G{contrib_row}",
                    f"E{avg_row}:G{avg_row}", f"E{cv_row}:G{cv_row}"]
    if kind == "sale":
        calc_ranges += [f"E{eon_row}:G{eon_row}", f"E{oks_row}:G{oks_row}"]

    return {
        "sheet": data["sheet"],
        "rate_row": rate_row, "prev_row": prev_row,
        "weights_row": weights_row, "weight_sum_row": weights_sum_row,
        "avg_row": avg_row, "cv_row": cv_row,
        "eon_row": eon_row if kind == "sale" else None,
        "oks_row": oks_row if kind == "sale" else None,
        "verif_start": verif_start, "verif_end": verif_end,
        "verif_header": verif_header, "band_row": band_row,
        "calc_ranges": calc_ranges,
        "weight_cells": f"E{weights_row}:G{weights_row}",
        "flag_cells": f"H{verif_start}:H{verif_end}",
        "report_cells": f"D{verif_start}:D{verif_end}",
    }


# ---------------------------------------------------------------------------
# Лист «Расчет»
# ---------------------------------------------------------------------------

def build_calc_sheet(wb: Workbook, model: dict, registry: InputRegistry,
                     sale: dict, rent: dict) -> dict:
    ws = wb.create_sheet("Расчет")
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 5, "B": 62, "C": 12, "D": 18, "E": 18, "F": 14, "G": 11,
                    "H": 11, "I": 16, "J": 34, "K": 11, "L": 10, "M": 40})
    ws.merge_cells("A1:M1")
    c = ws["A1"]
    c.value = "РАСЧЕТ — модель стоимости, числа отчета только для сверки"
    c.font = Font(name=FONT, bold=True, size=14, color=CLR_HEADER)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 26
    ws.merge_cells("A2:M2")
    c = ws["A2"]
    c.value = ("В колонке «Расчет» только формулы; в колонке «Отчет» — напечатанное число; "
               "разница, допуск (половина последнего разряда) и флаг считаются формулами.")
    c.font = Font(name=FONT, italic=True, size=9, color="404040")
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 28

    header_row = 4
    headers = ["№", "Показатель", "Ед. изм.", "Расчет", "Отчет", "Разница",
               "Последний разряд", "Допуск", "Флаг", "Формула / пояснение",
               "Пункт ФСО 7", "Стр. отчета", "Примечание"]
    for i, h in enumerate(headers, start=1):
        ws.cell(row=header_row, column=i, value=h)
    style_header(ws, header_row, 1, 13)

    r = header_row + 1
    num = 0
    calc_cells: list[str] = []
    flag_cells: list[str] = []
    report_cells: list[str] = []

    def add(label: str, unit: str, formula: str, report_value: Any, precision: Any,
            clause: str, page: Any, explanation: str = "", note: str = "",
            text_value: bool = False) -> int:
        nonlocal r, num
        num += 1
        ws.cell(row=r, column=1, value=num)
        ws.cell(row=r, column=2, value=label)
        ws.cell(row=r, column=3, value=unit)
        ws.cell(row=r, column=4, value=formula)
        ws.cell(row=r, column=5, value=report_value)
        if report_value is not None and not isinstance(report_value, str) and precision is not None:
            ws.cell(row=r, column=6, value=f"=D{r}-E{r}")
            ws.cell(row=r, column=7, value=precision)
            ws.cell(row=r, column=8, value=f"=G{r}/2")
            ws.cell(row=r, column=9, value=f'=IF(ABS(F{r})<=H{r},"совпадает","расхождение")')
            calc_cells.append(f"D{r}")
            flag_cells.append(f"I{r}")
            report_cells.append(f"E{r}")
        else:
            ws.cell(row=r, column=6, value="—")
            ws.cell(row=r, column=7, value="—")
            ws.cell(row=r, column=8, value="—")
            ws.cell(row=r, column=9, value="не применимо")
            if isinstance(report_value, str):
                report_cells.append(f"E{r}")
        if isinstance(explanation, str) and explanation.startswith("="):
            explanation = " " + explanation
        ws.cell(row=r, column=10, value=explanation)
        ws.cell(row=r, column=11, value=clause)
        ws.cell(row=r, column=12, value=page)
        ws.cell(row=r, column=13, value=note)
        style_row(ws, r, 1, 13, wrap=True)
        ws.cell(row=r, column=4).fill = PatternFill("solid", fgColor=CLR_CHECK)
        ws.cell(row=r, column=4).font = Font(name=FONT, size=10, bold=True)
        ws.cell(row=r, column=5).fill = PatternFill("solid", fgColor=CLR_REPORT)
        if precision is not None and isinstance(precision, (int, float)):
            if unit in ("доля", "%"):
                n = max(2, int(round(-math.log10(float(precision))))) if precision < 1 else 2
                fmt = "0." + "0" * n + "%"
            elif precision >= 1:
                fmt = "#,##0"
            else:
                n = max(0, int(round(-math.log10(float(precision)))))
                fmt = "#,##0." + "0" * n
            ws.cell(row=r, column=4).number_format = fmt
            ws.cell(row=r, column=5).number_format = fmt
            ws.cell(row=r, column=6).number_format = fmt
        ws.row_dimensions[r].height = 30
        r += 1
        return r - 1

    def section(title: str) -> None:
        nonlocal r
        style_section(ws, r, 1, 13, title)
        r += 1

    # 1. Доходный подход
    section("1. Доходный подход (п. 23 ФСО 7): от расчетной стоимости единого объекта")
    inc = model["calc"]["income"]
    rep = inc["report"]
    pr = inc["precision"]
    area_row = add("Общая площадь объекта оценки", "кв. м", f"='Вход'!$F${registry.rows['I_AREA']}",
                   rep["area"], pr["area"], "23", 56, "Вход!F", "Площадь из отчета")
    land_row = add("Площадь земельного участка", "кв. м", f"='Вход'!$F${registry.rows['I_LAND']}",
                   rep["land"], pr["land"], "22", 53, "Вход!F", "Площадь ЗУ")
    coef_row = add("Коэффициент арендопригодной площади", "к-т", f"='Вход'!$F${registry.rows['I_RENTABLE_COEF']}",
                   rep["rentable_coef"], pr["rentable_coef"], "23", 62, "Вход!F")
    rentable_row = add("Арендопригодная площадь", "кв. м", f"=ROUND(D{area_row}*D{coef_row},1)",
                       rep["rentable_area"], pr["rentable_area"], "23", 62, "=ROUND(площадь*коэф.,1)")
    rate_row = add("Действующая ставка аренды", "руб./кв.м/мес", "='Вход'!$D$8",
                   rep["rate"], pr["rate"], "23", 77, "Вход!D8", "Расчетная или ручная по переключателю")
    annual_row = add("Арендная ставка в год", "руб./кв.м/год", f"=D{rate_row}*12",
                     rep["annual_rate"], pr["annual_rate"], "23", 77, "=ставка*12")
    pvd_row = add("Потенциальный валовый доход (ПВД)", "руб./год", f"=ROUND(D{rentable_row}*D{annual_row},0)",
                  rep["pvd"], pr["pvd"], "23", 77, "=арендопригодная площадь*годовая ставка")
    vac_row = add("Коэффициент недозагрузки", "доля", f"='Вход'!$F${registry.rows['I_VACANCY']}",
                  rep["vacancy"], pr["vacancy"], "23", 77, "Вход!F")
    load_row = add("Коэффициент загрузки", "доля", f"=1-D{vac_row}",
                   rep["load"], pr["load"], "23", 77, "=1-недозагрузка")
    vod_row = add("Валовый операционный доход (ВОД)", "руб./год", f"=ROUND(D{pvd_row}*D{load_row},0)",
                  rep["vod"], pr["vod"], "23", 78, "=ПВД*загрузка")
    opex_row = add("Доля операционных расходов", "доля", f"='Вход'!$F${registry.rows['I_OPEX']}",
                   rep["opex"], pr["opex"], "23", 78, "Вход!F")
    opex_amt_row = add("Операционные расходы", "руб./год", f"=ROUND(D{pvd_row}*D{opex_row},0)",
                       rep["opex_amount"], pr["opex_amount"], "23", 78, "=ПВД*доля расходов")
    noi_row = add("Чистый операционный доход (ЧОД)", "руб./год", f"=D{vod_row}-D{opex_amt_row}",
                  rep["noi"], pr["noi"], "23", 78, "=ВОД-расходы")
    cap_row = add("Ставка капитализации", "доля", f"='Вход'!$F${registry.rows['I_CAP_RATE']}",
                  rep["cap_rate"], pr["cap_rate"], "23", 78, "Вход!F")
    eon_inc_row = add("Рыночная стоимость ЕОН (доходный подход)", "руб.", f"=ROUND(D{noi_row}/D{cap_row},0)",
                      rep["eon"], pr["eon"], "23", 79, "=ЧОД/ставка капитализации", "Расчетная стоимость единого объекта")
    share_row = add("Доля земельного участка в стоимости ЕОН", "доля", f"='Вход'!$F${registry.rows['I_LAND_SHARE']}",
                    rep["land_share"], pr["land_share"], "23", 79, "Вход!F")
    oks_inc_row = add("Рыночная стоимость ОКС (доходный подход)", "руб.", f"=ROUND(D{eon_inc_row}*(1-D{share_row}),0)",
                      rep["oks"], pr["oks"], "23", 79, "=ЕОН*(1-доля ЗУ)", "Выделение ОКС из расчетной стоимости ЕОН")

    last_row = r - 1
    ws.conditional_formatting.add(f"I{header_row + 1}:I{last_row}",
                                  CellIsRule(operator="equal", formula=['"расхождение"'],
                                             fill=PatternFill("solid", fgColor=CLR_BAD)))
    ws.freeze_panes = "A5"

    return {
        "sheet": "Расчет", "last_row": last_row,
        "calc_cells": calc_cells, "flag_cells": flag_cells, "report_cells": report_cells,
        "income_oks_row": oks_inc_row,
    }


def build_recon_sheet(wb: Workbook, model: dict, registry: InputRegistry,
                      calc: dict, sale: dict) -> dict:
    """Лист «Согласование»: подходы, веса, вклады, итог и интервал."""
    ws = wb.create_sheet("Согласование")
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 5, "B": 62, "C": 12, "D": 18, "E": 18, "F": 14, "G": 11,
                    "H": 11, "I": 16, "J": 34, "K": 11, "L": 10, "M": 40})
    ws.merge_cells("A1:M1")
    c = ws["A1"]
    c.value = "СОГЛАСОВАНИЕ — стоимость объекта"
    c.font = Font(name=FONT, bold=True, size=14, color=CLR_HEADER)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 26
    ws.merge_cells("A2:M2")
    c = ws["A2"]
    c.value = ("Сравнительный и доходный подходы, веса и вклады, итоговая стоимость "
               "и интервал. Числа отчета — только для сверки.")
    c.font = Font(name=FONT, italic=True, size=9, color="404040")
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 28

    header_row = 4
    headers = ["№", "Показатель", "Ед. изм.", "Расчет", "Отчет", "Разница",
               "Последний разряд", "Допуск", "Флаг", "Формула / пояснение",
               "Пункт ФСО 7", "Стр. отчета", "Примечание"]
    for i, h in enumerate(headers, start=1):
        ws.cell(row=header_row, column=i, value=h)
    style_header(ws, header_row, 1, 13)

    r = header_row + 1
    num = 0
    calc_cells: list[str] = []
    flag_cells: list[str] = []
    report_cells: list[str] = []

    def add(label: str, unit: str, formula: str, report_value: Any, precision: Any,
            clause: str, page: Any, explanation: str = "", note: str = "") -> int:
        nonlocal r, num
        num += 1
        ws.cell(row=r, column=1, value=num)
        ws.cell(row=r, column=2, value=label)
        ws.cell(row=r, column=3, value=unit)
        ws.cell(row=r, column=4, value=formula)
        ws.cell(row=r, column=5, value=report_value)
        if report_value is not None and not isinstance(report_value, str) and precision is not None:
            ws.cell(row=r, column=6, value=f"=D{r}-E{r}")
            ws.cell(row=r, column=7, value=precision)
            ws.cell(row=r, column=8, value=f"=G{r}/2")
            ws.cell(row=r, column=9, value=f'=IF(ABS(F{r})<=H{r},"совпадает","расхождение")')
            calc_cells.append(f"D{r}")
            flag_cells.append(f"I{r}")
            report_cells.append(f"E{r}")
        else:
            ws.cell(row=r, column=6, value="—")
            ws.cell(row=r, column=7, value="—")
            ws.cell(row=r, column=8, value="—")
            ws.cell(row=r, column=9, value="не применимо")
            if isinstance(report_value, str):
                report_cells.append(f"E{r}")
        ws.cell(row=r, column=10, value=explanation)
        ws.cell(row=r, column=11, value=clause)
        ws.cell(row=r, column=12, value=page)
        ws.cell(row=r, column=13, value=note)
        style_row(ws, r, 1, 13, wrap=True)
        ws.cell(row=r, column=4).fill = PatternFill("solid", fgColor=CLR_CHECK)
        ws.cell(row=r, column=4).font = Font(name=FONT, size=10, bold=True)
        ws.cell(row=r, column=5).fill = PatternFill("solid", fgColor=CLR_REPORT)
        if precision is not None and isinstance(precision, (int, float)):
            if unit in ("доля", "%"):
                n = max(2, int(round(-math.log10(float(precision))))) if precision < 1 else 2
                fmt = "0." + "0" * n + "%"
            elif precision >= 1:
                fmt = "#,##0"
            else:
                n = max(0, int(round(-math.log10(float(precision)))))
                fmt = "#,##0." + "0" * n
            ws.cell(row=r, column=4).number_format = fmt
            ws.cell(row=r, column=5).number_format = fmt
            ws.cell(row=r, column=6).number_format = fmt
        ws.row_dimensions[r].height = 30
        r += 1
        return r - 1

    def section(title: str) -> None:
        nonlocal r
        style_section(ws, r, 1, 13, title)
        r += 1

    recon = model["calc"]["reconciliation"]
    rrep = recon["report"]
    rpr = recon["precision"]

    # 1. Результаты подходов
    section("1. Результаты подходов (сравнительный — «Продажа», доходный — «Расчет»)")
    comp_value_row = add("Стоимость по сравнительному подходу", "руб.",
                         f"='Продажа'!E{sale['oks_row']}", rrep["comp_value"],
                         rpr["comp_value"], "28", 85, f"=Продажа!E{sale['oks_row']}")
    comp_weight_row = add("Вес сравнительного подхода", "доля",
                          f"='Вход'!$F${registry.rows['I_WEIGHT_SALE_COMP']}",
                          rrep["comp_weight"], rpr["comp_weight"], "28", 85, "Вход!F")
    add("Вклад сравнительного подхода", "руб.",
        f"=ROUND(D{comp_value_row}*D{comp_weight_row},0)",
        rrep["comp_contrib"], rpr["comp_contrib"], "28", 85, "=стоимость*вес")
    inc_value_row = add("Стоимость по доходному подходу", "руб.",
                        f"='Расчет'!D{calc['income_oks_row']}", rrep["inc_value"],
                        rpr["inc_value"], "28", 85, f"=Расчет!D{calc['income_oks_row']}")
    inc_weight_row = add("Вес доходного подхода", "доля",
                         f"='Вход'!$F${registry.rows['I_WEIGHT_SALE_INC']}",
                         rrep["inc_weight"], rpr["inc_weight"], "28", 85, "Вход!F")
    add("Вклад доходного подхода", "руб.",
        f"=ROUND(D{inc_value_row}*D{inc_weight_row},0)",
        rrep["inc_contrib"], rpr["inc_contrib"], "28", 85, "=стоимость*вес")
    cost_value_row = add("Стоимость по затратному подходу", "руб.", "=0",
                         rrep["cost_value"], rpr["cost_value"], "28", 85,
                         "затратный подход не применялся")
    cost_weight_row = add("Вес затратного подхода", "доля",
                          f"='Вход'!$F${registry.rows['I_WEIGHT_COST']}",
                          rrep["cost_weight"], rpr["cost_weight"], "28", 85, "Вход!F")
    add("Вклад затратного подхода", "руб.",
        f"=ROUND(D{cost_value_row}*D{cost_weight_row},0)",
        rrep["cost_contrib"], rpr["cost_contrib"], "28", 85, "=стоимость*вес")

    # 2. Согласование
    section("2. Согласование результатов (п. 28 ФСО 7)")
    sum_weights_row = add("Сумма весов подходов", "доля",
                          f"=SUM(D{comp_weight_row},D{inc_weight_row},D{cost_weight_row})",
                          rrep["sum_weights"], rpr["sum_weights"], "28", 85, "=сумма весов")
    weighted_row = add("Средневзвешенная стоимость", "руб.",
                       f"=SUM(D{comp_value_row + 2},D{inc_value_row + 2},D{cost_value_row + 2})",
                       rrep["weighted"], rpr["weighted"], "28", 85, "=сумма вкладов")
    step_assumed = bool(model.get("controls", {}).get("step", {}).get("assumption"))
    step_row = add("Шаг округления", "руб.", f"='Вход'!$D$9",
                   None if step_assumed else rrep["step"],
                   None if step_assumed else rpr["step"], "28",
                   "" if step_assumed else 85, "Вход!D9",
                   ("Шаг из листа «Вход»; шаг в отчете не указан — учебное допущение"
                    if step_assumed else "Шаг из листа «Вход»"))
    final_row = add("Итоговая стоимость (округленно)", "руб.",
                    f"=ROUND(D{weighted_row}/D{step_row},0)*D{step_row}",
                    rrep["final"], rpr["final"], "28", 85,
                    "=ROUND(средневзвешенная/шаг,0)*шаг", "Итог формулы округления")

    # 3. Интервал
    section("3. Интервал стоимости (п. 30 ФСО 7)")
    interval = model["calc"]["interval"]
    if interval.get("required"):
        add("Нижняя граница интервала", "руб.", "=0", None, None, "30",
            interval.get("page", ""), "задается моделью", "Интервал задается в model.json")
        add("Верхняя граница интервала", "руб.", "=0", None, None, "30",
            interval.get("page", ""), "задается моделью", "Интервал задается в model.json")
    else:
        num += 1
        ws.cell(row=r, column=1, value=num)
        ws.cell(row=r, column=2, value="Интервал стоимости")
        ws.cell(row=r, column=3, value="—")
        ws.cell(row=r, column=4, value='="не приводится"')
        ws.cell(row=r, column=5, value="не приводится")
        ws.cell(row=r, column=6, value="—")
        ws.cell(row=r, column=7, value="—")
        ws.cell(row=r, column=8, value="—")
        ws.cell(row=r, column=9, value="не применимо")
        ws.cell(row=r, column=10, value=interval.get("reason", ""))
        ws.cell(row=r, column=11, value="30")
        ws.cell(row=r, column=12, value=interval.get("page", ""))
        ws.cell(row=r, column=13, value=interval.get("quote", ""))
        style_row(ws, r, 1, 13, wrap=True)
        ws.cell(row=r, column=4).fill = PatternFill("solid", fgColor=CLR_CHECK)
        ws.row_dimensions[r].height = 44
        r += 1

    last_row = r - 1
    ws.conditional_formatting.add(f"I{header_row + 1}:I{last_row}",
                                  CellIsRule(operator="equal", formula=['"расхождение"'],
                                             fill=PatternFill("solid", fgColor=CLR_BAD)))
    ws.freeze_panes = "A5"

    return {
        "sheet": "Согласование", "last_row": last_row,
        "calc_cells": calc_cells, "flag_cells": flag_cells, "report_cells": report_cells,
        "comp_oks_row": comp_value_row, "weighted_row": weighted_row,
        "final_row": final_row, "sum_weights_row": sum_weights_row,
    }


# ---------------------------------------------------------------------------
# Сборка книги
# ---------------------------------------------------------------------------

def collect_formula_map(wb) -> dict[str, str]:
    """Перечень формул книги по листам: что собрал навык, то и должно остаться."""
    result: dict[str, str] = {}
    for name in ("Вход", "Продажа", "Аренда", "Расчет", "Согласование"):
        ws = wb[name]
        cells = [cell.coordinate for row in ws.iter_rows() for cell in row
                 if isinstance(cell.value, str) and cell.value.startswith("=")]
        result[name] = compress_cells(cells)
    return result


def build_book(model: dict, out_path: Path, inputs_override: dict | None = None,
               force: bool = False) -> None:
    for kind in ("sale", "rent"):
        analogs = (model.get(kind) or {}).get("analogs") or []
        if len(analogs) != ANALOG_COUNT:
            raise SystemExit(
                f"model.json: {kind}.analogs — {len(analogs)}; лист аналогов собирается "
                f"на {ANALOG_COUNT} колонки (E–G). Другое число аналогов требует правки "
                "build_analog_sheet: колонки, расчетные диапазоны и блок сверки."
            )
    if out_path.exists() and not force:
        old_sheets = load_workbook(out_path, read_only=True).sheetnames
        extra = [name for name in old_sheets if name not in BOOK_SHEETS]
        if extra:
            raise SystemExit(
                "Сборка остановлена: в книге есть листы, которые навык не собирает — "
                + ", ".join(f"«{name}»" for name in extra)
                + ". Пересборка их потеряет. Если потеря допустима, повторите с --force, "
                  "затем соберите эти листы заново их навыком (сценарии — навыком scenarii)."
            )

    if inputs_override:
        by_id = {x["id"]: x for x in model["inputs"]}
        for key, rec in inputs_override.get("inputs", {}).items():
            if key in by_id:
                if rec.get("report_value") is not None:
                    by_id[key]["report_value"] = rec["report_value"]
                if rec.get("value") is not None:
                    by_id[key]["value"] = rec["value"]

    wb = Workbook()
    registry = InputRegistry(model)
    registry.write(wb)
    sale = build_analog_sheet(wb, model, registry, "sale")
    rent = build_analog_sheet(wb, model, registry, "rent")
    calc = build_calc_sheet(wb, model, registry, sale, rent)
    recon = build_recon_sheet(wb, model, registry, calc, sale)

    # подставить адрес расчетной ставки в лист «Вход»
    wb["Вход"]["D7"] = f"='Аренда'!E{rent['avg_row']}"

    # служебный лист с картой проверки
    meta = {
        "version": 1,
        "model": model.get("meta", {}),
        "calc_ranges": (
            [("Продажа", x) for x in sale["calc_ranges"]] +
            [("Аренда", x) for x in rent["calc_ranges"]] +
            [("Расчет", x) for x in calc["calc_cells"]] +
            [("Согласование", x) for x in recon["calc_cells"]]
        ),
        "report_ranges": (
            [("Вход", "G13:G%d" % registry.last_row),
             ("Расчет", "E5:E%d" % calc["last_row"]),
             ("Согласование", "E5:E%d" % recon["last_row"]),
             ("Продажа", sale["report_cells"]),
             ("Аренда", rent["report_cells"])]
        ),
        "weights": [
            ("Продажа", sale["weight_cells"]),
            ("Аренда", rent["weight_cells"]),
            ("Согласование", f"D{recon['sum_weights_row']}"),
        ],
        "flags": [
            ("Вход", "K13:K%d" % registry.last_row),
            ("Продажа", sale["flag_cells"]),
            ("Аренда", rent["flag_cells"]),
            ("Расчет", "I5:I%d" % calc["last_row"]),
            ("Согласование", "I5:I%d" % recon["last_row"]),
        ],
        "inputs": registry.meta_rows,
    }
    ws = wb.create_sheet("_meta")
    ws["A1"] = json.dumps(meta, ensure_ascii=False)
    ws["A2"] = "Служебный лист: карта расчета и проверки. Не править."
    ws.sheet_state = "veryHidden"

    # оформление: единый стиль, читаемые строки, печать
    design_vhod(wb["Вход"], registry)
    design_analog(wb["Продажа"], "sale", registry.subject, sale.get("verif_header"), sale.get("band_row"))
    design_analog(wb["Аренда"], "rent", registry.subject, rent.get("verif_header"), rent.get("band_row"))
    design_calc(wb["Расчет"], registry.subject)
    design_recon(wb["Согласование"], registry.subject)

    # карта формул: check ловит формулы, появившиеся в книге мимо сборки
    meta["formula_map"] = collect_formula_map(wb)
    wb["_meta"]["A1"] = json.dumps(meta, ensure_ascii=False)

    wb.calculation.fullCalcOnLoad = True
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"собрано: {out_path}")
    print(f"листы: {', '.join(wb.sheetnames)}")
    print(f"входов: {len(model['inputs'])}; корректировок продажи: {len(model['sale']['adjustments'])}; "
          f"корректировок аренды: {len(model['rent']['adjustments'])}")


# ---------------------------------------------------------------------------
# Пересчет LibreOffice
# ---------------------------------------------------------------------------

def find_soffice() -> str | None:
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in ("/Applications/LibreOffice.app/Contents/MacOS/soffice",
              "/usr/bin/libreoffice", "/usr/bin/soffice"):
        if Path(p).exists():
            return p
    return None


def write_lo_profile(profile: Path) -> None:
    user = profile / "user"
    user.mkdir(parents=True, exist_ok=True)
    xml = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
 <item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
 <item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
"""
    (user / "registrymodifications.xcu").write_text(xml, encoding="utf-8")


def recalc_workdir(path: Path) -> Path:
    """Каталог для профиля и выгрузки LibreOffice: RASCHET_LO_DIR, системный temp, иначе рядом с книгой."""
    override = os.environ.get("RASCHET_LO_DIR")
    if override:
        base = Path(override)
        base.mkdir(parents=True, exist_ok=True)
        return base
    try:
        return Path(tempfile.mkdtemp(prefix="raschet_lo_"))
    except OSError:
        base = path.parent / ".recalc_lo"
        shutil.rmtree(base, ignore_errors=True)
        base.mkdir(parents=True, exist_ok=True)
        return base


def recalc_book(path: Path, timeout: int = 240) -> None:
    soffice = find_soffice()
    if not soffice:
        raise SystemExit("LibreOffice не найден: нужен soffice в PATH или в /Applications.")
    path = path.resolve()
    if not path.exists():
        raise SystemExit(f"Файл не найден: {path}")
    work = recalc_workdir(path)
    try:
        profile = work / "profile"
        write_lo_profile(profile)
        outdir = work / "out"
        outdir.mkdir(exist_ok=True)
        cmd = [soffice, f"-env:UserInstallation={profile.resolve().as_uri()}", "--headless",
               "--convert-to", "xlsx:Calc Office Open XML", "--outdir", str(outdir), str(path)]
        proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                              errors="replace", timeout=timeout)
        if proc.returncode != 0:
            raise SystemExit(
                f"LibreOffice вернул {proc.returncode} (рабочий каталог {work}):\n"
                f"{proc.stdout}\n{proc.stderr}\n"
                "Если путь к профилю содержит не-латинские символы и LibreOffice падает, "
                "задайте каталог с латинским путем переменной среды RASCHET_LO_DIR."
            )
        produced = outdir / path.name
        if not produced.exists():
            candidates = list(outdir.glob("*.xlsx"))
            if not candidates:
                raise SystemExit(f"LibreOffice не создал файл:\n{proc.stdout}\n{proc.stderr}")
            produced = candidates[0]
        shutil.copy2(produced, path)
    finally:
        shutil.rmtree(work, ignore_errors=True)
    print(f"пересчитано: {path}")


# ---------------------------------------------------------------------------
# Извлечение и проверка входов
# ---------------------------------------------------------------------------

def extract_inputs(model: dict, report_path: Path, out_json: Path | None = None,
                   out_md: Path | None = None) -> int:
    text = report_path.read_text(encoding="utf-8")
    pages = split_pages(text)
    rows = []
    bad = 0
    for item in model["inputs"]:
        page = item.get("page")
        quote = item.get("quote", "")
        page_text = pages.get(int(page), "") if page not in (None, "") else ""
        pv = norm_variants(page_text)
        qv = norm_variants(quote)[0]
        found = any(qv in x for x in pv)
        num, token = extract_closest_number(quote, float(item["value"]))
        status = "ok"
        if item.get("assumption"):
            status = "учебное допущение (числа в отчете нет)"
        elif item.get("derived"):
            status = "производное значение"
            if not found:
                status = "цитата не найдена на странице"
                bad += 1
        elif not found:
            status = "цитата не найдена на странице"
            bad += 1
        elif num is None:
            status = "число в цитате не найдено"
            bad += 1
        else:
            prec = item.get("precision") or 0
            tol = max(float(prec) / 2.0, 1e-9)
            if abs(num - float(item["value"])) > tol:
                status = f"расхождение: в цитате {num}, в модели {item['value']}"
                bad += 1
        rows.append({
            "id": item["id"], "label": item.get("label", ""), "value": item.get("value"),
            "report_value": item.get("report_value") if item.get("derived") else (num if num is not None else item.get("report_value")),
            "quote": quote, "page": page, "status": status, "token": token,
        })
    if out_json:
        out_json.parent.mkdir(parents=True, exist_ok=True)
        out_json.write_text(json.dumps({"inputs": {x["id"]: x for x in rows}},
                                       ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"реестр входов: {out_json}")
    if out_md:
        out_md.parent.mkdir(parents=True, exist_ok=True)
        lines = ["# Реестр исходных чисел", "",
                 "| Код | Показатель | Значение | Стр. | Статус | Цитата |",
                 "| --- | --- | ---: | ---: | --- | --- |"]
        for x in rows:
            q = str(x["quote"]).replace("|", "\\|").replace("\n", " ")
            lines.append(f"| `{x['id']}` | {x['label']} | {x['value']} | {x['page']} | {x['status']} | {q} |")
        out_md.write_text("\n".join(lines) + "\n", encoding="utf-8")
        print(f"реестр входов: {out_md}")
    print(f"проверено входов: {len(rows)}; замечаний: {bad}")
    if bad:
        for x in rows:
            if x["status"] != "ok":
                print(f"  ! {x['id']}: {x['status']}")
    return 0 if bad == 0 else 1


# ---------------------------------------------------------------------------
# Проверка книги
# ---------------------------------------------------------------------------

REF_RE = re.compile(
    r"(?:(?P<sheet>'[^']+'|[A-Za-zА-Яа-яЁё0-9_ ]+)!)?"
    r"(?P<start>\$?[A-Z]{1,3}\$?\d+)"
    r"(?::(?P<end>\$?[A-Z]{1,3}\$?\d+))?"
)


def _coord_tuple(coord: str) -> tuple[int, int]:
    coord = coord.replace("$", "")
    m = re.fullmatch(r"([A-Z]{1,3})(\d+)", coord)
    if not m:
        raise ValueError(coord)
    col = 0
    for ch in m.group(1):
        col = col * 26 + (ord(ch) - ord("A") + 1)
    return int(m.group(2)), col


def _expand_range(start: str, end: str | None) -> Iterable[str]:
    r1, c1 = _coord_tuple(start)
    if not end:
        yield f"{get_column_letter(c1)}{r1}"
        return
    r2, c2 = _coord_tuple(end)
    if abs(r2 - r1) * abs(c2 - c1) > 2000:
        return
    for rr in range(min(r1, r2), max(r1, r2) + 1):
        for cc in range(min(c1, c2), max(c1, c2) + 1):
            yield f"{get_column_letter(cc)}{rr}"


def formula_refs(formula: str, current_sheet: str) -> Iterable[tuple[str, str]]:
    s = re.sub(r'"(?:[^"]|"")*"', '""', formula)
    for m in REF_RE.finditer(s):
        sheet = m.group("sheet")
        if sheet:
            sheet = sheet.strip("'")
        else:
            sheet = current_sheet
        for coord in _expand_range(m.group("start"), m.group("end")):
            yield sheet, coord


def _range_contains(rng: str, cell: str) -> bool:
    try:
        c1, r1, c2, r2 = range_boundaries(rng.replace("$", ""))
    except Exception:
        return False
    cr, cc = _coord_tuple(cell)
    return r1 <= cr <= r2 and c1 <= cc <= c2


def _iter_range(ws, rng: str):
    """Перебрать ячейки диапазона или одной ячейки."""
    clean = rng.replace("$", "")
    if ":" in clean:
        c1, r1, c2, r2 = range_boundaries(clean)
    else:
        r1, c1 = _coord_tuple(clean)
        r2, c2 = r1, c1
    for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
        for cell in row:
            yield cell


def compress_cells(cells: Iterable[str]) -> str:
    """Сжать перечень ячеек в диапазоны по столбцам: E5, E6, F5 -> «E5:E6,F5»."""
    by_col: dict[str, list[int]] = {}
    for coord in cells:
        m = re.fullmatch(r"([A-Z]{1,3})(\d+)", coord)
        if not m:
            continue
        by_col.setdefault(m.group(1), []).append(int(m.group(2)))
    parts: list[str] = []
    for col in sorted(by_col, key=lambda c: (len(c), c)):
        rows = sorted(set(by_col[col]))
        start = prev = rows[0]
        for row in rows[1:] + [None]:
            if row is not None and row == prev + 1:
                prev = row
                continue
            parts.append(f"{col}{start}" if start == prev else f"{col}{start}:{col}{prev}")
            if row is not None:
                start = prev = row
    return ",".join(parts)


def expand_cells(spec: str) -> set[str]:
    """Развернуть «E5:E6,F5» обратно в перечень ячеек."""
    out: set[str] = set()
    for part in (spec or "").split(","):
        part = part.strip()
        if not part:
            continue
        if ":" in part:
            start, end = part.split(":", 1)
            out.update(_expand_range(start, end))
        else:
            out.add(part)
    return out


def _natural_coord(coord: str):
    m = re.fullmatch(r"([A-Z]{1,3})(\d+)", coord or "")
    if not m:
        return (9, str(coord), 0)
    return (len(m.group(1)), m.group(1), int(m.group(2)))


def _probe_calc_value(wbf, wbv, meta: dict) -> Any:
    """Первая формула из карты расчета и ее вычисленное значение."""
    for sheet, rng in meta.get("calc_ranges", []):
        if sheet not in wbf.sheetnames:
            continue
        for cell in _iter_range(wbv[sheet], rng):
            formula = wbf[sheet][cell.coordinate].value
            if isinstance(formula, str) and formula.startswith("="):
                return cell.value
    return None


def check_book(path: Path, report_path: Path | None = None) -> int:
    path = path.resolve()
    if not path.exists():
        raise SystemExit(f"Файл не найден: {path}")
    wbf = load_workbook(path, data_only=False, read_only=False)
    wbv = load_workbook(path, data_only=True, read_only=False)
    if "_meta" not in wbf.sheetnames:
        raise SystemExit("В книге нет служебного листа _meta: книга собрана не навыком.")
    meta = json.loads(wbf["_meta"]["A1"].value)
    # без пересчета в LibreOffice в книге нет вычисленных значений
    if _probe_calc_value(wbf, wbv, meta) is None:
        print("Книга не пересчитана: выполните команду recalc, затем повторите check.")
        return 2
    issues: list[str] = []

    # 0. Режим переключателя ставки аренды
    print("== Режим ставки аренды ==")
    mode = wbv["Вход"]["D5"].value
    if mode != "расчетная":
        msg = (f"Вход!D5 = {mode!r}: книга в ручном режиме, доходный подход не связан "
               "с листом «Аренда». Верните «расчетная» и пересчитайте книгу.")
        print(" ! " + msg)
        issues.append(msg)
    else:
        print("Вход!D5 = «расчетная»  (OK)")

    # 1. Веса
    print("== Сумма весов ==")
    for sheet, rng in meta.get("weights", []):
        vals = []
        for cell in _iter_range(wbv[sheet], rng):
            if isinstance(cell.value, (int, float)):
                vals.append(float(cell.value))
        s = sum(vals)
        print(f"{sheet}!{rng}: {s:.10g}  ({'OK' if abs(s - 1) <= 1e-8 else 'НЕ РАВНА 1'})")
        if abs(s - 1) > 1e-8:
            issues.append(f"Сумма весов {sheet}!{rng} = {s:.10g}, не 1")

    # 2-4. Расчетные ячейки
    empty_refs: list[str] = []
    non_formula: list[str] = []
    report_refs: list[str] = []
    seen_empty = set()
    seen_report = set()

    def is_report_cell(sheet: str, cell: str) -> bool:
        for rs, rr in meta.get("report_ranges", []):
            if rs == sheet and _range_contains(rr, cell):
                return True
        return False

    for sheet, rng in meta.get("calc_ranges", []):
        try:
            parts = rng.replace("$", "").split(":")
            cells = list(_expand_range(parts[0], parts[1] if len(parts) > 1 else None))
        except Exception:
            continue
        for cell in cells:
            fcell = wbf[sheet][cell]
            f = fcell.value
            if f is None:
                continue
            if not (isinstance(f, str) and f.startswith("=")):
                non_formula.append(f"{sheet}!{cell} = {f!r}")
                continue
            for ref_sheet, ref_cell in formula_refs(f, sheet):
                if ref_sheet not in wbf.sheetnames:
                    continue
                v = wbv[ref_sheet][ref_cell].value
                key = (sheet, cell, ref_sheet, ref_cell)
                if v is None or v == "":
                    if key not in seen_empty:
                        seen_empty.add(key)
                        empty_refs.append(f"{sheet}!{cell} -> {ref_sheet}!{ref_cell}")
                if is_report_cell(ref_sheet, ref_cell):
                    if key not in seen_report:
                        seen_report.add(key)
                        report_refs.append(f"{sheet}!{cell} -> {ref_sheet}!{ref_cell}")

    print("\n== Ссылки на пустые ячейки ==")
    if empty_refs:
        for x in empty_refs:
            print(" ! " + x)
        issues.extend(empty_refs)
    else:
        print("не найдено")

    print("\n== Числа вместо формул в расчетных ячейках ==")
    if non_formula:
        for x in non_formula:
            print(" ! " + x)
        issues.extend(non_formula)
    else:
        print("не найдено")

    print("\n== Ссылки расчетных ячеек на числа отчета ==")
    if report_refs:
        for x in report_refs:
            print(" ! " + x)
        issues.extend(report_refs)
    else:
        print("не найдено")

    # 5. Флаги расхождений
    print("\n== Флаги расхождений ==")
    bad_flags = []
    for sheet, rng in meta.get("flags", []):
        for cell in _iter_range(wbv[sheet], rng):
            if cell.value == "расхождение":
                r = cell.row
                ctx = []
                for c in range(1, 14):
                    v = wbv[sheet].cell(row=r, column=c).value
                    if v not in (None, ""):
                        ctx.append(f"{get_column_letter(c)}={v}")
                bad_flags.append(f"{sheet}!{cell.coordinate}: " + "; ".join(ctx))
    if bad_flags:
        for x in bad_flags:
            print(" ! " + x)
        issues.extend(bad_flags)
    else:
        print("не найдено")

    # 6. Учебные допущения
    print("\n== Учебные допущения ==")
    assumed_bad = []
    assumed_ok = []
    ws_in = wbv["Вход"]
    for item in meta.get("inputs", []):
        if not item.get("assumption"):
            continue
        row = item["row"]
        g = ws_in.cell(row=row, column=7).value
        flag = ws_in.cell(row=row, column=11).value
        note = str(ws_in.cell(row=row, column=16).value or "")
        label = ws_in.cell(row=row, column=4).value
        if g not in (None, ""):
            assumed_bad.append(f"Вход!G{row}: у допущения заполнен столбец числа из отчета ({g!r})")
        if flag != "учебное допущение":
            assumed_bad.append(f"Вход!K{row}: флаг {flag!r} вместо «учебное допущение»")
        if "учебное допущение" not in note.lower():
            assumed_bad.append(f"Вход!P{row}: в примечании нет пометки «учебное допущение»")
        assumed_ok.append(f"Вход!{row}: {label} — столбец отчета пуст, пометка стоит")
    if assumed_ok:
        for x in assumed_ok:
            print(" * " + x)
    if assumed_bad:
        for x in assumed_bad:
            print(" ! " + x)
        issues.extend(assumed_bad)
    elif not assumed_ok:
        print("не найдено")

    # 6а. Дубли входов
    print("\n== Дубли входов ==")
    dup_bad: list[str] = []
    ids = [str(item.get("id")) for item in meta.get("inputs", [])]
    for rid in sorted({x for x in ids if ids.count(x) > 1}):
        dup_bad.append(f"код входа {rid} встречается в модели несколько раз")
    seen_inputs: dict[tuple, int] = {}
    for item in meta.get("inputs", []):
        row = int(item["row"])
        value = ws_in.cell(row=row, column=6).value
        if not isinstance(value, (int, float)):
            continue
        quote = str(ws_in.cell(row=row, column=12).value or "")
        page = str(ws_in.cell(row=row, column=13).value or "")
        key = (float(value), norm_variants(quote)[0], page)
        if key in seen_inputs:
            dup_bad.append(f"Вход!{row} и Вход!{seen_inputs[key]}: одно и то же число "
                           f"{value:g} из той же цитаты (стр. {page}) — второе место "
                           "должно быть ссылкой на первое")
        else:
            seen_inputs[key] = row
    if dup_bad:
        for x in dup_bad:
            print(" ! " + x)
        issues.extend(dup_bad)
    else:
        print("не найдено")

    # 7. Формулы вне карты сборки
    print("\n== Формулы вне карты сборки ==")
    fmap = meta.get("formula_map")
    foreign: list[str] = []
    if not fmap:
        print("карты формул в книге нет — книга собрана прежней версией навыка; "
              "карта появится при следующей сборке")
    else:
        for sheet in BOOK_SHEETS[:5]:
            known = expand_cells(fmap.get(sheet, ""))
            actual = {cell.coordinate for row in wbf[sheet].iter_rows() for cell in row
                      if isinstance(cell.value, str) and cell.value.startswith("=")}
            added = sorted(actual - known, key=_natural_coord)
            lost = sorted(known - actual, key=_natural_coord)
            for coord in added[:20]:
                foreign.append(f"{sheet}!{coord}: формула появилась в книге мимо сборки")
            if len(added) > 20:
                foreign.append(f"{sheet}: еще {len(added) - 20} формул вне карты сборки")
            for coord in lost[:20]:
                foreign.append(f"{sheet}!{coord}: формула сборки заменена значением или удалена")
            if len(lost) > 20:
                foreign.append(f"{sheet}: еще {len(lost) - 20} формул сборки потеряно")
    if foreign:
        for x in foreign:
            print(" ! " + x)
        issues.extend(foreign)
    elif fmap:
        print("не найдено")

    # 8. Цитаты и пункты
    print("\n== Цитаты и страницы ==")
    quote_bad = []
    if report_path and report_path.exists():
        pages = split_pages(report_path.read_text(encoding="utf-8"))
        ws_in = wbv["Вход"]
        for item in meta.get("inputs", []):
            row = item["row"]
            page = ws_in.cell(row=row, column=13).value or item.get("page")
            quote = ws_in.cell(row=row, column=12).value or item.get("quote", "")
            clause = str(ws_in.cell(row=row, column=15).value or item.get("clause", ""))
            pv = norm_variants(pages.get(int(page), "")) if page not in (None, "") else [""]
            qv = norm_variants(quote)[0]
            if not any(qv in x for x in pv):
                quote_bad.append(f"Вход!{row}: цитата не найдена на стр. {page} ({item.get('id')})")
            nums = [int(x) for x in re.findall(r"\d+", clause)]
            if not nums or any(n not in (22, 23, 24, 28, 30) for n in nums):
                quote_bad.append(f"Вход!{row}: пункт ФСО 7 «{clause}» вне 22/23/24/28/30")
        # пункты ФСО 7 в расчетных листах, включая согласование (28, 30)
        for sheet, col, first in (("Расчет", 11, 6), ("Согласование", 11, 6),
                                  ("Продажа", 12, 5), ("Аренда", 12, 5)):
            ws = wbv[sheet]
            for r in range(first, ws.max_row + 1):
                clause = str(ws.cell(row=r, column=col).value or "").strip()
                if not clause:
                    continue
                nums = [int(x) for x in re.findall(r"\d+", clause)]
                if not nums or any(n not in (22, 23, 24, 28, 30) for n in nums):
                    quote_bad.append(f"{sheet}!{get_column_letter(col)}{r}: пункт ФСО 7 «{clause}» вне 22/23/24/28/30")
    else:
        print("текст отчета не найден, проверка цитат пропущена")
    if quote_bad:
        for x in quote_bad:
            print(" ! " + x)
        issues.extend(quote_bad)
    else:
        print("не найдено")

    # 9. Высота строк
    print("\n== Высота строк ==")
    clipped: list[str] = []
    for sheet, key in (("Вход", "vhod"), ("Продажа", "analog"), ("Аренда", "analog"),
                       ("Расчет", "calc"), ("Согласование", "recon")):
        ws = wbf[sheet]
        wl, covered, merged_width, last_col = _fit_layout(ws, D_WIDTHS[key])
        for r in range(4, ws.max_row + 1):
            stored = ws.row_dimensions[r].height
            if stored is None:
                continue
            need = _row_need(ws, r, wl, covered, merged_width, last_col)
            if need > 17.05 and need > stored + 0.75:
                clipped.append(f"{sheet}!{r}: нужно {need:.0f}, стоит {stored:.0f} — текст обрезан")
    if clipped:
        for x in clipped[:30]:
            print(" ! " + x)
        if len(clipped) > 30:
            print(f" ! ... еще {len(clipped) - 30}")
        issues.extend(clipped)
    else:
        print("не найдено")

    print("\n== Итог ==")
    if issues:
        print(f"ЕСТЬ ЗАМЕЧАНИЯ: {len(issues)}")
        return 1
    print("ПРОВЕРКА ПРОЙДЕНА")
    return 0


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Расчетный файл по отчету об оценке")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("extract", help="собрать реестр входов и проверить цитаты/страницы")
    p.add_argument("--model", type=Path, default=DEFAULT_MODEL)
    p.add_argument("--report", type=Path, default=DEFAULT_REPORT)
    p.add_argument("--out", type=Path, default=Path("Склад/Результаты/raschet_inputs.json"))
    p.add_argument("--md", type=Path, default=None)

    p = sub.add_parser("build", help="записать книгу формулами")
    p.add_argument("--model", type=Path, default=DEFAULT_MODEL)
    p.add_argument("--out", type=Path, default=DEFAULT_OUT)
    p.add_argument("--inputs", type=Path, default=None,
                   help="JSON от команды extract для подстановки значений")
    p.add_argument("--force", action="store_true",
                   help="пересобрать книгу, даже если в ней есть листы других навыков (они будут потеряны)")

    p = sub.add_parser("recalc", help="пересчитать книгу в LibreOffice")
    p.add_argument("--file", type=Path, default=DEFAULT_OUT)
    p.add_argument("--timeout", type=int, default=240)

    p = sub.add_parser("check", help="проверить веса, ссылки, формулы и флаги")
    p.add_argument("--file", type=Path, default=DEFAULT_OUT)
    p.add_argument("--report", type=Path, default=DEFAULT_REPORT)

    args = ap.parse_args(argv)

    if args.cmd == "extract":
        model = json.loads(args.model.read_text(encoding="utf-8"))
        return extract_inputs(model, args.report, args.out, args.md)
    if args.cmd == "build":
        model = json.loads(args.model.read_text(encoding="utf-8"))
        override = None
        if args.inputs:
            override = json.loads(args.inputs.read_text(encoding="utf-8"))
        build_book(model, args.out, override, force=args.force)
        return 0
    if args.cmd == "recalc":
        recalc_book(args.file, args.timeout)
        return 0
    if args.cmd == "check":
        return check_book(args.file, args.report)
    return 2


if __name__ == "__main__":
    sys.exit(main())
