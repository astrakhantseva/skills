#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Сценарный расчет по готовому расчетному файлу об оценке.

Лист «Сценарии» добавляется в расчетный файл; исходные листы не меняются.
Сценарий выбирается одной ячейкой (1 — неблагоприятный, 2 — базовый,
3 — благоприятный), значения активного сценария берутся формулой ВЫБОР.

Команды:

    backup  — копия расчетного файла с датой в имени;
    build   — записать лист «Сценарии» формулами;
    recalc  — пересчитать книгу только через штатную команду навыка;
    check   — проверить лист, сверку якорей и неизменность расчета.

Прямой вызов программы пересчета запрещен: путь к ней передается команде
recalc аргументом --soffice или переменной среды SCENARII_SOFFICE.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from datetime import date
from pathlib import Path
from typing import Any, Iterable

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

SKILL_DIR = Path(__file__).resolve().parent.parent
DEFAULT_DATA = SKILL_DIR / "data" / "scenarii.json"

CODE_RE = re.compile(r"[A-Z][A-Z0-9_]{1,40}$")

FMT_MONEY = "#,##0"
FMT_COEF = "0.00"
FMT_CAP = "0.000"
FMT_WEIGHT = "0.000"
FMT_INT = "0"

HEAD_FILL = PatternFill("solid", fgColor="F2F2F2")
SECTION_FILL = PatternFill("solid", fgColor="DDEBF7")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# --- Строки листа «Сценарии» (порядок и адреса заданы здесь) ---------------
R_TITLE = 1
R_SUBTITLE = 2
R_SWITCH = 4
R_TOL_OKS = 5
R_TOL_TOTAL = 6
R_BOUNDS_TITLE = 8
R_BOUNDS_HEAD = 9
R_B_LOAD = 10
R_B_OPEX = 11
R_B_RENT = 12
R_BOUNDS_NOTE1 = 13
R_BOUNDS_NOTE2 = 14
R_SHIFT_TITLE = 16
R_SHIFT_HEAD = 17
R_CAP_BASE = 18
R_CAP_SHIFT = 19
R_CAP_DOWN = 20
R_CAP_UP = 21
R_CAP_HALF = 22
R_SHIFT_NOTE = 23
R_SCEN_TITLE = 25
R_SCEN_HEAD = 26
R_SC_LOAD = 27
R_SC_OPEX = 28
R_SC_RENT = 29
R_SC_CAP = 30
R_SC_SHARE = 31
R_SC_WCOMP = 32
R_SC_WINC = 33
R_SC_WCOST = 34
R_SC_STEP = 35
R_SCEN_NOTE = 36
R_ACT_TITLE = 38
R_ACT_HEAD = 39
R_ACT_SW = 40
R_ACT_LOAD = 41
R_ACT_OPEX = 42
R_ACT_RENT = 43
R_ACT_CAP = 44
R_ACT_SHARE = 45
R_ACT_WCOMP = 46
R_ACT_WINC = 47
R_ACT_WCOST = 48
R_ACT_STEP = 49
R_INC_TITLE = 51
R_INC_HEAD = 52
R_INC_AREA = 53
R_INC_COEF = 54
R_INC_RENTABLE = 55
R_INC_RATE = 56
R_INC_ANNUAL = 57
R_INC_PVD = 58
R_INC_LOAD = 59
R_INC_VOD = 60
R_INC_OPEX_RATE = 61
R_INC_OPEX = 62
R_INC_CHOD = 63
R_INC_CAP = 64
R_INC_EON = 65
R_INC_SHARE = 66
R_INC_OKS = 67
R_REC_TITLE = 69
R_REC_HEAD = 70
R_REC_COMP = 71
R_REC_INC = 72
R_REC_COST = 73
R_REC_WSUM = 74
R_REC_WEIGHTED = 75
R_REC_STEP = 76
R_REC_TOTAL = 77
R_REC_NOTE = 78
R_ANC_TITLE = 85
R_ANC_HEAD = 86
R_ANC_INCOME = 87
R_ANC_COMP = 88
R_ANC_TOTAL = 89
R_ANC_NOTE = 90
R_TOT_TITLE = 92
R_TOT_HEAD = 93
R_TOT_COMP = 94
R_TOT_LOAD = 95
R_TOT_OPEX = 96
R_TOT_RENT = 97
R_TOT_CAP = 98
R_TOT_EON = 99
R_TOT_OKS = 100
R_TOT_INC_CONTRIB = 101
R_TOT_COMP_CONTRIB = 102
R_TOT_TOTAL = 103
R_SPR_TITLE = 105
R_SPR_HEAD = 106
R_SPR_FIRST = 107
R_SPR_NOTE = 111
R_SEN_TITLE = 113
R_SEN_HEAD = 114
R_SEN_FIRST = 115
R_SEN_NOTE = 120
R_SEN2_TITLE = 122
R_SEN2_HEAD = 123
R_SEN2_FIRST = 124
R_SEN2_NOTE = 129
R_NOTES_TITLE = 131
R_NOTES_FIRST = 132

#: Ячейки, где числовое значение допустимо: переключатель, допуски, сдвиг
#: ставки и отчетные границы. Все прочие числа на листе — ошибка сборки.
INPUT_CELLS = {
    f"D{R_SWITCH}",
    f"D{R_TOL_OKS}",
    f"D{R_CAP_SHIFT}",
    f"D{R_B_LOAD}",
    f"F{R_B_LOAD}",
    f"D{R_B_OPEX}",
    f"F{R_B_OPEX}",
}

#: Диапазоны, которые обязаны содержать формулы, а не числа.
MODEL_ROWS = list(range(R_INC_AREA, R_INC_OKS + 1)) + [
    R_REC_COMP, R_REC_INC, R_REC_COST, R_REC_WSUM,
]

#: Формулы компактной таблицы согласования вне колонки D.
REC_FORMULA_CELLS = [f"E{R_REC_COMP}", f"E{R_REC_INC}", f"E{R_REC_COST}",
                     f"E{R_REC_WEIGHTED}", f"C{R_REC_STEP}", f"E{R_REC_TOTAL}"]

#: Ссылки на лист «Согласование», допустимые в расчетных ячейках.
ALLOWED_CALC_REFS = {"D6", "D12"}


# ---------------------------------------------------------------------------
# Разбор расчетного файла
# ---------------------------------------------------------------------------

def norm(text: Any) -> str:
    """Сжать пробелы и переводы строк в подписи."""
    return " ".join(str(text).split()) if text is not None else ""


def as_number(value: Any) -> float | None:
    """Число из ячейки или None, если там текст, пусто или логическое значение."""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    return float(value)


def _split_cell(cell: str) -> tuple[str, int]:
    m = re.fullmatch(r"([A-Z]{1,3})(\d+)", cell.replace("$", ""))
    if not m:
        raise ValueError(cell)
    return m.group(1), int(m.group(2))


class CalcMap:
    """Карта расчетного файла: коды входов, управляющие ячейки, якоря."""

    def __init__(self, wb, data: dict):
        self.wb = wb
        self.data = data
        self.input_sheet = data["meta"]["input_sheet"]
        self.warnings: list[str] = []
        self.inputs: dict[str, int] = {}
        self.meta_rows: dict[str, int] = {}
        self._scan_inputs()
        self._read_meta()
        self._cross_check_meta()
        self.controls = {
            key: self._find_control(label) for key, label in data["controls"].items()
        }
        self.anchors = {
            key: self._find_anchor(spec["sheet"], spec["label"])
            for key, spec in data["anchors"].items()
        }
        self.calc_rows = {
            key: self._find_row(spec["sheet"], spec["label"], required=False)
            for key, spec in data.get("calc_rows", {}).items()
        }
        self.rent_range = self._find_rent_range()
        self._check_area()

    # -- входы ------------------------------------------------------------
    def _scan_inputs(self) -> None:
        ws = self.wb[self.input_sheet]
        for row in range(1, ws.max_row + 1):
            code = ws.cell(row=row, column=2).value
            if isinstance(code, str):
                code = code.strip()
                if CODE_RE.fullmatch(code) and code not in self.inputs:
                    self.inputs[code] = row
        if not self.inputs:
            raise SystemExit(
                f"В листе «{self.input_sheet}» нет столбца с кодами входов (столбец B)."
            )

    def _read_meta(self) -> None:
        self.meta: dict | None = None
        if "_meta" not in self.wb.sheetnames:
            return
        raw = self.wb["_meta"].cell(row=1, column=1).value
        if not isinstance(raw, str):
            return
        try:
            parsed = json.loads(raw)
        except json.JSONDecodeError:
            return
        if isinstance(parsed, dict):
            self.meta = parsed
            for item in parsed.get("inputs", []):
                if isinstance(item, dict) and "id" in item and "row" in item:
                    self.meta_rows[str(item["id"])] = int(item["row"])

    def _cross_check_meta(self) -> None:
        for code, row in self.meta_rows.items():
            found = self.inputs.get(code)
            if found is None:
                self.warnings.append(
                    f"код {code} есть в _meta, но не найден в столбце кодов «{self.input_sheet}»"
                )
            elif found != row:
                self.warnings.append(
                    f"код {code}: в столбце кодов строка {found}, в _meta строка {row}"
                )

    def _check_area(self) -> None:
        """Проверить адрес площади: «Вход»!F14 — число, код из столбца кодов."""
        ws = self.wb[self.input_sheet]
        row = self.input_row("area")
        code = norm(ws.cell(row=row, column=2).value)
        value = ws.cell(row=row, column=6).value
        if code != self.data["inputs"]["area"]:
            raise SystemExit(
                f"В строке {row} столбца кодов стоит «{code}», ожидался "
                f"«{self.data['inputs']['area']}»."
            )
        if row != 14:
            self.warnings.append(
                f"площадь найдена по коду в строке {row}, а не 14: проверьте расчетный файл"
            )
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            raise SystemExit(
                f"«{self.input_sheet}»!F{row} должен быть числом, а не {value!r}: "
                "адрес исходных данных не подтвержден."
            )

    # -- поиск строк ------------------------------------------------------
    def _find_row(self, sheet: str, label: str, required: bool = True) -> int | None:
        ws = self.wb[sheet]
        target = norm(label)
        hits = [
            row
            for row in range(1, ws.max_row + 1)
            if norm(ws.cell(row=row, column=2).value) == target
            or norm(ws.cell(row=row, column=1).value) == target
        ]
        if not hits:
            if required:
                raise SystemExit(f"В листе «{sheet}» нет строки «{label}».")
            return None
        if len(hits) > 1:
            self.warnings.append(
                f"подпись «{label}» в листе «{sheet}» встречается {len(hits)} раз, "
                f"взята первая строка {hits[0]}"
            )
        return hits[0]

    def _find_control(self, label: str) -> dict[str, Any]:
        ws = self.wb[self.input_sheet]
        target = norm(label)
        for row in range(1, min(ws.max_row, 15) + 1):
            if norm(ws.cell(row=row, column=1).value).startswith(target):
                cell = f"D{row}"
                value = ws[cell].value
                if isinstance(value, bool) or (
                    not isinstance(value, (int, float))
                    and not (isinstance(value, str) and value.startswith("="))
                ):
                    raise SystemExit(
                        f"Ячейка «{self.input_sheet}»!{cell} ({label}) не число и не формула."
                    )
                return {"row": row, "cell": cell, "value": value}
        raise SystemExit(f"В листе «{self.input_sheet}» нет строки «{label}».")

    def _find_anchor(self, sheet: str, label: str) -> dict[str, Any]:
        row = self._find_row(sheet, label)
        return {"sheet": sheet, "row": row, "cell": f"D{row}"}

    def _find_rent_range(self) -> dict[str, Any]:
        spec = self.data["rent"]
        ws = self.wb[spec["sheet"]]
        target = norm(spec["label"])
        rows = [
            row
            for row in range(1, ws.max_row + 1)
            if norm(ws.cell(row=row, column=2).value) == target
        ]
        if not rows:
            raise SystemExit(f"В листе «{spec['sheet']}» нет строки «{spec['label']}».")
        row = rows[-1]
        first = spec["first_col"]
        last = spec["last_col"]
        values = [ws.cell(row=row, column=c).value for c in _cols(first, last)]
        if all(v is None for v in values):
            raise SystemExit(
                f"В листе «{spec['sheet']}» строка {row} («{spec['label']}») пуста."
            )
        return {
            "sheet": spec["sheet"],
            "row": row,
            "first_col": first,
            "last_col": last,
            "range": f"'{spec['sheet']}'!${first}${row}:${last}${row}",
        }

    # -- ссылки -----------------------------------------------------------
    def input_code(self, role: str) -> str:
        try:
            return str(self.data["inputs"][role])
        except KeyError:
            raise SystemExit(f"В файле данных нет роли входа «{role}».") from None

    def input_row(self, role: str) -> int:
        code = self.input_code(role)
        if code not in self.inputs:
            raise SystemExit(
                f"В листе «{self.input_sheet}» нет кода {code} в столбце кодов."
            )
        return self.inputs[code]

    def input_ref(self, role: str) -> str:
        return f"'{self.input_sheet}'!$F${self.input_row(role)}"

    def control_ref(self, key: str) -> str:
        col, row = _split_cell(self.controls[key]["cell"])
        return f"'{self.input_sheet}'!${col}${row}"

    def anchor_ref(self, key: str) -> str:
        anchor = self.anchors[key]
        col, row = _split_cell(anchor["cell"])
        return f"'{anchor['sheet']}'!${col}${row}"

    def calc_ref(self, key: str) -> str | None:
        row = self.calc_rows.get(key)
        if row is None:
            return None
        spec = self.data["calc_rows"][key]
        return f"'{spec['sheet']}'!$D${row}"

    # -- печать -----------------------------------------------------------
    def report(self) -> None:
        ws = self.wb[self.input_sheet]
        print(f"расчетный файл: листы {', '.join(self.wb.sheetnames)}")
        for role in (
            "area",
            "rentable_coef",
            "land_share",
            "vacancy",
            "opex",
            "cap_rate",
            "w_comp",
            "w_inc",
            "w_cost",
        ):
            row = self.input_row(role)
            value = ws.cell(row=row, column=6).value
            print(f"  {self.input_code(role):<22} → «{self.input_sheet}»!F{row} = {value}")
        for key, spec in self.controls.items():
            print(f"  {key:<22} → «{self.input_sheet}»!{spec['cell']} = {spec['value']}")
        for key, spec in self.anchors.items():
            print(f"  {key:<22} → «{spec['sheet']}»!{spec['cell']}")
        print(
            f"  {'границы аренды':<22} → {self.rent_range['range']} "
            f"(скорректированная цена аналогов)"
        )
        for warning in self.warnings:
            print(f"  ! {warning}")


def _cols(first: str, last: str) -> list[int]:
    a = _col_index(first)
    b = _col_index(last)
    return list(range(min(a, b), max(a, b) + 1))


def _col_index(name: str) -> int:
    index = 0
    for ch in name.upper():
        index = index * 26 + (ord(ch) - ord("A") + 1)
    return index


# ---------------------------------------------------------------------------
# Формулы модели
# ---------------------------------------------------------------------------

def pvd_expr(area: str, coef: str, rate: str) -> str:
    return f"ROUND(ROUND({area}*{coef},1)*({rate}*12),0)"


def ok_income_expr(area: str, coef: str, rate: str, load: str, opex: str,
                   cap: str) -> str:
    pvd = pvd_expr(area, coef, rate)
    return f"ROUND((ROUND({pvd}*{load},0)-ROUND({pvd}*{opex},0))/{cap},0)"


def oks_expr(area: str, coef: str, rate: str, load: str, opex: str, cap: str,
             share: str) -> str:
    return f"ROUND({ok_income_expr(area, coef, rate, load, opex, cap)}*(1-{share}),0)"


# ---------------------------------------------------------------------------
# Запись листа
# ---------------------------------------------------------------------------

def _cell(ws, row: int, col: int, value: Any = None, *, bold: bool = False,
          fmt: str | None = None, fill: PatternFill | None = None,
          wrap: bool = False, box: bool = False, align: str | None = None,
          italic: bool = False, size: int | None = None):
    c = ws.cell(row=row, column=col)
    if value is not None:
        c.value = value
    if bold or italic or size:
        c.font = Font(bold=bold, italic=italic, size=size or 11)
    if fmt:
        c.number_format = fmt
    if fill is not None:
        c.fill = fill
    if box:
        c.border = BOX
    c.alignment = Alignment(wrap_text=wrap, vertical="top", horizontal=align)
    return c


def _title(ws, row: int, text: str, size: int = 12, span: int = 10) -> None:
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(bold=True, size=size)
    c.alignment = Alignment(vertical="center")
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)


def _head(ws, row: int, titles: Iterable[str]) -> None:
    for index, text in enumerate(titles, start=1):
        _cell(ws, row, index, text, bold=True, fill=HEAD_FILL, box=True,
              wrap=True, align="center")


def write_sheet(wb, ws, cm: CalcMap, data: dict) -> None:
    switch = int(data["switch"]["value"])
    names = data["switch"]["names"]
    bounds = data["bounds"]
    shift = data["cap_shift"]
    area = cm.input_ref("area")
    coef = cm.input_ref("rentable_coef")
    share = cm.input_ref("land_share")

    _title(ws, R_TITLE, f"СЦЕНАРИИ — {data['meta']['object']}", size=14)
    _title(
        ws,
        R_SUBTITLE,
        "Лист добавлен навыком scenarii. Исходные листы расчетного файла не меняются. "
        "Сценарий выбирается ячейкой D4, значения активного сценария берутся формулой ВЫБОР "
        "по номеру из D4; расчет доходного подхода и согласования повторен здесь же.",
        size=10,
    )

    # --- переключатель и допуски ----------------------------------------
    _cell(ws, R_SWITCH, 2, data["switch"]["label"], bold=True, wrap=True)
    _cell(ws, R_SWITCH, 4, switch, fmt=FMT_INT, fill=INPUT_FILL, box=True,
          bold=True, align="center", size=12)
    _cell(ws, R_SWITCH, 5, "1 — " + names[0] + ", 2 — " + names[1] + ", 3 — " + names[2],
          wrap=True, italic=True)
    validation = DataValidation(type="list", formula1='"1,2,3"', allow_blank=False,
                                showErrorMessage=True, errorTitle="Сценарий",
                                error="Введите 1, 2 или 3")
    ws.add_data_validation(validation)
    validation.add(f"D{R_SWITCH}")

    _cell(ws, R_TOL_OKS, 2,
          "Допуск сверки стоимости ОКС, руб. (половина последнего разряда)", wrap=True)
    _cell(ws, R_TOL_OKS, 4, float(data["tolerance"]["oks_minor_unit"]), fmt="0.0",
          fill=INPUT_FILL, box=True, align="center")
    _cell(ws, R_TOL_TOTAL, 2, "Допуск сверки итога, руб. (допуск расчетного файла)",
          wrap=True)
    _cell(ws, R_TOL_TOTAL, 4, f"={cm.control_ref('tolerance')}", fmt=FMT_MONEY,
          box=True)

    # --- 1. отчетные границы --------------------------------------------
    _title(ws, R_BOUNDS_TITLE, "1. Отчетные границы параметров (числа из таблиц отчета)")
    _head(ws, R_BOUNDS_HEAD, [
        "№", "Параметр", "Ед. изм.", "Нижняя граница", "Базовая (в отчете)",
        "Верхняя граница", "Источник: таблица отчета", "Стр.", "Пункт ФСО 7",
        "Примечание",
    ])

    load = bounds["loading"]
    _cell(ws, R_B_LOAD, 1, 1, fmt=FMT_INT, align="center")
    _cell(ws, R_B_LOAD, 2, load["label"], wrap=True)
    _cell(ws, R_B_LOAD, 3, load["unit"], align="center")
    _cell(ws, R_B_LOAD, 4, float(load["lower"]), fmt=FMT_COEF, fill=INPUT_FILL, box=True)
    _cell(ws, R_B_LOAD, 5, f"=1-{cm.input_ref('vacancy')}", fmt=FMT_COEF, box=True)
    _cell(ws, R_B_LOAD, 6, float(load["upper"]), fmt=FMT_COEF, fill=INPUT_FILL, box=True)
    _cell(ws, R_B_LOAD, 7, load["table"], wrap=True)
    _cell(ws, R_B_LOAD, 8, str(int(load["page"])), align="center")
    _cell(ws, R_B_LOAD, 9, load["clause"], align="center")
    _cell(ws, R_B_LOAD, 10, load["note"], wrap=True)

    opex = bounds["opex"]
    _cell(ws, R_B_OPEX, 1, 2, fmt=FMT_INT, align="center")
    _cell(ws, R_B_OPEX, 2, opex["label"], wrap=True)
    _cell(ws, R_B_OPEX, 3, opex["unit"], align="center")
    _cell(ws, R_B_OPEX, 4, float(opex["lower"]), fmt=FMT_COEF, fill=INPUT_FILL, box=True)
    _cell(ws, R_B_OPEX, 5, f"={cm.input_ref('opex')}", fmt=FMT_COEF, box=True)
    _cell(ws, R_B_OPEX, 6, float(opex["upper"]), fmt=FMT_COEF, fill=INPUT_FILL, box=True)
    _cell(ws, R_B_OPEX, 7, opex["table"], wrap=True)
    _cell(ws, R_B_OPEX, 8, str(int(opex["page"])), align="center")
    _cell(ws, R_B_OPEX, 9, opex["clause"], align="center")
    _cell(ws, R_B_OPEX, 10, opex["note"], wrap=True)

    rent = bounds["rent"]
    _cell(ws, R_B_RENT, 1, 3, fmt=FMT_INT, align="center")
    _cell(ws, R_B_RENT, 2, rent["label"], wrap=True)
    _cell(ws, R_B_RENT, 3, rent["unit"], align="center")
    _cell(ws, R_B_RENT, 4, f"=MIN({cm.rent_range['range']})", fmt=FMT_MONEY, box=True)
    _cell(ws, R_B_RENT, 5, f"={cm.control_ref('rate')}", fmt=FMT_MONEY, box=True)
    _cell(ws, R_B_RENT, 6, f"=MAX({cm.rent_range['range']})", fmt=FMT_MONEY, box=True)
    _cell(ws, R_B_RENT, 7, rent["table"], wrap=True)
    _cell(ws, R_B_RENT, 8, str(int(rent["page"])), align="center")
    _cell(ws, R_B_RENT, 9, rent["clause"], align="center")
    _cell(ws, R_B_RENT, 10, rent["note"], wrap=True)

    _cell(ws, R_BOUNDS_NOTE1, 2,
          "Загрузка — коэффициент фактического использования арендопригодных площадей; "
          "коэффициент недозагрузки расчетного файла равен 1 − загрузка.",
          wrap=True, italic=True)
    _cell(ws, R_BOUNDS_NOTE2, 2,
          "Ставка капитализации в этой таблице не приводится: ее рыночный интервал в сценарий "
          "не вводится, она испытывается отдельным сдвигом (раздел 2).",
          wrap=True, italic=True)

    # --- 2. сдвиг ставки капитализации ----------------------------------
    _title(ws, R_SHIFT_TITLE,
           "2. Ставка капитализации: сдвиг (отдельно от отчетных границ)")
    _head(ws, R_SHIFT_HEAD, ["№", "Показатель", "Ед. изм.", "Значение", "Источник",
                             "Стр.", "Примечание"])
    _cell(ws, R_CAP_BASE, 1, 1, fmt=FMT_INT, align="center")
    _cell(ws, R_CAP_BASE, 2, "Ставка капитализации отчета", wrap=True)
    _cell(ws, R_CAP_BASE, 3, "доля", align="center")
    _cell(ws, R_CAP_BASE, 4, f"={cm.input_ref('cap_rate')}", fmt=FMT_CAP, box=True)
    _cell(ws, R_CAP_BASE, 5, f"«{cm.input_sheet}»!F{cm.input_row('cap_rate')}", wrap=True)
    _cell(ws, R_CAP_BASE, 6, None, align="center")
    _cell(ws, R_CAP_BASE, 7, "ставка принята в отчете; цитата и страница — в реестре входов",
          wrap=True)

    _cell(ws, R_CAP_SHIFT, 1, 2, fmt=FMT_INT, align="center")
    _cell(ws, R_CAP_SHIFT, 2, f"{shift['label']}, п. п.", wrap=True)
    _cell(ws, R_CAP_SHIFT, 3, "п. п.", align="center")
    _cell(ws, R_CAP_SHIFT, 4, float(shift["step"]), fmt=FMT_CAP, fill=INPUT_FILL, box=True)
    _cell(ws, R_CAP_SHIFT, 5, "граница в отчете не приведена", wrap=True)
    _cell(ws, R_CAP_SHIFT, 6, None, align="center")
    _cell(ws, R_CAP_SHIFT, 7, shift["note"], wrap=True)

    _cell(ws, R_CAP_DOWN, 1, 3, fmt=FMT_INT, align="center")
    _cell(ws, R_CAP_DOWN, 2, "Ставка капитализации при сдвиге вниз", wrap=True)
    _cell(ws, R_CAP_DOWN, 3, "доля", align="center")
    _cell(ws, R_CAP_DOWN, 4, f"=D{R_CAP_BASE}-D{R_CAP_SHIFT}", fmt=FMT_CAP, box=True)
    _cell(ws, R_CAP_UP, 1, 4, fmt=FMT_INT, align="center")
    _cell(ws, R_CAP_UP, 2, "Ставка капитализации при сдвиге вверх", wrap=True)
    _cell(ws, R_CAP_UP, 3, "доля", align="center")
    _cell(ws, R_CAP_UP, 4, f"=D{R_CAP_BASE}+D{R_CAP_SHIFT}", fmt=FMT_CAP, box=True)
    _cell(ws, R_CAP_HALF, 1, 5, fmt=FMT_INT, align="center")
    _cell(ws, R_CAP_HALF, 2, "Шаг строк таблиц чувствительности (половина сдвига)",
          wrap=True)
    _cell(ws, R_CAP_HALF, 3, "п. п.", align="center")
    _cell(ws, R_CAP_HALF, 4, f"=D{R_CAP_SHIFT}/2", fmt=FMT_CAP, box=True)
    _cell(ws, R_SHIFT_NOTE, 2, shift["market_note"], wrap=True, italic=True)

    # --- 3. сценарные значения параметров -------------------------------
    _title(ws, R_SCEN_TITLE,
           "3. Сценарные значения параметров (1 — неблагоприятный, 2 — базовый, "
           "3 — благоприятный)")
    _head(ws, R_SCEN_HEAD, ["№", "Параметр", f"1 — {names[0]}", f"2 — {names[1]}",
                            f"3 — {names[2]}", "Источник", "Примечание"])

    def scen_row(row: int, number: int, label: str, unit: str, cells: list[str],
                 fmt: str, source: str, note: str) -> None:
        _cell(ws, row, 1, number, fmt=FMT_INT, align="center")
        _cell(ws, row, 2, label, wrap=True)
        for index, expr in enumerate(cells):
            _cell(ws, row, 3 + index, expr, fmt=fmt, box=True,
                  align="center" if index else None)
        _cell(ws, row, 6, source, wrap=True)
        _cell(ws, row, 7, note, wrap=True)

    scen_row(
        R_SC_LOAD, 1, "Коэффициент загрузки арендопригодных площадей", "доля",
        [f"=$D${R_B_LOAD}", f"=$E${R_B_LOAD}", f"=$F${R_B_LOAD}"],
        FMT_COEF,
        f"{bounds['loading']['table']}, стр. {bounds['loading']['page']}",
        "нижняя граница / базовое / верхняя граница",
    )
    scen_row(
        R_SC_OPEX, 2, "Доля операционных расходов в потенциальном валовом доходе",
        "доля",
        [f"=$F${R_B_OPEX}", f"=$E${R_B_OPEX}", f"=$D${R_B_OPEX}"],
        FMT_COEF,
        f"{bounds['opex']['table']}, стр. {bounds['opex']['page']}",
        "верхняя граница / базовое / нижняя граница",
    )
    scen_row(
        R_SC_RENT, 3, "Ставка аренды", "руб./кв.м/мес",
        [f"=$E${R_B_RENT}", f"=$E${R_B_RENT}", f"=$E${R_B_RENT}"],
        FMT_MONEY,
        f"«{cm.input_sheet}», действующая ставка",
        "во всех сценариях равна ставке отчета",
    )
    scen_row(
        R_SC_CAP, 4, "Ставка капитализации", "доля",
        [f"=$D${R_CAP_BASE}", f"=$D${R_CAP_BASE}", f"=$D${R_CAP_BASE}"],
        FMT_CAP,
        f"«{cm.input_sheet}», ставка отчета",
        "во всех сценариях равна ставке отчета",
    )
    scen_row(
        R_SC_SHARE, 5, "Доля земельного участка в стоимости ЕОН", "доля",
        [f"={share}", f"={share}", f"={share}"], FMT_COEF,
        f"«{cm.input_sheet}»",
        "во всех сценариях равна значению отчета",
    )
    scen_row(
        R_SC_WCOMP, 6, "Вес сравнительного подхода", "доля",
        [f"={cm.input_ref('w_comp')}", f"={cm.input_ref('w_comp')}",
         f"={cm.input_ref('w_comp')}"], FMT_WEIGHT, "Вход", "вес отчета",
    )
    scen_row(
        R_SC_WINC, 7, "Вес доходного подхода", "доля",
        [f"={cm.input_ref('w_inc')}", f"={cm.input_ref('w_inc')}",
         f"={cm.input_ref('w_inc')}"], FMT_WEIGHT, "Вход", "вес отчета",
    )
    scen_row(
        R_SC_WCOST, 8, "Вес затратного подхода", "доля",
        [f"={cm.input_ref('w_cost')}", f"={cm.input_ref('w_cost')}",
         f"={cm.input_ref('w_cost')}"], FMT_WEIGHT, "Вход", "вес отчета",
    )
    scen_row(
        R_SC_STEP, 9, "Шаг округления итога", "руб.",
        [f"={cm.control_ref('step')}", f"={cm.control_ref('step')}",
         f"={cm.control_ref('step')}"], FMT_MONEY, "Вход",
        "шаг отчета (учебное допущение, если шаг в отчете не указан)",
    )
    _cell(ws, R_SCEN_NOTE, 2,
          "Сценарии различаются загрузкой и уровнем операционных расходов. "
          "Ставка аренды, ставка капитализации, доля участка и веса во всех сценариях "
          "равны значениям отчета.",
          wrap=True, italic=True)

    # --- 4. активный сценарий -------------------------------------------
    _title(ws, R_ACT_TITLE, "4. Активный сценарий (значения формулой ВЫБОР по ячейке D4)")
    _head(ws, R_ACT_HEAD, ["№", "Показатель", "Ед. изм.", "Значение", "Примечание"])
    _cell(ws, R_ACT_SW, 1, 0, fmt=FMT_INT, align="center")
    _cell(ws, R_ACT_SW, 2, "Номер сценария", wrap=True)
    _cell(ws, R_ACT_SW, 3, "номер", align="center")
    _cell(ws, R_ACT_SW, 4, f"=$D${R_SWITCH}", fmt=FMT_INT, box=True, align="center")
    _cell(ws, R_ACT_SW, 5,
          f'=CHOOSE($D${R_SWITCH},"{names[0]}","{names[1]}","{names[2]}")', box=True,
          wrap=True)

    active = [
        (R_ACT_LOAD, 1, "Коэффициент загрузки", "доля", R_SC_LOAD, FMT_COEF),
        (R_ACT_OPEX, 2, "Доля операционных расходов", "доля", R_SC_OPEX, FMT_COEF),
        (R_ACT_RENT, 3, "Ставка аренды", "руб./кв.м/мес", R_SC_RENT, FMT_MONEY),
        (R_ACT_CAP, 4, "Ставка капитализации", "доля", R_SC_CAP, FMT_CAP),
        (R_ACT_SHARE, 5, "Доля земельного участка в стоимости ЕОН", "доля",
         R_SC_SHARE, FMT_COEF),
        (R_ACT_WCOMP, 6, "Вес сравнительного подхода", "доля", R_SC_WCOMP, FMT_WEIGHT),
        (R_ACT_WINC, 7, "Вес доходного подхода", "доля", R_SC_WINC, FMT_WEIGHT),
        (R_ACT_WCOST, 8, "Вес затратного подхода", "доля", R_SC_WCOST, FMT_WEIGHT),
        (R_ACT_STEP, 9, "Шаг округления итога", "руб.", R_SC_STEP, FMT_MONEY),
    ]
    for row, number, label, unit, source_row, fmt in active:
        _cell(ws, row, 1, number, fmt=FMT_INT, align="center")
        _cell(ws, row, 2, label, wrap=True)
        _cell(ws, row, 3, unit, align="center")
        _cell(ws, row, 4,
              f"=CHOOSE($D${R_SWITCH},$C${source_row},$D${source_row},$E${source_row})",
              fmt=fmt, box=True)
        _cell(ws, row, 5, "ВЫБОР по номеру из D4", wrap=True, italic=True)

    # --- 5. доходный подход (активный сценарий) -------------------------
    _title(ws, R_INC_TITLE,
           "5. Доходный подход — активный сценарий (повторяет расчет файла)")
    _head(ws, R_INC_HEAD, ["№", "Показатель", "Ед. изм.", "Значение", "Пояснение",
                           "Ячейка расчетного файла", "Примечание"])

    def calc_hint(key: str) -> str:
        ref = cm.calc_ref(key)
        return ref.replace("$", "") if ref else ""

    inc = [
        (R_INC_AREA, 1, "Общая площадь объекта оценки", "кв. м", f"={area}",
         "число из Входа", f"«{cm.input_sheet}»!F{cm.input_row('area')}", FMT_MONEY),
        (R_INC_COEF, 2, "Коэффициент арендопригодной площади", "к-т", f"={coef}",
         "Вход", f"«{cm.input_sheet}»!F{cm.input_row('rentable_coef')}", FMT_COEF),
        (R_INC_RENTABLE, 3, "Арендопригодная площадь", "кв. м",
         f"=ROUND(D{R_INC_AREA}*D{R_INC_COEF},1)", "площадь × коэффициент, до 0,1",
         calc_hint("rentable"), "0.0"),
        (R_INC_RATE, 4, "Действующая ставка аренды", "руб./кв.м/мес",
         f"=$D${R_ACT_RENT}", "значение активного сценария",
         f"«{cm.input_sheet}»!{cm.controls['rate']['cell']}", FMT_MONEY),
        (R_INC_ANNUAL, 5, "Арендная ставка в год", "руб./кв.м/год",
         f"=D{R_INC_RATE}*12", "ставка × 12", "", FMT_MONEY),
        (R_INC_PVD, 6, "Потенциальный валовый доход (ПВД)", "руб./год",
         f"=ROUND(D{R_INC_RENTABLE}*D{R_INC_ANNUAL},0)", "площадь × годовая ставка",
         calc_hint("pvd"), FMT_MONEY),
        (R_INC_LOAD, 7, "Коэффициент загрузки", "доля",
         f"=$D${R_ACT_LOAD}", "значение активного сценария", calc_hint("vod"),
         FMT_COEF),
        (R_INC_VOD, 8, "Валовый операционный доход (ВОД)", "руб./год",
         f"=ROUND(D{R_INC_PVD}*D{R_INC_LOAD},0)", "ПВД × загрузка",
         calc_hint("vod"), FMT_MONEY),
        (R_INC_OPEX_RATE, 9, "Доля операционных расходов", "доля",
         f"=$D${R_ACT_OPEX}", "значение активного сценария", "", FMT_COEF),
        (R_INC_OPEX, 10, "Операционные расходы", "руб./год",
         f"=ROUND(D{R_INC_PVD}*D{R_INC_OPEX_RATE},0)", "ПВД × доля расходов",
         calc_hint("opex"), FMT_MONEY),
        (R_INC_CHOD, 11, "Чистый операционный доход (ЧОД)", "руб./год",
         f"=D{R_INC_VOD}-D{R_INC_OPEX}", "ВОД − расходы", calc_hint("chod"),
         FMT_MONEY),
        (R_INC_CAP, 12, "Ставка капитализации", "доля",
         f"=$D${R_ACT_CAP}", "значение активного сценария", "", FMT_CAP),
        (R_INC_EON, 13, "Рыночная стоимость ЕОН (доходный подход)", "руб.",
         f"=ROUND(D{R_INC_CHOD}/D{R_INC_CAP},0)", "ЧОД / ставка капитализации",
         calc_hint("eon"), FMT_MONEY),
        (R_INC_SHARE, 14, "Доля земельного участка в стоимости ЕОН", "доля",
         f"=$D${R_ACT_SHARE}", "значение активного сценария",
         f"«{cm.input_sheet}»!F{cm.input_row('land_share')}", FMT_COEF),
        (R_INC_OKS, 15, "Рыночная стоимость ОКС (доходный подход)", "руб.",
         f"=ROUND(D{R_INC_EON}*(1-D{R_INC_SHARE}),0)",
         "ЕОН × (1 − доля участка)", cm.anchor_ref("oks_income").replace("$", ""),
         FMT_MONEY),
    ]
    for row, number, label, unit, formula, note, hint, fmt in inc:
        _cell(ws, row, 1, number, fmt=FMT_INT, align="center")
        _cell(ws, row, 2, label, wrap=True)
        _cell(ws, row, 3, unit, align="center")
        _cell(ws, row, 4, formula, fmt=fmt, box=True)
        _cell(ws, row, 5, note, wrap=True, italic=True)
        _cell(ws, row, 6, hint, wrap=True, align="center")
        _cell(ws, row, 7, None, wrap=True)

    # --- 6. согласование (активный сценарий) ----------------------------
    _title(ws, R_REC_TITLE,
           "6. Согласование результатов — активный сценарий")
    _head(ws, R_REC_HEAD, ["№", "Наименование", "Стоимость (руб)",
                           "Удельный вес, в долях", "Вклад в стоимость, руб.",
                           "Примечание"])
    rec = [
        (R_REC_COMP, 1, "Сравнительный подход", f"={cm.anchor_ref('oks_comp')}",
         f"=$D${R_ACT_WCOMP}", "сравнительный подход не меняется"),
        (R_REC_INC, 2, "Доходный подход", f"=D{R_INC_OKS}",
         f"=$D${R_ACT_WINC}", "результат модели листа"),
        (R_REC_COST, 3, "Затратный подход", f"={cm.anchor_ref('cost_value')}",
         f"=$D${R_ACT_WCOST}", "затратный подход не применялся"),
    ]
    for row, number, label, cost, weight, note in rec:
        _cell(ws, row, 1, number, fmt=FMT_INT, align="center")
        _cell(ws, row, 2, label, wrap=True)
        _cell(ws, row, 3, cost, fmt=FMT_MONEY, box=True)
        _cell(ws, row, 4, weight, fmt=FMT_WEIGHT, box=True)
        _cell(ws, row, 5, f"=ROUND(C{row}*D{row},0)", fmt=FMT_MONEY, box=True)
        _cell(ws, row, 6, note, wrap=True, italic=True)

    _cell(ws, R_REC_WSUM, 2, "Сумма весов подходов", bold=True, wrap=True)
    _cell(ws, R_REC_WSUM, 4,
          f"=SUM(D{R_REC_COMP},D{R_REC_INC},D{R_REC_COST})",
          fmt=FMT_WEIGHT, box=True)
    _cell(ws, R_REC_WEIGHTED, 2, "Средневзвешенная стоимость", bold=True, wrap=True)
    _cell(ws, R_REC_WEIGHTED, 5,
          f"=SUM(E{R_REC_COMP},E{R_REC_INC},E{R_REC_COST})",
          fmt=FMT_MONEY, box=True)
    _cell(ws, R_REC_STEP, 2, "Шаг округления итога, руб.", wrap=True)
    _cell(ws, R_REC_STEP, 3, f"=$D${R_ACT_STEP}", fmt=FMT_MONEY, box=True)
    _cell(ws, R_REC_TOTAL, 2, "Итоговая стоимость (округленно), руб.",
          bold=True, wrap=True)
    _cell(ws, R_REC_TOTAL, 5,
          f"=ROUND(E{R_REC_WEIGHTED}/C{R_REC_STEP},0)*C{R_REC_STEP}",
          fmt=FMT_MONEY, box=True, bold=True)
    _cell(ws, R_REC_NOTE, 2,
          "Стоимость подходов — из листов «Расчет» и «Согласование»; вклад = "
          "стоимость × вес; итог = ROUND(средневзвешенная / шаг, 0) × шаг.",
          wrap=True, italic=True)

    # --- 7. сверка якорей -----------------------------------------------
    _title(ws, R_ANC_TITLE, "7. Сверка якорей: модель листа против расчетного файла")
    _head(ws, R_ANC_HEAD, ["№", "Якорь", "Модель листа", "Расчетный файл", "Разность",
                           "Допуск", "Флаг"])
    anchors = [
        (R_ANC_INCOME, 1, "Стоимость ОКС по доходному подходу",
         f"=D{R_INC_OKS}", f"={cm.anchor_ref('oks_income')}", f"=D{R_TOL_OKS}"),
        (R_ANC_COMP, 2, "Стоимость ОКС по сравнительному подходу",
         f"=C{R_REC_COMP}", f"={cm.anchor_ref('oks_comp')}", f"=D{R_TOL_OKS}"),
        (R_ANC_TOTAL, 3, "Итог согласования",
         f"=E{R_REC_TOTAL}", f"={cm.anchor_ref('total')}", f"=D{R_TOL_TOTAL}"),
    ]
    for row, number, label, model_ref, calc_ref, tol_ref in anchors:
        _cell(ws, row, 1, number, fmt=FMT_INT, align="center")
        _cell(ws, row, 2, label, wrap=True)
        _cell(ws, row, 3, model_ref, fmt=FMT_MONEY, box=True)
        _cell(ws, row, 4, calc_ref, fmt=FMT_MONEY, box=True)
        _cell(ws, row, 5, f"=C{row}-D{row}", fmt=FMT_MONEY, box=True)
        _cell(ws, row, 6, tol_ref, fmt=FMT_MONEY, box=True)
        _cell(ws, row, 7, f'=IF(ABS(E{row})<=F{row},"совпадает","расхождение")',
              box=True, align="center")
    _cell(ws, R_ANC_NOTE, 2,
          "Разность считается прямым вычитанием. При базовом сценарии она не превышает "
          "допуска расчетного файла; иная разность означает ошибку перестройки. Прибавлять "
          "разность к результату модели, заменять результат ссылкой на расчетный файл "
          "и иначе приводить сверку к нулю запрещено.",
          wrap=True, italic=True)

    # --- 8. итоги по сценариям ------------------------------------------
    _title(ws, R_TOT_TITLE,
           "8. Итоги по каждому сценарию (формулы, от переключателя не зависят)")
    _head(ws, R_TOT_HEAD, ["№", "Показатель", f"1 — {names[0]}", f"2 — {names[1]}",
                           f"3 — {names[2]}", "Примечание"])
    total_rows = [
        (R_TOT_COMP, 1, "Стоимость по сравнительному подходу", FMT_MONEY,
         [f"={cm.anchor_ref('oks_comp')}"] * 3, "не меняется по сценариям"),
        (R_TOT_LOAD, 2, "Коэффициент загрузки", FMT_COEF,
         [f"=$C${R_SC_LOAD}", f"=$D${R_SC_LOAD}", f"=$E${R_SC_LOAD}"], ""),
        (R_TOT_OPEX, 3, "Доля операционных расходов", FMT_COEF,
         [f"=$C${R_SC_OPEX}", f"=$D${R_SC_OPEX}", f"=$E${R_SC_OPEX}"], ""),
        (R_TOT_RENT, 4, "Ставка аренды", FMT_MONEY,
         [f"=$C${R_SC_RENT}", f"=$D${R_SC_RENT}", f"=$E${R_SC_RENT}"], ""),
        (R_TOT_CAP, 5, "Ставка капитализации", FMT_CAP,
         [f"=$C${R_SC_CAP}", f"=$D${R_SC_CAP}", f"=$E${R_SC_CAP}"], ""),
    ]
    for row, number, label, fmt, formulas, note in total_rows:
        _cell(ws, row, 1, number, fmt=FMT_INT, align="center")
        _cell(ws, row, 2, label, wrap=True)
        for index, formula in enumerate(formulas):
            _cell(ws, row, 3 + index, formula, fmt=fmt, box=True)
        _cell(ws, row, 6, note, wrap=True)
    eon_formulas = [
        f"={ok_income_expr(area, coef, f'C{R_TOT_RENT}', f'C{R_TOT_LOAD}', f'C{R_TOT_OPEX}', f'C{R_TOT_CAP}')}",
        f"={ok_income_expr(area, coef, f'D{R_TOT_RENT}', f'D{R_TOT_LOAD}', f'D{R_TOT_OPEX}', f'D{R_TOT_CAP}')}",
        f"={ok_income_expr(area, coef, f'E{R_TOT_RENT}', f'E{R_TOT_LOAD}', f'E{R_TOT_OPEX}', f'E{R_TOT_CAP}')}",
    ]
    _cell(ws, R_TOT_EON, 1, 6, fmt=FMT_INT, align="center")
    _cell(ws, R_TOT_EON, 2, "Рыночная стоимость ЕОН (доходный подход)", wrap=True)
    for index, formula in enumerate(eon_formulas):
        _cell(ws, R_TOT_EON, 3 + index, formula, fmt=FMT_MONEY, box=True)
    _cell(ws, R_TOT_OKS, 1, 7, fmt=FMT_INT, align="center")
    _cell(ws, R_TOT_OKS, 2, "Рыночная стоимость ОКС (доходный подход)", wrap=True)
    for index, col in enumerate("CDE"):
        _cell(ws, R_TOT_OKS, 3 + index,
              f"=ROUND({col}{R_TOT_EON}*(1-{col}{R_SC_SHARE}),0)", fmt=FMT_MONEY,
              box=True)
    _cell(ws, R_TOT_INC_CONTRIB, 1, 8, fmt=FMT_INT, align="center")
    _cell(ws, R_TOT_INC_CONTRIB, 2, "Вклад доходного подхода", wrap=True)
    for index, col in enumerate("CDE"):
        _cell(ws, R_TOT_INC_CONTRIB, 3 + index,
              f"=ROUND({col}{R_TOT_OKS}*{col}{R_SC_WINC},0)", fmt=FMT_MONEY, box=True)
    _cell(ws, R_TOT_COMP_CONTRIB, 1, 9, fmt=FMT_INT, align="center")
    _cell(ws, R_TOT_COMP_CONTRIB, 2, "Вклад сравнительного подхода", wrap=True)
    for index, col in enumerate("CDE"):
        _cell(ws, R_TOT_COMP_CONTRIB, 3 + index,
              f"=ROUND({col}{R_TOT_COMP}*{col}{R_SC_WCOMP},0)", fmt=FMT_MONEY, box=True)
    _cell(ws, R_TOT_TOTAL, 1, 10, fmt=FMT_INT, align="center")
    _cell(ws, R_TOT_TOTAL, 2, "Согласованная стоимость при весах отчета", bold=True,
          wrap=True)
    for index, col in enumerate("CDE"):
        _cell(ws, R_TOT_TOTAL, 3 + index,
              f"=ROUND(({col}{R_TOT_INC_CONTRIB}+{col}{R_TOT_COMP_CONTRIB})"
              f"/{col}{R_SC_STEP},0)*{col}{R_SC_STEP}",
              fmt=FMT_MONEY, box=True, bold=True)
    _cell(ws, R_TOT_TOTAL + 1, 2,
          "Вклад затратного подхода равен нулю при весе 0 и на итог не влияет.",
          wrap=True, italic=True)

    # --- 9. размах влияния ----------------------------------------------
    _title(ws, R_SPR_TITLE,
           "9. Размах влияния по параметрам (остальные параметры на базовых значениях)")
    _head(ws, R_SPR_HEAD, ["№", "Параметр", "Нижняя граница", "Верхняя граница",
                           "Стоимость ОКС при нижней", "Стоимость ОКС при верхней",
                           "Размах влияния, руб.", "Источник границ", "Примечание"])
    base_load = f"$E${R_B_LOAD}"
    base_opex = f"$E${R_B_OPEX}"
    base_rate = f"$E${R_B_RENT}"
    base_cap = f"$D${R_CAP_BASE}"
    spread_specs = {
        "rent": ("Ставка аренды", f"=$D${R_B_RENT}", f"=$F${R_B_RENT}",
                 "rent", "нижняя и верхняя скорректированная ставка аналогов аренды"),
        "loading": ("Коэффициент загрузки", f"=$D${R_B_LOAD}", f"=$F${R_B_LOAD}",
                    "loading", "нижняя и верхняя граница загрузки"),
        "opex": ("Доля операционных расходов", f"=$D${R_B_OPEX}", f"=$F${R_B_OPEX}",
                 "opex", "нижняя и верхняя граница расходов"),
        "cap": ("Ставка капитализации", f"=$D${R_CAP_DOWN}", f"=$D${R_CAP_UP}",
                "cap", "сдвиг ставки на 1 п. п. вниз и вверх"),
    }
    for index, key in enumerate(data["spread"]["order"]):
        row = R_SPR_FIRST + index
        label, lower, upper, bound_key, note = spread_specs[key]
        if key == "rent":
            rate_lo, rate_hi = f"C{row}", f"D{row}"
            load_lo = load_hi = base_load
            opex_lo = opex_hi = base_opex
            cap_lo = cap_hi = base_cap
            source = f"{bounds['rent']['table']}, стр. {bounds['rent']['page']}"
        elif key == "loading":
            rate_lo = rate_hi = base_rate
            load_lo, load_hi = f"C{row}", f"D{row}"
            opex_lo = opex_hi = base_opex
            cap_lo = cap_hi = base_cap
            source = f"{bounds['loading']['table']}, стр. {bounds['loading']['page']}"
        elif key == "opex":
            rate_lo = rate_hi = base_rate
            load_lo = load_hi = base_load
            opex_lo, opex_hi = f"C{row}", f"D{row}"
            cap_lo = cap_hi = base_cap
            source = f"{bounds['opex']['table']}, стр. {bounds['opex']['page']}"
        else:
            rate_lo = rate_hi = base_rate
            load_lo = load_hi = base_load
            opex_lo = opex_hi = base_opex
            cap_lo, cap_hi = f"C{row}", f"D{row}"
            source = f"сдвиг ±1 п. п. от ставки отчета; {shift['note']}"
        fmt = FMT_MONEY if key == "rent" else (FMT_CAP if key == "cap" else FMT_COEF)
        _cell(ws, row, 1, index + 1, fmt=FMT_INT, align="center")
        _cell(ws, row, 2, label, wrap=True)
        _cell(ws, row, 3, lower, fmt=fmt, box=True)
        _cell(ws, row, 4, upper, fmt=fmt, box=True)
        _cell(ws, row, 5,
              f"={oks_expr(area, coef, rate_lo, load_lo, opex_lo, cap_lo, f'$D${R_SC_SHARE}')}",
              fmt=FMT_MONEY, box=True)
        _cell(ws, row, 6,
              f"={oks_expr(area, coef, rate_hi, load_hi, opex_hi, cap_hi, f'$D${R_SC_SHARE}')}",
              fmt=FMT_MONEY, box=True)
        _cell(ws, row, 7, f"=MAX(E{row}:F{row})-MIN(E{row}:F{row})", fmt=FMT_MONEY,
              box=True, bold=True)
        _cell(ws, row, 8, source, wrap=True)
        _cell(ws, row, 9, note, wrap=True)
    _cell(ws, R_SPR_NOTE, 2,
          "Параметры приводятся по убыванию размаха: порядок задан в файле данных, "
          "check проверяет фактическое убывание после пересчета. У строки сдвига ставки "
          "капитализации стоит пометка «граница в отчете не приведена».",
          wrap=True, italic=True)

    # --- 10. чувствительность: доходный подход --------------------------
    _title(ws, R_SEN_TITLE,
           "10. Чувствительность стоимости ОКС по доходному подходу "
           "(ставка капитализации × загрузка)")
    _sen_table(ws, cm, data, R_SEN_FIRST, header_row=R_SEN_HEAD,
               value_kind="income", area=area, coef=coef)
    _cell(ws, R_SEN_NOTE, 2,
          "Строки — ставка капитализации от сдвига вниз до сдвига вверх с шагом в половину "
          "сдвига; столбцы — загрузка от нижней границы до верхней через базовое значение. "
          "Строки и столбцы не повторяются, в ячейках формулы.",
          wrap=True, italic=True)

    # --- 11. чувствительность: согласованная стоимость ------------------
    _title(ws, R_SEN2_TITLE,
           "11. Чувствительность согласованной стоимости при весах отчета")
    _sen_table(ws, cm, data, R_SEN2_FIRST, header_row=R_SEN2_HEAD,
               value_kind="total", area=area, coef=coef)
    _cell(ws, R_SEN2_NOTE, 2,
          "Согласованная стоимость считается от той же таблицы доходного подхода при весах "
          "отчета и шаге округления; затратный подход с весом 0 итог не меняет.",
          wrap=True, italic=True)

    # --- 12. примечания -------------------------------------------------
    _title(ws, R_NOTES_TITLE, "12. Примечания к листу")
    notes = [
        "Сценарий выбирается одной ячейкой D4: 1 — неблагоприятный, 2 — базовый, "
        "3 — благоприятный. Значения активного сценария берутся формулой ВЫБОР по номеру "
        "из этой ячейки.",
        "Сценарии различаются загрузкой и уровнем операционных расходов. Ставка аренды, "
        "ставка капитализации, доля участка и веса во всех сценариях равны значениям отчета.",
        "Отчетные границы (раздел 1) и сдвиг ставки капитализации (раздел 2) показаны "
        "раздельно; рыночный интервал ставки капитализации в сценарий не вводится.",
        "Исходный расчет не меняется: лист «Сценарии» только ссылается формулами на "
        "числовые ячейки листов «Вход», «Аренда» и «Расчет».",
        "Сверка якорей считается прямым вычитанием; подгонять ее прибавлением разности "
        "или ссылкой на ячейку расчетного файла вместо расчета запрещено.",
        "Пересчет книги выполняется только командой recalc навыка scenarii с путем к "
        "программе пересчета; прямой вызов программы пересчета запрещен.",
        "Перед серией правок сохраняется копия расчетного файла с датой в имени (команда "
        "backup). Входы правятся только в ячейках с заливкой, формулы не правятся.",
    ]
    for index, text in enumerate(notes):
        _cell(ws, R_NOTES_FIRST + index, 1, f"{index + 1}.", fmt=FMT_INT, align="center")
        _cell(ws, R_NOTES_FIRST + index, 2, text, wrap=True)

    _decorate(ws, data)


# ---------------------------------------------------------------------------
# Оформление листа
# ---------------------------------------------------------------------------

_NAVY = "1F3864"
_BLUE = "2E5496"
_PALE = "E9EFF9"
_BAND = "F7FAFD"
_INPUT = "FFF2CC"
_GREY = "667085"
_INK = "1F1F1F"
_LINE = "BFBFBF"
_HEAD_LINE = "8EA9DB"

_SECTIONS = [
    (8, 10, 12, 13, 14),
    (16, 18, 22, 23, 23),
    (25, 27, 35, 36, 36),
    (38, 40, 49, None, None),
    (51, 53, 67, None, None),
    (69, 71, 77, 78, 78),
    (85, 87, 89, 90, 90),
    (92, 94, 103, 104, 104),
    (105, 107, 110, 111, 111),
    (113, 115, 119, 120, 120),
    (122, 124, 128, 129, 129),
]

_KINDS = {
    8: ["num", "text", "unit", "coef", "coef", "coef", "text", "center", "center", "hint"],
    16: ["num", "text", "unit", "cap", "text", "center", "hint"],
    25: ["num", "text", "weight", "weight", "weight", "text", "hint"],
    38: ["num", "text", "unit", "weight", "hint"],
    51: ["num", "text", "unit", "num2", "hint", "center", "hint"],
    69: ["num", "text", "money", "weight", "money", "hint"],
    85: ["num", "text", "money", "money", "money", "money", "center"],
    92: ["num", "text", "num2", "num2", "num2", "hint"],
    105: ["num", "text", "coef", "coef", "money", "money", "money", "text", "hint"],
}
_KINDS_DEFAULT = ["num", "text", "num2", "num2", "num2"]
_WIDTHS = {"A": 4.5, "B": 48, "C": 16, "D": 17, "E": 21, "F": 26,
           "G": 26, "H": 22, "I": 30, "J": 40}


def _decorate(ws, data: dict) -> None:
    """Единое оформление: шапка, полосы разделов, зебра, рамки, печать."""
    for name, width in _WIDTHS.items():
        ws.column_dimensions[name].width = width

    for row in range(1, 139):
        for col in range(1, 11):
            cell = ws.cell(row=row, column=col)
            cell.font = Font(name="Calibri", size=11)
            cell.fill = PatternFill()
            cell.border = Border()
            cell.alignment = Alignment(vertical="top")

    for coord, fill, size in (("A1", _NAVY, 15), ("A2", _BLUE, 8.5)):
        cell = ws[coord]
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.font = Font(name="Calibri", size=size, bold=(coord == "A1"),
                         color="FFFFFF")
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.merge_cells("A3:J3")
    ws["A3"] = ("Желтая ячейка — значение, которое можно править (номер сценария, "
                "границы, сдвиг ставки).   Синяя — расчет по формулам.   Серая — "
                "ссылка на лист «Вход» и пояснение.   Итоги сверяются с листом "
                "«Согласование».")
    ws["A3"].font = Font(name="Calibri", size=8, color=_GREY)
    ws["A3"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 30
    ws.row_dimensions[3].height = 24

    ws.merge_cells("E4:J4")
    for row, height in ((4, 36), (5, 32), (6, 32)):
        ws.row_dimensions[row].height = height
    ws["B4"].font = Font(name="Calibri", size=9.5, bold=True, color=_NAVY)
    ws["B4"].alignment = Alignment(vertical="center", wrap_text=True)
    ws["D4"].font = Font(name="Calibri", size=12, bold=True, color=_NAVY)
    ws["D4"].fill = PatternFill("solid", fgColor=_INPUT)
    ws["D4"].border = Border(left=Side(style="thin", color=_LINE),
                             right=Side(style="thin", color=_LINE),
                             top=Side(style="thin", color=_LINE),
                             bottom=Side(style="thin", color=_LINE))
    ws["D4"].alignment = Alignment(horizontal="center", vertical="center")
    ws["E4"].font = Font(name="Calibri", size=8.5, italic=True, color="595959")
    ws["E4"].alignment = Alignment(vertical="center", wrap_text=True)
    for row, fmt in ((5, "0.0"), (6, "#,##0")):
        ws[f"B{row}"].font = Font(name="Calibri", size=9.5, color=_INK)
        ws[f"B{row}"].alignment = Alignment(vertical="center", wrap_text=True)
        ws[f"D{row}"].font = Font(name="Calibri", size=9.5, bold=True, color=_NAVY)
        ws[f"D{row}"].border = Border(left=Side(style="thin", color=_LINE),
                                      right=Side(style="thin", color=_LINE),
                                      top=Side(style="thin", color=_LINE),
                                      bottom=Side(style="thin", color=_LINE))
        ws[f"D{row}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"D{row}"].number_format = fmt
    ws["D5"].fill = PatternFill("solid", fgColor=_INPUT)

    inputs = {"D4", "D5", "D10", "F10", "D11", "F11", "D12", "F12", "D19"}

    for title_row, first, last, note_first, note_last in _SECTIONS:
        ws.row_dimensions[title_row].height = 20
        for col in range(1, 11):
            cell = ws.cell(row=title_row, column=col)
            cell.fill = PatternFill("solid", fgColor=_PALE)
            cell.border = Border(top=Side(style="thin", color=_HEAD_LINE),
                                 bottom=Side(style="thin", color=_HEAD_LINE))
        cell = ws.cell(row=title_row, column=1)
        cell.font = Font(name="Calibri", size=9.5, bold=True, color=_NAVY)
        cell.alignment = Alignment(horizontal="left", vertical="center")

        kinds = _KINDS.get(title_row, _KINDS_DEFAULT)
        head_row = title_row + 1
        if head_row < first:
            ws.row_dimensions[head_row].height = 32
            for col in range(1, len(kinds) + 1):
                cell = ws.cell(row=head_row, column=col)
                cell.fill = PatternFill("solid", fgColor=_NAVY)
                cell.font = Font(name="Calibri", size=8.5, bold=True, color="FFFFFF")
                cell.border = Border(left=Side(style="thin", color=_HEAD_LINE),
                                     right=Side(style="thin", color=_HEAD_LINE),
                                     top=Side(style="thin", color=_HEAD_LINE),
                                     bottom=Side(style="thin", color=_HEAD_LINE))
                cell.alignment = Alignment(horizontal="center", vertical="center",
                                           wrap_text=True)

        for index, row in enumerate(range(first, last + 1)):
            band = _BAND if index % 2 else None
            total = (title_row == 69 and row == 77) or (title_row == 92 and row == 103)
            for col in range(1, len(kinds) + 1):
                cell = ws.cell(row=row, column=col)
                kind = kinds[col - 1]
                fill = _PALE if total else band
                size, color = 9, _INK
                horizontal, fmt = "left", None
                if kind == "num":
                    size, color, horizontal, fmt = 8, _GREY, "center", "0"
                elif kind == "unit":
                    size, color, horizontal = 8.5, _GREY, "center"
                elif kind == "hint":
                    size, color = 8, _GREY
                elif kind == "center":
                    horizontal = "center"
                elif kind in ("money", "num2"):
                    horizontal, fmt = "right", "#,##0"
                elif kind == "coef":
                    horizontal, fmt = "right", "0.00"
                elif kind == "cap":
                    horizontal, fmt = "right", "0.000"
                elif kind == "weight":
                    horizontal, fmt = "right", "0.000"
                cell.font = Font(name="Calibri", size=size, color=color, bold=total)
                cell.border = Border(left=Side(style="thin", color=_LINE),
                                     right=Side(style="thin", color=_LINE),
                                     top=Side(style="thin", color=_LINE),
                                     bottom=Side(style="thin", color=_LINE))
                cell.alignment = Alignment(horizontal=horizontal, vertical="center",
                                           wrap_text=True)
                if fill:
                    cell.fill = PatternFill("solid", fgColor=fill)
                if cell.coordinate in inputs:
                    cell.fill = PatternFill("solid", fgColor=_INPUT)
                    cell.font = Font(name="Calibri", size=9.5, bold=True, color=_NAVY)

        for row in (range(note_first, note_last + 1) if note_first else ()):
            ws.row_dimensions[row].height = 30
            if not any(m.min_row == row and m.min_col == 2 and m.max_col == 10
                       for m in ws.merged_cells.ranges):
                ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=10)
            cell = ws.cell(row=row, column=2)
            cell.font = Font(name="Calibri", size=8.5, color="595959")
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # раздел 12 — примечания
    ws.row_dimensions[131].height = 20
    for col in range(1, 11):
        cell = ws.cell(row=131, column=col)
        cell.fill = PatternFill("solid", fgColor=_PALE)
        cell.border = Border(top=Side(style="thin", color=_HEAD_LINE),
                             bottom=Side(style="thin", color=_HEAD_LINE))
    ws["A131"].font = Font(name="Calibri", size=9.5, bold=True, color=_NAVY)
    ws["A131"].alignment = Alignment(horizontal="left", vertical="center")
    for row in range(132, 139):
        ws.row_dimensions[row].height = 28
        if not any(m.min_row == row and m.min_col == 2 and m.max_col == 10
                   for m in ws.merged_cells.ranges):
            ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=10)
        ws[f"A{row}"].font = Font(name="Calibri", size=8, color=_GREY)
        ws[f"A{row}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"B{row}"].font = Font(name="Calibri", size=8.5, color="595959")
        ws[f"B{row}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # высота строк по длине текста
    merged = {(m.min_row, m.min_col): (m.max_row, m.max_col)
              for m in ws.merged_cells.ranges}
    for row in range(4, 139):
        lines = 1
        for col in range(1, 11):
            value = ws.cell(row=row, column=col).value
            if not isinstance(value, str) or value.startswith("="):
                continue
            r2, c2 = merged.get((row, col), (row, col))
            width = sum(_WIDTHS[get_column_letter(c)] for c in range(col, c2 + 1))
            chars = max(10, int(width * 1.08))
            lines = max(lines, sum(max(1, -(-len(p) // chars)) for p in value.split("\n")))
        if lines > 1:
            current = ws.row_dimensions[row].height or 0
            ws.row_dimensions[row].height = max(current, min(72, 11.5 * lines + 6))

    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.sheet_view.zoomScaleNormal = 90
    ws.freeze_panes = "C5"
    ws.sheet_properties.tabColor = _BLUE
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.45
    ws.page_margins.bottom = 0.45
    ws.oddFooter.center.text = f"{data['meta'].get('footer', 'Сценарный расчет')} &A Стр. &P из &N"
    ws.print_title_rows = "$1:$3"


def _sen_table(ws, cm: CalcMap, data: dict, first_row: int, *,
               header_row: int, value_kind: str, area: str, coef: str) -> None:
    """Таблица чувствительности: строки — сдвиг ставки, столбцы — загрузка."""
    offsets = [float(x) for x in data["sensitivity"]["cap_steps"]]
    _cell(ws, header_row, 2, "Ставка капитализации ↓ / Загрузка →", bold=True,
          fill=HEAD_FILL, box=True, wrap=True, align="center")
    load_cells = {
        "lower": f"$D${R_B_LOAD}",
        "base": f"$E${R_B_LOAD}",
        "upper": f"$F${R_B_LOAD}",
    }
    for index, key in enumerate(data["sensitivity"]["loading_cols"]):
        _cell(ws, header_row, 3 + index, f"={load_cells[key]}", fmt=FMT_COEF,
              bold=True, fill=HEAD_FILL, box=True, align="center")

    def cap_formula(offset: float) -> str:
        if offset == -1.0:
            return f"=$D${R_CAP_DOWN}"
        if offset == -0.5:
            return f"=$D${R_CAP_DOWN}+$D${R_CAP_HALF}"
        if offset == 0.0:
            return f"=$D${R_CAP_BASE}"
        if offset == 0.5:
            return f"=$D${R_CAP_UP}-$D${R_CAP_HALF}"
        if offset == 1.0:
            return f"=$D${R_CAP_UP}"
        raise SystemExit(f"Шаг чувствительности {offset} не поддержан: нужны -1, -0,5, 0, 0,5, 1.")

    for index, offset in enumerate(offsets):
        row = first_row + index
        _cell(ws, row, 2, cap_formula(offset), fmt=FMT_CAP, box=True, align="center")
        for col_index, key in enumerate(data["sensitivity"]["loading_cols"]):
            col = get_column_letter(3 + col_index)
            load = f"{col}${header_row}"
            if value_kind == "income":
                formula = "=" + oks_expr(area, coef, f"$E${R_B_RENT}", load,
                                         f"$E${R_B_OPEX}", f"$B{row}", f"$D${R_SC_SHARE}")
            else:
                income_row = R_SEN_FIRST + index
                formula = (
                    f"=ROUND((ROUND({col}{income_row}*$D${R_SC_WINC},0)"
                    f"+ROUND($D${R_TOT_COMP}*$D${R_SC_WCOMP},0))"
                    f"/$D${R_SC_STEP},0)*$D${R_SC_STEP}"
                )
            _cell(ws, row, 3 + col_index, formula, fmt=FMT_MONEY, box=True)


# ---------------------------------------------------------------------------
# Команды
# ---------------------------------------------------------------------------

def load_data(path: Path) -> dict:
    if not path.exists():
        raise SystemExit(f"Файл данных не найден: {path}")
    return json.loads(path.read_text(encoding="utf-8"))


def default_book(data: dict) -> Path:
    return Path(data["meta"]["calc_file"])


def command_backup(book: Path, out_dir: Path | None = None) -> int:
    if not book.exists():
        raise SystemExit(f"Расчетный файл не найден: {book}")
    out_dir = out_dir or book.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    stamp = date.today().strftime("%Y-%m-%d")
    target = out_dir / f"{book.stem}_{stamp}{book.suffix}"
    counter = 1
    while target.exists():
        counter += 1
        target = out_dir / f"{book.stem}_{stamp}_{counter}{book.suffix}"
    if target.resolve() == book.resolve():
        raise SystemExit("Копия совпадает с исходным файлом — укажите другой каталог.")
    shutil.copy2(book, target)
    print(f"копия расчетного файла: {target}")
    return 0


def command_build(book: Path, data: dict) -> int:
    if not book.exists():
        raise SystemExit(f"Расчетный файл не найден: {book}")
    wb = load_workbook(book)
    cm = CalcMap(wb, data)
    cm.report()
    sheet = data["meta"]["sheet"]
    if sheet in wb.sheetnames:
        del wb[sheet]
    ws = wb.create_sheet(sheet)
    write_sheet(wb, ws, cm, data)
    wb.calculation.fullCalcOnLoad = True
    wb.save(book)
    print(f"лист «{sheet}» записан: {book}")
    print(f"  переключатель: D{R_SWITCH}; модель доходного подхода: D{R_INC_AREA}:D{R_INC_OKS};"
          f" согласование: C{R_REC_COMP}:E{R_REC_TOTAL}; сверка якорей: E{R_ANC_INCOME}:G{R_ANC_TOTAL}")
    print("  дальше: команда recalc (с путем к программе пересчета), затем команда check")
    return 0


def resolve_soffice(explicit: str | None) -> str:
    """Путь к программе пересчета: аргумент, переменная среды или PATH."""
    value = explicit or os.environ.get("SCENARII_SOFFICE") or os.environ.get("SOFFICE_PATH")
    if value:
        if Path(value).exists():
            return str(Path(value))
        found = shutil.which(value)
        if found:
            return found
        raise SystemExit(f"Программа пересчета не найдена по пути: {value}")
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            print(f"  программа пересчета: {found}")
            return found
    raise SystemExit(
        "Программа пересчета не найдена. Укажите путь аргументом --soffice \"<путь>\" "
        "или переменной среды SCENARII_SOFFICE. Прямой вызов программы пересчета запрещен."
    )


def recalc_workdir(book: Path) -> Path:
    """Каталог профиля пересчета: SCENARII_LO_DIR, системный temp, иначе рядом с книгой."""
    override = os.environ.get("SCENARII_LO_DIR")
    if override:
        base = Path(override)
        base.mkdir(parents=True, exist_ok=True)
        return base
    try:
        return Path(tempfile.mkdtemp(prefix="scenarii_lo_"))
    except OSError:
        base = book.parent / ".scenarii_lo"
        shutil.rmtree(base, ignore_errors=True)
        base.mkdir(parents=True, exist_ok=True)
        return base


def _write_lo_profile(profile: Path) -> None:
    user = profile / "user"
    user.mkdir(parents=True, exist_ok=True)
    xml = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
 <item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
 <item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
"""
    (user / "registrymodifications.xcu").write_text(xml, encoding="utf-8")


def command_recalc(book: Path, soffice: str, timeout: int = 240) -> int:
    if not book.exists():
        raise SystemExit(f"Расчетный файл не найден: {book}")
    book = book.resolve()
    tmpdir = recalc_workdir(book)
    try:
        profile = tmpdir / "profile"
        _write_lo_profile(profile)
        outdir = tmpdir / "out"
        outdir.mkdir(exist_ok=True)
        cmd = [
            soffice,
            f"-env:UserInstallation={profile.resolve().as_uri()}",
            "--headless",
            "--convert-to", "xlsx:Calc Office Open XML",
            "--outdir", str(outdir),
            str(book),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                              errors="replace", timeout=timeout)
        if proc.returncode != 0:
            raise SystemExit(
                f"Пересчет вернул {proc.returncode} (рабочий каталог {tmpdir}):\n"
                f"{proc.stdout}\n{proc.stderr}\n"
                "Если путь к профилю содержит не-латинские символы и пересчет падает, "
                "задайте каталог с латинским путем переменной среды SCENARII_LO_DIR."
            )
        produced = outdir / book.name
        if not produced.exists():
            candidates = sorted(outdir.glob("*.xlsx"))
            if not candidates:
                raise SystemExit(f"Пересчет не создал файл:\n{proc.stdout}\n{proc.stderr}")
            produced = candidates[0]
        shutil.copy2(produced, book)
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)
    print(f"пересчитано: {book}")
    return 0


# ---------------------------------------------------------------------------
# Проверка
# ---------------------------------------------------------------------------

REF_RE = re.compile(
    r"(?:(?:'(?P<qsheet>[^']+)'|(?P<sheet>[A-Za-zА-Яа-яЁё_][A-Za-zА-Яа-яЁё0-9_ ]*))!)?"
    r"\$?(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)(?::\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+))?"
)


def iter_refs(formula: str, default_sheet: str, limit: int = 400) -> Iterable[tuple[str, str]]:
    """Ссылки формулы: (лист, адрес) с раскрытием небольших диапазонов."""
    count = 0
    for match in REF_RE.finditer(formula):
        sheet = match.group("qsheet") or match.group("sheet") or default_sheet
        c1, r1 = match.group("c1"), int(match.group("r1"))
        c2, r2 = match.group("c2"), match.group("r2")
        if c2 is None:
            yield sheet, f"{c1}{r1}"
            count += 1
            continue
        col1, col2 = _col_index(c1), _col_index(c2)
        if abs(col2 - col1) * abs(int(r2) - r1) > 400:
            continue
        for row in range(min(r1, int(r2)), max(r1, int(r2)) + 1):
            for col in range(min(col1, col2), max(col1, col2) + 1):
                yield sheet, f"{get_column_letter(col)}{row}"
                count += 1
        if count > limit:
            return


def latest_backup(book: Path) -> Path | None:
    pattern = re.compile(re.escape(book.stem) + r"_\d{4}-\d{2}-\d{2}(?:_\d+)?")
    candidates = [
        path
        for path in book.parent.glob(book.stem + "_*" + book.suffix)
        if pattern.fullmatch(path.stem)
    ]
    if not candidates:
        return None
    candidates.sort(key=lambda path: path.stat().st_mtime)
    return candidates[-1]


def command_check(book: Path, data: dict, backup: Path | None = None) -> int:
    problems: list[str] = []
    notes: list[str] = []
    if not book.exists():
        raise SystemExit(f"Расчетный файл не найден: {book}")
    wb = load_workbook(book)
    wbv = load_workbook(book, data_only=True)
    sheet = data["meta"]["sheet"]
    print(f"проверка: {book}")
    if sheet not in wb.sheetnames:
        print(f"лист «{sheet}»: НЕТ — выполните build")
        return 1
    ws = wb[sheet]
    wsv = wbv[sheet]
    print(f"лист «{sheet}»: есть; листы книги: {', '.join(wb.sheetnames)}")

    cm = CalcMap(wb, data)
    cm.report()

    # 1. исходные листы не изменены
    backup = backup or latest_backup(book)
    if backup and backup.exists():
        bw = load_workbook(backup)
        others = [name for name in wb.sheetnames if name != sheet]
        backup_others = [name for name in bw.sheetnames if name != sheet]
        if sorted(others) != sorted(backup_others):
            problems.append(
                f"состав исходных листов изменился: {bw.sheetnames} → {wb.sheetnames}"
            )
        diffs: list[str] = []
        total = 0
        for name in others:
            if name not in bw.sheetnames:
                continue
            current, original = wb[name], bw[name]
            rows = max(current.max_row, original.max_row)
            cols = max(current.max_column, original.max_column)
            for row in range(1, rows + 1):
                for col in range(1, cols + 1):
                    if current.cell(row=row, column=col).value != original.cell(
                        row=row, column=col).value:
                        total += 1
                        if len(diffs) < 5:
                            diffs.append(
                                f"«{name}»!{get_column_letter(col)}{row}: "
                                f"{original.cell(row=row, column=col).value!r} → "
                                f"{current.cell(row=row, column=col).value!r}"
                            )
        if total:
            problems.append(f"исходные листы изменены в {total} ячейках: " + "; ".join(diffs))
        else:
            print(f"исходные листы: не изменены (сверено с копией {backup.name})")
    else:
        notes.append(
            "копии расчетного файла нет: выполните backup, иначе изменение исходных "
            "листов не проверить"
        )

    # 2. пересчитана ли книга
    if wsv[f"D{R_INC_OKS}"].value is None:
        problems.append(
            "в книге нет вычисленных значений листа: выполните recalc, затем check"
        )

    # 3. числа в расчетных ячейках
    for row in ws.iter_rows():
        for cell in row:
            value = cell.value
            if isinstance(value, bool) or not isinstance(value, (int, float)):
                continue
            if get_column_letter(cell.column) == "A" or cell.coordinate in INPUT_CELLS:
                continue
            problems.append(
                f"{cell.coordinate}: число {value!r} в расчетной ячейке — нужна формула"
            )

    # 4. формулы модели и ссылки на расчетный файл
    for row in MODEL_ROWS:
        coord = f"D{row}"
        formula = ws[coord].value
        if not (isinstance(formula, str) and formula.startswith("=")):
            problems.append(f"{coord}: нет формулы")
            continue
        for target_sheet, address in iter_refs(formula, sheet):
            if target_sheet == data["anchors"]["total"]["sheet"] and address not in ALLOWED_CALC_REFS:
                problems.append(
                    f"{coord}: ссылка на «{target_sheet}»!{address} — модель должна считать, "
                    "а не подставлять результат расчетного файла"
                )
    for coord in REC_FORMULA_CELLS:
        formula = ws[coord].value
        if not (isinstance(formula, str) and formula.startswith("=")):
            problems.append(f"{coord}: нет формулы в таблице согласования")
    for row in (R_ANC_INCOME, R_ANC_COMP, R_ANC_TOTAL):
        for col in ("C", "D"):
            formula = ws[f"{col}{row}"].value
            if not (isinstance(formula, str) and formula.startswith("=")):
                problems.append(f"{col}{row}: нет формулы сверки якоря")

    # 5. ВЫБОР по переключателю
    for row in range(R_ACT_LOAD, R_ACT_STEP + 1):
        formula = ws[f"D{row}"].value
        compact = str(formula).replace(" ", "") if formula is not None else ""
        if "CHOOSE($D$" not in compact:
            problems.append(
                f"D{row}: значение активного сценария должно браться формулой ВЫБОР "
                f"по ячейке D{R_SWITCH}"
            )

    # 5а. сценарии различаются только загрузкой и расходами
    names = data["switch"]["names"]
    for index, name in enumerate(names):
        cell = f"{get_column_letter(3 + index)}{R_SCEN_HEAD}"
        expected = f"{index + 1} — {name}"
        if norm(ws[cell].value) != norm(expected):
            problems.append(f"{cell}: заголовок сценария «{ws[cell].value}» вместо «{expected}»")

    input_ws = wbv[cm.input_sheet]

    def input_value(role: str) -> float | None:
        return as_number(input_ws.cell(row=cm.input_row(role), column=6).value)

    for row, role, label in (
        (R_SC_RENT, None, "ставка аренды"),
        (R_SC_CAP, "cap_rate", "ставка капитализации"),
        (R_SC_SHARE, "land_share", "доля земельного участка"),
        (R_SC_WCOMP, "w_comp", "вес сравнительного подхода"),
        (R_SC_WINC, "w_inc", "вес доходного подхода"),
        (R_SC_WCOST, "w_cost", "вес затратного подхода"),
    ):
        values = [as_number(wsv[f"{col}{row}"].value) for col in "CDE"]
        if any(value is None for value in values):
            problems.append(f"строка {row}: сценарные значения не посчитаны")
            continue
        if max(values) - min(values) > 1e-9:
            problems.append(
                f"строка {row}: сценарии различаются по показателю «{label}» ({values}); "
                "различие допустимо только по загрузке и операционным расходам"
            )
        expected = (as_number(input_ws[cm.controls["rate"]["cell"]].value)
                    if role is None else input_value(role))
        if expected is not None and abs(values[0] - expected) > 1e-9:
            problems.append(
                f"строка {row}: «{label}» в сценарии {values[0]} не совпадает со значением "
                f"расчетного файла {expected}"
            )

    steps = [as_number(wsv[f"{col}{R_SC_STEP}"].value) for col in "CDE"]
    step_cell = cm.controls["step"]["cell"]
    step_value = as_number(input_ws[step_cell].value)
    if any(value is None for value in steps):
        problems.append(f"строка {R_SC_STEP}: шаг округления не посчитан")
    elif max(steps) - min(steps) > 1e-9:
        problems.append(f"строка {R_SC_STEP}: шаг округления различается по сценариям ({steps})")
    elif step_value is not None and abs(steps[0] - step_value) > 1e-9:
        problems.append(
            f"строка {R_SC_STEP}: шаг {steps[0]} не равен шагу расчетного файла {step_value}"
        )

    # 5б. направление сценариев: загрузка растет, расходы падают
    loads = [as_number(wsv[f"{col}{R_SC_LOAD}"].value) for col in "CDE"]
    opexes = [as_number(wsv[f"{col}{R_SC_OPEX}"].value) for col in "CDE"]
    if any(value is None for value in loads + opexes):
        problems.append("строки загрузки и операционных расходов не посчитаны")
    else:
        if not (loads[0] < loads[2]):
            problems.append(
                f"строка {R_SC_LOAD}: у неблагоприятного сценария загрузка {loads[0]} "
                f"не ниже, чем у благоприятного {loads[2]}"
            )
        if not (opexes[0] > opexes[2]):
            problems.append(
                f"строка {R_SC_OPEX}: у неблагоприятного сценария расходы {opexes[0]} "
                f"не выше, чем у благоприятного {opexes[2]}"
            )
        if not (loads[0] < loads[1] < loads[2]):
            problems.append(f"строка {R_SC_LOAD}: базовое значение {loads[1]} не между границами")
        if not (opexes[0] > opexes[1] > opexes[2]):
            problems.append(f"строка {R_SC_OPEX}: базовое значение {opexes[1]} не между границами")
        if len({round(value, 9) for value in loads}) < 2:
            problems.append("сценарии не различаются загрузкой: сценарий совпадает с базовым")
        if len({round(value, 9) for value in opexes}) < 2:
            problems.append("сценарии не различаются операционными расходами")

    # 5в. отчетные границы совпадают с файлом данных, базовые — формулы от «Вход»
    for row, key in ((R_B_LOAD, "loading"), (R_B_OPEX, "opex")):
        spec = data["bounds"][key]
        for col, side in (("D", "lower"), ("F", "upper")):
            value = as_number(ws[f"{col}{row}"].value)
            expected = float(spec[side])
            if value is None:
                problems.append(f"{col}{row}: граница «{key}» должна быть числом")
            elif abs(value - expected) > 1e-9:
                problems.append(
                    f"{col}{row}: граница «{key}» {value} не равна значению файла данных "
                    f"{expected}"
                )
        base_formula = ws[f"E{row}"].value
        if not (isinstance(base_formula, str) and base_formula.startswith("=")):
            problems.append(f"E{row}: базовое значение «{key}» должно быть формулой от «Вход»")

    # 5г. сверка якорей целиком формулами
    for row in (R_ANC_INCOME, R_ANC_COMP, R_ANC_TOTAL):
        for col in ("E", "F", "G"):
            formula = ws[f"{col}{row}"].value
            if not (isinstance(formula, str) and formula.startswith("=")):
                problems.append(f"{col}{row}: сверка якоря должна считаться формулой")

    # 6. ссылки на пустые ячейки
    empty: list[str] = []
    for row in ws.iter_rows():
        for cell in row:
            formula = cell.value
            if not (isinstance(formula, str) and formula.startswith("=")):
                continue
            for target_sheet, address in iter_refs(formula, sheet):
                if target_sheet not in wbv.sheetnames:
                    continue
                if wbv[target_sheet][address].value is None:
                    empty.append(f"{cell.coordinate} → «{target_sheet}»!{address}")
                    break
    if empty:
        problems.append("ссылки на пустые ячейки: " + "; ".join(sorted(set(empty))[:8]))

    # 7. источники границ и сдвиг
    for row, key in ((R_B_LOAD, "loading"), (R_B_OPEX, "opex"), (R_B_RENT, "rent")):
        table = norm(ws[f"G{row}"].value)
        page = ws[f"H{row}"].value
        if not table:
            problems.append(f"G{row}: не указана таблица отчета для границ «{key}»")
        if not norm(page):
            problems.append(f"H{row}: не указана страница отчета для границ «{key}»")
    shift_note = norm(ws[f"G{R_CAP_SHIFT}"].value)
    if data["cap_shift"]["note"] not in shift_note:
        problems.append(
            f"G{R_CAP_SHIFT}: у сдвига ставки капитализации нет пометки "
            f"«{data['cap_shift']['note']}»"
        )

    # 8. таблицы чувствительности
    offsets = [float(x) for x in data["sensitivity"]["cap_steps"]]
    row_count = len(offsets)
    col_count = len(data["sensitivity"]["loading_cols"])
    caps = [wsv[f"B{R_SEN_FIRST + i}"].value for i in range(row_count)]
    loads = [wsv.cell(row=R_SEN_HEAD, column=3 + j).value for j in range(col_count)]
    if any(value is None for value in caps) or any(value is None for value in loads):
        problems.append("таблицы чувствительности не пересчитаны")
    else:
        if len({round(float(v), 6) for v in caps}) != row_count:
            problems.append(f"строки таблицы чувствительности повторяются: {caps}")
        if len({round(float(v), 6) for v in loads}) != col_count:
            problems.append(f"столбцы таблицы чувствительности повторяются: {loads}")
        if not (float(caps[0]) < float(caps[-1])):
            problems.append("строки таблицы чувствительности идут не от сдвига вниз к сдвигу вверх")
    for table_first in (R_SEN_FIRST, R_SEN2_FIRST):
        for index in range(row_count):
            for j in range(col_count):
                coord = f"{get_column_letter(3 + j)}{table_first + index}"
                formula = ws[coord].value
                if not (isinstance(formula, str) and formula.startswith("=")):
                    problems.append(f"{coord}: в таблице чувствительности нет формулы")

    # таблицы чувствительности не выходят за отчетные границы
    load_low = as_number(ws[f"D{R_B_LOAD}"].value)
    load_high = as_number(ws[f"F{R_B_LOAD}"].value)
    cap_low = as_number(wsv[f"D{R_CAP_DOWN}"].value)
    cap_high = as_number(wsv[f"D{R_CAP_UP}"].value)
    if None not in (load_low, load_high, cap_low, cap_high):
        for head_row, first_row in ((R_SEN_HEAD, R_SEN_FIRST), (R_SEN2_HEAD, R_SEN2_FIRST)):
            for j in range(col_count):
                value = as_number(wsv.cell(row=head_row, column=3 + j).value)
                coord = f"{get_column_letter(3 + j)}{head_row}"
                if value is None:
                    problems.append(f"{coord}: загрузка в заголовке таблицы не посчитана")
                elif not (load_low - 1e-9 <= value <= load_high + 1e-9):
                    problems.append(
                        f"{coord}: загрузка {value} выходит за отчетные границы "
                        f"{load_low}–{load_high}"
                    )
            for index in range(row_count):
                value = as_number(wsv[f"B{first_row + index}"].value)
                coord = f"B{first_row + index}"
                if value is None:
                    problems.append(f"{coord}: ставка капитализации в таблице не посчитана")
                elif not (cap_low - 1e-9 <= value <= cap_high + 1e-9):
                    problems.append(
                        f"{coord}: ставка {value} выходит за пределы сдвига "
                        f"{cap_low}–{cap_high}"
                    )

    # 9. порядок размаха
    spreads = [wsv[f"G{R_SPR_FIRST + i}"].value for i in range(len(data["spread"]["order"]))]
    if any(value is None for value in spreads):
        problems.append("размах влияния не пересчитан")
    else:
        numbers = [float(value) for value in spreads]
        if any(numbers[i] < numbers[i + 1] - 0.5 for i in range(len(numbers) - 1)):
            order = ", ".join(
                f"{key}={value:,.0f}".replace(",", " ")
                for key, value in zip(data["spread"]["order"], numbers)
            )
            problems.append(
                "параметры в таблице размаха идут не по убыванию размаха "
                f"({order}): переставьте порядок в ключе spread.order файла "
                "data/scenarii.json и выполните build"
            )
        else:
            print("размах влияния: по убыванию — " + ", ".join(
                f"{key} {value:,.0f}".replace(",", " ")
                for key, value in zip(data["spread"]["order"], numbers)
            ))

    # 10. сверка якорей и итоги
    switch = wsv[f"D{R_SWITCH}"].value
    base = int(data["switch"]["base"])
    try:
        switch_int = int(round(float(switch)))
    except (TypeError, ValueError):
        switch_int = None
        problems.append(f"D{R_SWITCH}: переключатель должен быть числом 1, 2 или 3")
    if switch_int is not None and switch_int not in (1, 2, 3):
        problems.append(f"D{R_SWITCH}: переключатель вне набора 1, 2, 3 ({switch_int})")
    if switch_int != base:
        notes.append(
            f"переключатель стоит на сценарии {switch_int}: сверка якорей приводится "
            f"при базовом сценарии {base}"
        )
    else:
        for row in (R_ANC_INCOME, R_ANC_COMP, R_ANC_TOTAL):
            flag = wsv[f"G{row}"].value
            model = wsv[f"C{row}"].value
            calc = wsv[f"D{row}"].value
            diff = wsv[f"E{row}"].value
            if flag != "совпадает":
                problems.append(
                    f"G{row}: сверка якоря не пройдена (модель {model}, расчет {calc}, "
                    f"разность {diff})"
                )
            else:
                print(f"  якорь {row}: модель {model} = расчет {calc}, разность {diff}")
    for index, col in enumerate("CDE"):
        total = wsv[f"{col}{R_TOT_TOTAL}"].value
        if total is None:
            problems.append(f"{col}{R_TOT_TOTAL}: итог сценария {index + 1} не посчитан")
    if switch_int == base:
        pairs = [
            (f"D{R_INC_OKS}", f"D{R_TOT_OKS}"),
            (f"E{R_REC_TOTAL}", f"D{R_TOT_TOTAL}"),
        ]
        for active, base_cell in pairs:
            if wsv[active].value != wsv[base_cell].value:
                problems.append(
                    f"активный сценарий {active} не совпадает с базовым столбцом "
                    f"{base_cell}: {wsv[active].value} ≠ {wsv[base_cell].value}"
                )

    for note in notes:
        print(f"  примечание: {note}")
    if problems:
        print(f"ЗАМЕЧАНИЯ ({len(problems)}):")
        for problem in problems:
            print(f"  ! {problem}")
        return 1
    print(f"входных ячеек: {len(INPUT_CELLS)}; сценариев: 3; строк модели: {len(MODEL_ROWS)}")
    print("ПРОВЕРКА ПРОЙДЕНА")
    return 0


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="scenarii.py",
        description="Сценарный расчет по готовому расчетному файлу: лист «Сценарии».",
    )
    parser.add_argument("--data", default=str(DEFAULT_DATA),
                        help="файл данных навыка (по умолчанию data/scenarii.json)")
    sub = parser.add_subparsers(dest="command", required=True)

    def add_common(p):
        p.add_argument("--file", default=None, help="расчетный файл (по умолчанию из данных)")

    p_backup = sub.add_parser("backup", help="копия расчетного файла с датой в имени")
    add_common(p_backup)
    p_backup.add_argument("--out-dir", default=None, help="каталог копии")

    p_build = sub.add_parser("build", help="записать лист «Сценарии» формулами")
    add_common(p_build)

    p_recalc = sub.add_parser("recalc", help="пересчитать книгу штатной командой навыка")
    add_common(p_recalc)
    p_recalc.add_argument("--soffice", default=None,
                          help="путь к программе пересчета (или SCENARII_SOFFICE)")
    p_recalc.add_argument("--timeout", type=int, default=240)

    p_check = sub.add_parser("check", help="проверить лист и неизменность расчета")
    add_common(p_check)
    p_check.add_argument("--backup", default=None,
                         help="копия расчетного файла для сверки исходных листов")

    args = parser.parse_args(argv)
    data = load_data(Path(args.data))
    book = Path(args.file) if args.file else default_book(data)

    if args.command == "backup":
        return command_backup(book, Path(args.out_dir) if args.out_dir else None)
    if args.command == "build":
        return command_build(book, data)
    if args.command == "recalc":
        return command_recalc(book, resolve_soffice(args.soffice), args.timeout)
    if args.command == "check":
        return command_check(book, data, Path(args.backup) if args.backup else None)
    parser.error("неизвестная команда")
    return 2


if __name__ == "__main__":
    sys.exit(main())
