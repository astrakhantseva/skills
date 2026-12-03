#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Общие пути и правила сверки навыка pereproverka.

Правила нормализации цитат не дублируются: навык берет их у `razbor-otcheta`,
которым отчет и разобран (`_common.norm`, `_common.flat`, `split_pages`,
`parse_md_tables`). Скрипты `razbor-otcheta` подключаются по соседнему пути
`.dsh/skills/razbor-otcheta/scripts`, потому что набор навыков переносится
целиком и раскладка папок сохраняется.

Ни один скрипт этого навыка ничего не записывает: журнал разбора не ведется,
снимки не создаются.
"""
from __future__ import annotations

import sys
from pathlib import Path

# Перепроверка не оставляет следов: кэш байткода рядом с навыком не создается.
sys.dont_write_bytecode = True

HERE = Path(__file__).resolve().parent
RAZBOR_SCRIPTS = HERE.parent.parent / "razbor-otcheta" / "scripts"

if not (RAZBOR_SCRIPTS / "_common.py").is_file():
    print(
        f"Нет навыка razbor-otcheta рядом: ожидался файл {RAZBOR_SCRIPTS / '_common.py'}.\n"
        "Правила сверки цитат берутся из него; набор навыков ставится целиком.",
        file=sys.stderr,
    )
    raise SystemExit(2)

if str(RAZBOR_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(RAZBOR_SCRIPTS))

import _common as C  # noqa: E402

setup = C.setup
rel = C.rel
norm = C.norm
flat = C.flat
split_pages = C.split_pages
parse_md_tables = C.parse_md_tables
parse_pages = C.parse_pages
compress_pages = C.compress_pages
md_table = C.md_table

PDF = C.PDF
RESULTS = C.RESULTS
REPORT_MD = C.REPORT_MD
OCR_MD = C.OCR_MD

# Страница без текстового слоя: знаков меньше порога (тот же порог у разбора).
MIN_CHARS = 50


def is_textless(text: str) -> bool:
    """Страница без текстового слоя: пусто или короче порога."""
    return len(norm(text)) < MIN_CHARS
