#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Шаг 2 перепроверки: страницы без текстового слоя и наличие снимков.

Только чтение: скрипт ничего не создает, не перезаписывает, не снимает страницы
и не ведет журнал. Для каждой страницы без текста печатается ожидаемое имя
снимка `<имя отчета>_сN.png`, есть ли он и есть ли страница в OCR-слое.

Ключи:
  --pdf            путь к отчету (по умолчанию Склад/Отчет.pdf)
  --snapshots-dir  папка снимков (по умолчанию Склад/Результаты)
  --prefix         начало имени снимка (по умолчанию имя файла отчета)
  --min-chars      порог: страница без текста, если знаков меньше (50)
  --ocr            OCR-слой для отметки распознанных страниц
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import fitz

# Перепроверка не оставляет следов: кэш байткода рядом с навыком не создается.
sys.dont_write_bytecode = True

from _shared import OCR_MD, PDF, RESULTS, compress_pages, md_table, rel, setup

# Вывод: перечень страниц без текста, годный для вставки в поручение субагенту.


def main() -> int:
    setup()
    ap = argparse.ArgumentParser(description="Страницы без текстового слоя и снимки")
    ap.add_argument("--pdf", default=str(PDF))
    ap.add_argument("--snapshots-dir", default=str(RESULTS))
    ap.add_argument("--prefix", default=None, help="начало имени снимка (по умолчанию имя файла отчета)")
    ap.add_argument("--min-chars", type=int, default=50)
    ap.add_argument("--ocr", default=str(OCR_MD))
    args = ap.parse_args()

    pdf = Path(args.pdf)
    if not pdf.is_file():
        print(f"Нет файла отчета: {rel(pdf)}", file=sys.stderr)
        return 2

    shots_dir = Path(args.snapshots_dir)
    prefix = args.prefix or pdf.stem

    doc = fitz.open(pdf)
    chars = [len(page.get_text("text").strip()) for page in doc]
    total = doc.page_count
    doc.close()

    textless = [i + 1 for i, n in enumerate(chars) if n < args.min_chars]
    ocr_pages: set[int] = set()
    ocr_path = Path(args.ocr)
    if ocr_path.is_file():
        import re

        ocr_pages = {int(m.group(1)) for m in re.finditer(r"^\[СТРАНИЦА\s+(\d+)\]", ocr_path.read_text(encoding="utf-8"), re.M)}

    rows = [["Страница", "Знаков", "Снимок", "Снимок есть", "OCR"]]
    missing: list[int] = []
    for p in textless:
        name = f"{prefix}_с{p}.png"
        exists = (shots_dir / name).is_file()
        if not exists:
            missing.append(p)
        rows.append([str(p), str(chars[p - 1]), name, "да" if exists else "НЕТ", "да" if p in ocr_pages else "нет"])

    print(f"Отчет: {rel(pdf)}; страниц: {total}; порог: {args.min_chars} знаков")
    print(f"Страниц без текстового слоя: {len(textless)} ({compress_pages(textless)})")
    if textless:
        have = [p for p in textless if p not in missing]
        print(f"Снимки есть: {len(have)}; снимков нет: {len(missing)} ({compress_pages(missing)})")
        if ocr_pages:
            print(f"В OCR-слое: {compress_pages([p for p in textless if p in ocr_pages])}")
        print()
        print(md_table(rows))
    else:
        print("Страниц без текста нет: перечень пуст, снимки для перепроверки не нужны.")

    extra = []
    if shots_dir.is_dir():
        for f in sorted(shots_dir.glob(f"{prefix}_с*.png")):
            tail = f.stem[len(prefix) + 2 :]
            if tail.isdigit() and int(tail) not in textless:
                extra.append(int(tail))
    if extra:
        print()
        print(
            "Снимки страниц с текстом (для перепроверки не нужны, сверка идет по тексту): "
            f"{compress_pages(extra)}"
        )

    print()
    if missing:
        print("Строки на страницах без снимка получат решение «не проверена», снимки не создаются.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
