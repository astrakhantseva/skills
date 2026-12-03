#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Шаг 1. Перепись отчета: страницы, вес, знаки на каждой странице, оглавление.

Печатает:
  - число страниц, вес файла, всего знаков текста;
  - есть ли оглавление (закладки PDF и текстовое «Содержание» с номерами страниц);
  - таблицу «страница — знаков — есть ли текст» по каждой странице.

Ключи:
  --pdf   путь к отчету (по умолчанию Склад/Отчет.pdf)
  --out   сохранить перепись в Markdown (файл создается только по прямой просьбе)
  --quiet без таблицы по страницам, только итог
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import fitz

from _common import PDF, compress_pages, journal, rel, ru_int, kb_mb, setup

TOC_TITLES = ("СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ")
LEADER_LINE = re.compile(r"[._·…]\s*[._·…]\s*[._·…]")
PAGE_NUMBER_TAIL = re.compile(r"\s+\d{1,3}\s*$")


def page_text(page: fitz.Page) -> str:
    return page.get_text("text").strip()


def text_toc(doc: fitz.Document) -> list[tuple[int, int]]:
    """Страницы с текстовым оглавлением и число строк с номером страницы."""
    found: list[tuple[int, int]] = []
    for i in range(min(20, doc.page_count)):
        lines = [l.strip() for l in page_text(doc[i]).splitlines() if l.strip()]
        if not lines:
            continue
        head = " ".join(lines[:3]).upper()
        if not any(t in head for t in TOC_TITLES):
            continue
        entries = 0
        for line in lines:
            has_leader = bool(LEADER_LINE.search(line))
            has_number = bool(PAGE_NUMBER_TAIL.search(line))
            if has_leader and has_number:
                entries += 1
        if entries:
            found.append((i + 1, entries))
    return found


def pdf_bookmarks(doc: fitz.Document) -> list[tuple[int, str]]:
    return [(int(item[2]), str(item[1])) for item in doc.get_toc()]


def main() -> int:
    setup()
    ap = argparse.ArgumentParser(description="Перепись отчета об оценке")
    ap.add_argument("--pdf", default=str(PDF))
    ap.add_argument("--out", default=None, help="файл Markdown для переписи")
    ap.add_argument("--quiet", action="store_true", help="без таблицы по страницам")
    args = ap.parse_args()

    pdf_path = Path(args.pdf)
    if not pdf_path.exists():
        print(f"Нет файла отчета: {rel(pdf_path)}", file=sys.stderr)
        return 2

    doc = fitz.open(pdf_path)
    pages = [page_text(p) for p in doc]
    chars = [len(t) for t in pages]
    total = sum(chars)
    empty = [i + 1 for i, c in enumerate(chars) if c == 0]
    thin = [i + 1 for i, c in enumerate(chars) if 0 < c < 50]
    size = pdf_path.stat().st_size
    toc = text_toc(doc)
    marks = pdf_bookmarks(doc)

    print(f"Файл: {rel(pdf_path)}")
    print(f"Страниц: {doc.page_count}")
    print(f"Вес: {size} байт ({kb_mb(size)})")
    print(f"Знаков текста всего: {total} ({ru_int(total)})")
    if docs := [c for c in chars if c]:
        print(f"Знаков на странице: от {min(docs)} до {max(docs)}, в среднем {round(total / len(docs))}")
    if toc:
        where = ", ".join(f"стр. {p} — строк {n}" for p, n in toc)
        print(f"Оглавление: есть, текстовое ({where})")
    elif marks:
        print(f"Оглавление: закладки PDF — {len(marks)}; текстового оглавления с номерами страниц нет")
    else:
        print("Оглавление: нет ни закладок PDF, ни текстового оглавления")
    thin_all = sorted(set(empty) | set(thin))
    print(f"Страницы без текстового слоя (менее 50 знаков — снимки шага 5): "
          f"{len(thin_all)} ({', '.join(map(str, thin_all)) or '—'})")
    if empty:
        print(f"Из них совсем без текста (0 знаков): {len(empty)} ({', '.join(map(str, empty))})")

    if not args.quiet:
        print()
        print(f"{'Стр.':>5}  {'Знаков':>7}  Текст")
        for i, c in enumerate(chars, 1):
            print(f"{i:>5}  {c:>7}  {'есть' if c else 'нет'}")

    out_md: Path | None = None
    if args.out:
        out_md = Path(args.out)
        lines = [
            "# Перепись отчета",
            "",
            f"> Источник: `{rel(pdf_path)}`.",
            f"> Страниц: {doc.page_count}; вес: {ru_int(size)} байт ({kb_mb(size)}); "
            f"знаков: {ru_int(total)}.",
            f"> Оглавление: {'есть, ' + ', '.join(f'стр. {p}, строк {n}' for p, n in toc) if toc else 'нет текстового оглавления с номерами страниц'}.",
            f"> Страницы без текстового слоя (менее 50 знаков — снимки шага 5): "
            f"{compress_pages(thin_all)}.",
            f"> Из них совсем без текста (0 знаков): {compress_pages(empty)}.",
            "",
            "| Страница | Знаков | Текст |",
            "| --- | --- | --- |",
        ]
        lines += [f"| {i} | {c} | {'есть' if c else 'нет'} |" for i, c in enumerate(chars, 1)]
        out_md.parent.mkdir(parents=True, exist_ok=True)
        out_md.write_text("\n".join(lines) + "\n", encoding="utf-8")
        print(f"\nПерепись сохранена: {rel(out_md)}")

    journal(
        "1. Перепись",
        "01_stats.py",
        {"pdf": rel(pdf_path), "out": rel(out_md) if out_md else None},
        f"страниц {doc.page_count}, знаков {ru_int(total)}, "
        f"без текстового слоя {len(thin_all)}",
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
