#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Шаг 5. Снимки страниц без текстового слоя.

Страницы, где текста нет (или он короче порога), сохраняются картинками
`Склад/Результаты/<имя отчета>_сN.png`. Сведения с таких страниц в тексте
отмечаются словами «сверить по изображению», а распознанный текст лежит рядом
в `Отчет_текст_OCR.md` (шаг 5а).

Ключи:
  --pdf        путь к отчету (по умолчанию Склад/Отчет.pdf)
  --out-dir    папка снимков (по умолчанию Склад/Результаты)
  --min-chars  порог: страница без текста, если знаков меньше (по умолчанию 50)
  --dpi        разрешение снимка (по умолчанию 200; для таблиц читается 300)
  --pages      снять только эти страницы: «89,91-94» (в том числе страницы с текстом)
  --all        снимки всех страниц
  --force      перезаписать уже существующие снимки (по умолчанию пропускаются)
  --out        сохранить перечень снимков в Markdown
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import fitz

from _common import PDF, RESULTS, compress_pages, journal, md_table, parse_pages, rel, setup


def main() -> int:
    setup()
    ap = argparse.ArgumentParser(description="Снимки страниц без текста")
    ap.add_argument("--pdf", default=str(PDF))
    ap.add_argument("--out-dir", default=str(RESULTS))
    ap.add_argument("--min-chars", type=int, default=50)
    ap.add_argument("--dpi", type=int, default=200)
    ap.add_argument("--pages", default=None, help="снять только эти страницы: «89,91-94»")
    ap.add_argument("--all", action="store_true", help="снимки всех страниц")
    ap.add_argument("--force", action="store_true", help="перезаписать существующие снимки")
    ap.add_argument("--out", default=None)
    args = ap.parse_args()

    pdf = Path(args.pdf)
    if not pdf.exists():
        print(f"Нет файла отчета: {rel(pdf)}", file=sys.stderr)
        return 2
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    wanted = parse_pages(args.pages) if args.pages else None

    doc = fitz.open(pdf)
    if wanted and any(p < 1 or p > doc.page_count for p in wanted):
        bad = [p for p in wanted if p < 1 or p > doc.page_count]
        print(f"Страниц нет в отчете: {bad}; всего страниц {doc.page_count}", file=sys.stderr)
        doc.close()
        return 2

    made: list[tuple[int, int, Path, int]] = []
    skipped: list[int] = []
    total_size = 0
    for i, page in enumerate(doc, 1):
        chars = len(page.get_text("text").strip())
        if wanted is not None:
            if i not in wanted:
                continue
        elif not args.all and chars >= args.min_chars:
            continue
        target = out_dir / f"{pdf.stem}_с{i}.png"
        if target.exists() and not args.force:
            skipped.append(i)
            total_size += target.stat().st_size
            made.append((i, chars, target, target.stat().st_size))
            continue
        pix = page.get_pixmap(dpi=args.dpi)
        pix.save(target)
        size = target.stat().st_size
        total_size += size
        made.append((i, chars, target, size))
    total = doc.page_count
    doc.close()

    if not made:
        print(f"Страниц без текста нет (порог {args.min_chars} знаков): снимки не нужны.")
        return 0

    marked = [p for p, _, _, _ in made]
    print(f"Отчет: {rel(pdf)}; страниц: {total}; снимков: {len(made)}; "
          f"{args.dpi} dpi; всего {total_size / (1024 * 1024):.1f} МБ")
    if skipped:
        print(f"Уже были, не перезаписаны: {compress_pages(skipped)} (перезапись — ключ --force)")
    print(f"{'Стр.':>5}  {'Знаков':>7}  {'КБ':>6}  Файл")
    for page, chars, target, size in made:
        print(f"{page:>5}  {chars:>7}  {size / 1024:>6.0f}  {rel(target)}")
    print(f"\nСтраницы со снимками: {compress_pages(marked)}")
    print(f"Снимки в: {rel(out_dir)}/")

    if args.out:
        out = Path(args.out)
        rows = [["Страница", "Знаков", "Снимок", "КБ"]]
        rows += [[str(p), str(c), rel(t), f"{s / 1024:.0f}"] for p, c, t, s in made]
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(
            "# Снимки страниц отчета\n\n"
            f"> Источник: `{rel(pdf)}`. Порог: {args.min_chars} знаков; {args.dpi} dpi.\n\n"
            + md_table(rows)
            + "\n",
            encoding="utf-8",
        )
        print(f"Перечень снимков: {rel(out)}")

    journal(
        "5. Снимки",
        "04_images.py",
        {
            "pdf": rel(pdf),
            "pages": args.pages,
            "all": args.all,
            "dpi": args.dpi,
            "min-chars": args.min_chars,
            "force": args.force,
        },
        f"снимков {len(made)} (не перезаписано {len(skipped)}), "
        f"страницы {compress_pages(marked)}",
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
