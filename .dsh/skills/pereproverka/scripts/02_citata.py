#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Сверка цитаты со страницами отчета: проверка 1 перепроверки.

Скрипт отвечает на один вопрос: где цитата стоит дословно и совпадает ли это
с указанной в строке страницей. Для страниц без текстового слоя печатается
наличие снимка и результат сверки по OCR-слою; решение по такой странице
принимается по изображению, скрипт его не заменяет.

Только чтение: ничего не создает, не снимает страницы, не ведет журнал.

Ключи:
  --quote   цитата строки (ключ можно повторять)
  --page    страница, указанная в строке (для одной цитаты или пары со --quote)
  --report  текст отчета (по умолчанию Склад/Результаты/Отчет_текст.md)
  --ocr     OCR-слой (по умолчанию Склад/Результаты/Отчет_текст_OCR.md)
  --prefix  начало имени снимка (по умолчанию имя файла отчета)
  --top     сколько ближайших страниц печатать, если цитата не найдена (3)
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

# Перепроверка не оставляет следов: кэш байткода рядом с навыком не создается.
sys.dont_write_bytecode = True

from _shared import OCR_MD, PDF, REPORT_MD, RESULTS, flat, is_textless, norm, rel, setup, split_pages

WORD = re.compile(r"\S+")
SHORT_WORDS = 8
SHORT_CHARS = 60
NAME_IN_QUOTE = re.compile(r"\d{2}:\d{2}:\d{6,}:\d+|\b\d{4,}\b|№\s*\d|п\.\s*\d")


def read_pages(path: Path) -> dict[int, str]:
    if not path.is_file():
        return {}
    return split_pages(path.read_text(encoding="utf-8"))


def best_run(quote: str, page_text: str) -> tuple[int, int, int]:
    """Самый длинный ряд подряд совпавших слов.

    Возвращает (слов, первый_индекс, конец_не_включая) по списку слов страницы.
    Совпадение считается по нормализованным словам: регистр, ё, кавычки, тире,
    перенос по слогу — те же правила, что у `flat`.
    """
    q = [flat(w) for w in WORD.findall(quote)]
    words = [(m.group(0), m.start(), m.end()) for m in WORD.finditer(page_text)]
    p = [flat(w) for w, _, _ in words]
    if not q or not p:
        return 0, 0, 0
    best = (0, 0, 0)
    prev = [0] * (len(p) + 1)
    for i in range(1, len(q) + 1):
        cur = [0] * (len(p) + 1)
        qi = q[i - 1]
        for j in range(1, len(p) + 1):
            if qi == p[j - 1]:
                n = prev[j - 1] + 1
                cur[j] = n
                if n > best[0]:
                    best = (n, j - n, j)
        prev = cur
    return best


def snippet(page_text: str, start: int, end: int) -> str:
    """Кусок страницы по границам слов, с многоточиями по краям."""
    words = [(m.group(0), m.start(), m.end()) for m in WORD.finditer(page_text)]
    if not words or start >= end:
        return ""
    s = words[start][1]
    e = words[end - 1][2]
    piece = page_text[s:e].replace("\n", " ")
    piece = re.sub(r"\s+", " ", piece).strip()
    if len(piece) > 300:
        piece = piece[:300].rstrip() + "…"
    return ("…" if s > 0 else "") + piece + ("…" if e < len(page_text) else "")


def main() -> int:
    setup()
    ap = argparse.ArgumentParser(description="Сверка цитат со страницами отчета")
    ap.add_argument("--quote", action="append", required=True, help="цитата (можно повторять)")
    ap.add_argument("--page", type=int, default=None, help="страница, указанная в строке")
    ap.add_argument("--report", default=str(REPORT_MD))
    ap.add_argument("--ocr", default=str(OCR_MD))
    ap.add_argument("--prefix", default=None)
    ap.add_argument("--top", type=int, default=3)
    args = ap.parse_args()

    report = Path(args.report)
    if not report.is_file():
        print(f"Нет текста отчета: {rel(report)} — сначала разбор (навык razbor-otcheta)", file=sys.stderr)
        return 2

    pages = read_pages(report)
    ocr = read_pages(Path(args.ocr))
    prefix = args.prefix or PDF.stem

    print(f"Отчет: {rel(report)}; страниц: {len(pages)}; цитат: {len(args.quote)}")
    if args.page:
        print(f"Страница из строки: {args.page}")
    print()

    for k, quote in enumerate(args.quote, 1):
        q = norm(quote)
        words = len(WORD.findall(q))
        title = f"── Цитата {k}"
        if args.page:
            title += f" (страница из строки: {args.page})"
        print(title + " ──")
        print(f"«{q}»")

        strict = sorted(p for p, t in pages.items() if q in norm(t))
        folded = sorted(p for p, t in pages.items() if flat(q) in flat(t))

        def pages_text(nums: list[int], limit: int = 6) -> str:
            if not nums:
                return "не найдено"
            head = ", ".join(f"стр. {p}" for p in nums[:limit])
            tail = f" и ещё {len(nums) - limit}" if len(nums) > limit else ""
            return head + tail

        print(f"  дословно: {pages_text(strict)}")
        if folded and folded != strict:
            print(f"  после нормализации (регистр, ё, кавычки, перенос): {pages_text(folded)}")
        if words < SHORT_WORDS or len(q) < SHORT_CHARS:
            print(
                f"  короткая цитата: {words} слов, {len(q)} знаков "
                f"(порог {SHORT_WORDS} слов / {SHORT_CHARS} знаков)"
            )

        page = args.page
        if page and page in pages and is_textless(pages[page]):
            snap = RESULTS / f"{prefix}_с{page}.png"
            in_ocr = page in ocr and flat(q) in flat(ocr[page])
            print(f"  страница {page} без текстового слоя: знаков {len(norm(pages[page]))}")
            print(f"  снимок {snap.name}: {'есть' if snap.is_file() else 'НЕТ'}")
            print(f"  в OCR-слое: {'найдено' if in_ocr else 'не найдено'}")
            if snap.is_file():
                print("  проверка 1: по изображению (OCR и снимок сходятся — подтвердить глазами)")
            else:
                print("  проверка 1: не проверена — снимка нет, снимок не создается")
            print()
            continue

        if page:
            if page in folded:
                print(f"  проверка 1: да — цитата на указанной странице {page}")
            elif folded:
                print(f"  проверка 1: нет — цитата на {pages_text(folded)}, а в строке стр. {page}")
            elif strict:
                print(f"  проверка 1: нет — цитата на {pages_text(strict)}, а в строке стр. {page}")
            else:
                print(f"  проверка 1: нет — цитаты на стр. {page} нет и в отчете она не найдена")
        else:
            print(f"  проверка 1: цитата на {pages_text(folded)}")

        if not folded:
            scored: list[tuple[float, int, int, int]] = []
            for p, t in pages.items():
                n, start, end = best_run(q, t)
                if n:
                    scored.append((n / max(words, 1), p, start, end))
            scored.sort(reverse=True)
            near = [s for s in scored[: max(args.top, 1)] if s[0] >= 0.3]
            if near:
                print("  ближайшие страницы (доля совпавших слов подряд):")
                for share, p, start, end in near:
                    print(f"    стр. {p}: {share:.0%}; фрагмент: «{snippet(pages[p], start, end)}»")
            else:
                print("  ближайших страниц нет: дословного совпадения меньше 30% ни на одной странице")
        print()

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
