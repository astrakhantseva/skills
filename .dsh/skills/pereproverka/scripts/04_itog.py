#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Приемка итоговой таблицы перепроверки: шаг 4 навыка.

Скрипт сверяет ответ субагента с перечнем строк исходной таблицы находок:
номера строк на месте, у каждой строки решение из трех, у снятой названа
проверка и причина, у непроверенной назван снимок, страница и способ сверки
согласованы. Файлы не читаются на запись; исходная таблица и ответ только
читаются.

Ключи:
  --result      файл ответа или «-» для stdin
  --rows        номера строк исходной таблицы: «1-40,45»
  --source      файл исходной таблицы (берется столбец «Номер строки»)
  --bez-teksta  страницы без текстового слоя: «89,91-94» (печатает 01_stranicy.py)
  --check       файл ответа, оставленный для примера (не используется)
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

# Перепроверка не оставляет следов: кэш байткода рядом с навыком не создается.
sys.dont_write_bytecode = True

from _shared import compress_pages, parse_md_tables, parse_pages, setup

DECISIONS = {"подтверждена", "снята", "не проверена"}
SNAP = re.compile(r"_с(\d+)\.png")
HEADERS = {
    "num": ("номер строки", "номер"),
    "decision": ("решение",),
    "check": ("проверка",),
    "reason": ("причина",),
    "page": ("страница",),
    "by": ("проверено по", "проверено"),
}


def cell(row: dict[str, str], key: str) -> str:
    """Значение столбца по части имени шапки; пусто, если столбца нет."""
    for needle in HEADERS[key]:
        for name, value in row.items():
            if needle in name and not (key == "check" and "проверено" in name):
                return (value or "").strip()
    return ""


def norm_decision(value: str) -> str:
    s = re.sub(r"\s+", " ", value).strip().lower().rstrip(".")
    return s


def read_text(path: str) -> str:
    if path == "-":
        data = sys.stdin.buffer.read()
        for encoding in ("utf-8-sig", "cp1251"):
            try:
                return data.decode(encoding)
            except UnicodeDecodeError:
                continue
        return data.decode("utf-8", errors="replace")
    p = Path(path)
    if not p.is_file():
        print(f"Нет файла ответа: {path}", file=sys.stderr)
        raise SystemExit(2)
    return p.read_text(encoding="utf-8")


def source_numbers(path: str) -> list[int]:
    text = Path(path).read_text(encoding="utf-8")
    rows = parse_md_tables(text)
    nums: list[int] = []
    for row in rows:
        raw = cell(row, "num")
        if raw.isdigit():
            nums.append(int(raw))
    return nums


def main() -> int:
    setup()
    ap = argparse.ArgumentParser(description="Приемка итоговой таблицы перепроверки")
    ap.add_argument("--result", default="-", help="файл ответа или «-» (stdin)")
    ap.add_argument("--rows", default=None, help="номера строк: «1-40,45»")
    ap.add_argument("--source", default=None, help="файл исходной таблицы находок")
    ap.add_argument("--bez-teksta", default=None, help="страницы без текстового слоя")
    args = ap.parse_args()

    if args.source:
        expected = source_numbers(args.source)
        if not expected:
            print(f"В исходной таблице не найден столбец «Номер строки»: {args.source}", file=sys.stderr)
            return 2
    elif args.rows:
        expected = parse_pages(args.rows)
    else:
        print("Нужны номера строк: --rows «1-40» или --source файл таблицы.", file=sys.stderr)
        return 2

    textless = set(parse_pages(args.bez_teksta)) if args.bez_teksta else None

    rows = parse_md_tables(read_text(args.result))
    got: list[dict[str, str]] = []
    for row in rows:
        raw = cell(row, "num")
        if raw.isdigit():
            got.append(row)
    numbers = [int(cell(r, "num")) for r in got]

    problems: list[str] = []
    if numbers != expected:
        missing = [n for n in expected if n not in numbers]
        extra = [n for n in numbers if n not in expected]
        if missing:
            problems.append(f"в ответе нет строк: {compress_pages(missing)}")
        if extra:
            problems.append(f"в ответе лишние строки: {compress_pages(extra)}")
        if not missing and not extra and numbers != expected:
            problems.append("строки идут не в том порядке, что в исходной таблице")

    counts = {"подтверждена": 0, "снята": 0, "не проверена": 0}
    by_check: dict[int, int] = {}
    for row in got:
        num = int(cell(row, "num"))
        decision = norm_decision(cell(row, "decision"))
        check = cell(row, "check")
        reason = cell(row, "reason")
        page = cell(row, "page")
        by = cell(row, "by").lower()

        if decision not in DECISIONS:
            problems.append(f"строка {num}: решение «{cell(row, 'decision')}» не из трех допустимых")
            continue
        counts[decision] += 1

        if not page.isdigit():
            problems.append(f"строка {num}: страница не число («{page}»)")
        if not by:
            problems.append(f"строка {num}: не названо, чем проверено")

        if decision == "снята":
            if reason in ("", "—", "-"):
                problems.append(f"строка {num}: снята без причины снятия")
            if check not in {"1", "2", "3", "4", "5"}:
                problems.append(f"строка {num}: снята, но проверка не названа числом 1–5 («{check}»)")
            else:
                by_check[int(check)] = by_check.get(int(check), 0) + 1
            if textless is not None and page.isdigit() and int(page) in textless and "снимок" not in reason.lower():
                problems.append(f"строка {num}: страница без текста, снята без пометки о сверке по изображению")
        elif decision == "подтверждена":
            if reason not in ("—", "-", ""):
                problems.append(f"строка {num}: подтверждена, но названа причина снятия «{reason}»")
            if check not in ("—", "-", ""):
                problems.append(f"строка {num}: подтверждена, но названа проверка снятия «{check}»")
        else:  # не проверена
            if not SNAP.search(reason):
                problems.append(f"строка {num}: «не проверена» без имени недостающего снимка")
            if check not in ("—", "-", ""):
                problems.append(f"строка {num}: «не проверена», но названа проверка снятия «{check}»")

        if textless is not None and page.isdigit():
            p = int(page)
            if decision == "не проверена":
                if p not in textless:
                    problems.append(f"строка {num}: «не проверена», хотя страница {p} с текстовым слоем")
                continue
            if p in textless:
                m = SNAP.search(by)
                if not (m and int(m.group(1)) == p):
                    problems.append(
                        f"строка {num}: страница {p} без текста, а проверено по «{cell(row, 'by')}» "
                        f"вместо Отчет_с{p}.png"
                    )
            elif by not in ("текст", "ocr"):
                problems.append(f"строка {num}: страница {p} с текстом, а проверено по «{cell(row, 'by')}»")

    print(f"Исходных строк: {len(expected)}; строк в ответе: {len(got)}")
    print(
        "Итог: подтверждено {подтверждена}, снято {снята}, не проверено {не проверена}".format(**counts)
    )
    if by_check:
        print("Снятия по проверкам: " + ", ".join(f"{k} — {v}" for k, v in sorted(by_check.items())))

    if problems:
        print(f"\nЗамечания ({len(problems)}):")
        for p in problems:
            print(f"  {p}")
        print("\nИТОГ НЕ ПРОВЕРЕН")
        return 1

    print("\nИТОГ ПРОВЕРЕН")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
