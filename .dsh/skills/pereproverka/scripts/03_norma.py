#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Пункт нормы дословно по тексту нормы: проверка 3 перепроверки.

Скрипт достает пункт из текстов Markdown в `Склад/Результаты/Нормы` и печатает
его целиком, чтобы требование читалось по тексту, а не по памяти. Пункт,
которого в тексте нет, считается несуществующим — об этом скрипт и сообщает.

Только чтение.

Ключи:
  --file    отбор файлов по части имени, без регистра (можно повторять)
  --item    номер пункта: «12», «12.1» (можно повторять)
  --search  поиск оборота по всем нормам: печатает файл, строку и абзац
  --norms   папка текстов норм (по умолчанию Склад/Результаты/Нормы)
  --max-chars  обрезка длинного абзаца в режиме поиска (600)
  --list    только перечень файлов и номеров пунктов в них
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

# Перепроверка не оставляет следов: кэш байткода рядом с навыком не создается.
sys.dont_write_bytecode = True

from _shared import C, flat, rel, setup

NUM_LINE = re.compile(r"^\s*(\d+(?:\.\d+)*)\.\s+\S")
SECTION = re.compile(r"^\s*[IVXLC]+\.\s+\S")
DEFAULT_NORMS = C.NORMS_MD_DIR


def read(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def clauses(text: str) -> dict[str, tuple[int, str]]:
    """Пункты текста: номер → (строка файла, текст пункта целиком)."""
    lines = text.splitlines()
    starts = [(i, m.group(1)) for i, line in enumerate(lines) if (m := NUM_LINE.match(line))]
    out: dict[str, tuple[int, str]] = {}
    for k, (i, num) in enumerate(starts):
        end = starts[k + 1][0] if k + 1 < len(starts) else len(lines)
        for j in range(i + 1, end):
            if SECTION.match(lines[j]):
                end = j
                break
        body = "\n".join(line.rstrip() for line in lines[i:end])
        body = re.sub(r"\n{3,}", "\n\n", body).strip()
        out[num] = (i + 1, body)
    return out


def num_key(num: str) -> tuple[int, ...]:
    return tuple(int(x) for x in num.split("."))


def list_compressed(nums: list[str]) -> str:
    """«1–9, 10.1, 11» для перечня номеров пунктов."""
    if not nums:
        return "—"
    ordered = sorted(nums, key=num_key)
    ints = [n for n in ordered if "." not in n]
    other = [n for n in ordered if "." in n]
    out: list[str] = []
    if ints:
        values = [int(n) for n in ints]
        start = prev = values[0]
        for v in values[1:]:
            if v == prev + 1:
                prev = v
                continue
            out.append(str(start) if start == prev else f"{start}–{prev}")
            start = prev = v
        out.append(str(start) if start == prev else f"{start}–{prev}")
    out.extend(other)
    return ", ".join(out)


def main() -> int:
    setup()
    ap = argparse.ArgumentParser(description="Пункт нормы по тексту нормы")
    ap.add_argument("--file", action="append", default=None, help="часть имени файла нормы")
    ap.add_argument("--item", action="append", default=None, help="номер пункта")
    ap.add_argument("--search", default=None, help="поиск оборота по текстам норм")
    ap.add_argument("--norms", default=str(DEFAULT_NORMS))
    ap.add_argument("--max-chars", type=int, default=600)
    ap.add_argument("--list", action="store_true", help="только файлы и номера пунктов")
    args = ap.parse_args()

    norms_dir = Path(args.norms)
    if not norms_dir.is_dir():
        print(f"Нет папки текстов норм: {rel(norms_dir)}", file=sys.stderr)
        return 2
    files = sorted(norms_dir.glob("*.md"))
    if args.file:
        needles = [n.lower() for n in args.file]
        files = [f for f in files if any(n in f.name.lower() for n in needles)]
    if not files:
        print(f"Нет файлов норм по отбору: {args.file}; в папке {rel(norms_dir)}", file=sys.stderr)
        return 2

    print(f"Нормы: {rel(norms_dir)}; файлов: {len(files)}")
    for f in files:
        print(f"  {f.name}")
    print()

    if args.list:
        for f in files:
            nums = list(clauses(read(f)))
            print(f"{f.name}: пункты {list_compressed(nums)}")
        return 0

    if args.search:
        needle = flat(args.search)
        hits = 0
        for f in files:
            text = read(f)
            offset = 0
            for para in re.split(r"\n\s*\n", text):
                start_line = text[:offset].count("\n") + 1
                offset += len(para) + 2
                if needle and needle in flat(para):
                    hits += 1
                    body = re.sub(r"\s+", " ", para).strip()
                    if len(body) > args.max_chars:
                        body = body[: args.max_chars].rstrip() + "…"
                    print(f"{f.name}:{start_line}: {body}")
        print(f"\nСовпадений: {hits}" + ("" if hits else " — оборота в текстах норм нет"))
        return 0

    if not args.item:
        print("Не задан пункт: --item 12 или --search «оборот».", file=sys.stderr)
        return 2

    for name in args.item:
        found = False
        for f in files:
            table = clauses(read(f))
            if name in table:
                found = True
                line, body = table[name]
                print(f"── {f.name}, пункт {name} (строка {line}) ──")
                print(body)
                print()
        if not found:
            for f in files:
                nums = list(clauses(read(f)))
                print(f"── {f.name}: пункта {name} в тексте нет; есть пункты {list_compressed(nums)} ──")
            print()

    print("Требование читается только по напечатанному тексту пункта.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
