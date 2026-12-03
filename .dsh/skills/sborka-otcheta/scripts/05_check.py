"""Шаг 5. Проверка собранного отчета перед выдачей."""

from __future__ import annotations

import argparse
import re
from pathlib import Path

from _common import fmt_cell, get_cell, load_skeleton, open_book, rub_words, workspace
from _numbers import run as numbers_run

REQUIRED = {
    "11.1": ("22", "сравнительн"),
    "11.2": ("23", "доходн"),
    "11.3": ("24", "затратн"),
    "12": ("28", "согласован"),
    "13": ("округленн",),
}


def main() -> int:
    parser = argparse.ArgumentParser(description="Проверка собранного отчета")
    parser.add_argument("--root", default=None)
    args = parser.parse_args()

    ws = workspace(Path(args.root).resolve() if args.root else Path.cwd())
    skeleton = load_skeleton(ws["skeleton"])
    included = [s for s in skeleton["sections"] if s["status"] == "assemble"]
    problems: list[str] = []
    checks: list[tuple[bool, str]] = []

    def check(ok: bool, text: str) -> None:
        checks.append((ok, text))
        if not ok:
            problems.append(text)

    for key in ("calc", "text", "registry"):
        check(ws[key].exists(), f"источник на месте: {ws[key].name}")

    for section in included:
        path = ws["parts"] / section["file"]
        ok = path.exists() and len(path.read_text(encoding="utf-8")) > 200
        check(ok, f"часть раздела {section['id']} заполнена")

    if not ws["assembled"].exists():
        check(False, "собранный текст существует")
        print("\n".join(("- " if ok else "+ ") + t for ok, t in checks))
        return 1

    text = ws["assembled"].read_text(encoding="utf-8")
    check("{{" not in text, "в тексте нет незакрытых токенов")
    for marker in ("@@", "TODO", "ЗАПОЛНИТЬ", "XXX"):
        check(marker not in text, f"в тексте нет маркера {marker!r}")

    headings = [match.group(1).strip() for match in re.finditer(r"^#\s+(.*)$", text, re.M)]
    order = [s["id"] for s in included]
    found = [sid for sid in order if any(h.startswith(sid + ".") or h == sid for h in headings)]
    check(found == order, f"разделы идут в порядке каркаса: {' → '.join(found) or 'нет'}")

    captions = [int(m.group(1)) for m in re.finditer(r"^Таблица\s+(\d+)\.", text, re.M)]
    check(captions == list(range(1, len(captions) + 1)),
          f"таблицы пронумерованы подряд: {len(captions)}")

    lowered = text.lower()
    for sid, needles in REQUIRED.items():
        section_ok = any(sid == s["id"] for s in included)
        if not section_ok:
            continue
        block = re.split(r"^#\s+", text, flags=re.M)
        own = next((part for part in block if part.startswith(sid + ".")), "")
        check(all(needle in own.lower() for needle in needles),
              f"в разделе {sid} есть обязательные обороты ФСО: {', '.join(needles)}")

    book = open_book(ws["calc"])
    final_cell = get_cell(book, "Согласование!D19")
    final_text = fmt_cell(final_cell.value, final_cell.number_format)
    words = rub_words(final_cell.value)
    check(final_text in text, f"итоговая стоимость {final_text} есть в тексте")
    check(words in text, "сумма прописью совпадает с итогом расчета")

    if ws["numbers"].exists():
        result = numbers_run(ws["assembled"], ws["numbers"], ws["calc"])
        check(not result["errors"],
              f"числа без адреса не найдены (с адресом: {result['covered']}, предупреждений: {len(result['warnings'])})")
    else:
        check(False, "карта чисел существует")

    docx_ok = ws["docx"].exists() and ws["docx"].stat().st_size > 20_000
    check(docx_ok, "документ .docx собран")

    print("Проверка собранного отчета")
    for ok, title in checks:
        print(("  + " if ok else "  − ") + title)
    print()
    if problems:
        print(f"ПРОВЕРКА НЕ ПРОЙДЕНА: замечаний {len(problems)}")
        return 1
    print(f"ПРОВЕРКА ПРОЙДЕНА: пунктов {len(checks)}, замечаний нет")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
