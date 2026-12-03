"""Шаг 3. Сверка чисел: каждое число текста должно иметь адрес в расчетном файле."""

from __future__ import annotations

import argparse
from pathlib import Path

from _common import workspace
from _numbers import render_report, run


def main() -> int:
    parser = argparse.ArgumentParser(description="Сверка чисел собранного отчета с расчетом")
    parser.add_argument("--root", default=None)
    parser.add_argument("--text", default=None)
    parser.add_argument("--numbers", default=None)
    parser.add_argument("--calc", default=None)
    parser.add_argument("--md", default=None, help="записать таблицу замечаний в Markdown")
    args = parser.parse_args()

    ws = workspace(Path(args.root).resolve() if args.root else Path.cwd())
    text_path = Path(args.text) if args.text else ws["assembled"]
    numbers_path = Path(args.numbers) if args.numbers else ws["numbers"]
    calc_path = Path(args.calc) if args.calc else ws["calc"]

    if not text_path.exists():
        raise SystemExit(f"Нет собранного текста: {text_path}. Сначала 02_assemble.py")
    if not numbers_path.exists():
        raise SystemExit(f"Нет карты чисел: {numbers_path}. Сначала 02_assemble.py")

    result = run(text_path, numbers_path, calc_path)
    print(f"Чисел в тексте: {result['numbers_total']}")
    print(f"С адресом в расчете: {result['covered']}")
    print(f"Без адреса, но совпадает с расчетом: {len(result['warnings'])}")
    print(f"Без адреса и не найдено в расчете: {len(result['errors'])}")
    for item in result["errors"]:
        print(f"  ОШИБКА строка {item['line']}: {item['raw']} = {item['value']}")
    for item in result["warnings"][:20]:
        print(f"  предупреждение строка {item['line']}: {item['raw']}")

    if args.md:
        Path(args.md).write_text(render_report(result, str(text_path)), encoding="utf-8")
        print(f"Замечания: {args.md}")

    if result["errors"]:
        print("СВЕРКА НЕ ПРОЙДЕНА: есть числа без адреса")
        return 1
    print("СВЕРКА ПРОЙДЕНА: числа без адреса не найдены")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
