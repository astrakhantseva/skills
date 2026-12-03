#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Шаг 6. Реестр реквизитов отчета: заготовка, проверка и машинный выход.

`draft` — проходит по тексту отчета и собирает по каждому реквизиту все места,
где он упомянут: страница, цитата, совпадение. Это заготовка для сборки реестра:
полный перечень мест нужен, чтобы увидеть разные версии одного сведения.
Пишет `Склад/Результаты/реестр_кандидаты.json`.

`check` — проверяет собранный `Склад/Результаты/Реестр_реквизитов.md`:
  - все ли обязательные реквизиты на месте, включая подвиды (кадастровый номер
    здания и участка, площадь объекта, участка и застройки);
  - соответствует ли поле строки перечню и написан ли подвид;
  - находится ли цитата на указанной странице (дословно, затем с нормализацией
    переносов, кавычек и «ё»);
  - подтверждает ли цитата само значение (число, дата, наименование);
  - заполнен ли источник и есть ли у сведения со снимка номер снимка;
  - нет ли повторов и разных версий одного реквизита без пометки «версия»;
  - порядок дат: осмотр ≤ дата оценки ≤ дата составления отчета.
Пишет `Склад/Результаты/Реестр_реквизитов.json` — тот же реестр для расчетного
файла и сквозной проверки, и код возврата: 0 — «ПРОВЕРКА ПРОЙДЕНА», 1 — замечания.

Ключи:
  draft --report --out
  check --registry --report --json
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import datetime as dt
from collections import defaultdict
from pathlib import Path

from _common import (
    CANDIDATES_JSON,
    REGISTRY_JSON,
    REGISTRY_MD,
    REPORT_MD,
    compress_pages,
    fold,
    journal,
    norm,
    parse_date,
    parse_md_tables,
    rel,
    setup,
    split_pages,
    value_in_quote,
)

# ---------------------------------------------------------------------------
# Перечень реквизитов
# ---------------------------------------------------------------------------
# key           — как поле пишется в реестре (для подвидов «Группа: подвид»);
# required      — обязательный реквизит: без строки реестр не принимается;
# qualifiers    — подвиды реквизита: какой подвид заявлен в поле;
# require_all   — нужны строки по каждому подвиду;
# search        — по чему реквизит ищется в тексте отчета (заготовка);
# date, money   — правила проверки значения.

FIELDS: list[dict] = [
    {
        "key": "Объект оценки",
        "required": True,
        "search": [r"объект\w*\s+оценки", r"объект капитального строительства", r"нежилое здание"],
    },
    {
        "key": "Права на объект",
        "required": True,
        "search": [r"вид права", r"право\s+собственност", r"правообладател", r"общая долевая"],
    },
    {
        "key": "Адрес",
        "required": True,
        "search": [r"адрес\w*\s+объект", r"местоположени\w*", r"место\s+нахождени"],
    },
    {
        "key": "Кадастровый номер",
        "required": True,
        "require_all": True,
        "qualifiers": {"здания": ("здан", "объект", "помещ"), "участка": ("участ", "земел")},
        "search": [r"\b\d{2}:\d{2}:\d{6,7}:\d{1,6}\b", r"кадастров\w*[^.\n]{0,40}номер"],
    },
    {
        "key": "Площадь",
        "required": True,
        "require_all": True,
        "qualifiers": {
            "объекта": ("объект", "общ"),
            "участка": ("участ", "земел"),
            "застройки": ("застрой",),
        },
        "search": [r"площад\w*"],
    },
    {
        "key": "Дата оценки",
        "required": True,
        "date": True,
        "search": [r"дата оценки", r"дата определения стоимости", r"дата проведения оценки"],
    },
    {
        "key": "Дата осмотра",
        "required": True,
        "date": True,
        "search": [r"осмотр"],
    },
    {
        "key": "Дата составления отчета",
        "required": True,
        "date": True,
        "search": [r"дата составления", r"дата подписания отчета"],
    },
    {
        "key": "Оценщик",
        "required": True,
        "search": [r"оценщик"],
    },
    {
        "key": "Реестровый номер",
        "required": True,
        "search": [r"реестров\w*\s+номер", r"№\s*в\s*реестре", r"реестр\w*\s+оценщик"],
    },
    {
        "key": "Примененные подходы",
        "required": True,
        "search": [r"сравнительн\w*\s+подход", r"доходн\w*\s+подход", r"затратн\w*\s+подход"],
    },
    {
        "key": "Итоговая величина",
        "required": True,
        "money": True,
        "search": [r"итогов\w*\s+величин", r"рыночная стоимость", r"стоимость объекта оценки"],
    },
    {
        "key": "Заказчик оценки",
        "search": [r"заказчик"],
    },
    {
        "key": "Цель оценки",
        "search": [r"цель оценки"],
    },
    {
        "key": "Вид стоимости",
        "search": [r"вид\s+стоимост", r"рыночная стоимость"],
    },
    {
        "key": "Номер отчета",
        "search": [r"отчет\w*\s*№", r"отчет\s+об\s+оценке\s*№"],
    },
    {
        "key": "Год постройки",
        "search": [r"год\s+(?:постройки|ввода)", r"год постройки"],
    },
    {
        "key": "Материал стен",
        "search": [r"материал\w*\s+стен"],
    },
    {
        "key": "Физический износ",
        "search": [r"износ"],
    },
    {
        "key": "Кадастровая стоимость",
        "search": [r"кадастров\w*\s+стоимост"],
    },
    {
        "key": "Обременения и аренда",
        "search": [r"обременени", r"аренд"],
    },
    {
        "key": "НДС",
        "search": [r"НДС"],
    },
    {
        "key": "СРО",
        "search": [r"саморегулируем", r"СРО"],
    },
    {
        "key": "Договор",
        "search": [r"договор\w*\s+(?:на\s+проведение|об\s+оценке|№)"],
    },
]

FIELD_BY_KEY = {f["key"]: f for f in FIELDS}
REQUIRED = [f["key"] for f in FIELDS if f.get("required")]
IMAGE_NOTE = ("сверить по изображению", "сверено по изображению")
ELLIPSIS = ("…", "...", "[…]", "[...]")


def valid_keys() -> list[str]:
    """Все допустимые значения столбца «Поле», включая подвиды."""
    keys: list[str] = []
    for f in FIELDS:
        if f.get("qualifiers"):
            keys += [f"{f['key']}: {q}" for q in f["qualifiers"]]
        else:
            keys.append(f["key"])
    return keys


def base_key(key: str) -> str:
    return key.split(":", 1)[0].strip()


def required_keys() -> list[str]:
    keys: list[str] = []
    for f in FIELDS:
        if not f.get("required"):
            continue
        if f.get("qualifiers"):
            keys += [f"{f['key']}: {q}" for q in f["qualifiers"]] if f.get("require_all") else []
            keys.append(f["key"])
        else:
            keys.append(f["key"])
    return keys


def resolve_field(cell: str) -> tuple[str | None, str | None]:
    """Поле реестра → ключ перечня. Возвращает (ключ, замечание)."""
    s = norm(cell).lower()
    base = re.sub(r"[()\[\],]", " ", s)
    base = re.sub(r"\s*[:—–-]\s*", " ", base)
    base = re.sub(r"\s+", " ", base).strip()
    if not base:
        return None, "пустое поле"

    field = None
    for f in FIELDS:
        g = f["key"].lower()
        if base == g or base.startswith(g + " "):
            if field is None or len(g) > len(field["key"]):
                field = f
    if field is None:
        return None, f"поле «{cell}» вне перечня реквизитов"

    quals = field.get("qualifiers")
    if not quals:
        return field["key"], None

    rest = base[len(field["key"]):].strip()
    matched = [q for q, aliases in quals.items() if any(a in rest for a in aliases)]
    if not matched:
        variants = ", ".join(quals)
        return None, (
            f"у реквизита «{field['key']}» не указан подвид: пишите "
            f"«{field['key']}: {variants.split(', ')[0]}» (есть: {variants})"
        )
    if len(matched) > 1:
        return None, f"у реквизита «{field['key']}» подвид неоднозначен: {', '.join(matched)}"
    return f"{field['key']}: {matched[0]}", None


# ---------------------------------------------------------------------------
# Заготовка реестра
# ---------------------------------------------------------------------------

def blocks_of(text: str) -> list[str]:
    return [b.strip() for b in re.split(r"\n\s*\n", text) if b.strip()]


def quote_window(block: str, match: re.Match) -> str:
    b = block.strip()
    if len(b) <= 400:
        return b
    start = max(0, match.start() - 120)
    if start:
        space = b.find(" ", start)
        if 0 < space < match.start():
            start = space + 1
    return b[start : start + 400].strip()


def run_draft(args: argparse.Namespace) -> int:
    report = Path(args.report)
    if not report.exists():
        print(f"Нет текста отчета: {rel(report)} — сначала шаг 3", file=sys.stderr)
        return 2
    pages = split_pages(report.read_text(encoding="utf-8"))
    if not pages:
        print("В тексте отчета нет маркеров [СТРАНИЦА N]", file=sys.stderr)
        return 2

    result: dict[str, dict] = {}
    total = 0
    for field in FIELDS:
        compiled = [re.compile(p, re.IGNORECASE) for p in field["search"]]
        candidates: list[dict] = []
        seen: set[tuple[int, str]] = set()
        for page in sorted(pages):
            for block in blocks_of(pages[page]):
                for rx in compiled:
                    m = rx.search(block)
                    if not m:
                        continue
                    quote = quote_window(block, m)
                    key = (page, quote)
                    if key in seen:
                        continue
                    seen.add(key)
                    candidates.append({"page": page, "quote": quote, "match": m.group(0)})
        result[field["key"]] = {
            "count": len(candidates),
            "pages": sorted({c["page"] for c in candidates}),
            "candidates": candidates,
        }
        total += len(candidates)

    payload = {
        "source": rel(Path(args.report)),
        "pages": len(pages),
        "hint": "ключи реестра: " + "; ".join(valid_keys()),
        "fields": result,
    }
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    print(f"Отчет: {rel(report)}; страниц: {len(pages)}; мест найдено: {total}")
    for field in FIELDS:
        info = result[field["key"]]
        mark = "" if field.get("required") else " (доп.)"
        if not info["count"]:
            print(f"  {field['key']:<26}{mark} не найдено — искать по тексту вручную")
            continue
        print(f"  {field['key']:<26}{mark} {info['count']:>4} мест, стр. {compress_pages(info['pages'])}")
    print(f"\nЗаготовка: {rel(out)}")
    print("Поле реквизита с подвидами пишется «Группа: подвид» — "
          + ", ".join(k for k in valid_keys() if ":" in k))
    journal(
        "6. Реестр: заготовка",
        "06_registry.py draft",
        {"report": rel(report), "out": rel(out)},
        f"мест {total} по {len(FIELDS)} реквизитам",
    )
    return 0


# ---------------------------------------------------------------------------
# Проверка реестра
# ---------------------------------------------------------------------------

def page_numbers(value: str) -> list[int]:
    """Номера страниц из ячейки «Страница»: «3», «85–86», «147 (снимок)»."""
    nums: list[int] = []
    for m in re.finditer(r"(\d{1,4})\s*[-–—]\s*(\d{1,4})", value or ""):
        a, b = int(m.group(1)), int(m.group(2))
        if a <= b and b - a <= 200:
            nums.extend(range(a, b + 1))
    if nums:
        return sorted(set(nums))
    return [int(n) for n in re.findall(r"\d{1,4}", value or "")]


def check_registry(registry: Path, report: Path, source_label: str) -> dict:
    """Проверить реестр. Возвращает итог: замечания, предупреждения, строки."""
    pages = split_pages(report.read_text(encoding="utf-8"))
    page_norm = {p: norm(t) for p, t in pages.items()}
    page_fold = {p: fold(t) for p, t in pages.items()}
    rows = parse_md_tables(registry.read_text(encoding="utf-8"))

    errors: list[str] = []
    warnings: list[str] = []
    used: list[dict] = []
    if not rows:
        return {
            "errors": ["в реестре нет таблицы"],
            "warnings": [],
            "rows": [],
            "source": source_label,
        }

    for i, row in enumerate(rows, 1):
        field_cell = (row.get("поле") or "").strip()
        value = (row.get("значение") or "").strip()
        quote = (row.get("цитата") or "").strip()
        page_cell = (row.get("страница") or "").strip()
        source = (row.get("источник") or "").strip()
        note = (row.get("примечание") or "").strip()
        if not any((field_cell, value, quote, page_cell)):
            continue

        key, problem = resolve_field(field_cell)
        if problem:
            errors.append(f"строка {i}: {problem}")
            continue
        assert key is not None
        field = FIELD_BY_KEY[base_key(key)]

        if not value:
            errors.append(f"строка {i} ({key}): пустое значение")
        if not quote:
            errors.append(f"строка {i} ({key}): пустая цитата")
            continue

        page_list = page_numbers(page_cell)
        if not page_list:
            errors.append(f"строка {i} ({key}): не указана страница")
            continue
        unknown = [p for p in page_list if p not in page_norm]
        if unknown:
            errors.append(f"строка {i} ({key}): страниц {unknown} нет в тексте отчета")
            continue

        if not source:
            errors.append(f"строка {i} ({key}): не заполнен источник")
        elif ".png" not in source.lower() and "отчет" not in source.lower():
            errors.append(
                f"строка {i} ({key}): источник «{source}» — не отчет и не снимок страницы"
            )

        lowered = quote.lower()
        if any(e in lowered for e in ELLIPSIS):
            errors.append(f"строка {i} ({key}): цитата сокращена, нужна дословная")

        image_row = any(lowered == n or lowered.startswith(n) for n in IMAGE_NOTE)
        if image_row:
            if ".png" not in note.lower() and "снимок" not in note.lower():
                warnings.append(
                    f"строка {i} ({key}): цитата со снимка, а номер снимка в примечании не указан"
                )
            if all(len(page_norm[p]) > 100 for p in page_list):
                warnings.append(
                    f"строка {i} ({key}): цитата «{quote}», но на стр. {page_list[0]} есть текст"
                )
            used.append(
                {
                    "line": i,
                    "key": key,
                    "value": value,
                    "quote": quote,
                    "pages": page_list,
                    "source": source,
                    "note": note,
                    "image": True,
                }
            )
            continue

        exact = any(norm(quote) in page_norm[p] for p in page_list)
        folded = any(fold(quote) in page_fold[p] for p in page_list)
        if not exact and not folded:
            errors.append(
                f"строка {i} ({key}): цитата не найдена на стр. "
                f"{', '.join(map(str, page_list))} ни дословно, ни после нормализации — "
                "сверить с текстом отчета"
            )
            continue
        if not exact:
            warnings.append(
                f"строка {i} ({key}): цитата совпала только после нормализации "
                "(переносы, кавычки, «ё») — сверить по изображению страницы"
            )

        match = value_in_quote(value, quote)
        if match == "":
            errors.append(
                f"строка {i} ({key}): цитата не подтверждает значение «{value}» — "
                "в цитате нет этого числа, даты или наименования"
            )
        elif match == "folded":
            warnings.append(
                f"строка {i} ({key}): значение найдено в цитате после нормализации — сверить"
            )
        elif match == "weak":
            warnings.append(
                f"строка {i} ({key}): значение сходится с цитатой частично — "
                "часть чисел или слов не найдена, посмотреть глазами"
            )

        if field.get("date") and not parse_date(value):
            errors.append(f"строка {i} ({key}): значение «{value}» не читается как дата")
        if field.get("money") and not re.search(r"\d", value):
            errors.append(f"строка {i} ({key}): в значении «{value}» нет числа")

        used.append(
            {
                "line": i,
                "key": key,
                "value": value,
                "quote": quote,
                "pages": page_list,
                "source": source,
                "note": note,
                "image": False,
            }
        )

    # обязательные реквизиты и подвиды
    present = {u["key"] for u in used}
    for f in FIELDS:
        if not f.get("required"):
            continue
        if f.get("qualifiers") and f.get("require_all"):
            for q in f["qualifiers"]:
                key = f"{f['key']}: {q}"
                if key not in present:
                    errors.append(f"нет ни одной строки по реквизиту «{key}»")
        elif not f.get("qualifiers") and f["key"] not in present:
            errors.append(f"нет ни одной строки по реквизиту «{f['key']}»")

    # повторы строк
    seen: dict[tuple[str, str, tuple[int, ...]], int] = {}
    for u in used:
        dup_key = (u["key"], norm(u["value"]), tuple(u["pages"]))
        if dup_key in seen:
            errors.append(f"строка {u['line']}: повторяет строку {seen[dup_key]} («{u['key']}»)")
        else:
            seen[dup_key] = u["line"]

    # версии: разные значения одного ключа
    by_key: dict[str, list[dict]] = defaultdict(list)
    for u in used:
        by_key[u["key"]].append(u)
    for key, items in by_key.items():
        values = {norm(u["value"]) for u in items}
        if len(values) > 1:
            for u in items:
                if "версия" not in u["note"].lower() and "расхожд" not in u["note"].lower():
                    errors.append(
                        f"«{key}»: у реквизита {len(values)} версий значений, "
                        f"а у значения «{u['value']}» нет пометки «версия»"
                    )

    # порядок дат
    order = ["Дата осмотра", "Дата оценки", "Дата составления отчета"]
    dates: dict[str, dt.date] = {}
    for key in order:
        values = {parse_date(u["value"]) for u in by_key.get(key, []) if parse_date(u["value"])}
        if len(values) == 1:
            dates[key] = values.pop()
    for left, right in zip(order, order[1:]):
        if left in dates and right in dates and dates[left] > dates[right]:
            warnings.append(
                f"находка: «{left}» ({dates[left]:%d.%m.%Y}) позже «{right}» "
                f"({dates[right]:%d.%m.%Y}) — проверить даты в отчете"
            )

    return {
        "errors": errors,
        "warnings": warnings,
        "rows": used,
        "source": source_label,
        "by_key": by_key,
        "dates": {k: v.isoformat() for k, v in dates.items()},
    }


def write_json(path: Path, result: dict, registry: Path) -> None:
    by_key = result.get("by_key", {})
    payload = {
        "registry": rel(registry),
        "source": result["source"],
        "checked_at": dt.datetime.now().isoformat(timespec="seconds"),
        "fields_total": len(valid_keys()),
        "rows": result["rows"],
        "counts": {
            "rows": len(result["rows"]),
            "keys": len(by_key),
            "required_missing": [
                k for k in required_keys() if k not in {u["key"] for u in result["rows"]}
            ],
        },
        "dates": result.get("dates", {}),
        "versions": {k: sorted({norm(u["value"]) for u in v}) for k, v in by_key.items()
                     if len({norm(u["value"]) for u in v}) > 1},
        "errors": result["errors"],
        "warnings": result["warnings"],
        "passed": not result["errors"],
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def run_check(args: argparse.Namespace) -> int:
    registry = Path(args.registry)
    report = Path(args.report)
    if not registry.exists():
        print(f"Нет реестра: {rel(registry)}", file=sys.stderr)
        return 2
    if not report.exists():
        print(f"Нет текста отчета: {rel(report)} — сначала шаг 3", file=sys.stderr)
        return 2

    result = check_registry(registry, report, rel(args.report_pdf) if args.report_pdf else "Склад/Отчет.pdf")
    used = result["rows"]
    by_key: dict[str, list[dict]] = result.get("by_key", {})
    errors = result["errors"]
    warnings = result["warnings"]

    print(f"Реестр: {rel(registry)}; строк: {len(used)}; "
          f"реквизитов: {len(by_key)} из {len(valid_keys())}")
    for f in FIELDS:
        keys = [k for k in valid_keys() if base_key(k) == f["key"]]
        for key in keys:
            items = by_key.get(key, [])
            mark = "" if f.get("required") else " (доп.)"
            if not items:
                print(f"  {key:<28}{mark} нет")
                continue
            pages = sorted({p for u in items for p in u["pages"]})
            print(f"  {key:<28}{mark} {len(items):>3} стр., стр. {compress_pages(pages)}")

    if warnings:
        print("\nПредупреждения:")
        for w in warnings:
            print("  " + w)
    if errors:
        print("\nЗамечания:", file=sys.stderr)
        for e in errors:
            print("  " + e, file=sys.stderr)
        print("\nПРОВЕРКА НЕ ПРОЙДЕНА", file=sys.stderr)
    else:
        print("\nПРОВЕРКА ПРОЙДЕНА")

    json_path = Path(args.json)
    if json_path.exists():
        backup = json_path.with_suffix(".предыдущий.json")
        try:
            backup.write_bytes(json_path.read_bytes())
        except OSError:
            pass
    write_json(json_path, result, registry)
    print(f"Машинный реестр: {rel(json_path)}")

    journal(
        "6. Реестр: проверка",
        "06_registry.py check",
        {"registry": rel(registry), "json": rel(json_path)},
        f"строк {len(used)}, реквизитов {len(by_key)}, замечаний {len(errors)}, "
        f"предупреждений {len(warnings)}",
    )
    return 0 if not errors else 1


def main() -> int:
    setup()
    ap = argparse.ArgumentParser(description="Реестр реквизитов отчета")
    ap.add_argument("mode", choices=["draft", "check"])
    ap.add_argument("--report", default=str(REPORT_MD))
    ap.add_argument("--registry", default=str(REGISTRY_MD))
    ap.add_argument("--report-pdf", default=None, help="имя отчета для колонки «Источник»")
    ap.add_argument("--out", default=str(CANDIDATES_JSON))
    ap.add_argument("--json", default=str(REGISTRY_JSON))
    args = ap.parse_args()
    return run_draft(args) if args.mode == "draft" else run_check(args)


if __name__ == "__main__":
    raise SystemExit(main())
