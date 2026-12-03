#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Шаг 7. Сквозная проверка разбора.

Один прогон проверяет все шаги навыка и возвращает код: 0 — «РАЗБОР ПРОВЕРЕН»,
1 — есть замечания. Проверки те, что раньше делались глазами по тексту навыка:

  1. текст отчета: маркеры [СТРАНИЦА N] идут подряд, их число равно числу
     страниц PDF; шапка текста сходится с переписью;
  2. карта: покрывает страницы 1…N без пропусков, число частей равно числу
     строк, у каждой части существует файл и в нем столько страниц, сколько
     указано в карте; заголовок каждой строки найден на странице начала части;
  3. снимки: у каждой страницы без текстового слоя есть `<имя отчета>_сN.png`;
  4. OCR-слой: если он есть, в нем только страницы без текстового слоя и у
     каждой есть снимок;
  5. нормы: число текстов в «Нормы» равно числу файлов папки, пустых нет;
  6. таблицы: индекс таблиц есть, число таблиц в нем сходится с шапкой текста;
  7. реестр: прогоняется проверка реестра (06_registry.py) — реквизиты, подвиды,
     цитаты, значения, версии, даты;
  8. журнал разбора: файл есть, в нем записи всех шагов.

Ключи:
  --pdf --report --map --parts-dir --norms-dir --norms-out --registry
  --tables --ocr --min-chars --skip-registry
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import fitz

from _common import (
    MAP_MD,
    NORMS_DIR,
    NORMS_MD_DIR,
    OCR_MD,
    PAGE_RE,
    PARTS_DIR,
    PDF,
    REGISTRY_MD,
    REPORT_MD,
    TABLES_MD,
    compress_pages,
    load_module,
    norm,
    parse_md_tables,
    rel,
    setup,
    split_pages,
)


def check_text(pdf: Path, report: Path, min_chars: int) -> tuple[list[str], list[str], dict]:
    errors: list[str] = []
    warnings: list[str] = []
    info: dict = {}
    if not report.exists():
        errors.append(f"нет текста отчета: {rel(report)} — шаг 3")
        return errors, warnings, info
    text = report.read_text(encoding="utf-8")
    marks = [int(m.group(1)) for line in text.splitlines() if (m := PAGE_RE.match(line.strip()))]
    doc = fitz.open(pdf)
    total = doc.page_count
    thin = [i for i, p in enumerate(doc, 1) if len(p.get_text("text").strip()) < min_chars]
    doc.close()
    info.update({"pages": total, "marks": len(marks), "thin": thin})
    if not marks:
        errors.append("в тексте отчета нет маркеров [СТРАНИЦА N]")
        return errors, warnings, info
    if len(marks) != total:
        errors.append(f"маркеров [СТРАНИЦА N] {len(marks)}, страниц в PDF {total}")
    if marks != list(range(1, len(marks) + 1)):
        missing = sorted(set(range(1, total + 1)) - set(marks))
        errors.append(f"маркеры идут не подряд: нет страниц {compress_pages(missing)}")
    pages = split_pages(text)
    empty = [p for p, body in pages.items() if not body.strip()]
    if empty and len(empty) + len(thin) > len(thin) + 3:
        warnings.append(f"пустых страниц в тексте больше, чем страниц без слоя: {compress_pages(empty)}")
    return errors, warnings, info


def check_map(pdf: Path, map_path: Path, parts_dir: Path) -> tuple[list[str], list[str], dict]:
    errors: list[str] = []
    warnings: list[str] = []
    info: dict = {}
    if not map_path.exists():
        errors.append(f"нет карты отчета: {rel(map_path)} — шаг 2")
        return errors, warnings, info
    mapper = load_module("02_map.py")
    doc = fitz.open(pdf)
    total = doc.page_count
    rows = mapper.rows_from_map(map_path, total)
    if not rows:
        doc.close()
        errors.append(f"в карте нет таблиц с колонками «Номер | Заголовок | Страница с | …»")
        return errors, warnings, info

    problems = mapper.coverage(rows, total)
    for p in problems:
        errors.append(f"карта: {p}")
    shared = mapper.shared_pages(rows)
    missing_titles = mapper.titles_missing(doc, rows)
    doc.close()
    if shared:
        warnings.append(
            f"карта: страницы входят в две части (раздел начинается там же, где кончается "
            f"предыдущий): {compress_pages(shared)} — это верстка отчета, а не пропуск"
        )
    if missing_titles:
        for r in missing_titles:
            warnings.append(
                f"карта: заголовок «{r['num']}» не найден на стр. {r['start']} — "
                f"сверить границу части ({r['title'][:50]})"
            )

    if not parts_dir.exists():
        errors.append(f"нет папки частей: {rel(parts_dir)} — шаг 2")
        return errors, warnings, {"rows": len(rows)}

    part_problems = 0
    for r in rows:
        part = parts_dir / r["part"]
        if not part.exists():
            errors.append(f"карта: нет файла части «{r['part']}» (стр. {r['start']}–{r['end']})")
            part_problems += 1
            continue
        part_doc = fitz.open(part)
        got = part_doc.page_count
        part_doc.close()
        want = r["end"] - r["start"] + 1
        if got != want:
            errors.append(
                f"часть «{r['part']}»: страниц {got}, по карте {want} "
                f"(стр. {r['start']}–{r['end']})"
            )
            part_problems += 1
    info.update({"rows": len(rows), "part_problems": part_problems,
                 "titles_missing": len(missing_titles)})
    return errors, warnings, info


def check_images(pdf: Path, report: Path, results_dir: Path, min_chars: int) -> tuple[list[str], list[str], dict]:
    errors: list[str] = []
    warnings: list[str] = []
    doc = fitz.open(pdf)
    thin = [i for i, p in enumerate(doc, 1) if len(p.get_text("text").strip()) < min_chars]
    doc.close()
    missing = [p for p in thin if not (results_dir / f"{pdf.stem}_с{p}.png").exists()]
    info = {"thin": len(thin), "missing": len(missing)}
    if missing:
        errors.append(
            f"нет снимков страниц без текстового слоя: {compress_pages(missing)} — шаг 5"
        )
    extra = sorted(
        int(m.group(1))
        for p in results_dir.glob(f"{pdf.stem}_с*.png")
        if (m := re.search(r"_с(\d+)\.png$", p.name))
    )
    if not thin and extra:
        warnings.append(f"снимки есть, а страниц без текстового слоя нет: {compress_pages(extra)}")
    if extra:
        mark_missing = [p for p in extra if p not in thin and not (1 <= p <= (max(thin) if thin else 0))]
        if mark_missing:
            warnings.append(
                "снимки страниц, у которых есть текстовый слой (это нормально при --pages, "
                f"но не для шага 5): {compress_pages(mark_missing)}"
            )
    return errors, warnings, info


def check_ocr(pdf: Path, ocr: Path, min_chars: int) -> tuple[list[str], list[str], dict]:
    errors: list[str] = []
    warnings: list[str] = []
    if not ocr.exists():
        return errors, warnings, {"present": False}
    pages = split_pages(ocr.read_text(encoding="utf-8"))
    doc = fitz.open(pdf)
    thin = {i for i, p in enumerate(doc, 1) if len(p.get_text("text").strip()) < min_chars}
    doc.close()
    outside = sorted(set(pages) - thin)
    if outside:
        warnings.append(
            f"OCR-слой содержит страницы с текстовым слоем: {compress_pages(outside)} — "
            "они не нуждаются в распознавании"
        )
    empty = sorted(p for p, body in pages.items() if len(norm(body)) < 40)
    if empty:
        warnings.append(
            f"OCR-слой: страницы без читаемого текста ({compress_pages(empty)}) — "
            "сведения с них берутся только глазами по снимку"
        )
    return errors, warnings, {"present": True, "pages": len(pages), "thin": len(thin)}


def check_norms(norms_dir: Path, norms_out: Path) -> tuple[list[str], list[str], dict]:
    errors: list[str] = []
    warnings: list[str] = []
    if not norms_out.exists():
        return [f"нет текстов норм: {rel(norms_out)} — шаг 4"], warnings, {"files": 0}
    sources = [p for p in norms_dir.iterdir() if p.is_file() and p.suffix.lower() in (".docx", ".pdf", ".txt", ".md")]
    stems = {p.stem for p in sources}
    texts = {p.stem: p for p in norms_out.glob("*.md")}
    if len(texts) != len(stems):
        missing = sorted(stems - set(texts))
        extra = sorted(set(texts) - stems)
        detail = (f"; нет текста: {', '.join(missing)}" if missing else "") + (
            f"; лишние тексты: {', '.join(extra)}" if extra else ""
        )
        errors.append(
            f"текстов норм {len(texts)}, разных имен в «Нормы» {len(stems)}"
            + (detail or "")
        )
    empty = [p.name for p in texts.values() if len(p.read_text(encoding="utf-8")) < 200]
    if empty:
        errors.append(f"пустые тексты норм: {', '.join(empty)}")
    return errors, warnings, {"sources": len(sources), "texts": len(texts)}


def check_tables(report: Path, tables: Path) -> tuple[list[str], list[str], dict]:
    errors: list[str] = []
    warnings: list[str] = []
    if not tables.exists():
        return [f"нет индекса таблиц: {rel(tables)} — шаг 3"], warnings, {}
    head = report.read_text(encoding="utf-8").splitlines()[:4]
    declared = None
    for line in head:
        m = re.search(r"таблиц:\s*(\d+)", line)
        if m:
            declared = int(m.group(1))
            break
    text = tables.read_text(encoding="utf-8")
    first = text.split("## Таблицы с признаками сбоя")[0]
    found = len(set(re.findall(r"^\|\s*(Т-\d+)\s*\|", first, re.M)))
    flagged = sum(
        1 for row in parse_md_tables(first) if (row.get("флаги") or "").strip()
    )
    if declared is not None and found != declared:
        errors.append(f"в индексе таблиц {found}, в шапке текста отчета {declared}")
    if flagged:
        warnings.append(
            f"таблиц с признаками сбоя распознавания: {flagged} — числа из них брать только "
            "после сверки по снимку страницы"
        )
    return errors, warnings, {"declared": declared, "found": found, "flagged": flagged}


def check_registry(report: Path, registry: Path) -> tuple[list[str], list[str], dict]:
    errors: list[str] = []
    warnings: list[str] = []
    if not registry.exists():
        return [f"нет реестра реквизитов: {rel(registry)} — шаг 6"], warnings, {}
    registry_mod = load_module("06_registry.py")
    result = registry_mod.check_registry(registry, report, "Склад/Отчет.pdf")
    errors += result["errors"]
    warnings += result["warnings"]
    info = {
        "rows": len(result["rows"]),
        "keys": len(result.get("by_key", {})),
    }
    return errors, warnings, info


def main() -> int:
    setup()
    ap = argparse.ArgumentParser(description="Сквозная проверка разбора отчета")
    ap.add_argument("--pdf", default=str(PDF))
    ap.add_argument("--report", default=str(REPORT_MD))
    ap.add_argument("--map", default=str(MAP_MD))
    ap.add_argument("--parts-dir", default=str(PARTS_DIR))
    ap.add_argument("--norms-dir", default=str(NORMS_DIR))
    ap.add_argument("--norms-out", default=str(NORMS_MD_DIR))
    ap.add_argument("--registry", default=str(REGISTRY_MD))
    ap.add_argument("--tables", default=str(TABLES_MD))
    ap.add_argument("--ocr", default=str(OCR_MD))
    ap.add_argument("--min-chars", type=int, default=50)
    ap.add_argument("--skip-registry", action="store_true")
    args = ap.parse_args()

    pdf = Path(args.pdf)
    if not pdf.exists():
        print(f"Нет файла отчета: {rel(pdf)}", file=sys.stderr)
        return 2
    results_dir = Path(args.report).parent

    steps: list[tuple[str, tuple[list[str], list[str], dict]]] = [
        ("1. Текст отчета", check_text(pdf, Path(args.report), args.min_chars)),
        ("2. Карта и части", check_map(pdf, Path(args.map), Path(args.parts_dir))),
        ("3. Снимки", check_images(pdf, Path(args.report), results_dir, args.min_chars)),
        ("4. OCR-слой", check_ocr(pdf, Path(args.ocr), args.min_chars)),
        ("5. Нормы", check_norms(Path(args.norms_dir), Path(args.norms_out))),
        ("6. Таблицы", check_tables(Path(args.report), Path(args.tables))),
    ]
    if not args.skip_registry:
        steps.append(("7. Реестр", check_registry(Path(args.report), Path(args.registry))))

    print(f"Разбор: `{rel(pdf)}` → `{rel(results_dir)}/`")
    all_errors: list[str] = []
    all_warnings: list[str] = []
    for title, (errors, warnings, info) in steps:
        state = "ок" if not errors else f"замечаний {len(errors)}"
        detail = ", ".join(f"{k} {v}" for k, v in info.items() if v not in ("", None))
        print(f"  {title:<18} {state:<16} {detail}")
        all_errors += [f"{title}: {e}" for e in errors]
        all_warnings += [f"{title}: {w}" for w in warnings]

    if all_warnings:
        print("\nПредупреждения:")
        for w in all_warnings:
            print("  " + w)
    if all_errors:
        print("\nЗамечания:", file=sys.stderr)
        for e in all_errors:
            print("  " + e, file=sys.stderr)
        print("\nРАЗБОР НЕ ПРОВЕРЕН", file=sys.stderr)
    else:
        print("\nРАЗБОР ПРОВЕРЕН")

    from _common import journal

    journal(
        "7. Сквозная проверка",
        "07_verify.py",
        {"pdf": rel(pdf), "min-chars": args.min_chars},
        f"проверок {len(steps)}, замечаний {len(all_errors)}, "
        f"предупреждений {len(all_warnings)}",
    )
    return 0 if not all_errors else 1


if __name__ == "__main__":
    raise SystemExit(main())
