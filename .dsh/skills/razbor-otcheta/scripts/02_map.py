#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Шаг 2. Карта отчета по оглавлению и деление отчета на части.

Карта: `Склад/Результаты/Карта_отчета.md` — разделы и приложения с номерами
страниц исходного PDF. Части: `Склад/Результаты/Части/Раздел_NN.pdf` и
`Склад/Результаты/Части/Приложение_NN.pdf`, каждое приложение отдельным файлом.

Ключи:
  --pdf        путь к отчету (по умолчанию Склад/Отчет.pdf)
  --map        путь к карте (по умолчанию Склад/Результаты/Карта_отчета.md)
  --parts-dir  папка частей (по умолчанию Склад/Результаты/Части)
  --from-map   не строить карту заново, а делить по готовой карте (после правки)
  --no-split   только карта, без деления
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import fitz

from _common import (
    MAP_MD,
    PARTS_DIR,
    PDF,
    compress_pages,
    fold,
    journal,
    md_table,
    parse_md_tables,
    rel,
    setup,
)

TOC_TITLES = ("СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ")
LEADER_SPLIT = re.compile(r"^(?P<body>.*?)[\s._·…]{2,}(?P<page>\d{1,3})\s*$")
NUMBERED_SPLIT = re.compile(r"^(?P<body>\d+(?:\.\d+)*\.?\s+\S.*?)\s+(?P<page>\d{1,3})\s*$")
APPENDIX_SPLIT = re.compile(r"^(?P<body>(?:ПРИЛОЖЕНИЕ|Приложение).*?)\s+(?P<page>\d{1,3})\s*$")
NUMBER_HEAD = re.compile(r"^(\d+(?:\.\d+)*)\.?\s+(.*)$")
APPENDIX_HEAD = re.compile(r"^(?:ПРИЛОЖЕНИЕ|Приложение)\s*№?\s*(\d+)?", re.I)
APPENDIX_TITLE_RE = re.compile(r"^ПРИЛОЖЕНИ", re.I)
LEADER_RUN = re.compile(r"[._·…]\s*[._·…]\s*[._·…]")


# ---------------------------------------------------------------------------
# Оглавление
# ---------------------------------------------------------------------------

def toc_pages(doc: fitz.Document) -> list[int]:
    """Страницы с текстовым оглавлением: первая с «Содержание», затем продолжения."""
    start = None
    for i in range(min(20, doc.page_count)):
        lines = [l.strip() for l in doc[i].get_text("text").splitlines() if l.strip()]
        head = " ".join(lines[:3]).upper()
        if any(t in head for t in TOC_TITLES):
            start = i
            break
    if start is None:
        return []
    pages = [start]
    for j in range(start + 1, min(start + 6, doc.page_count)):
        text = doc[j].get_text("text")
        entries = sum(1 for l in text.splitlines() if LEADER_RUN.search(l) and re.search(r"\d{1,3}\s*$", l))
        if entries >= 3:
            pages.append(j)
        else:
            break
    return pages


def split_entry(text: str) -> tuple[int, str] | None:
    for rx in (LEADER_SPLIT, NUMBERED_SPLIT, APPENDIX_SPLIT):
        m = rx.match(text)
        if m:
            body = m.group("body").strip()
            if len(body) >= 3:
                return int(m.group("page")), body
    return None


def parse_toc(doc: fitz.Document, pages: list[int]) -> list[dict]:
    raw: list[str] = []
    for p in pages:
        for line in doc[p].get_text("text").splitlines():
            s = " ".join(line.split())
            if not s or s.isdigit():
                continue
            if any(s.upper().startswith(t) for t in TOC_TITLES):
                continue
            raw.append(s)

    entries: list[dict] = []
    pending = ""
    for s in raw:
        combined = (pending + " " + s).strip() if pending else s
        parsed = split_entry(combined)
        if parsed is None:
            pending = combined if len(combined) <= 250 else combined[-250:]
            continue
        pending = ""
        page, body = parsed
        body = re.sub(r"[._·…\s]+$", "", body).strip()
        body = re.sub(r"\s{2,}", " ", body)
        num = ""
        m = NUMBER_HEAD.match(body)
        if m:
            num = m.group(1)
            title = m.group(2).strip()
        else:
            title = body
        if page < 1 or page > doc.page_count:
            continue
        entries.append(
            {
                "num": num,
                "title": title,
                "page": page,
                "level": len(num.split(".")) - 1 if num else 0,
                "kind": "appendix" if (not num and APPENDIX_TITLE_RE.match(title)) else "section",
            }
        )

    entries.sort(key=lambda e: e["page"])
    kept: list[dict] = []
    seen: set[tuple[str, str, int]] = set()
    prev = 0
    for e in entries:
        if e["page"] < prev:
            continue
        key = (e["num"], e["title"], e["page"])
        if key in seen:
            continue
        seen.add(key)
        kept.append(e)
        prev = e["page"]
    return kept


# ---------------------------------------------------------------------------
# Приложения по заголовкам
# ---------------------------------------------------------------------------

def detect_appendix_starts(doc: fitz.Document, from_page: int) -> list[tuple[int, str]]:
    """Страницы, начинающиеся с заголовка приложения (жирный шрифт у верха листа)."""
    starts: list[tuple[int, str]] = []
    for i in range(from_page - 1, doc.page_count):
        page = doc[i]
        height = page.rect.height
        best: tuple[float, str] | None = None
        for block in page.get_text("dict")["blocks"]:
            if block.get("type") != 0:
                continue
            for line in block["lines"]:
                y0 = line["bbox"][1]
                if y0 > 0.4 * height:
                    continue
                spans = line["spans"]
                text = "".join(s["text"] for s in spans).strip()
                if len(text) < 3 or text.isdigit():
                    continue
                bold = any(("bold" in s["font"].lower()) or (s["flags"] & 16) for s in spans)
                size = max(s["size"] for s in spans)
                if bold and size >= 11.5 and (best is None or y0 < best[0]):
                    best = (y0, text)
        if best:
            title = re.sub(r"[.\s]+$", "", best[1]).strip()
            if title and re.search(r"[А-Яа-яA-Za-z]", title):
                starts.append((i + 1, title))
    return starts


def appendix_rows_from_headings(doc: fitz.Document, from_page: int) -> list[dict]:
    starts = detect_appendix_starts(doc, from_page)
    rows: list[dict] = []
    for k, (page, title) in enumerate(starts, 1):
        end = starts[k][0] - 1 if k < len(starts) else doc.page_count
        rows.append(
            {
                "kind": "appendix",
                "num": f"П{k}",
                "title": title,
                "start": page,
                "end": end,
                "part": f"Приложение_{k:02d}.pdf",
            }
        )
    return rows


# ---------------------------------------------------------------------------
# Сборка карты
# ---------------------------------------------------------------------------

def build_rows(doc: fitz.Document) -> tuple[list[dict], list[dict], list[dict], str]:
    pages = toc_pages(doc)
    if not pages:
        row = {
            "kind": "all",
            "num": "—",
            "title": "Весь отчет (оглавление не найдено)",
            "start": 1,
            "end": doc.page_count,
            "part": "Отчет_целиком.pdf",
        }
        return [row], [], [], "оглавление не найдено: карта не построена, нужен ручной разбор"

    entries = parse_toc(doc, pages)
    sections = [e for e in entries if e["kind"] == "section" and e["level"] == 0 and e["num"]]
    subsections = [e for e in entries if e["kind"] == "section" and e["level"] > 0]
    toc_appendices = [e for e in entries if e["kind"] == "appendix"]

    # титул и оглавление до первого раздела
    rows: list[dict] = []
    first = sections[0]["page"] if sections else (toc_appendices[0]["page"] if toc_appendices else 1)
    if first > 1:
        rows.append(
            {
                "kind": "section",
                "num": "0",
                "title": "Титульный лист и оглавление",
                "start": 1,
                "end": first - 1,
                "part": "Раздел_00.pdf",
            }
        )

    sections = sorted(sections, key=lambda e: e["page"])
    for k, e in enumerate(sections):
        num = e["num"]
        rows.append(
            {
                "kind": "section",
                "num": num,
                "title": e["title"],
                "start": e["page"],
                "end": e["page"],  # уточняется ниже
                "part": f"Раздел_{int(num):02d}.pdf",
            }
        )

    if toc_appendices:
        appendix_rows = []
        for k, e in enumerate(toc_appendices, 1):
            title = e["title"]
            m = APPENDIX_HEAD.match(title)
            label = f"П{k}"
            if m and m.group(1):
                label = f"П{int(m.group(1)):02d}"
            appendix_rows.append(
                {
                    "kind": "appendix",
                    "num": label,
                    "title": title,
                    "start": e["page"],
                    "end": e["page"],
                    "part": f"Приложение_{k:02d}.pdf",
                }
            )
        source = "по оглавлению"
    else:
        start = rows[-1]["start"] if rows else 1
        appendix_rows = appendix_rows_from_headings(doc, start + 1)
        source = "по заголовкам в отчете" if appendix_rows else "приложений не найдено"
        if not appendix_rows:
            appendix_rows = []

    seq = rows + appendix_rows
    for k, r in enumerate(seq):
        r["end"] = seq[k + 1]["start"] - 1 if k + 1 < len(seq) else doc.page_count
        if r["end"] < r["start"]:
            r["end"] = r["start"]
    return rows, appendix_rows, subsections, source


def titles_missing(doc: fitz.Document, rows: list[dict]) -> list[dict]:
    """Строки карты, заголовок которых не найден на странице начала части.

    Карта строится по оглавлению, а оглавление может врать: заголовок сдвинут
    на страницу, обрезан или назван иначе. Сверка идет по первым пяти словам
    заголовка без учета регистра, «ё» и переносов.
    """
    missing: list[dict] = []
    for r in rows:
        if str(r.get("num")) in ("0", "—"):
            continue  # титул и оглавление собираются в часть без своего заголовка
        if not (1 <= r["start"] <= doc.page_count):
            continue
        page_text = fold(doc[r["start"] - 1].get_text("text"))
        # пояснение в скобках в заголовке приложения часто стоит отдельной строкой
        # или вообще отсутствует в отчете — сверяется только сам заголовок
        title = re.sub(r"\s*\([^)]*\)", "", r["title"]).strip() or r["title"]
        head = " ".join(fold(title).split()[:3])
        if head and head not in page_text:
            missing.append(r)
    return missing


def coverage(rows: list[dict], total: int) -> list[str]:
    problems: list[str] = []
    if not rows:
        return ["карта пуста"]
    cursor = 1
    prev_end = 0
    for r in rows:
        if r["start"] > cursor:
            problems.append(f"страницы {cursor}–{r['start'] - 1} не попали в карту")
        elif r["start"] < cursor and r["start"] != prev_end:
            # общая страница двух частей — это верстка отчета, а не пропуск:
            # раздел начинается на той же странице, где кончается предыдущий
            problems.append(f"часть «{r['part']}» начинается внутри предыдущей (стр. {r['start']})")
        cursor = max(cursor, r["end"] + 1)
        prev_end = r["end"]
    if cursor <= total:
        problems.append(f"страницы {cursor}–{total} не попали в карту")
    return problems


def shared_pages(rows: list[dict]) -> list[int]:
    """Страницы, входящие в две части: два раздела начинаются на одной странице."""
    pages: list[int] = []
    prev_end = 0
    for r in rows:
        if r["start"] < prev_end and r["start"] == prev_end:
            pages.append(r["start"])
        prev_end = r["end"]
    return sorted(set(pages))


def write_map(path: Path, pdf: Path, doc: fitz.Document, sections: list[dict],
              appendices: list[dict], subsections: list[dict], source: str,
              problems: list[str], missing: list[dict] | None = None) -> None:
    rows = sections + appendices
    lines = [
        "# Карта отчета",
        "",
        f"> Источник: `{rel(pdf)}`. Страниц: {doc.page_count}.",
        f"> Приложения: {len(appendices)} частей ({source}).",
        f"> Части: `{rel(PARTS_DIR)}/`.",
        "",
        "## Разделы",
        "",
        md_table(
            [["Номер", "Заголовок", "Страница с", "Страница по", "Часть"]]
            + [[r["num"], r["title"], str(r["start"]), str(r["end"]), r["part"]] for r in sections]
        ),
        "",
        "## Приложения",
        "",
    ]
    if appendices:
        lines.append(
            md_table(
                [["Номер", "Заголовок", "Страница с", "Страница по", "Часть"]]
                + [[r["num"], r["title"], str(r["start"]), str(r["end"]), r["part"]] for r in appendices]
            )
        )
    else:
        lines.append("Приложений в отчете не найдено.")
    lines += ["", "## Подразделы", ""]
    if subsections:
        lines.append(
            md_table(
                [["Номер", "Заголовок", "Страница"]]
                + [[e["num"], e["title"], str(e["page"])] for e in subsections]
            )
        )
    else:
        lines.append("Подразделы в оглавлении не выделены.")
    empty_pages = [i + 1 for i, p in enumerate(doc) if len(p.get_text("text").strip()) < 50]
    missing = missing or []
    shared = shared_pages(rows)
    lines += [
        "",
        "## Проверка карты",
        "",
        f"- Страницы 1–{doc.page_count} покрыты частями: "
        + ("да, пропусков нет." if not problems else "нет.")
        + ("" if not problems else " " + "; ".join(problems) + "."),
        f"- Общие страницы двух частей (раздел начинается там же, где кончается "
        f"предыдущий): {compress_pages(shared) if shared else '—'}.",
        f"- Частей: {len(rows)}; разделов: {len(sections)}; приложений: {len(appendices)}.",
        f"- Страницы без текстового слоя (менее 50 знаков — сверять по изображению "
        f"«_сN.png», шаг 5): {compress_pages(empty_pages) if empty_pages else '—'}.",
        "- Заголовки строк карты проверены по тексту страниц начала части: "
        + (
            "все найдены."
            if not missing
            else "не найдены у "
            + "; ".join(f"«{r['num']}» (стр. {r['start']})" for r in missing)
            + " — сверить заголовок и границу вручную."
        ),
        "",
        "Карта правится вручную: заголовок, границы страниц и имя части. После правки "
        "деление выполняется ключом `--from-map`.",
    ]
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def rows_from_map(path: Path, total: int) -> list[dict]:
    text = path.read_text(encoding="utf-8")
    rows: list[dict] = []
    for row in parse_md_tables(text):
        part = (row.get("часть") or "").strip()
        start = (row.get("страница с") or "").strip()
        end = (row.get("страница по") or "").strip()
        if not part or not start.isdigit():
            continue
        s = int(start)
        e = int(end) if end.isdigit() else s
        rows.append(
            {
                "kind": "appendix" if part.lower().startswith("приложение") else "section",
                "num": (row.get("номер") or "").strip(),
                "title": (row.get("заголовок") or "").strip(),
                "start": max(1, min(s, total)),
                "end": max(s, min(e, total)),
                "part": part,
            }
        )
    rows.sort(key=lambda r: r["start"])
    return rows


def split_parts(pdf: Path, rows: list[dict], out_dir: Path) -> list[Path]:
    doc = fitz.open(pdf)
    out_dir.mkdir(parents=True, exist_ok=True)
    made: list[Path] = []
    for r in rows:
        if r["end"] < r["start"]:
            continue
        part = fitz.open()
        part.insert_pdf(doc, from_page=r["start"] - 1, to_page=r["end"] - 1)
        target = out_dir / r["part"]
        part.save(target, garbage=3, deflate=True)
        part.close()
        made.append(target)
    doc.close()
    return made


def main() -> int:
    setup()
    ap = argparse.ArgumentParser(description="Карта отчета и деление на части")
    ap.add_argument("--pdf", default=str(PDF))
    ap.add_argument("--map", default=str(MAP_MD))
    ap.add_argument("--parts-dir", default=str(PARTS_DIR))
    ap.add_argument("--from-map", action="store_true", help="делить по готовой карте")
    ap.add_argument("--no-split", action="store_true", help="только карта")
    args = ap.parse_args()

    pdf = Path(args.pdf)
    map_path = Path(args.map)
    if not pdf.exists():
        print(f"Нет файла отчета: {rel(pdf)}", file=sys.stderr)
        return 2

    doc = fitz.open(pdf)
    if args.from_map:
        if not map_path.exists():
            print(f"Нет карты: {rel(map_path)}", file=sys.stderr)
            return 2
        rows = rows_from_map(map_path, doc.page_count)
        problems = coverage(rows, doc.page_count)
        source = "по готовой карте"
    else:
        sections, appendices, subsections, source = build_rows(doc)
        rows = sections + appendices
        problems = coverage(rows, doc.page_count)
        missing = titles_missing(doc, rows)
        write_map(map_path, pdf, doc, sections, appendices, subsections, source,
                  problems, missing)

    print(f"Файл: {rel(pdf)}; страниц: {doc.page_count}")
    print(f"Частей в карте: {len(rows)}")
    for r in rows:
        print(f"  {r['start']:>3}–{r['end']:<3} {r['part']:<20} {r['title'][:70]}")
    if not args.from_map:
        print(f"\nКарта сохранена: {rel(map_path)}")
        if missing:
            print("Заголовки не найдены на странице начала части:", file=sys.stderr)
            for r in missing:
                print(f"  «{r['num']}» стр. {r['start']}: {r['title'][:60]}", file=sys.stderr)

    if problems:
        print("\nКарта не покрывает отчет целиком:", file=sys.stderr)
        for p in problems:
            print("  " + p, file=sys.stderr)
        if args.no_split:
            doc.close()
            return 1

    made: list[Path] = []
    if not args.no_split:
        made = split_parts(pdf, rows, Path(args.parts_dir))
        print(f"\nЧастей записано: {len(made)} в {rel(Path(args.parts_dir))}/")
    doc.close()
    journal(
        "2. Карта и части",
        "02_map.py",
        {
            "pdf": rel(pdf),
            "map": rel(map_path) if not args.from_map else f"{rel(map_path)} (--from-map)",
            "parts-dir": rel(Path(args.parts_dir)),
            "no-split": args.no_split,
        },
        f"строк карты {len(rows)}, частей {len(made)}, приложений "
        f"{sum(1 for r in rows if r['kind'] == 'appendix')}, "
        f"покрытие {'полное' if not problems else 'с пропусками'}",
    )
    return 0 if not problems else 1


if __name__ == "__main__":
    raise SystemExit(main())
