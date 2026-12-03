#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Шаг 5а. OCR-слой страниц без текста.

Страницы, у которых нет текстового слоя (или он короче порога), распознаются
Tesseract'ом локально, без сети. Результат — `Склад/Результаты/Отчет_текст_OCR.md`
с маркерами `[СТРАНИЦА N]` только по распознанным страницам и сводкой качества.
Основной текст `Отчет_текст.md` не меняется: распознанное — отдельный слой.

Распознанное сведение приводится в разборе с пометкой «сверить по изображению»
и номером снимка `<имя отчета>_сN.png` (шаг 5): числа и наименования с OCR
сверяются глазами, источник числа — снимок, а не распознанный текст.

Кэш распознавания лежит в `Склад/Результаты/ocr_кэш.json`: повторный запуск
с ключом `--pages` дописывает страницы, а не стирает прежние. Страница
переснимается только при `--force` или повышении `--dpi`.

Ключи:
  --pdf        путь к отчету (по умолчанию Склад/Отчет.pdf)
  --out        файл Markdown (по умолчанию Склад/Результаты/Отчет_текст_OCR.md)
  --pages      только эти страницы: «89,91-94»
  --min-chars  порог «нет текста» (по умолчанию 50)
  --dpi        разрешение распознавания (по умолчанию 400)
  --psm        режим сегментации Tesseract (по умолчанию 3)
  --lang       языки (по умолчанию rus+eng)
  --force      распознать заново, даже если страница в кэше
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import subprocess
import sys
from pathlib import Path

import fitz

from _common import (
    OCR_MD,
    PDF,
    RESULTS,
    TESSERACT,
    compress_pages,
    journal,
    md_table,
    parse_pages,
    rel,
    setup,
)

CACHE = RESULTS / "ocr_кэш.json"
WORD_RE = re.compile(r"[А-Яа-яЁё]{3,}")
CYR_RE = re.compile(r"[А-Яа-яЁё]")


def tesseract_path(explicit: str | None) -> str | None:
    if explicit:
        return explicit if Path(explicit).exists() else None
    if TESSERACT.exists():
        return str(TESSERACT)
    return shutil.which("tesseract")


def tidy(text: str, page_no: int) -> str:
    """Привести распознанное к читаемому виду, не переписывая содержание."""
    lines = [re.sub(r"\s{2,}", " ", l).strip() for l in text.splitlines()]
    lines = [l for l in lines if l]
    # колонтитул-номер страницы внизу: отдельная строка с одним числом
    if lines and re.fullmatch(r"\d{1,3}", lines[-1]) and int(lines[-1]) == page_no:
        lines.pop()
    merged: list[str] = []
    for line in lines:
        if merged and re.search(r"[а-яёa-z]-$", merged[-1], re.I) and re.match(r"[а-яёa-z]", line, re.I):
            merged[-1] = merged[-1][:-1] + line
        else:
            merged.append(line)
    return "\n".join(merged).strip()


def quality(text: str) -> tuple[int, int, str]:
    words = WORD_RE.findall(text)
    letters = len(CYR_RE.findall(text)) + len(re.findall(r"[A-Za-z]", text))
    total = len(re.sub(r"\s", "", text)) or 1
    share = letters / total
    if len(words) < 15 or share < 0.5:
        verdict = "нечитаемо"
    elif len(words) < 60:
        verdict = "частично"
    else:
        verdict = "читаемо"
    return len(words), int(share * 100), verdict


def ocr_page(doc: fitz.Document, page_no: int, exe: str, dpi: int, psm: int, lang: str) -> str:
    pix = doc[page_no - 1].get_pixmap(dpi=dpi)
    run = subprocess.run(
        [exe, "stdin", "stdout", "-l", lang, "--psm", str(psm)],
        input=pix.tobytes("png"),
        capture_output=True,
    )
    if run.returncode != 0:
        raise RuntimeError(run.stderr.decode("utf-8", "replace").strip()[:300])
    return tidy(run.stdout.decode("utf-8", "replace"), page_no)


def load_cache() -> dict[str, dict]:
    if not CACHE.exists():
        return {}
    try:
        data = json.loads(CACHE.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    return data.get("pages", {}) if isinstance(data, dict) else {}


def write_md(path: Path, pdf: Path, pages: dict[str, dict], exe: str,
             dpi: int, psm: int, lang: str, total: int) -> None:
    nums = sorted(int(p) for p in pages)
    rows = [["Страница", "Слов", "Букв, %", "Качество", "Снимок"]]
    for n in nums:
        info = pages[str(n)]
        words, share, verdict = quality(info["text"])
        rows.append([str(n), str(words), str(share), verdict, f"{pdf.stem}_с{n}.png"])
    summary = md_table(rows)
    parts = [
        "# Текст отчета, распознанный со страниц без текстового слоя",
        "",
        f"> Источник: `{rel(pdf)}`. Страниц в отчете: {total}; распознано: {len(nums)} "
        f"({compress_pages(nums)}).",
        f"> Tesseract: `{exe}`, языки `{lang}`, режим `--psm {psm}`, {dpi} dpi. "
        f"Собрано: {dt.datetime.now():%d.%m.%Y}.",
        "> Это отдельный слой: `Отчет_текст.md` не меняется. Распознанный текст служит "
        "адресом страницы, но не источником чисел: числа и наименования сверяются по "
        "снимку `<имя отчета>_сN.png` (шаг 5) и отмечаются словами «сверить по изображению».",
        "",
        "## Сводка",
        "",
        summary,
        "",
        "«нечитаемо» — снимок страницы без разборчивого текста (фотография, копия низкого "
        "качества): сведения с такой страницы берутся только глазами по снимку.",
        "",
        "## Страницы",
        "",
    ]
    for n in nums:
        info = pages[str(n)]
        parts.append(f"[СТРАНИЦА {n}]")
        parts.append("")
        parts.append(
            f"> Распознано {dt.datetime.fromisoformat(info['at']):%d.%m.%Y %H:%M}, "
            f"{info['dpi']} dpi, --psm {info['psm']}; снимок `{pdf.stem}_с{n}.png`; "
            f"сверить по изображению."
        )
        parts.append("")
        parts.append(info["text"] or "> Текст не распознан: страница читается по снимку.")
        parts.append("")
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(parts), encoding="utf-8")


def main() -> int:
    setup()
    ap = argparse.ArgumentParser(description="OCR-слой страниц без текстового слоя")
    ap.add_argument("--pdf", default=str(PDF))
    ap.add_argument("--out", default=str(OCR_MD))
    ap.add_argument("--pages", default=None, help="только эти страницы: «89,91-94»")
    ap.add_argument("--min-chars", type=int, default=50)
    ap.add_argument("--dpi", type=int, default=400)
    ap.add_argument("--psm", type=int, default=3)
    ap.add_argument("--lang", default="rus+eng")
    ap.add_argument("--tesseract", default=None)
    ap.add_argument("--force", action="store_true")
    args = ap.parse_args()

    pdf = Path(args.pdf)
    if not pdf.exists():
        print(f"Нет файла отчета: {rel(pdf)}", file=sys.stderr)
        return 2
    exe = tesseract_path(args.tesseract)
    if not exe:
        print(
            "Tesseract не найден: нужен C:\\Program Files\\Tesseract-OCR\\tesseract.exe "
            "с языком rus. Разбор идет без OCR-слоя (шаг 5а пропускается), "
            "снимки шага 5 и пометка «сверить по изображению» остаются.",
            file=sys.stderr,
        )
        return 2

    doc = fitz.open(pdf)
    total = doc.page_count
    chars = {i: len(p.get_text("text").strip()) for i, p in enumerate(doc, 1)}
    if args.pages:
        wanted = parse_pages(args.pages)
        bad = [p for p in wanted if p < 1 or p > total]
        if bad:
            print(f"Страниц нет в отчете: {bad}; всего страниц {total}", file=sys.stderr)
            doc.close()
            return 2
    else:
        wanted = [i for i, c in chars.items() if c < args.min_chars]

    cache = load_cache()
    done: list[int] = []
    skipped: list[int] = []
    failed: list[tuple[int, str]] = []
    for page_no in wanted:
        cached = cache.get(str(page_no))
        if cached and not args.force and int(cached.get("dpi", 0)) >= args.dpi:
            skipped.append(page_no)
            continue
        try:
            text = ocr_page(doc, page_no, exe, args.dpi, args.psm, args.lang)
        except Exception as exc:  # noqa: BLE001
            failed.append((page_no, str(exc)))
            continue
        cache[str(page_no)] = {
            "text": text,
            "dpi": args.dpi,
            "psm": args.psm,
            "lang": args.lang,
            "at": dt.datetime.now().isoformat(timespec="seconds"),
        }
        done.append(page_no)

    doc.close()
    if not cache:
        print("Распознавать нечего: страниц без текста нет.", file=sys.stderr)
        return 1

    CACHE.parent.mkdir(parents=True, exist_ok=True)
    CACHE.write_text(
        json.dumps({"source": rel(pdf), "pages": cache}, ensure_ascii=False, indent=1) + "\n",
        encoding="utf-8",
    )
    out = Path(args.out)
    write_md(out, pdf, cache, exe, args.dpi, args.psm, args.lang, total)

    verdicts: dict[str, int] = {}
    for info in cache.values():
        verdicts[quality(info["text"])[2]] = verdicts.get(quality(info["text"])[2], 0) + 1
    print(f"Отчет: {rel(pdf)}; страниц: {total}; "
          f"страниц без текстового слоя: {len(wanted)}")
    print(f"Распознано сейчас: {len(done)} ({compress_pages(done)}); "
          f"из кэша: {len(skipped)} ({compress_pages(skipped)})")
    if failed:
        print("Не распознаны:", file=sys.stderr)
        for page_no, err in failed:
            print(f"  стр. {page_no}: {err}", file=sys.stderr)
    print("Качество распознавания: " + ", ".join(f"{k} — {v}" for k, v in sorted(verdicts.items())))
    print(f"Текст OCR: {rel(out)}")
    print(f"Кэш: {rel(CACHE)}")
    print("Числа и наименования с этих страниц — только по снимку, с пометкой "
          "«сверить по изображению».")
    journal(
        "5а. OCR",
        "05_ocr.py",
        {
            "pdf": rel(pdf),
            "pages": args.pages,
            "dpi": args.dpi,
            "psm": args.psm,
            "lang": args.lang,
            "force": args.force,
        },
        f"страниц к распознаванию {len(wanted)}, распознано {len(done)}, "
        f"из кэша {len(skipped)}, сбоев {len(failed)}",
    )
    return 0 if not failed else 1


if __name__ == "__main__":
    raise SystemExit(main())
