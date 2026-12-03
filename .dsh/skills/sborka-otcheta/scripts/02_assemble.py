"""Шаг 2. Сборка: токены заменяются числами расчета, части склеиваются в один текст."""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

from _common import (cell_address, fmt_cell, get_cell, load_skeleton, md_table, open_book,
                     rub_words, sheet_rows, table_bounds, workspace)

TOKEN_RE = re.compile(r"\{\{\s*(calc|words|table|meta|reg)\s*:([^{}]*?)\s*\}\}|@@tbl:([^\n]+)")
BLOCK_RE = re.compile(r"\{\{\s*(?:sample\s*:\s*(\d+(?:\s*[-–]\s*\d+)?)|/sample\s*)\}\}")

COVER = """<!--cover-->
ОТЧЕТ ОБ ОЦЕНКЕ

рыночной стоимости объекта недвижимости

{{meta:object}}

Дата определения стоимости объекта оценки: {{meta:valuation_date}}

Дата составления отчета: ЗАПОЛНИТЬ

ЗАПОЛНИТЬ (город)
<!--/cover-->
"""


def split_blocks(text: str) -> list[tuple[str | None, str]]:
    """Делит часть на отрезки: вне блока источника адрес None, в блоке — адрес образца."""
    segments: list[tuple[str | None, str]] = []
    position = 0
    current: str | None = None
    for match in BLOCK_RE.finditer(text):
        segments.append((current, text[position:match.start()]))
        current = f"образец стр. {match.group(1)}" if match.group(1) else None
        position = match.end()
    segments.append((current, text[position:]))
    return segments


def expand(segment: str, default: str | None, ctx: dict) -> list[dict]:
    chunks: list[dict] = []
    position = 0
    for match in TOKEN_RE.finditer(segment):
        if match.start() > position:
            chunks.append({"text": segment[position:match.start()], "address": default})
        if match.group(3) is not None:
            ctx["table"] += 1
            caption = match.group(3).strip()
            chunks.append({"text": f"Таблица {ctx['table']}. {caption}", "address": default})
            position = match.end()
            continue
        kind, body = match.group(1), match.group(2).strip()
        if kind in ("calc", "words"):
            address, _, options = body.partition("|")
            address = address.strip()
            cell = get_cell(ctx["book"], address)
            if kind == "words":
                chunks.append({"text": rub_words(cell.value), "address": f"прописью {address}"})
            else:
                number_format = cell.number_format
                fmt = re.search(r"fmt=([^|]+)", options)
                if fmt:
                    number_format = fmt.group(1).strip()
                text = fmt_cell(cell.value, number_format)
                chunks.append({"text": text, "address": address})
        elif kind == "meta":
            text = str(ctx["meta"].get(body, ""))
            if not text:
                raise SystemExit(f"В _meta расчетного файла нет поля «{body}»")
            chunks.append({"text": text, "address": f"_meta.{body}"})
        elif kind == "reg":
            key, _, index = body.partition("#")
            rows = [row for row in ctx["registry"] if row["key"].strip().lower() == key.strip().lower()]
            if not rows:
                raise SystemExit(f"В реестре реквизитов нет поля «{key.strip()}»")
            row = rows[min(len(rows), int(index.strip())) - 1] if index.strip() else rows[0]
            pages = ", ".join(str(page) for page in (row.get("pages") or []))
            chunks.append({"text": str(row["value"]), "address": f"реестр: {row['key']}, стр. {pages}"})
        else:
            sheet, _, options = body.partition("|")
            sheet = sheet.strip()
            caption = ""
            ncols = 7
            first = last = None
            for option in options.split("|"):
                option = option.strip()
                if option.startswith("caption="):
                    caption = option.split("=", 1)[1].strip()
                elif option.startswith("cols="):
                    ncols = int(option.split("=", 1)[1])
                elif option.startswith("rows="):
                    left, _, right = option.split("=", 1)[1].partition("-")
                    first, last = int(left), int(right)
            if sheet not in ctx["book"].sheetnames:
                raise SystemExit(f"В книге нет листа «{sheet}» для токена {match.group(0)}")
            ws = ctx["book"][sheet]
            if first is None:
                first, last = table_bounds(ws, ncols)
            rows = sheet_rows(ws, first, last, ncols)
            if not rows:
                raise SystemExit(f"Таблица листа «{sheet}» пуста")
            ctx["table"] += 1
            head = f"Таблица {ctx['table']}. {caption}" if caption else f"Таблица {ctx['table']}."
            text = "\n\n" + head + "\n\n" + md_table(rows) + "\n\n"
            chunks.append({"text": text, "address": f"таблица {sheet}!A{first}:G{last}"})
        position = match.end()
    if position < len(segment):
        chunks.append({"text": segment[position:], "address": default})
    return chunks


def main() -> int:
    parser = argparse.ArgumentParser(description="Сборка отчета из частей")
    parser.add_argument("--root", default=None)
    parser.add_argument("--parts-dir", default=None)
    parser.add_argument("--out", default=None)
    parser.add_argument("--numbers", default=None)
    args = parser.parse_args()

    ws = workspace(Path(args.root).resolve() if args.root else Path.cwd())
    skeleton = load_skeleton(ws["skeleton"])
    parts = Path(args.parts_dir) if args.parts_dir else ws["parts"]
    out = Path(args.out) if args.out else ws["assembled"]
    numbers_out = Path(args.numbers) if args.numbers else ws["numbers"]

    book = open_book(ws["calc"])
    meta_raw = book["_meta"]["A1"].value
    meta = json.loads(meta_raw).get("model", {}) if isinstance(meta_raw, str) else {}
    registry_path = ws["results"] / "Реестр_реквизитов.json"
    if not registry_path.exists():
        raise SystemExit(f"Нет реестра реквизитов: {registry_path}. Сначала разбор отчета")
    registry = json.loads(registry_path.read_text(encoding="utf-8"))["rows"]
    ctx = {"book": book, "meta": meta, "registry": registry, "table": 0}

    pieces: list[str] = []
    entries: list[dict] = []
    offset = 0

    def add(text: str, address: str | None) -> None:
        nonlocal offset
        if address and text.strip():
            entries.append({
                "value": text.strip()[:120],
                "address": address,
                "start": offset,
                "end": offset + len(text),
            })
        pieces.append(text)
        offset += len(text)

    for address, segment in split_blocks(COVER):
        for chunk in expand(segment, address, ctx):
            add(chunk["text"], chunk["address"])

    included = [s for s in skeleton["sections"] if s["status"] == "assemble"]
    pending = [s for s in skeleton["sections"] if s["status"] != "assemble"]

    manifest = ["\n# СОСТАВ СБОРКИ\n\n",
                f"Собрано разделов: {len(included)}. Ждут очереди: {len(pending)}.\n\n",
                "| № | Раздел | Состояние |", "| --- | --- | --- |"]
    for section in included:
        manifest.append(f"| {section['id']} | {section['title']} | собран |")
    for section in pending:
        manifest.append(f"| {section['id']} | {section['title']} | ждет очереди (волна {section['wave']}) |")
    manifest.append("\n")
    if pending:
        add("\n".join(manifest), None)

    missing = []
    for section in included:
        path = parts / section["file"]
        if not path.exists():
            missing.append(section["id"])
            continue
        text = path.read_text(encoding="utf-8").rstrip() + "\n\n"
        for address, segment in split_blocks(text):
            for chunk in expand(segment, address, ctx):
                add(chunk["text"], chunk["address"])

    if missing:
        raise SystemExit(f"Нет файлов частей для разделов: {', '.join(missing)}")

    text = "".join(pieces)
    if "{{" in text:
        raise SystemExit("В собранном тексте остались токены: " + text[text.find("{{"):text.find("{{") + 60])
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(text, encoding="utf-8")
    numbers_out.write_text(
        json.dumps({"source": str(out), "entries": entries}, ensure_ascii=False, indent=1),
        encoding="utf-8",
    )

    print(f"Собрано: {out} ({len(text)} знаков)")
    print(f"Чисел с адресом: {len(entries)}; таблиц: {ctx['table']}; частей: {len(included)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
