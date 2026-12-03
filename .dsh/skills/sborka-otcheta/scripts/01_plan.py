"""Шаг 1. План сборки: что готово, чего не хватает, какие разделы ждут очереди."""

from __future__ import annotations

import argparse
import re
from pathlib import Path

from _common import load_skeleton, open_book, workspace

TOKEN_RE = re.compile(r"\{\{\s*(calc|words|table)\s*:")


def section_state(path: Path) -> dict:
    if not path.exists():
        return {"exists": False, "chars": 0, "tables": 0, "numbers": 0, "open_tokens": 0}
    text = path.read_text(encoding="utf-8")
    return {
        "exists": True,
        "chars": len(text),
        "tables": len(re.findall(r"\{\{\s*table\s*:", text)),
        "numbers": len(TOKEN_RE.findall(text)),
        "open_tokens": text.count("{{") - text.count("}}"),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="План сборки отчета")
    parser.add_argument("--root", default=None)
    parser.add_argument("--out", default=None)
    args = parser.parse_args()

    ws = workspace(Path(args.root).resolve() if args.root else Path.cwd())
    skeleton = load_skeleton(ws["skeleton"])
    out = Path(args.out) if args.out else ws["plan"]

    sources = []
    for key, label in (("calc", "Расчетный файл Excel"), ("text", "Текст отчета с маркерами страниц"),
                       ("map", "Карта отчета"), ("registry", "Реестр реквизитов")):
        path = ws[key]
        sources.append((label, path, path.exists(), path.stat().st_size if path.exists() else 0))
    norms = sorted((ws["results"] / "Нормы").glob("*.md"))

    ready, missing = [], []
    lines = [
        "# План сборки отчета",
        "",
        f"> Каркас: `{ws['skeleton'].name}`. Волна {skeleton['meta'].get('wave')} — "
        "разделы, которые считаются из расчетного файла.",
        "",
        "## Источники",
        "",
        "| Источник | Файл | Есть | Размер |",
        "| --- | --- | --- | --- |",
    ]
    for label, path, exists, size in sources:
        rel = path.relative_to(ws["base"]) if path.is_relative_to(ws["base"]) else path
        lines.append(f"| {label} | `{rel}` | {'да' if exists else 'нет'} | {size} |")
    lines.append(f"| Тексты норм | `Склад/Результаты/Нормы` | {'да' if norms else 'нет'} | файлов: {len(norms)} |")
    lines.append("")

    lines += [
        "## Разделы",
        "",
        "| № | Раздел | Волна | Часть | Знаков | Таблиц | Чисел с адресом | Состояние |",
        "| --- | --- | --- | --- | ---: | ---: | ---: | --- |",
    ]
    for section in skeleton["sections"]:
        path = ws["parts"] / section["file"]
        state = section_state(path)
        if section["status"] == "assemble":
            if not state["exists"]:
                status = "нет файла части"
                missing.append(section["id"])
            elif state["chars"] < 200:
                status = "часть почти пустая"
                missing.append(section["id"])
            elif state["open_tokens"] != 0:
                status = "незакрытый токен"
                missing.append(section["id"])
            else:
                status = "готова"
                ready.append(section["id"])
        else:
            status = "ждет очереди"
        lines.append(
            f"| {section['id']} | {section['title']} | {section['wave']} | `{section['file']}` | "
            f"{state['chars']} | {state['tables']} | {state['numbers']} | {status} |"
        )
    lines.append("")

    pending = [s for s in skeleton["sections"] if s["status"] != "assemble"]
    if pending:
        lines += ["## Что осталось за волной 1", "",
                  "| № | Раздел | Волна | Источники | Пункты норм | Что нужно |",
                  "| --- | --- | --- | --- | --- | --- |"]
        for section in pending:
            lines.append(
                f"| {section['id']} | {section['title']} | {section['wave']} | "
                f"{', '.join(section['sources'])} | {', '.join(section['fso'])} | {section['note']} |"
            )
        lines.append("")

    lines += ["## Проверка плана", ""]
    if missing:
        lines.append(f"- Не готовы части разделов: {', '.join(missing)}. Сборка начнется только после их заполнения.")
    else:
        lines.append(f"- Волна 1 готова к сборке: разделы {', '.join(ready)}.")
    lines.append(f"- Всего разделов в каркасе: {len(skeleton['sections'])}; "
                 f"собирается в волне 1: {sum(1 for s in skeleton['sections'] if s['status'] == 'assemble')}.")
    if ws["calc"].exists():
        book = open_book(ws["calc"])
        lines.append(f"- Листы расчета: {', '.join(book.sheetnames)}.")
    lines.append("")

    out.write_text("\n".join(lines), encoding="utf-8")
    print(f"План: {out}")
    print(f"Готово разделов: {len(ready)}; не хватает: {len(missing)}")
    return 0 if not missing else 1


if __name__ == "__main__":
    raise SystemExit(main())
