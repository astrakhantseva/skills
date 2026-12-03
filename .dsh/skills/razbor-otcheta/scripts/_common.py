#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Общие помощники скриптов навыка razbor-otcheta.

Скрипты навыка лежат в `.dsh/skills/razbor-otcheta/scripts/`, рабочая папка —
на четыре уровня выше. Пути по умолчанию считаются от рабочей папки, поэтому
команды можно запускать из любого каталога.

Здесь же собраны правила сверки, общие для реестра и сквозной проверки:
нормализация цитат (`norm`, `fold`), числа (`num_tokens`), даты (`parse_date`),
сверка значения с цитатой (`value_in_quote`) и журнал разбора (`journal`).
"""
from __future__ import annotations

import datetime as dt
import importlib.util
import os
import re
import sys
from pathlib import Path

# .../<рабочая папка>/.dsh/skills/razbor-otcheta/scripts/_common.py
ROOT = Path(__file__).resolve().parents[4]

PDF = ROOT / "Склад" / "Отчет.pdf"
RESULTS = ROOT / "Склад" / "Результаты"
REPORT_MD = RESULTS / "Отчет_текст.md"
OCR_MD = RESULTS / "Отчет_текст_OCR.md"
MAP_MD = RESULTS / "Карта_отчета.md"
REGISTRY_MD = RESULTS / "Реестр_реквизитов.md"
REGISTRY_JSON = RESULTS / "Реестр_реквизитов.json"
CANDIDATES_JSON = RESULTS / "реестр_кандидаты.json"
TABLES_MD = RESULTS / "Таблицы_индекс.md"
JOURNAL_MD = RESULTS / "Журнал_разбора.md"
PARTS_DIR = RESULTS / "Части"
NORMS_DIR = ROOT / "Нормы"
NORMS_MD_DIR = RESULTS / "Нормы"
TESSERACT = Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe")

PAGE_RE = re.compile(r"^\[СТРАНИЦА\s+(\d+)\]\s*$")


def setup() -> None:
    """Русский текст в консоль без искажений."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except Exception:
            pass


def rel(path: Path) -> str:
    """Путь относительно рабочей папки, с прямыми косыми чертами."""
    p = Path(path)
    try:
        p = p.resolve().relative_to(ROOT)
    except ValueError:
        pass
    return p.as_posix()


# ---------------------------------------------------------------------------
# Нормализация и сверка текста
# ---------------------------------------------------------------------------

# Знаки, которые в отчете печатаются по-разному, а означают одно и то же.
_FOLD = {
    "\u00a0": " ", "\u202f": " ", "\u2009": " ", "\u2007": " ",
    "\u200b": "", "\u00ad": "", "\ufeff": "",
    "ё": "е", "Ё": "Е",
    "«": '"', "»": '"', "“": '"', "”": '"', "„": '"', "‟": '"',
    "‘": "'", "’": "'", "‚": "'", "`": "'", "´": "'",
    "—": "-", "–": "-", "‒": "-", "―": "-", "−": "-", "‐": "-", "‑": "-",
    "…": "...",
}
_FOLD_TABLE = str.maketrans(_FOLD)


def norm(text: str) -> str:
    """Свести пробелы, убрать неразрывные пробелы: для сверки цитат дословно."""
    s = (text or "").replace("\u00a0", " ").replace("\u202f", " ")
    return re.sub(r"\s+", " ", s).strip()


def fold(text: str) -> str:
    """Грубая нормализация: регистр, ё, кавычки, тире, переносы по слогу.

    Нужна как второй круг сверки: цитата, набранная со снимка или из чужого
    текста, расходится с отчетом переносом «со- гласно», кавычками-елочками и
    буквой «ё». Совпадение после `fold` принимается с пометкой «сверить».
    """
    s = (text or "").translate(_FOLD_TABLE)
    s = re.sub(r"\s+", " ", s).strip()
    # перенос по слогу: «со- гласно» → «согласно», «Лес- ная» → «Лесная»
    s = re.sub(r"(?<=[а-яёa-z])-\s+(?=[а-яёa-z])", "", s)
    return s.lower()


def flat(text: str) -> str:
    """`fold` без дефисов внутри слова: «соб-ственности» = «собственности».

    Оба сравниваемых текста проходят одну и ту же нормализацию, поэтому
    «кто-то» и «ктото» сравниваются между собой одинаково; для сверки цитат
    это безопасно, а перенос по слогу без пробела иначе не поймать.
    """
    return re.sub(r"(?<=[а-яёa-z])-(?=[а-яёa-z])", "", fold(text))


NUM_RE = re.compile(r"\d{1,3}(?:[ \u00a0]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?")


def num_tokens(text: str) -> list[str]:
    """Числа текста в одном виде: «12 345» и «12345» → «12345»; «1234,5» → «1234.5»."""
    out: list[str] = []
    for m in NUM_RE.finditer(text or ""):
        raw = m.group(0).replace(" ", "").replace("\u00a0", "").replace(",", ".")
        try:
            out.append(f"{float(raw):.10g}")
        except ValueError:
            continue
    return out


MONTHS: dict[str, int] = {
    "январ": 1, "феврал": 2, "март": 3, "апрел": 4, "ма": 5, "июн": 6,
    "июл": 7, "август": 8, "сентябр": 9, "октябр": 10, "ноябр": 11, "декабр": 12,
}
MONTH_NAMES = {
    1: "января", 2: "февраля", 3: "марта", 4: "апреля", 5: "мая", 6: "июня",
    7: "июля", 8: "августа", 9: "сентября", 10: "октября", 11: "ноября", 12: "декабря",
}
DATE_NUMERIC = re.compile(r"\b(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{4})\b")


def parse_date(text: str) -> dt.date | None:
    """Дата из «31.12.2024», «31 декабря 2024 г.», «31 декабря 2024 года»."""
    m = DATE_NUMERIC.search(text or "")
    if m:
        try:
            return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
    m = re.search(r"\b(\d{1,2})\s+([а-яё]+)[а-яё]*\s+(\d{4})", (text or "").lower())
    if not m:
        return None
    word = m.group(2)
    for stem, num in MONTHS.items():
        if word.startswith(stem):
            try:
                return dt.date(int(m.group(3)), num, int(m.group(1)))
            except ValueError:
                return None
    return None


def date_variants(d: dt.date) -> list[str]:
    """Возможные написания даты в отчете."""
    day, month, year = d.day, d.month, d.year
    out = [
        f"{day:02d}.{month:02d}.{year}",
        f"{day}.{month}.{year}",
        f"{day:02d} {MONTH_NAMES[month]} {year}",
        f"{day} {MONTH_NAMES[month]} {year}",
        f"{day:02d} {MONTH_NAMES[month]} {year} г.",
        f"{day:02d}.{month:02d}.{str(year)[2:]}",
    ]
    return out


NO_DATA = ("данных нет", "не подтверждено", "сверить по изображению")
STOP_WORDS = {"объекта", "оценки", "который", "которая", "согласно", "имеется", "указано"}


def value_in_quote(value: str, quote: str) -> str:
    """Сверить значение реквизита с его цитатой.

    Возвращает:
      "skip"   — значение-отметка («данных нет», «не подтверждено», «сверить по
                 изображению»), сверять нечего;
      "exact"  — значение входит в цитату дословно;
      "folded" — входит после нормализации переносов, кавычек, «ё» и регистра;
      "parts"  — целиком не входит (значение приведено к одному виду), но все его
                 числа и опорные слова есть в цитате;
      "weak"   — сходится частично: часть чисел или слов не найдена, цитату надо
                 посмотреть глазами;
      ""       — не сходится: цитата про другое.
    """
    v = norm(value)
    low = v.lower()
    if not v or low.startswith(NO_DATA):
        return "skip"

    d = parse_date(v)
    if d and "руб" not in low:
        q_digits = re.sub(r"\D", "", quote or "")
        for variant in date_variants(d):
            if norm(variant) in norm(quote):
                return "exact"
            if fold(variant) in fold(quote):
                return "folded"
            if flat(variant) in flat(quote):
                return "folded"
            digits = re.sub(r"\D", "", variant)
            if digits and digits in q_digits:
                return "weak"
        return ""

    if norm(v) in norm(quote):
        return "exact"
    if fold(v) in fold(quote):
        return "folded"
    if flat(v) in flat(quote):
        return "folded"

    # Пояснения в скобках («ОЦЕНЩИК_1 (обезличенный заполнитель)») сверяются
    # отдельно: в цитате их может не быть, и словесная сверка из-за них ломается.
    # Отметки «данных нет» в значении тоже убираются: они объясняют отсутствие
    # сведения, а не называют его.
    core = re.sub(r"\([^)]*\)|\[[^\]]*\]", " ", v)
    core = re.sub(r"(?i)(данных нет|не подтверждено|не раскрыт\w*)", " ", core)
    core = re.sub(r"[\s;—–-]+$", "", core).strip(" ;—–-")
    v_tokens = num_tokens(core)
    q_tokens = set(num_tokens(quote))
    weak = False
    if v_tokens:
        missing = [t for t in v_tokens if t not in q_tokens]
        if missing:
            if len(v_tokens) > 2 and len(missing) <= len(v_tokens) // 3:
                weak = True
            else:
                return ""

    stems = [
        w[:5]
        for w in re.findall(r"[а-яёa-z]{5,}", flat(core))
        if w not in STOP_WORDS
    ]
    if stems:
        hit = sum(1 for s in stems if s in flat(quote))
        if hit * 2 < len(stems):
            return ""
        if hit < len(stems):
            weak = True

    if not v_tokens and not stems:
        return "weak"
    return "weak" if weak else "parts"


# ---------------------------------------------------------------------------
# Страницы и таблицы Markdown
# ---------------------------------------------------------------------------

def split_pages(md_text: str) -> dict[int, str]:
    """Разбить текст отчета по маркерам [СТРАНИЦА N]."""
    pages: dict[int, str] = {}
    current: int | None = None
    buf: list[str] = []
    for line in md_text.splitlines():
        m = PAGE_RE.match(line.strip())
        if m:
            if current is not None:
                pages[current] = "\n".join(buf).strip()
            current = int(m.group(1))
            buf = []
        elif current is not None:
            buf.append(line)
    if current is not None:
        pages[current] = "\n".join(buf).strip()
    return pages


def md_cell(value: str) -> str:
    """Ячейка таблицы Markdown: без переводов строк и без голых труб."""
    s = (value or "").replace("\r", " ").replace("\n", " ")
    s = re.sub(r"[ \t]+", " ", s).strip()
    return s.replace("|", "\\|")


def split_row(line: str) -> list[str]:
    """Разобрать строку таблицы Markdown по трубам, не экранированным слешем."""
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    cells = re.split(r"(?<!\\)\|", s)
    return [c.strip().replace("\\|", "|") for c in cells]


def md_table(rows: list[list[str]], header: bool = True) -> str:
    """Таблица Markdown из строк. Пустые строки и хвостовые пустые столбцы убираются."""
    clean = [list(r) for r in rows if any((c or "").strip() for c in r)]
    if not clean:
        return ""
    ncols = max(len(r) for r in clean)
    clean = [r + [""] * (ncols - len(r)) for r in clean]
    while ncols > 1 and all(not r[ncols - 1].strip() for r in clean):
        for r in clean:
            r.pop()
        ncols -= 1
    clean = [[md_cell(c) for c in r] for r in clean]
    if ncols < 2 or len(clean) < 2:
        return "\n".join(" — ".join(c for c in r if c) for r in clean)
    sep = ["---"] * ncols
    out = ["| " + " | ".join(clean[0]) + " |", "| " + " | ".join(sep) + " |"]
    out += ["| " + " | ".join(r) + " |" for r in clean[1:]]
    return "\n".join(out)


def parse_md_tables(text: str) -> list[dict[str, str]]:
    """Строки всех таблиц Markdown: шапка задает имена столбцов."""
    rows: list[dict[str, str]] = []
    header: list[str] | None = None
    for line in text.splitlines():
        if not line.strip().startswith("|"):
            header = None
            continue
        cells = split_row(line)
        if header is None:
            header = [c.lower() for c in cells]
            continue
        if all(re.fullmatch(r":?-{2,}:?", c.strip()) for c in cells if c.strip()):
            continue
        row = {}
        for i, name in enumerate(header):
            row[name] = cells[i] if i < len(cells) else ""
        rows.append(row)
    return rows


def compress_pages(pages: list[int]) -> str:
    """Список страниц в виде «3, 5, 8–12»."""
    nums = sorted(set(pages))
    if not nums:
        return "—"
    out: list[str] = []
    start = prev = nums[0]
    for n in nums[1:]:
        if n == prev + 1:
            prev = n
            continue
        out.append(str(start) if start == prev else f"{start}–{prev}")
        start = prev = n
    out.append(str(start) if start == prev else f"{start}–{prev}")
    return ", ".join(out)


def parse_pages(spec: str) -> list[int]:
    """Разобрать «89,91-94,96» в список страниц."""
    pages: list[int] = []
    for chunk in re.split(r"[,;\s]+", (spec or "").strip()):
        if not chunk:
            continue
        m = re.fullmatch(r"(\d+)\s*[-–:]\s*(\d+)", chunk)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a > b:
                a, b = b, a
            pages.extend(range(a, b + 1))
        elif chunk.isdigit():
            pages.append(int(chunk))
    return sorted(set(pages))


def ru_int(value: int) -> str:
    """Число с пробелами между разрядами: 225 316."""
    return f"{value:,}".replace(",", " ")


def kb_mb(size: int) -> str:
    if size >= 1024 * 1024:
        return f"{size / (1024 * 1024):.1f} МБ"
    return f"{size / 1024:.0f} КБ"


# ---------------------------------------------------------------------------
# Журнал разбора и загрузка соседних скриптов
# ---------------------------------------------------------------------------

JOURNAL_HEAD = """# Журнал разбора

> Запись ведут скрипты навыка `razbor-otcheta`: когда, чем и с какими ключами
> получен каждый файл разбора. Журнал нужен при передаче работы в другую сессию
> и при разборе повторного запуска: по нему видно, что перезаписано и чем.
> Отключить запись: переменная окружения `RAZBOR_NO_JOURNAL=1`.

| Когда | Шаг | Скрипт | Ключи | Итог |
| --- | --- | --- | --- | --- |
"""


def journal(step: str, script: str, params: dict[str, object] | None, result: str) -> None:
    """Дописать строку в `Склад/Результаты/Журнал_разбора.md`."""
    if os.environ.get("RAZBOR_NO_JOURNAL"):
        return
    keys = ", ".join(
        f"{k}={v}" for k, v in (params or {}).items() if v not in (None, "", False, 0)
    ) or "—"
    line = (
        f"| {dt.datetime.now():%d.%m.%Y %H:%M} | {step} | `{script}` | "
        f"{md_cell(keys)} | {md_cell(result)} |"
    )
    try:
        JOURNAL_MD.parent.mkdir(parents=True, exist_ok=True)
        if not JOURNAL_MD.exists():
            JOURNAL_MD.write_text(JOURNAL_HEAD, encoding="utf-8")
        with JOURNAL_MD.open("a", encoding="utf-8") as fh:
            fh.write(line + "\n")
    except OSError:
        pass


def load_module(filename: str):
    """Загрузить соседний скрипт навыка как модуль (имена начинаются с цифры)."""
    path = Path(__file__).with_name(filename)
    name = "razbor_" + re.sub(r"\W", "_", path.stem)
    spec = importlib.util.spec_from_file_location(name, path)
    if spec is None or spec.loader is None:
        raise ImportError(f"не загружается {path}")
    module = importlib.util.module_from_spec(spec)
    sys.modules[name] = module
    spec.loader.exec_module(module)
    return module
