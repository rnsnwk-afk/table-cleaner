#!/usr/bin/env python3
"""Собирает несколько таблиц Excel и CSV в одну чистую.

Сводит разные названия колонок к одному, приводит телефоны, почту, даты и суммы к общему виду,
убирает повторы. Всё спорное не выбрасывает, а выносит на отдельные листы.
"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import tomllib
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

DEFAULT = {
    "Имя": {"type": "name", "names": ["имя", "фио", "клиент", "name", "контактное лицо"]},
    "Телефон": {"type": "phone", "names": ["телефон", "тел", "номер телефона", "моб", "мобильный", "phone", "whatsapp"]},
    "Почта": {"type": "email", "names": ["почта", "email", "e-mail", "эл. почта", "электронная почта", "mail"]},
    "Город": {"type": "text", "names": ["город", "city"]},
    "Дата": {"type": "date", "names": ["дата", "дата заказа", "date"]},
    "Сумма": {"type": "number", "names": ["сумма", "сумма заказа", "итого", "стоимость", "amount", "total"]},
}
TYPES = ("text", "name", "phone", "email", "date", "number")


class TableError(Exception):
    pass


@dataclass
class Column:
    title: str
    type: str = "text"
    names: tuple[str, ...] = ()


@dataclass
class Row:
    values: dict[str, object]
    source: str
    line: int
    problems: list[str] = field(default_factory=list)


@dataclass
class Result:
    columns: list[Column]
    rows: list[Row] = field(default_factory=list)
    repeats: list[tuple[Row, Row]] = field(default_factory=list)
    files: Counter = field(default_factory=Counter)
    unknown: dict[str, list[str]] = field(default_factory=dict)
    fixed: Counter = field(default_factory=Counter)


# ---------- приведение значений: возвращают (значение, проблема) ----------
def squash(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)  # Excel хранит телефоны и номера как 87011234567.0
    return re.sub(r"\s+", " ", re.sub("[\u200b\u200e\u200f\ufeff\u00ad]", "", str(value)).replace("\u00a0", " ")).strip()


def phone(value):
    text = squash(value)
    main = re.split(r"[,;/]|\s(?:доб|вн)", text)[0]
    digits = re.sub(r"\D", "", main)
    if main.strip().startswith("00"):
        digits = digits[2:]
    if len(digits) == 10 and digits[0] in "3479" and not main.strip().startswith("+"):
        digits = "7" + digits
    if len(digits) == 11 and digits[0] == "8" and not main.strip().startswith("+"):
        digits = "7" + digits[1:]
    if len(digits) == 11 and digits[0] == "7":
        return f"+7 {digits[1:4]} {digits[4:7]} {digits[7:9]} {digits[9:]}", ""
    if 11 <= len(digits) <= 15 and digits[0] not in "07" or (len(digits) == 10 and main.strip().startswith("+")):
        return "+" + digits, ""
    return text, f"телефон «{text}» не распознан"


def email(value):
    text = squash(value)
    fixed = text.lower().replace(" ", "").strip(".,;<>").removeprefix("mailto:")
    if re.fullmatch(r"[a-z0-9._%+-]+@([a-z0-9-]+\.)+[a-z]{2,}", fixed) and ".." not in fixed:
        return fixed, ""
    return text, f"почта «{text}» с ошибкой"


def day(value):
    if isinstance(value, datetime):
        return value.date(), ""
    if isinstance(value, date):
        return value, ""
    text = squash(value)
    plain = re.sub(r"[T ]\d{1,2}:\d\d(:\d\d)?.*$|\s*г\.?$", "", text)
    for form in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(plain, form).date(), ""
        except ValueError:
            pass
    return text, f"дата «{text}» не распознана"


def number(value):
    if isinstance(value, bool):
        return squash(value), "вместо числа да или нет"
    if isinstance(value, (int, float)):
        return value, ""
    text = squash(value)
    plain = re.sub(r"(?i)\s|₸|₽|\$|€|тг\.?|тенге|руб\.?|р\.$", "", text)
    if plain.count(",") and plain.count("."):
        plain = plain.replace("," if plain.rfind(".") > plain.rfind(",") else ".", "")
    if re.fullmatch(r"-?\d{1,3}([.,]\d{3}){2,}", plain):
        plain = re.sub("[.,]", "", plain)
    try:
        result = Decimal(plain.replace(",", "."))
        if result.is_finite():
            return (int(result) if result == int(result) else float(result)), ""
    except InvalidOperation:
        pass
    return text, f"число «{text}» не распознано"


def name(value):
    text = squash(value)
    # «ИВАНОВ иван» → «Иванов Иван», но «ТОО» и «де Вильде» не трогаем
    if text.isupper() and len(text) > 5 or text.islower():
        text = " ".join("-".join(x[:1].upper() + x[1:].lower() for x in w.split("-")) for w in text.split())
    return text, ""


def text(value):
    return squash(value), ""


CLEAN = {"text": text, "name": name, "phone": phone, "email": email, "date": day, "number": number}


# ---------- чтение ----------
def read_columns(path: Path | None) -> tuple[list[Column], list[str]]:
    raw, keys = DEFAULT, ["Телефон", "Почта"]
    if path:
        try:
            data = tomllib.loads(path.read_text(encoding="utf-8"))
        except FileNotFoundError:
            raise TableError(f"Нет файла {path}") from None
        except tomllib.TOMLDecodeError as e:
            raise TableError(f"Ошибка в {path.name}: {e}. Русские названия разделов пишутся в кавычках") from None
        raw, keys = data.get("column", {}), data.get("unique", [])
        if not raw:
            raise TableError(f'В {path.name} нет ни одного раздела [column."Название"]')
    columns, used = [], {}
    for title, spec in raw.items():
        kind = spec.get("type", "text")
        if kind not in TYPES:
            raise TableError(f"Колонка {title}: тип {kind} неизвестен, есть {', '.join(TYPES)}")
        names = tuple(dict.fromkeys(key(n) for n in [title, *spec.get("names", [])]))
        for n in names:
            if n in used:
                raise TableError(f"Название «{n}» указано и у «{used[n]}», и у «{title}»")
            used[n] = title
        columns.append(Column(title, kind, names))
    if bad := [k for k in keys if k not in {c.title for c in columns}]:
        raise TableError(f"В unique указана неизвестная колонка: {', '.join(bad)}")
    return columns, keys


def key(title) -> str:
    return squash(title).lower().replace("ё", "е").strip(" .:*")


def sheets(path: Path):
    """(название листа, строки) для каждого листа файла"""
    if path.suffix.lower() in (".csv", ".tsv", ".txt"):
        data = path.read_bytes()
        try:
            body = data.decode("utf-16" if data[:2] in (b"\xff\xfe", b"\xfe\xff") else "utf-8-sig")
        except UnicodeDecodeError:
            body = data.decode("cp1251", "replace")
        head = "\n".join(body.split("\n")[:5])
        yield "", list(csv.reader(io.StringIO(body, newline=""), delimiter=max(";\t,|", key=head.count)))
        return
    from openpyxl import load_workbook

    try:
        book = load_workbook(path, data_only=True)
    except Exception as e:  # noqa: BLE001 openpyxl бросает что угодно на битом файле
        raise TableError(f"{path.name} не открывается: {e}") from None
    for sheet in book.worksheets:
        if sheet.sheet_state == "visible":
            yield sheet.title, [list(r) for r in sheet.iter_rows(values_only=True)]


def find_header(rows: list[list], columns: list[Column]) -> int | None:
    """Над таблицей часто стоит название отчёта, поэтому заголовок ищем в первых 15 строках."""
    known = {n for c in columns for n in c.names}
    best, score = None, 0
    for i, row in enumerate(rows[:15]):
        hits = len({key(v) for v in row} & known)
        if hits > score:
            best, score = i, hits
    return best


def merge(paths: list[Path], columns: list[Column], unique: list[str]) -> Result:
    result, seen = Result(columns), {}
    for path in paths:
        for title, rows in sheets(path):
            label = f"{path.name}, {title}" if title else path.name
            start = find_header(rows, columns)
            if start is None:
                if any(squash(v) for r in rows for v in r):
                    result.unknown[label] = ["знакомых колонок нет, лист пропущен"]
                continue
            place, extra = {}, []
            for i, head in enumerate(rows[start]):
                match = next((c for c in columns if key(head) in c.names), None)
                if match:
                    place.setdefault(match.title, []).append(i)
                elif squash(head):
                    extra.append(squash(head))
            if extra:
                result.unknown[label] = extra
            for line, cells in enumerate(rows[start + 1 :], start + 2):
                row = Row({}, label, line)
                for c in columns:
                    raw = next((cells[i] for i in place.get(c.title, []) if i < len(cells) and squash(cells[i])), None)
                    if raw is None:
                        row.values[c.title] = None
                        continue
                    value, problem = CLEAN[c.type](raw)
                    row.values[c.title] = value
                    if problem:
                        row.problems.append(problem)
                    elif not isinstance(raw, (int, float, date)) and str(value) != str(raw) and c.type != "number":
                        result.fixed[c.title] += 1
                if all(v is None for v in row.values.values()):
                    continue
                if [key(v) for v in cells] == [key(v) for v in rows[start]]:
                    continue  # заголовок, повторённый посреди таблицы
                result.files[label] += 1
                add(result, row, unique, seen)
    return result


def add(result: Result, row: Row, unique: list[str], seen: dict) -> None:
    kinds = {c.title: c.type for c in result.columns}
    marks = []
    for k in unique:
        value = row.values.get(k)
        # по нераспознанному телефону строки не склеиваем: вдруг это разные люди
        if value is not None and not (kinds[k] != "text" and CLEAN[kinds[k]](value)[1]):
            marks.append((k, str(value).lower()))
    first = next((seen[m] for m in marks if m in seen), None)
    if first is None:
        result.rows.append(row)
        first = row
    else:
        result.repeats.append((row, first))
        for title, value in row.values.items():
            if first.values.get(title) is None and value is not None:
                first.values[title] = value  # повтор дополняет пустые поля
    for m in marks:
        seen.setdefault(m, first)


# ---------- запись ----------
def save(result: Result, path: Path) -> None:
    titles = [c.title for c in result.columns]
    if path.suffix.lower() == ".csv":
        guard = lambda v: "" if v is None else f"{v:%d.%m.%Y}" if isinstance(v, date) else "'" + v if isinstance(v, str) and v[:1] in "=+-@" and not re.fullmatch(r"\+[\d ]+", v) else v
        with path.open("w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(titles)
            w.writerows([guard(r.values[t]) for t in titles] for r in result.rows)
        return
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    book = Workbook()
    book.remove(book.active)

    def sheet(title, head, rows, color):
        s = book.create_sheet(title)
        s.append(head)
        for n, row in enumerate(rows, 2):
            for i, value in enumerate(row, 1):
                cell = s.cell(n, i)
                cell.value = value
                if isinstance(value, str):
                    cell.data_type = "s"  # строка «=1+1» остаётся текстом, а не формулой
                elif isinstance(value, date):
                    cell.number_format = "DD.MM.YYYY"
                elif isinstance(value, (int, float)):
                    cell.number_format = "# ##0.##" if isinstance(value, float) else "# ##0"
        for i in range(1, len(head) + 1):
            c = s.cell(1, i)
            c.font, c.fill, c.alignment = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=color), Alignment(vertical="center")
            width = max([len(str(head[i - 1]))] + [len(str(r[i - 1])) for r in rows[:500] if r[i - 1] is not None])
            s.column_dimensions[get_column_letter(i)].width = min(60, max(10, width + 3))
        s.row_dimensions[1].height = 24
        s.freeze_panes = "A2"
        s.auto_filter.ref = f"A1:{get_column_letter(len(head))}{len(rows) + 1}"

    sheet("Данные", titles, [[r.values[t] for t in titles] for r in result.rows], "0B6B45")
    checks = [["; ".join(r.problems), r.source, r.line, *(r.values[t] for t in titles)] for r in [*result.rows, *(x for x, _ in result.repeats)] if r.problems]
    if checks:
        sheet("Проверить", ["Что не так", "Файл", "Строка", *titles], checks, "B3200E")
    if result.repeats:
        sheet("Повторы", ["Файл", "Строка", "Уже есть в", "Строка там", *titles], [[r.source, r.line, f.source, f.line, *(r.values[t] for t in titles)] for r, f in result.repeats], "8A5300")
    book.save(path)


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="tableclean", description="Собирает таблицы Excel и CSV в одну чистую, без повторов.")
    p.add_argument("files", type=Path, nargs="+", help="файлы или папки")
    p.add_argument("-o", "--output", type=Path, default=Path("итог.xlsx"), help="результат .xlsx или .csv (итог.xlsx)")
    p.add_argument("-c", "--columns", type=Path, help="свои колонки, см. columns.example.toml")
    p.add_argument("--force", action="store_true", help="заменить готовый файл")
    a = p.parse_args(argv)
    try:
        columns, unique = read_columns(a.columns)
        if a.output.suffix.lower() not in (".xlsx", ".csv"):
            raise TableError("Результат сохраняется в .xlsx или .csv")
        if a.output.exists() and not a.force:
            raise TableError(f"{a.output} уже есть. Заменить: --force")
        paths = []
        for f in a.files:
            if f.is_dir():
                paths += sorted(x for x in f.iterdir() if x.suffix.lower() in (".xlsx", ".xlsm", ".csv", ".tsv") and not x.name.startswith(("~$", ".")))
            elif not f.is_file():
                raise TableError(f"Нет файла {f}")
            elif f.suffix.lower() == ".xls":
                raise TableError(f"{f.name}: старый формат .xls. Откройте в Excel и сохраните как .xlsx")
            else:
                paths.append(f)
        paths = [x for x in dict.fromkeys(paths) if x.resolve() != a.output.resolve()]
        if not paths:
            raise TableError("Таблиц не найдено")
        r = merge(paths, columns, unique)
        if not r.rows:
            raise TableError("Не нашлось ни одной строки со знакомыми колонками. Опишите свои через --columns")
        save(r, a.output)
    except (TableError, OSError) as e:
        print(f"Ошибка: {e}", file=sys.stderr)
        return 1
    for label, count in r.files.items():
        print(f"{label}: строк {count}")
    for label, names in r.unknown.items():
        print(f"{label}: не взяты колонки {', '.join(names)}" if label in r.files else f"{label}: {names[0]}")
    bad = sum(bool(x.problems) for x in [*r.rows, *(y for y, _ in r.repeats)])
    print(f"\nВ итоге строк: {len(r.rows)}\nПовторов убрано: {len(r.repeats)}\nПриведено к общему виду значений: {sum(r.fixed.values())}\nПроверить вручную строк: {bad}\nФайл: {a.output}")
    return 0


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(errors="replace")  # старая консоль Windows знает не все знаки
    sys.exit(main())
