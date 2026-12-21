"""Сверка сумм, поиск чисел и проверка структуры слайдов PPTX."""

import argparse
import json
import posixpath
import re
import sys
import zlib
from decimal import Decimal
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZIP_STORED, BadZipFile, ZipFile

DEFAULT_FACTS = Path(__file__).with_name("case") / "facts.json"
MIB = 1024 * 1024
NUMBER = re.compile(
    r"(?:(?P<sign>[−+-])\s*|(?<!\w))"
    r"(?P<num>(?:\d{1,3}(?:[ \xa0\u202f]\d{3})+|\d+)(?:[.,]\d+)?)"
    r"(?:\s*(?P<scale>тыс(?:яч[аи]?)?|млн|миллион(?:а|ов)?|млрд|миллиард(?:а|ов)?)\b)?",
    re.I,
)
FIND_NUMBER = re.compile(
    r"(?<![\w+−-])(?<!\d[.,])[+−-]?"
    r"(?:[0-9]{1,3}(?:[ \xa0\u202f][0-9]{3}(?!\d))+|[0-9]+)"
    r"(?:[.,][0-9]+)?(?!\w|[.,]\d)"
)


def amounts(text):
    for match in NUMBER.finditer(text):
        if match.end() < len(text) and text[match.end()].isalnum():
            continue
        raw = "".join(match["num"].split()).replace(",", ".")
        whole, _, fraction = raw.partition(".")
        scale = (match["scale"] or "").lower()
        places = 0
        if scale.startswith("тыс"):
            places = 3
        elif scale.startswith(("млн", "миллион")):
            places = 6
        elif scale:
            places = 9
        if len(whole) > 20 or fraction[places:].strip("0"):
            continue
        value = int(whole + fraction[:places].ljust(places, "0"))
        yield -value if match["sign"] in ("-", "−") else value


def internal_targets(source, relationships, kind):
    """Связи с частями презентации внутри архива. Внешние адреса не открываем."""
    targets = {}
    for rel in relationships.findall("{*}Relationship"):
        if not rel.get("Type", "").endswith("/" + kind) or rel.get("TargetMode", "Internal") != "Internal":
            continue
        rid, raw = rel.attrib["Id"], rel.attrib["Target"]
        if rid in targets or any(c in raw for c in ":\\?#"):
            raise ValueError
        path = posixpath.normpath(posixpath.join(posixpath.dirname(source), raw)).removeprefix("/")
        if posixpath.dirname(path) != f"ppt/{kind}s" or not path.endswith(".xml"):
            raise ValueError
        targets[rid] = path
    return targets


def slide_paths(presentation, relationships):
    targets = internal_targets("ppt/presentation.xml", relationships, "slide")
    for slide in presentation.findall("{*}sldIdLst/{*}sldId"):
        # r:id отличается от числового id слайда.
        rid = next((v for k, v in slide.items() if k.endswith("}id")), None)
        yield targets[rid]


def slides(path, include_notes=False):
    if path.stat().st_size > 100 * MIB:
        raise ValueError
    with ZipFile(path) as archive:
        names = set(archive.namelist())
        if len(names) > 10000 or len(names) != len(archive.infolist()):
            raise ValueError
        remaining = 32 * MIB

        def read_xml(name):
            nonlocal remaining
            info = archive.getinfo(name)
            if info.compress_type not in (ZIP_DEFLATED, ZIP_STORED):
                raise ValueError
            if info.file_size > min(remaining, 4 * MIB):
                raise ValueError
            remaining -= info.file_size
            data = archive.read(info).decode("utf-8-sig")
            if "<!DOCTYPE" in data or "\0" in data:
                raise ValueError
            return ET.fromstring(data)

        paths = list(slide_paths(read_xml("ppt/presentation.xml"),
                                 read_xml("ppt/_rels/presentation.xml.rels")))
        if not 1 <= len(paths) <= 500 or len(set(paths)) != len(paths):
            raise ValueError
        for name in paths:
            root = read_xml(name)
            if not root.tag.endswith("}sld"):
                raise ValueError
            notes = None
            # Номер файла заметок может отличаться от номера слайда.
            rels = posixpath.join(posixpath.dirname(name), "_rels", posixpath.basename(name) + ".rels")
            if include_notes and rels in names:
                targets = internal_targets(name, read_xml(rels), "notesSlide")
                if len(targets) > 1:
                    raise ValueError
                if targets:
                    notes = read_xml(next(iter(targets.values())))
                    if not notes.tag.endswith("}notes"):
                        raise ValueError
            yield root, notes


def scan(path, expected):
    found = {value: [] for value in expected}
    for index, (root, _) in enumerate(slides(path), 1):
        values = set()
        for paragraph in root.findall(".//{*}p"):
            text = "".join(
                "\n" if node.tag.endswith("}br") else (node.text or "")
                for node in paragraph.iter() if node.tag.endswith(("}t", "}br"))
            )
            values.update(amounts(text))
        for value in found.keys() & values:
            found[value].append(index)
    return found


def text_blocks(root):
    """Одно поле фигуры или ячейка таблицы, даже если внутри несколько абзацев."""
    for shape in root.iter():
        if not shape.tag.endswith(("}sp", "}tc")):
            continue
        ph = shape.find("{*}nvSpPr/{*}nvPr/{*}ph")
        if ph is not None and ph.get("type") in {"sldNum", "sldImg", "dt", "hdr", "ftr"}:
            continue
        # Читаем обычный текст, пропуская автополя вроде a:fld type="slidenum".
        runs = shape.iterfind("{*}txBody/{*}p/{*}r/{*}t")
        if any((node.text or "").strip() for node in runs):
            yield shape


def structure(path):
    for root, notes in slides(path, include_notes=True):
        blocks = sum(1 for _ in text_blocks(root))
        pictures = len(root.findall(".//{*}pic"))
        has_notes = notes is not None and next(text_blocks(notes), None) is not None
        yield blocks, pictures, has_notes


def decimal_value(raw):
    return Decimal("".join(raw.split()).replace(",", ".").replace("−", "-"))


def block_numbers(block):
    for paragraph in block.iterfind(".//{*}p"):
        # Соседние фрагменты одного числа могут иметь разный шрифт.
        text = "".join((run.findtext("{*}t") or "") if run.tag.endswith("}r") else "\n"
                       for run in paragraph)
        for match in FIND_NUMBER.finditer(text):
            if match.end() - match.start() <= 64:
                yield decimal_value(match[0])


def find_numbers(path, query):
    """Точные значения без пересчёта единиц. Храним только номера слайдов."""
    values = [decimal_value(raw) for raw in query]
    found = {value: ([], []) for value in values}
    for index, parts in enumerate(slides(path, include_notes=True), 1):
        for side, root in enumerate(parts):
            if root is None:
                continue
            # В заметках пропускаем колонтитулы и номер слайда.
            blocks = text_blocks(root) if side else (root,)
            hits = {n for block in blocks for n in block_numbers(block) if n in found}
            for n in hits:
                found[n][side].append(index)
    return [found[value] for value in values]


def tables(path):
    """Таблицы DrawingML в слайдах. Считаем сетку, не выводя содержимое ячеек."""
    for root, _ in slides(path):
        result = []
        for table in root.iterfind(".//{*}graphicFrame/{*}graphic/{*}graphicData/{*}tbl"):
            rows = table.findall("{*}tr")
            columns = table.findall("{*}tblGrid/{*}gridCol")
            if not rows or not columns:
                raise ValueError
            # У объединённых ячеек длина строки текста не даёт числа столбцов.
            filled = sum(cell.tag.endswith("}tc") for cell in text_blocks(table))
            result.append((len(rows), len(columns), filled))
        yield result


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--facts", type=Path, default=DEFAULT_FACTS, help="файл сумм для сверки")
    mode.add_argument("--structure", action="store_true", help="посчитать блоки и картинки, проверить наличие заметок")
    mode.add_argument("--tables", action="store_true", help="найти таблицы PowerPoint и показать размеры сетки")
    # После --find идут только числа, в том числе отрицательные дроби вроде -2,5.
    mode.add_argument("--find", nargs=argparse.REMAINDER, help="найти до 32 чисел в слайдах и заметках")
    args = parser.parse_args(argv)
    try:
        if args.find is not None:
            if not 1 <= len(args.find) <= 32 or any(
                len(s) > 32 or not re.fullmatch(r"[+−-]?[0-9]+(?:[.,][0-9]+)?", s) for s in args.find
            ):
                print("Введите до 32 чисел по 32 знака. Для дробей используйте запятую или точку.", file=sys.stderr)
                return 2
            for value, pair in zip(args.find, find_numbers(args.pptx, args.find)):
                body, notes = (", ".join(map(str, pages)) or "нет" for pages in pair)
                print(f"{value} | на слайдах — {body} | в заметках — {notes}")
            return 0
        if args.tables:
            pages = list(tables(args.pptx))
            for page, items in enumerate(pages, 1):
                if not items:
                    print(f"Слайд {page}. Таблиц PowerPoint не найдено.")
                for index, (height, width, filled) in enumerate(items, 1):
                    print(f"Слайд {page}. Таблица {index}. Строк — {height}, столбцов — {width}, "
                          f"ячеек с текстом — {filled}.")
            return 0
        if args.structure:
            rows = list(structure(args.pptx))
            for page, (blocks, pictures, has_notes) in enumerate(rows, 1):
                notes = "есть текст" if has_notes else "нет текста"
                print(f"Слайд {page}. Блоков с текстом — {blocks}, картинок — {pictures}. В заметках {notes}.")
            print("Проверьте в PowerPoint, какие элементы можно редактировать.")
            return 0
        facts = json.loads(args.facts.read_text(encoding="utf-8-sig"))["facts"]
        if not isinstance(facts, list) or not facts or any(
            type(f["rub"]) is not int or not isinstance(f["label"], str) for f in facts
        ):
            raise ValueError
        found = scan(args.pptx, (f["rub"] for f in facts))
    except (OSError, ValueError, TypeError, KeyError, BadZipFile, ET.ParseError,
            RuntimeError, EOFError, zlib.error):
        files = ("PPTX и размер презентации" if args.structure or args.tables or args.find
                 else "PPTX, размер презентации и файл фактов")
        print(f"Ошибка чтения. Проверьте {files}.", file=sys.stderr)
        return 2
    for fact in facts:
        value = fact["rub"]
        pages = ", ".join(map(str, found[value]))
        result = f"найдено на слайдах {pages}" if pages else "не найдено"
        formatted = f"{value:,}".replace(",", " ")
        print(f"{fact['label']} ({formatted} ₽) — {result}")
    print("Проверьте вручную смысл, единицы, видимость текста, графики, картинки и подписи.")
    return 0 if all(found.values()) else 1


if __name__ == "__main__":
    sys.exit(main())
