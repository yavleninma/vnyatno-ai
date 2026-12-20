"""Сверка сумм в текстовых абзацах PPTX с учебным набором фактов."""

import argparse
import json
import posixpath
import re
import sys
import zlib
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


def slide_paths(presentation, relationships):
    targets = {}
    for rel in relationships.findall("{*}Relationship"):
        if rel.get("Type", "").endswith("/slide") and rel.get("TargetMode") != "External":
            target = posixpath.normpath(posixpath.join("ppt", rel.attrib["Target"]))
            targets[rel.attrib["Id"]] = target.removeprefix("/")
    for slide in presentation.findall("{*}sldIdLst/{*}sldId"):
        # r:id отличается от числового id слайда.
        rid = next((v for k, v in slide.items() if k.endswith("}id")), None)
        yield targets[rid]


def scan(path, expected):
    found = {value: [] for value in expected}
    if path.stat().st_size > 100 * MIB:
        raise ValueError
    with ZipFile(path) as archive:
        names = archive.namelist()
        if len(names) > 10000 or len(set(names)) != len(names):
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
        for index, name in enumerate(paths, 1):
            root = read_xml(name)
            if not root.tag.endswith("}sld"):
                raise ValueError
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


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--facts", type=Path, default=DEFAULT_FACTS)
    args = parser.parse_args(argv)
    try:
        facts = json.loads(args.facts.read_text(encoding="utf-8-sig"))["facts"]
        if not isinstance(facts, list) or not facts or any(
            type(f["rub"]) is not int or not isinstance(f["label"], str) for f in facts
        ):
            raise ValueError
        found = scan(args.pptx, (f["rub"] for f in facts))
    except (OSError, ValueError, TypeError, KeyError, BadZipFile, ET.ParseError,
            RuntimeError, EOFError, zlib.error):
        print("Ошибка чтения. Проверьте PPTX, размер презентации и файл фактов.", file=sys.stderr)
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
