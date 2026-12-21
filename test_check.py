"""Проверки на фрагментах Open XML и учебной презентации из PDF."""

import io
import json
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile

import check


def slide(*runs):
    body = "".join(f"<a:r><a:t>{text}</a:t></a:r>" for text in runs)
    return f'<p:sld xmlns:p="p" xmlns:a="a"><a:p>{body}</a:p></p:sld>'


def block(text, tag="p:sp", placeholder=""):
    props = f'<p:nvSpPr><p:nvPr><p:ph type="{placeholder}"/></p:nvPr></p:nvSpPr>' if placeholder else ""
    return f"<{tag}>{props}<p:txBody><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></{tag}>"


def part(kind, content):
    return (f'<p:{kind} xmlns:p="p" xmlns:a="a"><p:cSld><p:spTree>{content}'
            f'</p:spTree></p:cSld></p:{kind}>')


class CheckTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.pptx = Path(temp.name) / "test.pptx"
        self.facts = Path(temp.name) / "facts.json"

    def build(self, first, second):
        with ZipFile(self.pptx, "w", ZIP_DEFLATED) as z:
            z.writestr("ppt/presentation.xml", """
                <p:presentation xmlns:p="p" xmlns:r="r"><p:sldIdLst>
                <p:sldId id="256" r:id="b"/><p:sldId id="257" r:id="a"/>
                </p:sldIdLst></p:presentation>""")
            z.writestr("ppt/_rels/presentation.xml.rels", """
                <Relationships xmlns="rels">
                <Relationship Id="a" Type="r/slide" Target="slides/slide1.xml"/>
                <Relationship Id="b" Type="r/slide" Target="/ppt/slides/slide2.xml"/>
                </Relationships>""")
            z.writestr("ppt/slides/slide1.xml", second)
            z.writestr("ppt/slides/slide2.xml", first)
            z.writestr("ppt/notesSlides/notesSlide1.xml", slide("110 000"))

    def run_check(self, *values):
        facts = [{"label": "Сумма", "rub": v} for v in values]
        self.facts.write_text(json.dumps({"facts": facts}), encoding="utf-8")
        output = io.StringIO()
        with redirect_stdout(output), redirect_stderr(output):
            status = check.main([str(self.pptx), "--facts", str(self.facts)])
        return status, output.getvalue()

    def run_structure(self):
        output = io.StringIO()
        with redirect_stdout(output), redirect_stderr(output):
            status = check.main([str(self.pptx), "--structure"])
        return status, output.getvalue()

    def run_tables(self):
        output = io.StringIO()
        with redirect_stdout(output), redirect_stderr(output):
            status = check.main([str(self.pptx), "--tables"])
        return status, output.getvalue()

    def run_find(self, *numbers):
        output = io.StringIO()
        with redirect_stdout(output), redirect_stderr(output):
            status = check.main([str(self.pptx), "--find", *numbers])
        return status, output.getvalue()

    def test_find_numbers_in_slides_and_notes(self):
        first = slide("Образец 2024. 24,8 и 0,24. 24 000. 83 и 83. Доля 92,", "20%.")
        # Два абзаца рядом не должны давать 97,8.
        split = block("9</a:t></a:r></a:p><a:p><a:r><a:t>7,8")
        second = part("sld", block("24") + block("83 и 29", "a:tc") + block("−88") + split)
        self.build(first, second)
        with ZipFile(self.pptx, "a", ZIP_DEFLATED) as z:
            for slide_id, text in [(2, "24 и 97.8%"), (1, "88")]:
                z.writestr(f"ppt/slides/_rels/slide{slide_id}.xml.rels",
                           f'<Relationships><Relationship Id="n" Type="r/notesSlide" '
                           f'Target="../notesSlides/notesSlide{slide_id + 5}.xml"/></Relationships>')
                notes = block("92,2", placeholder="sldNum") + block(text, placeholder="body")
                z.writestr(f"ppt/notesSlides/notesSlide{slide_id + 5}.xml", part("notes", notes))
        code, output = self.run_find("24", "83", "92,2", "29", "88", "97,8")
        self.assertEqual(code, 0)
        self.assertEqual(output.splitlines(), [
            "24 | на слайдах — 2 | в заметках — 1",
            "83 | на слайдах — 1, 2 | в заметках — нет",
            "92,2 | на слайдах — 1 | в заметках — нет",
            "29 | на слайдах — 2 | в заметках — нет",
            "88 | на слайдах — нет | в заметках — 2",
            "97,8 | на слайдах — нет | в заметках — 1",
        ])

    def test_find_in_native_table_and_pdf_export(self):
        case = Path(__file__).with_name("case")
        self.pptx = case / "quarter-table.pptx"
        self.assertEqual(self.run_find("4130000"), (0, "4130000 | на слайдах — 1 | в заметках — нет\n"))
        self.pptx = case / "quarter-review.pptx"
        self.assertEqual(self.run_find("110", "160", "160000"), (0,
                         "110 | на слайдах — нет | в заметках — 2\n"
                         "160 | на слайдах — нет | в заметках — 1\n"
                         "160000 | на слайдах — нет | в заметках — нет\n"))

    def test_find_limits_and_no_partial_output(self):
        self.build(slide("−24.80"), slide("83"))
        self.assertEqual(self.run_find("-24,8"), (0, "-24,8 | на слайдах — 1 | в заметках — нет\n"))
        for args in [[], ["24"] * 33, ["1" * 33], ["NaN"], ["23.4.5"], ["1e9"], ["92%"]]:
            self.assertEqual(self.run_find(*args)[0], 2)
        self.assertEqual(self.run_find("777"), (0, "777 | на слайдах — нет | в заметках — нет\n"))
        self.build(slide("24"), "<bad")
        code, output = self.run_find("24")
        self.assertEqual(code, 2)
        self.assertNotIn("24", output)

    def test_table_shape_order_and_privacy(self):
        def row(*values):
            return "<a:tr>" + "".join(block(v, "a:tc").replace("p:txBody", "a:txBody") for v in values) + "</a:tr>"

        def table(rows):
            return ('<p:graphicFrame><a:graphic><a:graphicData><a:tbl>'
                    '<a:tblGrid><a:gridCol/><a:gridCol/></a:tblGrid>' + rows +
                    '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>')

        first = part("sld", "<p:grpSp>" + table(row("Месяц", "Заказы") + row("Апрель", " ")) +
                     "</p:grpSp>" + table(row("Итого", "123456")))
        self.build(first, part("sld", block("Заголовок") + "<p:pic/>"))
        code, output = self.run_tables()
        self.assertEqual(code, 0)
        self.assertEqual(output.splitlines(), [
            "Слайд 1. Таблица 1. Строк — 2, столбцов — 2, ячеек с текстом — 3.",
            "Слайд 1. Таблица 2. Строк — 1, столбцов — 2, ячеек с текстом — 2.",
            "Слайд 2. Таблиц PowerPoint не найдено.",
        ])

    def test_table_scan_fails_without_partial_result(self):
        self.build(part("sld", "<p:pic/>"), part("sld", "<p:graphicFrame><a:graphic><a:graphicData>"
                   "<a:tbl/></a:graphicData></a:graphic></p:graphicFrame>"))
        code, output = self.run_tables()
        self.assertEqual(code, 2)
        self.assertNotIn("Слайд 1", output)

    def test_no_tables_in_pdf_export(self):
        self.pptx = Path(__file__).with_name("case") / "quarter-review.pptx"
        self.assertEqual(list(check.tables(self.pptx)), [[], []])

    def test_native_quarter_table(self):
        self.pptx = Path(__file__).with_name("case") / "quarter-table.pptx"
        self.assertEqual(list(check.tables(self.pptx)), [[(5, 5, 25)]])
        code, output = self.run_check(4130000, 3970000, 160000, 110000)
        self.assertEqual(code, 0)
        self.assertEqual(output.count("найдено на слайдах 1\n"), 4)

    def test_order_runs_and_duplicates(self):
        self.build(slide("4,", "13 мл", "н, 160 тыс."), slide("160 000, 160 тыс. и 3 970 000"))
        code, output = self.run_check(4130000, 3970000, 160000)
        self.assertEqual(code, 0)
        self.assertIn("4 130 000 ₽) — найдено на слайдах 1\n", output)
        self.assertIn("3 970 000 ₽) — найдено на слайдах 2\n", output)
        self.assertIn("160 000 ₽) — найдено на слайдах 1, 2\n", output)

    def test_no_substrings_sign_errors_or_notes(self):
        self.build(slide("14,13 млн, 4,1300001 млн, − 4 130 000"),
                   slide("1 160 000, -160 тыс., 160 млрд, 1600000"))
        code, output = self.run_check(4130000, 160000, 110000)
        self.assertEqual(code, 1)
        self.assertEqual(output.count("не найдено"), 3)

    def test_broken_or_oversized(self):
        self.pptx.write_bytes(b"invalid")
        self.assertEqual(self.run_check(160000)[0], 2)
        for invalid in ("<bad", slide(" " * (4 * check.MIB)), "<!DOCTYPE x>" + slide("")):
            self.build(invalid, slide("160 000"))
            self.assertEqual(self.run_check(160000)[0], 2)

    def test_pdf_export(self):
        self.pptx = Path(__file__).with_name("case") / "quarter-review.pptx"
        code, output = self.run_structure()
        self.assertEqual(code, 0)
        self.assertEqual(output.splitlines()[:2], [
            f"Слайд {i}. Блоков с текстом — 0, картинок — 1. В заметках есть текст." for i in (1, 2)
        ])

    def test_slide_order_text_cells_and_notes(self):
        first = part("sld", "<p:grpSp>" + block("Отчёт") + block("  ") + "<p:pic/></p:grpSp>"
                     + "<a:tbl><a:tr>" + block("Апрель", "a:tc") + "</a:tr></a:tbl>")
        self.build(first, part("sld", block("Итог")))
        number = block("2", placeholder="sldNum")
        field = '<p:sp><p:txBody><a:p><a:fld type="slidenum"><a:t>2</a:t></a:fld></a:p></p:txBody></p:sp>'
        with ZipFile(self.pptx, "a", ZIP_DEFLATED) as z:
            for slide_id, target in [(2, "../notesSlides/notesSlide9.xml"), (1, "/ppt/notesSlides/notesSlide8.xml")]:
                z.writestr(f"ppt/slides/_rels/slide{slide_id}.xml.rels",
                           f'<Relationships><Relationship Id="n" Type="r/notesSlide" Target="{target}"/></Relationships>')
            z.writestr("ppt/notesSlides/notesSlide9.xml", part("notes", number + block("Пример", placeholder="body")))
            z.writestr("ppt/notesSlides/notesSlide8.xml", part("notes", number + field + block(" ", placeholder="body")))
        self.assertEqual(list(check.structure(self.pptx)), [(2, 1, True), (1, 0, False)])

    def test_no_notes_link_or_external_notes(self):
        self.build(slide(""), slide(""))
        with ZipFile(self.pptx, "a") as z:
            z.writestr("ppt/slides/_rels/slide1.xml.rels", """
                <Relationships><Relationship Id="n" Type="r/notesSlide"
                 TargetMode="External" Target="https://example.invalid/notes.xml"/></Relationships>""")
        code, output = self.run_structure()
        self.assertEqual(code, 0)
        self.assertEqual(output.count("В заметках нет текста"), 2)

    def test_notes_respect_part_boundaries_and_limits(self):
        for target, content in [
            ("../other/test.xml", part("notes", block("Лишнее"))),
            ("../notesSlides/test.xml", "<!DOCTYPE x>" + part("notes", "")),
            ("../notesSlides/test.xml", part("notes", " " * (4 * check.MIB))),
        ]:
            with self.subTest(target=target, size=len(content)):
                self.build(slide("1"), slide("2"))
                with ZipFile(self.pptx, "a", ZIP_DEFLATED) as z:
                    z.writestr("ppt/slides/_rels/slide1.xml.rels",
                               f'<Relationships><Relationship Id="n" Type="r/notesSlide" Target="{target}"/></Relationships>')
                    z.writestr("ppt/" + target.removeprefix("../"), content)
                self.assertEqual(self.run_structure()[0], 2)
                self.assertEqual(self.run_find("1")[0], 2)
                self.assertEqual(self.run_check(1, 2)[0], 0)
