"""Синтетические фрагменты Open XML, без данных реальных презентаций."""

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
