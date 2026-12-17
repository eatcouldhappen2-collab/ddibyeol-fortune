"""Edition-boundary tests with synthetic slide objects and memory only."""
import datetime as dt
import importlib.util
import sys
import types
import unittest
from pathlib import Path
from unittest.mock import patch


def load_module():
    qa = types.ModuleType("qa")
    qa.line_problems = lambda unused, line: []
    qa.width_px = len
    qa.WIDTH_LIMIT = 999
    pptx = types.ModuleType("pptx")
    pptx.Presentation = lambda unused: None
    spec = importlib.util.spec_from_file_location(
        "fortune_memory_edition", Path(__file__).with_name("fortune_memory.py"))
    module = importlib.util.module_from_spec(spec)
    with patch.dict(sys.modules, {"qa": qa, "pptx": pptx}):
        spec.loader.exec_module(module)
    return module


fm = load_module()


def presentation(*cover_parts, total=13):
    def shape(text):
        return types.SimpleNamespace(has_text_frame=True,
                                     text_frame=types.SimpleNamespace(text=text))
    slides = [types.SimpleNamespace(shapes=[shape(text) for text in cover_parts])]
    slides.extend(types.SimpleNamespace(shapes=[]) for _ in range(total - 1))
    return types.SimpleNamespace(slides=slides)


class EditionTest(unittest.TestCase):
    def test_wrong_ambiguous_or_missing_cover_is_rejected(self):
        expected = dt.date(2027, 1, 2)
        for bits in [("2026년 1월2일",), ("1월2일",), ("2027년 1월3일",),
                     ("날짜 없음",), ("2027년 1월2일", "2027년 1월2일")]:
            with self.subTest(bits=bits), patch.object(fm, "Presentation", return_value=presentation(*bits)):
                approved, warnings, matched = fm.extract_pptx(Path("0102.pptx"), expected)
                self.assertFalse(approved)
                self.assertFalse(matched)
                self.assertIn("표지 날짜", warnings[0])

    def test_good_cover_with_legacy_fallback_and_short_deck(self):
        for label, year in (("1월2일", 2026), ("2027년 1월2일 토요일", 2027)):
            with self.subTest(label=label), patch.object(fm, "Presentation", return_value=presentation(label)):
                self.assertTrue(fm.extract_pptx(Path("0102.pptx"), dt.date(year, 1, 2))[2])
        with patch.object(fm, "Presentation", return_value=presentation("2027년 1월2일", total=12)):
            self.assertFalse(fm.extract_pptx(Path("0102.pptx"), dt.date(2027, 1, 2))[2])

    def test_split_cover_year_controls_edition_match(self):
        for bits in [("2027년", "1월2일"), ("1월2일", "2027년")]:
            with self.subTest(bits=bits), patch.object(fm, "Presentation", return_value=presentation(*bits)):
                self.assertFalse(fm.extract_pptx(Path("0102.pptx"), dt.date(2026, 1, 2))[2])
                self.assertTrue(fm.extract_pptx(Path("0102.pptx"), dt.date(2027, 1, 2))[2])
        with patch.object(fm, "Presentation", return_value=presentation("2026년", "2027년", "1월2일")):
            self.assertFalse(fm.extract_pptx(Path("0102.pptx"), dt.date(2027, 1, 2))[2])

    def test_legacy_edition_survives_same_month_day_reharvest(self):
        base = {"l1": "한 줄.", "l2": "두 줄.", "date": "0102", "zodiac": "쥐", "slot": 1,
                "edited": False}
        previous, fresh = dict(base, edited=True), dict(base, year=2027)
        target = {"키": {"source": "키", "variants": {fm.variant_text_key(fresh): fresh}}}
        fm.merge_existing(target, {"키": {"source": "키", "variants": [previous]}},
                          {(2027, "0102", "쥐")})
        variants = list(target["키"]["variants"].values())
        memory = {"entries": {"키": {"variants": variants}}}
        self.assertEqual(len(variants), 2)
        self.assertFalse(fresh["edited"])
        self.assertEqual(fm.valid_candidates(memory, "키", "0102", False, 2027), [previous])
        self.assertEqual(fm.valid_candidates(memory, "키", "0102", False, 2026), [fresh])

    def test_wrong_build_cover_is_not_edit_evidence(self):
        fake = types.SimpleNamespace(is_file=lambda: True, __str__=lambda: "build_0102.py",
                                     read_text=lambda **kw: "COVER = '2026년 1월2일'\nSUMMARIES = {}\n")
        self.assertIsNone(fm.parse_draft(fake, dt.date(2027, 1, 2)))
        self.assertEqual(fm.parse_draft(fake, dt.date(2026, 1, 2)), {})
        self.assertIsNone(fm.cover_date("2027년 2월30일"))

    def test_legacy_build_literal_cover_controls_edition_match(self):
        fake = types.SimpleNamespace(is_file=lambda: True, read_text=lambda **kw: """
SUMMARIES = {'쥐': [('초안 첫 줄.', '초안 둘째 줄.')]}
for sh in prs.slides[0].shapes:
    if sh.has_text_frame and '5월11일' in sh.text_frame.text:
        set_run_only(sh.text_frame.paragraphs[0], '2027년 7월9일 금요일')
""")
        self.assertIsNone(fm.parse_draft(fake, dt.date(2026, 7, 9)))
        draft = fm.parse_draft(fake, dt.date(2027, 7, 9))
        self.assertTrue(fm.approved_variant(draft, ("편집한 첫 줄.", "초안 둘째 줄."), "쥐", 1))


if __name__ == "__main__":
    unittest.main()
