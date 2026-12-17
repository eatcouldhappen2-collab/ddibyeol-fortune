"""Verify rendering and CLI gates using synthetic shapes and arguments only."""
from contextlib import redirect_stdout
import io
import itertools
import types
import unittest
from unittest.mock import Mock, patch

from pptx import Presentation
from pptx.util import Inches

import build_common as bc
import qa
import qa_check


def fixture(cover_labels=("5월11일",), *, final_slots=6):
    deck = Presentation()
    blank = deck.slide_layouts[6]
    cover = deck.slides.add_slide(blank)
    for i, label in enumerate(cover_labels):
        box = cover.shapes.add_textbox(Inches(i), 0, Inches(3), Inches(1))
        box.text = label
    for slide_number, _ in bc.SLIDE_ZODIAC.items():
        slide = deck.slides.add_slide(blank)
        for i in range(3):
            box = slide.shapes.add_textbox(Inches(i), 0, Inches(1), Inches(1))
            box.text = "10점"
        box = slide.shapes.add_textbox(0, Inches(1), Inches(5), Inches(5))
        size = final_slots if slide_number == 13 else 6
        box.text = "\n\n".join(f"자리 {i} 첫 줄\n둘째 줄" for i in range(size))
    return deck


def inputs():
    return ({z: (30, 40, 50) for z in bc.SLIDE_ZODIAC.values()},
            {z: [("합성 문장 첫 번째 줄로 입력 형식을 검증합니다.",
                   "합성 문장 두 번째 줄로 입력 형식을 검증합니다.") for _ in range(6)]
             for z in bc.SLIDE_ZODIAC.values()})


class TestBuildGate(unittest.TestCase):
    def test_incomplete_inputs_never_open_template(self):
        scores, rows = inputs()
        rows["돼지"].pop()
        with patch.object(bc, "Presentation") as presentation:
            with self.assertRaisesRegex(ValueError, "운세 6칸"):
                bc.build("0102", "2027년 1월2일", scores, rows)
            presentation.assert_not_called()

    def test_missing_or_ambiguous_cover_and_last_slide_fail_before_edit(self):
        scores, rows = inputs()
        for deck in (fixture(()), fixture(("5월11일",) * 2), fixture(final_slots=5)):
            deck.save = Mock()
            with (patch.object(bc, "Presentation", return_value=deck),
                  patch.object(bc, "set_run_only") as edit):
                with self.assertRaises(ValueError):
                    bc.build("0102", "2027년 1월2일", scores, rows)
                edit.assert_not_called()
                deck.save.assert_not_called()

    def test_save_failure_never_replaces_valid_destination(self):
        scores, rows = inputs()
        deck = fixture()
        deck.save = Mock(side_effect=OSError("synthetic save failure"))
        with (patch.object(bc, "Presentation", return_value=deck),
              patch.object(bc.tempfile, "mkstemp", return_value=(900, "staged.pptx")),
              patch.object(bc.os, "close"), patch.object(bc.os, "replace") as replace,
              patch.object(bc.os.path, "exists", return_value=True),
              patch.object(bc.os, "unlink") as unlink):
            with self.assertRaisesRegex(OSError, "synthetic"):
                bc.build("0102", "2027년 1월2일", scores, rows, out_dir="output")
            replace.assert_not_called()
            unlink.assert_called_once_with("staged.pptx")

    def test_valid_render_publishes_only_staged_output(self):
        scores, rows = inputs()
        deck = fixture()
        deck.save = Mock()
        with (patch.object(bc, "Presentation", return_value=deck),
              patch.object(bc.tempfile, "mkstemp", return_value=(900, "staged.pptx")),
              patch.object(bc.os, "close"), patch.object(bc.os, "replace") as replace,
              patch.object(bc.os.path, "exists", return_value=False),
              redirect_stdout(io.StringIO())):
            bc.build("0102", "2027년 1월2일", scores, rows, out_dir="output")
            deck.save.assert_called_once_with("staged.pptx")
            replace.assert_called_once_with("staged.pptx", bc.os.path.join("output", "0102.pptx"))
            self.assertEqual(deck.slides[0].shapes[0].text, "2027년 1월2일")


class TestQaStatus(unittest.TestCase):
    def test_width_qa_returns_pass_and_fail(self):
        module = types.SimpleNamespace(SUMMARIES={})
        identifier = "0102"
        with (patch.object(qa.importlib, "import_module", return_value=module),
              patch.object(qa, "check", side_effect=[([], [], 0), (["synthetic"], [], 1)]),
              redirect_stdout(io.StringIO())):
            self.assertEqual(qa.main([identifier]), 0)
            self.assertEqual(qa.main([identifier]), 1)

    def test_legacy_qa_returns_pass_and_fail(self):
        _, rows = inputs()
        module = types.SimpleNamespace(SUMMARIES=rows)
        counts = itertools.count()
        with (patch.object(qa_check.importlib, "import_module", return_value=module),
              redirect_stdout(io.StringIO())):
            with patch.object(qa_check, "ecls", side_effect=lambda _s: next(counts)):
                self.assertEqual(qa_check.main(["0102"]), 0)
            self.assertEqual(qa_check.main(["0102"]), 1)


if __name__ == "__main__":
    unittest.main()
