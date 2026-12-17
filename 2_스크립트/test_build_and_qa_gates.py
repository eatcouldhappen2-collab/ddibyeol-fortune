"""Verify rendering and CLI gates using synthetic shapes and arguments only."""
from contextlib import redirect_stdout
import io
from pathlib import Path
import sys
import tempfile
import types
import unittest
from unittest.mock import Mock, patch

from pptx import Presentation
from pptx.util import Inches

import build_0709
import build_common as bc
import qa
import qa_check


def fixture(cover_labels=("5월11일",), *, final_slots=6, single_paragraph=False):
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
        paragraphs = [f"자리 {i} 첫 줄\n둘째 줄" for i in range(size)]
        if slide_number == 13 and single_paragraph:
            paragraphs[-1] = "자리 마지막 한 줄"
        box.text = "\n\n".join(paragraphs)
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

    def test_invalid_score_values_never_open_template(self):
        scores, rows = inputs()
        for value in (None, "", " ", "누락", True):
            with self.subTest(value=value), patch.object(bc, "Presentation") as presentation:
                scores["돼지"] = (80, value, 90)
                with self.assertRaisesRegex(ValueError, "돼지: 점수"):
                    bc.build("0102", "2027년 1월2일", scores, rows)
                presentation.assert_not_called()

    def test_single_paragraph_slot_is_rejected_before_save(self):
        scores, rows = inputs()
        deck = fixture(single_paragraph=True)
        before = deck.slides[0].shapes[0].text
        deck.save = Mock()
        with patch.object(bc, "Presentation", return_value=deck):
            with self.assertRaisesRegex(ValueError, "슬라이드 13 돼지: 운세 6번 칸에 문단"):
                bc.build("0102", "2027년 1월2일", scores, rows)
        self.assertEqual(deck.slides[0].shapes[0].text, before)
        deck.save.assert_not_called()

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
            for slide_number, zodiac in bc.SLIDE_ZODIAC.items():
                shapes = deck.slides[slide_number - 1].shapes
                self.assertEqual([shapes[i].text for i in range(3)], ["30점", "40점", "50점"])
                self.assertEqual(shapes[3].text, "\n\n".join("\n".join(row) for row in rows[zodiac]))

    def test_0709_rejects_incomplete_input_and_preserves_output_on_save_failure(self):
        scores, rows = inputs()
        with tempfile.TemporaryDirectory(dir=Path(__file__).resolve().parent) as directory:
            path = Path(directory)
            fixture().save(str(path / "0511.pptx"))
            output = path / "0709.pptx"
            output.write_bytes(b"previous output")
            with patch.multiple(build_0709, _TPL=path, _OUT=path, SCORES=scores, SUMMARIES=rows):
                last = rows["돼지"].pop()
                with self.assertRaisesRegex(ValueError, "돼지: 운세 6칸"):
                    build_0709.main()
                self.assertEqual(output.read_bytes(), b"previous output")
                rows["돼지"].append(last)

                def fail_save(_deck, staged):
                    self.assertNotEqual(Path(staged), output)
                    Path(staged).write_bytes(b"interrupted save")
                    raise OSError("synthetic save failure")

                with patch("pptx.presentation.Presentation.save", new=fail_save):
                    with self.assertRaisesRegex(OSError, "synthetic save failure"):
                        build_0709.main()
                self.assertEqual(output.read_bytes(), b"previous output")
                self.assertEqual(sorted(p.name for p in path.iterdir()), ["0511.pptx", "0709.pptx"])


def qa_module():
    rows = {z: [(f"Sample line {i * 12 + j * 2:02x}", f"Sample line {i * 12 + j * 2 + 1:02x}")
                for j in range(6)] for i, z in enumerate(bc.SLIDE_ZODIAC.values())}
    return types.SimpleNamespace(SUMMARIES=rows)


class TestQaStatus(unittest.TestCase):
    def test_width_qa_returns_pass_and_fail(self):
        module = qa_module()
        with patch.dict(sys.modules, {"build_0102": module}):
            with redirect_stdout(io.StringIO()) as stdout:
                self.assertEqual(qa.main(["0102"]), 0)
            self.assertIn("RESULT: PASS", stdout.getvalue())
            module.SUMMARIES["돼지"][-1] = ("short", "Sample line 8f")
            with redirect_stdout(io.StringIO()) as stdout:
                self.assertEqual(qa.main(["0102"]), 1)
            self.assertIn("RESULT: FAIL", stdout.getvalue())

    def test_legacy_qa_returns_pass_and_fail(self):
        module = qa_module()
        with patch.dict(sys.modules, {"build_0102": module}):
            with redirect_stdout(io.StringIO()) as stdout:
                self.assertEqual(qa_check.main(["0102"]), 0)
            self.assertIn("RESULT: PASS", stdout.getvalue())
            module.SUMMARIES["돼지"][-1] = ("short", "Sample line 8f")
            with redirect_stdout(io.StringIO()) as stdout:
                self.assertEqual(qa_check.main(["0102"]), 1)
            self.assertIn("RESULT: FAIL-1", stdout.getvalue())

    def test_legacy_qa_self_check_failure_changes_final_result(self):
        with (patch.dict(sys.modules, {"build_0102": qa_module()}),
              patch.dict(qa_check._BOSEYO_TESTS, {"읽어 보세요": []}),
              redirect_stdout(io.StringIO()) as stdout):
            self.assertEqual(qa_check.main(["0102"]), 1)
        self.assertIn("test failures: 1", stdout.getvalue())
        self.assertEqual([line for line in stdout.getvalue().splitlines() if line.startswith("RESULT:")],
                         ["RESULT: FAIL-1"])


if __name__ == "__main__":
    unittest.main()
