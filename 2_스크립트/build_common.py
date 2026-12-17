# -*- coding: utf-8 -*-
"""Fill the shared 0511 PowerPoint template.

Use ``build(code, cover, scores, summaries)`` from a date module's main guard.
"""
import os
import tempfile
from pptx import Presentation

_BASE = os.path.dirname(os.path.abspath(__file__))
_TPL = os.path.join(_BASE, "..", "3_템플릿", "0511_flat.pptx")
_DEFAULT_OUT = os.path.join(_BASE, "..", "4_PPTX")

SLIDE_ZODIAC = {
    2:"쥐", 3:"소", 4:"호랑이", 5:"토끼", 6:"용", 7:"뱀",
    8:"말", 9:"양", 10:"원숭이", 11:"닭", 12:"개", 13:"돼지",
}

def set_run_only(para, text):
    """Set paragraph text into its first run, drop the rest (keeps font)."""
    runs = para.runs
    if not runs:
        para.text = text
        return
    runs[0].text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)

def set_score(box, val):
    """Set a 'NN점' box to f'{val}점' robustly, regardless of run count."""
    para = box.text_frame.paragraphs[0]
    runs = para.runs
    para.runs[0].text = str(val)
    jeom_idx = next((i for i, r in enumerate(runs) if "점" in r.text), None)
    if jeom_idx is None:
        runs[0].text = f"{val}점"
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        runs[jeom_idx].text = "점"
        for i, r in enumerate(runs):
            if i not in (0, jeom_idx):
                r._r.getparent().remove(r._r)

def fortune_slots(tf):
    """Group non-empty paragraphs separated by blank ones -> list of [paras]."""
    groups, cur = [], []
    for para in tf.paragraphs:
        if para.text.strip() == "":
            if cur:
                groups.append(cur); cur = []
        else:
            cur.append(para)
    if cur:
        groups.append(cur)
    return groups

def validate_input(code, cover, scores, summaries):
    if not (isinstance(code, str) and len(code) == 4 and code.isascii() and code.isdigit()):
        raise ValueError("날짜 코드는 숫자 네 자리여야 합니다")
    if not isinstance(cover, str) or not cover.strip():
        raise ValueError("표지 날짜가 비었습니다")
    zodiacs = set(SLIDE_ZODIAC.values())
    for label, mapping in (("점수", scores), ("운세", summaries)):
        if not isinstance(mapping, dict) or set(mapping) != zodiacs:
            raise ValueError(f"{label}: 12띠 항목이 필요합니다")
    for zodiac in SLIDE_ZODIAC.values():
        values, rows = scores[zodiac], summaries[zodiac]
        if not isinstance(values, (list, tuple)) or len(values) != 3:
            raise ValueError(f"{zodiac}: 점수 3칸이 필요합니다")
        if not all(type(value) is int for value in values):
            raise ValueError(f"{zodiac}: 점수는 모두 정수여야 합니다")
        if not isinstance(rows, (list, tuple)) or len(rows) != 6:
            raise ValueError(f"{zodiac}: 운세 6칸이 필요합니다")
        for row in rows:
            if (not isinstance(row, (list, tuple)) or len(row) != 2
                    or not all(isinstance(line, str) and line.strip() for line in row)):
                raise ValueError(f"{zodiac}: 각 칸은 비어 있지 않은 운세 두 줄이어야 합니다")


def inspect_template(prs):
    """Resolve every target before changing or saving anything."""
    if len(prs.slides) != 13:
        raise ValueError("양식은 표지와 12띠를 포함해 13장이어야 합니다")
    cover_targets = [para for shape in prs.slides[0].shapes if shape.has_text_frame
                     for para in shape.text_frame.paragraphs if "5월11일" in para.text]
    if len(cover_targets) != 1:
        raise ValueError("표지 날짜 자리표시자는 한 곳이어야 합니다")
    targets = {}
    for sidx, zodiac in SLIDE_ZODIAC.items():
        slide = prs.slides[sidx - 1]
        score_boxes = sorted((sh for sh in slide.shapes if sh.has_text_frame
                              and sh.text_frame.text.strip().endswith("점")
                              and len(sh.text_frame.text.strip()) <= 5),
                             key=lambda s: s.left)
        if (len(score_boxes) != 3
                or any(not box.text_frame.paragraphs[0].runs for box in score_boxes)):
            raise ValueError(f"슬라이드 {sidx} {zodiac}: 점수 상자 3개가 필요합니다")
        boxes = [sh for sh in slide.shapes
                 if sh.has_text_frame and sh.height and sh.height > 4000000]
        if not boxes:
            raise ValueError(f"슬라이드 {sidx} {zodiac}: 운세 상자가 없습니다")
        slots = fortune_slots(max(boxes, key=lambda s: s.height).text_frame)
        if len(slots) != 6:
            raise ValueError(f"슬라이드 {sidx} {zodiac}: 운세 자리표시자 6개가 필요합니다")
        for i, slot in enumerate(slots, 1):
            if len(slot) < 2:
                raise ValueError(f"슬라이드 {sidx} {zodiac}: 운세 {i}번 칸에 문단 2개 이상이 필요합니다")
        targets[zodiac] = score_boxes, slots
    return cover_targets[0], targets


def build(code, cover, scores, summaries, out_dir=None, *, template_path=None):
    """Apply one day's complete values to a validated template."""
    validate_input(code, cover, scores, summaries)
    out_dir = _DEFAULT_OUT if out_dir is None else os.fspath(out_dir)
    prs = Presentation(_TPL if template_path is None else template_path)
    cover_target, targets = inspect_template(prs)
    set_run_only(cover_target, cover)
    for zodiac, (score_boxes, slots) in targets.items():
        for box, value in zip(score_boxes, scores[zodiac]):
            set_score(box, value)
        for slot, (l1, l2) in zip(slots, summaries[zodiac]):
            set_run_only(slot[0], l1)
            set_run_only(slot[1], l2)
            for extra in slot[2:]:
                set_run_only(extra, "")

    # Stage on the same filesystem so save errors leave an earlier output intact.
    output = os.path.join(out_dir, f"{code}.pptx")
    fd, staged = tempfile.mkstemp(prefix=f".{code}.", suffix=".pptx", dir=out_dir)
    os.close(fd)
    try:
        prs.save(staged)
        os.replace(staged, output)
    finally:
        if os.path.exists(staged):
            os.unlink(staged)
    print(f"Saved {code}.pptx")
    print("No warnings; all 12 slides updated.")
