# -*- coding: utf-8 -*-
"""QA for daily-fortune summaries. Enforces, per date module build_MMDD:
  (HARD) every line fits ONE physical line in the slide textbox (no wrap),
         measured in pixels with the rendering metric (KBIZ Myeongjo M @ export scale);
  (VAR)  no readable vertical ending pattern across the 12 zodiacs per slot/line;
  (VAR)  no monotone ending within a zodiac;
  (MIN)  no over-compressed line (>= MIN_CHARS).
Usage: py qa.py 0709    (run from this folder; arg = MMDD code, e.g. 0709 = July 9)"""
import importlib, os, sys, re
from unittest.mock import patch
from collections import Counter
from PIL import ImageFont

ZOD = ["쥐","소","호랑이","토끼","용","뱀","말","양","원숭이","닭","개","돼지"]

# ---- physical-line width model (mirrors PNG export) ----
# slide 7.5in -> 1500px (200 px/in); fortune font 20pt; textbox usable width 5.075in.
FONT_PX  = 20/72*200          # ~55.56 px
# Calibrated to ground truth: PowerPoint COM (real font a아시아명조M @20pt, 5.075in box).
# Re-measured 2026-09-11 by writing test strings into the live shape via COM and reading
# back the autofit-resized shape height: no-wrap confirmed up to 951px, wrap confirmed at
# 1001px (KBIZ-proxy width). Old 915px boundary was stale/over-conservative (documented
# false-positive overflow flags on 0907/0914/0831 that never actually wrapped in PowerPoint).
USABLE   = 950              # px wrap boundary (KBIZ proxy, ground-truth calibrated 2026-09-11)
WIDTH_LIMIT = 935          # px hard cap
_FONT_PATH = os.environ.get("FORTUNE_QA_FONT", "C:/Windows/Fonts/KBIZ한마음명조 M.ttf")
if not os.path.isfile(_FONT_PATH):
    sys.exit(f"폰트를 찾을 수 없습니다: {_FONT_PATH}\n"
             f"'KBIZ한마음명조 M' 폰트를 설치하거나, 환경변수 FORTUNE_QA_FONT로 폰트 경로를 지정하세요.")
_FONT = ImageFont.truetype(_FONT_PATH, int(round(FONT_PX)))
def width_px(line):
    return _FONT.getbbox(line)[2]

MIN_CHARS = 12

# ---- house style: quantity + unit written WITHOUT a space ----
# '한잔'(O) / '한 잔'(X), '두번'(O) / '두 번'(X)
_QTY  = "한두|두세|서너|너덧|다섯|여섯|일곱|여덟|아홉|한|두|세|네|열|몇"
_UNIT = ("잔|번|개|명|마리|병|그릇|끼|살|달|해|시간|가지|걸음|송이|모금|술|입|"
         "방울|자루|켤레|권|장|통|줄|판|알|척|대|칸|평|채|점|조각|봉지")
_QU = re.compile(rf"(?<![가-힣])({_QTY})\s+({_UNIT})(?=[을를이가은는에도와과로으의만\s\.\!\?\,]|$)")
def qty_unit_violations(line):
    return [m.group(0) for m in _QU.finditer(line)]

# ---- house style: auxiliary '보세요'/'봐요' spacing by preceding-word length ----
# 앞말 2글자 이하 -> 붙임('먹어보세요'); 3글자 이상 -> 띔('건드려 보세요').
# Only applies to auxiliary 보다 (앞말 = ~아/어/여 connective form, open syllable).
# '봐요'는 3글자 이하 -> 붙임, 4글자 이상 -> 띔; 합쇼체(~니다)는 해요체로 통일.
_CONN_MED = {0,1,3,4,5,6,9,10,14,15}   # ㅏㅐㅒㅓㅔㅕㅘㅙㅝㅞ
def _is_conn(ch):
    if not ("가" <= ch <= "힣"): return False
    b = ord(ch) - 0xAC00
    return b % 28 == 0 and (b // 28) % 21 in _CONN_MED   # open syllable + 아/어/여 vowel
# ---- forbidden awkward collocations (from editorial corrections) ----
BAD_PHRASES = {
    "결과를 맺": "결실을 맺",
    "지혜를 펴": "지혜를 발휘",
    "불안한 수": "불안한 운/기운",
    "걱정 만들": "걱정 키우",
    "걱정을 만들": "걱정을 키우",
    "정을 만들": "정을 쌓",
    "불안을 던지": "불안을 떨치",
    "불안은 던지": "불안은 떨치",
    "서둘 일": "서두를 일",
}
def phrase_violations(line):
    return [(b, g) for b, g in BAD_PHRASES.items() if b in line]

def boseyo_violations(line):
    out = []
    for m in re.finditer("보세요", line):
        i = m.start()
        if i == 0: continue
        before = line[:i]
        if before.endswith(" "):
            toks = before.split()
            if toks and _is_conn(toks[-1][-1]) and len(toks[-1]) <= 2:
                out.append(f"'{toks[-1]} 보세요' → 붙여쓰기 '{toks[-1]}보세요'")
        else:
            k, run = i - 1, ""
            while k >= 0 and "가" <= line[k] <= "힣":
                run = line[k] + run; k -= 1
            if run and _is_conn(run[-1]) and len(run) >= 3:
                out.append(f"'{run}보세요' → 띄어쓰기 '{run} 보세요'")
    return out

# 본용언 '보다'와 쓰는 명사.
_BWAYO_MAIN_VERBS = frozenset({"손해", "피해", "이익", "이득", "덕", "재미", "득", "효과", "덕분"})
# 연결형의 끝음절과 겹치는 명사·부사, 조사처럼 쓰는 말(~을 통해 봐요)은 낱말 전체로 제외한다.
_BWAYO_NOUN_EXCEPTIONS = frozenset({
    "이해", "오해", "화해", "방해", "양해", "올해", "새해", "영어", "단어", "언어",
    "참여", "기여", "급여", "배려", "염려", "격려", "고려", "우려",
    "통해", "위해", "대해",
    "지난해", "그해", "한해", "재해", "견해", "국어", "용어", "오히려", "도리어", "더불어", "여러", "일부러",
})
_BWAYO_CONNECTIVE_ENDINGS = frozenset("해돼아어여려러겨져쳐켜혀텨뎌셔펴껴워줘둬눠꿔춰뤄")
# '서·가·와·사·자·내' 등은 여러 품사에 쓰이므로 자주 쓰는 연결형 전체를 대조한다.
_BWAYO_CONNECTIVES = frozenset({
    "서", "나서", "다가서", "일어서", "물러서", "가", "나가", "다가가", "찾아가", "돌아가", "들어가",
    "따라가", "올라가", "내려가", "넘어가", "걸어가", "나아가",
    "와", "도와", "돌아와", "찾아와", "들어와", "다가와", "사", "자", "내", "보내", "꺼내",
    "따라", "골라", "올라", "써",
    "다녀와", "가져와", "지나가", "이겨내", "해내", "바라", "깨", "캐",
})
# '나'로 끝나는 동사는 어간 전체가 일치해야 연결형이다(만나 봐요 / 만나나 봐요).
_NA_STEMS = frozenset({
    "만나", "떠나", "일어나", "벗어나", "나타나", "지나", "태어나", "살아나", "빠져나",
    "깨어나", "피어나", "달아나", "자라나", "물러나", "드러나", "끝나", "늘어나", "거듭나",
    "솟아나", "돋아나", "되살아나",
})
def _bwayo_exception(tok):
    if tok in _BWAYO_MAIN_VERBS:
        return True
    if tok[-1] == "나":
        return tok not in _NA_STEMS
    if len(tok) >= 2 and tok[-1] in "가까" and "가" <= tok[-2] <= "힣":
        # 추측 'ㄴ가'(인가·은가) / 'ㄹ까'(할까): 앞 음절 받침 ㄴ(4) / ㄹ(8)
        return (ord(tok[-2]) - 0xAC00) % 28 == (4 if tok[-1] == "가" else 8)
    return False

def bwayo_violations(line):
    out = []
    for m in re.finditer(r"봐요(?=[^가-힣]|$)", line):
        i = m.start()
        if i == 0: continue
        before = line[:i]
        if before.endswith(" "):
            toks = before.split()
            tok = toks[-1] if toks else ""
            if not re.fullmatch(r"[가-힣]{1,3}", tok):
                continue
            if tok in _BWAYO_MAIN_VERBS or tok in _BWAYO_NOUN_EXCEPTIONS:
                continue
            if tok == "나서" and len(toks) >= 2 and toks[-2].endswith("고"):
                continue  # '-고 나서'(한 뒤에)는 동사 '나서다'가 아니다
            if tok[-1] in _BWAYO_CONNECTIVE_ENDINGS or tok in _BWAYO_CONNECTIVES or tok in _NA_STEMS:
                out.append(f"'{tok} 봐요' → 붙여쓰기 '{tok}봐요'")
        else:
            k, run = i - 1, ""
            while k >= 0 and "가" <= line[k] <= "힣":
                run = line[k] + run; k -= 1
            if run and not _bwayo_exception(run) and _is_conn(run[-1]) and len(run) >= 4:
                out.append(f"'{run}봐요' → 띄어쓰기 '{run} 봐요'")
    return out

def formal_violations(line):
    # 합쇼체 '~ㅂ니다/습니다': '니다' 앞 글자가 ㅂ받침(입·합·답·습…). '아니다' 같은 낱말은 제외.
    return any((ord(m.group(1)) - 0xAC00) % 28 == 17
               for m in re.finditer(r"([가-힣])니다(?![가-힣])", line))

PATTERNS = [
    ("겠어요", r"겠어요$"), ("겠네요", r"겠네요$"),
    ("거예요", r"(거예요|거에요|꺼예요)$"),
    ("ㄹ까요", r"까요\?$"),
    ("세요",  r"세요$"),
    ("이에요", r"(이에요|에요|예요)$"),
    ("는데요", r"데요$"),
    ("군요",  r"군요$"), ("네요", r"네요$"), ("봐요", r"봐요$"),
    ("죠",    r"(죠|지요)$"),
    ("어요",  r"(아요|어요|여요|해요|와요|워요|러요|가요)$"),
    ("요",    r"요$"),
]
def ecls(line):
    s = re.sub(r"[\s\.\!]+$", "", line)
    for name, pat in PATTERNS:
        if re.search(pat, s):
            return name
    return "(?)"+s[-2:]
def clen(line):
    return len(re.sub(r"[\.\?\!]+$", "", line.strip()))

COL_MAX, ZOD_MAX = 4, 5   # 열(세로) ≤4, 간지 내부 ≤5 (불가피한 1회 반복 허용)

def line_problems(z, line):
    """Return the existing per-line QA messages without printing them."""
    problems = []
    if clen(line) < MIN_CHARS:
        problems.append(f"{z}: too short ({clen(line)}<{MIN_CHARS}): {line}")
    for v in qty_unit_violations(line):
        problems.append(f"{z}: 수량+단위 띄어쓰기 '{v}' → 붙여쓰기 '{v.replace(' ','')}': {line}")
    for v in boseyo_violations(line):
        problems.append(f"{z}: 보세요 띄어쓰기 {v}: {line}")
    for v in bwayo_violations(line):
        problems.append(f"{z}: 봐요 띄어쓰기 {v}: {line}")
    if formal_violations(line):
        problems.append(f"{z}: 합쇼체(~니다) 금지, 해요체로: {line}")
    if ecls(line) == "는데요":
        problems.append(f"{z}: ~데요 어미 금지(군요·네요·이에요 등으로 대체): {line}")
    for b, g in phrase_violations(line):
        problems.append(f"{z}: 어색한 표현 '{b}…' → '{g}…': {line}")
    if re.sub(r"[\s]+$", "", line).endswith("?"):
        problems.append(f"{z}: 물음표 종결 지양(평서문으로): {line}")
    return problems

def check(S):
    """Run the original full QA sequence and return (problems, overflow, worst)."""
    problems, overflow = [], []
    worst = 0
    for z in ZOD:
        for i,(a,b) in enumerate(S[z],1):
            for li,l in ((1,a),(2,b)):
                w = width_px(l)
                worst = max(worst, w)
                if w > WIDTH_LIMIT:
                    overflow.append((z,i,li,w,l))
    if overflow:
        problems.append(f"{len(overflow)} line(s) exceed {WIDTH_LIMIT}px (would wrap)")

    for slot in range(6):
        for li in range(2):
            cnt = Counter(ecls(S[z][slot][li]) for z in ZOD)
            top,n = cnt.most_common(1)[0]
            if n > COL_MAX:
                problems.append(f"slot{slot+1} L{li+1}: ending '{top}' x{n} (>{COL_MAX}) across zodiacs")
    for z in ZOD:
        lines=[l for p in S[z] for l in p]
        cnt=Counter(ecls(l) for l in lines)
        top,n=cnt.most_common(1)[0]
        if n>ZOD_MAX:
            problems.append(f"{z}: ending '{top}' x{n} within zodiac (>{ZOD_MAX})")
        for l in lines:
            problems.extend(line_problems(z, l))
    return problems, overflow, worst

def main(argv=None):
    """Report QA failures in both text and the process status."""
    args = sys.argv[1:] if argv is None else argv
    if len(args) != 1 or not re.fullmatch(r"[0-9]{4}", args[0]):
        print("사용법: py -X utf8 qa.py MMDD", file=sys.stderr)
        return 2
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    # Legacy build modules may save on import; leave that safeguard local to this import.
    import pptx.presentation
    with patch.object(pptx.presentation.Presentation, "save", lambda *a, **k: None):
        mod = importlib.import_module(f"build_{args[0]}")
    S = mod.SUMMARIES
    problems, overflow, worst = check(S)

    print(f"=== width check (limit {WIDTH_LIMIT}px, boundary {USABLE}px) ===")
    print(f" widest line = {worst}px ; overflow count = {len(overflow)}")
    for z,i,li,w,l in overflow:
        print(f"   OVERFLOW {z} slot{i} L{li} {w}px: {l}")
    print("\nRESULT:", "PASS" if not problems else f"FAIL - {len(problems)} issue(s)")
    for p in problems:
        print("  -", p)
    return int(bool(problems))

if __name__ == "__main__":
    sys.exit(main())
