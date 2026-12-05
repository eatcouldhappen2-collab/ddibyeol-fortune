# QA 전용 글꼴이 없는 PC에서는 FORTUNE_QA_FONT에 설치된 아무 TTF 파일의 경로를 지정한다.
# qa는 import할 때 글꼴을 열지만 이 시험은 줄폭을 재지 않는다.
import unittest

import fortune_memory
import qa


class BwayoTests(unittest.TestCase):
    def test_accepted_spacing(self):
        sentences = (
            "오늘은 영화를 집에서 봐요.",
            "가족과 함께 영화 봐요.",
            "좋은 작품을 가족과 함께 봐요.",
            "좋은 작품을 가족과 봐요.",
            "오랜 친구와 봐요.",
            "보고 싶던 공연을 혼자 봐요.",
            "결과는 조금 먼저 봐요.",
            "작은 일은 크게 봐요.",
            "당장의 손익보다 길게 봐요.",
            "주변 상황을 넓게 봐요.",
            "작은 실수도 좋게 봐요.",
            "결과는 이제 봐요.",
            "약속은 그때 봐요.",
            "자세한 내용은 나중에 봐요.",
            "남은 서류를 다 봐요.",
            "조금만 더 봐요.",
            "가볍게 웃으며 봐요.",
            "편히 쉬면서 봐요.",
            "한 걸음 떨어진 여기서 봐요.",
            "한 걸음 물러나 멀리서 봐요.",
            "아침에 조간 기사 봐요.",
            "어려운 일은 누가 봐요.",
            "급하게 서두르면 손해 봐요.",
            "걱정이 점점 커지나 봐요.",
            "몸이 한결 좋아지나 봐요.",
            "반가운 손님이 오나 봐요.",
            "좋은 기운이 들어오는가 봐요.",
            "혹시 일이 틀어질까 봐요.",
            "일이 술술 잘 풀리려나 봐요.",
            "마음을 다잡고 조심해봐요.",
            "몸을 가볍게 움직여봐요.",
            "옛 친구를 직접 만나봐요.",
            "자리에서 먼저 일어나봐요.",
            "먼 앞날을 미리 내다봐요.",
            "지난 일을 차분히 돌아봐요.",
            "속마음을 가만히 들여다봐요.",
            "아이들을 조용히 지켜봐요.",
            "한번 더 과감하게 재도전해 봐요.",
            "동쪽에서 실마리를 풀어나가 봐요.",
            "가까운 사람에게 도움을 청해봐요.",
            "중요한 일은 직접 결정해봐요.",
            "그 사람 입장에서 다시 봐요.",
            "가까운 친구에게 물어봐요.",
            "이번 일은 선배한테 봐요.",
            "오늘 운세 봐요.",
            "먼저 도착한 친구가 봐요.",
            "오늘은 함께 일할 사람을 만나나 봐요.",
            "뜻밖의 소식에 반가운가 봐요.",
            "길한 날짜는 달력에서 봐요.",
            "좋은 소식은 지인을 통해 봐요.",
            "상대의 처지를 먼저 이해 봐요.",
            "운은 올해 봐요.",
            "편하게 누워서 봐요.",
            "자리에 편히 앉아서 봐요.",
            "좋은 물건은 직접 가서 봐요.",
            "아이는 엄마가 봐요.",
            "작은 가게는 둘이서 봐요.",
            "좋아하는 경기를 혼자서 봐요.",
            "마음을 터놓고 이야기해 봐요.",
            "사전에서 모르는 단어 봐요.",
            "명세서에서 이번 달 급여 봐요.",
            "계약을 서두르면 피해 봐요.",
            "먼저 손을 들고 나서 봐요.",
            "결과는 일을 마치고 나서 봐요.",
            "상대의 좋은 점을 애써 봐요.",
            "작은 손해는 오히려 봐요.",
            "계약 전에 낯선 용어 봐요.",
            "오늘은 운이 좋은가 봐요.",
            "혹시 손님이 늦게 올까 봐요.",
            "결실은 지난해 봐요.",
        )
        for sentence in sentences:
            with self.subTest(sentence=sentence):
                self.assertEqual(qa.bwayo_violations(sentence), [])

    def test_spacing_messages(self):
        cases = (
            ("마음을 다잡고 조심해 봐요.", "조심해봐요"),
            ("몸을 가볍게 움직여 봐요.", "움직여봐요"),
            ("잠시 일을 멈추고 쉬어 봐요.", "쉬어봐요"),
            ("옛 친구를 직접 만나 봐요.", "만나봐요"),
            ("훌쩍 여행을 떠나 봐요.", "떠나봐요"),
            ("자리에서 먼저 일어나 봐요.", "일어나봐요"),
            ("어려운 일에 먼저 나서 봐요.", "나서봐요"),
            ("새로운 길을 찾아 봐요.", "찾아봐요"),
            ("가까운 곳이라도 가 봐요.", "가봐요"),
            ("바람 쐬러 밖으로 나가 봐요.", "나가봐요"),
            ("미루던 일을 지금 해 봐요.", "해봐요"),
            ("상대의 말을 믿어 봐요.", "믿어봐요"),
            ("주변의 조언을 들어 봐요.", "들어봐요"),
            ("어려운 이웃을 도와 봐요.", "도와봐요"),
            ("낡은 생각을 바꿔 봐요.", "바꿔봐요"),
            ("새 계획을 차근차근 세워 봐요.", "세워봐요"),
            ("동네를 한바퀴 둘러 봐요.", "둘러봐요"),
            ("마음을 차분히 추슬러 봐요.", "추슬러봐요"),
            ("버튼을 살짝 눌러 봐요.", "눌러봐요"),
            ("낡은 틀을 과감히 깨 봐요.", "깨봐요"),
            ("고향에 한번 다녀와 봐요.", "다녀와봐요"),
            ("먼 앞날을 바라 봐요.", "바라봐요"),
            ("한번 더 과감하게 재도전해봐요.", "재도전해 봐요"),
            ("동쪽에서 실마리를 풀어나가봐요.", "풀어나가 봐요"),
            ("힘들면 익숙한 곳으로 돌아와 봐요.", "돌아와봐요"),
            ("먼저 가까운 이웃을 찾아가 봐요.", "찾아가봐요"),
            ("한 걸음 물러나 봐요.", "물러나봐요"),
            ("오늘은 감사 인사를 보내 봐요.", "보내봐요"),
            ("기회가 왔을 때 결정해 봐요.", "결정해봐요"),
            ("선배의 뒤를 따라가 봐요.", "따라가봐요"),
            ("아침 일찍 일어서 봐요.", "일어서봐요"),
            ("형편에 맞춰 봐요.", "맞춰봐요"),
            ("움츠린 어깨를 활짝 펴 봐요.", "펴봐요"),
            ("조급해 말고 기다려 봐요.", "기다려봐요"),
            ("가진 것을 이웃에게 베풀어 봐요.", "베풀어봐요"),
            ("오늘은 크게 웃어 봐요.", "웃어봐요"),
            ("지나친 욕심을 버려 봐요.", "버려봐요"),
            ("작은 것부터 실천해 봐요.", "실천해봐요"),
            ("아이의 마음을 다독여 봐요.", "다독여봐요"),
            ("새 일을 과감히 시작해 봐요.", "시작해봐요"),
        )
        for sentence, correction in cases:
            with self.subTest(sentence=sentence):
                if " " in correction:
                    original = correction.replace(" ", "")
                    action = "띄어쓰기"
                else:
                    original = correction[:-2] + " 봐요"
                    action = "붙여쓰기"
                expected = f"'{original}' → {action} '{correction}'"
                self.assertEqual(qa.bwayo_violations(sentence), [expected])


class FormalEndingTests(unittest.TestCase):
    def test_formal_endings(self):
        cases = (
            ("오늘은 좋은 날입니다.", True),
            ("지금 움직이는 편이 현명합니다.", True),
            ("가족이 늘 곁에 있답니다.", True),
            ("오늘은 좋은 날이에요.", False),
            ("서두를 일이 아니다.", False),
        )
        for sentence, expected in cases:
            with self.subTest(sentence=sentence):
                self.assertEqual(qa.formal_violations(sentence), expected)

    def test_placeholders(self):
        endings = set()
        for zodiac_index in range(12):
            for slot in range(1, 7):
                for line in (1, 2):
                    sentence = fortune_memory.placeholder(zodiac_index, slot, line)
                    with self.subTest(zodiac=zodiac_index, slot=slot, line=line, sentence=sentence):
                        self.assertEqual(qa.line_problems("", sentence), [])
                        self.assertRegex(sentence, r"[0-9a-f]{2}$")
                        ending = qa.ecls(sentence)
                        self.assertNotIn(ending, endings)
                        endings.add(ending)
        self.assertEqual(len(endings), 144)


if __name__ == "__main__":
    unittest.main()
