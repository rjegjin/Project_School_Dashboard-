import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "generators"))
from build_progress_from_tracking import build_progress_rows

H = ["학년", "반", "번호", "성명", "성별", "희망유형", "조기졸업여부", "데이터상태"]


def test_grade_fill_and_early_graduates_last():
    rows = build_progress_rows([
        H,
        ["2", "10", "6", "김조기", "남", "영재고", "O", "확인"],
        ["", "2", "1", "나", "여", "일반고", "", "희망만"],
        ["3", "1", "10", "다", "남", "일반고", "", "희망만"],
        ["", "12", "3", "라조기", "남", "영재고", "O", "확인"],  # 학년 빈칸 + 조기졸업 -> '2'
        ["3", "1", "2", "마", "여", "", "", "미입력"],  # 희망·슬롯 없음 -> 제외
    ])
    assert rows[0][0] == "학년"
    assert [(r[0], r[1], r[2]) for r in rows[1:]] == [("3", "1", "10"), ("3", "2", "1"), ("2", "10", "6"), ("2", "12", "3")]
