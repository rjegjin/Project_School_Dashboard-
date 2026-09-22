import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "generators"))

from class_sheet_schema import SLOT_COLS
from sync_type_to_tracking import detect_slots, data_status

# 슬롯 위치는 class_sheet_schema에서 가져온다. 예전엔 V:AA를 하드코딩해
# 두어서, 비고 열이 끼어들며 한 칸 밀린 뒤에도 테스트만 조용히 틀렸다.
_GIFTED, _EARLY, _LATE = SLOT_COLS["영재고"], SLOT_COLS["전기"], SLOT_COLS["후기"]


def _row(v="", w="", x="", y="", z="", aa=""):
    """반별 시트 한 행. v~aa = (영재고 접수·결과, 전기 접수·결과, 후기 접수·결과)."""
    row = [""] * (_LATE[1] + 1)
    for col, val in zip(_GIFTED + _EARLY + _LATE, (v, w, x, y, z, aa)):
        row[col] = val
    return row


def test_empty_row_has_no_slots():
    slots = detect_slots(_row())
    assert all(s["school"] == "" and s["result"] == "" for s in slots.values())


def test_basic_slot_parsing():
    slots = detect_slots(_row(v="서울과학영재학교", w="1차 합격", x="한성과학고", y="", z="하나고", aa="최종 불합격"))
    assert slots["영재고"] == {"school": "서울과학영재학교", "result": "1차 합격", "flags": []}
    assert slots["전기"] == {"school": "한성과학고", "result": "", "flags": []}
    assert slots["후기"] == {"school": "하나고", "result": "최종 불합격", "flags": []}


def test_nonstandard_result_code_flagged():
    slots = detect_slots(_row(x="한성과학고", y="합격했음"))
    assert "결과코드비표준" in slots["전기"]["flags"]
    assert slots["전기"]["result"] == "합격했음"  # 값은 보존


def test_unclassified_school_flagged_in_data_status():
    slots = detect_slots(_row(z="알수없는고"))
    status = data_status("일반고", slots, final_assigned="")
    assert status == "확인필요"


def test_short_row_padding():
    slots = detect_slots([""] * _EARLY[0] + ["한성과학고"])  # 전기 접수학교까지만 존재
    assert slots["전기"]["school"] == "한성과학고"


def test_data_status_progression():
    empty = detect_slots(_row())
    assert data_status("", empty, "") == "미입력"
    assert data_status("과학고", empty, "") == "희망만"
    assert data_status("과학고", detect_slots(_row(v="경기과학영재학교")), "") == "영재고진행"
    assert data_status("과학고", detect_slots(_row(x="한성과학고", y="1차 합격")), "") == "전기진행"
    assert data_status("과학고", detect_slots(_row(z="대원외고")), "") == "후기진행"
    assert data_status("과학고", detect_slots(_row(x="한성과학고")), "서울고") == "배정완료"


def test_later_slot_wins_for_status():
    slots = detect_slots(_row(v="경기과학영재학교", w="최종 불합격", x="한성과학고"))
    assert data_status("과학고", slots, "") == "전기진행"


# ── 전기_유형 판정 (영재고 전형도 전기다) ──────────────────────────────
from sync_type_to_tracking import early_type


def test_early_type_keeps_gifted_when_passed():
    """1. 영재고 합격 → 전기_유형은 영재고 유지."""
    slots = detect_slots(_row(v="한국과학영재학교", w="최종 합격"))
    assert early_type(slots) == "영재고"


def test_early_type_moves_to_science_high_after_fail():
    """2. 영재고 불합 + 과학고 지원 → 과학고로 이동."""
    slots = detect_slots(_row(v="광주과학고", w="불합격", x="세종과학고"))
    assert early_type(slots) == "과학고"


def test_early_type_keeps_gifted_when_no_next_application():
    """3. 영재고 불합 + 다음 지원 없음 → 영재고 유지."""
    slots = detect_slots(_row(v="서울과학고", w="불합격"))
    assert early_type(slots) == "영재고"


def test_early_type_blank_when_no_gifted_record():
    """영재고 기록이 아예 없으면 빈칸 (기존 동작)."""
    assert early_type(detect_slots(_row())) == ""
    assert early_type(detect_slots(_row(z="하나고"))) == ""


def test_early_type_uses_first_school_on_multi_apply():
    slots = detect_slots(_row(x="한성과학고, 세종과학고"))
    assert early_type(slots) == "과학고"
