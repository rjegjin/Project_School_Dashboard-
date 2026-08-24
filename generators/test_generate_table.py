#!/usr/bin/env python3
"""generate_table 상태 판정 검증 — 2026-08 회귀(시기 슬롯 미반영) 재발 방지."""
import generate_table as g


def test_pass_variants():
    """3차 합격·최종 합격·최종합은 전부 합격이다."""
    for raw in ["최종합", "최종 합격", "최종합격", "서울과학고 최종합", "합격", "합"]:
        label, kind = g.result_status(raw)
        assert kind == "final", (raw, label, kind)
    for raw in ["3차합", "3차 합격", "2차합", "1차합격"]:
        label, kind = g.result_status(raw)
        assert kind == "stage", (raw, label, kind)
    assert g.result_status("3차 합격")[0] == "3차 합격"
    assert g.result_status("서울과학고 최종합")[0] == "최종 합격"


def test_fail_variants():
    for raw in ["1차불", "불합격", "최종불", "2차 불합격", "탈락", "x(인천)"]:
        assert g.result_status(raw)[1] == "fail", raw
    assert g.result_status("1차불")[0] == "1차 불합격"


def test_other():
    assert g.result_status("") == ("지원중", "pending")
    assert g.result_status("1차") == ("1차 진행중", "pending")
    assert g.result_status("포기") == ("포기", "giveup")
    # 단계도 합불도 못 읽으면 원문 그대로 + 확인 요청
    assert g.result_status("서류보완중") == ("서류보완중", "check")


def test_pick_slot():
    empty = {s: ("", "") for s in g.SLOT_COLS}
    assert g.pick_slot("영재고", empty) == "영재고"        # 접수 전 → 희망유형 슬롯
    assert g.pick_slot("과학고", empty) == "전기"
    assert g.pick_slot("일반고", empty) == "후기"
    slots = dict(empty, 영재고=("대구과학고", "1차불"), 전기=("한성과학고", ""))
    assert g.pick_slot("영재고", slots) == "전기"           # 가장 늦은 슬롯이 현재 단계


def test_badge_keeps_raw():
    html = g.make_badge("최종 합격", "final", "서울과학고 최종합")
    assert "bg-green-100" in html and "시트 원문: 서울과학고 최종합" in html


def test_section_summary():
    ss = [{"kind": "final"}, {"kind": "stage"}, {"kind": "pending"},
          {"kind": "fail"}, {"kind": "check"}, {"kind": "pending", "needs_check": True}]
    assert g.section_summary(ss) == "합격 1 · 진행 1 · 대기 2 · 종료 1 · ⚠ 확인 2"


if __name__ == "__main__":
    for n, f in sorted(globals().items()):
        if n.startswith("test_"):
            f(); print(f"  ✓ {n}")
    print("PASS")
