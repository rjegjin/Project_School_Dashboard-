#!/usr/bin/env python3
"""generate_table 상태 판정 검증 — 2026-08 회귀(시기 슬롯 미반영) 재발 방지."""
import generate_table as g


def test_result_codes():
    assert g.result_status("최종합") == ("최종합격", False)
    assert g.result_status("1차불") == ("불합격", False)
    assert g.result_status("") == ("지원중", False)
    # 비표준 코드는 임의 해석하지 않고 원문 + 확인필요
    assert g.result_status("x(인천)") == ("x(인천)", True)
    assert g.result_status("합격") == ("합격", True)


def test_pick_slot():
    empty = {s: ("", "") for s in g.SLOT_COLS}
    assert g.pick_slot("영재고", empty) == "영재고"        # 접수 전 → 희망유형 슬롯
    assert g.pick_slot("과학고", empty) == "전기"
    assert g.pick_slot("일반고", empty) == "후기"
    slots = dict(empty, 영재고=("대구과학고", "1차불"), 전기=("한성과학고", ""))
    assert g.pick_slot("영재고", slots) == "전기"           # 가장 늦은 슬롯이 현재 단계


def test_badge():
    assert "bg-green-100" in g.make_badge("최종합격")
    assert "⚠" in g.make_badge("합격", True)


if __name__ == "__main__":
    for n, f in sorted(globals().items()):
        if n.startswith("test_"):
            f(); print(f"  ✓ {n}")
    print("PASS")
