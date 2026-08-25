#!/usr/bin/env python3
"""generate_table 상태 판정 검증 — 2026-08 회귀(시기 슬롯 미반영) 재발 방지."""
import generate_table as g


def test_pass_variants():
    """3차 합격·최종 합격·최종합은 전부 합격이다."""
    # 3차·4차 합격은 마지막 관문 = 최종 합격
    for raw in ["최종합", "최종 합격", "최종합격", "서울과학고 최종합", "합격", "합", "3차합", "3차 합격", "4차합"]:
        label, kind = g.result_status(raw)
        assert (label, kind) == ("최종 합격", "final"), (raw, label, kind)
    for raw in ["2차합", "1차합격", "1차 합격"]:
        assert g.result_status(raw)[1] == "stage", raw


def test_fail_variants():
    for raw in ["1차불", "불합격", "최종불", "최종 불합격", "2차 불합격", "탈락", "x(인천)"]:
        assert g.result_status(raw)[1] == "fail", raw
    assert g.result_status("최종 불합격")[0] == "최종 불합격"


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
    # 학교 없이 결과만 들어간 칸은 더 늦은 슬롯이어도 접수학교가 있는 슬롯에 밀린다
    slots = dict(empty, 영재고=("서울과학고", "최종 합격"), 전기=("", "최종 합격"))
    assert g.pick_slot("영재고", slots) == "영재고"


def test_slot_order_is_chronological():
    assert g.SLOT_ORDER == ["영재고", "전기", "후기"]


def test_display_school():
    """표기 흔들림은 한 이름으로, 긴 영재학교명은 통칭으로."""
    assert g.display_school("서울과학고등학교") == g.display_school("서울과학고") == "서울과학고"
    assert g.display_school("대구과학고등학고") == "대구과학고"
    assert g.display_school("한과영") == g.display_school("한국과학영재학교") == "한국영재"
    assert g.display_school("세종과학예술영재학교") == "세종영재"
    assert g.display_school("세종과학고") == "세종과학고"     # 다른 학교 — 안 줄인다
    assert g.display_school("일반고") == "일반고"             # 유형 대체값은 그대로
    assert all(len(g.display_school(v)) <= 7 for v in
               ["인천과학예술영재학교", "한국과학기술원부설한국과학영재학교", "서울과학고등학교"])


def test_header_style():
    """전기고 계열은 연두, 예술계고·자사고·외고는 분홍, 나머지는 중립"""
    assert g.header_style("영재고") == "hd-green"
    assert g.header_style("과학고") == "hd-green"
    assert g.header_style("예술계고") == "hd-pink"
    assert g.header_style("자사고") == "hd-pink"
    assert g.header_style("일반고") == "hd-plain"


def test_no_external_assets():
    """Artifact CSP는 Google Fonts 말고는 외부 요청을 막는다 — 자급식이어야 한다."""
    import re
    urls = re.findall(r'https?://[^"\')\s]+', g.CSS)
    assert not urls, urls
    assert "cdn.tailwindcss.com" not in g.CSS


def test_pick_section():
    """영재고 불합 후 세종과학고 접수 = 과학고 섹션 (2026-08 오승민 사례)"""
    assert g.pick_section("영재고", "전기", "세종과학고", "과학고") == "과학고"
    assert g.pick_section("영재고", "영재고", "서울과학고", "") == "영재고"
    assert g.pick_section("영재고", "영재고", "", "") == "영재고"      # 접수 전 → 희망
    assert g.pick_section("일반고", "후기", "", "") == "일반고"
    assert g.pick_section("자사고", "후기", "휘문고", "") == "자사고"   # 유형 미분류 → 희망 유지


def test_badge_keeps_raw():
    html = g.make_badge("최종 합격", "final", "서울과학고 최종합")
    assert "b-final" in html and "시트 원문: 서울과학고 최종합" in html


def test_section_summary():
    ss = [{"kind": "final"}, {"kind": "stage"}, {"kind": "pending"},
          {"kind": "fail"}, {"kind": "check"}, {"kind": "pending", "needs_check": True}]
    assert g.section_summary(ss) == "합격 1 · 진행 1 · 대기 2 · 종료 1 · ⚠ 확인 2"


if __name__ == "__main__":
    for n, f in sorted(globals().items()):
        if n.startswith("test_"):
            f(); print(f"  ✓ {n}")
    print("PASS")
