"""schedule_alert 선택 로직·중복 방지 검증 (시트 접근 없음)."""
import datetime as dt
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "generators"))
import schedule_alert as sa  # noqa: E402

D = dt.date


def ev(uid="u", stage="면접", start="2026-10-11", end=None, alarms=(7, 1), conf="공식", status="예정", place=""):
    s = D.fromisoformat(start)
    return {"uid": uid, "kind": "영재고", "stage": stage, "target": "한국과학영재학교", "start": s,
            "end": D.fromisoformat(end) if end else s, "alarms": list(alarms),
            "confidence": conf, "status": status, "place": place}


def kinds(events, today, sent=None):
    return [a["key"].split("|")[1] for a in sa.select_alerts(events, D.fromisoformat(today), sent)]


def test_rules():
    e = ev()
    assert kinds([e], "2026-10-04") == ["d7"]
    assert kinds([e], "2026-10-10") == ["d1"]
    assert kinds([e], "2026-10-11") == ["d0"]
    assert kinds([e], "2026-10-08") == []           # 목록에 없는 D-3
    assert kinds([ev(alarms=())], "2026-10-10") == ["d1"]  # 빈 값 = 기본 7,1
    assert kinds([ev(alarms=(3,))], "2026-10-08") == ["d3"]
    assert kinds([ev(status="완료")], "2026-10-04") == []


def test_deadline_and_warn():
    e = ev(stage="원서접수", start="2026-10-13", end="2026-10-16")
    assert kinds([e], "2026-10-15") == ["end1"]
    assert kinds([e], "2026-10-16") == ["end0"]
    one = ev(stage="원서접수", start="2026-10-13")  # 하루짜리는 마감 중복 없음
    assert kinds([one], "2026-10-13") == ["d0"]
    a = sa.select_alerts([ev(conf="언론", place="http://x")], D(2026, 10, 4))[0]["line"]
    assert "D-7 영재고 면접 — 한국과학영재학교 (10/11)" in a and "http://x" in a and sa.WARN in a
    assert sa.WARN not in sa.select_alerts([ev()], D(2026, 10, 4))[0]["line"]


def test_period_rules():
    p = ev(stage="전·편입학 제한기간", start="2026-10-19", end="2026-12-07", alarms=())
    assert kinds([p], "2026-10-12") == ["d7"]
    assert kinds([p], "2026-10-19") == ["d0"]
    assert kinds([p], "2026-10-18") == []            # 빈 기간형은 D-1 없음
    assert kinds([p], "2026-10-15") == []
    line = sa.select_alerts([p], D(2026, 10, 19))[0]["line"]
    assert "오늘 시작" in line and "(10/19~12/07)" in line
    q = ev(stage="원서접수", start="2026-10-13", end="2026-10-16", alarms=(7, 1))
    assert [kinds([q], d) for d in ("2026-10-06", "2026-10-12", "2026-10-13", "2026-10-15", "2026-10-16")] == \
        [["d7"], ["d1"], ["d0"], ["end1"], ["end0"]]   # 합집합 + 마감 임박 유지
    s = ev(start="2026-10-11", alarms=())            # 단일일 기본 불변
    assert [kinds([s], d) for d in ("2026-10-04", "2026-10-10", "2026-10-11")] == [["d7"], ["d1"], ["d0"]]


def test_dedupe_twice_a_day(tmp_path):
    sa.SENT_FILE = tmp_path / "sent.json"
    p = [ev(stage="기간", start="2026-10-19", end="2026-12-07", alarms=())]
    calls = []
    for _ in range(2):  # 08:10 + 16:10 보충 실행
        assert sa.run(D(2026, 10, 19), False, p, lambda m: calls.append(m) or True) == 0
    assert len(calls) == 1


def test_dedupe_and_send(tmp_path, monkeypatch=None):
    sa.SENT_FILE = tmp_path / "sent.json"
    events, today = [ev()], D(2026, 10, 4)
    calls = []
    assert sa.run(today, False, events, lambda m: calls.append(m) or False) == 1   # 실패 → 기록 없음
    assert not sa.SENT_FILE.exists()
    assert sa.run(today, True, events, lambda m: calls.append(m)) == 0              # dry-run → 기록 없음
    assert not sa.SENT_FILE.exists()
    assert sa.run(today, False, events, lambda m: calls.append(m) or True) == 0     # 성공 → 기록
    n = len(calls)
    assert sa.run(today, False, events, lambda m: calls.append(m) or True) == 0     # 재실행 → 발송 없음
    assert len(calls) == n and calls[-1].startswith("📅 고입 일정 알림 (10/04)")


if __name__ == "__main__":
    import tempfile
    test_rules(); test_deadline_and_warn(); test_period_rules(); test_dedupe_twice_a_day(Path(tempfile.mkdtemp())); test_dedupe_and_send(Path(tempfile.mkdtemp()))
    print("ok")
