"""schedule_alert 선택 로직·중복 방지 검증 (시트 접근 없음)."""
import datetime as dt
import json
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


def test_pick_sender(monkeypatch):
    monkeypatch.setenv("SCHEDULE_ALERT_SENDER", "local")
    assert sa.pick_sender() is sa.send_local
    monkeypatch.delenv("SCHEDULE_ALERT_SENDER")
    fake = type(sys)("auto_sync")
    fake.send_telegram = lambda m: True
    monkeypatch.setitem(sys.modules, "auto_sync", fake)
    assert sa.pick_sender() is fake.send_telegram


def test_key_file(monkeypatch, tmp_path):
    monkeypatch.setenv("SCHEDULE_ALERT_KEY", "/x/k.json")
    assert sa._key_file() == "/x/k.json"
    monkeypatch.delenv("SCHEDULE_ALERT_KEY")
    monkeypatch.setattr(sa.Path, "home", lambda: tmp_path)
    assert sa._key_file().startswith("/home/rjegj")          # 홈에 없으면 기존 경로
    (tmp_path / "projects/.secrets").mkdir(parents=True)
    (tmp_path / "projects/.secrets/service_key.json").write_text("{}")
    assert sa._key_file() == str(tmp_path / "projects/.secrets/service_key.json")


def test_send_local(monkeypatch, tmp_path, capsys):
    env = tmp_path / ".env"
    env.write_text("# c\nATTENDANCE_TELEGRAM_TOKEN=SECRET123\nexport ATTENDANCE_TELEGRAM_CHAT_ID='42'\n")
    monkeypatch.setattr(sa, "ENV_FILE", env)
    for k in ("ATTENDANCE_TELEGRAM_TOKEN", "ATTENDANCE_TELEGRAM_CHAT_ID"):
        monkeypatch.delenv(k, raising=False)
    seen = {}

    class R:
        def __init__(self, ok): self.ok = ok
        def __enter__(self): return self
        def __exit__(self, *a): return False
        def read(self): return json.dumps({"ok": self.ok}).encode()

    def fake(req, timeout):
        seen["url"], seen["body"] = req.full_url, json.loads(req.data)
        return R(seen.get("ok", True))
    monkeypatch.setattr(sa.urllib.request, "urlopen", fake)
    assert sa.send_local("안녕") is True
    assert seen["url"].endswith("/botSECRET123/sendMessage")
    assert seen["body"] == {"chat_id": "42", "text": "안녕", "parse_mode": "HTML"}
    seen["ok"] = False
    assert sa.send_local("x") is False                      # Telegram 이 ok=false
    def boom(req, timeout): raise OSError("SECRET123 down")
    monkeypatch.setattr(sa.urllib.request, "urlopen", boom)
    assert sa.send_local("x") is False
    monkeypatch.setattr(sa, "ENV_FILE", tmp_path / "none")
    assert sa.send_local("x") is False                      # 자격증명 없음
    cap = capsys.readouterr()
    assert "SECRET123" not in cap.out + cap.err             # 토큰 비노출


if __name__ == "__main__":
    import tempfile
    test_rules(); test_deadline_and_warn(); test_period_rules(); test_dedupe_twice_a_day(Path(tempfile.mkdtemp())); test_dedupe_and_send(Path(tempfile.mkdtemp()))
    print("ok")
