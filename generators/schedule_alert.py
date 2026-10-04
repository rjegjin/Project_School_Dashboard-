#!/usr/bin/env python3
"""`일정` 시트 기반 텔레그램 알림 (읽기 전용, 하루 한 통).

규칙
  - 단일일: 시작일까지 D-n 이 그 행 '알림(D-)' 목록에 있거나 0(당일)이면 알린다. 비면 기본 7,1.
  - 기간형(종료>시작): 시작 D-7·D-0 은 항상, 행 '알림(D-)' 값이 있으면 합집합(비면 D-1 없음).
  - 단계=원서접수 이고 종료일 > 시작일이면 마감 임박(종료일 D-1·D-0)도 알린다.
  - 상태=완료 제외. 확정도가 '공식'이 아니면 줄 끝에 미확정 경고.
  - 중복 방지: logs/schedule_alert_sent.json 에 "UID|종류|날짜" 키. 발송 성공 때만 기록.

사용: schedule_alert.py [--dry-run] [--today YYYY-MM-DD]
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import sys
import urllib.error
import urllib.request
from pathlib import Path
from zoneinfo import ZoneInfo

HERE = Path(__file__).resolve().parent
PROJECT = HERE.parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(PROJECT))

from schedule_schema import COLS, SHEET_TITLE, parse_row  # noqa: E402

SENT_FILE = PROJECT / "logs" / "schedule_alert_sent.json"


def _key_file() -> str:
    """서비스 키: 환경변수 > ~/projects/.secrets (mh_bot·이 PC 공통) > 기존 하드코딩 경로."""
    env = os.environ.get("SCHEDULE_ALERT_KEY")
    if env:
        return env
    home = Path.home() / "projects/.secrets/service_key.json"
    return str(home) if home.exists() else "/home/rjegj/projects/.secrets/service_key.json"


ENV_FILE = Path.home() / "projects/.secrets/.env"
SHEET_ID = "14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0"
DEFAULT_ALARMS = [7, 1]
PERIOD_ALARMS = {7, 0}
WARN = "⚠️ 미확정(언론 등) — 공식 공고 확인"


def select_alerts(events: list[dict], today: dt.date, sent: set[str] | None = None) -> list[dict]:
    """순수 함수. 알릴 항목 [{key, line, sort}] (이미 보낸 key 는 제외)."""
    sent = sent or set()
    out = []
    for e in events:
        if e.get("status") in ("완료", "종료"):
            continue
        d = (e["start"] - today).days
        period_ev = e["end"] > e["start"]
        # 기간형은 시작 7일 전·당일을 항상 알리고, 행의 알림(D-) 값은 합집합. 단일일은 비면 7,1.
        alarms = set(e["alarms"]) | PERIOD_ALARMS if period_ev else set(e["alarms"] or DEFAULT_ALARMS)
        hits = []  # (종류, 라벨, 남은일수)
        if d == 0 or d in alarms:
            hits.append((f"d{d}", f"D-{d}" if d else ("오늘 시작" if period_ev else "오늘"), d))
        if e["stage"] == "원서접수" and period_ev:
            de = (e["end"] - today).days
            if de in (0, 1):
                hits.append((f"end{de}", "마감 오늘" if de == 0 else "마감 내일", de))
        for kind, label, n in hits:
            key = f"{e['uid']}|{kind}|{today.isoformat()}"
            if key in sent:
                continue
            period = (f"{e['start']:%m/%d}" if e["end"] == e["start"]
                      else f"{e['start']:%m/%d}~{e['end']:%m/%d}")
            line = f"· {label} {e['kind']} {e['stage']} — {e['target']} ({period})"
            if e["place"]:
                line += f"\n   {e['place']}"
            if e["confidence"] != "공식":
                line += f"\n   {WARN}"
            out.append({"key": key, "line": line, "sort": (n, e["start"], e["target"])})
    return sorted(out, key=lambda a: a["sort"])


def build_message(alerts: list[dict], today: dt.date) -> str:
    return f"📅 고입 일정 알림 ({today:%m/%d})\n" + "\n".join(a["line"] for a in alerts)


def load_events() -> list[dict]:
    import gspread
    from google.oauth2.service_account import Credentials
    gc = gspread.authorize(Credentials.from_service_account_file(
        _key_file(), scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"]))
    rows = gc.open_by_key(SHEET_ID).worksheet(SHEET_TITLE).get_values()
    events = []
    for r in rows[1:]:
        e = parse_row(r)
        if e:
            e["status"] = (r[COLS["상태"]] if len(r) > COLS["상태"] else "").strip()
            events.append(e)
    return events


def _read_env(path: Path) -> dict:
    out = {}
    try:
        for ln in path.read_text(encoding="utf-8").splitlines():
            ln = ln.strip()
            if ln and not ln.startswith("#") and "=" in ln:
                k, v = ln.split("=", 1)
                out[k.strip().removeprefix("export ").strip()] = v.strip().strip("\"'")
    except OSError:
        pass
    return out


def send_local(text: str) -> bool:
    """mh_bot 에서 직접 발송(auto_sync._REMOTE_PROG 와 같은 동작). 토큰은 출력하지 않는다."""
    env = _read_env(ENV_FILE)
    tok = os.environ.get("ATTENDANCE_TELEGRAM_TOKEN") or env.get("ATTENDANCE_TELEGRAM_TOKEN")
    chat = os.environ.get("ATTENDANCE_TELEGRAM_CHAT_ID") or env.get("ATTENDANCE_TELEGRAM_CHAT_ID")
    if not tok or not chat:
        print("Telegram 자격증명 없음: ~/projects/.secrets/.env 확인", file=sys.stderr)
        return False
    body = json.dumps({"chat_id": chat, "text": text, "parse_mode": "HTML"}).encode()
    req = urllib.request.Request(f"https://api.telegram.org/bot{tok}/sendMessage", data=body,
                                 headers={"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=15) as r:
            return bool(json.load(r).get("ok"))
    except urllib.error.HTTPError as e:
        print(f"Telegram HTTP {e.code}", file=sys.stderr)  # 토큰이 든 URL·본문은 찍지 않음
    except Exception as e:
        print(f"Telegram 실패: {type(e).__name__}", file=sys.stderr)
    return False


def pick_sender():
    if os.environ.get("SCHEDULE_ALERT_SENDER") == "local":
        return send_local
    from auto_sync import send_telegram  # 이 PC: ssh 로 mh_bot 에 전달
    return send_telegram


def load_sent() -> set[str]:
    try:
        return set(json.loads(SENT_FILE.read_text(encoding="utf-8")))
    except (OSError, ValueError):
        return set()


def run(today: dt.date, dry_run: bool, events=None, send=None) -> int:
    ts = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        events = events if events is not None else load_events()
        sent = load_sent()
        alerts = select_alerts(events, today, sent)
        if not alerts:
            print(f"[{ts}] {today} 알릴 일정 없음")
            return 0
        msg = build_message(alerts, today)
        if dry_run:
            print(msg)
            print(f"[{ts}] dry-run — 발송·기록 안 함 ({len(alerts)}건)")
            return 0
        if send is None:
            send = pick_sender()
        if not send(msg):
            print(f"[{ts}] 발송 실패 ({len(alerts)}건) — 기록 안 함", file=sys.stderr)
            return 1
        SENT_FILE.parent.mkdir(parents=True, exist_ok=True)
        SENT_FILE.write_text(json.dumps(sorted(sent | {a["key"] for a in alerts}),
                                        ensure_ascii=False, indent=0), encoding="utf-8")
        print(f"[{ts}] 발송 완료 {len(alerts)}건")
        return 0
    except Exception as ex:  # 시트/네트워크 오류도 로그 남기고 종료코드 1
        print(f"[{ts}] 오류: {ex!r}", file=sys.stderr)
        return 1


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--today", help="YYYY-MM-DD (날짜 시뮬레이션)")
    a = ap.parse_args()
    today = dt.date.fromisoformat(a.today) if a.today else dt.datetime.now(ZoneInfo("Asia/Seoul")).date()
    return run(today, a.dry_run)


if __name__ == "__main__":
    sys.exit(main())
