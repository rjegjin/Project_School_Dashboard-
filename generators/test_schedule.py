#!/usr/bin/env python3
"""일정 → ics/html 변환 검증. 실행: python test_schedule.py"""
import datetime as dt

from generate_schedule import esc, fold, to_html, to_ics
from schedule_schema import HEADERS, parse_rows, seed_rows

EV = parse_rows([HEADERS] + seed_rows())
ICS = to_ics(EV, dt.datetime(2026, 8, 31, tzinfo=dt.timezone.utc))
LINES = ICS.split("\r\n")


def t_all_day_dtend_is_exclusive():
    # 마이스터고 접수 10/19~10/22 → DTEND는 10/23이어야 22일이 포함된다
    i = LINES.index("UID:전기-마이스터고-원서접수-2026-10-19@mokil-highschool")
    blk = LINES[i:i + 6]
    assert "DTSTART;VALUE=DATE:20261019" in blk, blk
    assert "DTEND;VALUE=DATE:20261023" in blk, blk


def t_single_day_event():
    i = LINES.index("UID:전기-마이스터고-발표-2026-11-04@mokil-highschool")
    assert "DTEND;VALUE=DATE:20261105" in LINES[i:i + 6]


def t_structure_balanced():
    assert LINES[0] == "BEGIN:VCALENDAR" and "END:VCALENDAR" in LINES
    assert LINES.count("BEGIN:VEVENT") == LINES.count("END:VEVENT") == len(EV)
    assert LINES.count("BEGIN:VALARM") == LINES.count("END:VALARM")
    assert len({l for l in LINES if l.startswith("UID:")}) == len(EV)


def t_folding_keeps_utf8():
    long = "SUMMARY:" + "가" * 80
    out = fold(long)
    assert all(len(l.encode()) <= 75 for l in out.split("\r\n"))
    assert out.replace("\r\n ", "") == long          # 되돌리면 원문
    assert all(l.startswith(" ") for l in out.split("\r\n")[1:])


def t_escaping():
    assert esc("a,b;c\\d\ne") == "a\\,b\\;c\\\\d\\ne"


def t_alarm_trigger():
    assert "TRIGGER:-P7D" in LINES and "TRIGGER:-P1D" in LINES


def t_html_states():
    html = to_html(EV, dt.date(2026, 10, 20))   # 마이스터 접수 진행중, 체고 특별 D-6
    assert 'class="now"' in html and 'class="soon"' in html and 'class="done"' in html
    assert "2027학년도 고입 일정" in html
    urls = [x for x in html.split('"') if x.startswith("http")]
    assert all(u.startswith("https://fonts.googleapis.com/") for u in urls), urls
    for period in ("영재", "전기", "후기", "추가"):
        assert f'data-period="{period}"' in html
    assert "모두 종료" in html          # 영재 섹션은 전부 지난 일정


def t_html_no_events_past():
    html = to_html(EV, dt.date(2027, 6, 1))
    assert "이번 주에 걸린 일정 없음" in html


if __name__ == "__main__":
    fns = [v for k, v in sorted(globals().items()) if k.startswith("t_")]
    for f in fns:
        f()
        print(f"  ✔ {f.__name__}")
    print(f"PASS {len(fns)}/{len(fns)} — 이벤트 {len(EV)}건")
