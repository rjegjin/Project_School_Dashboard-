#!/usr/bin/env python3
"""`일정` 시트 → 캘린더(.ics) + 가독용 HTML.

  python generate_schedule.py 2026 [--out DIR] [--ics-only|--html-only]

시트가 원본이다. 여기서는 읽기만 한다.
ics는 RFC 5545 텍스트라 라이브러리를 붙이지 않는다 (stdlib만).
"""
from __future__ import annotations

import argparse
import datetime as dt
import os
import sys

import gspread
from google.oauth2.service_account import Credentials

from schedule_schema import SHEET_TITLE, parse_rows

KEY_FILE = "/home/rjegj/projects/.secrets/service_key.json"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets.readonly"]
SPREADSHEET_IDS = {"2026": "14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0"}
CAL_NAME = "목일중 고입일정"

STAGE_ICON = {"원서접수": "📝", "발표": "📣", "면접": "🗣", "실기": "🎨",
              "등록": "✍️", "배정": "🏫", "서류": "📄", "기타": "•"}


# ── ics ───────────────────────────────────────────────────────────────────
def esc(s: str) -> str:
    return (s.replace("\\", "\\\\").replace(";", "\\;")
             .replace(",", "\\,").replace("\n", "\\n"))


def fold(line: str) -> str:
    """RFC 5545: 한 줄 75옥텟. 한글은 3바이트라 글자 수로 자르면 깨진다."""
    out, buf, size = [], "", 0
    for ch in line:
        n = len(ch.encode())
        if size + n > 73:
            out.append(buf)
            buf, size = " ", 1
        buf += ch
        size += n
    out.append(buf)
    return "\r\n".join(out)


def to_ics(events: list[dict], stamp: dt.datetime) -> str:
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0",
             "PRODID:-//mokil//highschool-admission//KO", "CALSCALE:GREGORIAN",
             "METHOD:PUBLISH", f"X-WR-CALNAME:{esc(CAL_NAME)}", "X-WR-TIMEZONE:Asia/Seoul"]
    ts = stamp.strftime("%Y%m%dT%H%M%SZ")
    for e in events:
        title = f"[{e['period']}] {e['target']} {e['stage']}"
        if e["confidence"] == "미확정":
            title += " (미확정)"
        desc = " / ".join(x for x in (
            f"구분: {e['kind']}", f"확정도: {e['confidence']}",
            f"출처: {e['source']}" if e["source"] else "", e["note"]) if x)
        lines += ["BEGIN:VEVENT", f"UID:{e['uid']}", f"DTSTAMP:{ts}"]
        if e["time_start"]:
            # 시각이 있으면 시간 이벤트. 없으면 종일 (대부분 이쪽)
            lines += [f"DTSTART;TZID=Asia/Seoul:{e['start']:%Y%m%d}T{_hhmm(e['time_start'])}00",
                      f"DTEND;TZID=Asia/Seoul:{e['end']:%Y%m%d}T{_hhmm(e['time_end'] or e['time_start'])}00"]
        else:
            # 종일 이벤트의 DTEND는 배타적 — 마지막 날 +1일이어야 한다
            lines += [f"DTSTART;VALUE=DATE:{e['start']:%Y%m%d}",
                      f"DTEND;VALUE=DATE:{e['end'] + dt.timedelta(days=1):%Y%m%d}"]
        lines += [fold(f"SUMMARY:{esc(title)}"), fold(f"DESCRIPTION:{esc(desc)}")]
        if e["place"]:
            lines.append(fold(f"LOCATION:{esc(e['place'])}"))
        lines.append("TRANSP:TRANSPARENT")
        for d in e["alarms"]:
            lines += ["BEGIN:VALARM", "ACTION:DISPLAY",
                      fold(f"DESCRIPTION:{esc(title)} D-{d}"),
                      f"TRIGGER:-P{d}D", "END:VALARM"]
        lines.append("END:VEVENT")
    lines.append("END:VCALENDAR")
    return "\r\n".join(lines) + "\r\n"


def _hhmm(t: str) -> str:
    t = t.strip().replace(":", "")
    return (t + "0000")[:4]


# ── html ──────────────────────────────────────────────────────────────────
WD = "월화수목금토일"
PERIOD_LABEL = {
    "영재": ("영재학교", "3~8월 · 종료"),
    "전기": ("전기고", "과학고·예술·마이스터·특성화"),
    "후기": ("후기고", "일반고·자사고·외고/국제고"),
    "추가": ("추가모집", "1월"),
}
FONTS = ("https://fonts.googleapis.com/css2?family=Gowun+Batang:wght@400;700"
         "&family=IBM+Plex+Sans+KR:wght@400;500;600&family=IBM+Plex+Mono:wght@400;500&display=swap")


def dstr(d: dt.date) -> str:
    return f"{d.month}.{d.day}({WD[d.weekday()]})"


def span(e: dict) -> str:
    if e["start"] == e["end"]:
        return dstr(e["start"])
    same_month = e["start"].month == e["end"].month
    tail = f"{e['end'].day}({WD[e['end'].weekday()]})" if same_month else dstr(e["end"])
    return f"{dstr(e['start'])}–{tail}"


def state_of(e: dict, today: dt.date) -> tuple[str, str]:
    if e["end"] < today:
        return "완료", "done"
    if e["start"] <= today:
        return "진행중", "now"
    d = (e["start"] - today).days
    return f"D-{d}", ("soon" if d <= 7 else "ahead")


def to_html(events: list[dict], today: dt.date, fragment: bool = False) -> str:
    rows = [(e, *state_of(e, today)) for e in events]
    upcoming = [r for r in rows if r[2] in ("now", "soon")]

    body = []
    for period, (label, blurb) in PERIOD_LABEL.items():
        grp = [r for r in rows if r[0]["period"] == period]
        if not grp:
            continue
        left = sum(1 for r in grp if r[2] != "done")
        cls = "sec done-sec" if left == 0 else "sec"
        body.append(
            f'<section class="{cls}" data-period="{period}">'
            f'<div class="sec-head"><h2>{label}</h2><span class="blurb">{blurb}</span>'
            f'<span class="tally">{"모두 종료" if left == 0 else f"남은 일정 {left}"}'
            f'<i>/{len(grp)}</i></span></div><table>')
        for e, state, cls_r in grp:
            conf = "" if e["confidence"] == "공식" else f'<em class="cf">{e["confidence"]}</em>'
            note = f'<span class="note">{e["note"]}</span>' if e["note"] else ""
            body.append(
                f'<tr class="{cls_r}"><td class="dt">{span(e)}</td>'
                f'<td class="st"><span>{state}</span></td>'
                f'<td class="tg">{e["target"]}</td>'
                f'<td class="sg">{e["stage"]}</td>'
                f'<td class="rm">{conf}{note}</td></tr>')
        body.append("</table></section>")

    if upcoming:
        head = "".join(
            f'<li><b>{span(e)}</b><span>{e["target"]} {e["stage"]}</span><i>{state}</i></li>'
            for e, state, _ in upcoming)
        head_note = ""
    else:
        nxt = next((r for r in rows if r[2] == "ahead"), None)
        head = ('<li class="none">이번 주에 걸린 일정 없음</li>' if not nxt else
                f'<li class="none">이번 주에 걸린 일정 없음 · 다음은 '
                f'<b>{span(nxt[0])}</b> {nxt[0]["target"]} {nxt[0]["stage"]} '
                f'({nxt[1]})</li>')
        head_note = ""

    done_n = sum(1 for r in rows if r[2] == "done")
    page = f"""<link rel="stylesheet" href="{FONTS}">
<title>2027 고입 일정표</title>
<style>{CSS}</style>
<header>
  <p class="eyebrow">목일중학교 3학년 진학</p>
  <h1>2027학년도 고입 일정표</h1>
  <p class="sub">기준일 {today:%Y년 %-m월 %-d일} · 전체 {len(events)}건 중 {done_n}건 종료</p>
</header>
<div class="soon-box"><h2>이번 주</h2><ul>{head}</ul>{head_note}</div>
{''.join(body)}
<footer><p>출처 · 서울진로진학정보센터 「고등학교 입학 안내 – 주요일정」, 서울시교육청 2027학년도 고입전형 기본계획.
회색은 이미 지난 일정이다. <em>언론</em>·<em>미확정</em> 표시가 붙은 항목은 학교별 요강 공고 후 갱신된다.</p>
<p class="src">원본: 스프레드시트 <b>일정</b> 탭 · 이 페이지와 캘린더(.ics)는 같은 표에서 생성된다.</p></footer>"""
    if fragment:
        return page
    return ('<!doctype html>\n<html lang="ko">\n<meta charset="utf-8">\n'
            '<meta name="viewport" content="width=device-width,initial-scale=1">\n' + page + "\n</html>\n")


CSS = """
:root{
  --paper:#f5f7f8; --card:#ffffff; --ink:#182029; --mut:#6c7784; --faint:#98a3ae;
  --line:#e0e6ea; --rule:#c9d3da;
  --accent:#1f5d9c; --now:#166b48; --soon:#9c5a12;
  --now-bg:#e6f2ec; --soon-bg:#fbf1e2; --stripe:#f0f3f5;
}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]){
  --paper:#10151a; --card:#161c23; --ink:#e6ecf2; --mut:#94a1ad; --faint:#6b7783;
  --line:#232b34; --rule:#333d47;
  --accent:#7db2e8; --now:#5fc396; --soon:#e0a95f;
  --now-bg:#132a21; --soon-bg:#2b2214; --stripe:#141a20;
}}
:root[data-theme="dark"]{
  --paper:#10151a; --card:#161c23; --ink:#e6ecf2; --mut:#94a1ad; --faint:#6b7783;
  --line:#232b34; --rule:#333d47;
  --accent:#7db2e8; --now:#5fc396; --soon:#e0a95f;
  --now-bg:#132a21; --soon-bg:#2b2214; --stripe:#141a20;
}
*{box-sizing:border-box}
body{
  margin:0 auto; padding:40px 20px 64px; max-width:880px;
  background:var(--paper); color:var(--ink);
  font:400 15px/1.6 "IBM Plex Sans KR","Apple SD Gothic Neo","Malgun Gothic",sans-serif;
  -webkit-font-smoothing:antialiased;
}
header{border-bottom:2px solid var(--rule); padding-bottom:18px; margin-bottom:26px}
.eyebrow{margin:0 0 6px; font-size:12px; letter-spacing:.14em; color:var(--accent); font-weight:600}
h1{margin:0; font-family:"Gowun Batang",serif; font-weight:700; font-size:34px;
   letter-spacing:-.01em; text-wrap:balance}
.sub{margin:8px 0 0; color:var(--mut); font-size:13.5px; font-variant-numeric:tabular-nums}

.soon-box{background:var(--card); border:1px solid var(--line); border-left:3px solid var(--accent);
  border-radius:2px; padding:16px 20px; margin-bottom:34px}
.soon-box h2{margin:0 0 10px; font-size:11.5px; letter-spacing:.16em; color:var(--accent); font-weight:600}
.soon-box ul{margin:0; padding:0; list-style:none; display:flex; flex-direction:column; gap:7px}
.soon-box li{display:flex; align-items:baseline; gap:12px}
.soon-box b{font-family:"IBM Plex Mono",monospace; font-weight:500; font-size:13.5px;
  color:var(--ink); white-space:nowrap; min-width:104px}
.soon-box i{font-style:normal; font-weight:600; color:var(--soon); margin-left:auto; font-size:13px}
.soon-box .none{color:var(--mut); font-size:14px; display:block}
.soon-box .none b{min-width:0; display:inline; margin-right:4px}

.sec{margin-bottom:38px}
.sec-head{display:flex; align-items:baseline; gap:12px; flex-wrap:wrap;
  border-bottom:1px solid var(--rule); padding-bottom:7px; margin-bottom:2px}
.sec-head h2{margin:0; font-family:"Gowun Batang",serif; font-size:21px; font-weight:700}
.blurb{color:var(--faint); font-size:12.5px}
.tally{margin-left:auto; font-size:12.5px; color:var(--mut); font-variant-numeric:tabular-nums}
.tally i{font-style:normal; color:var(--faint)}
.done-sec{opacity:.62}
.done-sec .sec-head h2{color:var(--mut)}

table{width:100%; border-collapse:collapse}
td{padding:9px 10px; border-bottom:1px solid var(--line); vertical-align:baseline}
tr:nth-child(even) td{background:var(--stripe)}
.dt{width:150px; white-space:nowrap; font-family:"IBM Plex Mono",monospace;
  font-size:13px; font-variant-numeric:tabular-nums; color:var(--mut)}
.st{width:70px; white-space:nowrap; font-size:12.5px; color:var(--faint)}
.st span{display:inline-block}
.tg{font-weight:500}
.sg{width:92px; white-space:nowrap; color:var(--mut); font-size:13.5px}
.rm{text-align:right}

tr.done td{color:var(--faint)}
tr.done .dt,tr.done .tg,tr.done .sg{color:var(--faint)}
tr.done .tg{font-weight:400; text-decoration:line-through; text-decoration-color:var(--line)}
tr.now td{background:var(--now-bg)}
tr.now .dt,tr.now .tg{color:var(--ink)}
tr.now .st span{color:var(--now); font-weight:600}
tr.soon td{background:var(--soon-bg)}
tr.soon .st span{color:var(--soon); font-weight:600}
tr.ahead .st span{color:var(--mut)}

.cf{font-style:normal; font-size:11px; padding:1px 7px; border:1px solid var(--line);
  border-radius:2px; color:var(--mut); margin-right:7px; white-space:nowrap}
.note{font-size:12.5px; color:var(--faint)}
footer{margin-top:44px; padding-top:16px; border-top:2px solid var(--rule);
  font-size:12.5px; color:var(--mut)}
footer p{margin:0 0 6px} footer em{font-style:normal; color:var(--ink)}
.src{color:var(--faint)}
@media (max-width:620px){
  body{padding:28px 14px 48px} h1{font-size:26px}
  .sg,.rm{display:none} .dt{width:126px; font-size:12px} .st{width:58px}
  .soon-box b{min-width:92px}
}
@media print{
  body{max-width:none; padding:0; background:#fff}
  .soon-box{break-inside:avoid} .sec{break-inside:avoid}
}
"""


def load_events(year: str) -> list[dict]:
    ss_id = SPREADSHEET_IDS.get(year)
    if not ss_id:
        sys.exit(f"\u274c \uc9c0\uc6d0\ud558\uc9c0 \uc54a\ub294 \uc5f0\ub3c4: {year}")
    gc = gspread.authorize(Credentials.from_service_account_file(KEY_FILE, scopes=SCOPES))
    ws = gc.open_by_key(ss_id).worksheet(SHEET_TITLE)
    return parse_rows(ws.get_values())  # \ud45c\uc2dc \ubb38\uc790\uc5f4\ub85c \uc77d\ub294\ub2e4 (yyyy-mm-dd(ddd))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("year", nargs="?", default="2026")
    ap.add_argument("--out", default=os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                                  "..", "reports"))
    ap.add_argument("--ics-only", action="store_true")
    ap.add_argument("--html-only", action="store_true")
    ap.add_argument("--fragment", help="아티팩트 게시용 조각 HTML 경로")
    args = ap.parse_args()

    events = load_events(args.year)
    if not events:
        sys.exit("\u274c \uc77c\uc815 \uc2dc\ud2b8\uc5d0\uc11c \uc77d\uc740 \uc774\ubca4\ud2b8\uac00 0\uac74\uc785\ub2c8\ub2e4.")
    os.makedirs(args.out, exist_ok=True)
    today = dt.date.today()

    if not args.html_only:
        p = os.path.join(args.out, "\uace0\uc785\uc77c\uc815_2027.ics")
        with open(p, "w", encoding="utf-8", newline="") as f:
            f.write(to_ics(events, dt.datetime.now(dt.timezone.utc)))
        print(f"\U0001f4c5 {p} \u2014 {len(events)}\uac74")
    if not args.ics_only:
        p = os.path.join(args.out, "\uace0\uc785\uc77c\uc815_2027.html")
        with open(p, "w", encoding="utf-8") as f:
            f.write(to_html(events, today))
        print(f"\U0001f5a8  {p}")
        if args.fragment:
            with open(args.fragment, "w", encoding="utf-8") as f:
                f.write(to_html(events, today, fragment=True))
            print(f"\U0001f4c4 {args.fragment}")

    left = sum(1 for e in events if e["end"] >= today)
    nxt = [e for e in events if e["start"] >= today][:3]
    print(f"   \ub0a8\uc740 \uc77c\uc815 {left}\uac74 \u00b7 \ub2e4\uc74c: "
          + ", ".join(f"{e['target']} {e['stage']}({e['start']:%m/%d})" for e in nxt))


if __name__ == "__main__":
    main()
