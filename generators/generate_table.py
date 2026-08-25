#!/usr/bin/env python3
"""
2026 고입 컬러 리포트 생성기 (워터폴 배지형)

데이터 소스: 입시_트래킹 시트
출력:
  reports/전기고_컬러리포트.html  — 영재고/과학고/예술계고/특성화고 (인쇄 최적화)
  reports/후기고_컬러리포트.html  — 자사고/외고·국제고/비평준화고/기타

실행:
  python generate_table.py            # 2026 기본 (반별 시트 동기화 후 생성)
  python generate_table.py 2026
  python generate_table.py 2026 --no-sync   # 동기화 건너뛰고 현재 트래킹으로만
"""

import subprocess
import sys
import os
import re
import gspread
from google.oauth2.service_account import Credentials
from datetime import datetime

from school_types import normalize_school

# ==========================================
# 설정
# ==========================================
KEY_FILE = "/home/rjegj/projects/.secrets/service_key.json"
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

SPREADSHEET_IDS = {
    "2025": "1I_Cy5TZEnG0GmoThLPJJR7ZrXxUgXzsDDzu2zOtmjQI",
    "2026": "14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0",
}

# 전기고 → 우선순위순
EARLY_TYPES = ["영재고", "과학고", "예술계고", "특성화고"]
# 후기고
LATE_TYPES  = ["자사고", "외고/국제고", "비평준화고", "기타/대안"]

OUTPUT_DIR = os.path.join(os.path.dirname(__file__), "..", "reports")

# 섹션 헤더 색 — 전기고는 연두, 후기고 중 예술계고·자사고·외고/국제고는 분홍.
# oklab으로 두 색의 밝기(L)를 맞춰 인쇄 농도를 같게 한다. 값은 CSS 변수로 나간다.
CSS = r"""
:root{
  --ground:#f7f7f9; --card:#fff; --ink:#1b1f24; --ink2:#5c6470; --ink3:#878e99;
  --line:#e4e6ec; --line2:#eef0f4;
  --hd-g-bg:oklab(0.94 -0.045 0.026); --hd-g-fg:oklab(0.44 -0.087 0.05); --hd-g-ln:oklab(0.87 -0.058 0.033);
  --hd-p-bg:oklab(0.94 0.048 -0.004); --hd-p-fg:oklab(0.46 0.139 -0.012); --hd-p-ln:oklab(0.87 0.068 -0.006);
  --pass:#12704a; --pass-bg:#e4f2ea; --stage:#1f5b9e; --stage-bg:#e5edf7;
  --fail:#9b555c; --fail-bg:#f4ecec; --wait:#6a7280; --wait-bg:#eef0f3;
  --check:#8a5c0c; --check-bg:#faf0da; --shadow:0 1px 2px rgba(20,24,32,.06),0 0 0 1px var(--line);
}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]){
  --ground:#12151a; --card:#1a1e25; --ink:#e7e9ee; --ink2:#a0a8b4; --ink3:#79818e;
  --line:#2b313a; --line2:#242932;
  --hd-g-bg:oklab(0.33 -0.045 0.026); --hd-g-fg:oklab(0.88 -0.075 0.045); --hd-g-ln:oklab(0.42 -0.05 0.03);
  --hd-p-bg:oklab(0.33 0.05 -0.004); --hd-p-fg:oklab(0.88 0.09 -0.01); --hd-p-ln:oklab(0.42 0.06 -0.006);
  --pass:#69cf9f; --pass-bg:#153027; --stage:#7ab3ee; --stage-bg:#14263a;
  --fail:#d29aa0; --fail-bg:#2e2124; --wait:#98a0ac; --wait-bg:#23282f;
  --check:#e0b055; --check-bg:#332818; --shadow:0 1px 2px rgba(0,0,0,.3),0 0 0 1px var(--line);
}}
:root[data-theme="dark"]{
  --ground:#12151a; --card:#1a1e25; --ink:#e7e9ee; --ink2:#a0a8b4; --ink3:#79818e;
  --line:#2b313a; --line2:#242932;
  --hd-g-bg:oklab(0.33 -0.045 0.026); --hd-g-fg:oklab(0.88 -0.075 0.045); --hd-g-ln:oklab(0.42 -0.05 0.03);
  --hd-p-bg:oklab(0.33 0.05 -0.004); --hd-p-fg:oklab(0.88 0.09 -0.01); --hd-p-ln:oklab(0.42 0.06 -0.006);
  --pass:#69cf9f; --pass-bg:#153027; --stage:#7ab3ee; --stage-bg:#14263a;
  --fail:#d29aa0; --fail-bg:#2e2124; --wait:#98a0ac; --wait-bg:#23282f;
  --check:#e0b055; --check-bg:#332818; --shadow:0 1px 2px rgba(0,0,0,.3),0 0 0 1px var(--line);
}
*{box-sizing:border-box}
body{margin:0;background:var(--ground);color:var(--ink);
  font-family:"IBM Plex Sans KR","Apple SD Gothic Neo",system-ui,sans-serif;
  font-size:13px;line-height:1.5;-webkit-print-color-adjust:exact;print-color-adjust:exact}
.wrap{max-width:1240px;margin:0 auto;padding:28px 20px 40px;display:flex;flex-direction:column;gap:20px}

/* 페이지 머리 — 제목과 한눈 집계 */
.top{display:flex;flex-wrap:wrap;align-items:flex-end;justify-content:space-between;gap:16px;
  padding-bottom:16px;border-bottom:1px solid var(--line)}
h1{margin:0;font-size:22px;font-weight:600;letter-spacing:-.02em;text-wrap:balance}
.sub{margin:4px 0 0;color:var(--ink3);font-size:11.5px;
  font-family:"IBM Plex Mono",ui-monospace,monospace}
.stats{display:flex;gap:22px;flex-wrap:wrap}
.stat{display:flex;flex-direction:column;gap:1px}
.stat b{font-family:"IBM Plex Mono",ui-monospace,monospace;font-size:19px;font-weight:500;
  font-variant-numeric:tabular-nums;line-height:1.1}
.stat span{font-size:10.5px;color:var(--ink3);letter-spacing:.06em}
.stat.s-pass b{color:var(--pass)} .stat.s-stage b{color:var(--stage)}
.stat.s-check b{color:var(--check)}
.btn{font:inherit;font-size:12px;padding:7px 14px;border-radius:7px;cursor:pointer;
  background:var(--card);color:var(--ink);border:1px solid var(--line)}
.btn:hover{background:var(--line2)}
.btn:focus-visible{outline:2px solid var(--stage);outline-offset:2px}

/* 섹션 카드 */
.grid{display:flex;gap:14px;align-items:flex-start;flex-wrap:wrap}
.card{flex:1 1 260px;min-width:0;background:var(--card);border-radius:10px;
  box-shadow:var(--shadow);overflow:hidden}
.card>header{padding:9px 12px;text-align:center;border-bottom:2px solid var(--line)}
.card>header h2{margin:0;font-size:13.5px;font-weight:600;display:flex;
  align-items:center;justify-content:center;gap:6px}
.count{font-family:"IBM Plex Mono",ui-monospace,monospace;font-size:11px;font-weight:500;
  font-variant-numeric:tabular-nums;padding:1px 7px;border-radius:99px;
  background:color-mix(in oklab,currentColor 14%,transparent)}
.tally{margin:3px 0 0;font-size:10.5px;opacity:.75;font-variant-numeric:tabular-nums}
.hd-green{background:var(--hd-g-bg);color:var(--hd-g-fg);border-bottom-color:var(--hd-g-ln)}
.hd-pink{background:var(--hd-p-bg);color:var(--hd-p-fg);border-bottom-color:var(--hd-p-ln)}
.hd-plain{background:var(--line2);color:var(--ink2)}

/* 표 */
.scroll{overflow-x:auto}
table{width:100%;border-collapse:collapse;font-size:12px}
th{padding:6px 4px;font-weight:500;font-size:10.5px;color:var(--ink3);
  letter-spacing:.04em;background:var(--line2);border-bottom:1px solid var(--line)}
td{padding:5px 4px;border-bottom:1px solid var(--line2);vertical-align:middle}
tbody tr:last-child td{border-bottom:0}
tbody tr:hover{background:var(--line2)}
th.num,td.num{width:26px;text-align:center;color:var(--ink3);
  font-family:"IBM Plex Mono",ui-monospace,monospace;font-variant-numeric:tabular-nums}
th.ban,td.ban{width:52px;text-align:center;color:var(--ink2);white-space:nowrap}
th.nm,td.nm{width:62px;text-align:center;font-weight:600;white-space:nowrap}
th.g,td.g{width:28px;text-align:center;font-size:11px}
.g-m{color:var(--stage)} .g-f{color:var(--fail)}
td.sch{padding-left:8px;color:var(--ink);word-break:keep-all}
/* 접수 전(희망)은 흐린 색 + 점선 밑줄 — 흑백 인쇄에서도 구별된다 */
td.sch.hope{color:var(--ink3);text-decoration:underline dotted;
  text-decoration-color:color-mix(in oklab,var(--ink3) 55%,transparent);text-underline-offset:3px}
th.sch{text-align:left;padding-left:8px}
th.st,td.st{width:78px;text-align:center}
.empty{text-align:center;padding:20px 0;color:var(--ink3);font-size:11px}

/* 진행 상태 — 색과 형태 둘 다로 구분해 흑백 인쇄에서도 읽힌다 */
.badge{display:inline-block;padding:2px 7px;border-radius:5px;font-size:10.5px;
  font-weight:600;white-space:nowrap;border:1px solid transparent}
.b-final{background:var(--pass-bg);color:var(--pass);border-color:var(--pass)}
.b-assigned{background:var(--pass-bg);color:var(--pass);border-color:var(--pass)}
.b-stage{background:var(--stage-bg);color:var(--stage);border-color:var(--stage)}
.b-pending{background:var(--wait-bg);color:var(--wait)}
.b-fail{background:var(--fail-bg);color:var(--fail);text-decoration:line-through}
.b-giveup{background:var(--wait-bg);color:var(--wait);text-decoration:line-through}
.b-check{background:var(--check-bg);color:var(--check);border-color:var(--check)}
.warn{margin-left:4px;font-size:10px;color:var(--check);font-weight:700}
.hope-key{color:var(--ink3);text-decoration:underline dotted;text-underline-offset:3px}

/* 범례·꼬리말 */
.legend{display:flex;flex-wrap:wrap;gap:14px;font-size:10.5px;color:var(--ink3)}
.legend i{font-style:normal;display:inline-flex;align-items:center;gap:5px}
.dot{width:8px;height:8px;border-radius:2px;display:inline-block}
foot,footer{color:var(--ink3);font-size:10.5px;text-align:center;
  border-top:1px solid var(--line);padding-top:12px}
footer a{color:var(--ink2)}

@media print{
  @page{size:A4 landscape;margin:8mm}
  body{background:#fff;font-size:10.5px}
  .wrap{max-width:none;padding:0;gap:10px}
  .no-print{display:none!important}
  .card{box-shadow:none;border:1px solid #d8dbe1;break-inside:avoid}
  .grid{flex-wrap:nowrap}
}
@media (prefers-reduced-motion:reduce){*{transition:none!important;animation:none!important}}
"""

SECTION_COLOR = dict(
    {t: "green" for t in ["영재고", "과학고", "특성화고"]},
    **{t: "pink" for t in ["예술계고", "자사고", "외고/국제고"]},
)


def header_style(section_title: str) -> str:
    """섹션 헤더의 색 계열 클래스. 없으면 중립색."""
    return f'hd-{SECTION_COLOR[section_title]}' if section_title in SECTION_COLOR else "hd-plain"


# 입시_트래킹 시기 슬롯 (2026-07-07 재설계). 유형 → 그 학생이 속한 슬롯.
SLOT_COLS = {
    "영재고": ("영재고_접수", "영재고_결과"),
    "전기":   ("전기_접수학교", "전기_결과"),
    "후기":   ("후기_접수학교", "후기_결과"),
}
# 슬롯 → 그 슬롯의 유형이 적힌 입시_트래킹 컬럼. 영재고 슬롯은 유형이 자명하다.
SLOT_TYPE_COL = {"전기": "전기_유형", "후기": "후기_유형"}
SLOT_ORDER = ["영재고", "전기", "후기"]
TYPE_SLOT = {"영재고": "영재고"}
TYPE_SLOT.update({t: "전기" for t in ["과학고", "예술계고", "특성화고"]})

# 결과 칸은 사람이 손으로 적는다. "최종합", "최종 합격", "서울과학고 최종합"이 다 같은 뜻이다.
# 표준 코드(sync_type_to_tracking.RESULT_CODES)만 받지 말고 단계·합불을 따로 읽는다.
STAGE_RE = re.compile(r"(최종|추가|예비|[1-4])\s*차?")
# 3차·4차 합격은 마지막 관문이라 최종 합격과 같다 (2026-08 확정)
FINAL_STAGES = {"최종", "3", "4", ""}
FAIL_RE  = re.compile(r"불합격?|불$|탈락|미달|^[xX]\b|^[xX][^가-힣a-zA-Z]")
PASS_RE  = re.compile(r"합격?")
GIVEUP_RE = re.compile(r"포기|취소|철회|미접수")


def result_status(raw: str):
    """결과 원문 → (표시 라벨, 종류). 종류로 색과 집계가 갈린다."""
    v = re.sub(r"\s+", "", raw or "")
    if not v:
        return "지원중", "pending"
    if GIVEUP_RE.search(v):
        return "포기", "giveup"

    m = STAGE_RE.search(v)
    stage = m.group(1) if m else ""
    label = {"최종": "최종", "추가": "추가", "예비": "예비"}.get(stage, f"{stage}차" if stage else "")

    if FAIL_RE.search(v):
        return (f"{label} 불합격".strip(), "fail")
    if PASS_RE.search(v):
        if stage in FINAL_STAGES:
            return "최종 합격", "final"
        return (f"{label} 합격".strip(), "stage")
    if stage:
        return (f"{label} 진행중", "pending")
    return raw.strip(), "check"  # 단계도 합불도 못 읽음 — 원문 그대로 보여주고 확인 요청


def pick_slot(hope_type: str, slots: dict) -> str:
    """어느 시기 슬롯을 이 리포트의 근거로 쓸지 고른다.

    데이터가 있는 가장 늦은 슬롯이 현재 진행 단계다(sync_type_to_tracking.data_status와 동일 규칙).
    아무 슬롯도 안 찼으면 희망유형이 속한 슬롯 — 아직 접수 전이라는 뜻이다.
    """
    # 접수학교가 적힌 슬롯이 우선이다. 학교 없이 결과만 있는 칸(오입력)이
    # 더 늦은 슬롯이라는 이유로 선택되면, 어느 학교 결과인지 모르는 채로 표시된다.
    for slot in reversed(SLOT_ORDER):
        if slots.get(slot, ("", ""))[0]:
            return slot
    for slot in reversed(SLOT_ORDER):
        if slots.get(slot, ("", ""))[1]:
            return slot
    return TYPE_SLOT.get(hope_type, "후기")


def pick_section(hope_type: str, slot: str, school: str, slot_type: str) -> str:
    """어느 섹션에서 이 학생을 판단할지 — "지금 진행 중인 전형" 기준.

    영재고 떨어지고 세종과학고에 접수했으면 과학고 칸에서 봐야 한다.
    희망유형(영재고)은 이미 끝난 이야기다. 아직 접수 전이면 희망유형이 맞다.
    """
    if not school:
        return hope_type
    return (slot if slot == "영재고" else slot_type) or hope_type


# ==========================================
# 데이터 수집
# ==========================================
def fetch_from_tracking(year: str):
    """입시_트래킹 시트에서 유형 있는 학생 로드"""
    ss_id = SPREADSHEET_IDS.get(year)
    if not ss_id:
        print(f"❌ 지원하지 않는 연도: {year}")
        sys.exit(1)

    print(f"🔄 {year} 스프레드시트 연결 중...")
    creds = Credentials.from_service_account_file(KEY_FILE, scopes=SCOPES)
    gc = gspread.authorize(creds)
    ss = gc.open_by_key(ss_id)

    sht = ss.worksheet("입시_트래킹")
    rows = sht.get_all_values()
    if not rows:
        print("❌ 입시_트래킹 시트가 비어 있습니다.")
        return []

    header = rows[0]

    def col(*names):
        for name in names:
            if name in header:
                return header.index(name)
        return None

    idx = {}
    for name in ["학년", "반", "번호", "조기졸업여부", "데이터상태", "최종배정학교"] + \
                [c for pair in SLOT_COLS.values() for c in pair] + list(SLOT_TYPE_COL.values()):
        idx[name] = col(name)
    idx["성명"] = col("성명", "이름")
    idx["성별"] = col("성별")
    idx["희망유형"] = col("희망유형", "최종유형", "유형")
    idx["희망학교"] = col("희망학교_표준명", "희망학교", "지원학교")

    missing = [k for k in ("성명", "희망유형") if idx[k] is None]
    if missing:
        print(f"❌ 필수 컬럼 없음: {missing} / 실제 헤더: {header}")
        return []
    stale = [k for k in SLOT_COLS["영재고"] if idx[k] is None]
    if stale:
        print(f"⚠️ 시기 슬롯 컬럼 없음({stale}) — 접수·결과 없이 희망만 표시됩니다.")

    def get(r, key):
        i = idx.get(key)
        return r[i].strip() if i is not None and i < len(r) else ""

    students = []
    for r in rows[1:]:
        name = get(r, "성명")
        if not name:
            continue
        hope_type = get(r, "희망유형")
        slots = {s: (get(r, sc), get(r, rc)) for s, (sc, rc) in SLOT_COLS.items()}
        if not hope_type and not any(any(v) for v in slots.values()):
            continue

        assigned = get(r, "최종배정학교")   # 진학부 확정값 — 결과 코드보다 우선
        base = {
            "class": get(r, "반"), "num": get(r, "번호"), "name": name,
            "gender": get(r, "성별"), "hope_type": hope_type,
            "needs_check": "확인필요" in get(r, "데이터상태"),
            "grade": get(r, "학년"),
            "early_grad": get(r, "조기졸업여부").upper() in ("O", "○", "예", "1", "TRUE"),
        }

        # 접수한 전형마다 한 줄씩 낸다. 영재고 불합격 후 세종과학고에 접수했으면
        # 영재고 칸에 불합격으로, 과학고 칸에 지원중으로 동시에 있어야 한다.
        applied = [sl for sl in SLOT_ORDER if any(slots.get(sl, ("", "")))]
        for sl in applied:
            school, result = slots[sl]
            status, kind = result_status(result)
            slot_type = get(r, SLOT_TYPE_COL[sl]) if sl in SLOT_TYPE_COL else ""
            # 배정은 마지막 전형의 귀결이다 — 그 줄에만 얹는다
            if assigned and sl == applied[-1]:
                school, status, kind, result = assigned, "배정완료", "assigned", assigned
            students.append(dict(base,
                type=pick_section(hope_type, sl, school, slot_type),
                school=school or get(r, "희망학교") or hope_type,
                status=status, kind=kind, raw=result, applied=bool(school)))

        if not applied:  # 아직 접수 전 — 희망유형 칸에 대기로 한 줄
            status, kind = ("배정완료", "assigned") if assigned else ("지원중", "pending")
            students.append(dict(base, type=hope_type,
                school=assigned or get(r, "희망학교") or hope_type,
                status=status, kind=kind, raw=assigned, applied=bool(assigned)))

    print(f"  → {len({(s['grade'], s['class'], s['num']) for s in students})}명 / {len(students)}행 로드 완료")
    return students


# ==========================================
# HTML 생성
# ==========================================
def make_badge(status: str, kind: str = "pending", raw: str = "") -> str:
    # 시트 원문을 title로 남긴다 — 표시는 정규화하되 근거는 지우지 않는다.
    tip = f' title="시트 원문: {raw}"' if raw and raw != status else ""
    return f'<span class="badge b-{kind}"{tip}>{status}</span>'


def section_summary(students: list) -> str:
    """섹션 헤더 한 줄 요약 — 인쇄본에서 '뭘 더 해야 하나'가 바로 보이게."""
    n = lambda *kinds: sum(1 for s in students if s.get("kind") in kinds)
    parts = []
    if n("final", "assigned"): parts.append(f'합격 {n("final", "assigned")}')
    if n("stage"):             parts.append(f'진행 {n("stage")}')
    if n("pending"):           parts.append(f'대기 {n("pending")}')
    if n("fail", "giveup"):    parts.append(f'종료 {n("fail", "giveup")}')
    check = sum(1 for s in students if s.get("kind") == "check" or s.get("needs_check"))
    if check:                  parts.append(f'⚠ 확인 {check}')
    return " · ".join(parts)


# 정규화는 매칭용이라 정식 명칭으로 모은다(한과영 → 한국과학영재학교). 표에는
# 반대로 선생님들이 실제로 쓰는 통칭을 쓴다 — 여기서만 짧게 되돌린다.
DISPLAY_ABBR = {
    "한국과학영재학교": "한국영재",
    "세종과학예술영재학교": "세종영재",
    "인천과학예술영재학교": "인천영재",
    "광주과학예술영재학교": "광주영재",
    "대구과학예술영재학교": "대구영재",
}


def display_school(name: str) -> str:
    """표에 쓸 짧은 이름. 서울과학고등학교와 서울과학고가 같은 폭으로 보인다."""
    std = normalize_school(name) or name
    return DISPLAY_ABBR.get(std, std)


def make_section(title: str, students: list) -> str:
    if not students:
        rows_html = '<tr><td colspan="6" class="empty">해당 없음</td></tr>'
    else:
        rows_html = ""
        for i, s in enumerate(students):
            # 조기졸업자는 반 칸이 "2학년 12반"이라 그 자체로 구별된다 — 태그를 덧붙이지 않는다.
            class_label = (f"{s.get('grade') or '2'}학년 {s['class']}반"
                           if s.get("early_grad") else f"{s['class']}반")
            # 희망/접수는 글자를 덧붙이지 않고 서체로 구분한다. 후기고는 342행 중
            # 대부분이 접수 전이라 "(희망)"을 매 줄에 적으면 그게 곧 소음이 된다.
            sch_cls = "sch" if s.get("applied") else "sch hope"
            tip = "" if s.get("applied") else ' title="아직 접수 전 — 희망학교"'
            warn = ('<span class="warn" title="입시_트래킹 데이터상태=확인필요">⚠</span>'
                    if s.get("needs_check") else "")
            rows_html += f"""
            <tr>
              <td class="num">{i + 1}</td>
              <td class="ban">{class_label}</td>
              <td class="nm">{s['name']}</td>
              <td class="g g-{'m' if s['gender'] == '남' else 'f'}">{s['gender']}</td>
              <td class="{sch_cls}"{tip}>{display_school(s['school'])}{warn}</td>
              <td class="st">{make_badge(s['status'], s.get('kind', 'pending'), s.get('raw', ''))}</td>
            </tr>"""

    return f"""
    <section class="card">
      <header class="{header_style(title)}">
        <h2>{title}<span class="count">{len(students)}</span></h2>
        <p class="tally">{section_summary(students)}</p>
      </header>
      <div class="scroll">
        <table>
          <thead><tr>
            <th class="num">No</th><th class="ban">반</th><th class="nm">이름</th>
            <th class="g">성별</th><th class="sch">지원학교</th><th class="st">진행상황</th>
          </tr></thead>
          <tbody>{rows_html}</tbody>
        </table>
      </div>
    </section>"""


def generate_html(sections: list, title: str, filepath: str, year: str) -> str:
    """sections: [(섹션명, [학생, ...]), ...]"""
    os.makedirs(os.path.dirname(filepath), exist_ok=True)

    body = "".join(make_section(t, st) for t, st in sections)
    everyone = [s for _t, st in sections for s in st]
    n = lambda *k: sum(1 for s in everyone if s.get("kind") in k)
    checks = sum(1 for s in everyone if s.get("kind") == "check" or s.get("needs_check"))
    stats = [("전체", len(everyone), ""), ("합격", n("final", "assigned"), "s-pass"),
             ("진행", n("stage"), "s-stage"), ("대기", n("pending"), ""),
             ("종료", n("fail", "giveup"), ""), ("확인 필요", checks, "s-check")]
    stats_html = "".join(
        f'<div class="stat {cls}"><b>{v}</b><span>{k}</span></div>' for k, v, cls in stats)

    legend = "".join(
        f'<i><span class="dot" style="background:var(--{c})"></span>{k}</i>'
        for k, c in [("합격", "pass"), ("단계 통과", "stage"), ("대기", "wait"),
                     ("불합격·포기", "fail"), ("확인 필요", "check")])
    legend += ('<i><span class="hope-key">학교명</span> 아직 접수 전(희망학교)</i>'
               '<i><span class="warn">⚠</span> 시트 입력 확인 필요</i>')

    html = f"""<title>{title}</title>
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+KR:wght@400;500;600&family=IBM+Plex+Mono:wght@400;500&display=swap">
<style>{CSS}</style>
<div class="wrap">
  <div class="top">
    <div>
      <h1>{title}</h1>
      <p class="sub">{year}학년도 목일중학교 · 갱신 {datetime.now().strftime('%Y-%m-%d %H:%M')}</p>
    </div>
    <div class="stats">{stats_html}</div>
    <button class="btn no-print" onclick="window.print()">인쇄</button>
  </div>

  <div class="grid">{body}</div>

  <div class="legend">{legend}</div>

  <footer>
    학교명은 짧은 이름으로 통일해 표시합니다(서울과학고등학교 → 서울과학고).
    반이 <b>2학년</b>으로 적힌 학생은 조기졸업 예정자입니다.
    한 학생이 여러 전형에 접수했으면 전형마다 한 줄씩 나옵니다.
  </footer>
</div>"""

    with open(filepath, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"  ✅ {os.path.basename(filepath)}  ({len(everyone)}행)")
    return os.path.abspath(filepath)


# ==========================================
# 실행
# ==========================================
def sync_tracking(year: str) -> None:
    """반별 시트 → 입시_트래킹을 먼저 맞춘다.

    리포트는 입시_트래킹만 읽는다. 이걸 안 돌리면 시트를 고쳐도 반영되지 않아
    "왜 아직 희망으로 나오지" 하게 된다 (2026-08 302!17 오승우).
    """
    cmd = [sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                        "sync_type_to_tracking.py"),
           year, "--apply-schema", "--no-legacy-fill"]
    print("🔄 입시_트래킹 동기화 중...")
    r = subprocess.run(cmd, capture_output=True, text=True)
    tail = [ln for ln in r.stdout.splitlines() if "업데이트:" in ln or "충돌" in ln]
    print("\n".join("  " + ln.strip() for ln in tail) or "  (변경 없음)")
    if r.returncode != 0:
        # 동기화가 깨져도 리포트는 낸다 — 다만 오래된 데이터임을 분명히 알린다.
        print(f"⚠️ 동기화 실패 (exit {r.returncode}) — 아래 리포트는 이전 데이터일 수 있습니다.")
        print((r.stderr or r.stdout).strip()[-600:])


def main():
    year = sys.argv[1] if len(sys.argv) > 1 else "2026"
    if "--no-sync" not in sys.argv:
        sync_tracking(year)
    students = fetch_from_tracking(year)
    if not students:
        print("⚠️ 데이터 없음.")
        return

    by_type = {}
    for s in students:
        by_type.setdefault(s["type"], []).append(s)

    out = lambda name: os.path.join(OUTPUT_DIR, name)
    print("\n[HTML 생성]")

    # 전기고
    early_sections = [(t, by_type.get(t, [])) for t in EARLY_TYPES if t in by_type]
    if early_sections:
        generate_html(early_sections, f"{year} 전기고 전형 진행 현황", out("전기고_컬러리포트.html"), year)

    # 후기고
    late_sections = [(t, by_type.get(t, [])) for t in LATE_TYPES if t in by_type]
    # 목록에 없는 기타 후기 유형
    known = set(EARLY_TYPES + LATE_TYPES)
    extra = [(t, v) for t, v in by_type.items() if t not in known]
    late_sections.extend(extra)

    if late_sections:
        generate_html(late_sections, f"{year} 후기고 전형 진행 현황", out("후기고_컬러리포트.html"), year)

    print(f"\n완료! reports/ 폴더에 컬러리포트 생성됨.")

    try:
        import webbrowser
        webbrowser.open(f"file://{os.path.abspath(out('전기고_컬러리포트.html'))}")
    except Exception:
        pass


if __name__ == "__main__":
    main()
