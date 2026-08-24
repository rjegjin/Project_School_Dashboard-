#!/usr/bin/env python3
"""
2026 고입 컬러 리포트 생성기 (워터폴 배지형)

데이터 소스: 입시_트래킹 시트
출력:
  reports/전기고_컬러리포트.html  — 영재고/과학고/예술계고/특성화고 (인쇄 최적화)
  reports/후기고_컬러리포트.html  — 자사고/외고·국제고/비평준화고/기타

실행:
  python generate_table.py         # 2026 기본
  python generate_table.py 2026
  python generate_table.py 2025
"""

import sys
import os
import re
import gspread
from google.oauth2.service_account import Credentials
from datetime import datetime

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
# oklab: 밝기(L)를 고정해 두 색의 인쇄 농도를 맞춘다. hex는 oklab 미지원 브라우저용 대체값.
PALETTE = {
    "green": ("#e6f4ea", "oklab(0.93 -0.052 0.03)", "#2f6b46", "oklab(0.45 -0.087 0.05)",
              "#c7e5d3", "oklab(0.86 -0.061 0.035)"),
    "pink":  ("#fbe8ee", "oklab(0.93 0.055 -0.005)", "#8f3355", "oklab(0.48 0.139 -0.012)",
              "#f2cdd9", "oklab(0.86 0.070 -0.006)"),
}
SECTION_COLOR = dict(
    {t: "green" for t in ["영재고", "과학고", "특성화고"]},
    **{t: "pink" for t in ["예술계고", "자사고", "외고/국제고"]},
)


def header_style(section_title: str) -> str:
    key = SECTION_COLOR.get(section_title)
    if not key:
        return ""
    bg, bg_ok, fg, fg_ok, bd, bd_ok = PALETTE[key]
    return (f'style="background:{bg};background:{bg_ok};'
            f'color:{fg};color:{fg_ok};'
            f'border-bottom-color:{bd};border-bottom-color:{bd_ok}"')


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

        slot = pick_slot(hope_type, slots)
        school, result = slots[slot]
        status, kind = result_status(result)

        # 끝난 앞 단계도 남긴다. 영재고 떨어지고 전기고로 넘어간 학생은
        # 최신 슬롯만 보면 "지원중"으로만 보여 불합격 이력이 사라진다.
        history = []
        for past in SLOT_ORDER:
            if past == slot:
                break
            ps, pr = slots.get(past, ("", ""))
            plabel, pkind = result_status(pr)
            if ps and pkind in ("fail", "giveup"):
                history.append(f"{ps} {plabel}")

        # 최종배정학교는 진학부 확정값이라 결과 코드보다 우선한다.
        assigned = get(r, "최종배정학교")
        if assigned:
            school, status, kind, result = assigned, "배정완료", "assigned", assigned

        slot_type = get(r, SLOT_TYPE_COL[slot]) if slot in SLOT_TYPE_COL else ""
        section_type = pick_section(hope_type, slot, school, slot_type)

        students.append({
            "class":  get(r, "반"),
            "num":    get(r, "번호"),
            "name":   name,
            "gender": get(r, "성별"),
            "type":   section_type,
            "hope_type": hope_type,
            "school": school or get(r, "희망학교") or hope_type,
            "status": status,
            "kind":   kind,
            "raw":    result,
            "needs_check": "확인필요" in get(r, "데이터상태"),
            "applied": bool(school),
            "history": history,
            "grade": get(r, "학년"),
            "early_grad": get(r, "조기졸업여부").upper() in ("O", "○", "예", "1", "TRUE"),
        })

    print(f"  → {len(students)}명 로드 완료")
    return students


# ==========================================
# HTML 생성
# ==========================================
def make_badge(status: str, kind: str = "pending", raw: str = "") -> str:
    base = "inline-flex items-center px-2 py-0.5 rounded text-xs font-bold border"
    style = {
        "final":    ("bg-green-100 text-green-700 border-green-200", "🎉 "),
        "assigned": ("bg-emerald-100 text-emerald-700 border-emerald-200", "🏫 "),
        "stage":    ("bg-blue-100 text-blue-700 border-blue-200", "📋 "),
        "pending":  ("bg-gray-100 text-gray-500 border-gray-200", ""),
        "fail":     ("bg-red-50 text-red-400 border-red-100 line-through", ""),
        "giveup":   ("bg-slate-100 text-slate-400 border-slate-200 line-through", ""),
        "check":    ("bg-amber-100 text-amber-700 border-amber-200", "⚠ "),
    }.get(kind, ("bg-slate-50 text-slate-500 border-slate-200", ""))
    cls, emoji = style
    # 원문을 title로 남긴다 — 표시는 정규화하되 근거는 지우지 않는다.
    tip = f' title="시트 원문: {raw}"' if raw and raw != status else ""
    return f'<span class="{base} {cls}"{tip}>{emoji}{status}</span>'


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


def make_section(title: str, students: list) -> str:
    summary = section_summary(students)
    style = header_style(title)
    if not students:
        rows_html = f'<tr><td colspan="6" class="text-center py-6 text-gray-300 text-xs">해당 없음</td></tr>'
    else:
        rows_html = ""
        for i, s in enumerate(students):
            gender_cls = "text-blue-500" if s["gender"] == "남" else "text-red-400"
            class_label = f"{s['class']}반"
            # 접수학교가 없으면 희망학교를 대신 보여주는 중이므로 그렇게 표시한다.
            hope_mark = "" if s.get("applied") else '<span class="ml-1 text-[10px] text-slate-400">(희망)</span>'
            # 시트 입력이 어긋난 행은 배지 색을 바꾸지 않고 학교명 옆에만 표시한다 (인쇄 가독성).
            if s.get("needs_check"):
                hope_mark += '<span class="ml-1 text-[10px] text-amber-600 font-bold" title="입시_트래킹 데이터상태=확인필요">⚠</span>'
            # 지난 단계 이력 — 취소선으로 "이미 끝난 일"임을 보인다
            history_html = "".join(
                f'<div class="text-[10px] text-slate-400 line-through">{h}</div>'
                for h in s.get("history", []))
            early_badge = ""
            if s.get("early_grad"):
                grade = s.get("grade") or "2"
                class_label = f"{grade}학년 {s['class']}반"
                early_badge = '<span class="ml-1 inline-flex items-center px-1.5 py-0.5 rounded bg-amber-100 text-amber-700 text-[10px] font-extrabold">조기졸업</span>'
            rows_html += f"""
            <tr class="hover:bg-slate-50 transition-colors">
                <td class="text-center text-gray-400 font-mono py-2 border-r border-gray-100">{i+1}</td>
                <td class="text-center py-2 border-r border-gray-100 text-gray-600">{class_label}</td>
                <td class="text-center py-2 border-r border-gray-100 font-semibold text-gray-800">{s['name']}</td>
                <td class="text-center py-2 border-r border-gray-100 text-xs {gender_cls}">{s['gender']}</td>
                <td class="py-2 border-r border-gray-100 pl-2 font-medium text-gray-700">{s['school']}{hope_mark}{early_badge}{history_html}</td>
                <td class="text-center py-2">{make_badge(s['status'], s.get('kind', 'pending'), s.get('raw', ''))}</td>
            </tr>"""

    return f"""
    <div class="flex-1 min-w-0 bg-white rounded-xl shadow-sm border border-gray-200 overflow-hidden">
        <h3 class="text-center font-bold bg-slate-50 py-2.5 border-b border-gray-200 text-slate-700 text-sm" {style}>
            {title}
            <span class="ml-1 inline-flex items-center justify-center px-2 py-0.5 rounded-full text-xs font-medium bg-slate-200 text-slate-600">{len(students)}</span>
            <div class="font-normal text-[10px] text-slate-400 mt-0.5">{summary}</div>
        </h3>
        <table class="w-full text-xs">
            <thead class="bg-slate-100 border-b border-gray-200 text-slate-500">
                <tr>
                    <th class="py-2 w-7">No</th>
                    <th class="py-2 w-10">반</th>
                    <th class="py-2 w-14">이름</th>
                    <th class="py-2 w-9">성별</th>
                    <th class="py-2 text-left pl-2">지원학교</th>
                    <th class="py-2 w-20">진행상황</th>
                </tr>
            </thead>
            <tbody class="divide-y divide-gray-100">{rows_html}</tbody>
        </table>
    </div>"""


def generate_html(sections: list, title: str, filepath: str, year: str) -> str:
    """
    sections: [ (section_title, [student, ...]), ... ]
    """
    os.makedirs(os.path.dirname(filepath), exist_ok=True)

    content_html = ""
    total = 0
    pass_cnt = 0
    for sec_title, students in sections:
        content_html += make_section(sec_title, students)
        content_html += '<div class="w-4 shrink-0"></div>'
        total += len(students)
        pass_cnt += sum(1 for s in students if s.get("kind") in ("final", "assigned"))

    pass_badge = f'<span class="text-green-600 font-bold ml-3">🎉 {pass_cnt}명 합격</span>' if pass_cnt else ""

    html = f"""<!DOCTYPE html>
<html lang="ko">
<head>
    <meta charset="UTF-8">
    <title>{title}</title>
    <script src="https://cdn.tailwindcss.com"></script>
    <link rel="stylesheet"
          href="https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.min.css"/>
    <style>
        body {{ font-family: "Pretendard Variable", Pretendard, -apple-system, sans-serif;
               -webkit-print-color-adjust: exact; }}
        @media print {{
            @page {{ size: landscape; margin: 8mm; }}
            .no-print {{ display: none !important; }}
            body {{ background: white; padding: 0; }}
            .shadow-sm {{ box-shadow: none; }}
        }}
    </style>
</head>
<body class="p-8 bg-slate-50 min-h-screen">
    <div class="max-w-[297mm] mx-auto">
        <header class="flex justify-between items-end mb-6 border-b border-slate-300 pb-4">
            <div>
                <h1 class="text-2xl font-extrabold text-slate-800">{title}</h1>
                <div class="flex gap-3 mt-1.5 text-xs font-medium text-slate-500">
                    <span>총 <b class="text-slate-700">{total}</b>명{pass_badge}</span>
                </div>
                <div class="flex gap-3 mt-1 text-[11px] text-slate-400">
                    <span class="flex items-center gap-1"><span class="w-2 h-2 rounded-full bg-blue-400"></span>1차합격</span>
                    <span class="flex items-center gap-1"><span class="w-2 h-2 rounded-full bg-purple-400"></span>2차합격</span>
                    <span class="flex items-center gap-1"><span class="w-2 h-2 rounded-full bg-green-500"></span>최종합격</span>
                    <span class="flex items-center gap-1"><span class="w-2 h-2 rounded-full bg-red-300"></span>불합격</span>
                    <span class="flex items-center gap-1"><span class="w-2 h-2 rounded-full bg-amber-400"></span>확인필요</span>
                </div>
            </div>
            <div class="text-right">
                <p class="text-xs text-slate-400 mb-2 font-mono">업데이트: {datetime.now().strftime('%Y-%m-%d %H:%M')}</p>
                <button onclick="window.print()"
                        class="no-print bg-slate-800 text-white px-4 py-2 rounded-lg text-sm font-bold shadow">
                    🖨 인쇄하기
                </button>
            </div>
        </header>

        <div class="flex flex-row items-start gap-0">
            {content_html}
        </div>

        <footer class="mt-6 text-center border-t border-slate-200 pt-3">
            <p class="text-[10px] text-slate-400">
                {year}학년도 목일중학교 진학현황 컬러리포트 &nbsp;|&nbsp;
                <a href="전기고_컬러리포트.html" class="underline">전기고</a> |
                <a href="후기고_컬러리포트.html" class="underline">후기고</a> |
                <a href="전체_현황.html" class="underline">전체</a>
            </p>
        </footer>
    </div>
</body>
</html>"""

    with open(filepath, "w", encoding="utf-8") as f:
        f.write(html)

    abs_path = os.path.abspath(filepath)
    print(f"  ✅ {os.path.basename(filepath)}  ({total}명)")
    return abs_path


# ==========================================
# 실행
# ==========================================
def main():
    year = sys.argv[1] if len(sys.argv) > 1 else "2026"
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
