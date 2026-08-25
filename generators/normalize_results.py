#!/usr/bin/env python3
"""반별 시트 시기 슬롯 결과 칸을 표준 6종으로 정리하고 드롭다운을 건다.

결과 칸은 손으로 적는 자유입력이라 "3차합", "합격", "x(인천)"처럼 제각각 들어왔다.
표준 코드로 통일한 뒤 데이터 확인(드롭다운)을 걸어 앞으로는 6종만 들어가게 한다.

  python normalize_results.py 2026 --dry-run   # 변경 후보만 출력 (기본)
  python normalize_results.py 2026 --apply     # 시트에 반영
  python normalize_results.py 2026 --apply --no-dropdown
"""
import argparse
import csv
import os
import re
import sys
from datetime import datetime

import gspread
from google.oauth2.service_account import Credentials

from school_types import normalize_school

KEY_FILE = "/home/rjegj/projects/.secrets/service_key.json"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
SPREADSHEET_IDS = {
    "2025": "1I_Cy5TZEnG0GmoThLPJJR7ZrXxUgXzsDDzu2zOtmjQI",
    "2026": "14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0",
}

from class_sheet_schema import COLS, SLOT_COLS as SLOTS

HEADER_ROWS = 2
NAME_COL = COLS["성명"]

RESULT_CODES = ["불합격", "1차 합격", "2차 합격", "최종 합격", "최종 불합격", "포기"]
BACKUP_DIR = os.path.join(os.path.dirname(__file__), "..", "backups")


def school_key(name: str) -> str:
    """표기 흔들림 흡수 — 공용 normalize_school 하나만 쓴다.

    자체 규칙을 따로 두니 '한과영'과 '한국과학영재학교'가 다른 학교가 됐다.
    판단 불가(복수 기재·플레이스홀더)는 ""를 돌려주고, 빈 키는 매칭에서 제외한다.
    """
    return normalize_school(name)


def normalize(raw: str) -> str:
    """자유입력 → 표준 6종. 못 읽으면 빈 문자열(=사람이 봐야 함)을 돌려준다."""
    v = re.sub(r"\s+", "", raw or "")
    if not v:
        return ""
    if re.search(r"포기|취소|철회", v):
        return "포기"
    m = re.search(r"(최종|[1-4])차?", v)
    stage = m.group(1) if m else ""
    # 3차·4차 합격은 마지막 관문이므로 최종 합격이다 (2026-08 확정)
    final = stage in ("최종", "3", "4", "")
    if re.search(r"불합격?|불$|탈락|미달|^[xX]", v):
        return "최종 불합격" if stage == "최종" else "불합격"
    if re.search(r"합격?", v):
        return "최종 합격" if final else f"{stage}차 합격"
    if stage:
        return "최종 합격" if final else f"{stage}차 합격"  # "1차"처럼 단계만 = 그 단계 통과
    return ""


def a1(col0: int, row1: int) -> str:
    col, name = col0 + 1, ""
    while col:
        col, rem = divmod(col - 1, 26)
        name = chr(65 + rem) + name
    return f"{name}{row1}"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("year", nargs="?", default="2026")
    ap.add_argument("--apply", action="store_true", help="시트에 실제로 쓴다")
    ap.add_argument("--no-dropdown", action="store_true", help="값 정리만, 데이터 확인은 건드리지 않음")
    args = ap.parse_args()

    ss_id = SPREADSHEET_IDS.get(args.year)
    if not ss_id:
        sys.exit(f"❌ 지원하지 않는 연도: {args.year}")
    gc = gspread.authorize(Credentials.from_service_account_file(KEY_FILE, scopes=SCOPES))
    ss = gc.open_by_key(ss_id)

    sheets = {w.title: w for w in ss.worksheets() if w.title.isdigit() and len(w.title) == 3}
    titles = sorted(sheets)
    resp = ss.values_batch_get(ranges=[f"'{t}'!A1:AC100" for t in titles])

    # 1) 원본 백업
    os.makedirs(BACKUP_DIR, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    bpath = os.path.join(BACKUP_DIR, f"slot_results_{stamp}.csv")
    entries = []  # (title, row1, name, slot, school, raw)
    for t, vr in zip(titles, resp["valueRanges"]):
        for i, r in enumerate(vr.get("values", [])[HEADER_ROWS:], start=HEADER_ROWS + 1):
            r = r + [""] * (max(COLS.values()) + 1 - len(r))
            for slot, (sc, rc) in SLOTS.items():
                if r[sc].strip() or r[rc].strip():
                    entries.append((t, i, r[NAME_COL].strip(), slot, r[sc].strip(), r[rc].strip()))
    with open(bpath, "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows([("시트", "행", "이름", "슬롯", "접수학교", "결과")] + entries)
    print(f"💾 백업: {bpath} ({len(entries)}건)")

    # 2) 학교별 최종 합격자 존재 여부 (같은 학교 전형이 끝났다는 신호)
    done = {k for e in entries if e[4] and normalize(e[5]) == "최종 합격"
            for k in [school_key(e[4])] if k}
    print(f"🏁 최종 합격자가 나온 학교: {sorted(done) or '없음'}")

    # 3) 변경 후보
    # 같은 행에서 어느 슬롯이 어느 학교를 맡고 있는지 (중복 입력 판별용)
    row_schools = {}
    for t, row, _n, slot, school, _r in entries:
        if school:
            row_schools.setdefault((t, row), {})[slot] = school_key(school)

    updates, manual = [], []
    for t, row, name, slot, school, raw in entries:
        rc = SLOTS[slot][1]
        new = normalize(raw)
        why = "표기 통일"
        # 접수학교가 빈 칸에 "서울과학고 최종합격"처럼 다른 슬롯 결과가 복사돼 들어온 경우
        if raw and not school:
            others = {s: k for s, k in row_schools.get((t, row), {}).items() if s != slot}
            if any(k and k in re.sub(r"\s+", "", raw) for k in others.values()):
                updates.append((f"'{t}'!{a1(rc, row)}", raw, "", f"{name}/{slot}: 다른 슬롯 결과 중복 입력"))
                continue
        if new in ("1차 합격", "2차 합격") and school_key(school) in done:
            new, why = "불합격", "같은 학교 최종 합격자 발표됨"
        if not new and raw:
            manual.append((t, row, name, slot, raw))
            continue
        if new != raw:
            updates.append((f"'{t}'!{a1(rc, row)}", raw, new, f"{name}/{slot}: {why}"))

    print(f"\n[결과 칸 정리] {len(updates)}건")
    for cell, old, new, why in updates:
        print(f"  - {cell}: {old!r} → {new!r}  ({why})")
    if manual:
        print(f"\n⚠ 자동 판정 불가 {len(manual)}건 — 사람이 직접 고쳐야 한다 (자동으로 지우지 않음)")
        for t, row, name, slot, raw in manual:
            print(f"  - '{t}'!{a1(SLOTS[slot][1], row)} {name or '(이름없음)'}/{slot}: {raw!r}")

    if not args.apply:
        print("\n[dry-run] 시트에 쓰지 않았습니다. 반영하려면 --apply")
        return

    # 빈 값은 values_batch_update로 안 지워진다 — 지우는 건 values_clear로 따로 처리한다.
    writes = [(c, n) for c, _o, n, _w in updates if n]
    clears = [c for c, _o, n, _w in updates if not n]
    if writes:
        ss.values_batch_update({
            "valueInputOption": "USER_ENTERED",
            "data": [{"range": c, "values": [[n]]} for c, n in writes],
        })
    for cell in clears:
        ss.values_clear(cell)
    if updates:
        print(f"✅ {len(writes)}건 수정, {len(clears)}건 삭제")

    if not args.no_dropdown:
        reqs = [{
            "setDataValidation": {
                "range": {"sheetId": sheets[t].id, "startRowIndex": HEADER_ROWS,
                          "endRowIndex": 100, "startColumnIndex": rc, "endColumnIndex": rc + 1},
                "rule": {
                    "condition": {"type": "ONE_OF_LIST",
                                  "values": [{"userEnteredValue": v} for v in RESULT_CODES]},
                    "strict": True, "showCustomUi": True,
                    "inputMessage": "결과는 목록에서 고른다. 그 밖의 사정은 비고에 적는다.",
                },
            }
        } for t in titles for _sc, rc in SLOTS.values()]
        ss.batch_update({"requests": reqs})
        print(f"✅ 드롭다운 설정: {len(titles)}개 시트 × 3개 슬롯 ({', '.join(RESULT_CODES)})")


if __name__ == "__main__":
    main()
