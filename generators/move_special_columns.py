#!/usr/bin/env python3
"""반별 시트 특이사항 블록(Q~U)을 보훈(G) 오른쪽으로 옮긴다.

  before  E~G 전형 | H~P 희망 | Q~U 특이사항 | V~AA 슬롯
  after   E~G 전형 | H~L 특이사항 | M~U 희망 | V~AA 슬롯

moveDimension으로 열 자체를 옮긴다 — 값만이 아니라 서식·열너비·병합·
데이터 확인 규칙이 함께 따라간다. 이미 옮겨졌으면 아무것도 하지 않는다.

  python move_special_columns.py 2026 --dry-run
  python move_special_columns.py 2026 --apply
"""
import argparse
import sys

import gspread
from google.oauth2.service_account import Credentials

import class_sheet_schema as schema

KEY_FILE = "/home/rjegj/projects/.secrets/service_key.json"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
SPREADSHEET_IDS = {
    "2025": "1I_Cy5TZEnG0GmoThLPJJR7ZrXxUgXzsDDzu2zOtmjQI",
    "2026": "14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0",
}
SRC_START, SRC_END, DEST = 16, 21, 7   # Q~U → H


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("year", nargs="?", default="2026")
    ap.add_argument("--apply", action="store_true")
    args = ap.parse_args()

    ss_id = SPREADSHEET_IDS.get(args.year)
    if not ss_id:
        sys.exit(f"❌ 지원하지 않는 연도: {args.year}")
    gc = gspread.authorize(Credentials.from_service_account_file(KEY_FILE, scopes=SCOPES))
    ss = gc.open_by_key(ss_id)

    sheets = {w.title: w for w in ss.worksheets() if w.title.isdigit() and len(w.title) == 3}
    titles = sorted(sheets)
    resp = ss.values_batch_get(ranges=[f"'{t}'!A1:AA2" for t in titles])

    todo, done = [], []
    for t, vr in zip(titles, resp["valueRanges"]):
        rows = vr.get("values", [])
        if not schema.verify(rows):
            done.append(t)            # 이미 새 배치 — 두 번 옮기지 않는다
        else:
            todo.append(t)

    if done:
        print(f"⏭ 이미 이동됨: {', '.join(done)}")
    if not todo:
        print("변경할 시트가 없습니다.")
        return
    print(f"[이동] {len(todo)}개 시트: Q~U(특이사항 5열) → H 위치, 희망 블록은 M~U로 밀림")
    print(f"  {', '.join(todo)}")

    if not args.apply:
        print("\n[dry-run] 시트에 쓰지 않았습니다. 반영하려면 --apply")
        return

    ss.batch_update({"requests": [{
        "moveDimension": {
            "source": {"sheetId": sheets[t].id, "dimension": "COLUMNS",
                       "startIndex": SRC_START, "endIndex": SRC_END},
            "destinationIndex": DEST,
        }
    } for t in todo]})

    # 이동 후 헤더 재검증 — 어긋나면 즉시 알린다
    resp = ss.values_batch_get(ranges=[f"'{t}'!A1:AA2" for t in todo])
    bad = {t: schema.verify(vr.get("values", []))
           for t, vr in zip(todo, resp["valueRanges"]) if schema.verify(vr.get("values", []))}
    if bad:
        print("❌ 이동 후 헤더 불일치:")
        for t, msgs in bad.items():
            print(f"  [{t}] " + "; ".join(msgs))
        sys.exit(1)
    print(f"✅ {len(todo)}개 시트 이동 완료 — 헤더 검증 통과")


if __name__ == "__main__":
    main()
