#!/usr/bin/env python3
"""구조가 어긋난 반별 시트를 표준 배치로 되돌린다.

특이사항 5열 + 비고 1열이 통째로 사라진 시트가 생겼다(2026-08-25, 301).
빈 열을 다시 끼워 넣어 다른 13개 시트와 같은 배치로 맞춘다. 값은 오른쪽으로
밀릴 뿐 지워지지 않는다. 이미 정상인 시트는 건드리지 않는다.

  python repair_301_columns.py 2026 [--apply]
"""
import argparse
import sys

import gspread
from google.oauth2.service_account import Credentials

import class_sheet_schema as schema

KEY_FILE = "/home/rjegj/projects/.secrets/service_key.json"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
SPREADSHEET_IDS = {"2026": "14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0"}

BLOCK = ["쌍둥이", "학폭", "교직원\n자녀", "장애(본인,형제자매)", "다자녀(3인이상(", "비고"]
AT = 7  # H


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
    resp = ss.values_batch_get(ranges=[f"'{t}'!A1:AD2" for t in titles])

    broken = []
    for t, vr in zip(titles, resp["valueRanges"]):
        rows = vr.get("values", [])
        head2 = (rows[1] + [""] * 34)[:34] if len(rows) > 1 else [""] * 34
        head1 = (rows[0] + [""] * 34)[:34] if rows else [""] * 34
        # 정상이면 col7에 쌍둥이가 있다. 대신 희망 블록이 와 있으면 6열이 빠진 것
        if "쌍둥이" in head2[AT]:
            continue
        if "영재고" in (head1[AT] + head2[AT]):
            broken.append(t)
        else:
            print(f"⚠ [{t}] 예상 밖의 배치 — 자동 복구하지 않는다: {head2[AT]!r}")

    if not broken:
        print("복구할 시트가 없습니다.")
        return
    print(f"[복구] {', '.join(broken)} — H 위치에 빈 열 {len(BLOCK)}개 삽입 ({', '.join(b.replace(chr(10), '') for b in BLOCK)})")
    if not args.apply:
        print("\n[dry-run] 시트에 쓰지 않았습니다. 반영하려면 --apply")
        return

    ss.batch_update({"requests": [{
        "insertDimension": {
            "range": {"sheetId": sheets[t].id, "dimension": "COLUMNS",
                      "startIndex": AT, "endIndex": AT + len(BLOCK)},
            "inheritFromBefore": True,
        }} for t in broken]})
    ss.values_batch_update({"valueInputOption": "USER_ENTERED", "data":
        [{"range": f"'{t}'!H2", "values": [BLOCK]} for t in broken] +
        [{"range": f"'{t}'!H1", "values": [["특이사항"]]} for t in broken]})
    reqs = []
    for t in broken:
        sid = sheets[t].id
        reqs.append({"mergeCells": {"range": {
            "sheetId": sid, "startRowIndex": 0, "endRowIndex": 1,
            "startColumnIndex": AT, "endColumnIndex": AT + 5}, "mergeType": "MERGE_ALL"}})
    ss.batch_update({"requests": reqs})

    resp = ss.values_batch_get(ranges=[f"'{t}'!A1:AD2" for t in broken])
    bad = {t: schema.verify(vr.get("values", [])) for t, vr in zip(broken, resp["valueRanges"])
           if schema.verify(vr.get("values", []))}
    if bad:
        for t, msgs in bad.items():
            print(f"❌ [{t}] " + "; ".join(msgs[:4]))
        sys.exit(1)
    print(f"✅ {len(broken)}개 시트 복구 — 헤더 검증 통과")


if __name__ == "__main__":
    main()
