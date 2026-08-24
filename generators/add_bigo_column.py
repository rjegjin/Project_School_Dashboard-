#!/usr/bin/env python3
"""특이사항 블록 오른쪽(M)에 비고 열을 만들고 AB(특이사항세부) 내용을 옮긴다.

  before  H~L 특이사항 | M~U 희망 | V~AA 슬롯 | AB 특이사항세부
  after   H~L 특이사항 | M 비고 | N~V 희망 | W~AB 슬롯

특이사항 자유서술은 특이사항 옆에 있어야 읽힌다. 시트 맨 끝(AB)에 두면
스크롤 밖이라 아무도 안 본다.

  python add_bigo_column.py 2026 [--apply]
"""
import argparse
import sys

import gspread
from google.oauth2.service_account import Credentials

KEY_FILE = "/home/rjegj/projects/.secrets/service_key.json"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
SPREADSHEET_IDS = {"2026": "14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0"}

OLD_DETAIL_COL = 27   # AB (이동 전)
NEW_BIGO_COL = 12     # M (삽입 위치)
HEADER = "비고"
HOPE_MERGE = (13, 22)  # 삽입 후 희망 블록 N~V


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

    resp = ss.values_batch_get(ranges=[f"'{t}'!A1:AC100" for t in titles])
    todo, moved = {}, 0
    for t, vr in zip(titles, resp["valueRanges"]):
        rows = vr.get("values", [])
        head2 = (rows[1] + [""] * 32)[:32] if len(rows) > 1 else [""] * 32
        if HEADER in head2[NEW_BIGO_COL]:
            continue                      # 이미 만들어져 있다
        col = [((r + [""] * 32)[OLD_DETAIL_COL]).strip() for r in rows[2:]]
        todo[t] = col
        moved += sum(1 for v in col if v)

    if not todo:
        print("변경할 시트가 없습니다 (이미 비고 열이 있음).")
        return
    print(f"[비고 열 추가] {len(todo)}개 시트 M열 삽입, AB 자유서술 {moved}건 이동")
    if not args.apply:
        print("\n[dry-run] 시트에 쓰지 않았습니다. 반영하려면 --apply")
        return

    # 1) M 삽입 — 앞(특이사항) 서식을 물려받아 희망 블록 병합에 빨려들지 않게 한다
    ss.batch_update({"requests": [{
        "insertDimension": {
            "range": {"sheetId": sheets[t].id, "dimension": "COLUMNS",
                      "startIndex": NEW_BIGO_COL, "endIndex": NEW_BIGO_COL + 1},
            "inheritFromBefore": True,
        }} for t in todo]})

    # 2) 값 이동 (AB → AC로 밀렸다) + 헤더
    data = []
    for t, col in todo.items():
        data.append({"range": f"'{t}'!M2", "values": [[HEADER]]})
        if col:
            data.append({"range": f"'{t}'!M3", "values": [[v] for v in col]})
    ss.values_batch_update({"valueInputOption": "USER_ENTERED", "data": data})

    # 3) 비워진 옛 열(AC) 삭제 + 희망 블록 병합 복구
    reqs = []
    for t in todo:
        sid = sheets[t].id
        reqs.append({"deleteDimension": {"range": {
            "sheetId": sid, "dimension": "COLUMNS",
            "startIndex": OLD_DETAIL_COL + 1, "endIndex": OLD_DETAIL_COL + 2}}})
        reqs.append({"unmergeCells": {"range": {
            "sheetId": sid, "startRowIndex": 0, "endRowIndex": 1,
            "startColumnIndex": NEW_BIGO_COL, "endColumnIndex": HOPE_MERGE[1]}}})
        reqs.append({"mergeCells": {"range": {
            "sheetId": sid, "startRowIndex": 0, "endRowIndex": 1,
            "startColumnIndex": HOPE_MERGE[0], "endColumnIndex": HOPE_MERGE[1]},
            "mergeType": "MERGE_ALL"}})
    ss.batch_update({"requests": reqs})
    ss.values_batch_update({"valueInputOption": "USER_ENTERED", "data": [
        {"range": f"'{t}'!N1", "values": [["지원 희망교(구체적 희망고가 있으면 교명, 아니면 O)"]]}
        for t in todo]})
    print(f"✅ {len(todo)}개 시트 완료")


if __name__ == "__main__":
    main()
