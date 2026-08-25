#!/usr/bin/env python3
"""반별 시트 시기 슬롯 헤더에 어떤 유형이 들어가는지 힌트를 붙인다.

"전기_접수학교"만 보면 어떤 학교를 적어야 하는지 알기 어렵다. 헤더 셀
둘째 줄에 해당 유형을 적어 둔다. 헤더 검증은 컬럼명 포함 여부만 보므로
힌트를 붙여도 통과한다.

  python add_slot_hint.py 2026 [--apply]
"""
import argparse
import sys

import gspread
from google.oauth2.service_account import Credentials

import class_sheet_schema as schema

KEY_FILE = "/home/rjegj/projects/.secrets/service_key.json"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
SPREADSHEET_IDS = {"2026": "14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0"}

# 컬럼명 → 헤더 둘째 줄에 붙일 힌트
HINTS = {"전기_접수학교": "(과학고, 마이스터고)"}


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
    titles = sorted(w.title for w in ss.worksheets() if w.title.isdigit() and len(w.title) == 3)

    cols = {name: schema.COLS[name] for name in HINTS}
    a1 = lambda i: (chr(65 + i) if i < 26 else "A" + chr(65 + i - 26)) + "1"
    resp = ss.values_batch_get(ranges=[f"'{t}'!{a1(c)}" for t in titles for c in cols.values()])

    data, skipped = [], []
    pairs = [(t, n, c) for t in titles for n, c in cols.items()]
    for (t, name, col), vr in zip(pairs, resp["valueRanges"]):
        cur = (vr.get("values") or [[""]])[0][0] if vr.get("values") else ""
        want = f"{name}\n{HINTS[name]}"
        if cur.strip() == want:
            skipped.append(f"{t}!{a1(col)}")
            continue
        if name not in cur:
            print(f"⚠ [{t}] {a1(col)}가 {name!r}가 아니다 — 건너뜀: {cur!r}")
            continue
        data.append({"range": f"'{t}'!{a1(col)}", "values": [[want]]})

    if skipped:
        print(f"⏭ 이미 적용됨: {len(skipped)}칸")
    if not data:
        print("변경할 셀이 없습니다.")
        return
    print(f"[힌트 추가] {len(data)}칸")
    for name, hint in HINTS.items():
        print(f"  {name} 둘째 줄 ← {hint}")
    if not args.apply:
        print("\n[dry-run] 시트에 쓰지 않았습니다. 반영하려면 --apply")
        return

    # 줄바꿈이 보이려면 자동 줄바꿈이 켜져 있어야 한다.
    ss.values_batch_update({"valueInputOption": "USER_ENTERED", "data": data})
    sheets = {w.title: w.id for w in ss.worksheets()}
    ss.batch_update({"requests": [{
        "repeatCell": {
            "range": {"sheetId": sheets[t], "startRowIndex": 0, "endRowIndex": 2,
                      "startColumnIndex": c, "endColumnIndex": c + 1},
            "cell": {"userEnteredFormat": {"wrapStrategy": "WRAP",
                                           "verticalAlignment": "MIDDLE"}},
            "fields": "userEnteredFormat.wrapStrategy,userEnteredFormat.verticalAlignment",
        }} for t in titles for c in cols.values()]})
    print(f"✅ {len(data)}칸 반영 (자동 줄바꿈 적용)")


if __name__ == "__main__":
    main()
