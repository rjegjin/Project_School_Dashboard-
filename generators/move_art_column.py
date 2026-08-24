#!/usr/bin/env python3
"""반별 시트 희망 블록에서 예술계고(J)를 마이스터/학과 오른쪽(L)으로 옮긴다.

예술계고는 후기고인데 전기고인 마이스터고보다 왼쪽에 있어 읽는 순서가 어색했다.
  before: J 예술계고 | K 마이스터고·특성화고 | L 특성,마이스터 학과
  after : J 마이스터고·특성화고 | K 특성,마이스터 학과 | L 예술계고

값만 회전시킨다(서식·병합은 건드리지 않음). 이미 옮겨졌으면 아무것도 하지 않는다.

  python move_art_column.py 2026 --dry-run
  python move_art_column.py 2026 --apply
"""
import argparse
import csv
import os
import sys
from datetime import datetime

import gspread
from google.oauth2.service_account import Credentials

KEY_FILE = "/home/rjegj/projects/.secrets/service_key.json"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
SPREADSHEET_IDS = {
    "2025": "1I_Cy5TZEnG0GmoThLPJJR7ZrXxUgXzsDDzu2zOtmjQI",
    "2026": "14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0",
}
RANGE = "J2:L100"          # 2행 = 헤더, 3행부터 학생. 1행은 병합 제목이라 건드리지 않는다
ART_HEADER = "예술계고"
BACKUP_DIR = os.path.join(os.path.dirname(__file__), "..", "backups")


def rotate(row: list) -> list:
    """[예술계고, 마이스터, 학과] → [마이스터, 학과, 예술계고]"""
    r = (row + ["", "", ""])[:3]
    return [r[1], r[2], r[0]]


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
    resp = ss.values_batch_get(ranges=[f"'{t}'!{RANGE}" for t in titles])

    os.makedirs(BACKUP_DIR, exist_ok=True)
    bpath = os.path.join(BACKUP_DIR, f"hope_JKL_{datetime.now():%Y%m%d_%H%M%S}.csv")
    data, skipped, moved = [], [], 0
    with open(bpath, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(("시트", "행", "J", "K", "L"))
        for t, vr in zip(titles, resp["valueRanges"]):
            rows = vr.get("values", [])
            for i, r in enumerate(rows, start=2):
                w.writerow([t, i] + (r + ["", "", ""])[:3])
            head = (rows[0] + ["", "", ""])[:3] if rows else []
            if head and ART_HEADER not in head[0]:
                skipped.append(t)   # 이미 옮겼거나 구조가 다르다 — 두 번 회전시키지 않는다
                continue
            new = [rotate(r) for r in rows]
            moved += sum(1 for r in new if any(r))
            data.append({"range": f"'{t}'!{RANGE}", "values": new})
    print(f"💾 백업: {bpath}")

    if skipped:
        print(f"⏭ 건너뜀(J2가 '{ART_HEADER}'가 아님): {', '.join(skipped)}")
    if not data:
        print("변경할 시트가 없습니다.")
        return
    print(f"[이동] {len(data)}개 시트, 값 있는 행 {moved}개")
    print(f"  J:{ART_HEADER} → L,  K·L(마이스터·학과) → J·K")

    if not args.apply:
        print("\n[dry-run] 시트에 쓰지 않았습니다. 반영하려면 --apply")
        return
    ss.values_batch_update({"valueInputOption": "USER_ENTERED", "data": data})
    print(f"✅ {len(data)}개 시트 반영")


if __name__ == "__main__":
    main()
