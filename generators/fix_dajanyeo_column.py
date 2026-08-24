#!/usr/bin/env python3
"""다자녀 열에 섞여 들어간 특이사항 자유서술을 AB(특이사항세부)로 분리한다.

sync_form_to_class_sheets의 COL_SPECIAL_NOTE(20)이 add_dajanyeo_column이 넣은
다자녀 열(20)과 겹쳐서, 폼의 '특이사항 세부 내용'이 다자녀 칸에 덮어써졌다.
그래서 "엄마가 신서고 영어쌤이다" 같은 문장이 다자녀 표시로 집계되고 있었다.

  자유서술 → AB로 이동(원문 보존)
  다자녀가 분명한 문장(다자녀/3남매/세자녀/셋째…)이면 다자녀 열에 O를 남긴다
  판단이 애매하면 다자녀 열을 비우고 목록에 찍는다 — 사람이 AB를 보고 정한다

  python fix_dajanyeo_column.py 2026 [--apply]
"""
import argparse
import csv
import os
import re
import sys
from datetime import datetime

import gspread
from google.oauth2.service_account import Credentials

import class_sheet_schema as schema

KEY_FILE = "/home/rjegj/projects/.secrets/service_key.json"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
SPREADSHEET_IDS = {"2026": "14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0"}
MARKS = {"O", "o", "○", "ㅇ", "X", "x", "없음", ""}
DAJANYEO_RE = re.compile(r"다자녀|세자녀|3자녀|3남매|3형제|셋째|삼남매|자녀\s*[34]|[34]\s*(인|명)")
SIBLING_RE = re.compile(r"형|누나|오빠|언니|남동생|여동생|동생")
HEADER_ROW = 2
BACKUP_DIR = os.path.join(os.path.dirname(__file__), "..", "backups")


def classify(text: str) -> str:
    """자유서술 → 다자녀 열에 남길 값"""
    if DAJANYEO_RE.search(text):
        return "O"
    # 형제자매를 둘 이상 적었으면 본인 포함 3남매다 ("형, 여동생 하나씩")
    return "O" if len(SIBLING_RE.findall(text)) >= 2 else ""


def a1(col0: int, row1: int) -> str:
    col, name = col0 + 1, ""
    while col:
        col, rem = divmod(col - 1, 26)
        name = chr(65 + rem) + name
    return f"{name}{row1}"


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
    c_dj, c_detail, c_name = schema.COLS["다자녀(3인+)"], schema.COLS["특이사항세부"], schema.COLS["성명"]

    titles = sorted(w.title for w in ss.worksheets() if w.title.isdigit() and len(w.title) == 3)
    resp = ss.values_batch_get(ranges=[f"'{t}'!A1:AC100" for t in titles])

    os.makedirs(BACKUP_DIR, exist_ok=True)
    bpath = os.path.join(BACKUP_DIR, f"dajanyeo_{datetime.now():%Y%m%d_%H%M%S}.csv")
    writes, ambiguous, backup = [], [], []
    header_writes = []
    for t, vr in zip(titles, resp["valueRanges"]):
        rows = vr.get("values", [])
        head2 = (rows[1] + [""] * 30)[:30] if len(rows) > 1 else [""] * 30
        if "특이사항" not in head2[c_detail]:
            header_writes.append({"range": f"'{t}'!{a1(c_detail, HEADER_ROW)}",
                                  "values": [["특이사항\n세부내용"]]})
        for i, r in enumerate(rows[HEADER_ROW:], start=HEADER_ROW + 1):
            r = r + [""] * (30 - len(r))
            val, name = r[c_dj].strip(), r[c_name].strip()
            backup.append((t, i, name, val, r[c_detail].strip()))
            if val in MARKS:
                continue
            keep = classify(val)
            writes.append({"range": f"'{t}'!{a1(c_detail, i)}", "values": [[val]]})
            writes.append({"range": f"'{t}'!{a1(c_dj, i)}", "values": [[keep]]})
            (ambiguous if not keep else [])
            if not keep:
                ambiguous.append((t, i, name, val))
    with open(bpath, "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows([("시트", "행", "이름", "다자녀열", "AB열")] + backup)
    print(f"💾 백업: {bpath}")

    print(f"[헤더 추가] {len(header_writes)}개 시트 AB2 = '특이사항 세부내용'")
    print(f"[분리] 자유서술 {len(writes)//2}건 → AB로 이동")
    for t, i, name, val in ambiguous:
        print(f"  ⚠ '{t}'!{a1(c_dj, i)} {name}: 다자녀 판단 불가 → 비움 (원문 AB에 보존) {val[:30]!r}")

    if not args.apply:
        print("\n[dry-run] 시트에 쓰지 않았습니다. 반영하려면 --apply")
        return
    data = header_writes + [w for w in writes if w["values"][0][0] != ""]
    clears = [w["range"] for w in writes if w["values"][0][0] == ""]
    if data:
        ss.values_batch_update({"valueInputOption": "USER_ENTERED", "data": data})
    for rng in clears:
        ss.values_clear(rng)
    print(f"✅ {len(data)}건 기록, {len(clears)}건 비움")


if __name__ == "__main__":
    main()
