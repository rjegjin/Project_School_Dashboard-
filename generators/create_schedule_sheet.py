#!/usr/bin/env python3
"""`일정` 시트를 만들고 2027학년도 고입 일정을 심는다.

  python create_schedule_sheet.py 2026 [--apply] [--reseed]

기본은 dry-run. --apply로 반영, --reseed는 이미 있는 데이터를 갈아엎는다.
서식(동결·조건부서식·드롭다운)은 --apply 때마다 다시 입힌다 — 멱등이다.
"""
from __future__ import annotations

import argparse
import sys

import gspread
from google.oauth2.service_account import Credentials

from schedule_schema import (
    CONFIDENCE, HEADERS, PERIOD_COLOR, PERIODS, SHEET_TITLE, STAGES, seed_rows,
)

KEY_FILE = "/home/rjegj/projects/.secrets/service_key.json"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
SPREADSHEET_IDS = {"2026": "14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0"}

NCOL = len(HEADERS)
WIDTHS = [0, 96, 56, 168, 84, 104, 104, 72, 72, 120, 80, 64, 72, 64, 180, 220]
# UID(A)는 사람이 볼 값이 아니라 캘린더 갱신 키다 — 숨긴다.

STATUS_F = '=IF($G{r}="","",IF($G{r}<TODAY(),"완료",IF($F{r}<=TODAY(),"진행","예정")))'
DDAY_F = '=IF($F{r}="","",IF($F{r}>TODAY(),"D-"&($F{r}-TODAY()),IF($G{r}>=TODAY(),"진행중","")))'


def rgb(r, g, b):
    return {"red": r, "green": g, "blue": b}


def _rule(sheet_id, rng, condition, fmt, first_row=1):
    return {"addConditionalFormatRule": {"index": 0, "rule": {
        "ranges": [dict(sheetId=sheet_id, startRowIndex=first_row, **rng)],
        "booleanRule": {"condition": condition, "format": fmt},
    }}}


def format_requests(sheet_id: int, nrows: int) -> list[dict]:
    full = {"startColumnIndex": 0, "endColumnIndex": NCOL}
    reqs: list[dict] = [
        {"updateSheetProperties": {
            "properties": {"sheetId": sheet_id, "gridProperties": {"frozenRowCount": 1}},
            "fields": "gridProperties.frozenRowCount"}},
        {"repeatCell": {
            "range": dict(sheetId=sheet_id, startRowIndex=0, endRowIndex=1, **full),
            "cell": {"userEnteredFormat": {
                "backgroundColor": rgb(0.20, 0.25, 0.33),
                "textFormat": {"bold": True, "foregroundColor": rgb(1, 1, 1)},
                "horizontalAlignment": "CENTER"}},
            "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment)"}},
        {"repeatCell": {  # 날짜는 표시 서식이 아니라 진짜 날짜값이어야 파서가 읽는다
            "range": dict(sheetId=sheet_id, startRowIndex=1, startColumnIndex=5, endColumnIndex=7),
            "cell": {"userEnteredFormat": {
                "numberFormat": {"type": "DATE", "pattern": "yyyy-mm-dd(ddd)"},
                "horizontalAlignment": "CENTER"}},
            "fields": "userEnteredFormat(numberFormat,horizontalAlignment)"}},
        {"updateDimensionProperties": {
            "range": dict(sheetId=sheet_id, dimension="COLUMNS", startIndex=0, endIndex=1),
            "properties": {"hiddenByUser": True}, "fields": "hiddenByUser"}},
    ]
    for i, w in enumerate(WIDTHS):
        if w:
            reqs.append({"updateDimensionProperties": {
                "range": dict(sheetId=sheet_id, dimension="COLUMNS", startIndex=i, endIndex=i + 1),
                "properties": {"pixelSize": w}, "fields": "pixelSize"}})

    reqs.append({"clearBasicFilter": {"sheetId": sheet_id}})
    reqs.append({"setBasicFilter": {"filter": {
        "range": dict(sheetId=sheet_id, startRowIndex=0, endRowIndex=nrows + 1, **full)}}})

    # 시기별 색 (C열) — 2안의 핵심. 행 순서가 바뀌어도 따라간다.
    for period, (r, g, b) in PERIOD_COLOR.items():
        reqs.append(_rule(sheet_id, {"startColumnIndex": 2, "endColumnIndex": 3},
                          {"type": "TEXT_EQ", "values": [{"userEnteredValue": period}]},
                          {"backgroundColor": rgb(r, g, b), "textFormat": {"bold": True}}))
    # 임박(D-7) → 노랑, 진행중 → 초록, 지난 일정 → 회색 글씨
    reqs.append(_rule(sheet_id, full,
                      {"type": "CUSTOM_FORMULA", "values": [
                          {"userEnteredValue": "=AND($F2<>\"\",$F2>TODAY(),$F2<=TODAY()+7)"}]},
                      {"backgroundColor": rgb(1.0, 0.97, 0.80)}))
    reqs.append(_rule(sheet_id, full,
                      {"type": "CUSTOM_FORMULA", "values": [
                          {"userEnteredValue": "=AND($F2<>\"\",$F2<=TODAY(),$G2>=TODAY())"}]},
                      {"backgroundColor": rgb(0.85, 0.95, 0.85), "textFormat": {"bold": True}}))
    reqs.append(_rule(sheet_id, full,
                      {"type": "CUSTOM_FORMULA", "values": [
                          {"userEnteredValue": "=AND($G2<>\"\",$G2<TODAY())"}]},
                      {"textFormat": {"foregroundColor": rgb(0.65, 0.65, 0.65)}}))

    # 드롭다운 — 파서가 읽는 열이니 여기서 막는다
    for col, values in ((2, PERIODS), (4, STAGES), (13, CONFIDENCE)):
        reqs.append({"setDataValidation": {
            "range": dict(sheetId=sheet_id, startRowIndex=1, startColumnIndex=col, endColumnIndex=col + 1),
            "rule": {"condition": {"type": "ONE_OF_LIST",
                                   "values": [{"userEnteredValue": v} for v in values]},
                     "showCustomUi": True, "strict": True}}})
    return reqs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("year", nargs="?", default="2026")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--reseed", action="store_true", help="기존 데이터를 시드로 덮어쓴다")
    args = ap.parse_args()
    ss_id = SPREADSHEET_IDS.get(args.year)
    if not ss_id:
        sys.exit(f"❌ 지원하지 않는 연도: {args.year}")

    gc = gspread.authorize(Credentials.from_service_account_file(KEY_FILE, scopes=SCOPES))
    ss = gc.open_by_key(ss_id)
    ws = next((w for w in ss.worksheets() if w.title == SHEET_TITLE), None)
    rows = seed_rows()
    existing = len(ws.get_values("A2:A")) if ws else 0
    write_data = ws is None or existing == 0 or args.reseed

    print(f"[일정 시트] {'생성' if ws is None else f'기존 {existing}행'} · "
          f"시드 {len(rows)}건 · 데이터쓰기={write_data} · 서식 재적용")
    if not args.apply:
        print("[dry-run] 반영하려면 --apply")
        return

    if ws is None:
        ws = ss.add_worksheet(title=SHEET_TITLE, rows=max(200, len(rows) + 50), cols=NCOL)
    sid = ws.id

    if write_data:
        ws.clear()
        body = [HEADERS] + [
            r[:11] + [STATUS_F.format(r=i + 2), DDAY_F.format(r=i + 2)] + r[11:]
            for i, r in enumerate(rows)
        ]
        ws.update(values=body, range_name=f"A1:P{len(body)}", value_input_option="USER_ENTERED")

    ss.batch_update({"requests": format_requests(sid, max(existing, len(rows)))})
    print(f"✅ 완료 — https://docs.google.com/spreadsheets/d/{ss_id}/edit#gid={sid}")


if __name__ == "__main__":
    main()
