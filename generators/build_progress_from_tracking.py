#!/usr/bin/env python3
"""
입시 진행 현황 시트 생성 (입시_트래킹 기반)

입시_트래킹의 시기 슬롯(영재고/전기/후기)을 한 행에 펼쳐 진행 현황을 만든다.
"최종 유형"이라는 개념은 2026-07 시기 슬롯 재설계로 폐기됐다 — 희망유형은
희망일 뿐이고, 실제 접수·결과는 슬롯에만 있다.

비고 = 입시_트래킹 데이터상태:
  미입력 / 희망만 / ○○진행 / 확인(결과까지 기록 완료) / 확인필요 / 배정완료

실행:
  python build_progress_from_tracking.py 2026
  또는
  python build_progress_from_tracking.py [SPREADSHEET_ID]
"""

import sys
import gspread
from google.oauth2.service_account import Credentials

KEY_FILE = "/home/rjegj/projects/.secrets/service_key.json"
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

SPREADSHEET_IDS = {
    "2025": "1I_Cy5TZEnG0GmoThLPJJR7ZrXxUgXzsDDzu2zOtmjQI",
    "2026": "14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0",
}


PROGRESS_HEADER = ["학년", "반", "번호", "성명", "성별", "희망유형", "영재고", "전기", "후기", "최종배정", "비고"]


def build_progress_rows(tracking_rows):
    """입시_트래킹 -> 진행현황 행(헤더 포함). auto_sync.py 와 이 스크립트가 공유한다.

    학년: 트래킹 '학년' 값, 비면 조기졸업여부=O -> '2', 아니면 '3'.
    정렬: 3학년을 반·번호순으로 먼저, 조기졸업 2학년은 맨 뒤(반이 겹쳐 섞여 보이지 않게).
    """
    if not tracking_rows:
        return [PROGRESS_HEADER]
    col_map = {h: i for i, h in enumerate(tracking_rows[0])}

    def get(row, *names):
        for name in names:
            idx = col_map.get(name)
            if idx is not None and idx < len(row):
                return str(row[idx]).strip()
        return ""

    def slot_cell(row, school_col, result_col):
        return f"{get(row, school_col)} {get(row, result_col)}".strip()

    def num(v):
        return (0, int(v)) if v.isdigit() else (1, 0)

    out = []
    for row in tracking_rows[1:]:
        if not get(row, "성명", "이름"):
            continue
        hope = get(row, "희망유형")
        gifted = slot_cell(row, "영재고_접수", "영재고_결과")
        early = slot_cell(row, "전기_접수학교", "전기_결과")
        late = slot_cell(row, "후기_접수학교", "후기_결과")
        assigned = get(row, "최종배정학교")
        if not (hope or gifted or early or late or assigned):
            continue
        grade = get(row, "학년") or ("2" if get(row, "조기졸업여부") == "O" else "3")
        out.append([
            grade, get(row, "반"), get(row, "번호"), get(row, "성명", "이름"), get(row, "성별"),
            hope, gifted, early, late, assigned, get(row, "데이터상태"),
        ])
    out.sort(key=lambda r: (r[0] != "3", num(r[1]), num(r[2])))
    return [PROGRESS_HEADER] + out


def main():
    year = sys.argv[1] if len(sys.argv) > 1 else "2026"
    ss_id = SPREADSHEET_IDS.get(year)

    if not ss_id:
        print(f"❌ 잘못된 연도: {year}")
        return

    print(f"{'='*70}")
    print(f" {year}학년도 입시 진행 현황 시트 생성")
    print(f" (입시_트래킹 기반)")
    print(f"{'='*70}")

    creds = Credentials.from_service_account_file(KEY_FILE, scopes=SCOPES)
    gc = gspread.authorize(creds)
    ss = gc.open_by_key(ss_id)

    # ── Step 1. 입시_트래킹 데이터 수집 ──────────────────
    print(f"\n[1/2] 입시_트래킹 시트에서 데이터 수집 중...")

    tracking_sht = ss.worksheet("입시_트래킹")
    tracking_rows = tracking_sht.get_all_values()

    header = tracking_rows[0]
    print(f"  헤더: {header}")

    # 컬럼 인덱스 확인
    col_map = {h: i for i, h in enumerate(header)}
    required_cols = ["반", "번호", "성명", "성별"]

    for col in required_cols:
        if col not in col_map:
            print(f"❌ '{col}' 컬럼을 찾을 수 없습니다.")
            return

    progress_rows = build_progress_rows(tracking_rows)[1:]
    progress_data = [PROGRESS_HEADER]
    valid_count = len(progress_rows)
    for row_data in progress_rows:
        progress_data.append(row_data)

    print(f"  → {valid_count}명의 데이터 수집 완료")

    # ── Step 2. 입시 진행 현황 시트 생성/업데이트 ──────────
    print(f"\n[2/2] 입시 진행 현황 시트 생성/업데이트 중...")

    try:
        progress_sht = ss.worksheet("입시 진행 현황")
        progress_sht.clear()
        print(f"  → 기존 입시 진행 현황 시트 초기화")
    except gspread.exceptions.WorksheetNotFound:
        progress_sht = ss.add_worksheet("입시 진행 현황", rows=5000, cols=len(PROGRESS_HEADER))
        print(f"  → 새 입시 진행 현황 시트 생성")

    # 데이터 업로드
    progress_sht.update(values=progress_data, range_name="A1")
    print(f"  → {len(progress_data)-1}행 데이터 업로드 완료")

    # ── Step 3. 통계 출력 ──────────────────────────────
    print(f"\n[3/2] 통계 계산 중...")

    from collections import Counter
    hope_stats = Counter(row[5] for row in progress_data[1:] if row[5])

    print(f"\n  희망 유형별 분포:")
    for school_type in sorted(hope_stats.keys()):
        count = hope_stats[school_type]
        pct = count / valid_count * 100 if valid_count > 0 else 0
        print(f"    {school_type}: {count}명 ({pct:.1f}%)")

    print(f"\n{'='*70}")
    print(f" 완료! ✅")
    print(f"")
    print(f" 입시 진행 현황 시트가 생성/업데이트됐습니다.")
    print(f" - 총 {valid_count}명의 데이터 (최종 지원 유형별)")
    print(f"")
    print(f" 📌 참고:")
    print(f"    - 각 학생 1행, 시기 슬롯(영재고·전기·후기)을 열로 펼침")
    print(f"    - 비고 '확인' = 결과까지 기록 완료")
    print(f"")
    print(f"{'='*70}")


if __name__ == "__main__":
    main()
