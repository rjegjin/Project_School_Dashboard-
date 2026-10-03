"""제출 현황 재현 검증: 대시보드 집계 vs '📌 메인' 시트 표(A32:F46) 대조 + 2026-10-04 기준값(9반 제연우 빈 행 삭제 후 424).
실행: unified_venv/bin/python tests/verify_submission.py   (읽기 전용, 차이와 PASS/FAIL만 출력)
"""
import os, sys
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "generators"))
import gspread
from google.oauth2.service_account import Credentials
from submission_status import fetch_submission

KEY = os.path.expanduser("~/projects/.secrets/service_key.json")
SID = "14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0"
ss = gspread.authorize(Credentials.from_service_account_file(
    KEY, scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"])).open_by_key(SID)

df, missing = fetch_submission(ss)
sheet = ss.worksheet("📌 메인").get("A32:F46")  # 계산 결과값(기본 렌더)
bad = []
for r, (_, d) in zip(sheet, df.iterrows()):
    mine = [d["반"], str(d["전체 학생"]), str(d["제출완료"]), str(d["미제출"]), f"{d['제출률']*100:.2f}%", str(d["무응답"])]
    if [x.strip() for x in r] != mine:
        bad.append((r, mine))
print("rows compared:", len(sheet), "mismatch:", len(bad))
for r, m in bad[:5]:
    print(" sheet", r, "| dash", m)

t = df.iloc[-1]
anchors = {  # 2026-10-04 기준 (시트가 바뀌었으면 위 대조가 우선)
    "3-1반": (29, 29, 0), "3-5반": (30, 23, 7), "전체 합계": (424, 399, 25)}
for k, v in anchors.items():
    d = df[df["반"] == k].iloc[0]
    got = (d["전체 학생"], d["제출완료"], d["미제출"])
    print(f" anchor {k}: {'ok' if got == v else f'differs got={got} want={v}'}")
print(" 합계 무응답:", t["무응답"], "| 명단 행수:", len(missing), "(미제출+무응답 =", t["미제출"] + t["무응답"], ")")
print("PASS" if not bad else "FAIL")
sys.exit(1 if bad else 0)
