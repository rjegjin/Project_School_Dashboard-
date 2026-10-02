"""반별 제출 현황 집계 (읽기 전용).

'📌 메인' 시트의 제출 현황 표와 같은 기준을 반별 시트(301~314)에서 직접 재현한다.
  전체 학생 = 성명(C열) 비어 있지 않은 행   (메인: COUNTA('30N'!C3:C100))
  제출완료  = 제출여부(AC열) == "제출완료"   (메인: COUNTIF(..., "제출완료"))
  미제출    = 제출여부(AC열) == "미제출"
  무응답    = 전체 - 제출완료 - 미제출
  제출률    = 제출완료 / 전체
왜 시트의 계산 결과값을 그대로 읽지 않고 재현하는가: 미제출 학생 명단(반·번호·성명)이
같은 반별 시트 행에서 나와야 하고, 합계와 명단이 한 소스에서 나와야 어긋나지 않는다.
검증은 tests/verify_submission.py 가 메인 표와 대조한다.
"""
import pandas as pd
from class_sheet_schema import COLS

CLASSES = [f"30{i}" if i < 10 else f"3{i:02d}" for i in range(1, 15)]  # 301~314
_C_NAME, _C_NO, _C_SUB = COLS["성명"], COLS["번호"], COLS["제출여부"]


def fetch_submission(ss):
    """-> (반별 요약 DataFrame[전체 합계 행 포함], 미제출·무응답 학생 명단 DataFrame)"""
    ranges = [f"'{c}'!A1:AC100" for c in CLASSES]
    value_ranges = ss.values_batch_get(ranges)["valueRanges"]
    rows, missing = [], []
    for code, vr in zip(CLASSES, value_ranges):
        label = f"3-{int(code) - 300}반"
        total = done = undone = 0
        for r in vr.get("values", [])[2:]:  # 1~2행은 헤더
            r = r + [""] * (_C_SUB + 1 - len(r))
            sub = r[_C_SUB]
            has_name = r[_C_NAME] != ""
            total += has_name
            done += sub == "제출완료"
            undone += sub == "미제출"
            if has_name and sub != "제출완료":
                missing.append({"반": label, "번호": r[_C_NO], "성명": r[_C_NAME],
                                "상태": sub or "무응답"})
        rows.append({"반": label, "전체 학생": total, "제출완료": done, "미제출": undone})
    df = pd.DataFrame(rows)
    df.loc[len(df)] = ["전체 합계", *df[["전체 학생", "제출완료", "미제출"]].sum()]
    df["무응답"] = df["전체 학생"] - df["제출완료"] - df["미제출"]
    df["제출률"] = (df["제출완료"] / df["전체 학생"]).round(4)  # 0~1
    return df, pd.DataFrame(missing, columns=["반", "번호", "성명", "상태"])
