"""특별전형 현황 집계 (읽기 전용). 화면(integrated_dashboard)은 여기서 나온 표만 그린다.

개인정보 규칙: '학폭'은 인원 숫자만 허용한다.
  - 학폭 해당 학생은 어느 종류의 명단에도 넣지 않는다 (이름이 화면에 안 나오게)
  - 반×종류 교차표에는 학폭 열을 넣지 않는다 (반별 소수 인원으로 개인이 특정될 수 있음)
  - 반 필터를 걸어도 학폭 숫자는 전체 기준으로 고정한다 (반별 1명 = 그 반 학생이 드러남)
"""
import pandas as pd
from class_sheet_schema import SPECIAL_COLS

KINDS = list(SPECIAL_COLS.values())  # auto_sync.SPECIAL_NAMES 와 같은 순서
SENSITIVE = "학폭"
SHEET = "특별전형_트래킹"


def fetch_special(ss):
    """-> DataFrame[반, 번호, 이름, 성별, *KINDS]  (KINDS 값은 bool). 반은 '03'→'3' 로 정규화."""
    v = ss.worksheet(SHEET).get_all_values()
    df = pd.DataFrame(v[1:], columns=v[0])
    df = df[df["이름"].str.strip() != ""].copy()
    df["반"] = df["반"].astype(str).str.strip().str.lstrip("0")
    for k in KINDS:
        df[k] = df[k].astype(str).str.strip().eq("O") if k in df.columns else False
    return df.reset_index(drop=True)


def drop_early(df, early):
    """조기졸업(2학년)이 이 시트에 섞여 있으면 (반,번호,이름)으로 빼서 3학년 집계와 분리한다."""
    if early is None or early.empty or df.empty:
        return df
    ek = set(zip(early["반"].astype(str), early["번호"].astype(str), early["성명"].astype(str).str.strip()))
    keep = [(str(a), str(b), str(c).strip()) not in ek for a, b, c in zip(df["반"], df["번호"], df["이름"])]
    return df[keep].copy()


def counts(df):
    """-> {종류: 인원}, 0명 종류는 뺀다."""
    return {k: int(df[k].sum()) for k in KINDS if k in df.columns and df[k].sum() > 0}


def display_counts(sel, full):
    """선택 반 기준 인원. 학폭만 전체 기준으로 고정(개인 특정 방지)."""
    c = counts(sel)
    c.pop(SENSITIVE, None)
    if SENSITIVE in counts(full):
        c[SENSITIVE] = counts(full)[SENSITIVE]
    return {k: c[k] for k in KINDS if k in c}


def cross_table(df):
    """반 × 종류 인원표. 학폭 열 제외, 0명 종류 열 제외, 반은 숫자순."""
    kinds = [k for k in KINDS if k != SENSITIVE and k in df.columns and df[k].sum() > 0]
    if not kinds or df.empty:
        return pd.DataFrame()
    t = df.groupby("반")[kinds].sum().astype(int)
    t = t.reindex(sorted(t.index, key=lambda x: (not str(x).isdigit(), int(x) if str(x).isdigit() else 0, str(x))))
    t["합계"] = t.sum(axis=1)
    t.index = [f"{i}반" for i in t.index]
    return t.rename_axis("반")


def roster(df, kind):
    """종류별 명단 DataFrame[반, 번호, 이름]. 학폭 종류는 없고, 학폭 해당 학생은 다른 종류 명단에서도 뺀다."""
    if kind == SENSITIVE:
        return pd.DataFrame(columns=["반", "번호", "이름"])
    m = df[kind] & ~df[SENSITIVE] if SENSITIVE in df.columns else df[kind]
    return df.loc[m, ["반", "번호", "이름"]].reset_index(drop=True)
