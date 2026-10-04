"""특별전형 집계·개인정보 규칙(학폭 비노출) 검증 — 시트 접근 없음."""
import sys
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "generators"))
import special_status as sp  # noqa: E402


def make(rows):
    """rows: (반, 번호, 이름, {종류,...})"""
    return pd.DataFrame([{"반": b, "번호": n, "이름": nm, **{k: k in f for k in sp.KINDS}} for b, n, nm, f in rows])


DF = make([("1", "1", "가나다", {"쌍둥이"}), ("1", "2", "학폭갑", {"학폭"}), ("2", "1", "학폭을", {"학폭", "보훈"}),
           ("2", "2", "마바사", {"보훈", "쌍둥이"}), ("3", "1", "아자차", set())])
SECRET = ["학폭갑", "학폭을"]


def _dump(*frames):
    return "|".join(f.to_csv() if hasattr(f, "to_csv") else str(f) for f in frames)


def test_counts_hide_zero():
    c = sp.counts(DF)
    assert c == {"보훈": 2, "쌍둥이": 2, "학폭": 2}          # 0명 종류(사회통합 등)는 없다
    assert list(sp.display_counts(DF, DF)) == ["보훈", "쌍둥이", "학폭"]


def test_sensitive_count_fixed_to_total():
    sel = DF[DF["반"] == "1"]                                # 1반 필터: 학폭은 1명이지만 전체 2로 고정
    assert sp.display_counts(sel, DF)["학폭"] == 2 and sp.display_counts(sel, DF)["쌍둥이"] == 1


def test_cross_table_has_no_sensitive():
    t = sp.cross_table(DF)
    assert "학폭" not in t.columns and list(t.index) == ["1반", "2반", "3반"]
    assert t.loc["2반", "보훈"] == 2 and t.loc["1반", "합계"] == 1


def test_no_secret_names_anywhere():
    out = [sp.roster(DF, k) for k in sp.KINDS] + [sp.cross_table(DF), pd.Series(sp.counts(DF))]
    blob = _dump(*out)
    assert not any(n in blob for n in SECRET)                # 학폭 학생은 다른 종류(보훈) 명단에서도 빠진다
    assert len(sp.roster(DF, "학폭")) == 0
    assert list(sp.roster(DF, "보훈")["이름"]) == ["마바사"]


def test_drop_early_and_aggregate_pass():
    early = pd.DataFrame([{"반": "2", "번호": "2", "성명": "마바사"}])
    assert len(sp.drop_early(DF, early)) == 4 and len(sp.drop_early(DF, pd.DataFrame())) == 5
    # 시트 직접 집계(원본 행 수) == 화면 집계
    for k, n in sp.counts(DF).items():
        assert n == sum(1 for _, r in DF.iterrows() if r[k])


if __name__ == "__main__":
    test_counts_hide_zero(); test_sensitive_count_fixed_to_total(); test_cross_table_has_no_sensitive()
    test_no_secret_names_anywhere(); test_drop_early_and_aggregate_pass(); print("ok")
