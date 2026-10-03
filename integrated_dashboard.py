import streamlit as st
import gspread
from google.oauth2.service_account import Credentials
import pandas as pd
import re
import sys
import os
import glob
from datetime import datetime
import plotly.express as px
from io import BytesIO
import paramiko

# ── 입시 결과 판정 ────────────────────────────────────────────────────────────
# 규칙은 generators/generate_table.py 한 곳에만 둔다. 여기에 복사해 두면 한쪽만
# 고쳐졌을 때 조용히 어긋난다 — 2026-08 한과영 사고가 정확히 그렇게 났다.
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "generators"))
from generate_table import result_status as _result_status  # noqa: E402
from submission_status import fetch_submission  # noqa: E402


# ==========================================
# 설정
# ==========================================
WORKSPACE_ROOT = os.getenv("WORKSPACE_DIR", os.path.expanduser("~/projects"))
PROJECT_ROOT = os.path.join(WORKSPACE_ROOT, "Project_HighSchool_apply_Dashboard")
ANALYTICS_ROOT = os.path.join(WORKSPACE_ROOT, "Project_HighSchool_apply_Analytics")
VENV_PYTHON = os.path.join(WORKSPACE_ROOT, "unified_venv/bin/python")
KEY_FILE_PATH = os.path.join(WORKSPACE_ROOT, ".secrets/service_key.json")

st.set_page_config(
    page_title="📊 고입 진학현황 통합 대시보드",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Google Sheets 인증
@st.cache_resource
def get_sheets_client():
    SCOPES = [
        'https://www.googleapis.com/auth/spreadsheets',
        'https://www.googleapis.com/auth/drive'
    ]
    creds = Credentials.from_service_account_file(KEY_FILE_PATH, scopes=SCOPES)
    return gspread.authorize(creds)

# ==========================================
# 데이터 로드
# ==========================================
def _norm_class(df):
    """반 표기 통일: '01' → '1'. zero-pad된 값이 별도 반으로 집계되는 것을 막는다.
    ponytail: 시트 값을 읽는 쪽에서만 정규화한다 — 손입력이 다시 '01'로 들어와도 집계는 안 깨짐.
    """
    if "반" in df.columns:
        df["반"] = df["반"].astype(str).str.strip().str.lstrip("0").replace("", pd.NA).fillna(df["반"])
    return df

# 지원 유형 분포 공용: 논리 순서·고정 색·'인원(비율)' 라벨. 빈 값은 표시 직전에만 "미입력"으로 바꾼다
# (df["유형"] 자체는 검증·전기/후기 판정이 빈 값에 의존하므로 건드리지 않는다).
TYPE_ORDER = ["영재고", "과학고", "예술계고", "특성화고", "자사고", "외고/국제고", "일반고", "기타/대안"]
TYPE_COLORS = {"영재고": "#6a51a3", "과학고": "#1f77b4", "예술계고": "#e377c2", "특성화고": "#2ca02c",
               "자사고": "#ff7f0e", "외고/국제고": "#d62728", "일반고": "#8c564b", "기타/대안": "#bcbd22",
               "미입력": "#b0b0b0"}

def split_early(df):
    """-> (3학년 df, 조기졸업(2학년) df). 기준은 조기졸업여부=='O' 하나뿐이다.
    왜 '학년 != 3'이 아닌가: 학년이 빈 행이 조용히 사라지면 데이터 오류가 가려진다 —
    조기졸업은 sync_type_to_tracking 이 명시 플래그로 쓰는 값이라 그것만 믿는다."""
    if "조기졸업여부" not in df.columns:
        return df, df.iloc[0:0]
    m = df["조기졸업여부"].astype(str).str.strip() == "O"
    return df[~m].copy(), df[m].copy()

def _type_dist(df, col="유형"):
    """-> DataFrame[유형, 인원, 비율(%), 라벨]. 순서: TYPE_ORDER → 그 밖의 값 → 미입력. 0명 유형은 뺀다."""
    s = df[col].fillna("").astype(str).str.strip().replace("", "미입력")
    cnt = s.value_counts()
    order = [t for t in TYPE_ORDER if t in cnt] + sorted(t for t in cnt.index if t not in TYPE_COLORS) \
        + (["미입력"] if "미입력" in cnt else [])
    d = pd.DataFrame({"유형": order, "인원": [int(cnt[t]) for t in order]})
    d["비율"] = (d["인원"] / d["인원"].sum() * 100).round(1)
    d["라벨"] = d["인원"].astype(str) + "명 (" + d["비율"].astype(str) + "%)"
    return d

def _type_pie(d, title):
    fig = px.pie(d, values="인원", names="유형", color="유형", color_discrete_map=TYPE_COLORS, title=title)
    fig.update_traces(sort=False, texttemplate="%{label}<br>%{value}명 (%{percent:.1%})", textposition="auto")
    return fig

def _type_bar(d, title):
    fig = px.bar(d, x="유형", y="인원", color="유형", color_discrete_map=TYPE_COLORS, text="라벨", title=title,
                 category_orders={"유형": list(d["유형"])})
    fig.update_traces(textposition="outside", textangle=0, cliponaxis=False)
    fig.update_layout(showlegend=False)
    return fig

@st.cache_data(ttl=300)
def load_2026_data():
    """2026년 데이터 (Google Sheets - 입시_트래킹)"""
    try:
        client = get_sheets_client()
        ss = client.open_by_key("14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0")

        tracking_sht = ss.worksheet("입시_트래킹")
        tracking_data = tracking_sht.get_all_values()

        df = _norm_class(pd.DataFrame(tracking_data[1:], columns=tracking_data[0]))

        # 표시용 유형/지원학교: 최종배정 > 후기 > 전기 > 영재고 > 희망 (늦은 단계 우선)
        def _first_nonempty(*series_list):
            out = pd.Series([""] * len(df), index=df.index)
            for s in series_list:
                if s is None:
                    continue
                s = s.astype(str).str.strip()
                out = out.where(out != "", s)
            return out

        def _col(name):
            return df[name] if name in df.columns else None

        df["지원학교"] = _first_nonempty(
            _col("최종배정학교"), _col("후기_접수학교"), _col("전기_접수학교"), _col("영재고_접수"), _col("희망학교"), _col("지원학교")
        )
        df["유형"] = _first_nonempty(
            _col("후기_유형"), _col("전기_유형"), _col("희망유형"), _col("유형")
        )

        # 최종 결과 상태 계산 (가장 늦은 슬롯의 결과)
        def _get_result_status(row):
            """한 학생의 최종 결과 → (라벨, kind).
            가장 늦은 슬롯(후기→전기→영재고 순) 중 접수학교가 있는 것의 결과를 반환.
            """
            for school_col, result_col in [
                ("후기_접수학교", "후기_결과"),
                ("전기_접수학교", "전기_결과"),
                ("영재고_접수", "영재고_결과"),
            ]:
                if school_col in df.columns and result_col in df.columns:
                    school = str(row.get(school_col, "")).strip()
                    if school:  # 이 슬롯에 접수했음
                        result = str(row.get(result_col, "")).strip()
                        return _result_status(result)
            # 아무 슬롯도 접수 안 함 → 희망 상태
            return "희망중", "pending"

        df[["_final_label", "_final_kind"]] = df.apply(
            lambda row: pd.Series(_get_result_status(row)), axis=1
        )

        # 호환성용 "최종" 컬럼 (기존 코드가 '합격' 완전일치로 사용)
        # kind가 'final'이면 "합격", 아니면 빈 문자열 (기존 로직과 호환)
        df["최종"] = df["_final_kind"].apply(
            lambda kind: "합격" if kind == "final" else ""
        )

        return df
    except Exception as e:
        st.error(f"2026 데이터 로드 실패: {e}")
        return pd.DataFrame()

@st.cache_data(ttl=300)
def load_2026_progress_data():
    """2026년 입시 진행 현황 데이터 (Google Sheets - 입시 진행 현황)"""
    try:
        client = get_sheets_client()
        ss = client.open_by_key("14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0")

        progress_sht = ss.worksheet("입시 진행 현황")
        progress_data = progress_sht.get_all_values()

        if len(progress_data) < 2:
            return pd.DataFrame()

        return _norm_class(pd.DataFrame(progress_data[1:], columns=progress_data[0]))
    except Exception as e:
        return pd.DataFrame()

@st.cache_data(ttl=300)
def load_2026_schedule():
    """'일정' 시트(읽기 전용). 실패하면 예외 → 호출부가 ANNUAL_WORKFLOW.md로 폴백."""
    ss = get_sheets_client().open_by_key("14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0")
    v = ss.worksheet("일정").get_all_values()
    df = pd.DataFrame(v[1:], columns=v[0])
    df = df[df["구분"].str.strip() != ""].copy()
    for c in ("시작일", "종료일"):  # '2026-05-06(수)' → 날짜
        df[c + "_dt"] = pd.to_datetime(df[c].str.extract(r"(\d{4}-\d{2}-\d{2})")[0], errors="coerce")
    return df

@st.cache_data(ttl=300)
def load_2026_submission():
    """반별 제출 현황 (집계 기준은 submission_status.py 참고)."""
    ss = get_sheets_client().open_by_key("14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0")
    return fetch_submission(ss)

def load_2025_final_results():
    """2025 최종 합불 시트에서 합격자 정보 추출"""
    try:
        client = get_sheets_client()
        sheet_url = 'https://docs.google.com/spreadsheets/d/1I_Cy5TZEnG0GmoThLPJJR7ZrXxUgXzsDDzu2zOtmjQI/'
        doc = client.open_by_url(sheet_url)

        final_passed = {}  # {성명: (유형, 학교)}

        # 전기고 최종 합불
        try:
            early_sht = doc.worksheet("전기고 최종 합불")
            rows = early_sht.get_all_values()

            for row in rows:
                if len(row) >= 3 and row[2]:  # 이름 컬럼
                    name = row[2].strip()
                    # 과학고 섹션
                    if row[0] and row[0].strip().isdigit():
                        school = row[4].strip() if len(row) > 4 and row[4] else ""
                        if name and school:
                            final_passed[name] = ('전기고', school)
                    # 예고 섹션
                    if len(row) > 7 and row[7]:
                        school = row[9].strip() if len(row) > 9 and row[9] else ""
                        if row[7].strip().isdigit() and name and school:
                            final_passed[name] = ('전기고', school)
        except:
            pass

        # 후기고 최종 합불
        try:
            late_sht = doc.worksheet("후기고 최종 합불")
            rows = late_sht.get_all_values()

            for row in rows:
                if len(row) >= 3:
                    # 자사고 섹션
                    if row[0] and row[0].strip().isdigit():
                        name = row[2].strip() if row[2] else ""
                        result = row[5].strip() if len(row) > 5 and row[5] else ""
                        school = row[4].strip() if len(row) > 4 and row[4] else ""
                        if name and result == '합':
                            final_passed[name] = ('후기고', school)
                    # 외고 섹션
                    if len(row) > 8 and row[7] and row[7].strip().isdigit():
                        name = row[8].strip() if row[8] else ""
                        result = row[11].strip() if len(row) > 11 and row[11] else ""
                        school = row[10].strip() if len(row) > 10 and row[10] else ""
                        if name and result == '합':
                            final_passed[name] = ('후기고', school)
        except:
            pass

        return final_passed
    except Exception as e:
        return {}

@st.cache_data(ttl=300)
def load_2025_data():
    """
    2025년 데이터 (결과-우선 구조)
    generators/build_2025_master_results.py로 생성된 마스터 결과 시트 로드

    마스터 시트 컬럼:
      반 | 번호 | 성명 | 성별 | 최종유형 | 배정학교 | 합격여부 | 데이터출처
    """
    try:
        client = get_sheets_client()
        doc = client.open_by_key('1I_Cy5TZEnG0GmoThLPJJR7ZrXxUgXzsDDzu2zOtmjQI')

        # 2025_입시결과_마스터 시트 로드
        master_sht = doc.worksheet("2025_입시결과_마스터")
        rows = master_sht.get_all_values()

        if len(rows) < 2:
            st.warning("2025 마스터 결과 시트가 비어있습니다. generators/build_2025_master_results.py를 실행하세요.")
            return pd.DataFrame()

        # DataFrame으로 변환
        df = pd.DataFrame(rows[1:], columns=rows[0])

        # 컬럼 이름 통일 (대시보드 호환성)
        column_mapping = {
            '최종유형': '유형',
            '합격여부': '최종결과',
            '배정학교': '배정학교'
        }
        df = df.rename(columns={k: v for k, v in column_mapping.items() if k in df.columns})

        # 배정학교타입 열 추가 (대시보드 호환성)
        if '배정학교' not in df.columns:
            df['배정학교'] = ''
        if '배정학교타입' not in df.columns:
            df['배정학교타입'] = ''
            # 유형에서 배정학교타입 자동 설정
            if '유형' in df.columns:
                for idx, row in df.iterrows():
                    utype = str(row['유형']).strip()
                    if utype in ['과학고', '예고', '특성화고']:
                        df.at[idx, '배정학교타입'] = '전기고'
                    elif utype in ['자사고', '외고/국제고', '비평준화고']:
                        df.at[idx, '배정학교타입'] = '후기고'
                    elif utype == '일반고':
                        df.at[idx, '배정학교타입'] = '후기고'

        return df

    except Exception as e:
        st.warning(f"2025 마스터 시트 로드 실패: {e}\n\ngenerators/build_2025_master_results.py를 실행하세요.")
        return pd.DataFrame()

# ==========================================
# [레거시 코드 - 롤백용] (2025-03-22 주석처리)
# ==========================================
# @st.cache_data(ttl=300)
# def load_2025_data_legacy():
#     """2025년 데이터 (레거시 - 반별 시트) + 최종 결과 자동 병합"""
#     # [이전 복잡한 로직 400줄 - 불필요하므로 생략]
#     pass

@st.cache_data(ttl=300)
def load_local_final_results(file_path):
    """로컬 최종 결과 파일 읽기"""
    try:
        # file:// URL 처리
        if file_path.startswith('file://'):
            file_path = file_path[7:]

        if not os.path.exists(file_path):
            return None

        # 파일 읽기 (맨 첫 행부터)
        df = pd.read_excel(file_path)

        # 첫 행이 헤더처럼 보이면 스킵
        if df.iloc[0].isna().sum() > len(df.columns) * 0.5:
            df = df.iloc[1:].reset_index(drop=True)

        # 컬럼명 정규화 (줄바꿈 제거)
        df.columns = df.columns.str.replace('\r\n', ' ').str.strip()

        # 성명 컬럼 기준으로 유효한 행만 유지
        if '성명' in df.columns:
            df = df.dropna(subset=['성명'])

        return df
    except Exception as e:
        st.error(f"❌ 파일 읽기 실패: {e}")
        return None

def render_analytics_reports():
    """Analytics(별개 repo)가 만든 HTML 리포트/차트를 대시보드에서 조회한다.

    ANALYTICS_INTEGRATION.md의 Option A — 실행 파이프라인은 분리한 채
    산출물만 임베드한다.
    ponytail: 파일 스캔 + 임베드만. Excel을 다시 그리는 Option B는 배정
    결과가 실제로 쌓인 뒤(12월 후기 배정 이후) 필요해지면 그때.
    """
    st.subheader("🔬 심층 분석 리포트 (Analytics)")

    out_dir = os.path.join(ANALYTICS_ROOT, "output")
    if not os.path.isdir(out_dir):
        st.info("Analytics 산출물 폴더가 없습니다. [관리 도구]에서 파이프라인을 먼저 실행하세요.")
        return

    reports = sorted(
        glob.glob(os.path.join(out_dir, "**", "*.html"), recursive=True),
        key=os.path.getmtime, reverse=True,
    )
    charts = sorted(glob.glob(os.path.join(out_dir, "**", "*.png"), recursive=True))

    if not reports and not charts:
        st.info("아직 생성된 리포트가 없습니다. [관리 도구 → 심층 통계 분석]에서 실행하세요.")
        return

    if reports:
        labels = {
            f"{os.path.relpath(p, out_dir)}  ({datetime.fromtimestamp(os.path.getmtime(p)):%Y-%m-%d %H:%M})": p
            for p in reports
        }
        picked = labels[st.selectbox("리포트 선택 (최신순)", list(labels), key="analytics_report")]

        with open(picked, "rb") as f:
            raw = f.read()
        st.download_button(
            "⬇️ 리포트 다운로드", data=raw,
            file_name=os.path.basename(picked), mime="text/html",
            key="analytics_dl",
        )
        st.components.v1.html(raw.decode("utf-8", errors="replace"), height=800, scrolling=True)

    if charts:
        with st.expander(f"📈 통계 차트 ({len(charts)}개)", expanded=False):
            for path in charts:
                st.image(path, caption=os.path.relpath(path, out_dir), use_container_width=True)


# ==========================================
# UI 구성
# ==========================================
st.title("📊 고입 진학현황 통합 대시보드")
st.markdown("---")

# ==========================================
# 관리 도구 (우측 상단 버튼)
# ==========================================
with st.sidebar:
    st.divider()
    st.header("🔧 관리 도구")

    manage_col1, manage_col2 = st.columns(2)

    with manage_col1:
        if st.button("📌 메인대시보드", use_container_width=True, key="main_dashboard"):
            with st.spinner("메인 대시보드 생성 중..."):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        "Project_HighSchool_apply_Dashboard/generators/create_main_dashboard.py"
                    ], capture_output=True, text=True, timeout=30)
                    if result.returncode == 0:
                        st.success("✅ 메인 대시보드 생성 완료!")
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    with manage_col2:
        if st.button("🔄 유형 동기화", use_container_width=True, key="sync_type"):
            with st.spinner("유형 자동 동기화 중..."):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        "Project_HighSchool_apply_Dashboard/generators/sync_type_to_tracking.py",
                        "2026",
                        "--apply-schema",
                        "--no-legacy-fill"
                    ], capture_output=True, text=True, timeout=30)
                    if result.returncode == 0:
                        st.success("✅ 유형 동기화 완료!")
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    manage_col3, manage_col4 = st.columns(2)

    with manage_col3:
        if st.button("📋 합불 시트", use_container_width=True, key="final_sheets"):
            with st.spinner("최종 합불 시트 생성 중..."):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        "Project_HighSchool_apply_Dashboard/generators/generate_final_sheets.py",
                        "2026"
                    ], capture_output=True, text=True, timeout=30)
                    if result.returncode == 0:
                        st.success("✅ 합불 시트 생성 완료!")
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    with manage_col4:
        if st.button("📊 진행현황", use_container_width=True, key="progress_tracker"):
            with st.spinner("진행 현황 시트 생성 중..."):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        "Project_HighSchool_apply_Dashboard/generators/build_progress_from_tracking.py",
                        "2026"
                    ], capture_output=True, text=True, timeout=30)
                    if result.returncode == 0:
                        st.success("✅ 진행 현황 생성 완료!")
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    st.divider()

# 좌측 사이드바
with st.sidebar:
    st.header("⚙️ 필터 및 설정")
    
    data_year = st.radio(
        "📅 데이터 선택",
        ["2026 (실시간)", "2025 (레거시)"]
    )
    
    st.divider()
    
    # 데이터 로드
    if data_year == "2026 (실시간)":
        df, df_early = split_early(load_2026_data())  # 조기졸업(2학년)은 3학년 집계와 분리
        data_source = "Google Sheets - 입시_트래킹"
    else:
        df = load_2025_data()
        df_early = pd.DataFrame()

        # 최종 결과 병합 상태 확인
        has_final_from_sheet = '최종결과' in df.columns and (df['최종결과'] == '합격').sum() > 0
        has_final_from_xlsx = '최종' in df.columns and df['최종'].notna().sum() > 0
        has_school = '배정학교' in df.columns and df['배정학교'].notna().sum() > 0

        if has_final_from_sheet or has_final_from_xlsx or has_school:
            data_source = "레거시 + 최종 결과 (자동 병합됨)"

            # 병합 상태 표시
            st.subheader("✅ 최종 결과 (자동 병합)")

            col_info1, col_info2, col_info3 = st.columns(3)
            with col_info1:
                # 최종 합불 시트에서의 합격
                if '최종결과' in df.columns:
                    final_sheet_count = (df['최종결과'] == '합격').sum()
                    pct = f"({final_sheet_count/len(df)*100:.1f}%)" if len(df) > 0 else "(0.0%)"
                    st.metric("📋 최종 합불 시트", f"{final_sheet_count}명", pct)
                else:
                    st.metric("📋 최종 합불 시트", "0명", "0.0%")

            with col_info2:
                # xlsx 배정 결과
                if '최종' in df.columns:
                    final_count = df['최종'].notna().sum()
                    pct = f"({final_count/len(df)*100:.1f}%)" if len(df) > 0 else "(0.0%)"
                    st.metric("📄 배정 결과 (xlsx)", f"{final_count}명", pct)
                else:
                    st.metric("📄 배정 결과 (xlsx)", "0명", "0.0%")

            with col_info3:
                if '배정학교' in df.columns:
                    school_count = df['배정학교'].notna().sum()
                    pct = f"({school_count/len(df)*100:.1f}%)" if len(df) > 0 else "(0.0%)"
                    st.metric("🏫 배정 학교", f"{school_count}명", pct)
                else:
                    st.metric("🏫 배정 학교", "0명", "0.0%")
        else:
            data_source = "레거시 시트 (반별 데이터)"
            st.subheader("⚠️ 최종 결과")
            st.info("최종 결과 정보를 찾을 수 없습니다.")

    st.subheader("🔍 필터")

    # 전체 데이터 백업 (통계용)
    df_full = df.copy()

    # 반 필터 (선택적)
    if not df.empty and '반' in df.columns:
        classes = sorted(df['반'].dropna().unique())

        # 기본값은 전체 반 — 일부만 보려면 사용자가 ✕로 줄인다 (비우면 전체와 동일)
        selected_class = st.multiselect(
            "반 선택 (비워두면 전체)",
            classes,
            default=classes
        )

        # 필터 적용 (선택된 반이 있을 때만)
        if selected_class and len(selected_class) < len(classes):
            df = df[df['반'].isin(selected_class)]
            filter_info = f"{', '.join(str(c) for c in selected_class)}반"
        else:
            filter_info = "전체"
    else:
        filter_info = "필터 없음"

    st.divider()
    st.caption(f"📍 데이터 소스: {data_source}")
    st.caption(f"🎯 현재 보기: {filter_info}")
    st.caption(f"⏰ 마지막 갱신: {datetime.now().strftime('%H:%M:%S')}")

# ==========================================
# 탭 구성
# ==========================================
if data_year == "2026 (실시간)":
    (tab0, tab1, tab_submit, tab2, tab3, tab4, tab5, tab6, tab7, tab9,
     tab12, tab11) = st.tabs([  # 12개 탭 (동기화+검증=tab7, 필터+학교 분석=tab9로 통합)
        "📅 연간 일정",
        "📈 전체 현황",
        "📬 제출 현황",
        "🎯 전기고",
        "🍂 후기고",
        "📊 심층 분석",
        "🔍 학생 조회",
        "📊 반별 현황",
        "🩺 데이터 상태",
        "🎓 필터·학교 분석",
        "📝 학생부 점검",
        "🔧 관리 도구"
    ])
    tab_progress = None
else:
    tab0, tab1, tab2, tab3, tab4, tab11 = st.tabs([
        "📅 연간 일정",
        "📈 전체 현황",
        "🎯 전기고",
        "🍂 후기고",
        "📊 심층 분석",
        "🔧 관리 도구"
    ])
    tab5 = tab6 = tab7 = tab9 = tab12 = tab_submit = tab_progress = None

# ──────────────────────────────────────────
# TAB 0: 연간 일정
# ──────────────────────────────────────────
def _show_workflow_md():
    """ANNUAL_WORKFLOW.md 표시 (시트 실패 시 폴백이자 아래쪽 참고 문서)."""
    workflow_file = os.path.join(PROJECT_ROOT, "ANNUAL_WORKFLOW.md")
    try:
        with open(workflow_file, 'r', encoding='utf-8') as f:
            st.markdown(f.read())
    except FileNotFoundError:
        st.error(f"❌ 파일을 찾을 수 없습니다: {workflow_file}")
    except Exception as e:
        st.error(f"❌ 파일 읽기 오류: {e}")


def _dday_label(start, end, today):
    if pd.isna(start):
        return "-"
    if start > today:
        return f"D-{(start - today).days}"
    if pd.notna(end) and end >= today:
        return "진행 중" if start < today else "D-day"
    return "지난 일정"


def _render_schedule(sched):
    today = pd.Timestamp.now(tz="Asia/Seoul").tz_localize(None).normalize()
    sched = sched.copy()
    sched["D-day"] = [_dday_label(a, b, today) for a, b in zip(sched["시작일_dt"], sched["종료일_dt"])]
    sched["기간"] = [a if a == b else f"{a} ~ {b}" for a, b in zip(sched["시작일"], sched["종료일"])]
    sched["시각"] = [f"{a}~{b}".strip("~") for a, b in zip(sched["시작시각"], sched["종료시각"])]
    sched["링크"] = sched["장소/링크"].where(sched["장소/링크"].str.startswith("http"), None)
    sched["장소"] = sched["장소/링크"].where(~sched["장소/링크"].str.startswith("http"), "")
    sched["확정도"] = sched["확정도"].where(sched["확정도"] == "공식", "⚠️ " + sched["확정도"] + " (미확정)")
    sched["_low"] = ~sched["확정도"].eq("공식")

    # ── 다가오는 일정: 완료가 아닌 것 중 아직 끝나지 않은 것, 시작일 가까운 순
    todo = sched[(sched["상태"].str.strip() != "완료") & (sched["종료일_dt"] >= today)]
    todo = todo.sort_values(["시작일_dt", "종료일_dt"])
    st.subheader("⏰ 다가오는 일정")
    if todo.empty:
        st.info("예정된 일정이 없습니다.")
    for _, r in todo.head(5).iterrows():
        with st.container(border=True):
            c1, c2 = st.columns([1, 5])
            c1.metric("D-day", r["D-day"])
            c2.markdown(f"**{r['구분']} · {r['대상']} · {r['단계']}**  ({r['시기']})")
            c2.caption(f"{r['기간']}" + (f"  {r['시각']}" if r["시각"] else "")
                       + (f"  |  {r['장소']}" if r["장소"] else "")
                       + (f"  |  {r['비고']}" if r["비고"] else "")
                       + ("  |  ⚠️ 언론 등 비공식 출처 — 요강 확인" if r["_low"] else ""))
            if r["링크"]:
                c2.markdown(f"[링크 열기]({r['링크']})")
    if len(todo) > 5:
        st.caption(f"외 {len(todo) - 5}건은 아래 전체 표에서 확인하세요.")

    # ── 전체 표
    st.subheader("🗓️ 전체 일정")
    f1, f2, f3 = st.columns([2, 2, 1])
    kinds = f1.multiselect("구분", list(dict.fromkeys(sched["구분"])), key="sch_kind")
    terms = f2.multiselect("시기", list(dict.fromkeys(sched["시기"])), key="sch_term")
    show_done = f3.checkbox("완료 포함", value=True, key="sch_done")
    view = sched.sort_values(["시작일_dt", "종료일_dt"])
    if kinds:
        view = view[view["구분"].isin(kinds)]
    if terms:
        view = view[view["시기"].isin(terms)]
    if not show_done:
        view = view[view["상태"].str.strip() != "완료"]
    cols = ["D-day", "구분", "시기", "대상", "단계", "기간", "시각", "장소", "링크", "상태", "확정도", "비고"]
    low = (view["_low"] & (view["상태"].str.strip() != "완료")).to_numpy()  # 끝난 일정은 강조 안 함
    st.dataframe(
        view[cols].style.apply(
            lambda c: ["background-color:#fff3cd;color:#664d03" if x else "" for x in low], axis=0),
        hide_index=True, use_container_width=True,
        column_config={"링크": st.column_config.LinkColumn("링크", display_text="열기")})
    st.caption(f"{len(view)}건 표시 · ⚠️ 노란 행은 아직 안 끝난 일정 중 확정도가 낮은 것(언론 보도 등) · 시트 '일정' 기준, 5분 캐시")


with tab0:
    try:
        _sched = load_2026_schedule()
        if _sched.empty:
            raise ValueError("'일정' 시트가 비어 있음")
    except Exception as e:
        st.warning(f"⚠️ '일정' 시트를 읽지 못해 연간 업무 절차 문서로 대체합니다. ({e})")
        _show_workflow_md()
    else:
        _render_schedule(_sched)
        with st.expander("연간 업무 절차 (문서)"):
            _show_workflow_md()

# ──────────────────────────────────────────
# TAB 1: 전체 현황
# ──────────────────────────────────────────
with tab1:
    st.header("📈 전체 현황 (기준: 최종배정 > 접수 > 희망)")

    if not df_full.empty:
        # 통계 카드 (df_full 기준 - 전체 데이터)
        col1, col2, col3, col4 = st.columns(4)

        with col1:
            st.metric(
                "🎓 총 학생수",
                len(df_full),
                help="전체 지원자 수 (필터 제외)"
            )

        with col2:
            passed = (df_full["_final_kind"] == "final").sum() if "_final_kind" in df_full.columns else 0
            st.metric(
                "🎉 합격",
                passed,
                help="최종 합격 학생 수 (전체)"
            )

        with col3:
            if '유형' in df_full.columns:
                early = len(df_full[df_full['유형'].isin(['과학고', '예술계고', '특성화고', '영재고'])])
                st.metric("🔵 전기고", early, help="전기고 지원자 (전체)")
            else:
                st.metric("🔵 전기고", 0)

        with col4:
            if '유형' in df_full.columns:
                late = len(df_full[df_full['유형'].isin(['자사고', '외고/국제고', '일반고'])])
                st.metric("🟠 후기고", late, help="후기고 지원자 (전체)")
            else:
                st.metric("🟠 후기고", 0)
        
        st.divider()
        
        # 유형별 분포
        if '유형' in df.columns and not df['유형'].isna().all():
            st.subheader("지원 유형 분포")
            
            col1, col2 = st.columns(2)
            
            with col1:
                type_dist = _type_dist(df)
                st.plotly_chart(_type_pie(type_dist, "지원 유형 분포"), use_container_width=True, key="ov_type_pie")

            with col2:
                st.plotly_chart(_type_bar(type_dist, "유형별 지원자 수"), use_container_width=True, key="ov_type_bar")

            # 유형이 비어 있는 학생(희망유형도 접수도 없음) 안내
            _empty = df[df['유형'].fillna("").astype(str).str.strip() == ""]
            if len(_empty):
                st.info(f"유형 미입력 {len(_empty)}명 — 희망유형·접수가 모두 비어 있어 '미입력'으로 표시됩니다.")
                with st.expander(f"미입력 학생 {len(_empty)}명 (반·번호·성명)"):
                    _cols = [c for c in ['반', '번호', '성명', '데이터상태', '비고'] if c in _empty.columns]
                    _show = _empty[_cols].copy()
                    if tab_submit is not None:  # 2026: 설문 제출 여부 (제출 현황 탭과 같은 집계)
                        try:
                            _miss = load_2026_submission()[1]
                            _st = {(str(r['반']).replace("3-", "").replace("반", ""), str(r['성명']).strip()): r['상태']
                                   for _, r in _miss.iterrows()}
                            _show.insert(3, '설문', [_st.get((str(r['반']), str(r['성명']).strip()), '제출완료')
                                                    for _, r in _empty.iterrows()])
                        except Exception:
                            pass
                    st.dataframe(_show, hide_index=True, use_container_width=True)

        st.divider()
        
        # 데이터 테이블
        st.subheader("📋 전체 데이터")
        
        cols_to_show = [col for col in ['반', '번호', '성명', '성별', '유형', '최종'] if col in df.columns]
        display_df = df[cols_to_show].head(100)
        st.dataframe(display_df, use_container_width=True, height=400)
    else:
        st.warning("불러올 데이터가 없습니다.")

    # 조기졸업(2학년): 3학년 숫자와 합치지 않고 따로 보여준다. 0명이면 숨김.
    if not df_early.empty:
        st.divider()
        st.subheader("🎓 조기졸업 지원 (2학년)")
        st.metric("조기졸업 지원 인원", f"{len(df_early)}명", help="3학년 집계에 포함되지 않음")
        _ec = [c for c in ['학년', '반', '번호', '성명', '유형', '지원학교', '영재고_결과', '전기_결과',
                           '후기_결과', '_final_label', '데이터상태'] if c in df_early.columns]
        st.dataframe(df_early[_ec].rename(columns={'유형': '희망·접수 유형', '지원학교': '희망·접수 학교',
                                                   '_final_label': '최종 상태'}),
                     hide_index=True, use_container_width=True)

# ──────────────────────────────────────────
# TAB 제출 현황: 반별 설문 제출 (📌 메인 시트 표와 같은 기준)
# ──────────────────────────────────────────
if tab_submit is not None:
    with tab_submit:
        st.header("📬 제출 현황")
        try:
            sub_df, miss_df = load_2026_submission()
        except Exception as e:
            sub_df = None
            st.error(f"제출 현황을 읽지 못했습니다: {e}")
        if sub_df is not None:
            tot = sub_df.iloc[-1]
            cls = sub_df.iloc[:-1].copy()
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("전체 학생", f"{tot['전체 학생']}명")
            c2.metric("제출완료", f"{tot['제출완료']}명")
            c3.metric("미제출", f"{tot['미제출']}명", f"무응답 {tot['무응답']}명" if tot["무응답"] else None, delta_color="off")
            c4.metric("제출률", f"{tot['제출률'] * 100:.2f}%")

            cls["제출률(%)"] = (cls["제출률"] * 100).round(2)
            fig = px.bar(cls, x="반", y="제출률(%)", range_y=[0, 100], text="제출률(%)",
                         title="반별 제출률", color="제출률(%)",
                         color_continuous_scale=['#ff6b6b', '#ffd93d', '#6bcf7f'])
            fig.update_layout(coloraxis_showscale=False)
            st.plotly_chart(fig, use_container_width=True)

            st.subheader("반별 표")
            st.dataframe(sub_df.assign(**{"제출률": (sub_df["제출률"] * 100).map("{:.2f}%".format)}),
                         hide_index=True, use_container_width=True)

            st.subheader("미제출 학생 명단")
            pick = st.multiselect("반 선택 (비워두면 전체)", list(cls["반"]), key="sub_class")
            lst = miss_df[miss_df["반"].isin(pick)] if pick else miss_df
            if lst.empty:
                st.success("✅ 미제출 학생이 없습니다.")
            else:
                st.caption(f"{len(lst)}명 (상태 '무응답' = 이름은 있는데 제출여부가 비어 있는 행)")
                st.dataframe(lst, hide_index=True, use_container_width=True)
            st.caption("출처: 반별 시트(301~314)의 제출여부(AC열) · 시트 '📌 메인'의 제출 현황 표와 같은 기준 · 5분 캐시")

# ──────────────────────────────────────────
# TAB 2: 전기고
# ──────────────────────────────────────────
with tab2:
    st.header("🎯 전기고 진학현황 (기준: 접수 우선, 미접수는 희망)")
    
    if not df.empty and '유형' in df.columns:
        early_types = ['과학고', '예술계고', '특성화고', '영재고']
        early_df = df[df['유형'].isin(early_types)]

        col1, col2, col3 = st.columns(3)
        
        with col1:
            st.metric("📊 전기고 지원자", len(early_df))
        
        with col2:
            if not early_df.empty and "_final_kind" in early_df.columns:
                passed = (early_df["_final_kind"] == "final").sum()
                st.metric("🎉 합격자", passed)

        with col3:
            if not early_df.empty and "_final_kind" in early_df.columns:
                passed = (early_df["_final_kind"] == "final").sum()
                rate = (passed / len(early_df) * 100)
                st.metric("📈 합격률", f"{rate:.1f}%")
        
        st.divider()
        
        # 유형별 현황
        if not early_df.empty and '유형' in early_df.columns:
            st.subheader("유형별 현황")
            
            type_summary = early_df['유형'].value_counts().reset_index()
            type_summary.columns = ['유형', '인원']
            
            col1, col2 = st.columns(2)
            
            with col1:
                fig = px.bar(
                    type_summary,
                    x='유형',
                    y='인원',
                    title="유형별 지원자 수",
                    color='인원',
                    color_continuous_scale='Blues'
                )
                st.plotly_chart(fig, use_container_width=True)
            
            with col2:
                st.dataframe(type_summary, use_container_width=True)
        
        st.divider()
        
        # 상세 데이터
        st.subheader("📋 전기고 상세 현황")
        
        if not early_df.empty:
            cols_to_show = [col for col in ['반', '성명', '유형', '최종'] if col in early_df.columns]
            display_df = early_df[cols_to_show].head(50)
            st.dataframe(display_df, use_container_width=True, height=400)
    else:
        st.info("전기고 데이터가 없습니다.")

# ──────────────────────────────────────────
# TAB 3: 후기고
# ──────────────────────────────────────────
with tab3:
    st.header("🍂 후기고 진학현황 (기준: 접수 우선, 미접수는 희망)")
    
    if not df.empty and '유형' in df.columns:
        late_types = ['자사고', '외고/국제고', '일반고', '비평준화고', '기타/대안']
        late_df = df[df['유형'].isin(late_types)]
        
        col1, col2, col3 = st.columns(3)
        
        with col1:
            st.metric("📊 후기고 지원자", len(late_df))
        
        with col2:
            if not late_df.empty and "_final_kind" in late_df.columns:
                passed = (late_df["_final_kind"] == "final").sum()
                st.metric("🎉 합격자", passed)

        with col3:
            if not late_df.empty and "_final_kind" in late_df.columns:
                passed = (late_df["_final_kind"] == "final").sum()
                rate = (passed / len(late_df) * 100)
                st.metric("📈 합격률", f"{rate:.1f}%")
        
        st.divider()
        
        # 유형별 현황
        if not late_df.empty and '유형' in late_df.columns:
            st.subheader("유형별 현황")
            
            type_summary = late_df['유형'].value_counts().reset_index()
            type_summary.columns = ['유형', '인원']
            
            col1, col2 = st.columns(2)
            
            with col1:
                fig = px.bar(
                    type_summary,
                    x='유형',
                    y='인원',
                    title="유형별 지원자 수",
                    color='인원',
                    color_continuous_scale='Oranges'
                )
                st.plotly_chart(fig, use_container_width=True)
            
            with col2:
                st.dataframe(type_summary, use_container_width=True)
        
        st.divider()
        
        # 상세 데이터
        st.subheader("📋 후기고 상세 현황")
        
        if not late_df.empty:
            cols_to_show = [col for col in ['반', '성명', '유형', '최종'] if col in late_df.columns]
            display_df = late_df[cols_to_show].head(50)
            st.dataframe(display_df, use_container_width=True, height=400)
    else:
        st.info("후기고 데이터가 없습니다.")

# ──────────────────────────────────────────
# TAB 4: 심층 분석
# ──────────────────────────────────────────
with tab4:
    st.header("📊 심층 분석")
    
    if not df.empty and '반' in df.columns:
        st.subheader("반별 분석")
        
        class_summary = df.groupby('반').agg({
            '성명': 'count',
        }).rename(columns={'성명': '지원자'})

        if "_final_kind" in df.columns:
            class_summary['합격자'] = df[df['_final_kind'] == 'final'].groupby('반').size()
            class_summary['합격자'] = class_summary['합격자'].fillna(0).astype(int)
            class_summary['합격률(%)'] = (class_summary['합격자'] / class_summary['지원자'] * 100).round(1)
        
        col1, col2 = st.columns(2)
        
        with col1:
            fig = px.bar(
                class_summary.reset_index(),
                x='반',
                y='지원자',
                title="반별 지원자 수",
                color='지원자'
            )
            st.plotly_chart(fig, use_container_width=True)
        
        with col2:
            if '합격률(%)' in class_summary.columns:
                fig = px.bar(
                    class_summary.reset_index(),
                    x='반',
                    y='합격률(%)',
                    title="반별 합격률",
                    color='합격률(%)',
                    color_continuous_scale='RdYlGn'
                )
                st.plotly_chart(fig, use_container_width=True)
        
        st.divider()
        st.subheader("반별 상세 통계")
        st.dataframe(class_summary, use_container_width=True)
    else:
        st.info("반별 분석 데이터가 없습니다.")

    st.divider()
    render_analytics_reports()

# ──────────────────────────────────────────
# TAB 12: 학생부 점검 (2026만)
# ──────────────────────────────────────────
if tab12 is not None:
    with tab12:
        st.header("📝 학생부 점검 대상")
        st.caption(
            "지원 유형에서 자동 판정합니다. 별도 입력 시트 없이 입시_트래킹만 봅니다. "
            "판정 기준은 `generators/school_types.py`의 `RECORD_RULES` 표를 고치면 바뀝니다."
        )

        if df_full.empty:
            st.info("입시_트래킹 데이터가 없습니다.")
        else:
            sys.path.insert(0, os.path.join(PROJECT_ROOT, "generators"))
            from school_types import record_requirement

            # 지원한 학교가 있으면 그것이 기준, 없으면 희망학교로 미리 본다
            def _target(row):
                for c in ("최종배정학교", "후기_접수학교", "전기_접수학교", "영재고_접수", "희망학교"):
                    if c in row and str(row[c]).strip():
                        return str(row[c]).strip()
                return ""

            rec = df_full.apply(
                lambda r: record_requirement(str(r.get("희망유형", "")).strip(), _target(r)),
                axis=1, result_type="expand",
            )
            view = pd.concat([df_full[["반", "번호", "성명", "희망유형"]], rec], axis=1)
            view["대상학교"] = df_full.apply(_target, axis=1)

            need = view[view["점검필요"] == "O"]
            unsure = view[view["제출"] == "확인필요"]

            c1, c2, c3 = st.columns(3)
            c1.metric("점검 대상", f"{len(need)}명")
            c2.metric("제출 불필요(일반고)", f"{len(view[view['제출'] == 'X'])}명")
            c3.metric("유형 확인 필요", f"{len(unsure)}명")

            if not unsure.empty:
                st.warning(f"⚠️ 희망유형이 비었거나 알 수 없어 판정 못한 학생 {len(unsure)}명 — 먼저 채워야 합니다.")
                st.dataframe(unsure[["반", "번호", "성명", "희망유형"]],
                             use_container_width=True, hide_index=True)

            st.subheader("반영학기별 점검 명단")
            for term in sorted(need["반영학기"].unique()):
                sub = need[need["반영학기"] == term]
                with st.expander(f"{term} 반영 — {len(sub)}명", expanded=True):
                    st.dataframe(
                        sub[["반", "번호", "성명", "희망유형", "대상학교", "출력유형"]]
                        .sort_values(["반", "번호"]),
                        use_container_width=True, hide_index=True,
                    )

            st.download_button(
                "⬇️ 점검 명단 CSV",
                data=need.to_csv(index=False).encode("utf-8-sig"),
                file_name=f"학생부_점검대상_{datetime.now():%Y%m%d}.csv",
                mime="text/csv",
            )


# ──────────────────────────────────────────
# TAB 5: 입시 진행 현황 (2026만)
# ──────────────────────────────────────────
# ──────────────────────────────────────────
# TAB 8: 데이터 검증 리포트
# ──────────────────────────────────────────
if tab7 is not None:
    with tab7:
        st.header("🩺 데이터 상태 (동기화·검증)")
        st.caption("입시_트래킹이 정상인지 한 화면에서 본다: 누락·중복·오류 → 품질 점수 → 분포(동기화 확인용).")

        if not df_full.empty:
            # 1. 누락된 정보 현황
            st.subheader("1️⃣ 누락된 정보 현황")

            missing_data = {}
            for col in ['반', '번호', '성명', '성별', '유형', '배정학교']:
                if col in df_full.columns:
                    missing_count = (df_full[col] == '').sum() + df_full[col].isna().sum()
                    missing_pct = (missing_count / len(df_full) * 100) if len(df_full) > 0 else 0
                    missing_data[col] = {'누락': missing_count, '비율(%)': round(missing_pct, 1)}

            # 최종 결과는 "_final_kind"로 판정 (pending이면 미입력)
            if "_final_kind" in df_full.columns:
                missing_count = (df_full["_final_kind"] == "pending").sum()
                missing_pct = (missing_count / len(df_full) * 100) if len(df_full) > 0 else 0
                missing_data['최종'] = {'누락': missing_count, '비율(%)': round(missing_pct, 1)}

            missing_df = pd.DataFrame(missing_data).T
            missing_df = missing_df[missing_df['누락'] > 0]  # 누락이 있는 것만

            if len(missing_df) > 0:
                st.warning(f"⚠️ {len(missing_df)}개 항목에 누락된 데이터가 있습니다.")
                st.dataframe(missing_df, use_container_width=True)

                # 누락된 학생 목록
                st.write("**누락된 학생 목록:**")
                for col in missing_df.index:
                    missing_students = df_full[df_full[col] == '']
                    if len(missing_students) > 0:
                        st.write(f"📌 **{col} 누락 ({len(missing_students)}명)**")
                        st.dataframe(
                            missing_students[['반', '번호', '성명']],
                            use_container_width=True,
                            hide_index=True
                        )
            else:
                st.success("✅ 누락된 데이터가 없습니다!")

            st.divider()

            # 2. 중복 확인
            st.subheader("2️⃣ 중복 데이터 확인")

            if '성명' in df_full.columns:
                duplicate_names = df_full[df_full.duplicated(subset=['성명'], keep=False)].sort_values('성명')
                if len(duplicate_names) > 0:
                    st.warning(f"⚠️ {len(duplicate_names) // 2}명의 중복된 학생이 있습니다.")
                    st.dataframe(
                        duplicate_names[['반', '번호', '성명', '유형']],
                        use_container_width=True,
                        hide_index=True
                    )
                else:
                    st.success("✅ 중복된 학생이 없습니다.")

            st.divider()

            # 3. 데이터 오류 감지
            st.subheader("3️⃣ 데이터 오류 감지")

            error_count = 0

            # 유형 오류
            if '유형' in df_full.columns:
                valid_types = ['영재고', '과학고', '예술고', '예술계고', '특성화고', '자사고', '외고', '국제고', '외고/국제고', '일반고', '비평준화고', '기타/대안']
                invalid_types = df_full[~df_full['유형'].isin(valid_types + [''])]
                if len(invalid_types) > 0:
                    st.error(f"❌ 유형 오류: {len(invalid_types)}명")
                    st.dataframe(
                        invalid_types[['반', '번호', '성명', '유형']],
                        use_container_width=True,
                        hide_index=True
                    )
                    error_count += len(invalid_types)

            # 최종 결과 확인 (오류가 아닌 미입력 확인)
            if "_final_kind" in df_full.columns:
                check_needed = df_full[df_full["_final_kind"] == "check"]
                if len(check_needed) > 0:
                    st.warning(f"⚠️ 확인 필요한 결과: {len(check_needed)}명 (읽을 수 없는 형식)")
                    st.dataframe(
                        check_needed[['반', '번호', '성명', '_final_label']],
                        use_container_width=True,
                        hide_index=True
                    )

            if error_count == 0:
                st.success("✅ 데이터 오류가 없습니다!")

            st.divider()

            # 4. 데이터 품질 점수
            st.subheader("4️⃣ 데이터 품질 점수")

            total_students = len(df_full)
            quality_checks = []

            checks = {
                '반 입력': ('반' in df_full.columns and (df_full['반'] != '').sum()),
                '번호 입력': ('번호' in df_full.columns and (df_full['번호'] != '').sum()),
                '성명 입력': ('성명' in df_full.columns and (df_full['성명'] != '').sum()),
                '유형 입력': ('유형' in df_full.columns and (df_full['유형'] != '').sum()),
                '최종 입력': ('_final_kind' in df_full.columns and (df_full['_final_kind'] != 'pending').sum()),
                '배정학교 입력': ('배정학교' in df_full.columns and (df_full['배정학교'] != '').sum()),
            }

            for check_name, filled_count in checks.items():
                if isinstance(filled_count, bool):
                    filled_count = total_students if filled_count else 0
                pct = (filled_count / total_students * 100) if total_students > 0 else 0
                quality_checks.append({'항목': check_name, '완성도(%)': round(pct, 1),
                                       '입력': f"{filled_count}/{total_students}"})

            quality_df = pd.DataFrame(quality_checks)
            overall_score = quality_df['완성도(%)'].mean()

            fig = px.bar(
                quality_df,
                x='항목',
                y='완성도(%)',
                title=f"데이터 품질 점수 (평균: {overall_score:.1f}%)",
                range_y=[0, 100],
                color='완성도(%)',
                color_continuous_scale=['#ff6b6b', '#ffd93d', '#6bcf7f'],
                text='입력'
            )
            st.plotly_chart(fig, use_container_width=True)

            # 품질 등급
            if overall_score >= 90:
                st.success(f"⭐⭐⭐ 매우 우수: {overall_score:.1f}%")
            elif overall_score >= 70:
                st.info(f"⭐⭐ 우수: {overall_score:.1f}%")
            elif overall_score >= 50:
                st.warning(f"⭐ 보통: {overall_score:.1f}%")
            else:
                st.error(f"❌ 부족: {overall_score:.1f}%")

        else:
            st.warning("⚠️ 데이터가 없습니다.")

        # 구 '동기화 상태' 탭의 분포 차트 (품질 평가·반영도 지표는 위 '데이터 품질 점수'와 같아 제거)
        if not df_full.empty:
            with st.expander("📈 현황 분포 (동기화 확인용)"):
                st.metric("📊 입시_트래킹", f"{len(df_full)}명", "총 학생 수")
                col_stat1, col_stat2, col_stat3 = st.columns(3)
                with col_stat1:
                    st.write("**지원 유형별 현황**")
                    if '유형' in df_full.columns:
                        st.bar_chart(df_full['유형'].value_counts())
                with col_stat2:
                    st.write("**최종 결과별 현황**")
                    if "_final_label" in df_full.columns:
                        final_stats = df_full['_final_label'].value_counts()
                        st.bar_chart(final_stats[~final_stats.index.isin(['지원중', ''])])
                with col_stat3:
                    st.write("**배정학교 타입별 현황**")
                    if '배정학교타입' in df_full.columns:
                        type_stats = df_full['배정학교타입'].value_counts()
                        st.bar_chart(type_stats[type_stats.index != ''])

# ──────────────────────────────────────────
# TAB 9: 필터·학교 분석 (필터링 분석 + 학교 분석)
# ──────────────────────────────────────────
if tab9 is not None:
    with tab9:
        st.header("🎓 필터·학교 분석")

        if not df_full.empty:
            st.subheader("🔍 필터 조건 선택")

            col_f1, col_f2, col_f3 = st.columns(3)

            with col_f1:
                selected_types = st.multiselect(
                    "지원 유형",
                    df_full['유형'].unique(),
                    default=df_full['유형'].unique(),
                    key="filter_type"
                )

            with col_f2:
                # 최종 결과 필터 (상세 라벨로 제공)
                if "_final_label" in df_full.columns:
                    final_options = [x for x in df_full['_final_label'].unique() if x and x != "지원중"]
                    selected_finals = st.multiselect(
                        "최종 결과",
                        final_options,
                        default=final_options[:3] if final_options else [],  # 최대 3개 기본선택
                        key="filter_final"
                    )
                    # 선택된 라벨에 해당하는 kind 찾기 (필터 적용용)
                    final_kinds_to_include = []
                    for label in selected_finals:
                        kinds = df_full[df_full['_final_label'] == label]['_final_kind'].unique()
                        final_kinds_to_include.extend(kinds)
                else:
                    selected_finals = []
                    final_kinds_to_include = []

            with col_f3:
                selected_classes = st.multiselect(
                    "반",
                    sorted(df_full['반'].unique()),
                    default=sorted(df_full['반'].unique()),
                    key="filter_class"
                )

            # 필터 적용
            type_filter = df_full['유형'].isin(selected_types) if '유형' in df_full.columns else pd.Series([True] * len(df_full))
            final_filter = df_full['_final_kind'].isin(final_kinds_to_include) if "_final_kind" in df_full.columns and final_kinds_to_include else pd.Series([True] * len(df_full))
            class_filter = df_full['반'].isin(selected_classes) if '반' in df_full.columns else pd.Series([True] * len(df_full))

            filtered_df = df_full[type_filter & final_filter & class_filter]

            st.divider()

            # 필터 결과 통계
            col_stat1, col_stat2, col_stat3, col_stat4 = st.columns(4)

            with col_stat1:
                st.metric("필터된 학생", len(filtered_df))

            with col_stat2:
                if "_final_kind" in filtered_df.columns:
                    passed = (filtered_df["_final_kind"] == "final").sum()
                    st.metric("합격자", passed)
                else:
                    st.metric("합격자", 0)

            with col_stat3:
                if len(filtered_df) > 0 and "_final_kind" in filtered_df.columns:
                    passed = (filtered_df["_final_kind"] == "final").sum()
                    pct = (passed / len(filtered_df) * 100) if len(filtered_df) > 0 else 0
                    st.metric("합격률", f"{pct:.1f}%")
                else:
                    st.metric("합격률", "0.0%")

            with col_stat4:
                if '배정학교' in filtered_df.columns:
                    school_count = (filtered_df['배정학교'] != '').sum()
                    st.metric("배정학교", school_count)
                else:
                    st.metric("배정학교", 0)

            st.divider()

            # 필터된 데이터 시각화
            col_viz1, col_viz2 = st.columns(2)

            with col_viz1:
                if '유형' in filtered_df.columns:
                    st.plotly_chart(_type_pie(_type_dist(filtered_df), "지원 유형 분포"), use_container_width=True, key="flt_type_pie")

            with col_viz2:
                if "_final_label" in filtered_df.columns:
                    final_dist = filtered_df['_final_label'].value_counts().reset_index()
                    final_dist.columns = ['결과', '인원']
                    final_dist = final_dist[final_dist['결과'].isin(['최종 합격', '1차 합격', '2차 합격', '예비', '포기', '불합격', '1차 불합격', '2차 불합격'])]

                    if len(final_dist) > 0:
                        fig = px.bar(
                            final_dist,
                            x='결과',
                            y='인원',
                            title="최종 결과 분포",
                            color='결과',
                        )
                        st.plotly_chart(fig, use_container_width=True)

            st.divider()

            # 필터된 학생 목록
            st.subheader("📋 필터된 학생 목록")

            display_cols = ['반', '번호', '성명', '성별', '유형', '지원학교', '_final_label', '1차', '2차', '최종']
            available_cols = [col for col in display_cols if col in filtered_df.columns]

            st.dataframe(
                filtered_df[available_cols].sort_values(['반', '번호']),
                use_container_width=True,
                hide_index=True
            )
        else:
            st.warning("⚠️ 데이터가 없습니다.")

# ──────────────────────────────────────────
# TAB 10: 학교 분석
# ──────────────────────────────────────────
if tab9 is not None:
    with tab9:
        st.divider()
        st.subheader("🎓 학교별 현황")

        # 2026 입시_트래킹에는 '배정학교' 열이 없다(최종배정 전) → 지원학교(최종배정>접수>희망)로 대체
        _sc = '배정학교' if '배정학교' in df_full.columns else '지원학교'
        if _sc == '지원학교':
            st.caption("2026은 최종 배정 전이라 지원학교(최종배정 > 후기 > 전기 > 영재고 접수 > 희망) 기준입니다.")

        if not df_full.empty and _sc in df_full.columns:
            # 학교 통계
            school_df = df_full[df_full[_sc] != ''].copy()
            school_df['배정학교'] = school_df[_sc]

            if len(school_df) > 0:
                school_stats = school_df.groupby('배정학교').agg({
                    '성명': 'count',
                }).rename(columns={'성명': '인원'})

                # 최종 합격자 포함 분석
                if "_final_kind" in school_df.columns:
                    school_stats['합격'] = school_df[school_df['_final_kind'] == 'final'].groupby('배정학교').size()
                    school_stats['합격'] = school_stats['합격'].fillna(0).astype(int)
                    school_stats['합격률(%)'] = (school_stats['합격'] / school_stats['인원'] * 100).round(1)

                school_stats = school_stats.sort_values('인원', ascending=False)

                st.subheader("📊 학교별 배정 현황")

                col_school1, col_school2 = st.columns(2)

                with col_school1:
                    st.write("**상위 10개 학교**")
                    fig = px.bar(
                        school_stats.head(10).reset_index(),
                        x='배정학교',
                        y='인원',
                        title="상위 10개 배정 학교",
                        color='인원'
                    )
                    st.plotly_chart(fig, use_container_width=True)

                with col_school2:
                    if '합격률(%)' in school_stats.columns:
                        st.write("**학교별 합격률**")
                        fig = px.bar(
                            school_stats[school_stats['합격'] > 0].reset_index(),
                            x='배정학교',
                            y='합격률(%)',
                            title="학교별 합격률 (합격자 있는 학교만)",
                            range_y=[0, 100],
                            color='합격률(%)',
                            color_continuous_scale=['#ff6b6b', '#ffd93d', '#6bcf7f']
                        )
                        st.plotly_chart(fig, use_container_width=True)

                st.divider()

                st.subheader("📋 학교별 상세 통계")
                st.dataframe(school_stats, use_container_width=True)

                st.divider()

                # 유형별 배정 학교
                st.subheader("🎯 지원 유형별 배정 학교")

                if '유형' in school_df.columns:
                    for school_type in sorted(school_df['유형'].unique()):
                        type_schools = school_df[school_df['유형'] == school_type]['배정학교'].value_counts().head(5)
                        if len(type_schools) > 0:
                            st.write(f"**{school_type}** → {', '.join(type_schools.index.tolist())}")

            else:
                st.info("ℹ️ 배정학교 정보가 없습니다.")
        else:
            st.warning("⚠️ 데이터가 없습니다.")

# ──────────────────────────────────────────
# TAB 11: 관리 도구 (모든 생성/동기화 기능)
# ──────────────────────────────────────────
with tab11:
    st.header("🔧 고입 관리 도구")
    st.markdown("설문지 응답 동기화 → 반별 시트 확인 → 아래 순서대로 실행하세요:")

    # Step 0: 설문지 → 반별 시트
    st.subheader("0️⃣ 설문지 응답 → 반별 시트 동기화")

    form_col1, form_col2 = st.columns([3, 1])
    with form_col1:
        st.caption("학생 설문지 응답을 301~314 반별 시트에 자동으로 반영합니다. 이미 입력된 셀은 덮어쓰지 않습니다.")
    with form_col2:
        form_dry_run = st.checkbox("미리보기 (dry-run)", value=True, key="form_sync_dry")

    if st.button("📥 설문지 → 반별 시트 동기화", use_container_width=True, key="tool_sync_form"):
        with st.spinner("설문지 응답 동기화 중..."):
            try:
                import subprocess
                cmd = [
                    VENV_PYTHON,
                    os.path.join(PROJECT_ROOT, "generators/sync_form_to_class_sheets.py"),
                ]
                if form_dry_run:
                    cmd.append("--dry-run")
                result = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
                if result.returncode == 0:
                    if form_dry_run:
                        st.info("🔍 DRY RUN 결과 (실제 변경 없음)")
                    else:
                        st.success("✅ 동기화 완료!")
                    st.code(result.stdout, language="text")
                else:
                    st.error(f"❌ 실패: {result.stderr}")
            except Exception as e:
                st.error(f"❌ 오류: {str(e)}")

    st.divider()

    # Step 1: 동기화
    col1, col2 = st.columns(2)
    with col1:
        st.subheader("1️⃣ 데이터 동기화")

        if st.button("🔄 유형 자동 동기화", use_container_width=True, key="tool_sync_type"):
            st.info("반별 시트 → 입시_트래킹 유형 자동 감지 (1회성)")
            with st.spinner("유형 자동 동기화 중..."):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        "Project_HighSchool_apply_Dashboard/generators/sync_type_to_tracking.py",
                        "2026",
                        "--apply-schema",
                        "--no-legacy-fill"
                    ], capture_output=True, text=True, timeout=60)
                    if result.returncode == 0:
                        st.success("✅ 유형 동기화 완료!")
                        st.code(result.stdout, language="text")
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    with col2:
        st.subheader("2️⃣ 시트 생성")

        if st.button("📋 최종 합불 시트 생성", use_container_width=True, key="tool_final_sheets"):
            st.info("입시_트래킹 → 전기고/후기고 최종 합불 자동 생성")
            with st.spinner("최종 합불 시트 생성 중..."):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        "Project_HighSchool_apply_Dashboard/generators/generate_final_sheets.py",
                        "2026"
                    ], capture_output=True, text=True, timeout=60)
                    if result.returncode == 0:
                        st.success("✅ 합불 시트 생성 완료!")
                        st.code(result.stdout, language="text")
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    st.divider()

    # Step 2: 대시보드 생성
    col3, col4 = st.columns(2)

    with col3:
        st.subheader("3️⃣ 대시보드 생성")

        st.warning("⚠️ 일회성 — 기존 📌 메인 탭(하이퍼링크·응답률) 전체 덮어씀")
        if st.button("📌 메인 대시보드 생성 [일회성]", use_container_width=True, key="tool_main_dashboard"):
            st.info("최초 1회 세팅 전용 — 이미 내용이 있으면 주의!")
            with st.spinner("메인 대시보드 생성 중..."):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        "Project_HighSchool_apply_Dashboard/generators/create_main_dashboard.py"
                    ], capture_output=True, text=True, timeout=60)
                    if result.returncode == 0:
                        st.success("✅ 메인 대시보드 생성 완료!")
                        st.code(result.stdout, language="text")
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    with col4:
        st.subheader("4️⃣ 진행 현황")

        if st.button("📊 입시 진행 현황 생성", use_container_width=True, key="tool_progress"):
            st.info("입시_트래킹 → 입시 진행 현황 시트 생성")
            with st.spinner("진행 현황 시트 생성 중..."):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        "Project_HighSchool_apply_Dashboard/generators/build_progress_from_tracking.py",
                        "2026"
                    ], capture_output=True, text=True, timeout=60)
                    if result.returncode == 0:
                        st.success("✅ 진행 현황 생성 완료!")
                        st.code(result.stdout, language="text")
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    st.divider()

    # Step 3: 리포트 생성
    col5, col6 = st.columns(2)

    with col5:
        st.subheader("5️⃣ 리포트 생성")

        if st.button("📄 진학현황 리포트 (HTML+Excel)", use_container_width=True, key="tool_report"):
            st.info("전기/후기고 진학현황 표형 리포트 생성")
            with st.spinner("리포트 생성 중..."):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        "Project_HighSchool_apply_Dashboard/generators/mokil_high_school_results_gen.py"
                    ], capture_output=True, text=True, timeout=60)
                    if result.returncode == 0:
                        st.success("✅ 리포트 생성 완료!")
                        st.code(result.stdout, language="text")
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    with col6:
        st.subheader("6️⃣ 심화 분석")

        if st.button("🎨 컬러리포트 생성 (워터폴)", use_container_width=True, key="tool_color_report"):
            st.info("전기/후기고 진행상황 컬러리포트 (배지/워터폴)")
            with st.spinner("컬러리포트 생성 중..."):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        "Project_HighSchool_apply_Dashboard/generators/generate_table.py",
                        "2026"
                    ], capture_output=True, text=True, timeout=60)
                    if result.returncode == 0:
                        st.success("✅ 컬러리포트 생성 완료!")
                        st.code(result.stdout, language="text")
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    st.divider()

    # Step 4: 심층 통계 분석
    st.subheader("7️⃣ 심층 통계 분석")
    st.markdown("⚠️ 최종 배정 결과 데이터가 필요합니다 (9월 이후)")

    col7, col8, col9 = st.columns(3)

    with col7:
        if st.button("📊 Step1: 데이터 전처리", use_container_width=True, key="analytics_step1"):
            st.info("배정 결과 → 학교별 경쟁률/만족도 분석\n(Step2_지망선호도_및_지역흐름.xlsx 생성)")
            with st.spinner("Step 1 실행 중... (약 10초)"):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        os.path.join(ANALYTICS_ROOT, "src/research_analytics.py")
                    ], capture_output=True, text=True, timeout=120, cwd=ANALYTICS_ROOT)
                    if result.returncode == 0:
                        st.success("✅ Step 1 완료!")
                        st.info(result.stdout)
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    with col8:
        if st.button("🔬 Step2: 통계 분석", use_container_width=True, key="analytics_step2"):
            st.info("군집화, 카이제곱 검정, 상관관계\n(Step3_학교유형화_및_통계검증.xlsx 생성)")
            with st.spinner("Step 2 실행 중... (약 5초)"):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        os.path.join(ANALYTICS_ROOT, "src/statistical_deep_research.py")
                    ], capture_output=True, text=True, timeout=120, cwd=ANALYTICS_ROOT)
                    if result.returncode == 0:
                        st.success("✅ Step 2 완료!")
                        st.info(result.stdout)
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    with col9:
        if st.button("📄 Step3: HTML 리포트", use_container_width=True, key="analytics_step3"):
            st.info("Step3 → HTML 대시보드 생성\n(output/Insight_Dashboard.html 생성)")
            with st.spinner("Step 3 실행 중... (약 3초)"):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        os.path.join(ANALYTICS_ROOT, "src/final_dashboard_generator.py")
                    ], capture_output=True, text=True, timeout=120, cwd=ANALYTICS_ROOT)
                    if result.returncode == 0:
                        st.success("✅ Step 3 완료!")
                        st.info(result.stdout)
                        st.info("💡 리포트 뷰어에서 생성된 HTML을 확인하세요")
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    # Step 4~6: 2026-03 작업분 — 위 Step1~3와 달리 헬퍼로 묶는다
    def _run_analytics(script, key, label, hint):
        if st.button(label, use_container_width=True, key=key):
            st.info(hint)
            with st.spinner(f"{label} 실행 중..."):
                import subprocess
                try:
                    r = subprocess.run(
                        [VENV_PYTHON, os.path.join(ANALYTICS_ROOT, "src", script)],
                        capture_output=True, text=True, timeout=600, cwd=ANALYTICS_ROOT,
                    )
                except Exception as e:
                    st.error(f"❌ 오류: {e}")
                    return
            if r.returncode == 0:
                st.success("✅ 완료! [심층 분석] 탭에서 확인하세요")
                st.info(r.stdout)
            else:
                st.error(f"❌ 실패: {r.stderr}")

    col10, col11, col12 = st.columns(3)
    with col10:
        _run_analytics("ml_prediction_engine.py", "analytics_step4",
                       "🤖 Step4: ML 합격예측",
                       "RF+GBM 앙상블, StratifiedKFold(5)\n(Step5_ML예측모델.xlsx 생성)")
    with col11:
        _run_analytics("yearwise_visualization.py", "analytics_step5",
                       "📅 Step5: 연도별 트렌드",
                       "연도 스냅샷 저장 + 누적 트렌드 차트 4종\n(output/yearwise_trends/)")
    with col12:
        _run_analytics("auto_report_generator.py", "analytics_step6",
                       "📑 Step6: 통합 리포트",
                       "Step1~5 + 차트를 단일 HTML로 통합\n(output/Comprehensive_Report_YYYYMMDD.html)")

    st.divider()

    # 📊 리포트 뷰어 섹션
    st.subheader("📊 생성된 리포트 뷰어")

    report_dir = "reports"
    if os.path.exists(report_dir):
        html_files = [f for f in os.listdir(report_dir) if f.endswith('.html') and not f.startswith('_')]
        excel_files = [f for f in os.listdir(report_dir) if f.endswith('.xlsx') and not f.startswith('_')]

        if html_files or excel_files:
            # 리포트 분류 (_legacy/ 폴더 파일은 이미 위에서 제외됨)
            early_reports   = sorted([f for f in html_files if '전기고' in f])
            late_reports    = sorted([f for f in html_files if '후기고' in f])
            special_reports = sorted([f for f in html_files if '특별전형' in f])
            other_reports   = sorted([f for f in html_files if f not in early_reports + late_reports + special_reports])

            # 탭 구성
            tab_early, tab_late, tab_special, tab_excel = st.tabs([
                f"🎯 전기고 ({len(early_reports)})",
                f"🍂 후기고 ({len(late_reports)})",
                f"🏷️ 특별전형 ({len(special_reports)})",
                f"📊 Excel ({len(excel_files)})"
            ])

            # ─── 전기고 리포트 탭 ───
            with tab_early:
                if early_reports:
                    # 다운로드 버튼 행
                    st.markdown("**📥 리포트 다운로드**")
                    cols = st.columns(len(early_reports))
                    for idx, report in enumerate(early_reports):
                        with cols[idx]:
                            report_path = os.path.join(report_dir, report)
                            with open(report_path, 'rb') as f:
                                st.download_button(
                                    label=f"⬇️ {report}",
                                    data=f.read(),
                                    file_name=report,
                                    mime="text/html",
                                    use_container_width=True,
                                    key=f"dl_early_{idx}"
                                )

                    st.divider()

                    # 리포트 선택 및 미리보기
                    st.markdown("**🔍 리포트 미리보기**")
                    selected_early = st.selectbox(
                        "보기를 원하는 리포트 선택",
                        early_reports,
                        key="select_early"
                    )

                    if selected_early:
                        report_path = os.path.join(report_dir, selected_early)
                        try:
                            with open(report_path, 'r', encoding='utf-8') as f:
                                html_content = f.read()

                            with st.expander(f"📄 {selected_early} 내용 보기 (클릭하여 펼치기)", expanded=False):
                                st.components.v1.html(html_content, height=700, scrolling=True)
                        except Exception as e:
                            st.error(f"파일 읽기 실패: {e}")
                else:
                    st.info("📄 전기고 리포트가 없습니다.\n[관리 도구]에서 생성하세요.")

            # ─── 후기고 리포트 탭 ───
            with tab_late:
                if late_reports:
                    # 다운로드 버튼 행
                    st.markdown("**📥 리포트 다운로드**")
                    cols = st.columns(len(late_reports))
                    for idx, report in enumerate(late_reports):
                        with cols[idx]:
                            report_path = os.path.join(report_dir, report)
                            with open(report_path, 'rb') as f:
                                st.download_button(
                                    label=f"⬇️ {report}",
                                    data=f.read(),
                                    file_name=report,
                                    mime="text/html",
                                    use_container_width=True,
                                    key=f"dl_late_{idx}"
                                )

                    st.divider()

                    # 리포트 선택 및 미리보기
                    st.markdown("**🔍 리포트 미리보기**")
                    selected_late = st.selectbox(
                        "보기를 원하는 리포트 선택",
                        late_reports,
                        key="select_late"
                    )

                    if selected_late:
                        report_path = os.path.join(report_dir, selected_late)
                        try:
                            with open(report_path, 'r', encoding='utf-8') as f:
                                html_content = f.read()

                            with st.expander(f"📄 {selected_late} 내용 보기 (클릭하여 펼치기)", expanded=False):
                                st.components.v1.html(html_content, height=700, scrolling=True)
                        except Exception as e:
                            st.error(f"파일 읽기 실패: {e}")
                else:
                    st.info("📄 후기고 리포트가 없습니다.\n[관리 도구]에서 생성하세요.")

            # ─── 특별전형 리포트 탭 ───
            with tab_special:
                if special_reports:
                    st.markdown("**📥 특별전형 현황 리포트 다운로드**")
                    cols = st.columns(len(special_reports))
                    for idx, report in enumerate(special_reports):
                        with cols[idx]:
                            report_path = os.path.join(report_dir, report)
                            with open(report_path, 'rb') as f:
                                st.download_button(
                                    label=f"⬇️ {report}",
                                    data=f.read(),
                                    file_name=report,
                                    mime="text/html",
                                    use_container_width=True,
                                    key=f"dl_special_{idx}"
                                )
                    st.divider()
                    selected_special = st.selectbox("보기를 원하는 리포트 선택", special_reports, key="select_special")
                    if selected_special:
                        report_path = os.path.join(report_dir, selected_special)
                        try:
                            with open(report_path, 'r', encoding='utf-8') as f:
                                html_content = f.read()
                            with st.expander(f"📄 {selected_special} 내용 보기", expanded=True):
                                st.components.v1.html(html_content, height=700, scrolling=True)
                        except Exception as e:
                            st.error(f"파일 읽기 실패: {e}")
                else:
                    st.info("🏷️ 특별전형 현황 리포트가 없습니다.\n[8️⃣ 특별전형 트래킹]에서 생성하세요.")

            # ─── Excel 파일 탭 ───
            with tab_excel:
                if excel_files:
                    st.markdown("**📥 Excel 파일 다운로드**")
                    cols = st.columns(min(3, len(excel_files)))
                    for idx, excel_file in enumerate(excel_files):
                        with cols[idx % 3]:
                            excel_path = os.path.join(report_dir, excel_file)
                            with open(excel_path, 'rb') as f:
                                st.download_button(
                                    label=f"📥 {excel_file}",
                                    data=f.read(),
                                    file_name=excel_file,
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    use_container_width=True,
                                    key=f"dl_excel_{idx}"
                                )
                else:
                    st.info("📊 Excel 파일이 없습니다.")

        else:
            st.info("📄 생성된 리포트가 없습니다.\n[관리 도구]에서 리포트를 생성하세요.")
    else:
        st.warning("⚠️ reports 폴더가 없습니다.")

    st.divider()

    # ── 특별전형 트래킹 ────────────────────────────────────────
    st.subheader("8️⃣ 특별전형 트래킹")
    st.caption(
        "사회통합전형 · 특례 · 보훈 · 쌍둥이 · 학폭 · 교직원자녀 · 장애 — "
        "반별 시트(301~314) 특별전형 컬럼 → **특별전형_트래킹** 시트 동기화 후 HTML 리포트 생성"
    )

    sp_col1, sp_col2 = st.columns(2)

    with sp_col1:
        if st.button("🔁 특별전형 동기화 (반별→트래킹)", use_container_width=True, key="tool_special_sync"):
            with st.spinner("특별전형_트래킹 시트 갱신 중..."):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        os.path.join(PROJECT_ROOT, "generators/sync_special_to_tracking.py"),
                        "2026"
                    ], capture_output=True, text=True, timeout=120)
                    if result.returncode == 0:
                        st.success("✅ 특별전형_트래킹 시트 갱신 완료!")
                        st.code(result.stdout, language="text")
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    with sp_col2:
        if st.button("📊 특별전형 현황 HTML 생성", use_container_width=True, key="tool_special_report"):
            with st.spinner("특별전형 HTML 리포트 생성 중..."):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        os.path.join(PROJECT_ROOT, "generators/generate_special_report.py"),
                        "2026"
                    ], capture_output=True, text=True, timeout=120)
                    if result.returncode == 0:
                        st.success("✅ 특별전형_현황.html 생성 완료!")
                        st.code(result.stdout, language="text")
                        # 다운로드 버튼
                        special_html_path = os.path.join("reports", "특별전형_현황.html")
                        if os.path.exists(special_html_path):
                            with open(special_html_path, "rb") as f:
                                st.download_button(
                                    label="⬇️ 특별전형_현황.html 다운로드",
                                    data=f.read(),
                                    file_name="특별전형_현황.html",
                                    mime="text/html",
                                    use_container_width=True,
                                    key="dl_special_report",
                                )
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    st.divider()

    # 추가 도구
    col7, col8 = st.columns(2)

    with col7:
        st.subheader("📊 카드 대시보드")

        if st.button("🎴 카드형 대시보드 생성", use_container_width=True, key="tool_card_dashboard"):
            st.info("합격/불합격 카드 대시보드 업데이트")
            with st.spinner("카드 대시보드 생성 중..."):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        "Project_HighSchool_apply_Dashboard/generators/generate_dashboard.py"
                    ], capture_output=True, text=True, timeout=60)
                    if result.returncode == 0:
                        st.success("✅ 카드 대시보드 생성 완료!")
                        st.code(result.stdout, language="text")
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

    with col8:
        st.subheader("🔍 심층 분석")

        if st.button("📈 심층 분석 실행", use_container_width=True, key="tool_analytics"):
            st.info("최종 배정 결과 통계 및 분석")
            with st.spinner("심층 분석 실행 중..."):
                try:
                    import subprocess
                    result = subprocess.run([
                        VENV_PYTHON,
                        "Project_HighSchool_apply_Analytics/src/advanced_analytics_engine.py"
                    ], capture_output=True, text=True, timeout=60)
                    if result.returncode == 0:
                        st.success("✅ 분석 완료!")
                        st.code(result.stdout, language="text")
                    else:
                        st.error(f"❌ 실패: {result.stderr}")
                except Exception as e:
                    st.error(f"❌ 오류: {str(e)}")

# ──────────────────────────────────────────
# TAB 5: 학생 조회
# ──────────────────────────────────────────
if tab5 is not None:
    with tab5:
        st.header("🔍 학생 조회")

        if not df_full.empty and '성명' in df_full.columns:
            search_name = st.text_input("📝 학생 이름 검색", placeholder="예: 강은서")

            if search_name:
                # 조기졸업(2학년)도 검색은 되되 '2학년(조기졸업)' 표시를 붙인다
                results = pd.concat([df_full, df_early])
                results = results[results['성명'].str.contains(search_name, na=False)]

                if len(results) > 0:
                    st.success(f"✅ {len(results)}명의 학생을 찾았습니다.")

                    for idx, (_, student) in enumerate(results.iterrows(), 1):
                        with st.container():
                            if student.get('조기졸업여부') == 'O':
                                st.caption("🎓 2학년(조기졸업) — 3학년 집계에 포함되지 않음")
                            col1, col2, col3, col4 = st.columns(4)

                            with col1:
                                st.metric("반", student.get('반', '-'))
                            with col2:
                                st.metric("번호", student.get('번호', '-'))
                            with col3:
                                st.metric("성별", student.get('성별', '-'))
                            with col4:
                                st.metric("지원유형", student.get('유형', '-'))

                            st.markdown("---")

                            # 상세 정보
                            col_a, col_b, col_c, col_d = st.columns(4)

                            with col_a:
                                st.write("**1차**")
                                st.write(student.get('1차', '-'))

                            with col_b:
                                st.write("**2차**")
                                st.write(student.get('2차', '-'))

                            with col_c:
                                st.write("**최종**")
                                final = student.get('최종', '-')
                                if final == '합격':
                                    st.success(final)
                                elif final == '불합격':
                                    st.error(final)
                                else:
                                    st.write(final)

                            with col_d:
                                st.write("**배정학교**")
                                st.write(student.get('배정학교', '-'))

                            st.write(f"**비고**: {student.get('비고', '-')}")
                            st.divider()
                else:
                    st.warning("❌ 검색 결과가 없습니다.")
            else:
                st.info("💡 학생 이름을 입력하여 검색하세요.")
        else:
            st.warning("⚠️ 데이터가 없습니다.")

# ──────────────────────────────────────────
# TAB 6: 반별 현황
# ──────────────────────────────────────────
if tab6 is not None:
    with tab6:
        st.header("📊 반별 진학 현황")

        if not df_full.empty and '반' in df_full.columns:
            classes = sorted(df_full['반'].dropna().unique())

            selected_class = st.selectbox(
                "반 선택",
                classes,
                format_func=lambda x: f"{x}반"
            )

            # 선택된 반의 데이터
            class_df = df_full[df_full['반'] == selected_class]

            col1, col2, col3, col4 = st.columns(4)

            with col1:
                st.metric("👥 전체 학생", len(class_df))

            with col2:
                if "_final_kind" in class_df.columns:
                    passed = (class_df["_final_kind"] == "final").sum()
                    st.metric("🎉 합격자", passed)
                else:
                    st.metric("🎉 합격자", 0)

            with col3:
                if '유형' in class_df.columns:
                    early = len(class_df[class_df['유형'].isin(['과학고', '예술계고', '특성화고', '영재고'])])
                    st.metric("🔵 전기고", early)
                else:
                    st.metric("🔵 전기고", 0)

            with col4:
                if '유형' in class_df.columns:
                    late = len(class_df[class_df['유형'].isin(['자사고', '외고/국제고', '일반고'])])
                    st.metric("🟠 후기고", late)
                else:
                    st.metric("🟠 후기고", 0)

            st.divider()

            # 지원 유형별 분포
            col_chart1, col_chart2 = st.columns(2)

            with col_chart1:
                if '유형' in class_df.columns and not class_df['유형'].isna().all():
                    st.plotly_chart(_type_pie(_type_dist(class_df), f"{selected_class}반 지원 유형 분포"), use_container_width=True)

            with col_chart2:
                if "_final_label" in class_df.columns:
                    final_dist = class_df['_final_label'].value_counts().reset_index()
                    final_dist.columns = ['최종결과', '인원']
                    final_dist = final_dist[final_dist['최종결과'].isin(['최종 합격', '1차 합격', '2차 합격', '예비', '포기', '불합격', '1차 불합격', '2차 불합격'])]

                    if not final_dist.empty:
                        fig = px.bar(
                            final_dist,
                            x='최종결과',
                            y='인원',
                            title=f"{selected_class}반 최종 결과",
                            color='최종결과'
                        )
                        st.plotly_chart(fig, use_container_width=True)

            st.divider()

            # 반별 학생 목록
            st.subheader("📋 학생 목록")

            display_cols = ['번호', '성명', '성별', '유형', '1차', '2차', '최종', '배정학교']
            available_cols = [col for col in display_cols if col in class_df.columns]

            st.dataframe(
                class_df[available_cols].sort_values('번호'),
                use_container_width=True,
                hide_index=True
            )
        else:
            st.warning("⚠️ 데이터가 없습니다.")

# ──────────────────────────────────────────
# TAB 7: 동기화 상태
# ──────────────────────────────────────────
# ──────────────────────────────────────────
# TAB 8: 입시 진행 현황 (기존)
# ──────────────────────────────────────────
if tab_progress is not None:
    with tab_progress:
        st.header("📋 입시 진행 현황 (기준: 희망 + 시기 슬롯)")

        progress_df = load_2026_progress_data()

        if not progress_df.empty:
            # 헬퍼: 시기 슬롯 nonempty 체크
            def slot_nonempty(row):
                return any(str(row.get(col, '')).strip() for col in ['영재고', '전기', '후기'])

            # 헬퍼: 슬롯이 "최종합" 결과를 포함하는지 체크
            def has_final_pass(row):
                for col in ['영재고', '전기', '후기']:
                    cell = str(row.get(col, '')).strip()
                    if cell.endswith('최종합'):
                        return True
                return False

            # 데이터 정제
            progress_df['희망유형'] = progress_df.get('희망유형', '')
            progress_df['비고'] = progress_df.get('비고', '')
            progress_df['최종배정'] = progress_df.get('최종배정', '')

            # 통계
            col1, col2, col3, col4 = st.columns(4)

            total = len(progress_df)
            received = progress_df.apply(slot_nonempty, axis=1).sum()
            final_pass = progress_df.apply(has_final_pass, axis=1).sum()
            assigned = (progress_df['최종배정'] != '').sum()

            with col1:
                st.metric("📊 총 인원", f"{total}명", "")

            with col2:
                st.metric("📬 접수 진행", f"{received}명", f"{(received/total*100):.1f}%" if total > 0 else "")

            with col3:
                st.metric("🎉 최종합", f"{final_pass}명", f"{(final_pass/total*100):.1f}%" if total > 0 else "")

            with col4:
                st.metric("✅ 배정 완료", f"{assigned}명", f"{(assigned/total*100):.1f}%" if total > 0 else "")

            st.divider()

            # 희망유형 분포 & 진행 단계 분포
            col1, col2 = st.columns(2)

            with col1:
                if '희망유형' in progress_df.columns:
                    type_dist = progress_df[progress_df['희망유형'] != '']['희망유형'].value_counts().reset_index()
                    type_dist.columns = ['희망유형', '인원']

                    fig = px.pie(
                        type_dist,
                        values='인원',
                        names='희망유형',
                        title="희망유형 분포"
                    )
                    st.plotly_chart(fig, use_container_width=True)

            with col2:
                if '비고' in progress_df.columns:
                    status_dist = progress_df[progress_df['비고'] != '']['비고'].value_counts().reset_index()
                    status_dist.columns = ['진행상태', '인원']

                    if not status_dist.empty:
                        fig = px.bar(
                            status_dist,
                            x='진행상태',
                            y='인원',
                            title="진행 단계 분포"
                        )
                        st.plotly_chart(fig, use_container_width=True)

            st.divider()

            # 희망유형별 상세 통계
            st.subheader("📈 희망유형별 상세 통계")

            if '희망유형' in progress_df.columns:
                type_stats = progress_df.groupby('희망유형').agg({
                    '성명': 'count',
                }).rename(columns={'성명': '총인원'})

                type_stats['접수'] = progress_df.groupby('희망유형').apply(
                    lambda grp: grp.apply(slot_nonempty, axis=1).sum()
                )
                type_stats['최종합'] = progress_df.groupby('희망유형').apply(
                    lambda grp: grp.apply(has_final_pass, axis=1).sum()
                )
                type_stats['배정'] = progress_df.groupby('희망유형').apply(
                    lambda grp: (grp['최종배정'] != '').sum()
                )

                st.dataframe(type_stats, use_container_width=True)

            st.divider()

            # 상세 데이터 테이블
            st.subheader("📋 전체 지원 현황")

            # 표시할 컬럼 선택
            display_cols = ['학년', '반', '번호', '성명', '성별', '희망유형', '영재고', '전기', '후기', '최종배정', '비고']
            available_cols = [col for col in display_cols if col in progress_df.columns]

            st.dataframe(
                progress_df[available_cols].sort_values([c for c in ['학년', '반', '번호'] if c in available_cols], ascending=[c != '학년' for c in ['학년', '반', '번호'] if c in available_cols]),
                use_container_width=True,
                hide_index=True
            )
        else:
            st.warning("⚠️ 입시 진행 현황 데이터가 없습니다.")
            st.info("""
            입시 진행 현황 시트를 생성하려면:
            ```bash
            python generators/build_progress_from_tracking.py 2026
            ```
            """)

# ──────────────────────────────────────────
# 하단 다운로드 영역
# ──────────────────────────────────────────
st.divider()
st.subheader("📥 데이터 다운로드")

col1, col2, col3 = st.columns(3)

with col1:
    if st.button("📊 데이터 (Excel)", use_container_width=True):
        if not df.empty:
            # Excel 파일 생성
            output = BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='전체')
                
                if '유형' in df.columns:
                    early_types = ['과학고', '예술계고', '특성화고', '영재고']
                    early_df = df[df['유형'].isin(early_types)]
                    if not early_df.empty:
                        early_df.to_excel(writer, index=False, sheet_name='전기고')
                    
                    late_types = ['자사고', '외고/국제고', '일반고', '비평준화고', '기타/대안']
                    late_df = df[df['유형'].isin(late_types)]
                    if not late_df.empty:
                        late_df.to_excel(writer, index=False, sheet_name='후기고')
            
            output.seek(0)
            st.download_button(
                label="💾 다운로드 (Excel)",
                data=output.getvalue(),
                file_name=f"고입현황_{data_year.split()[0]}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

with col2:
    if st.button("🔄 데이터 새로고침", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

with col3:
    st.markdown(f"**데이터 연도:** {data_year}")
