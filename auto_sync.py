#!/usr/bin/env python3
"""
고입 진학현황 자동 동기화 & 알림 시스템

cron (매일 08:00 / 16:00) 또는 수동 실행:
  $WORKSPACE_DIR/unified_venv/bin/python auto_sync.py [--force] [--dry-run]

단계:
  1. 설문지 → 반별 시트 동기화 (sync_form_to_class_sheets)
  2. 반별 → 입시_트래킹 유형 동기화 (sync_type_to_tracking)
  3. 트래킹 → 진행현황 시트 갱신 (build_progress_from_tracking)
  4. 스냅샷 비교 → 변경 감지
  5. Telegram 알림 (변경 있을 때 또는 --force)
"""

import sys
import os
import base64
import json
import subprocess
import hashlib
import time
from datetime import datetime
from pathlib import Path

# ── 경로 설정 ────────────────────────────────────────────────────────────────
WORKSPACE_ROOT = Path(os.getenv("WORKSPACE_DIR", os.path.expanduser("~/projects")))
PROJECT_DIR = WORKSPACE_ROOT / "Project_HighSchool_apply_Dashboard"
GENERATORS_DIR = PROJECT_DIR / "generators"
SNAPSHOT_FILE = PROJECT_DIR / ".auto_sync_snapshot.json"
LOG_FILE = PROJECT_DIR / "logs" / "auto_sync.log"
VENV_PYTHON = str(WORKSPACE_ROOT / "unified_venv/bin/python")
ENV_FILE = WORKSPACE_ROOT / ".secrets" / ".env"


def load_env_file(path: Path):
    if not path.exists():
        return

    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip("\"'")
        os.environ.setdefault(key, value)


load_env_file(ENV_FILE)

# ── Telegram ─────────────────────────────────────────────────────────────────
# 이 워크스테이션은 api.telegram.org로 직접 나가지 못한다. 발송은 항상
# mh_bot(Tailscale)을 거친다 — 봇 운영 호스트가 거기고 토큰도 거기 있다.
MHBOT_HOST = "mh_bot@100.103.20.9"

# 원격이 자기 .env를 읽어 보낸다. 토큰이 네트워크를 건너지도, 원격 프로세스
# 목록에 뜨지도 않는다. 본문은 stdin으로 받는다.
_REMOTE_PROG = r"""
import json, os, sys, urllib.error, urllib.request
tok, chat = os.getenv("ATTENDANCE_TELEGRAM_TOKEN"), os.getenv("ATTENDANCE_TELEGRAM_CHAT_ID")
if not tok or not chat:
    sys.exit("자격증명 없음: mh_bot의 ~/projects/.secrets/.env 확인")
body = json.dumps({"chat_id": chat, "text": sys.stdin.read(),
                   "parse_mode": "HTML"}).encode()
req = urllib.request.Request("https://api.telegram.org/bot%s/sendMessage" % tok,
                             data=body, headers={"Content-Type": "application/json"})
try:
    with urllib.request.urlopen(req, timeout=15) as r:
        if not json.load(r).get("ok"):
            sys.exit("Telegram이 거부함")
except urllib.error.HTTPError as e:
    sys.exit("HTTP %s: %s" % (e.code, e.read()[:200].decode("utf-8", "replace")))
"""

# ── Google Sheets ─────────────────────────────────────────────────────────────
SERVICE_KEY = str(WORKSPACE_ROOT / ".secrets/service_key.json")
SPREADSHEET_ID_2026 = "14VeC3Dxj0Ou5-ddWTwfzktuWfB0Eoz_2CcDwNZPVEH0"


def log(msg: str):
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{ts}] {msg}"
    print(line)
    LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(line + "\n")


def send_telegram(text: str) -> bool:
    """mh_bot을 거쳐 Telegram으로 보낸다. 실제 성공 여부를 돌려준다.

    프로그램도 본문도 base64로 넘긴다 — 따옴표·줄바꿈·한글이 셸을 거치며
    깨지지 않는다. ssh의 stdin은 본문 전용이라 프로그램은 인자로 준다.
    """
    prog = base64.b64encode(_REMOTE_PROG.encode()).decode()
    remote = ('set -a; . "$HOME/projects/.secrets/.env" 2>/dev/null; set +a; '
              f'python3 -c "$(echo {prog} | base64 -d)"')
    try:
        r = subprocess.run(
            ["ssh", "-o", "BatchMode=yes", "-o", "ConnectTimeout=8", MHBOT_HOST, remote],
            input=text, capture_output=True, text=True, timeout=60,
        )
    except Exception as e:
        log(f"  Telegram 실패 (mh_bot 접속): {e}")
        return False
    if r.returncode != 0:
        log(f"  Telegram 실패: {(r.stderr or r.stdout).strip()[-200:]}")
        return False
    return True


def is_quota_error(text: str) -> bool:
    return "Quota exceeded" in text or "APIError: [429]" in text


def run_script(script_path: Path, args: list[str] = None, dry_run: bool = False) -> tuple[bool, str]:
    """스크립트 실행 → (성공 여부, 출력)"""
    cmd = [VENV_PYTHON, str(script_path)] + (args or [])
    if dry_run:
        log(f"  [DRY-RUN] {' '.join(cmd)}")
        return True, "[dry-run]"

    last_output = ""
    for attempt in range(1, 3):
        try:
            result = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=120,
                cwd=str(GENERATORS_DIR),
            )
            output = result.stdout + result.stderr
            last_output = output
            if result.returncode == 0:
                return True, output

            if attempt == 1 and is_quota_error(output):
                log("  Google Sheets 읽기 쿼터 초과 — 65초 대기 후 1회 재시도")
                time.sleep(65)
                continue

            log(f"  FAIL (rc={result.returncode}): {output[-500:]}")
            return False, output
        except subprocess.TimeoutExpired:
            last_output = "Timeout (120s)"
            return False, last_output
        except Exception as e:
            last_output = str(e)
            if attempt == 1 and is_quota_error(last_output):
                log("  Google Sheets 읽기 쿼터 초과 — 65초 대기 후 1회 재시도")
                time.sleep(65)
                continue
            return False, last_output

    return False, last_output


SPECIAL_NAMES = ["사회통합전형", "특례", "보훈", "쌍둥이", "학폭", "교직원자녀", "장애", "다자녀(3인+)"]


def _col(header: list[str], *names: str, default: int | None = None) -> int | None:
    for name in names:
        if name in header:
            return header.index(name)
    return default


def _get(row: list[str], idx: int | None) -> str:
    return row[idx].strip() if idx is not None and idx < len(row) else ""


def _preferred_col(header: list[str], primary: str, fallback: str) -> int | None:
    return _col(header, primary, fallback)


def fetch_sync_data() -> tuple[object, dict[str, object], list[list[str]], list[list[str]]]:
    """후반 단계에서 공유할 시트 데이터를 한 번만 읽는다."""
    import gspread
    from google.oauth2.service_account import Credentials

    creds = Credentials.from_service_account_file(
        SERVICE_KEY,
        scopes=[
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive",
        ],
    )
    gc = gspread.authorize(creds)
    ss = gc.open_by_key(SPREADSHEET_ID_2026)
    worksheets = {ws.title: ws for ws in ss.worksheets()}

    tracking = worksheets["입시_트래킹"]
    tracking_rows = tracking.get_all_values()

    special_rows: list[list[str]] = []
    special = worksheets.get("특별전형_트래킹")
    if special is not None:
        special_rows = special.get_all_values()

    return ss, worksheets, tracking_rows, special_rows


def fetch_sync_data_with_retry() -> tuple[object, dict[str, object], list[list[str]], list[list[str]]]:
    last_error: Exception | None = None
    for attempt in range(1, 3):
        try:
            return fetch_sync_data()
        except Exception as e:
            last_error = e
            if attempt == 1 and is_quota_error(str(e)):
                log("  공유 데이터 읽기 쿼터 초과 — 65초 대기 후 1회 재시도")
                time.sleep(65)
                continue
            raise

    raise last_error or RuntimeError("공유 데이터 로드 실패")


def build_progress_rows(tracking_rows: list[list[str]]) -> list[list[str]]:
    """입시_트래킹에서 진행현황 10-col 행 생성 (slot-based format).

    포맷: 반/번호/성명/성별/희망유형/영재고/전기/후기/최종배정/비고
    - 희망유형이 없거나 모든 slot 비어있으면 행 제외
    - 각 slot cell = "학교 결과".strip()
    - 비고 = 데이터상태
    """
    if not tracking_rows:
        return [["반", "번호", "성명", "성별", "희망유형", "영재고", "전기", "후기", "최종배정", "비고"]]

    header = tracking_rows[0]
    c_cls = _col(header, "반", default=0)
    c_num = _col(header, "번호", default=1)
    c_name = _col(header, "성명", "이름", default=2)
    c_gender = _col(header, "성별", default=3)
    c_hope_type = _col(header, "희망유형")
    c_gifted_school = _col(header, "영재고_접수")
    c_gifted_result = _col(header, "영재고_결과")
    c_early_school = _col(header, "전기_접수학교")
    c_late_school = _col(header, "후기_접수학교")
    c_early_result = _col(header, "전기_결과")
    c_late_result = _col(header, "후기_결과")
    c_final_assign = _col(header, "최종배정학교")
    c_data_status = _col(header, "데이터상태")

    progress_rows = [["반", "번호", "성명", "성별", "희망유형", "영재고", "전기", "후기", "최종배정", "비고"]]

    def slot_cell(school_col: int | None, result_col: int | None, row: list[str]) -> str:
        """Slot cell = "학교 결과".strip()"""
        school = _get(row, school_col)
        result = _get(row, result_col)
        return f"{school} {result}".strip()

    for row in tracking_rows[1:]:
        if not _get(row, c_name):
            continue

        hope_type = _get(row, c_hope_type)
        gifted = slot_cell(c_gifted_school, c_gifted_result, row)
        early = slot_cell(c_early_school, c_early_result, row)
        late = slot_cell(c_late_school, c_late_result, row)
        assigned = _get(row, c_final_assign)

        # 희망유형 또는 어떤 slot이라도 비어있지 않으면 포함
        if not (hope_type or gifted or early or late or assigned):
            continue

        progress_rows.append([
            _get(row, c_cls),
            _get(row, c_num),
            _get(row, c_name),
            _get(row, c_gender),
            hope_type,
            gifted,
            early,
            late,
            assigned,
            _get(row, c_data_status),
        ])

    return progress_rows


def update_progress_sheet(ss, worksheets: dict[str, object], progress_rows: list[list[str]]) -> None:
    import gspread

    try:
        progress = worksheets.get("입시 진행 현황") or ss.worksheet("입시 진행 현황")
        progress.clear()
    except gspread.exceptions.WorksheetNotFound:
        progress = ss.add_worksheet("입시 진행 현황", rows=5000, cols=10)

    progress.update(values=progress_rows, range_name="A1")


def generate_dashboard_reports(students: list[dict], year: str = "2026") -> int:
    """카드 대시보드 3종. students는 generate_dashboard.fetch_from_tracking 결과다.

    예전에는 이 파일이 트래킹 행을 직접 학생으로 변환했다. 그 변환기는 옛 결과
    코드("최종합")를 부분일치로 찾고 영재고_결과를 보지 않아 합격자를 전원
    놓쳤고, 학생당 한 장만 만들어 영재고 불합격 후 전기고에 접수한 학생의
    두 번째 카드가 사라졌다. 수집·판정은 generate_table 하나만 쓴다.
    """
    sys.path.insert(0, str(GENERATORS_DIR))
    import generate_dashboard

    if not students:
        return 0

    early = [s for s in students if s["type"] in generate_dashboard.EARLY_TYPES]
    late = [s for s in students if s["type"] in generate_dashboard.LATE_TYPES]
    out = lambda name: str(Path(generate_dashboard.OUTPUT_DIR) / name)

    count = 0
    if early:
        generate_dashboard.generate_html(early, f"{year} 전기고 지원 현황", out("전기고_현황.html"), year)
        count += 1
    if late:
        generate_dashboard.generate_html(late, f"{year} 후기고 지원 현황", out("후기고_현황.html"), year)
        count += 1
    generate_dashboard.generate_html(students, f"{year} 전체 진학 현황", out("전체_현황.html"), year)
    count += 1
    return count


def open_report_page() -> bool:
    """전체 현황 HTML을 기본 보고서로 연다."""
    import webbrowser

    report_path = (PROJECT_DIR / "reports" / "전체_현황.html").resolve()
    if not report_path.exists():
        return False

    url = f"file://{report_path}"
    if webbrowser.open(url):
        return True

    openers = [
        ["xdg-open", str(report_path)],
        ["gio", "open", str(report_path)],
        ["firefox", str(report_path)],
    ]
    for cmd in openers:
        try:
            subprocess.Popen(
                cmd,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                start_new_session=True,
            )
            return True
        except FileNotFoundError:
            continue
        except Exception:
            continue

    return False


def special_report_students_from_rows(
    special_rows: list[list[str]],
    tracking_rows: list[list[str]],
) -> list[dict[str, object]]:
    sys.path.insert(0, str(GENERATORS_DIR))
    import generate_special_report

    if not special_rows:
        return []

    special_header = special_rows[0]
    c_cls = _col(special_header, "반", default=0)
    c_num = _col(special_header, "번호", default=1)
    c_name = _col(special_header, "이름", "성명", default=2)
    c_gender = _col(special_header, "성별", default=3)

    special_data = {}
    for row in special_rows[1:]:
        if not _get(row, c_name):
            continue

        cats = []
        for cat in SPECIAL_NAMES:
            ci = _col(special_header, cat)
            if ci is not None and _get(row, ci).upper() == "O":
                cats.append(cat)

        key = (_get(row, c_cls), _get(row, c_num))
        special_data[key] = {
            "cls": _get(row, c_cls),
            "num": _get(row, c_num),
            "name": _get(row, c_name),
            "gender": _get(row, c_gender),
            "cats": cats,
        }

    tracking_map = {}
    if tracking_rows:
        header = tracking_rows[0]
        tc_cls = _col(header, "반", default=0)
        tc_num = _col(header, "번호", default=1)
        tc_hope_type = _col(header, "희망유형")
        tc_legacy_type = _col(header, "유형")
        tc_gifted_school = _col(header, "영재고_접수")
        tc_early_school = _col(header, "전기_접수학교")
        tc_late_school = _col(header, "후기_접수학교")
        tc_final_assign = _col(header, "최종배정학교")
        tc_hope_school = _col(header, "희망학교")
        tc_legacy_school = _col(header, "지원학교")
        tc_status = _col(header, "최종")  # Legacy status column for special report rendering
        for row in tracking_rows[1:]:
            key = (_get(row, tc_cls), _get(row, tc_num))
            if not key[1]:
                continue
            # Type: 희망유형 > 유형(legacy)
            type_val = _get(row, tc_hope_type) or _get(row, tc_legacy_type)
            # School cascade: 최종배정 > 후기 > 전기 > 영재고 > 희망 > 지원
            school_val = (
                _get(row, tc_final_assign)
                or _get(row, tc_late_school)
                or _get(row, tc_early_school)
                or _get(row, tc_gifted_school)
                or _get(row, tc_hope_school)
                or _get(row, tc_legacy_school)
            )
            tracking_map[key] = {
                "type": type_val,
                "school": school_val,
                "status": _get(row, tc_status),  # For HTML rendering
            }

    students = []
    for key, sp in special_data.items():
        tr = tracking_map.get(key, {})
        type_val = str(tr.get("type", ""))
        students.append({
            **sp,
            "type": type_val,
            "school": tr.get("school", ""),
            "status": tr.get("status", ""),
            "group": generate_special_report.school_group(type_val),
        })

    return students


def generate_special_report_from_rows(
    special_rows: list[list[str]],
    tracking_rows: list[list[str]],
    year: str = "2026",
) -> bool:
    sys.path.insert(0, str(GENERATORS_DIR))
    import generate_special_report

    students = special_report_students_from_rows(special_rows, tracking_rows)
    if not students:
        return False

    out = Path(generate_special_report.OUTPUT_DIR) / "특별전형_현황.html"
    generate_special_report.generate_html(students, year, str(out))
    return True


def _split_early(header: list[str], rows: list[list[str]]):
    """(3학년 행, 조기졸업 2학년 행). 조기졸업은 3학년 집계에 섞지 않고 따로 센다."""
    col = _col(header, "조기졸업여부")
    early = [r for r in rows if _get(r, col).upper() in ("O", "○", "예", "1", "TRUE")]
    ids = {id(r) for r in early}
    return [r for r in rows if id(r) not in ids], early


def snapshot_from_rows(
    tracking_rows: list[list[str]],
    special_rows: list[list[str]] | None = None,
) -> dict:
    if not tracking_rows:
        return {}

    header = tracking_rows[0]
    data_rows, early_rows = _split_early(
        header, [r for r in tracking_rows[1:] if any(c.strip() for c in r)])
    type_col = _preferred_col(header, "희망유형", "유형")
    # 배정확정은 진학부가 입력하는 최종배정학교만 인정 — 희망값 fallback 금지
    school_col = _col(header, "최종배정학교")

    # 시기 슬롯 — 접수·합불은 여기에만 있다. 희망유형만 세면 "확정 0명"이 계속 나온다.
    from generate_table import result_status, display_school

    slots = [(_col(header, sc), _col(header, rc)) for sc, rc in
             (("후기_접수학교", "후기_결과"), ("전기_접수학교", "전기_결과"),
              ("영재고_접수", "영재고_결과"))]
    name_col = _col(header, "성명", "이름", default=2)
    cls_col = _col(header, "반", default=0)

    type_counts: dict[str, int] = {}
    decided = 0
    applied = 0
    passed: list[str] = []
    failed = 0
    for row in data_rows:
        if type_col is not None:
            t = _get(row, type_col)
            if t:
                type_counts[t] = type_counts.get(t, 0) + 1
        if school_col is not None and _get(row, school_col):
            decided += 1

        # 접수한 전형마다 센다 — 영재고 떨어지고 전기고에 낸 학생은 두 건이다.
        for sc, rc in slots:
            school = _get(row, sc) if sc is not None else ""
            raw = _get(row, rc) if rc is not None else ""
            if not school and not raw:
                continue
            if school:
                applied += 1
            _label, kind = result_status(raw)
            if kind in ("final", "assigned"):
                cls_raw = _get(row, cls_col)
                passed.append((int(cls_raw) if cls_raw.isdigit() else 99,
                               _get(row, name_col),
                               f"{cls_raw}반 {_get(row, name_col)} "
                               f"{display_school(school) if school else ''}".strip()))
            elif kind in ("fail", "giveup"):
                failed += 1

    # 조기졸업(2학년)은 위 3학년 숫자에 넣지 않고 접수 건별 한 줄로만 남긴다.
    early_lines: list[str] = []
    grade_col = _col(header, "학년")
    for row in early_rows:
        for sc, rc in slots:
            school = _get(row, sc) if sc is not None else ""
            raw = _get(row, rc) if rc is not None else ""
            if not school and not raw:
                continue
            label, _kind = result_status(raw)
            early_lines.append(
                f"{_get(row, grade_col) or '2'}학년 {_get(row, cls_col)}반 {_get(row, name_col)} "
                f"{display_school(school) if school else ''} — {label}".replace("  ", " "))

    special_counts: dict[str, int] = {}
    if special_rows:
        sheader = special_rows[0]
        for name in SPECIAL_NAMES:
            col = _col(sheader, name)
            if col is not None:
                cnt = sum(1 for row in special_rows[1:] if _get(row, col) == "O")
                if cnt:
                    special_counts[name] = cnt

    return {
        "total": len(data_rows),
        "decided": decided,
        "applied": applied,
        "no_hope": len(data_rows) - sum(type_counts.values()),
        "passed": [line for _c, _n, line in sorted(passed)],
        "failed": failed,
        "early_count": len(early_rows),
        "early": early_lines,
        "types": type_counts,
        "special": special_counts,
        "hash": hashlib.md5(str(tracking_rows).encode()).hexdigest(),
        "timestamp": datetime.now().isoformat(),
    }


def fetch_tracking_snapshot() -> dict:
    """입시_트래킹 + 특별전형_트래킹 시트 현황 스냅샷"""
    try:
        import gspread
        from google.oauth2.service_account import Credentials

        creds = Credentials.from_service_account_file(
            SERVICE_KEY,
            scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"],
        )
        gc = gspread.authorize(creds)
        ss = gc.open_by_key(SPREADSHEET_ID_2026)

        # ── 입시_트래킹 ──────────────────────────────────────────
        ws = ss.worksheet("입시_트래킹")
        rows = ws.get_all_values()
        if not rows:
            return {}

        header = rows[0]
        data_rows, _early = _split_early(header, [r for r in rows[1:] if any(c.strip() for c in r)])

        type_col = _preferred_col(header, "희망유형", "유형")
        school_col = _col(header, "최종배정학교")

        type_counts: dict[str, int] = {}
        decided = 0
        for row in data_rows:
            if type_col is not None and type_col < len(row):
                t = row[type_col].strip()
                if t:
                    type_counts[t] = type_counts.get(t, 0) + 1
            if school_col is not None and school_col < len(row):
                if row[school_col].strip():
                    decided += 1

        # ── 특별전형_트래킹 ──────────────────────────────────────
        special_counts: dict[str, int] = {}
        try:
            sws = ss.worksheet("특별전형_트래킹")
            srows = sws.get_all_values()
            if srows:
                sheader = srows[0]
                for name in SPECIAL_NAMES:
                    col = next((i for i, h in enumerate(sheader) if h.strip() == name), None)
                    if col is not None:
                        cnt = sum(1 for r in srows[1:] if col < len(r) and r[col].strip() == "O")
                        if cnt:
                            special_counts[name] = cnt
        except Exception:
            pass  # 특별전형_트래킹 없으면 생략

        return {
            "total": len(data_rows),
            "decided": decided,
            "types": type_counts,
            "special": special_counts,
            "hash": hashlib.md5(str(rows).encode()).hexdigest(),
            "timestamp": datetime.now().isoformat(),
        }
    except Exception as e:
        log(f"  스냅샷 조회 실패: {e}")
        return None  # None = 조회 실패, {} = 데이터 없음 구분


def load_snapshot() -> dict:
    if SNAPSHOT_FILE.exists():
        try:
            return json.loads(SNAPSHOT_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {}


def save_snapshot(snap: dict):
    SNAPSHOT_FILE.write_text(json.dumps(snap, ensure_ascii=False, indent=2), encoding="utf-8")


def detect_changes(old: dict, new: dict) -> list[str]:
    """이전 스냅샷 대비 변경 사항 요약"""
    changes = []
    if not old:
        changes.append("첫 번째 스냅샷 기록")
        return changes

    if old.get("hash") == new.get("hash"):
        return []  # 변경 없음

    old_total = old.get("total", 0)
    new_total = new.get("total", 0)
    if new_total != old_total:
        changes.append(f"전체 학생 수: {old_total} → {new_total} ({new_total - old_total:+d}명)")

    old_decided = old.get("decided", 0)
    new_decided = new.get("decided", 0)
    if new_decided != old_decided:
        changes.append(f"배정 확정: {old_decided} → {new_decided} ({new_decided - old_decided:+d}명)")

    old_pass = set(old.get("passed", []))
    new_pass = set(new.get("passed", []))
    for who in sorted(new_pass - old_pass):
        changes.append(f"🎉 합격: {who}")
    for who in sorted(old_pass - new_pass):
        changes.append(f"↩ 합격 취소·정정: {who}")

    old_applied = old.get("applied", 0)
    new_applied = new.get("applied", 0)
    if new_applied != old_applied:
        changes.append(f"실제 접수: {old_applied} → {new_applied} ({new_applied - old_applied:+d}건)")

    old_early, new_early = set(old.get("early", [])), set(new.get("early", []))
    for line in sorted(new_early - old_early):
        changes.append(f"🎓 조기졸업: {line}")
    for line in sorted(old_early - new_early):
        changes.append(f"↩ 조기졸업 정정: {line}")

    old_types = old.get("types", {})
    new_types = new.get("types", {})
    all_types = set(old_types) | set(new_types)
    for t in sorted(all_types):
        ov, nv = old_types.get(t, 0), new_types.get(t, 0)
        if ov != nv:
            changes.append(f"  · {t}: {ov} → {nv} ({nv - ov:+d}명)")

    return changes


def format_summary(snap: dict, changes: list[str]) -> str:
    now = datetime.now().strftime("%m/%d %H:%M")
    total = snap.get("total", "?")
    decided = snap.get("decided", "?")
    types = snap.get("types", {})
    special = snap.get("special", {})

    type_lines = "\n".join(
        f"  · {t}: {c}명"
        for t, c in sorted(types.items(), key=lambda x: -x[1])
        if c > 0
    )

    special_block = ""
    if special:
        special_lines = "  " + " | ".join(f"{k}: {v}명" for k, v in special.items())
        special_block = f"\n🏷 특별전형:\n{special_lines}"

    change_block = ""
    if changes:
        change_block = "\n\n📌 <b>변경 사항</b>\n" + "\n".join(f"  {c}" for c in changes)

    applied = snap.get("applied", 0)
    no_hope = snap.get("no_hope", 0)
    no_hope_txt = f" (희망 미입력 {no_hope}명)" if no_hope else ""
    passed = snap.get("passed", [])
    failed = snap.get("failed", 0)

    # 합격자는 이름을 다 적는다. 스무 명이 넘으면 메시지가 길어지니 수만 남긴다.
    if passed:
        listed = "\n".join(f"  · {w}" for w in passed[:20])
        if len(passed) > 20:
            listed += f"\n  … 외 {len(passed) - 20}명"
        pass_block = f"\n🎉 <b>합격 {len(passed)}명</b>\n{listed}"
    else:
        pass_block = "\n🎉 합격: 아직 없음"

    early_block = ""
    if snap.get("early_count"):
        early_list = "\n".join(f"  · {l}" for l in snap.get("early", []))
        early_block = (f"\n🎓 <b>조기졸업 지원 (2학년·별도 집계) {snap['early_count']}명</b>"
                       f"{chr(10) + early_list if early_list else ''}")

    return f"""🎓 <b>고입 진학현황 자동 동기화</b> ({now})

👥 3학년 {total}명{no_hope_txt} · 실제 접수 {applied}건 · 배정확정 {decided}명
{pass_block}
❌ 불합격·포기: {failed}건
📊 희망 유형별:
{type_lines or "  (데이터 없음)"}
{early_block}{special_block}{change_block}

✅ 동기화 완료"""


def main():
    dry_run = "--dry-run" in sys.argv
    force = "--force" in sys.argv

    log("=" * 60)
    log(f"고입 자동 동기화 시작 (dry={dry_run}, force={force})")
    log("=" * 60)

    errors = []
    report_opened = False

    # 1단계: 설문지 → 반별 시트
    log("[1/5] 설문지 → 반별 시트 동기화...")
    ok, out = run_script(GENERATORS_DIR / "sync_form_to_class_sheets.py", ["2026"], dry_run)
    if not ok:
        errors.append(f"설문지 동기화 실패: {out[-200:]}")
        log(f"  ⚠ 실패 (계속 진행)")
    else:
        log("  ✅ 완료")

    # 2단계: 반별 → 입시_트래킹
    log("[2/5] 반별/조기졸업 → 입시_트래킹 희망/최종 schema 동기화...")
    ok, out = run_script(
        GENERATORS_DIR / "sync_type_to_tracking.py",
        ["2026", "--apply-schema", "--no-legacy-fill"],
        dry_run,
    )
    if not ok:
        errors.append(f"유형 동기화 실패: {out[-200:]}")
        log(f"  ⚠ 실패 (계속 진행)")
    else:
        log("  ✅ 완료")

    # 2.5단계: 반별 → 특별전형_트래킹
    log("[3/5] 반별 → 특별전형_트래킹 동기화...")
    ok, out = run_script(GENERATORS_DIR / "sync_special_to_tracking.py", ["2026"], dry_run)
    if not ok:
        errors.append(f"특별전형 동기화 실패: {out[-200:]}")
        log(f"  ⚠ 실패 (계속 진행)")
    else:
        log("  ✅ 완료")

    ss = None
    worksheets = {}
    tracking_rows: list[list[str]] = []
    special_rows: list[list[str]] = []
    shared_data_failed = False

    if not dry_run:
        log("공유 시트 데이터 읽는 중... (입시_트래킹/특별전형_트래킹)")
        try:
            ss, worksheets, tracking_rows, special_rows = fetch_sync_data_with_retry()
            log(f"  ✅ 공유 데이터 로드 완료: 입시_트래킹 {max(len(tracking_rows)-1, 0)}명, 특별전형_트래킹 {max(len(special_rows)-1, 0)}명")
        except Exception as e:
            shared_data_failed = True
            errors.append(f"공유 데이터 로드 실패: {e}")
            log(f"  ⚠ 공유 데이터 로드 실패: {e}")

    # 3단계: 진행현황 갱신
    log("[4/5] 트래킹 → 진행현황 시트 생성...")
    if dry_run:
        log("  [DRY-RUN] 공유 데이터 기반 진행현황 생성 생략")
    elif ss is None:
        log("  ⚠ 공유 데이터 없음 — 진행현황 생성 생략")
    else:
        try:
            progress_rows = build_progress_rows(tracking_rows)
            update_progress_sheet(ss, worksheets, progress_rows)
            log(f"  ✅ 완료 ({len(progress_rows)-1}행)")
        except Exception as e:
            errors.append(f"진행현황 생성 실패: {e}")
            log(f"  ⚠ 실패: {e}")

    # 4단계: HTML 대시보드 생성
    log("[5/5] 정적 HTML 대시보드 생성...")
    if dry_run:
        log("  [DRY-RUN] 공유 데이터 기반 HTML 생성 생략")
    elif not tracking_rows:
        log("  ⚠ 입시_트래킹 데이터 없음 — HTML 생성 생략")
    else:
        try:
            sys.path.insert(0, str(GENERATORS_DIR))
            import generate_dashboard
            # 2단계에서 이미 동기화했으므로 여기서는 읽기만 한다.
            dash_students = generate_dashboard.fetch_from_tracking("2026")
            html_count = generate_dashboard_reports(dash_students, "2026")
            log(f"  ✅ reports/ HTML {html_count}개 갱신 완료")
            if open_report_page():
                report_opened = True
                log("  ✅ 전체_현황.html 브라우저 열기 요청 완료")
            else:
                log("  ⚠ 전체_현황.html 브라우저 열기 실패")
        except Exception as e:
            log(f"  ⚠ HTML 생성 실패 (계속 진행): {e}")

    # 4.4단계: 컬러리포트 (인쇄용) — 자급식 단일 HTML
    if dry_run:
        log("  [DRY-RUN] 컬러리포트 생성 생략")
    else:
        try:
            import generate_table
            # 이미 2단계에서 동기화했으므로 여기서 또 부르지 않는다.
            students = generate_table.fetch_from_tracking("2026")
            out = lambda n: str(Path(generate_table.OUTPUT_DIR) / n)
            by_type: dict[str, list] = {}
            for st in students:
                by_type.setdefault(st["type"], []).append(st)
            early = [(t, by_type[t]) for t in generate_table.EARLY_TYPES if t in by_type]
            known = set(generate_table.EARLY_TYPES + generate_table.LATE_TYPES)
            late = [(t, by_type[t]) for t in generate_table.LATE_TYPES if t in by_type]
            late += [(t, v) for t, v in by_type.items() if t not in known]
            if early:
                generate_table.generate_html(
                    early, "2026 전기고 전형 진행 현황", out("전기고_컬러리포트.html"), "2026")
            if late:
                generate_table.generate_html(
                    late, "2026 후기고 전형 진행 현황", out("후기고_컬러리포트.html"), "2026")
            log("  ✅ 컬러리포트 2개 갱신 완료")
        except Exception as e:
            log(f"  ⚠ 컬러리포트 생성 실패 (계속 진행): {e}")

    # 4.5단계: 특별전형 HTML 생성
    if dry_run:
        log("  [DRY-RUN] 공유 데이터 기반 특별전형 HTML 생성 생략")
    elif not special_rows:
        log("  ⚠ 특별전형_트래킹 데이터 없음 — 특별전형 HTML 생성 생략")
    else:
        try:
            if generate_special_report_from_rows(special_rows, tracking_rows, "2026"):
                log("  ✅ 특별전형_현황.html 갱신 완료")
            else:
                log("  ⚠ 특별전형 HTML 생성 대상 없음")
        except Exception as e:
            log(f"  ⚠ 특별전형 HTML 생성 실패 (계속 진행): {e}")

    if not dry_run and not report_opened:
        if open_report_page():
            report_opened = True
            log("  ✅ 기존 전체_현황.html 브라우저 열기 요청 완료")
        else:
            log("  ⚠ 기존 전체_현황.html 브라우저 열기 실패")

    # 6단계: 변경 감지
    log("스냅샷 비교 중...")
    old_snap = load_snapshot()
    if dry_run:
        new_snap = {"total": 0, "hash": "dry", "timestamp": datetime.now().isoformat()}
        changes = []
    elif tracking_rows:
        new_snap = snapshot_from_rows(tracking_rows, special_rows)
        changes = detect_changes(old_snap, new_snap)
    elif shared_data_failed:
        new_snap = None
        log("  ⚠ 공유 데이터 로드 실패 — 변경 감지 건너뜀 (추가 조회 방지)")
        changes = []
    else:
        new_snap = fetch_tracking_snapshot()
        if new_snap is None:
            # Quota 초과 등 조회 실패 — diff 건너뜀 (오보 방지)
            log("  ⚠ 스냅샷 조회 실패 — 변경 감지 건너뜀 (오보 방지)")
            changes = []
        else:
            changes = detect_changes(old_snap, new_snap)

    if changes:
        log(f"  변경 감지: {len(changes)}건")
        for c in changes:
            log(f"    {c}")
    else:
        log("  변경 없음")

    # 7단계: Telegram 알림
    should_notify = bool(changes) or force or bool(errors)
    if should_notify and not dry_run and new_snap is not None:
        log("Telegram 알림 전송...")
        msg = format_summary(new_snap, changes)
        if errors:
            msg += "\n\n⚠️ <b>오류 발생</b>\n" + "\n".join(f"  · {e}" for e in errors)
        if send_telegram(msg):
            log("  ✅ 전송 완료")
    elif force and new_snap is None and not dry_run:
        # --force인데 스냅샷 실패 → 오류 알림만
        log("Telegram 오류 알림 전송...")
        if send_telegram("⚠️ 고입 자동 동기화: 스냅샷 조회 실패 (API Quota 초과)\n동기화 자체는 완료됨"):
            log("  ✅ 전송 완료")
    elif not should_notify:
        log("변경 없음 — Telegram 생략")

    # 스냅샷 저장 (조회 성공 시만)
    if new_snap is not None and not dry_run:
        save_snapshot(new_snap)

    log("=" * 60)
    log(f"완료. 오류={len(errors)}건, 변경={len(changes)}건")
    log("=" * 60)
    return 0 if not errors else 1


if __name__ == "__main__":
    sys.exit(main())
