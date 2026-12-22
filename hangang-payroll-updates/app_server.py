#!/usr/bin/env python3
"""아우어베이커리 여의도 한강점 · 급여 정산기 v1.4.2 — 100% 로컬 웹 서버.

- 표준 라이브러리(http.server · json · threading · webbrowser)만으로 동작한다.
- 계산·엑셀 생성은 work/hangang-payroll 의 검증된 엔진(payroll_engine.py · generate_excel.py)을
  그대로 import 해서 호출한다(계산 로직 재작성 없음).
- 127.0.0.1(이 컴퓨터)에만 열리고, 직원 자료는 인터넷으로 내보내지 않는다.
  (예외: v1.3 자동 업데이트 확인 — 공개 주소의 version.json 만 읽고, 업데이트는 프로그램 코드 파일만 교체)
- 직원 주민등록번호·연락처는 저장하지 않는다. 엑셀 상세 시트 D·E열은 비워 둔다(pii_source=None).
- v1.1: 직원 삭제(employees.json에서 빼고 data/deleted_employees.json에 백업) · 되돌리기(복원) 추가.
- v1.1: 특수 유급일(예비군 · 연차 · 공가·병가, 유급 8H) 지정 — data/special_days.json 에 보관,
  출근 기록이 없는 날에 09:00–18:00 유급 8H 기록을 넣어 엔진이 그대로 계산하게 한다(엔진 무수정).
- v1.1: 시급제(알바) — 시급 × 인정근로시간(출퇴근 자동 집계 또는 수동 H) 을 엔진 입력으로 넘겨 계산.
- v1.2: 직원별 '별도 추가근무수당 제외(점장 등)' — overtime_exempt. 엔진 무수정, 앱 레이어에서
  지급액을 0원으로 맞추고(화면 · 급여계산표 · 추가근무수당 엑셀 모두) 합계를 다시 계산한다.
- v1.2: 수습 종료일(probation_end)이 월 중간이면 그날까지 90% · 다음 날부터 100%로 일할 분할
  (엔진은 월 단위 지급률 하나만 받으므로, 앱이 재직일수 가중 유효 지급률로 넘긴다).
- v1.2: 통상시급 자동 계산 안내((기본급+식대+보직수당) ÷ 209) · [자동 적용]은 화면(static/index.html)에서 처리.
- v1.3: 자율 조기퇴근 무급 차감 — 직원별 early_leave_deduct · early_leave_deduct_from(기본 2026-12-01).
  2026-12-01 이전 날짜는 자동 차감하지 않는다(11월 공식 명세서 100% 보존).
  부족시간 = 8H − 엔진 인정근로시간(work_h) − 지각분 → 10분 미만 무시 · 0.1H 단위 반올림 → × 통상시급.
  단축근무(short_shifts) · 특수 유급일 · 기록 없는 날은 제외. 달력에서 '회사 지시(미차감)'로 전환 가능
  (data/early_leave_overrides.json).
- v1.3: 코드 전용 자동 업데이트 — 공개 version.json 을 확인해 새 버전이 있으면 배너를 띄우고,
  [지금 업데이트]를 누르면 파일별 SHA-256 을 검증한 뒤 코드 파일만 .bak 백업 후 교체한다.
  data/ · employees.json · overrides.json 은 절대 건드리지 않는다.
- v1.4: 달력 일별 금액(daily_pay · daily_pay_note) — 직원별 달력 각 칸 맨 아래에 그날 번 돈.
  시급제 = round(인정 H × 시급) · 월급제/수습 = min(인정 H, 8H) × 그날 유효 통상시급(수습 90%는 ×90%)
  + 예정 야간수당 + 별도 연장 추가수당(점장 등 제외 대상 0원) · 특수 유급일 = 8H × 유효시급 · 휴무 0(숨김).
  엔진 무수정 — 앱 레이어에서 계산해 내려보낸다(월 총액과는 주휴·일할 차이로 소액 다를 수 있음).
- v1.4.1: 일별 금액과 조기퇴근 차감이 같은 유효 통상시급(_ordinary_hourly: 엔진 값 우선,
  비면 직원 마스터 hourly_wage)을 쓰도록 통일. 구버전(v1.3) 서버가 메모리에 남은 채 새 화면만
  열렸을 때(daily_pay 필드 없음) '시급 미확정'을 잘못 보여 주지 않고 재시작 안내만 띄운다.
- v1.4.2: 2026-12부터 전 직원 별도 추가근무수당(30분당 5,000원) 미적용 → 0원.
  employees.json 의 overtime_exempt 여부와 무관하게 2026-12 이후 달은 전 직원 0원이고,
  2026-11 이하 달은 기존 설정 그대로 보존한다(11월 공식 명세서 세전 11,186,057원 · 별도 25,000원).
  달력의 연장 배지·인정시간은 참고로 남기고 '추가수당 없음(12월~)' 문구, 일별 금액·엑셀 합계도 0원.
"""
from __future__ import annotations

import argparse
import base64
import calendar
import copy
import hashlib
import json
import mimetypes
import os
import re
import subprocess
import sys
import threading
import time
import traceback
import urllib.parse
import urllib.request
import webbrowser
from collections import Counter
from datetime import date, datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Optional

APP_ID = "HangangPayroll"
APP_VERSION = "1.4.2"
APP_TITLE = "아우어베이커리 여의도 한강점 · 급여 정산기 v1.4.2"
STORE_NAME = "아우어베이커리 여의도 한강공원점"
DEFAULT_PORT = 8765
MAX_UPLOAD_BYTES = 20 * 1024 * 1024  # 20MB

APP_DIR = Path(__file__).resolve().parent

# --- v1.3 자동 업데이트 (코드 파일만 · SHA-256 검증 · data/ 절대 미접촉) -------------
UPDATE_BASE_URL = os.environ.get(
    "HANGANG_UPDATE_URL", "https://kseu03.github.io/ithebest_office/hangang-payroll-updates/"
)
# 업데이트로 교체할 수 있는 파일은 이 화이트리스트뿐이다.
# (employees.json · overrides.json · data/* · 직원 자료는 어떤 경우에도 건드리지 않는다)
UPDATE_ALLOWED_FILES = (
    "app_server.py",
    "static/index.html",
    "static/favicon.svg",
    "static/favicon.ico",
    "payroll.ico",
)
UPDATE_TIMEOUT = 4.0

# --- v1.3 자율 조기퇴근 무급 차감 ----------------------------------------------------
EARLY_LEAVE_DEFAULT_FROM = "2026-12-01"   # 이 날짜 전날(2026-11 이하)은 자동 차감하지 않는다
EARLY_LEAVE_MIN_MINUTES = 10               # 10분 미만 차이는 지각·반올림 중복을 막기 위해 무시
EARLY_LEAVE_SOLAY_HOURS = 8.0              # 1일 소정근로시간(무급 휴게 제외)
EARLY_LEAVE_OVERRIDE_MODES = ("auto", "company")  # auto=자율 조기퇴근(무급 차감), company=회사 지시(미차감)

# --- v1.4.2 별도 추가근무수당 12월부터 미적용 --------------------------------------------
OVERTIME_ZERO_FROM = "2026-12"   # 이 달(YYYY-MM)부터 전 직원 별도 추가근무수당(30분당 5,000원) 0원
OVERTIME_ZERO_NOTE = "12월부터 미적용"   # 화면·엑셀 공통 작은 안내 문구

# --- v1.4 달력 일별 금액(그날 번 돈) ---------------------------------------------------
DAILY_PAY_BASE_HOURS = 8.0   # 일별 금액 = min(그날 인정근로시간, 8H) × 유효 통상시급
def _fmt_h(v: Any) -> str:
    """안내 문구용 시간 표시 — 소수점 4자리까지(뒤 0은 생략: 8 · 7.6 · 5.9667)."""
    try:
        s = f"{round(float(v), 4):.4f}".rstrip("0").rstrip(".")
        return s or "0"
    except Exception:
        return "0"


def _find_engine_dir(app_dir: Path) -> Path:
    """payroll_engine.py · generate_excel.py 가 있는 폴더를 찾는다(패키지=같은 폴더, 개발=상위 폴더)."""
    for cand in (app_dir, app_dir.parent, app_dir.parent.parent):
        if (cand / "payroll_engine.py").exists() and (cand / "generate_excel.py").exists():
            return cand
    raise RuntimeError("payroll_engine.py · generate_excel.py 를 찾지 못했습니다. 프로그램 폴더 전체를 풀어 주세요.")


ENGINE_DIR = _find_engine_dir(APP_DIR)
if str(ENGINE_DIR) not in sys.path:
    sys.path.insert(0, str(ENGINE_DIR))

import payroll_engine as pe  # noqa: E402
import generate_excel as ge  # noqa: E402

STATIC_DIR = APP_DIR / "static"


class ApiError(Exception):
    def __init__(self, message: str, status: int = 400):
        super().__init__(message)
        self.message = message
        self.status = status


# ---------------------------------------------------------------------------
# 작은 유틸
# ---------------------------------------------------------------------------

def now_iso() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def current_month() -> str:
    t = date.today()
    return f"{t.year:04d}-{t.month:02d}"


def month_label(mk: str) -> str:
    try:
        y, m = mk.split("-")
        return f"{int(y)}년 {int(m)}월"
    except Exception:
        return mk


def read_json(path: Path) -> dict:
    return json.loads(Path(path).read_text(encoding="utf-8"))


def write_json(path: Path, obj: Any) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp, path)


def make_exception_id(month_key: str, e: Any) -> str:
    raw = f"{month_key}|{e.kind}|{e.name}|{e.date}|{e.text}"
    return "ex-" + hashlib.sha1(raw.encode("utf-8")).hexdigest()[:12]


def detect_month_from_records(records: list[dict]) -> Optional[str]:
    cnt = Counter(f"{r['date'].year:04d}-{r['date'].month:02d}" for r in records if r.get("date"))
    if not cnt:
        return None
    return sorted(cnt.items(), key=lambda kv: (-kv[1], kv[0]))[0][0]


def detect_month_from_filename(filename: str) -> Optional[str]:
    name = filename or ""
    m = re.search(r"(20\d{2})\s*[-._년]?\s*(\d{1,2})\s*월?", name)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        if 1 <= mo <= 12:
            return f"{y:04d}-{mo:02d}"
    return None


def detect_month(records: list[dict], filename: str) -> Optional[str]:
    """정산 월 자동 감지 — 데이터 날짜를 우선, 데이터가 없으면 파일명."""
    from_data = detect_month_from_records(records)
    if from_data:
        return from_data
    return detect_month_from_filename(filename)


# ---------------------------------------------------------------------------
# 직원 마스터 저장 시 허용하는 필드(개인정보 필드는 저장하지 않는다)
# ---------------------------------------------------------------------------
ALLOWED_EMP_FIELDS = (
    "id", "name", "role", "contract", "base", "meal", "position",
    "hourly_wage", "hourly_wage_confirmed", "hire_date", "exit_date", "active",
    "probation", "probation_rate", "probation_end",
    "lateness_exempt", "lateness_exempt_note", "overtime_exempt", "overtime_exempt_note",
    "early_leave_deduct", "early_leave_deduct_from",
    "holiday_hours", "fixed_deduction",
    "rest_days", "note", "hourly_hours",
)
SPECIAL_DAY_TYPES = ("예비군", "연차", "공가·병가")
SPECIAL_DAY_HOURS = 8
SPECIAL_DAY_IN_MIN = 9 * 60     # 09:00
SPECIAL_DAY_OUT_MIN = 18 * 60   # 18:00 (체류 9H − 휴게 1H = 유급 8H)


def work_type_of(emp: dict) -> str:
    """직원의 근무 유형 — 월급제 / 수습 90% / 시급제."""
    c = str(emp.get("contract", "") or "")
    if "시급" in c:
        return "시급제"
    try:
        pr = float(emp.get("probation_rate", 1.0) or 1.0)
    except Exception:
        pr = 1.0
    if bool(emp.get("probation", False)) or pr < 1.0 or "수습" in c:
        return "수습 90%"
    return "월급제"
FORBIDDEN_EMP_KEYS = ("rrn", "resident", "phone", "tel", "mobile", "email", "address", "account",
                      "주민", "연락처", "전화", "계좌", "이메일", "주소")


def _to_int_or_none(v: Any) -> Optional[int]:
    if v is None or v == "":
        return None
    try:
        return int(round(float(v)))
    except Exception:
        return None


def sanitize_employees_doc(doc: Any) -> dict:
    """직원 마스터를 검증·정리한다. 개인정보성 필드는 버린다."""
    if not isinstance(doc, dict) or not isinstance(doc.get("employees"), list):
        raise ApiError("직원 정보 형식이 올바르지 않습니다(employees 목록이 필요합니다).")
    out = {k: v for k, v in doc.items() if k != "employees"}
    emps = []
    for i, raw in enumerate(doc["employees"]):
        if not isinstance(raw, dict):
            raise ApiError("직원 정보 형식이 올바르지 않습니다.")
        name = str(raw.get("name", "")).strip()
        if not name:
            raise ApiError("직원 이름은 비울 수 없습니다.")
        for k in list(raw.keys()):
            kl = str(k).lower()
            if any(bad in kl for bad in FORBIDDEN_EMP_KEYS):
                continue  # 개인정보성 필드는 저장하지 않음
        e = {k: raw[k] for k in ALLOWED_EMP_FIELDS if k in raw}
        e["name"] = name
        e.setdefault("id", f"E{i + 1:02d}")
        e["role"] = str(e.get("role", "")).strip()
        e["contract"] = str(e.get("contract", "월급제")).strip() or "월급제"
        e["base"] = _to_int_or_none(e.get("base")) or 0
        e["meal"] = _to_int_or_none(e.get("meal")) or 0
        e["position"] = _to_int_or_none(e.get("position")) or 0
        hw = _to_int_or_none(e.get("hourly_wage"))
        e["hourly_wage"] = hw
        e["hourly_wage_confirmed"] = bool(hw is not None) and bool(e.get("hourly_wage_confirmed", True))
        if not e.get("hire_date"):
            raise ApiError(f"'{name}' 직원의 입사일을 적어 주세요.")
        e["exit_date"] = e.get("exit_date") or None
        e["active"] = bool(e.get("active", True))
        e["probation"] = bool(e.get("probation", False))
        pr = e.get("probation_rate", 0.9 if e["probation"] else 1.0)
        try:
            pr = float(pr)
        except Exception:
            pr = 0.9 if e["probation"] else 1.0
        e["probation_rate"] = pr
        e["probation_end"] = e.get("probation_end") or None
        e["lateness_exempt"] = bool(e.get("lateness_exempt", False))
        e["overtime_exempt"] = bool(e.get("overtime_exempt", False))
        if "overtime_exempt_note" in raw:
            e["overtime_exempt_note"] = str(raw.get("overtime_exempt_note") or "")
        # v1.3 자율 조기퇴근 무급 차감 — 기본 켜짐, 적용 시작일 기본 2026-12-01
        e["early_leave_deduct"] = bool(raw.get("early_leave_deduct", True))
        elf = str(e.get("early_leave_deduct_from") or "").strip()
        e["early_leave_deduct_from"] = elf if re.match(r"^\d{4}-\d{2}-\d{2}$", elf) else EARLY_LEAVE_DEFAULT_FROM
        e["fixed_deduction"] = _to_int_or_none(e.get("fixed_deduction")) or 0
        if e.get("holiday_hours") not in (None, ""):
            try:
                e["holiday_hours"] = float(e["holiday_hours"])
            except Exception:
                e["holiday_hours"] = None
        else:
            e["holiday_hours"] = None
        e["note"] = str(e.get("note", "") or "")
        if "rest_days" in raw:
            e["rest_days"] = str(raw.get("rest_days") or "").strip()
        if e.get("hourly_hours") not in (None, ""):
            try:
                e["hourly_hours"] = float(e["hourly_hours"])
            except Exception:
                e["hourly_hours"] = None
        else:
            e["hourly_hours"] = None
        emps.append(e)
    out["employees"] = emps
    out.setdefault("store", STORE_NAME)
    out.setdefault("schema_version", 2)
    out["updated_at"] = date.today().isoformat()
    return out


# ---------------------------------------------------------------------------
# 대시보드 문구(엑셀 한눈에 보기 박스) — 달마다·기준마다 데이터에서 새로 만든다
# ---------------------------------------------------------------------------

def _short(text: str, limit: int = 74) -> str:
    t = re.sub(r"\s+", " ", str(text or "")).strip()
    return t if len(t) <= limit else t[: limit - 1].rstrip() + "…"


def build_emp_meta_for_app(res: Any, ov: dict, mode: str) -> dict:
    """generate_excel.build_emp_meta 를 바탕으로, 이번 달·이번 기준에 맞는 문구로 다시 채운다."""
    meta = ge.build_emp_meta(res, ov)
    t = res.meta["totals"]

    for s in res.employees:
        count_hol = getattr(s, "_count_holiday", s.holiday_pay)
        red_hol = getattr(s, "_red_holiday", 0)
        hm = getattr(s, "_hourly", None)
        memos: list[str] = []
        if hm:
            memos.append(f"시급제 {hm['rate']:,}원 × 인정 {hm['hours']:g}H({hm['source']}) = {hm['amount']:,}원")
        if s.exit_date:
            memos.append(f"{s.exit_date[5:]} 퇴사 · {s.employed_days}/{res.days_in_month}일 일할")
        if s.lateness_amount:
            memos.append(f"지각 공제 {s.deduct_min_total}분 → {s.lateness_amount:,}원")
        if s.night_pay:
            memos.append(f"예정 야간 {s.night_sched_total:g}H → 야간수당 {s.night_pay:,}원")
        if mode == "red_day_15x":
            if s.hourly_wage is not None and not hm and s.red_work_days > 0:
                memos.append(f"빨간날 {s.red_work_days}일 {s.red_work_hours:g}H × 1.5 → {red_hol:,}원")
            elif s.hourly_wage is None and not hm and s.red_work_days > 0:
                memos.append("빨간날 근무 있음 · 통상시급 미확정 → 0원 보류")
        else:
            if count_hol:
                memos.append(f"휴일 부족 {s.holiday_short_days}일 × {s.holiday_hours:g}H → {count_hol:,}원")
        ps = getattr(s, "_probation_split", None)
        if ps and ps.get("mode") == "split":
            memos.append(f"수습 90% 중도 종료({ps['probation_end']}) — 90% {ps['probation_days']}일 + 100% {ps['full_days']}일 일할 분할")
        elif ps and ps.get("mode") == "ended":
            memos.append(f"수습 종료({ps['probation_end']}) → 이번 달부터 100%")
        elif s.probation_rate < 1:
            memos.append("수습 90% 적용(기본급·식대)")
        if s.hourly_wage is None and not hm:
            memos.append("통상시급 미확정 — 야간·휴일·지각 공제 보류")
        if getattr(s, "_overtime_exempt", False):
            raw_ot = int(getattr(s, "_ot_raw_total", 0) or 0)
            if getattr(s, "_ot_rule_zero", False):
                if raw_ot:
                    memos.append(f"별도 추가근무수당 12월부터 미적용 → 0원 (원래 {raw_ot:,}원)")
            else:
                memos.append("별도 추가근무수당 제외 대상(점장 등) → 0원" + (f" (원래 {raw_ot:,}원)" if raw_ot else ""))
        elif s.overtime_total:
            memos.append(f"별도 추가근무수당 {s.overtime_total:,}원(합계 미포함)")
        # v1.3 자율 조기퇴근 무급 차감
        el_amt = int(getattr(s, "_early_leave_amount", 0) or 0)
        el_days = int(getattr(s, "_early_leave_days", 0) or 0)
        el_h = float(getattr(s, "_early_leave_h_total", 0.0) or 0.0)
        el_co = int(getattr(s, "_early_leave_company_days", 0) or 0)
        el_pend = int(getattr(s, "_early_leave_pending_days", 0) or 0)
        if el_amt or el_days:
            memos.append(f"조기퇴근 무급 차감 {el_days}일 {el_h:g}H → {el_amt:,}원 차감(8H−인정근로−지각분, 10분 미만 무시·0.1H 단위)")
        if el_co:
            memos.append(f"조기퇴근 {el_co}일 회사 지시(미차감)")
        if el_pend:
            memos.append(f"조기퇴근 {el_pend}일 통상시급 미확정 → 차감 0원 보류")
        meta.setdefault(s.name, {})
        meta[s.name]["memo"] = memos
        meta[s.name]["rest"] = s.rest_weekdays or "—"

        if hm:
            one = f"시급제 {hm['rate']:,}원 × 인정 {hm['hours']:g}H({hm['source']}) = {hm['amount']:,}원"
        elif s.exit_date:
            one = f"{s.exit_date[5:]} 퇴사 · {s.employed_days}/{res.days_in_month}일 일할 · 휴일 {s.holiday_pay:,}원"
        elif s.hourly_wage is None:
            one = f"통상시급 미확정 → 휴일·지각 보류 · 기준 {s.baseline_off}일 vs {s.actual_off}일 쉼"
        elif mode == "red_day_15x":
            one = (f"빨간날 {s.red_work_days}일 {s.red_work_hours:g}H × 1.5 → {red_hol:,}원"
                   f" · 야간 {s.night_sched_total:g}H")
        else:
            one = (f"기준 {s.baseline_off}일 vs {s.actual_off}일 쉼 → {s.holiday_short_days}일 덜 쉼"
                   f"({s.holiday_hours:g}H={count_hol:,}원) · 야간 {s.night_sched_total:g}H")
        meta[s.name]["one_line"] = one

        if getattr(s, "_overtime_exempt", False):
            if getattr(s, "_ot_rule_zero", False):
                raw_ot = int(getattr(s, "_ot_raw_total", 0) or 0)
                meta[s.name]["ot_one_line"] = ("12월부터 미적용 (0원)"
                                               + (f" · 원래 {raw_ot:,}원" if raw_ot else ""))
            else:
                meta[s.name]["ot_one_line"] = "별도 추가수당 제외 대상 (0원)"
        elif s.overtime_total:
            ot_min = sum(d.ot_recognized_min for d in res.days if d.name == s.name)
            meta[s.name]["ot_one_line"] = f"{s.separate_ot_days}일 · 인정 {ot_min}분"
        elif s.work_days:
            meta[s.name]["ot_one_line"] = "지급 대상 없음(30분 이내)"
        else:
            meta[s.name]["ot_one_line"] = "해당 없음"

    # ---- 한눈에 보기 "확인할 것" 박스 문구 ----
    exc = res.exceptions
    unresolved = [e for e in exc if e.confirmed == ""]
    lines = [f"① 확인 필요 {len(unresolved)}건(전체 {len(exc)}건) — '확인필요' 탭에서 O/X만 체크하면 됩니다. (O=승인, X=수정)"]

    # 통상시급 미확정 + 금액 영향 큰 미확정 항목부터
    picks: list[Any] = []
    for e in unresolved:
        if "통상시급" in e.text and "공란" in e.text:
            picks.append(e)
    ranked = sorted(
        [e for e in unresolved if e.impact_won not in (None, 0) and e not in picks and "빨간날" not in e.text],
        key=lambda e: (-abs(e.impact_won or 0), e.no),
    )
    for e in ranked:
        if len(picks) >= 5:
            break
        picks.append(e)
    for e in picks[:5]:
        tag = f"{e.name} {e.date[5:] if len(e.date) == 10 else e.date}".strip()
        lines.append(f"· [{e.kind}] {tag}: {_short(e.text, 66)}")
    n_off = sum(1 for d in res.days if d.status.startswith("기록없음"))
    if f"{res.year:04d}-{res.month:02d}" >= OVERTIME_ZERO_FROM:
        lines.append(f"· 빈 출퇴근 {n_off}일은 결근이 아닌 '기록 없음(잠정 휴무)'입니다. 별도 추가근무수당은 12월부터 전 직원 미적용(0원)이라 세전 합계에 넣지 않았습니다.")
    else:
        lines.append(f"· 빈 출퇴근 {n_off}일은 결근이 아닌 '기록 없음(잠정 휴무)'입니다. 별도 추가근무수당 {t['overtime_separate']:,}원은 세전 합계에 넣지 않았습니다.")
    el_total = int(t.get("early_leave", 0) or 0)
    if el_total:
        lines.append(
            f"· 조기퇴근 무급 차감 {el_total:,}원을 세전 합계에서 뺐습니다(8H−인정근로시간−지각분 · 10분 미만 무시 · 0.1H 단위 × 통상시급). "
            "회사 지시로 일찍 간 날은 달력에서 그 날을 눌러 '회사 지시(미차감)'로 바꿀 수 있습니다."
        )
    if mode == "red_day_15x":
        lines.append("· 휴일 기준: 날짜별 빨간날 1.5배(대안)를 적용해 계산했습니다 — 상세 U열은 통상시급 × 빨간날 근무시간 × 1.5.")
    meta["_dashboard_lines"] = lines

    # ---- 추가근무수당 한눈에 보기 박스 ----
    ot_rule_zero = f"{res.year:04d}-{res.month:02d}" >= OVERTIME_ZERO_FROM
    ot_people = [f"{s.name} {s.overtime_total:,}" for s in res.employees if s.overtime_total]
    ot_exempt = [s.name for s in res.employees
                 if getattr(s, "_overtime_exempt", False) and not getattr(s, "_ot_rule_zero", False)]
    ot_days = sum(1 for d in res.days if d.ot_pay > 0)
    if ot_rule_zero:
        raw_people = [f"{s.name} {int(getattr(s, '_ot_raw_total', 0) or 0):,}"
                      for s in res.employees if int(getattr(s, "_ot_raw_total", 0) or 0) > 0]
        ot_lines = [
            f"① 12월부터 전 직원 별도 추가근무수당 미적용 · 총 {t['overtime_separate']:,}원 (급여 합계 미포함)",
            "② 지급 대상 없음" + (f"  (연장 기록 참고: {' · '.join(raw_people)}원)" if raw_people else ""),
            "③ 2026-12부터는 연장 인정시간 배지만 참고로 남기고 추가수당은 0원입니다",
        ]
    else:
        ot_lines = [
            f"① 지급 대상 {ot_days}일 · 총 {t['overtime_separate']:,}원 (급여 합계 미포함 별도 지급)",
            "② " + (" · ".join(ot_people) if ot_people else "지급 대상 없음") + "원"
            + (f"  (별도 추가수당 제외 대상: {', '.join(ot_exempt)})" if ot_exempt else ""),
            "③ 인정 = 예정 퇴근 후 첫 30분 제외, 이후 30분 단위(30분당 5,000원)",
        ]
    legal = 0.0
    for s in res.employees:
        has_ot = bool(s.overtime_total > 0 or (ot_rule_zero and int(getattr(s, "_ot_raw_total", 0) or 0) > 0))
        if s.hourly_wage and has_ot:
            recog_h = sum(d.ot_recognized_min for d in res.days if d.name == s.name) / 60.0
            legal += float(s.hourly_wage) * recog_h * 1.5
    if legal > 0:
        legal_i = pe.round_half_up(legal)
        ot_lines.append(f"④ 법정 연장(1.5배)으로 보면 {legal_i:,}원 — 내부 규칙 {t['overtime_separate']:,}원과 {legal_i - t['overtime_separate']:,}원 차이(참고)")
    meta["_ot_dashboard_lines"] = ot_lines
    return meta

# ---------------------------------------------------------------------------
# 대안 모드(날짜별 빨간날 1.5배) 엑셀 보정 — 생성된 워크북의 수식 체인을 유지하며 U열만 바꾼다
# ---------------------------------------------------------------------------

def patch_red_mode_workbook(path: Path, res: Any) -> None:
    import openpyxl

    wb = openpyxl.load_workbook(path)
    try:
        ws = wb["상세_급여계산"]
        for i, s in enumerate(res.employees):
            r = 5 + i
            red_h = float(s.red_work_hours) if s.red_work_days > 0 else 0.0
            ws[f"U{r}"] = f"=IF(ISNUMBER(I{r}),ROUND(I{r}*{red_h:g}*1.5,0),0)"
            if s.hourly_wage is None:
                ws[f"Z{r}"] = f"빨간날 1.5배: 통상시급 미확정 → 보류 (빨간날 {s.red_work_days}일 {red_h:g}H)"
            elif s.red_work_days > 0:
                ws[f"Z{r}"] = f"빨간날 1.5배: {s.red_work_days}일 {red_h:g}H × 시급 × 1.5 = {getattr(s, '_red_holiday', 0):,}원"
            else:
                ws[f"Z{r}"] = "빨간날 1.5배: 빨간날 근무 없음 → 0원"

        for s in res.employees:
            if s.name not in wb.sheetnames:
                continue
            sws = wb[s.name]
            red_h = float(s.red_work_hours) if s.red_work_days > 0 else 0.0
            if s.hourly_wage is None:
                txt = (f"② 휴일 기준(날짜별 빨간날 1.5배): 통상시급 미확정 → 계산 보류 "
                       f"(빨간날 근무 {s.red_work_days}일 {red_h:g}H)")
            elif s.red_work_days <= 0:
                txt = "② 휴일 기준(날짜별 빨간날 1.5배): 빨간날 근무 없음 → 0원"
            else:
                txt = (f"② 휴일 기준(날짜별 빨간날 1.5배): 빨간날 {s.red_work_days}일 {red_h:g}H × "
                       f"{s.hourly_wage:,}원 × 1.5 = {getattr(s, '_red_holiday', 0):,}원")
            sws["A4"] = txt

        if "한눈에_보기" in wb.sheetnames:
            wb["한눈에_보기"]["A2"] = (
                "휴일 기준: 날짜별 빨간날 1.5배(대안) 적용 · 세전 금액 · 별도 추가근무수당은 위 합계에 포함되지 않음 · "
                "모든 숫자는 뒤쪽 시트(상세_급여계산→근무집계→전체_원본보정) 수식"
            )
        if "근무집계" in wb.sheetnames:
            wb["근무집계"]["A2"] = (
                "※ 이 파일은 휴일 기준 '날짜별 빨간날 1.5배'로 생성 — 상세_급여계산 U열 = 통상시급 × 빨간날 근무시간(하루 최대 8H) × 1.5. "
                "K·L열은 현행(개수 비교) 참고값입니다."
            )
        wb.save(path)
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# 직원 7명 이상 보정 — generate_excel.py 는 근무집계 합계행을 10행, 상세 합계행을 12행에
# 박아 두어(6명 기준) 7명부터는 행이 겹친다. 쓰지 않고 시트를 동적으로 다시 그린다.
# ---------------------------------------------------------------------------

def _rebuild_summary_sheet(ws: Any, res: Any, emp_meta: Optional[dict]) -> None:
    from copy import copy as _copy

    n = len(res.employees)
    g2 = 1 + len(res.days)
    emp_tpl = {c: _copy(ws.cell(4, c)._style) for c in range(1, 29)}
    tot_tpl = {c: _copy(ws.cell(10, c)._style) for c in range(1, 29)}
    note_tpl = _copy(ws.cell(12, 1)._style)
    note_text = ws.cell(12, 1).value
    if ws.max_row >= 4:
        ws.delete_rows(4, ws.max_row - 3)
    for i, s in enumerate(res.employees):
        r = 4 + i
        for c in range(1, 29):
            ws.cell(r, c)._style = _copy(emp_tpl[c])
        vals = {
            "A": s.name, "L": s.holiday_hours, "M": s.month_base, "N": s.month_meal, "O": s.month_position,
            "P": res.days_in_month, "R": s.fixed_deduction,
            "V": s.hourly_wage if s.hourly_wage is not None else None,
            "W": float(s.probation_rate), "X": "Y" if s.lateness_exempt else "N",
            "Z": "확정" if s.hourly_confirmed else "확인 필요",
            "AA": s.holiday_hours_source,
            "AB": (s.notes or ""),
        }
        for col, v in vals.items():
            ws[f"{col}{r}"] = v
        fmls = {
            "B": f"=C{r}-D{r}",
            "C": f'=COUNTIFS(전체_원본보정!$A$2:$A${g2},$A{r},전체_원본보정!$V$2:$V${g2},"재직")',
            "D": f'=COUNTIFS(전체_원본보정!$A$2:$A${g2},$A{r},전체_원본보정!$E$2:$E${g2},"",전체_원본보정!$V$2:$V${g2},"재직")',
            "E": f'=COUNTIFS(전체_원본보정!$A$2:$A${g2},$A{r},전체_원본보정!$V$2:$V${g2},"퇴사 후")',
            "F": f'=COUNTIFS(전체_원본보정!$A$2:$A${g2},$A{r},전체_원본보정!$V$2:$V${g2},"입사 전")',
            "G": f'=SUMIFS(전체_원본보정!$O$2:$O${g2},전체_원본보정!$A$2:$A${g2},$A{r})',
            "H": f'=SUMIFS(전체_원본보정!$P$2:$P${g2},전체_원본보정!$A$2:$A${g2},$A{r})',
            "I": f'=COUNTIFS(전체_원본보정!$A$2:$A${g2},$A{r},전체_원본보정!$X$2:$X${g2},"Y")',
            "J": f"=D{r}",
            "K": f"=MAX(0,I{r}-J{r})",
            "Q": f"=C{r}",
            "S": f'=SUMIFS(전체_원본보정!$L$2:$L${g2},전체_원본보정!$A$2:$A${g2},$A{r})',
            "T": f'=IF(X{r}="Y",0,SUMIFS(전체_원본보정!$N$2:$N${g2},전체_원본보정!$A$2:$A${g2},$A{r}))',
            "U": f'=IF(ISNUMBER(V{r}),ROUND(T{r}*V{r}/60,0),0)',
            "Y": f'=SUMIFS(전체_원본보정!$S$2:$S${g2},전체_원본보정!$A$2:$A${g2},$A{r})',
        }
        for col, f in fmls.items():
            ws[f"{col}{r}"] = f
        for col in ("M", "N", "O", "R", "U", "Y", "V"):
            ws[f"{col}{r}"].number_format = "#,##0"
        for col in ("G", "H", "L", "S"):
            ws[f"{col}{r}"].number_format = "0.0##"
        ws[f"W{r}"].number_format = "0%"
    tr = 4 + n
    for c in range(1, 29):
        ws.cell(tr, c)._style = _copy(tot_tpl[c])
    ws[f"A{tr}"] = "합계"
    for col in ["B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "S", "T", "U", "Y"]:
        ws[f"{col}{tr}"] = f"=SUM({col}4:{col}{3 + n})"
    for col in ("G", "H", "S"):
        ws[f"{col}{tr}"].number_format = "0.0##"
    for col in ("U", "Y"):
        ws[f"{col}{tr}"].number_format = "#,##0"
    ws.row_dimensions[tr].height = 22
    nr = tr + 2
    ws[f"A{nr}"] = note_text
    ws[f"A{nr}"]._style = _copy(note_tpl)
    ws.merge_cells(f"A{nr}:AB{nr}")
    ws.auto_filter.ref = f"A3:AB{3 + n}"


def _rebuild_detail_sheet(ws: Any, res: Any, emp_meta: Optional[dict]) -> None:
    from copy import copy as _copy

    n = len(res.employees)
    emp_tpl = {c: _copy(ws.cell(5, c)._style) for c in range(1, 28)}
    tot_tpl = {c: _copy(ws.cell(12, c)._style) for c in range(1, 28)}
    note1_tpl = _copy(ws.cell(14, 1)._style); note1 = ws.cell(14, 1).value
    note2_tpl = _copy(ws.cell(15, 1)._style); note2 = ws.cell(15, 1).value
    if ws.max_row >= 5:
        ws.delete_rows(5, ws.max_row - 4)
    for i, s in enumerate(res.employees):
        r = 5 + i
        sr = 4 + i
        for c in range(1, 28):
            ws.cell(r, c)._style = _copy(emp_tpl[c])
        ws[f"A{r}"] = i + 1
        ws[f"B{r}"] = s.name
        ws[f"C{r}"] = s.role
        ws[f"F{r}"] = s.hire_date
        ws[f"G{r}"] = s.exit_date or ""
        ws[f"H{r}"] = s.contract
        fml = {
            "I": f"=근무집계!V{sr}",
            "J": f"=근무집계!I{sr}",
            "K": f"=근무집계!J{sr}",
            "L": f'=IF(ISNUMBER(K{r}),J{r}-K{r},"")',
            "M": f"=근무집계!Y{sr}",
            "N": f"=근무집계!G{sr}",
            "O": f"=ROUND(근무집계!M{sr}*근무집계!W{sr}*근무집계!Q{sr}/근무집계!P{sr},0)",
            "P": f"=ROUND(근무집계!N{sr}*근무집계!W{sr}*근무집계!Q{sr}/근무집계!P{sr},0)",
            "Q": f"=ROUND(근무집계!O{sr}*근무집계!Q{sr}/근무집계!P{sr},0)",
            "R": 0,
            "S": f"=-근무집계!U{sr}",
            "T": f'=IF(OR(N{r}<=0,NOT(ISNUMBER(I{r}))),0,ROUND(I{r}*N{r}*0.5,0))',
            "U": f"=IF(OR(L{r}<=0,NOT(ISNUMBER(I{r}))),0,ROUND(I{r}*근무집계!L{sr}*1.5*L{r},0))",
            "V": f"=O{r}+P{r}+Q{r}+S{r}+T{r}+U{r}",
            "W": f'=IF(근무집계!W{sr}<1,"수습 90% ","")&"기본급·식대·보직 × "&근무집계!Q{sr}&"/"&근무집계!P{sr}&"일할"',
            "X": "별도 정산(합계 미포함)",
            "Y": "통상시급 × 예정야간H × 0.5",
            "Z": (f'=IF(L{r}<=0,"0원(부족 없음 · 차감 없음)",IF(NOT(ISNUMBER(I{r})),'
                  f'L{r}&"일 부족 — 통상시급 미확정으로 보류",L{r}&"일 × "&근무집계!L{sr}&"H × 시급 × 1.5"))'),
        }
        for col, v in fml.items():
            ws[f"{col}{r}"] = v
        for col in ("I", "O", "P", "Q", "M", "S", "T", "U", "V"):
            ws[f"{col}{r}"].number_format = "#,##0"
        ws[f"AA{r}"] = " · ".join((emp_meta or {}).get(s.name, {}).get("memo", []))
    tr = 5 + n
    for c in range(1, 28):
        ws.cell(tr, c)._style = _copy(tot_tpl[c])
    ws[f"A{tr}"] = "총합계"
    for col in ["O", "P", "Q", "S", "T", "U", "V", "M"]:
        ws[f"{col}{tr}"] = f"=SUM({col}5:{col}{4 + n})"
        ws[f"{col}{tr}"].number_format = "#,##0"
    ws[f"AA{tr}"] = "M열 = 별도 추가근무수당(참고) · V열 합계에 미포함 / R열(연장수당) 0"
    ws[f"A{tr + 2}"] = note1
    ws[f"A{tr + 2}"]._style = _copy(note1_tpl)
    ws[f"A{tr + 3}"] = note2
    ws[f"A{tr + 3}"]._style = _copy(note2_tpl)
    ws.merge_cells(f"A{tr + 2}:AA{tr + 2}")
    ws.merge_cells(f"A{tr + 3}:AA{tr + 3}")


# ---------------------------------------------------------------------------
# 인원·일수 변동 보정 — generate_excel.py(바이트 동일 유지)에 박힌 6명·30일 기준 셀을
# 이번 계산의 직원 수·일수에 맞춘다(직원 삭제/추가 시 검산체크가 거짓 '오류'를 내지 않게).
# ---------------------------------------------------------------------------

def patch_roster_layout(res: Any, out_payroll: Path, out_overtime: Path,
                        emp_meta: Optional[dict] = None) -> None:
    import openpyxl

    n = len(res.employees)
    ndays = len(res.days)
    emp_last = 3 + n        # 근무집계 직원 마지막 행 (4 ~ 3+n)
    det_last = 4 + n        # 상세_급여계산 직원 마지막 행 (5 ~ 4+n)
    home_total = 8 + n      # 급여 한눈에_보기 합계 행
    ot_total = 4 + n        # 추가근무수당 직원별_합계 합계 행
    post_exit = sum(1 for d in res.days if (not d.in_employment) and d.employed_label == "퇴사 후")
    pre_hire = sum(1 for d in res.days if d.employed_label == "입사 전")
    ot_days = sum(1 for d in res.days if (d.ot_pay or 0) > 0)

    def _sub(cell: Any, pairs: list[tuple[str, str]]) -> None:
        v = cell.value
        if not isinstance(v, str) or not v.startswith("="):
            return
        nv = v
        for a, b in pairs:
            nv = nv.replace(a, b)
        if nv != v:
            cell.value = nv

    # ---------- 급여계산표 ----------
    wb = openpyxl.load_workbook(out_payroll)
    try:
        # 7명 이상: 근무집계 합계행(10행)·상세 합계행(12행)이 직원 행과 겹치므로 동적으로 다시 그린다
        if "근무집계" in wb.sheetnames and n >= 7:
            _rebuild_summary_sheet(wb["근무집계"], res, emp_meta)
        det_total = 12
        if "상세_급여계산" in wb.sheetnames and n >= 8:
            _rebuild_detail_sheet(wb["상세_급여계산"], res, emp_meta)
            det_total = 5 + n
        if det_total != 12:
            ref_pairs = []
            for col in ("V", "M"):
                ref_pairs.append((f"상세_급여계산!{col}12", f"상세_급여계산!{col}{det_total}"))
                ref_pairs.append((f"상세_급여계산'!{col}12", f"상세_급여계산'!{col}{det_total}"))
            for ws_any in wb.worksheets:
                for row in ws_any.iter_rows():
                    for c in row:
                        _sub(c, ref_pairs)
        # generate_excel 이 격자 범위를 $2:$181(6명×30일)로 박아 둔 수식들을 이번 직원수×일수에 맞춤
        last_row = 1 + ndays
        tail_pairs = [("$181", f"${last_row}"), ("I2:I181", f"I2:I{last_row}")]
        for ws_any in wb.worksheets:
            for row in ws_any.iter_rows():
                for c in row:
                    _sub(c, tail_pairs)
        if "검산체크" in wb.sheetnames:
            ws = wb["검산체크"]
            pairs: list[tuple[str, str]] = [
                (f"COUNTA(전체_원본보정!$A$2:$A${last_row})", f"COUNTA(전체_원본보정!$B$2:$B${last_row})"),
                ("'한눈에_보기'!G14", f"'한눈에_보기'!G{home_total}"),
            ]
            n_hourly = sum(1 for s in res.employees if getattr(s, "_hourly", None))
            if n >= 1:
                pairs += [
                    ("근무집계!B4:B9", f"근무집계!B4:B{emp_last}"),
                    ("근무집계!D4:F9", f"근무집계!D4:F{emp_last}"),
                    ("근무집계!T4:T9", f"근무집계!T4:T{emp_last}"),
                    ("근무집계!U4:U9", f"근무집계!U4:U{emp_last}"),
                    ("근무집계!V4:V9", f"근무집계!V4:V{emp_last}"),
                ]
                for col in ("O", "P", "Q", "S", "T", "U"):
                    pairs.append((f"!{col}5:{col}10", f"!{col}5:{col}{det_last}"))
            for row in ws.iter_rows():
                for c in row:
                    _sub(c, pairs)
            item_to_expected = {
                "격자 행 수 = 직원 수 × 일수": ndays,
                "출근 + 잠정휴무 + 퇴사 후 + 입사 전 = 전체 행": ndays,
            }
            for r in range(5, ws.max_row + 1):
                item = ws[f"B{r}"].value
                if isinstance(item, str) and item in item_to_expected:
                    ws[f"E{r}"] = item_to_expected[item]
                elif isinstance(item, str) and item.startswith("퇴사 후 행 수"):
                    ws[f"E{r}"] = post_exit
                elif isinstance(item, str) and item.startswith("입사 전 행 수"):
                    ws[f"E{r}"] = pre_hire
                if item == "통상시급 공란 직원" and n_hourly > 0 and n >= 1:
                    # 시급제는 통상시급 칸이 비어 있는 게 정상이므로 공란 직원 수에서 뺀다
                    ws[f"D{r}"] = f'=MAX(0,COUNTIF(근무집계!V4:V{emp_last},"")-{n_hourly})'
        if "한눈에_보기" in wb.sheetnames:
            ws = wb["한눈에_보기"]
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        _sub(c, [("상세_급여계산!B5:B10", f"상세_급여계산!B5:B{det_last}")])
                    elif isinstance(c.value, str) and "180행 일별" in c.value:
                        c.value = c.value.replace("180행 일별", f"{ndays}행 일별")
        wb.save(out_payroll)
    finally:
        wb.close()

    # ---------- 추가근무수당 ----------
    wb = openpyxl.load_workbook(out_overtime)
    try:
        last_row = 1 + ndays
        tail_pairs = [("$181", f"${last_row}"), ("I2:I181", f"I2:I{last_row}")]
        for ws_any in wb.worksheets:
            for row in ws_any.iter_rows():
                for c in row:
                    _sub(c, tail_pairs)
        if "한눈에_보기" in wb.sheetnames:
            ws = wb["한눈에_보기"]
            for row in ws.iter_rows():
                for c in row:
                    _sub(c, [("직원별_합계!C10", f"직원별_합계!C{ot_total}")])
        if "검산체크" in wb.sheetnames:
            ws = wb["검산체크"]
            pairs = [
                (f"COUNTA(전체_추가근무내역!$A$2:$A${last_row})", f"COUNTA(전체_추가근무내역!$B$2:$B${last_row})"),
                ("직원별_합계!C10", f"직원별_합계!C{ot_total}"),
            ]
            for row in ws.iter_rows():
                for c in row:
                    _sub(c, pairs)
            for r in range(5, ws.max_row + 1):
                item = ws[f"B{r}"].value
                if item == "격자 행 수":
                    ws[f"E{r}"] = ndays
                elif isinstance(item, str) and item.startswith("인정분이 0보다 큰 날"):
                    ws[f"E{r}"] = ot_days
        wb.save(out_overtime)
    finally:
        wb.close()


def patch_confirmed_adjustments_workbooks(res: Any, out_payroll: Path) -> None:
    """v1.2 대표님 확정 조정 — 생성된 급여계산표의 '전체_원본보정' 해당 행만 고친다(엔진 무수정).

    - lateness: M열(지각 분)을 확정값으로 교체 → N열(공제 분) 이하 수식이 그대로 따라온다.
    - scheduled_out: G열(예정 퇴근)을 확정 시각으로 교체 → O열(예정 야간)·근무집계·상세·한눈에_보기가
      모두 수식으로 다시 계산된다.
    """
    import openpyxl
    from datetime import time as _time

    adj_rows = [(i, d) for i, d in enumerate(res.days) if getattr(d, "_adj", None)]
    if not adj_rows:
        return
    wb = openpyxl.load_workbook(out_payroll)
    try:
        if "전체_원본보정" not in wb.sheetnames:
            return
        ws = wb["전체_원본보정"]
        for i, d in adj_rows:
            r = 2 + i
            adj = d._adj
            if adj.get("type") == "lateness":
                ws[f"M{r}"] = int(adj["new_late_min"])
                ws[f"N{r}"] = int(adj["new_deduct_min"])
            elif adj.get("type") == "scheduled_out":
                hh, mm = map(int, str(adj["new_scheduled_out"]).split(":"))
                ws[f"G{r}"] = _time(hh, mm)
            cur = str(ws[f"Z{r}"].value or "").strip()
            tag = f"확정 조정({adj.get('by', '대표님 확정')}): {adj.get('note', '')}".strip()
            if tag and tag not in cur:
                ws[f"Z{r}"] = (cur + " · " + tag) if cur else tag
        wb.save(out_payroll)
    finally:
        wb.close()


def patch_probation_split_workbooks(res: Any, out_payroll: Path) -> None:
    """v1.2 수습 중도 종료(월 중간) — 엑셀의 지급률·문구를 분할 내용에 맞게 고친다.

    금액 수식은 유효 지급률(근무집계 W열)을 그대로 쓰므로 1원까지 정확하다.
    여기서는 '수습 90% 기본급·식대·보직 × 31/31일할'처럼 잘못 읽힐 수 있는 문구만 바로잡는다.
    """
    import openpyxl

    splits = [(i, s) for i, s in enumerate(res.employees) if getattr(s, "_probation_split", None)]
    if not splits:
        return
    wb = openpyxl.load_workbook(out_payroll)
    try:
        det = wb["상세_급여계산"] if "상세_급여계산" in wb.sheetnames else None
        summ = wb["근무집계"] if "근무집계" in wb.sheetnames else None
        for idx, s in splits:
            plan = s._probation_split
            if plan.get("mode") == "split":
                txt = (
                    f"수습 90% {plan['probation_start'][5:]}~{plan['probation_end'][5:]}({plan['probation_days']}일) + "
                    f"100% {plan['full_start'][5:]}~({plan['full_days']}일) 일할 분할 · 기본급·식대·보직 × "
                    f"{s.employed_days}/{res.days_in_month}일할"
                )
                note = (
                    f"수습 90% 중도 종료({plan['probation_end']}) — 90% {plan['probation_days']}일 + 100% {plan['full_days']}일 "
                    f"일할 분할(유효 지급률 {plan['effective_rate'] * 100:.2f}%)"
                )
            else:
                txt = f"수습 종료({plan['probation_end']}) → 100% · 기본급·식대·보직 × {s.employed_days}/{res.days_in_month}일할"
                note = f"수습 종료({plan['probation_end']}) → 이번 달부터 100%"
            if det is not None:
                r = 5 + idx
                if str(det[f"B{r}"].value) == s.name:
                    det[f"W{r}"] = txt
            if summ is not None:
                r = 4 + idx
                if str(summ[f"A{r}"].value) == s.name:
                    cur = str(summ[f"AB{r}"].value or "").strip()
                    if note not in cur:
                        summ[f"AB{r}"] = (cur + " / " + note) if cur else note
                    try:
                        summ[f"W{r}"].number_format = "0.00%"
                    except Exception:
                        pass
        wb.save(out_payroll)
    finally:
        wb.close()


def patch_overtime_exempt_workbooks(res: Any, out_payroll: Path, out_overtime: Path) -> None:
    """v1.2/v1.4.2 별도 추가근무수당 0원 처리 — 생성된 엑셀 2개의 지급 수식만 0원으로 맞춘다.

    v1.2: 직원별 제외(점장 등) — overtime_exempt.
    v1.4.2: 2026-12부터는 전 직원(_ot_rule_zero) 이 대상.
    엔진 파일(generate_excel.py)은 무수정: 엑셀은 칸마다 수식으로 다시 계산하므로,
    제외 직원 행의 인정분·지급액 칸을 0으로 바꿔야 합계·검산·한눈에 보기가 모두 0원으로 일관된다.
    (원래 초과근무 시간·초과 분은 참고로 남기고, 비고에 사유를 적는다.)
    """
    import openpyxl

    exempt = [(i, s) for i, s in enumerate(res.employees) if getattr(s, "_overtime_exempt", False)]
    if not exempt:
        return
    dim = res.days_in_month
    mk = f"{res.year:04d}-{res.month:02d}"

    def _day_note() -> str:
        return "12월부터 별도 추가근무수당 미적용 → 0원" if mk >= OVERTIME_ZERO_FROM else "별도 추가수당 제외 대상(점장 등) → 0원"

    def _summary_note() -> str:
        return "12월부터 별도 추가근무수당 미적용 → 0원" if mk >= OVERTIME_ZERO_FROM else "별도 추가근무수당 제외 대상(점장 등) → 0원"

    # ---------- 급여계산표 ----------
    wb = openpyxl.load_workbook(out_payroll)
    try:
        if "전체_원본보정" in wb.sheetnames:
            ws = wb["전체_원본보정"]
            for idx, s in exempt:
                r1 = 2 + idx * dim
                for r in range(r1, r1 + dim):
                    d = res.days[r - 2]
                    if not getattr(d, "_ot_exempt", False):
                        continue
                    ws[f"R{r}"] = 0   # 인정(분)
                    ws[f"S{r}"] = 0   # 추가수당(원)
                    if (d.ot_min or 0) > 30:
                        cur = str(ws[f"Z{r}"].value or "").strip()
                        note = _day_note()
                        if note not in cur:
                            ws[f"Z{r}"] = (cur + " · " + note) if cur else note
        if "근무집계" in wb.sheetnames:
            ws = wb["근무집계"]
            for idx, s in exempt:
                r = 4 + idx
                cur = str(ws[f"AB{r}"].value or "").strip()
                note = _summary_note()
                if note not in cur:
                    ws[f"AB{r}"] = (cur + " / " + note) if cur else note
        for idx, s in exempt:
            if s.name not in wb.sheetnames:
                continue
            ws = wb[s.name]
            v = ws["A5"].value
            if isinstance(v, str) and v.startswith("=") and "원(급여 합계 제외)" in v:
                rep = ("원(12월부터 별도 추가수당 미적용 · 급여 합계 제외)"
                       if getattr(s, "_ot_rule_zero", False)
                       else "원(별도 추가수당 제외 대상 · 급여 합계 제외)")
                ws["A5"] = v.replace("원(급여 합계 제외)", rep)
        wb.save(out_payroll)
    finally:
        wb.close()

    # ---------- 추가근무수당 ----------
    wb = openpyxl.load_workbook(out_overtime)
    try:
        if "한눈에_보기" in wb.sheetnames:
            ws_home = wb["한눈에_보기"]
            if mk >= OVERTIME_ZERO_FROM:
                ws_home["A2"] = ("급여계산표의 세전 합계에는 포함되지 않습니다 · "
                                 "2026-12부터 전 직원 별도 추가근무수당 미적용(0원) · 연장 기록은 참고용")
            # 지급 대상 행이 하나도 없으면(전원 0원) 「돈 나가는 날짜만 보기」 합계 수식 범위가
            # 거꾸로(G18:G17) 되어 오류(#NULL!)가 나므로 0원으로 고친다.
            for row in ws_home.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("=SUM(G"):
                        m = re.match(r"^=SUM\(G(\d+):G(\d+)\)$", c.value)
                        if m and int(m.group(1)) > int(m.group(2)):
                            c.value = 0
        if "전체_추가근무내역" in wb.sheetnames:
            ws = wb["전체_추가근무내역"]
            for idx, s in exempt:
                r1 = 2 + idx * dim
                for r in range(r1, r1 + dim):
                    d = res.days[r - 2]
                    if d.name != s.name:
                        continue
                    ws[f"I{r}"] = 0   # 인정(분)
                    ws[f"J{r}"] = 0   # 지급액(원)
                    if (getattr(d, "_ot_raw_pay", 0) or 0) > 0:
                        cur = str(ws[f"N{r}"].value or "").strip()
                        note = ("12월부터 별도 추가수당 미적용"
                                if getattr(s, "_ot_rule_zero", False)
                                else "별도 추가수당 제외 대상(점장 등)")
                        if note not in cur:
                            ws[f"N{r}"] = (cur + " · " + note) if cur else note
        for idx, s in exempt:
            if s.name not in wb.sheetnames:
                continue
            ws = wb[s.name]
            r1 = 2 + idx * dim
            r2 = r1 + dim - 1
            if getattr(s, "_ot_rule_zero", False):
                head_note = "12월부터 별도 추가수당 미적용 (0원)"
                body_note = ("※ 2026-12부터 전 직원 별도 추가근무수당 미적용(0원)입니다 — 초과근무 기록은 참고로 남기고 지급액은 0원으로 계산했습니다. "
                             "급여계산표 세전 합계에도 포함되지 않습니다.")
            else:
                head_note = "별도 추가수당 제외 대상 (0원)"
                body_note = ("※ 별도 추가수당 제외 대상(점장 등)입니다 — 초과근무 기록은 참고로 남기고 지급액은 0원으로 계산했습니다. "
                             "급여계산표 세전 합계에도 포함되지 않습니다.")
            ws["A2"] = (
                f'="{s.name} · {s.role} · {head_note} · 초과근무 참고 "'
                f'&COUNTIF(전체_추가근무내역!H{r1}:H{r2},">0")&"일 · "'
                f'&SUM(전체_추가근무내역!H{r1}:H{r2})&"분"'
            )
            ws["A3"] = body_note
        wb.save(out_overtime)
    finally:
        wb.close()


def patch_early_leave_workbooks(res: Any, out_payroll: Path) -> None:
    """v1.3 자율 조기퇴근 무급 차감 — 생성된 급여계산표에 조기퇴근 공제를 반영한다(엔진 파일 무수정).

    - 전체_원본보정: AB열(조기퇴근 차감 H) · AC열(조기퇴근 차감액 원) — 일별 숫자(앱 계산값) · Z열에 사유
    - 근무집계: AC열(조기퇴근 차감액) · AD열(조기퇴근 차감 H) — SUMIFS 수식
    - 상세_급여계산: AB열(조기퇴근 공제액) = 근무집계!AC, V열(세전 합계) = O+P+Q+S+T+U−AB
    - 한눈에_보기: F열(지각·조기퇴근 공제) = S − AB, 합계
    - 검산체크: '세전 합계 − 구성항목 합' 수식에 −SUM(AB) 반영 · 직원 탭 ③ 문구에 조기퇴근 공제 추가
    차감 대상 날이 하나도 없으면(2026-11 이전 등) 아무것도 바꾸지 않는다.
    """
    import openpyxl
    from copy import copy as _copy

    early_days = [d for d in res.days if getattr(d, "_early", None) and d._early.get("eligible")]
    if not early_days:
        return
    n = len(res.employees)
    ndays = len(res.days)
    last_row = 1 + ndays

    wb = openpyxl.load_workbook(out_payroll)
    try:
        # 1) 전체_원본보정 — AB(차감 H) · AC(차감액)
        if "전체_원본보정" in wb.sheetnames:
            ws = wb["전체_원본보정"]
            for col, head, width in (("AB", "조기퇴근 차감(H)", 11), ("AC", "조기퇴근 차감액(원)", 13)):
                ws.column_dimensions[col].width = width
                c = ws[f"{col}1"]
                c.value = head
                c._style = _copy(ws["AA1"]._style)
            for i, d in enumerate(res.days):
                r = 2 + i
                info = getattr(d, "_early", None) or {}
                h = float(info.get("h", 0.0) or 0.0) if info.get("eligible") else 0.0
                amt = int(info.get("amount", 0) or 0) if info.get("eligible") else 0
                c1 = ws[f"AB{r}"]
                c1.value = h
                c1._style = _copy(ws[f"AA{r}"]._style)
                c1.number_format = "0.0"
                c2 = ws[f"AC{r}"]
                c2.value = amt
                c2._style = _copy(ws[f"AA{r}"]._style)
                c2.number_format = "#,##0"
                if info.get("eligible"):
                    if info.get("mode") == "company":
                        tag = f"조기퇴근 회사 지시(미차감) · 부족 {info.get('h', 0):g}H"
                    elif info.get("waiting_wage"):
                        tag = f"조기퇴근 부족 {info.get('h', 0):g}H · 통상시급 미확정 → 0원 보류"
                    else:
                        tag = (f"조기퇴근 무급 차감 {info.get('h', 0):g}H × {int(info.get('hourly') or 0):,}원 "
                               f"= {amt:,}원")
                    cur = str(ws[f"Z{r}"].value or "").strip()
                    if tag not in cur:
                        ws[f"Z{r}"] = (cur + " · " + tag) if cur else tag
            ws.auto_filter.ref = f"A1:AC{last_row}"

        # 2) 근무집계 — AC(조기퇴근 차감액) · AD(조기퇴근 차감 H)
        if "근무집계" in wb.sheetnames:
            ws = wb["근무집계"]
            for col, head, width in (("AC", "조기퇴근 차감액(원)", 13), ("AD", "조기퇴근 차감(H)", 11)):
                ws.column_dimensions[col].width = width
                c = ws[f"{col}3"]
                c.value = head
                c._style = _copy(ws["AB3"]._style)
            for i in range(n):
                r = 4 + i
                c1 = ws[f"AC{r}"]
                c1.value = (f'=SUMIFS(전체_원본보정!$AC$2:$AC${last_row},'
                            f'전체_원본보정!$A$2:$A${last_row},$A{r})')
                c1._style = _copy(ws[f"AB{r}"]._style)
                c1.number_format = "#,##0"
                c2 = ws[f"AD{r}"]
                c2.value = (f'=SUMIFS(전체_원본보정!$AB$2:$AB${last_row},'
                            f'전체_원본보정!$A$2:$A${last_row},$A{r})')
                c2._style = _copy(ws[f"AB{r}"]._style)
                c2.number_format = "0.0"
            tr = 4 + n
            c1 = ws[f"AC{tr}"]
            c1.value = f"=SUM(AC4:AC{3 + n})"
            c1._style = _copy(ws[f"AB{tr}"]._style)
            c1.number_format = "#,##0"
            c2 = ws[f"AD{tr}"]
            c2.value = f"=SUM(AD4:AD{3 + n})"
            c2._style = _copy(ws[f"AB{tr}"]._style)
            c2.number_format = "0.0"

        # 3) 상세_급여계산 — AB(조기퇴근 공제액), V 수식 수정
        if "상세_급여계산" in wb.sheetnames:
            ws = wb["상세_급여계산"]
            ws.column_dimensions["AB"].width = 12
            c = ws["AB4"]
            c.value = "조기퇴근 공제액"
            c._style = _copy(ws["AA4"]._style)
            for i in range(n):
                r = 5 + i
                sr = 4 + i
                cab = ws[f"AB{r}"]
                cab.value = f"=근무집계!AC{sr}"
                cab._style = _copy(ws[f"AA{r}"]._style)
                cab.number_format = "#,##0"
                ws[f"V{r}"] = f"=O{r}+P{r}+Q{r}+S{r}+T{r}+U{r}-AB{r}"
            tr = 5 + n
            cab = ws[f"AB{tr}"]
            cab.value = f"=SUM(AB5:AB{4 + n})"
            cab._style = _copy(ws[f"AA{tr}"]._style)
            cab.number_format = "#,##0"
            for i, s in enumerate(res.employees):
                amt = int(getattr(s, "_early_leave_amount", 0) or 0)
                co = int(getattr(s, "_early_leave_company_days", 0) or 0)
                if amt or co:
                    r = 5 + i
                    cur = str(ws[f"AA{r}"].value or "").strip()
                    note = (f"조기퇴근 차감 {amt:,}원" if amt else f"조기퇴근 회사 지시 {co}일(미차감)")
                    if note not in cur:
                        ws[f"AA{r}"] = (cur + " · " + note) if cur else note
            for r in range(tr + 1, ws.max_row + 1):
                v = ws[f"A{r}"].value
                if isinstance(v, str) and "V(세전 합계) = O 기본급" in v and "AB" not in v:
                    ws[f"A{r}"] = v.replace("+ U 휴일근무수당.", "+ U 휴일근무수당 − AB 조기퇴근 공제.").replace(
                        "R(연장수당)=0", "AB(조기퇴근 공제)=근무집계!AC · R(연장수당)=0")

        # 4) 한눈에_보기(급여계산표 대시보드) — F열 = 지각·조기퇴근 공제
        if "한눈에_보기" in wb.sheetnames:
            ws = wb["한눈에_보기"]
            ws["F7"] = "지각·조기퇴근 공제"
            for i in range(n):
                r = 8 + i
                dr = 5 + i
                ws[f"F{r}"] = f"=상세_급여계산!S{dr}-상세_급여계산!AB{dr}"
            dtr = 8 + n
            ws[f"F{dtr}"] = f"=SUM(F8:F{dtr - 1})"

        # 5) 검산체크 — '세전 합계 − 구성항목 합' 수식에 −SUM(AB) 반영
        if "검산체크" in wb.sheetnames:
            ws = wb["검산체크"]
            for r in range(5, min(ws.max_row, 45) + 1):
                item = str(ws[f"B{r}"].value or "")
                if item.startswith("세전 합계 − 구성항목 합"):
                    f = str(ws[f"D{r}"].value or "")
                    if f.startswith("=") and "AB5" not in f:
                        ws[f"D{r}"] = f + f"+SUM('상세_급여계산'!AB5:AB{4 + n})"

        # 6) 직원 탭 ③ 문구에 조기퇴근 공제 추가
        for i, s in enumerate(res.employees):
            if s.name not in wb.sheetnames:
                continue
            ws = wb[s.name]
            v = ws["A5"].value
            if isinstance(v, str) and "③ 지각 공제" in v and "조기퇴근" not in v:
                ws["A5"] = v.replace(
                    '&"원 · 별도 추가수당 "',
                    f'&"원 · 조기퇴근 "&TEXT(상세_급여계산!AB{5 + i},"#,##0")&"원 · 별도 추가수당 "',
                )
        wb.save(out_payroll)
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# 앱 상태 + 계산
# ---------------------------------------------------------------------------

# ---------------------------------------------------------------------------
# v1.3 코드 전용 자동 업데이트
# ---------------------------------------------------------------------------
def _version_tuple(v: Any) -> tuple[int, ...]:
    nums = [int(x) for x in re.findall(r"\d+", str(v or ""))[:4]]
    return tuple(nums) if nums else (0,)


def is_newer_version(latest: Any, current: Any) -> bool:
    a, b = _version_tuple(latest), _version_tuple(current)
    n = max(len(a), len(b))
    a = a + (0,) * (n - len(a))
    b = b + (0,) * (n - len(b))
    return a > b


def _http_get_bytes(url: str, timeout: float = UPDATE_TIMEOUT) -> bytes:
    req = urllib.request.Request(
        url, headers={"User-Agent": f"{APP_ID}/{APP_VERSION}", "Cache-Control": "no-cache"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def fetch_update_index(base_url: Optional[str] = None, timeout: float = UPDATE_TIMEOUT) -> dict:
    """공개 version.json 을 읽는다. 실패해도 예외를 던지지 않고 ok=False 로 돌려준다(앱 실행 방해 금지)."""
    base = (base_url or UPDATE_BASE_URL).rstrip("/") + "/"
    try:
        raw = _http_get_bytes(base + "version.json", timeout=timeout)
        info = json.loads(raw.decode("utf-8"))
        if not isinstance(info, dict) or not info.get("version"):
            return {"ok": False, "error": "version.json 형식이 올바르지 않습니다.", "base_url": base}
        return {"ok": True, "base_url": base, "info": info}
    except Exception as exc:  # noqa: BLE001
        return {"ok": False, "error": str(exc)[:200], "base_url": base}


def _safe_update_rel(rel: Any) -> Optional[str]:
    """업데이트 파일 경로는 화이트리스트(UPDATE_ALLOWED_FILES)만 허용한다.
    employees.json · overrides.json · data/* 등은 어떤 경우에도 업데이트 대상이 될 수 없다."""
    r = str(rel or "").replace("\\", "/").strip()
    while r.startswith("./"):
        r = r[2:]
    if r not in UPDATE_ALLOWED_FILES:
        return None
    if ".." in r.split("/") or r.startswith("/"):
        return None
    return r


def download_update_files(base_url: Optional[str], app_dir: Path, index_info: dict,
                          timeout: float = 15.0) -> dict:
    """파일 다운로드 → SHA-256 검증 → 전부 통과했을 때만 .bak 백업 후 교체한다.

    - 하나라도 해시가 다르거나 화이트리스트 밖 파일이면 아무 파일도 바꾸지 않는다(원본 유지).
    - data/ · employees.json · overrides.json 은 대상이 될 수 없다.
    """
    files = index_info.get("files") if isinstance(index_info, dict) else None
    if not isinstance(files, dict) or not files:
        return {"ok": False, "error": "version.json 에 files 목록이 없습니다."}
    base = (base_url or UPDATE_BASE_URL).rstrip("/") + "/"
    app_dir = Path(app_dir)
    planned: list[tuple[str, Path, bytes]] = []
    for rel, spec in files.items():
        safe = _safe_update_rel(rel)
        if safe is None:
            return {"ok": False, "error": f"업데이트할 수 없는 파일이 포함되어 있습니다: {rel}"}
        expected = str((spec or {}).get("sha256", "") if isinstance(spec, dict) else "").lower().strip()
        if len(expected) != 64:
            return {"ok": False, "error": f"{rel} 의 SHA-256 값이 없습니다."}
        try:
            data = _http_get_bytes(base + safe, timeout=timeout)
        except Exception as exc:  # noqa: BLE001
            return {"ok": False, "error": f"{safe} 를 받지 못했습니다: {exc}"}
        actual = hashlib.sha256(data).hexdigest()
        if actual != expected:
            return {"ok": False, "error": f"{safe} 파일이 받는 중에 달라졌습니다(해시 불일치). 원본은 그대로 두었습니다."}
        target = (app_dir / safe).resolve()
        if app_dir.resolve() not in target.parents:
            return {"ok": False, "error": f"잘못된 경로입니다: {rel}"}
        planned.append((safe, target, data))
    if not planned:
        return {"ok": False, "error": "바꿀 파일이 없습니다."}
    updated: list[str] = []
    for safe, target, data in planned:
        if target.exists():
            backup = target.with_name(target.name + ".bak")
            try:
                backup.write_bytes(target.read_bytes())
            except Exception:
                pass
        target.parent.mkdir(parents=True, exist_ok=True)
        tmp = target.with_name(target.name + ".updating")
        tmp.write_bytes(data)
        os.replace(tmp, target)
        updated.append(safe)
    return {"ok": True, "updated": updated, "version": index_info.get("version"),
            "message": "업데이트 완료 — 프로그램을 다시 열어 주세요"}


class PayrollApp:
    def __init__(self, data_dir: Path, engine_dir: Path = ENGINE_DIR, app_dir: Optional[Path] = None):
        self.data_dir = Path(data_dir)
        self.engine_dir = Path(engine_dir)
        self.app_dir = Path(app_dir) if app_dir else APP_DIR
        self.uploads_dir = self.data_dir / "uploads"
        self.out_dir = self.data_dir / "out"
        for p in (self.data_dir, self.uploads_dir, self.out_dir):
            p.mkdir(parents=True, exist_ok=True)

        self.state_file = self.data_dir / "state.json"
        self.decisions_file = self.data_dir / "decisions.json"
        self.employees_file = self.data_dir / "employees.json"
        self.overrides_file = self.data_dir / "overrides.json"
        self.deleted_file = self.data_dir / "deleted_employees.json"  # 삭제한 직원 백업(되돌리기용)
        self.special_file = self.data_dir / "special_days.json"       # 특수 유급일(예비군·연차·공가·병가)
        self.early_file = self.data_dir / "early_leave_overrides.json"  # v1.3 조기퇴근 미차감(회사 지시) 전환
        self.wage_undo_file = self.data_dir / "wage_undo.json"       # v1.3 시급 바로 적용 되돌리기 백업
        self.update_base_url = UPDATE_BASE_URL
        self.update_info: Optional[dict] = None

        # 처음 실행이면 검증된 기준 파일을 data 폴더로 복사 (원본은 건드리지 않는다)
        for name, dst in (("employees.json", self.employees_file), ("overrides.json", self.overrides_file)):
            if not dst.exists():
                src = self.engine_dir / name
                if src.exists():
                    dst.write_text(src.read_text(encoding="utf-8"), encoding="utf-8")

        self.lock = threading.RLock()
        self.state = self._load_state()
        self.decisions = self._load_decisions()
        self._deleted_doc: dict = self._load_deleted()
        self._special_doc: dict = self._load_special()
        self._early_doc: dict = self._load_early()
        self._wage_undo_doc: dict = self._load_wage_undo()
        self._result: Any = None
        self._employees_data: dict = read_json(self.employees_file)
        self._overrides_doc: dict = read_json(self.overrides_file)
        self._ov: dict = {}
        self._att_for_month: bool = False
        self._generation = 0
        self._hourly_meta: dict = {}
        self._probation_split: dict = {}   # v1.2 수습 중도 종료 일할 분할(직원명 → 계획)
        self._engine_employees_doc: Optional[dict] = None
        self._special_applied: dict = {}

        if self.state.get("attendance"):
            try:
                self.recompute()
            except Exception:
                traceback.print_exc()

    # ---------------- 저장 ----------------
    def _load_state(self) -> dict:
        if self.state_file.exists():
            try:
                st = read_json(self.state_file)
            except Exception:
                st = {}
        else:
            st = {}
        st.setdefault("month", None)
        st.setdefault("holiday_mode", "count_diff")
        st.setdefault("attendance", None)
        if st.get("holiday_mode") not in ("count_diff", "red_day_15x"):
            st["holiday_mode"] = "count_diff"
        return st

    def _save_state(self) -> None:
        self.state["updated_at"] = now_iso()
        write_json(self.state_file, self.state)

    def _load_decisions(self) -> dict:
        if self.decisions_file.exists():
            try:
                d = read_json(self.decisions_file)
                if isinstance(d.get("months"), dict):
                    return d
            except Exception:
                pass
        return {"months": {}}

    def _save_decisions(self) -> None:
        self.decisions["updated_at"] = now_iso()
        write_json(self.decisions_file, dict(self.decisions, schema_version=1,
                                              note="확인 필요 O/X 결정(로컬 저장). 개인정보는 저장하지 않습니다."))

    def _load_deleted(self) -> dict:
        if self.deleted_file.exists():
            try:
                d = read_json(self.deleted_file)
                if isinstance(d.get("deleted"), list):
                    return d
            except Exception:
                pass
        return {"schema_version": 1, "deleted": []}

    def _save_deleted(self) -> None:
        self._deleted_doc["updated_at"] = now_iso()
        write_json(self.deleted_file, dict(self._deleted_doc, schema_version=1,
                                            note="목록에서 삭제한 직원 백업(되돌리기용, 로컬 저장). 개인정보는 저장하지 않습니다."))

    def _load_special(self) -> dict:
        if self.special_file.exists():
            try:
                d = read_json(self.special_file)
                if isinstance(d.get("months"), dict):
                    return d
            except Exception:
                pass
        return {"schema_version": 1, "months": {}}

    def _save_special(self) -> None:
        self._special_doc["updated_at"] = now_iso()
        write_json(self.special_file, dict(self._special_doc, schema_version=1,
                                           note="특수 유급일(예비군·연차·공가·병가) 월별 지정(로컬 저장). 개인정보는 저장하지 않습니다."))

    def _load_early(self) -> dict:
        if self.early_file.exists():
            try:
                d = read_json(self.early_file)
                if isinstance(d.get("months"), dict):
                    return d
            except Exception:
                pass
        return {"schema_version": 1, "months": {}}

    def _save_early(self) -> None:
        self._early_doc["updated_at"] = now_iso()
        write_json(self.early_file, dict(self._early_doc, schema_version=1,
                                         note="v1.3 조기퇴근 전환(자율 조기퇴근=무급 차감 / 회사 지시=미차감) 월별 지정(로컬 저장). 개인정보는 저장하지 않습니다."))

    def _load_wage_undo(self) -> dict:
        if self.wage_undo_file.exists():
            try:
                d = read_json(self.wage_undo_file)
                if isinstance(d.get("undos"), dict):
                    return d
            except Exception:
                pass
        return {"schema_version": 1, "undos": {}}

    def _save_wage_undo(self) -> None:
        self._wage_undo_doc["updated_at"] = now_iso()
        write_json(self.wage_undo_file, dict(self._wage_undo_doc, schema_version=1,
                                             note="v1.3 [시급 바로 적용] 되돌리기용 이전 직원 정보 백업(로컬 저장). 개인정보는 저장하지 않습니다."))

    @staticmethod
    def _next_del_id(deleted: list[dict]) -> str:
        nums = []
        for d in deleted:
            s = str(d.get("del_id", ""))
            if s.startswith("D") and s[1:].isdigit():
                nums.append(int(s[1:]))
        return f"D{(max(nums) if nums else 0) + 1:02d}"

    @staticmethod
    def _next_emp_id(used_ids: set[str]) -> str:
        nums = []
        for s in used_ids:
            t = str(s)
            if t.startswith("E") and t[1:].isdigit():
                nums.append(int(t[1:]))
        return f"E{(max(nums) if nums else 0) + 1:02d}"

    # ---------------- 특수 유급일 · 시급제 입력 준비 ----------------
    def _apply_special_records(self, records: list[dict], mk: str, year: int,
                               month: int) -> tuple[list[dict], dict]:
        """특수 유급일(예비군·연차·공가·병가)을 09:00–18:00 유급 8H 기록으로 넣는다.

        - 출퇴근 기록이 이미 있는 날(출·퇴근 모두), 재직 기간 밖 날, 없는 직원은 건너뛴다.
        - 같은 날짜의 빈(미기록) 원본 행이 있으면 지우고 특수 유급일 기록으로 바꾼다.
        """
        sp_map = (self._special_doc.get("months") or {}).get(mk) or {}
        applied: dict[tuple[str, str], dict] = {}
        if not sp_map:
            return records, applied
        emps = {e["name"]: e for e in (self._employees_data.get("employees") or [])}
        dim = calendar.monthrange(year, month)[1]
        month_start, month_end = date(year, month, 1), date(year, month, dim)
        drop: set[tuple[str, str]] = set()
        adds: list[dict] = []
        for name, dates in sp_map.items():
            emp = emps.get(name)
            if not emp or not isinstance(dates, dict):
                continue
            hire = date.fromisoformat(emp["hire_date"])
            exit_ = date.fromisoformat(emp["exit_date"]) if emp.get("exit_date") else None
            for dstr, info in sorted(dates.items()):
                typ = str((info or {}).get("type", "") or "").strip()
                if typ not in SPECIAL_DAY_TYPES:
                    continue
                try:
                    dd = date.fromisoformat(dstr)
                except Exception:
                    continue
                if not (month_start <= dd <= month_end):
                    continue
                if dd < hire or (exit_ is not None and dd > exit_):
                    continue
                has_complete = any(
                    r["name"] == name and r["date"] == dd and r["in_min"] is not None and r["out_min"] is not None
                    for r in records
                )
                if has_complete:
                    continue
                drop.add((name, dstr))
                hours = float((info or {}).get("hours") or SPECIAL_DAY_HOURS)
                adds.append({
                    "row_no": None, "date": dd, "name": name, "in_dt": None, "out_dt": None,
                    "in_min": SPECIAL_DAY_IN_MIN, "out_min": SPECIAL_DAY_OUT_MIN,
                    "scheduled": "", "raw_in": "", "raw_out": "", "in_judge": "", "out_judge": "",
                    "manual": "", "reason": f"특수 유급일({typ})",
                })
                applied[(name, dstr)] = {"type": typ, "hours": hours}
        kept = [r for r in records if (r["name"], r["date"].isoformat()) not in drop] if drop else list(records)
        return kept + adds, applied

    @staticmethod
    def _auto_hours(records: list[dict], name: str, year: int, month: int) -> float:
        """출퇴근 기록에서 시급제 직원의 월 인정근로시간(H) 자동 집계(엔진의 근무시간 규칙과 동일)."""
        total = 0.0
        for r in records:
            if r["name"] != name or not r.get("date"):
                continue
            if r["date"].year != year or r["date"].month != month:
                continue
            if r["in_min"] is None or r["out_min"] is None:
                continue
            stay = r["out_min"] - r["in_min"]
            if stay <= 0:
                continue
            brk = pe.break_minutes(stay, 480, 60)
            total += max(0, stay - brk) / 60.0
        return round(total, 2)

    @staticmethod
    def _invert_prorated(target: int, employed_days: int, days_in_month: int) -> int:
        """prorated_amount(월액, 재직일수, 월일수, 1) == target 이 되는 월액을 찾는다(일할 반올림 보정)."""
        if employed_days >= days_in_month:
            return int(target)
        if employed_days <= 0:
            return 0
        x = pe.round_half_up(pe.D(target) * pe.D(days_in_month) / pe.D(employed_days))
        for dx in range(-4, 5):
            cand = max(0, x + dx)
            if pe.prorated_amount(cand, employed_days, days_in_month, 1) == target:
                return cand
        return max(0, x)

    @staticmethod
    def _probation_plan(emp: dict, year: int, month: int, dim: int) -> Optional[dict]:
        """수습 종료일(probation_end)을 이번 달과 대조해 수습 기간을 일할 분할한다(엔진 무수정).

        엔진은 직원마다 월 단위 지급률(probation_rate) 하나만 받는다. 그래서 월 중간에 수습이 끝나면
        앱이 '수습일 90% + 종료 후 100%'를 재직일수로 가중한 유효 지급률을 계산해 넘긴다.
        (엔진의 prorated_amount = 월액 × 지급률 × 재직일수 ÷ 월일수 를 한 번만 반올림하므로
         가중 지급률로 넣어도 구간별 합계와 1원까지 같다.)

        - 월 전체가 수습 기간 → None (기존처럼 엔진이 probation_rate 그대로 계산: 90%)
        - 월 중간에 종료 → mode="split" (유효 지급률)
        - 이번 달 시작 전에 이미 종료 → mode="ended" (100%, 계약 표기는 월급제로)
        """
        try:
            rate0 = float(emp.get("probation_rate", 1.0) or 1.0)
        except Exception:
            rate0 = 1.0
        is_prob = bool(emp.get("probation", False)) or rate0 < 1.0 or "수습" in str(emp.get("contract", "") or "")
        if not is_prob or rate0 >= 1.0:
            return None
        p_end_raw = emp.get("probation_end")
        if not p_end_raw:
            return None  # 종료일 미입력 → 기존처럼 월 전체 수습 90%
        try:
            p_end = date.fromisoformat(str(p_end_raw))
            hire = date.fromisoformat(str(emp["hire_date"]))
            exit_ = date.fromisoformat(str(emp["exit_date"])) if emp.get("exit_date") else None
        except Exception:
            return None
        m_end = date(year, month, dim)
        emp_days = [date(year, month, d) for d in range(1, dim + 1)
                    if hire <= date(year, month, d) and (exit_ is None or date(year, month, d) <= exit_)]
        if not emp_days:
            return None
        prob_days = [x for x in emp_days if x <= p_end]
        full_days = [x for x in emp_days if x > p_end]
        if not prob_days:
            return {
                "mode": "ended", "probation_end": p_end.isoformat(),
                "probation_start": None, "full_start": full_days[0].isoformat(),
                "month_end": m_end.isoformat(),
                "probation_days": 0, "full_days": len(full_days), "employed_days": len(emp_days),
                "base_rate": rate0, "effective_rate": 1.0,
            }
        if not full_days:
            return None  # 이번 달은 전부 수습 기간 → 엔진 그대로
        eff = (rate0 * len(prob_days) + 1.0 * len(full_days)) / len(emp_days)
        base = int(emp.get("base", 0) or 0)
        meal = int(emp.get("meal", 0) or 0)
        return {
            "mode": "split", "probation_end": p_end.isoformat(),
            "probation_start": prob_days[0].isoformat(), "full_start": full_days[0].isoformat(),
            "month_end": m_end.isoformat(),
            "probation_days": len(prob_days), "full_days": len(full_days), "employed_days": len(emp_days),
            "base_rate": rate0, "effective_rate": eff,
            "normal_amount": pe.prorated_amount(base + meal, len(emp_days), dim, 1),
            "split_amount": pe.prorated_amount(base + meal, len(emp_days), dim, str(eff)),
        }

    def _build_engine_doc(self, year: int, month: int, records: list[dict],
                          hourly_meta: dict) -> dict:
        """엔진에 넘길 직원 문서를 만든다. 시급제는 '시급 × 인정 H'를 월 기본급으로 넣고,
        야간·휴일·지각 가산은 엔진에서 닫는다(시급제는 시급 × H 로만 계산)."""
        doc = copy.deepcopy(self._employees_data)
        dim = calendar.monthrange(year, month)[1]
        self._probation_split = {}
        for e in doc.get("employees", []):
            if work_type_of(e) == "시급제":
                continue
            plan = self._probation_plan(e, year, month, dim)
            if not plan:
                continue
            if plan["mode"] == "split":
                e["probation_rate"] = plan["effective_rate"]
            elif plan["mode"] == "ended":
                e["probation_rate"] = 1.0
                e["probation"] = False
                e["contract"] = "월급제"
            self._probation_split[e["name"]] = plan
        for e in doc.get("employees", []):
            if work_type_of(e) != "시급제":
                continue
            raw_rate = e.get("hourly_wage")
            if raw_rate in (None, ""):
                continue
            try:
                rate = int(round(float(raw_rate)))
            except Exception:
                continue
            auto_h = self._auto_hours(records, e["name"], year, month)
            manual = e.get("hourly_hours")
            manual_h: Optional[float] = None
            if manual not in (None, ""):
                try:
                    manual_h = float(manual)
                except Exception:
                    manual_h = None
            hours = manual_h if manual_h is not None else auto_h
            amount = pe.round_half_up(pe.D(rate) * pe.D(str(hours)))
            hire = date.fromisoformat(e["hire_date"])
            exit_ = date.fromisoformat(e["exit_date"]) if e.get("exit_date") else None
            ed = sum(
                1 for day in range(1, dim + 1)
                if hire <= date(year, month, day) and (exit_ is None or date(year, month, day) <= exit_)
            )
            hourly_meta[e["name"]] = {
                "rate": rate, "hours": hours, "auto_hours": auto_h,
                "manual_hours": manual_h,
                "source": "수동 입력" if manual_h is not None else "출퇴근 자동 집계",
                "amount": amount, "employed_days": ed,
            }
            # 엔진: 기본급 = 시급×H (일할 반올림까지 target 그대로), 나머지 가산항목은 0으로
            e["base"] = self._invert_prorated(amount, ed, dim) if ed > 0 else 0
            e["meal"] = 0
            e["position"] = 0
            e["probation"] = False
            e["probation_rate"] = 1.0
            e["hourly_wage"] = None
            e["hourly_wage_confirmed"] = False
            e["lateness_exempt"] = True
            e["fixed_deduction"] = 0
            e["holiday_hours"] = None
        return doc

    def _annotate_special_days(self, res: Any, applied: dict) -> None:
        if not applied:
            return
        for dr in res.days:
            info = applied.get((dr.name, dr.date))
            if not info:
                continue
            label, hours = info["type"], info["hours"]
            dr.status = f"특수 유급일 · {label}(유급 {hours:g}H)"
            note = f"특수 유급일: {label}(유급 {hours:g}H) — 출퇴근 기록 대신 09:00–18:00 유급 {hours:g}시간으로 반영"
            dr.note = f"{dr.note} · {note}" if dr.note else note
            dr.flags.append(f"특수 유급일: {label}(유급 {hours:g}H)")
            dr._special = {"type": label, "hours": hours}

    def _attach_hourly(self, res: Any, hourly_meta: dict) -> None:
        emp_by = {e["name"]: e for e in (self._employees_data.get("employees") or [])}
        for s in res.employees:
            emp = emp_by.get(s.name, {})
            s._work_type = work_type_of(emp) if emp else "월급제"
            plan = self._probation_split.get(s.name)
            if plan and plan.get("mode") == "ended":
                s._work_type = "월급제"
            s._hourly = hourly_meta.get(s.name)
        if not hourly_meta:
            return
        # 시급제는 '통상시급 미확정'이 아니라 시급제 계산이므로 엔진의 통상시급 공란 예외를 뺐는다
        removed = False
        kept = []
        for e in res.exceptions:
            if e.name in hourly_meta and (
                e.text.startswith("통상시급이 기준표에 공란")
                or e.text.startswith("기준 휴무 ")
                or e.text.startswith("기존 최종표에서 '점장 제외'")
            ):
                removed = True
                continue
            kept.append(e)
        if removed:
            res.exceptions = kept
            for i, e in enumerate(res.exceptions, start=1):
                e.no = i

    def _attach_probation_split(self, res: Any) -> None:
        """수습 중도 종료(월 중간) 표시 — 화면·엑셀이 정확한 상태를 보여 주도록 분할 정보를 붙이고,
        엔진이 만든 '수습 90% 적용' 확인필요 문구를 사실대로 고친다(엔진 무수정)."""
        for s in res.employees:
            s._probation_split = self._probation_split.get(s.name)
        for e in res.exceptions:
            plan = self._probation_split.get(e.name)
            if not plan:
                continue
            if plan.get("mode") == "split" and str(e.text).startswith("수습 90% 적용:"):
                minw = int((self._employees_data.get("min_wage_2026") or {}).get("monthly_209h", 0) or 0)
                e.text = (
                    f"수습 90% 중도 종료({plan['probation_end']}): {plan['probation_start'][5:]}~{plan['probation_end'][5:]} "
                    f"{plan['probation_days']}일은 90%, {plan['full_start'][5:]}~{plan['month_end'][5:]} {plan['full_days']}일은 100%로 "
                    f"일할 분할했습니다. 기본급+식대 {plan['normal_amount']:,}원 → {plan['split_amount']:,}원 "
                    f"(유효 지급률 {plan['effective_rate'] * 100:.2f}%). 2026년 최저임금(월 209시간 환산 {minw:,}원)의 "
                    f"90% 특례는 1년 이상 계약·수습 3개월 이내·단순노무 제외·서면 합의가 모두 있어야 합니다."
                )
                e.treatment = (
                    f"수습 90% {plan['probation_days']}일 + 100% {plan['full_days']}일 일할 분할"
                    f"({plan['split_amount']:,}원)"
                )
                e.basis = "수습 종료일 기준 일할 분할(앱 레이어) · 최저임금법 수습 감액 특례 · 근로계약서 확인 필요"

    def _apply_confirmed_adjustments(self, res: Any, ov: dict) -> None:
        """대표님 확정 조정(overrides.json months[M].confirmed_adjustments) — 엔진 무수정 · 앱 레이어.

        - lateness: 원본 출근 시각(actual_in)은 그대로 두고 지각·공제 분만 확정값으로 바꾼다
          (예: 원본 08:37 → 08:30 출근 인정 · 지각 30분 · 공제 30분).
        - scheduled_out: 예정 퇴근을 확정 시각으로 바꾸고 예정 야간·야간수당을 다시 계산한다
          (예: 22:00 → 22:30 인정 · 예정 야간 0.5H → 야간수당 +).
        원본 시각·근거는 일별 note/flags 에 남기고, 엑셀은 patch_confirmed_adjustments_workbooks 가 같은 셀을 고친다.
        """
        cfg = (ov or {}).get("confirmed_adjustments") or {}
        items = cfg.get("items") if isinstance(cfg, dict) else None
        if not items:
            return
        day_by = {(d.name, d.date): d for d in res.days}
        emp_by = {s.name: s for s in res.employees}
        applied: list[dict] = []
        for it in items:
            if not isinstance(it, dict):
                continue
            d = day_by.get((it.get("name"), it.get("date")))
            s = emp_by.get(it.get("name"))
            if d is None or s is None or not getattr(d, "has_record", False):
                continue  # 그 달 출퇴근 파일이 없거나 기록이 없는 날이면 조정할 것이 없다
            typ = it.get("type")
            adj = {"name": s.name, "date": d.date, "type": typ, "by": it.get("by", ""), "note": it.get("note", "")}
            if typ == "lateness" and it.get("late_min") is not None:
                new_late = int(it["late_min"])
                new_ded = int(it.get("deduct_min", pe.lateness_deduct_minutes(new_late)))
                old_late, old_ded = int(d.late_min or 0), int(d.deduct_min or 0)
                d.late_min, d.deduct_min = new_late, new_ded
                s.late_min_total += new_late - old_late
                s.deduct_min_total += new_ded - old_ded
                s.lateness_amount = pe.lateness_amount(s.hourly_wage, s.deduct_min_total) if s.deduct_min_total > 0 else 0
                main = str(d.status or "").split(" · ")[0].strip() or "정상"
                d.status = f"{main} · 지각 {new_late}분(공제 {new_ded}분)" if new_late > 0 else main
                # 같은 날의 자동 '출근 보정 확인' 예외 문구도 확정 내용으로 맞춘다
                for e in res.exceptions:
                    if (e.name == s.name and e.date == d.date
                            and f"지각 {old_late}분 → 공제 {old_ded}분" in str(e.text)):
                        e.text = str(e.text).replace(
                            f"지각 {old_late}분 → 공제 {old_ded}분",
                            f"지각 {new_late}분 → 공제 {new_ded}분(대표님 확정 · 08:30 출근 인정)")
                        e.treatment = f"{e.treatment} · 08:30 출근 인정(대표님 확정)"
                        e.confirmed = "O"
                adj.update({"old_late_min": old_late, "new_late_min": new_late,
                            "old_deduct_min": old_ded, "new_deduct_min": new_ded})
            elif typ == "scheduled_out" and it.get("scheduled_out"):
                new_out = str(it["scheduled_out"])
                new_out_min = pe.hm_to_min(new_out)
                if new_out_min is None:
                    continue
                old_out = d.scheduled_out
                old_night = float(d.night_sched_h or 0.0)
                new_night = pe.scheduled_night_hours(new_out_min)
                old_ot_pay = int(d.ot_pay or 0)
                out_min = pe.hm_to_min(d.actual_out)
                d.scheduled_out = new_out
                d.night_sched_h = round(new_night, 4)
                d.ot_min = max(0, out_min - new_out_min) if out_min is not None else 0
                d.ot_recognized_min = pe.overtime_recognized_minutes(d.ot_min)
                d.ot_pay = pe.overtime_pay(d.ot_min)
                main = str(d.status or "").split(" · ")[0].strip()
                if d.ot_min > 0:
                    main = "연장근무"
                elif main == "연장근무":
                    main = "정상"
                d.status = main
                d.flags = [f for f in (d.flags or []) if not str(f).startswith("야간 차이")]
                if abs(float(d.night_actual_h or 0.0) - new_night) >= 0.08:
                    d.flags.append(f"야간 차이: 예정 {new_night:g}H vs 실제 {d.night_actual_h:g}H")
                s.night_sched_total = round(s.night_sched_total + (new_night - old_night), 4)
                s.night_pay = pe.night_amount(s.hourly_wage, s.night_sched_total) if (s.hourly_wage and s.night_sched_total > 0) else 0
                s.overtime_total += int(d.ot_pay) - old_ot_pay
                adj.update({"old_scheduled_out": old_out, "new_scheduled_out": new_out,
                            "old_night_sched_h": old_night, "new_night_sched_h": round(new_night, 4)})
            else:
                continue
            tag = f"확정 조정({it.get('by', '대표님 확정')}): {it.get('note', '')}".strip()
            d.note = f"{d.note} · {tag}" if d.note else tag
            if tag not in d.flags:
                d.flags.append(tag)
            d._adj = adj
            s.gross = (s.base_pay + s.meal_pay + s.position_pay + s.night_pay + s.holiday_pay
                       - s.lateness_amount - s.fixed_deduction)
            applied.append(adj)
        if not applied:
            return
        t = res.meta["totals"]
        t["lateness"] = sum(s.lateness_amount for s in res.employees)
        t["night"] = sum(s.night_pay for s in res.employees)
        t["gross"] = sum(s.gross for s in res.employees)
        for c in res.checks:
            item = c.get("item", "")
            if item == "일별 지각 공제분 합 = 직원별 지각 공제분 합":
                v = sum(int(d.deduct_min or 0) for d in res.days)
                c["value"] = f"{v}분"
                c["result"] = "통과" if v == sum(s.deduct_min_total for s in res.employees) else "오류"
            elif item == "세전 합계 = 구성항목 합(별도 추가수당 제외)":
                c["value"] = f"{t['gross']:,}원"
        res.meta["confirmed_adjustments_applied"] = applied

    def _apply_overtime_exempt(self, res: Any) -> None:
        """별도 추가근무수당 0원 처리 — 엔진 무수정, 앱 레이어에서 지급액만 0원으로 맞춘다.

        - v1.2: 직원별 제외(점장 등) — employees.json 의 overtime_exempt.
        - v1.4.2: 2026-12 이후 달은 employees.json 설정과 무관하게 전 직원 별도 추가근무수당 0원(미적용).
          2026-11 이하 달은 기존 설정 그대로(11월 공식 명세서 100% 보존).
        - 직원: overtime_total=0 · separate_ot_days=0 (원래 값은 _ot_raw_total/_ot_raw_days 에 보관)
        - 일별: ot_pay=0 (원래 값 _ot_raw_pay · 인정 분 ot_recognized_min 은 참고용으로 유지)
        - 합계: res.meta totals.overtime_separate 재계산, 엔진 검산·법정 비교 문구도 새 합계로 갱신
        """
        mk = f"{res.year:04d}-{res.month:02d}"
        zero_rule = mk >= OVERTIME_ZERO_FROM
        emp_by = {e["name"]: e for e in (self._employees_data.get("employees") or [])}
        exempt_names = {n for n, e in emp_by.items() if bool(e.get("overtime_exempt", False))}
        if zero_rule:
            exempt_names = {s.name for s in res.employees}
        for s in res.employees:
            s._overtime_exempt = s.name in exempt_names
            s._ot_rule_zero = zero_rule
            s._ot_raw_total = int(s.overtime_total or 0)
            s._ot_raw_days = int(s.separate_ot_days or 0)
            if s._overtime_exempt:
                s.overtime_total = 0
                s.separate_ot_days = 0
        if not exempt_names:
            return
        for d in res.days:
            if d.name in exempt_names:
                d._ot_exempt = True
                d._ot_rule_zero = zero_rule
                d._ot_raw_pay = int(d.ot_pay or 0)
                d.ot_pay = 0
        res.meta["overtime_zero_rule"] = zero_rule
        res.meta.setdefault("totals", {})["overtime_separate"] = sum(int(s.overtime_total or 0) for s in res.employees)
        total_ot = int(res.meta["totals"]["overtime_separate"] or 0)
        for c in res.checks:
            if c.get("item") == "별도 추가근무수당이 급여 합계에 미포함":
                c["value"] = f"별도 {total_ot:,}원"
        # 법정 1.5배 비교(엔진 법정검토 예외) — 제외 직원을 뺀 금액으로 다시 계산해 문구를 맞춘다
        legal = pe.D(0)
        for s in res.employees:
            if zero_rule:
                if not s.hourly_wage or not int(getattr(s, "_ot_raw_total", 0) or 0):
                    continue
            elif s._overtime_exempt or not s.hourly_wage or not s.overtime_total:
                continue
            recog_h = sum(d.ot_recognized_min for d in res.days if d.name == s.name) / 60.0
            legal += pe.D(int(s.hourly_wage)) * pe.D(str(recog_h)) * pe.D("1.5")
        legal_i = pe.round_half_up(legal)
        exempt_list = ", ".join(sorted(n for n in exempt_names if any(s.name == n for s in res.employees)))
        for e in res.exceptions:
            if e.name == "전체" and str(e.text).startswith("별도 추가근무수당은"):
                if zero_rule:
                    e.text = (
                        f"별도 추가근무수당은 '첫 30분 제외 + 30분당 5,000원' 정액이지만 2026-12부터 전 직원 미적용(0원)입니다. "
                        f"같은 인정시간을 법정 연장(1.5배)으로 계산하면 {legal_i:,}원이고, 내부 규칙 0원과 {legal_i - total_ot:,}원 차이가 납니다(참고). 첫 30분 제외분은 별도."
                    )
                    e.treatment = "12월부터 전 직원 미적용 → 0원(급여 합계 미포함)"
                    e.impact_won = legal_i - total_ot
                else:
                    e.text = (
                        f"별도 추가근무수당은 '첫 30분 제외 + 30분당 5,000원' 정액입니다. 별도 추가수당 제외 대상"
                        f"({exempt_list})을 빼면 지급 대상은 {total_ot:,}원입니다. 같은 인정시간을 법정 연장(1.5배)으로 "
                        f"계산하면 {legal_i:,}원으로 {legal_i - total_ot:,}원 차이가 납니다. 첫 30분 제외분은 별도."
                    )
                    e.treatment = f"내부 규칙대로 {total_ot:,}원 지급(급여 합계 미포함)"
                    e.impact_won = legal_i - total_ot

    # ---------------- v1.3 자율 조기퇴근 무급 차감 ----------------
    @staticmethod
    def _early_mode(month_ov: dict, name: str, date_str: str) -> tuple[str, bool]:
        """그날의 조기퇴근 처리 방식 — ("auto"|"company", 명시 전환 여부). 기본은 auto(무급 차감)."""
        per_emp = month_ov.get(name) if isinstance(month_ov, dict) else None
        rec = per_emp.get(date_str) if isinstance(per_emp, dict) else None
        if isinstance(rec, dict) and str(rec.get("mode")) in EARLY_LEAVE_OVERRIDE_MODES:
            return str(rec["mode"]), True
        return "auto", False

    def _apply_early_leave_deduction(self, res: Any, mk: str, ov: dict) -> None:
        """v1.3 자율 조기퇴근 무급 차감 — 엔진 무수정, 앱 레이어.

        - 직원별 early_leave_deduct(기본 켜짐) · early_leave_deduct_from(기본 2026-12-01) 이후 날짜만 적용
          → 2026-11 이하(11월 공식 명세서)는 아무것도 바뀌지 않는다.
        - 하루 부족시간(분) = 8H − 엔진 인정근로시간(work_h) − 지각분(late_min)
          → 10분 미만은 무시(지각·반올림 중복 방지) · 0.1H 단위 반올림 → × 통상시급(반올림)
        - 단축근무(short_shifts) · 특수 유급일 · 기록 없는 날은 제외.
        - data/early_leave_overrides.json 로 그날만 'company'(회사 지시 · 미차감) 전환 가능.
        - 직원별 예외 카드 1개(급여영향 · action=early_leave)를 확인 필요 목록에 추가한다.
        """
        emp_by = {e["name"]: e for e in (self._employees_data.get("employees") or [])}
        short_map = (ov or {}).get("short_shifts") or {}
        self._early_doc = self._load_early()
        month_ov = (self._early_doc.get("months") or {}).get(mk) or {}
        totals = res.meta.setdefault("totals", {})

        grand_amt = 0
        grand_tenths = 0
        grand_days = 0
        grand_company = 0
        grand_pending = 0
        any_eligible = False

        for s in res.employees:
            s._early_leave_min_total = 0
            s._early_leave_h_total = 0.0
            s._early_leave_amount = 0
            s._early_leave_days = 0
            s._early_leave_company_days = 0
            s._early_leave_pending_days = 0
            emp = emp_by.get(s.name, {})
            if getattr(s, "_work_type", "") == "시급제" or work_type_of(emp) == "시급제":
                continue  # 시급제는 시급 × 실제 인정시간으로만 계산 — 조기퇴근 차감을 따로 하지 않는다
            deduct_on = bool(emp.get("early_leave_deduct", True))
            start = str(emp.get("early_leave_deduct_from") or EARLY_LEAVE_DEFAULT_FROM)
            hourly = self._ordinary_hourly(s, emp)
            days_info: list[dict] = []
            total_amt = 0
            total_tenths = 0
            auto_days = 0
            company_days = 0
            pending_days = 0
            all_decided = True
            eligible_any = False

            for d in res.days:
                if d.name != s.name:
                    continue
                if not d.has_record or not d.in_employment or d.work_h is None:
                    continue
                if getattr(d, "_special", None):
                    continue
                if (short_map.get(s.name) or {}).get(d.date):
                    continue  # 단축근무는 예정 퇴근 자체가 짧은 날 — 조기퇴근 아님
                if (not deduct_on) or d.date < start:
                    continue  # 2026-12-01 전날(11월 등)은 자동 차감하지 않는다
                short_min = int(round((EARLY_LEAVE_SOLAY_HOURS - float(d.work_h)) * 60)) - int(d.late_min or 0)
                if short_min < EARLY_LEAVE_MIN_MINUTES:
                    continue
                eligible_any = True
                tenths = int(pe.round_half_up(pe.D(short_min) * pe.D(10) / pe.D(60)))
                h_dec = pe.D(tenths) / pe.D(10)
                mode, decided = self._early_mode(month_ov, s.name, d.date)
                waiting = hourly is None
                amount = 0 if (mode == "company" or waiting) else int(
                    pe.round_half_up(pe.D(int(hourly)) * h_dec))
                d._early = {
                    "eligible": True, "min": short_min, "h": float(h_dec), "amount": amount,
                    "mode": mode, "decided": decided, "hourly": hourly,
                    "waiting_wage": waiting, "scheduled_out": d.scheduled_out, "actual_out": d.actual_out,
                }
                if mode == "company":
                    company_days += 1
                else:
                    auto_days += 1
                    total_amt += amount
                    total_tenths += tenths
                    if waiting:
                        pending_days += 1
                if not decided:
                    all_decided = False
                days_info.append({"date": d.date, "h": float(h_dec), "amount": amount, "mode": mode,
                                  "min": short_min, "waiting_wage": waiting,
                                  "scheduled_out": d.scheduled_out, "actual_out": d.actual_out})

            s._early_leave_min_total = sum(x["min"] for x in days_info if x["mode"] != "company")
            s._early_leave_h_total = float(pe.D(total_tenths) / pe.D(10))
            s._early_leave_amount = total_amt
            s._early_leave_days = auto_days
            s._early_leave_company_days = company_days
            s._early_leave_pending_days = pending_days
            if total_amt:
                s.gross = s.gross - total_amt
            grand_amt += total_amt
            grand_tenths += total_tenths
            grand_days += auto_days
            grand_company += company_days
            grand_pending += pending_days
            if not eligible_any:
                continue

            any_eligible = True
            auto_list = [x for x in days_info if x["mode"] != "company"]
            dates_txt = ", ".join(x["date"][5:] for x in auto_list)
            h_txt = f"{float(pe.D(total_tenths) / pe.D(10)):g}"
            if auto_days and pending_days:
                text = (f"조기퇴근 {auto_days}일({dates_txt}): 8시간에 못 미친 {h_txt}H를 무급 차감하려는데 "
                        "통상시급이 비어 있어 0원으로 보류했습니다. 시급을 넣으면 바로 계산됩니다.")
                treatment = f"조기퇴근 {auto_days}일 {h_txt}H · 통상시급 미확정 → 0원 보류"
            elif auto_days:
                text = (f"조기퇴근 {auto_days}일({dates_txt}): 8시간에 못 미친 {h_txt}H를 무급 차감했습니다"
                        f"(8H−인정근로−지각분 · 10분 미만 무시 · 0.1H 단위 × 통상시급 {int(hourly):,}원 = {total_amt:,}원). "
                        "회사 지시로 일찍 간 날은 '회사 지시(미차감)'로 바꿀 수 있습니다.")
                treatment = f"자율 조기퇴근 {auto_days}일 {h_txt}H → {total_amt:,}원 차감"
            else:
                text = (f"조기퇴근 {company_days}일을 '회사 지시(미차감)'로 처리했습니다(0원). "
                        "자율 조기퇴근이면 '무급 차감 적용'으로 바꿀 수 있습니다.")
                treatment = f"회사 지시(미차감) {company_days}일 → 0원"
            if company_days and auto_days:
                treatment += f" · 회사 지시 {company_days}일(미차감)"
            item = pe.ExceptionItem(
                0, "급여영향", s.name, "", text, treatment, -total_amt,
                ("O" if all_decided else ""),
                "자율 조기퇴근 약정서 제4조(무급 휴게시간 제외 · 실제 근무하지 않은 소정근로시간만 차감) · 2026-12-01부터 적용",
            )
            item._early_meta = {
                "days": days_info, "amount": total_amt,
                "auto_days": auto_days, "company_days": company_days,
                "h": float(pe.D(total_tenths) / pe.D(10)), "hourly": hourly,
            }
            res.exceptions.append(item)

        for i, e in enumerate(res.exceptions, start=1):
            e.no = i
        totals["early_leave"] = grand_amt
        totals["early_leave_h"] = float(pe.D(grand_tenths) / pe.D(10))
        totals["early_leave_days"] = grand_days
        totals["early_leave_company_days"] = grand_company
        totals["early_leave_pending_days"] = grand_pending
        if any_eligible:
            totals["gross"] = sum(s.gross for s in res.employees)
            for c in res.checks:
                if str(c.get("item", "")).startswith("세전 합계 = 구성항목 합"):
                    c["value"] = f"{totals['gross']:,}원"
            day_amt = sum(int(((getattr(d, "_early", None) or {}).get("amount") or 0))
                          for d in res.days if (getattr(d, "_early", None) or {}).get("mode") != "company")
            res.checks.append({
                "item": "조기퇴근 차감 합계 = 일별 차감 합",
                "result": "통과" if day_amt == grand_amt else "오류",
                "value": f"{grand_amt:,}원",
                "note": "8H−인정근로−지각분(10분 미만 무시 · 0.1H 단위) × 통상시급",
            })

    # ---------------- v1.4 달력 일별 금액 (그날 번 돈) ----------------
    @staticmethod
    def _ordinary_hourly(s: Any, emp: dict) -> Optional[int]:
        """유효 통상시급(정수 원) — 엔진 값 우선, 비어 있으면 직원 마스터 hourly_wage.

        조기퇴근 무급 차감과 달력 일별 금액이 항상 같은 시급을 쓰도록 한 곳에서 읽는다.
        """
        if s.hourly_wage is not None:
            return int(s.hourly_wage)
        v = _to_int_or_none((emp or {}).get("hourly_wage"))
        return v if (v is not None and v > 0) else None

    def _attach_daily_pay(self, res: Any) -> None:
        """v1.4 달력 일별 금액 — 엔진 무수정, 앱 레이어에서 그날 번 돈과 근거 1줄을 계산한다.

        - 시급제(알바): round(그날 인정근로시간 × 시급) · 특수 유급일은 round(유급 H × 시급)
        - 월급제 / 수습 90%: 그날의 유효 통상시급(수습 기간인 날은 round(통상시급 × 90%),
          수습 종료일(probation_end) 다음 날부터 100%) × min(인정근로시간, 8H)
          + 그날 예정 야간수당(야간 H × 유효시급 × 0.5)
          + 그날 별도 연장 추가수당(30분당 5,000원 · 별도 추가수당 제외 대상인 점장 등은 0원)
        - 특수 유급일(예비군·연차·공가·병가): round(8H × 유효시급) · note "특수 유급일 8H"
        - 일반 휴무(기록 없음)·재직 전후 날: 0 (화면에는 숨김)
        - 통상시급 미확정(None): None (화면에 '시급 미확정')
        주휴·일할·휴일 1.5배 차이로 월 세전 합계와는 소액 다를 수 있다(달력 하단 범례에 안내).
        """
        emp_by = {e["name"]: e for e in (self._employees_data.get("employees") or [])}
        for d in res.days:
            d._daily_pay = 0
            d._daily_pay_note = ""

        for s in res.employees:
            emp = emp_by.get(s.name, {})
            hm = getattr(s, "_hourly", None)
            is_hourly = (getattr(s, "_work_type", "") == "시급제") or (work_type_of(emp) == "시급제")
            if is_hourly:
                rate: Optional[int] = int(hm["rate"]) if hm else self._ordinary_hourly(s, emp)
                manual_h = hm.get("manual_hours") if hm else None
                for d in res.days:
                    if d.name != s.name:
                        continue
                    sp = getattr(d, "_special", None)
                    if sp:
                        hours = float(sp.get("hours") or SPECIAL_DAY_HOURS)
                        if rate is None:
                            d._daily_pay = None
                            d._daily_pay_note = "특수 유급일 8H · 시급 미확정"
                        else:
                            pay = pe.round_half_up(pe.D(rate) * pe.D(str(hours)))
                            d._daily_pay = pay
                            d._daily_pay_note = f"특수 유급일 {hours:g}H × {rate:,}원 = {pay:,}원"
                        continue
                    if not d.has_record or d.work_h is None:
                        continue
                    if rate is None:
                        d._daily_pay = None
                        d._daily_pay_note = "시급 미확정"
                        continue
                    pay = pe.round_half_up(pe.D(rate) * pe.D(str(d.work_h)))
                    note = f"인정 {_fmt_h(d.work_h)}H × {rate:,}원 = {pay:,}원"
                    if manual_h is not None:
                        note += (f" · 수동 {float(manual_h):g}H 기준 월액 {int(hm['amount']):,}원"
                                 "(일별은 출퇴근 기록 기준)")
                    d._daily_pay = pay
                    d._daily_pay_note = note
                continue

            # 월급제 · 수습 90%
            hourly = self._ordinary_hourly(s, emp)  # 조기퇴근 차감과 같은 유효 통상시급
            try:
                prob_rate = float(emp.get("probation_rate", s.probation_rate) or 1.0)
            except Exception:
                prob_rate = 1.0
            is_prob_emp = (bool(emp.get("probation", False)) or prob_rate < 1.0
                           or "수습" in str(emp.get("contract", "") or ""))
            p_end: Optional[date] = None
            if emp.get("probation_end"):
                try:
                    p_end = date.fromisoformat(str(emp["probation_end"]))
                except Exception:
                    p_end = None

            def _eff(day_str: str) -> tuple[Optional[int], bool]:
                """그날의 유효 통상시급과 수습 90% 적용 여부 — 수습 종료일 다음 날부터 100%."""
                if hourly is None:
                    return None, False
                if is_prob_emp and prob_rate < 1.0:
                    dd = date.fromisoformat(day_str)
                    if p_end is None or dd <= p_end:
                        oh = int(pe.round_half_up(pe.D(int(hourly)) * pe.D(str(prob_rate))))
                        return oh, True
                return int(hourly), False

            for d in res.days:
                if d.name != s.name:
                    continue
                sp = getattr(d, "_special", None)
                if sp:
                    hours = float(sp.get("hours") or SPECIAL_DAY_HOURS)
                    oh, _prob = _eff(d.date)
                    if oh is None:
                        d._daily_pay = None
                        d._daily_pay_note = "특수 유급일 8H · 시급 미확정"
                    else:
                        d._daily_pay = pe.round_half_up(pe.D(oh) * pe.D(str(hours)))
                        d._daily_pay_note = "특수 유급일 8H"
                    continue
                if not d.has_record or d.work_h is None:
                    continue
                oh, prob_day = _eff(d.date)
                if oh is None:
                    d._daily_pay = None
                    d._daily_pay_note = "시급 미확정"
                    continue
                hours = min(float(d.work_h), DAILY_PAY_BASE_HOURS)
                base = pe.round_half_up(pe.D(oh) * pe.D(str(round(hours, 4))))
                if prob_day:
                    first = f"수습 90% {oh:,}원 × {_fmt_h(hours)}H = {base:,}원"
                else:
                    first = f"인정 {_fmt_h(hours)}H × {oh:,}원 = {base:,}원"
                if float(d.work_h) > DAILY_PAY_BASE_HOURS + 0.001:
                    first += f"(실근무 {_fmt_h(d.work_h)}H 중 8H 기준)"
                parts: list[str] = [first]
                if (int(d.late_min or 0) > 0 and not s.lateness_exempt
                        and float(d.work_h) < DAILY_PAY_BASE_HOURS - 0.001):
                    parts.append(f"지각 {int(d.late_min)}분 반영")
                early = getattr(d, "_early", None) or {}
                if early.get("eligible"):
                    eh = float(early.get("h", 0.0) or 0.0)
                    if early.get("mode") == "company":
                        parts.append(f"조기퇴근 {eh:g}H 회사 지시(미차감) — 월 총액은 차감 없음")
                    elif early.get("waiting_wage"):
                        parts.append(f"조기퇴근 {eh:g}H 반영 · 시급 미확정")
                    else:
                        parts.append(f"조기퇴근 {eh:g}H 반영(무급 차감)")
                total = base
                nh = float(d.night_sched_h or 0.0)
                if nh > 0:
                    n_pay = pe.round_half_up(pe.D(oh) * pe.D(str(nh)) * pe.D("0.5"))
                    total += n_pay
                    parts.append(f"야간 {nh:g}H × 0.5 = +{n_pay:,}원")
                if int(d.ot_recognized_min or 0) > 0:
                    if bool(getattr(d, "_ot_exempt", False)):
                        if bool(getattr(d, "_ot_rule_zero", False)):
                            parts.append(f"연장 {float(d.ot_recognized_min) / 60.0:g}H 추가수당 없음(12월~)")
                        else:
                            parts.append(f"연장 {float(d.ot_recognized_min) / 60.0:g}H 추가수당 제외(점장)")
                    elif int(d.ot_pay or 0) > 0:
                        total += int(d.ot_pay)
                        parts.append(f"연장 추가수당 +{int(d.ot_pay):,}원")
                d._daily_pay = total
                d._daily_pay_note = " · ".join(parts)

    # ---------------- 계산 ----------------
    def recompute(self) -> None:
        with self.lock:
            mk = self.state.get("month") or current_month()
            if not re.match(r"^\d{4}-\d{2}$", str(mk)):
                mk = current_month()
                self.state["month"] = mk
            year, month = map(int, mk.split("-"))
            self._employees_data = read_json(self.employees_file)
            self._overrides_doc = read_json(self.overrides_file)
            self._special_doc = self._load_special()
            self._early_doc = self._load_early()
            self._wage_undo_doc = self._load_wage_undo()
            ov = (self._overrides_doc.get("months") or {}).get(mk) or {}
            self._ov = ov

            records: list[dict] = []
            warnings: list[str] = []
            self._att_for_month = False
            att = self.state.get("attendance")
            if att:
                p = self.uploads_dir / att.get("stored", "")
                if p.is_file() and att.get("month") == mk:
                    records, warnings = pe.load_attendance(p)
                    self._att_for_month = True

            records, applied = self._apply_special_records(records, mk, year, month)
            self._special_applied = applied
            hourly_meta: dict = {}
            engine_doc = self._build_engine_doc(year, month, records, hourly_meta)
            self._engine_employees_doc = engine_doc
            self._hourly_meta = hourly_meta

            res = pe.compute_month(year, month, engine_doc, records, ov, warnings)
            self._annotate_special_days(res, applied)
            self._attach_hourly(res, hourly_meta)
            self._attach_probation_split(res)
            self._apply_confirmed_adjustments(res, ov)
            self._apply_overtime_exempt(res)
            self._apply_early_leave_deduction(res, mk, ov)
            decisions = (self.decisions.get("months") or {}).get(mk) or {}
            mode = self.state.get("holiday_mode", "count_diff")
            self._apply(res, mk, mode, decisions)
            self._attach_daily_pay(res)
            self._result = res
            self._generation += 1

    def _apply(self, res: Any, mk: str, mode: str, decisions: dict) -> Any:
        # 1) O/X 결정 반영(엔진이 만든 예외에 앱이 확정 상태를 덮어쓴다)
        for e in res.exceptions:
            e._id = make_exception_id(mk, e)
            d = decisions.get(e._id) or {}
            if d.get("status") in ("O", "X"):
                e.confirmed = d["status"]
            e._memo = d.get("memo", "") or ""

        # 2) 휴일 기준 두 가지를 나란히 계산
        for s in res.employees:
            count_hol = s.holiday_pay
            count_gross = s.gross
            red_hol = int(s.red_alt_pay) if s.red_alt_pay is not None else 0
            red_gross = count_gross - count_hol + red_hol
            s._count_holiday = count_hol
            s._count_gross = count_gross
            s._red_holiday = red_hol
            s._red_gross = red_gross

        mc = {
            "count_diff": {
                "gross": sum(s._count_gross for s in res.employees),
                "holiday": sum(s._count_holiday for s in res.employees),
            },
            "red_day_15x": {
                "gross": sum(s._red_gross for s in res.employees),
                "holiday": sum(s._red_holiday for s in res.employees),
            },
        }
        mc["diff"] = {
            "gross": mc["red_day_15x"]["gross"] - mc["count_diff"]["gross"],
            "holiday": mc["red_day_15x"]["holiday"] - mc["count_diff"]["holiday"],
        }
        res.meta["mode_compare"] = mc

        t = res.meta["totals"]
        if mode == "red_day_15x":
            for s in res.employees:
                s.holiday_pay = s._red_holiday
                s.gross = s._red_gross
            t["holiday"] = mc["red_day_15x"]["holiday"]
            t["gross"] = mc["red_day_15x"]["gross"]

        t["confirmed_count"] = sum(1 for e in res.exceptions if e.confirmed == "O")
        t["x_count"] = sum(1 for e in res.exceptions if e.confirmed == "X")
        t["unresolved_count"] = sum(1 for e in res.exceptions if e.confirmed == "")
        res.meta["holiday_mode"] = mode

        recomposed = (t["base"] + t["meal"] + t["position"] + t["night"] + t["holiday"]
                      - t["lateness"] - int(t.get("early_leave", 0) or 0)
                      - sum(s.fixed_deduction for s in res.employees))
        for c in res.checks:
            item = c.get("item", "")
            if item.startswith("세전 합계 = 구성항목 합"):
                c["value"] = f"{t['gross']:,}원"
                c["result"] = "통과" if recomposed == t["gross"] else "오류"
            elif item == "미확정 확인필요 항목":
                c["value"] = f"{t['unresolved_count']}건 / 전체 {len(res.exceptions)}건"
                c["result"] = "확인 필요" if t["unresolved_count"] else "통과"
            elif item == "통상시급 공란 직원":
                missing = [s.name for s in res.employees
                           if s.hourly_wage is None and not getattr(s, "_hourly", None)]
                c["value"] = ", ".join(missing) if missing else "0명"
                c["result"] = "확인 필요" if missing else "통과"
                if missing:
                    pass
                c["note"] = "확인 전까지 야간·휴일·지각 금액 보류(시급제는 시급 × 인정 H로 별도 계산)"
        return res

    # ---------------- 직렬화 ----------------
    def _serialize_day(self, d: Any, hourly: Optional[int]) -> dict:
        status = d.status or ""
        parts = status.split(" · ", 1)
        out = {
            "name": d.name, "date": d.date, "day": d.day, "weekday": d.weekday,
            "in_employment": d.in_employment, "employed_label": d.employed_label,
            "has_record": d.has_record, "day_kind": d.day_kind,
            "holiday_target": d.holiday_target, "holiday_name": d.holiday_name,
            "status": status, "status_main": parts[0], "status_extra": parts[1] if len(parts) > 1 else "",
            "note": d.note, "flags": list(d.flags),
            "actual_in": d.actual_in, "actual_out": d.actual_out,
            "scheduled_in": d.scheduled_in, "scheduled_out": d.scheduled_out,
            "stay_min": d.stay_min, "break_min": d.break_min, "work_h": d.work_h,
            "late_min": d.late_min, "deduct_min": d.deduct_min,
            "night_sched_h": d.night_sched_h, "night_actual_h": d.night_actual_h,
            "ot_min": d.ot_min, "ot_recognized_min": d.ot_recognized_min, "ot_pay": d.ot_pay,
            "ot_exempt": bool(getattr(d, "_ot_exempt", False)),
            "ot_zero_rule": bool(getattr(d, "_ot_rule_zero", False)),
            "ot_pay_raw": int(getattr(d, "_ot_raw_pay", d.ot_pay or 0)),
            "vs8h": round((d.work_h or 0.0) - 8.0, 2) if d.has_record else None,
            "ref_15x": None,
            "is_off": status.startswith("기록없음"),
            "is_partial": status.startswith("출퇴근 미기록"),
            "special": getattr(d, "_special", None),
            "early": (dict(getattr(d, "_early", None)) if getattr(d, "_early", None) else None),
            "early_eligible": bool((getattr(d, "_early", None) or {}).get("eligible")),
            # v1.4 달력 일별 금액 — 그날 번 돈(정수 원 · None=시급 미확정) 과 근거 1줄
            "daily_pay": getattr(d, "_daily_pay", 0),
            "daily_pay_note": getattr(d, "_daily_pay_note", ""),
        }
        if d.holiday_target and d.has_record and hourly:
            h8 = round(min(d.work_h or 0.0, 8.0), 4)
            if h8 > 0:
                out["ref_15x"] = pe.round_half_up(pe.D(hourly) * pe.D(str(h8)) * pe.D("1.5"))
        return out

    # ---------------- v1.3 확인 필요 카드 — 쉬운 말 -------------------------------
    def _suggested_hourly_wage(self, exclude_name: str) -> Optional[int]:
        """통상시급이 비어 있는 직원에게 제안할 동료 시급(확정된 시급 중 가장 많은 금액)."""
        cnt: Counter = Counter()
        for emp in self._employees_data.get("employees") or []:
            if emp.get("name") == exclude_name:
                continue
            hw = emp.get("hourly_wage")
            if hw in (None, "") or not emp.get("hourly_wage_confirmed", True):
                continue
            try:
                cnt[int(hw)] += 1
            except Exception:
                pass
        if not cnt:
            return None
        return sorted(cnt.items(), key=lambda kv: (-kv[1], kv[0]))[0][0]

    @staticmethod
    def _clip_text(text: str, limit: int = 150) -> str:
        t = re.sub(r"\s+", " ", str(text or "")).strip()
        return t if len(t) <= limit else t[: limit - 1].rstrip() + "…"

    def _friendly_exception(self, e: Any) -> dict:
        """엔진·앱 예외 문구 → 화면용 쉬운 말(제목 · 설명 1~2줄 · 바로 실행 버튼 종류)."""
        name = str(e.name or "")
        t = str(e.text or "")
        dt = str(e.date or "")
        d5 = dt[5:] if len(dt) == 10 else dt
        title, desc = "", ""
        action: Optional[str] = None
        meta: Optional[dict] = None

        if t.startswith("통상시급이 기준표에 공란"):
            title = f"{name} · 통상시급이 비어 있어요"
            desc = "지금은 야간·휴일·지각 공제를 0원으로 잡아 뒀어요. 시급을 넣으면 바로 다시 계산됩니다."
            action = "hourly_wage"
            meta = {"name": name, "suggested": self._suggested_hourly_wage(name)}
        elif t.startswith("지각 공제분"):
            title = f"{name} · 지각 공제가 시급 때문에 빠졌어요"
            desc = "지각이 있는데 시급이 비어 있어 아직 빼지 않았어요. 시급을 넣으면 자동으로 공제됩니다."
            action = "hourly_wage"
            meta = {"name": name, "suggested": self._suggested_hourly_wage(name)}
        elif "통상시급이 없어 휴일근무수당" in t:
            title = f"{name} · 휴일수당이 시급 때문에 빠졌어요"
            desc = "덜 쉰 날의 휴일수당을 시급이 없어 0원으로 뒀어요. 시급을 넣으면 바로 계산됩니다."
            action = "hourly_wage"
            meta = {"name": name, "suggested": self._suggested_hourly_wage(name)}
        elif t.startswith("조기퇴근"):
            em = getattr(e, "_early_meta", None) or {}
            auto_days = int(em.get("auto_days", 0) or 0)
            company_days = int(em.get("company_days", 0) or 0)
            total = int(em.get("amount", 0) or 0)
            if auto_days:
                title = f"{name} · 조기퇴근 {auto_days}일 {float(em.get('h', 0.0)):g}H 무급 차감했어요"
            else:
                title = f"{name} · 조기퇴근 {company_days}일 회사 지시(미차감)"
            desc = ("8시간에 못 미친 시간을 시급과 함께 뺐어요. 회사 지시로 일찍 간 날은 '회사 지시(미차감)'로 바꿔 주세요."
                    if auto_days else "회사 지시로 일찍 간 것으로 처리해 0원이에요. 자율 조기퇴근이면 '무급 차감 적용'을 눌러 주세요.")
            action = "early_leave"
            meta = {"name": name, "days": em.get("days", []), "amount": total,
                    "auto_days": auto_days, "company_days": company_days}
        elif t.startswith("실제 출근") and "예정 출근" in t:
            m = re.search(r"실제 출근\s*([\d:]+)\s*→\s*예정 출근\s*([\d:]+)", t)
            m2 = re.search(r"지각 (\d+)분 → 공제 (\d+)분", t)
            sched = m.group(2) if m else ""
            actual = m.group(1) if m else ""
            if "출근 인정" in t or "대표님 확정" in t:
                title = f"{name} · {d5} 출근 시각 대표님 확정"
                desc = "실제 출근 기록을 대표님 확정 출근 시각으로 반영했어요."
            else:
                title = f"{name} · {d5} 출근 시각을 {sched}으로 봤어요"
                desc = f"실제 출근은 {actual}인데 규칙(±10분) 밖이라 {sched} 출근으로 계산했어요."
                if m2:
                    desc += f" 지각 {m2.group(1)}분 → 공제 {m2.group(2)}분으로 반영했습니다."
        elif t.startswith("단축근무"):
            m = re.search(r"단축근무 (\d+)일", t)
            n = m.group(1) if m else ""
            title = f"{name} · 단축근무 {n}일은 13:00 퇴근으로 봤어요"
            desc = "근무표가 없어서 예정 퇴근을 13:00으로 잡았어요. 실제와 다르면 알려 주세요."
        elif t.startswith("휴일근무 ") and "기준표 예시" in t:
            m = re.search(r"휴일근무 (\d+)일을 (\d+)시간으로", t)
            title = f"{name} · 휴일 인정시간을 {m.group(2) if m else '5'}시간으로 계산했어요"
            desc = "기준표 예시대로 계산했어요. 8시간 기준이면 금액이 달라져요."
        elif t.startswith("휴일근무수당을 기준표 예시대로"):
            title = f"{name} · 휴일수당 기준을 확인해 주세요"
            desc = self._clip_text(t, 150)
        elif t.startswith("빈 출퇴근 기록"):
            m = re.search(r"빈 출퇴근 기록 (\d+)일", t)
            b = re.search(r"기준 휴무 (\d+)일 대비 실제 휴무 (\d+)일", t)
            n = m.group(1) if m else ""
            title = f"{name} · 빈 출퇴근 {n}일은 휴무로 봤어요"
            desc = f"기록이 없는 {n}일은 결근이 아니라 휴무로 처리했어요."
            if b:
                desc += f" 기준 휴무 {b.group(1)}일 중 실제 휴무 {b.group(2)}일이에요."
        elif "점장 제외" in t:
            title = f"{name} · 지각 공제 제외 대상이에요"
            desc = "지각 공제를 하지 않는 직원이에요."
        elif t.startswith("수습 90% 적용"):
            title = f"{name} · 수습 90%를 적용했어요"
            desc = "수습 기간이라 기본급·식대를 90%로 계산했어요. 최저임금 90% 특례 요건을 확인해 주세요."
        elif t.startswith("수습 90% 월액"):
            title = f"{name} · 최저임금보다 낮을 수 있어요"
            desc = "수습 90% 월액이 2026년 최저임금 월 환산액보다 낮아요. 특례 요건이 안 되면 차액을 더 줘야 해요."
        elif t.startswith("부분 재직"):
            title = f"{name} · 부분 재직 최저임금을 확인해 주세요"
            desc = "일할 계산한 금액도 최저임금 이상인지 확인이 필요해요."
        elif t.startswith("별도 추가근무수당은"):
            if "미적용(0원)" in t or "12월부터" in t:
                title = "전체 · 별도 추가근무수당 12월부터 미적용"
                desc = "2026-12부터 전 직원 별도 추가근무수당은 0원입니다. 같은 시간을 법정 1.5배로 계산한 금액은 참고용이에요."
            else:
                title = "전체 · 별도 추가근무수당이 법정 연장수당보다 적어요"
                desc = "30분당 5,000원 정액으로 지급해요. 같은 시간을 법정 1.5배로 계산하면 금액이 달라져요."
        elif t.startswith("빨간날(토·일·공휴일) 기준"):
            title = f"{name} · 휴일 기준을 바꾸면 금액이 달라져요"
            desc = "지금은 '덜 쉰 날 개수' 기준이에요. 화면 위에서 '날짜별 빨간날 1.5배'로 바꾸면 금액이 달라져요."
        elif t.startswith("예정 야간시간과 실제"):
            title = f"{name} · 야간시간이 예정과 실제가 달라요"
            desc = "예정 퇴근 시각 기준으로 계산했어요. 실제 22시 이후 근무와 차이가 있는 날이 있어요."
        elif t.startswith("8시간 이상 근무한 날은 근태기에"):
            title = "전체 · 휴게 1시간을 일괄로 뺐어요"
            desc = "8시간 이상 근무한 날은 근태기에 휴게 기록이 없어 1시간을 뺐어요. 실제로 못 쉰 날이 있으면 알려 주세요."
        elif t.startswith("예정 퇴근") and "일찍" in t:
            m = re.search(r"예정 퇴근 ([\d:]+)보다 (\d+)분 일찍 ([\d:]+)에", t)
            title = (f"{name} · {d5} {m.group(2)}분 조기 퇴근이에요" if m else f"{name} · {d5} 조기 퇴근이에요")
            desc = ("기존 최종표에는 '매장 조기 마감'이었어요. 회사 지시가 맞는지 확인해 주세요." if "조기 마감" in t
                    else "사유를 확인해 주세요.")
        elif t.startswith("원본 퇴근은"):
            title = f"{name} · {d5} 퇴근 시각을 확인해 주세요"
            desc = self._clip_text(t, 150)
        elif "조퇴" in t and "이틀" in t:
            title = f"{name} · 조퇴 이틀의 처리 방법을 정해 주세요"
            desc = "조퇴로 예정보다 일찍 퇴근했어요. 유급·무급·연차 중 어떻게 처리할지 정해 주세요."
        elif "퇴사 확정" in t:
            title = f"{name} · {d5 or '이번 달'} 퇴사 확정"
            desc = "퇴사일까지 재직일수로 일할 계산했어요. 다음 달부터는 자동으로 빠집니다."
        elif "연차수당" in t or "미사용 연차" in t:
            title = f"{name} · 퇴사자 연차수당을 확인해 주세요"
            desc = self._clip_text(t, 150)
        elif "대표님 확정" in t:
            title = f"{name} · {d5 or '이번 달'} 대표님 확정"
            desc = self._clip_text(t, 150)
        elif "기존 최종표" in t:
            title = f"{name} · 기존 최종표 기준으로 봤어요"
            desc = self._clip_text(t, 150)
        else:
            head = (name if name and name != "전체" else "전체")
            first = re.split(r"[.。\n]", t.strip())[0]
            title = f"{head} · {self._clip_text(first, 34)}"
            desc = self._clip_text(t, 150)
        return {"title": title, "desc": desc, "action": action, "action_meta": meta}

    def _serialize_result(self) -> dict:
        res = self._result
        mode = self.state.get("holiday_mode", "count_diff")
        emps = []
        hourly_by_name: dict[str, Optional[int]] = {}
        emp_master = {e["name"]: e for e in (self._employees_data.get("employees") or [])}
        for s in res.employees:
            hourly_by_name[s.name] = s.hourly_wage
            hm = getattr(s, "_hourly", None)
            me = emp_master.get(s.name, {})
            emps.append({
                "name": s.name, "role": s.role, "contract": s.contract,
                "work_type": getattr(s, "_work_type", "월급제"),
                "probation_end": me.get("probation_end"),
                "early_leave_deduct": bool(me.get("early_leave_deduct", True)),
                "early_leave_deduct_from": me.get("early_leave_deduct_from") or EARLY_LEAVE_DEFAULT_FROM,
                "early_leave_amount": int(getattr(s, "_early_leave_amount", 0) or 0),
                "early_leave_h_total": float(getattr(s, "_early_leave_h_total", 0.0) or 0.0),
                "early_leave_min_total": int(getattr(s, "_early_leave_min_total", 0) or 0),
                "early_leave_days": int(getattr(s, "_early_leave_days", 0) or 0),
                "early_leave_company_days": int(getattr(s, "_early_leave_company_days", 0) or 0),
                "early_leave_pending_days": int(getattr(s, "_early_leave_pending_days", 0) or 0),
                "hourly_rate": hm["rate"] if hm else None,
                "hourly_hours_effective": hm["hours"] if hm else None,
                "hourly_hours_auto": hm["auto_hours"] if hm else None,
                "hourly_hours_manual": hm["manual_hours"] if hm else None,
                "hourly_hours_source": hm["source"] if hm else None,
                "hourly_pay": hm["amount"] if hm else None,
                "hire_date": s.hire_date, "exit_date": s.exit_date, "active": s.active,
                "employed_days": s.employed_days, "work_days": s.work_days, "off_days": s.off_days,
                "post_exit_days": s.post_exit_days, "pre_hire_days": s.pre_hire_days,
                "baseline_off": s.baseline_off, "actual_off": s.actual_off,
                "holiday_diff": s.holiday_diff, "holiday_short_days": s.holiday_short_days,
                "holiday_hours": s.holiday_hours, "holiday_hours_source": s.holiday_hours_source,
                "work_h_total": round(s.work_h_total, 2),
                "night_sched_total": s.night_sched_total, "night_actual_total": s.night_actual_total,
                "late_min_total": s.late_min_total, "deduct_min_total": s.deduct_min_total,
                "lateness_amount": s.lateness_amount,
                "hourly_wage": s.hourly_wage, "hourly_confirmed": bool(s.hourly_confirmed),
                "probation_rate": float(s.probation_rate), "lateness_exempt": bool(s.lateness_exempt),
                "overtime_exempt": bool(getattr(s, "_overtime_exempt", False)),
                "overtime_zero_rule": bool(getattr(s, "_ot_rule_zero", False)),
                "probation_split": getattr(s, "_probation_split", None),
                "month_base": s.month_base, "month_meal": s.month_meal, "month_position": s.month_position,
                "fixed_deduction": s.fixed_deduction,
                "base_pay": s.base_pay, "meal_pay": s.meal_pay, "position_pay": s.position_pay,
                "night_pay": s.night_pay, "holiday_pay": s.holiday_pay, "overtime_total": s.overtime_total,
                "overtime_total_raw": int(getattr(s, "_ot_raw_total", s.overtime_total or 0)),
                "separate_ot_days_raw": int(getattr(s, "_ot_raw_days", s.separate_ot_days or 0)),
                "gross": s.gross, "flags": list(s.flags), "notes": s.notes,
                "separate_ot_days": s.separate_ot_days, "rest_weekdays": s.rest_weekdays,
                "red_work_days": s.red_work_days, "red_work_hours": s.red_work_hours,
                "red_alt_pay": s.red_alt_pay,
                # 두 기준 비교용
                "count_holiday": getattr(s, "_count_holiday", s.holiday_pay),
                "count_gross": getattr(s, "_count_gross", s.gross),
                "red_holiday": getattr(s, "_red_holiday", 0),
                "red_gross": getattr(s, "_red_gross", s.gross),
                "diff_holiday": getattr(s, "_red_holiday", 0) - getattr(s, "_count_holiday", s.holiday_pay),
                "diff_gross": getattr(s, "_red_gross", s.gross) - getattr(s, "_count_gross", s.gross),
            })

        days = [self._serialize_day(d, hourly_by_name.get(d.name)) for d in res.days]
        exceptions = []
        for e in res.exceptions:
            fr = self._friendly_exception(e)
            exceptions.append({
                "id": getattr(e, "_id", ""), "no": e.no, "kind": e.kind, "name": e.name, "date": e.date,
                "text": e.text, "treatment": e.treatment, "impact_won": e.impact_won,
                "confirmed": e.confirmed, "memo": getattr(e, "_memo", ""), "basis": e.basis,
                "title": fr["title"], "desc": fr["desc"], "action": fr["action"],
                "action_meta": fr["action_meta"],
            })

        holidays_map = pe.holidays_for(res.year, self._ov.get("extra_holidays"))
        holiday_list = [
            {"date": d.isoformat(), "day": d.day, "name": nm}
            for d, nm in sorted(holidays_map.items()) if d.year == res.year and d.month == res.month
        ]

        active_names = {s.name for s in res.employees}
        excluded = []
        for emp in self._employees_data.get("employees", []):
            if emp.get("name") in active_names:
                continue
            if emp.get("exit_date") and str(emp["exit_date"]) < res.month_start:
                reason = f"{emp['exit_date']} 퇴사 → 자동 제외"
            elif emp.get("hire_date") and str(emp["hire_date"]) > res.month_end:
                reason = f"{emp['hire_date']} 입사 예정 → 아직 제외"
            else:
                reason = "이번 달 계산 대상이 아닙니다"
            excluded.append({"name": emp.get("name", ""), "role": emp.get("role", ""), "reason": reason,
                             "exit_date": emp.get("exit_date"), "hire_date": emp.get("hire_date")})

        return {
            "month": f"{res.year:04d}-{res.month:02d}",
            "year": res.year, "month_num": res.month,
            "overtime_zero_rule": bool(res.meta.get("overtime_zero_rule", f"{res.year:04d}-{res.month:02d}" >= OVERTIME_ZERO_FROM)),
            "overtime_zero_from": OVERTIME_ZERO_FROM,
            "overtime_zero_note": OVERTIME_ZERO_NOTE,
            "days_in_month": res.days_in_month,
            "month_start": res.month_start, "month_end": res.month_end,
            "holiday_mode": mode,
            "totals": res.meta["totals"],
            "mode_compare": res.meta.get("mode_compare", {}),
            "employees": emps,
            "days": days,
            "exceptions": exceptions,
            "checks": res.checks,
            "warnings": res.warnings,
            "holiday_count": res.meta.get("holiday_count", 0),
            "holidays": holiday_list,
            "excluded": excluded,
            "attendance_for_month": self._att_for_month,
        }

    def _available_months(self) -> list[dict]:
        """정산 월 목록 — 2026-01부터 이번 달(과 다음 달)까지, 최신 월이 맨 위(역순).
        2025년 항목은 넣지 않는다. 업로드한 출퇴근 파일·상태·예외가 다른 달이면 그 달만 추가한다."""
        today = date.today()
        keys: set[str] = set()
        cur_y, cur_m = today.year, today.month
        # 2026-01 ~ 이번 달
        if cur_y >= 2026:
            for m in range(1, cur_m + 1):
                keys.add(f"2026-{m:02d}")
            # 다음 달까지 (미리보기용)
            ny, nm = (cur_y + 1, 1) if cur_m == 12 else (cur_y, cur_m + 1)
            keys.add(f"{ny:04d}-{nm:02d}")
        else:
            keys.add(current_month())
        extra: set[str] = set()
        if self.state.get("month"):
            extra.add(str(self.state["month"]))
        att = self.state.get("attendance")
        if att and att.get("month"):
            extra.add(str(att["month"]))
        for k in (self._overrides_doc.get("months") or {}).keys():
            extra.add(str(k))
        for k in (self._special_doc.get("months") or {}).keys():
            extra.add(str(k))
        for k in extra:
            if re.match(r"^\d{4}-\d{2}$", k) and not k.startswith("2025-"):
                keys.add(k)
        good = sorted(keys, reverse=True)
        return [{"key": k, "label": month_label(k)} for k in good]

    def _overrides_summary(self) -> list[str]:
        ov = self._ov or {}
        out: list[str] = []
        ss = ov.get("short_shifts") or {}
        for name, dates in ss.items():
            ds = sorted(dates)
            if ds:
                out.append(f"{name} 단축근무 {len(ds)}일 ({', '.join(x[5:] for x in ds)})")
        dn = ov.get("day_notes") or {}
        for name, dates in dn.items():
            items = [f"{k[5:]} {v.get('status', '')}".strip() for k, v in sorted(dates.items())]
            if items:
                out.append(f"{name} 메모 {len(items)}일 ({', '.join(items)})")
        hh = ov.get("holiday_hours_override") or {}
        for name, v in hh.items():
            out.append(f"{name} 휴일 인정시간 {v.get('hours')}시간")
        cf = ov.get("confirmed") or {}
        for name, v in cf.items():
            out.append(f"{name} 확정 — {v.get('note', '')}")
        me = ov.get("manual_exceptions") or []
        if me:
            out.append(f"수동 확인 항목 {len(me)}건")
        if ov.get("extra_holidays"):
            out.append(f"추가 공휴일 {len(ov['extra_holidays'])}일")
        return out

    def payload(self) -> dict:
        with self.lock:
            st = self.state
            out: dict[str, Any] = {
                "ok": True,
                "app": {"id": APP_ID, "name": APP_TITLE, "version": APP_VERSION, "store": STORE_NAME},
                "today": date.today().isoformat(),
                "month": st.get("month") or current_month(),
                "month_label": month_label(st.get("month") or current_month()),
                "available_months": self._available_months(),
                "holiday_mode": st.get("holiday_mode", "count_diff"),
                "attendance": st.get("attendance"),
                "has_result": self._result is not None,
                "employees_master": self._employees_data,
                "deleted_employees": list(self._deleted_doc.get("deleted") or []),
                "special_days_month": ((self._special_doc.get("months") or {}).get(st.get("month") or current_month()) or {}),
                "special_day_types": list(SPECIAL_DAY_TYPES),
                "early_leave_overrides_month": ((self._early_doc.get("months") or {}).get(st.get("month") or current_month()) or {}),
                "wage_undo": {k: (v.get("at") if isinstance(v, dict) else None)
                              for k, v in (self._wage_undo_doc.get("undos") or {}).items()},
                "update_info": self.update_info,
                "data_dir": str(self.data_dir),
            }
            try:
                import openpyxl  # noqa: F401
                out["openpyxl_ok"] = True
            except Exception:
                out["openpyxl_ok"] = False
            if self._result is not None:
                out["result"] = self._serialize_result()
                out["overrides_month"] = self._ov
                out["overrides_summary"] = self._overrides_summary()
            return out

    # ---------------- 업로드 ----------------
    def handle_upload(self, raw: bytes, filename: str) -> dict:
        if not raw:
            raise ApiError("올린 파일이 비어 있습니다.")
        if len(raw) > MAX_UPLOAD_BYTES:
            raise ApiError("파일이 너무 큽니다(최대 20MB).")
        if raw[:2] != b"PK":
            raise ApiError("엑셀(.xlsx) 파일이 아닙니다. 출퇴근 원본 엑셀(.xlsx)을 올려 주세요.")
        try:
            import openpyxl  # noqa: F401
        except Exception:
            raise ApiError("이 컴퓨터에 openpyxl(엑셀 읽기 부품)이 없습니다. '실행하기'를 다시 더블클릭하면 자동으로 설치됩니다.")

        digest = hashlib.sha1(raw).hexdigest()[:12]
        stored = self.uploads_dir / f"attendance-{digest}.xlsx"
        tmp = self.uploads_dir / f"attendance-{digest}.uploading.xlsx"
        tmp.write_bytes(raw)
        try:
            records, warnings = pe.load_attendance(tmp)
        except Exception as exc:  # 잘못된 파일
            tmp.unlink(missing_ok=True)
            raise ApiError(f"출퇴근 엑셀을 읽지 못했습니다. 근태 엑셀 원본인지 확인해 주세요. ({exc})")
        if not records:
            tmp.unlink(missing_ok=True)
            raise ApiError("엑셀 안에 출퇴근 기록이 없습니다.")

        filename = (filename or stored.name).strip() or stored.name
        detected = detect_month(records, filename) or current_month()

        with self.lock:
            old = self.state.get("attendance") or {}
            os.replace(tmp, stored)
            if old.get("stored") and old["stored"] != stored.name:
                (self.uploads_dir / old["stored"]).unlink(missing_ok=True)
            self.state["attendance"] = {
                "filename": filename, "stored": stored.name, "size": len(raw),
                "uploaded_at": now_iso(), "month": detected, "rows": len(records),
            }
            self.state["month"] = detected
            self._save_state()
            self.recompute()
            return self.payload()

    # ---------------- 재계산 (설정 변경) ----------------
    def handle_recalc(self, body: dict) -> dict:
        if not isinstance(body, dict):
            raise ApiError("요청 형식이 올바르지 않습니다.")
        with self.lock:
            mk = self.state.get("month") or current_month()

            if "month" in body and isinstance(body["month"], str):
                if not re.match(r"^\d{4}-\d{2}$", body["month"]):
                    raise ApiError("정산 월은 YYYY-MM 형식이어야 합니다.")
                self.state["month"] = body["month"]
                mk = body["month"]

            if "holiday_mode" in body:
                mode = body["holiday_mode"]
                if mode not in ("count_diff", "red_day_15x"):
                    raise ApiError("휴일 기준은 count_diff 또는 red_day_15x 만 가능합니다.")
                self.state["holiday_mode"] = mode

            if "decisions" in body:
                dec = body["decisions"]
                if not isinstance(dec, dict):
                    raise ApiError("확인값 형식이 올바르지 않습니다.")
                months = self.decisions.setdefault("months", {})
                month_dec = months.setdefault(mk, {})
                for eid, val in dec.items():
                    if val in ("", None):
                        month_dec.pop(eid, None)
                        continue
                    if isinstance(val, str):
                        val = {"status": val, "memo": ""}
                    if not isinstance(val, dict) or val.get("status") not in ("O", "X", "", None):
                        raise ApiError("O/X 값이 올바르지 않습니다.")
                    if not val.get("status"):
                        month_dec.pop(eid, None)
                        continue
                    month_dec[eid] = {"status": val["status"], "memo": str(val.get("memo", "") or ""),
                                      "at": now_iso()}
                self._save_decisions()

            if "employees" in body:
                doc = sanitize_employees_doc(body["employees"])
                write_json(self.employees_file, doc)
                self._employees_data = doc

            if "special_day" in body:
                self._set_special_day(body["special_day"], mk)

            if "early_leave" in body:
                self._set_early_leave(body["early_leave"], mk)

            if "hourly_wage_apply" in body:
                self._apply_hourly_wage(body["hourly_wage_apply"])

            if "hourly_wage_undo" in body:
                self._undo_hourly_wage(body["hourly_wage_undo"])

            if "overrides_month" in body:
                ov = body["overrides_month"]
                if ov is None:
                    ov = {}
                if not isinstance(ov, dict):
                    raise ApiError("이번 달 예외는 JSON 개체({...})여야 합니다.")
                odoc = read_json(self.overrides_file) if self.overrides_file.exists() else {"schema_version": 1, "months": {}}
                odoc.setdefault("months", {})[mk] = ov
                write_json(self.overrides_file, odoc)
                self._overrides_doc = odoc

            self._save_state()
            if self._result is not None or self.state.get("attendance"):
                self.recompute()
            return self.payload()

    # ---------------- v1.3 조기퇴근 전환 · 시급 바로 적용 ----------------
    def _set_early_leave(self, le: Any, mk: str) -> None:
        """달력 칸·확인 카드에서 조기퇴근 처리 방식을 바꾼다 — early_leave_overrides.json 저장.

        date 가 있으면 그날만, 없으면 그 직원의 이번 달 조기퇴근 대상 날 전체에 적용한다.
        mode: auto(자율 조기퇴근 · 무급 차감) / company(회사 지시 · 미차감)
        """
        if not isinstance(le, dict):
            raise ApiError("조기퇴근 설정 요청 형식이 올바르지 않습니다.")
        name = str(le.get("name") or "").strip()
        mode = str(le.get("mode") or "").strip()
        dstr = str(le.get("date") or "").strip()
        if not name or mode not in EARLY_LEAVE_OVERRIDE_MODES:
            raise ApiError("조기퇴근 설정 형식이 올바르지 않습니다.")
        self._early_doc = self._load_early()
        months = self._early_doc.setdefault("months", {})
        mrec = months.setdefault(mk, {})
        emp_rec = mrec.setdefault(name, {})
        if dstr:
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", dstr) or dstr[:7] != mk:
                raise ApiError("조기퇴근 날짜는 지금 보고 있는 정산 월의 날짜여야 합니다.")
            emp_rec[dstr] = {"mode": mode, "at": now_iso()}
        else:
            target_dates: list[str] = []
            if self._result is not None:
                for d in self._result.days:
                    if d.name == name and (getattr(d, "_early", None) or {}).get("eligible"):
                        target_dates.append(d.date)
            if not target_dates:
                raise ApiError("이번 달에 조기퇴근 차감 대상 날이 없습니다.", 404)
            for ds in target_dates:
                emp_rec[ds] = {"mode": mode, "at": now_iso()}
        self._save_early()

    def _apply_hourly_wage(self, req: Any) -> None:
        """[동료 시급 바로 적용] — 직원의 통상시급을 저장하고 이전 직원 정보를 되돌리기용으로 백업한다."""
        if not isinstance(req, dict):
            raise ApiError("시급 적용 요청 형식이 올바르지 않습니다.")
        name = str(req.get("name") or "").strip()
        wage = _to_int_or_none(req.get("wage"))
        if not name or wage is None or wage <= 0:
            raise ApiError("적용할 시급을 확인해 주세요.")
        doc = read_json(self.employees_file)
        emps = doc.get("employees") or []
        target = next((e for e in emps if str(e.get("name")) == name), None)
        if target is None:
            raise ApiError(f"'{name}' 직원을 직원 목록에서 찾지 못했습니다.", 404)
        self._wage_undo_doc = self._load_wage_undo()
        self._wage_undo_doc.setdefault("undos", {})[name] = {
            "employee": copy.deepcopy(target), "at": now_iso(), "applied_wage": wage,
        }
        target["hourly_wage"] = wage
        target["hourly_wage_confirmed"] = True
        doc = sanitize_employees_doc(doc)
        write_json(self.employees_file, doc)
        self._employees_data = doc
        self._save_wage_undo()

    def _undo_hourly_wage(self, req: Any) -> None:
        """[시급 바로 적용] 되돌리기 — 백업해 둔 이전 직원 정보로 되돌린다."""
        if not isinstance(req, dict):
            raise ApiError("되돌리기 요청 형식이 올바르지 않습니다.")
        name = str(req.get("name") or "").strip()
        self._wage_undo_doc = self._load_wage_undo()
        undos = self._wage_undo_doc.setdefault("undos", {})
        rec = undos.pop(name, None)
        if not isinstance(rec, dict) or not isinstance(rec.get("employee"), dict):
            raise ApiError("되돌릴 시급 기록이 없습니다.", 404)
        prev = rec["employee"]
        doc = read_json(self.employees_file)
        emps = doc.get("employees") or []
        idx = next((i for i, e in enumerate(emps) if str(e.get("name")) == name), None)
        if idx is None:
            raise ApiError(f"'{name}' 직원을 직원 목록에서 찾지 못했습니다.", 404)
        emps[idx] = prev
        doc = sanitize_employees_doc(doc)
        write_json(self.employees_file, doc)
        self._employees_data = doc
        self._save_wage_undo()

    # ---------------- v1.3 자동 업데이트 확인 · 적용 ----------------
    def check_update(self, timeout: float = UPDATE_TIMEOUT) -> dict:
        res = fetch_update_index(self.update_base_url, timeout=timeout)
        out: dict[str, Any] = {"ok": bool(res.get("ok")), "current": APP_VERSION, "update_available": False}
        if not res.get("ok"):
            out["error"] = res.get("error", "")
            self.update_info = out
            return out
        info = res["info"]
        latest = str(info.get("version", ""))
        out["latest"] = latest
        out["notes"] = str(info.get("notes", ""))
        out["update_available"] = is_newer_version(latest, APP_VERSION)
        out["base_url"] = res.get("base_url")
        self.update_info = out
        return out

    def apply_update(self) -> dict:
        res = fetch_update_index(self.update_base_url)
        if not res.get("ok"):
            return {"ok": False, "error": "업데이트 정보를 불러오지 못했습니다. 인터넷 연결을 확인해 주세요."}
        info = res["info"]
        latest = str(info.get("version", ""))
        if not is_newer_version(latest, APP_VERSION):
            return {"ok": True, "updated": [], "version": APP_VERSION,
                    "message": f"이미 최신 버전입니다 (v{APP_VERSION})"}
        return download_update_files(self.update_base_url, self.app_dir, info)

    # ---------------- 특수 유급일 지정·해제 ----------------
    def _set_special_day(self, sd: Any, mk: str) -> None:
        if not isinstance(sd, dict):
            raise ApiError("특수 유급일 요청 형식이 올바르지 않습니다.")
        name = str(sd.get("name") or "").strip()
        dstr = str(sd.get("date") or "").strip()
        typ = str(sd.get("type") or "").strip()
        if not name or not re.match(r"^\d{4}-\d{2}-\d{2}$", dstr):
            raise ApiError("특수 유급일 요청 형식이 올바르지 않습니다.")
        if typ not in ("",) + SPECIAL_DAY_TYPES:
            raise ApiError("특수 유급일 종류는 예비군 · 연차 · 공가·병가 중 하나여야 합니다.")
        if dstr[:7] != mk:
            raise ApiError("특수 유급일은 지금 보고 있는 정산 월의 날짜만 지정할 수 있습니다.")
        # 다른 창·다른 인스턴스가 파일을 바꿨을 수 있으니 디스크에서 다시 읽는다
        self._special_doc = self._load_special()
        self._employees_data = read_json(self.employees_file)
        emps = {e["name"]: e for e in (self._employees_data.get("employees") or [])}
        if name not in emps:
            raise ApiError(f"'{name}' 직원을 직원 목록에서 찾지 못했습니다.", 404)
        emp = emps[name]
        if typ:
            if emp.get("hire_date") and dstr < str(emp["hire_date"]):
                raise ApiError("입사일 전 날짜는 특수 유급일로 지정할 수 없습니다.")
            if emp.get("exit_date") and dstr > str(emp["exit_date"]):
                raise ApiError("퇴사일 이후 날짜는 특수 유급일로 지정할 수 없습니다.")
            att = self.state.get("attendance")
            if att and att.get("month") == mk:
                p = self.uploads_dir / str(att.get("stored", ""))
                if p.is_file():
                    recs, _w = pe.load_attendance(p)
                    dd = date.fromisoformat(dstr)
                    if any(r["name"] == name and r["date"] == dd and r["in_min"] is not None and r["out_min"] is not None
                           for r in recs):
                        raise ApiError("이 날은 출퇴근 기록이 있어 특수 유급일로 지정할 수 없습니다.")
        months = self._special_doc.setdefault("months", {})
        mrec = months.setdefault(mk, {})
        if typ == "":
            if name in mrec:
                mrec[name].pop(dstr, None)
                if not mrec[name]:
                    mrec.pop(name, None)
            if not mrec:
                months.pop(mk, None)
        else:
            mrec.setdefault(name, {})[dstr] = {"type": typ, "hours": SPECIAL_DAY_HOURS, "at": now_iso()}
        self._save_special()

    # ---------------- 직원 삭제 · 되돌리기 ----------------
    def _recompute_if_needed(self) -> None:
        if self._result is not None or self.state.get("attendance"):
            self.recompute()

    def handle_employee_delete(self, body: dict) -> dict:
        """직원을 목록(employees.json)에서 빼고 data/deleted_employees.json 에 백업한다(복원 가능)."""
        if not isinstance(body, dict):
            raise ApiError("요청 형식이 올바르지 않습니다.")
        emp_id = str(body.get("id") or "").strip()
        name = str(body.get("name") or "").strip()
        if not emp_id and not name:
            raise ApiError("삭제할 직원을 지정해 주세요.")
        with self.lock:
            self._deleted_doc = self._load_deleted()
            doc = read_json(self.employees_file)
            emps = doc.get("employees") or []
            idx = None
            for i, e in enumerate(emps):
                if emp_id and str(e.get("id")) == emp_id:
                    idx = i
                    break
                if not emp_id and name and str(e.get("name")) == name:
                    idx = i
                    break
            if idx is None:
                raise ApiError("삭제할 직원을 목록에서 찾지 못했습니다. 화면을 새로 고쳐 주세요.", 404)
            emp = emps.pop(idx)
            deleted = self._deleted_doc.setdefault("deleted", [])
            deleted.append({
                "del_id": self._next_del_id(deleted),
                "deleted_at": now_iso(),
                "index": idx,
                "employee": emp,
            })
            self._save_deleted()
            doc["updated_at"] = date.today().isoformat()
            write_json(self.employees_file, doc)
            self._employees_data = doc
            self._recompute_if_needed()
            return self.payload()

    def handle_employee_restore(self, body: dict) -> dict:
        """deleted_employees.json 의 백업을 원래 자리로 되돌린다."""
        if not isinstance(body, dict):
            raise ApiError("요청 형식이 올바르지 않습니다.")
        del_id = str(body.get("del_id") or "").strip()
        emp_id = str(body.get("id") or "").strip()
        if not del_id and not emp_id:
            raise ApiError("되돌릴 직원을 지정해 주세요.")
        with self.lock:
            self._deleted_doc = self._load_deleted()
            deleted = self._deleted_doc.get("deleted") or []
            idx = None
            for i, d in enumerate(deleted):
                if del_id and str(d.get("del_id")) == del_id:
                    idx = i
                    break
                if not del_id and str((d.get("employee") or {}).get("id")) == emp_id:
                    idx = i
                    break
            if idx is None:
                raise ApiError("되돌릴 직원을 삭제 목록에서 찾지 못했습니다.", 404)
            entry = deleted[idx]
            emp = dict(entry.get("employee") or {})
            if not str(emp.get("name") or "").strip():
                raise ApiError("삭제 기록에 직원 이름이 없어 되돌릴 수 없습니다.")
            doc = read_json(self.employees_file)
            emps = doc.setdefault("employees", [])
            if any(str(e.get("name")) == str(emp.get("name")) for e in emps):
                raise ApiError(f"'{emp.get('name')}' 이름의 직원이 이미 목록에 있어 되돌릴 수 없습니다. 먼저 기존 항목을 확인해 주세요.")
            used_ids = {str(e.get("id")) for e in emps}
            if not emp.get("id") or str(emp.get("id")) in used_ids:
                emp["id"] = self._next_emp_id(used_ids)
            pos = entry.get("index")
            pos = int(pos) if isinstance(pos, int) and 0 <= pos <= len(emps) else len(emps)
            emps.insert(pos, emp)
            doc = sanitize_employees_doc(doc)
            write_json(self.employees_file, doc)
            deleted.pop(idx)
            self._save_deleted()
            self._employees_data = doc
            self._recompute_if_needed()
            return self.payload()

    # ---------------- 엑셀 다운로드 ----------------
    def build_exports_locked(self) -> tuple[Path, Path]:
        res = self._result
        if res is None:
            raise ApiError("출퇴근 엑셀을 먼저 올려 주세요.", 400)
        mk = f"{res.year:04d}-{res.month:02d}"
        out1 = self.out_dir / f"payroll-{mk}.xlsx"
        out2 = self.out_dir / f"overtime-{mk}.xlsx"
        mode = self.state.get("holiday_mode", "count_diff")
        emp_meta = build_emp_meta_for_app(res, self._ov, mode)
        # 개인정보 열은 채우지 않는다(pii_source=None → 상세_급여계산 D·E열 공란)
        # 시급제는 '시급×H'를 월 기본급으로 넣은 변환 문서(self._engine_employees_doc)를 넘긴다
        edoc = self._engine_employees_doc or self._employees_data
        ge.generate(res, edoc, self._ov, out1, out2, pii_source=None, emp_meta=emp_meta)
        patch_roster_layout(res, out1, out2, emp_meta=emp_meta)
        patch_confirmed_adjustments_workbooks(res, out1)
        patch_probation_split_workbooks(res, out1)
        patch_overtime_exempt_workbooks(res, out1, out2)
        patch_early_leave_workbooks(res, out1)
        if mode == "red_day_15x":
            patch_red_mode_workbook(out1, res)
        return out1, out2

    def export_download(self, kind: str) -> tuple[bytes, str]:
        if kind not in ("payroll", "overtime"):
            raise ApiError("알 수 없는 다운로드 종류입니다.", 404)
        with self.lock:
            out1, out2 = self.build_exports_locked()
            path = out1 if kind == "payroll" else out2
            res = self._result
            mk = f"{res.year:04d}-{res.month:02d}"
            fname = f"급여계산표_{mk}.xlsx" if kind == "payroll" else f"추가근무수당_{mk}.xlsx"
            return path.read_bytes(), fname


# ---------------------------------------------------------------------------
# HTTP
# ---------------------------------------------------------------------------

class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    server_version = "HangangPayroll/1.4.2"

    @property
    def app(self) -> PayrollApp:
        return self.server.app  # type: ignore[attr-defined]

    def log_message(self, fmt: str, *args: Any) -> None:
        sys.stderr.write(f"[{time.strftime('%H:%M:%S')}] {fmt % args}\n")

    # ---- 응답 ----
    def _send_bytes(self, data: bytes, ctype: str, status: int = 200, extra: Optional[dict] = None) -> None:
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        try:
            self.wfile.write(data)
        except (BrokenPipeError, ConnectionResetError):
            pass

    def _send_json(self, obj: dict, status: int = 200) -> None:
        data = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self._send_bytes(data, "application/json; charset=utf-8", status)

    def _read_body(self) -> bytes:
        try:
            n = int(self.headers.get("Content-Length", "0") or 0)
        except ValueError:
            n = 0
        if n <= 0:
            return b""
        return self.rfile.read(n)

    # ---- GET ----
    def do_GET(self) -> None:  # noqa: N802
        try:
            parsed = urllib.parse.urlparse(self.path)
            path = parsed.path
            if path in ("/", "/index.html"):
                return self._serve_static("index.html")
            if path.startswith("/static/"):
                rel = urllib.parse.unquote(path[len("/static/"):])
                return self._serve_static(rel)
            if path == "/favicon.ico":
                fav = self.app.app_dir / "static" / "favicon.ico"
                if fav.is_file():
                    return self._send_bytes(fav.read_bytes(), "image/x-icon")
                return self._send_bytes(b"", "image/x-icon", 204)
            if path == "/api/state":
                return self._send_json(self.app.payload())
            if path == "/api/update/check":
                return self._send_json(self.app.check_update())
            if path in ("/api/download/payroll", "/api/download/overtime"):
                kind = "payroll" if path.endswith("payroll") else "overtime"
                data, fname = self.app.export_download(kind)
                ascii_name = f"{kind}-{self.app.state.get('month', '')}.xlsx"
                quoted = urllib.parse.quote(fname)
                self._send_bytes(
                    data,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    200,
                    {"Content-Disposition": f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{quoted}"},
                )
                return
            return self._send_json({"ok": False, "error": "없는 주소입니다."}, 404)
        except ApiError as e:
            self._send_json({"ok": False, "error": e.message}, e.status)
        except Exception as e:  # noqa: BLE001
            traceback.print_exc()
            self._send_json({"ok": False, "error": f"처리 중 문제가 생겼습니다: {e}"}, 500)

    def _serve_static(self, rel: str) -> None:
        base = (self.app.app_dir / "static").resolve()
        target = (base / rel).resolve()
        if target != base and base not in target.parents:
            return self._send_json({"ok": False, "error": "잘못된 경로입니다."}, 404)
        if not target.is_file():
            return self._send_json({"ok": False, "error": "파일이 없습니다."}, 404)
        ctype = mimetypes.guess_type(target.name)[0] or "application/octet-stream"
        if ctype.startswith("text/") or ctype in ("application/javascript", "application/json"):
            ctype += "; charset=utf-8"
        self._send_bytes(target.read_bytes(), ctype)

    # ---- POST ----
    def do_POST(self) -> None:  # noqa: N802
        try:
            parsed = urllib.parse.urlparse(self.path)
            path = parsed.path
            body = self._read_body()
            if path == "/api/upload":
                if not body:
                    raise ApiError("올린 파일이 비어 있습니다.")
                filename = ""
                ctype = (self.headers.get("Content-Type") or "").lower()
                if "application/json" in ctype:
                    try:
                        j = json.loads(body.decode("utf-8"))
                    except Exception:
                        raise ApiError("요청을 해석하지 못했습니다.")
                    filename = str(j.get("filename", ""))
                    try:
                        raw = base64.b64decode(j.get("content_base64", ""))
                    except Exception:
                        raise ApiError("파일 내용을 해석하지 못했습니다.")
                else:
                    raw = body
                    filename = self.headers.get("X-Filename", "")
                    if filename:
                        filename = urllib.parse.unquote(filename)
                    qs = urllib.parse.parse_qs(parsed.query)
                    if qs.get("filename"):
                        filename = qs["filename"][0]
                return self._send_json(self.app.handle_upload(raw, filename))
            if path == "/api/recalc":
                try:
                    j = json.loads(body.decode("utf-8") or "{}")
                except Exception:
                    raise ApiError("요청을 해석하지 못했습니다(JSON).")
                return self._send_json(self.app.handle_recalc(j))
            if path == "/api/employee/delete":
                try:
                    j = json.loads(body.decode("utf-8") or "{}")
                except Exception:
                    raise ApiError("요청을 해석하지 못했습니다(JSON).")
                return self._send_json(self.app.handle_employee_delete(j))
            if path == "/api/employee/restore":
                try:
                    j = json.loads(body.decode("utf-8") or "{}")
                except Exception:
                    raise ApiError("요청을 해석하지 못했습니다(JSON).")
                return self._send_json(self.app.handle_employee_restore(j))
            if path == "/api/update/apply":
                return self._send_json(self.app.apply_update())
            return self._send_json({"ok": False, "error": "없는 주소입니다."}, 404)
        except ApiError as e:
            self._send_json({"ok": False, "error": e.message}, e.status)
        except Exception as e:  # noqa: BLE001
            traceback.print_exc()
            self._send_json({"ok": False, "error": f"처리 중 문제가 생겼습니다: {e}"}, 500)


class LocalHTTPServer(ThreadingHTTPServer):
    # Windows에서는 SO_REUSEADDR 가 같은 포트 이중 바인드를 허용하므로 끈다(충돌 시 다음 포트로).
    allow_reuse_address = (os.name != "nt")
    daemon_threads = True


def create_server(data_dir: Optional[Path] = None, host: str = "127.0.0.1", port: int = DEFAULT_PORT,
                  tries: int = 30, engine_dir: Optional[Path] = None,
                  app_dir: Optional[Path] = None) -> tuple[LocalHTTPServer, PayrollApp]:
    app = PayrollApp(Path(data_dir) if data_dir else (APP_DIR / "data"), engine_dir=engine_dir or ENGINE_DIR,
                     app_dir=app_dir)
    httpd: Optional[LocalHTTPServer] = None
    if port == 0:
        httpd = LocalHTTPServer((host, 0), Handler)
    else:
        for p in range(port, port + tries):
            try:
                httpd = LocalHTTPServer((host, p), Handler)
                break
            except OSError:
                continue
        if httpd is None:
            httpd = LocalHTTPServer((host, 0), Handler)
    httpd.app = app  # type: ignore[attr-defined]
    return httpd, app


# ---------------------------------------------------------------------------
# 실행
# ---------------------------------------------------------------------------

def _find_edge() -> Optional[str]:
    if os.name == "nt":
        bases = [os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
                 os.environ.get("ProgramFiles", r"C:\Program Files"),
                 os.environ.get("LOCALAPPDATA", "")]
        for base in bases:
            if not base:
                continue
            cand = Path(base) / "Microsoft" / "Edge" / "Application" / "msedge.exe"
            if cand.is_file():
                return str(cand)
        return None
    for name in ("microsoft-edge", "microsoft-edge-stable", "msedge"):
        p = shutil_which(name)
        if p:
            return p
    return None


def shutil_which(cmd: str) -> Optional[str]:
    import shutil
    return shutil.which(cmd)


def open_browser(url: str) -> bool:
    """Edge 앱 창(--app=) 우선, 없거나 실패하면 기본 브라우저."""
    edge = _find_edge()
    if edge:
        try:
            subprocess.Popen([edge, f"--app={url}", "--window-size=1340,960"],
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            return True
        except Exception:
            pass
    try:
        return webbrowser.open(url)
    except Exception:
        return False


def _probe_existing(host: str, port: int) -> bool:
    try:
        with urllib.request.urlopen(f"http://{host}:{port}/api/state", timeout=0.8) as r:
            data = json.loads(r.read().decode("utf-8"))
            return isinstance(data, dict) and (data.get("app") or {}).get("id") == APP_ID
    except Exception:
        return False


def main(argv: Optional[list[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="한강점 급여 정산기 v1.4.2 (로컬 전용)")
    ap.add_argument("--port", type=int, default=int(os.environ.get("HANGANG_PORT", DEFAULT_PORT)))
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--data-dir", default=os.environ.get("HANGANG_DATA_DIR") or None)
    ap.add_argument("--no-browser", action="store_true")
    ap.add_argument("--version", action="store_true")
    args = ap.parse_args(argv)

    if args.version:
        print(f"{APP_TITLE} (v{APP_VERSION})")
        return 0

    # 이미 이 컴퓨터에서 실행 중이면 새 서버를 띄우지 않고 창만 연다
    if (args.port == DEFAULT_PORT and not args.no_browser and not args.data_dir
            and _probe_existing(args.host, args.port)):
        url = f"http://{args.host}:{args.port}/"
        print("이미 급여 정산기가 실행 중입니다 — 브라우저 창을 엽니다.")
        open_browser(url)
        return 0

    httpd, app = create_server(Path(args.data_dir) if args.data_dir else None,
                               host=args.host, port=args.port)
    port = httpd.server_address[1]
    url = f"http://{args.host}:{port}/"
    print("=" * 62)
    print(f"  {APP_TITLE}")
    print("=" * 62)
    print(f"  주소        : {url}   (이 컴퓨터 안에서만 열립니다)")
    print(f"  저장 폴더   : {app.data_dir}")
    print("  브라우저 창이 자동으로 열립니다. 안 열리면 위 주소를 브라우저에 붙여 넣으세요.")
    print("  ※ 이 검은 창을 닫으면 프로그램이 종료됩니다. 계산 중에는 닫지 마세요.")
    print("=" * 62)
    sys.stdout.flush()

    # v1.3 자동 업데이트 확인 — 백그라운드에서 조용히(오프라인·실패는 무시, 앱 실행 방해 금지)
    threading.Thread(target=app.check_update, daemon=True).start()

    if not args.no_browser:
        threading.Timer(0.5, lambda: open_browser(url)).start()

    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n종료합니다.")
    finally:
        try:
            httpd.server_close()
        except Exception:
            pass
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
