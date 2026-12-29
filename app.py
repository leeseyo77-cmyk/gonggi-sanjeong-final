import streamlit as st
import importlib as _importlib
import os as _os
import sys as _sys


def _refresh_local_modules():
    """이 앱 폴더의 모듈 파일이 바뀌었으면 다시 읽는다.

    Streamlit Cloud는 재배포(git pull) 후 app.py만 새로 실행하고, 이미 메모리에 올라온 모듈
    (universal_parser 등)은 예전 것을 그대로 써서 'cannot import name …' 오류가 났다(2026-11-03 실측).
    파일 수정 시각을 기억해 두고 바뀐 모듈만 다시 읽는다 — 의존하는 쪽보다 먼저 읽도록 순서대로.
    """
    for name in ("guideline_data", "guideline_weather_data", "holiday_data", "weather_data", "labor_rates_2025",
                 "daily_work_rates", "pumsem_crew", "crew_space", "guideline_work", "hopyo_parser", "boq_adapters", "boq_diagnose",
                 "universal_parser", "discipline_parser", "schedule_plan", "schedule_excel", "session_store",
                 "claude_call", "drawing_reader", "crew_advisor", "report_excel", "report_hwpx"):
        m = _sys.modules.get(name)
        f = getattr(m, "__file__", None) if m else None
        if not f or "site-packages" in f:
            continue
        try:
            cur = _os.path.getmtime(f)
            if getattr(m, "_app_loaded_mtime", None) != cur:
                m = _importlib.reload(m)
                m._app_loaded_mtime = cur
        except Exception:        # noqa: BLE001 — 다시 읽기 실패는 아래 import에서 드러난다
            pass


_refresh_local_modules()

import pandas as pd
import openpyxl
import xlsx_compat  # noqa: F401  (깨진 인쇄 제목 이름이 있는 엑셀도 열기)
import zipfile
import zlib
from openpyxl.utils.exceptions import InvalidFileException
from universal_parser import detect_template, adapt_workbook, parse_items_generic, parse_unit_price_generic, parse_labor_derived_by_template, apply_series_fallback, parse_excavator_buckets, parse_loading_rates, parse_wages
import schedule_plan as sp
import crew_space as cs
import guideline_work as gw
import boq_diagnose as bdg
import drawing_reader as dr
import crew_advisor as cadv
import claude_call as cc
import math
import re
from datetime import datetime, timedelta
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO

# 가이드라인 데이터 및 기상 데이터 import
try:
    from pumsem_crew import hume_pipe_rate, system_support_rate
    HAS_PUMSEM_CREW = True
except Exception:
    HAS_PUMSEM_CREW = False

try:
    import discipline_parser as dp
    HAS_DISCIPLINE = True
except Exception:
    HAS_DISCIPLINE = False

try:
    import labor_rates_2025 as lr     # 표준품셈 터파기·관부설(작업조 기준 일당 시공량)
    HAS_LABOR_RATES = True
except Exception:
    HAS_LABOR_RATES = False

try:
    from daily_work_rates import DAILY_WORK, WORK_KEY_MAP
    HAS_DAILY_WORK = True
except Exception:
    HAS_DAILY_WORK = False
    DAILY_WORK, WORK_KEY_MAP = {}, []

try:
    from guideline_weather_data import (
        WEATHER_NON_WORK, STATIONS, CONDITION_LABELS, DEFAULT_CONDITIONS,
        get_weather_non_work_days,
    )
    HAS_GUIDELINE_WEATHER = True
except Exception:
    HAS_GUIDELINE_WEATHER = False
    STATIONS, CONDITION_LABELS, DEFAULT_CONDITIONS = [], {}, ()

try:
    from guideline_data import GUIDELINE_APPENDIX_FULL, GUIDELINE_APPENDIX
    from weather_data import (
        RAIN_DAYS, COLD_DAYS, HOT_DAYS, REGION_MAPPING,
        get_total_non_work_days, get_monthly_breakdown
    )
    from holiday_data import (
        LEGAL_HOLIDAYS, get_legal_holidays, get_total_holidays,
        calc_overlap_days, get_total_non_work_days_with_holidays,
        get_holiday_breakdown_monthly, monthly_non_work, MIN_MONTHLY_REST
    )
    REGIONS = list(REGION_MAPPING.keys())
except ImportError as e:
    print(f"Import 실패: {e}")
    # 파일이 없을 경우 기본값 사용
    GUIDELINE_APPENDIX_FULL = {}
    GUIDELINE_APPENDIX = {}
    RAIN_DAYS = {}
    COLD_DAYS = {}
    HOT_DAYS = {}
    REGION_MAPPING = {"서울": "서울"}
    REGIONS = ["서울"]
    LEGAL_HOLIDAYS = {}
    def get_total_non_work_days(region, start_date, end_date, check_rain=True, check_cold=True, check_hot=True):
        return 0
    def get_monthly_breakdown(region, start_date, end_date, check_rain=True, check_cold=True, check_hot=True):
        return []
    def get_legal_holidays(year, month):
        return 0
    def get_total_holidays(start_date, end_date):
        return 0
    def calc_overlap_days(a, b, c):
        return 0
    def get_total_non_work_days_with_holidays(*args, **kwargs):
        return {"total": 0, "weather": 0, "holidays": 0, "overlap": 0, "formula": ""}
    def get_holiday_breakdown_monthly(start_date, end_date):
        return []
    MIN_MONTHLY_REST = 8
    def monthly_non_work(weather_monthly, include_holidays=True, min_weekly_rest=True):
        return {"total": 0, "weather": 0, "holidays": 0, "overlap": 0, "rows": [], "formula": ""}

st.set_page_config(page_title="상하수도 공기산정", layout="wide", initial_sidebar_state="expanded")
from auth_gate import require_password
from toolbox_entry import enter_from_toolbox
enter_from_toolbox("SCHEDULE")   # 툴박스 [열기]로 들어왔으면 비밀번호 없이 통과
require_password("SCHEDULE", "공기산정 — 건화 툴박스의 [열기]로 들어오거나 비밀번호를 입력하세요")

# ══════════════════════════════════════════════════════════════
# 중간저장 — 연결이 끊기거나 새로 고쳐도 이어서 작업(session_store 참고)
# 주소창 ?w=<작업 코드>가 같으면 서버 임시 폴더의 자동 저장을 위젯을 그리기 전에 복원한다.
# ══════════════════════════════════════════════════════════════
import session_store as sstore

if not st.session_state.get("_restore_checked"):
    st.session_state["_restore_checked"] = True
    _wid = st.query_params.get("w") or ""
    _got = sstore.load_autosave(_wid) if _wid else None
    if not _wid or sstore._dir(_wid) is None:
        _wid = sstore.new_id()
        st.query_params["w"] = _wid
    st.session_state["_work_id"] = _wid
    if _got:
        _n = sstore.apply(st.session_state, _got[0])
        st.session_state["_restored_files"] = _got[1]
        _when = datetime.fromtimestamp(_got[2]).strftime("%m-%d %H:%M") if _got[2] else ""
        st.session_state["_restore_msg"] = f"자동 저장된 작업을 이어서 불러왔습니다({_when} 저장, 입력값 {_n}개)."
    sstore.cleanup()

# ══════════════════════════════════════════════════════════════
# 공종 키워드 매핑
# ══════════════════════════════════════════════════════════════
KEYWORD_MAP_DETAIL = {
    "포장복구": ["포장복구","아스팔트포장","아스팔트+콘크리트포장","콘크리트포장","보도포장","인도포장","보조기층","택코팅","프라임코팅","기층","표층","차선도색","노면절삭","아스팔트 노면 절삭","절삭후","보도블럭","과속방지턱","줄눈설치","줄눈"],
    "굴착공": ["터파기","굴착","줄파기","착공","시굴","포장깨기","포장절단"],
    "관부설공": ["관 부설","관부설","PE다중벽관","고강성PVC","주철관","GRP관",
                 "유리섬유복합관","흄관","이중벽관","강관부설","콘크리트관"],
    "되메우기": ["되메우기","뒤채움","복토","성토"],
    "맨홀공": ["맨홀","우수받이","집수정","토실","슬라이딩"],
    "배수설비": ["배수설비","빗물받이"],
    "추진공": ["추진공","추진관","추진"],
}

SKIP_NAMES = [
    "남천지구","동부지구","신설오수관로","간선관로","지선관로",
    "순공사비","배수설비공사","토공","관로공","구조물공","포장공",
    "추진공","부대공","안전관리비","환경보전비","소계","합계","계",
]

PIPE_EXCLUDE = ["절단","이형관","하차비","단관","마감캡","추진관"]
MACHINE_BASED = ["터파기","굴착","되메우기","모래기초","모래부설","모래,관기초"]

# ══════════════════════════════════════════════════════════════
# 가이드라인 부록 데이터 (대폭 확장)
# ══════════════════════════════════════════════════════════════
GUIDELINE_APPENDIX = {
    # 포장공
    "아스팔트포장 절단": {"daily": 1000, "unit": "m"},
    "아스팔트포장깨기 (B.H0.4㎥)": {"daily": 515, "unit": "㎡"},
    "아스팔트포장깨기 (B.H0.7㎥)": {"daily": 1047, "unit": "㎡"},
    "콘크리트포장 절단": {"daily": 500, "unit": "m"},
    "콘크리트포장 깨기": {"daily": 300, "unit": "㎡"},
    "아스팔트포장(기층)": {"daily": 800, "unit": "㎡"},
    "아스팔트포장(택코팅)": {"daily": 2000, "unit": "㎡"},
    "아스팔트포장(프라임코팅)": {"daily": 2000, "unit": "㎡"},
    "아스팔트포장(표층)": {"daily": 1000, "unit": "㎡"},
    "택코팅": {"daily": 2000, "unit": "㎡"},
    "프라임코팅": {"daily": 2000, "unit": "㎡"},
    "기층": {"daily": 800, "unit": "㎡"},
    "표층": {"daily": 1000, "unit": "㎡"},
    
    # 터파기
    "터파기(토사:육상) B/H 0.4㎥": {"daily": 260, "unit": "㎥"},
    "터파기(토사:육상) B/H 0.7㎥": {"daily": 530, "unit": "㎥"},
    "터파기(암:육상) B/H 0.4㎥": {"daily": 130, "unit": "㎥"},
    "터파기(암:육상) B/H 0.7㎥": {"daily": 265, "unit": "㎥"},
    
    # 되메우기 (폭별 추가)
    "되메우기(진동롤러) 2.5ton": {"daily": 600, "unit": "㎥"},
    "되메우기(진동롤러) 4.0ton": {"daily": 950, "unit": "㎥"},
    "되메우기(진동콤팩터)": {"daily": 400, "unit": "㎥"},
    "되메우기(B=1.5~2.5m)": {"daily": 450, "unit": "㎥"},
    "되메우기(B=2.5~4.0m)": {"daily": 650, "unit": "㎥"},
    "되메우기(B=4.0m이상)": {"daily": 850, "unit": "㎥"},
    
    # 관부설
    "관부설(D200)": {"daily": 5, "unit": "본/일"},
    "관부설(D300)": {"daily": 4, "unit": "본/일"},
    "관부설(D450)": {"daily": 3, "unit": "본/일"},
    "관부설(D600)": {"daily": 2.5, "unit": "본/일"},
    "관부설(D800)": {"daily": 2, "unit": "본/일"},
    "관부설(D1000)": {"daily": 1.5, "unit": "본/일"},
    "관부설(D1200)": {"daily": 1.2, "unit": "본/일"},
    
    # 맨홀공 (대폭 확장)
    "원형맨홀 Φ1200": {"daily": 2.5, "unit": "개소/일"},
    "원형맨홀 Φ1500": {"daily": 2.5, "unit": "개소/일"},
    "각형맨홀 1800×2400": {"daily": 1.5, "unit": "개소/일"},
    "우수받이": {"daily": 5, "unit": "개소/일"},
    "조립식 PC맨홀": {"daily": 3, "unit": "개소/일"},
    "GRP맨홀": {"daily": 2, "unit": "개소/일"},
    "조립식맨홀설치(소형)": {"daily": 8, "unit": "개소/일"},
    "조립식맨홀 상부구체": {"daily": 10, "unit": "개소/일"},
    "조립식맨홀 연직구체": {"daily": 12, "unit": "개소/일"},
    "조립식맨홀 하부구체": {"daily": 8, "unit": "개소/일"},
    "맨홀뚜껑설치": {"daily": 20, "unit": "개소/일"},
    "맨홀뚜껑": {"daily": 20, "unit": "개소/일"},
    
    # 배수설비
    "빗물받이": {"daily": 5, "unit": "개소/일"},
    "집수받이": {"daily": 4, "unit": "개소/일"},
    "우수토실": {"daily": 3, "unit": "개소/일"},
    "배수설비": {"daily": 4, "unit": "개소/일"},
    
    # 추진공
    "추진설비공": {"daily": 1, "unit": "개소/일"},
    "사토": {"daily": 100, "unit": "㎥/일"},
    "추진마감벽설치": {"daily": 3, "unit": "개소/일"},
    "추진마감벽": {"daily": 3, "unit": "개소/일"},
    "천공홀 되메우기": {"daily": 500, "unit": "m"},
    
    # 가시설공
    "조립식 간이 흙막이": {"daily": 50, "unit": "㎡/일"},
    "H-PILE 항타": {"daily": 8, "unit": "본/일"},
    
    # 기타
    "보조기층": {"daily": 500, "unit": "㎡/일"},
    "모래기초": {"daily": 400, "unit": "㎥/일"},
}

def is_machine_based(name):
    return any(kw in name for kw in MACHINE_BASED)

def extract_diameter(spec_str):
    patterns = [r'D\s*[=＝]?\s*(\d+)',r'Φ\s*(\d+)',r'φ\s*(\d+)',
                r'(\d{2,4})\s*(?:mm|㎜)',r'[D=]?(\d{2,4})']
    for pat in patterns:
        m = re.search(pat, spec_str)
        if m:
            val = int(m.group(1))
            if 50 <= val <= 3000:
                return val
    return None

# 공기 산정에서 제외할 대공종 키워드.
# 자재·운반은 병행 작업이라 공기를 만들지 않고, 나머지는 시공이 아닌 비용·서류 항목이다.
# (풍각 공식 산정 대조: 시공 8개 공종만 작업일수에 반영하고
#  품질관리비·시공상세도·안전관리비·부지임대료·지반조사 등은 제외했음)
NON_WORK_CATEGORY_KEYWORDS = (
    "자재", "운반",
    "관리비", "작성비", "임대료", "지반조사", "시운전비", "관리 활동비",
    # 번호 트리형(공주정수장형) 내역서에서 직접공사비가 아닌 구분(안전시설·품질관리비·관급자재비 등)
    "(공사비 외)",
)

# 하위 단계 이름이 구조물(오존접촉조·맨홀펌프장 등)이 아니라 '작업 종류'로 보이는 낱말.
# 구조물별 병행 계산을 켰을 때 순차 작업일 가능성을 안내하는 데만 쓴다(계산에는 영향 없음).
SEQ_SUBGROUP_RE = re.compile(
    r"포장|자재|운반|설치|철거|시험|도색|보호|경계석|측구|시멘트|골재|아스팔트|강관|뚜껑|활동비"
)


# 기본 투입조수. 1조 기준으로 산정하고, 필요한 공종만 조수를 올리는 방식이
# 실무 감각에 맞고 과소 산정을 막는다.
DEFAULT_CREW = 1


def days_to_months_text(days) -> str:
    """일수를 '≒ N개월' 표기로. 30.4일/월(연 365일÷12) 기준."""
    try:
        d = float(days)
    except (TypeError, ValueError):
        return ""
    if d <= 0:
        return ""
    # 표시 자릿수(소수 1자리)로 먼저 반올림한다. 안 그러면 47.96개월이
    # '3년 12.0개월'로 표시된다(실측).
    m = round(d / 30.4, 1)
    # 12개월 이상이면 'N년 M개월'도 함께
    if m >= 12:
        y = int(m // 12)
        rm = round(m - y * 12, 1)
        return f"≒ {m:.1f}개월 ({y}년 {rm:.1f}개월)"
    return f"≒ {m:.1f}개월"


def labor_key_for(name, spec):
    """항목이 노무비 역산에서 쓰는 일위대가 키. calc_days_priority와 같은 규칙."""
    _lk = st.session_state.get("naeyeok_labor_key_by_item", {}).get((name, spec or ""))
    if _lk is None and not st.session_state.get("labor_key_strict", False):
        _lk = st.session_state.get("naeyeok_code_by_item", {}).get((name, spec or ""))
    return _lk


def labor_trace_text(tr) -> str:
    """노무비 역산 근거를 한 줄로. 일위대가표에서 직접 확인할 수 있게 호표·행번호를 넣는다."""
    if not tr:
        return ""
    head = f"제{tr['호표']}호표" if isinstance(tr.get("호표"), int) else f"코드 {tr.get('호표')}"
    head += f" 「{tr.get('제목', '')}」"
    if tr.get("규격"):
        head += f" ({tr['규격']})"
    if tr.get("행"):
        head += f" · 일위대가표 {tr['행']}행"
    if tr.get("방식") == "일위대가 일당 시공량":
        return f"🔎 {head} · {tr['식']}"
    if tr.get("방식") == "노무비 ÷ 작업조 노임(품셈)":
        return (f"🔎 {head} · 노무비 {tr.get('노무비', 0):,}원(기준 {tr['기준수량']:g}{tr['단위']}) · "
                f"품셈 작업조 {tr.get('작업조', '')} → {tr['식']}")
    if tr.get("방식") == "산근 A·Q(일위대가 경유)":
        parts = ", ".join(f"{p['작업']} 산근{p['산근']}호표 A={p['A']:g}{p['단위']}/일"
                          for p in (tr.get("산근 작업") or [])[:4])
        rest = f" · 나머지 {tr['나머지']}" if tr.get("나머지") else ""
        return f"🔎 {head} · {parts}{rest} → 일수 합산: {tr['식']}"
    if tr.get("방식") == "직종별 인수 ÷ 품셈 구성원":
        trades = ", ".join(f"{t} {v:g}인" for t, v in (tr.get("직종별 인수") or [])[:6]) or "-"
        return (f"🔎 {head} · 기준 {tr['기준수량']:g}{tr['단위']} · 인수 {trades} · "
                f"1조 = {tr.get('구성원', '')}({tr.get('구성 출처', '')}) → {tr['식']}")
    return (f"🔎 {head} · 기준 {tr['기준수량']:g}{tr['단위']} · 노무비(할증 제외) "
            f"{tr.get('노무비', 0):,}원 ÷ {tr.get('적용직종', '')} 노임 "
            f"{tr.get('노임단가', 0):,}원 → {tr['식']} (1인 기준 — 직종 정보 없음)")


def _rate_unit_from_label(label: str) -> str:
    """'1,915㎡' · '5본/일' · '16.67본' → '㎡/일' · '본/일'."""
    u = re.sub(r"^[\s\d,\.]+", "", str(label or "")).strip()
    if not u:
        return ""
    return u if "/" in u else f"{u}/일"


def civil_report_data():
    """토목 부록 데이터: 주공정 대공종 → 라인 → 항목(정확한 1일 작업량·조수·출처·근거).

    앱의 토목 공기와 같은 규칙으로 묶는다: 라인(구간·구조물) 안 항목은 합, 라인끼리는 최댓값,
    대공종끼리는 최장이면 최댓값·합산이면 합. 병행·제외·준비기간 항목(0일)은 부록에서 뺀다.
    반환: (데이터, 앱 토목 공기와 비교용 재계산 값)
    """
    work = st.session_state.get("work_result") or {}
    rows = work.get("rows") or []
    sel = set(st.session_state.get("selected_major") or [])
    major = [r for r in rows if r.get("공종명_pure") in sel] or rows
    combine_sum = st.session_state.get("combine_mode", "최장(병행)").startswith("합산")
    trace_all = st.session_state.get("naeyeok_labor_trace") or {}
    cats, unmatched, cat_days = [], [], []
    for row in major:
        nm = row.get("공종명_pure") or row.get("공종", "")
        lines = {}
        for it in row.get("세부항목", []):
            d, label, method, daily, crew = calc_days_with_rate(
                it["name"], it.get("spec", ""), it.get("qty", 0), row.get("crew", DEFAULT_CREW),
                it.get("unit", ""))
            if not d or not daily:
                if method == "매칭 안 됨":
                    unmatched.append(f"{nm} · {it['name']} {it.get('spec', '')}".strip())
                continue
            basis = ""
            if str(method).startswith(("노무비역산", "일위대가→산근", "일위대가 일당")):
                basis = labor_trace_text(trace_all.get(labor_key_for(it["name"], it.get("spec", "")))
                                         ).replace("🔎 ", "")
            elif method == "가이드라인":
                _g = guideline_lookup(it["name"], it.get("spec", ""), it.get("unit", ""))
                basis = _g[2] if _g else ""
            ln = it.get("_ukey") or it.get("district") or "(공통)"
            lines.setdefault(ln, []).append({
                "name": it["name"], "spec": it.get("spec", ""), "qty": float(it.get("qty", 0)),
                "unit": it.get("unit", ""), "daily": float(daily), "rate_unit": _rate_unit_from_label(label),
                "crew": int(crew), "days": int(d), "source": method, "basis": basis,
            })
        if not lines:
            continue
        cats.append({"name": nm, "lines": [{"name": k, "items": v} for k, v in lines.items()]})
        cat_days.append(max(sum(i["days"] for i in v) for v in lines.values()))
    total = (sum(cat_days) if combine_sum else max(cat_days, default=0))
    return {"combine": "sum" if combine_sum else "max", "cats": cats,
            "notes": ([f"※ 1일 작업량을 찾지 못한 항목 {len(unmatched)}개는 부록에서 뺐습니다"
                       "(수동입력 관리 탭에서 입력하면 반영됩니다)."] if unmatched else [])}, total, unmatched


def civil_schedule_plan():
    """토목 공정 배치(schedule_plan.plan_civil) — 사업 전체 공기 탭과 예정공정표 탭이 함께 쓴다.

    주공정으로 고른 대공종(자재·운반류 제외)의 항목 작업일수를 넘긴다. 'crews'에 구분별 조수를 붙인다.
    """
    work = st.session_state.get("work_result") or {}
    sel = set(st.session_state.get("selected_major") or [])
    rows = [r for r in (work.get("rows") or [])
            if ((not sel) or r.get("공종명_pure") in sel)
            and not is_non_work_category(r.get("공종명_pure") or "")]
    combine_sum = st.session_state.get("combine_mode", "최장(병행)").startswith("합산")
    majors, crews = [], {}
    for r in rows:
        crew = int(r.get("crew", DEFAULT_CREW) or DEFAULT_CREW)
        nm = r.get("공종명_pure") or r.get("공종", "")
        its = [{"name": it["name"], "line": it.get("_ukey") or it.get("district") or "(공통)",
                "days": calc_days_priority(it["name"], it.get("spec", ""), it.get("qty", 0), crew,
                                           it.get("unit", ""))[0]}
               for it in r.get("세부항목", [])]
        majors.append({"name": nm, "days": int(r.get("작업일수(일)", 0) or 0), "items": its})
        _c = sp.civil_cat(nm)
        crews[_c] = max(crews.get(_c, 1), crew)
    plan = sp.plan_civil(majors, combine_sum)
    plan["crews"] = crews
    return plan


def disc_report_data(disc_res: dict):
    """분야 부록 데이터: 동(설비) → 공종(패키지, 병목 직종) → 항목(병목 직종 인수·작업량)."""
    out = []
    for dc, r in disc_res.items():
        items = r.get("items") or []
        units, order = {}, []
        for pk in r["res"]["packages"]:
            lead = pk["lead_trade"]
            rows_i, omitted = [], 0
            for it in items:
                if it["unit_name"] != pk["unit_name"] or it["group"] != pk["group"] or it["days1"] <= 0:
                    continue
                qty = float(it.get("qty") or 0)
                if it.get("trades"):
                    rate = float(it["trades"].get(lead, 0) or 0)
                elif lead == "노무비역산":
                    rate = it["days1"] / qty if qty > 0 else float(it["days1"])
                else:
                    rate = 0.0
                if rate <= 0:
                    omitted += 1
                    continue
                rows_i.append({"name": it["name"], "spec": it.get("spec", ""), "unit": it.get("unit", ""),
                               "qty": qty if qty > 0 else 1.0, "rate": rate,
                               "note": it.get("basis", "")})
            if pk["unit_name"] not in units:
                units[pk["unit_name"]] = []
                order.append(pk["unit_name"])
            units[pk["unit_name"]].append({"group": pk["group"], "lead": lead, "crew": int(pk["crews"]),
                                           "days": int(pk["days"]), "items": rows_i, "omitted": omitted})
        out.append({"name": dc, "use": bool(r.get("use", True)), "mode": r.get("mode", "unit_parallel"),
                    "units": [{"name": u, "packages": units[u]} for u in order]})
    return out


def report_data(title: str, prep_label: str):
    """부록 엑셀·보고서에 넘길 앱 산정 결과 전체. 반환: (데이터, 경고 목록)."""
    warns = []
    civil, civil_total, unmatched = civil_report_data()
    if civil_total != int(st.session_state.get("total_work_days", 0) or 0):
        warns.append(f"부록의 토목 작업일수({civil_total}일)가 앱 산정값"
                     f"({st.session_state.get('total_work_days')}일)과 다릅니다.")
    disc_res = st.session_state.get("project_disc_res") or {}
    discs = disc_report_data(disc_res)
    wr = st.session_state.get("weather_result") or {}
    rows = wr.get("monthly_rows") or []
    if not rows:
        warns.append("비작업일수를 고시 방식으로 다시 계산해야 합니다('비작업일수 계산'을 누르세요).")
    station = wr.get("station") or ""
    conds = []
    if HAS_GUIDELINE_WEATHER and station:
        for c in (wr.get("conditions") or []):
            v = WEATHER_NON_WORK.get(c, {}).get(station)
            if v:
                conds.append((CONDITION_LABELS.get(c, c), [round(float(x), 2) for x in v]))
    years = sorted({int(r["월"][:4]) for r in rows})
    # 보고서 비작업일수 표의 혹서기·동절기·강우·바람 열 — 계산 때 쓴 월별 조건 값
    _cond_m = {m["월"]: {k: v for k, v in m.items() if k not in ("월", "일수", "합계")}
               for m in ((st.session_state.get("weather_detail") or {}).get("monthly") or [])}
    rows = [dict(r, cond=_cond_m.get(r["월"], {})) for r in rows]
    data = {
        "title": title,
        "start_date": (wr.get("start_date").strftime("%Y-%m-%d") if wr.get("start_date") else ""),
        "civil": civil,
        "discs": discs,
        "struct_end": int((st.session_state.get("project_sched") or {}).get("struct_end") or 0),
        "nonwork": {"rows": rows, "station": station, "conditions": conds,
                    "min_rest": MIN_MONTHLY_REST if wr.get("min_weekly_rest", True) else 0},
        "holiday_years": {y: [get_legal_holidays(y, m) for m in range(1, 13)] for y in years},
        "periods": {"prep": int(wr.get("prep_days", 0) or 0), "wrapup": int(wr.get("wrapup_days", 0) or 0),
                    "commission": int(wr.get("commission_days", 0) or 0), "prep_label": prep_label},
        "summary": {"work": int(wr.get("work_days", 0) or 0), "non_work": int(round(float(wr.get("non_work_days", 0) or 0))),
                    "total": int(wr.get("total_days", 0) or 0)},
    }
    return data, warns, unmatched


def applied_condition_lines(result) -> list:
    """비작업일수 계산에 실제로 적용한 기상조건을 '✅ 조건명' 목록으로 반환(표시용).

    가이드라인 13개 조건 방식이면 계산 시 저장한 조건 목록(conditions)을 쓴다.
    예전처럼 강우/한랭/폭염 플래그를 읽으면, 가이드라인 방식에서는 호환용으로
    항상 True라서 실제 선택과 무관하게 전부 ✅로 표시되었다.
    """
    conds = result.get("conditions")
    if conds is not None:
        if not conds:
            return ["❌ 기상조건 미적용"]
        return [f"✅ {CONDITION_LABELS.get(c, c)}" for c in conds]
    return [
        f"{'✅' if result.get('include_rain') else '❌'} 강우일",
        f"{'✅' if result.get('include_cold') else '❌'} 한랭일 (-10°C 이하)",
        f"{'✅' if result.get('include_hot') else '❌'} 폭염일 (33°C 이상)",
    ]


# 출처별 신뢰도 아이콘.
#   ✅ 설계자 직접 산정값(Q산식)·수동입력·가이드라인 → 그대로 사용 가능
#   ⚠️ 승계·역산 추정값 → 실제와 다를 수 있어 검토 권장
#   ❌ 매칭 안 됨 → 값이 없어 공기에 반영되지 않음(수동입력 필요)
#   ⏸ 병행(제외) → 의도적으로 0일 처리
def source_badge(method: str) -> str:
    m = str(method or "")
    if m.startswith("노무비역산") or m.startswith("동일계열"):
        return "⚠️ " + m
    if m == "매칭 안 됨":
        return "❌ " + m
    if m.startswith("병행") or m in ("사용자 제외", "준비기간 포함"):
        return "⏸ " + m
    if m in ("-", ""):
        return m
    return "✅ " + m


def _rate_to_float(rate_text):
    """'138.2M3' / '5본/일' 같은 표기에서 숫자만 추출."""
    m = re.search(r"[\d,]+(?:\.\d+)?", str(rate_text or ""))
    if not m:
        return None
    try:
        return float(m.group(0).replace(",", ""))
    except ValueError:
        return None


PREP_DAYS_FIXED = 60   # 상하수도 준비기간(가이드라인 '상수도공사') — 사용자 기준 고정값
WRAPUP_DAYS_FIXED = 30  # 상하수도 정리기간 — 사용자 기준 고정값


def _rerun_fragment():
    """프래그먼트 안이면 그 프래그먼트만 다시 그린다. 전체 실행 중이면 실행을 마친 뒤 전체를 다시
    실행한다 — 탭 중간의 st.rerun()은 뒤 탭 위젯 상태를 지우기 때문(rerun_after_render 참고)."""
    from streamlit.errors import StreamlitAPIException
    try:
        st.rerun(scope="fragment")
    except StreamlitAPIException:
        rerun_after_render()


def rerun_after_render():
    """앱 전체를 다시 실행하되, 이번 실행을 끝까지 마친 뒤에 한다(파일 맨 끝에서 처리).

    탭 중간에서 st.rerun()을 바로 부르면 그 뒤 탭(사업 전체 공기)의 위젯이 이번 실행에서
    그려지지 않는다. Streamlit은 st.rerun()을 '실행 완료'로 보고 그려지지 않은 위젯의 상태를
    지우므로, 분야별 업로드 파일·조수·체크박스가 초기화됐다('비작업일수 계산'을 누를 때 등).
    프래그먼트 안의 st.rerun()은 그 프래그먼트 위젯만 정리하므로 그대로 둬도 된다.
    """
    st.session_state["_rerun_after_render"] = True


def critical_first(source_items, detail_items, line_days):
    """상세표를 크리티컬 순으로 정렬한다: 공기를 정하는 구간(최장)의 항목을 맨 위에.

    구간(라인·구조물)끼리는 병행이고 구간 안은 순차라, 대공종의 작업일수는 최장 구간이 정한다.
    구간이 둘 이상이면 '주공정'(🔴 = 최장 구간)·'구간' 열을 앞에 붙이고 구간 일수가 긴 순서로,
    구간 안에서는 작업일수가 큰 항목부터 놓는다. 구간이 하나면 작업일수 순으로만 정렬한다.
    반환: (정렬한 source_items, 정렬한 detail_items) — 두 목록의 짝은 그대로 유지된다.
    """
    multi = len(line_days or {}) > 1
    crit = max(line_days, key=line_days.get) if multi else None

    def _ln(i):
        return source_items[i].get("_ukey") or "(공통)"

    order = sorted(range(len(source_items)), key=lambda i: (
        -(line_days.get(_ln(i), 0)) if multi else 0, _ln(i) if multi else "",
        -int(detail_items[i].get("작업일수", 0) or 0)))
    out = []
    for i in order:
        front = {"주공정": "🔴" if _ln(i) == crit else "", "구간": _ln(i)} if multi else {}
        out.append({**front, **detail_items[i]})
    return [source_items[i] for i in order], out


@st.fragment
def render_detail_table(detail_items, source_items, base_crew, key):
    """상세공종 표를 '1일작업량 수정'과 '투입조수' 열만 편집 가능하게 렌더링.

    - 투입조수: 항목별 조수(crew_by_item). 같은 공종이라도 장비·인원이 다른 항목에 사용.
    - 1일작업량 수정: 값을 넣으면 수동입력(manual_rates)으로 저장되어 0순위로 적용된다.
      추정값(노무비역산·승계)이 실제와 다를 때 표에서 바로 고칠 수 있게 하려는 것으로,
      기존에는 '매칭 안 됨' 항목만 수동입력이 가능해 이미 값이 있는 항목은
      화면에서 고칠 방법이 없었다.
    변경값은 calc_days_priority가 최우선으로 참조하므로 총계·소계·상세에 즉시 반영된다.
    """
    if not detail_items:
        return
    # 내부용 키(_로 시작)는 화면에 노출하지 않는다
    _view = []
    for i, d in enumerate(detail_items):
        row = {k: v for k, v in d.items() if not str(k).startswith("_")}
        it = source_items[i] if i < len(source_items) else {}
        ik = f"{it.get('name', '')}|{it.get('spec', '')}"
        # 아직 반영 전인 편집값이 있으면 그것을 보여준다(입력이 사라지지 않도록)
        _pend_r = st.session_state.get("pending_rate", {}).get(ik)
        if _pend_r:
            row["1일작업량 수정"] = float(_pend_r[0])
        else:
            mr = st.session_state.get("manual_rates", {}).get(ik, {})
            row["1일작업량 수정"] = float(mr.get("daily", 0.0) or 0.0)
        _pend_c = st.session_state.get("pending_crew", {}).get(ik)
        if _pend_c:
            row["투입조수"] = int(_pend_c[0])
        # 제외 여부 (사용자가 공기에서 빼기로 판단한 항목)
        _pend_x = st.session_state.get("pending_exclude", {}).get(ik)
        if _pend_x is not None:
            row["제외"] = bool(_pend_x)
        else:
            row["제외"] = ik in st.session_state.get("excluded_items", set())
        _view.append(row)

    _editable = {"투입조수", "1일작업량 수정", "제외"}
    _sig = "|".join(f"{it.get('name', '')}^{it.get('spec', '')}^{it.get('_ukey', '')}" for it in source_items)
    key = f"{key}_{zlib.crc32(_sig.encode('utf-8'))}"
    edited = st.data_editor(
        pd.DataFrame(_view),
        hide_index=True,
        width="stretch",
        key=key,
        disabled=[c for c in _view[0].keys() if c not in _editable],
        column_config={
            "투입조수": st.column_config.NumberColumn(
                "투입조수", min_value=1, max_value=200, step=1,
                help="이 항목만의 투입조수. 값을 바꾸면 작업일수가 즉시 다시 계산됩니다.",
            ),
            "1일작업량 수정": st.column_config.NumberColumn(
                "1일작업량 수정", min_value=0.0, step=0.1, format="%.2f",
                help="추정값이 실제와 다르면 여기에 직접 입력하세요(0이면 기존 값 사용). "
                     "입력하면 수동입력으로 저장되어 가장 먼저 적용됩니다.",
            ),
            "제외": st.column_config.CheckboxColumn(
                "제외", help="체크하면 이 항목을 공기 계산에서 뺍니다(0일 처리). "
                            "본공정과 병행되거나 공기에 영향이 없다고 판단한 항목에 사용하세요.",
            ),
        },
    )
    st.session_state.setdefault("crew_by_item", {})
    st.session_state.setdefault("manual_rates", {})
    # 편집값은 곧바로 반영하지 않고 '대기 목록'에 모은다.
    # 셀을 하나 고칠 때마다 전체 재계산(st.rerun)이 돌면 매번 수 초씩 걸려
    # 여러 항목을 연달아 수정하기 어렵기 때문이다.
    st.session_state.setdefault("pending_crew", {})
    st.session_state.setdefault("pending_rate", {})
    st.session_state.setdefault("pending_exclude", {})
    st.session_state.setdefault("excluded_items", set())

    pending_here = 0
    for i, item in enumerate(source_items):
        if i >= len(edited):
            break
        ik = f"{item['name']}|{item.get('spec', '')}"

        # 투입조수
        try:
            new_c = int(edited.iloc[i]["투입조수"])
            cur_c = int(st.session_state["crew_by_item"].get(ik, base_crew))
            if new_c != cur_c:
                st.session_state["pending_crew"][ik] = (new_c, int(base_crew))
                pending_here += 1
            else:
                st.session_state["pending_crew"].pop(ik, None)
        except Exception:
            pass

        # 제외 체크
        try:
            new_x = bool(edited.iloc[i]["제외"])
            cur_x = ik in st.session_state["excluded_items"]
            if new_x != cur_x:
                st.session_state["pending_exclude"][ik] = new_x
            else:
                st.session_state["pending_exclude"].pop(ik, None)
        except Exception:
            pass

        # 1일작업량 수정
        try:
            new_r = float(edited.iloc[i]["1일작업량 수정"] or 0.0)
            cur_r = float(st.session_state["manual_rates"].get(ik, {}).get("daily", 0.0) or 0.0)
            if abs(new_r - cur_r) > 1e-9:
                st.session_state["pending_rate"][ik] = (new_r, item.get("unit", ""))
                pending_here += 1
            else:
                st.session_state["pending_rate"].pop(ik, None)
        except Exception:
            pass

    # 이 표에서 수정한 항목만 세어 바로 아래에 반영 버튼을 둔다.
    # @st.fragment 덕분에 셀 편집 시 이 표만 다시 그려지고 전체 재계산은 일어나지 않는다.
    # 버튼을 누를 때만 st.rerun()으로 전체를 갱신한다.
    _mine = {f"{it['name']}|{it.get('spec','')}" for it in source_items}
    _pc_mine = {k: v for k, v in st.session_state["pending_crew"].items() if k in _mine}
    _pr_mine = {k: v for k, v in st.session_state["pending_rate"].items() if k in _mine}
    _px_mine = {k: v for k, v in st.session_state["pending_exclude"].items() if k in _mine}
    _n_mine = len(_pc_mine) + len(_pr_mine) + len(_px_mine)
    if _n_mine:
        _b1, _b2 = st.columns([3, 1])
        with _b1:
            st.caption(f"✏️ 이 표에서 수정한 {_n_mine}건이 아직 반영되지 않았습니다. 다 고친 뒤 오른쪽 버튼을 누르세요.")
        with _b2:
            if st.button(f"🔄 {_n_mine}건 반영", key=f"apply_{key}", type="primary", width="stretch"):
                st.session_state.setdefault("crew_by_item", {})
                st.session_state.setdefault("manual_rates", {})
                for _ik, (_v, _base) in _pc_mine.items():
                    if _v == _base:
                        st.session_state["crew_by_item"].pop(_ik, None)
                    else:
                        st.session_state["crew_by_item"][_ik] = _v
                    st.session_state["pending_crew"].pop(_ik, None)
                for _ik, (_v, _u) in _pr_mine.items():
                    if _v > 0:
                        st.session_state["manual_rates"][_ik] = {"daily": _v, "unit": _u}
                    else:
                        st.session_state["manual_rates"].pop(_ik, None)
                    st.session_state["pending_rate"].pop(_ik, None)
                for _ik, _v in _px_mine.items():
                    if _v:
                        st.session_state["excluded_items"].add(_ik)
                    else:
                        st.session_state["excluded_items"].discard(_ik)
                    st.session_state["pending_exclude"].pop(_ik, None)
                st.rerun()


def _render_apply_rates(scope_key: str):
    """대기 중인 1일작업량 수정을 한 번에 반영하는 버튼.

    수동입력 관리 탭의 검토 섹션용. 값을 입력할 때마다 즉시 반영하면
    입력 하나마다 전체 재계산이 돌아 느리고, 반대로 rerun을 안 하면
    결과표·총공사기간이 갱신되지 않아 "저장해도 안 바뀐다"처럼 보인다.
    그래서 대기 목록에 모았다가 버튼을 눌렀을 때만 반영·재계산한다.
    """
    _pending = st.session_state.get("pending_rate", {})
    if not _pending:
        return
    _n = len(_pending)
    _a1, _a2 = st.columns([3, 1])
    with _a1:
        st.warning(f"✏️ 수정한 {_n}건이 아직 반영되지 않았습니다. 다 입력한 뒤 오른쪽 버튼을 누르세요.")
    with _a2:
        if st.button(f"🔄 {_n}건 반영", key=f"apply_rates_{scope_key}",
                     type="primary", width="stretch"):
            st.session_state.setdefault("manual_rates", {})
            for _ik, (_v, _u) in _pending.items():
                if _v > 0:
                    st.session_state["manual_rates"][_ik] = {"daily": _v, "unit": _u}
                else:
                    st.session_state["manual_rates"].pop(_ik, None)
            st.session_state["pending_rate"] = {}
            st.session_state["_manual_applied"] = {
                "n": _n, "before": int(st.session_state.get("total_work_days", 0) or 0),
                "total_before": int((st.session_state.get("weather_result") or {}).get("total_days", 0) or 0)}
            # 검토 섹션은 @st.fragment 안이라 프래그먼트만 다시 실행된다 — 파일 끝의 미뤄 둔 재실행
            # (rerun_after_render)에 닿지 않아 값은 저장돼도 작업일수·공기가 그대로였다.
            # 프래그먼트 안의 st.rerun()은 앱 전체를 다시 실행한다(프래그먼트 위젯만 정리되므로 안전).
            st.rerun()


def is_non_work_category(cat_name: str) -> bool:
    """대공종명이 시공이 아닌(비용·서류·자재) 성격이면 True."""
    return any(kw in (cat_name or "") for kw in NON_WORK_CATEGORY_KEYWORDS)


def naeyeok_to_hierarchy(hier_items):
    """
    naeyeok_parser.parse_naeyeok_hierarchy_items()의 평평한(flat) 리스트를
    기존 app.py가 기대하는 hierarchy 딕셔너리 구조로 변환하는 어댑터.

    기존 구조({'level','name','items','sub_categories'})와 동일한 모양으로
    맞춰서, 결과표/주공정선택/수동입력 등 하위 로직을 신양식·구양식 모두
    무수정으로 재사용할 수 있게 한다.

    level은 "90.N.1" 형식의 합성 코드를 씀 (구양식의 "1.1"/"1.2"/"2.1" 등과
    절대 겹치지 않도록 90번대를 예약 — 크루설정 탭의 major_names 하드코딩
    라벨과 우연히 매칭되어 엉뚱한 이름이 붙는 걸 방지).
    같은 대공종(예: 토공)은 라인(A-LINE 등)이 달라도 같은 major_key로 묶여
    최종적으로 "같은 공종명끼리 합산" 단계에서 하나로 합쳐진다 — 구양식이
    지구(Ⅰ/Ⅱ/Ⅲ)별로 반복되는 같은 공종을 합산하던 것과 동일한 동작.
    """
    major_order = {}
    cats = {}
    _split = bool(st.session_state.get("split_by_parent", False))
    for it in hier_items:
        cat_name = it.get("category") or "기타"
        # 상위 사업 구분 분리 옵션:
        # 한 내역서에 처리장과 관로가 같이 있으면 같은 '토공'이라도 굴착 조건·투입조수가
        # 달라 따로 산정해야 한다(실측: 3_토목도급의 토공이 간선관로/지선관로/옥외배수관/
        # 옥내배수관 4개로 나뉘어 있는데 하나로 병합됨). 켜면 '간선관로 > 토공'처럼 분리한다.
        if _split and it.get("parent"):
            cat_name = f"{it['parent']} > {cat_name}"
        if cat_name not in major_order:
            major_order[cat_name] = len(major_order) + 1
        idx = major_order[cat_name]
        if cat_name not in cats:
            cats[cat_name] = {
                "level": f"90.{idx}.1",
                "name": cat_name,
                "items": [],
                "sub_categories": [
                    # 항목을 합성 sub_category 하나로 감싼다.
                    # 이유: 결과표의 세부항목 렌더링과 '매칭 안 됨' 수집(unmatched_all)이
                    # sub_categories 경로에만 구현되어 있어서, items 직속으로 두면
                    # 수동입력(TAB6)에 항목이 아예 안 뜬다.
                    {
                        "level": "1)",
                        "name": cat_name,
                        "items": [],
                        "sub_categories": [],
                        "district": None,
                    }
                ],
            }
        cats[cat_name]["sub_categories"][0]["items"].append({
            "name": it.get("name", ""),
            "spec": it.get("spec", ""),
            "qty": it.get("qty", 0),
            "unit": it.get("unit", ""),
            "district": it.get("line", ""),
            # 구조물·동 단위(대공종 아래 단계). 병행 계산 옵션에서 라인처럼 쓴다.
            "subgroup": it.get("subgroup") or "",
        })
    return list(cats.values())


# 부록 엑셀 수식(작업일수 = ROUNDUP(수량 ÷ (1일 작업량 × 조)))이 앱과 같은 값을 내려면 화면용
# 문자열('13.5㎥')이 아니라 실제로 쓴 정확한 1일 작업량이 필요하다. 계산할 때마다 스레드별로
# 남겨 두고 calc_days_with_rate가 읽는다(세션마다 스크립트 스레드가 달라 섞이지 않는다).
import threading as _threading
_RATE_CAPTURE = _threading.local()


def _guide_key(s):
    return re.sub(r"[\s()（）]", "", str(s or ""))


def guideline_lookup(name, spec="", item_unit=""):
    """가이드라인 1일 작업량(1개 작업조) — (작업량, 단위, 근거) 또는 None.

    부록4 건축분야 표(guideline_work: 조건·단위까지 맞춰 봄) → 토목 부록 표(GUIDELINE_APPENDIX_FULL:
    표 항목명이 내역서 항목명 안에 그대로 들어 있고 단위가 같을 때만). 예전의 느슨한 매칭(항목명이 표 항목명의
    일부이기만 해도 매칭)은 오매칭이 많아 노무비 역산 뒤의 마지막 대안으로만 남겨 둔다.

    노무비 대조(사용자 기준 2026-11-03): 이름·조건이 맞아도 내역서 항목의 단위 노무비가 가이드라인 작업조의
    단위 노무비(작업조 하루 노임 ÷ 1일 작업량, 이 내역서 노임표 기준)와 비슷할 때만(0.67~1.5배) 쓴다.
    더 가벼운(또는 무거운) 작업에 가이드라인 값을 씌우지 않게. 노무비를 모르면 대조 없이 쓴다.
    """
    m = gw.match(name, spec, item_unit, "토목")
    if m:
        ok, note = guideline_labor_check(m, name, spec)
        if ok:
            return m["daily"], m["unit"], gw.describe(m) + note
        return None
    full = _guide_key(f"{name} {spec}")
    nm = _guide_key(name)
    # 표 항목의 부수 작업(빗물받이 '연결단지관 접합'·'철거'·'제작' 등)은 그 표 값이 아니다
    if re.search(r"연결|단지관|접합|철거|뚜껑|교체|보수|청소|시험|제작|운반", nm):
        return None
    # 토목 부록표는 장비 시공(도로공사) 기준 — 인력·소규모 시공에는 맞지 않는다(보조기층 550㎥/일 등)
    if re.search(r"인력|소규모", full):
        return None
    data = GUIDELINE_APPENDIX_FULL or GUIDELINE_APPENDIX
    best = None
    for key, val in data.items():
        k = _guide_key(key)
        if len(k) < 4 or not (k == nm or k in full):
            continue
        # 맨홀 값(3개소/일 등)은 맨홀 1개소 전체 — 부재(하부구체·연직구체·상판)별 항목에 쓰면 배로 잡힌다
        if "맨홀" in k and re.search(r"구체|상판|상부|하부|슬래브|부속|뚜껑|사다리|인버트", full):
            continue
        dv = float(val.get("daily", 0) or 0)
        u = str(val.get("unit", "")).split("/")[0].strip()
        if dv <= 0 or u in ("", "-", "일") or not gw.unit_ok(u, item_unit):
            continue
        if best is None or len(k) > best[0]:            # 더 구체적인(긴) 표 항목 우선
            best = (len(k), dv, u, key)
    if best:
        return best[1], best[2], f"{best[3]} {best[1]:g}{best[2]}/일 (가이드라인 부록4 토목)"
    return None


def guideline_labor_check(m, name, spec):
    """(쓸지, 근거 문구). 내역서 단위 노무비 ÷ 가이드라인 단위 노무비가 0.67~1.5배면 쓴다."""
    tr = (st.session_state.get("naeyeok_labor_trace") or {}).get(labor_key_for(name, spec)) or {}
    item_ul = tr.get("단위노무비")
    wages = st.session_state.get("naeyeok_wages") or {}
    guide_ul = gw.unit_labor(m, wages, wages.get("보통인부", 0.0)) if wages else None
    sim = gw.labor_similar(item_ul, guide_ul)
    if sim is None:
        return True, ""
    note = f" · 노무비 대조 {item_ul / guide_ul:.2f}배(내역서 {item_ul:,.0f}원 / 가이드라인 {guide_ul:,.0f}원)"
    return bool(sim), note


def calc_days_with_rate(name, spec, qty, crews=DEFAULT_CREW, item_unit="", use_item_crew=True):
    """calc_days_priority + (그때 쓴 1일 작업량, 조수). 일수가 0이거나 값이 없으면 (None, None)."""
    _RATE_CAPTURE.v = None
    d, label, method = calc_days_priority(name, spec, qty, crews, item_unit, use_item_crew)
    daily, crew = getattr(_RATE_CAPTURE, "v", None) or (None, None)
    return d, label, method, daily, crew


def calc_days_priority(name, spec, qty, crews=DEFAULT_CREW, item_unit="", use_item_crew=True):
    """
    우선순위:
    0. 수동입력
    1. 단가산출근거 호표 Q값 (호표번호 1:1 매칭) / 일위대가_산근 코드 Q값 (신양식, 코드 1:1 매칭)
       / 일위대가 → 산근 A·Q
    2. 가이드라인 부록4 (조건·단위가 맞을 때) — guideline_lookup
    3. 표준품셈 Man-day
    4. 단가산출근거 Q값 (항목명 기반)
    
    item_unit: 실제 항목의 단위 (M, 개소, 본 등)
    crews: 대공종 단위 투입조수. 단, 항목별로 따로 지정된 조수가 있으면 그 값이 우선한다.
    use_item_crew: False면 항목별 조수를 무시하고 crews를 그대로 쓴다(투입조수 추천 시뮬레이션용).
    """
    if not qty or qty <= 0:
        return 0, "-", "-"

    def _unit_ok(rate_unit, it_unit):
        """1일작업량 단위와 항목 수량 단위가 호환되는지 확인.

        서로 다른 단위끼리 나누면(예: 82m ÷ 1.8개소) 의미 없는 일수가 나온다.
        표기 차이(m/M/㎥/M3 등)는 정규화해서 같은 것으로 본다.
        한쪽이 비어 있으면 판정하지 않고 통과시킨다.
        """
        def norm(u):
            u = str(u or "").strip().upper()
            u = u.replace("㎡", "M2").replace("㎥", "M3").replace("M³", "M3").replace("M²", "M2")
            return u
        a, b = norm(rate_unit), norm(it_unit)
        if not a or not b:
            return True
        return a == b

    # 가설건축물(현장사무소·창고·숙소 등)은 착공 전 준비기간에 설치하므로
    # 본공정 작업일수에 넣지 않는다. 넣으면 230㎡ 사무소가 87일씩 잡혀
    # 부대공 공기를 크게 부풀린다(실측 확인).
    # 준비기간은 비작업일수 탭의 '준비기간(개월)'로 별도 계상한다.
    try:
        _nm_t = name or ""
        if any(k in _nm_t for k in ("가설사무소", "가설건축물", "현장사무소", "가설사무실", "현장사무실")):
            return 0, "준비기간", "준비기간 포함"
    except Exception:
        pass

    # 사용자가 공기에서 빼기로 체크한 항목은 0일 처리.
    # 병행 작업이거나 공기에 영향이 없다고 설계자가 판단한 경우에 쓴다.
    try:
        if f"{name}|{spec or ''}" in st.session_state.get("excluded_items", set()):
            return 0, "제외", "사용자 제외"
    except Exception:
        pass

    # 항목별 조수 우선 적용.
    # 같은 대공종 안에서도 장비·인원이 다른 항목이 있어(예: 대구경 추진 vs 소구경 부설)
    # 상세표에서 항목마다 조수를 조정할 수 있게 한다. 여기 한 곳에서 처리하면
    # 총계·소계·상세 등 모든 호출부에 동일하게 반영된다.
    if use_item_crew:
        try:
            _cm = st.session_state.get("crew_by_item", {})
            _cv = _cm.get(f"{name}|{spec or ''}")
            if _cv:
                crews = int(_cv)
        except Exception:
            pass

    # 운반류는 본공정(토공·관부설 등)과 병행되므로 공기에서 제외 (토글 ON일 때).
    # 한 곳에서 처리 → 총계·sub합·상세 모든 호출부가 자동으로 동일하게 0일/병행 처리됨.
    #
    # 단, '상차'는 제외하지 않는다: 백호가 굴착을 멈추고 직접 싣는 작업이라
    # 그 시간만큼 본공정이 지연되므로 공기에 반영해야 한다(실무 확인).
    # 반면 덤프가 현장을 떠나 이동하는 운반·소운반·사토는 그동안 백호가 계속
    # 굴착할 수 있어 병행으로 본다.
    # 상차와 운반이 한 항목에 섞인 경우(사용자 기준 2026-10-22): 상차분 작업량을 따로 잡을 수 있으면
    # 상차분만 공기에 넣고(운반은 병행), 잡을 수 없으면 항목 전체를 병행으로 뺀다.
    #   - 산근에 '1.상차(굴착기 0.6㎥) Q=67.23㎥/hr'처럼 상차 구간이 있으면 그 Q가 상차분
    #   - 직상차('1.터파기 … 발생토에서 계상')는 상차 구간이 없다(터파기에 포함) → 병행.
    #     예전에는 이 블록의 첫 Q(덤프 운반 32.7㎥/hr)를 써서 운반 시간을 공기로 잡고 있었다(풍각 실측).
    try:
        _nm_h = name or ""
        _sp_h = spec or ""
        # 상차 판정: 항목명뿐 아니라 규격도 본다.
        # 실측(풍각): '흙운반(적치:토사) | 굴착기 직상차+덤프 운반:L=2.0km'처럼
        # 상차 작업이 규격에만 표기된 경우가 있어 이름만 보면 통째로 제외돼 버린다.
        # 단, '하치장 상차도(VAT포함)'는 자재 인도조건(상차도)이지 상차 작업이 아니므로 제외한다.
        # 이름에 '상차'가 없어도 산근에 상차 구간이 있으면 상차분을 잡는다(화성 '소운반-토사 | 1. 상차, 굴삭기
        # 0.7 M3'). 현장은 효율을 위해 덤프를 대기시키고 굴착하며 바로 싣는다 — 관로는 특히(사용자 기준).
        if st.session_state.get("exclude_haul", False) and any(k in _nm_h for k in ("운반", "사토", "잔토")):
            # 수동입력이 있으면 그 값을 쓴다(아래 0순위)
            if f"{name}|{spec}" not in st.session_state.get("manual_rates", {}):
                _lc = st.session_state.get("naeyeok_code_by_item", {}).get((name, spec))
                _ld = st.session_state.get("naeyeok_loading_daily", {}).get(_lc) if _lc is not None else None
                if not _ld or not _ld[0]:
                    _has_loading = ("상차" in _nm_h) or ("상차" in _sp_h and "상차도" not in _sp_h)
                    return 0, "병행", ("병행(상차분 산정 불가)" if _has_loading else "병행(제외)")
                _dv, _du = _ld
                days = math.ceil(qty / (_dv * crews))
                _RATE_CAPTURE.v = (_dv, crews)
                return days, f"{_dv:.1f}{_du}", "상차분만(운반 병행)"
    except Exception:
        pass

    # 0순위: 수동입력 (최우선)
    try:
        if "manual_rates" in st.session_state:
            manual_key = f"{name}|{spec}"  # 이름+규격으로 키 생성
            if manual_key in st.session_state["manual_rates"]:
                manual_data = st.session_state["manual_rates"][manual_key]
                daily_val = manual_data.get("daily", 0)
                unit = manual_data.get("unit", "")
                if daily_val > 0:
                    days = math.ceil(qty / (daily_val * crews))
                    _RATE_CAPTURE.v = (daily_val, crews)
                    return days, f"{daily_val:.1f}{unit}", "수동입력"
    except Exception:
        pass

    # 0.5순위: 실무 기준값 override
    # 배수설비(가옥·공장 인입)는 일위대가 1개소 안에 관로+토공+포장이 모두 묶여 있어
    # 노무비 역산 시 0.03~0.08개소/일(1개소당 13~14인·일)로 잡히지만,
    # 실제 현장은 '1개조가 하루에 1가구(1개소)'를 완료한다. 실측 기준을 우선 적용한다.
    try:
        _nm_s = name or ""
        # 단위 인자가 항상 전달되지는 않으므로(집계 호출부는 생략) 항목명으로만 판정한다.
        # '연막시험' 등 검사 성격 항목은 제외.
        if "배수설비" in _nm_s and not any(k in _nm_s for k in ("시험", "검사", "조사")):
            days = math.ceil(qty / (1.0 * crews))
            _RATE_CAPTURE.v = (1.0, crews)
            return days, "1.0개소", "실무기준(1조=1개소/일)"
    except Exception:
        pass

    # 1순위: 단가산출근거 호표 Q값 (호표번호로 1:1 매칭; 형식1=Q=/HR 기반)
    try:
        hopyo_map = st.session_state.get("hopyo_by_item", {})
        hopyo_daily = st.session_state.get("hopyo_daily", {})
        hopyo_no = hopyo_map.get((name, spec))
        if hopyo_no is not None and hopyo_no in hopyo_daily:
            daily_val, unit = hopyo_daily[hopyo_no]
            if daily_val and daily_val > 0:
                days = math.ceil(qty / (daily_val * crews))
                _RATE_CAPTURE.v = (daily_val, crews)
                return days, f"{daily_val:.1f}{unit}", "단가산출근거(호표)"
    except Exception:
        pass

    # 1순위: 일위대가_산근 코드 Q값 (신양식 — 코드로 1:1 매칭; 호표 방식과 동일 우선순위)
    try:
        naeyeok_map = st.session_state.get("naeyeok_code_by_item", {})
        naeyeok_daily = st.session_state.get("naeyeok_code_daily", {})
        naeyeok_code = naeyeok_map.get((name, spec))
        if naeyeok_code is not None and naeyeok_code in naeyeok_daily:
            daily_val, unit = naeyeok_daily[naeyeok_code]
            if daily_val and daily_val > 0:
                days = math.ceil(qty / (daily_val * crews))
                _RATE_CAPTURE.v = (daily_val, crews)
                return days, f"{daily_val:.1f}{unit}", "일위대가_산근(코드)"
    except Exception:
        pass

    # 1순위: 일위대가 → 산근 A·Q (설계내역서가 일위대가를 가리키고, 그 구성 작업이 산근의 A·Q를 가리킴)
    # 구성 작업이 여럿이면(설치 + 해체 등) 순서대로 하는 작업으로 보고 일수를 더한다.
    # A·Q가 없는 나머지 구성은 직종별 인수로 계산해 더한다.
    try:
        _aq_k = labor_key_for(name, spec)
        _aq = st.session_state.get("naeyeok_aq_daily", {}).get(_aq_k) if _aq_k is not None else None
        if _aq:
            daily_val, unit = _aq[0], _aq[1]
            if daily_val and daily_val > 0 and _unit_ok(unit, item_unit):
                days = math.ceil(qty / (daily_val * crews))
                _RATE_CAPTURE.v = (daily_val, crews)
                _src = "일위대가 일당시공량" if (len(_aq) > 2 and _aq[2] == "일당 시공량") else "일위대가→산근(A·Q)"
                return days, f"{daily_val:.1f}{unit}", _src
    except Exception:
        pass

    # 2순위: 가이드라인 (사용자 기준 2026-11-02: 1순위 내역서 Q값, 2순위 가이드라인)
    # 부록4 1일 작업량은 품셈 생산성 기준 '1개 작업조'의 값이라 앱의 1조와 같다.
    # 조건(난이도·높이·규격)과 단위가 맞을 때만 쓴다 — 맞지 않으면 아래 순위로 넘긴다.
    try:
        _g = guideline_lookup(name, spec, item_unit)
        if _g:
            _dv, _du, _lbl = _g
            days = math.ceil(qty / (_dv * crews))
            _RATE_CAPTURE.v = (_dv, crews)
            return days, f"{_dv:.1f}{_du}", "가이드라인"
    except Exception:
        pass

    # 1.4순위: 동일 계열 Q값 승계 (기계 위주 항목의 역산 과소평가 보정)
    try:
        _fb = st.session_state.get("naeyeok_series_fallback", {})
        _km = st.session_state.get("naeyeok_labor_key_by_item", {})
        _cm = st.session_state.get("naeyeok_code_by_item", {})
        _strict = st.session_state.get("labor_key_strict", False)
        _key = _km.get((name, spec)) if _strict else _km.get((name, spec), _cm.get((name, spec)))
        if _key is not None and _key in _fb:
            daily_val, unit = _fb[_key]
            if daily_val and daily_val > 0 and _unit_ok(unit, item_unit):
                days = math.ceil(qty / (daily_val * crews))
                _RATE_CAPTURE.v = (daily_val, crews)
                return days, f"{daily_val:.1f}{unit}", "동일계열 Q승계"
    except Exception:
        pass

    # 1.44순위: 표준품셈 작업조 기준 (품셈 원문에서 확인한 공종)
    # 품셈 1-2-8: "작업조는 일당시공량을 시공하기 위한 필수자원의 조합"
    # → 여기 값은 '1개 작업조'가 하루에 하는 양이고, 앱의 투입조수 1이 그 1세트다.
    # 노무비 역산(1인 기준)보다 근거가 확실하므로 우선 적용한다.
    try:
        if HAS_PUMSEM_CREW:
            _nm_p = name or ""
            _sp_p = spec or ""
            _txt_p = f"{_nm_p} {_sp_p}"

            # 흄관(철근콘크리트관) 부설·접합 / 철거 — 관경별
            if any(k in _nm_p for k in ("흄관", "원심력", "철근콘크리트관")):
                _md = re.search(r"[DØΦ]?\s*(\d{3,4})\s*(?:㎜|mm)?", _sp_p)
                if _md:
                    _dia = int(_md.group(1))
                    _is_rm = any(k in _nm_p for k in ("철거", "제거"))
                    _r = hume_pipe_rate(_dia, removal=_is_rm)
                    if _r and _unit_ok("본", item_unit):
                        _dv, _pers = _r
                        days = math.ceil(qty / (_dv * crews))
                        _RATE_CAPTURE.v = (_dv, crews)
                        return days, f"{_dv:g}본", f"표준품셈 조기준({_pers}인/조)"

            # 시스템 동바리 설치 및 해체 — 높이·설치간격별
            if "시스템" in _nm_p and "동바리" in _nm_p:
                # 내역서 표기는 '5m 초과∼10m 이하'처럼 공백과 물결표(∼)가 섞여 있어
                # 공백 제거 + 물결표 통일 후 비교한다.
                _norm_p = re.sub(r"\s+", "", _txt_p).replace("∼", "~")
                _h = None
                for _lbl in ("10m초과~20m이하", "20m초과~30m이하", "5m초과~10m이하", "5m이하"):
                    if _lbl in _norm_p:
                        _h = _lbl
                        break
                _sp_lbl = None
                for _lbl in ("0.6m초과~0.8m이하", "0.6m이하", "0.8m초과"):
                    if _lbl in _norm_p:
                        _sp_lbl = _lbl
                        break
                if _h:
                    _r = system_support_rate(_h, _sp_lbl)
                    if _r and _unit_ok("공㎥", item_unit):
                        _dv, _pers = _r
                        days = math.ceil(qty / (_dv * crews))
                        _RATE_CAPTURE.v = (_dv, crews)
                        return days, f"{_dv:g}공㎥", f"표준품셈 조기준({_pers}인/조)"
    except Exception:
        pass

    # 1.45순위: 표준품셈 테이블 (관부설·되메우기·포장·맨홀·추진 등 주요 공종)
    # 흄관 접합·부설처럼 표준품셈에 관경별 1일 시공량이 표로 있는 항목은
    # 노무비 역산보다 이 값을 우선한다. 역산은 노무비를 1인 단가로 나눠
    # '1인 기준'이 나오는데, 품셈 표는 '1개 조' 기준이라 4배가량 차이가 났다
    # (실측: 흄관 D300 역산 4.06본 vs 품셈 16본/조).
    # 앱의 투입조수 1 = 품셈 표의 1개 조(세트)로 본다.
    try:
        if HAS_DAILY_WORK:
            _t = f"{name} {spec or ''}"
            # 적용 제외: 철거·하차비 등은 부설 품셈과 성격이 달라 제외한다
            # (실측: '흄관하차비', '콘크리트관철거(흄관)'가 부설 품셈을 가져가는 오탐 발생).
            # 부설 품셈이 엉뚱한 작업에 붙는 것을 막는다.
            # '절단'은 가이드라인에 별도 값(콘크리트포장절단 500m 등)이 있어
            # 부설 품셈을 쓰면 크게 과소평가된다(실측: 2.3개소/일).
            _skip = any(k in name for k in
                        ("철거", "하차", "제거", "폐기", "운반", "상차", "절단", "청소", "시험"))
            for _kws, _dias, _key in ([] if _skip else WORK_KEY_MAP):
                if not any(k in _t for k in _kws):
                    continue
                if _dias and not any(d in _t for d in _dias):
                    continue
                _info = DAILY_WORK.get(_key)
                if not _info:
                    break
                _dv = _info.get("daily")
                _du = _info.get("unit", "")
                # DAILY_WORK의 daily 값은 '1개 조'의 하루 생산량이다.
                # crews 필드는 그 조를 이루는 인원수(예: 포장 5인, 배관 3인)이지
                # '몇 개 조'가 아니므로 값을 나누면 안 된다.
                # (검증: 아스팔트포장 600㎡를 5로 나누면 120㎡가 되어
                #  실측 Q산식 4,800㎡의 1/40이 되어버림)
                if _dv and _dv > 0 and _unit_ok(_du, item_unit):
                    days = math.ceil(qty / (_dv * crews))
                    _RATE_CAPTURE.v = (_dv, crews)
                    return days, f"{_dv:g}{_du}", "표준품셈"
                break
    except Exception:
        pass

    # 1.5순위: 일위대가 노무비 역산 (Q산식이 없는 블록 — 설계자 직접산정값보다는 신뢰도 낮음)
    try:
        labor_key_map = st.session_state.get("naeyeok_labor_key_by_item", {})
        naeyeok_map = st.session_state.get("naeyeok_code_by_item", {})
        labor_daily = st.session_state.get("naeyeok_labor_daily", {})
        _strict2 = st.session_state.get("labor_key_strict", False)
        naeyeok_code = (labor_key_map.get((name, spec)) if _strict2
                        else labor_key_map.get((name, spec), naeyeok_map.get((name, spec))))
        if naeyeok_code is not None and naeyeok_code in labor_daily:
            daily_val, unit, job = labor_daily[naeyeok_code]
            if daily_val and daily_val > 0 and _unit_ok(unit, item_unit):
                days = math.ceil(qty / (daily_val * crews))
                _RATE_CAPTURE.v = (daily_val, crews)
                return days, f"{daily_val:.1f}{unit}", f"노무비역산({job})"
    except Exception:
        pass

    # 마지막 대안: 가이드라인 느슨한 매칭(항목명 일부만 같아도) — 오매칭이 있어 노무비 역산보다 뒤
    try:
        # 정확한 매칭 시도
        full_name = f"{name} {spec}".strip()
        
        # GUIDELINE_APPENDIX_FULL 우선 사용 (확장판)
        guideline_data = GUIDELINE_APPENDIX_FULL if GUIDELINE_APPENDIX_FULL else GUIDELINE_APPENDIX
        
        # 띄어쓰기 제거 및 괄호 제거한 버전 준비
        full_name_no_space = full_name.replace(" ", "").replace("(", "").replace(")", "")
        name_no_space = name.replace(" ", "").replace("(", "").replace(")", "")
        
        for key, val in guideline_data.items():
            matched = False
            key_no_space = key.replace(" ", "").replace("(", "").replace(")", "")
            
            # 매칭 조건 (우선순위)
            # 1. 정확한 전체 매칭 (띄어쓰기/괄호 무시)
            if key_no_space == full_name_no_space or key_no_space == name_no_space:
                matched = True
            
            # 2. 가이드라인 키가 항목명에 포함 (띄어쓰기/괄호 무시)
            elif key_no_space in full_name_no_space or key_no_space in name_no_space:
                matched = True
            
            # 3. 항목명이 가이드라인 키에 포함 (띄어쓰기/괄호 무시)
            elif name_no_space in key_no_space:
                matched = True
            
            # 4. 원본 문자열 매칭 (띄어쓰기 있는 버전)
            elif key == full_name or key == name or key in full_name or key in name:
                matched = True
            
            # 5. 핵심 키워드 매칭 (특수 케이스)
            # "조립식맨홀설치" → "조립식맨홀" 매칭
            elif "조립식맨홀" in key and "조립식맨홀" in name:
                matched = True
            elif "맨홀뚜껑" in key and "맨홀뚜껑" in name:
                matched = True
            # 🔥 수정: 추진공은 "강관" + "추진" 조합만 매칭 (오매칭 방지)
            # 원래 코드: elif "추진" in key and "추진" in name and len(key) > 2:
            # 문제: "추진" 키워드만으로 다른 항목과 오매칭되어 1850일 폭발
            elif "추진" in key and "추진" in name and "강관" in key and "강관" in (name + spec):
                matched = True
            
            if matched:
                base_daily = val.get("daily", 0)
                unit = val.get("unit", "")
                
                # ⚠️ 의심스러운 가이드라인 스킵 (이상 값 방지)
                # 1. unit="일" 같이 명확하지 않은 단위
                # 2. daily가 1 미만으로 너무 작은 값 (1m/일 미만은 비정상)
                unit_clean = unit.strip().lower()
                if unit_clean in ["일", "day", "days", ""]:
                    # 단위가 "일"이면 의미 불명확 → 매칭 안 됨으로 처리
                    continue
                if base_daily > 0 and base_daily < 1:
                    # 1일에 1단위 미만은 너무 작음 → 매칭 안 됨으로 처리
                    continue
                
                # ⚠️ 단위 불일치 체크
                if item_unit and unit and base_daily > 0:
                    # 단위 정규화
                    item_unit_clean = item_unit.strip().lower().replace(" ", "")
                    guideline_unit_clean = unit.split("/")[0].strip().lower().replace(" ", "")
                    
                    # M/일 vs 개소, 본/일 vs M 같은 불일치 감지
                    unit_mismatch = False
                    if "m" in guideline_unit_clean or "ｍ" in guideline_unit_clean:
                        if item_unit_clean not in ["m", "ｍ", "m3", "㎥"]:
                            unit_mismatch = True
                    elif "본" in guideline_unit_clean:
                        if item_unit_clean not in ["본", "ea", "개"]:
                            unit_mismatch = True
                    elif "개소" in guideline_unit_clean or "ea" in guideline_unit_clean:
                        if item_unit_clean not in ["개소", "ea", "개", "본"]:
                            unit_mismatch = True
                    
                    if unit_mismatch:
                        # 단위 불일치 → 이 가이드라인은 스킵
                        continue
                
                if base_daily > 0:
                    if is_machine_based(name):
                        days = math.ceil(qty / (base_daily * crews))
                        _RATE_CAPTURE.v = (base_daily, crews)
                        label = f"{base_daily}{unit}"  # 조수 제거
                    else:
                        days = math.ceil(qty / (base_daily * crews))
                        _RATE_CAPTURE.v = (base_daily, crews)
                        label = f"{base_daily}{unit}"  # 조수 제거
                    return days, label, "가이드라인"
        
        # 관부설 직경별 매칭
        if any(kw in name for kw in ["관 부설","관부설","고강성PVC","PE다중벽","이중벽관","주철관","GRP관"]):
            dia = extract_diameter(spec)
            if dia:
                pipe_rates = {200:5, 300:4, 450:3, 600:2.5, 800:2, 1000:1.5, 1200:1.2}
                closest = min(pipe_rates.keys(), key=lambda x: abs(x - dia))
                daily = pipe_rates[closest]
                days = math.ceil(qty / (daily * crews))
                _RATE_CAPTURE.v = (daily, crews)
                return days, f"{daily}본/일", "가이드라인"  # 조수 제거
    except Exception:
        pass

    # 2순위: 표준품셈 터파기·관부설 — 품셈 작업조(1조) 기준
    # 품셈이 작업조와 일당 시공량을 주면 그 1개 작업조가 앱의 1조다(1.44순위와 같은 원칙).
    # 직종별 인수만 있는 본당 표(유리섬유복합관·파형강관 등)는 1조 = 인수 비율 그대로의 품셈 구성원.
    # 이전에는 출처를 알 수 없는 직종 합계표를 '÷ (8 × 조수)'로 써서 인력 터파기를 하루 94㎥로
    # 잡았다(품셈 3-2-1 특별인부 1인 3.6㎥의 26배). 또 '굴착'·'흄관' 글자만 보고 H파일 근입,
    # 흄관접속관·보강거푸집에도 붙었다 → 관련 없는 작업은 빼고 단위가 맞을 때만 쓴다.
    try:
        if HAS_LABOR_RATES:
            _nm2, _sp2 = name or "", spec or ""
            _skip2 = any(k in _nm2 for k in (
                "운반", "철거", "하차", "상차", "제거", "절단", "파일", "천공", "근입", "항타",
                "말뚝", "추진", "접속", "보강", "거푸집", "이음", "곡관"))
            if not _skip2 and any(kw in _nm2 for kw in ("터파기", "굴착", "줄파기")):
                if "인력" in f"{_nm2} {_sp2}" or "줄파기" in _nm2:
                    _dv, _soil = lr.manual_excavation_daily(_sp2)
                    _crew_lbl = "특별인부 1인/조"
                else:
                    _dv, _soil = lr.machine_excavation_daily(_sp2)
                    _crew_lbl = "굴착기 1대/조"
                if _dv and _unit_ok("㎥", item_unit):
                    days = math.ceil(qty / (_dv * crews))
                    _RATE_CAPTURE.v = (_dv, crews)
                    return days, f"{_dv:g}㎥", f"표준품셈 조기준({_crew_lbl})"

            pipe_kws = ["관 부설", "관부설", "이중벽관", "주철관", "흄관", "콘크리트관",
                        "GRP관", "유리섬유복합관", "파형강관", "PE다중벽", "고강성PVC"]
            if not _skip2 and any(kw in _nm2 for kw in pipe_kws):
                dia = extract_diameter(_sp2)
                if dia and _unit_ok("본", item_unit):
                    _r = lr.pipe_crew_daily(_nm2, dia)
                    if _r:
                        _dv, _crew, _ = _r
                        days = math.ceil(qty / (_dv * crews))
                        _RATE_CAPTURE.v = (_dv, crews)
                        return days, f"{_dv:g}본", f"표준품셈 조기준({sum(_crew.values())}인/조)"
    except Exception:
        pass

    # 3순위: 단가산출근거
    try:
        if "dangagun_cache" in st.session_state:
            cache = st.session_state["dangagun_cache"]
            
            # 항목명 + 규격으로 매칭 시도
            full_name = f"{name} {spec}".strip()
            
            for cached_name, info in cache.items():
                # 정확한 매칭 우선
                if cached_name == full_name or cached_name in full_name or full_name in cached_name:
                    # hourly 값 (시간당)
                    if "hourly" in info:
                        hourly_val = info.get("hourly", 0)
                        unit = info.get("unit", "")
                        if hourly_val > 0:
                            daily_val = hourly_val * 8
                            days = math.ceil(qty / (daily_val * crews))
                            _RATE_CAPTURE.v = (daily_val, crews)
                            return days, f"{daily_val:.1f}{unit.replace('/Hr','/일')}", "단가산출근거"  # 조수 제거
                    
                    # daily 값 (1일 작업량)
                    elif "daily" in info:
                        daily_val = info.get("daily", 0)
                        unit = info.get("unit", "")
                        if daily_val > 0:
                            days = math.ceil(qty / (daily_val * crews))
                            _RATE_CAPTURE.v = (daily_val, crews)
                            return days, f"{daily_val:.1f}{unit}", "단가산출근거"  # 조수 제거
                
                # 항목명만으로도 매칭 시도
                if name in cached_name or cached_name in name:
                    if "hourly" in info:
                        hourly_val = info.get("hourly", 0)
                        unit = info.get("unit", "")
                        if hourly_val > 0:
                            daily_val = hourly_val * 8
                            days = math.ceil(qty / (daily_val * crews))
                            _RATE_CAPTURE.v = (daily_val, crews)
                            return days, f"{daily_val:.1f}{unit.replace('/Hr','/일')}", "단가산출근거"  # 조수 제거
                    
                    elif "daily" in info:
                        daily_val = info.get("daily", 0)
                        unit = info.get("unit", "")
                        if daily_val > 0:
                            days = math.ceil(qty / (daily_val * crews))
                            _RATE_CAPTURE.v = (daily_val, crews)
                            return days, f"{daily_val:.1f}{unit}", "단가산출근거"  # 조수 제거
    except Exception:
        pass

    # 4순위: 매칭 안 됨 → 수동입력 필요
    return 0, "⚠️ 수동입력", "매칭 안 됨"


# ══════════════════════════════════════════════════════════════
# 목표 공기 기준 투입조수 추천
# ══════════════════════════════════════════════════════════════
def weather_monthly_for(station, conditions, region, ws, we, rain=True, cold=True, hot=True):
    """[ws, we] 구간의 월별 기상 비작업일수 A — [{"월", "일수", "합계", (조건별)}].

    가이드라인 지점이 있으면 부록3 월평균(부분 월은 일수 안분), 없으면 구버전 지역 자료.
    조건이 비었으면 기본 조건으로 대체되지 않도록 없는 키를 넘긴다(비작업일수 탭과 동일).
    """
    if HAS_GUIDELINE_WEATHER and station and conditions is not None:
        return get_weather_non_work_days(station, ws, we, conditions=conditions or ["__none__"])
    from calendar import monthrange as _mr
    rows = []
    for m in get_monthly_breakdown(region, ws, we, check_rain=rain, check_cold=cold, check_hot=hot) or []:
        _y, _mo = map(int, m["month"].split("-"))
        tot = float(m.get("rain", 0) or 0) + float(m.get("cold", 0) or 0) + float(m.get("hot", 0) or 0)
        rows.append({"월": m["month"], "일수": _mr(_y, _mo)[1], "합계": round(tot, 2),
                     "강우": m.get("rain", 0), "한랭": m.get("cold", 0), "폭염": m.get("hot", 0)})
    return {"total": round(sum(r["합계"] for r in rows), 1), "by_condition": {}, "monthly": rows}


def _non_work_for_window(wr, ws, we):
    """비작업일수 탭에서 계산한 조건(wr)과 같은 방식(고시 제8조 월별)으로 [ws, we] 구간의 비작업일수."""
    if we < ws:
        return 0.0
    _w = weather_monthly_for(wr.get("station"), wr.get("conditions"), wr.get("region", "서울"), ws, we,
                             wr.get("include_rain", True), wr.get("include_cold", True),
                             wr.get("include_hot", True))
    res = monthly_non_work(_w["monthly"], include_holidays=wr.get("include_holidays", True),
                           min_weekly_rest=wr.get("min_weekly_rest", True))
    return float(res["total"])


def target_work_days_from_months(wr, months):
    """발주처 목표 공기(개월, 착공~준공)를 목표 순작업일수로 환산.

    목표 공기 − 준비·시운전·정리 = 본공사 달력일수이고, 그 구간의 비작업일수를 뺀 것이
    순작업일수다(비작업일수 탭의 공사기간 모델을 거꾸로 푼 것).
    반환: (순작업일수, 본공사 달력일수, 비작업일수)
    """
    total = int(round(float(months) * 30.4))
    prep = int(wr.get("prep_days", 0) or 0)
    span = total - prep - int(wr.get("commission_days", 0) or 0) - int(wr.get("wrapup_days", 0) or 0)
    if span <= 0:
        return 0, span, 0.0
    ws = wr.get("work_start") or (wr["start_date"] + timedelta(days=prep))
    nw = _non_work_for_window(wr, ws, ws + timedelta(days=span - 1))
    return max(0, int(span - nw)), span, nw


def months_for_work_days(wr, work_days):
    """순작업일수를 착공~준공 개월로 되돌린다(목표 환산의 역함수, 이분탐색)."""
    if work_days <= 0:
        return 0.0
    lo, hi = 0.0, 300.0
    if target_work_days_from_months(wr, hi)[0] < work_days:
        return hi
    for _ in range(22):
        mid = (lo + hi) / 2
        if target_work_days_from_months(wr, mid)[0] >= work_days:
            hi = mid
        else:
            lo = mid
    return round(hi, 1)


def build_crew_model(rows, selected):
    """투입조수 계산용 모델: 주공정 대공종 → 라인 → [(항목키, 1조 일수)].

    앱의 공기 모델을 그대로 따른다: 대공종 작업일수 = 라인별(라인 안 항목은 순차 합) 일수의
    최댓값. 조수는 crew_by_item과 같은 항목(이름|규격) 단위라 같은 항목의 모든 라인에 공통이다.
    1조 일수 d1을 항목마다 한 번만 구해 두면 c조 일수는 ceil(d1/c)로 바로 나온다
    (ceil(ceil(x)/c) = ceil(x/c)이므로 calc_days_priority(…, c)와 값이 정확히 같다).
    반환: {"cats": [{"name", "lines"}], "base": {키: 현재 조수}, "meta": {키: 표시용 정보}}
    """
    cm = st.session_state.get("crew_by_item", {})
    rows_sel = [r for r in rows if r.get("공종명_pure") in selected] or list(rows)
    d1_cache, base, meta, cats = {}, {}, {}, []
    for r in rows_sel:
        cat_name = r.get("공종명_pure") or r.get("공종", "")
        lines = {}
        for it in r.get("세부항목", []):
            nm, sp = it["name"], it.get("spec", "")
            ck = (nm, sp, it.get("qty", 0), it.get("unit", ""))
            if ck not in d1_cache:
                d1_cache[ck] = int(calc_days_priority(nm, sp, it.get("qty", 0), 1, it.get("unit", ""),
                                                      use_item_crew=False)[0])
            d1 = d1_cache[ck]
            if d1 <= 0:
                continue
            key = f"{nm}|{sp}"
            # 작업일수 계산과 같은 병행 단위(라인 또는 라인·구조물)를 쓴다
            ln = it.get("_ukey") or it.get("district") or "(공통)"
            cur = int(cm.get(key) or r.get("crew", DEFAULT_CREW) or DEFAULT_CREW)
            base[key] = max(base.get(key, 0), cur)
            m = meta.setdefault(key, {"대공종": cat_name, "세부공종": nm, "규격": sp,
                                      "단위": it.get("unit", ""), "d1": [], "라인": set(), "구조물": set()})
            m["d1"].append(d1)
            m["라인"].add(ln)
            m["구조물"].add(it.get("_struct") or ln)
            lines.setdefault(ln, []).append((key, d1))
        cats.append({"name": cat_name, "lines": lines})
    return {"cats": cats, "base": base, "meta": meta}


def _crew_line_days(lst, crew):
    return sum(-(-d1 // crew[k]) for k, d1 in lst)


def _crew_cat_days(cat, crew):
    return max((_crew_line_days(l, crew) for l in cat["lines"].values()), default=0)


def eval_crews(model, crew, combine_sum):
    """조수 조합(crew)의 대공종별 일수와 주공정 일수(최장이면 max, 합산이면 sum)."""
    per = [_crew_cat_days(c, crew) for c in model["cats"]]
    return per, (sum(per) if combine_sum else max(per, default=0))


def recommend_crews(model, combine_sum, target, cap, caps=None):
    """목표 순작업일수 안에 주공정이 끝나도록 항목별 투입조수를 추천한다.

    - 최장(병행): 목표를 넘는 라인 중 초과가 가장 큰 라인에서 가장 긴 항목부터 1조씩 늘린다.
    - 합산(순차): 대공종 일수의 합만 목표 안에 들면 되므로, 합이 목표를 넘는 동안 각 대공종의
      가장 긴 라인에서 가장 긴 항목부터 늘린다. 대공종마다 목표를 비율로 쪼개면 작은 공종까지
      억지로 줄이게 된다(실측: 풍각 80개 항목 변경 → 24개).
    상한(cap, 항목별로는 caps[키])에 닿았거나 1조를 늘려도 일수가 줄지 않는 항목은 건드리지 않는다.
    반환: {항목키: 추천 조수} (모든 항목)
    """
    crew = dict(model["base"])
    caps = caps or {}

    def _cands(lst):
        """상한 미만이면서 1조 늘리면 일수가 실제로 줄어드는 항목의 (현재 일수, 키)."""
        out = []
        for k, d1 in lst:
            c = crew[k]
            if c < caps.get(k, cap) and -(-d1 // c) > -(-d1 // (c + 1)):
                out.append((-(-d1 // c), k))
        return out

    if combine_sum:
        while eval_crews(model, crew, True)[1] > target:
            best = None
            for cat in model["cats"]:
                if not cat["lines"]:
                    continue
                for cand in _cands(max(cat["lines"].values(), key=lambda l: _crew_line_days(l, crew))):
                    if best is None or cand > best:
                        best = cand
            if best is None:
                break
            crew[best[1]] += 1
    else:
        stuck = set()
        while True:
            worst = None
            for ci, cat in enumerate(model["cats"]):
                for ln, lst in cat["lines"].items():
                    over = _crew_line_days(lst, crew) - target
                    if over > 0 and (ci, ln) not in stuck and (worst is None or over > worst[0]):
                        worst = (over, ci, ln, lst)
            if worst is None:
                break
            _, ci, ln, lst = worst
            # 이 라인이 목표에 들어올 때까지 가장 긴 항목부터 조수를 늘린다
            while _crew_line_days(lst, crew) > target:
                cands = _cands(lst)
                if not cands:
                    stuck.add((ci, ln))
                    break
                crew[max(cands)[1]] += 1
    return crew


def critical_keys(model, combine_sum, target, crew_rec):
    """목표 공기를 좌우하는(크리티컬) 항목 키.

    최장(병행)은 목표를 넘는 라인의 항목, 합산(순차)은 대공종마다 가장 긴 라인의 항목이
    주공정 일수를 결정한다. 추천으로 조수가 바뀐 항목도 포함한다.
    """
    base = model["base"]
    keys = set()
    for cat in model["cats"]:
        if not cat["lines"]:
            continue
        if combine_sum:
            lst = max(cat["lines"].values(), key=lambda l: _crew_line_days(l, base))
            keys.update(k for k, _ in lst)
        else:
            for lst in cat["lines"].values():
                if _crew_line_days(lst, base) > target:
                    keys.update(k for k, _ in lst)
    keys.update(k for k in crew_rec if crew_rec[k] != base[k])
    return keys


@st.cache_data(show_spinner=False, max_entries=4)
def _dwg_candidates(pdf_bytes: bytes):
    """일반도 PDF의 (전체 쪽수, 평면도·단면도 후보 쪽)."""
    return dr.page_count(pdf_bytes), dr.find_plan_pages(pdf_bytes)


def _struct_items(structs):
    """구조물(라인)별 내역서 항목 — 면적 어림과 도면 대조에 쓴다."""
    out = {ln: [] for ln in structs}
    for r in (st.session_state.get("work_result") or {}).get("rows", []):
        if sp.civil_cat(r.get("공종명_pure") or "") != "구조물공":
            continue
        for it in r.get("세부항목", []):
            ln = it.get("_struct") or it.get("_ukey") or it.get("district") or "(공통)"
            if ln in out:
                out[ln].append(it)
    return out


def drawing_reader_ui(structs, items_by):
    """일반도 PDF → Claude가 구조물별 치수를 읽고, 앱이 면적 계산·내역서 대조 후 면적 표에 채운다."""
    with st.expander("📄 일반도 PDF로 면적 읽기 (Claude)", expanded=False):
        st.caption(
            "일반도(평면도·단면도) PDF를 올리면 Claude가 구조물별 바닥 치수·벽 길이·높이·두께를 읽고, 앱이 면적을 "
            "계산해 내역서 물량(버림·철근콘크리트·거푸집)과 대조합니다. 차이가 30%를 넘으면 잘못 읽었을 수 있다고 "
            "표시합니다. API 키가 없으면 '수동'으로 claude.ai(무료·Pro) 채팅에 붙여 넣어 같은 결과를 얻을 수 있습니다.")
        pdf = st.file_uploader("일반도 PDF (CAD에서 출력한 PDF 권장)", type=["pdf"], key="dwg_pdf")
        if not pdf:
            return
        data = pdf.getvalue()
        n_pages, cands = _dwg_candidates(data)
        if not cands:
            st.warning(f"'일반도'이면서 평면도·단면도가 든 쪽을 찾지 못했습니다(전체 {n_pages}쪽). "
                       "아래에서 쪽 번호를 직접 고르세요.")
        labels = {c["page"]: f"{c['page']}쪽 · {c['title']}" for c in cands}
        pages = st.multiselect(
            f"읽을 쪽 (전체 {n_pages}쪽 중 일반도 후보 {len(cands)}쪽 — 최대 {dr.MAX_PAGES}쪽)",
            options=list(range(1, n_pages + 1)), default=[c["page"] for c in cands][:dr.MAX_PAGES],
            format_func=lambda p: labels.get(p, f"{p}쪽"), key="dwg_pages")
        how = st.radio("읽는 방법", ["수동 — claude.ai 채팅에 붙여넣기 (추가 비용 없음)",
                                    "API — 내 Anthropic API 키로 자동 (쓴 만큼 결제)"],
                       key="dwg_mode", horizontal=False)
        if how.startswith("수동"):
            _manual_dwg_ui(data, pages, structs)
        else:
            _api_dwg_ui(data, pages, structs)
        _dwg_result_ui(items_by)


def _manual_dwg_ui(data, pages, structs):
    """수동 모드: 발췌 PDF 내려받기 → claude.ai에 지시문과 함께 올리기 → 답(JSON)을 붙여 넣기."""
    if not pages:
        st.info("읽을 쪽을 고르세요.")
        return
    st.markdown("**① 발췌 PDF 내려받기** → **② claude.ai 새 채팅에 PDF를 올리고 아래 지시문을 붙여 넣기** "
                "→ **③ Claude의 답(JSON)을 복사해 아래 칸에 붙여 넣기**")
    st.download_button("📥 ① 일반도 발췌 PDF 내려받기", data=dr.extract_pages_pdf(data, pages),
                       file_name=f"일반도_발췌_{len(pages)}쪽.pdf", mime="application/pdf", key="dwg_dl")
    st.caption("② 지시문 (오른쪽 위 복사 버튼)")
    st.code(dr.manual_prompt(structs, pages), language="text")
    pasted = st.text_area("③ Claude의 답 붙여넣기", height=180, key="dwg_paste",
                          placeholder='{"structures": [ ... ]}')
    if st.button("📋 붙여 넣은 답 반영", disabled=not pasted.strip(), key="dwg_parse"):
        try:
            st.session_state["dwg_result"] = dr.parse_manual(pasted)
        except ValueError as e:
            st.error(f"{e} — Claude에게 '지시문의 JSON 형식으로만 다시 답해 줘'라고 요청해 보세요.")


def _api_dwg_ui(data, pages, structs):
    """API 모드: 사용자 키로 Claude를 직접 호출."""
    _k1, _k2 = st.columns([2, 1])
    api_key = _k1.text_input("Anthropic API 키", type="password", key="anthropic_api_key",
                             help="console.anthropic.com에서 발급한 키(claude.ai 구독과 별도 결제). "
                                  "이 요청에만 쓰고 저장하지 않습니다.")
    model = _k2.selectbox("모델", list(dr.MODELS), format_func=lambda m: dr.MODELS[m], key="dwg_model")
    _price = {"claude-opus-5-5": (4, 20), "claude-sonnet-5-5": (2, 10)}[model]
    _est = len(pages) * 3500 * _price[0] / 1e6 + 10000 * _price[1] / 1e6
    st.caption(f"예상 비용: 약 ${_est:.2f} (쪽당 그림·글자 약 3,500토큰 + 응답 약 1만 토큰 가정)")
    if st.button("🔍 도면 읽기", disabled=not (api_key and pages), key="dwg_run"):
        if len(pages) > dr.MAX_PAGES:
            st.error(f"한 번에 {dr.MAX_PAGES}쪽까지만 읽습니다. 구조물 평면도·단면도만 고르세요.")
        else:
            try:
                import anthropic
                with st.spinner(f"Claude가 도면 {len(pages)}쪽을 읽는 중… (1~3분)"):
                    st.session_state["dwg_result"] = dr.read_drawings(
                        api_key, dr.render_pages(data, sorted(pages)), structs, model=model)
            except ImportError:
                st.error("anthropic 패키지가 설치되지 않았습니다(requirements.txt 확인).")
            except anthropic.AuthenticationError:
                st.error("API 키가 올바르지 않습니다.")
            except anthropic.PermissionDeniedError:
                st.error("이 API 키로는 해당 모델을 쓸 수 없습니다.")
            except anthropic.RateLimitError:
                st.error("요청 한도를 넘었습니다. 잠시 뒤 다시 시도하세요.")
            except anthropic.APIStatusError as e:
                st.error(f"API 오류({e.status_code}): {e.message}")
            except anthropic.APIConnectionError:
                st.error("Anthropic 서버에 연결하지 못했습니다(네트워크 확인).")
            except ValueError as e:
                st.error(str(e))


def _dwg_result_ui(items_by):
    """도면 읽기 결과(API·수동 공통): 면적 계산·내역서 대조 표와 '면적 채우기'."""
    res = st.session_state.get("dwg_result")
    if not res:
        return
    rows, apply = [], {}
    for s_ in res.get("structures", []):
        est = dr.areas_from_dims(s_)
        boq = cs.boq_quantities(items_by.get(s_["name"], []))
        bad = dr.check(est, boq) if s_["name"] in items_by else ["내역서 구조물명과 맞지 않음"]
        rows.append({"구조물": s_["name"], "바닥(㎡)": est["slab"], "벽 한 면(㎡)": est["wall"],
                     "버림 차이": dr.diff_pct(est["버림"], boq["버림"]),
                     "콘크리트 차이": dr.diff_pct(est["철근콘크리트"], boq["철근콘크리트"]),
                     "거푸집 차이": dr.diff_pct(est["거푸집"], boq["거푸집"]),
                     "판정": "⚠️ " + ", ".join(bad) if bad else "✅",
                     "계산식": s_.get("calc", ""), "메모": s_.get("notes", ""),
                     "쪽": ", ".join(str(p) for p in s_.get("pages", []))})
        if s_["name"] in items_by:
            apply[s_["name"]] = est
    st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch",
                 column_config={k: st.column_config.NumberColumn(format="%+.0f%%")
                                for k in ("버림 차이", "콘크리트 차이", "거푸집 차이")})
    u = res.get("usage", {})
    _tok = f" · 입력 {u.get('input', 0):,} / 출력 {u.get('output', 0):,} 토큰" if u else ""
    st.caption(f"{res.get('model', '')}{_tok}. "
               "차이는 (도면 추정 − 내역서) ÷ 내역서. 거푸집은 벽 양면 + 상부슬래브 하부로 추정합니다.")
    if apply and st.button(f"✅ 도면 값으로 면적 채우기 ({len(apply)}개 구조물)", key="dwg_apply"):
        store = st.session_state.setdefault("struct_areas", {})
        for nm, est in apply.items():
            store[nm] = {"slab": est["slab"], "wall": est["wall"],
                         "src": "도면(수동)" if "수동" in str(res.get("model")) else "도면(Claude API)"}
        st.session_state["struct_area_nonce"] = st.session_state.get("struct_area_nonce", 0) + 1
        _rerun_fragment()


def area_caps_ui(model):
    """면적 기준 동시 투입 상한(선택) — 체크하면 부지·구조물 면적을 받아 터파기·철근·거푸집의
    항목별 상한을 구한다(crew_space). 개략 검토에서는 끄고 '항목당 최대 투입조수'만 쓴다.
    반환: {항목키: 상한 조수}
    """
    if not st.checkbox(
            "📐 면적 기준 동시 투입 상한 사용 (터파기·철근·거푸집 — 상세 검토, 일반도 PDF 첨부는 여기)", value=False,
            key="area_caps_on",
            help="구조물 면적에서 공종별로 동시에 붙일 수 있는 조수를 구해 상한으로 씁니다. "
                 "개략 검토에서는 끄고 '항목당 최대 투입조수'만 쓰면 됩니다."):
        st.session_state["area_caps_basis"] = {}
        return {}
    st.caption(
        "동시 투입 상한 = 작업면적 ÷ (1조 인원 × 1인 작업공간). 1인 작업공간은 Thomas & Smith(1990)의 "
        "최적 생산성 기준 30.2㎡(최소는 19㎡), 1조 인원은 표준품셈 작업조(철근 조립 7~8인, 유로폼 5인, 합판 7인)이고 "
        "1일 작업량이 노무비 역산(직종별 1인)에서 왔으면 직종 수입니다. 작업면적은 철근 = 슬라브 + 벽체, "
        "거푸집 = 벽체 양면 + 슬라브, 터파기 = 구조물 바닥 합(굴착기 1대 영역 (2×작업반경)²으로 나눔 — "
        "작업반경은 내역서 산근·일위대가의 굴착기 규격(㎥)에서 제원표 최대 굴착반경으로 정함). "
        "국내 법령·연구에는 1인당 면적 기준이 없어 해외 연구값을 씁니다.")
    _a1, _a2, _a3 = st.columns(3)
    site = float(_a1.number_input("부지면적 (㎡, 0 = 미입력)", min_value=0.0, value=0.0, step=100.0,
                                  key="site_area"))
    per_area = float(_a2.number_input(
        "1인 작업공간 (㎡)", min_value=5.0, max_value=100.0, value=cs.PERSON_AREA_OPT, step=0.1,
        key="person_area", help="Thomas & Smith(1990): 최적 생산성 30.2㎡(기본값), 최소 19㎡"))
    radius = float(_a3.number_input(
        "굴착기 작업반경 — 규격 미확인 시 (m)", min_value=2.0, max_value=20.0, value=8.5, step=0.5,
        key="excavator_radius",
        help="내역서에서 굴착기 규격을 찾지 못한 터파기 항목에만 씁니다(기본 8.5m = 0.6㎥급 제원). "
             "찾은 항목은 규격별 제원표 최대 굴착반경을 씁니다."))
    structs = []
    for cat in model["cats"]:
        if sp.civil_cat(cat["name"]) == "구조물공":
            for k, m in model["meta"].items():
                if m["대공종"] == cat["name"]:
                    structs += [s_ for s_ in sorted(m["구조물"]) if s_ not in structs]
    store = st.session_state.setdefault("struct_areas", {})
    if structs:
        # 처음엔 내역서로 어림한 값(바닥 = 버림 ÷ 0.1m, 벽 = (거푸집 − 바닥) ÷ 2)을 채운다 — 개략 검토용.
        # 도면(Claude)이나 직접 입력으로 바꾼 값은 출처와 함께 유지한다.
        items_by = _struct_items(structs)
        basis = {}
        for ln in structs:
            e_slab, e_wall, basis[ln] = cs.estimate_areas(items_by.get(ln, []))
            if ln not in store:
                store[ln] = {"slab": e_slab, "wall": e_wall, "src": "내역서 어림" if (e_slab or e_wall) else "-"}
        _ed = st.data_editor(
            pd.DataFrame([{"구조물": ln, "바닥슬라브 면적(㎡)": float(store[ln].get("slab", 0.0)),
                           "벽체 면적(㎡, 한 면)": float(store[ln].get("wall", 0.0)),
                           "출처": store[ln].get("src", "입력"), "내역서 어림 근거": basis[ln]} for ln in structs]),
            hide_index=True, width="stretch", disabled=["구조물", "출처", "내역서 어림 근거"],
            key=f"struct_area_editor_{st.session_state.get('struct_area_nonce', 0)}")
        for _, r in _ed.iterrows():
            ln, v_s, v_w = r["구조물"], float(r["바닥슬라브 면적(㎡)"] or 0), float(r["벽체 면적(㎡, 한 면)"] or 0)
            if abs(v_s - store[ln].get("slab", 0)) > 1e-6 or abs(v_w - store[ln].get("wall", 0)) > 1e-6:
                store[ln] = {"slab": v_s, "wall": v_w, "src": "입력"}
        st.caption("기본값은 내역서로 어림한 값입니다(버림콘크리트가 아닌 기초 무근콘크리트가 섞이면 크게 틀릴 수 "
                   "있음). 표에서 직접 고치거나 아래 일반도 PDF 읽기로 바꿀 수 있습니다.")
        drawing_reader_ui(structs, items_by)
    else:
        st.caption("주공정에 구조물공 대공종이 없어 철근·거푸집 상한과 일반도 PDF 읽기는 쓰지 않습니다(구조물별 면적이 필요).")
    slab_sum = sum(store.get(ln, {}).get("slab", 0.0) for ln in structs)
    excav = min(slab_sum, site) if (slab_sum and site) else (slab_sum or site)
    trace_all = st.session_state.get("naeyeok_labor_trace") or {}
    buckets = st.session_state.get("excavator_buckets") or {}
    code_by_item = st.session_state.get("naeyeok_code_by_item") or {}
    caps, rows, basis_map = {}, [], {}
    for k, m in model["meta"].items():
        cls = cs.trade_class(m["세부공종"])
        if not cls:
            continue
        method = calc_days_priority(m["세부공종"], m["규격"], 1, 1, m["단위"], use_item_crew=False)[2]
        tr = trace_all.get(labor_key_for(m["세부공종"], m["규격"])) or {}
        persons = cs.crew_persons(cls, m["세부공종"], m["규격"], method, tr.get("작업조 인원"))
        r_item, r_note = radius, "규격 미확인 — 입력 반경"
        if cls == "터파기":
            _bk = ((buckets.get("code") or {}).get(code_by_item.get((m["세부공종"], m["규격"])))
                   or (buckets.get("alt") or {}).get(labor_key_for(m["세부공종"], m["규격"])))
            if _bk:
                r_item, r_note = cs.excavator_reach(_bk), f"굴착기 {_bk:g}㎥ → 최대 굴착반경 {cs.excavator_reach(_bk):g}m"
        best = None
        for ln in sorted(m.get("구조물") or m["라인"]):
            if cls == "터파기":
                area = excav
            else:
                a = store.get(ln) or {}
                area = cs.work_area(cls, a.get("slab", 0.0), a.get("wall", 0.0))
            c = cs.area_cap(cls, area, persons, per_area, r_item)
            if c is not None and (best is None or c < best[0]):
                best = (c, ln, area)
        if best is None:
            continue
        caps[k] = best[0]
        basis_map[k] = cs.explain(cls, best[2], persons, per_area, r_item, best[0])
        rows.append({"공종": cls, "세부공종": m["세부공종"], "규격": m["규격"],
                     "구조물": "(토공 전체)" if cls == "터파기" else best[1],
                     "1조": r_note if cls == "터파기" else f"{persons}인",
                     "상한(조)": best[0],
                     "근거": cs.explain(cls, best[2], persons, per_area, r_item, best[0])})
    st.session_state["area_caps_basis"] = basis_map
    if rows:
        st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch")
        st.caption("이 항목들은 위 '항목당 최대 투입조수' 대신 면적 기준 상한을 씁니다. "
                   "한 항목이 여러 구조물에 있으면 가장 작은 상한을 씁니다.")
    elif structs or site:
        st.caption("면적을 입력하면 터파기·철근·거푸집 항목의 상한이 여기에 나옵니다.")
    return caps


def _crew_unit_text(name, spec, unit):
    """이 항목의 '1조'가 무엇인지(조수 추천 지시문용)."""
    method = calc_days_priority(name, spec, 1, 1, unit, use_item_crew=False)[2]
    tr = (st.session_state.get("naeyeok_labor_trace") or {}).get(labor_key_for(name, spec)) or {}
    cls = cs.trade_class(name)
    if str(method).startswith("노무비역산") and tr.get("구성원"):
        return f"품셈 구성원 {tr['구성원']}"
    if cls == "터파기":
        return "굴착기 1대"
    if cls:
        return f"품셈 작업조 {cs.pumsem_persons(cls, name, spec)}인"
    return f"{method} 기준 1조"


def crew_ai_ui(model, base, rec, crit, caps_area, cap, target, months, combine_sum):
    """Claude 투입조수 추천(수동/API). AI는 조수와 이유만 제안하고 일수·공기는 앱이 다시 계산한다.

    반환: '적용 조수'에 채우기로 한 추천 {항목키: 조수}
    """
    with st.expander("🤖 Claude 조수 추천 (수동 / API) — 1차 버전: 사례 없이 일반 기준", expanded=False):
        st.caption(
            "크리티컬 공종의 1조 기준 일수·1조 구성·동시 투입 상한·목표 순작업일수를 Claude에 넘기면 공종별 조수와 "
            "이유를 제안합니다. 작업일수·공기는 앱이 같은 계산식으로 다시 구하고, 상한을 넘는 값은 상한으로 자릅니다. "
            "지금은 과거 사례 없이 일반 기준으로 판단하므로 참고용입니다(감리 현장 사례가 모이면 개선 예정).")
        meta = model["meta"]
        keys = sorted(crit, key=lambda k: -max(meta[k]["d1"]))[:cadv.MAX_ITEMS]
        if not keys:
            st.info("목표를 넘는 크리티컬 공종이 없어 추천할 대상이 없습니다.")
            return st.session_state.get("crew_ai_apply") or {}
        caps_all = {k: int(caps_area.get(k, cap)) for k in base}
        basis = st.session_state.get("area_caps_basis") or {}
        items = [{"key": k, "대공종": meta[k]["대공종"], "세부공종": meta[k]["세부공종"], "규격": meta[k]["규격"],
                  "구간 수": len(meta[k]["라인"]),
                  "1조 구성": _crew_unit_text(meta[k]["세부공종"], meta[k]["규격"], meta[k]["단위"]),
                  "1조 기준 일수": max(meta[k]["d1"]), "현재 조수": base[k], "역산 필요 조수": rec[k],
                  "상한(cap)": caps_all[k],
                  "상한 근거": basis.get(k, f"항목당 최대 {cap}조(임시값)")} for k in keys]
        tot_now = eval_crews(model, base, combine_sum)[1]
        tot_rec = eval_crews(model, rec, combine_sum)[1]
        ctx = cadv.build_context(items, {"target": target, "months": months, "combine_sum": combine_sum,
                                       "now": tot_now, "rec": tot_rec,
                                       "capacity": int(st.session_state.get("plant_capacity") or 0)})
        how = st.radio("추천 받는 방법", ["수동 — claude.ai 채팅에 붙여넣기 (추가 비용 없음)",
                                       "API — 내 Anthropic API 키로 자동 (쓴 만큼 결제)"], key="crew_ai_mode")
        if how.startswith("수동"):
            st.markdown("**① 아래 지시문을 복사해 claude.ai 새 채팅에 붙여 넣기** → **② Claude의 답(JSON)을 아래 칸에 붙여 넣기**")
            st.code(cadv.manual_prompt(ctx), language="text")
            pasted = st.text_area("② Claude의 답 붙여넣기", height=160, key="crew_ai_paste",
                                  placeholder='{"recommendations": [ ... ]}')
            if st.button("📋 붙여 넣은 답 반영", disabled=not pasted.strip(), key="crew_ai_parse"):
                try:
                    st.session_state["crew_ai_result"] = cadv.parse_manual(pasted)
                except ValueError as e:
                    st.error(f"{e} — Claude에게 '지시문의 JSON 형식으로만 다시 답해 줘'라고 요청해 보세요.")
        else:
            _k1, _k2 = st.columns([2, 1])
            api_key = _k1.text_input("Anthropic API 키", type="password", key="anthropic_api_key_crew",
                                     help="console.anthropic.com에서 발급한 키(claude.ai 구독과 별도 결제). "
                                          "이 요청에만 쓰고 저장하지 않습니다.")
            mdl = _k2.selectbox("모델", list(cc.MODELS), format_func=lambda m: cc.MODELS[m], key="crew_ai_model")
            _pi, _po = cc.PRICE[mdl]
            st.caption(f"예상 비용: 약 ${(len(ctx) / 2 + 3000) * _pi / 1e6 + 8000 * _po / 1e6:.2f}")
            if st.button("🤖 조수 추천 받기", disabled=not api_key, key="crew_ai_run"):
                try:
                    with st.spinner("Claude가 조수를 검토하는 중…"):
                        st.session_state["crew_ai_result"] = cadv.recommend_api(api_key, ctx, model=mdl)
                except Exception as e:      # noqa: BLE001 — API·형식 오류를 화면 문구로
                    st.error(cc.error_message(e))
        res = st.session_state.get("crew_ai_result")
        if res:
            crew_ai, notes, unknown = cadv.apply_recommendations(res["recommendations"], base, caps_all)
            tot_ai = eval_crews(model, crew_ai, combine_sum)[1]
            _r = st.columns(3)
            _r[0].metric("AI 추천안 주공정", f"{tot_ai}일", delta=f"목표 대비 {tot_ai - target:+d}일",
                         delta_color="inverse")
            _r[1].metric("역산안(최소 조수)", f"{tot_rec}일", delta=f"목표 대비 {tot_rec - target:+d}일",
                         delta_color="inverse")
            _r[2].metric("조수를 바꾼 공종", f"{sum(1 for k in crew_ai if crew_ai[k] != base[k])}개")
            reasons = {r["key"]: r["reason"] for r in res["recommendations"]}
            st.dataframe(pd.DataFrame([{
                "세부공종": meta[k]["세부공종"], "규격": meta[k]["규격"], "현재": base[k], "역산": rec[k],
                "AI 추천": crew_ai[k], "상한": caps_all[k], "AI 추천 시 일수": -(-max(meta[k]["d1"]) // crew_ai[k]),
                "조정": notes.get(k, ""), "이유": reasons.get(k, "")} for k in keys]),
                hide_index=True, width="stretch")
            if res.get("overall"):
                st.info("🤖 " + res["overall"])
            for rk in res.get("risks") or []:
                st.warning("⚠️ " + rk)
            if unknown:
                st.caption(f"표에 없는 공종 키 {len(unknown)}개는 무시했습니다: {', '.join(unknown[:5])}")
            u = res.get("usage") or {}
            if u:
                st.caption(f"{res.get('model', '')} · 입력 {u.get('input', 0):,} / 출력 {u.get('output', 0):,} 토큰")
            _b1, _b2 = st.columns(2)
            if _b1.button("✅ AI 추천을 '적용 조수'에 채우기", key="crew_ai_apply_btn", type="primary"):
                # 편집표는 이 뒤에 그려지므로 같은 실행에서 바로 반영된다(재실행 불필요)
                st.session_state["crew_ai_apply"] = {k: crew_ai[k] for k in keys}
                st.session_state["crew_edit_nonce"] = st.session_state.get("crew_edit_nonce", 0) + 1
            if _b2.button("🗑️ 추천 지우기", key="crew_ai_clear"):
                st.session_state.pop("crew_ai_result", None)
                st.session_state.pop("crew_ai_apply", None)
                st.session_state["crew_edit_nonce"] = st.session_state.get("crew_edit_nonce", 0) + 1
    return st.session_state.get("crew_ai_apply") or {}


@st.fragment
def render_crew_recommendation(wr):
    """공기산정 탭: 목표 공기 기준 크리티컬 공종의 필요 투입조수 역산 + 사용자 조정.

    조수의 적정값은 현장 경험이 정한다. 여기서는 '목표를 맞추려면 몇 조가 필요한가'를
    계산해 보여 줄 뿐이며, 그 값이 현실적인지는 사용자가 판단한다.
    """
    work = st.session_state.get("work_result")
    if not work:
        return
    st.markdown("---")
    st.markdown("### 👷 목표 공기 기준 투입조수 역산")
    st.caption(
        "투입조수는 현장 경험으로 정하는 값입니다. 여기서는 목표 공기를 맞추려면 공기를 좌우하는 "
        "크리티컬 공종(🔴)에 **몇 조가 필요한지 역산**해 보여 줍니다. 그 조수가 현실적인지는 직접 "
        "판단하고, '적용 조수' 칸에 경험값을 넣으세요. 필요 조수가 비현실적으로 크면 목표 공기가 "
        "무리라는 근거로 쓰면 됩니다. 준비·시운전·정리 기간과 비작업일수는 '비작업일수 계산기' 설정을 씁니다."
    )
    _c1, _c2 = st.columns(2)
    with _c1:
        months = st.number_input(
            "발주처 목표 공기 (개월, 착공~준공)", min_value=0.0, max_value=240.0, value=0.0, step=0.5,
            key="target_months_input",
        )
    with _c2:
        cap = st.number_input(
            "항목당 최대 투입조수", min_value=1, max_value=50, value=3, step=1, key="crew_cap_input",
            help="한 세부 공종에 동시에 붙일 수 있는 최대 조수(라인마다 적용). "
                 "기본 3조는 실무 근거가 없는 임시값입니다 — 회사·현장 기준으로 바꾸세요.",
        )
    sel = set(st.session_state.get("selected_major") or [])
    combine_sum = st.session_state.get("combine_mode", "최장(병행)").startswith("합산")
    model = build_crew_model(work["rows"], sel)
    base = model["base"]
    if not base:
        st.info("주공정 대공종에 작업일수가 계산된 항목이 없습니다.")
        return
    # 면적 상한·도면 PDF 읽기는 목표 공기와 상관없이 먼저 쓸 수 있게 목표 입력 전에 둔다
    # (예전에는 목표 공기를 넣어야 체크박스가 보여 도면 첨부 위치를 찾기 어려웠다)
    area_caps = area_caps_ui(model)
    if months <= 0:
        st.info("목표 공기(개월)를 입력하면 세부 공종별로 필요한 투입조수를 역산합니다.")
        return
    target, span, nw = target_work_days_from_months(wr, months)
    if target <= 0:
        st.error("목표 공기가 준비·시운전·정리 기간보다 짧습니다. 목표 공기나 비작업일수 탭의 기간 설정을 확인하세요.")
        return
    rec = recommend_crews(model, combine_sum, target, int(cap), caps=area_caps)
    crit = critical_keys(model, combine_sum, target, rec)
    ai_apply = crew_ai_ui(model, base, rec, crit, area_caps, int(cap), target, months, combine_sum)

    # 결과 지표는 편집표 위에 보이도록 자리를 먼저 잡고, 편집값을 읽은 뒤 채운다
    result_box = st.container()

    show_all = st.toggle(
        "크리티컬이 아닌 항목도 표시", value=False, key="crew_show_all",
        help="끄면 공기를 좌우하는 항목(🔴)만, 켜면 주공정 대공종의 모든 항목을 보여 줍니다.",
    )
    rows_df = []
    for k, m in model["meta"].items():
        if not (show_all or k in crit):
            continue
        d1 = max(m["d1"])
        rows_df.append({
            "_key": k,
            "크리티컬": "🔴" if k in crit else "",
            "대공종": m["대공종"], "세부공종": m["세부공종"], "규격": m["규격"], "단위": m["단위"],
            "라인 수": len(m["라인"]),
            "현재 조수": base[k], "현재 일수": -(-d1 // base[k]),
            "상한": area_caps.get(k, int(cap)),
            "필요 조수": rec[k], "필요 조수 시 일수": -(-d1 // rec[k]),
            "적용 조수": ai_apply.get(k, rec[k]),
        })
    rows_df.sort(key=lambda x: (x["크리티컬"] == "", -x["현재 일수"]))

    # 적용 조수 = 편집표 값(표에 없는 항목은 현재 조수 그대로)
    crew_user = dict(base)
    st.session_state.setdefault("crew_edit_nonce", 0)
    if rows_df:
        # 목표·상한·모드가 바뀌면 추천값이 달라지므로 편집 내용을 새로 시작한다(키에 포함)
        _ekey = (f"crew_editor_{target}_{int(cap)}_{int(combine_sum)}_{int(show_all)}_"
                 f"{zlib.crc32(repr(sorted(area_caps.items())).encode())}_"
                 f"{st.session_state['crew_edit_nonce']}")
        _df = pd.DataFrame(rows_df)
        edited = st.data_editor(
            _df, hide_index=True, width="stretch", key=_ekey,
            disabled=[c for c in _df.columns if c != "적용 조수"],
            column_config={
                "_key": None,
                "적용 조수": st.column_config.NumberColumn(
                    "적용 조수 ✏️", min_value=1, max_value=200, step=1,
                    help="목표를 맞추는 필요 조수(역산값)가 채워져 있습니다. 경험값으로 고치면 위 결과가 바로 다시 계산됩니다.",
                ),
            },
        )
        for _, row in edited.iterrows():
            v = row["적용 조수"]
            crew_user[row["_key"]] = max(1, int(v)) if pd.notna(v) else rec[row["_key"]]
        st.caption("라인이 여러 개인 항목은 라인마다 적용 조수만큼 동시에 투입하는 것으로 계산합니다 "
                   "(현장 동시 투입 조 = 적용 조수 × 라인 수).")

    per_now, tot_now = eval_crews(model, base, combine_sum)
    per_rec, tot_rec = eval_crews(model, rec, combine_sum)
    per_usr, tot_usr = eval_crews(model, crew_user, combine_sum)

    with result_box:
        _m = st.columns(4)
        _m[0].metric("목표 순작업일수", f"{target}일", delta=f"본공사 {span}일 − 비작업 {nw:.1f}일",
                     delta_color="off")
        _m[1].metric("현재 주공정", f"{tot_now}일", delta=f"목표 대비 {tot_now - target:+d}일",
                     delta_color="inverse")
        _m[2].metric("역산안 (필요 조수)", f"{tot_rec}일", delta=f"목표 대비 {tot_rec - target:+d}일",
                     delta_color="inverse")
        _m[3].metric("조정안 (적용 조수)", f"{tot_usr}일", delta=f"목표 대비 {tot_usr - target:+d}일",
                     delta_color="inverse")
        if tot_usr <= target:
            st.success(f"✅ 조정안으로 목표 공기 안에 주공정이 끝납니다 (여유 {target - tot_usr}일).")
        else:
            st.warning(f"⚠️ 조정안은 목표보다 {tot_usr - target}일 깁니다. "
                       "🔴 표시 공종의 적용 조수를 늘려 보세요.")
        # 필요 조수가 상한에 닿는다 = 목표가 빠듯하다(또는 무리다)는 신호
        _at_cap = [k for k in rec if rec[k] >= area_caps.get(k, int(cap)) and rec[k] != base.get(k)]
        if tot_rec > target:
            st.error(f"🔴 상한(항목당 {int(cap)}조" + (", 면적 기준 상한" if area_caps else "")
                     + f")까지 넣어도 목표보다 {tot_rec - target}일 깁니다 — "
                     "목표 공기가 무리일 수 있습니다. 상한이 현장 기준보다 낮은지, 목표 공기·주공정 "
                     "선택이 맞는지 검토하세요.")
        elif _at_cap:
            st.warning(f"⚠️ {len(_at_cap)}개 공종이 상한까지 필요합니다 — 목표가 빠듯합니다. "
                       "현장에서 그만큼 동시에 투입할 수 있는지 확인하세요.")
        if not rows_df:
            st.caption("목표를 넘는 크리티컬 공종이 없습니다. 조수를 조정하려면 '크리티컬이 아닌 항목도 표시'를 켜세요.")

    cat_rows = []
    for i, cat in enumerate(model["cats"]):
        _crit_cat = (not combine_sum) and per_now[i] > target
        row = {"대공종": ("🔴 " if _crit_cat else "") + cat["name"], "라인 수": len(cat["lines"]),
               "현재 일수": per_now[i], "역산 후": per_rec[i], "조정 후": per_usr[i]}
        if not combine_sum:
            row["판정(조정 후)"] = "✅" if per_usr[i] <= target else f"🔴 {per_usr[i] - target}일 초과"
        cat_rows.append(row)
    st.markdown("**대공종별 작업일수**" + (" — 합산(순차) 모드: 대공종 일수의 합을 목표와 비교합니다"
                                          if combine_sum else ""))
    st.dataframe(pd.DataFrame(cat_rows), hide_index=True, width="stretch")

    changes = {k: v for k, v in crew_user.items() if v != base.get(k)}
    _b1, _b2 = st.columns([1, 2])
    with _b1:
        if st.button("↩️ 역산값으로 되돌리기", width="stretch", key="crew_reset_edit"):
            st.session_state["crew_edit_nonce"] += 1
            st.rerun(scope="fragment")
    with _b2:
        if st.button(f"✅ 적용 조수 반영 ({len(changes)}개 항목)", type="primary", width="stretch",
                     key="apply_crew_recommendation", disabled=not changes):
            st.session_state.setdefault("crew_by_item", {})
            st.session_state["crew_by_item"].update(changes)
            st.session_state["crew_edit_nonce"] += 1
            st.rerun()
    st.caption("반영 후 '비작업일수 계산기'에서 계산을 다시 누르면 총 공사기간이 갱신됩니다. "
               "상세표의 '투입조수' 열에서도 항목별로 다시 조정할 수 있습니다.")

# ══════════════════════════════════════════════════════════════
# 비작업일수
# ══════════════════════════════════════════════════════════════
HOLIDAYS_DB = {
    2025:{1:8,2:4,3:7,4:4,5:6,6:6,7:4,8:6,9:4,10:9,11:5,12:5},
    2026:{1:5,2:7,3:6,4:4,5:7,6:5,7:4,8:7,9:7,10:7,11:5,12:5},
}
RAIN = {1:0,2:1,3:2,4:3,5:4,6:6,7:8,8:7,9:5,10:3,11:2,12:1}

def get_kr_holidays(year):
    m = HOLIDAYS_DB.get(year, {})
    holidays = set()
    for month, count in m.items():
        for day in range(1, count + 1):
            try:
                holidays.add(datetime(year, month, day).date())
            except:
                pass
    return holidays

def calc_completion_date(start, work_days):
    current, worked = start, 0
    kr_holidays = get_kr_holidays(start.year) | get_kr_holidays(start.year + 1)
    while worked < work_days:
        if current.weekday() == 6 or current in kr_holidays or current.day % 30 < RAIN[current.month]:
            current += timedelta(days=1)
            continue
        worked += 1
        current += timedelta(days=1)
    return current - timedelta(days=1)

# ══════════════════════════════════════════════════════════════
# 엑셀 파서
# ══════════════════════════════════════════════════════════════
def parse_by_keyword(file):
    # keep_links=False: xls에서 변환한 파일에 남은 깨진 외부 링크 때문에 열기 자체가 실패하는 것을 막는다
    wb = openpyxl.load_workbook(file, data_only=True, keep_links=False)
    skip_sheets = ["목차","안내","INITIAL","초기","index"]
    priority = ["설계내역서","내역서","공사비내역서"]
    target_sheet = None
    
    for p in priority:
        if p in wb.sheetnames:
            target_sheet = p
            break
    if not target_sheet:
        for sname in wb.sheetnames:
            if any(sk in sname for sk in skip_sheets):
                continue
            if "내역" in sname:
                target_sheet = sname
                break
    if not target_sheet:
        for sname in wb.sheetnames:
            if not any(sk in sname for sk in skip_sheets):
                target_sheet = sname
                break
    if not target_sheet:
        target_sheet = wb.sheetnames[0]

    ws = wb[target_sheet]
    col_info = {"시트명": target_sheet}
    header_row = None
    
    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=30, values_only=True), 1):
        row_str = " ".join([str(c) for c in row if c])
        if any(k in row_str for k in ["공종","품명","세부품명","명칭","내역"]):
            header_row = row_idx
            break
    
    if not header_row:
        header_row = 1
    
    col_info["헤더행"] = header_row
    
    # ══════════════════════════════════════════════════════════════
    # 지구 경계 찾기 (로마숫자)
    # ══════════════════════════════════════════════════════════════
    districts = {}
    roman_nums = ['Ⅰ', 'Ⅱ', 'Ⅲ', 'Ⅳ', 'Ⅴ', 'Ⅵ', 'Ⅶ', 'Ⅷ', 'Ⅸ', 'Ⅹ']
    
    all_rows_raw = list(ws.iter_rows(min_row=1, values_only=False))
    
    for row_idx, row in enumerate(all_rows_raw):
        a_val = str(row[0].value or "").strip()
        b_val = str(row[1].value or "").strip() if len(row) > 1 else ""
        
        if a_val in roman_nums:
            districts[a_val] = {
                'name': b_val,
                'start_row': row_idx,
                'end_row': None
            }
    
    # 지구별 end_row 설정
    district_keys = sorted(districts.keys(), key=lambda x: roman_nums.index(x))
    for i, key in enumerate(district_keys):
        if i + 1 < len(district_keys):
            next_key = district_keys[i + 1]
            districts[key]['end_row'] = districts[next_key]['start_row'] - 1
        else:
            districts[key]['end_row'] = len(all_rows_raw) - 1
    
    col_info["districts"] = districts
    
    # ══════════════════════════════════════════════════════════════
    # 지구별 데이터 파싱
    # ══════════════════════════════════════════════════════════════
    results = []
    
    for district, info in districts.items():
        district_rows = all_rows_raw[info['start_row']:info['end_row']+1]
        
        for local_idx, row in enumerate(district_rows):
            row_idx = info['start_row'] + local_idx
            
            # values_only=False이므로 .value 접근
            gong_jong_val = row[0].value
            name_val = row[1].value if len(row) > 1 else None
            spec_val = row[2].value if len(row) > 2 else None
            qty_val = row[3].value if len(row) > 3 else None
            unit_val = row[4].value if len(row) > 4 else None
            
            gong_jong = str(gong_jong_val).strip() if gong_jong_val else ""
            name = str(name_val).strip() if name_val else ""
            spec = str(spec_val).strip() if spec_val else ""
            unit = str(unit_val).strip() if unit_val else ""
            
            if not name or any(skip in name for skip in SKIP_NAMES):
                continue
            
            try:
                qty = float(qty_val) if qty_val else 0
            except:
                qty = 0
            
            if qty <= 0:
                continue
            
            group = "기타"
            for grp, keywords in KEYWORD_MAP_DETAIL.items():
                if any(kw in name for kw in keywords):
                    group = grp
                    break
            
            if group == "관부설공" and any(ex in name for ex in PIPE_EXCLUDE):
                group = "기타"
            
            detail_spec = spec
            if not detail_spec and name:
                spec_match = re.search(r'\([^)]+\)', name)
                if spec_match:
                    detail_spec = spec_match.group(0)
            
            # 호표 참조 추출 (행 전체 스캔; 통상 비고열에 '산근 N호표' 텍스트가 있음)
            hopyo_num = None
            for cell in row:
                v = cell.value
                if isinstance(v, str):
                    m_ref = re.search(r'산근\s*(\d+)\s*호표', v)
                    if m_ref:
                        hopyo_num = int(m_ref.group(1))
                        break

            results.append({
                "row_idx": row_idx,
                "district": district,
                "district_name": info['name'],
                "gong_jong": gong_jong,
                "group": group,
                "name": name,
                "spec": detail_spec,
                "qty": qty,
                "unit": unit,
                "amount": row[5].value if len(row) > 5 else 0,
                "labor": row[6].value if len(row) > 6 else 0,
                "hopyo": hopyo_num,
            })
    
    # 원본 순서로 정렬 (row_idx 기준)
    results.sort(key=lambda x: x["row_idx"])
    
    # 중복 제거 (전체 데이터 기준)
    merged = {}
    for r in results:
        key = (r["name"], r["spec"])
        if key not in merged:
            merged[key] = dict(r)
        else:
            merged[key]["qty"] = (merged[key].get("qty") or 0) + (r.get("qty") or 0)
            merged[key]["amount"] = (merged[key].get("amount") or 0) + (r.get("amount") or 0)
            merged[key]["labor"] = (merged[key].get("labor") or 0) + (r.get("labor") or 0)
            # 호표는 같은 (name, spec)이면 동일하다고 가정. 만일 첫 행에 비어있고 뒤에 채워졌다면 채워준다.
            if merged[key].get("hopyo") is None and r.get("hopyo") is not None:
                merged[key]["hopyo"] = r["hopyo"]
    
    return list(merged.values()), col_info


def _extract_dangagun(wb):
    """단가산출근거 시트에서 항목별 Q값(시간당·1일 작업량)을 추출한다."""
    dangagun_cache = {}
    if '단가산출근거' not in wb.sheetnames:
        return dangagun_cache
    ws_danga = wb['단가산출근거']
    current_item = None

    for row in ws_danga.iter_rows(min_row=1, values_only=True):
        row_text = " ".join([str(c) for c in row if c])

        # 항목명 추출 (규격 포함)
        if row[1] and "/" in str(row[1]):
            item_text = str(row[1]).strip()
            if "/" in item_text:
                current_item = item_text.split("/")[0].strip()

        # Q 값 추출 (다양한 패턴)
        if current_item and "Q =" in row_text:
            # 패턴 1: Q = 숫자 단위/HR
            match1 = re.search(r'Q\s*=\s*([\d.]+)\s*([^\s]+/HR)', row_text, re.IGNORECASE)
            if match1:
                hourly_val = float(match1.group(1))
                unit = match1.group(2).replace("HR", "Hr").replace("hr", "Hr")
                dangagun_cache[current_item] = {"hourly": hourly_val, "unit": unit}
                continue

            # 패턴 2: Q = 숫자/일 /8 Hr = 숫자 단위/Hr
            match2 = re.search(r'=\s*([\d.]+)\s*([^\s/]+)/Hr', row_text, re.IGNORECASE)
            if match2:
                hourly_val = float(match2.group(1))
                unit = match2.group(2) + "/Hr"
                dangagun_cache[current_item] = {"hourly": hourly_val, "unit": unit}
                continue

        # 1세트 = N일 패턴
        if current_item and "세트" in row_text and "일" in row_text:
            match3 = re.search(r'(\d+)\s*세트\s*=\s*([\d.]+)\s*일', row_text)
            if match3:
                sets = float(match3.group(1))
                days = float(match3.group(2))
                # 1일 = sets/days 세트
                daily_val = sets / days
                dangagun_cache[current_item] = {"daily": daily_val, "unit": "세트/일"}
                continue
    return dangagun_cache


@st.cache_data(show_spinner=False, max_entries=3)
def parse_workbook_cached(file_bytes: bytes):
    """업로드한 엑셀을 한 번만 파싱하고, 결과를 파일 내용 기준으로 캐시한다.

    Streamlit은 위젯을 건드릴 때마다 스크립트 전체를 다시 실행한다. 예전에는
    그때마다 엑셀을 3번(양식 판별·키워드 파싱·계층 파싱) 새로 읽어서 재실행 1회에
    수 초씩 걸렸다. 내용이 같은 파일이면 캐시된 결과를 돌려준다.
    st.cache_data는 호출마다 복사본을 주므로 화면 쪽에서 값을 고쳐도 캐시는 그대로다.

    반환: (all_rows, col_info, parsed)
      parsed["dangagun"]: 단가산출근거 Q값
      parsed["template"]: 인식된 템플릿의 파싱 결과 (인식 실패 시 None)
    """
    all_rows, col_info = parse_by_keyword(BytesIO(file_bytes))
    wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True, keep_links=False)
    parsed = {"dangagun": _extract_dangagun(wb), "template": None,
              "sheets": list(wb.sheetnames)}
    tmpl = detect_template(wb)
    # 못 읽거나 일부만 읽었을 때 원인·고칠 방법(원본 배치, 인식된 양식의 규칙 기준)
    try:
        parsed["diagnosis"] = bdg.diagnose(wb, tmpl)
    except Exception:            # noqa: BLE001 — 진단 실패가 업로드를 막지 않게
        parsed["diagnosis"] = []
    if tmpl is not None:
        # 표준형과 배치만 다른 양식(단산·일위·표준 참조형 등)은 표준형 배치로 바꿔 읽는다(boq_adapters)
        wb = adapt_workbook(wb, tmpl)
        items = parse_items_generic(wb, tmpl)
        code_daily = parse_unit_price_generic(wb, tmpl)
        labor_daily, labor_trace = parse_labor_derived_by_template(wb, tmpl, with_trace=True,
                                                                   code_daily=code_daily)
        # 일위대가 → 산근 A·Q를 따라간 값은 설계자 값이라 역산과 따로 둔다(승계 보정 대상도 아님)
        aq_daily = {k: v for k, v in labor_daily.items() if v[2] in ("산근 A·Q", "일당 시공량")}
        labor_daily = {k: v for k, v in labor_daily.items() if k not in aq_daily}
        parsed["template"] = {
            "name": tmpl["name"],
            "has_alt": bool(tmpl.get("link_regex_alt")),
            "items": items,
            "code_daily": code_daily,
            "labor_daily": labor_daily,
            "aq_daily": aq_daily,
            "labor_trace": labor_trace,
            # 노임표 — 가이드라인 작업조의 단위 노무비를 이 내역서 노임으로 구해 항목 노무비와 대조
            "wages": parse_wages(wb, tmpl),
            # 굴착기 규격(버킷 ㎥) — 면적 기준 상한에서 굴착기 작업반경을 정할 때
            "excavator_buckets": parse_excavator_buckets(wb, tmpl),
            # 운반 항목의 상차분 작업량(산근 '상차' 구간 Q)
            "loading_daily": parse_loading_rates(wb, tmpl),
            # 기계 위주 항목의 역산 과소평가 보정: 같은 계열 Q산식 값 승계
            "series_fallback": apply_series_fallback(items, code_daily, labor_daily),
            # 읽은 항목의 근거 연결 상태(인식 점검)
            "quality": bdg.quality(items, code_daily, labor_daily, aq_daily, is_non_work_category),
        }
    return all_rows, col_info, parsed


def show_diagnosis(diag, title, expanded):
    """양식 진단 — 원인과 엑셀에서 고칠 방법. 변환기를 더하면 업로드만으로 읽힌다는 안내도 함께."""
    _icon = {"ok": "✅", "warn": "⚠️", "error": "❌"}
    with st.expander(title, expanded=expanded):
        for d in diag:
            st.markdown(f"{_icon.get(d['level'], '•')} **{d['title']}**"
                        + (f" — {d['detail']}" if d.get("detail") else ""))
            if d.get("fix") and d["level"] != "ok":
                st.caption(f"　👉 고치는 방법: {d['fix']}")
        st.caption("엑셀을 위처럼 고쳐 다시 올리거나, 파일을 개발 담당에게 보내 주세요 — 이 양식의 변환기를 "
                   "추가하면 고치지 않고 올리기만 해도 읽습니다.")


@st.cache_data(show_spinner=False, max_entries=12)
def parse_discipline_cached(file_bytes: bytes, discipline: str):
    """기계·건축·전기 분야 내역서(공종별내역서형) 파싱. 파일 내용 기준으로 캐시한다."""
    wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True, keep_links=False)
    if not HAS_DISCIPLINE or not dp.detect_gjb(wb):
        return {"ok": False, "sheets": list(wb.sheetnames), "items": [], "base_wage": 0, "units": []}
    out = dp.parse_gjb(wb, discipline)
    out["ok"] = True
    return out

# ══════════════════════════════════════════════════════════════
# UI
# ══════════════════════════════════════════════════════════════
with st.sidebar.expander("💾 작업 저장·불러오기", expanded=bool(st.session_state.get("_restore_msg"))):
    _rm = st.session_state.pop("_restore_msg", None)
    if _rm:
        st.success(_rm)
    st.caption(f"자동 저장 중 · 작업 코드 **{st.session_state.get('_work_id', '')}**. 새로 고치거나 연결이 끊겨도 "
               "주소(?w=…)가 같으면 이어집니다. 앱이 재배포·재시작되면 자동 저장이 지워지니, 오래 둘 작업은 "
               "저장 파일로 받아 두세요(올린 내역서 포함, API 키는 저장하지 않음).")
    if st.button("💾 저장 파일 만들기", key="work_save_make", width="stretch"):
        st.session_state["_save_zip"] = (sstore.build_zip(sstore.collect(st.session_state),
                                                          st.session_state.get("_files_current") or {}),
                                         datetime.now().strftime("%Y%m%d_%H%M"))
    if st.session_state.get("_save_zip"):
        _zb, _zt = st.session_state["_save_zip"]
        st.download_button(f"📥 작업 저장 파일 받기 ({_zt})", data=_zb, file_name=f"공기산정_작업_{_zt}.zip",
                           mime="application/zip", key="work_save_dl", width="stretch")
    _lz = st.file_uploader("📂 저장 파일 불러오기 (.zip)", type=["zip"], key="work_load_zip")
    if _lz is not None and st.button("불러오기", key="work_load_btn", width="stretch"):
        try:
            _ls, _lf, _lm = sstore.read_zip(_lz.getvalue())
            # 이번 실행에서 아직 그리지 않은 위젯들이 불러온 값으로 그려진다
            _n = sstore.apply(st.session_state, _ls)
            st.session_state["_restored_files"] = _lf
            st.success(f"불러왔습니다({_lm.get('saved_at', '')} 저장, 입력값 {_n}개). "
                       "올려 둔 내역서가 있으면 업로드 칸을 비워야 저장 파일의 내역서가 쓰입니다.")
        except ValueError as _e:
            st.error(str(_e))
    if st.button("🆕 새 작업 시작", key="work_new", width="stretch",
                 help="입력값과 올린 파일을 모두 비우고 새 작업 코드로 시작합니다(이전 자동 저장은 7일 뒤 지워짐)."):
        for _k in [k for k in st.session_state if not str(k).startswith("_auth_")]:   # 로그인은 유지
            del st.session_state[_k]
        st.query_params.clear()
        st.rerun()

st.sidebar.header("⚙️ 기본 설정")

# 상위 사업 구분으로 대공종 분리 (처리장+관로 혼합 발주 대응)
st.sidebar.checkbox(
    "구조물+관로사업",
    value=False,
    key="split_by_parent",
    help=(
        "하나의 내역서에 처리장·정수장 같은 구조물 사업과 관로 사업이 함께 들어있을 때 켜세요.\n\n"
        "같은 '토공'이라도 구조물은 넓은 부지를 대규모로 굴착하고 관로는 좁고 긴 선형으로 "
        "굴착해서, 조건과 투입조수가 다릅니다. 켜면 '간선관로 > 토공', '옥내배수관 > 토공'처럼 "
        "사업별로 나눠서 조수와 작업일수를 각각 설정할 수 있습니다.\n\n"
        "단일 사업이면 꺼두세요(화면이 간단해집니다). 변경 후에는 엑셀을 다시 업로드하세요."
    ),
)

# 공사 유형 selectbox 제거:
# 양식·계층 구조는 universal_parser가 자동 판별하고, 실제로 구분이 필요한 부분
# (관로 vs 처리장의 조수 차이)은 대공종별 투입조수 설정에서 이미 개별 지정한다.
# 처리장+관로 혼합 발주도 대공종이 분리되어 나오므로 유형 선택이 불필요하다.

# 📋 워크플로우 가이드
st.sidebar.markdown("""
<div style='background: linear-gradient(135deg, #1e3a8a 0%, #1e40af 100%); 
            padding: 16px; border-radius: 10px; margin-bottom: 20px;'>
    <h3 style='color: white; margin: 0 0 12px 0; font-size: 16px;'>📋 작업 순서</h3>
    <ol style='color: #dbeafe; margin: 0; padding-left: 20px; font-size: 13px; line-height: 1.8;'>
        <li>📂 <strong>엑셀 인식</strong><br><span style='font-size: 11px; color: #93c5fd;'>설계내역서 업로드</span></li>
        <li>📝 <strong>수동입력</strong><br><span style='font-size: 11px; color: #93c5fd;'>매칭 안 된 항목 입력</span></li>
        <li>🌧 <strong>비작업일수</strong><br><span style='font-size: 11px; color: #93c5fd;'>기상·휴일 반영</span></li>
        <li>📋 <strong>공기산정</strong><br><span style='font-size: 11px; color: #93c5fd;'>투입조수·작업일수</span></li>
        <li>🔍 <strong>CP 분석</strong><br><span style='font-size: 11px; color: #93c5fd;'>주요공종 식별</span></li>
        <li>📅 <strong>예정공정표</strong><br><span style='font-size: 11px; color: #93c5fd;'>월 단위 공정표 생성</span></li>
    </ol>
</div>
""", unsafe_allow_html=True)

st.sidebar.info("📅 **공사 시작일**은 TAB '비작업일수 계산기'에서 설정")
st.title("상하수도 공사기간 산정 시스템")
st.markdown("---")

tab2, tab6, tab4, tab1, tab3, tab5, tab7, tab8 = st.tabs([
    "📂 엑셀 내역서 인식",
    "📝 수동입력 관리",
    "🌧 비작업일수 계산기",
    "📋 공기산정",
    "🔍 주요공종 CP 분석",
    "📅 예정공정표",
    "🏢 사업 전체 공기",
    "📑 보고서·부록"
])

# ══════════════════════════════════════════════════════════════
# TAB 2
# ══════════════════════════════════════════════════════════════
with tab2:
    st.subheader("📂 엑셀 내역서 자동 인식")
    st.caption("도급 설계내역서 업로드 → 계층 구조 자동 파싱")

    uploaded = st.file_uploader(
        "설계내역서 엑셀 (.xlsx 형식만 지원)",
        type=["xlsx"],
        help="구버전 .xls 파일은 지원하지 않습니다. 엑셀에서 열어 '다른 이름으로 저장' → 'Excel 통합 문서(.xlsx)'로 저장한 뒤 업로드해주세요.",
    )

    _rf_all = st.session_state.get("_restored_files") or {}
    if uploaded is not None:
        _rf_all.pop("civil", None)             # 새로 올리면 저장된 파일 대신 그 파일
    elif _rf_all.get("civil"):
        uploaded = sstore.MemFile(*_rf_all["civil"][0])
        st.caption(f"💾 저장된 작업의 내역서를 쓰고 있습니다: **{uploaded.name}** (다른 파일을 올리면 바뀝니다)")
    _fc = st.session_state.setdefault("_files_current", {})
    if uploaded is not None:
        _fc["civil"] = [(uploaded.name, uploaded.getvalue())]
    else:
        _fc.pop("civil", None)
    if uploaded:
        # 프로그레스 바
        progress_bar = st.progress(0)
        status_text = st.empty()
        
        try:
            status_text.text("📂 엑셀 파일 로드 중...")
            progress_bar.progress(20)
            
            # 파싱 결과는 파일 내용 기준으로 캐시된다(parse_workbook_cached 참고)
            with st.spinner("파싱 중..."):
                all_rows, col_info, _parsed = parse_workbook_cached(uploaded.getvalue())
            _tmpl_data = _parsed["template"]
            # 템플릿이 인식되면 구양식 전용 게이트(matched)를 우회한다
            _early_is_new = _tmpl_data is not None
            
            progress_bar.progress(40)
            status_text.text("✅ 파싱 완료!")
            
            matched = [r for r in all_rows if r["group"] != "기타"]
            
            progress_bar.progress(60)
            status_text.text("🔍 계층 구조 분석 중...")
            
            if matched or _early_is_new:
                status_text.text("📊 UI 생성 중...")
                progress_bar.progress(80)
                
                st.markdown("---")
                
                # 단가산출근거 Q값 (parse_workbook_cached에서 추출)
                dangagun_cache = _parsed["dangagun"]
                st.session_state["dangagun_cache"] = dangagun_cache
                
                if dangagun_cache:
                    st.info(f"✅ 단가산출근거에서 {len(dangagun_cache)}개 항목 Q값 추출")
                
                # 계층 구조 파싱 (설정 기반 범용 엔진 — universal_parser.py)
                hierarchy = []
                if _tmpl_data is not None:
                    _uni_items = _tmpl_data["items"]
                    hierarchy = naeyeok_to_hierarchy(_uni_items)
                    st.session_state["naeyeok_code_daily"] = _tmpl_data["code_daily"]
                    st.session_state["naeyeok_labor_daily"] = _tmpl_data["labor_daily"]
                    st.session_state["naeyeok_aq_daily"] = _tmpl_data.get("aq_daily", {})
                    st.session_state["excavator_buckets"] = _tmpl_data.get("excavator_buckets") or {}
                    st.session_state["naeyeok_loading_daily"] = _tmpl_data.get("loading_daily") or {}
                    # 노무비 역산 근거(호표·기준수량·직종별 인수·계산식) — 추정값 검토 화면에서 사용
                    st.session_state["naeyeok_labor_trace"] = _tmpl_data.get("labor_trace", {})
                    st.session_state["naeyeok_wages"] = _tmpl_data.get("wages") or {}
                    # 기계 위주 항목의 역산 과소평가 보정: 같은 계열 Q산식 값 승계
                    st.session_state["naeyeok_series_fallback"] = _tmpl_data["series_fallback"]
                    st.session_state["naeyeok_code_by_item"] = {
                        (it["name"], it.get("spec", "")): it["code"]
                        for it in _uni_items if it.get("code")
                    }
                    # 노무비 역산용 키.
                    # 주의: 표준형에서 '산근 N호표'(단가산출근거)와 '대가 N호표'(일위대가표)는
                    # 서로 다른 번호 체계다. 산근 번호를 일위대가표 키로 쓰면 엉뚱한 호표에
                    # 매칭된다(실측: 아스팔트포장이 '석축헐기 및 복구' 값을 가져와 0.16㎡/일).
                    # 따라서 link_regex_alt가 있는 템플릿(표준형)에서는 code_alt만 사용하고,
                    # alt 개념이 없는 템플릿(코드매칭형)에서만 code로 폴백한다.
                    _has_alt = _tmpl_data["has_alt"]
                    # 표준형처럼 '산근 N호표'(단가산출근거)와 '대가 N호표'(일위대가표)가
                    # 서로 다른 번호 체계인 양식에서는, 산근 번호를 일위대가 키로 폴백하면
                    # 엉뚱한 호표에 매칭된다(실측: '아스팔트포장 절단 82m'이 산근56을
                    # 일위대가표56 '그레이팅 뚜껑/개소'로 읽어 1.8개소/일이 됨).
                    st.session_state["labor_key_strict"] = _has_alt
                    if _has_alt:
                        st.session_state["naeyeok_labor_key_by_item"] = {
                            (it["name"], it.get("spec", "")): it["code_alt"]
                            for it in _uni_items if it.get("code_alt") is not None
                        }
                    else:
                        st.session_state["naeyeok_labor_key_by_item"] = {
                            (it["name"], it.get("spec", "")): it["code"]
                            for it in _uni_items if it.get("code") is not None
                        }
                    st.session_state["hopyo_daily"] = {}
                    st.session_state["hopyo_by_item"] = {}
                    # 수집 목록은 매 실행마다 다시 채워지므로 항상 비운다.
                    st.session_state["unmatched_all"] = {}
                    st.session_state["series_review_all"] = {}
                    st.session_state["labor_review_all"] = {}
                    st.session_state["crew_targets"] = {}

                    # 사용자가 입력한 값(제외·조수·작업량)은 '파일이 실제로 바뀐 경우'에만 초기화한다.
                    # Streamlit은 버튼을 누를 때마다 스크립트를 처음부터 다시 실행하는데,
                    # 업로더에 파일이 남아 있어 이 블록도 매번 재실행된다.
                    # 무조건 초기화하면 반영 버튼을 누르는 순간 제외·수정이 지워져
                    # "체크해도 안 빠진다"처럼 보인다(실측 확인).
                    _file_sig = f"{getattr(uploaded, 'name', '')}|{len(_uni_items)}"
                    if st.session_state.get("_loaded_file_sig") != _file_sig:
                        st.session_state["_loaded_file_sig"] = _file_sig
                        st.session_state["pending_crew"] = {}
                        st.session_state["pending_rate"] = {}
                        st.session_state["pending_exclude"] = {}
                        st.session_state["excluded_items"] = set()
                        st.session_state["crew_by_item"] = {}
                        st.session_state["manual_rates"] = {}
                        # 대공종 구성이 달라지므로 구조물 병행 선택도 새로 잡는다
                        st.session_state.pop("parallel_subgroup_cats", None)
                        st.session_state.pop("parallel_subgroup_widget", None)
                    if _uni_items:
                        st.info(f"✅ 템플릿 인식: {_tmpl_data['name']} — {len(_uni_items)}개 항목, {len(hierarchy)}개 대공종")
                        _qa = _tmpl_data.get("quality") or {}
                        if _qa.get("n_work"):
                            _qa_txt = (f"공사 항목 {_qa['n_work']}개 중 근거 참조 연결 {_qa['linked']}개({_qa['linked_pct']}%) · "
                                       f"Q값·인수를 찾은 항목 {_qa['found']}개({_qa['rate_pct']}%)")
                            # 근거를 절반도 못 찾았으면 원인과 고칠 방법을 펼쳐 보여 준다
                            _weak = _qa["rate_pct"] < 50 and (_tmpl_data["code_daily"] or _tmpl_data["labor_daily"])
                            show_diagnosis(_parsed.get("diagnosis") or [],
                                           ("⚠️ " if _weak else "🔎 ") + "인식 점검 — " + _qa_txt, _weak)
                        if not _tmpl_data["code_daily"] and not _tmpl_data["labor_daily"]:
                            st.caption(
                                "ℹ️ 이 파일에는 단가산출근거·일위대가 시트가 없어 Q값·노무비 역산을 쓸 수 없습니다. "
                                "1일 작업량은 표준품셈·가이드라인으로만 매칭되므로 '매칭 안 됨' 항목이 많을 수 있습니다."
                            )
                    else:
                        # 시트 이름은 맞는데 항목을 하나도 못 읽으면 결과가 비어 '멈춘 것처럼' 보였다(경주 상수도 실측)
                        st.error(f"⚠️ '{_tmpl_data['name']}' 양식으로 보이지만 내역서 항목을 하나도 읽지 못했습니다.")
                        show_diagnosis(_parsed.get("diagnosis") or [], "📋 읽지 못한 이유와 고치는 방법", True)
                else:
                    st.warning("⚠️ 인식할 수 없는 엑셀 양식입니다. 지원 양식: 표준형(산근호표), 코드매칭형(내역서산근), "
                               "단산·일위·표준 참조형, 내역서 단독형(설계내역서·도급내역서)")
                    show_diagnosis(_parsed.get("diagnosis") or [], "📋 읽지 못한 이유와 고치는 방법", True)
                
                if hierarchy:
                    # 중간 번호 기준 그룹핑 (1.1.X, 1.2.X, 2.1.X... 구분)
                    major_groups = {}
                    
                    for cat in hierarchy:
                        level = cat['level']
                        name = cat['name']
                        
                        # 중간 번호 추출 (1.1.X → "1.1")
                        parts = level.split('.')
                        if len(parts) >= 2:
                            major_key = f"{parts[0]}.{parts[1]}"
                        else:
                            major_key = parts[0]
                        
                        if major_key not in major_groups:
                            major_groups[major_key] = []
                        major_groups[major_key].append(cat)
                    
                    # 각 그룹 내에서 번호 순서 정렬
                    for major_key in major_groups:
                        major_groups[major_key].sort(key=lambda x: tuple(int(p) for p in x['level'].split('.')))
                    
                    # 프로그레스 완료
                    progress_bar.progress(100)
                    status_text.empty()
                    progress_bar.empty()
                    
                    st.success(f"✅ 파싱 완료! {len(major_groups)}개 공종 그룹, {sum(len(v) for v in major_groups.values())}개 주공종 인식")
                    
                    # 그룹명 정의
                    major_names = {
                        "1.1": "🏗️ 하수관로공사",
                        "1.2": "🔧 관로 부대공사",
                        "2.1": "💧 배수설비공사",
                        "2.2": "⚙️ 기계설비",
                        "3.1": "⚡ 전기공사",
                    }
                    
                    # 탭 생성
                    sorted_keys = sorted(major_groups.keys(), key=lambda x: tuple(int(p) for p in x.split('.')))
                    def _major_tab_label(key):
                        if key.startswith("90."):
                            # 신양식 합성코드: 그룹 내 첫 카테고리 이름으로 표시 (그룹당 대공종 1개)
                            cats = major_groups.get(key, [])
                            return f"📁 {cats[0]['name']}" if cats else f"📁 {key}"
                        return major_names.get(key, f"📁 {key}")
                    tab_labels = [_major_tab_label(key) for key in sorted_keys]
                    
                    major_tabs = st.tabs(tab_labels)
                    
                    # 🔧 session_state 초기화
                    if 'crew_by_main' not in st.session_state:
                        st.session_state['crew_by_main'] = {}
                    
                    # 🔧 모든 카테고리 crew 기본값 미리 설정 (TAB 열기 전에!)
                    all_crew_settings = {}
                    for major_key in sorted_keys:
                        for cat in major_groups[major_key]:
                            cat_name = cat['name']
                            cat_level = cat['level']
                            cat_full = f"{cat_level} {cat_name}"
                            # 기본값 3조
                            all_crew_settings[cat_name] = st.session_state['crew_by_main'].get(cat_full, DEFAULT_CREW)
                    
                    for tab_idx, (major_key, major_tab) in enumerate(zip(sorted_keys, major_tabs)):
                        with major_tab:
                            cats_in_major = major_groups[major_key]
                            
                            st.markdown(f"### 🔧 투입조수 설정")
                            
                            if 'crew_by_main' not in st.session_state:
                                st.session_state['crew_by_main'] = {}
                            
                            cols = st.columns(min(len(cats_in_major), 4))
                            
                            for idx, cat in enumerate(cats_in_major):
                                cat_level = cat['level']
                                cat_name = cat['name']
                                cat_full = f"{cat_level} {cat_name}"
                                
                                default_crew = st.session_state['crew_by_main'].get(cat_full, DEFAULT_CREW)
                                
                                with cols[idx % len(cols)]:
                                    crew_val = st.number_input(
                                        f"{cat_full}(조)",
                                        min_value=1,
                                        max_value=200,
                                        value=default_crew,
                                        key=f"crew_{major_key.replace('.', '_')}_{idx}",
                                        help="가옥별 배수설비처럼 여러 팀이 동시 투입되는 공종은 수십 조가 될 수 있습니다."
                                    )
                                    all_crew_settings[cat_name] = crew_val
                                    st.session_state['crew_by_main'][cat_full] = crew_val
                    
                    crew_settings = all_crew_settings
                    
                    # ── 🎯 주공정 선택 + 운반류 자동 제외 ──
                    _major_seen = []
                    for _cat in hierarchy:
                        if _cat['name'] not in _major_seen:
                            _major_seen.append(_cat['name'])
                    _default_major = [c for c in _major_seen if not is_non_work_category(c)]
                    st.markdown("---")
                    st.markdown("### 🎯 주공정 선택")
                    st.caption("공기를 지배하는 주공정만 선택하세요. 선택된 공종을 어떻게 합칠지는 아래에서 정합니다.")
                    selected_major = st.multiselect(
                        "공기에 반영할 대공종",
                        options=_major_seen,
                        default=_default_major,
                        key="selected_major_widget",
                    )
                    st.session_state["selected_major"] = selected_major
                    
                    _combine_mode = st.radio(
                        "주공정 합산 방식",
                        options=["최장(병행)", "합산(순차)"],
                        index=0,
                        horizontal=True,
                        key="combine_mode_widget",
                        help=(
                            "최장(병행): 선택 공종이 동시에 진행된다고 보고 가장 긴 공종을 공기로 사용합니다. "
                            "당일 굴착·부설·복구처럼 함께 나가는 공사에 적합합니다.\n\n"
                            "합산(순차): 선택 공종이 앞뒤로 이어진다고 보고 작업일수를 모두 더합니다. "
                            "관로공 완료 후 배수설비공을 시행하는 것처럼 선후 관계가 뚜렷할 때 적합합니다."
                        ),
                    )
                    st.session_state["combine_mode"] = _combine_mode
                    exclude_haul = st.checkbox(
                        "운반·사토류 항목 자동 제외 (덤프 이동 중 굴착이 계속되므로 병행 처리, 상차분을 따로 잡을 수 "
                        "있으면 상차분만 공기에 반영)",
                        value=True,
                        key="exclude_haul_widget",
                    )
                    st.session_state["exclude_haul"] = exclude_haul

                    # 구조물·동별 병행 계산 대상.
                    # 처리장 내역서는 '1.3 구조물공사' 아래 '1.3.3 오존접촉조'처럼 구조물 단위가 들어 있다.
                    # 이런 단위는 관로의 라인처럼 동시에 시공하므로, 합치면 큰 동 기준이 아니라
                    # 여러 동의 물량을 더한 값으로 공기가 나온다(실측: 제1정수장 구조물공사).
                    _sub_by_cat = {}
                    for _c in hierarchy:
                        _names = set()
                        for _i2 in _c.get('items', []):
                            if _i2.get('subgroup'):
                                _names.add(_i2['subgroup'])
                        for _s2 in _c.get('sub_categories', []):
                            for _i2 in _s2.get('items', []):
                                if _i2.get('subgroup'):
                                    _names.add(_i2['subgroup'])
                        if len(_names) > 1:
                            _sub_by_cat[_c['name']] = _names
                    if _sub_by_cat:
                        # 기본은 순차 — 대부분의 구조물은 차례로 시공한다(사용자 기준 2026-11-09).
                        # 동시에 짓는 구조물이 있는 대공종만 사용자가 골라 병행으로 바꾼다.
                        _prev_par = st.session_state.get("parallel_subgroup_cats")
                        _par_default = ([] if _prev_par is None
                                        else [c for c in _prev_par if c in _sub_by_cat])
                        _par_cats = st.multiselect(
                            "🏗️ 구조물·동별 병행 계산할 대공종",
                            options=sorted(_sub_by_cat.keys()),
                            default=_par_default,
                            key="parallel_subgroup_widget",
                            help="기본은 순차(구조물을 차례로 시공 — 구조물별 일수를 더함)입니다. "
                                 "고른 대공종만 하위 단계(구조물·동)를 관로의 라인처럼 동시 시공으로 보고, "
                                 "가장 오래 걸리는 구조물이 그 공종의 작업일수가 됩니다. "
                                 "포장공의 '아스팔트 포장/콘크리트 포장'처럼 같은 팀이 차례로 하는 "
                                 "구분은 목록에서 빼세요.",
                        )
                        st.session_state["parallel_subgroup_cats"] = _par_cats
                        if _par_cats:
                            st.caption("🔀 병행 단위: " + " · ".join(
                                f"{c}({len(_sub_by_cat[c])}개)" for c in _par_cats))
                        # 하위 단계가 구조물이 아니라 '작업 종류'로 보이면 알려 준다(순차일 가능성)
                        _seq_like = [c for c in _par_cats
                                     if sum(1 for s in _sub_by_cat[c] if SEQ_SUBGROUP_RE.search(s))
                                     >= max(2, len(_sub_by_cat[c]) / 2)]
                        if _seq_like:
                            st.caption("⚠️ 확인 필요 — 하위 단계가 구조물이 아니라 작업 종류로 보입니다: "
                                       + ", ".join(_seq_like) + " · 차례로 하는 작업이면 위 목록에서 빼세요")
                    else:
                        st.session_state["parallel_subgroup_cats"] = []

                    st.markdown("---")
                    st.markdown("### 📊 공종별 작업일수 계산 결과")

                    # 출처 범례 — 값이 어디서 왔는지에 따라 신뢰도가 다르므로
                    # 사용자가 필요할 때 펼쳐볼 수 있게 접힌 상태로 제공한다.
                    with st.expander("ℹ️ '출처' 표기 설명 — 1일 작업량을 어디서 가져왔는지", expanded=False):
                        st.markdown("""
**적용 우선순위** (위에 있을수록 먼저 적용됩니다)

| 출처 | 의미 | 신뢰도 |
|---|---|---|
| **수동입력** | 사용자가 직접 입력한 값. 다른 모든 값보다 우선합니다. | 사용자 판단 |
| **실무기준(1조=1개소/일)** | 배수설비처럼 일위대가 1개소에 여러 공종이 묶여 있어 역산이 맞지 않는 항목에 적용한 현장 기준값. | 높음 |
| **단가산출근거(호표)**<br>**일위대가_산근(코드)** | 설계자가 단가산출근거·일위대가 산근에 직접 적어둔 시간당 작업량(`Q = … 단위/HR`)을 읽어 ×8시간으로 환산한 값. | **가장 높음** |
| **일위대가→산근(A·Q)** | 설계내역서가 일위대가를 가리키고, 그 일위대가의 구성 작업이 산근의 일당 시공량(A)·시간당 시공량(Q)을 가리키는 경우 따라가서 읽은 값. 구성 작업이 여럿이면(설치 + 해체 등) 순서대로 하는 작업으로 보고 일수를 더하고, A·Q가 없는 나머지는 직종별 인수로 더합니다. | **가장 높음** |
| **가이드라인** | 국토교통부 「적정 공사기간 확보를 위한 가이드라인」 부록4의 1일 작업량(품셈 생산성 기준 1개 작업조). 내역서 Q값 다음으로 적용합니다(사용자 기준). 난이도·높이·규격과 단위가 맞을 때만 쓰고, 다르면(예: 유로폼 '복잡') 아래 순위로 넘깁니다. 설치 및 해체처럼 묶인 항목은 일수를 더합니다. | 높음 |
| **동일계열 Q승계** | 같은 계열(동일 항목명·규격)에 Q산식이 있어 그 값을 물려받은 항목. 아스팔트 기층↔표층처럼 시공 조건이 같을 때 적용됩니다. | 중간 (검토 권장) |
| **노무비역산(직종)** | 일위대가에 인수(단위 '인')나 Q산식이 없어, 노무비를 해당 직종 노임단가로 나눠 되짚은 추정값. 할증·요율은 제외했습니다. | 낮음 (검토 권장) |
| **단가산출근거** | 항목명 기준으로 단가산출근거에서 찾은 Q값. | 중간 |
| **상차분만(운반 병행)** | 상차와 운반이 한 항목인 경우, 산근의 '상차' 구간 작업량만 공기에 넣은 값(운반은 병행). | 높음 |
| **병행(제외)** | 운반·사토처럼 본공정과 함께 진행되어 공기를 따로 만들지 않는 항목. 상차가 섞여 있어도 상차분을 따로 잡을 수 없으면(직상차 등) '병행(상차분 산정 불가)'로 뺍니다. 0일로 처리됩니다. | — |
| **매칭 안 됨** | 어디에서도 값을 찾지 못한 항목. **수동입력 관리** 탭에서 직접 입력해야 공기에 반영됩니다. | 입력 필요 |

💡 **동일계열 Q승계**·**노무비역산**은 추정값이라 실제와 차이가 날 수 있습니다.
'수동입력 관리 → 추정값 검토' 탭에서 작업일수가 큰 항목부터 확인해 보세요.
                        """)
                    
                    result_rows = []
                    
                    for cat in hierarchy:
                        cat_name = cat['name']
                        cat_level = cat['level']
                        cat_crew = crew_settings.get(cat_name, DEFAULT_CREW)
                        
                        all_cat_items = list(cat.get('items', []))
                        for sub in cat.get('sub_categories', []):
                            all_cat_items.extend(sub.get('items', []))
                            # sub_sub_categories도 포함 (3단계 계층)
                            for sub_sub in sub.get('sub_categories', []):
                                all_cat_items.extend(sub_sub.get('items', []))
                        
                        # 라인(A-LINE 등)·지구(Ⅰ/Ⅱ 등)는 지리적으로 분리된 구간이라 동시 시공한다.
                        # 따라서 같은 공종 안에서 라인별로 일수를 나눠 합산한 뒤, 최장 라인을 그
                        # 공종의 작업일수로 삼는다 (라인 내부는 순차 → 합산, 라인 간은 병행 → 최대).
                        # 구조물·동별 병행으로 고른 대공종은 하위 단계(구조물)도 라인처럼 나눈다.
                        _use_sub = cat_name in set(st.session_state.get("parallel_subgroup_cats", []))
                        _line_days = {}
                        for item in all_cat_items:
                            _d = calc_days_priority(item['name'], item.get('spec', ''), item.get('qty', 0), cat_crew, item.get('unit', ''))[0]
                            _ln = item.get('district') or '(공통)'
                            if _use_sub and item.get('subgroup'):
                                _ln = item['subgroup'] if _ln == '(공통)' else f"{_ln} · {item['subgroup']}"
                            # 투입조수 추천·예정공정표가 같은 단위를 쓰도록 항목에 남긴다
                            item['_ukey'] = _ln
                            # 구조물 이름은 순차(기본)여도 남긴다 — 면적 상한·일반도 읽기가 구조물별로 쓴다
                            item['_struct'] = item.get('subgroup') or ""
                            _line_days[_ln] = _line_days.get(_ln, 0) + _d
                        cat_total_days = max(_line_days.values()) if _line_days else 0
                        
                        if all_cat_items:
                            result_rows.append({
                                "level": cat_level,
                                "공종": f"{cat_level} {cat_name}",
                                "물량": f"{len(all_cat_items)}개 항목",
                                "투입조수": f"{cat_crew}조",
                                "작업일수(일)": int(cat_total_days),
                                "라인별일수": {k: int(v) for k, v in _line_days.items()},
                                "세부항목": all_cat_items,
                                "하위카테고리": cat.get('sub_categories', []),
                                "crew": cat_crew,
                                "major_key": '.'.join(cat_level.split('.')[:2])  # "1.1", "2.1" 등
                            })
                    
                    # 정렬
                    def sort_key(row):
                        level = row['level']
                        parts = level.split('.')
                        return tuple(int(p) for p in parts)
                    
                    result_rows_sorted = sorted(result_rows, key=sort_key)
                    
                    # ═══════════════════════════════════════════════════════
                    # 같은 공종명끼리 합산 (토공 + 토공 → 토공)
                    # ═══════════════════════════════════════════════════════
                    merged_rows = {}
                    for row in result_rows_sorted:
                        # 공종명 추출 (번호 제거: "1.1.1 토공" → "토공", "1.2.1 관로 부대공사" → "관로 부대공사")
                        parts = row['공종'].split(maxsplit=1)  # 첫 번째 공백으로만 분리
                        if len(parts) > 1 and parts[0][0].isdigit():
                            cat_name = parts[1]  # 번호 이후 전체를 공종명으로
                        else:
                            cat_name = row['공종']
                        
                        # 키를 major_key + 공종명으로 설정 (같은 이름이라도 다른 그룹은 구분)
                        merge_key = f"{row['major_key']}_{cat_name}"
                        
                        if merge_key not in merged_rows:
                            merged_rows[merge_key] = {
                                "level": row['level'],
                                "공종": cat_name,
                                "공종명_pure": cat_name,
                                "물량": 0,
                                "투입조수": row['투입조수'],
                                "작업일수(일)": 0,
                                "세부항목": [],
                                "하위카테고리": [],
                                "crew": row['crew'],
                                "major_key": row['major_key'],
                                "원본_공종들": [],
                                "_라인별누적": {}
                            }
                        
                        # 합산 (단, 작업일수는 라인별로 누적한 뒤 최장 라인을 취한다 — 라인 간 병행)
                        for _ln, _d in (row.get("라인별일수") or {}).items():
                            merged_rows[merge_key]["_라인별누적"][_ln] = \
                                merged_rows[merge_key]["_라인별누적"].get(_ln, 0) + _d
                        if not row.get("라인별일수"):
                            # 라인 정보가 없는 구조면 기존 방식대로 합산
                            merged_rows[merge_key]["_라인별누적"]["(공통)"] = \
                                merged_rows[merge_key]["_라인별누적"].get("(공통)", 0) + row["작업일수(일)"]
                        merged_rows[merge_key]["작업일수(일)"] = max(merged_rows[merge_key]["_라인별누적"].values())
                        merged_rows[merge_key]["세부항목"].extend(row["세부항목"])
                        merged_rows[merge_key]["하위카테고리"].extend(row["하위카테고리"])
                        merged_rows[merge_key]["원본_공종들"].append(row['공종'])
                    
                    # 물량 정보 업데이트
                    for merge_key, row in merged_rows.items():
                        total_items = len(row["세부항목"])
                        row["물량"] = f"{total_items}개 항목"
                        
                        # 공종명 정리: "1.1_관로 부대공사" → "관로 부대공사"
                        pure_name = row["공종"]  # 이미 번호 제거된 순수 공종명
                        
                        if len(row["원본_공종들"]) > 1:
                            row["공종"] = f"{pure_name} (통합)"
                        else:
                            row["공종"] = pure_name
                        
                        # major_key가 없으면 첫 번째 원본 공종에서 추출
                        if not row.get("major_key") and row.get("원본_공종들"):
                            first_gong_jong = row["원본_공종들"][0]
                            # "1.2.1 관로 부대공사" → "1.2"
                            parts = first_gong_jong.split(maxsplit=1)
                            if parts and parts[0][0].isdigit():
                                level_parts = parts[0].split('.')
                                if len(level_parts) >= 2:
                                    row["major_key"] = f"{level_parts[0]}.{level_parts[1]}"
                    
                    result_rows_merged = list(merged_rows.values())
                    # 주공정으로 선택된 대공종만 공기에 반영. 합산 방식은 사용자 선택(최장/합산)을 따른다.
                    _sel_major = set(st.session_state.get("selected_major", []))
                    _major_rows = [r for r in result_rows_merged if r.get("공종명_pure") in _sel_major] or result_rows_merged
                    if st.session_state.get("combine_mode", "최장(병행)").startswith("합산"):
                        max_days = sum(r["작업일수(일)"] for r in _major_rows)
                    else:
                        max_days = max((r["작업일수(일)"] for r in _major_rows), default=0)
                    
                    # 그룹별로 표시
                    grouped_results = {}
                    for row in result_rows_merged:
                        major_key = row['major_key']
                        if major_key not in grouped_results:
                            grouped_results[major_key] = []
                        grouped_results[major_key].append(row)
                    
                    # 🔧 session_state에 저장 (TAB 2에서 사용)
                    st.session_state['grouped_results'] = grouped_results
                    st.session_state['group_names'] = {
                        "1.1": "🏗️ 하수관로공사",
                        "1.2": "🔧 관로 부대공사",
                        "2.1": "💧 배수설비공사",
                        "2.2": "⚙️ 기계설비",
                    }
                    st.session_state['max_days'] = max_days
                    
                    # 그룹명
                    group_names = {
                        "1.1": "🏗️ 하수관로공사",
                        "1.2": "🔧 관로 부대공사",
                        "2.1": "💧 배수설비공사",
                        "2.2": "⚙️ 기계설비",
                    }
                    
                    # 그룹별 expander
                    for major_key in sorted(grouped_results.keys(), key=lambda x: tuple(int(p) for p in x.split('.'))):
                        rows_in_group = grouped_results[major_key]
                        if major_key.startswith("90."):
                            # 신양식 합성코드(90.x)는 코드 대신 해당 그룹의 대공종명으로 표시
                            _first_name = rows_in_group[0].get("공종명_pure") or rows_in_group[0].get("공종", major_key)
                            group_name = f"📁 {_first_name}"
                        else:
                            group_name = group_names.get(major_key, f"📁 {major_key}")
                        
                        # 접힌 상태에서도 공기를 알 수 있도록 헤더에 작업일수/배지 표시
                        _grp_days = max((r["작업일수(일)"] for r in rows_in_group), default=0)
                        _sel_grp = set(st.session_state.get("selected_major", []))
                        _grp_selected = (not _sel_grp) or any(r.get("공종명_pure") in _sel_grp for r in rows_in_group)
                        _grp_badge = "🎯" if _grp_selected else "⚪"
                        _grp_peak = max((r["작업일수(일)"] for r in _major_rows), default=0)
                        _grp_mark = " 🔴" if (_grp_days == _grp_peak and _grp_peak > 0 and _grp_selected) else ""
                        _grp_suffix = "" if _grp_selected else " · 병행"
                        
                        # outer expander를 닫힌 상태로 시작 (성능 향상)
                        with st.expander(
                            f"{_grp_badge} **{group_name.replace('📁 ', '')}** — {_grp_days}일{_grp_mark}"
                            f" ({len(rows_in_group)}개 공종{_grp_suffix})",
                            expanded=False
                        ):
                            for idx, row in enumerate(sorted(rows_in_group, key=lambda r: -r["작업일수(일)"])):
                                _peak = max((r["작업일수(일)"] for r in _major_rows), default=0)
                                is_max = (row["작업일수(일)"] == _peak and _peak > 0)
                                _sel_major_disp = set(st.session_state.get("selected_major", []))
                                _is_selected_major = (not _sel_major_disp) or (row.get("공종명_pure") in _sel_major_disp)
                                _major_badge = "🎯" if _is_selected_major else "⚪"
                                
                                with st.expander(
                                    f"{'🔴' if is_max else '▶'} {_major_badge} **{row['공종']}** - {row['작업일수(일)']}일"
                                    + ("" if _is_selected_major else " _(병행·공기 미반영)_"),
                                    expanded=False
                                ):
                                    # 라인(구간)별 내역 — 라인 간 병행이므로 최장 라인이 이 공종의 작업일수
                                    _lb = row.get("_라인별누적") or {}
                                    if len(_lb) > 1:
                                        _lb_txt = " · ".join(
                                            f"**{k} {v}일**" if v == max(_lb.values()) else f"{k} {v}일"
                                            for k, v in sorted(_lb.items(), key=lambda x: -x[1])
                                        )
                                        st.caption(f"🔀 구간별 병행: {_lb_txt} → 최장 구간 기준 {row['작업일수(일)']}일")
                                    
                                    # 최장 공종 대비 이 공종이 과도하게 길면 필요 조수 역산 안내
                                    try:
                                        _cur_days = int(row['작업일수(일)'])
                                        _cur_crew = int(row.get('crew', DEFAULT_CREW) or DEFAULT_CREW)
                                        if _peak > 0 and _cur_days > _peak and _cur_crew >= 1:
                                            _need = -(-(_cur_days * _cur_crew) // _peak)
                                            st.caption(
                                                f"⚠️ 이 공종이 최장 공종({_peak}일)보다 깁니다 — "
                                                f"현재 {_cur_crew}조 → **{_need}조** 투입 시 {_peak}일 내 완료 가능"
                                            )
                                    except Exception:
                                        pass
                                    
                                    # 하위 카테고리별 표시
                                    if row['하위카테고리']:
                                        # 같은 name의 sub_category를 하나로 합치기
                                        merged_by_name = {}
                                        for sub in row['하위카테고리']:
                                            sub_name = sub['name']
                                            if sub_name not in merged_by_name:
                                                merged_by_name[sub_name] = {
                                                    'level': sub.get('level', ''),  # 첫 번째 level 사용
                                                    'name': sub_name,
                                                    'items': [],
                                                    'sub_categories': []  # 3단계 계층
                                                }
                                            # 항목 합치기 (name+spec 기준으로 중복 제거하면서)
                                            for item in sub.get('items', []):
                                                existing = next((i for i in merged_by_name[sub_name]['items']
                                                               if i['name'] == item['name'] and i.get('spec') == item.get('spec')
                                                               and i.get('_ukey') == item.get('_ukey')), None)
                                                if existing:
                                                    existing['qty'] = existing.get('qty', 0) + item.get('qty', 0)
                                                else:
                                                    # 복사본을 합친다. 원본을 넣으면 아래 수량 합산이 원본 항목을
                                                    # 바꿔 work_result의 수량이 라인 합계로 부풀었다(투입조수 추천에서 발견).
                                                    merged_by_name[sub_name]['items'].append(dict(item))
                                            # sub_categories도 합치기 (name 기준으로 중복 제거)
                                            for sub_sub in sub.get('sub_categories', []):
                                                sub_sub_name = sub_sub['name']
                                                sub_sub_level = sub_sub.get('level', '')
                                                
                                                # 같은 name+level의 sub_sub 찾기
                                                existing_sub_sub = next((s for s in merged_by_name[sub_name]['sub_categories']
                                                                       if s['name'] == sub_sub_name and s.get('level') == sub_sub_level), None)
                                                
                                                if existing_sub_sub:
                                                    # 기존 sub_sub에 항목 합치기
                                                    for item in sub_sub.get('items', []):
                                                        existing_item = next((i for i in existing_sub_sub['items']
                                                                           if i['name'] == item['name'] and i.get('spec') == item.get('spec')
                                                               and i.get('_ukey') == item.get('_ukey')), None)
                                                        if existing_item:
                                                            existing_item['qty'] = existing_item.get('qty', 0) + item.get('qty', 0)
                                                        else:
                                                            existing_sub_sub['items'].append(dict(item))
                                                else:
                                                    # 새로운 sub_sub 추가
                                                    merged_by_name[sub_name]['sub_categories'].append(
                                                        {**sub_sub, 'items': [dict(i) for i in sub_sub.get('items', [])]})
                                        
                                        # 합쳐진 sub_category 표시
                                        for sub_name, sub_data in merged_by_name.items():
                                            sub_level = sub_data.get('level', '')
                                            sub_items = sub_data.get('items', [])
                                            
                                            # 항목이 없으면 건너뛰기
                                            if not sub_items and not sub_data.get('sub_categories'):
                                                continue
                                            
                                            # sub_days 계산 (sub_items + sub_sub_categories)
                                            sub_days = 0
                                            for item in sub_items:
                                                d, _, _ = calc_days_priority(item['name'], item.get('spec', ''), item.get('qty', 0), row['crew'], item.get('unit', ''))
                                                sub_days += d
                                            
                                            # sub_sub_categories가 있으면 그것도 포함
                                            for sub_sub in sub_data.get('sub_categories', []):
                                                for item in sub_sub.get('items', []):
                                                    d, _, _ = calc_days_priority(item['name'], item.get('spec', ''), item.get('qty', 0), row['crew'], item.get('unit', ''))
                                                    sub_days += d
                                            
                                            # 추진공인 경우 총 연장 계산 (M 단위 항목만)
                                            total_length = 0
                                            if "추진공" in sub_name or "추진 가시설공" in sub_name:
                                                for item in sub_items:
                                                    if item.get('unit') in ['M', 'm', 'M', 'ｍ']:
                                                        total_length += item.get('qty', 0)
                                            
                                            # 헤더 표시
                                            _lb_h = row.get("_라인별누적") or {}
                                            if len(_lb_h) > 1:
                                                _crit_h = max(_lb_h, key=_lb_h.get)
                                                st.markdown(f"#### {sub_level} {sub_name} — 🔴 주공정 구간 "
                                                            f"**{_crit_h} {_lb_h[_crit_h]}일**")
                                                st.caption(f"구간별 일수를 모두 더하면 {sub_days}일이지만 구간끼리는 병행이라 "
                                                           "최장 구간이 공기를 정합니다. 🔴 표시 항목이 그 구간이며 맨 위에 놓았습니다.")
                                            elif total_length > 0:
                                                st.markdown(f"#### {sub_level} {sub_name} (총 연장: {total_length:,.1f} M, 작업일수: {sub_days}일)")
                                            else:
                                                st.markdown(f"#### {sub_level} {sub_name} ({sub_days}일)")
                                            
                                            # 🔥 sub_items 먼저 표시 (추진공의 경우 여기에 합산됨!)
                                            if sub_items:
                                                detail_items = []
                                                for item in sub_items:
                                                    d, label, method = calc_days_priority(
                                                        item['name'],
                                                        item.get('spec', ''),
                                                        item.get('qty', 0),
                                                        row['crew'],
                                                        item.get('unit', '')
                                                    )
                                                    detail_items.append({
                                                        "세부공종": item['name'],
                                                        "규격": item.get('spec', ''),
                                                        "수량": f"{item.get('qty', 0):,.1f}",
                                                        "단위": item.get('unit', ''),
                                                        "1일작업량": label,
                                                        "투입조수": int(st.session_state.get("crew_by_item", {}).get(f"{item['name']}|{item.get('spec','')}", row['crew'])),
                                                        "작업일수": int(d),
                                                        "출처": source_badge(method), "_출처원본": method
                                                    })
                                                
                                                sub_items, detail_items = critical_first(
                                                    sub_items, detail_items, row.get("_라인별누적") or {})
                                                if detail_items:
                                                    render_detail_table(
                                                        detail_items, sub_items, row['crew'],
                                                        key=f"dt1_{row['공종']}_{sub_name}",
                                                    )
                                                    
                                                    # 🔧 수동입력 UI: 매칭 안 된 항목만
                                                    unmatched_items = [
                                                        (idx, item, detail_items[idx]) 
                                                        for idx, item in enumerate(sub_items)
                                                        if detail_items[idx].get("_출처원본", detail_items[idx]["출처"]) == "매칭 안 됨"
                                                    ]
                                                    
                                                    # 자재·운반류 대공종은 시공 행위가 아니라 1일 작업량 개념이 없으므로
                                                    # 수동입력 수집에서 제외 (공기 계산에서도 기본 제외되는 카테고리)
                                                    _cat_pure = row.get('공종명_pure') or row.get('공종', '')
                                                    _is_material_cat = is_non_work_category(_cat_pure)

                                                    # 🔧 항목별 조수 조정 대상 수집 (작업일수 3일 이상)
                                                    # 같은 공종이라도 항목마다 장비·인원이 달라 조수를 따로 잡아야 하는
                                                    # 경우가 있다(예: 대구경 추진 vs 소구경 부설).
                                                    if not _is_material_cat:
                                                        st.session_state.setdefault("crew_targets", {})
                                                        for _ci, _cit in enumerate(sub_items):
                                                            _cd = detail_items[_ci]
                                                            if int(_cd.get("작업일수", 0) or 0) < 3:
                                                                continue
                                                            _ckey = f"{_cit['name']}|{_cit.get('spec','')}"
                                                            st.session_state["crew_targets"][_ckey] = {
                                                                "name": _cit['name'],
                                                                "spec": _cit.get('spec', ''),
                                                                "qty": _cit.get('qty', 0),
                                                                "unit": _cit.get('unit', ''),
                                                                "category": row.get('공종명_pure', row['공종']),
                                                                "base_crew": int(row['crew']),
                                                                "days": int(_cd.get("작업일수", 0) or 0),
                                                                "rate": _cd.get("1일작업량", ""),
                                                            }

                                                    # 🔎 동일계열 Q승계 항목은 '추정값'이므로 설계자 검토 대상으로 별도 수집
                                                    _series_items = [
                                                        (idx, item, detail_items[idx])
                                                        for idx, item in enumerate(sub_items)
                                                        if detail_items[idx].get("_출처원본", detail_items[idx]["출처"]) == "동일계열 Q승계"
                                                    ]
                                                    if _series_items and not _is_material_cat:
                                                        if "series_review_all" not in st.session_state:
                                                            st.session_state["series_review_all"] = {}
                                                        _rk = f"{major_key}_{row['공종']}"
                                                        if _rk not in st.session_state["series_review_all"]:
                                                            st.session_state["series_review_all"][_rk] = {
                                                                "major_key": major_key,
                                                                "group_name": group_name,
                                                                "category": row.get('공종명_pure', row['공종']),
                                                                "items": []
                                                            }
                                                        for _i2, _it2, _di2 in _series_items:
                                                            _mk2 = f"{_it2['name']}|{_it2.get('spec', '')}"
                                                            if not [x for x in st.session_state["series_review_all"][_rk]["items"] if x["manual_key"] == _mk2]:
                                                                st.session_state["series_review_all"][_rk]["items"].append({
                                                                    "name": _it2['name'],
                                                                    "spec": _it2.get('spec', ''),
                                                                    "qty": _it2.get('qty', 0),
                                                                    "unit": _it2.get('unit', ''),
                                                                    "manual_key": _mk2,
                                                                    "sub_name": sub_name,
                                                                    "승계값": _di2.get("1일작업량", ""),
                                                                })
                                                    
                                                    # 🔎 노무비역산 항목도 '추정값'이므로 검토 대상으로 수집.
                                                    # 일위대가에 인수가 없어 노무비로 되짚은 값이라,
                                                    # 설계자가 다른 품셈을 적용한 경우와 어긋날 수 있다
                                                    # (실측: 세라믹방수 8.3㎡ vs 공식 129.1㎡ — 다른 품셈 대체 적용).
                                                    # 항목이 많으므로 작업일수가 큰 것만 모아 공기 영향 순으로 검토한다.
                                                    _labor_items = [
                                                        (idx, item, detail_items[idx])
                                                        for idx, item in enumerate(sub_items)
                                                        if str(detail_items[idx].get("_출처원본", detail_items[idx].get("출처", ""))).startswith("노무비역산")
                                                        and int(detail_items[idx].get("작업일수", 0) or 0) >= 5
                                                    ]
                                                    if _labor_items and not _is_material_cat:
                                                        if "labor_review_all" not in st.session_state:
                                                            st.session_state["labor_review_all"] = {}
                                                        _rk3 = f"{major_key}_{row['공종']}"
                                                        if _rk3 not in st.session_state["labor_review_all"]:
                                                            st.session_state["labor_review_all"][_rk3] = {
                                                                "major_key": major_key,
                                                                "group_name": group_name,
                                                                "category": row.get('공종명_pure', row['공종']),
                                                                "items": []
                                                            }
                                                        for _i3, _it3, _di3 in _labor_items:
                                                            _mk3 = f"{_it3['name']}|{_it3.get('spec', '')}"
                                                            if not [x for x in st.session_state["labor_review_all"][_rk3]["items"] if x["manual_key"] == _mk3]:
                                                                st.session_state["labor_review_all"][_rk3]["items"].append({
                                                                    "name": _it3['name'],
                                                                    "spec": _it3.get('spec', ''),
                                                                    "qty": _it3.get('qty', 0),
                                                                    "unit": _it3.get('unit', ''),
                                                                    "manual_key": _mk3,
                                                                    "sub_name": sub_name,
                                                                    "추정값": _di3.get("1일작업량", ""),
                                                                    "작업일수": int(_di3.get("작업일수", 0) or 0),
                                                                    # 역산 근거(호표)를 찾기 위한 일위대가 키
                                                                    "lab_key": labor_key_for(_it3['name'], _it3.get('spec', '')),
                                                                })

                                                    if unmatched_items and not _is_material_cat:
                                                        st.markdown("---")
                                                        st.info(f"📝 매칭 안 된 항목: {len(unmatched_items)}개 - **TAB 6 '수동입력 관리'**에서 입력하세요!")
                                                        
                                                        # 🔧 session_state에 매칭 안 된 항목 수집
                                                        if "unmatched_all" not in st.session_state:
                                                            st.session_state["unmatched_all"] = {}
                                                        
                                                        # 카테고리별로 저장
                                                        cat_key = f"{major_key}_{row['공종']}"
                                                        if cat_key not in st.session_state["unmatched_all"]:
                                                            st.session_state["unmatched_all"][cat_key] = {
                                                                "major_key": major_key,
                                                                "group_name": group_name,
                                                                "category": row.get('공종명_pure', row['공종']),
                                                                "items": []
                                                            }
                                                        
                                                        for idx_um, item_um, _ in unmatched_items:
                                                            manual_key_um = f"{item_um['name']}|{item_um.get('spec', '')}"
                                                            # 중복 방지
                                                            existing = [i for i in st.session_state["unmatched_all"][cat_key]["items"] if i["manual_key"] == manual_key_um]
                                                            if not existing:
                                                                st.session_state["unmatched_all"][cat_key]["items"].append({
                                                                    "name": item_um['name'],
                                                                    "spec": item_um.get('spec', ''),
                                                                    "qty": item_um.get('qty', 0),
                                                                    "unit": item_um.get('unit', ''),
                                                                    "manual_key": manual_key_um,
                                                                    "sub_name": sub_name
                                                                })
                                                        
                                                        # 🔧 수동입력 UI 일시 비활성화 (성능 문제로)
                                                        # TODO: 추후 별도 페이지로 분리
                                                        if False:  # 비활성화
                                                            # session_state 초기화
                                                            if "manual_rates" not in st.session_state:
                                                                st.session_state["manual_rates"] = {}
                                                            
                                                            for idx, item, detail_row in unmatched_items:
                                                                manual_key = f"{item['name']}|{item.get('spec', '')}"
                                                                
                                                                # 고유 키 생성 (카테고리명 포함으로 완전히 고유하게!)
                                                            cat_name = row['공종']
                                                            unique_key = f"{major_key}_{cat_name}_{sub_level}_{sub_name}_{manual_key}_{idx}".replace(" ", "_").replace("(", "").replace(")", "").replace("/", "_").replace("|", "_")
                                                            
                                                            col1, col2, col3, col4 = st.columns([3, 2, 1, 1])
                                                            
                                                            with col1:
                                                                st.text(f"{item['name']} ({item.get('spec', '')})")
                                                            
                                                            with col2:
                                                                # 기존 값 불러오기
                                                                existing_val = 0
                                                                existing_unit = item.get('unit', '') + "/일"
                                                                if manual_key in st.session_state["manual_rates"]:
                                                                    existing_val = st.session_state["manual_rates"][manual_key].get("daily", 0)
                                                                    existing_unit = st.session_state["manual_rates"][manual_key].get("unit", existing_unit)
                                                                
                                                                daily_rate = st.number_input(
                                                                    "1일 작업량",
                                                                    min_value=0.0,
                                                                    value=float(existing_val),
                                                                    step=0.1,
                                                                    key=f"manual_input_{unique_key}",
                                                                    label_visibility="collapsed"
                                                                )
                                                            
                                                            with col3:
                                                                unit_input = st.text_input(
                                                                    "단위",
                                                                    value=existing_unit,
                                                                    key=f"manual_unit_{unique_key}",
                                                                    label_visibility="collapsed"
                                                                )
                                                            
                                                            with col4:
                                                                if st.button("저장", key=f"manual_save_{unique_key}"):
                                                                    if daily_rate > 0:
                                                                        st.session_state["manual_rates"][manual_key] = {
                                                                            "daily": daily_rate,
                                                                            "unit": unit_input
                                                                        }
                                                                        st.success("✅ 저장됨!")
                                                                        rerun_after_render()
                                                            
                                                            # 계산 결과 미리보기
                                                            if daily_rate > 0:
                                                                calc_days = math.ceil(item.get('qty', 0) / (daily_rate * row['crew']))
                                                                st.caption(f"→ 예상 작업일수: **{calc_days}일** (조수: {row['crew']})")
                                            
                                            # sub_sub_categories가 있으면 추가로 표시 (3단계 계층)
                                            if sub_data.get('sub_categories'):
                                                for sub_sub in sub_data['sub_categories']:
                                                    sub_sub_level = sub_sub.get('level', '')
                                                    sub_sub_name = sub_sub['name']
                                                    sub_sub_items = sub_sub.get('items', [])
                                                    
                                                    if not sub_sub_items:
                                                        continue
                                                    
                                                    sub_sub_days = sum(
                                                        calc_days_priority(item['name'], item.get('spec', ''), item.get('qty', 0), row['crew'], item.get('unit', ''))[0]
                                                        for item in sub_sub_items
                                                    )
                                                    
                                                    # sub_sub 헤더 (들여쓰기로 계층 표현)
                                                    st.markdown(f"&nbsp;&nbsp;&nbsp;&nbsp;**{sub_sub_level} {sub_sub_name}** ({sub_sub_days}일)")
                                                    
                                                    detail_items = []
                                                    for item in sub_sub_items:
                                                        d, label, method = calc_days_priority(
                                                            item['name'],
                                                            item.get('spec', ''),
                                                            item.get('qty', 0),
                                                            row['crew'],
                                                            item.get('unit', '')
                                                        )
                                                        detail_items.append({
                                                            "세부공종": item['name'],
                                                            "규격": item.get('spec', ''),
                                                            "수량": f"{item.get('qty', 0):,.1f}",
                                                            "단위": item.get('unit', ''),
                                                            "1일작업량": label,
                                                            "투입조수": int(st.session_state.get("crew_by_item", {}).get(f"{item['name']}|{item.get('spec','')}", row['crew'])),
                                                            "작업일수": int(d),
                                                            "출처": source_badge(method), "_출처원본": method
                                                        })
                                                    
                                                    sub_sub_items, detail_items = critical_first(
                                                        sub_sub_items, detail_items, row.get("_라인별누적") or {})
                                                    if detail_items:
                                                        render_detail_table(
                                                            detail_items, sub_sub_items, row['crew'],
                                                            key=f"dt2_{row['공종']}_{sub_name}_{sub_sub_name}",
                                                        )
                                            
                                            # (아래 elif 블록은 제거됨 - 위에서 이미 처리)
                                            if False:
                                                detail_items = []
                                                for item in sub_items:
                                                    d, label, method = calc_days_priority(
                                                        item['name'],
                                                        item.get('spec', ''),
                                                        item.get('qty', 0),
                                                        row['crew'],
                                                        item.get('unit', '')
                                                    )
                                                    detail_items.append({
                                                        "세부공종": item['name'],
                                                        "규격": item.get('spec', ''),
                                                        "수량": f"{item.get('qty', 0):,.1f}",
                                                        "단위": item.get('unit', ''),
                                                        "1일작업량": label,
                                                        "투입조수": int(st.session_state.get("crew_by_item", {}).get(f"{item['name']}|{item.get('spec','')}", row['crew'])),
                                                        "작업일수": int(d),
                                                        "출처": source_badge(method), "_출처원본": method
                                                    })
                                                
                                                if detail_items:
                                                    render_detail_table(
                                                        detail_items, sub_items, row['crew'],
                                                        key=f"dt3_{row['공종']}_{sub_name}",
                                                    )
                                    
                                    # 직접 항목도 있으면 표시
                                    # 하위카테고리에 속하지 않은 항목만. 예전에는 항목마다 전체 목록과
                                    # 딕셔너리 동등 비교를 해서 항목 수의 제곱에 비례해 느려졌다.
                                    _in_sub = {id(i) for sub in row['하위카테고리'] for i in sub.get('items', [])}
                                    direct_items = [item for item in row['세부항목'] if id(item) not in _in_sub]
                                    if direct_items:
                                        detail_items = []
                                        for item in direct_items:
                                            d, label, method = calc_days_priority(
                                                item['name'],
                                                item.get('spec', ''),
                                                item.get('qty', 0),
                                                row['crew'],
                                                item.get('unit', '')
                                            )
                                            detail_items.append({
                                                "세부공종": item['name'],
                                                "규격": item.get('spec', ''),
                                                "수량": f"{item.get('qty', 0):,.1f}",
                                                "단위": item.get('unit', ''),
                                                "1일작업량": label,
                                                "투입조수": int(st.session_state.get("crew_by_item", {}).get(f"{item['name']}|{item.get('spec','')}", row['crew'])),
                                                "작업일수": int(d),
                                                "출처": source_badge(method), "_출처원본": method
                                            })
                                        
                                        direct_items, detail_items = critical_first(
                                            direct_items, detail_items, row.get("_라인별누적") or {})
                                        if detail_items:
                                            render_detail_table(
                                                detail_items, direct_items, row['crew'],
                                                key=f"dt4_{row['공종']}",
                                            )
                    
                    ca, cb = st.columns(2)
                    _cm_lbl = "합산(순차)" if st.session_state.get("combine_mode","최장(병행)").startswith("합산") else "최장(병행)"
                    ca.metric(f"🔴 주공정 ({_cm_lbl})", f"{max_days}일")
                    cb.metric("총 공종", f"{len(result_rows_merged)}개")
                    
                    # session_state 저장
                    st.session_state["work_result"] = {
                        "rows": result_rows_merged,
                        "hierarchy": hierarchy,
                        "crew_settings": crew_settings,
                    }
                    st.session_state["total_work_days"] = int(max_days)
                
                # ══════════════════════════════════════════════════════════════
                # 지구별 상세 섹션
                # ══════════════════════════════════════════════════════════════
                if col_info.get("districts"):
                    st.markdown("---")
                    st.markdown("## 📍 지구별 상세")
                    
                    # 지구별 데이터 그룹핑
                    district_data = {}
                    district_names = col_info["districts"]
                    
                    for item in matched:
                        district = item.get("district", "전체")
                        if district not in district_data:
                            district_data[district] = []
                        district_data[district].append(item)
                    
                    # 지구 선택
                    selected_district = st.selectbox(
                        "🏗️ 지구 선택",
                        options=list(district_data.keys()),
                        format_func=lambda x: f"{x}. {district_names.get(x, {}).get('name', x)}",
                        key="district_selector"
                    )
                    
                    selected_data = district_data[selected_district]
                    
                    st.markdown(f"### {selected_district}. {district_names.get(selected_district, {}).get('name', selected_district)}")
                    st.caption(f"총 {len(selected_data)}개 항목")
                    
                    # 공종별 그룹핑
                    group_names = {
                        "포장복구": "🛣️ 포장공",
                        "굴착공": "⛏️ 토공",
                        "관부설공": "🔧 관부설공",
                        "되메우기": "📦 되메우기",
                        "맨홀공": "🕳️ 구조물공",
                        "배수설비": "💧 배수설비",
                        "추진공": "🚇 추진공",
                        "기타": "📋 기타"
                    }
                    
                    grouped_by_type = {}
                    for item in selected_data:
                        group = item.get("group", "기타")
                        if group not in grouped_by_type:
                            grouped_by_type[group] = []
                        grouped_by_type[group].append(item)
                    
                    # 공종별 투입조수 설정
                    st.markdown("#### 🔧 투입조수 설정")
                    
                    # 해당 지구 총 공사기간 계산 및 표시 (투입조수 설정 전에)
                    # 임시로 기본 조수 3으로 계산
                    temp_total_days = 0
                    for group, items in grouped_by_type.items():
                        for item in items:
                            days, _, _ = calc_days_priority(
                                item["name"],
                                item.get("spec", ""),
                                item.get("qty", 0),
                                DEFAULT_CREW,
                                item.get("unit", "")
                            )
                            temp_total_days = max(temp_total_days, days)
                    
                    st.info(f"📊 **{selected_district} 지구 예상 공사기간:** {int(temp_total_days)}일 (기본 3조 기준)")
                    
                    group_crews = {}
                    
                    cols = st.columns(4)
                    for idx, (group, items) in enumerate(grouped_by_type.items()):
                        with cols[idx % 4]:
                            crew = st.number_input(
                                f"{group_names.get(group, group)}",
                                min_value=1,
                                max_value=30,
                                value=3,
                                key=f"crew_{selected_district}_{group}"
                            )
                            group_crews[group] = crew
                    
                    st.markdown("---")
                    
                    # 공종별 표 표시
                    for group in ["포장복구", "맨홀공", "굴착공", "관부설공", "되메우기", "배수설비", "추진공", "기타"]:
                        if group not in grouped_by_type:
                            continue
                        
                        items = grouped_by_type[group]
                        crew = group_crews[group]
                        
                        with st.expander(f"{group_names.get(group, group)} ({len(items)}개 항목)", expanded=(group in ["포장복구", "맨홀공", "관부설공"])):
                            display_items = []
                            for item in items:
                                days, label, method = calc_days_priority(
                                    item["name"],
                                    item.get("spec", ""),
                                    item.get("qty", 0),
                                    crew,
                                    item.get("unit", "")
                                )
                                display_items.append({
                                    "공종": item["name"],
                                    "규격": item.get("spec", ""),
                                    "물량": item.get("qty", 0),
                                    "단위": item.get("unit", ""),
                                    "1일작업량": label,  # "5본/일x3조" → "5본/일"로 변경 필요
                                    "조": crew,
                                    "일수": int(days),
                                    "출처": source_badge(method), "_출처원본": method
                                })
                            
                            if display_items:
                                display_df = pd.DataFrame(
                                    [{k: v for k, v in d.items() if not str(k).startswith("_")}
                                     for d in display_items]
                                )
                                
                                st.dataframe(
                                    display_df,
                                    width="stretch",
                                    height=400,
                                    column_config={
                                        "공종": st.column_config.TextColumn("공종", width="large"),
                                        "규격": st.column_config.TextColumn("규격", width="large"),
                                        "물량": st.column_config.NumberColumn("물량", width="medium", format="%.1f"),
                                        "단위": st.column_config.TextColumn("단위", width="small"),
                                        "1일작업량": st.column_config.TextColumn("1일작업량", width="medium"),
                                        "조": st.column_config.NumberColumn("조", width="small"),
                                        "일수": st.column_config.NumberColumn("일수", width="small"),
                                        "출처": st.column_config.TextColumn("출처", width="medium"),
                                    }
                                )
                                
                                total_days = sum(item["일수"] for item in display_items)
                                st.metric(f"{group_names.get(group, group)} 총 작업일수", f"{total_days}일")
                    
            else:
                # 어떤 양식으로도 읽지 못한 파일. 예전에는 이 분기가 없어서 진행 막대가
                # 60%에서 멈춘 채 아무 안내도 없었다(실측: 동부+남천 준공내역서).
                progress_bar.empty()
                status_text.empty()
                _sheets = ", ".join(_parsed.get("sheets") or []) or "(없음)"
                st.warning(
                    "⚠️ 내역서 양식을 인식하지 못했습니다.\n\n"
                    f"**이 파일의 시트:** {_sheets}\n\n"
                    "**지원 양식** (시트 이름 기준)\n"
                    "- 표준형: `설계내역서` + `단가산출근거`\n"
                    "- 코드매칭형: `내역서` + `일위대가_산근`\n"
                    "- 내역서 단독형: `설계내역서` 또는 `도급내역서` "
                    "(머리행에 공종·명칭·규격·수량·단위)\n\n"
                    "내역서 시트 이름이 다르면 위 이름 중 하나로 바꿔 저장한 뒤 다시 올려주세요."
                )
        except (zipfile.BadZipFile, InvalidFileException):
            st.error(
                "❌ 이 파일은 .xlsx 형식이 아닙니다 (구버전 .xls로 추정).\n\n"
                "엑셀에서 파일을 연 뒤 **[다른 이름으로 저장] → [Excel 통합 문서(.xlsx)]** 로 "
                "다시 저장하고 업로드해주세요."
            )
        except Exception as e:
            st.error(f"파싱 실패: {e}")
            import traceback
            st.code(traceback.format_exc())
    else:
        st.info("도급 설계내역서 엑셀을 업로드해주세요.")

# ══════════════════════════════════════════════════════════════
# TAB 1
# ══════════════════════════════════════════════════════════════
with tab1:
    st.subheader("📋 공기산정 요약")
    
    # session_state에서 지역 가져오기 (비작업일수 탭에서 설정)
    selected_region = st.session_state.get("selected_region", "서울")
    
    # 지역이 설정되지 않은 경우 안내
    if "selected_region" not in st.session_state:
        st.warning("⚠️ 먼저 **'비작업일수 계산기'** 탭에서 공사 지역을 선택해주세요!")
    
    # 탭 제목('공기산정 요약')과 중복되므로 별도 섹션 제목 없이 지표만 표시
    col1, col2, col3 = st.columns(3)
    
    with col1:
        st.metric("📍 공사 지역", selected_region)
    
    with col2:
        total_work_days = st.session_state.get("total_work_days", 0)
        st.metric("💼 총 순작업일수", f"{total_work_days}일")
    
    with col3:
        # 비작업일수 결과 표시 (있는 경우)
        if "weather_result" in st.session_state:
            non_work = st.session_state["weather_result"].get("non_work_days", 0)
            st.metric("🚫 비작업일수", f"{non_work}일")
        else:
            st.metric("🚫 비작업일수", "미계산")
    
    st.markdown("---")
    
    if "work_result" in st.session_state:
        st.success("✅ 엑셀 인식 탭에서 계산 완료!")
        
        # 최종 결과 (비작업일수 계산 완료된 경우)
        if "weather_result" in st.session_state:
            result = st.session_state["weather_result"]
            
            st.markdown("### 🎯 최종 공기산정 결과")
            
            col_a, col_b, col_c, col_d = st.columns(4)
            # 총 공사기간에는 준비·시운전·정리기간이 포함되므로
            # '작업+비작업'과 값이 다르다. 라벨에 그 사실을 명시해 혼동을 막는다.
            _extra_a = (result.get("prep_days", 0) + result.get("wrapup_days", 0)
                        + result.get("commission_days", 0))
            _lbl_a = "📅 총 공사기간" + (" (준비·시운전·정리 포함)" if _extra_a else "")
            col_a.metric(_lbl_a, f"{result['total_days']}일",
                         delta=days_to_months_text(result['total_days']), delta_color="off")
            col_b.metric("💼 순작업일수", f"{result['work_days']}일")
            col_c.metric("🚫 비작업일수", f"{result['non_work_days']}일")
            col_d.metric("📍 적용 지역", result['region'])

            # 공사기간 구성 (가이드라인: 준비 + 작업 + 비작업 + 시운전 + 정리)
            # 상단 메트릭만 보면 '작업+비작업'과 총계가 안 맞아 보이므로,
            # 구성요소를 같은 크기의 지표 카드로 나란히 보여준다.
            if _extra_a:
                _pp = result.get("prep_days", 0)
                _ww = result.get("wrapup_days", 0)
                _cc2 = result.get("commission_days", 0)
                _items = [
                    ("🏁 준비기간", _pp),
                    ("💼 작업일수", result["work_days"]),
                    ("🚫 비작업일수", result["non_work_days"]),
                    ("⚙️ 시운전", _cc2),
                    ("🧹 정리기간", _ww),
                ]
                _items = [(lb, v) for lb, v in _items if v]
                st.markdown("#### 🗓️ 공사기간 구성")
                _bcols = st.columns(len(_items) + 1)
                for _bi, (_lb, _v) in enumerate(_items):
                    _sign = "" if _bi == 0 else "＋"
                    _bcols[_bi].metric(f"{_sign}{_lb}", f"{_v}일")
                _bcols[-1].metric("＝ 총 공사기간", f"{result['total_days']}일",
                                  delta=days_to_months_text(result["total_days"]),
                                  delta_color="off")
            
            _cond_md = "\n            ".join(f"- {l}" for l in applied_condition_lines(result))
            st.info(f"""
            **📍 {result.get('station') or result['region']} 공기산정 결과**
            - 착공일: {result['start_date'].strftime('%Y년 %m월 %d일')}
            - 준공일: {result['end_date'].strftime('%Y년 %m월 %d일')}
            - 총 공사기간: **{result['total_days']}일** {days_to_months_text(result['total_days'])}
            
            **적용된 비작업일 조건:**
            {_cond_md}
            """)

            render_crew_recommendation(result)
        else:
            st.info("👉 **'비작업일수 계산기'** 탭에서 비작업일수를 계산하면 최종 공기산정 결과가 표시됩니다!")
            st.caption("📄 일반도 PDF 첨부(구조물 면적 읽기)·투입조수 역산은 계산 후 이 탭 아래 "
                       "'👷 목표 공기 기준 투입조수 역산' → '📐 면적 기준 동시 투입 상한 사용'을 켜면 나옵니다.")
    else:
        st.warning("⚠️ **'엑셀 내역서 인식'** 탭에서 엑셀을 먼저 업로드해주세요.")

# ══════════════════════════════════════════════════════════════
# TAB 3
# ══════════════════════════════════════════════════════════════
with tab3:
    st.subheader("주요공종 CP 분석")
    work_result = st.session_state.get("work_result")
    if work_result:
        result_rows = work_result["rows"]
        
        display_data = []
        for r in result_rows:
            # 자재·운반류는 시공 공정이 아니므로 CP(주공정) 분석 대상에서 제외
            _cp_cat = r.get("공종명_pure") or r.get("공종", "")
            if is_non_work_category(_cp_cat):
                continue
            display_data.append({
                "공종": r["공종"],
                "물량": r["물량"],
                "투입조수": r["투입조수"],
                "작업일수(일)": r["작업일수(일)"]
            })
        
        df_cp = pd.DataFrame(display_data)
        df_cp = df_cp[df_cp["작업일수(일)"] > 0].copy()
        max_days = df_cp["작업일수(일)"].max() if len(df_cp) > 0 else 0

        def hl_cp(row):
            if row["작업일수(일)"] == max_days:
                return ["background-color:#3d0000;color:#ff6b6b"] * len(row)
            return [""] * len(row)

        st.dataframe(df_cp.style.apply(hl_cp, axis=1), hide_index=True, width="stretch")
        
        fig_bar = px.bar(df_cp, x="작업일수(일)", y="공종", orientation="h", text="작업일수(일)",
                         color="작업일수(일)", color_continuous_scale=["#27AE60","#F39C12","#E74C3C"])
        fig_bar.update_layout(height=350, showlegend=False, yaxis=dict(autorange="reversed"))
        st.plotly_chart(fig_bar, width="stretch")
    else:
        st.warning("TAB 2에서 엑셀을 먼저 업로드해주세요.")

# ══════════════════════════════════════════════════════════════
# TAB 4
# ══════════════════════════════════════════════════════════════
with tab4:
    st.subheader("🌧 비작업일수 계산기")
    st.caption("지역별 기상 데이터를 기반으로 비작업일수를 계산합니다")
    
    # ──────────────────────────────────
    # 1. 지역 선택
    # ──────────────────────────────────
    st.markdown("### 🌍 공사 지역 선택")
    
    if HAS_GUIDELINE_WEATHER:
        # 시·도 → 관측지점 2단계 선택.
        # @st.fragment로 감싸면 시·도를 바꿔도 이 영역만 다시 그려지고
        # 앱 전체(파싱·계산)는 재실행되지 않는다. '지역 적용'을 눌렀을 때만
        # 전체를 갱신하므로, 두 단계를 모두 고른 뒤 한 번만 리뉴얼된다.
        _sido_map = {}
        for _s in STATIONS:
            _sido_map.setdefault(_s.split(" ", 1)[0], []).append(_s)
        _sido_list = sorted(_sido_map.keys())

        if "selected_station" not in st.session_state:
            st.session_state["selected_station"] = STATIONS[0] if STATIONS else ""
            st.session_state["selected_region"] = st.session_state["selected_station"].split(" ")[0]

        @st.fragment
        def _region_picker():
            _cur = st.session_state.get("selected_station", "")
            _cur_sido = _cur.split(" ")[0] if _cur else _sido_list[0]
            _c0, _c1, _c2 = st.columns([1.2, 1.2, 1])
            with _c0:
                _sido = st.selectbox(
                    "시·도", options=_sido_list,
                    index=_sido_list.index(_cur_sido) if _cur_sido in _sido_list else 0,
                    key="region_sido",
                    help="공사 현장이 속한 광역시·도를 먼저 선택하세요.",
                )
            _stns = _sido_map[_sido]
            _names = [x.split(" ", 1)[1] if " " in x else x for x in _stns]
            with _c1:
                _name = st.selectbox(
                    "관측지점", options=_names,
                    index=_stns.index(_cur) if _cur in _stns else 0,
                    key="region_station",
                    help="현장에서 가장 가까운 기상관측지점을 고르세요.",
                )
            _pick = _stns[_names.index(_name)]
            with _c2:
                st.markdown("&nbsp;", unsafe_allow_html=True)
                if st.button("📍 지역 적용", type="primary", width="stretch",
                             disabled=(_pick == _cur)):
                    st.session_state["selected_station"] = _pick
                    st.session_state["selected_region"] = _pick.split(" ")[0]
                    rerun_after_render()
            if _pick != _cur:
                st.caption(f"선택: {_pick} → **지역 적용**을 누르면 반영됩니다.")

        _region_picker()
        selected_station = st.session_state.get("selected_station", "")
        selected_region = st.session_state.get("selected_region", "")
        st.info(f"📍 현재 적용 지점: **{selected_station}**")
    else:
        default_region = st.session_state.get("selected_region", "서울")
        if default_region not in REGIONS:
            default_region = "서울"
        selected_region = st.selectbox(
            "공사 지역", options=REGIONS, index=REGIONS.index(default_region),
            help="지역별 기상 데이터 적용", key="weather_region_legacy",
        )
        st.session_state["selected_region"] = selected_region
        selected_station = None
        st.info(f"📍 현재 적용 지역: **{selected_region}**")
    
    st.markdown("---")
    
    # ──────────────────────────────────
    # 2. 비작업일 조건
    # ──────────────────────────────────
    st.markdown("### ⚙️ 비작업일 조건 설정")
    st.caption("📖 가이드라인 공식: 비작업일수 = 기상조건(A) + 법정공휴일(B) - 중복일수(C)")
    
    st.markdown("**🌤️ 기상조건 (A)**")
    if HAS_GUIDELINE_WEATHER:
        st.caption(
            "가이드라인 부록3의 13개 조건 중 이 공사에 적용할 항목을 고르세요. "
            "선택한 조건의 비작업일수를 합산합니다. "
            "기본값은 실제 공기산정 보고서에서 통용되는 조합입니다."
        )
        _sel_conds = []
        _cond_keys = list(CONDITION_LABELS.keys())
        _cc = st.columns(2)
        for _ci, _ck in enumerate(_cond_keys):
            with _cc[_ci % 2]:
                if st.checkbox(
                    CONDITION_LABELS[_ck],
                    value=(_ck in DEFAULT_CONDITIONS),
                    key=f"wcond_{_ck}",
                ):
                    _sel_conds.append(_ck)
        st.session_state["weather_conditions"] = _sel_conds
        include_rain = include_cold = include_hot = True  # 구 로직 호환용
    else:
        col1, col2, col3 = st.columns(3)
        with col1:
            include_rain = st.checkbox("🌧️ 강우일 포함", value=True, help="월별 평균 강우일수", key="weather_rain")
        with col2:
            include_cold = st.checkbox("❄️ 한랭일 포함", value=True, help="일 최저기온 -10°C 이하", key="weather_cold")
        with col3:
            include_hot = st.checkbox("🔥 폭염일 포함", value=True, help="일 최고기온 33°C 이상", key="weather_hot")
        _sel_conds = None
    
    st.markdown("**📅 법정공휴일 (B)**")
    col_h1, col_h2 = st.columns(2)
    with col_h1:
        include_holidays = st.checkbox(
            "📅 법정공휴일 포함",
            value=True, key="weather_holidays",
            help="가이드라인 부록1: 일요일(52일) + 명절 + 국경일 + 기타 + 대체공휴일"
        )
    with col_h2:
        min_weekly_rest = st.checkbox(
            "⚖️ 주 40시간 근무제 보장",
            value=True, key="weather_min_rest",
            help="월별 비작업일수가 주 40시간 근무제(주 2일 휴무)에 따른 월 8일보다 작으면 8일 적용(고시 제8조 ②)"
        )

    # ──────────────────────────────────
    # 준비기간 · 정리기간 · 시운전
    # 가이드라인상 공사기간 = 준비기간 + 작업일수 + 비작업일수 + 정리기간
    # 상하수도 공사는 통상 준비 2개월, 정리 1개월을 잡고,
    # 하수처리시설·정수장 등 시설공사는 준공 전 시운전 기간(약 4개월)이 추가된다.
    # 현장사무실 설치 같은 항목은 이 준비기간에 포함되므로
    # 공종별 작업일수에서는 빼는 것이 맞다(상세표의 '제외' 사용).
    # ──────────────────────────────────
    st.markdown("**🗓️ 준비 · 정리 · 시운전 기간**")
    st.caption(
        "가이드라인 공식: 공사기간 = **준비기간 + 작업일수 + 비작업일수 + 정리기간**. "
        "현장사무실·가설건축물 설치는 준비기간에 포함되므로 공종별 작업일수에서는 제외하세요."
    )
    _pc1, _pc2, _pc3 = st.columns(3)
    with _pc1:
        # 상하수도 사업의 준비기간은 가이드라인 '상수도공사' 60일로 고정한다(사용자 기준).
        # 예전에는 개월로 받아 ×30.4를 해서 2개월이 61일이 됐다.
        st.number_input(
            "준비기간(일) — 고정", value=PREP_DAYS_FIXED, disabled=True, key="prep_days_fixed",
            help="상하수도 공사는 적정 공사기간 확보를 위한 가이드라인의 '상수도공사' 준비기간 60일을 적용합니다.",
        )
    with _pc2:
        st.number_input(
            "정리기간(일) — 고정", value=WRAPUP_DAYS_FIXED, disabled=True, key="wrapup_days_fixed",
            help="현장 정리·준공 서류 등. 상하수도 공사는 정리기간 30일을 적용합니다.",
        )
    with _pc3:
        commission_months = st.number_input(
            "시운전(개월)", min_value=0.0, max_value=12.0, value=0.0, step=0.5, key="commission_months",
            help="하수처리시설·정수장 등 시설공사는 준공 전 시운전이 필요합니다(통상 4개월). "
                 "관로 공사만 있으면 0으로 두세요.",
        )
    
    st.markdown("---")
    
    # ──────────────────────────────────
    # 3. 공사 기간 설정
    # ──────────────────────────────────
    st.markdown("### 📅 공사 기간 설정")
    
    col_a, col_b = st.columns(2)
    with col_a:
        start_date = st.date_input(
            "착공일",
            value=st.session_state.get("start_date", datetime.now().date()),
            key="weather_start_date"
        )
        st.session_state["start_date"] = start_date
    
    with col_b:
        # TAB 2에서 계산된 순작업일수 자동 입력.
        # 순공기가 '새로 계산됐을 때만' 위젯 상태를 직접 동기화한다.
        # (사용자가 수동으로 고친 값은 다음 재계산 전까지 유지됨)
        default_work_days = int(st.session_state.get("total_work_days", 100) or 0)
        if default_work_days >= 1 and st.session_state.get("_synced_work_days") != default_work_days:
            st.session_state["weather_work_days"] = default_work_days
            st.session_state["_synced_work_days"] = default_work_days
        # value= 인자는 넘기지 않고 세션 상태로만 값을 준다.
        # 산정 결과가 0일(전부 '매칭 안 됨'이거나 전부 제외)일 때 value=0을 넘기면
        # min_value=1 위반으로 예외가 나서, 뒤에 그려지는 탭(수동입력 관리 포함)이
        # 통째로 사라졌다. 정작 수동입력이 필요한 상황에서 입력 화면이 막히는 셈이었다.
        # '사업 전체 공기' 탭에서 넘어온 값(토목+기계+건축+전기)을 위젯 생성 전에 반영한다
        _proj_apply = st.session_state.pop("project_work_days_apply", None)
        if _proj_apply:
            st.session_state["weather_work_days"] = int(_proj_apply)
            # 토목 값으로 다시 덮어쓰지 않도록 동기화 기준을 맞춰 둔다
            st.session_state["_synced_work_days"] = default_work_days
            st.session_state["_proj_applied_days"] = int(_proj_apply)
        st.session_state.setdefault("weather_work_days", max(1, default_work_days))
        # max_value를 동적으로 설정 (값이 크면 max도 자동으로 늘림)
        max_val = max(10000, default_work_days + 1000,
                      int(st.session_state["weather_work_days"]))
        work_days = st.number_input(
            "순작업일수",
            min_value=1,
            max_value=max_val,
            key="weather_work_days",
            help="TAB '엑셀 내역서 인식'에서 자동 계산된 값 (재계산 시 자동 갱신)"
        )
        st.session_state["work_days_input"] = work_days
        if st.session_state.get("_proj_applied_days") == int(work_days):
            st.caption("🏢 '사업 전체 공기' 탭에서 적용한 값입니다(토목+기계+건축+전기).")
        if "work_result" in st.session_state and default_work_days <= 0:
            st.caption("⚠️ 산정된 순작업일수가 0일입니다. '수동입력 관리' 탭에서 "
                       "매칭 안 된 항목의 1일 작업량을 입력하세요.")

    # 순작업일수가 바뀌었는데 이전 계산 결과가 남아 있으면 안내.
    # 수동입력·조수 변경으로 작업일수가 달라져도 '비작업일수 계산' 버튼을 다시
    # 누르기 전까지는 총 공사기간이 옛 값으로 표시되어 "안 바뀐다"처럼 보인다.
    # 예전에는 안내만 하고 버튼을 다시 눌러야 했다 — 수동입력을 저장해도 총 공사기간이 그대로라
    # "안 바뀐다"로 보였다. 이미 한 번 계산했으면 같은 조건으로 자동 재계산한다.
    _prev_res = st.session_state.get("weather_result") or {}
    _prev_wd = _prev_res.get("work_days")
    _auto_recalc = _prev_wd is not None and int(_prev_wd) != int(work_days)
    if _auto_recalc:
        st.session_state["_weather_auto_msg"] = (
            f"🔄 순작업일수가 {int(_prev_wd)}일 → {int(work_days)}일로 바뀌어 총 공사기간을 다시 계산했습니다.")
    _auto_msg = st.session_state.pop("_weather_auto_msg", None) if not _auto_recalc else None
    if _auto_msg:
        st.info(_auto_msg)
    
    st.markdown("---")
    
    # ──────────────────────────────────
    # 4. 계산 버튼
    # ──────────────────────────────────
    if st.button("📊 비작업일수 계산", type="primary", width="stretch") or _auto_recalc:
        from datetime import datetime as dt
        
        # datetime 변환
        start_dt = dt.combine(start_date, dt.min.time())
        
        # 준비·정리·시운전은 달력 기준 기간이다(작업일수 산정 대상이 아니라 공사기간 구성요소).
        _prep_days = PREP_DAYS_FIXED
        _wrap_days = WRAPUP_DAYS_FIXED
        _comm_days = int(round(commission_months * 30.4))

        # 공사기간(착공~준공) = 준비 → 본공사(작업+비작업) → 시운전 → 정리.
        # 비작업일수는 본공사가 실제로 진행되는 구간으로 계산해야 계절이 맞고,
        # 준공일-착공일도 총 공사기간과 일치한다. 예전에는 본공사를 착공일에 바로
        # 시작시키고 총 공사기간에만 준비기간을 더해서, 화면의 착공~준공 날짜 차이가
        # 총 공사기간보다 준비기간만큼 짧게 나왔다.
        work_start = start_dt + timedelta(days=_prep_days)

        # 본공사 종료일 찾기: [본공사 시작, 종료] 구간의 작업가능일수(달력일수 − 비작업일수)가
        # 순작업일수와 같아지는 가장 이른 날. 월별 표(부록 별표1)도 바로 이 구간으로 만든다.
        # 예전에는 '추정 종료일'로 계산한 월별 표를 그대로 저장하고 종료일만 다시 구해서,
        # 월 최소 8일 보정 때문에 반복이 수렴하지 않으면 표의 작업가능일수 합이 작업일수와
        # 며칠씩 달랐다(부록 엑셀에서 작업일수와 비작업일수 표가 맞물리지 않음).
        _use_guideline = bool(HAS_GUIDELINE_WEATHER and selected_station)
        _evals = {}

        def _eval_end(_end):
            if _end not in _evals:
                # 1. 월별 기상조건 비작업일수 (A) — 가이드라인 지점이 없으면 구버전 지역 자료
                _w = weather_monthly_for(
                    selected_station if _use_guideline else None,
                    list(st.session_state.get("weather_conditions") or []) if _use_guideline else None,
                    selected_region, work_start, _end, include_rain, include_cold, include_hot,
                )
                # 2. 고시 제8조: 월별 A + B − C, 월 비작업일수가 8일 미만이면 8일(주 40시간 근무제)
                _r = monthly_non_work(_w["monthly"], include_holidays=include_holidays,
                                      min_weekly_rest=min_weekly_rest)
                _workable = (_end - work_start).days + 1 - _r["total"]
                _evals[_end] = (_workable, _w, _r)
            return _evals[_end]

        _W = max(1, int(work_days))
        calculated_end = work_start + timedelta(days=int(_W * 1.5))
        for _ in range(12):                       # 큰 걸음으로 가까이
            _gap = _W - _eval_end(calculated_end)[0]
            if abs(_gap) <= 3:
                break
            calculated_end += timedelta(days=_gap)
        while _eval_end(calculated_end)[0] < _W:  # 한 날씩: 모자라면 늘리고
            calculated_end += timedelta(days=1)
        while (calculated_end > work_start
               and _eval_end(calculated_end - timedelta(days=1))[0] >= _W):  # 남으면 줄인다
            calculated_end -= timedelta(days=1)
        _, _wres, result = _eval_end(calculated_end)
        if _use_guideline:
            st.session_state["weather_detail"] = _wres
        non_work_days = result["total"]
        
        # 본공사 종료 후 시운전·정리기간이 이어진다(준비기간은 위에서 착공일 뒤에 배치).
        completion_date = calculated_end + timedelta(days=_comm_days + _wrap_days)
        total_days = (completion_date - start_dt).days + 1
        
        # 결과 저장
        st.session_state["weather_result"] = {
            "region": selected_region,
            "start_date": start_dt,
            "end_date": completion_date,
            "total_days": total_days,
            "prep_days": _prep_days,
            "wrapup_days": _wrap_days,
            "commission_days": _comm_days,
            "work_start": work_start,
            "work_end": calculated_end,
            "station": selected_station,
            # 가이드라인 방식이면 실제 적용한 조건 목록, 구버전 방식이면 None
            "conditions": (list(st.session_state.get("weather_conditions") or [])
                           if (HAS_GUIDELINE_WEATHER and selected_station) else None),
            "work_days": work_days,
            "non_work_days": non_work_days,
            "weather_days": result["weather"],
            "holiday_days": result["holidays"],
            "overlap_days": result["overlap"],
            "formula": result["formula"],
            # 월별 표(부록·화면 표에 그대로 쓴다 — 합계가 non_work_days와 같다)
            "monthly_rows": result["rows"],
            "include_rain": include_rain,
            "include_cold": include_cold,
            "include_hot": include_hot,
            "include_holidays": include_holidays,
            "min_weekly_rest": min_weekly_rest,
        }
        
        st.success(f"✅ 준공일: **{completion_date.strftime('%Y년 %m월 %d일')}**")
        # 공기산정 탭(tab1)이 이 탭보다 먼저 실행되므로, 방금 저장한 weather_result를
        # 같은 실행에서 못 읽는다. 즉시 rerun 해서 모든 탭이 새 값으로 다시 렌더되게 한다.
        rerun_after_render()
    
    # ──────────────────────────────────
    # 5. 결과 표시
    # ──────────────────────────────────
    if "weather_result" in st.session_state:
        result = st.session_state["weather_result"]
        
        st.markdown("### 📊 계산 결과")
        
        # 메인 메트릭
        col_m1, col_m2, col_m3, col_m4 = st.columns(4)
        col_m1.metric("📍 지역", result["region"])
        _extra_m = (result.get("prep_days", 0) + result.get("wrapup_days", 0)
                    + result.get("commission_days", 0))
        _lbl_m = "📅 총 공사기간" + (" (준비·시운전·정리 포함)" if _extra_m else "")
        col_m2.metric(_lbl_m, f"{result['total_days']}일",
                      delta=days_to_months_text(result['total_days']), delta_color="off")
        col_m3.metric("💼 순작업일수", f"{result['work_days']}일")
        col_m4.metric("🚫 비작업일수", f"{result['non_work_days']}일")
        
        # 비작업일수 세부 (A + B - C)
        st.markdown("#### 🧮 비작업일수 세부 (가이드라인 공식)")
        col_a, col_b, col_c, col_d = st.columns(4)
        col_a.metric("🌤️ 기상조건 (A)", f"{result.get('weather_days', 0)}일")
        col_b.metric("📅 법정공휴일 (B)", f"{result.get('holiday_days', 0)}일")
        col_c.metric("⚠️ 중복 (C)", f"{result.get('overlap_days', 0)}일")
        col_d.metric("📌 공식", f"A+B-C = {result.get('non_work_days', 0)}일")
        
        st.caption(f"📐 계산식: {result.get('formula', '')}")

        # 공사기간 구성 내역 (가이드라인: 준비 + 작업 + 비작업 + 시운전 + 정리)
        _pd = result.get("prep_days", 0)
        _wd_ = result.get("wrapup_days", 0)
        _cd = result.get("commission_days", 0)
        if _pd or _wd_ or _cd:
            st.markdown("**🗓️ 공사기간 구성**")
            _parts = [
                f"준비 {_pd}일" if _pd else None,
                f"작업 {result.get('work_days', 0)}일",
                f"비작업 {result.get('non_work_days', 0)}일",
                f"시운전 {_cd}일" if _cd else None,
                f"정리 {_wd_}일" if _wd_ else None,
            ]
            _txt = " + ".join(p for p in _parts if p)
            st.info(
                f"{_txt} = **{result.get('total_days', 0)}일** "
                f"{days_to_months_text(result.get('total_days', 0))}"
            )
        
        # 적용 조건
        _cond_md4 = "\n        ".join(f"- {l}" for l in applied_condition_lines(result))
        _ws4 = result.get("work_start", result["start_date"])
        _we4 = result.get("work_end", result["end_date"])
        st.info(f"""
        **적용된 조건:**
        {_cond_md4}
        - {'✅' if result.get('include_holidays', False) else '❌'} 법정공휴일
        - {'✅' if result.get('min_weekly_rest', False) else '❌'} 주 40시간 근무제 보장
        - **공사기간(착공~준공)**: {result['start_date'].strftime('%Y-%m-%d')} ~ {result['end_date'].strftime('%Y-%m-%d')}
        - **본공사 기간(비작업일수 산정 구간)**: {_ws4.strftime('%Y-%m-%d')} ~ {_we4.strftime('%Y-%m-%d')}
        """)
        
        # 월별 통합 상세 표
        try:
            from datetime import datetime as dt
            import pandas as pd
            
            from calendar import monthrange

            # 비작업일수를 실제로 산정한 본공사 구간 기준으로 표시한다.
            _ws_m = result.get("work_start", result["start_date"])
            _we_m = result.get("work_end", result["end_date"])
            monthly_holidays = get_holiday_breakdown_monthly(_ws_m, _we_m)
            holiday_dict = {h["월"]: h["법정공휴일"] for h in monthly_holidays} if monthly_holidays else {}

            _wdet = st.session_state.get("weather_detail") or {}
            _by_cond = _wdet.get("by_condition") or {}
            _monthly_w = _wdet.get("monthly") or []
            _guideline_mode = result.get("conditions") is not None or bool(_monthly_w)

            # (월, 대상일수, 달력일수, 기상 A, 추가 열)
            _months = []
            monthly_weather = []
            if _guideline_mode:
                # 가이드라인 방식: 계산 때 쓴 조건별 월 값(weather_detail)을 그대로 쓴다.
                # 예전에는 여기서 구버전 weather_data를 지역명으로 조회했는데, 지점의
                # 시·도명('강원도')이 구버전 키('강원')와 달라 기상일수가 전부 0으로 나왔다.
                for _mw in _monthly_w:
                    _y, _mo = map(int, _mw["월"].split("-"))
                    _dim = monthrange(_y, _mo)[1]
                    _months.append((_mw["월"], int(_mw.get("일수", _dim)), _dim,
                                    float(_mw.get("합계", 0) or 0), {}))
            else:
                monthly_weather = get_monthly_breakdown(
                    result["region"], _ws_m, _we_m,
                    check_rain=result["include_rain"],
                    check_cold=result["include_cold"],
                    check_hot=result["include_hot"],
                )
                for m in monthly_weather:
                    _y, _mo = map(int, m["month"].split("-"))
                    _dim = monthrange(_y, _mo)[1]
                    rain, cold, hot = m.get("rain", 0), m.get("cold", 0), m.get("hot", 0)
                    _months.append((m["month"], _dim, _dim, rain + cold + hot, {
                        "🌧️ 강우": f"{rain:.1f}", "❄️ 한랭": f"{cold:.1f}", "🔥 폭염": f"{hot:.1f}",
                    }))

            _mrows = result.get("monthly_rows")
            if _mrows:
                st.markdown("### 📅 월별 비작업일수 상세")
                st.caption(
                    "📖 고시 제8조 방식 — 월마다 기상(A) + 공휴일(B) − 중복(C)을 구하고, "
                    f"주 40시간 근무제에 따라 월 {MIN_MONTHLY_REST}일보다 작으면 {MIN_MONTHLY_REST}일을 적용합니다. "
                    "첫·마지막 달은 해당 일수만큼 안분했습니다. 적용 합계가 위 비작업일수와 같습니다."
                )
                _cond_by_month = {m["월"]: m for m in _monthly_w} if _guideline_mode else {}
                monthly_data = []
                for _r in _mrows:
                    _extra = {k: v for k, v in _cond_by_month.get(_r["월"], {}).items()
                              if k not in ("월", "일수", "합계")}
                    monthly_data.append({
                        "월": _r["월"], "대상일수": _r["대상일수"], **_extra,
                        "🌤️ 기상(A)": _r["A"], "📅 공휴일(B)": _r["B"], "⚠️ 중복(C)": _r["C"],
                        "비작업(A+B−C)": _r["비작업"], f"최소(월{MIN_MONTHLY_REST}일)": _r["최소"],
                        "📊 적용": _r["적용"],
                    })
                df_monthly = pd.DataFrame(monthly_data)
                st.dataframe(df_monthly, hide_index=True, width="stretch")
                st.caption(f"적용 합계 {sum(r['적용'] for r in _mrows)}일")
            elif _months:
                st.info("이전 방식으로 계산된 결과입니다. '비작업일수 계산'을 다시 누르면 월별 표가 고시 방식으로 갱신됩니다.")
                
                # ──────────────────────────────────
                # ──────────────────────────────────
                # 항목별 분석
                # 가이드라인 방식(13개 조건)으로 계산하면 조건 구성이 프로젝트마다
                # 달라지므로, 예전처럼 강우/한랭/폭염 3개 키를 고정으로 읽으면
                # 모두 0으로 표시된다. weather_detail의 조건별 결과를 그대로 쓴다.
                # ──────────────────────────────────
                st.markdown("### 📈 항목별 비작업일수 분석")

                # 법정공휴일은 공식의 B(부분 월 안분)와 같은 값을 쓴다. 월 전체 공휴일수를
                # 단순 합산하면 위 B 지표와 숫자가 달라 보였다(실측 B 255일 vs 266일).
                total_holiday = result.get("holiday_days", 0)

                if _guideline_mode:
                    _labels, _values = [], []
                    for _ck, _cv in _by_cond.items():
                        _labels.append(CONDITION_LABELS.get(_ck, _ck))
                        _values.append(round(_cv, 1))
                    _labels.append("법정공휴일")
                    _values.append(total_holiday)
                    _labels.append("중복일수(차감)")
                    _values.append(result.get("overlap_days", 0))

                    df_chart = pd.DataFrame({"항목": _labels, "일수": _values})
                    col_chart1, col_chart2 = st.columns([2, 1])
                    with col_chart1:
                        st.bar_chart(df_chart.set_index("항목"))
                    with col_chart2:
                        st.markdown("**📊 합계**")
                        for _ck, _cv in _by_cond.items():
                            st.metric(CONDITION_LABELS.get(_ck, _ck), f"{_cv:.1f}일")
                        st.metric("📅 법정공휴일", f"{total_holiday}일")

                    # 조건별 월별 상세
                    if _monthly_w:
                        with st.expander("🌤️ 기상조건 월별 상세", expanded=False):
                            st.dataframe(pd.DataFrame(_monthly_w), hide_index=True, width="stretch")
                            st.caption(
                                f"📌 {st.session_state.get('selected_station', result.get('region',''))} "
                                "관측지점 기준 (가이드라인 부록3, 2015~2024 월평균)"
                            )
                else:
                    # 구버전 weather_data 경로(가이드라인 데이터 미적용)
                    total_rain = sum(m.get("rain", 0) for m in monthly_weather)
                    total_cold = sum(m.get("cold", 0) for m in monthly_weather)
                    total_hot = sum(m.get("hot", 0) for m in monthly_weather)
                    df_chart = pd.DataFrame({
                        "항목": ["🌧️ 강우일", "❄️ 한랭일", "🔥 폭염일", "📅 법정공휴일", "⚠️ 중복일수"],
                        "일수": [total_rain, total_cold, total_hot, total_holiday,
                                result.get("overlap_days", 0)],
                    })
                    col_chart1, col_chart2 = st.columns([2, 1])
                    with col_chart1:
                        st.bar_chart(df_chart.set_index("항목"))
                    with col_chart2:
                        st.markdown("**📊 합계**")
                        st.metric("🌧️ 강우일", f"{total_rain:.1f}일")
                        st.metric("❄️ 한랭일", f"{total_cold:.1f}일")
                        st.metric("🔥 폭염일", f"{total_hot:.1f}일")
                        st.metric("📅 법정공휴일", f"{total_holiday}일")

                with st.expander("📅 법정공휴일 월별 상세", expanded=False):
                    if monthly_holidays:
                        holiday_detail = [{"월": h["월"], "공휴일수": f"{h['법정공휴일']}일"} for h in monthly_holidays]
                        st.dataframe(pd.DataFrame(holiday_detail), hide_index=True, width="stretch")
                        st.caption("📌 부록1: 일요일(52일) + 명절 + 국경일 + 기타 공휴일 + 대체공휴일")
                    else:
                        st.info("법정공휴일이 포함되지 않았습니다.")
                
                # 가이드라인 공식 설명
                if _guideline_mode:
                    _conds_f = result.get("conditions")
                    if _conds_f is None:
                        _conds_f = list(_by_cond)
                    _a_desc = " + ".join(CONDITION_LABELS.get(c, c) for c in _conds_f) or "적용 조건 없음"
                    _src_desc = (f"가이드라인 부록3 기상청 관측자료 2015~2024 월평균 "
                                 f"({result.get('station') or result['region']} 관측지점)")
                else:
                    _a_desc = "강우 + 한랭 + 폭염"
                    _src_desc = "기상청 평년값 (1991-2020)"
                with st.expander("📐 계산 공식 설명", expanded=False):
                    st.markdown(f"""
                    ### 가이드라인 19페이지 공식
                    
                    **비작업일수 = A + B - C**
                    
                    | 항목 | 내용 | 값 |
                    |------|------|-----|
                    | **A** | 기상조건 비작업일수 ({_a_desc}) | {result.get('weather_days', 0)}일 |
                    | **B** | 법정 공휴일수 (부록1 기준) | {result.get('holiday_days', 0)}일 |
                    | **C** | 중복일수 = A × B ÷ 달력일수 (소수점 반올림) | {result.get('overlap_days', 0)}일 |
                    | **계** | A + B - C | **{result.get('non_work_days', 0)}일** |
                    
                    ### 주 40시간 근무제 보장
                    - 월별 비작업일수가 주 40시간 근무제 일수보다 작을 경우, 보정 적용
                    - 일반적으로 주 1일 휴식 보장 (월 4~5일)
                    
                    ### 데이터 출처
                    - **기상 데이터**: {_src_desc}
                    - **법정공휴일**: 「관공서의 공휴일에 관한 규정」 (부록1, 2026-2035)
                    """)
        except Exception as e:
            st.error(f"월별 상세 정보 표시 오류: {e}")
            import traceback
            st.code(traceback.format_exc())
    
    # ──────────────────────────────────
    # 6. 지역 기상 정보 미리보기
    # ──────────────────────────────────
    _stat_name = selected_station if (HAS_GUIDELINE_WEATHER and selected_station) else f"{selected_region} 지역"
    with st.expander(f"📊 {_stat_name} 연간 기상 통계", expanded=False):
        if HAS_GUIDELINE_WEATHER and selected_station:
            # 가이드라인 방식: 선택한 조건의 관측지점 월평균 비작업일수.
            # (구버전 RAIN_DAYS는 '강원' 같은 짧은 키라 '강원도 ○○' 지점에서는 표가 비었다)
            _conds_s = st.session_state.get("weather_conditions") or []
            if _conds_s:
                _stat = {"월": [f"{m}월" for m in range(1, 13)]}
                for _c in _conds_s:
                    _stat[CONDITION_LABELS.get(_c, _c)] = list(
                        WEATHER_NON_WORK.get(_c, {}).get(selected_station) or [0.0] * 12)
                df_stats = pd.DataFrame(_stat)
                df_stats["합계"] = df_stats.drop(columns=["월"]).sum(axis=1).round(1)
                st.dataframe(df_stats, hide_index=True, width="stretch")
                st.metric("연간 합계 (선택 조건 단순 합산)", f"{df_stats['합계'].sum():.1f}일")
                st.caption("가이드라인 부록3, 2015~2024 월평균. 조건 간 중복은 보정하지 않고 단순 합산합니다.")
            else:
                st.info("선택된 기상조건이 없습니다.")
        elif selected_region in RAIN_DAYS:
            import pandas as pd
            
            months = list(range(1, 13))
            data = {
                "월": [f"{m}월" for m in months],
                "🌧️ 강우일": [RAIN_DAYS[selected_region].get(m, 0) for m in months],
                "❄️ 한랭일": [COLD_DAYS[selected_region].get(m, 0) for m in months],
                "🔥 폭염일": [HOT_DAYS[selected_region].get(m, 0) for m in months],
            }
            df_stats = pd.DataFrame(data)
            df_stats["합계"] = df_stats["🌧️ 강우일"] + df_stats["❄️ 한랭일"] + df_stats["🔥 폭염일"]
            
            st.dataframe(df_stats, hide_index=True, width="stretch")
            
            # 연간 합계
            annual_rain = sum(RAIN_DAYS[selected_region].values())
            annual_cold = sum(COLD_DAYS[selected_region].values())
            annual_hot = sum(HOT_DAYS[selected_region].values())
            
            col_s1, col_s2, col_s3, col_s4 = st.columns(4)
            col_s1.metric("연간 강우일", f"{annual_rain:.1f}일")
            col_s2.metric("연간 한랭일", f"{annual_cold:.1f}일")
            col_s3.metric("연간 폭염일", f"{annual_hot:.1f}일")
            col_s4.metric("연간 총합", f"{annual_rain + annual_cold + annual_hot:.1f}일")

# ══════════════════════════════════════════════════════════════
# TAB 5: 예정공정표
# ══════════════════════════════════════════════════════════════
with tab5:
    st.subheader("📅 예정공정표")
    st.caption("산정된 주공정별 작업일수를 달력 기간으로 환산해 월 단위 공정표를 생성합니다")

    _gr = st.session_state.get('grouped_results')
    _wr = st.session_state.get('weather_result')

    if not _gr:
        st.warning("먼저 '엑셀 내역서 인식' 탭에서 내역서를 업로드하고 계산을 완료해주세요.")
    elif not _wr:
        st.warning("먼저 '비작업일수 계산기' 탭에서 착공일과 비작업일수를 계산해주세요. (착공일·달력환산에 필요)")
    else:
        import math as _math
        from datetime import timedelta as _td

        # ── 1) 주공정별 작업일수 수집 (선택된 주공정만) ──
        _sel = set(st.session_state.get('selected_major') or [])
        _rows_all = [r for g in _gr.values() for r in g]
        _sched_rows = [r for r in _rows_all if (not _sel) or (r.get('공종명_pure') in _sel)]
        # 자재·운반류는 시공 공정이 아니므로 공정표에서 제외 (CP 분석과 동일 기준)
        _sched_rows = [r for r in _sched_rows if not is_non_work_category(r.get('공종명_pure') or '')]

        # 달력 환산: 앱의 공기 모델과 일관되게 배율을 잡는다.
        # - 최장(병행) 모드: 최장 공종이 본공사 기간을 채우고 나머지는 비례 배분
        # - 합산(순차) 모드: 선택 공종 작업일수의 '합'이 본공사 기간을 채우도록 배분
        # total_days에는 준비·시운전·정리가 이미 들어 있으므로 공정 막대는 본공사 기간
        # (작업+비작업)에만 배분하고, 준비·시운전·정리는 아래에서 별도 행으로 붙인다.
        # (예전에는 total_days 전체로 배분한 뒤 준비 4·3개월, 시운전 2개월 행을
        #  고정값으로 또 붙여서 공정표가 산정 공기보다 길어졌다)
        _total_days = _wr.get('total_days') or 0
        _work_days = _wr.get('work_days') or 1
        _prep_d = int(_wr.get('prep_days', 0) or 0)
        _comm_d = int(_wr.get('commission_days', 0) or 0)
        _wrap_d = int(_wr.get('wrapup_days', 0) or 0)
        _constr_days = max(1, _total_days - _prep_d - _comm_d - _wrap_d)
        _start_date = _wr.get('start_date')
        _start_d = _start_date.date() if hasattr(_start_date, 'date') else _start_date

        _is_sum_mode = st.session_state.get("combine_mode", "최장(병행)").startswith("합산")
        _max_wd = max((int(r.get('작업일수(일)', 0) or 0) for r in _sched_rows), default=1) or 1
        _sum_wd = sum(int(r.get('작업일수(일)', 0) or 0) for r in _sched_rows) or 1
        _base_wd = _sum_wd if _is_sum_mode else _max_wd
        # 사업 전체 공기 탭에서 반영 분야(건축 등)를 넘겨받았고 그 합계를 비작업일수 계산기에
        # 적용했다면, 본공사 기간은 토목+후속 분야 몫이다 → 토목 막대는 그 비율만큼만 차지한다.
        _ps = st.session_state.get("project_sched") or {}
        _ps_discs = _ps.get("disciplines") or []
        _proj_applied = bool(_ps_discs) and st.session_state.get("_proj_applied_days") == int(_work_days)
        _den = int(_work_days) if _proj_applied else _base_wd
        _scale = _constr_days / max(1, _den)  # 작업일수 → 달력일수 배율

        st.info(
            f"착공일 {_start_d} · 총공사기간 {_total_days}일 "
            f"(준비 {_prep_d} + 본공사 {_constr_days} + 시운전 {_comm_d} + 정리 {_wrap_d}) · "
            f"본공사를 {'선택 공종 합산' if _is_sum_mode else '최장 주공정'} {_base_wd}일 기준 배분 "
            f"(배율 {_scale:.2f})"
            + (f" · 사업 전체 공기(토목+{'·'.join(d['name'] for d in _ps_discs)}) 기준" if _proj_applied else "")
        )
        if _ps_discs and not _proj_applied:
            st.caption(f"ℹ️ '사업 전체 공기' 탭의 {'·'.join(d['name'] for d in _ps_discs)} 막대도 함께 그립니다. "
                       "다만 비작업일수 계산기에 사업 전체 순작업일수를 아직 적용하지 않아 공정표가 산정 "
                       "공기보다 길어집니다 — 그 탭의 '전체 순작업일수 적용' 버튼을 누르세요.")

        # ── 2) 공정 배치 ──
        # 토목은 샘플처럼 고정 구분(토공·가시설·구조물공·관로공·우수공·포장공·부대공) 안에 작업 단위
        # 막대(schedule_plan.plan_civil). 건축은 토목 구조물공이 끝나면 착수(사업 전체 공기 탭과 같은 기준).
        # 달력 환산: 비작업일수를 작업일수에 비례해 넣는다 — 본공사 달력일수 ÷ 순작업일수 = 배율.
        # 막대는 0.1개월 단위로 달 중간에서도 시작·끝난다.
        _prep_mf = _prep_d / 30.4

        def _mo(t):
            """본공사 시작부터 센 순작업일수 → 착공부터 센 개월(실수)."""
            return _prep_mf + t * _scale / 30.4

        def _row(sec, grp, name, t0, t1, days=0, crew=0):
            return {"분야": sec, "구분": grp, "공종": name, "조수": int(crew),
                    "시작(개월차)": round(1 + _mo(t0), 1),
                    "기간(개월)": max(0.1, round(_mo(t1) - _mo(t0), 1)), "작업일수": int(days)}

        _prefill = []
        if _prep_d > 0:
            _prefill.append({"분야": "가설공사", "구분": "", "공종": "준비(공사착공)·가설사무소", "조수": 0,
                             "시작(개월차)": 1.0, "기간(개월)": round(_prep_mf, 1), "작업일수": _prep_d})
        _cplan = civil_schedule_plan()
        for _b in _cplan["bars"]:
            _prefill.append(_row("토목공사", _b["구분"], _b["공종"], _b["s"], _b["e"], _b["days"],
                                 _cplan["crews"].get(_b["구분"], DEFAULT_CREW)))
        _struct_t = float(_ps["struct_end"]) if _ps.get("struct_end") is not None else float(_cplan["struct_end"])

        # 분야(건축·조경) — 착수 시점(start)은 본공사 시작부터 센 순작업일수. 동·설비 단위별로 공종을
        # 차례로 잇는다(동끼리는 병행, '동 순차'면 동도 차례로).
        _DISC_SECTION = {"건축": "건축공사", "조경": "조경공사"}
        _work_end_t = float(_den)
        for _dd in _ps_discs:
            _t0 = float(_dd.get("start", 0))
            _cur = {}
            for _p in _dd.get("packages", []):
                _ukey = "_all" if _dd.get("mode") == "seq" else _p["unit"]
                _s_t = _cur.get(_ukey, _t0)
                _e_t = _s_t + _p["days"]
                _cur[_ukey] = _e_t
                _work_end_t = max(_work_end_t, _e_t)
                _prefill.append(_row(_DISC_SECTION.get(_dd["name"], _dd["name"]), _p["unit"], _p["group"],
                                     _s_t, _e_t, _p["days"], _p["crews"]))

        # 기계·전기 — 공기 산정 대상이 아니라 설치 시기 표시(샘플처럼 '기자재 설치').
        # 건축 착수(구조물공 완료)부터 본공사 완료까지, 전기 접지·슬리브는 구조물공 중에.
        _sspan = _cplan.get("struct_span")
        if _sspan or _ps_discs:
            _m0 = _struct_t if _work_end_t - _struct_t >= 0.1 * _work_end_t else 0.8 * _work_end_t
            _prefill.append(_row("기계공사", "기계설비", "기자재 설치 및 배관", _m0, _work_end_t))
            if _sspan:
                _s0, _s1 = _sspan
                _prefill.append(_row("전기 및 계측제어공사", "전기·계측", "접지·배관배선 및 슬리브공사",
                                     _s0 + 0.1 * (_s1 - _s0), _s0 + 0.45 * (_s1 - _s0)))
            _prefill.append(_row("전기 및 계측제어공사", "전기·계측", "기자재 설치·케이블·조명·계측제어",
                                 _m0, _work_end_t))

        # 시운전·정리기간 — 비작업일수 탭에 입력한 기간 그대로 본공사 뒤에 붙인다.
        _end_m = round(1 + _mo(_work_end_t), 1)
        for _sec_nm, _grp_nm, _label_nm, _dd in (("종합시운전", "", "종합시운전", _comm_d),
                                                 ("가설공사", "", "정리기간", _wrap_d)):
            if _dd > 0:
                _prefill.append({"분야": _sec_nm, "구분": _grp_nm, "공종": _label_nm, "조수": 0,
                                 "시작(개월차)": _end_m, "기간(개월)": round(_dd / 30.4, 1), "작업일수": _dd})
                _end_m = round(_end_m + _dd / 30.4, 1)

        if not _prefill:
            st.warning("주공정으로 선택된 공종 중 작업일수가 있는 항목이 없습니다.")
        else:
            import pandas as _pd
            st.markdown("#### ✏️ 공정 배치 (자동 제안값, 직접 수정 가능)")
            st.caption("시작(개월차)=착공 후 몇 번째 달부터(1.5 = 첫째 달 중간), 기간(개월)=지속 개월수(0.1 단위). "
                       "비작업일수는 작업일수에 비례해 들어가 있습니다. 보상·인허가 등 사업 사정에 맞게 조정하세요. "
                       "기계·전기 막대는 공기 산정 대상이 아닌 설치 시기 표시입니다.")
            _edited = st.data_editor(
                _pd.DataFrame(_prefill),
                hide_index=True,
                width="stretch",
                num_rows="dynamic",
                column_config={
                    "분야": st.column_config.TextColumn(help="공정표 왼쪽 첫 열(가설·토목·건축·종합시운전 등)"),
                    "구분": st.column_config.TextColumn(help="왼쪽 둘째 열(대공종·동 이름)"),
                    "공종": st.column_config.TextColumn(required=True),
                    "조수": st.column_config.NumberColumn(min_value=0, step=1),
                    "시작(개월차)": st.column_config.NumberColumn(min_value=1.0, step=0.1, format="%.1f",
                                                              required=True),
                    "기간(개월)": st.column_config.NumberColumn(min_value=0.1, step=0.1, format="%.1f",
                                                            required=True),
                    "작업일수": st.column_config.NumberColumn(),
                },
                # 자동 제안이 바뀌면(분야 추가·공기 변경) 예전 편집 내용이 엉뚱한 행에 붙지 않게 새로 시작
                key="schedule_editor_" + str(zlib.crc32(repr([
                    (p["분야"], p["공종"], p["시작(개월차)"], p["기간(개월)"]) for p in _prefill]).encode())),
            )

            _proj_name = st.text_input("공사명", value="상하수도 공사", key="sched_project_name")

            _max_month = int(_math.ceil(float((_edited["시작(개월차)"] + _edited["기간(개월)"] - 1).max()) - 1e-6))
            _base_months = int(_math.ceil(_total_days / 30.4))
            if _max_month > _base_months:
                st.caption(f"ℹ️ 공정표가 {_max_month}개월로 산정 공기({_base_months}개월)보다 깁니다. "
                           "사업 전체 순작업일수를 비작업일수 계산기에 적용했는지, 표의 시작월이 맞는지 확인하세요.")
            _flood = st.multiselect(
                "수방기간 (공정표에 음영 표시할 달)", options=list(range(1, 13)), default=[9, 10],
                format_func=lambda m: f"{m}월", key="sched_flood_months",
                help="풍각 샘플처럼 해당 월 열을 연한 파랑으로 칠하고 월계 위에 '수방기간' 행을 둡니다. "
                     "비우면 표시하지 않습니다.")

            # ── 3) 화면 미리보기 (plotly 간트) ──
            try:
                import plotly.express as _px
                def _cell_txt(v):
                    return "" if v is None or (isinstance(v, float) and _math.isnan(v)) else str(v)

                _gantt, _seen_y = [], {}
                for _, _row in _edited.iterrows():
                    _s_f = float(_row["시작(개월차)"]) - 1
                    _e_f = _s_f + float(_row["기간(개월)"])
                    # 건축은 동마다 같은 공종명이 반복되므로 '동 · 공종'으로 줄 이름을 구분한다
                    _g, _n = _cell_txt(_row.get("구분")), _cell_txt(_row["공종"])
                    _yl = _n if (not _g or _n.startswith(_g)) else f"{_g} · {_n}"
                    _k = _seen_y.get(_yl, 0)
                    _seen_y[_yl] = _k + 1
                    if _k:
                        _yl = f"{_yl} ({_k + 1})"
                    _gantt.append({"공종": _yl, "분야": _cell_txt(_row.get("분야")) or "토목공사",
                                   "시작": _start_d + _td(days=round(_s_f * 30.4)),
                                   "종료": _start_d + _td(days=round(_e_f * 30.4))})
                _gdf = _pd.DataFrame(_gantt)
                _fig = _px.timeline(_gdf, x_start="시작", x_end="종료", y="공종", color="분야")
                _fig.update_yaxes(autorange="reversed")
                _fig.update_layout(showlegend=True, legend_title_text="", height=110 + 32 * len(_gdf),
                                   margin=dict(l=10, r=10, t=10, b=10))
                st.plotly_chart(_fig, width="stretch")
            except Exception as _e:
                st.caption(f"미리보기 생략: {_e}")

            # ── 4) 엑셀 예정공정표 생성 — 발주처 제출용 공사예정표 샘플 양식(schedule_excel.py) ──
            if st.button("📥 예정공정표 엑셀 생성", type="primary", width="stretch"):
                try:
                    import schedule_excel as _sx
                    # 조수는 앱이 판단한 값이 아니라 가정값임을 산출물에 남긴다
                    _notes = ["※ 작업일수는 현장 경험에 따른 투입조수 가정값으로 계산했고, 비작업일수는 "
                              "작업일수에 비례해 배분해 달력 기간으로 환산했습니다."]
                    _dsum = st.session_state.get("disc_crew_summary")
                    if _dsum:
                        _notes.append(f"※ 타분야 투입조수 가정: {_dsum}")
                    _notes.append("※ 건축은 토목 구조물공 완료 후 착수하며, 기계·전기는 공기 산정 대상이 아닌 "
                                  "설치 시기를 표시한 것입니다.")
                    _xbytes = _sx.build_schedule_xlsx(_edited.to_dict("records"), _start_d,
                                                      f"{_proj_name} 예정공정표", notes=_notes,
                                                      flood_months=_flood)
                    st.download_button(
                        label="📥 예정공정표 다운로드",
                        data=BytesIO(_xbytes),
                        file_name=f"예정공정표_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        width="stretch",
                    )
                    st.success("✅ 예정공정표가 생성되었습니다. 다운로드 버튼을 눌러주세요.")
                except Exception as e:
                    st.error(f"공정표 생성 실패: {e}")
                    import traceback
                    st.code(traceback.format_exc())
# ══════════════════════════════════════════════════════════════
# TAB 6: 수동입력 관리
# ══════════════════════════════════════════════════════════════
with tab6:
    st.subheader("📝 수동입력 관리")
    st.caption("매칭 안 된 항목들에 대해 1일 작업량을 직접 입력하세요")
    
    # session_state 초기화
    if "manual_rates" not in st.session_state:
        st.session_state["manual_rates"] = {}
    
    if "unmatched_all" not in st.session_state or not st.session_state["unmatched_all"]:
        st.info("📂 먼저 TAB 2에서 엑셀 파일을 업로드하세요!")
    else:
        unmatched_all = st.session_state["unmatched_all"]
        
        # 그룹별로 정리
        group_data = {
            "1.1": {"name": "🏗️ 하수관로공사", "categories": []},
            "1.2": {"name": "🔧 관로 부대공사", "categories": []},
            "2.1": {"name": "💧 배수설비공사", "categories": []},
            "2.2": {"name": "⚙️ 기계설비", "categories": []},
        }
        
        for cat_key, cat_data in unmatched_all.items():
            mk = cat_data["major_key"]
            if mk not in group_data:
                # 신양식 합성코드(90.x) 등 미등록 그룹은 동적 생성 (대공종명으로 라벨)
                group_data[mk] = {"name": f"📁 {cat_data.get('category', mk)}", "categories": []}
            group_data[mk]["categories"].append(cat_data)
        
        # 전체 통계
        total_unmatched = sum(
            sum(len(cat["items"]) for cat in gd["categories"])
            for gd in group_data.values()
        )
        saved_count = len(st.session_state["manual_rates"])
        
        col_a, col_b, col_c = st.columns(3)
        with col_a:
            st.metric("전체 매칭 안 된 항목", f"{total_unmatched}개")
        with col_b:
            st.metric("저장된 항목", f"{saved_count}개", delta=f"{total_unmatched - saved_count}개 남음")
        with col_c:
            if st.button("🗑️ 모든 저장 초기화", width="stretch"):
                st.session_state["manual_rates"] = {}
                rerun_after_render()
        
        st.markdown("---")

        # ══════════════════════════════════════════════════════
        # 상위 2탭: 추정값 검토 / 미매칭 수동입력
        # 두 작업은 성격이 다르고 둘 다 중요하므로(검토를 놓치기 쉬움)
        # 접힌 expander 대신 대등한 탭으로 분리해 노출한다.
        # ══════════════════════════════════════════════════════
        _n_sr = sum(len(_c["items"]) for _c in st.session_state.get("series_review_all", {}).values())
        _n_lr = sum(len(_c["items"]) for _c in st.session_state.get("labor_review_all", {}).values())
        _n_um = sum(len(cat["items"]) for gd in group_data.values() for cat in gd["categories"])
        _main_tabs = st.tabs([
            f"🔎 추정값 검토 ({_n_sr + _n_lr})",
            f"✏️ 미매칭 수동입력 ({_n_um})",
        ])

        with _main_tabs[0]:
            st.caption(
                "일위대가에서 직접 값을 못 구해 **추정**한 항목입니다. "
                "설계자가 다른 품셈을 적용했다면 실제와 차이가 클 수 있으니, "
                "공기 영향이 큰 항목부터 확인하고 필요하면 직접 입력하세요."
            )
            if _n_sr + _n_lr == 0:
                st.success("추정값으로 계산된 항목이 없습니다.")
            # 반영 결과 — 공기가 그대로면 고친 항목이 주공정이 아니라는 것을 알려 준다
            _ma = st.session_state.pop("_manual_applied", None)
            if _ma:
                _now_wd = int(st.session_state.get("total_work_days", 0) or 0)
                _wr_now = st.session_state.get("weather_result") or {}
                _txt = f"✅ {_ma['n']}건 반영 — 토목 순작업일수 {_ma['before']}일 → {_now_wd}일"
                if _ma.get("total_before") and _wr_now.get("total_days"):
                    _txt += f", 총 공사기간 {_ma['total_before']}일 → {_wr_now['total_days']}일"
                if _now_wd == _ma["before"]:
                    _rows_w = (st.session_state.get("work_result") or {}).get("rows") or []
                    _crit = max(_rows_w, key=lambda r: r.get("작업일수(일)", 0) or 0, default=None)
                    st.info(_txt + ". 항목 일수는 바뀌었지만 공기는 그대로입니다 — 고친 항목이 공기를 정하는 "
                            "공종·구간(주공정)에 있지 않기 때문입니다"
                            + (f"(지금 가장 긴 공종: {_crit.get('공종명_pure', _crit.get('공종', ''))} "
                               f"{_crit.get('작업일수(일)')}일)" if _crit else "")
                            + ". '엑셀 내역서 인식' 탭 상세표의 🔴 항목을 고치면 공기가 줄어듭니다.")
                else:
                    st.success(_txt)
            # 값을 입력할 때마다 전체 재실행되면 느리므로 @st.fragment로 감싼다.
            # 이 영역만 다시 그려지고, 반영 버튼을 눌렀을 때만 전체가 갱신된다.
            @st.fragment
            def _review_section():
                # ══════════════════════════════════════════════════════
                # 🔎 동일계열 Q승계 항목 검토
                # 산근에 Q산식이 없어 같은 계열(동일 항목명·규격)의 Q값을 물려받은 항목들.
                # 추정값이므로 설계자가 한 번 확인하고, 필요하면 여기서 바로 수정한다.
                # ══════════════════════════════════════════════════════
                _sr = st.session_state.get("series_review_all", {})
                _sr_items = []
                for _k, _c in _sr.items():
                    for _it in _c["items"]:
                        _sr_items.append({**_it, "category": _c.get("category", "")})
                if _sr_items:
                    with st.expander(f"🔎 승계값 검토 필요 ({len(_sr_items)}개) — 같은 계열 Q값을 물려받은 항목", expanded=False):
                        st.caption(
                            "산근에 Q산식이 없어 노무비 역산으로는 과소평가되던 항목에, "
                            "시공조건이 같은 계열(동일 항목명·규격)의 Q값을 승계했습니다. "
                            "장비·조건이 실제로 동일한지 확인하고, 다르면 아래에서 1일 작업량을 직접 입력하세요. "
                            "입력하면 수동입력(0순위)으로 승계값을 덮어씁니다."
                        )
                        for _i, _it in enumerate(_sr_items):
                            _c1, _c2, _c3, _c4 = st.columns([2.6, 2, 1.4, 1.4])
                            with _c1:
                                st.text(f"[{_it.get('category','')}] {_it['name'][:26]}")
                            with _c2:
                                st.text(f"{_it.get('spec','')[:24]}")
                            with _c3:
                                st.text(f"승계 {_it.get('승계값','')}")
                            with _c4:
                                _mk_s = _it["manual_key"]
                                _cur = st.session_state["manual_rates"].get(_mk_s, {})
                                _pend_s = st.session_state.get("pending_rate", {}).get(_mk_s)
                                _val = st.number_input(
                                    "수정", min_value=0.0, step=0.1,
                                    value=float(_pend_s[0]) if _pend_s else float(_cur.get("daily", 0.0)),
                                    key=f"sr_{_i}_{_mk_s}", label_visibility="collapsed",
                                )
                                # 입력 즉시 반영하지 않고 대기 목록에 모은다(입력할 때마다
                                # 전체 재계산이 돌면 느리고, rerun이 없으면 결과표가 안 바뀐다).
                                st.session_state.setdefault("pending_rate", {})
                                _cur_v = float(_cur.get("daily", 0.0) or 0.0)
                                if abs(_val - _cur_v) > 1e-9:
                                    st.session_state["pending_rate"][_mk_s] = (_val, _it.get("unit", ""))
                                else:
                                    st.session_state["pending_rate"].pop(_mk_s, None)
                        st.caption("※ 0으로 두면 승계값을 그대로 사용합니다.")
                        _render_apply_rates("sr")
                    st.markdown("---")

                # ══════════════════════════════════════════════════════
                # 🔎 노무비역산 추정값 검토 (작업일수 큰 항목)
                # 일위대가에 인수가 없어 노무비로 되짚은 값이라 정밀도가 낮다.
                # 설계자가 다른 품셈을 적용했다면 크게 어긋날 수 있으므로
                # 공기 영향이 큰(작업일수 5일 이상) 항목부터 확인한다.
                # ══════════════════════════════════════════════════════
                _lr = st.session_state.get("labor_review_all", {})
                _lr_items = []
                for _k, _c in _lr.items():
                    for _it in _c["items"]:
                        _lr_items.append({**_it, "category": _c.get("category", "")})
                _lr_items.sort(key=lambda x: -int(x.get("작업일수", 0) or 0))
                if _lr_items:
                    _top = _lr_items[:40]
                    with st.expander(
                        f"🔎 역산 추정값 검토 ({len(_lr_items)}개 중 상위 {len(_top)}개) — 노무비로 되짚은 값",
                        expanded=False,
                    ):
                        st.caption(
                            "일위대가에 직접 인수(단위 '인')가 없어 노무비를 노임단가로 나눠 추정한 값입니다. "
                            "설계자가 별도 품셈이나 자체 기준을 적용한 항목은 실제와 차이가 클 수 있습니다. "
                            "작업일수가 큰 순서로 정렬했으니 공기에 영향이 큰 항목부터 확인하고, "
                            "필요하면 1일 작업량을 직접 입력하세요(수동입력이 0순위로 우선 적용됩니다)."
                        )
                        for _i4, _it4 in enumerate(_top):
                            _c1, _c2, _c3, _c4, _c5 = st.columns([2.4, 1.8, 1.0, 1.2, 1.2])
                            with _c1:
                                st.text(f"[{_it4.get('category','')}] {_it4['name'][:24]}")
                            with _c2:
                                st.text(f"{_it4.get('spec','')[:22]}")
                            with _c3:
                                st.text(f"{_it4.get('작업일수',0)}일")
                            with _c4:
                                st.text(f"추정 {_it4.get('추정값','')}")
                            with _c5:
                                _mk4 = _it4["manual_key"]
                                _cur4 = st.session_state["manual_rates"].get(_mk4, {})
                                _pend4 = st.session_state.get("pending_rate", {}).get(_mk4)
                                _val4 = st.number_input(
                                    "수정", min_value=0.0, step=0.1,
                                    value=float(_pend4[0]) if _pend4 else float(_cur4.get("daily", 0.0)),
                                    key=f"lr_{_i4}_{_mk4}", label_visibility="collapsed",
                                )
                                st.session_state.setdefault("pending_rate", {})
                                _cur4_v = float(_cur4.get("daily", 0.0) or 0.0)
                                if abs(_val4 - _cur4_v) > 1e-9:
                                    st.session_state["pending_rate"][_mk4] = (_val4, _it4.get("unit", ""))
                                else:
                                    st.session_state["pending_rate"].pop(_mk4, None)
                            # 이 값이 어디서 나왔는지 — 연결된 호표·기준수량·인수(또는 노무비÷노임)
                            _tr4 = (st.session_state.get("naeyeok_labor_trace") or {}).get(
                                _it4.get("lab_key"))
                            if _tr4:
                                st.caption(labor_trace_text(_tr4))
                        st.caption("※ 0으로 두면 추정값을 그대로 사용합니다.")
                        _render_apply_rates("lr")

                # 호표별 역산 근거 전체 — 일위대가표와 대조해 검증할 때 쓴다
                _tr_all = st.session_state.get("naeyeok_labor_trace") or {}
                if _tr_all:
                    with st.expander(f"🔎 노무비 역산 근거 전체 ({len(_tr_all)}개 호표)", expanded=False):
                        st.caption(
                            "앱이 1일 작업량을 어떻게 구했는지 호표별로 보여 줍니다. "
                            "'직종별 인수 ÷ 품셈 구성원'은 일위대가 블록에서 단위가 '인'인 행을 직종별로 모아, "
                            "1조 = 표준품셈 구성원(품셈 작업조를 알면 그것, 모르면 인수 비율 그대로 — 가장 적게 드는 "
                            "직종 1인)으로 보고 그 구성원이 하루에 하는 양을 구한 값입니다(건축·조경과 같은 기준). "
                            "인수를 모두 더해 나눈 1인 기준 값도 함께 적었습니다. "
                            "'노무비 ÷ 노임단가'는 인수 행이 없을 때 쓰는 방식으로, 직종을 알 수 없어 1인 기준입니다. "
                            "'산근 A·Q(일위대가 경유)'는 구성 작업이 가리키는 산근의 A·Q값으로 작업별 일수를 구해 더한 값입니다. "
                            "일위대가표의 해당 행을 열어 직접 확인할 수 있습니다."
                        )
                        _rows_tr = [{
                            "호표/코드": _k,
                            "제목": _t.get("제목", ""), "규격": _t.get("규격", ""),
                            "기준수량": _t.get("기준수량"), "단위": _t.get("단위", ""),
                            "방식": _t.get("방식", ""),
                            "인수합(인)": _t.get("인수합"),
                            "1조 구성원": _t.get("구성원", ""),
                            "병목 직종": _t.get("병목 직종", ""), "병목 인수(인)": _t.get("병목 인수"),
                            "1인 기준 작업량": _t.get("1인 기준 일작업량"),
                            "직종별 인수": ", ".join(f"{a} {b:g}" for a, b in (_t.get("직종별 인수") or [])[:5]),
                            "노무비(할증제외,원)": _t.get("노무비"), "적용직종": _t.get("적용직종", ""),
                            "노임단가(원)": _t.get("노임단가"),
                            "1일작업량": _t.get("일작업량"),
                            "계산식": _t.get("식", ""),
                            "일위대가표 행": _t.get("행"),
                        } for _k, _t in _tr_all.items()]
                        st.dataframe(pd.DataFrame(_rows_tr), hide_index=True, width="stretch")

            _review_section()


        with _main_tabs[1]:
            st.caption("일위대가·품셈 어디에도 값이 없어 1일 작업량을 직접 입력해야 하는 항목입니다.")
            # 하위 탭 (4개 그룹)
            sub_tab_labels = []
            sub_tab_keys = []
            for mk, gd in group_data.items():
                count = sum(len(cat["items"]) for cat in gd["categories"])
                if count > 0:
                    sub_tab_labels.append(f"{gd['name']} ({count})")
                    sub_tab_keys.append(mk)
        
            if not sub_tab_labels:
                st.success("🎉 모든 항목이 매칭되었습니다!")
            else:
                sub_tabs = st.tabs(sub_tab_labels)
            
                # 🚀 @st.fragment로 페이지 변경 시 전체 재실행 방지
                @st.fragment
                def render_manual_input_page(mk, gd):
                    # 모든 항목을 평탄화
                    all_items = []
                    for cat in gd["categories"]:
                        for item in cat["items"]:
                            all_items.append({
                                **item,
                                "category": cat["category"]
                            })
                
                    if not all_items:
                        st.info("매칭 안 된 항목이 없습니다.")
                        return
                
                    # 🎯 주공정 항목을 위로 정렬 (선택 안 했으면 전체를 주공정으로 간주 → 정렬 안 함)
                    _sel_major_manual = set(st.session_state.get("selected_major", []))
                    if _sel_major_manual:
                        all_items.sort(key=lambda it: 0 if it.get("category") in _sel_major_manual else 1)
                
                    # 페이지네이션
                    items_per_page = 20
                    total_pages = (len(all_items) + items_per_page - 1) // items_per_page
                
                    page_key = f"page_{mk}"
                    if page_key not in st.session_state:
                        st.session_state[page_key] = 1
                
                    # 페이지 선택
                    col_p1, col_p2, col_p3 = st.columns([1, 2, 1])
                    with col_p1:
                        if st.button("◀ 이전", key=f"prev_{mk}", disabled=(st.session_state[page_key] <= 1)):
                            st.session_state[page_key] -= 1
                            st.rerun(scope="fragment")
                    with col_p2:
                        st.markdown(f"<div style='text-align: center; padding: 8px;'>페이지 {st.session_state[page_key]} / {total_pages}</div>", unsafe_allow_html=True)
                    with col_p3:
                        if st.button("다음 ▶", key=f"next_{mk}", disabled=(st.session_state[page_key] >= total_pages)):
                            st.session_state[page_key] += 1
                            st.rerun(scope="fragment")
                
                    # 현재 페이지 항목
                    start_idx = (st.session_state[page_key] - 1) * items_per_page
                    end_idx = min(start_idx + items_per_page, len(all_items))
                    page_items = all_items[start_idx:end_idx]
                
                    st.markdown("---")
                    st.markdown(f"### 📋 {start_idx + 1} ~ {end_idx} 번째 항목")
                
                    # 직전 저장 결과 안내 (전체 재실행 후에도 보이도록 세션에 담아둠)
                    _msg = st.session_state.pop("manual_saved_msg", None)
                    if _msg:
                        st.success(_msg)

                    # 일괄 입력 폼
                    with st.form(key=f"form_{mk}_{st.session_state[page_key]}"):
                        # 헤더
                        col_h0, col_h1, col_h2, col_h3, col_h4, col_h5 = st.columns([1.3, 2, 2, 1, 1.5, 1])
                        with col_h0:
                            st.markdown("**대공종**")
                        with col_h1:
                            st.markdown("**항목명**")
                        with col_h2:
                            st.markdown("**규격**")
                        with col_h3:
                            st.markdown("**수량**")
                        with col_h4:
                            st.markdown("**1일 작업량**")
                        with col_h5:
                            st.markdown("**단위**")
                    
                        st.markdown("---")
                    
                        # 입력 폼
                        form_inputs = {}
                        for i, item in enumerate(page_items):
                            manual_key = item["manual_key"]
                        
                            # 기존 값
                            existing_val = 0.0
                            existing_unit = item.get('unit', '') + "/일"
                            if manual_key in st.session_state["manual_rates"]:
                                existing_val = st.session_state["manual_rates"][manual_key].get("daily", 0)
                                existing_unit = st.session_state["manual_rates"][manual_key].get("unit", existing_unit)
                        
                            col0, col1, col2, col3, col4, col5 = st.columns([1.3, 2, 2, 1, 1.5, 1])
                            with col0:
                                _cat = item.get("category", "")
                                if not _sel_major_manual or _cat in _sel_major_manual:
                                    st.markdown(f"🎯 {_cat}")
                                else:
                                    st.markdown(f"⚪ {_cat}")
                            with col1:
                                st.text(item["name"])
                            with col2:
                                st.text(item.get("spec", ""))
                            with col3:
                                st.text(f"{item.get('qty', 0):,.1f}")
                            with col4:
                                daily = st.number_input(
                                    "daily",
                                    min_value=0.0,
                                    value=float(existing_val),
                                    step=0.1,
                                    key=f"in_{mk}_{start_idx + i}",
                                    label_visibility="collapsed"
                                )
                            with col5:
                                unit_in = st.text_input(
                                    "unit",
                                    value=existing_unit,
                                    key=f"un_{mk}_{start_idx + i}",
                                    label_visibility="collapsed"
                                )
                        
                            form_inputs[manual_key] = {"daily": daily, "unit": unit_in}
                    
                        st.markdown("---")
                    
                        # 일괄 저장 버튼
                        submitted = st.form_submit_button("💾 이 페이지 일괄 저장", width="stretch", type="primary")
                    
                        if submitted:
                            saved = 0
                            for mk_key, vals in form_inputs.items():
                                if vals["daily"] > 0:
                                    st.session_state["manual_rates"][mk_key] = vals
                                    saved += 1
                                else:
                                    # 0으로 지우면 기존 수동입력도 해제
                                    st.session_state["manual_rates"].pop(mk_key, None)
                            st.session_state["manual_saved_msg"] = f"✅ {saved}개 항목 저장 완료! 결과표에 반영되었습니다."
                            # scope="fragment"로 재실행하면 이 폼만 다시 그려져
                            # 본문 결과표(작업일수·공기)가 갱신되지 않아 "반응 없음"처럼 보인다.
                            # 저장은 전체 계산에 영향을 주므로 앱 전체를 재실행한다.
                            st.rerun()
            
                # 각 sub_tab에서 fragment 함수 호출
                for sub_tab, mk in zip(sub_tabs, sub_tab_keys):
                    with sub_tab:
                        render_manual_input_page(mk, group_data[mk])

# ══════════════════════════════════════════════════════════════
# TAB 7: 사업 전체 공기 (토목 + 건축 + 조경)
# ══════════════════════════════════════════════════════════════
# 공사 순서: 토목 → 건축(조경은 건축과 병행).
# 기계·전기는 앱에서 뺀다(사용자 기준 2026-10-16): 공기 검토에서 기계·전기는 설치만 보는데,
# 사전 제작 후 토목·건축 진행 중에 설치돼 총 공사기간을 지배하지 않는다.
# 관로사업은 건축이 없으므로 건축 파일을 올리지 않으면 그 단계가 자동으로 빠진다.
_DISC_SPECS = [
    ("건축", "🏛️ 건축 — 토목 후 착수", "seq", True,
     "토목과 함께 공기를 지배하는 분야라 기본으로 반영합니다."),
    ("조경", "🌳 조경 — 건축과 병행", "unit_parallel", False,
     "뒤따라가는 분야라 기본 미반영입니다."),
]

with tab7:
    st.subheader("🏢 사업 전체 공기")
    st.caption(
        "분야별 내역서를 올리면 분야별 작업일수를 산정하고, 공사 순서로 이어 사업 전체 순작업일수를 계산합니다. "
        "토목은 '엑셀 내역서 인식' 탭의 결과를 그대로 씁니다. "
        "기본 반영 분야는 **토목·건축**이고, 조경은 계산해서 보여 주되 공기에서는 뺍니다. "
        "기계·전기는 설치만 검토하며 토목·건축 진행 중에 설치돼 공기를 지배하지 않으므로 다루지 않습니다."
    )
    if not HAS_DISCIPLINE:
        st.error("discipline_parser.py를 불러오지 못했습니다.")
    else:
        _civil_days = int(st.session_state.get("total_work_days", 0) or 0)
        if _civil_days > 0:
            st.info(f"🏗️ 토목 순작업일수: **{_civil_days}일** (엑셀 내역서 인식 탭 결과)")
        else:
            st.warning("토목 내역서를 먼저 올리면 전체 공기에 반영됩니다. 지금은 분야별 작업일수만 계산합니다.")

        # 실무 기준 공기(사용자 제공): 처리시설 규모별 표준 범위. 산정 결과가 현실적인지
        # 대조하고, 목표 공기를 정해 분야별 조수를 역산하는 출발점으로 쓴다.
        _SCALE_GUIDE = [
            (500, "소규모 (500㎥/일 이하)", 24, 36),
            (3000, "중규모 (500~3,000㎥/일)", 24, 36),
            (10000, "중대규모 (3,000~10,000㎥/일)", 36, 48),
            (10 ** 9, "대규모 (10,000㎥/일 이상)", 48, 60),
        ]

        def _scale_band(cap_q):
            for _lim, _nm, _lo, _hi in _SCALE_GUIDE:
                if cap_q <= _lim:
                    return _nm, _lo, _hi
            return _SCALE_GUIDE[-1][1], _SCALE_GUIDE[-1][2], _SCALE_GUIDE[-1][3]

        _tm_pend = st.session_state.pop("proj_target_months_apply", None)
        if _tm_pend is not None:
            st.session_state["proj_target_months"] = float(_tm_pend)
        with st.expander("🎯 목표 공기 — 시설 규모 기준", expanded=False):
            st.caption("처리시설 실무 공기: 소규모·중규모는 2~3년(소규모도 최소 24개월), 대규모(1만㎥/일)는 4~5년. "
                       "처리용량을 넣으면 그 범위를 제안하고, 목표 공기를 정하면 아래 '공정 연결'에서 "
                       "분야별 조수를 역산합니다.")
            _s1, _s2 = st.columns(2)
            with _s1:
                _cap_q = int(st.number_input(
                    "처리용량 (㎥/일, 0 = 미입력)", min_value=0, max_value=10 ** 7, value=0,
                    step=100, key="plant_capacity"))
            with _s2:
                # 규모 버튼이 세션에 값을 넣으므로 value= 없이 기본값만 seed 한다
                st.session_state.setdefault("proj_target_months", 0.0)
                _tm = float(st.number_input(
                    "목표 전체 공기 (개월, 착공~준공)", min_value=0.0, max_value=240.0,
                    step=1.0, key="proj_target_months",
                    help="0이면 목표 대조를 하지 않습니다."))
            if _cap_q > 0:
                _nm, _lo, _hi = _scale_band(_cap_q)
                st.info(f"📏 {_nm} → 실무 표준 공기 **{_lo}~{_hi}개월** "
                        f"({_lo / 12:.1f}~{_hi / 12:.1f}년)")
                _b1, _b2 = st.columns(2)
                if _b1.button(f"목표를 {_lo}개월(빠른 쪽)로", width="stretch", key="tm_lo"):
                    st.session_state["proj_target_months_apply"] = float(_lo)
                    rerun_after_render()
                if _b2.button(f"목표를 {_hi}개월(여유 쪽)로", width="stretch", key="tm_hi"):
                    st.session_state["proj_target_months_apply"] = float(_hi)
                    rerun_after_render()

        # 목표 공기에 맞춰 계산한 분야별 목표 일수(아래 '공정 연결'의 버튼이 넣어 준다)
        _pend_tgt = st.session_state.pop("disc_target_pending", None) or {}

        # 공종마다 동시에 붙일 수 있는 조수는 작업 성격이 정한다. 공종을 하나하나 지정하지
        # 않도록 유형을 자동 분류하고, 사용자는 유형 4개의 상한만 조정한다.
        _CAP_HELP = {
            "면 작업": "가설·토공·철근콘크리트·마감 등 구역을 나눠 동시 투입하기 쉬운 작업",
            "선 작업": "배관·케이블·트레이 등 구간을 나눌 수 있으나 간섭이 있는 작업",
            "설비 단위": "기자재·수배전반·계측처럼 설비 하나에 여러 조를 붙이기 어려운 작업",
            "장비 의존": "양중·항타 등 장비 대수가 조수를 제한하는 작업",
        }
        with st.expander("⚙️ 동시 투입 조수 상한 (공종 유형별 · 임시값)", expanded=False):
            st.warning("⚠️ 기본값(면 작업 4 · 선 작업 3 · 설비 단위 1 · 장비 의존 2조)은 **실무 근거가 없는 "
                       "임시값**입니다. 회사·현장 기준으로 바꿔 쓰세요. 역산 결과는 이 상한에 크게 좌우됩니다.")
            st.caption("공종명·주직종으로 유형을 자동 분류합니다. 상한은 '한 동(설비)의 한 공종'에 "
                       "동시에 붙일 수 있는 조수이며, 분류 결과는 각 분야의 공종 표에서 볼 수 있습니다.")
            _caps = {}
            _cap_cols = st.columns(len(dp.CREW_TYPES))
            for _i, _t in enumerate(dp.CREW_TYPES):
                _caps[_t] = int(_cap_cols[_i].number_input(
                    _t, min_value=1, max_value=20, value=int(dp.DEFAULT_CAPS[_t]), step=1,
                    key=f"crew_cap_{_t}", help=_CAP_HELP.get(_t, ""),
                ))

        st.caption("ℹ️ 분야의 **1조 = 표준품셈 구성원**이고 1일 작업량은 그 구성원이 하루에 하는 양입니다(토목과 "
                   "같은 기준). 항목마다 ① 가이드라인 부록4 1일 작업량(조건이 맞을 때) → ② 품셈 작업조 → ③ 일위대가 "
                   "직종별 인수 비율 그대로의 구성원 순으로 정합니다. 직종별 인수 없이 노무비만 있는 항목은 구성원을 알 수 "
                   "없어 1인 기준이며 근거에 '구성원 미확인'으로 표시됩니다 — 수동입력으로 바로잡으세요.")
        _disc_res = {}
        for _dc, _label, _mode, _use_def, _hint in _DISC_SPECS:
            with st.expander(_label, expanded=False):
                st.caption(_hint)
                _ups = st.file_uploader(
                    f"{_dc} 내역서 (.xlsx, 여러 개 가능)", type=["xlsx"],
                    accept_multiple_files=True, key=f"disc_up_{_dc}",
                )
                _cc1, _cc2 = st.columns([1.4, 1])
                _mode_now = _mode
                with _cc1:
                    if _mode == "seq":
                        _mode_now = "unit_parallel" if st.checkbox(
                            "동(棟)을 동시 시공", value=False, key=f"disc_par_{_dc}",
                            help="기본은 순차(동을 하나씩 짓는 것으로 보고 동별 일수를 더함 — 사용자 기준). "
                                 "켜면 동을 동시에 짓는 것으로 보고 가장 긴 동이 공기가 됩니다.",
                        ) else "seq"
                with _cc2:
                    _use = st.checkbox(
                        "공기에 반영", value=bool(_use_def), key=f"disc_use_{_dc}",
                        help="끄면 작업일수는 계산해서 보여 주되 전체 공기에는 넣지 않습니다.",
                    )
                _rslot = (st.session_state.get("_restored_files") or {})
                if _ups:
                    _rslot.pop(f"disc_{_dc}", None)
                elif _rslot.get(f"disc_{_dc}"):
                    _ups = [sstore.MemFile(n, b) for n, b in _rslot[f"disc_{_dc}"]]
                    st.caption("💾 저장된 작업의 내역서: " + ", ".join(u.name for u in _ups))
                _fcd = st.session_state.setdefault("_files_current", {})
                if _ups:
                    _fcd[f"disc_{_dc}"] = [(u.name, u.getvalue()) for u in _ups]
                else:
                    _fcd.pop(f"disc_{_dc}", None)
                _items = []
                for _uf in _ups or []:
                    _r = parse_discipline_cached(_uf.getvalue(), _dc)
                    if not _r.get("ok"):
                        st.warning(f"⚠️ {_uf.name}: '공종별내역서'+'일위대가' 양식이 아닙니다 "
                                   f"(시트: {', '.join(_r.get('sheets', [])[:6])})")
                        continue
                    _items.extend(_r["items"])
                    st.caption(f"✅ {_uf.name} — 항목 {len(_r['items'])}개 · "
                               f"기준 노임 {_r['base_wage']:,.0f}원")
                if _items:
                    # 토목처럼 사용자가 고친 값 — 항목 1조 1일작업량·제외, 공종 조수 직접 지정
                    _adj = st.session_state.setdefault(f"disc_adj_{_dc}", {})
                    _adj.setdefault("rates", {})
                    _adj.setdefault("excl", set())
                    _adj.setdefault("pkg", {})
                    _items_raw = _items
                    _items = dp.apply_adjust(_items_raw, _adj["rates"], _adj["excl"])
                    if _dc in _pend_tgt:       # 목표 공기에서 역산한 값 주입(위젯 생성 전)
                        st.session_state[f"disc_how_{_dc}"] = "목표 일수로 역산"
                        st.session_state[f"disc_tgt_{_dc}"] = int(_pend_tgt[_dc])
                    # 1조 기준 단위(동·설비)별 일수 — 배분의 출발점이자 편집표의 기준값
                    _u_base = dp.discipline_days(_items, _mode_now, crews=1)["per_unit"]
                    _nu = max(1, len(_u_base))
                    _h1, _h2 = st.columns([1.2, 1])
                    with _h1:
                        _how = st.radio(
                            "투입조수 정하기", ["총 조수 직접", "목표 일수로 역산"],
                            horizontal=True, key=f"disc_how_{_dc}",
                            help="총 조수는 경험값으로 직접 넣고, 동·설비별 배분만 앱이 물량 비례로 "
                                 "나눕니다. '목표 일수로 역산'은 목표를 맞추는 데 필요한 조수를 계산합니다.",
                        )
                    _tgt = 0
                    with _h2:
                        if _how.startswith("목표"):
                            st.session_state.setdefault(f"disc_tgt_{_dc}", 365)
                            _tgt = int(st.number_input(
                                "목표 작업일수(이 분야)", min_value=1, max_value=20000,
                                step=10, key=f"disc_tgt_{_dc}"))
                            _pl = dp.plan_crews(_items, _mode_now, caps=_caps, target_days=_tgt)
                        else:
                            _ck = f"disc_tc_{_dc}"
                            # 단위 수가 바뀌면(파일 교체) 저장된 값이 최소값보다 작아질 수 있다
                            if int(st.session_state.get(_ck) or 0) < _nu:
                                st.session_state[_ck] = _nu
                            _pl = dp.plan_crews(
                                _items, _mode_now, caps=_caps,
                                total_crews=int(st.number_input(
                                    "총 투입 조수", min_value=_nu, max_value=_nu * 30,
                                    step=1, key=_ck,
                                    help=f"동·설비가 {_nu}개라 단위당 1조씩 최소 {_nu}조입니다.")))
                    _rec = _pl["crew_by_unit"]
                    _ed_rows = [{"동·설비": _u, "1조 기준(일)": _d,
                                 "배분 조수": int(_rec.get(_u, 1)), "적용 조수": int(_rec.get(_u, 1))}
                                for _u, _d in sorted(_u_base.items(), key=lambda x: -x[1])]
                    _sig = f"{_mode_now}|{_pl['total_crews']}|{sorted(_caps.items())}|{len(_items)}|{_nu}"
                    _ed = st.data_editor(
                        pd.DataFrame(_ed_rows), hide_index=True, width="stretch",
                        key=f"disc_ed_{_dc}_{abs(hash(_sig))}",
                        column_config={"적용 조수": st.column_config.NumberColumn(
                            min_value=1, max_value=99, step=1, help="현장 여건에 맞게 직접 고치세요")},
                        disabled=["동·설비", "1조 기준(일)", "배분 조수"],
                    )
                    _cbu = {_r["동·설비"]: max(1, int(_r["적용 조수"] or 1)) for _, _r in _ed.iterrows()}
                    _pkg_fix = {k: int(v) for k, v in _adj["pkg"].items() if v}
                    _res = dp.discipline_days(_items, _mode_now, crew_by_unit=_cbu, caps=_caps,
                                              crew_by_pkg=_pkg_fix)
                    _applied = sum(_cbu.values())
                    _disc_res[_dc] = {"total": _res["total"], "res": _res, "n": len(_items),
                                      "use": bool(_use), "crews": _applied, "mode": _mode_now,
                                      "items": _items}
                    _work = [i for i in _items if i["days1"] > 0]
                    _n_adj = len(_adj["rates"]) + len(_adj["excl"]) + len(_pkg_fix)
                    st.metric(f"{_dc} 작업일수" + ("" if _use else " (공기 미반영)"),
                              f"{_res['total']}일",
                              delta=f"총 {_applied}조 · 공기 대상 {len(_work)}개 / 전체 {len(_items)}개 항목"
                                    + (f" · 사용자 조정 {_n_adj}건" if _n_adj else ""),
                              delta_color="off")
                    if not _tgt and _pl["total_crews"] < int(st.session_state.get(f"disc_tc_{_dc}", 0) or 0):
                        st.caption(f"ℹ️ 유형별 상한 때문에 {_pl['total_crews']}조만 쓰였습니다 — "
                                   "더 넣어도 줄지 않습니다.")
                    if _tgt and _pl["total_days"] > _tgt:
                        st.error(f"🔴 상한까지 넣어도 목표({_tgt}일)보다 {_pl['total_days'] - _tgt}일 깁니다 "
                                 f"({_pl['total_days']}일) — 목표가 무리일 수 있습니다. 상한이 현장 기준보다 "
                                 "낮은지 확인하세요.")
                    elif _tgt:
                        # 단위 안 모든 공종이 상한에 닿았다 = 더 넣을 수 없을 만큼 빠듯하다
                        _full = [_u for _u, _c in _rec.items()
                                 if _c > 1 and _c >= max((p["cap"] for p in _pl["packages"]
                                                          if p["unit_name"] == _u), default=99)]
                        if _full:
                            st.warning(f"⚠️ 상한까지 채워야 목표에 맞습니다: {', '.join(_full[:4])} — "
                                       "목표가 빠듯합니다. 현장에서 가능한 조수인지 확인하세요.")
                    _pk_sorted = sorted(_res["packages"], key=lambda x: -x["days"])
                    _pk_keys = [dp.package_key(p["discipline"], p["unit_name"], p["group"]) for p in _pk_sorted]
                    _pk_rows = [{
                        "설비·동": p["unit_name"], "공종": p["group"], "유형": p["type"],
                        "상한": p["cap"], "조수": p["crews"], "항목수": p["n_items"],
                        "주 직종": p["lead_trade"], "작업량(조·일)": p["workload"], "일수": p["days"],
                        "조수 지정": int(_pkg_fix.get(_k, 0)),
                    } for p, _k in zip(_pk_sorted, _pk_keys)]
                    with st.form(f"disc_pkg_form_{_dc}", border=False):
                        _pk_ed = st.data_editor(
                            pd.DataFrame(_pk_rows), hide_index=True, width="stretch",
                            key=f"disc_pkg_ed_{_dc}_{zlib.crc32('|'.join(_pk_keys).encode('utf-8'))}",
                            disabled=[c for c in _pk_rows[0] if c != "조수 지정"] if _pk_rows else True,
                            column_config={"조수 지정": st.column_config.NumberColumn(
                                min_value=0, max_value=99, step=1,
                                help="이 공종만 조수를 직접 정합니다(0 = 동별 조수·상한을 따름). "
                                     "지정값은 유형 상한보다 우선합니다.")})
                        if st.form_submit_button("🔄 공종 조수 지정 반영"):
                            _new = {}
                            for _k, (_, _r) in zip(_pk_keys, _pk_ed.iterrows()):
                                _v = int(_r["조수 지정"] or 0)
                                if _v > 0:
                                    _new[_k] = _v
                            # 표에 없는(일수 0이 된) 공종의 지정값은 그대로 둔다
                            _adj["pkg"] = {**{k: v for k, v in _adj["pkg"].items() if k not in _pk_keys},
                                           **_new}
                            st.rerun()
                    if _tgt and _pkg_fix:
                        st.caption("ℹ️ '목표 일수로 역산'은 동별 조수만 역산합니다 — 조수를 직접 지정한 "
                                   "공종은 지정값 그대로 계산됩니다.")
                    with st.expander(
                            f"✏️ 항목별 1일작업량 수정·제외 (토목과 같은 방식)"
                            + (f" — 조정 {len(_adj['rates']) + len(_adj['excl'])}건"
                               if _adj["rates"] or _adj["excl"] else ""),
                            expanded=bool(_adj["rates"] or _adj["excl"])):
                        st.caption("1조(표준품셈 구성원)가 하루에 하는 양을 직접 고치거나, 공기에 영향이 없는 "
                                   "항목을 뺍니다. 같은 항목이 여러 동에 있으면 함께 바뀝니다. "
                                   "고친 값은 가장 먼저 적용되고(수동입력), 0을 넣으면 산정값으로 돌아갑니다.")
                        _sm_raw = {a["key"]: a for a in dp.item_summary(_items_raw)}
                        _sm_now = {a["key"]: a for a in dp.item_summary(_items)}
                        _keys = list(_sm_raw)
                        _rows = [{
                            "항목": _sm_raw[k]["name"], "규격": _sm_raw[k]["spec"], "단위": _sm_raw[k]["unit"],
                            "동 수": _sm_raw[k]["n_units"], "총 수량": round(_sm_raw[k]["qty"], 2),
                            "산정 1일작업량(1조)": round(_sm_raw[k]["daily"], 3),
                            "1일작업량 수정": float(_adj["rates"].get(k, 0.0)),
                            "제외": k in _adj["excl"],
                            "1조 일수": round(_sm_now.get(k, {}).get("days1", 0.0), 1),
                            "근거": _sm_raw[k]["basis"],
                        } for k in _keys]
                        if _rows:
                            with st.form(f"disc_item_form_{_dc}", border=False):
                                _it_ed = st.data_editor(
                                    pd.DataFrame(_rows), hide_index=True, width="stretch",
                                    key=f"disc_item_ed_{_dc}_{zlib.crc32('|'.join(_keys).encode('utf-8'))}",
                                    disabled=[c for c in _rows[0] if c not in ("1일작업량 수정", "제외")],
                                    column_config={
                                        "1일작업량 수정": st.column_config.NumberColumn(
                                            min_value=0.0, step=0.1, format="%.3f",
                                            help="1조가 하루에 하는 양(단위/일). 0이면 산정값을 씁니다."),
                                        "제외": st.column_config.CheckboxColumn(
                                            help="체크하면 공기 계산에서 뺍니다(병행·공기 무관 항목)."),
                                    })
                                _fb1, _fb2 = st.columns([1, 1])
                                _go = _fb1.form_submit_button("🔄 수정 반영", type="primary")
                                _clr = _fb2.form_submit_button("↩️ 조정 모두 지우기")
                            if _go:
                                _rt, _ex = {}, set()
                                for k, (_, _r) in zip(_keys, _it_ed.iterrows()):
                                    _v = float(_r["1일작업량 수정"] or 0.0)
                                    if _v > 0:
                                        _rt[k] = _v
                                    if bool(_r["제외"]):
                                        _ex.add(k)
                                _adj["rates"], _adj["excl"] = _rt, _ex
                                st.rerun()
                            if _clr:
                                _adj["rates"], _adj["excl"], _adj["pkg"] = {}, set(), {}
                                st.rerun()
                    if st.toggle("🔎 항목별 1조 산정 근거", key=f"disc_basis_{_dc}",
                                 help="1조 = 작업조. 가이드라인 부록4 → 품셈 작업조 → 인수 비율 편성 순으로 정합니다."):
                        st.dataframe(pd.DataFrame([{
                            "설비·동": i["unit_name"], "공종": i["group"], "항목": i["name"], "규격": i["spec"],
                            "단위": i["unit"], "수량": i["qty"], "1조 일수": round(i["days1"], 1),
                            "근거": i["basis"],
                        } for i in sorted(_work, key=lambda x: -x["days1"])]), hide_index=True, width="stretch")

        st.session_state["project_disc_res"] = _disc_res
        st.markdown("---")
        st.markdown("### 🔗 공정 연결")
        def _disc_days(_name):
            """'공기에 반영'을 끈 분야는 0일로 본다(계산·표시는 그대로 유지)."""
            _r = _disc_res.get(_name) or {}
            return _r.get("total", 0) if _r.get("use", True) else 0

        _arch = _disc_days("건축")
        _land = _disc_days("조경")
        _off = [(_d, _r.get("total", 0)) for _d, _r in _disc_res.items()
                if not _r.get("use", True)]
        if _off:
            st.caption("🚫 공기 미반영: " + ", ".join(f"{_d} {_t}일" for _d, _t in _off)
                       + " — 공기를 좌우하는 경우 각 분야에서 '공기에 반영'을 켜세요.")
        # 건축은 토목 구조물공이 끝나면 착수한다(되메우기·포장 등 나머지 토목과 병행 — 사용자 기준).
        # 조경은 토목 완료 후. 구조물공 완료 시점은 예정공정표와 같은 배치(schedule_plan)에서 얻는다.
        _struct_end = _civil_days
        if _civil_days:
            _cplan = civil_schedule_plan()
            if _cplan["bars"] and abs(_cplan["civil_days"] - _civil_days) <= 1:
                _struct_end = min(_civil_days, int(round(_cplan["struct_end"])))
        _total = sp.project_days(_civil_days, _struct_end, _arch, _land)
        _after_civil = _total - _civil_days

        # 예정공정표 탭이 분야 막대를 그릴 수 있게 반영 분야의 동·공종별 일수와 착수 시점을 남긴다.
        # 착수 시점은 토목 완료 후 경과 순작업일수(전기는 선행 분야 완료 후). 예정공정표 탭이 이 탭보다
        # 먼저 실행되므로 다음 실행부터 반영된다(위젯을 건드리면 곧바로 다시 실행된다).
        # 착수 시점 = 본공사 시작부터 센 순작업일수(건축은 구조물공 완료, 조경은 토목 완료)
        _sched_start = {"건축": _struct_end, "조경": _civil_days}
        st.session_state["project_sched"] = {
            "civil_days": _civil_days,
            "struct_end": _struct_end,
            "total": _total,
            "disciplines": [
                {"name": _d, "mode": _r.get("mode", "unit_parallel"),
                 "start": _sched_start.get(_d, 0), "total": int(_r["total"]),
                 "packages": [{"unit": _p["unit_name"], "group": _p["group"], "days": int(_p["days"]),
                               "crews": int(_p["crews"])}
                              for _p in _r["res"]["packages"] if _p["days"] > 0]}
                for _d, _r in _disc_res.items() if _r.get("use", True) and _r.get("total", 0) > 0
            ],
        }

        # 토목 이후 병행 구간(건축·조경)은 조가 동시에 들어간다 — 인력 총량 점검
        _par_crews = sum(int((_disc_res.get(_d) or {}).get("crews", 0))
                         for _d in ("건축", "조경")
                         if (_disc_res.get(_d) or {}).get("use", True))
        if _par_crews:
            _lim = int(st.number_input(
                "현장 동시 최대 조수 (0 = 제한 없음)", min_value=0, max_value=999, value=0, step=1,
                key="site_crew_limit",
                help="토목 이후 병행 구간에 동시에 들어가는 조수 합계를 점검합니다. "
                     "1조 = 표준품셈 구성원(여러 명)이므로 인원이 아니라 조 단위입니다."))
            _msg = f"👷 토목 이후 병행 구간 동시 투입 조수: **{_par_crews}조**"
            if _lim and _par_crews > _lim:
                st.warning(_msg + f" — 현장 상한 {_lim}조를 넘습니다. 분야별 조수를 줄이거나 "
                                  "목표 공기를 늘려야 합니다.")
            else:
                st.caption(_msg)

        if not any((_arch, _land)):
            if _disc_res:
                st.info("올린 분야가 모두 '공기 미반영'입니다 — 토목만 전체 공기에 들어갑니다.")
            else:
                st.info("분야별 내역서를 올리면 공정 연결과 전체 공기가 계산됩니다.")
        else:
            _stage_rows = []
            _c_end = _civil_days
            if _civil_days:
                _stage_rows.append({"단계": "🏗️ 토목", "작업일수": _civil_days,
                                    "시작(일차)": 1, "종료(일차)": _c_end, "선행": "-"})
            if _arch:
                _stage_rows.append({"단계": "🏛️ 건축", "작업일수": _arch,
                                    "시작(일차)": _struct_end + 1, "종료(일차)": _struct_end + _arch,
                                    "선행": "토목 구조물공 완료 후"})
            if _land:
                _stage_rows.append({"단계": "🌳 조경", "작업일수": _land,
                                    "시작(일차)": _c_end + 1, "종료(일차)": _c_end + _land,
                                    "선행": "토목 후 · 건축과 병행"})
            _stage_disc = {"🏛️ 건축": "건축", "🌳 조경": "조경"}
            for _sr in _stage_rows:
                _d = _stage_disc.get(_sr["단계"])
                _sr["투입조수(가정)"] = (f"{(_disc_res.get(_d) or {}).get('crews', 0)}조" if _d
                                     else "공기산정 탭 설정")
            st.dataframe(pd.DataFrame(_stage_rows), hide_index=True, width="stretch")
            st.caption("투입조수는 경험에 따른 **가정값**입니다. 결과를 보고·제출할 때 이 가정을 함께 밝히세요.")
            st.session_state["disc_crew_summary"] = " · ".join(
                f"{_d} {(_r or {}).get('crews', 0)}조" for _d, _r in _disc_res.items()
                if (_r or {}).get("use", True))

            _m1, _m2 = st.columns(2)
            _m1.metric("사업 전체 순작업일수", f"{_total}일",
                       delta=f"토목 {_civil_days} + 이후 {_after_civil}", delta_color="off")
            _m2.metric("토목만", f"{_civil_days}일")
            st.caption("건축은 토목 구조물공이 끝나면 착수하고(되메우기·포장 등 나머지 토목과 병행), "
                       f"조경은 토목 완료 후 착수합니다 — 건축 착수 {_struct_end + 1}일차. "
                       "분야별 '공기에 반영'을 끄면 그 분야는 이 연결에서 빠집니다. "
                       "비작업일수·준비·시운전 기간은 '비작업일수 계산기'에서 더해집니다.")
            # ── 목표 공기 대조 및 분야별 조수 역산 ─────────────────────────────
            _wr_t = st.session_state.get("weather_result")
            _tm_v = float(st.session_state.get("proj_target_months", 0) or 0)
            if _tm_v > 0:
                if _wr_t:
                    _tgt_days, _tspan, _tnw = target_work_days_from_months(_wr_t, _tm_v)
                    _now_m = months_for_work_days(_wr_t, _total)
                else:
                    _tgt_days = int(_tm_v * 21)     # 비작업일수 미계산 — 월 21일 작업 가정
                    _now_m = round(_total / 21.0, 1)
                    st.caption("ℹ️ 비작업일수를 아직 계산하지 않아 월 21일 작업으로 어림했습니다.")
                _q1, _q2 = st.columns(2)
                _q1.metric("목표 순작업일수", f"{_tgt_days}일", delta=f"목표 {_tm_v:g}개월",
                           delta_color="off")
                _q2.metric("산정 공기(환산)", f"{_now_m:g}개월",
                           delta=f"목표 대비 {_now_m - _tm_v:+.1f}개월",
                           delta_color="inverse")
                _avail = _tgt_days - _civil_days
                if _tgt_days <= 0:
                    st.error("목표 공기가 준비·시운전 기간보다 짧습니다.")
                elif _avail <= 0:
                    st.error(f"토목({_civil_days}일)만으로 목표({_tgt_days}일)를 넘습니다 — "
                             f"'공기산정' 탭의 투입조수 역산으로 토목을 {_civil_days - _tgt_days + 1}일 "
                             "이상 줄여야 합니다.")
                else:
                    # 건축은 구조물공 완료부터, 조경은 토목 완료부터 목표까지 쓸 수 있다
                    _from = {"건축": _struct_end, "조경": _civil_days}
                    _tg = {_d: _tgt_days - _from[_d] for _d in ("건축", "조경")
                           if (_disc_res.get(_d) or {}).get("use", True) and _disc_res.get(_d)}
                    _tg = {_k: int(_v) for _k, _v in _tg.items() if _disc_res.get(_k) and _v > 0}
                    st.caption("분야별 허용 일수(목표 " + f"{_tgt_days}일 기준): "
                               + " · ".join(f"{_k} {_v}일" for _k, _v in _tg.items()))
                    if _tg and st.button("👷 목표 공기에 맞춰 분야별 필요 조수 역산",
                                         width="stretch", key="apply_disc_targets"):
                        st.session_state["disc_target_pending"] = _tg
                        st.rerun()

            if st.button(f"📥 전체 순작업일수({_total}일)를 비작업일수 계산기에 적용", type="primary",
                         width="stretch", key="apply_project_work_days"):
                # 순작업일수 위젯은 이 탭보다 먼저 만들어져 직접 대입할 수 없다.
                # 대기값으로 넘기고 다시 실행하면 비작업일수 탭이 위젯 생성 전에 반영한다.
                st.session_state["project_work_days_apply"] = int(_total)
                st.rerun()


# ══════════════════════════════════════════════════════════════
# TAB 8: 보고서·부록 — 공사기간 산정 부록 엑셀(수식 포함)
# ══════════════════════════════════════════════════════════════
with tab8:
    st.subheader("📑 공사기간 산정 보고서·부록")
    st.caption("앱의 산정 결과로 발주처 제출용 부록 엑셀을 만듭니다. 작업일수·소계·비작업일수는 수식이라 "
               "받는 쪽에서 조수나 1일 작업량을 고치면 다시 계산됩니다.")
    _wr8 = st.session_state.get("weather_result")
    if not st.session_state.get("work_result"):
        st.warning("먼저 '엑셀 내역서 인식' 탭에서 토목 내역서를 올려 주세요.")
    elif not _wr8:
        st.warning("먼저 '비작업일수 계산기'에서 '비작업일수 계산'을 눌러 주세요.")
    else:
        try:
            import report_excel as _rx
            _ps8 = st.session_state.get("project_sched") or {}
            if _ps8.get("disciplines") and st.session_state.get("_proj_applied_days") != int(_wr8.get("work_days", 0)):
                st.warning("사업 전체 공기 탭의 분야가 있는데, 비작업일수 계산기에 사업 전체 순작업일수를 적용하지 "
                           "않았습니다. 부록의 작업일수(토목+분야)와 비작업일수 구간이 맞지 않으니 그 탭의 "
                           "'전체 순작업일수 적용' 후 '비작업일수 계산'을 다시 누르세요.")
            _c1, _c2 = st.columns([2, 1])
            with _c1:
                _title8 = st.text_input("사업명", value=st.session_state.get("sched_project_name", ""),
                                        key="report_title", placeholder="예) 영해 공공하수처리시설 증설사업")
            with _c2:
                _prep_opts = [n for n, _ in _rx.PREP_GUIDE]
                _pd8 = int(_wr8.get("prep_days", 0) or 0)
                # 상하수도 사업이라 '상수도공사'(60일)를 기본으로 둔다 — 준비기간 설정은 개월 단위라
                # 61일처럼 표 값과 딱 맞지 않아 값으로 고르면 엉뚱한 공종이 골라졌다
                _def = next(i for i, (n, _v) in enumerate(_rx.PREP_GUIDE) if n == "상수도공사")
                _prep_lbl8 = st.selectbox("준비기간 적용 공종(가이드라인 표)", _prep_opts, index=_def,
                                          key="report_prep_label")
            _data8, _warns8, _unm8 = report_data(_title8, _prep_lbl8)
            for _w in _warns8:
                st.warning(_w)
            if _unm8:
                with st.expander(f"⚠️ 1일 작업량을 찾지 못해 부록에서 빠지는 토목 항목 {len(_unm8)}개"):
                    st.caption("수동입력 관리 탭에서 1일 작업량을 넣으면 공기와 부록에 반영됩니다.")
                    st.write("\n".join(f"- {x}" for x in _unm8[:60]))
            _n_items = sum(len(l["items"]) for c in _data8["civil"]["cats"] for l in c["lines"])
            st.caption(f"토목 {len(_data8['civil']['cats'])}개 대공종·{_n_items}개 항목 · "
                       f"분야 {len(_data8['discs'])}개 · 비작업일수 {len(_data8['nonwork']['rows'])}개월")
            if st.button("📥 부록 엑셀 생성", type="primary", width="stretch", key="make_appendix"):
                _xb = _rx.build_appendix_xlsx(_data8)
                st.download_button(
                    "📥 공사기간 산정 부록 다운로드", data=BytesIO(_xb),
                    file_name=f"공사기간 산정 부록_{(_title8 or '사업').strip()}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch", key="dl_appendix",
                )
                st.success("✅ 부록 엑셀을 만들었습니다. 엑셀에서 열면 수식이 계산됩니다.")
            st.markdown("---")
            st.caption("보고서는 한글(hwpx)로 만듭니다. 산정 근거·주석은 고시 문구를 쓰고, 공사기간·비작업일수·"
                       "분야별 작업일수 표는 위 부록과 같은 값으로 채웁니다. 유사사업 비교표는 직접 작성하세요.")
            if st.button("📄 보고서(hwpx) 생성", type="primary", width="stretch", key="make_report_hwpx"):
                import report_hwpx as _rh
                _hb = _rh.build_report_hwpx(_data8)
                st.download_button(
                    "📄 공사기간 산정 검토 보고서 다운로드", data=BytesIO(_hb),
                    file_name=f"공사기간 산정 검토 보고서_{(_title8 or '사업').strip()}_{datetime.now().strftime('%Y%m%d')}.hwpx",
                    mime="application/hwp+zip", width="stretch", key="dl_report_hwpx",
                )
                st.success("✅ 보고서를 만들었습니다. 한글에서 열어 유사사업 비교표 등을 마저 작성하세요.")
        except Exception as _e8:
            st.error(f"부록 생성 준비 중 오류: {_e8}")
            import traceback as _tb8
            st.code(_tb8.format_exc())


# ══════════════════════════════════════════════════════════════
# 미뤄 둔 재실행 — 모든 탭의 위젯을 한 번 그린 뒤에 다시 실행한다(rerun_after_render 참고)
# ══════════════════════════════════════════════════════════════
try:
    sstore.autosave(st.session_state.get("_work_id", ""), sstore.collect(st.session_state),
                    st.session_state.get("_files_current") or {})
except OSError:
    pass                                   # 자동 저장 실패는 작업을 막지 않는다
if st.session_state.pop("_rerun_after_render", False):
    st.rerun()
