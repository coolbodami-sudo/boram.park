# -*- coding: utf-8 -*-
"""
STT_MASKING 자동화: 1차(NER) -> 2차(규칙/키워드) -> 3차(자체검증 샘플링+추가탐지) 단계별 순서 파일 생성

[Stage1]
- 원본 엑셀 -> (CALL_ID\tTEXT) input txt 생성 + map_tsv(CALL_ID/고객id/WHO/origin_text)
- masking.py 실행(실시간 stdout/stderr 스트리밍)
- masking result.csv + meta 조인 + SHA-256(솔트) 해시 + 집계통계 결합
- 01_stage1_*.xlsx 생성

[Stage2]
- (수작업)영문명: '영문명' 또는 '영문' 언급 시 행 전체 "영문명 삭제"
- (수작업)이메일: 이메일 관련 키워드 포함 시 행 전체 "이메일 삭제"
  * '다음' 키워드는 제외
- (참고) 건강질병 / (참고) 그외 민감: 키워드 엑셀 기반 부분 마스킹(키워드만)
  * 키워드구분 == ALWAYS 인 행만 사용
- LEN10(10자 이상) 1/0 태깅
- 02_stage2_*.xlsx 생성

[Stage3] (샘플(Y) 대상에만)
- CALL_ID 기준 파일별 샘플링: 기본 100개 CALL_ID
- 단, 샘플 100개 안에서 "추가탐지/추가마스킹 발생 케이스"가 20~30개가 되도록 CALL_ID를 구성
  - 추가탐지 후보 CALL_ID를 먼저 골라 탐지량 20~30 확보
  - 나머지 샘플은 추가탐지 0건 CALL_ID로 채움
- 자체검증(Y/N), 검증결과(적정), 추가조치(요약)
- 추가탐지 강화:
  * 한국 주소(엄격)
  * 숫자/번호: 문맥 기반(계좌/전화/주민/카드/생년월일/금액 등)
  * 한글 숫자열(공일공 이칠사 등) + 문맥(번호/앞자리/뒷자리/전화/계좌)
  * 한글 영문 스펠링(피에이/알에이/비오... 등) 시퀀스
- 03_stage3_*.xlsx 생성
"""

import argparse
import os
import sys
import re
import csv
import time
import glob
import hashlib
import subprocess
import random
from dataclasses import dataclass
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed
from threading import Thread
from queue import Queue, Empty

from tqdm import tqdm
import openpyxl

# ==========================
# (중요) 솔트 설정
# ==========================
SALT = "STT_MASKING_SALT_V1"
SALT_VERSION = "V1"

# ==========================
# 2단계 수작업 설정
# ==========================
MANUAL_ENG_COL = "(수작업)영문명"
MANUAL_EMAIL_COL = "(수작업)이메일"

REF_HEALTH_COL = "(참고) 건강질병"
REF_OTHER_SENSITIVE_COL = "(참고) 그외 민감"

REPLACE_TEXT_ENG = "영문명 삭제"
REPLACE_TEXT_EMAIL = "이메일 삭제"

PARTIAL_MASK_HEALTH = "<건강질병>"
PARTIAL_MASK_OTHER = "<민감>"

# (수작업) 영문명 트리거: '영문명' + '영문'
ENG_TRIGGERS_RAW = ["영문명", "영문"]

# (수작업) 이메일 트리거: '다음' 제외
EMAIL_KEYWORDS_RAW = [
    "이메일", "골뱅이", "네이버", "야후",
    "점컴", "닷컴", "점 컷", "점 컴", "닷 컴"
]

# ==========================
# 3단계 자체검증 설정
# ==========================
LEN10_COL = "10자 이상"              # 1/0
SELF_CHECK_COL = "자체검증"          # Y/N
SELF_RESULT_COL = "검증결과"         # 적정
SELF_ACTION_COL = "추가조치"         # 요약
STAGE3_CHANGED_COL = "3차_변경여부"  # 1/0

DEFAULT_SAMPLE_N = 100
DEFAULT_SAMPLE_SEED = 42

# Stage3에서 "추가 탐지/추가 마스킹"이 실제 발생하는 케이스 개수 목표(콜ID 단위)
TARGET_FINDINGS_MIN = 20
TARGET_FINDINGS_MAX = 30

TOKEN_DIGITS = "<숫자>"
TOKEN_ENGLISH = "<영문>"
TOKEN_ALNUM = "<영문숫자>"
TOKEN_ADDR = "<주소>"

# Stage3 추가조치 사유(리스크 기반)
# - risk: 잔존 시 위해 수준(상/중/하)
# - reason: 왜 조치했는지(업무/보호 목적)
# - residual: 미조치 시 잔존 리스크
ACTION_RISK_POLICY = {
    "koralpha": {
        "risk": "중",
        "reason": "영문 스펠링은 성명/ID/이메일 계정 재구성 단서가 되므로 선제 보호",
        "residual": "다른 발화 조각과 결합 시 특정 개인·계정 재식별 가능",
    },
    "alnum_mix": {
        "risk": "상",
        "reason": "영문+숫자 조합은 이메일ID/계정명/로그인 식별자로 직접 쓰일 가능성이 높아 보호",
        "residual": "계정 추정·무차별 시도·사칭 메시지 발송 등 직접 악용 가능",
    },
    "email_chain": {
        "risk": "상",
        "reason": "행 분리된 이메일 도메인/아이디 조각은 결합 시 즉시 계정 식별이 가능해 선제 보호",
        "residual": "도메인+로컬파트 재조합으로 이메일/아이디 원문 복원 및 표적 공격 가능",
    },
    "kord6": {
        "risk": "상",
        "reason": "6자 이상 연속 숫자열은 계정/식별번호 패턴과 유사해 우선 차단",
        "residual": "계좌·고객번호 등으로 오인/악용되어 직접 피해로 연결 가능",
    },
    "kord3": {
        "risk": "중",
        "reason": "3~5자리도 앞/뒷자리 발화와 결합되면 민감번호 복원이 가능",
        "residual": "분할 발화 재조합으로 부분번호가 완성되어 식별 가능성 상승",
    },
    "kord2": {
        "risk": "중",
        "reason": "2자리 분절 숫자라도 인접 행의 조각과 결합되면 이메일ID/계정/전화번호 일부로 재구성 가능",
        "residual": "행 분리 STT를 재조합할 때 식별자 복원 정확도가 높아져 재식별 위험 증가",
    },
    "rrn": {
        "risk": "상",
        "reason": "법정 고유식별정보는 수집/처리 통제 대상이므로 즉시 보호",
        "residual": "본인확인 사칭·부정사용 등 중대 사고 및 컴플라이언스 위반 위험",
    },
    "phone": {
        "risk": "상",
        "reason": "직접 연락 가능한 식별자이므로 스미싱/피싱 접점 차단 필요",
        "residual": "타깃형 연락공격·사생활 침해로 즉시 악용될 가능성",
    },
    "card": {
        "risk": "상",
        "reason": "결제수단 정보는 금전피해로 직결될 수 있어 강한 보호 필요",
        "residual": "결제 시도·사기 거래 등 재산상 피해 발생 가능",
    },
    "birth": {
        "risk": "중",
        "reason": "생년월일은 보조식별자로 다중 결합 시 개인 특정력이 높아짐",
        "residual": "이름/연락처와 결합 시 계정확인 질의 우회 등 악용 가능",
    },
    "account": {
        "risk": "상",
        "reason": "계좌 유사번호는 금융사기 시나리오의 핵심 단서이므로 보호",
        "residual": "무단이체 유도·대포계좌 시나리오 등 금융피해 위험",
    },
    "amount": {
        "risk": "중",
        "reason": "금액정보는 개인 금융상태·상환여력 추정 단서가 되어 보호 필요",
        "residual": "취약고객 선별/타깃 마케팅·사기 고도화에 악용 가능",
    },
    "digitblock": {
        "risk": "중",
        "reason": "분절 숫자도 문맥 결합 시 실제 식별번호로 복원될 수 있음",
        "residual": "부분정보 결합 공격으로 민감정보 재구성 가능",
    },
    "addr": {
        "risk": "상",
        "reason": "주소는 위치 기반 추적·접촉 가능성을 높이는 직접 식별 단서",
        "residual": "거주지 특정/동선 추정으로 물리·사회공학적 위협 증가",
    },
}

def build_action_reason(tag: str, count: int, label: str) -> str:
    p = ACTION_RISK_POLICY.get(tag, {"risk": "중", "reason": "민감정보 보호", "residual": "재식별 가능성"})
    return (
        f"{label} 치환 {count}회"
        f" [위험도:{p['risk']}]"
        f" [조치사유:{p['reason']}]"
        f" [미조치시:{p['residual']}]"
    )

# ==========================
# 집계 컬럼(마스킹 모듈 result.csv 기준)
# ==========================
LABELS = ["인명", "금액", "기관명", "지명", "날짜", "숫자", "이메일", "건강관련정보"]
LABEL_DICT = {
    "인명": "이름",
    "금액": "금융거래금액",
    "기관명": "계좌번호(금융기관)",
    "지명": "주소",
    "날짜": "신분증 일련번호 / 발행일 / 생년월일",
    "숫자": "주민번호, 운전면허번호, 전화번호, 카드번호, 계좌번호, 계약번호, 생년월일",
    "이메일": "이메일",
    "건강관련정보": "건강관련정보(질병, 병력, 건강상태)",
}
STATS_COLS = [LABEL_DICT[k] for k in LABELS]
NER_SUM_COL = "(NER처리) 합계"

# ==========================
# 컬럼 순서(요청 반영)
# - Stage1: 계약상태명 다음에 STATS 컬럼이 바로 오도록
# ==========================
BASE_COLS = ["CALL_ID", "계약번호", "고객id", "WHO", "origin_text", "masked_text", "계약상태명"]
STAGE2_COLS = [MANUAL_ENG_COL, MANUAL_EMAIL_COL, REF_HEALTH_COL, REF_OTHER_SENSITIVE_COL, LEN10_COL]
STAGE3_COLS = [SELF_CHECK_COL, SELF_RESULT_COL, SELF_ACTION_COL, STAGE3_CHANGED_COL]

FINAL_COLS = BASE_COLS + STATS_COLS + [NER_SUM_COL] + STAGE2_COLS + STAGE3_COLS


# ==========================
# 유틸(시간/포맷)
# ==========================
def format_hms(sec: float) -> str:
    s = int(max(0, sec or 0))
    hh = s // 3600
    mm = (s % 3600) // 60
    ss = s % 60
    return f"{hh}:{mm:02d}:{ss:02d}"

def format_ms(sec: float) -> str:
    s = int(max(0, sec or 0))
    mm = s // 60
    ss = s % 60
    return f"{mm}분 {ss}초"

def now_ts():
    return datetime.now().strftime("%Y%m%d_%H%M%S")

def ensure_dir(p: str):
    os.makedirs(p, exist_ok=True)
    return p

def norm_header(x) -> str:
    if x is None:
        return ""
    s = str(x)
    s = re.sub(r"\s+", "", s).strip().lower()
    return s

def safe_str(v) -> str:
    if v is None:
        return ""
    return str(v)

def clean_text_for_one_line(s: str) -> str:
    s = str(s)
    s = s.replace("\r", " ").replace("\n", " ").replace("\t", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s

def format_call_id(v) -> str:
    if v is None:
        return ""
    if isinstance(v, int):
        return str(v).strip()
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return str(v).strip()

    s = str(v).strip()
    if re.fullmatch(r"\d+\.0", s):
        return s[:-2]
    return s

def pick_latest_files(folder: str, patterns, top_n: int):
    files = []
    for pat in patterns:
        files.extend(glob.glob(os.path.join(folder, pat)))
    files = [f for f in files if os.path.isfile(f) and not os.path.basename(f).startswith("~$")]
    files.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    return files[:top_n]

def find_sheet_and_header_row(wb, must_contain_any, max_scan_rows=30):
    for ws in wb.worksheets:
        for r in range(1, max_scan_rows + 1):
            row = [cell.value for cell in ws[r]]
            norms = [norm_header(x) for x in row]
            if any(any(norm_header(key) in h for h in norms if h) for key in must_contain_any):
                return ws, r, row
    return None, None, None

def detect_indices_from_header_row(header_row_values, candidates_dict):
    nh = [norm_header(h) for h in header_row_values]

    def find_idx(cands):
        for c in cands:
            c2 = norm_header(c)
            for i, h in enumerate(nh):
                if h == c2:
                    return i
        for c in cands:
            c2 = norm_header(c)
            for i, h in enumerate(nh):
                if c2 and h and c2 in h:
                    return i
        return None

    out = {}
    for k, cands in candidates_dict.items():
        out[k] = find_idx(cands)
    return out

def norm_korean_space(s: str) -> str:
    if s is None:
        return ""
    t = str(s).replace("\u00a0", " ")
    t = re.sub(r"\s+", "", t)
    return t.lower()

def norm_header_loose(x) -> str:
    """헤더 매칭용 느슨한 정규화(공백/구두점 제거)."""
    if x is None:
        return ""
    s = str(x).strip().lower()
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"[^0-9a-z가-힣]", "", s)
    return s

def row_get_flexible(row: dict, target: str, aliases=None, default=""):
    """
    CSV 헤더가 공백/기호 차이로 달라져도 값을 최대한 찾아오는 안전 조회.
    우선순위: exact -> norm_header exact -> norm_header_loose exact
    """
    aliases = aliases or []
    candidates = [target] + list(aliases)

    for c in candidates:
        if c in row:
            return row.get(c, default)

    norm_map = {norm_header(k): k for k in row.keys()}
    for c in candidates:
        nk = norm_header(c)
        if nk in norm_map:
            return row.get(norm_map[nk], default)

    loose_map = {norm_header_loose(k): k for k in row.keys()}
    for c in candidates:
        lk = norm_header_loose(c)
        if lk in loose_map:
            return row.get(loose_map[lk], default)

    return default

# ==========================
# SHA-256 + 솔트 해시
# ==========================
def sha256_salted(value: str, salt: str = SALT) -> str:
    v = str(value).strip() if value is not None else ""
    if not v:
        return ""
    h = hashlib.sha256()
    h.update((salt + "|" + v).encode("utf-8"))
    return h.hexdigest()

# ==========================
# 2단계: 부분마스킹 키워드 regex
# ==========================
def build_space_insensitive_regex(keyword: str):
    kw = re.sub(r"\s+", "", str(keyword or "")).strip()
    if not kw:
        return None
    parts = [re.escape(ch) for ch in kw]
    pat = r"(?i)" + r"\s*".join(parts)
    try:
        return re.compile(pat)
    except re.error:
        return None

def compile_keyword_patterns(keywords):
    pats = []
    for kw in keywords:
        rx = build_space_insensitive_regex(kw)
        if rx is not None:
            pats.append(rx)
    return pats

def apply_partial_mask(text: str, patterns, mask_token: str):
    if not text:
        return text, 0
    hit = 0
    out = text
    for rx in patterns:
        if rx.search(out):
            hit = 1
            out = rx.sub(mask_token, out)
    return out, hit

# 수작업 트리거 준비
ENG_TRIGGERS_NS = [norm_korean_space(x) for x in ENG_TRIGGERS_RAW]
EMAIL_KEYWORDS = [norm_korean_space(x) for x in EMAIL_KEYWORDS_RAW]

def detect_and_mask_stage2(origin_text: str, masked_text: str, health_patterns, other_patterns):
    """
    2차 규칙:
    - 이메일 키워드면 행 전체 치환
    - 영문명/영문 키워드면 행 전체 치환
    - 그 외: 건강/민감 키워드 '부분 마스킹'
    """
    o = origin_text or ""
    m = masked_text or ""

    o_ns = norm_korean_space(o)
    m_ns = norm_korean_space(m)

    email_hit = any((kw in o_ns) or (kw in m_ns) for kw in EMAIL_KEYWORDS)
    eng_hit = any((t in o_ns) or (t in m_ns) for t in ENG_TRIGGERS_NS)

    if email_hit:
        tmp = m
        tmp, health_hit = apply_partial_mask(tmp, health_patterns, PARTIAL_MASK_HEALTH) if health_patterns else (tmp, 0)
        tmp, other_hit = apply_partial_mask(tmp, other_patterns, PARTIAL_MASK_OTHER) if other_patterns else (tmp, 0)
        return REPLACE_TEXT_EMAIL, int(eng_hit), 1, int(health_hit), int(other_hit)

    if eng_hit:
        tmp = m
        tmp, health_hit = apply_partial_mask(tmp, health_patterns, PARTIAL_MASK_HEALTH) if health_patterns else (tmp, 0)
        tmp, other_hit = apply_partial_mask(tmp, other_patterns, PARTIAL_MASK_OTHER) if other_patterns else (tmp, 0)
        return REPLACE_TEXT_ENG, 1, int(email_hit), int(health_hit), int(other_hit)

    new_text = m
    health_hit = 0
    other_hit = 0
    if health_patterns:
        new_text, health_hit = apply_partial_mask(new_text, health_patterns, PARTIAL_MASK_HEALTH)
    if other_patterns:
        new_text, other_hit = apply_partial_mask(new_text, other_patterns, PARTIAL_MASK_OTHER)

    return new_text, 0, 0, int(health_hit), int(other_hit)

# ==========================
# 키워드 엑셀 로딩(healthy_praivacy) - ALWAYS만 사용
# ==========================
def load_sensitive_keyword_lists(base: str):
    kw_dir = os.path.join(base, "input_excel", "healthy_praivacy")
    if not os.path.exists(kw_dir):
        return [], [], f"[WARN] 키워드 폴더 없음: {kw_dir}"

    priority = pick_latest_files(
        kw_dir,
        patterns=["키워드리스트*.xlsx", "키워드리스트*.xlsm", "키워드리스트*.xls"],
        top_n=1
    )
    if priority:
        kw_path = priority[0]
    else:
        fallback = pick_latest_files(kw_dir, patterns=["*.xlsx", "*.xlsm", "*.xls"], top_n=1)
        if not fallback:
            return [], [], f"[WARN] 키워드 폴더에 엑셀 없음: {kw_dir}"
        kw_path = fallback[0]

    try:
        wb = openpyxl.load_workbook(kw_path, read_only=True, data_only=True)
    except Exception as e:
        return [], [], f"[WARN] 키워드 엑셀 로딩 실패: {kw_path} / err={e}"

    ws, header_row_idx, header_row = find_sheet_and_header_row(
        wb,
        must_contain_any=["키워드", "대분류", "키워드구분", "민감레벨"],
        max_scan_rows=30
    )
    if ws is None:
        wb.close()
        return [], [], f"[WARN] 키워드 엑셀 헤더 탐지 실패: {kw_path}"

    idxs = detect_indices_from_header_row(header_row, {
        "KW": ["키워드", "keyword"],
        "MAIN": ["대분류", "main", "대분류명"],
        "TYPE": ["키워드구분", "구분", "type"],
    })
    if idxs["KW"] is None or idxs["TYPE"] is None:
        wb.close()
        return [], [], f"[WARN] 키워드/키워드구분 컬럼을 찾지 못함: {kw_path}"

    idx_kw = idxs["KW"]
    idx_main = idxs["MAIN"]
    idx_type = idxs["TYPE"]

    health_kw = []
    other_kw = []
    always_cnt = 0

    total = max(0, (ws.max_row or 0) - header_row_idx)
    it = ws.iter_rows(min_row=header_row_idx + 1, values_only=True)

    for row in tqdm(it, total=total, desc="[KW] load(ALWAYS)", unit="row"):
        kw = safe_str(row[idx_kw] if idx_kw < len(row) else "").strip()
        if not kw:
            continue

        ktype = safe_str(row[idx_type] if idx_type < len(row) else "").strip()
        if norm_korean_space(ktype).upper() != "ALWAYS":
            continue

        always_cnt += 1
        main = safe_str(row[idx_main]).strip() if (idx_main is not None and idx_main < len(row)) else ""
        main_ns = norm_korean_space(main)

        is_health = ("건강" in main_ns) or ("질병" in main_ns) or ("병력" in main_ns)
        if is_health:
            health_kw.append(kw)
        else:
            other_kw.append(kw)

    wb.close()

    def dedup_keep_order(lst):
        seen = set()
        out = []
        for x in lst:
            x2 = str(x).strip()
            if x2 and x2 not in seen:
                seen.add(x2)
                out.append(x2)
        return out

    health_kw = dedup_keep_order(health_kw)
    other_kw = dedup_keep_order(other_kw)

    if always_cnt == 0:
        return [], [], f"[WARN] ALWAYS 행이 0개라 부분마스킹 OFF: {kw_path}"

    msg = f"[OK] 키워드 로딩: {kw_path} / ALWAYS행={always_cnt:,} / 건강질병={len(health_kw):,}, 그외민감={len(other_kw):,}"
    return health_kw, other_kw, msg

# ==========================
# masking.py result.csv 읽기
# ==========================
def read_masking_result_csv(path_base: str):
    p1 = path_base + "_result.csv"
    p2 = path_base + "_result_utf8.csv"

    if os.path.exists(p2):
        path = p2
        enc_try = ["utf-8-sig", "utf-8", "cp949"]
    else:
        path = p1
        enc_try = ["cp949", "utf-8-sig", "utf-8"]

    last = None
    for enc in enc_try:
        try:
            with open(path, "r", encoding=enc, newline="") as f:
                reader = csv.DictReader(f)
                rows = list(reader)
            return path, rows
        except Exception as e:
            last = e

    raise RuntimeError(f"result.csv 읽기 실패: {path} / last_err={last}")

# ==========================
# subprocess 실시간 로그 스트리밍
# ==========================
def _enqueue_output(pipe, q, prefix):
    try:
        for line in iter(pipe.readline, ''):
            if not line:
                break
            q.put((prefix, line))
    finally:
        try:
            pipe.close()
        except Exception:
            pass

def run_masking_process(py_exe: str, masking_py: str, input_txt: str, output_base: str,
                        log_stdout: str, log_stderr: str, job_tag: str):
    cmd = [py_exe, "-u", masking_py, input_txt, output_base]
    start = time.time()

    p = subprocess.Popen(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        bufsize=1
    )

    q = Queue()
    Thread(target=_enqueue_output, args=(p.stdout, q, f"[{job_tag}][STDOUT] "), daemon=True).start()
    Thread(target=_enqueue_output, args=(p.stderr, q, f"[{job_tag}][STDERR] "), daemon=True).start()

    with open(log_stdout, "w", encoding="utf-8") as f_out, open(log_stderr, "w", encoding="utf-8") as f_err:
        while True:
            try:
                prefix, line = q.get(timeout=0.2)
                print(prefix + line, end="")
                if "STDOUT" in prefix:
                    f_out.write(line); f_out.flush()
                else:
                    f_err.write(line); f_err.flush()
            except Empty:
                if p.poll() is not None:
                    while True:
                        try:
                            prefix, line = q.get_nowait()
                            print(prefix + line, end="")
                            if "STDOUT" in prefix:
                                f_out.write(line); f_out.flush()
                            else:
                                f_err.write(line); f_err.flush()
                        except Empty:
                            break
                    break

    rc = p.returncode
    elapsed = time.time() - start
    return rc, elapsed

# ==========================
# 메타 로드(CALL_ID 키)
# ==========================
def load_latest_meta_lookup(base: str):
    meta_dir = os.path.join(base, "input_excel", "meta")
    if not os.path.exists(meta_dir):
        return None, f"[WARN] meta 폴더 없음: {meta_dir}"

    files = pick_latest_files(meta_dir, patterns=["*.xlsx", "*.xlsm", "*.xls"], top_n=1)
    if not files:
        return None, f"[WARN] meta 폴더에 엑셀 없음: {meta_dir}"

    meta_path = files[0]
    wb = openpyxl.load_workbook(meta_path, read_only=True, data_only=True)

    ws, header_row_idx, header_row = find_sheet_and_header_row(
        wb,
        must_contain_any=["call_id", "cti콜키값", "계약번호", "계약상태명", "계약상태"],
        max_scan_rows=30
    )
    if ws is None:
        wb.close()
        return None, f"[WARN] meta 헤더행 탐지 실패: {meta_path}"

    idxs = detect_indices_from_header_row(header_row, {
        "CALL": ["CALL_ID", "CALLID", "CTI콜키값", "CTI콜키", "콜키값", "콜키", "CTI"],
        "CONT": ["계약번호", "CONTRACT_NO", "CONT_NO"],
        "STATE": ["계약상태명", "계약상태", "상태명"],
    })
    if idxs["CALL"] is None:
        wb.close()
        return None, f"[ERROR] meta에서 CALL_ID/CTI콜키값 컬럼을 찾지 못함. meta={meta_path}"

    idx_call = idxs["CALL"]
    idx_cont = idxs["CONT"]
    idx_state = idxs["STATE"]

    total = max(0, (ws.max_row or 0) - header_row_idx)
    lookup = {}

    it = ws.iter_rows(min_row=header_row_idx + 1, values_only=True)
    for row in tqdm(it, total=total, desc="[META] load", unit="row"):
        call_id = format_call_id(row[idx_call] if idx_call < len(row) else "").strip()
        if not call_id:
            continue
        cont_no = safe_str(row[idx_cont]).strip() if (idx_cont is not None and idx_cont < len(row)) else ""
        state = safe_str(row[idx_state]).strip() if (idx_state is not None and idx_state < len(row)) else ""
        lookup[call_id] = {"계약번호": cont_no, "계약상태명": state}

    wb.close()
    return {"_meta_path": meta_path, "_lookup": lookup}, f"[OK] meta loaded: {meta_path} / rows={len(lookup):,}"

# ==========================
# xlsx 저장
# ==========================
def write_xlsx(out_path: str, rows, summary_dict):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "masked"

    ws.append(FINAL_COLS)
    for r in rows:
        ws.append([r.get(h, "") for h in FINAL_COLS])

    ws2 = wb.create_sheet("summary")
    ws2.append(["key", "value"])
    for k, v in summary_dict.items():
        ws2.append([k, v])

    wb.save(out_path)

# ==========================
# Stage3 탐지/마스킹 강화
# ==========================
SEP = r"[\s\/\.,\-]*"
SEP_WITH_WORD = r"(?:[\s\/\.,\-]+|마이너스|다시|하이픈|언더바)*"
# (A) 한국 주소(엄격)
KOR_PROVINCES = [
    "서울", "부산", "대구", "인천", "광주", "대전", "울산", "세종",
    "경기", "강원", "충북", "충남", "전북", "전남", "경북", "경남", "제주"
]
RX_KOR_PROV = r"(?:%s)(?:특별시|광역시|특별자치시|특별자치도|도|시)?" % "|".join(KOR_PROVINCES)
RX_SGG = r"[가-힣]{1,10}(?:시|군|구)"
RX_EMD = r"[가-힣0-9]{1,20}(?:읍|면|동|리)"
RX_ROAD = r"[가-힣0-9]{2,30}(?:로|길)\s*\d{1,4}(?:-\d{1,4})?"
RX_BUNJI = r"\d{1,5}(?:-\d{1,5})?(?:번지)?"
RX_HO = r"\d{1,5}(?:호)?"
RX_KOR_ADDRESS_STRICT = re.compile(
    rf"(?:(?<=\s)|^){RX_KOR_PROV}\s*{RX_SGG}\s*(?:{RX_EMD}\s*)?(?:{RX_ROAD}|{RX_BUNJI}\s*{RX_HO})(?=(\s|[,.!?]|$))"
)

# (B) 숫자/전화/카드/주민/계좌/생년월일/금액 등
RX_RRN = re.compile(r"\b\d{6}\s*-\s*\d{7}\b|\b\d{13}\b")
RX_PHONE = re.compile(r"\b01[016789]\s*-\s*\d{3,4}\s*-\s*\d{4}\b|\b01[016789]\d{7,8}\b")
RX_CARD = re.compile(r"\b\d{4}\s*-\s*\d{4}\s*-\s*\d{4}\s*-\s*\d{4}\b|\b\d{16}\b")
RX_BIRTH = re.compile(r"\b\d{4}\s*[./-]\s*\d{1,2}\s*[./-]\s*\d{1,2}\b|\b\d{8}\b|\b\d{6}\b")
RX_ACCOUNT_LIKE = re.compile(r"\b\d{8,16}\b|\b\d{2,6}\s*-\s*\d{2,6}\s*-\s*\d{2,8}\b")
RX_AMOUNT_VALUE = re.compile(r"\b\d{1,3}(?:,\d{3})*(?:\.\d+)?\s*(원|만원|천원|백원)\b")

RX_DIGIT_BLOCK = re.compile(r"\d[\d\s\-]{2,}\d")  # 덩어리 후보

# (C) 한글 숫자열: 공일공 이칠사 같은 케이스 포함(문맥 기반 강화)
KOR_DIGIT_SYLL = r"(공|영|일|이|삼|사|오|육|칠|팔|구|빵)"
RX_KOR_DIGITS_SEQ6 = re.compile(rf"(?:{KOR_DIGIT_SYLL}{SEP}){{6,}}")
RX_KOR_DIGITS_SEQ3 = re.compile(rf"(?:{KOR_DIGIT_SYLL}{SEP}){{3,5}}")

# (D) 한글 영문 스펠링 시퀀스 (피에이알케이, 비오 알에이엠 피에이 등)
# 흔한 한국식 발음 토큰(대략 커버)
KOR_ALPHA_TOKENS = [
    "에이", "비", "씨", "디", "이", "에프", "엪", "지", "지이", "쥐", "에이치", "아이", "제이", "케이", "엘", "엠", "엔",
    "오", "피", "큐", "알", "에스", "티", "유", "브이", "더블유", "더블 유", "엑스", "와이", "제트", "지"
]
# 토큰을 길이순으로 정렬(긴 토큰 우선)
KOR_ALPHA_TOKENS_SORT = sorted(set(KOR_ALPHA_TOKENS), key=lambda x: len(x), reverse=True)
# 공백 허용 매칭: (토큰\s*){3,}
RX_KOR_ALPHA_ONE = re.compile(r"(?:%s)%s" % ("|".join([re.escape(t) for t in KOR_ALPHA_TOKENS_SORT]), SEP))
RX_KOR_ALPHA_TOKEN = re.compile(r"(?:%s)" % ("|".join([re.escape(t) for t in KOR_ALPHA_TOKENS_SORT])))
KOR_ALPHA_TOKENS_STRICT = [t for t in KOR_ALPHA_TOKENS_SORT if t not in {"이", "오"}]
RX_KOR_ALPHA_TOKEN_STRICT = re.compile(r"(?:%s)" % ("|".join([re.escape(t) for t in KOR_ALPHA_TOKENS_STRICT])))
RX_KOR_DIGIT_TOKEN = re.compile(KOR_DIGIT_SYLL)
KOR_DIGIT_SYLL_STRICT = r"(공|영|일|삼|사|육|칠|팔|구|빵)"
RX_KOR_DIGIT_TOKEN_STRICT = re.compile(KOR_DIGIT_SYLL_STRICT)
RX_SEP = re.compile(SEP_WITH_WORD)
RX_WORD_CHAR_KOENNUM = re.compile(r"[가-힣A-Za-z0-9]")
RX_SPOKEN_EMAIL_DOT = re.compile(r"(쩜|점|닷)")
RX_SPOKEN_EMAIL_AT = re.compile(r"(골뱅|골뱅이|앳)")
RX_SPOKEN_EMAIL_TLD = re.compile(r"(케이알|닷케이알|점케이알|컴|닷컴|점컴|넷|오알지)")

def mask_kor_alnum_mixed_sequence(text: str, relaxed: bool = False):
    """
    한글 전사 토큰 중 영문(alpha) + 숫자(digit)가 혼합된 구간만 <영문숫자>로 치환.
    - 순수 영문 시퀀스/순수 숫자 시퀀스는 여기서 치환하지 않음.
    - 예) "엠 제이 엠에이치 공구이사" -> <영문숫자>
    """
    if not text:
        return text, 0

    s = text
    out = []
    pos = 0
    n = len(s)
    hits = 0

    while pos < n:
        if pos > 0 and RX_WORD_CHAR_KOENNUM.match(s[pos - 1]):
            out.append(s[pos])
            pos += 1
            continue

        cur = pos
        alpha_cnt = 0
        digit_cnt = 0
        token_cnt = 0
        strong_digit_cnt = 0
        last_token_end = pos

        while True:
            m_alpha = RX_KOR_ALPHA_TOKEN_STRICT.match(s, cur)
            m_digit_any = RX_KOR_DIGIT_TOKEN.match(s, cur)
            m_digit_strict = RX_KOR_DIGIT_TOKEN_STRICT.match(s, cur)
            if not m_alpha and not m_digit_any:
                break

            if m_alpha and m_digit_any:
                if len(m_alpha.group(0)) >= len(m_digit_any.group(0)):
                    m = m_alpha
                    token_type = "alpha"
                else:
                    m = m_digit_any
                    token_type = "digit"
            elif m_alpha:
                m = m_alpha
                token_type = "alpha"
            else:
                m = m_digit_any
                token_type = "digit"

            token_cnt += 1
            if token_type == "digit":
                digit_cnt += 1
                if m_digit_strict:
                    strong_digit_cnt += 1
            else:
                alpha_cnt += 1

            last_token_end = m.end()
            cur = RX_SEP.match(s, last_token_end).end()

            if token_cnt >= 40:
                break

        right_ok = (last_token_end >= n) or (not RX_WORD_CHAR_KOENNUM.match(s[last_token_end]))
        alpha_need = 1 if relaxed else 2
        digit_need = 2 if relaxed else 1
        if token_cnt >= 3 and alpha_cnt >= alpha_need and digit_cnt >= digit_need and strong_digit_cnt >= 1 and right_ok:
            hits += 1
            out.append(TOKEN_ALNUM)
            pos = last_token_end
        else:
            out.append(s[pos])
            pos += 1

    return "".join(out), hits

def mask_spoken_email_fragment(text: str, loose_hint: bool = False):
    """
    행 분리 문맥에서 이메일 도메인/계정 조각(쩜/골뱅/케이알/닷컴 등) 탐지.
    """
    if not text:
        return text, 0
    if not loose_hint:
        return text, 0
    if _contains_stage3_excluded_word(text):
        return text, 0

    alpha_cnt = len(list(RX_KOR_ALPHA_TOKEN.finditer(text)))
    digit_cnt = len(list(RX_KOR_DIGIT_TOKEN.finditer(text)))
    dot_hit = bool(RX_SPOKEN_EMAIL_DOT.search(text))
    at_hit = bool(RX_SPOKEN_EMAIL_AT.search(text))
    tld_hit = bool(RX_SPOKEN_EMAIL_TLD.search(text))

    score = 0
    if dot_hit:
        score += 1
    if at_hit:
        score += 2
    if tld_hit:
        score += 1
    if alpha_cnt >= 2:
        score += 1
    if digit_cnt >= 2:
        score += 1

    if score >= 3 and (dot_hit or at_hit or tld_hit):
        return TOKEN_ALNUM, 1
    return text, 0

def mask_kor_alpha_sequence(text: str):
    """
    토큰 3개 이상 연속 구간을 <영문>으로 치환
    """
    if not text:
        return text, 0
    s = text
    out = []
    pos = 0
    n = len(s)
    hits = 0
    while pos < n:
        start = pos
        cnt = 0
        cur = pos
        while True:
            m = RX_KOR_ALPHA_ONE.match(s, cur)
            if not m:
                break
            cnt += 1
            cur = m.end()
            if cnt >= 30:
                break
        if cnt >= 3:
            hits += 1
            out.append(TOKEN_ENGLISH)
            pos = cur
        else:
            out.append(s[start])
            pos = start + 1
    return "".join(out), hits

# 문맥 키워드
CTX_ACCOUNT = ["계좌", "계좌번호", "통장", "은행", "농협", "국민", "신한", "우리", "하나", "기업", "카카오", "토스"]
CTX_RRN = ["주민", "주민번호", "주민등록", "등록번호", "뒷자리", "앞자리"]
CTX_PHONE = ["전화", "전화번호", "휴대폰", "핸드폰", "연락처", "번호", "문자", "카톡", "통화"]
CTX_CARD = ["카드", "신용카드", "체크카드", "카드번호", "유효기간", "cvc"]
CTX_BIRTH = ["생년월일", "생일", "출생", "년생"]
CTX_AMOUNT = ["원", "만원", "천원", "백원", "금액", "입금", "송금", "이체", "납입", "납부", "청구", "결제"]
CTX_NUM_GENERIC = ["번호", "앞자리", "뒷자리", "일부", "자리", "등록", "확인"]
CTX_ENGLISH = ["영문", "영문명", "스펠링", "알파벳", "여권", "passport", "외국인등록", "로마자"]
CTX_ID_RECON = ["이메일", "메일", "골뱅", "아이디", "id", "계정", "로그인", "전화", "휴대폰", "핸드폰", "번호", "계좌", "영문", "스펠링"]
RX_KOR_DIGITS_SEQ2 = re.compile(rf"(?:{KOR_DIGIT_SYLL}{SEP}){{2,2}}")
RX_KOR_DIGITS_SHORT_ONLY = re.compile(rf"^\s*(?:{KOR_DIGIT_SYLL}{SEP}){{2,6}}\s*$")
STAGE3_EXCLUDE_WORDS = ["사유", "에이알에스", "ars", "개시일이"]

def _contains_stage3_excluded_word(text: str) -> bool:
    if not text:
        return False
    t = text.lower()
    return any(w in t for w in STAGE3_EXCLUDE_WORDS)

def _is_short_kor_digit_only_line(text: str) -> bool:
    if not text:
        return False
    t = text.strip()
    return bool(t) and bool(RX_KOR_DIGITS_SHORT_ONLY.fullmatch(t))

def _should_skip_short_digit_span(text: str, span_start: int, span_end: int) -> bool:
    lo = max(0, span_start - 5)
    hi = min(len(text), span_end + 5)
    chunk = text[lo:hi]
    return _contains_stage3_excluded_word(chunk)

def protect_excluded_phrases(text: str):
    protected = text
    restore_map = {}
    for i, phrase in enumerate(["사유", "에이알에스", "개시일이"]):
        key = f"__KEEP_EXCL_{i}__"
        if phrase in protected:
            protected = protected.replace(phrase, key)
            restore_map[key] = phrase
    return protected, restore_map

def restore_excluded_phrases(text: str, restore_map) -> str:
    out = text
    for k, v in restore_map.items():
        out = out.replace(k, v)
    return out

def _ctx_hit(text: str, keywords, span_start: int, span_end: int, window: int = 25) -> bool:
    if not text:
        return False
    lo = max(0, span_start - window)
    hi = min(len(text), span_end + window)
    chunk = text[lo:hi].lower()
    for kw in keywords:
        if kw.lower() in chunk:
            return True
    return False

def residual_mask_for_review_contextual(text: str, loose_hint: bool = False):
    """
    3단계 샘플(Y) 행에만 적용하는 "추가 탐지/추가 마스킹".
    반환: (치환된 text, counts dict, total_findings, action_str)
    """
    if not text:
        return text, {"addr":0,"rrn":0,"phone":0,"card":0,"birth":0,"account":0,"amount":0,"kord6":0,"kord3":0,"kord2":0,"koralpha":0,"alnum_mix":0,"email_chain":0,"digitblock":0}, 0, ""

    out, _restore_excluded_map = protect_excluded_phrases(text)
    counts = {"addr":0,"rrn":0,"phone":0,"card":0,"birth":0,"account":0,"amount":0,"kord6":0,"kord3":0,"kord2":0,"koralpha":0,"alnum_mix":0,"email_chain":0,"digitblock":0}

    # (1) 주소(엄격)
    def _sub_addr(m):
        counts["addr"] += 1
        return TOKEN_ADDR
    out = RX_KOR_ADDRESS_STRICT.sub(_sub_addr, out)

    # (2) 한글 전사 영문+숫자 혼합 시퀀스(최우선)
    out, c_alnum = mask_kor_alnum_mixed_sequence(out, relaxed=loose_hint)
    counts["alnum_mix"] += c_alnum

    # (2-1) 행 분리 이메일 조각 탐지(문맥 힌트)
    out, c_email_chain = mask_spoken_email_fragment(out, loose_hint=loose_hint)
    counts["email_chain"] += c_email_chain

    # (2) 한글 영문 스펠링 시퀀스(최우선)
    out, c_alpha = mask_kor_alpha_sequence(out)
    counts["koralpha"] += c_alpha

    # (3) 한글 숫자열 6개 이상(강)
    def _sub_k6(m):
        counts["kord6"] += 1
        return TOKEN_DIGITS
    out = RX_KOR_DIGITS_SEQ6.sub(_sub_k6, out)

    # (4) 주민번호/전화/카드 (명확 패턴)
    def _sub_rrn(m):
        counts["rrn"] += 1
        return TOKEN_DIGITS
    out = RX_RRN.sub(_sub_rrn, out)

    def _sub_phone(m):
        counts["phone"] += 1
        return TOKEN_DIGITS
    out = RX_PHONE.sub(_sub_phone, out)

    def _sub_card(m):
        counts["card"] += 1
        return TOKEN_DIGITS
    out = RX_CARD.sub(_sub_card, out)

    # (5) 생년월일: 문맥 있을 때만
    def _birth_repl(match):
        s, e = match.span()
        if _ctx_hit(out, CTX_BIRTH, s, e, window=30):
            counts["birth"] += 1
            return TOKEN_DIGITS
        return match.group(0)
    out = RX_BIRTH.sub(_birth_repl, out)

    # (6) 계좌 유사: 문맥 있을 때만
    def _acct_repl(match):
        s, e = match.span()
        if _ctx_hit(out, CTX_ACCOUNT, s, e, window=30):
            counts["account"] += 1
            return TOKEN_DIGITS
        return match.group(0)
    out = RX_ACCOUNT_LIKE.sub(_acct_repl, out)

    # (7) 금액: 단위 있으면 무조건
    def _amt_sub(m):
        counts["amount"] += 1
        return TOKEN_DIGITS
    out = RX_AMOUNT_VALUE.sub(_amt_sub, out)

    # (8) 한글 숫자열 3~5개: 문맥(번호/앞자리/뒷자리/전화/계좌 등) 있을 때만
    def _k3_repl(match):
        s, e = match.span()
        if _ctx_hit(out, CTX_PHONE + CTX_ACCOUNT + CTX_RRN + CTX_NUM_GENERIC, s, e, window=35):
            counts["kord3"] += 1
            return TOKEN_DIGITS
        return match.group(0)
    out = RX_KOR_DIGITS_SEQ3.sub(_k3_repl, out)

    # (8-1) 한글 숫자열 2개: 행 분리 STT 재구성 문맥(loose_hint)일 때만
    if loose_hint and _is_short_kor_digit_only_line(out) and not _contains_stage3_excluded_word(out):
        counts["kord2"] += 1
        out = TOKEN_DIGITS

    # (9) 숫자 덩어리(블록): 문맥 있을 때만(계좌/전화/주민/카드/금액 등)
    def _block_repl(match):
        s, e = match.span()
        if _ctx_hit(out, CTX_ACCOUNT + CTX_PHONE + CTX_RRN + CTX_CARD + CTX_AMOUNT + CTX_NUM_GENERIC, s, e, window=25):
            counts["digitblock"] += 1
            return TOKEN_DIGITS
        return match.group(0)
    out = RX_DIGIT_BLOCK.sub(_block_repl, out)

    out = restore_excluded_phrases(out, _restore_excluded_map)
    total_findings = sum(counts.values())
    if total_findings == 0:
        return out, counts, 0, ""

    parts = []
    if counts["email_chain"] > 0:
        parts.append(build_action_reason('email_chain', counts['email_chain'], '행분리 이메일조각'))
    if counts["alnum_mix"] > 0:
        parts.append(build_action_reason('alnum_mix', counts['alnum_mix'], '한글전사 영문+숫자 조합'))
    if counts["koralpha"] > 0:
        parts.append(build_action_reason('koralpha', counts['koralpha'], '한글영문스펠링'))
    if counts["kord6"] > 0:
        parts.append(build_action_reason('kord6', counts['kord6'], '한글숫자열(6+)'))
    if counts["kord3"] > 0:
        parts.append(build_action_reason('kord3', counts['kord3'], '한글숫자열(3~5,문맥)'))
    if counts["kord2"] > 0:
        parts.append(build_action_reason('kord2', counts['kord2'], '한글숫자열(2,행분리문맥)'))
    if counts["rrn"] > 0:
        parts.append(build_action_reason('rrn', counts['rrn'], '주민번호'))
    if counts["phone"] > 0:
        parts.append(build_action_reason('phone', counts['phone'], '전화번호'))
    if counts["card"] > 0:
        parts.append(build_action_reason('card', counts['card'], '카드번호'))
    if counts["birth"] > 0:
        parts.append(build_action_reason('birth', counts['birth'], '생년월일(문맥)'))
    if counts["account"] > 0:
        parts.append(build_action_reason('account', counts['account'], '계좌번호(문맥)'))
    if counts["amount"] > 0:
        parts.append(build_action_reason('amount', counts['amount'], '금액'))
    if counts["digitblock"] > 0:
        parts.append(build_action_reason('digitblock', counts['digitblock'], '숫자덩어리(문맥)'))
    if counts["addr"] > 0:
        parts.append(build_action_reason('addr', counts['addr'], '주소패턴(엄격)'))

    action_str = ", ".join(parts) if parts else ""
    return out, counts, total_findings, action_str

# ==========================
# Stage3 샘플링(100개 CALL_ID 안에서 추가탐지 20~30개 보장)
# ==========================
def build_stage3_sample_callids(stage2_rows, sample_n: int, seed: int,
                                target_min: int, target_max: int):
    """
    - stage2_rows 전체에서 "추가탐지 발생(call_findings>0)" CALL_ID를 추정
    - sample_n개 CALL_ID를 뽑되,
      - 그 안에서 추가탐지 발생 CALL_ID 수가 target_min~target_max가 되도록 구성
      - 나머지는 call_findings==0인 CALL_ID로 채움
    """
    rng = random.Random(seed)

    # CALL_ID는 이미 해시값(sha256) 상태
    call_find = {}
    for r in stage2_rows:
        hid = r.get("CALL_ID", "")
        txt = safe_str(r.get("masked_text", ""))
        _, _, findings, _ = residual_mask_for_review_contextual(txt)
        if hid not in call_find:
            call_find[hid] = 0
        if findings > 0:
            call_find[hid] = 1

    all_callids = list(call_find.keys())
    if not all_callids:
        return set(), {"selected_total": 0, "selected_with_findings": 0, "note": "no call ids"}

    with_find = [cid for cid, v in call_find.items() if v > 0]
    zero_find = [cid for cid, v in call_find.items() if v == 0]

    rng.shuffle(with_find)
    rng.shuffle(zero_find)

    # 목표 "탐지 발생 CALL_ID 개수"를 20~30으로 맞춤
    target_k = min(target_max, max(target_min, min(len(with_find), target_min)))
    # 만약 with_find가 20보다 적으면 가능한 만큼
    target_k = min(len(with_find), target_k)

    chosen_find = with_find[:target_k]

    # sample_n 채우기(가능하면 100)
    need_total = min(sample_n, len(all_callids))
    remaining = need_total - len(chosen_find)

    # 나머지는 "탐지 0" 콜ID로 채움(있으면)
    chosen_zero = zero_find[:max(0, remaining)]

    # 그래도 부족하면(전체 콜ID가 적거나 zero가 모자라면) 남은 콜ID로 채움
    chosen = set(chosen_find + chosen_zero)
    if len(chosen) < need_total:
        # 남은 콜ID 추가
        rest = [cid for cid in all_callids if cid not in chosen]
        rng.shuffle(rest)
        for cid in rest:
            chosen.add(cid)
            if len(chosen) >= need_total:
                break

    meta = {
        "selected_total": len(chosen),
        "selected_with_findings": len([c for c in chosen if call_find.get(c, 0) > 0]),
        "available_with_findings": len(with_find),
        "available_zero_findings": len(zero_find),
        "target_min": target_min,
        "target_max": target_max,
        "note": "sample_n 내에서 '추가탐지 발생 CALL_ID 수'를 타깃 범위로 구성"
    }
    return chosen, meta

# ==========================
# result.csv 인덱싱
# ==========================
def build_result_index(csv_rows):
    idx = {}
    for r in csv_rows:
        cid = format_call_id(row_get_flexible(r, "CALL_ID", aliases=["CALLID", "CTI콜키값", "CTI콜키"]))
        cid = cid.strip()
        org = safe_str(row_get_flexible(r, "origin_text", aliases=["원문", "TEXT", "text"])).strip()
        if cid and org:
            idx.setdefault((cid, org), []).append(r)
    return idx

# ==========================
# Job
# ==========================
@dataclass
class JobResult:
    excel_path: str
    ok: bool
    stage1_xlsx: str | None
    stage2_xlsx: str | None
    stage3_xlsx: str | None
    elapsed_sec: float
    err: str | None

def build_stage3_email_reconstruction_hints(stage2_rows, sampled_callids_hashed, window: int = 2):
    """
    방법론2: CALL_ID 내 인접 행을 연결해 이메일 조각(도메인/구분자/숫자조각) 재구성 위험 점수 기반 힌트 생성.
    """
    hints = [False] * len(stage2_rows)
    groups = {}
    for i, r in enumerate(stage2_rows):
        hid = r.get("CALL_ID", "")
        groups.setdefault(hid, []).append(i)

    for hid, idxs in groups.items():
        if hid not in sampled_callids_hashed:
            continue
        texts = [safe_str(stage2_rows[i].get("masked_text", "")) for i in idxs]

        for local_i, idx in enumerate(idxs):
            lo = max(0, local_i - window)
            hi = min(len(idxs), local_i + window + 1)
            neighborhood = " ".join(texts[lo:hi])
            if _contains_stage3_excluded_word(neighborhood):
                continue

            dot_hit = bool(RX_SPOKEN_EMAIL_DOT.search(neighborhood))
            at_hit = bool(RX_SPOKEN_EMAIL_AT.search(neighborhood))
            tld_hit = bool(RX_SPOKEN_EMAIL_TLD.search(neighborhood))
            alpha_cnt = len(list(RX_KOR_ALPHA_TOKEN.finditer(neighborhood)))
            digit_cnt = len(list(RX_KOR_DIGIT_TOKEN.finditer(neighborhood)))
            short_cnt = sum(1 for t in texts[lo:hi] if _is_short_kor_digit_only_line(t))

            score = 0
            if dot_hit:
                score += 2
            if at_hit:
                score += 2
            if tld_hit:
                score += 2
            if alpha_cnt >= 4:
                score += 1
            if digit_cnt >= 3:
                score += 1
            if short_cnt >= 2:
                score += 1

            if score >= 4:
                for j in range(lo, hi):
                    hints[idxs[j]] = True

    return hints


def build_stage3_loose_hints(stage2_rows, sampled_callids_hashed, window: int = 3):
    hints = [False] * len(stage2_rows)
    groups = {}
    for i, r in enumerate(stage2_rows):
        hid = r.get("CALL_ID", "")
        groups.setdefault(hid, []).append(i)

    for hid, idxs in groups.items():
        if hid not in sampled_callids_hashed:
            continue
        texts = [safe_str(stage2_rows[i].get("masked_text", "")) for i in idxs]
        short_flags = [_is_short_kor_digit_only_line(t) for t in texts]

        for local_i, idx in enumerate(idxs):
            t = texts[local_i]
            if _contains_stage3_excluded_word(t):
                continue

            lo = max(0, local_i - window)
            hi = min(len(idxs), local_i + window + 1)
            neighborhood = " ".join(texts[lo:hi]).lower()
            near_ctx = any(kw.lower() in neighborhood for kw in CTX_ID_RECON)

            near_short_cnt = sum(1 for j in range(lo, hi) if short_flags[j])
            split_like = short_flags[local_i] and near_short_cnt >= 2

            if near_ctx and (short_flags[local_i] or RX_KOR_DIGITS_SEQ3.search(t) or RX_KOR_DIGITS_SEQ2.search(t)):
                hints[idx] = True
            elif split_like:
                hints[idx] = True

    return hints

def process_one_excel(base: str, ner_home: str, py_exe: str,
                      excel_path: str, job_tag: str, meta_bundle,
                      health_patterns, other_patterns,
                      sample_n: int, sample_seed: int) -> JobResult:
    t0_all = time.time()

    work_dir = ensure_dir(os.path.join(base, "work"))
    out_dir = ensure_dir(os.path.join(base, "out"))
    log_dir = ensure_dir(os.path.join(base, "logs"))

    base_name = os.path.splitext(os.path.basename(excel_path))[0]
    ts = now_ts()

    input_txt = os.path.join(work_dir, f"input_{job_tag}_{base_name}_{ts}.txt")
    map_tsv = os.path.join(work_dir, f"map_{job_tag}_{base_name}_{ts}.tsv")
    out_base = os.path.join(work_dir, f"masked_{job_tag}_{base_name}_{ts}.txt")

    # 1) Excel -> txt + map
    t0 = time.time()
    try:
        wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
        ws, header_row_idx, header_row = find_sheet_and_header_row(
            wb, must_contain_any=["stt_only", "stt", "전사문", "텍스트"], max_scan_rows=30
        )
        if ws is None:
            wb.close()
            raise RuntimeError("원본 엑셀에서 STT 헤더행(STT_ONLY/STT/전사문 등)을 찾지 못했습니다.")

        idxs = detect_indices_from_header_row(header_row, {
            "CALL": ["CALL_ID", "CALLID", "CTI콜키값", "CTI콜키", "콜키값", "콜키", "CTI"],
            "TEXT": ["STT_ONLY", "STTONLY", "STT", "전사문", "텍스트", "STT_TEXT"],
            "WHO": ["WHO", "화자", "SPEAKER", "구분"],
            "CUST": ["CUST_ID", "CUSTID", "고객ID", "고객id", "CUSTNO", "고객번호"]
        })

        if idxs["TEXT"] is None:
            wb.close()
            raise RuntimeError("STT 텍스트 컬럼(STT_ONLY 등)을 찾지 못했습니다.")
        if idxs["CALL"] is None:
            wb.close()
            raise RuntimeError("CALL_ID/CTI콜키값 컬럼을 찾지 못했습니다.")

        idx_call = idxs["CALL"]
        idx_text = idxs["TEXT"]
        idx_who = idxs["WHO"]
        idx_cust = idxs["CUST"]

        total = max(0, (ws.max_row or 0) - header_row_idx)

        with open(input_txt, "w", encoding="utf-8", newline="\n") as f_txt, \
             open(map_tsv, "w", encoding="utf-8", newline="") as f_map:

            w = csv.writer(f_map, delimiter="\t")
            w.writerow(["CALL_ID", "고객id", "WHO", "origin_text"])

            it = ws.iter_rows(min_row=header_row_idx + 1, values_only=True)
            for row in tqdm(it, total=total, desc=f"[{job_tag}] Excel->TXT", unit="row"):
                call_id = format_call_id(row[idx_call] if idx_call < len(row) else "").strip()
                if not call_id:
                    continue

                text = safe_str(row[idx_text] if idx_text < len(row) else "").strip()
                if not text:
                    continue

                who = safe_str(row[idx_who] if (idx_who is not None and idx_who < len(row)) else "").strip()
                cust = safe_str(row[idx_cust] if (idx_cust is not None and idx_cust < len(row)) else "").strip()

                origin = clean_text_for_one_line(text)
                # 탭 구분 고정
                f_txt.write(f"{call_id}\t{origin}\n")
                w.writerow([call_id, cust, who, origin])

        wb.close()

    except Exception as e:
        return JobResult(excel_path, False, None, None, None, time.time() - t0_all, f"Excel->TXT 실패: {e}")

    elapsed_extract = time.time() - t0

    # 2) masking.py 실행
    t0 = time.time()
    masking_py = os.path.join(ner_home, "masking.py")
    if not os.path.exists(masking_py):
        return JobResult(excel_path, False, None, None, None, time.time() - t0_all, f"masking.py 없음: {masking_py}")

    log_stdout = os.path.join(log_dir, f"mask_stdout_{job_tag}_{ts}.log")
    log_stderr = os.path.join(log_dir, f"mask_stderr_{job_tag}_{ts}.log")

    rc, elapsed_mask = run_masking_process(py_exe, masking_py, input_txt, out_base, log_stdout, log_stderr, job_tag)
    if rc != 0:
        return JobResult(excel_path, False, None, None, None, time.time() - t0_all, f"masking.py 실패(rc={rc}). 로그: {log_stderr}")

    # 3) result.csv 인덱스
    try:
        csv_path, csv_rows = read_masking_result_csv(out_base)
    except Exception as e:
        return JobResult(excel_path, False, None, None, None, time.time() - t0_all, f"result.csv 읽기 실패: {e}")

    idx = build_result_index(csv_rows)

    # 4) meta lookup
    meta_path = ""
    meta_lookup = {}
    if meta_bundle and isinstance(meta_bundle, dict):
        meta_path = meta_bundle.get("_meta_path", "")
        meta_lookup = meta_bundle.get("_lookup", {}) or {}

    # ==========================
    # Stage1 생성
    # ==========================
    t0 = time.time()
    stage1_rows = []
    agg = {c: 0 for c in STATS_COLS}
    agg[NER_SUM_COL] = 0
    miss_cnt = 0
    call_ids_raw = []

    with open(map_tsv, "r", encoding="utf-8", newline="") as f:
        rdr = csv.DictReader(f, delimiter="\t")
        for row in rdr:
            call_raw = format_call_id(row.get("CALL_ID", "")).strip()
            cust_raw = safe_str(row.get("고객id", "")).strip()
            who = safe_str(row.get("WHO", "")).strip()
            origin = safe_str(row.get("origin_text", "")).strip()

            if call_raw:
                call_ids_raw.append(call_raw)

            m = meta_lookup.get(call_raw, {}) if meta_lookup else {}
            cont_raw = safe_str(m.get("계약번호", "")).strip()
            state = safe_str(m.get("계약상태명", "")).strip()

            out_row = {
                "CALL_ID": sha256_salted(call_raw),
                "계약번호": sha256_salted(cont_raw),
                "고객id": sha256_salted(cust_raw),
                "WHO": who,
                "origin_text": origin,
                "masked_text": "",
                "계약상태명": state,

                # Stage2/3 기본값
                MANUAL_ENG_COL: 0,
                MANUAL_EMAIL_COL: 0,
                REF_HEALTH_COL: 0,
                REF_OTHER_SENSITIVE_COL: 0,
                LEN10_COL: 0,
                SELF_CHECK_COL: "N",
                SELF_RESULT_COL: "",
                SELF_ACTION_COL: "",
                STAGE3_CHANGED_COL: 0,
                NER_SUM_COL: 0,
            }

            cands = idx.get((call_raw, origin), [])
            ner_sum = 0
            if cands:
                r0 = cands.pop(0)
                out_row["masked_text"] = safe_str(
                    row_get_flexible(r0, "masked_text", aliases=["masked", "mask_text", "마스킹텍스트", "마스킹결과"])
                ).strip()

                for col in STATS_COLS:
                    v = row_get_flexible(r0, col, default=0)
                    try:
                        iv = int(str(v).strip()) if str(v).strip() != "" else 0
                    except Exception:
                        iv = 0
                    out_row[col] = iv
                    agg[col] += iv
                    ner_sum += iv
            else:
                miss_cnt += 1
                for col in STATS_COLS:
                    out_row[col] = 0
                ner_sum = 0

            out_row[NER_SUM_COL] = ner_sum
            agg[NER_SUM_COL] += ner_sum

            stage1_rows.append(out_row)

    unique_calls_raw = sorted(set([c for c in call_ids_raw if c]))
    elapsed_stage1 = time.time() - t0

    stage1_path = os.path.join(out_dir, f"01_stage1_{job_tag}_{base_name}_{ts}.xlsx")
    stage1_summary = {
        "source_excel": excel_path,
        "meta_excel": meta_path if meta_path else "(none)",
        "map_tsv": map_tsv,
        "result_csv": csv_path,
        "elapsed_extract": format_hms(elapsed_extract),
        "elapsed_mask": format_hms(elapsed_mask),
        "elapsed_stage1_build": format_hms(elapsed_stage1),
        "total_rows": len(stage1_rows),
        "join_miss_rows": miss_cnt,
        "unique_call_cnt": len(unique_calls_raw),
        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "hash_algo": "SHA-256",
        "salt_version": SALT_VERSION,
    }
    for k, v in agg.items():
        stage1_summary[f"SUM__{k}"] = v

    try:
        write_xlsx(stage1_path, stage1_rows, stage1_summary)
    except Exception as e:
        return JobResult(excel_path, False, None, None, None, time.time() - t0_all, f"Stage1 저장 실패: {e}")

    # ETA(대략)
    est_stage2 = len(stage1_rows) * 0.0025
    est_stage3 = len(stage1_rows) * 0.0018
    print(f"[{job_tag}] ETA(대략) Stage2+Stage3 ≈ {format_ms(est_stage2 + est_stage3)} ({format_hms(est_stage2 + est_stage3)})")

    # ==========================
    # Stage2 생성
    # ==========================
    t0 = time.time()
    sum_eng = sum_email = sum_health = sum_other = sum_len10 = 0

    stage2_rows = []
    for r in tqdm(stage1_rows, desc=f"[{job_tag}] Stage2 rules", unit="row"):
        origin = safe_str(r.get("origin_text", ""))
        masked = safe_str(r.get("masked_text", ""))

        new_masked, eng_f, email_f, health_f, other_f = detect_and_mask_stage2(
            origin_text=origin,
            masked_text=masked,
            health_patterns=health_patterns,
            other_patterns=other_patterns
        )

        rr = dict(r)
        rr["masked_text"] = new_masked
        rr[MANUAL_ENG_COL] = eng_f
        rr[MANUAL_EMAIL_COL] = email_f
        rr[REF_HEALTH_COL] = health_f
        rr[REF_OTHER_SENSITIVE_COL] = other_f

        sum_eng += eng_f
        sum_email += email_f
        sum_health += health_f
        sum_other += other_f

        len10 = 1 if len(new_masked) >= 10 else 0
        rr[LEN10_COL] = len10
        sum_len10 += len10

        stage2_rows.append(rr)

    elapsed_stage2 = time.time() - t0

    stage2_path = os.path.join(out_dir, f"02_stage2_{job_tag}_{base_name}_{ts}.xlsx")
    stage2_summary = dict(stage1_summary)
    stage2_summary.update({
        "elapsed_stage2": format_hms(elapsed_stage2),
        f"SUM__{MANUAL_ENG_COL}": sum_eng,
        f"SUM__{MANUAL_EMAIL_COL}": sum_email,
        f"SUM__{REF_HEALTH_COL}": sum_health,
        f"SUM__{REF_OTHER_SENSITIVE_COL}": sum_other,
        f"SUM__{LEN10_COL}": sum_len10,
        "partial_mask_token_health": PARTIAL_MASK_HEALTH,
        "partial_mask_token_other": PARTIAL_MASK_OTHER,
        "manual_eng_triggers": ", ".join(ENG_TRIGGERS_RAW),
        "manual_email_keywords": ", ".join(EMAIL_KEYWORDS_RAW),
        "stage3_sep_desc": "토큰 사이 구분자(공백, /, ., ,, -) 허용",
        "stage3_kordigits_desc": "6+ 무조건, 3~5는 번호/전화/계좌/앞자리/뒷자리 문맥에서만",
    })

    try:
        write_xlsx(stage2_path, stage2_rows, stage2_summary)
    except Exception as e:
        return JobResult(excel_path, False, stage1_path, None, None, time.time() - t0_all, f"Stage2 저장 실패: {e}")

    # ==========================
    # Stage3 샘플 구성(100개 CALL_ID 중 탐지 20~30 보장)
    # ==========================
    t0 = time.time()

    sampled_callids_hashed, sample_meta = build_stage3_sample_callids(
        stage2_rows=stage2_rows,
        sample_n=sample_n,
        seed=sample_seed,
        target_min=TARGET_FINDINGS_MIN,
        target_max=TARGET_FINDINGS_MAX
    )
    print(f"[{job_tag}] Stage3 sample meta: {sample_meta}")

    # Stage3 적용 (행 단위)
    stage3_rows = []
    changed_rows = 0
    stage3_loose_hints = build_stage3_loose_hints(stage2_rows, sampled_callids_hashed)
    stage3_email_chain_hints = build_stage3_email_reconstruction_hints(stage2_rows, sampled_callids_hashed)

    for i, r in enumerate(tqdm(stage2_rows, desc=f"[{job_tag}] Stage3 self-check", unit="row")):
        rr = dict(r)
        hid = rr.get("CALL_ID", "")
        rr[STAGE3_CHANGED_COL] = 0
        rr[SELF_ACTION_COL] = ""

        if hid in sampled_callids_hashed:
            rr[SELF_CHECK_COL] = "Y"

            before = safe_str(rr.get("masked_text", ""))
            after, _, findings, action_str = residual_mask_for_review_contextual(before, loose_hint=(stage3_loose_hints[i] or stage3_email_chain_hints[i]))

            rr["masked_text"] = after
            rr[SELF_RESULT_COL] = "적정"

            if after != before and findings > 0:
                rr[STAGE3_CHANGED_COL] = 1
                rr[SELF_ACTION_COL] = action_str
                changed_rows += 1
        else:
            rr[SELF_CHECK_COL] = "N"
            rr[SELF_RESULT_COL] = ""
            rr[SELF_ACTION_COL] = ""
            rr[STAGE3_CHANGED_COL] = 0

        stage3_rows.append(rr)

    elapsed_stage3 = time.time() - t0

    stage3_path = os.path.join(out_dir, f"03_stage3_{job_tag}_{base_name}_{ts}.xlsx")
    stage3_summary = dict(stage2_summary)
    stage3_summary.update({
        "elapsed_stage3": format_hms(elapsed_stage3),
        "self_check_sample_n": sample_n,
        "self_check_seed": sample_seed,
        "self_check_selected_total": sample_meta.get("selected_total", 0),
        "self_check_selected_with_findings": sample_meta.get("selected_with_findings", 0),
        "self_check_target_findings_min": TARGET_FINDINGS_MIN,
        "self_check_target_findings_max": TARGET_FINDINGS_MAX,
        "stage3_changed_rows": changed_rows,
        "token_addr": TOKEN_ADDR,
        "token_digits": TOKEN_DIGITS,
        "token_english": TOKEN_ENGLISH,
        "token_alnum": TOKEN_ALNUM,
        "stage3_action_reason_note": "추가조치 문구에 위험도/조치사유/미조치시 잔존리스크를 함께 기록해 수작업 리스크 판단 근거를 남김",
        "stage3_loose_hint_note": "행 분리된 한글 숫자열(2자리 포함)은 CALL_ID 인접 문맥(이메일/계좌/아이디/전화 관련)에서만 추가탐지",
        "stage3_exclude_note": "'사유', '에이알에스(ARS)', '개시일이' 문맥은 과마스킹 방지를 위해 추가탐지 제외",
        "stage3_email_chain_note": "방법론2: CALL_ID 인접행 연결 점수(쩜/골뱅/케이알/닷컴/숫자조각) 기반 이메일 재구성 위험 힌트 적용",
    })

    try:
        write_xlsx(stage3_path, stage3_rows, stage3_summary)
    except Exception as e:
        return JobResult(excel_path, False, stage1_path, stage2_path, None, time.time() - t0_all, f"Stage3 저장 실패: {e}")

    elapsed_all = time.time() - t0_all
    print(f"[{job_tag}] DONE total_elapsed={format_hms(elapsed_all)} ({format_ms(elapsed_all)})")
    return JobResult(excel_path, True, stage1_path, stage2_path, stage3_path, elapsed_all, None)

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", required=True, help="예: C:\\STT_MASKING")
    ap.add_argument("--ner_home", required=True, help="예: C:\\STT_MASKING\\advanced_ner_extractor_masking_250407")
    ap.add_argument("--top_n", type=int, default=2)
    ap.add_argument("--max_jobs", type=int, default=2)
    ap.add_argument("--sample_n", type=int, default=DEFAULT_SAMPLE_N)
    ap.add_argument("--sample_seed", type=int, default=DEFAULT_SAMPLE_SEED)

    args = ap.parse_args()
    base = args.base
    ner_home = args.ner_home

    in_dir = ensure_dir(os.path.join(base, "input_excel"))
    ensure_dir(os.path.join(base, "input_excel", "meta"))
    ensure_dir(os.path.join(base, "input_excel", "healthy_praivacy"))
    ensure_dir(os.path.join(base, "work"))
    ensure_dir(os.path.join(base, "out"))
    ensure_dir(os.path.join(base, "logs"))

    py_exe = os.path.join(ner_home, "venv2", "Scripts", "python.exe")
    if not os.path.exists(py_exe):
        print(f"[ERROR] venv python 없음: {py_exe}")
        sys.exit(3)

    # 키워드 로딩 + 패턴 컴파일
    health_kw, other_kw, kw_msg = load_sensitive_keyword_lists(base)
    print(kw_msg)
    health_patterns = compile_keyword_patterns(health_kw) if health_kw else []
    other_patterns = compile_keyword_patterns(other_kw) if other_kw else []
    print(f"[INFO] compiled patterns: health={len(health_patterns):,}, other={len(other_patterns):,}")

    # meta 로딩
    meta_bundle, meta_msg = load_latest_meta_lookup(base)
    print(meta_msg)

    # input_excel 최신 2개
    excels = pick_latest_files(in_dir, patterns=["*.xlsx", "*.xlsm", "*.xls"], top_n=args.top_n)
    if not excels:
        print(f"[ERROR] input_excel에 엑셀 파일이 없습니다: {in_dir}")
        sys.exit(3)

    print("============================================")
    print("[INFO] 선택된 엑셀(최신순):")
    for x in excels:
        print(" -", x)
    print("============================================")
    print(f"[INFO] Stage3 sample_n={args.sample_n}, sample_seed={args.sample_seed}")
    print(f"[INFO] Stage3 target findings(callid count) = {TARGET_FINDINGS_MIN}~{TARGET_FINDINGS_MAX}")

    jobs = []
    results = []
    with ThreadPoolExecutor(max_workers=max(1, args.max_jobs)) as ex:
        for i, excel_path in enumerate(excels, start=1):
            job_tag = f"job{i}"
            jobs.append(ex.submit(
                process_one_excel,
                base, ner_home, py_exe,
                excel_path, job_tag, meta_bundle,
                health_patterns, other_patterns,
                args.sample_n, args.sample_seed
            ))
        for fut in as_completed(jobs):
            results.append(fut.result())

    print("\n==================== FINAL SUMMARY ====================")
    ok_cnt = 0
    for r in results:
        if r.ok:
            ok_cnt += 1
            print(f"[OK] {r.excel_path}")
            print(f"     -> stage1: {r.stage1_xlsx}")
            print(f"     -> stage2: {r.stage2_xlsx}")
            print(f"     -> stage3: {r.stage3_xlsx}")
            print(f"     elapsed={format_hms(r.elapsed_sec)} ({format_ms(r.elapsed_sec)})")
        else:
            print(f"[FAIL] {r.excel_path}")
            print(f"       err={r.err}")
            print(f"       elapsed={format_hms(r.elapsed_sec)} ({format_ms(r.elapsed_sec)})")
    print("=======================================================")
    print(f"OK={ok_cnt}, FAIL={len(results)-ok_cnt}")
    print("out 폴더를 확인하세요.")
    print("=======================================================")

if __name__ == "__main__":
    main()
