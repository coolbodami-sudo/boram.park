"""
보험 콜센터 STT 전처리 파이프라인
- 원본(발화) 엑셀 + 메타데이터 엑셀을 결합
- 발화 레벨 파생 컬럼 생성
- 통화 레벨 집계 컬럼 생성

Windows + Python 3.11 기준
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import re

import numpy as np
import pandas as pd


@dataclass
class PipelineConfig:
    """파일 경로/시트/출력 경로 설정값."""

    # ===== 입력 파일 경로(윈도우 예시) =====
    source_excel_path: str = r"C:\\data\\insurance\\raw_stt.xlsx"
    source_sheet_name: str | int = 0

    metadata_excel_path: str = r"C:\\data\\insurance\\metadata.xlsx"
    metadata_sheet_name: str | int = 0

    # ===== 출력 파일 경로 =====
    output_utterance_excel_path: str = r"C:\\data\\insurance\\output\\utterance_level_output.xlsx"
    output_call_excel_path: str = r"C:\\data\\insurance\\output\\call_level_output.xlsx"

    # 선택: 기초 통계 출력
    output_basic_stats_excel_path: str = r"C:\\data\\insurance\\output\\basic_stats.xlsx"


# 원본 필수 컬럼
REQUIRED_SOURCE_COLUMNS = {
    "CALL_ID",
    "CUST_ID",
    "WHO",
    "STT_ID",
    "DATE_TIME",
    "STT_ONLY",
}

# 메타데이터 권장 컬럼(없어도 동작)
OPTIONAL_METADATA_COLUMNS = [
    "계약번호",
    "지급유형명",
    "계약상태명",
    "상담사명",
    "상담사_분류",
    "상담사_분류2",
]


# ---------------------------------
# 공통 유틸
# ---------------------------------
def normalize_whitespace(value: object) -> object:
    """문자열 공백 표준화(앞뒤 trim + 다중 공백 1칸)."""
    if isinstance(value, str):
        value = re.sub(r"\s+", " ", value).strip()
        return value
    return value


def safe_word_count(text: str) -> int:
    """단어 수 계산(공백 기준)."""
    if not isinstance(text, str) or not text.strip():
        return 0
    return len(text.split())


def safe_sent_count(text: str) -> int:
    """문장 수 계산(마침표/물음표/느낌표 + 줄바꿈 기준)."""
    if not isinstance(text, str) or not text.strip():
        return 0
    chunks = re.split(r"[.!?\n]+", text)
    return len([c for c in chunks if c.strip()])


def estimate_duration_from_text(word_count: pd.Series, char_count: pd.Series) -> pd.Series:
    """텍스트 기반 발화 시간 추정치(초).

    - 기본 가정: 초당 2.5 단어
    - 백업 가정: 글자수 기반(초당 8자)
    """
    word_based = word_count / 2.5
    char_based = char_count / 8.0
    est = np.where(word_count > 0, word_based, char_based)
    est = pd.Series(est, index=word_count.index).fillna(1.0)
    return est.clip(lower=1.0, upper=30.0)


# ---------------------------------
# 로딩/정제
# ---------------------------------
def load_excel(path: str, sheet_name: str | int = 0) -> pd.DataFrame:
    """엑셀 로드."""
    return pd.read_excel(path, sheet_name=sheet_name)


def clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """전 컬럼 공백 정리 + 결측 문자열 처리."""
    out = df.copy()
    out.columns = [normalize_whitespace(c) if isinstance(c, str) else c for c in out.columns]

    for col in out.columns:
        if pd.api.types.is_object_dtype(out[col]):
            out[col] = out[col].map(normalize_whitespace)
            out[col] = out[col].replace({"": np.nan, "None": np.nan, "nan": np.nan})
    return out


def validate_required_columns(df: pd.DataFrame, required_cols: set[str], name: str) -> None:
    missing = sorted(required_cols - set(df.columns))
    if missing:
        raise ValueError(f"[{name}] 필수 컬럼 누락: {missing}")


# ---------------------------------
# 전처리 메인
# ---------------------------------
def build_utterance_level_df(source_df: pd.DataFrame, metadata_df: pd.DataFrame) -> pd.DataFrame:
    """발화 레벨 전처리 + 메타데이터 결합."""
    src = clean_dataframe(source_df)
    meta = clean_dataframe(metadata_df)

    validate_required_columns(src, REQUIRED_SOURCE_COLUMNS, "source_df")

    # 표준화: CUST_ID -> 고객ID
    src = src.rename(columns={"CUST_ID": "고객ID"})

    # WHO 값 정리(C/E 외 값은 그대로 두되 대문자화)
    src["WHO"] = src["WHO"].astype(str).str.upper().str.strip()

    # DATE_TIME 변환
    src["DATE_TIME"] = pd.to_datetime(src["DATE_TIME"], errors="coerce")

    # 텍스트 결측 처리
    src["STT_ONLY"] = src["STT_ONLY"].fillna("").astype(str)

    # 메타 결합 키 우선순위: CALL_ID, 고객ID
    join_key = None
    if "CALL_ID" in meta.columns:
        join_key = "CALL_ID"
    elif "고객ID" in meta.columns:
        join_key = "고객ID"
    elif "CUST_ID" in meta.columns:
        meta = meta.rename(columns={"CUST_ID": "고객ID"})
        join_key = "고객ID"

    if join_key is not None:
        # 실제 존재하는 메타 컬럼만 사용
        meta_cols = [join_key] + [c for c in OPTIONAL_METADATA_COLUMNS if c in meta.columns]
        meta_use = meta.loc[:, meta_cols].drop_duplicates(subset=[join_key])
        src = src.merge(meta_use, on=join_key, how="left")

    # CALL_ID, DATE_TIME 기준 정렬(동시각은 STT_ID로 보조 정렬)
    sort_cols = ["CALL_ID", "DATE_TIME", "STT_ID"]
    src = src.sort_values(sort_cols, kind="mergesort").reset_index(drop=True)

    # turn index
    src["turn_idx"] = src.groupby("CALL_ID").cumcount() + 1
    src["speaker_turn_idx"] = src.groupby(["CALL_ID", "WHO"]).cumcount() + 1

    # 텍스트 파생
    src["char_count"] = src["STT_ONLY"].str.len()
    src["word_count"] = src["STT_ONLY"].map(safe_word_count)
    src["sent_count"] = src["STT_ONLY"].map(safe_sent_count)

    # prev/next 화자
    src["prev_who"] = src.groupby("CALL_ID")["WHO"].shift(1)
    src["next_who"] = src.groupby("CALL_ID")["WHO"].shift(-1)
    src["turn_change_flag"] = (src["WHO"] != src["prev_who"]).astype(int)
    src.loc[src["turn_idx"] == 1, "turn_change_flag"] = 0

    # 발화 시간 duration_sec
    # 1) 다음 발화와의 시간차(동일 CALL_ID)
    next_time = src.groupby("CALL_ID")["DATE_TIME"].shift(-1)
    delta_sec = (next_time - src["DATE_TIME"]).dt.total_seconds()

    # 비정상 값 제거 (음수/너무 큼)
    delta_sec = delta_sec.where((delta_sec >= 0) & (delta_sec <= 300))

    # 2) 텍스트 기반 추정
    est_sec = estimate_duration_from_text(src["word_count"], src["char_count"])

    # 3) 실제 차이가 있으면 우선, 없으면 추정
    src["duration_sec"] = delta_sec.fillna(est_sec)

    # 결측/이상값 보정
    src["duration_sec"] = src["duration_sec"].fillna(1.0).clip(lower=0.5, upper=300)

    return src


def build_call_level_df(utt_df: pd.DataFrame) -> pd.DataFrame:
    """발화 레벨을 통화 레벨로 집계."""
    df = utt_df.copy()

    # 통화 시작/종료
    call_time = (
        df.groupby("CALL_ID", as_index=False)
        .agg(call_start_time=("DATE_TIME", "min"), call_end_time=("DATE_TIME", "max"))
    )
    call_time["call_duration_sec"] = (
        call_time["call_end_time"] - call_time["call_start_time"]
    ).dt.total_seconds()

    # 기본 turn/텍스트 집계
    base_agg = (
        df.groupby("CALL_ID", as_index=False)
        .agg(
            total_turn_count=("turn_idx", "max"),
            pure_consulting_sec=("duration_sec", "sum"),
            avg_char_per_turn=("char_count", "mean"),
            avg_word_per_turn=("word_count", "mean"),
        )
    )

    # 화자별 집계
    who_agg = (
        df.pivot_table(
            index="CALL_ID",
            columns="WHO",
            values=["turn_idx", "char_count", "word_count", "duration_sec"],
            aggfunc={"turn_idx": "count", "char_count": "sum", "word_count": "sum", "duration_sec": "sum"},
            fill_value=0,
        )
        .sort_index(axis=1)
    )

    # MultiIndex 컬럼 평탄화
    who_agg.columns = [f"{v}_{k}" for v, k in who_agg.columns]
    who_agg = who_agg.reset_index()

    # 이름 통일(C=고객, E=상담사)
    rename_map = {
        "turn_idx_C": "customer_turn_count",
        "turn_idx_E": "agent_turn_count",
        "char_count_C": "char_count_customer",
        "char_count_E": "char_count_agent",
        "word_count_C": "word_count_customer",
        "word_count_E": "word_count_agent",
        "duration_sec_C": "duration_customer_sec",
        "duration_sec_E": "duration_agent_sec",
    }
    who_agg = who_agg.rename(columns=rename_map)

    # ars/silence/hold는 별도 이벤트 컬럼이 없으므로 0 기본값
    final = call_time.merge(base_agg, on="CALL_ID", how="left").merge(who_agg, on="CALL_ID", how="left")
    for c in ["ars_sec", "silence_sec", "hold_sec"]:
        final[c] = 0.0

    # 평균(고객/상담사)
    final["avg_customer_char_per_turn"] = np.where(
        final.get("customer_turn_count", 0) > 0,
        final.get("char_count_customer", 0) / final.get("customer_turn_count", 1),
        0,
    )
    final["avg_agent_char_per_turn"] = np.where(
        final.get("agent_turn_count", 0) > 0,
        final.get("char_count_agent", 0) / final.get("agent_turn_count", 1),
        0,
    )

    # call_duration_sec 결측/음수 보정(날짜 파싱 실패 대비)
    final["call_duration_sec"] = final["call_duration_sec"].fillna(final["pure_consulting_sec"])
    final["call_duration_sec"] = final["call_duration_sec"].clip(lower=0)

    # 상담사 분석용 컬럼(있으면 대표값으로 보존)
    extra_cols = [c for c in ["상담사명", "상담사_분류", "상담사_분류2"] if c in df.columns]
    if extra_cols:
        extra = df.groupby("CALL_ID", as_index=False)[extra_cols].agg(lambda s: s.dropna().iloc[0] if s.dropna().any() else np.nan)
        final = final.merge(extra, on="CALL_ID", how="left")

    # 컬럼 순서 정리
    ordered_cols = [
        "CALL_ID",
        "call_start_time",
        "call_end_time",
        "call_duration_sec",
        "pure_consulting_sec",
        "ars_sec",
        "silence_sec",
        "hold_sec",
        "total_turn_count",
        "customer_turn_count",
        "agent_turn_count",
        "char_count_customer",
        "char_count_agent",
        "word_count_customer",
        "word_count_agent",
        "duration_customer_sec",
        "duration_agent_sec",
        "avg_char_per_turn",
        "avg_word_per_turn",
        "avg_customer_char_per_turn",
        "avg_agent_char_per_turn",
        "상담사명",
        "상담사_분류",
        "상담사_분류2",
    ]
    existing_cols = [c for c in ordered_cols if c in final.columns]
    remaining_cols = [c for c in final.columns if c not in existing_cols]
    final = final[existing_cols + remaining_cols]

    return final


def make_basic_stats(utt_df: pd.DataFrame, call_df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """기초 통계(요약/결측/화자 분포)."""
    utt_stats = utt_df[["char_count", "word_count", "sent_count", "duration_sec"]].describe().T
    call_stats = call_df[[c for c in ["call_duration_sec", "pure_consulting_sec", "total_turn_count"] if c in call_df.columns]].describe().T

    who_dist = utt_df["WHO"].value_counts(dropna=False).rename_axis("WHO").reset_index(name="count")
    missing_ratio = (
        utt_df.isna().mean().sort_values(ascending=False).rename("missing_ratio").reset_index(names="column")
    )

    return {
        "utterance_stats": utt_stats,
        "call_stats": call_stats,
        "who_distribution": who_dist,
        "utterance_missing_ratio": missing_ratio,
    }


def save_outputs(
    utt_df: pd.DataFrame,
    call_df: pd.DataFrame,
    stats_dict: dict[str, pd.DataFrame],
    cfg: PipelineConfig,
) -> None:
    """엑셀 결과 저장."""
    Path(cfg.output_utterance_excel_path).parent.mkdir(parents=True, exist_ok=True)
    Path(cfg.output_call_excel_path).parent.mkdir(parents=True, exist_ok=True)
    Path(cfg.output_basic_stats_excel_path).parent.mkdir(parents=True, exist_ok=True)

    utt_df.to_excel(cfg.output_utterance_excel_path, index=False)
    call_df.to_excel(cfg.output_call_excel_path, index=False)

    with pd.ExcelWriter(cfg.output_basic_stats_excel_path) as writer:
        for sheet, df in stats_dict.items():
            df.to_excel(writer, sheet_name=sheet[:31], index=False)


# ---------------------------------
# 실행 진입점
# ---------------------------------
def run_pipeline(cfg: PipelineConfig) -> tuple[pd.DataFrame, pd.DataFrame]:
    source_df = load_excel(cfg.source_excel_path, cfg.source_sheet_name)
    metadata_df = load_excel(cfg.metadata_excel_path, cfg.metadata_sheet_name)

    utterance_df = build_utterance_level_df(source_df, metadata_df)
    call_df = build_call_level_df(utterance_df)
    stats_dict = make_basic_stats(utterance_df, call_df)

    save_outputs(utterance_df, call_df, stats_dict, cfg)

    return utterance_df, call_df


if __name__ == "__main__":
    # 필요 시 아래 경로만 수정해서 실행하세요.
    config = PipelineConfig(
        source_excel_path=r"C:\\data\\insurance\\raw_stt.xlsx",
        metadata_excel_path=r"C:\\data\\insurance\\metadata.xlsx",
        output_utterance_excel_path=r"C:\\data\\insurance\\output\\utterance_level_output.xlsx",
        output_call_excel_path=r"C:\\data\\insurance\\output\\call_level_output.xlsx",
        output_basic_stats_excel_path=r"C:\\data\\insurance\\output\\basic_stats.xlsx",
    )

    utt, call = run_pipeline(config)
    print("전처리 완료")
    print(f"발화 레벨 건수: {len(utt):,}")
    print(f"통화 레벨 건수: {len(call):,}")
