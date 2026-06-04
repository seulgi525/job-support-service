"""
integrate.py
────────────────────────────────────────────────────────────
목적:
    채용공고 점수(40%)와 기업 리뷰 점수(60%)를 통합해
    공고별 최종 점수 및 등급을 산출합니다.

    리뷰 데이터가 매핑된 공고(심화형)만 사용합니다.
    리뷰 없는 공고는 정보 부족으로 신뢰도가 낮아 제외합니다.

등급 기준:
    72점 이상  → 추천
        최종 통합 점수 분포 기준 상위 약 25%에 해당하는 공고.
        리뷰 단일 점수 기준이 아니라 공고+리뷰 통합 점수 기준으로 조정.

    60~72점   → 조건부 추천
        공고·리뷰 합산 시 점수가 중간으로 수렴하는 특성을 고려해
        비추천 기준을 55점 → 60점으로 상향 조정.
        합산 점수 중앙값(67점) 기준으로 유의미한 하위 구간을 구분.

    60점 미만  → 비추천

사용 방법:
    1. 경로 설정 섹션에서 파일 경로 확인
    2. python integrate.py 실행
    3. 결과 파일 생성:
       - company_score_심화형.xlsx  (리뷰 있는 공고만)

입력 파일:
    - posting_analysis_table_최종_테스트.xlsx  (시트: posting_scores)
    - review_analysis_table_final.xlsx

출력 파일:
    - company_score_심화형.xlsx
────────────────────────────────────────────────────────────
"""

from pathlib import Path

import pandas as pd

# ── 경로 설정 ─────────────────────────────────────────────
BASE      = r"C:\Users\itwill\중간프로젝트\중간프로젝트"
POSTING_PATH = rf"{BASE}\채용공고팀\posting_analysis_table_최종_테스트.xlsx"
REVIEW_PATH  = rf"{BASE}\리뷰분석팀\review_analysis_table_final.xlsx"
OUT_ADV      = rf"{BASE}\통합\company_score_심화형.xlsx"   # 리뷰 있는 공고만
# ─────────────────────────────────────────────────────────

# 최종 등급 기준
# - 추천 기준(72): 통합 점수 분포의 상위 25% 구간
# - 비추천 기준(60): 합산 점수 수렴 특성을 반영해 55→60으로 상향 조정
GRADE_RECOMMEND    = 72   # 이상 → 추천 (통합 점수 상위 25% 기준)
GRADE_CONDITIONAL  = 60   # 이상 → 조건부 추천 / 미만 → 비추천

# 통합 가중치
WEIGHT_POSTING = 0.40
WEIGHT_REVIEW  = 0.60


def validate_xlsx(path: str) -> None:
    file_path = Path(path)
    if not file_path.exists():
        raise FileNotFoundError(f"파일을 찾을 수 없습니다: {file_path}")

    with file_path.open("rb") as f:
        signature = f.read(2)

    if signature != b"PK":
        raise ValueError(
            "xlsx 파일 형식이 아닙니다. Excel에서 파일을 열고 "
            f"'다른 이름으로 저장'으로 다시 저장해주세요: {file_path}"
        )


def calc_final_grade(score: float) -> str:
    """최종 점수 → 등급 변환"""
    if score >= GRADE_RECOMMEND:
        return "추천"
    elif score >= GRADE_CONDITIONAL:
        return "조건부 추천"
    else:
        return "비추천"


def main():
    # ── 파일 읽기 ──────────────────────────────────────────
    print("파일 읽는 중...")
    validate_xlsx(POSTING_PATH)
    validate_xlsx(REVIEW_PATH)
    post = pd.read_excel(POSTING_PATH, sheet_name="posting_scores")
    rev  = pd.read_excel(REVIEW_PATH)

    # Unnamed 인덱스 컬럼 자동 제거 (이전 저장 시 index=True로 저장된 경우)
    post = post.loc[:, ~post.columns.str.startswith("Unnamed")]

    print(f"  공고 데이터:  {len(post)}행")
    print(f"  리뷰 데이터:  {len(rev)}행")

    # ── 리뷰 필요 컬럼만 추출 ─────────────────────────────
    # normalized_company_name 기준으로 공고와 조인
    rev_cols = [
        "normalized_company_name",
        "review_count",
        "review_reliability_score",
        "review_final_score",
        "review_grade",
        "review_summary",
    ]
    rev_slim = rev[rev_cols].copy()

    # ── 조인 (공고 기준 left join) ─────────────────────────
    merged = post.merge(rev_slim, on="normalized_company_name", how="left")

    # ── 리뷰 매핑된 공고만 사용 (심화형) ────────────────────
    # 리뷰 없는 공고는 정보 부족으로 신뢰도가 낮아 제외
    df_adv = merged[merged["review_final_score"].notna()].copy()
    print(f"\n  리뷰 매핑 공고 (사용): {len(df_adv)}개")
    print(f"  리뷰 없는 공고 (제외): {merged['review_final_score'].isna().sum()}개")

    # ── 통합 점수 계산 ────────────────────────────────────
    # final_score = 공고 40% + 리뷰 60%
    df_adv["final_score"] = (
        df_adv["posting_final_score"] * WEIGHT_POSTING +
        df_adv["review_final_score"]  * WEIGHT_REVIEW
    ).round(1)
    df_adv["final_grade"] = df_adv["final_score"].apply(calc_final_grade)

    # ── 컬럼 정리 ─────────────────────────────────────────
    # 기업형태/업종/급여: 없으면 "정보없음"으로 채움
    for col in ["기업형태", "업종", "급여"]:
        if col not in df_adv.columns:
            df_adv[col] = "정보없음"

    base_cols = [
        "posting_id", "company_name", "normalized_company_name",
        "job", "source", "region_sido", "시각화용_지역",
        "기업형태", "업종",
        "posting_title", "posting_url",
        "career_condition", "education_condition",
        "skill_list", "cert_list",
        "급여",
        # 공고 점수
        "posting_fit_score", "posting_quality_score",
        "risk_signal_score", "risk_signal_count", "risk_summary",
        "posting_final_score", "posting_grade",
        # 리뷰 점수
        "review_count", "review_reliability_score",
        "review_final_score", "review_grade", "review_summary",
        # 통합 결과
        "final_score", "final_grade",
    ]
    df_adv = df_adv[base_cols]

    # ── 저장 ──────────────────────────────────────────────
    try:
        df_adv.to_excel(OUT_ADV, index=False)
        print(f"\n저장 완료: {OUT_ADV}")
    except PermissionError:
        out_alt = OUT_ADV.replace(".xlsx", "_new.xlsx")
        df_adv.to_excel(out_alt, index=False)
        print(f"\n기존 파일이 열려 있어 새 파일로 저장 완료: {out_alt}")

    # ── 결과 요약 ─────────────────────────────────────────
    print("\n=== 등급 분포 ===")
    print(df_adv["final_grade"].value_counts())
    print(f"\n  점수 범위: {df_adv['final_score'].min()} ~ {df_adv['final_score'].max()}")


if __name__ == "__main__":
    main()
