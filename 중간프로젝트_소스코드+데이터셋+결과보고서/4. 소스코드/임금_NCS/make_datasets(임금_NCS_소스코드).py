"""
make_datasets.py  —  ML용 데이터셋 생성
══════════════════════════════════════════════════════════════
목적:
    채용공고 통합 점수(company_score_심화형.xlsx)와
    기업 리뷰 상세 데이터(review_analysis_table_final.xlsx)를 병합,
    Orange 기반 분류 모델 학습에 바로 투입 가능한
    ml_dataset.csv를 생성합니다.

실행:
    python make_datasets.py

입력 파일:
    - 통합/company_score_심화형.xlsx       (472행, 27컬럼)
    - 리뷰분석팀/review_analysis_table_final.xlsx  (433행, 33컬럼)

출력 파일:
    - 통합/ml_dataset.csv                 (472행, 피처 + 타겟)

타겟:
    final_label   추천=2 / 조건부 추천=1 / 비추천=0
══════════════════════════════════════════════════════════════
"""

import ast
import re
import pandas as pd

# ── 경로 설정 ──────────────────────────────────────────────
BASE     = r"C:\Users\itwill\중간프로젝트\중간프로젝트"
ADV_PATH = rf"{BASE}\통합\company_score_심화형.xlsx"
REV_PATH = rf"{BASE}\리뷰분석팀\review_analysis_table_final.xlsx"
OUT_PATH = rf"{BASE}\통합\ml_dataset.csv"
# ──────────────────────────────────────────────────────────


# ──────────────────────────────────────────────────────────
# 파싱 헬퍼 함수
# ──────────────────────────────────────────────────────────

def parse_list_column(val) -> int:
    """
    skill_list / cert_list 컬럼 파싱 → 항목 수 반환.
    저장 형식: "['Python', 'SQL']" 또는 "[]"
    """
    if pd.isna(val):
        return 0
    try:
        lst = ast.literal_eval(str(val))
        return len(lst) if isinstance(lst, list) else 0
    except Exception:
        # 파싱 실패 시 쉼표 기준 추정
        return len(str(val).split(",")) if str(val).strip() not in ("", "[]") else 0


def parse_career(text: str) -> dict:
    """
    career_condition 텍스트 → {career_open, career_min_years}

    career_open
        1 = 신입 지원 가능  (신입 단독 / 신입·경력 / 무관 등)
        0 = 경력만 받음

    career_min_years
        공고가 요구하는 최소 경력(년).  신입가능이면 0.
        "경력 2년이상" → 2, "경력 3~10년" → 3, "경력" → 1 (단서 없으면 1년으로 처리)
    """
    if pd.isna(text):
        return {"career_open": 1, "career_min_years": 0}

    t = str(text).strip()

    # ── 신입 가능 여부 판정 ─────────────────────────────────
    open_keywords = ["신입", "무관", "년수무관"]
    career_open = 1 if any(k in t for k in open_keywords) else 0

    # ── 최소 경력 연수 추출 ────────────────────────────────
    # 1순위: "X년이상", "X년↑", "X년 ↑"
    m = re.search(r"(\d+)\s*년?\s*(이상|↑)", t)
    if m:
        career_min_years = int(m.group(1))
        return {"career_open": career_open, "career_min_years": career_min_years}

    # 2순위: "X~Y년" → X를 최솟값으로
    m = re.search(r"(\d+)\s*[~～]\s*\d+\s*년", t)
    if m:
        career_min_years = int(m.group(1))
        return {"career_open": career_open, "career_min_years": career_min_years}

    # 3순위: 신입 가능이면 0, 경력 단독이면 1
    if career_open:
        return {"career_open": 1, "career_min_years": 0}
    else:
        return {"career_open": 0, "career_min_years": 1}


def parse_education(text: str) -> int:
    """
    education_condition 텍스트 → 숫자 레벨.

    0 = 학력무관 / 정보없음
    1 = 고졸이상
    2 = 초대졸(2·3년제) 이상
    3 = 대졸(4년제) 이상
    4 = 석사 이상
    5 = 박사 이상
    """
    if pd.isna(text):
        return 0
    t = str(text).strip()

    if "박사" in t:
        return 5
    if "석사" in t:
        return 4
    if "4년제" in t or ("대졸이상" in t and "2,3년제" not in t and "초" not in t):
        return 3
    if "초대졸" in t or "2,3년제" in t or "2년제" in t or "전문대" in t:
        return 2
    if "고교" in t or "고졸" in t:
        return 1
    # 학력무관 / 정보없음 / 기타
    return 0


def encode_job(job: str) -> int:
    """직무 인코딩: 데이터 분석가=0 / 백엔드 개발자=1"""
    return 0 if "분석" in str(job) else 1


def encode_region(region: str) -> int:
    """
    지역 수도권 여부 인코딩.
    1 = 수도권 (서울·경기·인천)
    0 = 비수도권
    """
    metro = {"서울", "경기", "인천"}
    return 1 if str(region).strip() in metro else 0


def encode_label(grade: str) -> int:
    """
    final_grade → final_label (타겟 변수).
    추천=2 / 조건부 추천=1 / 비추천=0

    주의: "비추천"에도 "추천"이 포함되므로
          "조건부" → "비추천" 순으로 검사 후 마지막에 "추천" 단독 처리.
    """
    g = str(grade).strip()
    if "조건부" in g:
        return 1
    if "비추천" in g:
        return 0
    if "추천" in g:
        return 2
    return 0   # fallback: 알 수 없는 값은 비추천으로 처리


# ──────────────────────────────────────────────────────────
# 메인 처리 로직
# ──────────────────────────────────────────────────────────

def main():
    print("=" * 55)
    print("  make_datasets.py  -  ML 데이터셋 생성")
    print("=" * 55)

    # ── 1. 파일 읽기 ──────────────────────────────────────
    print("\n[1] 파일 읽기")
    adv = pd.read_excel(ADV_PATH)
    rev = pd.read_excel(REV_PATH)
    print(f"  company_score_심화형 : {len(adv)}행")
    print(f"  review_analysis      : {len(rev)}행")

    # ── 2. 리뷰 상세 피처 추출 ───────────────────────────
    # company_score_심화형에는 리뷰 요약 6개 컬럼만 있음
    # → review_analysis_table_final에서 ABSA 도메인 점수 전체를 가져온다
    print("\n[2] 리뷰 상세 피처 조인")

    rev_detail_cols = [
        "normalized_company_name",
        # 별점 도메인
        "overall_score", "welfare_score", "worklife_score",
        "culture_score", "promotion_score", "management_score",
        "rate_recommend", "rate_growth",
        # ABSA 감성 카운트
        "welfare_pos_count", "welfare_neg_count",
        "growth_pos_count",  "growth_neg_count",
        "worklife_pos_count","worklife_neg_count",
        "culture_pos_count", "culture_neg_count",
        "jobfit_pos_count",  "jobfit_neg_count",
        "salary_pos_count",  "salary_neg_count",
        "stability_pos_count","stability_neg_count",
        # 성향 사전계산 점수
        "q1_preference_score", "q2_risk_score", "q3_fit_score",
        # 감성 종합
        "review_sentiment_score",
    ]
    rev_slim = rev[rev_detail_cols].copy()

    # 중복 기업명 → 첫 번째 사용 (동일 기업 여러 직무 공고 존재 가능)
    rev_slim = rev_slim.drop_duplicates(subset="normalized_company_name", keep="first")

    merged = adv.merge(rev_slim, on="normalized_company_name", how="left")
    print(f"  조인 후 행수: {len(merged)}  / null 기업: {merged['overall_score'].isna().sum()}개")

    # ── 3. 피처 가공 ──────────────────────────────────────
    print("\n[3] 피처 가공")

    # 직무 인코딩
    merged["job_encoded"] = merged["job"].apply(encode_job)

    # 수도권 여부
    merged["is_metro"] = merged["region_sido"].apply(encode_region)

    # 경력 조건 파싱
    career_parsed = merged["career_condition"].apply(parse_career)
    merged["career_open"]      = career_parsed.apply(lambda x: x["career_open"])
    merged["career_min_years"] = career_parsed.apply(lambda x: x["career_min_years"])

    # 학력 조건 파싱
    merged["edu_level"] = merged["education_condition"].apply(parse_education)

    # 스킬·자격증 개수
    merged["skill_count_posting"] = merged["skill_list"].apply(parse_list_column)
    merged["cert_count_posting"]  = merged["cert_list"].apply(parse_list_column)

    # 타겟 변수
    merged["final_label"] = merged["final_grade"].apply(encode_label)

    print("  직무 인코딩, 수도권 여부, 경력·학력 파싱 완료")
    print(f"  skill_count_posting: 평균={merged['skill_count_posting'].mean():.1f}  "
          f"최대={merged['skill_count_posting'].max()}")
    print(f"  cert_count_posting : 평균={merged['cert_count_posting'].mean():.1f}  "
          f"최대={merged['cert_count_posting'].max()}")

    # ── 4. 최종 컬럼 선택 ─────────────────────────────────
    # ※ posting_fit_score 제외:
    #     서비스에서 사용자 입력 기반으로 실시간 계산되는 값.
    #     훈련 데이터의 기본값이 실사용 시나리오와 달라 데이터 누수 위험.
    #
    # ※ 식별자·텍스트 컬럼(posting_id, url, summary 등) 제외
    # ※ 등급 문자열(posting_grade, review_grade, final_grade) 제외 — 타겟 누수
    # ※ final_score 제외 — 타겟 직접 유도
    print("\n[4] 최종 컬럼 선택")

    ml_cols = [
        # ── 메타 (식별·참조용, 모델 입력 X) ────────────────
        "posting_id",
        "company_name",
        "normalized_company_name",
        "job",                      # 원본 텍스트 (참조용)
        "region_sido",              # 원본 텍스트 (참조용)

        # ── 범주형 피처 (인코딩 완료) ────────────────────
        "job_encoded",              # 0=데이터분석가 / 1=백엔드개발자
        "is_metro",                 # 1=수도권(서울·경기·인천) / 0=비수도권

        # ── 경력·학력 피처 ────────────────────────────────
        "career_open",              # 1=신입가능 / 0=경력만
        "career_min_years",         # 최소 요구 경력(년)
        "edu_level",                # 0=무관 ~ 5=박사

        # ── 공고 스펙 피처 ────────────────────────────────
        "skill_count_posting",      # 공고 요구 스킬 수
        "cert_count_posting",       # 공고 요구 자격증 수

        # ── 공고 점수 피처 ────────────────────────────────
        "posting_quality_score",    # 공고 품질 점수 (정보 충실도)
        "risk_signal_score",        # 위험 신호 점수 (높을수록 위험)
        "risk_signal_count",        # 위험 신호 개수
        "posting_final_score",      # 공고 최종 점수 (0~100)

        # ── 리뷰 기본 정보 ────────────────────────────────
        "review_count",             # 리뷰 수
        "review_reliability_score", # 신뢰도 점수 (0~1)

        # ── 리뷰 별점 도메인 ─────────────────────────────
        "overall_score",            # 종합 평점 (20~100)
        "welfare_score",            # 복지·급여 (20~100)
        "worklife_score",           # 워라밸 (20~100)
        "culture_score",            # 사내문화 (20~100)
        "promotion_score",          # 성장가능성 (20~100)
        "management_score",         # 경영진·리더십 (20~100)
        "rate_recommend",           # 추천 비율 (0~100%)
        "rate_growth",              # 성장 기대 비율 (0~100%)

        # ── ABSA 감성 카운트 ──────────────────────────────
        "welfare_pos_count",   "welfare_neg_count",
        "growth_pos_count",    "growth_neg_count",
        "worklife_pos_count",  "worklife_neg_count",
        "culture_pos_count",   "culture_neg_count",
        "jobfit_pos_count",    "jobfit_neg_count",
        "salary_pos_count",    "salary_neg_count",
        "stability_pos_count", "stability_neg_count",

        # ── 성향 사전계산 점수 ────────────────────────────
        "q1_preference_score",  # Q1 연봉·복지 선호 반영 점수
        "q2_risk_score",        # Q2 이직 위험 신호 점수
        "q3_fit_score",         # Q3 협업/독립 문화 궁합 점수

        # ── 감성 종합 ─────────────────────────────────────
        "review_sentiment_score",   # ABSA 감성 종합 점수

        # ── 리뷰 최종 점수 ────────────────────────────────
        "review_final_score",       # 리뷰 최종 점수 (0~100)

        # ── 타겟 변수 ─────────────────────────────────────
        "final_label",              # 0=비추천 / 1=조건부추천 / 2=추천
    ]

    # 실제 존재하는 컬럼만 선택 (안전장치)
    existing = [c for c in ml_cols if c in merged.columns]
    missing  = [c for c in ml_cols if c not in merged.columns]
    if missing:
        print(f"  [WARN] 누락 컬럼: {missing}")
    df_ml = merged[existing].copy()

    print(f"  최종 피처 수: {len(existing)}개  (타겟 1 + 메타 5 + 피처 {len(existing)-6}개)")

    # ── 5. 저장 ───────────────────────────────────────────
    print("\n[5] 저장")
    df_ml.to_csv(OUT_PATH, index=False, encoding="utf-8-sig")
    print(f"  저장 완료: {OUT_PATH}")
    print(f"  행수: {len(df_ml)}  컬럼수: {len(df_ml.columns)}")

    # ── 6. 요약 통계 ──────────────────────────────────────
    print("\n[6] 검수 요약")
    print("\n  [타겟 분포]")
    label_map = {0: "비추천", 1: "조건부 추천", 2: "추천"}
    for k, v in df_ml["final_label"].value_counts().sort_index().items():
        pct = v / len(df_ml) * 100
        print(f"    {k}({label_map[k]}): {v}개 ({pct:.1f}%)")

    print("\n  [NULL 현황]")
    null_cols = df_ml.isnull().sum()
    null_cols = null_cols[null_cols > 0]
    if null_cols.empty:
        print("    NULL 없음")
    else:
        print(null_cols.to_string())

    print("\n  [주요 피처 통계]")
    stat_cols = [
        "posting_quality_score", "risk_signal_score",
        "posting_final_score", "review_final_score",
        "overall_score", "review_reliability_score",
    ]
    print(df_ml[stat_cols].describe().round(2).to_string())

    print("\n  [직무 분포]")
    for job, cnt in df_ml["job"].value_counts().items():
        print(f"    {job}: {cnt}개")

    print("\n  [경력 조건]")
    print(f"    career_open=1(신입가능): {(df_ml['career_open']==1).sum()}개")
    print(f"    career_open=0(경력만)  : {(df_ml['career_open']==0).sum()}개")
    print(f"    career_min_years 평균  : {df_ml['career_min_years'].mean():.1f}년")

    print("\n완료!")
    return df_ml


if __name__ == "__main__":
    df = main()
