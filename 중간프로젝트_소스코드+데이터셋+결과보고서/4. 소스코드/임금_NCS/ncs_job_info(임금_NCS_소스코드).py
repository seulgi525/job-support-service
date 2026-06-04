# ================================================================
# ncs_job_info.py
# 역할: v3 파일과 임금 파일을 읽어서 직무별 자격증/역량/임금 정보 출력
# 실행: python ncs_job_info.py  (ncs_parse.py 먼저 실행해서 v3 파일 생성 필요)
# 입력: 20260424_ncs직무기술서_v3.xlsx / 20260424_임금직업포털_v1.xlsx
# ================================================================

import pandas as pd

# 파일 경로 (같은 폴더에 있으면 파일명만 적으면 됨)
V3_FILE   = "20260424_ncs직무기술서_v3.xlsx"
WAGE_FILE = "20260424_임금직업포털_v1.xlsx"

# 데이터 불러오기
df_parsed = pd.read_excel(V3_FILE, sheet_name="ncs직무기술서_파싱")
df_cert   = pd.read_excel(V3_FILE, sheet_name="자격증_빈도")
df_wage   = pd.read_excel(WAGE_FILE, sheet_name="직업별임금")

# 경력구간 정렬 순서
경력구간_순서 = ["신입", "주니어", "미들", "시니어"]

# 직무별 핵심 NCS 카테고리 (중요도 높은 순)
핵심카테고리 = {
    "데이터분석가": ["빅데이터분석", "DB엔지니어링", "빅데이터기획"],
    "백엔드개발자": ["응용SW엔지니어링", "SW아키텍처", "PaaS엔지니어링"],
}


# ----------------------------------------------------------------
# 함수 1. 직무별 자격증 TOP 10
#   경력구간 무관하게 직무 전체에서 가장 많이 등장한 자격증 순으로 반환
# ----------------------------------------------------------------
def get_top_certs(job, top_n=10):
    return (
        df_cert[df_cert["job_name"] == job]
        .groupby("certification")["count"].sum()
        .reset_index()
        .sort_values("count", ascending=False)
        .head(top_n)
    )


# ----------------------------------------------------------------
# 함수 2. 직무 기본 핵심 역량 TOP 6
#   ability_level 5~6 (실무 단독 수행 수준) 기준으로 추출
#   핵심 카테고리 우선 정렬 후 카테고리별 최대 2개씩
#   ※ 경력구간별 맞춤 역량 → ncs_parse.py의 get_top_abilities() 사용
# ----------------------------------------------------------------
def get_base_abilities(job, top_n=6, max_per_cat=2):
    우선카테고리 = 핵심카테고리.get(job, [])

    # ability_level 5~6 필터 (실무 수준 역량만)
    후보 = (
        df_parsed[
            (df_parsed["job_name"] == job) &
            (df_parsed["ability_level"].between(5, 6))
        ]
        .drop_duplicates(subset=["ability_name"])
    )

    # 카테고리 우선순위 순으로 각 최대 2개씩 뽑기
    결과 = []
    for cat in 우선카테고리:
        cat_df = 후보[후보["ncs_category"] == cat].sort_values("ability_level", ascending=False)
        결과.append(cat_df.head(max_per_cat))

    if not 결과:
        return pd.DataFrame()

    return pd.concat(결과).head(top_n)[["ncs_category", "ability_name"]]


# ----------------------------------------------------------------
# 함수 3. 직무별 경력구간 임금 분포 (단위: 만원)
# ----------------------------------------------------------------
def get_salary_table(job):
    job_df = df_wage[df_wage["job_name"] == job].copy()

    # 경력구간 순서 고정 (신입→주니어→미들→시니어)
    job_df["career_level"] = pd.Categorical(job_df["career_level"], categories=경력구간_순서, ordered=True)
    job_df = job_df.sort_values("career_level")

    levels = job_df["career_level"].tolist()
    rows = {
        "하위 25%": [int(v / 10000) for v in job_df["q1_salary"]],
        "중간값":   [int(v / 10000) for v in job_df["median_salary"]],
        "평균":     [int(v / 10000) for v in job_df["avg_salary"]],
        "상위 25%": [int(v / 10000) for v in job_df["q3_salary"]],
    }
    return levels, rows


# ----------------------------------------------------------------
# 출력 확인 (python ncs_job_info.py 실행 시 아래 내용 출력)
# ----------------------------------------------------------------
for job in ["데이터분석가", "백엔드개발자"]:
    print(f"{'='*52}")
    print(f"  {job} 직무 기본 정보")
    print(f"{'='*52}")

    print(f"\n  [자격증 TOP 10]\n")
    for i, row in enumerate(get_top_certs(job).itertuples(), 1):
        print(f"  {i:>2}위  {row.certification}")

    print(f"\n  [핵심 역량 TOP 6]\n")
    for _, row in get_base_abilities(job).iterrows():
        print(f"  {row['ncs_category']} - {row['ability_name']}")

    print(f"\n  [임금 분포 (단위: 만원)]\n")
    levels, salary_rows = get_salary_table(job)
    col_w = 10
    print(f"  {'':10}" + "".join(f"{lv:>{col_w}}" for lv in levels))
    print(f"  {'─'*52}")
    for label, vals in salary_rows.items():
        print(f"  {label:<10}" + "".join(f"{v:>{col_w},}" for v in vals))

    print()
