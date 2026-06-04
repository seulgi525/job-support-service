# ================================================================
# ncs_parse.py
# 역할: NCS 원본 엑셀을 읽어서 서비스에서 쓰기 좋게 정리하고 저장
# 실행: python ncs_parse.py
# 입력: 20260426_ncs직무기술서_v2.xlsx  (원본)
# 출력: 20260424_ncs직무기술서_v3.xlsx  (시트 2개 — 파싱결과 + 자격증빈도)
# ================================================================

import pandas as pd
import re

# ── 파일 경로 설정 (같은 폴더에 있으면 파일명만 적으면 됨) ──────
INPUT_FILE  = "20260426_ncs직무기술서_v2.xlsx"
OUTPUT_FILE = "20260424_ncs직무기술서_v3.xlsx"


# ----------------------------------------------------------------
# STEP 1. 원본 파일 불러오기
# ----------------------------------------------------------------
df = pd.read_excel(INPUT_FILE, sheet_name="ncs직무기술서")
df = df.dropna(axis=1, how="all")   # 완전히 비어 있는 컬럼 제거


# ----------------------------------------------------------------
# STEP 2. 경력구간 만들기
#   우선순위 1: exp_min(최소 경력 연수)이 있으면 그것 기준
#   우선순위 2: exp_min이 없으면 ability_level(NCS 수준) 기준으로 보완
# ----------------------------------------------------------------
def 경력구간_by_exp(exp_min):
    """최소 경력 연수 → 신입/주니어/미들/시니어로 변환"""
    if pd.isna(exp_min): return None
    v = int(exp_min)
    if v < 1:   return "신입"
    elif v < 3: return "주니어"
    elif v < 5: return "미들"
    else:       return "시니어"

def 경력구간_by_level(ability_level):
    """NCS 수준(1~8) → 신입/주니어/미들/시니어 (exp_min 없을 때 보완용)"""
    if pd.isna(ability_level): return None
    v = int(ability_level)
    if v <= 4:   return "신입"
    elif v == 5: return "주니어"
    elif v == 6: return "미들"
    else:        return "시니어"

# exp_min을 먼저 쓰고, 없으면 ability_level로 채움
df["career_level"] = df.apply(
    lambda r: 경력구간_by_exp(r["exp_min"]) or 경력구간_by_level(r["ability_level"]),
    axis=1
)
df["career_level_source"] = df.apply(
    lambda r: "ability_level" if pd.isna(r["exp_min"]) else "exp_min",
    axis=1
)


# ----------------------------------------------------------------
# STEP 3. 자격증 정리
#   한 칸에 여러 자격증이 쉼표로 묶여 있음 → 자격증마다 한 행으로 분리
#   표기 통일: 괄호 있는 명칭("데이터 분석 전문가(ADP)")을 기준으로
#             괄호 없는 표기("데이터분석전문가")를 통일
# ----------------------------------------------------------------
def 자격증_분리(value):
    """쉼표로 묶인 자격증 문자열 → 리스트로 분리"""
    if pd.isna(value) or str(value).strip() == "":
        return [None]
    return [c.strip() for c in str(value).split(",") if c.strip()]

df["cert_list"] = df["certifications"].apply(자격증_분리)

# 한 행에 여러 자격증 → 자격증마다 한 행으로 펼치기
df_exploded = df.explode("cert_list").rename(columns={"cert_list": "certification"})

# "명칭(약칭)" 형식 자격증을 기준으로 표기 통일 사전 생성
# 예) "데이터 분석 전문가(ADP)" 발견 시 → 키: "데이터분석전문가" → 값: 전체 명칭
표기통일_사전 = {}
for cert in df_exploded["certification"].dropna().unique():
    if "(" in cert:
        이름부분 = re.sub(r"\(.*?\)", "", cert).strip()   # 괄호 제거
        키 = 이름부분.replace(" ", "")                    # 공백 제거
        표기통일_사전[키] = cert

def 자격증_정규화(cert):
    """자격증 표기를 통일된 명칭으로 변환 (사전에 없으면 원래 값 유지)"""
    if pd.isna(cert): return cert
    키 = str(cert).replace(" ", "")
    return 표기통일_사전.get(키, cert)

df_exploded["certification"] = df_exploded["certification"].apply(자격증_정규화)

# 불필요한 원본 컬럼 제거 후 인덱스 정리
df_final = df_exploded.drop(columns=["certifications"], errors="ignore").reset_index(drop=True)
df_final["id"] = df_final.index + 1


# ----------------------------------------------------------------
# STEP 4. 자격증 빈도 집계
#   직무 + 경력구간 + 자격증별로 몇 번 나왔는지 세기
#   → 나중에 자격증 TOP 10 뽑을 때 사용
# ----------------------------------------------------------------
df_cert_count = (
    df_final[df_final["certification"].notna()]
    .groupby(["job_name", "career_level", "certification"])
    .size()
    .reset_index(name="count")
    .sort_values(["job_name", "career_level", "count"], ascending=[True, True, False])
)


# ----------------------------------------------------------------
# STEP 5. 결과 저장 (엑셀 2개 시트)
# ----------------------------------------------------------------
with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    df_final.to_excel(writer, sheet_name="ncs직무기술서_파싱", index=False)
    df_cert_count.to_excel(writer, sheet_name="자격증_빈도", index=False)

print(f"저장 완료: {OUTPUT_FILE}")
print(f"  ncs직무기술서_파싱 시트: {len(df_final)}행")
print(f"  자격증_빈도 시트:        {len(df_cert_count)}행")

# 저장 후 결과 확인용 출력
print("\n=== 데이터분석가 자격증 TOP 10 ===")
top10 = (
    df_cert_count[df_cert_count["job_name"] == "데이터분석가"]
    .groupby("certification")["count"].sum()
    .sort_values(ascending=False).head(10)
)
for i, (cert, cnt) in enumerate(top10.items(), 1):
    print(f"  {i:>2}위  {cert}")


# ================================================================
# 핵심 역량 TOP 6 추출 함수
# ncs_job_info.py 및 통합 코드에서 import해서 사용
# ================================================================
경력구간_순서 = ["신입", "주니어", "미들", "시니어"]

# 신입은 기초 역량(낮은 레벨)부터, 주니어 이상은 고급 역량(높은 레벨)부터 정렬
정렬방향 = {"신입": True, "주니어": False, "미들": False, "시니어": False}

def get_top_abilities(job, career_level, top_n=6, max_per_cat=2):
    """
    직무와 경력구간에 맞는 NCS 핵심 역량 TOP 6를 반환
    - job: '데이터분석가' 또는 '백엔드개발자'
    - career_level: '신입' / '주니어' / '미들' / '시니어'
    - 해당 경력구간 데이터 없으면 가장 가까운 구간으로 대체
    반환값: (역량 DataFrame, 참고 안내 문구)
    """
    idx = 경력구간_순서.index(career_level)

    # 해당 구간부터 가까운 순으로 탐색 순서 만들기
    # 예) 미들 → [미들, 주니어, 시니어, 신입] 순으로 탐색
    탐색순서 = []
    for i in range(len(경력구간_순서)):
        if idx - i >= 0:
            탐색순서.append(경력구간_순서[idx - i])
        if i != 0 and idx + i < len(경력구간_순서):
            탐색순서.append(경력구간_순서[idx + i])

    사용구간, 후보 = None, pd.DataFrame()
    for lv in 탐색순서:
        후보 = df_final[
            (df_final["job_name"] == job) &
            (df_final["career_level"] == lv)
        ].drop_duplicates(subset=["ability_name"])
        if not 후보.empty:
            사용구간 = lv
            break

    # 다른 경력구간 데이터를 참고했을 때 안내 문구 생성
    안내문구 = None
    if 사용구간 and 사용구간 != career_level:
        if 경력구간_순서.index(career_level) < 경력구간_순서.index(사용구간):
            안내문구 = f"앞으로 쌓아야 할 역량이에요 ({사용구간} 기준 참고)"
        else:
            안내문구 = f"현재 유지해야 할 역량이에요 ({사용구간} 기준 참고)"

    # NCS 카테고리별 최대 max_per_cat개씩 뽑아서 합치기
    ascending = 정렬방향[career_level]
    결과 = []
    for cat in 후보["ncs_category"].unique():
        cat_df = 후보[후보["ncs_category"] == cat].sort_values("ability_level", ascending=ascending)
        결과.append(cat_df.head(max_per_cat))

    최종 = pd.concat(결과).sort_values("ability_level", ascending=ascending).head(top_n)
    return 최종[["ncs_category", "ability_name"]], 안내문구
