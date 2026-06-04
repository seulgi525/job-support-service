import re
import unicodedata
from pathlib import Path
from difflib import SequenceMatcher
from itertools import combinations

import pandas as pd

# ============================================================
# 파일 경로 설정
# ============================================================
# 기본 설정:
# 이 파이썬 파일(.py)과 아래 2개 엑셀 파일이 같은 폴더에 있으면
# 경로를 수정하지 않아도 됩니다.
#
# 필요 파일:
#   - 사람인합본.xlsx
#   - 잡코리아합본.xlsx
#
# 예시 폴더 구조:
#   공고중복제거/
#   ├─ 01_filter_and_dedup_postings.py
#   ├─ 사람인합본.xlsx
#   └─ 잡코리아합본.xlsx
#
# 다른 폴더에 엑셀 파일이 있다면 아래 파일명 부분을 직접 경로로 수정하세요.
# 예:
#   SARAMIN_FILE = Path(r"C:\\Users\\사용자명\\Desktop\\사람인합본.xlsx")
#   JOBKOREA_FILE = Path(r"C:\\Users\\사용자명\\Desktop\\잡코리아합본.xlsx")
#   OUTPUT_FILE = Path(r"C:\\Users\\사용자명\\Desktop\\직무필터링_중복제거_대표공고.xlsx")
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
INPUT_DIR = Path(r"C:\Users\itwill\중간프로젝트\중간프로젝트\채용공고팀\기업명\20260508")
SARAMIN_FILE = INPUT_DIR / "사람인합본_머신러닝검증용.xlsx"
JOBKOREA_FILE = INPUT_DIR / "잡코리아합본_머신러닝검증용.xlsx"
OUTPUT_FILE = BASE_DIR / "직무필터링_중복제거_대표공고.xlsx"

MANUAL_COLUMNS = ["manual_decision", "delete_posting_ids"]

TARGET_JOB_NAME = "데이터 분석가"

JOB_KEYWORDS = [
    "데이터 분석", "데이터분석", "데이터 애널리스트", "데이터분석가", "data analyst",
    "데이터 사이언스", "데이터사이언스", "data scientist", "데이터 사이언티스트",
    "sql", "python", "파이썬", "r", "통계", "통계분석", "분석가", "분석 담당",
    "bi", "business intelligence", "대시보드", "dashboard", "tableau", "power bi", "powerbi",
    "looker", "시각화", "데이터 시각화", "리포트", "리포팅", "지표", "kpi",
    "머신러닝", "machine learning", "ml", "ai", "인공지능",
    "데이터 엔지니어", "data engineer", "데이터엔지니어", "데이터 파이프라인", "etl",
]

EXCLUDE_KEYWORDS = [
    "무료교육", "교육생", "연수생", "국비지원", "취업교육", "부트캠프", "훈련생",
    "강사", "교사", "튜터", "영업직", "텔레마케터", "고객상담", "콜센터",
]

TITLE_REMOVE_WORDS = [
    "채용", "모집", "공고", "구인", "지원", "상시", "수시", "정규직", "계약직", "인턴",
    "신입", "경력", "경력무관", "무관", "주니어", "시니어", "리드", "팀장", "담당자",
    "상반기", "하반기", "년", "월", "부문", "포지션", "대규모", "공채",
]

COMPANY_REMOVE_PATTERNS = [
    r"\(주\)", r"㈜", r"주식회사", r"\(유\)", r"유한회사", r"\(재\)", r"재단법인",
    r"\(사\)", r"사단법인", r"co\.?\s*ltd\.?", r"inc\.?"]

SIDO_KEYWORDS = {
    "서울": ["서울", "강남", "서초", "송파", "영등포", "마포", "성동", "강서", "금천", "구로", "종로", "중구"],
    "경기": ["경기", "성남", "분당", "판교", "수원", "용인", "고양", "부천", "안양", "화성", "광명", "하남"],
    "인천": ["인천"], "부산": ["부산"], "대구": ["대구"], "대전": ["대전"],
    "광주": ["광주"], "울산": ["울산"], "세종": ["세종"], "강원": ["강원"],
    "충북": ["충북", "청주"], "충남": ["충남", "천안", "아산"],
    "전북": ["전북", "전주"], "전남": ["전남"], "경북": ["경북"], "경남": ["경남", "창원"], "제주": ["제주"],
}

TECH_KEYWORDS = [
    "python", "파이썬", "sql", "r", "excel", "엑셀", "tableau", "powerbi", "power bi", "looker",
    "ga4", "google analytics", "빅쿼리", "bigquery", "mysql", "postgresql", "oracle", "spark",
    "hadoop", "airflow", "aws", "gcp", "azure", "머신러닝", "딥러닝", "ml", "ai",
]

MISSING_TEXT = {"", "정보없음", "정보 없음", "없음", "null", "nan", "none", "-"}


def clean_text(value):
    if pd.isna(value):
        return ""
    text = str(value)
    text = unicodedata.normalize("NFKC", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def normalize_company(name):
    text = clean_text(name).lower()
    for pattern in COMPANY_REMOVE_PATTERNS:
        text = re.sub(pattern, "", text, flags=re.I)
    text = re.sub(r"[^0-9a-zA-Z가-힣]", "", text)
    return text


def normalize_title(title):
    text = clean_text(title).lower()
    text = re.sub(r"\[[^\]]*\]|\([^\)]*\)|【[^】]*】", " ", text)
    text = re.sub(r"[0-9]{4}", " ", text)
    for word in TITLE_REMOVE_WORDS:
        text = text.replace(word.lower(), " ")
    text = re.sub(r"[^0-9a-zA-Z가-힣+#/. ]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def text_similarity(a, b):
    a = clean_text(a).lower()
    b = clean_text(b).lower()
    if not a or not b:
        return 0.0
    return SequenceMatcher(None, a, b).ratio()


def extract_sido(text):
    text = clean_text(text)
    if any(x in text for x in ["재택", "원격", "remote", "Remote"]):
        return "원격"
    if "전국" in text:
        return "전국"
    for sido, keys in SIDO_KEYWORDS.items():
        if any(k in text for k in keys):
            return sido
    return "미상"


def extract_sigungu(text):
    text = clean_text(text)
    match = re.search(r"([가-힣]+구|[가-힣]+시|[가-힣]+군)", text)
    return match.group(1) if match else ""


def career_bucket(text):
    text = clean_text(text)
    if any(k in text for k in ["경력무관", "무관", "신입·경력", "신입/경력"]):
        return -1
    if "신입" in text:
        return 0
    nums = [int(x) for x in re.findall(r"(\d+)\s*년", text)]
    if not nums:
        return -1
    n = min(nums)
    if n < 1:
        return 1
    if n <= 3:
        return 2
    if n <= 5:
        return 3
    if n <= 7:
        return 4
    return 5


def parse_date(value):
    text = clean_text(value)
    if not text:
        return pd.NaT
    match = re.search(r"(20\d{2})[.\-/년\s]+(\d{1,2})[.\-/월\s]+(\d{1,2})", text)
    if not match:
        return pd.NaT
    y, m, d = map(int, match.groups())
    return pd.Timestamp(year=y, month=m, day=d)


def is_always_open(value):
    text = clean_text(value)
    return any(k in text for k in ["상시", "채용 시", "채용시", "수시", "상시채용"])


def keyword_matches(text, keywords):
    low = clean_text(text).lower()
    found = []
    for kw in keywords:
        if kw.lower() in low:
            found.append(kw)
    return sorted(set(found))


def normalize_company_type(row):
    """
    기업구분/기업형태 원본 값을 대표 기업형태 1개로 정규화한다.

    새 컬럼을 만들지 않고 기존 '기업구분', '기업형태' 컬럼에 덮어쓸 값만 반환한다.
    '주식회사', '코스피', '코스닥', '외부감사법인' 같은 값은
    대표 기업형태라기보다 부가 정보라서 직접 분류 기준으로 쓰지 않는다.
    """
    company_group = clean_text(row.get("기업구분", ""))
    company_type = clean_text(row.get("기업형태", ""))
    text = f"{company_group} {company_type}"
    compact = text.replace(" ", "")

    if not compact or compact.lower() in MISSING_TEXT:
        return "정보없음"

    # 여러 키워드가 섞여 있을 때 하나만 남기기 위한 우선순위.
    if any(k in compact for k in ["공사/공기업", "공기업", "공공기관", "공사"]):
        return "공공기관"
    if "대기업" in compact:
        return "대기업"
    if "중견기업" in compact:
        return "중견기업"
    if any(k in compact for k in ["스타트업", "벤처기업", "벤처"]):
        return "스타트업/벤처"
    if "중소기업" in compact:
        return "중소기업"
    if any(k in compact for k in ["비영리", "재단법인", "사단법인", "재단", "협회"]):
        return "비영리/재단/협회"
    if "연구소" in compact:
        return "연구소"
    if any(k in compact for k in ["외국인투자기업", "외국계", "외투기업"]):
        return "외국계/외투기업"
    if "기타" in compact:
        return "기타"
    if any(k in compact for k in ["정보없음", "정보없음", "없음", "nan", "null"]):
        return "정보없음"

    return "기타"


def normalize_industry(value):
    """
    사람인/잡코리아의 서로 다른 업종 표기를 사용자 화면용 대표 업종 1개로 정규화한다.

    새 컬럼을 만들지 않고 기존 '업종' 컬럼에 덮어쓸 값만 반환한다.
    """
    text = clean_text(value)
    compact = text.replace(" ", "").lower()

    if not compact or compact in MISSING_TEXT:
        return "정보없음"

    if any(k in compact for k in ["게임", "game", "애니메이션"]):
        return "게임"
    if any(k in compact for k in ["금융", "증권", "은행", "카드", "핀테크", "보험", "기금"]):
        return "금융/핀테크"
    if any(k in compact for k in ["포털", "컨텐츠", "콘텐츠", "커뮤니티", "온라인정보", "정보매개", "모바일·app", "모바일app"]):
        return "플랫폼/콘텐츠"
    if any(k in compact for k in ["전자상거래", "쇼핑몰", "오픈마켓", "소매", "도매", "유통"]):
        return "이커머스/유통"
    if any(k in compact for k in ["광고", "마케팅", "홍보", "전시", "디자인"]):
        return "광고/마케팅"
    if any(k in compact for k in ["컨설팅", "리서치", "전문서비스", "회계"]):
        return "컨설팅/리서치"
    if any(k in compact for k in ["의료", "병원", "의약", "약학", "헬스케어", "의료기기", "건강"]):
        return "의료/헬스케어"
    if any(k in compact for k in ["교육", "학교", "학원"]):
        return "교육"
    if any(k in compact for k in ["공공", "공기업", "공사", "협회", "단체"]):
        return "공공/기관"
    if any(k in compact for k in ["통신", "네트워크", "호스팅", "정보보안", "보안", "백신"]):
        return "통신/네트워크"
    if any(k in compact for k in ["고용알선", "인력공급", "인사관리", "채용"]):
        return "인사/채용"
    if any(k in compact for k in ["운송", "물류", "통관", "화물"]):
        return "물류/운송"
    if any(k in compact for k in [
        "소프트웨어", "솔루션", "si", "crm", "erp", "정보기술", "컴퓨터운영",
        "컴퓨터프로그래밍", "시스템통합", "데이터베이스", "자료처리", "it컨설팅",
        "인터넷", "앱개발", "개발및공급업"
    ]):
        return "IT/소프트웨어"
    if any(k in compact for k in [
        "제조", "하드웨어", "장비", "전자", "전기", "반도체", "디스플레이",
        "기계", "자동차", "항공", "화장품", "식품", "낙농", "제어", "부품"
    ]):
        return "제조/하드웨어"
    if any(k in compact for k in ["정보없음", "정보 없음", "nan", "null", "없음"]):
        return "정보없음"

    return "기타"


def standardize_columns(df, source_name):
    df = df.copy()
    df.columns = [clean_text(c) for c in df.columns]
    if "고용형태" in df.columns and "근무형태" not in df.columns:
        df["근무형태"] = df["고용형태"]
    if "스킬" not in df.columns:
        df["스킬"] = ""
    if "주요업무" not in df.columns:
        df["주요업무"] = ""
    if "관련태그" not in df.columns:
        df["관련태그"] = ""
    required = ["출처", "영역", "순서", "기업명", "공고제목", "경력", "학력", "근무형태", "고용형태", "근무일시", "직급(직책)", "급여", "근무지역", "시작일", "마감일", "기업형태", "업종", "자격요건", "우대사항", "스킬", "주요업무", "기업구분", "상세 내용 요약", "관련태그", "링크"]
    for col in required:
        if col not in df.columns:
            df[col] = ""
    df["출처"] = df["출처"].replace("", source_name).fillna(source_name)
    df["source"] = source_name
    df["posting_id"] = df["source"].astype(str) + "_" + (df.index + 1).astype(str)
    return df


def make_search_text(row):
    cols = ["공고제목", "자격요건", "우대사항", "스킬", "주요업무", "상세 내용 요약", "관련태그"]
    return " ".join(clean_text(row.get(c, "")) for c in cols)


def add_features(df):
    df = df.copy()
    normalized_company_type = df.apply(normalize_company_type, axis=1)
    df["기업구분"] = normalized_company_type
    df["기업형태"] = normalized_company_type
    df["업종"] = df["업종"].apply(normalize_industry)
    df["search_text"] = df.apply(make_search_text, axis=1)
    df["matched_job_keywords"] = df["search_text"].apply(lambda x: ", ".join(keyword_matches(x, JOB_KEYWORDS)))
    df["matched_exclude_keywords"] = df["search_text"].apply(lambda x: ", ".join(keyword_matches(x, EXCLUDE_KEYWORDS)))
    df["job_keyword_count"] = df["matched_job_keywords"].apply(lambda x: 0 if not x else len(x.split(", ")))
    df["is_job_related"] = (df["job_keyword_count"] >= 1) & (df["matched_exclude_keywords"] == "")
    df["normalized_company_name"] = df["기업명"].apply(normalize_company)
    df["normalized_title"] = df["공고제목"].apply(normalize_title)
    region_text = df["근무지역"].astype(str) + " " + df["관련태그"].astype(str)
    df["region_sido"] = region_text.apply(extract_sido)
    df["region_sigungu"] = region_text.apply(extract_sigungu)
    df["exp_bucket"] = df["경력"].apply(career_bucket)
    df["posted_date"] = df["시작일"].apply(parse_date)
    df["deadline_date"] = df["마감일"].apply(parse_date)
    df["is_always_open"] = df["마감일"].apply(is_always_open)
    df["description_length"] = df["상세 내용 요약"].apply(lambda x: len(clean_text(x)))
    df["skill_keyword_count"] = df["search_text"].apply(lambda x: len(keyword_matches(x, TECH_KEYWORDS)))
    df["has_skill_keywords"] = df["skill_keyword_count"] > 0
    df["has_benefit_info"] = df["search_text"].str.contains("복지|성과급|식사|교육비|자기개발|유연근무|재택|포상|휴가|명절|스톡옵션", regex=True, na=False)
    df["career_clear"] = ~df["경력"].apply(lambda x: clean_text(x).lower() in MISSING_TEXT or "정보" in clean_text(x))
    df["requirement_clarity"] = df["자격요건"].apply(lambda x: len(clean_text(x)) >= 30 and clean_text(x).lower() not in MISSING_TEXT)
    return df


def dedup_score(row_a, row_b):
    title_sim = text_similarity(row_a["normalized_title"], row_b["normalized_title"])
    if title_sim >= 0.85:
        title_score = 45
    elif title_sim >= 0.70:
        title_score = 30
    elif title_sim >= 0.45:
        title_score = 15
    else:
        title_score = 0

    if row_a["region_sigungu"] and row_a["region_sigungu"] == row_b["region_sigungu"]:
        region_score = 20
    elif row_a["region_sido"] == row_b["region_sido"] or "원격" in [row_a["region_sido"], row_b["region_sido"]] or "전국" in [row_a["region_sido"], row_b["region_sido"]]:
        region_score = 10
    else:
        region_score = 0

    a_exp, b_exp = row_a["exp_bucket"], row_b["exp_bucket"]
    if a_exp == -1 or b_exp == -1 or a_exp == b_exp:
        career_score = 20
    elif abs(a_exp - b_exp) == 1:
        career_score = 10
    else:
        career_score = 0

    if pd.notna(row_a["posted_date"]) and pd.notna(row_b["posted_date"]):
        date_diff = abs((row_a["posted_date"] - row_b["posted_date"]).days)
        if date_diff <= 3:
            date_score = 10
        elif date_diff <= 7:
            date_score = 7
        elif date_diff <= 30:
            date_score = 4
        else:
            date_score = 0
    else:
        date_score = 0

    content_sim = text_similarity(clean_text(row_a["상세 내용 요약"])[:500], clean_text(row_b["상세 내용 요약"])[:500])
    if content_sim >= 0.80:
        content_score = 5
    elif content_sim >= 0.50:
        content_score = 3
    else:
        content_score = 0

    total = title_score + region_score + career_score + date_score + content_score
    return total, title_sim, content_sim


class UnionFind:
    def __init__(self, items):
        self.parent = {x: x for x in items}

    def find(self, x):
        while self.parent[x] != x:
            self.parent[x] = self.parent[self.parent[x]]
            x = self.parent[x]
        return x

    def union(self, a, b):
        ra, rb = self.find(a), self.find(b)
        if ra != rb:
            self.parent[rb] = ra



def make_pair_key(a, b):
    return "||".join(sorted([str(a), str(b)]))


def split_ids(value):
    text = clean_text(value)
    if not text:
        return []
    parts = re.split(r"[,;\n/]+", text)
    return [p.strip() for p in parts if p.strip()]


def load_manual_review_state(output_file):
    manual_by_pair = {}
    delete_ids = set()
    if not output_file.exists():
        return manual_by_pair, delete_ids
    try:
        prev = pd.read_excel(output_file, sheet_name="review_candidates")
    except Exception:
        return manual_by_pair, delete_ids

    for _, row in prev.iterrows():
        # 기존 버전 파일에는 posting_pair_key가 있고,
        # 새 버전 파일에는 posting_id_a / posting_id_b로 pair_key를 다시 만든다.
        posting_id_a = clean_text(row.get("posting_id_a", ""))
        posting_id_b = clean_text(row.get("posting_id_b", ""))
        key = clean_text(row.get("posting_pair_key", ""))
        if not key and posting_id_a and posting_id_b:
            key = make_pair_key(posting_id_a, posting_id_b)
        if not key:
            continue

        decision = clean_text(row.get("manual_decision", ""))
        delete_text = row.get("delete_posting_ids", "")
        delete_text_clean = clean_text(delete_text)

        # 수동 검수 규칙:
        # - manual_decision = "삭제" 이고 delete_posting_ids가 비어 있으면
        #   비교 중인 두 공고(posting_id_a, posting_id_b)를 모두 삭제한다.
        # - manual_decision = "삭제" 이고 delete_posting_ids에 특정 ID를 적으면
        #   적힌 공고 ID만 삭제한다.
        # - 여러 개를 삭제하려면 쉼표로 구분해서 입력한다.
        if decision == "삭제" and not delete_text_clean:
            ids_to_delete = [posting_id_a, posting_id_b]
            delete_text_clean = ", ".join(pid for pid in ids_to_delete if pid)
        else:
            ids_to_delete = split_ids(delete_text_clean)

        manual_by_pair[key] = {
            "manual_decision": decision,
            "delete_posting_ids": delete_text_clean,
        }
        for pid in ids_to_delete:
            if pid:
                delete_ids.add(pid)
    return manual_by_pair, delete_ids

def make_dedup_groups(df, manual_by_pair=None):
    manual_by_pair = manual_by_pair or {}
    df = df.copy().reset_index(drop=True)
    uf = UnionFind(df["posting_id"].tolist())
    pair_rows = []

    for company, group in df.groupby("normalized_company_name"):
        if not company or len(group) < 2:
            continue
        records = group.to_dict("records")
        for a, b in combinations(records, 2):
            title_sim = text_similarity(a["normalized_title"], b["normalized_title"])
            region_ok = a["region_sido"] == b["region_sido"] or "원격" in [a["region_sido"], b["region_sido"]] or "전국" in [a["region_sido"], b["region_sido"]]
            if title_sim < 0.45 or not region_ok:
                continue
            score, title_sim, content_sim = dedup_score(a, b)
            pair_key = make_pair_key(a["posting_id"], b["posting_id"])
            manual = manual_by_pair.get(pair_key, {})
            manual_decision = clean_text(manual.get("manual_decision", ""))
            delete_posting_ids = clean_text(manual.get("delete_posting_ids", ""))
            if manual_decision == "중복":
                decision = "manual_duplicate"
                uf.union(a["posting_id"], b["posting_id"])
            elif manual_decision == "개별":
                decision = "manual_different"
            elif manual_decision == "삭제":
                decision = "manual_delete"
            elif score >= 80:
                decision = "auto_duplicate"
                uf.union(a["posting_id"], b["posting_id"])
            elif score >= 60:
                decision = "needs_review"
            else:
                decision = "different"

            pair_rows.append({
                "posting_id_a": a["posting_id"],
                "posting_id_b": b["posting_id"],
                "company_name": a["기업명"],
                "source_a": a["source"],
                "source_b": b["source"],
                "title_a": a["공고제목"],
                "title_b": b["공고제목"],
                "region_a": a["근무지역"],
                "region_b": b["근무지역"],
                "career_a": a["경력"],
                "career_b": b["경력"],
                "posted_date_a": a["posted_date"],
                "posted_date_b": b["posted_date"],
                "url_a": a["링크"],
                "url_b": b["링크"],
                "description_preview_a": clean_text(a["상세 내용 요약"])[:120],
                "description_preview_b": clean_text(b["상세 내용 요약"])[:120],
                "manual_decision": manual_decision,
                "delete_posting_ids": delete_posting_ids,
                "dedup_score": score,
                "title_similarity": round(title_sim, 3),
                "content_similarity": round(content_sim, 3),
                "decision": decision,
            })

    root_to_group = {}
    group_ids = []
    for pid in df["posting_id"]:
        root = uf.find(pid)
        if root not in root_to_group:
            root_to_group[root] = f"DG{len(root_to_group) + 1:06d}"
        group_ids.append(root_to_group[root])
    df["dedup_group_id"] = group_ids
    return df, pd.DataFrame(pair_rows)

def choose_representative(group):
    temp = group.copy()
    temp["has_deadline_date"] = temp["deadline_date"].notna() & (~temp["is_always_open"])
    temp["section_score"] = 0
    for col in ["자격요건", "우대사항", "주요업무", "스킬"]:
        temp["section_score"] += temp[col].apply(lambda x: 1 if len(clean_text(x)) >= 20 and clean_text(x).lower() not in MISSING_TEXT else 0)
    temp = temp.sort_values(
        by=["description_length", "section_score", "skill_keyword_count", "has_deadline_date", "posted_date"],
        ascending=[False, False, False, False, False],
        na_position="last",
    )
    return temp.iloc[0]["posting_id"]


def add_group_summary(df):
    df = df.copy()
    representative_ids = df.groupby("dedup_group_id", group_keys=False).apply(choose_representative).to_dict()
    df["representative_posting_id"] = df["dedup_group_id"].map(representative_ids)
    df["is_representative"] = df["posting_id"] == df["representative_posting_id"]

    group_summary = df.groupby("dedup_group_id").agg(
        duplicate_count=("posting_id", "count"),
        source_list=("source", lambda x: ", ".join(sorted(set(x)))),
        original_posting_ids=("posting_id", lambda x: ", ".join(x)),
        first_posted_date=("posted_date", "min"),
        last_posted_date=("posted_date", "max"),
    ).reset_index()
    group_summary["posting_span_days"] = (group_summary["last_posted_date"] - group_summary["first_posted_date"]).dt.days
    df = df.merge(group_summary, on="dedup_group_id", how="left")
    return df



def make_count_table(raw, job_filtered):
    """원본/필터링 후 건수를 전체, 출처별, 영역별, 출처+영역별로 정리한다."""
    total_summary = pd.DataFrame([
        {
            "구분": "전체",
            "원본공고수": len(raw),
            "직무필터링후": len(job_filtered),
            "제외건수": len(raw) - len(job_filtered),
        }
    ])

    source_summary = (
        pd.DataFrame({
            "원본공고수": raw.groupby("source").size(),
            "직무필터링후": job_filtered.groupby("source").size(),
        })
        .fillna(0)
        .astype(int)
        .reset_index()
        .rename(columns={"source": "출처"})
    )
    source_summary["제외건수"] = source_summary["원본공고수"] - source_summary["직무필터링후"]

    if "영역" in raw.columns:
        raw_area_total = raw.groupby("영역").size().rename("원본공고수")
        filtered_area_total = job_filtered.groupby("영역").size().rename("직무필터링후")
        area_total_summary = (
            pd.concat([raw_area_total, filtered_area_total], axis=1)
            .fillna(0)
            .astype(int)
            .reset_index()
        )
        area_total_summary["제외건수"] = area_total_summary["원본공고수"] - area_total_summary["직무필터링후"]
        area_total_summary = area_total_summary.sort_values("영역").reset_index(drop=True)

        raw_area = raw.groupby(["source", "영역"]).size().rename("원본공고수")
        filtered_area = job_filtered.groupby(["source", "영역"]).size().rename("직무필터링후")
        area_summary = (
            pd.concat([raw_area, filtered_area], axis=1)
            .fillna(0)
            .astype(int)
            .reset_index()
            .rename(columns={"source": "출처"})
        )
        area_summary["제외건수"] = area_summary["원본공고수"] - area_summary["직무필터링후"]
        area_summary = area_summary.sort_values(["출처", "영역"]).reset_index(drop=True)
    else:
        area_total_summary = pd.DataFrame()
        area_summary = pd.DataFrame()

    return total_summary, source_summary, area_total_summary, area_summary


def make_process_summary(raw, job_filtered, dedup_master, review_candidates, delete_ids):
    """전체 처리 결과와 수동 검수 결과를 보고서용 요약표로 정리한다."""
    return pd.DataFrame([
        {"항목": "전체 원본 공고 수", "건수": len(raw), "설명": "사람인 + 잡코리아 원본 전체 공고 수"},
        {"항목": "직무 관련 필터링 후", "건수": len(job_filtered), "설명": "직무 키워드 필터링 및 수동 삭제 반영 후 남은 공고 수"},
        {"항목": "중복 제거 대표공고 수", "건수": len(dedup_master), "설명": "중복 그룹별 대표공고만 남긴 수"},
        {"항목": "수동 검토 후보 수", "건수": len(review_candidates), "설명": "review_candidates 시트에서 사람이 확인해야 하는 후보 수"},
        {"항목": "수동 삭제 반영 공고 수", "건수": len(delete_ids), "설명": "delete_posting_ids에 입력되어 제외 처리된 공고 수"},
    ])


def print_count_summary(total_summary, source_summary, area_total_summary, area_summary):
    """터미널에 보기 좋게 건수 요약을 출력한다."""
    print("\n[전체 필터링 결과]")
    for _, row in total_summary.iterrows():
        print(
            f"- 전체: 원본 {row['원본공고수']:,}건 "
            f"→ 직무 필터링 후 {row['직무필터링후']:,}건 "
            f"(제외 {row['제외건수']:,}건)"
        )

    print("\n[출처별 필터링 결과]")
    for _, row in source_summary.iterrows():
        print(
            f"- {row['출처']}: 원본 {row['원본공고수']:,}건 "
            f"→ 직무 필터링 후 {row['직무필터링후']:,}건 "
            f"(제외 {row['제외건수']:,}건)"
        )

    if not area_total_summary.empty:
        print("\n[전체/영역별 필터링 결과]")
        for _, row in area_total_summary.iterrows():
            print(
                f"- 전체 / {row['영역']}: 원본 {row['원본공고수']:,}건 "
                f"→ 직무 필터링 후 {row['직무필터링후']:,}건 "
                f"(제외 {row['제외건수']:,}건)"
            )

    if not area_summary.empty:
        print("\n[출처/영역별 필터링 결과]")
        for _, row in area_summary.iterrows():
            print(
                f"- {row['출처']} / {row['영역']}: 원본 {row['원본공고수']:,}건 "
                f"→ 직무 필터링 후 {row['직무필터링후']:,}건 "
                f"(제외 {row['제외건수']:,}건)"
            )


def print_manual_review_summary(review_candidates, delete_ids):
    """터미널에 수동 검수 관련 건수를 별도로 출력한다."""
    print("\n[수동 검수 요약]")
    print(f"- 수동 검토 후보 수: {len(review_candidates):,}건")
    print(f"- 수동 삭제 반영 공고 수: {len(delete_ids):,}건")


def main():
    manual_by_pair, delete_ids = load_manual_review_state(OUTPUT_FILE)

    saramin = pd.read_excel(SARAMIN_FILE)
    jobkorea = pd.read_excel(JOBKOREA_FILE)

    saramin = standardize_columns(saramin, "사람인")
    jobkorea = standardize_columns(jobkorea, "잡코리아")

    raw = pd.concat([saramin, jobkorea], ignore_index=True)
    raw = add_features(raw)

    job_filtered = raw[raw["is_job_related"]].copy().reset_index(drop=True)
    if delete_ids:
        job_filtered = job_filtered[~job_filtered["posting_id"].isin(delete_ids)].copy().reset_index(drop=True)

    total_summary, source_summary, area_total_summary, area_summary = make_count_table(raw, job_filtered)

    deduped_all, pair_candidates = make_dedup_groups(job_filtered, manual_by_pair=manual_by_pair)
    deduped_all = add_group_summary(deduped_all)

    dedup_master = deduped_all[deduped_all["is_representative"]].copy()
    dedup_map_cols = [
        "posting_id", "dedup_group_id", "is_representative", "representative_posting_id",
        "source", "source_list", "duplicate_count", "original_posting_ids", "기업명", "공고제목",
        "normalized_company_name", "normalized_title", "region_sido", "region_sigungu", "exp_bucket",
        "matched_job_keywords", "matched_exclude_keywords", "링크",
    ]
    dedup_map = deduped_all[dedup_map_cols].copy()
    if not pair_candidates.empty:
        review_candidates = pair_candidates[pair_candidates["decision"].isin(["needs_review", "manual_duplicate", "manual_different", "manual_delete"])].copy()
        review_candidates = review_candidates.sort_values(["manual_decision", "dedup_score"], ascending=[True, False])
    else:
        review_candidates = pair_candidates

    process_summary = make_process_summary(raw, job_filtered, dedup_master, review_candidates, delete_ids)

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        job_filtered.to_excel(writer, sheet_name="job_filtered_raw", index=False)
        dedup_master.to_excel(writer, sheet_name="dedup_master", index=False)
        dedup_map.to_excel(writer, sheet_name="dedup_map", index=False)
        review_candidates.to_excel(writer, sheet_name="review_candidates", index=False)
        pd.DataFrame({"deleted_posting_id": sorted(delete_ids)}).to_excel(writer, sheet_name="manual_deleted_ids", index=False)
        process_summary.to_excel(writer, sheet_name="count_process_summary", index=False)

    print("완료")
    print_count_summary(total_summary, source_summary, area_total_summary, area_summary)
    print_manual_review_summary(review_candidates, delete_ids)

    print("\n[전체 요약]")
    print(f"전체 원본 공고 수: {len(raw):,}")
    print(f"직무 관련 필터링 후: {len(job_filtered):,}")
    print(f"중복 제거 대표공고 수: {len(dedup_master):,}")
    print(f"수동 검토 후보 수: {len(review_candidates):,}")
    print(f"수동 삭제 반영 공고 수: {len(delete_ids):,}")
    print(f"저장 파일: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
