# ================================================================
# user_input.py  —  사용자 입력 수집 및 ML 피처 변환
# 실행: python user_input.py
# ================================================================

# -----------------------------------------------
# 1. 매핑 테이블 정의
# -----------------------------------------------

EDUCATION_MAP = {
    "1": ("고졸",    0),
    "2": ("전문대졸", 1),
    "3": ("대졸",    2),
    "4": ("대학원졸", 3),
}

CAREER_MAP = {
    "1": ("신입",   0),
    "2": ("주니어", 1),
    "3": ("미들",   2),
    "4": ("시니어", 3),
}

CAREER_DESC = {
    "1": "신입   — 경력 1년 미만",
    "2": "주니어 — 경력 1년 이상 ~ 3년 미만",
    "3": "미들   — 경력 3년 이상 ~ 5년 미만",
    "4": "시니어 — 경력 5년 이상",
}

JOB_LIST = {
    "1": "데이터분석가",
    "2": "백엔드개발자",
}

REGIONS = [
    "서울", "경기", "인천", "부산", "대구", "광주",
    "대전", "울산", "세종", "강원", "충북", "충남",
    "전북", "전남", "경북", "경남", "제주",
]

# 직무별 전공 관련도 매핑 (2=직접 / 1=간접 / 0=비관련)
MAJOR_RELEVANCE = {
    "데이터분석가": {
        2: ["통계학", "수학", "컴퓨터공학", "산업공학", "데이터사이언스",
            "인공지능", "정보통계학", "응용통계학"],
        1: ["경영학", "경제학", "심리학", "물리학", "전기전자공학",
            "경영정보학", "회계학", "사회학"],
    },
    "백엔드개발자": {
        2: ["컴퓨터공학", "소프트웨어공학", "정보통신공학", "전기전자공학",
            "정보공학", "인공지능", "데이터사이언스"],
        1: ["산업공학", "수학", "물리학", "전자공학", "경영정보학"],
    },
}

# -----------------------------------------------
# 직무별 사용 가능한 언어/도구 목록 (카테고리별)
# -----------------------------------------------
SKILLS = {
    "데이터분석가": [
        ("분석 언어",    ["Python", "R"]),
        ("데이터 처리",  ["SQL", "Excel"]),
        ("시각화",       ["Tableau", "Power BI", "matplotlib", "seaborn"]),
        ("머신러닝",     ["scikit-learn", "TensorFlow", "PyTorch"]),
        ("데이터베이스", ["MySQL", "PostgreSQL"]),
        ("협업/개발",    ["Git", "GitHub", "Notion"]),
        ("클라우드",     ["AWS", "GCP", "Docker"]),
    ],
    "백엔드개발자": [
        ("프로그래밍 언어", ["Java", "Python", "JavaScript", "TypeScript", "Kotlin"]),
        ("프레임워크",      ["Spring", "Spring Boot", "Node.js", "Django", "FastAPI"]),
        ("데이터베이스",    ["MySQL", "PostgreSQL", "Oracle", "MongoDB", "Redis"]),
        ("API/서버",        ["REST API", "GraphQL", "Linux"]),
        ("클라우드/배포",   ["AWS", "GCP", "Azure", "Docker", "Kubernetes"]),
        ("협업/개발",       ["Git", "GitHub", "Jenkins", "Jira"]),
    ],
}

# -----------------------------------------------
# 직무별 자격증 목록 (NCS 기반)
# -----------------------------------------------
CERTS = {
    "데이터분석가": [
        "데이터 분석 전문가(ADP)",
        "데이터 분석 준전문가(ADsP)",
        "SQL 개발자(SQLD)",
        "SQL 전문가(SQLP)",
        "빅데이터 분석 기사",
        "정보처리기사",
        "사회조사분석사 1급",
        "사회조사분석사 2급",
        "데이터아키텍처 전문가(DAP)",
    ],
    "백엔드개발자": [
        "정보처리기사",
        "정보처리산업기사",
        "정보처리기능사",
        "정보보안기사",
        "정보보안산업기사",
        "정보관리기술사",
        "컴퓨터시스템응용기술사",
        "정보통신기사",
        "웹디자인기능사",
        "OCP(민간)",
        "PMP(민간)",
    ],
}

# 성향 Q1
Q1_OPTIONS = {
    "1": "연봉·복지",
    "2": "안정성·고용 보장",
    "3": "성장 가능성·커리어",
    "4": "워라밸·근무환경",
    "5": "사내 문화·동료",
}

# 성향 Q2
Q2_OPTIONS = {
    "1": "연봉·처우 불만",
    "2": "성장 한계·비전 없음",
    "3": "사내 문화·인간관계",
    "4": "직무가 나와 안 맞음",
}

# 성향 Q3
Q3_OPTIONS = {
    "1": "혼자 집중해서 깊게 파고드는 방식",
    "2": "팀과 함께 의견 나누며 협업하는 방식",
}

# -----------------------------------------------
# 2. 입력 헬퍼 함수
# -----------------------------------------------

def ask(prompt, options):
    print(prompt)
    for k, v in options.items():
        print(f"  {k}. {v}")
    while True:
        ans = input("  선택 >> ").strip()
        if ans in options:
            return ans
        print("  올바른 번호를 입력해주세요.")

def ask_text(prompt):
    while True:
        ans = input(prompt).strip()
        if ans:
            return ans
        print("  값을 입력해주세요.")

def ask_region():
    print("\n[거주 지역]")
    for i, r in enumerate(REGIONS, 1):
        print(f"  {i:>2}. {r}", end="  " if i % 4 != 0 else "\n")
    print()
    while True:
        ans = input("  번호 선택 >> ").strip()
        if ans.isdigit() and 1 <= int(ans) <= len(REGIONS):
            return REGIONS[int(ans) - 1]
        print("  올바른 번호를 입력해주세요.")

def get_major_relevance(job, major):
    mapping = MAJOR_RELEVANCE.get(job, {})
    major_clean = major.replace(" ", "")
    for score in [2, 1]:
        for m in mapping.get(score, []):
            if m.replace(" ", "") in major_clean or major_clean in m.replace(" ", ""):
                return score
    return 0

def ask_multi(prompt, items):
    """번호 다중 선택 공통 함수. items = [str, ...] / 마지막에 '기타' 자동 추가"""
    print(prompt)
    for i, item in enumerate(items, 1):
        print(f"  {i:>2}. {item}")
    etc_num = len(items) + 1
    print(f"  {etc_num:>2}. 기타 (직접 입력)")
    print("  없으면 Enter")
    print()

    raw = input("  선택 >> ").strip()
    if not raw:
        return [], False

    selected = []
    has_etc = False
    for tok in raw.split(","):
        tok = tok.strip()
        if not tok.isdigit():
            continue
        n = int(tok)
        if n == etc_num:
            has_etc = True
        elif 1 <= n <= len(items):
            selected.append(items[n - 1])

    return selected, has_etc

def ask_skills(job):
    """직무별 사용 가능한 언어/도구 선택"""
    categories = SKILLS[job]

    # 카테고리별로 묶인 전체 항목을 평탄화
    flat_items = []
    print(f"\n[사용 가능한 언어/도구] — {job}")
    print("  번호를 쉼표로 입력하세요. (없으면 Enter)\n")

    num = 1
    for cat, tools in categories:
        print(f"  [{cat}]")
        for tool in tools:
            print(f"    {num:>2}. {tool}")
            flat_items.append(tool)
            num += 1

    etc_num = num
    print(f"    {etc_num:>2}. 기타 (직접 입력)")
    print()

    raw = input("  선택 >> ").strip()
    if not raw:
        return []

    selected = []
    has_etc = False
    for tok in raw.split(","):
        tok = tok.strip()
        if not tok.isdigit():
            continue
        n = int(tok)
        if n == etc_num:
            has_etc = True
        elif 1 <= n < etc_num:
            selected.append(flat_items[n - 1])

    if has_etc:
        extra = input("  기타 입력 (쉼표로 구분) >> ").strip()
        for e in extra.split(","):
            e = e.strip()
            if e:
                selected.append(e)

    return selected

def ask_certs(job):
    """직무별 자격증 선택 (NCS 기반 목록 + 기타 직접 입력)"""
    cert_list = CERTS[job]

    print(f"\n[보유 자격증] — {job} 관련")
    print("  번호를 쉼표로 입력하세요. (없으면 Enter)\n")

    selected, has_etc = ask_multi("", cert_list)

    if has_etc:
        extra = input("  기타 입력 (쉼표로 구분) >> ").strip()
        for c in extra.split(","):
            c = c.strip()
            if c:
                selected.append(c)

    return selected, len(selected)

# -----------------------------------------------
# 3. 메인 입력 흐름
# -----------------------------------------------

def collect_user_input():
    print("=" * 52)
    print("  취준생 장기재직 예측 서비스 — 정보 입력")
    print("=" * 52)

    name = ask_text("\n[이름]\n  입력 >> ")

    edu_key = ask("\n[학력]", {k: v[0] for k, v in EDUCATION_MAP.items()})
    edu_label, edu_val = EDUCATION_MAP[edu_key]

    major = ask_text("\n[전공]\n  입력 >> ")

    job_key = ask("\n[희망 직무]", JOB_LIST)
    job = JOB_LIST[job_key]

    major_rel = get_major_relevance(job, major)

    career_key = ask("\n[경력 구간]", CAREER_DESC)
    career_label, career_val = CAREER_MAP[career_key]

    # 자격증 — 직무별 선택형
    certs, cert_count = ask_certs(job)

    # 사용 가능한 언어/도구 — 직무별 체크리스트
    skills = ask_skills(job)

    region = ask_region()

    print("\n[성향 파악]")
    q1_key = ask("\nQ1. 직장 선택 시 가장 중요한 기준은?", Q1_OPTIONS)
    q2_key = ask("\nQ2. 이직을 고민하게 되는 주된 이유는?", Q2_OPTIONS)
    q3_key = ask("\nQ3. 선호하는 업무 방식은?", Q3_OPTIONS)

    # -----------------------------------------------
    # 4. 피처 딕셔너리 생성
    # -----------------------------------------------
    features = {
        "name":             name,
        "job":              job,
        "education_level":  edu_val,
        "major":            major,
        "major_relevance":  major_rel,
        "career_level":     career_val,
        "career_label":     career_label,
        "cert_list":        certs,
        "cert_count":       cert_count,
        "skill_list":       skills,
        "skill_count":      len(skills),
        "region":           region,
        "job_priority":     int(q1_key),
        "turnover_trigger": int(q2_key),
        "work_style":       int(q3_key) - 1,   # 0=독립, 1=협업
    }

    # -----------------------------------------------
    # 5. 입력 확인 출력
    # -----------------------------------------------
    print("\n" + "=" * 52)
    print("  입력 완료 — 수집된 정보")
    print("=" * 52)
    print(f"  이름       : {features['name']}")
    print(f"  희망 직무  : {features['job']}")
    print(f"  학력       : {edu_label}  (education_level={edu_val})")
    print(f"  전공       : {features['major']}  (관련도={major_rel}  0=비관련/1=간접/2=직접)")
    print(f"  경력 구간  : {career_label}  (career_level={career_val})")
    print(f"  보유 자격증: {', '.join(certs) if certs else '없음'}  ({cert_count}개)")
    print(f"  사용 가능한 언어/도구: {', '.join(skills) if skills else '없음'}  ({len(skills)}개)")
    print(f"  지역       : {features['region']}")
    print(f"  직장 선택  : {Q1_OPTIONS[q1_key]}")
    print(f"  이직 이유  : {Q2_OPTIONS[q2_key]}")
    print(f"  업무 방식  : {Q3_OPTIONS[q3_key]}")
    print()

    return features


if __name__ == "__main__":
    user = collect_user_input()
    # 이후 ncs_parse.py / ML 모델과 연결 시 user 딕셔너리를 전달
    # 예) get_top_abilities(user["job"], user["career_label"])
