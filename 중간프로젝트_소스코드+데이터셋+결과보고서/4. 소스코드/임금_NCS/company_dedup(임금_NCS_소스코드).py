"""
company_dedup.py
- 사람인 / 잡코리아 크롤링 결과에서 기업명 중복을 제거하고
  잡플래닛 검색용 마스터 테이블을 생성합니다.

[입력]  이 스크립트와 같은 폴더(기업명/)의 파일을 읽음
  - .ods / .xlsx / .csv 형식 모두 지원
  - '기업명' 또는 'company' 컬럼이 있어야 함

[출력]  모두 기업명/ 폴더 안에 저장
  1) companies_master.csv   : 전체 기업 마스터 (CSV)
  2) companies_master.xlsx  : 전체 기업 마스터 (Excel)
  3) review_candidates.csv  : 검수 대상만 (CSV)
  4) 수동검수필요.xlsx       : 검수용 (수정내용 빈 컬럼 포함)

[검수 후 다음 단계]
  수동검수필요.xlsx 작성 후 '수정완료.xlsx' 저장
  -> merge_review.py 실행하면 최종 마스터 생성
"""

import io
import os
import re
import sys
from collections import Counter
from pathlib import Path

import pandas as pd


# =============================================================================
# 설정
# =============================================================================

BASE_DIR = Path(__file__).resolve().parent

INPUT_FILES = [
    ("saramin",  BASE_DIR / "사람인합본.xlsx"),
    ("jobkorea", BASE_DIR / "잡코리아합본.xlsx"),
]

COMPANY_COL_CANDIDATES = ["company", "기업명", "company_name", "회사명", "corp_name"]

OUTPUT_MASTER_CSV  = BASE_DIR / "companies_master.csv"
OUTPUT_MASTER_XLSX = BASE_DIR / "companies_master.xlsx"
OUTPUT_REVIEW_CSV  = BASE_DIR / "review_candidates.csv"
OUTPUT_REVIEW_XLSX = BASE_DIR / "수동검수필요.xlsx"


# =============================================================================
# 1) 정규화 함수
# =============================================================================

LEGAL_SUFFIX_PATTERNS = [
    # ① 괄호 안 내용 전체 제거 — (주), (유), (Deepdive), (ATAD), (munto) 등
    #    \(주\) 등 개별 패턴은 이 하나로 모두 커버되므로 별도 나열 불필요
    r"\([^)]*\)",       # 반각 괄호  예) (주), (Deepdive Inc.)
    r"（[^）]*）",       # 전각 괄호  예) （주）
    # ② 괄호 없이 단독으로 쓰이는 한국어 법인 표기
    r"㈜",              # 원문자 ㈜  예) ㈜카카오
    r"주식회사",
    r"유한회사",
    r"재단법인",
    r"사단법인",
    # ③ 영문 법인 표기
    r"\bCo\.?\s*,?\s*Ltd\.?",
    r"\bCorp(?:oration)?\.?",
    r"\bInc\.?",
    r"\bLimited\b",
    r"\bLLC\b",
]
LEGAL_SUFFIX_REGEX = re.compile("|".join(LEGAL_SUFFIX_PATTERNS), flags=re.IGNORECASE)


def normalize_for_display(name: str) -> str:
    """법인표기 + 공백 제거 (대표명용, 보수적 정규화)."""
    if pd.isna(name):
        return ""
    s = str(name)
    s = LEGAL_SUFFIX_REGEX.sub(" ", s)
    s = re.sub(r"\s+", "", s)   # 띄어쓰기 전체 제거
    return s


def normalize_for_key(name: str) -> str:
    """공격적 정규화 -> 같은 회사면 같은 키."""
    if pd.isna(name):
        return ""
    s = normalize_for_display(name)
    s = re.sub(r"[^\w가-힣]", "", s, flags=re.UNICODE)
    s = s.replace("_", "")
    s = s.lower()
    return s


# =============================================================================
# 2) 대표명 선정
# =============================================================================

def select_canonical_name(raw_names: list) -> str:
    """가장 자주 등장한 표기 중 가장 짧은 것을 대표명으로 선택."""
    displayed = [normalize_for_display(n) for n in raw_names]
    displayed = [d for d in displayed if d]
    if not displayed:
        return ""
    freq = Counter(displayed)
    max_freq = max(freq.values())
    candidates = [n for n, cnt in freq.items() if cnt == max_freq]
    candidates.sort(key=lambda x: (len(x), x))
    return candidates[0]


# =============================================================================
# 3) 검수 플래그 (조건 3가지)
# =============================================================================

def flag_needs_review(row: pd.Series) -> bool:
    """
    검수 대상 기준:
      (a) company_key 3자 이하  -- 오매칭 위험
      (b) company_key 숫자만    -- 오매칭 위험
      (c) raw_names 표기 5개 이상 -- 이질적 회사가 섞였을 가능성
    """
    key = row["company_key"]
    raw_names = row["raw_names"]

    if len(key) <= 3:
        return True
    if key.isdigit():
        return True
    if len(raw_names) >= 5:
        return True
    return False


# =============================================================================
# 4) 파일 읽기 유틸 (.ods / .xlsx / .csv 자동 감지)
# =============================================================================

def read_file_safe(path: Path) -> pd.DataFrame:
    """확장자에 따라 적절한 방식으로 파일을 읽는다."""
    suffix = path.suffix.lower()
    if suffix == ".ods":
        return pd.read_excel(path, engine="odf")
    if suffix in (".xlsx", ".xls"):
        return pd.read_excel(path, engine="openpyxl")
    # .csv -- 인코딩 자동 감지
    for enc in ("utf-8-sig", "utf-8", "cp949"):
        try:
            return pd.read_csv(path, encoding=enc)
        except UnicodeDecodeError:
            continue
    raise UnicodeDecodeError("utf-8", b"", 0, 1, f"{path} 인코딩 읽기 실패")


def detect_company_column(df: pd.DataFrame) -> str:
    for col in COMPANY_COL_CANDIDATES:
        if col in df.columns:
            return col
    raise KeyError(
        f"기업명 컬럼을 찾지 못했습니다. "
        f"후보: {COMPANY_COL_CANDIDATES}, 실제 컬럼: {list(df.columns)}"
    )


# =============================================================================
# 5) 저장 유틸 (한글 경로 대응)
#
#    pandas to_csv / ExcelWriter 가 한글 경로에서 직접 open() 실패하는 경우
#    (Windows 마운트 파일시스템 제약)에 대응하는 안전 저장 함수.
#
#    해결 방식:
#      1) 같은 폴더 안 임시 파일(_tmp_*)에 먼저 저장 (새 파일 생성은 가능)
#      2) os.replace() 로 원자적 덮어쓰기 (같은 마운트 내 rename 은 허용됨)
# =============================================================================

def save_csv_safe(df: pd.DataFrame, path: Path) -> None:
    """CSV 저장 — utf-8-sig 인코딩으로 Excel/OpenOffice 한글 깨짐 방지."""
    tmp = path.parent / f"_tmp_{path.name}"
    try:
        # 직접 저장 시도 (한글 경로 정상 환경)
        df.to_csv(path, index=False, encoding="utf-8-sig")
        print(f"[saved] {path.name}  ({len(df):,} rows)")
    except Exception:
        # 한글 경로 문제 시 BytesIO 우회
        try:
            buf = io.BytesIO()
            df.to_csv(buf, index=False, encoding="utf-8-sig")
            tmp.write_bytes(buf.getvalue())
            os.replace(tmp, path)
            print(f"[saved] {path.name}  ({len(df):,} rows)")
        except Exception as e:
            if tmp.exists():
                try:
                    os.remove(tmp)
                except Exception:
                    pass
            raise e


def save_excel_safe(df: pd.DataFrame, path: Path, sheet_name: str = "Sheet1") -> None:
    """Excel 저장 — engine='openpyxl' 명시로 OpenOffice 호환성 확보."""
    tmp = path.parent / f"_tmp_{path.name}"
    try:
        # 직접 저장 시도 (engine 명시 필수 — OpenOffice 호환)
        df.to_excel(path, index=False, sheet_name=sheet_name, engine="openpyxl")
        print(f"[saved] {path.name}  ({len(df):,} rows)")
    except Exception:
        # 한글 경로 문제 시 BytesIO 우회
        try:
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name=sheet_name)
            tmp.write_bytes(buf.getvalue())
            os.replace(tmp, path)
            print(f"[saved] {path.name}  ({len(df):,} rows)")
        except ImportError:
            print("[warn] openpyxl 미설치 — Excel 출력 건너뜀 (pip install openpyxl)")
        except Exception as e:
            if tmp.exists():
                try:
                    os.remove(tmp)
                except Exception:
                    pass
            raise e


# =============================================================================
# 6) 메인
# =============================================================================

def main():
    # --- (1) 파일 로드 & 병합 -----------------------------------------------
    frames = []
    for source_name, path in INPUT_FILES:
        if not path.exists():
            print(f"[warn] file not found: {path}  (skipped)")
            continue
        df = read_file_safe(path)
        col = detect_company_column(df)
        tmp = pd.DataFrame({
            "raw_name": df[col].astype(str),
            "source":   source_name,
        })
        frames.append(tmp)
        print(f"[load] {source_name}: {len(tmp):,} rows  ({path.name})")

    if not frames:
        print("[error] no input files found.")
        sys.exit(1)

    merged = pd.concat(frames, ignore_index=True)
    print(f"[merge] total postings: {len(merged):,}")

    # --- (2) 비교 키 생성 ---------------------------------------------------
    merged["company_key"] = merged["raw_name"].apply(normalize_for_key)
    before = len(merged)
    merged = merged[merged["company_key"].str.len() > 0].copy()
    if before != len(merged):
        print(f"[clean] removed {before - len(merged):,} empty company names")

    # --- (3) company_key 기준 집계 -----------------------------------------
    grouped = (
        merged.groupby("company_key")
        .agg(
            raw_names    = ("raw_name", lambda s: sorted(set(s))),
            sources      = ("source",   lambda s: sorted(set(s))),
            posting_count= ("raw_name", "size"),
        )
        .reset_index()
    )

    # --- (4) 대표명 선정 ----------------------------------------------------
    grouped["search_name"] = grouped["raw_names"].apply(select_canonical_name)

    # --- (5) 검수 플래그 (raw_names 가 list 인 상태에서 계산) ---------------
    grouped["needs_review"] = grouped.apply(flag_needs_review, axis=1)

    # --- (6) list -> 문자열 변환 & 컬럼 정리 --------------------------------
    grouped["raw_names"] = grouped["raw_names"].apply(lambda xs: " | ".join(xs))
    grouped["sources"]   = grouped["sources"].apply(lambda xs: ",".join(xs))
    grouped = grouped[[
        "company_key", "search_name", "raw_names",
        "sources", "posting_count", "needs_review",
    ]].sort_values("posting_count", ascending=False).reset_index(drop=True)

    # --- (7) 마스터 저장 (CSV + Excel) -------------------------------------
    save_csv_safe(grouped, OUTPUT_MASTER_CSV)
    save_excel_safe(grouped, OUTPUT_MASTER_XLSX, sheet_name="master")

    # --- (8) 검수 대상 저장 (CSV) ------------------------------------------
    review_df = grouped[grouped["needs_review"]].copy()
    save_csv_safe(review_df, OUTPUT_REVIEW_CSV)

    # --- (9) 수동검수필요.xlsx 생성 (수정내용 빈 컬럼 포함) -----------------
    review_xlsx = review_df.copy()
    review_xlsx["수정내용"] = ""
    save_excel_safe(review_xlsx, OUTPUT_REVIEW_XLSX, sheet_name="review")

    # --- (10) 결과 요약 -----------------------------------------------------
    total      = len(grouped)
    n_review   = len(review_df)
    n_single   = (grouped["sources"].str.count(",") == 0).sum()
    n_both     = (grouped["sources"].str.count(",") >= 1).sum()
    avg_cnt    = grouped["posting_count"].mean()
    max_cnt    = grouped["posting_count"].max()

    print()
    print("=" * 35)
    print("  RESULT SUMMARY")
    print(f"  total unique companies : {total:,}")
    print(f"  needs review           : {n_review:,}")
    print(f"  single-platform        : {n_single:,}")
    print(f"  both-platform          : {n_both:,}")
    print(f"  avg postings/company   : {avg_cnt:.1f}")
    print(f"  max postings/company   : {max_cnt}")
    print("=" * 35)
    print()
    print("Next steps:")
    print("  1) Open  '수동검수필요.xlsx'")
    print("  2) Fill  '수정내용' column  (correction / die / blank)")
    print("  3) Save  as  '수정완료.xlsx'")
    print("  4) Run   merge_review.py")


if __name__ == "__main__":
    main()
