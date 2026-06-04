"""
merge_review.py
- 수동 검수 완료 파일의 내용을 companies_master.csv 에 최종 반영합니다.

[처리 규칙]
  needs_review=False  -> 그대로 마스터에 포함
  needs_review=True   -> 수정내용 컬럼 기준 처리:
    빈칸        -> 원본 search_name 유지
    die         -> 마스터에서 제외
    기타 텍스트  -> search_name 을 해당 텍스트로 교체
    파일에 없는 행 -> 원본 유지 (안전 처리)

[입력]
  companies_master.csv : company_dedup.py 가 생성한 마스터
  수정완료.xlsx        : 수동검수필요.xlsx 작성 후 저장한 파일
                        (.xlsx 확장자라도 실제 ODS 이면 자동 감지)

[출력]
  최종마스터.csv / 최종마스터.xlsx

[파일명 변경]
  아래 설정 섹션에서 REVIEW_FILE 경로를 수정하세요.
"""

import io
import os
import sys
import zipfile
from pathlib import Path

import pandas as pd


# =============================================================================
# 설정
# =============================================================================

BASE_DIR    = Path(__file__).resolve().parent

MASTER_CSV  = BASE_DIR / "companies_master.csv"
REVIEW_FILE = BASE_DIR / "수정완료.xlsx"

OUTPUT_CSV  = BASE_DIR / "최종마스터.csv"
OUTPUT_XLSX = BASE_DIR / "최종마스터.xlsx"

REVIEW_COL    = "수정내용"
DELETE_MARKER = "die"


# =============================================================================
# 유틸: 형식 감지
# =============================================================================

def detect_excel_format(path: Path) -> str:
    try:
        with zipfile.ZipFile(path, "r") as zf:
            names = zf.namelist()
        if "content.xml" in names:
            return "ods"
        if any(n.startswith("xl/") for n in names):
            return "xlsx"
    except zipfile.BadZipFile:
        pass
    return path.suffix.lower().lstrip(".")


# =============================================================================
# 유틸: 파일 읽기
# =============================================================================

def read_excel_auto(path: Path) -> pd.DataFrame:
    fmt = detect_excel_format(path)
    if fmt == "ods":
        try:
            return pd.read_excel(path, engine="odf", dtype=str)
        except ImportError:
            print("[error] odfpy 미설치 -> pip install odfpy")
            sys.exit(1)
    try:
        return pd.read_excel(path, engine="openpyxl", dtype=str)
    except ImportError:
        print("[error] openpyxl 미설치 -> pip install openpyxl")
        sys.exit(1)


def read_csv_safe(path: Path) -> pd.DataFrame:
    for enc in ("utf-8-sig", "utf-8", "cp949"):
        try:
            return pd.read_csv(path, encoding=enc)
        except UnicodeDecodeError:
            continue
    raise UnicodeDecodeError("utf-8", b"", 0, 1, f"{path} 인코딩 읽기 실패")


# =============================================================================
# 유틸: 저장 (한글 경로 대응)
# =============================================================================

def save_csv_safe(df: pd.DataFrame, path: Path) -> None:
    tmp = path.parent / ("_tmp_" + path.name)
    try:
        buf = io.BytesIO()
        df.to_csv(buf, index=False, encoding="utf-8-sig")
        tmp.write_bytes(buf.getvalue())
        os.replace(tmp, path)
    except Exception:
        if tmp.exists():
            try:
                os.remove(tmp)
            except Exception:
                pass
        df.to_csv(path, index=False, encoding="utf-8-sig")
    print(f"[saved] {path.name}  ({len(df):,} rows)")


def save_excel_safe(df: pd.DataFrame, path: Path, sheet: str = "Sheet1") -> None:
    tmp = path.parent / ("_tmp_" + path.name)
    try:
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name=sheet)
        tmp.write_bytes(buf.getvalue())
        os.replace(tmp, path)
    except Exception:
        if tmp.exists():
            try:
                os.remove(tmp)
            except Exception:
                pass
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name=sheet)
    print(f"[saved] {path.name}  ({len(df):,} rows)")


# =============================================================================
# 메인
# =============================================================================

def main():
    if not MASTER_CSV.exists():
        print(f"[error] 마스터 파일 없음: {MASTER_CSV}")
        print("        company_dedup.py 를 먼저 실행하세요.")
        sys.exit(1)

    if not REVIEW_FILE.exists():
        print(f"[error] 검수 완료 파일 없음: {REVIEW_FILE}")
        sys.exit(1)

    fmt = detect_excel_format(REVIEW_FILE)
    print(f"[info] {REVIEW_FILE.name} -> format: {fmt.upper()}")

    master = read_csv_safe(MASTER_CSV)
    review = read_excel_auto(REVIEW_FILE)

    print(f"[load] master : {len(master):,} companies")
    print(f"[load] review : {len(review):,} rows")

    if REVIEW_COL not in review.columns:
        print(f"[error] '{REVIEW_COL}' 컬럼 없음. 실제 컬럼: {list(review.columns)}")
        sys.exit(1)

    if "company_key" not in review.columns:
        print("[error] 'company_key' 컬럼 없음.")
        sys.exit(1)

    review[REVIEW_COL] = review[REVIEW_COL].fillna("").str.strip()
    review_map = dict(zip(review["company_key"], review[REVIEW_COL]))

    result_rows = []
    stats = {"kept": 0, "updated": 0, "deleted": 0, "not_in_review": 0}

    for _, row in master.iterrows():
        key          = row["company_key"]
        needs_review = str(row.get("needs_review", "False")).strip().lower()

        if needs_review != "true":
            result_rows.append(row)
            stats["kept"] += 1
            continue

        if key not in review_map:
            result_rows.append(row)
            stats["not_in_review"] += 1
            continue

        correction = review_map[key]

        if correction.lower() == DELETE_MARKER:
            stats["deleted"] += 1
        elif correction == "":
            result_rows.append(row)
            stats["kept"] += 1
        else:
            updated = row.copy()
            updated["search_name"] = correction
            result_rows.append(updated)
            stats["updated"] += 1

    final_df = pd.DataFrame(result_rows).reset_index(drop=True)

    if "needs_review" in final_df.columns:
        final_df = final_df.drop(columns=["needs_review"])

    priority = ["search_name", "company_key", "raw_names", "sources", "posting_count"]
    others   = [c for c in final_df.columns if c not in priority]
    final_df = final_df[priority + others]

    save_csv_safe(final_df, OUTPUT_CSV)
    save_excel_safe(final_df, OUTPUT_XLSX, sheet="final_master")

    print()
    print("=" * 36)
    print("  MERGE RESULT")
    print(f"  kept (no review)   : {stats['kept']:,}")
    print(f"  search_name updated: {stats['updated']:,}")
    print(f"  deleted (die)      : {stats['deleted']:,}")
    print(f"  not in review      : {stats['not_in_review']:,}")
    print(f"  ---")
    print(f"  final companies    : {len(final_df):,}")
    print("=" * 36)
    print("Next: use 'search_name' for Jobplanet crawling.")


if __name__ == "__main__":
    main()
