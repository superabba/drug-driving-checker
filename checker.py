# -*- coding: utf-8 -*-
"""
약물운전 위험성분 체크 프로그램
- 심평원 '내가 먹는 약! 한눈에' 투약이력 엑셀과
  국과수(NFS) 약물운전 관련 성분 리스트를 대조합니다.

사용법:
    python checker.py <투약이력.xlsx> <국과수리스트.xlsx> [--out 결과.xlsx]

대화형 조회:
    python checker.py <투약이력.xlsx> <국과수리스트.xlsx> --search
"""

import argparse
import re
import sys
import pandas as pd

try:
    from kdrug import KdrugClient, KdrugError
    _KDRUG_AVAILABLE = True
except ImportError:
    _KDRUG_AVAILABLE = False

# 성분명 뒤에 붙는 염(salt) 형태 등 매칭에 방해되는 수식어들
SALT_SUFFIXES = [
    "hydrochloride", "hcl", "sulfate", "sulphate", "citrate", "tartrate",
    "mesylate", "mesilate", "besylate", "maleate", "fumarate", "succinate",
    "phosphate", "acetate", "bromide", "nitrate", "sodium", "potassium",
    "calcium", "hydrobromide", "hydrate", "anhydrous", "monohydrate",
]


def normalize(name: str) -> str:
    """성분명을 비교 가능한 형태로 정규화: 소문자화, 염 형태 제거, 특수문자 정리"""
    if not isinstance(name, str):
        return ""
    s = name.lower().strip()
    s = re.sub(r"[\(\)\[\]]", " ", s)
    s = re.sub(r"[,/;]", " ", s)  # 복합 성분 구분자
    for suf in SALT_SUFFIXES:
        s = re.sub(rf"\b{suf}\b", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def split_ingredients(cell: str):
    """한 셀에 여러 성분이 콤마/슬래시/세미콜론으로 같이 적힌 경우 분리"""
    if not isinstance(cell, str):
        return []
    parts = re.split(r"[,/;]", cell)
    return [p.strip() for p in parts if p.strip()]


def load_nfs_list(path: str) -> set:
    """국과수 리스트(성분명 단일 컬럼, 등급 없음) 로드 -> 정규화된 성분명 집합"""
    df = pd.read_excel(path, header=None)
    # 헤더가 어느 행/열에 있든, 값이 있는 텍스트 셀 중 '성분명' 헤더 이후 값을 모두 수집
    values = []
    header_found = False
    for row in df.itertuples(index=False):
        for cell in row:
            if isinstance(cell, str) and cell.strip() == "성분명":
                header_found = True
                continue
            if header_found and isinstance(cell, str) and cell.strip():
                values.append(cell.strip())
    if not values:
        # 헤더 표기가 없다면 문자열 셀 전부를 성분명으로 간주
        values = [c for c in df.values.flatten() if isinstance(c, str) and c.strip()]
    return {normalize(v) for v in values if normalize(v)}


def load_medication_history(path: str) -> pd.DataFrame:
    """심평원 투약이력 엑셀 로드. 첫 행이 헤더."""
    df = pd.read_excel(path, header=0)
    required_cols = ["제품명", "성분명"]
    for col in required_cols:
        if col not in df.columns:
            raise ValueError(
                f"필수 컬럼 '{col}'을 찾을 수 없습니다. 파일 컬럼: {list(df.columns)}"
            )
    return df


def check_medications(history_df: pd.DataFrame, nfs_set: set) -> pd.DataFrame:
    """투약이력의 각 행에 대해 국과수 리스트와 매칭 여부를 표시"""
    matched_flags = []
    matched_names = []
    for ingredient_cell in history_df["성분명"]:
        found_terms = []
        for part in split_ingredients(ingredient_cell):
            norm = normalize(part)
            if not norm:
                continue
            for target in nfs_set:
                # 부분 일치 허용 (예: 'tramadol' in 'tramadol hydrochloride' 정규화 후)
                if norm == target or target in norm or norm in target:
                    found_terms.append(part.strip())
                    break
        matched_flags.append(bool(found_terms))
        matched_names.append(", ".join(sorted(set(found_terms))) if found_terms else "")

    result = history_df.copy()
    result["운전주의약물_해당여부"] = ["해당" if f else "" for f in matched_flags]
    result["일치성분"] = matched_names
    return result


def lookup_ingredient_via_mfds(product_name: str, kdrug_client) -> list:
    """식약처 공공데이터(kdrug-client)로 제품명 -> 주성분(영문) 조회. 실패 시 빈 리스트."""
    if kdrug_client is None:
        return []
    try:
        result = kdrug_client.get_drug_info(item_name=product_name)
    except KdrugError:
        return []
    if not result.ok or not result.info or not result.info.product:
        return []
    ing = result.info.product.main_ingredient_eng or result.info.product.main_ingredient
    if not ing:
        return []
    # "[M215219]아토르바스타틴칼슘삼수화물" 같은 코드/괄호 표기 제거
    ing_clean = re.sub(r"\[.*?\]", "", ing)
    return split_ingredients(ing_clean)


def search_once(query: str, history_df: pd.DataFrame, nfs_set: set, kdrug_client=None) -> str:
    """환자가 성분명 또는 제품명으로 검색했을 때 결과 문자열 반환"""
    q = query.strip()

    # 1) 투약이력의 제품명에서 찾아 성분명으로 변환
    product_matches = history_df[history_df["제품명"].astype(str).str.contains(
        re.escape(q), case=False, na=False)]

    candidate_ingredients = set()
    source = ""
    if not product_matches.empty:
        source = "history"
        for cell in product_matches["성분명"]:
            for part in split_ingredients(cell):
                candidate_ingredients.add(part)
    else:
        # 2) 식약처 공공데이터(kdrug-client)로 제품명 -> 성분명 조회 시도
        mfds_ingredients = lookup_ingredient_via_mfds(q, kdrug_client)
        if mfds_ingredients:
            source = "mfds"
            candidate_ingredients.update(mfds_ingredients)
        else:
            # 3) 그래도 없으면 입력값 자체를 성분명으로 간주
            source = "raw"
            candidate_ingredients.add(q)

    lines = [f"'{q}' 검색 결과"]
    if source == "mfds":
        lines.append(" (본인 투약이력엔 없는 제품이라 식약처 공공데이터에서 성분을 조회했습니다.)")
    elif source == "raw":
        if kdrug_client is None:
            lines.append(" (투약이력에 없고, 식약처 API 키가 설정되지 않아 입력값을 성분명으로 간주해 확인합니다.)")
        else:
            lines.append(" (투약이력·식약처 데이터 어디서도 이 제품명을 찾지 못해 입력값을 성분명으로 간주해 확인합니다.)")

    any_risk = False
    for ing in candidate_ingredients:
        norm = normalize(ing)
        is_risk = any(norm == t or t in norm or norm in t for t in nfs_set)
        if is_risk:
            any_risk = True
        lines.append(f" - {ing}: {'⚠ 운전주의 대상 성분' if is_risk else '해당 없음'}")

    if not any_risk:
        lines.append("\n국과수 리스트 기준으로는 일치하는 운전주의 성분이 없습니다.")
    return "\n".join(lines)


def main():
    parser = argparse.ArgumentParser(description="약물운전 위험성분 체크 프로그램")
    parser.add_argument("history_path", help="심평원 투약이력 엑셀 경로")
    parser.add_argument("nfs_list_path", help="국과수 약물운전 성분 리스트 엑셀 경로")
    parser.add_argument("--out", default="결과.xlsx", help="결과 저장 경로 (기본: 결과.xlsx)")
    parser.add_argument("--search", action="store_true", help="대화형 검색 모드로 실행")
    args = parser.parse_args()

    nfs_set = load_nfs_list(args.nfs_list_path)
    history_df = load_medication_history(args.history_path)

    if args.search:
        kdrug_client = None
        if _KDRUG_AVAILABLE:
            try:
                kdrug_client = KdrugClient.from_env()
                print("식약처 공공데이터 연동: 사용 가능")
            except Exception:
                print("식약처 공공데이터 연동: 미설정 (투약이력에 없는 제품명은 조회가 제한됩니다)")
        else:
            print("kdrug-client 미설치: pip install kdrug-client 로 설치하면 미보유 제품명도 조회할 수 있습니다.")

        print(f"국과수 리스트 로드 완료: {len(nfs_set)}개 성분")
        print("성분명 또는 제품명을 입력하세요. (종료: exit)")
        while True:
            q = input("\n검색> ").strip()
            if q.lower() in ("exit", "quit", "종료"):
                break
            if not q:
                continue
            print(search_once(q, history_df, nfs_set, kdrug_client=kdrug_client))
        return

    result = check_medications(history_df, nfs_set)
    result.to_excel(args.out, index=False)
    n_matched = (result["운전주의약물_해당여부"] == "해당").sum()
    print(f"총 {len(result)}건 중 {n_matched}건이 국과수 리스트와 일치합니다.")
    print(f"결과 파일 저장: {args.out}")


if __name__ == "__main__":
    main()
