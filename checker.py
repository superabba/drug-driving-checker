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
import json
import os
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
    parts = re.split(r"[,/;+|\r\n]", cell)
    return [p.strip() for p in parts if p.strip()]


# 식약처 허가정보·처방전은 리스트와 다른 표기를 쓰는 성분이 있어, 같은 성분으로 취급할 다른 이름들.
#  - Valproic Acid: 제품은 Sodium Valproate(오르필)·Magnesium Valproate(프로막)·Divalproex Sodium(데파코트) 등으로 등록
#  - Ethyl-loflazepate: 허가정보는 하이픈 없이 'Ethyl Loflazepate'
# build_ingredient_map.py / web/index.html 의 RISK_ALIASES 와 같은 표.
RISK_ALIASES = {
    "valproic acid": ["Valproate", "Divalproex"],
    "ethyl-loflazepate": ["Ethyl Loflazepate"],
}

# 원 목록에는 없지만 포함하기로 한 성분(2026-11-29 사용자 결정). web/index.html·build_ingredient_map.py 와 같은 목록.
EXTRA_INGREDIENTS = ["Brompheniramine", "Dexchlorpheniramine"]


def has_word(hay: str, needle: str) -> bool:
    """needle 이 hay 안에 '단어 단위'로 들어 있는가(앞뒤가 영문자가 아니어야 함).
    단순 부분 문자열 비교는 Brompheniramine 을 Pheniramine 으로, Apraclonidine 을 Clonidine 으로 잘못 잡았다."""
    start = 0
    while True:
        i = hay.find(needle, start)
        if i < 0:
            return False
        before = hay[i - 1] if i else ""
        after = hay[i + len(needle)] if i + len(needle) < len(hay) else ""
        if not ("a" <= before <= "z") and not ("a" <= after <= "z"):
            return True
        start = i + 1


def is_risk(norm: str, nfs_set: set) -> bool:
    """정규화된 성분명이 리스트의 어느 성분과 일치하는가. 웹앱(matchRisk)·build_ingredient_map.py 와 같은 규칙:
    완전 일치 / 단어 단위 포함 / (6글자 이상인) 조각이 목록 이름의 일부."""
    return any(norm == t or has_word(norm, t) or (len(norm) >= 6 and has_word(t, norm)) for t in nfs_set)


def add_aliases(nfs_set: set) -> set:
    """리스트에 canonical 성분이 있으면, 그 성분의 다른 표기도 같은 집합에 넣는다."""
    for canonical, aliases in RISK_ALIASES.items():
        if normalize(canonical) in nfs_set:
            nfs_set.update(normalize(a) for a in aliases)
    return nfs_set


def load_nfs_list(path: str) -> set:
    """국과수 리스트(성분명 단일 컬럼, 등급 없음) 로드 -> 정규화된 성분명 집합"""
    df = pd.read_excel(path, header=None)
    # '성분명' 머리 칸을 찾아 그 열의 아래 값만 읽는다(구분·비고 같은 다른 열이 섞이면 대량 오탐이 난다)
    values = []
    for r in range(len(df)):
        cols = [i for i, cell in enumerate(df.iloc[r].tolist())
                if isinstance(cell, str) and cell.strip() == "성분명"]
        if cols:
            values = [c.strip() for c in df.iloc[r + 1:, cols[0]].tolist() if isinstance(c, str) and c.strip()]
            break
    if not values:
        # 헤더 표기가 없다면 문자열 셀 전부를 성분명으로 간주
        values = [c for c in df.values.flatten() if isinstance(c, str) and c.strip()]
    values += EXTRA_INGREDIENTS
    return add_aliases({normalize(v) for v in values if normalize(v)})


def load_medication_history(path: str) -> pd.DataFrame:
    """심평원 투약이력 엑셀 로드.

    원본 파일은 첫 줄이 "※ 본 자료는 … 참고자료이며 …" 같은 안내문이고 표 머리는 그 아래에 있으므로(2026-11 확인),
    앞쪽 60줄 안에서 '제품명'과 '성분명'이 함께 있는 줄을 머리로 삼는다. 칸 이름의 공백·줄바꿈은 무시한다.
    (비밀번호가 걸린 원본은 pandas 가 못 여니 엑셀에서 비밀번호를 해제해 저장한 파일을 쓸 것 — 웹앱은 비밀번호를 직접 받는다.)
    """
    raw = pd.read_excel(path, header=None, dtype=str)
    header_idx = None
    for i in range(min(len(raw), 60)):
        cells = ["" if pd.isna(v) else re.sub(r"\s+", "", str(v)) for v in raw.iloc[i].tolist()]
        if "제품명" in cells and "성분명" in cells:
            header_idx = i
            break
    if header_idx is None:
        first = ""
        for i in range(min(len(raw), 60)):
            vals = [str(v) for v in raw.iloc[i].tolist() if not pd.isna(v)]
            if vals:
                first = " | ".join(vals)
                break
        raise ValueError(f"표 머리('제품명', '성분명')를 찾을 수 없습니다. 파일 첫 내용: {first[:120]}")
    # 약품코드는 숫자처럼 보여도 식별자라서 문자열로 읽는다(앞자리 0 보존, 12345.0 방지)
    df = pd.read_excel(path, header=header_idx, dtype=str)
    df.columns = [re.sub(r"\s+", "", str(col)) for col in df.columns]
    # 빈 줄과 표 아래 '※ …' 안내 줄 제거
    df = df[df["제품명"].notna() | df["성분명"].notna()]
    first_col = df.columns[0]
    df = df[~df[first_col].astype(str).str.strip().str.startswith(("※", "*"))]
    df = df[~df["제품명"].astype(str).str.strip().str.startswith(("※", "*"))]
    return df.reset_index(drop=True)


# 식약처 제품 스냅샷(웹앱과 같은 파일): 운전주의 성분이 든 제품 + 약품코드(EDI)
DEFAULT_PRODUCTS_PATH = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "web", "ingredient_products.json"
)
KIND_LABEL = {"m": "마약", "p": "향정", "o": "한외마약"}


def normalize_code(value) -> str:
    """약품코드를 비교 가능한 문자열로: 공백 제거, 엑셀이 붙인 '.0' 제거. 비어 있으면 ''."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    s = str(value).strip()
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    # 약품코드(EDI)는 9자리. 숫자 칸으로 저장되며 앞자리 0이 사라진 경우를 되살린다.
    if re.fullmatch(r"\d{7,8}", s):
        s = s.zfill(9)
    return s


# web/index.html 의 DOSAGE_FORMS 와 같은 목록(긴 것부터)
DOSAGE_FORMS = ["구강붕해정", "필름코팅정", "디트랜스패취", "트랜스패취", "연질캡슐", "경질캡슐", "서방캡슐", "서방정", "장용정", "츄어블정",
                "점안액", "내복액", "현탁액", "주사액", "엘릭서", "스프레이", "캡슐", "시럽", "과립", "패취", "패치", "크림", "연고", "로션",
                "좌제", "필름", "주사", "정", "겔", "환", "산", "액", "주"]


def norm_text(s) -> str:
    return re.sub(r"[^0-9a-z가-힣]", "", str(s or "").lower())


def name_key(name) -> str:
    """제품명에서 괄호·용량·제형을 뗀 핵심글자."""
    main = re.sub(r"\d.*$", "", str(name or "").split("(")[0]).strip()
    changed = True
    while changed:
        changed = False
        for form in DOSAGE_FORMS:
            if len(main) - len(form) >= 2 and main.endswith(form):
                main = main[: -len(form)]
                changed = True
                break
    return norm_text(main)


def load_products(path: str = None) -> list:
    """식약처 스냅샷(운전주의 성분이 든 제품 목록). 파일이 없거나 깨져 있으면 []."""
    try:
        with open(path or DEFAULT_PRODUCTS_PATH, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return []


def build_name_index(products: list) -> dict:
    index = {}
    for p in products:
        key = name_key(p.get("k"))
        if len(key) >= 2:
            index.setdefault(key, []).append(p)
    return index


def full_name(name) -> str:
    return norm_text(str(name or "").split("(")[0])


def lookup_by_name(name, name_index: dict):
    """반환: (확정 제품 또는 None, 이름이 비슷해 확인이 필요한 제품 목록)."""
    cands = (name_index or {}).get(name_key(name), [])
    exact = [p for p in cands if full_name(p.get("k")) == full_name(name)]
    if len(exact) == 1:
        return exact[0], []
    return None, exact or cands


def load_product_index(path: str = None) -> dict:
    """약품코드(EDI) -> 식약처 제품 dict. 파일이 없거나 깨져 있으면 {} (성분명 비교만 동작)."""
    path = path or DEFAULT_PRODUCTS_PATH
    products = load_products(path)
    index = {}
    for p in products:
        for code in str(p.get("d") or "").split(","):
            code = normalize_code(code)
            if code:
                index[code] = p
    return index


def check_medications(history_df: pd.DataFrame, nfs_set: set, edi_index: dict = None,
                      name_index: dict = None) -> pd.DataFrame:
    """투약이력의 각 행에 대해 국과수 리스트와 매칭 여부를 표시.

    성분명 비교에 더해, 약품코드가 식약처 제품(edi_index)과 연결되면 그 제품의 전체 성분으로도 판정한다.
    심평원 '성분명' 칸은 복합제의 일부 성분만 적는 경우가 있어서 성분명만으로는 놓치는 약이 생긴다.
    """
    edi_index = edi_index or {}
    codes = history_df["약품코드"] if "약품코드" in history_df.columns else [""] * len(history_df)

    products_col = history_df["제품명"] if "제품명" in history_df.columns else [""] * len(history_df)

    states = []
    matched_names = []
    kinds = []
    linked_products = []
    bases = []
    for ingredient_cell, code, product_name in zip(history_df["성분명"], codes, products_col):
        found_terms = []
        for part in split_ingredients(ingredient_cell):
            norm = normalize(part)
            if not norm:
                continue
            # 단어 단위 포함 허용 (예: 'tramadol' in 'tramadol hydrochloride' 정규화 후)
            if is_risk(norm, nfs_set):
                found_terms.append(part.strip())

        product = edi_index.get(normalize_code(code))
        by_code = bool(product)
        cands = []
        if not product:
            product, cands = lookup_by_name(product_name, name_index)
        by_full_name = bool(product) and not by_code
        names = sorted(set(found_terms))
        if product:
            seen = {normalize(n) for n in names}
            names += [r for r in product.get("r", []) if normalize(r) not in seen]

        by_ingr = bool(found_terms)
        basis = [label for label, on in (("성분명", by_ingr), ("약품코드", by_code), ("제품명", by_full_name)) if on]
        if basis:
            states.append("해당")
        elif cands:
            states.append("확인 필요")
            basis = ["제품명 일부"]
            names = sorted({r for c in cands for r in c.get("r", [])})
        else:
            states.append("")
        matched_names.append(", ".join(names))
        kinds.append(KIND_LABEL.get(product.get("n"), "") if product else "")
        linked = product.get("k", "") if product else " / ".join(c.get("k", "") for c in cands[:3]) if states[-1] == "확인 필요" else ""
        linked_products.append(linked)
        bases.append("+".join(basis))

    result = history_df.copy()
    result["운전주의약물_해당여부"] = states
    result["일치성분"] = matched_names
    result["마약류구분"] = kinds
    result["식약처_연결제품"] = linked_products
    result["판정근거"] = bases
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


def search_once(query: str, history_df: pd.DataFrame, nfs_set: set, kdrug_client=None, edi_index: dict = None,
                products: list = None) -> str:
    """환자가 성분명 또는 제품명으로 검색했을 때 결과 문자열 반환"""
    q = query.strip()
    edi_index = edi_index or {}

    # 1) 투약이력의 제품명에서 찾아 성분명으로 변환
    product_matches = history_df[history_df["제품명"].astype(str).str.contains(
        re.escape(q), case=False, na=False)]

    candidate_ingredients = set()
    source = ""
    code_added = False
    if not product_matches.empty:
        source = "history"
        for cell in product_matches["성분명"]:
            for part in split_ingredients(cell):
                candidate_ingredients.add(part)
        # 약품코드로 식약처 제품과 연결되면 그 제품의 전체 위험 성분도 후보에 넣는다(복합제 보완)
        if "약품코드" in product_matches.columns:
            have = {normalize(c) for c in candidate_ingredients}
            for code in product_matches["약품코드"]:
                product = edi_index.get(normalize_code(code))
                for r in (product or {}).get("r", []):
                    if normalize(r) not in have:
                        candidate_ingredients.add(r)
                        have.add(normalize(r))
                        code_added = True
    # 2) 내 PC의 식약처 스냅샷에서 제품명·한글 성분명으로 찾는다(외부로 보내기 전에 먼저)
    nq = norm_text(q)
    local = [p for p in (products or []) if len(nq) >= 2 and
             (nq in norm_text(p.get("k")) or any(nq in norm_text(x) for x in p.get("ik", [])))]
    local_risks = sorted({r for p in local for r in p.get("r", [])})

    if product_matches.empty and local:
        source = "snapshot"
        candidate_ingredients.update(local_risks)
    elif product_matches.empty:
        # 3) 식약처 공공데이터(kdrug-client)로 제품명 -> 성분명 조회 시도
        mfds_ingredients = lookup_ingredient_via_mfds(q, kdrug_client)
        if mfds_ingredients:
            source = "mfds"
            candidate_ingredients.update(mfds_ingredients)
        else:
            # 3) 그래도 없으면 입력값 자체를 성분명으로 간주
            source = "raw"
            candidate_ingredients.add(q)

    lines = [f"'{q}' 검색 결과"]
    if code_added:
        lines.append(" (투약이력의 성분명 칸에 없는 성분을, 약품코드로 연결한 식약처 제품 정보에서 추가로 확인했습니다.)")
    if source == "snapshot":
        lines.append(f" (식약처 제품 스냅샷에서 이름·한글 성분명이 맞는 운전주의 제품 {len(local):,}건을 찾았습니다. "
                     f"예: {', '.join(p.get('k', '') for p in local[:3])})")
    needs_check = bool(source == "history" and local_risks and not any(is_risk(normalize(i), nfs_set) for i in candidate_ingredients))
    if needs_check:
        lines.append(f" ⚠ 확인 필요: 이름이 비슷한 운전주의 제품이 있습니다({', '.join(p.get('k', '') for p in local[:3])}). "
                     f"성분: {', '.join(local_risks)}")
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
        risky = is_risk(norm, nfs_set)
        if risky:
            any_risk = True
        lines.append(f" - {ing}: {'⚠ 운전주의 대상 성분' if risky else ('확인 못 함' if source == 'raw' else '해당 없음')}")

    if needs_check:
        lines.append("\n확인이 필요합니다: 같은 이름의 운전주의 제품인지 약봉투·처방전에서 확인해 주세요.")
    elif not any_risk:
        if source == "raw":
            lines.append("\n판단할 수 없습니다: 이 이름이 어떤 약인지 확인하지 못했습니다. 해당 없음이라는 뜻이 아닙니다.")
        else:
            lines.append("\n확인한 범위에서는 일치하는 운전주의 성분을 찾지 못했습니다. 안전을 보장하는 것은 아닙니다.")
    return "\n".join(lines)


def main():
    parser = argparse.ArgumentParser(description="약물운전 위험성분 체크 프로그램")
    parser.add_argument("history_path", help="심평원 투약이력 엑셀 경로")
    parser.add_argument("nfs_list_path", help="국과수 약물운전 성분 리스트 엑셀 경로")
    parser.add_argument("--out", default="결과.xlsx", help="결과 저장 경로 (기본: 결과.xlsx)")
    parser.add_argument("--search", action="store_true", help="대화형 검색 모드로 실행")
    parser.add_argument("--products", default=None,
                        help="식약처 제품 스냅샷 JSON 경로 (기본: web/ingredient_products.json). 약품코드 연결에 사용")
    args = parser.parse_args()

    nfs_set = load_nfs_list(args.nfs_list_path)
    history_df = load_medication_history(args.history_path)

    products = load_products(args.products)
    name_index = build_name_index(products)
    edi_index = load_product_index(args.products)
    if not edi_index:
        print("식약처 제품 스냅샷을 불러오지 못해 약품코드 연결 없이 성분명만 비교합니다. "
              "(복합제는 놓칠 수 있음; web/ingredient_products.json 확인 또는 --products 지정)")
    elif "약품코드" not in history_df.columns:
        print("투약이력에 '약품코드' 컬럼이 없어 성분명만 비교합니다. (복합제는 놓칠 수 있음)")
    else:
        print(f"약품코드 연결: 식약처 제품 {len(set(id(p) for p in edi_index.values())):,}건 / 코드 {len(edi_index):,}개 사용")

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

        print(f"국과수 리스트 로드 완료: {len(nfs_set)}개 성분명 (같은 성분의 다른 표기 포함)")
        print("성분명 또는 제품명을 입력하세요. (종료: exit)")
        while True:
            q = input("\n검색> ").strip()
            if q.lower() in ("exit", "quit", "종료"):
                break
            if not q:
                continue
            print(search_once(q, history_df, nfs_set, kdrug_client=kdrug_client, edi_index=edi_index, products=products))
        return

    result = check_medications(history_df, nfs_set, edi_index, name_index)
    result.to_excel(args.out, index=False)
    n_matched = (result["운전주의약물_해당여부"] == "해당").sum()
    print(f"총 {len(result)}건 중 {n_matched}건이 국과수 리스트와 일치합니다.")
    n_check = (result["운전주의약물_해당여부"] == "확인 필요").sum()
    if n_check:
        print(f"  └ 별도로 {n_check}건은 이름이 비슷한 운전주의 제품이 있어 확인이 필요합니다.")
    n_code_only = (result["판정근거"] == "약품코드").sum()
    if n_code_only:
        print(f"  └ 이 중 {n_code_only}건은 성분명 칸으로는 안 잡히고 약품코드 연결로 추가 확인된 건입니다.")
    print(f"결과 파일 저장: {args.out}")


if __name__ == "__main__":
    main()
