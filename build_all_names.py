# -*- coding: utf-8 -*-
"""
식약처 전체 의약품(약 4만 건)의 '상품명 핵심글자 -> 성분' 색인 web/all_names.json 을 만든다.

용도: 사진·화면에서 읽은 약 이름이 운전주의 성분이 든 약은 아니지만 '식약처 허가 목록에 있는 약'임을 확인해서
      "목록에 없는 약으로 확인" 이라고 알려주기 위한 것(읽은 줄을 못 읽은 것과 구분하기 위함).
      운전주의 성분이 든 제품은 web/ingredient_products.json 이 따로 맡으므로 여기에는 넣지 않는다.

build_ingredient_map.py 와 같은 목록 API(DrugPrdtPrmsnInfoService08)를 쓰고 KDRUG_API_KEY(.env)가 필요하다.
목록 API만 500건씩 훑으므로 약 2~3분. 위험 제품 데이터(ingredient_products.json, details, warn)는 건드리지 않는다.

사용법:  python build_all_names.py

출력 형식(web/all_names.json):
  {"v": 1, "i": ["Amlodipine Besylate", ...],        # 성분 문자열 목록(중복 제거)
   "n": {"아모디핀": 0, "어떤이름": [3, 7], ...}}      # 상품명 핵심글자 -> 성분 번호(여러 제품이 다른 성분이면 목록)
핵심글자는 웹앱의 buildRecIndex 와 같은 규칙(괄호·숫자 앞까지, 제형 접미사 제거, 한글·영문·숫자만, 3글자 이상).
"""

import json
import os
import re
import sys

from kdrug import KdrugClient

import build_ingredient_map as b

OUT = os.path.join(b.WEB_DIR, "all_names.json")

# web/index.html 의 DOSAGE_FORMS 와 같은 목록·같은 순서(긴 것부터)
DOSAGE_FORMS = ["구강붕해정", "필름코팅정", "디트랜스패취", "트랜스패취", "연질캡슐", "경질캡슐", "서방캡슐", "서방정", "장용정", "츄어블정",
                "점안액", "내복액", "현탁액", "주사액", "엘릭서", "스프레이", "캡슐", "시럽", "과립", "패취", "패치", "크림", "연고", "로션",
                "좌제", "필름", "주사", "정", "겔", "환", "산", "액", "주"]


def strip_dosage_form(name):
    changed = True
    while changed:
        changed = False
        for f in DOSAGE_FORMS:
            if len(name) - len(f) >= 2 and name.endswith(f):
                name = name[: -len(f)]
                changed = True
                break
    return name


def norm_text(s):
    return re.sub(r"[^0-9a-z가-힣]", "", (s or "").lower())


def brand_key(item_name):
    main = (item_name or "").split("(")[0]
    main = re.sub(r"\d.*$", "", main).strip()
    return norm_text(strip_dosage_form(main))


def main():
    client = KdrugClient.from_env()
    get = b.make_getter(client)
    first = get(b.LIST_ENDPOINT, b.LIST_ROWS, 1)
    total = first.get("totalCount", 0)
    pages = (total + b.LIST_ROWS - 1) // b.LIST_ROWS
    print(f"목록 API: 전체 {total}건, {pages}페이지")

    ingr_index, ingr_list, names = {}, [], {}
    seen_seq = set()
    skipped_risk = 0

    def take(body):
        nonlocal skipped_risk
        for it in body.get("items", []) or []:
            seq = it.get("ITEM_SEQ")
            if not seq or seq in seen_seq:
                continue
            seen_seq.add(seq)
            ingr = (it.get("ITEM_INGR_NAME") or "").strip()
            if not ingr:
                continue   # 성분 정보가 없으면 "목록에 없는 약으로 확인"의 근거가 될 수 없다
            if b.matched_risk_ingredients(ingr):
                skipped_risk += 1   # 운전주의 성분이 든 제품은 ingredient_products.json 이 맡는다
                continue
            key = brand_key(it.get("ITEM_NAME"))
            if len(key) < 3:
                continue
            if ingr not in ingr_index:
                ingr_index[ingr] = len(ingr_list)
                ingr_list.append(ingr)
            idx = ingr_index[ingr]
            cur = names.setdefault(key, [])
            if idx not in cur:
                cur.append(idx)

    take(first)
    for p in range(2, pages + 1):
        take(get(b.LIST_ENDPOINT, b.LIST_ROWS, p))
        if p % 20 == 0 or p == pages:
            print(f"  {p}/{pages} 페이지, 핵심글자 {len(names)}개")

    out = {"v": 1, "i": ingr_list, "n": {k: (v[0] if len(v) == 1 else v) for k, v in names.items()}}
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    size = os.path.getsize(OUT)
    print(f"저장: web/all_names.json ({size / 1024:.0f}KB) — 핵심글자 {len(names)}개, 성분 {len(ingr_list)}종, 위험 제품 {skipped_risk}건 제외")


if __name__ == "__main__":
    sys.exit(main())
