# -*- coding: utf-8 -*-
"""
식약처 '의약품 제품 허가정보' 전체를 순회해서, 국과수 운전주의 성분 135종에 해당하는 품목의
검색용 데이터와 상세 데이터(마약류 구분·용법용량·사진 URL 등)를 정적 JSON으로 만든다.

한 번만 실행하는 배치 스크립트 — 웹앱은 결과 JSON만 정적으로 쓰고, 실행 시점에 API를 호출하지 않는다.
재실행하면 데이터가 최신화된다(수동 갱신). 약 10분 소요, KDRUG_API_KEY 필요(.env).

  1단계) 목록 API(getDrugPrdtPrmsnInq08)를 500건씩 전체 조회
         -> ITEM_INGR_NAME 이 국과수 성분과 맞는 품목 선별 (+ 사진 URL, 약품코드(EDI), 업체, 허가일)
  2단계) 상세 API(getDrugPrdtPrmsnDtlInq08)를 필터 없이 페이징(item_seq 단건 조회는 30초 이상 걸려서 사용 안 함)
         -> 선별된 품목의 NARCOTIC_KIND_CODE(마약류 구분), UD_DOC_DATA(용법용량), CHART(모양) 추출

산출물:
  web/ingredient_products.json   검색 인덱스 (필드명 축약, 아래 참고)
  web/details/<0..31>.json       상세(효능효과·용법·복약정보 등), seq % 32 로 샤딩해서 상세 열람 시 지연 로딩
  web/warn/<0..31>.json          사용상의 주의사항(소제목별 1000자 상한, 성분별 샤딩+중복 본문 제거), '주의사항' 탭을 열 때만 지연 로딩

사용법:  python build_ingredient_map.py
"""
import datetime
import hashlib
import html
import json
import os
import re
import sys
import threading
import time
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor

from kdrug import KdrugClient

BASE = "https://apis.data.go.kr/1471000/DrugPrdtPrmsnInfoService08/"
LIST_ENDPOINT = BASE + "getDrugPrdtPrmsnInq08"
DETAIL_ENDPOINT = BASE + "getDrugPrdtPrmsnDtlInq08"
LIST_ROWS = 500
DETAIL_ROWS = 100
DETAIL_WORKERS = 3
SHARDS = 32
USAGE_MAX_CHARS = 3000
EFFICACY_MAX_CHARS = 1500
WARN_SECTION_MAX = 1000
IMG_PREFIX = "https://nedrug.mfds.go.kr/pbp/cmn/itemImageDownload/"

HERE = os.path.dirname(os.path.abspath(__file__))
WEB_DIR = os.path.join(HERE, "web")
CACHE_DIR = os.path.join(HERE, "build_cache")

NFS_INGREDIENTS = ["Alfentanil","Alprazolam","Bromazepam","Buprenorphine","Butorphanol","Carisoprodol","Chlordiazepoxide","Clobazam","Clonazepam","Clotiazepam","Codeine","Dexmedetomidine","Dextromethorphan","Diazepam","Diethylpropion","Dihydrocodeine","Diphenhydramine","Doxepin","Doxylamine","Esketamine","Eszopiclone","Ethyl-loflazepate","Etizolam","Etomidate","Fenfluramine","Fentanyl","Flunitrazepam","Flurazepam","Hydrocodone","Hydromorphone","Ketamine","Lorazepam","Mazindol","Meprobamate","Methadone","Methylphenidate","Midazolam","Morphine","Nalbuphine","Oxycodone","Oxymorphone","Pentazocine","Pentobarbital","Pethidine","Phendimetrazine","Phenobarbital","Phentermine","Propofol","Remifentanil","Remimazolam","Sufentanil","Tapentadol","Thiopental","Tiletamine","Triazolam","Zaleplon","Zipeprol","Zolazepam","Zolpidem","Agomelatine","Amantadine","Amisulpride","Amitriptyline","Amoxapine","Aripiprazole","Benztropine","Biperiden","Blonanserin","Bromocriptine","Bromperidol","Bupropion","Buspirone","Carbamazepine","Chlorpheniramine","Chlorpromazine","Chlorprothixene","Citalopram","Clemastine","Clomipramine","Clonidine","Clozapine","Cyclobenzaprine","Dosulepin","Duloxetine","Escitalopram","Eslicarbazepine","Ethosuximide","Fluoxetine","Fluvoxamine","Fosphenytoin","Gabapentin","Haloperidol","Hydroxyzine","Imipramine","Lacosamide","Lamotrigine","Levetiracetam","Levomepromazine","Loxapine","Lurasidone","Milnacipran","Mirtazapine","Molindone","Nortriptyline","Olanzapine","Orphenadrine","Oxcarbazepine","Paliperidone","Paroxetine","Perphenazine","Pheniramine","Phenytoin","Pimozide","Pramipexole","Pregabalin","Primidone","Procyclidine","Quazepam","Quetiapine","Risperidone","Sertraline","Temazepam","Tianeptine","Tofisopam","Topiramate","Tramadol","Trazodone","Trihexyphenidyl","Valproic Acid","Vigabatrin","Vortioxetine","Xylazine","Ziprasidone","Zonisamide","Zotepine"]
# 원 목록에는 없지만 포함하기로 한 성분(2026-11-29 사용자 결정). web/index.html·checker.py 와 같은 목록.
EXTRA_INGREDIENTS = ["Brompheniramine", "Dexchlorpheniramine"]
NFS_INGREDIENTS += EXTRA_INGREDIENTS

SALT_SUFFIXES = ["hydrochloride","hcl","sulfate","sulphate","citrate","tartrate","mesylate","mesilate","besylate","maleate","fumarate","succinate","phosphate","acetate","bromide","nitrate","sodium","potassium","calcium","hydrobromide","hydrate","anhydrous","monohydrate"]


def normalize(name):
    if not isinstance(name, str):
        return ""
    s = name.lower().strip()
    s = re.sub(r"[\(\)\[\]]", " ", s)
    s = re.sub(r"[,/;]", " ", s)
    for suf in SALT_SUFFIXES:
        s = re.sub(rf"\b{suf}\b", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


# 식약처 허가정보는 리스트와 다른 표기를 쓰는 성분이 있다(2026-10 전수 점검: 이 둘만 실제로 어긋남).
#  - Valproic Acid: 시판 제품은 Sodium Valproate(오르필)·Magnesium Valproate(프로막)·Divalproex Sodium(데파코트) 등으로 등록 → 28건 중 23건이 누락되고 있었음
#  - Ethyl-loflazepate: 허가정보는 하이픈 없이 'Ethyl Loflazepate'
# 웹앱(index.html의 RISK_ALIASES)·CLI(checker.py)와 같은 표를 쓴다.
RISK_ALIASES = {
    "Valproic Acid": ["Valproate", "Divalproex"],
    "Ethyl-loflazepate": ["Ethyl Loflazepate"],
}
NFS_TERMS = [[normalize(n)] + [normalize(a) for a in RISK_ALIASES.get(n, [])] for n in NFS_INGREDIENTS]


def has_word(hay, needle):
    """needle 이 hay 안에 '단어 단위'로 들어 있는가(앞뒤가 영문자가 아니어야 함).
    단순 부분 문자열 비교는 Brompheniramine 이 Pheniramine 으로, Apraclonidine 이 Clonidine 으로,
    Escitalopram 이 Citalopram 으로 잘못 잡혔다(2026-10 점검)."""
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


def term_matches(norm, t):
    # 조각이 목록 이름보다 짧은 경우('valproic' -> 'valproic acid')도 허용하되, 너무 짧은 조각('SK' -> 'esketamine')은 제외
    return norm == t or has_word(norm, t) or (len(norm) >= 6 and has_word(t, norm))


def matched_risk_ingredients(ingr_name):
    if not ingr_name:
        return []
    found = []
    for part in re.split(r"[,/;+|\r\n]", ingr_name):
        norm = normalize(part)
        if not norm:
            continue
        best, best_len = None, 0   # 여러 항목에 걸리면 가장 긴 일치(Phenytoin vs Fosphenytoin 등)를 쓴다
        for i, terms in enumerate(NFS_TERMS):
            for t in terms:
                if term_matches(norm, t) and len(t) > best_len:
                    best, best_len = NFS_INGREDIENTS[i], len(t)
        if best:
            found.append(best)
    return sorted(set(found))


def _clean(t):
    t = re.sub(r"<[^>]+>", " ", t or "")
    t = html.unescape(t)
    return re.sub(r"[ \t ]+", " ", t).strip()


def parse_sections(doc_xml):
    """식약처 문서 XML -> [(소제목, [문단, ...]), ...]. 소제목이 없는 ARTICLE도 (빈 제목) 하나로 담는다."""
    if not doc_xml:
        return []
    secs = []
    try:
        root = ET.fromstring(doc_xml.strip())
        for art in root.iter("ARTICLE"):
            paras = [_clean("".join(p.itertext())) for p in art.iter("PARAGRAPH")]
            secs.append((_clean(art.get("title")), [p for p in paras if p]))
    except ET.ParseError:
        paras = [_clean(m.group(1)) for m in re.finditer(r"<!\[CDATA\[(.*?)\]\]>", doc_xml, re.S)]
        secs.append(("", [p for p in paras if p]))
    return secs


def cap_text(text, limit):
    return text if len(text) <= limit else text[:limit].rstrip() + "…"


def parse_plain(doc_xml, limit):
    """효능효과·용법용량처럼 한 덩어리로 읽는 문서 -> 줄바꿈으로 이어진 평문(소제목도 한 줄로)."""
    lines = []
    for title, paras in parse_sections(doc_xml):
        if title:
            lines.append(title)
        lines.extend(paras)
    return cap_text("\n".join(lines), limit)


# 복약정보 탭에 이미 따로 보여주는 보관 관련 항목은 주의사항에서 뺀다
_SKIP_WARN = re.compile(r"저장|보관")


def parse_warnings(nb_xml):
    """사용상의 주의사항 -> [[소제목, 본문], ...]. 소제목별 본문은 WARN_SECTION_MAX 자로 자른다(전체는 식약처 원문)."""
    out = []
    for title, paras in parse_sections(nb_xml):
        if _SKIP_WARN.search(title):
            continue
        body = cap_text("\n".join(paras), WARN_SECTION_MAX)
        if title or body:
            out.append([title, body])
    return out


_SENT_SPLIT = re.compile(r"(?<=[.!?。])\s+")
# '순환기계'·'소화기계'의 '기계'에 걸리지 않도록 앞 글자가 한글이면 제외
_DRIVE = re.compile(r"운전|(?<![가-힣])기계")
_ALCOHOL = re.compile(r"알코올|음주|주류|(?<![가-힣])술")
_ALCOHOL_ACTION = re.compile(r"병용|함께|동시|피하|삼가|금지|금주|증강|가중|상승|주의")
_BEDTIME = re.compile(r"취침|잠자리|자기 전|잠들기 전|수면 직전")
_NUM_PREFIX = re.compile(r"^\s*(?:\(?\d+[.)]|[①-⑳○●·\-])\s*")


def paragraph_sentences(doc_xml):
    """소제목·표는 빼고 문단만 문장 단위로 나눈다(번호 머리말 제거, 너무 짧거나 긴 조각 제외)."""
    out = []
    for _title, paras in parse_sections(doc_xml):
        for para in paras:
            if "\n" in para:      # 표(이상반응 빈도표 등)가 줄바꿈으로 뭉쳐 들어온 문단
                continue
            for sent in _SENT_SPLIT.split(para):
                sent = _NUM_PREFIX.sub("", sent).strip()
                if 8 <= len(sent) <= 300:
                    out.append(sent)
    return out


def build_guide(ud_xml, nb_xml, ee_xml):
    """복약정보 탭용: 허가사항 원문에서 근거 문장을 그대로 발췌한다(재작성하지 않음).
    tp = [[출처, 문장], ...]  출처: u=용법용량 첫 문장들, d=운전·기계조작 관련, a=알코올 관련.
    al = 알코올 주의 문장이 있는지, bd = 취침 전 복용 안내가 있는지."""
    ud = paragraph_sentences(ud_xml)
    nb = paragraph_sentences(nb_xml)
    ee = paragraph_sentences(ee_xml)
    tips, seen = [], set()

    def add(tag, sentence):
        sentence = cap_text(sentence, 220)
        if sentence not in seen:
            seen.add(sentence)
            tips.append([tag, sentence])

    for sentence in ud[:2]:
        add("u", sentence)
    for sentence in [x for x in nb if _DRIVE.search(x)][:2]:
        add("d", sentence)
    alcohol = next((x for x in nb if _ALCOHOL.search(x) and _ALCOHOL_ACTION.search(x)), "")
    if alcohol:
        add("a", alcohol)
    bedtime = any(_BEDTIME.search(x) for x in ud + ee)
    return tips, 1 if alcohol else 0, 1 if bedtime else 0


def parse_korean_ingredients(main_item_ingr):
    """MAIN_ITEM_INGR('[M239566]졸피뎀타르타르산염|...') -> ['졸피뎀타르타르산염', ...] (사진 인식 때 한글 성분명 대조용)"""
    out = []
    for part in (main_item_ingr or "").split("|"):
        name = re.sub(r"^\[[^\]]*\]", "", part).strip()
        if name and name not in out:
            out.append(name)
    return out


def parse_material(material):
    """MATERIAL_NAME('총량 : ..|성분명 : ..|분량 : ..|단위 : ..;...') -> '1정 중 · 성분 10 밀리그램, ...'"""
    if not material:
        return ""
    total, items = "", []
    for entry in material.split(";"):
        f = {}
        for part in entry.split("|"):
            if " : " in part:
                k, v = part.split(" : ", 1)
                f[k.strip()] = v.strip()
        name = f.get("성분명", "")
        if not name:
            continue
        if not total and f.get("총량") and not f["총량"].startswith("-"):
            total = f["총량"]
        amt = f.get("분량", "")
        if "." in amt:
            amt = amt.rstrip("0").rstrip(".")
        item = " ".join(x for x in (name, amt + f.get("단위", "") if amt else "") if x)
        if item not in items:
            items.append(item)
    text = ", ".join(items)
    return cap_text((total + " · " if total else "") + text, 300)


def date_dash(s):
    s = s or ""
    return f"{s[0:4]}-{s[4:6]}-{s[6:8]}" if re.fullmatch(r"\d{8}", s) else s


def make_getter(client):
    key = client.api_key if client.key_is_encoded else urllib.parse.quote(client.api_key, safe="")

    def get(endpoint, rows, page, tries=5):
        q = urllib.parse.urlencode({"numOfRows": rows, "pageNo": page, "type": "json"})
        url = f"{endpoint}?serviceKey={key}&{q}"
        last = None
        for attempt in range(tries):
            try:
                req = urllib.request.Request(url, headers={"User-Agent": "build-ingredient-map/2.0", "Accept": "application/json"})
                with urllib.request.urlopen(req, timeout=120) as resp:
                    payload = json.loads(resp.read().decode("utf-8"))
                header = payload.get("header") or payload.get("response", {}).get("header", {})
                code = str(header.get("resultCode", "00"))
                if code not in ("00", "0"):
                    raise RuntimeError(f"API resultCode={code} {header.get('resultMsg')}")
                return payload.get("body") or payload.get("response", {}).get("body", {})
            except Exception as e:  # noqa: BLE001 — 재시도 후 마지막 예외를 올린다
                last = e
                time.sleep(2 * (attempt + 1))
        raise last

    return get


def stage1_list(get):
    first = get(LIST_ENDPOINT, LIST_ROWS, 1)
    total = first.get("totalCount", 0)
    pages = (total + LIST_ROWS - 1) // LIST_ROWS
    print(f"[1단계] 목록 API: 전체 {total}건, {pages}페이지")
    matched = {}

    def take(body):
        for it in body.get("items", []) or []:
            seq = it.get("ITEM_SEQ")
            if not seq or seq in matched:
                continue
            risks = matched_risk_ingredients(it.get("ITEM_INGR_NAME") or "")
            if not risks:
                continue
            img = it.get("BIG_PRDT_IMG_URL") or ""
            matched[seq] = {
                "s": seq,
                "k": it.get("ITEM_NAME") or "",
                "e": it.get("ITEM_ENG_NAME") or "",
                "i": it.get("ITEM_INGR_NAME") or "",
                "r": risks,
                "c": 1 if (it.get("CANCEL_NAME") or "") not in ("", "정상") else 0,
                "g": img[len(IMG_PREFIX):] if img.startswith(IMG_PREFIX) else img,
                "d": it.get("EDI_CODE") or "",
                "_entp": it.get("ENTP_NAME") or "",
                "_permit": date_dash(it.get("ITEM_PERMIT_DATE")),
                "_type": it.get("SPCLTY_PBLC") or "",
                "_cls": re.sub(r"^\[[^\]]*\]", "", it.get("PRDUCT_TYPE") or "").strip(),
            }

    take(first)
    for p in range(2, pages + 1):
        take(get(LIST_ENDPOINT, LIST_ROWS, p))
        if p % 20 == 0 or p == pages:
            print(f"  {p}/{pages} 페이지, 선별 {len(matched)}건")
    print(f"[1단계] 완료: 선별 {len(matched)}건")
    return matched


def stage2_details(get, matched):
    os.makedirs(CACHE_DIR, exist_ok=True)
    # 캐시는 선별한 품목만 담으므로, 선별 대상이 달라지면 다른 파일을 쓴다(같은 빌드를 재개할 때만 재사용).
    key = hashlib.sha1(",".join(sorted(matched)).encode()).hexdigest()[:10]
    cache_path = os.path.join(CACHE_DIR, f"details_by_page.v6.{key}.jsonl")
    done = {}
    if os.path.exists(cache_path):
        with open(cache_path, encoding="utf-8") as f:
            for line in f:
                rec = json.loads(line)
                done[rec["page"]] = rec["items"]
    first = get(DETAIL_ENDPOINT, DETAIL_ROWS, 1)
    total = first.get("totalCount", 0)
    pages = (total + DETAIL_ROWS - 1) // DETAIL_ROWS
    print(f"[2단계] 상세 API: 전체 {total}건, {pages}페이지 (캐시된 페이지 {len(done)}개)")
    wanted = set(matched)
    lock = threading.Lock()
    counter = {"n": 0}

    def extract(body):
        out = {}
        for it in body.get("items", []) or []:
            seq = it.get("ITEM_SEQ")
            if seq in wanted:
                out[seq] = {
                    "n": it.get("NARCOTIC_KIND_CODE") or "",
                    "u": parse_plain(it.get("UD_DOC_DATA"), USAGE_MAX_CHARS),
                    "ee": parse_plain(it.get("EE_DOC_DATA"), EFFICACY_MAX_CHARS),
                    "w": parse_warnings(it.get("NB_DOC_DATA")),
                    "f": it.get("CHART") or "",
                    "sm": it.get("STORAGE_METHOD") or "",
                    "vt": it.get("VALID_TERM") or "",
                    "pk": cap_text(it.get("PACK_UNIT") or "", 200),
                    "mt": parse_material(it.get("MATERIAL_NAME")),
                }
                out[seq]["ik"] = parse_korean_ingredients(it.get("MAIN_ITEM_INGR"))
                out[seq]["tp"], out[seq]["al"], out[seq]["bd"] = build_guide(
                    it.get("UD_DOC_DATA"), it.get("NB_DOC_DATA"), it.get("EE_DOC_DATA"))
        return out

    def work(page):
        if page in done:
            return
        body = first if page == 1 else get(DETAIL_ENDPOINT, DETAIL_ROWS, page)
        items = extract(body)
        with lock:
            done[page] = items
            with open(cache_path, "a", encoding="utf-8") as f:
                f.write(json.dumps({"page": page, "items": items}, ensure_ascii=False) + "\n")
            counter["n"] += 1
            if counter["n"] % 20 == 0:
                print(f"  {counter['n']}페이지 새로 처리 (누적 {len(done)}/{pages}), 상세 확보 {sum(len(v) for v in done.values())}건", flush=True)

    with ThreadPoolExecutor(max_workers=DETAIL_WORKERS) as ex:
        list(ex.map(work, range(1, pages + 1)))

    details = {}
    for items in done.values():
        details.update(items)
    missing = [s for s in matched if s not in details]
    print(f"[2단계] 완료: 상세 {len(details)}건, 누락 {len(missing)}건")
    return details


def assign_warn_shards(matched, details):
    """주의사항 본문은 제네릭끼리 거의 같아서, 성분별로 묶어 같은 조각에 넣고 조각 안에서 중복을 없앤다(47MB -> 약 7MB).
    성분별 고유 본문 크기를 기준으로 탐욕적으로 SHARDS개에 나눈다. 반환: {국과수 성분: 조각 번호}"""
    bodies = {}
    for seq, m in matched.items():
        for _title, body in details.get(seq, {}).get("w", []):
            bodies.setdefault(m["r"][0], {})[cap_text(body, WARN_SECTION_MAX)] = len(body.encode("utf-8"))
    sizes = {ing: sum(v.values()) for ing, v in bodies.items()}
    load = [0] * SHARDS
    group_of = {}
    for ing, sz in sorted(sizes.items(), key=lambda x: (-x[1], x[0])):
        j = load.index(min(load))
        group_of[ing] = j
        load[j] += sz
    return group_of


def write_outputs(matched, details):
    os.makedirs(os.path.join(WEB_DIR, "details"), exist_ok=True)
    os.makedirs(os.path.join(WEB_DIR, "warn"), exist_ok=True)
    index = []
    shards = {i: {} for i in range(SHARDS)}
    group_of = assign_warn_shards(matched, details)
    warn_shards = {i: {"b": [], "p": {}} for i in range(SHARDS)}   # b: 고유 본문 목록, p: {seq: [[소제목, 본문 번호], ...]}
    body_index = {i: {} for i in range(SHARDS)}
    kind_counts = {}
    for seq, m in matched.items():
        d = details.get(seq, {})
        kind = {"마약": "m", "향정": "p"}.get(d.get("n", ""), "")
        if d.get("n") and not kind:
            kind = "o"  # 대마·한외마약 등 기타 구분
        kind_counts[d.get("n", "") or "(없음)"] = kind_counts.get(d.get("n", "") or "(없음)", 0) + 1
        h = group_of.get(m["r"][0], 0)
        index.append({k: m[k] for k in ("s", "k", "e", "i", "r", "c", "g", "d")} | {"n": kind, "h": h, "ik": d.get("ik", [])})
        shards[int(seq) % SHARDS][seq] = {
            "u": d.get("u", ""),
            "ee": d.get("ee", ""),
            "f": d.get("f", ""),
            "p": m["_entp"],
            "d": m["_permit"],
            "t": m["_type"],
            "sm": d.get("sm", ""),
            "vt": d.get("vt", ""),
            "pk": d.get("pk", ""),
            "mt": d.get("mt", ""),
            "cl": m["_cls"],
            "tp": d.get("tp", []),
            "al": d.get("al", 0),
            "bd": d.get("bd", 0),
        }
        secs = []
        for title, body in d.get("w", []):
            body = cap_text(body, WARN_SECTION_MAX)
            bi = body_index[h].get(body)
            if bi is None:
                bi = len(warn_shards[h]["b"])
                warn_shards[h]["b"].append(body)
                body_index[h][body] = bi
            secs.append([title, bi])
        warn_shards[h]["p"][seq] = secs
    with open(os.path.join(WEB_DIR, "ingredient_products.json"), "w", encoding="utf-8") as f:
        json.dump(index, f, ensure_ascii=False, separators=(",", ":"))
    for i in range(SHARDS):
        with open(os.path.join(WEB_DIR, "details", f"{i}.json"), "w", encoding="utf-8") as f:
            json.dump(shards[i], f, ensure_ascii=False, separators=(",", ":"))
        with open(os.path.join(WEB_DIR, "warn", f"{i}.json"), "w", encoding="utf-8") as f:
            json.dump(warn_shards[i], f, ensure_ascii=False, separators=(",", ":"))
    missing = [seq for seq in matched if seq not in details]
    with open(os.path.join(WEB_DIR, "data_meta.json"), "w", encoding="utf-8") as f:
        json.dump({"date": datetime.date.today().isoformat(), "products": len(index),
                   "ingredients": len(NFS_INGREDIENTS), "missing_details": len(missing)}, f)
    print("마약류 구분 분포:", kind_counts)
    print(f"저장: web/ingredient_products.json ({len(index)}건), web/details/0..{SHARDS-1}.json, web/warn/0..{SHARDS-1}.json")


def main():
    client = KdrugClient.from_env()
    get = make_getter(client)
    matched = stage1_list(get)
    details = stage2_details(get, matched)
    write_outputs(matched, details)


if __name__ == "__main__":
    sys.exit(main())
