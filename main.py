import yaml
import csv, json, os, re, sys, time
from dataclasses import dataclass, asdict
from typing import Dict, List, Tuple, Optional
from math import gcd
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment
import requests

try:
    from parse_deed_pdf import (
        parse_deed_pdf_to_rows,
        DeedPdfLimitError,
    )
    # 1단계 분리된 재개발 파서 가져오기
    from parse_redev_pdf import parse_pdf_four_blocks_to_rows
except ImportError:
    parse_deed_pdf_to_rows = None  # type: ignore
    parse_pdf_four_blocks_to_rows = None  # type: ignore
    DeedPdfLimitError = ValueError  # type: ignore

# 우편번호 조회 캐시 (주소 → 우편번호)
_POSTCODE_CACHE: Dict[str, str] = {}

# 실행 기준 경로 (파이썬 스크립트 / PyInstaller exe 모두 지원)
if getattr(sys, "frozen", False):
    # PyInstaller 등으로 빌드된 실행 파일 → exe 있는 폴더가 BASE_DIR
    BASE_DIR = os.path.dirname(sys.executable)
    # exe가 dist/ 안에 있고 config는 프로젝트 루트에 있는 경우: 상위 폴더에서 config 찾기
    _rules = os.path.join(BASE_DIR, "config", "rules.yaml")
    if not os.path.exists(_rules) and os.path.dirname(BASE_DIR):
        _parent = os.path.dirname(BASE_DIR)
        if os.path.exists(os.path.join(_parent, "config", "rules.yaml")):
            BASE_DIR = _parent
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# -----------------------
# Model (표준 데이터 형태)
# -----------------------
@dataclass
class Parcel:
    parcel_key: str
    main_no: int
    sub_no: int
    display: str  # 출력용 지번 또는 "301동 102호"
    seq: int = 0
    tosu_main: str = ""
    building: str = ""  # 재건축: "301동"
    unit: str = ""      # 재건축: "102호"
    # 권리내역 (PDF 등에서 추출)
    location: str = ""           # 소재지
    land_area_m2: str = ""       # 토지(대지) 면적 ㎡
    exclusive_area_m2: str = ""  # 전유부분 면적 ㎡
    land_ratio: str = ""         # 대지권비율
    is_shared: str = ""          # 공유여부 "유"/"무"
    jimok: str = ""              # 지목 (대, 전, 답, 임야 등)

@dataclass
class Owner:
    owner_key: str
    name_raw: str
    name_norm: str
    owner_type: str  # "person" | "corp" | "unknown"
    dob: str = ""        # 생년월일 (예: YYMMDD)
    address: str = ""    # 주소

@dataclass
class Ownership:
    parcel_key: str
    owner_key: str
    share_num: int
    share_den: int
    source_row: int
    tosu_sub: Optional[int] = None
    tosu_main_cell: str = ""
    tosu_dash_cell: str = ""
    tosu_sub_cell: str = ""
    row_type: str = "both"       # Step 4: land | building | both
    building_dong: str = ""
    permit_yn: str = ""

@dataclass
class Issue:
    code: str
    severity: str  # "info" | "warn" | "error"
    message: str
    context: dict

# -----------------------
# Input Row
# -----------------------
@dataclass
class InputRow:
    raw_parcel: str
    owner_name: str
    share: str
    building: str = ""  # 재건축: "301동"
    unit: str = ""      # 재건축: "102호"
    dob: str = ""       # 생년월일
    address: str = ""   # 주소
    # 권리내역 (PDF 한 건당 동일, 첫 행만 Parcel에 반영)
    location: str = ""
    land_area_m2: str = ""
    exclusive_area_m2: str = ""
    land_ratio: str = ""
    is_shared: str = ""
    jimok: str = ""              # 지목 (대, 전, 답, 임야 등)
    # Step 4: 토지·건축물 소유자 불일치 시 별도 행 (land | building | both)
    row_type: str = "both"       # "land"=토지만, "building"=건축물만, "both"=동일인
    building_dong: str = ""      # 동수 (건축물대장)
    permit_yn: str = ""          # 허가유무

# -----------------------
# Normalize helpers & rules
# -----------------------
def load_rules(path: str) -> dict:
    with open(path, encoding="utf-8") as f:
        data = yaml.safe_load(f) or {}
    return data


def get_active_rules(rules: dict) -> dict:
    """
    profile 기반 rules 구조에서 활성 프로필 설정을 꺼낸다.
    - rules.default_profile이 있으면 해당 프로필 사용
    - 없거나 profiles가 없으면, 기존(단일 dict) 구조로 간주하여 그대로 반환
    - profiles만 있을 때는 첫 번째 프로필을 사용
    """
    rules = rules or {}
    profiles = rules.get("profiles")

    # profiles가 없으면 기존 구조(단일 dict)로 취급
    if not isinstance(profiles, dict) or not profiles:
        return rules

    default_profile = rules.get("default_profile")
    if isinstance(default_profile, str) and default_profile in profiles:
        active = profiles.get(default_profile) or {}
        return active if isinstance(active, dict) else {}

    # default_profile이 없거나 잘못 지정된 경우: 첫 프로필 사용
    first_key = next(iter(profiles))
    active = profiles.get(first_key) or {}
    return active if isinstance(active, dict) else {}


def get_corp_keywords(active_rules: dict) -> List[str]:
    # YAML에 corp_keywords가 없으면 안전하게 기본값 사용
    default_keywords = [
        "주식회사",
        "(주)",
        "㈜",
        "재단",
        "법인",
        "조합",
        "유한회사",
        "(유)",
    ]
    owner_conf = (active_rules or {}).get("owner", {}) or {}
    kws = owner_conf.get("corp_keywords")
    if isinstance(kws, (list, tuple)) and kws:
        return list(kws)
    return default_keywords

def parse_parcel(raw: str) -> Tuple[Optional[int], Optional[int], str]:
    """
    raw: "227-1", "227", "227 - 01" 같은 값
    return: (main_no, sub_no, parcel_key)
    """
    if raw is None:
        return (None, None, "")

    s = raw.strip()
    s = re.sub(r"\s+", "", s)          # 공백 제거
    s = s.replace("번지", "")           # 혹시 "번지"가 붙으면 제거

    if "-" in s:
        a, b = s.split("-", 1)
        if a.isdigit() and b.isdigit():
            main_no = int(a)
            sub_no = int(b)
            return main_no, sub_no, f"{main_no}-{sub_no}"
        return (None, None, s)

    if s.isdigit():
        main_no = int(s)
        sub_no = 0
        return main_no, sub_no, f"{main_no}-0"

    return (None, None, s)

def parcel_display(main_no: int, sub_no: int, hide_sub_if_zero: bool) -> str:
    if hide_sub_if_zero and sub_no == 0:
        return f"{main_no}"
    return f"{main_no}-{sub_no}"

def normalize_owner_name(name: str) -> Tuple[str, str]:
    """(name_raw, name_norm)"""
    raw = (name or "").strip()
    norm = re.sub(r"\s+", " ", raw)  # 연속 공백 정리
    # 회사 표기 약간 정리 (원하면 더 확장)
    norm = norm.replace("㈜", "주식회사 ")
    norm = norm.replace("(주)", "주식회사 ")
    norm = re.sub(r"\s+", " ", norm).strip()
    return raw, norm


def classify_owner(name_norm: str, corp_keywords: List[str]) -> str:
    n = name_norm
    if any(k in n for k in corp_keywords):
        return "corp"
    # 너무 단순하지만 v0에서는 OK: 한글 2~4자면 person으로 추정
    if re.fullmatch(r"[가-힣]{2,4}", n):
        return "person"
    return "unknown"

def owner_key(owner_type: str, name_norm: str) -> str:
    # 키는 "유형:정규화이름"
    return f"{owner_type}:{name_norm}"

def parse_share(share: str) -> Tuple[Optional[int], Optional[int]]:
    """
    "1/2" 형태만 우선 지원.
    """
    s = (share or "").strip()
    if "/" in s:
        a, b = s.split("/", 1)
        a = a.strip(); b = b.strip()
        if a.isdigit() and b.isdigit() and int(b) != 0:
            return int(a), int(b)
    return (None, None)

# -----------------------
# IO
# -----------------------
def read_input_csv(path: str) -> List[InputRow]:
    rows: List[InputRow] = []
    with open(path, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for r in reader:
            rows.append(
                InputRow(
                    raw_parcel=r.get("raw_parcel", "").strip(),
                    owner_name=r.get("owner_name", "").strip(),
                    share=r.get("share", "").strip(),
                    building=r.get("building", "").strip(),
                    unit=r.get("unit", "").strip(),
                    dob=r.get("dob", "").strip(),
                    address=r.get("address", "").strip(),
                    location=r.get("location", "").strip(),
                    land_area_m2=r.get("land_area_m2", "").strip(),
                    exclusive_area_m2=r.get("exclusive_area_m2", "").strip(),
                    land_ratio=r.get("land_ratio", "").strip(),
                    is_shared=r.get("is_shared", "").strip(),
                    jimok=r.get("jimok", "").strip(),
                    row_type=r.get("row_type", "both").strip() or "both",
                    building_dong=r.get("building_dong", "").strip(),
                    permit_yn=r.get("permit_yn", "").strip(),
                )
            )
    return rows

def write_json(path: str, obj: dict) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)


def write_excel_parcel_owner_rows(result: dict, active_rules: dict, out_dir: str) -> None:
    """
    엑셀에서 바로 열 수 있는 CSV(행 = 소유자) 출력.
    numbering/output 관련 rules를 활용해 토지등소유자번호 3칸을 만든다.
    """
    output_conf = (active_rules or {}).get("output", {}) or {}
    mode = output_conf.get("mode", "parcel_owner_rows")
    if mode != "parcel_owner_rows":
        # 다른 모드는 아직 미구현
        return

    ownership_rows = result.get("ownerships") or []
    if not ownership_rows:
        return

    out_path = os.path.join(out_dir, "parcel_owner_rows.csv")
    os.makedirs(os.path.dirname(out_path), exist_ok=True)

    fieldnames = [
        "parcel_key",
        "owner_key",
        "tosu_main_cell",
        "tosu_dash_cell",
        "tosu_sub_cell",
        "share_num",
        "share_den",
    ]

    # Excel 호환성을 위해 utf-8-sig 사용
    with open(out_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for ow in ownership_rows:
            row = {
                "parcel_key": ow.get("parcel_key", ""),
                "owner_key": ow.get("owner_key", ""),
                "tosu_main_cell": ow.get("tosu_main_cell", ""),
                "tosu_dash_cell": ow.get("tosu_dash_cell", ""),
                "tosu_sub_cell": ow.get("tosu_sub_cell", ""),
                "share_num": ow.get("share_num", ""),
                "share_den": ow.get("share_den", ""),
            }
            writer.writerow(row)


def _clean_address_for_postcode(address: str) -> str:
    """
    카카오 API 검색용으로 주소를 약간 단순화한다.
    - '101동', '202호', '3층'과 같이 숫자+동/호/층 패턴 이후의 상세 주소는 잘라낸다.
    - 행정동 이름(서초동 등)은 '숫자+동' 패턴이 아니라서 그대로 유지된다.
    """
    if not address:
        return ""
    s = str(address).strip()
    # 1차: 콤마(,) 기준으로 앞부분만 사용.
    # 예: '... 28, 306동 1209호' → '... 28'
    if "," in s:
        s = s.split(",", 1)[0].strip()
    # 2차: 숫자+동/호/층 이후는 잘라낸다.
    # 예: '서울시 ... 123 101동 202호 3층' → '서울시 ... 123'
    m = re.search(r"\d+\s*(동|호|층)", s)
    if m:
        s = s[: m.start()].strip()
    # 공백 정리
    s = re.sub(r"\s+", " ", s)
    return s


def lookup_postcode_from_address(address: str, kakao_rest_api_key: str) -> str:
    """
    카카오 로컬 API를 사용해 주소 → 우편번호(zonecode)를 조회한다.
    - 주소가 비어 있거나, 키가 없거나, 오류가 나면 빈 문자열 반환.
    - 같은 '원본 주소 문자열'은 캐시하여 중복 호출을 줄인다.
    - 1차: 원본 주소로 조회, 실패 시 2차: 상세 정보를 제거한 주소로 재시도.
    """
    if not address or not kakao_rest_api_key:
        return ""

    address = str(address).strip()
    if not address:
        return ""

    cached = _POSTCODE_CACHE.get(address)
    if cached is not None:
        return cached

    def _call_kakao(query: str) -> str:
        try:
            url = "https://dapi.kakao.com/v2/local/search/address.json"
            headers = {"Authorization": f"KakaoAK {kakao_rest_api_key}"}
            params = {"query": query}
            resp = requests.get(url, headers=headers, params=params, timeout=2)
            # 429(호출 제한)인 경우 잠깐 대기 후 한 번만 재시도
            if resp.status_code == 429:
                time.sleep(0.2)
                resp = requests.get(url, headers=headers, params=params, timeout=2)
            if resp.status_code != 200:
                return ""
            data = resp.json()
            docs = data.get("documents") or []
            if not docs:
                return ""
            doc0 = docs[0] or {}
            road_addr = (doc0.get("road_address") or {}) or {}
            addr = (doc0.get("address") or {}) or {}
            zonecode = road_addr.get("zone_no") or addr.get("zip_code") or ""
            return str(zonecode or "").strip()
        except Exception:
            return ""

    # 1차: 원본 주소로 조회
    zonecode = _call_kakao(address)

    # 2차: 실패 시 상세 정보(101동, 202호, 3층 등)를 제거한 주소로 재시도
    if not zonecode:
        cleaned = _clean_address_for_postcode(address)
        if cleaned and cleaned != address:
            zonecode = _call_kakao(cleaned)

    # 최종 결과를 '원본 주소' 기준으로 캐싱
    _POSTCODE_CACHE[address] = zonecode or ""
    return zonecode or ""


def write_to_template_excel(result: dict, template_path: str, out_path: str, layout_config: Optional[dict] = None) -> None:
    """
    고정 엑셀 양식(template_path)의 본문 영역에 토지등소유자 행 데이터를 써 넣는다.
    layout_config(rules.yaml의 templates.xxx)가 있으면 start_row, sum_row, sum_columns, columns에 따라 출력한다.
    없으면 기존 고정 열 배치(B~P)로 쓴다.
    """
    ownership_rows = result.get("ownerships") or []
    owners = result.get("owners") or []
    parcels = result.get("parcels") or []
    if not ownership_rows:
        return

    owners_by_key = {o["owner_key"]: o for o in owners}
    parcels_by_key = {p["parcel_key"]: p for p in parcels}

    # rules.yaml에서 우편번호 서비스 설정 읽기
    kakao_rest_api_key = ""
    try:
        rules_path = os.path.join(BASE_DIR, "config", "rules.yaml")
        rules = load_rules(rules_path)
        services = (rules or {}).get("services") or {}
        postcode_conf = services.get("postcode") or {}
        if isinstance(postcode_conf, dict):
            kakao_rest_api_key = str(postcode_conf.get("kakao_rest_api_key") or "").strip()
    except Exception:
        kakao_rest_api_key = ""

    # 행이 많을 때는 우편번호 API 호출 생략 (재건축 등 대량 처리 시 지연·멈춤 방지)
    postcode_row_limit = 50
    if len(ownership_rows) > postcode_row_limit and kakao_rest_api_key:
        kakao_rest_api_key = ""

    wb = load_workbook(template_path)
    ws = wb.active

    layout = layout_config or {}
    start_row = int(layout.get("start_row") or 8)
    sum_row = int(layout.get("sum_row") or 7)
    sum_columns = layout.get("sum_columns") or ["M", "N", "O"]
    columns_map = layout.get("columns")  # { "B": "idx", "C": "tosu_main_cell", ... }

    parcel_key_for_land = set()

    for idx, ow in enumerate(ownership_rows, start=1):
        row_idx = start_row + idx - 1
        pkey = (ow.get("parcel_key") or "").strip()
        is_first_row_of_parcel = pkey and (pkey not in parcel_key_for_land)
        if is_first_row_of_parcel:
            parcel_key_for_land.add(pkey)

        parcel = parcels_by_key.get(ow.get("parcel_key", ""), {})
        building = parcel.get("building", "")
        unit = parcel.get("unit", "")

        owner = owners_by_key.get(ow["owner_key"], {})
        owner_name = owner.get("name_norm") or owner.get("name_raw") or ""
        owner_dob = owner.get("dob", "")
        owner_addr = owner.get("address", "")
        land_area_total = parcel.get("land_area_m2", "")
        land_ratio_str = parcel.get("land_ratio", "")
        # 공유여부: "유" 또는 "○" (공유자면 모든 행에 표기)
        is_shared_raw = parcel.get("is_shared", "")
        is_shared = "○" if is_shared_raw == "유" else (is_shared_raw or "")

        # 공부면적(전체): 대지 전체면적 × 대지권비율
        # 소유면적(각 소유자): 공부면적 × 소유자 지분
        # - 셀 값은 가능한 한 많은 소수 자릿수로 보관하고
        #   엑셀에서 표시 형식(0.00)만 소수 둘째 자리로 맞추면,
        #   공부면적 합과 소유면적 합의 계산값은 일치한다.
        unit_land_area = None
        owner_land_area = None
        try:
            # land_ratio 예: "75777분의 58.6"
            m = re.search(r"(\d+)\s*분의\s*([\d\.]+)", str(land_ratio_str))
            total = float(str(land_area_total)) if str(land_area_total) else 0.0
            share_num = ow.get("share_num") or 0
            share_den = ow.get("share_den") or 0
            if m and total > 0 and share_den:
                den = float(m.group(1))
                num = float(m.group(2))
                # 1호 전체의 대지권 면적(공부면적)
                unit_land = total * (num / den)
                unit_land_area = unit_land

                # 각 소유자의 대지 소유면적
                val = unit_land * (share_num / share_den)
                owner_land_area = val
        except Exception:
            unit_land_area = None
            owner_land_area = None

        building_digits = re.sub(r"[^\d]", "", str(building)) if building else ""
        unit_digits = re.sub(r"[^\d]", "", str(unit)) if unit else ""
        building_num = int(building_digits) if building_digits.isdigit() else None
        unit_num = int(unit_digits) if unit_digits.isdigit() else None

        postcode = lookup_postcode_from_address(owner_addr, kakao_rest_api_key) if kakao_rest_api_key else ""
        m_val = (unit_land_area if is_first_row_of_parcel else None) if unit_land_area is not None else None

        # 지번 3칸: 본번(숫자), "-", 부번(숫자 또는 공백)
        p_main = parcel.get("main_no")
        p_sub = parcel.get("sub_no")
        parcel_main_no = p_main if p_main is not None else ""
        parcel_sub_no = "" if (p_sub is None or p_sub == 0) else p_sub

        # Step 4: 토지소유자 ≠ 건축물소유자 시 별도 행 — row_type에 따라 열 채움
        # 토지소유자 행: 토지 관련 열만(지목·공부면적·소유면적), 건축물 열 공백
        # 건축물소유자 행: 건축물 관련 열만(동수·허가유무), 토지 열 공백. 연번·소재지(지번)는 각각/동일 유지
        row_type = ow.get("row_type", "both")
        if row_type == "building":
            m_val = None
            owner_land_area = None
        land_jimok = "" if row_type == "building" else (parcel.get("jimok") or "").strip()
        land_unit_area = "" if row_type == "building" else (m_val if m_val is not None else "")
        land_owner_area = "" if row_type == "building" else (owner_land_area if owner_land_area is not None else "")
        bld_dong = "" if row_type == "land" else (ow.get("building_dong") or "")
        bld_permit = "" if row_type == "land" else (ow.get("permit_yn") or "")
        # 건축물소유자 전용 행은 공유여부(토지 관련)도 공백
        is_shared_cell = "" if row_type == "building" else is_shared

        row_data = {
            "idx": idx,
            "tosu_main_cell": ow.get("tosu_main_cell", ""),
            "tosu_dash_cell": ow.get("tosu_dash_cell", ""),
            "tosu_sub_cell": ow.get("tosu_sub_cell", ""),
            "owner_name": owner_name,
            "dob": owner_dob,
            "postcode": postcode,
            "address": owner_addr,
            "location": (parcel.get("location") or "").strip(),  # 등기부등본상 소재지
            "building_num": building_num,
            "unit_num": unit_num,
            "parcel_main_no": parcel_main_no,
            "-": "-",
            "parcel_sub_no": parcel_sub_no,
            "unit_land_area": land_unit_area,
            "owner_land_area": land_owner_area,
            "jimok": land_jimok,
            "is_shared": is_shared_cell,
            "building_dong": bld_dong,
            "permit_yn": bld_permit,
            "": "",
        }

        if columns_map:
            for col, field in columns_map.items():
                val = row_data.get(field) if field in row_data else ""
                c = ws[f"{col}{row_idx}"]
                c.value = val
                if val != "" and field in ("idx", "tosu_main_cell", "tosu_dash_cell", "tosu_sub_cell", "building_num", "unit_num", "parcel_main_no", "parcel_sub_no"):
                    c.alignment = Alignment(horizontal="center", vertical="center")
        else:
            for col, val in [
                ("B", idx),
                ("C", ow.get("tosu_main_cell", "")),
                ("D", ow.get("tosu_dash_cell", "")),
                ("E", ow.get("tosu_sub_cell", "")),
            ]:
                c = ws[f"{col}{row_idx}"]
                c.value = val
                c.alignment = Alignment(horizontal="center", vertical="center")
            ws[f"F{row_idx}"] = owner_name
            ws[f"G{row_idx}"] = owner_dob
            ws[f"H{row_idx}"] = postcode
            ws[f"I{row_idx}"] = owner_addr
            ws[f"K{row_idx}"] = building_num
            ws[f"L{row_idx}"] = unit_num
            ws[f"M{row_idx}"] = m_val if m_val is not None else ""
            ws[f"N{row_idx}"] = ""
            ws[f"O{row_idx}"] = owner_land_area if owner_land_area is not None else ""
            ws[f"P{row_idx}"] = is_shared

    last_row = start_row + len(ownership_rows) - 1
    if last_row >= start_row:
        for col in sum_columns:
            ws[f"{col}{sum_row}"] = f"=SUM({col}{start_row}:{col}{last_row})"

    wb.save(out_path)

# -----------------------
# Engine v0
# -----------------------
def run_engine(rows: List[InputRow], active_rules: dict) -> dict:
    parcels: Dict[str, Parcel] = {}
    owners: Dict[str, Owner] = {}
    ownerships: List[Ownership] = []
    issues: List[Issue] = []

    corp_keywords = get_corp_keywords(active_rules)
    parcel_conf = (active_rules or {}).get("parcel", {}) or {}
    display_conf = parcel_conf.get("display", {}) or {}
    hide_sub_if_zero = bool(display_conf.get("hide_sub_if_zero", True))

    numbering_conf = (active_rules or {}).get("numbering", {}) or {}
    tosu_format = numbering_conf.get("tosu_format", "{seq:04d}")
    dash_symbol = numbering_conf.get("dash_symbol", "-")
    repeat_main_on_sub_rows = bool(numbering_conf.get("repeat_main_on_sub_rows", False))
    show_dash_only_when_sub_exists = bool(numbering_conf.get("show_dash_only_when_sub_exists", True))
    single_owner_sub_blank = bool(numbering_conf.get("single_owner_sub_blank", True))

    for idx, r in enumerate(rows, start=1):
        # 재건축: 동·호가 있으면 필지 = 동+호
        if (r.building or "").strip() and (r.unit or "").strip():
            pkey = f"{r.building.strip()} {r.unit.strip()}"
            if pkey not in parcels:
                parcels[pkey] = Parcel(
                    parcel_key=pkey,
                    main_no=0,
                    sub_no=0,
                    display=pkey,
                    building=r.building.strip(),
                    unit=r.unit.strip(),
                    location=(r.location or "").strip(),
                    land_area_m2=(r.land_area_m2 or "").strip(),
                    exclusive_area_m2=(r.exclusive_area_m2 or "").strip(),
                    land_ratio=(r.land_ratio or "").strip(),
                    is_shared=(r.is_shared or "").strip(),
                    jimok=(r.jimok or "").strip(),
                )
        else:
            main_no, sub_no, pkey = parse_parcel(r.raw_parcel)
            if main_no is None or sub_no is None:
                issues.append(Issue(
                    code="PARCEL_PARSE_FAIL",
                    severity="error",
                    message=f"지번 파싱 실패: '{r.raw_parcel}'",
                    context={"row": idx, "raw_parcel": r.raw_parcel}
                ))
                continue

            if pkey not in parcels:
                land_area_str = (r.land_area_m2 or "").strip()
                # 스캔 PDF 검증: 면적이 숫자가 아니거나 비정상 범위면 이슈 기록 (검수 참고)
                if land_area_str:
                    try:
                        area_val = float(land_area_str.replace(",", ""))
                        if area_val <= 0 or area_val > 999999:
                            issues.append(Issue(
                                code="LAND_AREA_SUSPICIOUS",
                                severity="warn",
                                message=f"면적 값 비정상(검수 권장): '{land_area_str}' ㎡",
                                context={"row": idx, "parcel": pkey}
                            ))
                    except ValueError:
                        issues.append(Issue(
                            code="LAND_AREA_NOT_NUMERIC",
                            severity="warn",
                            message=f"면적이 숫자가 아님(OCR 오류 가능): '{land_area_str}'",
                            context={"row": idx, "parcel": pkey}
                        ))
                parcels[pkey] = Parcel(
                    parcel_key=pkey,
                    main_no=main_no,
                    sub_no=sub_no,
                    display=parcel_display(main_no, sub_no, hide_sub_if_zero),
                    location=(r.location or "").strip(),
                    land_area_m2=land_area_str,
                    land_ratio=(r.land_ratio or "").strip(),
                    is_shared=(r.is_shared or "").strip(),
                    jimok=(r.jimok or "").strip(),
                )

        name_raw, name_norm = normalize_owner_name(r.owner_name)
        otype = classify_owner(name_norm, corp_keywords)
        okey = owner_key(otype, name_norm)

        if not name_norm:
            issues.append(Issue(
                code="OWNER_EMPTY",
                severity="error",
                message="소유자명이 비어있음",
                context={"row": idx, "raw_parcel": r.raw_parcel}
            ))
            continue

        if okey not in owners:
            owners[okey] = Owner(
                owner_key=okey,
                name_raw=name_raw,
                name_norm=name_norm,
                owner_type=otype,
                dob=r.dob,
                address=r.address,
            )
        else:
            # 같은 소유자가 여러 행에 등장하면, 처음 값이 비어 있을 때만 채운다.
            o = owners[okey]
            if not o.dob and r.dob:
                o.dob = r.dob
            if not o.address and r.address:
                o.address = r.address

        num, den = parse_share(r.share)
        if num is None or den is None:
            issues.append(Issue(
                code="SHARE_PARSE_FAIL",
                severity="warn",
                message=f"지분 파싱 실패: '{r.share}'",
                context={"row": idx, "owner": name_norm, "parcel": pkey}
            ))
            # v0에서는 누락 시 0/0으로 넣지 않고 ownership 생성을 스킵할지 선택 가능
            # 일단 스킵하지 않고 0/0로 넣으면 후처리 지옥이므로 "스킵"이 안전
            continue

        ownerships.append(
            Ownership(
                parcel_key=pkey,
                owner_key=okey,
                share_num=num,
                share_den=den,
                source_row=idx,
                row_type=getattr(r, "row_type", "both"),
                building_dong=(getattr(r, "building_dong", None) or "").strip(),
                permit_yn=(getattr(r, "permit_yn", None) or "").strip(),
            )
        )

    # 같은 필지·같은 소유자(예: 정한실이 1/5 + 4/5 취득)인 경우,
    # 소유지분을 합산해서 "한 사람 = 한 줄"이 되도록 정규화한다.
    if ownerships:
        merged: Dict[Tuple[str, str], Ownership] = {}
        for ow in ownerships:
            key = (ow.parcel_key, ow.owner_key)
            if key not in merged:
                merged[key] = Ownership(
                    parcel_key=ow.parcel_key,
                    owner_key=ow.owner_key,
                    share_num=ow.share_num,
                    share_den=ow.share_den,
                    source_row=ow.source_row,
                    row_type=getattr(ow, "row_type", "both"),
                    building_dong=getattr(ow, "building_dong", "") or "",
                    permit_yn=getattr(ow, "permit_yn", "") or "",
                )
                continue

            acc = merged[key]
            n1, d1 = acc.share_num, acc.share_den
            n2, d2 = ow.share_num, ow.share_den
            if d1 == d2:
                new_num, new_den = n1 + n2, d1
            else:
                new_num = n1 * d2 + n2 * d1
                new_den = d1 * d2
            g = gcd(new_num, new_den) if new_den else 1
            acc.share_num = new_num // g if g else new_num
            acc.share_den = new_den // g if g else new_den
            # 등기부 기재 순서를 최대한 보존하기 위해 가장 앞선 행 번호를 사용
            if ow.source_row < acc.source_row:
                acc.source_row = ow.source_row

        ownerships = list(merged.values())

    # 필지 번호(seq, tosu_main) 부여
    sort_fields = parcel_conf.get("sort") or ["main_no", "sub_no"]
    if not isinstance(sort_fields, (list, tuple)) or not sort_fields:
        sort_fields = ["main_no", "sub_no"]

    def parcel_sort_key(p: Parcel):
        # 재건축(동·호)이면 "문자"가 아니라 숫자 기준으로 정렬
        if (p.building or "").strip() and (p.unit or "").strip():
            import re as _re
            b = "".join(_re.findall(r"\d+", p.building)) if p.building else ""
            u = "".join(_re.findall(r"\d+", p.unit)) if p.unit else ""
            b_num = int(b) if b.isdigit() else 0
            u_num = int(u) if u.isdigit() else 0
            return (b_num, u_num)
        key_parts = []
        for field in sort_fields:
            if not isinstance(field, str):
                continue
            key_parts.append(getattr(p, field, 0))
        if not key_parts:
            key_parts = [p.main_no, p.sub_no]
        return tuple(key_parts)

    parcel_list = sorted(parcels.values(), key=parcel_sort_key)
    for i, p in enumerate(parcel_list, start=1):
        p.seq = i
        try:
            p.tosu_main = tosu_format.format(seq=i)
        except Exception:
            # 포맷이 잘못된 경우 최소한 seq를 문자열로라도 넣기
            p.tosu_main = str(i)

    # 소유자 부번(tosu_sub) 및 엑셀용 셀 값 부여
    from collections import defaultdict

    by_parcel = defaultdict(list)
    for ow in ownerships:
        by_parcel[ow.parcel_key].append(ow)

    for pkey, ows in by_parcel.items():
        ows_sorted = sorted(ows, key=lambda x: x.source_row)
        parcel = parcels.get(pkey)

        # 단독(1명)인 경우: 부번은 부여하지 않고 셀만 규칙에 따라 채움
        if len(ows_sorted) == 1:
            ow = ows_sorted[0]
            ow.tosu_sub = None
            if parcel is not None:
                ow.tosu_main_cell = parcel.tosu_main
            else:
                ow.tosu_main_cell = ""
            # 단독일 때는 보통 "-"를 표시하지 않음 (설정으로 제어)
            ow.tosu_dash_cell = "" if show_dash_only_when_sub_exists else dash_symbol
            if single_owner_sub_blank:
                ow.tosu_sub_cell = ""
            else:
                ow.tosu_sub_cell = "1"
            continue

        # 공유/다물권 (2명 이상)인 경우: 부번 및 셀 값 부여
        for j, ow in enumerate(ows_sorted, start=1):
            ow.tosu_sub = j
            if parcel is not None:
                if j == 1:
                    # 첫 행: 본번 표기
                    ow.tosu_main_cell = parcel.tosu_main
                else:
                    # 이후 행: 설정에 따라 본번 재표기 여부
                    ow.tosu_main_cell = parcel.tosu_main if repeat_main_on_sub_rows else ""
            else:
                ow.tosu_main_cell = ""

            ow.tosu_dash_cell = dash_symbol
            ow.tosu_sub_cell = str(j)

    # 정렬(기본): 본번/부번
    owner_list = sorted(owners.values(), key=lambda x: (x.owner_type, x.name_norm))
    # ownership는 필지 정렬 기준 + 원본 입력 순서(source_row) 기준으로 재정렬
    def _ownership_sort_key(x):
        p = parcels[x.parcel_key]
        if (p.building or "").strip() and (p.unit or "").strip():
            # 동/호는 문자열이 아니라 숫자 기준으로 정렬 (예: 101 < 1001)
            import re as _re

            b = "".join(_re.findall(r"\d+", p.building)) if p.building else ""
            u = "".join(_re.findall(r"\d+", p.unit)) if p.unit else ""
            b_num = int(b) if b.isdigit() else 0
            u_num = int(u) if u.isdigit() else 0
            return (b_num, u_num, x.source_row)
        return (p.main_no, p.sub_no, x.source_row)

    ownership_list = sorted(ownerships, key=_ownership_sort_key)

    return {
        "parcels": [asdict(p) for p in parcel_list],
        "owners": [asdict(o) for o in owner_list],
        "ownerships": [asdict(ow) for ow in ownership_list],
        "issues": [asdict(i) for i in issues],
        "stats": {
            "input_rows": len(rows),
            "parcels": len(parcel_list),
            "owners": len(owner_list),
            "ownerships": len(ownership_list),
            "issues": len(issues),
        }
    }

def _natural_sort_key(s: str):
    """파일명 자연 순서 정렬용 (1, 2, 10 순)."""
    parts = re.split(r"(\d+)", s)
    return tuple(int(p) if p.isdigit() else p.lower() for p in parts)


def _apply_location_normalize(rows: List[InputRow], replace_map: dict) -> List[InputRow]:
    """스캔 PDF OCR 오타 보정: rules.location_normalize 적용. config/rules.yaml 참고."""
    if not replace_map or not isinstance(replace_map, dict):
        return rows
    out: List[InputRow] = []
    for r in rows:
        loc = r.location
        for k, v in replace_map.items():
            if k and v is not None and k in loc:
                loc = loc.replace(k, str(v))
        if loc != r.location:
            out.append(InputRow(
                raw_parcel=r.raw_parcel,
                owner_name=r.owner_name,
                share=r.share,
                building=r.building,
                unit=r.unit,
                dob=r.dob,
                address=r.address,
                location=loc,
                land_area_m2=r.land_area_m2,
                exclusive_area_m2=r.exclusive_area_m2,
                land_ratio=r.land_ratio,
                is_shared=r.is_shared,
                jimok=r.jimok,
                row_type=r.row_type,
                building_dong=r.building_dong,
                permit_yn=r.permit_yn,
            ))
        else:
            out.append(r)
    return out


def _convert_four_blocks_to_input_rows(raw_rows: List[dict]) -> List[InputRow]:
    """
    Step 4: 4블록 파서 결과를 InputRow로 변환.
    토지소유자 ≠ 건축물소유자이면 토지 전용 행 + 건축물 전용 행으로 분리(연번 각각).
    """
    out: List[InputRow] = []
    for d in raw_rows:
        land_owners = d.get("land_owners") or []
        building_owners = d.get("building_owners") or []
        land_names = {o.get("owner_name", "").strip() for o in land_owners if o.get("owner_name")}
        building_names = {o.get("building_owner_name", "").strip() for o in building_owners if o.get("building_owner_name")}
        building_dong = d.get("building_dong", "")
        permit_yn = d.get("permit_yn", "")

        if building_owners and land_names != building_names:
            # 별도 행: 토지소유자 행(토지 열만) + 건축물소유자 행(건축물 열만)
            for o in land_owners:
                out.append(InputRow(
                    raw_parcel=d.get("raw_parcel", ""),
                    owner_name=o.get("owner_name", ""),
                    share=o.get("share", "1/1"),
                    building="",
                    unit="",
                    dob="",
                    address=o.get("address", ""),
                    location=d.get("location", ""),
                    land_area_m2=d.get("land_area_m2", ""),
                    exclusive_area_m2="",
                    land_ratio=d.get("land_ratio", "1분의 1"),
                    is_shared=d.get("is_shared", "무"),
                    jimok=d.get("jimok", ""),
                    row_type="land",
                    building_dong="",
                    permit_yn="",
                ))
            for o in building_owners:
                out.append(InputRow(
                    raw_parcel=d.get("raw_parcel", ""),
                    owner_name=o.get("building_owner_name", ""),
                    share=o.get("building_share", "1/1"),
                    building="",
                    unit="",
                    dob="",
                    address=o.get("building_address", ""),
                    location=d.get("location", ""),
                    land_area_m2="",
                    exclusive_area_m2="",
                    land_ratio="1분의 1",
                    is_shared="무",
                    jimok="",
                    row_type="building",
                    building_dong=building_dong,
                    permit_yn=permit_yn,
                ))
        else:
            # 동일인 또는 건축물 소유자 없음: 기존처럼 한 행에 토지+건축물
            for o in land_owners:
                out.append(InputRow(
                    raw_parcel=d.get("raw_parcel", ""),
                    owner_name=o.get("owner_name", ""),
                    share=o.get("share", "1/1"),
                    building="",
                    unit="",
                    dob="",
                    address=o.get("address", ""),
                    location=d.get("location", ""),
                    land_area_m2=d.get("land_area_m2", ""),
                    exclusive_area_m2="",
                    land_ratio=d.get("land_ratio", "1분의 1"),
                    is_shared=d.get("is_shared", "무"),
                    jimok=d.get("jimok", ""),
                    row_type="both",
                    building_dong=building_dong,
                    permit_yn=permit_yn,
                ))
    return out


def rows_from_deed_pdf(
    pdf_path: str,
    max_size_mb: Optional[float] = None,
    max_pages: Optional[int] = None,
    deed_type: str = "condo",
) -> List[InputRow]:
    """등기부 PDF 한 건을 파싱해 InputRow 리스트로 반환. deed_type: condo(집합건물) | land(토지/단독)"""
    if deed_type == "land":
        if parse_pdf_four_blocks_to_rows is None:
            raise ImportError("PDF 파싱 모듈을 사용할 수 없습니다. parse_redev_pdf.py 확인")
        # Step 3: 4블록 파서 사용
        raw_rows = parse_pdf_four_blocks_to_rows(pdf_path, max_size_mb=max_size_mb, max_pages=max_pages)
        if raw_rows and isinstance(raw_rows[0].get("land_owners"), list):
            return _convert_four_blocks_to_input_rows(raw_rows)
        # 1단계에서 기존 토지 파서(구형) 폴백 제거 (주석 처리됨)
        return []
    else:
        if parse_deed_pdf_to_rows is None:
            raise ImportError("PDF 파싱 모듈을 사용할 수 없습니다. parse_deed_pdf.py 및 pypdf 설치: pip install pypdf")
        raw_rows = parse_deed_pdf_to_rows(pdf_path, max_size_mb=max_size_mb, max_pages=max_pages)
    return [
        InputRow(
            raw_parcel=d.get("raw_parcel", ""),
            owner_name=d.get("owner_name", ""),
            share=d.get("share", ""),
            building=d.get("building", ""),
            unit=d.get("unit", ""),
            dob=d.get("dob", ""),
            address=d.get("address", ""),
            location=d.get("location", ""),
            land_area_m2=d.get("land_area_m2", ""),
            exclusive_area_m2=d.get("exclusive_area_m2", ""),
            land_ratio=d.get("land_ratio", ""),
            is_shared=d.get("is_shared", ""),
            jimok=d.get("jimok", ""),
        )
        for d in raw_rows
    ]


def run_from_pdf(
    pdf_path: str,
    template_path: str,
    out_dir: str,
    rules: dict,
    max_size_mb: Optional[float] = None,
    max_pages: Optional[int] = None,
) -> dict:
    """PDF 한 건 → 파싱 → 엔진 → result 반환. 엑셀은 호출하는 쪽에서 write_to_template_excel 호출."""
    active_rules = get_active_rules(rules)
    rows = rows_from_deed_pdf(pdf_path, max_size_mb=max_size_mb, max_pages=max_pages)
    if not rows:
        return {"parcels": [], "owners": [], "ownerships": [], "issues": [], "stats": {"input_rows": 0, "parcels": 0, "owners": 0, "ownerships": 0, "issues": 0}}
    result = run_engine(rows, active_rules)
    out_path = os.path.join(out_dir, "result.json")
    write_json(out_path, result)
    write_excel_parcel_owner_rows(result, active_rules, out_dir)
    return result


def run_folder_mode(folder_path: str, log_callback=None, template_key: str = "reconstruction"):
    """
    폴더 내 PDF 전체를 파싱 → 엔진 → out/ 결과 저장.
    log_callback(msg)가 있으면 print 대신 호출 (GUI용).
    template_key: "reconstruction"(재건축) → template.xlsx / "redevelopment"(재개발) → template_redevelopment.xlsx
    """
    log = log_callback if callable(log_callback) else lambda s: print(s, flush=True)
    rules_path = os.path.join(BASE_DIR, "config", "rules.yaml")
    rules = load_rules(rules_path)
    out_dir = os.path.join(BASE_DIR, "out")
    # rules.yaml 의 templates 에서 템플릿 파일·출력 파일명 결정
    templates_conf = (rules.get("templates") or {}) or {}
    tpl = templates_conf.get(template_key) or templates_conf.get("reconstruction") or {}
    tpl_file = (tpl.get("file") or "template.xlsx").strip() or "template.xlsx"
    tpl_out = (tpl.get("output") or "filled.xlsx").strip() or "filled.xlsx"
    template_path = os.path.join(BASE_DIR, "config", tpl_file)
    filled_path = os.path.join(out_dir, tpl_out)
    # 재개발: PDF마다 토지/집합건물 자동 판별(land 먼저 시도). 재건축: condo만.
    deed_type = tpl.get("deed_type")
    if deed_type is None:
        deed_type = "auto" if template_key == "redevelopment" else "condo"
    limits = rules.get("limits") or {}
    max_size_mb = limits.get("pdf_max_size_mb")
    max_pages = limits.get("pdf_max_pages")
    pdf_include = limits.get("pdf_file_include") or tpl.get("pdf_file_include")
    pdf_exclude = limits.get("pdf_file_exclude") or tpl.get("pdf_file_exclude")
    pdf_sort = limits.get("pdf_sort") or tpl.get("pdf_sort") or "alpha"

    arg = os.path.abspath(folder_path)
    if not os.path.isdir(arg):
        log(f"폴더를 찾을 수 없습니다: {arg}")
        return False
    pdf_candidates = [os.path.join(arg, f) for f in os.listdir(arg) if f.lower().endswith(".pdf")]
    if pdf_include and isinstance(pdf_include, str):
        pdf_candidates = [p for p in pdf_candidates if pdf_include in os.path.basename(p)]
    if pdf_exclude and isinstance(pdf_exclude, str):
        pdf_candidates = [p for p in pdf_candidates if pdf_exclude not in os.path.basename(p)]
    if pdf_sort == "natural":
        pdf_files = sorted(pdf_candidates, key=lambda p: _natural_sort_key(os.path.basename(p)))
    else:
        pdf_files = sorted(pdf_candidates, key=lambda p: os.path.basename(p).lower())
    if not pdf_files:
        log(f"폴더에 PDF 파일이 없습니다 (필터 적용 후 0건): {arg}")
        return False
    log(f"PDF {len(pdf_files)}개 발견. 순차 파싱 후 한 번에 정렬·출력합니다. (deed_type={deed_type})")
    all_rows: List[InputRow] = []
    failed: List[Tuple[str, str]] = []
    for i, pdf_path in enumerate(pdf_files, start=1):
        if i % 50 == 0 or i == len(pdf_files):
            log(f"  파싱 중… {i}/{len(pdf_files)}")
        try:
            if deed_type == "auto":
                # 재개발: 토지 파서 먼저 시도, 결과 없으면 집합건물 파서
                rows = rows_from_deed_pdf(pdf_path, max_size_mb=max_size_mb, max_pages=max_pages, deed_type="land")
                if not rows:
                    rows = rows_from_deed_pdf(pdf_path, max_size_mb=max_size_mb, max_pages=max_pages, deed_type="condo")
            else:
                rows = rows_from_deed_pdf(pdf_path, max_size_mb=max_size_mb, max_pages=max_pages, deed_type=deed_type)
            all_rows.extend(rows)
        except DeedPdfLimitError as e:
            failed.append((pdf_path, f"한도초과: {e}"))
        except Exception as e:
            failed.append((pdf_path, str(e)))
    if failed:
        log(f"실패 {len(failed)}건 (일부만 처리됩니다):")
        for path, msg in failed[:10]:
            log(f"  - {os.path.basename(path)}: {msg[:80]}")
        if len(failed) > 10:
            log(f"  … 외 {len(failed) - 10}건")
    if not all_rows:
        log("처리된 PDF가 없습니다.")
        return False
    # 스캔 PDF OCR 오타 보정: 소재지 치환 (config/rules.yaml 의 location_normalize)
    replace_map = rules.get("location_normalize") or {}
    if replace_map:
        all_rows = _apply_location_normalize(all_rows, replace_map)
        log(f"소재지 정규화 적용 (규칙 {len(replace_map)}개)")
    active_rules = get_active_rules(rules)
    log(f"엔진 실행 중… (입력 행 {len(all_rows)}개)")
    result = run_engine(all_rows, active_rules)
    log("JSON/CSV 저장 중…")
    try:
        write_json(os.path.join(out_dir, "result.json"), result)
        write_excel_parcel_owner_rows(result, active_rules, out_dir)
    except Exception as e:
        log(f"JSON/CSV 저장 오류: {e}")
    if os.path.exists(template_path):
        log("엑셀 양식 채우는 중…")
        try:
            write_to_template_excel(result, template_path, filled_path, layout_config=tpl)
            log(f"엑셀 양식 채우기 완료: {filled_path}")
        except Exception as e:
            log(f"엑셀 양식 채우기 오류: {e}")
    else:
        log(f"Template not found: {template_path}")
    issues = result.get("issues") or []
    if issues:
        log(f"검수 권장: 이슈 {len(issues)}건 (out/result.json 의 issues 참고)")
    log(f"완료 (폴더): {result['stats']} | 실패 {len(failed)}건")
    return True


def main():
    rules_path = os.path.join(BASE_DIR, "config", "rules.yaml")
    rules = load_rules(rules_path)
    out_dir = os.path.join(BASE_DIR, "out")
    template_path = os.path.join(BASE_DIR, "config", "template.xlsx")
    filled_path = os.path.join(out_dir, "filled.xlsx")

    # 인자로 PDF 경로 또는 폴더가 주어지면: 파싱 → 엔진 → 엑셀 명부 출력
    if len(sys.argv) > 1:
        arg = os.path.abspath(sys.argv[1])
        limits = rules.get("limits") or {}
        max_size_mb = limits.get("pdf_max_size_mb")
        max_pages = limits.get("pdf_max_pages")

        if os.path.isdir(arg):
            # 폴더: 폴더 내 모든 PDF 수집 → 합쳐서 엔진 한 번 → 동·호순 정렬된 명부 출력
            pdf_files = sorted(
                [os.path.join(arg, f) for f in os.listdir(arg) if f.lower().endswith(".pdf")],
                key=str.lower,
            )
            if not pdf_files:
                print(f"폴더에 PDF 파일이 없습니다: {arg}")
                sys.exit(1)
            print(f"PDF {len(pdf_files)}개 발견. 순차 파싱 후 한 번에 정렬·출력합니다.", flush=True)
            all_rows: List[InputRow] = []
            failed: List[Tuple[str, str]] = []
            for i, pdf_path in enumerate(pdf_files, start=1):
                if i % 50 == 0 or i == len(pdf_files):
                    print(f"  파싱 중… {i}/{len(pdf_files)}", flush=True)
                try:
                    rows = rows_from_deed_pdf(pdf_path, max_size_mb=max_size_mb, max_pages=max_pages)
                    all_rows.extend(rows)
                except DeedPdfLimitError as e:
                    failed.append((pdf_path, f"한도초과: {e}"))
                except Exception as e:
                    failed.append((pdf_path, str(e)))
            if failed:
                print(f"실패 {len(failed)}건 (일부만 처리됩니다):")
                for path, msg in failed[:10]:
                    print(f"  - {os.path.basename(path)}: {msg[:80]}")
                if len(failed) > 10:
                    print(f"  … 외 {len(failed) - 10}건")
            if not all_rows:
                print("처리된 PDF가 없습니다.")
                sys.exit(1)
            active_rules = get_active_rules(rules)
            print(f"엔진 실행 중… (입력 행 {len(all_rows)}개)", flush=True)
            result = run_engine(all_rows, active_rules)
            print("JSON/CSV 저장 중…", flush=True)
            write_json(os.path.join(out_dir, "result.json"), result)
            write_excel_parcel_owner_rows(result, active_rules, out_dir)
            if os.path.exists(template_path):
                write_to_template_excel(result, template_path, filled_path)
                print(f"엑셀 양식 채우기 완료: {filled_path}", flush=True)
            else:
                print(f"Template not found: {template_path}", flush=True)
            print("완료 (폴더):", result["stats"], f"| 실패 {len(failed)}건", flush=True)
            return

        if arg.lower().endswith(".pdf") and os.path.isfile(arg):
            # 단일 PDF: 템플릿 선택 — 두 번째 인자로 "redevelopment" 주면 재개발, 없으면 재건축
            # 사용 예: python main.py "파일.pdf"  → 재건축 | python main.py "파일.pdf" redevelopment  → 재개발
            template_key = "redevelopment" if len(sys.argv) > 2 and (sys.argv[2] or "").strip().lower() == "redevelopment" else "reconstruction"
            templates_conf = (rules.get("templates") or {}) or {}
            tpl = templates_conf.get(template_key) or templates_conf.get("reconstruction") or {}
            tpl_file = (tpl.get("file") or "template.xlsx").strip() or "template.xlsx"
            tpl_out = (tpl.get("output") or "filled.xlsx").strip() or "filled.xlsx"
            template_path = os.path.join(BASE_DIR, "config", tpl_file)
            filled_path = os.path.join(out_dir, tpl_out)
            # 토지(land) 먼저 시도, 행 없으면 집합건물(condo) 시도
            try:
                rows = rows_from_deed_pdf(arg, max_size_mb=max_size_mb, max_pages=max_pages, deed_type="land")
                if not rows:
                    rows = rows_from_deed_pdf(arg, max_size_mb=max_size_mb, max_pages=max_pages, deed_type="condo")
                if not rows:
                    print("PDF에서 추출된 행이 없습니다. (토지/집합건물 파서 모두 0건)")
                    sys.exit(1)
                active_rules = get_active_rules(rules)
                result = run_engine(rows, active_rules)
                out_path = os.path.join(out_dir, "result.json")
                write_json(out_path, result)
                write_excel_parcel_owner_rows(result, active_rules, out_dir)
            except DeedPdfLimitError as e:
                print(f"한도 초과: {e}")
                sys.exit(1)
            if os.path.exists(template_path):
                write_to_template_excel(result, template_path, filled_path, layout_config=tpl)
                print(f"Wrote filled Excel ({'재개발' if template_key == 'redevelopment' else '재건축'}): {filled_path}")
            else:
                print(f"Template not found: {template_path}")
            print("OK (PDF):", result["stats"])
            return

        print("PDF 파일 경로 또는 PDF가 들어 있는 폴더 경로를 지정하세요.")
        sys.exit(1)

    # 기본: CSV 입력 → 엔진 → JSON + 엑셀
    in_path = os.path.join(BASE_DIR, "data", "sample_input.csv")
    out_path = os.path.join(out_dir, "result.json")
    active_rules = get_active_rules(rules)
    rows = read_input_csv(in_path)
    result = run_engine(rows, active_rules)
    write_json(out_path, result)
    write_excel_parcel_owner_rows(result, active_rules, os.path.dirname(out_path))
    if os.path.exists(template_path):
        write_to_template_excel(result, template_path, filled_path)
        print(f"Wrote filled Excel: {filled_path}")
    else:
        print(f"Template not found, skip Excel fill: {template_path}")
    print("OK:", result["stats"])
    print(f"Wrote: {out_path}")


if __name__ == "__main__":
    main()