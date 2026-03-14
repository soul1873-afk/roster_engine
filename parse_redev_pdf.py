# -*- coding: utf-8 -*-
import re
from typing import List, Tuple, Optional, Dict, Any

from parse_deed_pdf import (
    _check_pdf_limits,
    _extract_text_fitz,
    _extract_text,
    _extract_jimok_from_block,
    _parse_owners_from_summary,  # 재건축 요약표 파서 재활용
)


def _extract_title_block(text: str) -> str:
    """
    등기부 표제부 블록 추출.
    - 시작: "표 제 부" 또는 "표제부"
    - 종료: "갑 구" 또는 "갑구" 직전
    찾지 못하면 빈 문자열 반환.
    """
    start_match = re.search(r"표\s*제\s*부", text)
    if not start_match:
        start_match = re.search(r"표제부", text)
    if not start_match:
        return ""
    start = start_match.start()

    end_match = re.search(r"갑\s*구", text)
    if not end_match:
        end_match = re.search(r"갑구", text)
    end = end_match.start() if end_match else len(text)

    return text[start:end]


def _find_blocks_by_keywords(text: str) -> Dict[str, str]:
    """
    PDF 텍스트에서 4종 블록을 키워드로 찾아 구간 텍스트 반환.
    동일 타입 블록이 여러 개 있으면 전부 찾아 이어 붙임 (finditer → 지번 기준 merge).
    - 토지대장: "토지 대장" 또는 "토지대장"
    - 건축물대장: "건축물대장"
    - 토지등기: "토지" + "등기사항" (같은 블록)
    - 건축물등기: "건물" + "등기사항" (같은 블록)
    """
    blocks: Dict[str, str] = {
        "토지대장": "",
        "건축물대장": "",
        "토지등기": "",
        "건축물등기": "",
    }
    # 토지 대장: 전체 블록 finditer 후 이어 붙임
    parts_land = [
        m.group(0) for m in re.finditer(
            r"토지\s*대\s*장[\s\S]*?(?=건축물\s*대\s*장|토지\s*등기사항|건물\s*등기사항|$)",
            text, re.IGNORECASE
        )
    ]
    if parts_land:
        blocks["토지대장"] = "\n".join(parts_land)
    # 건축물대장
    parts_bld = [
        m.group(0) for m in re.finditer(
            r"건축물\s*대\s*장[\s\S]*?(?=토지\s*대\s*장|토지\s*등기사항|건물\s*등기사항|$)",
            text, re.IGNORECASE
        )
    ]
    if parts_bld:
        blocks["건축물대장"] = "\n".join(parts_bld)
    # 토지 + 등기사항
    parts_t = [
        m.group(0) for m in re.finditer(
            r"\[?\s*토지\s*\]?[\s\S]{0,100}?등기사항\s*전부[\s\S]*?(?=\[?\s*건물\s*\]?|건축물\s*대\s*장|$)",
            text
        )
    ]
    if parts_t:
        blocks["토지등기"] = "\n".join(parts_t)
    # 건물 + 등기사항
    parts_b = [
        m.group(0) for m in re.finditer(
            r"\[?\s*건물\s*\]?[\s\S]{0,100}?등기사항\s*전부[\s\S]*?(?=\[?\s*토지\s*\]?|토지\s*대\s*장|$)",
            text
        )
    ]
    if parts_b:
        blocks["건축물등기"] = "\n".join(parts_b)
    return blocks


def _parse_block_land_register(block: str) -> List[Dict[str, Any]]:
    """토지대장 블록에서 지번, 지목, 공부면적 추출. 동일 지번은 첫 번째만 사용."""
    rows: List[Dict[str, Any]] = []
    seen_parcels: set = set()
    if not block.strip():
        return rows
    # 지번: "57 - 1" 또는 "57-1" 형태 (동일 지번 중복 제거)
    for m in re.finditer(r"(\d+)\s*[-－]\s*(\d+)\s*[\s\S]{0,200}?(\d+\.?\d*)\s*[㎡m²Ⅲ]?", block):
        main_no, sub_no = m.group(1), m.group(2)
        raw_parcel = f"{main_no}-{sub_no}"
        if raw_parcel in seen_parcels:
            continue
        seen_parcels.add(raw_parcel)
        land_area_m2 = m.group(3) if m.lastindex >= 3 else ""
        jimok = _extract_jimok_from_block(block)
        loc_m = re.search(r"(서울|부산|대구|인천|대전|광주|울산|세종|경기|강원|충북|충남|전북|전남|경북|경남|제주)[^\n]{5,80}", block)
        location = loc_m.group(0).strip() if loc_m else ""
        rows.append({
            "raw_parcel": raw_parcel,
            "location": re.sub(r"\s+", " ", location),
            "jimok": jimok,
            "land_area_m2": land_area_m2,
        })
    if not rows:
        # 단일 필지: 지번 한 번만
        m_ji = re.search(r"(\d+)\s*[-－]\s*(\d+)", block)
        if m_ji:
            raw_parcel = f"{m_ji.group(1)}-{m_ji.group(2)}"
            jimok = _extract_jimok_from_block(block)
            loc_m = re.search(r"(서울|부산|대구|인천|대전|광주|울산|세종|경기|강원|충북|충남|전북|전남|경북|경남|제주)[^\n]{5,80}", block)
            location = loc_m.group(0).strip() if loc_m else ""
            m_area = re.search(r"(\d+\.?\d*)\s*[㎡m²Ⅲ]", block) or re.search(r"대\s*(\d+\.?\d*)", block)
            land_area_m2 = m_area.group(1) if m_area else ""
            rows.append({"raw_parcel": raw_parcel, "location": location, "jimok": jimok, "land_area_m2": land_area_m2})
    return rows


def _parse_block_building_register(block: str) -> List[Dict[str, Any]]:
    """건축물대장 블록에서 동수, 허가유무 추출."""
    rows: List[Dict[str, Any]] = []
    if not block.strip():
        return rows
    # 동: "제 1 동", "제1동" 등
    dong_m = re.search(r"제\s*(\d+)\s*동", block)
    dong = dong_m.group(1) + "동" if dong_m else ""
    # 허가유무: "허가" / "무허가" 등
    permit = "유" if re.search(r"허\s*가|준\s*공", block) else ("무" if re.search(r"무\s*허\s*가", block) else "")
    if dong or permit:
        ji_m = re.search(r"(\d+)\s*[-－]\s*(\d+)", block)
        raw_parcel = f"{ji_m.group(1)}-{ji_m.group(2)}" if ji_m else ""
        # 지번 없으면 merge 시 빈 키로 섞이지 않도록 스킵
        if raw_parcel:
            rows.append({"raw_parcel": raw_parcel, "building_dong": dong, "permit_yn": permit})
    return rows


def _parse_block_land_deed(block: str) -> List[Dict[str, Any]]:
    """
    토지등기 블록(등기사항 전부 본문)에서 토지소유자, 주소, 지분, 소유면적 추출.
    [1순위] 본문 전용 패턴만 사용. 실패 시 단독소유로 두고, 호출측에서 2순위로 요약 보강.
    """
    rows: List[Dict[str, Any]] = []
    if not block.strip():
        return rows
    _skip_names = ("소유권이전", "매매", "증여", "확인불가", "기록사항", "없음", "단독소유", "변경", "갑", "을")
    for bl in re.split(r"등기사항\s*전부", block):
        if "[토지]" not in bl and "토지" not in bl:
            continue
        m = re.search(r"\[?\s*토지\s*\]?\s*([^\n\[]+?)\s+(\d+)\s*[-－]\s*(\d+)", bl, re.DOTALL)
        if not m:
            continue
        location = re.sub(r"\s+", " ", m.group(1).strip())
        raw_parcel = f"{m.group(2)}-{m.group(3)}"
        share_str = "1/1"
        if re.search(r"단독\s*소유", bl):
            share_str = "1/1"
        else:
            sm = re.search(r"최종\s*지\s*분[\s\S]{0,80}?(\d+)\s*/\s*(\d+)", bl)
            if sm:
                share_str = f"{sm.group(1)}/{sm.group(2)}"
            else:
                sm2 = re.search(r"(\d+)\s*/\s*(\d+)", bl)
                if sm2:
                    share_str = f"{sm2.group(1)}/{sm2.group(2)}"
        owners: List[Dict[str, Any]] = []
        # ---------- 1순위: 등기사항 전부 본문 — "권리자 및 기타사항"에서 소유자 추출 ----------
        # 등기사항전부증명서상 권리자 및 기타사항 = 갑구에서 실제 소유자 이름이 나오는 위치
        # 0) 권리자 및 기타사항 … "소유자 국" 다음 줄에 이름 (표 형식)
        name_r = re.search(r"권리자\s*및\s*기타사항[\s\S]{0,350}?소유자\s*국\s*[\s\S]{0,100}?([가-힣]{2,})\s*(?:\n|\d+년|권\s*리)", bl)
        if name_r:
            name = re.sub(r"\s+", " ", name_r.group(1).strip()).strip()
            if name and name not in _skip_names and name not in ("기획", "재정부", "관리청"):
                owners.append({"name": name, "share": share_str, "address": ""})
        # 0-2) 권리자 및 기타사항 … 등 기 목 적 다음 순위(1:) 다음 줄 이름
        if not owners:
            name_r2 = re.search(r"권리자\s*및\s*기타사항[\s\S]{0,250}?등\s*기\s*목\s*적[\s\S]{0,250}?(?:\d+\s*:)\s*([가-힣]{2,})\s*(?:\n|\d+년)", bl)
            if name_r2:
                name = name_r2.group(1).strip()
                if name and name not in _skip_names and name not in ("기획", "재정부"):
                    owners.append({"name": name, "share": share_str, "address": ""})
        # 0-3) 권리자 및 기타사항 … 순위 번 호 … 다음에 오는 첫 한글 이름(2자 이상)
        if not owners:
            name_r3 = re.search(r"권리자\s*및\s*기타사항[\s\S]{0,400}?순위\s*번\s*호[\s\S]{0,200}?([가-힣]{2,})\s*(?:\n|\d+년|\d+월|권\s*리|소유권)", bl)
            if name_r3:
                name = name_r3.group(1).strip()
                if name and name not in _skip_names and name not in ("기획", "재정부", "등기", "목적"):
                    owners.append({"name": name, "share": share_str, "address": ""})
        
        # 0-4) 문제 1/2 해결: 소유자/공유자 키워드 바로 옆에 이름(또는 법인명)과 번호가 오고, 그 다음 줄에 주소가 오는 패턴
        # 예: "소유자 주식회사은민 131411-0465578 \n 경기도 안산시 상록구 광덕1로 385, 308호"
        if not owners:
            for line_idx, line in enumerate(bl.split("\n")):
                # "소유자" 또는 "공유자" 로 시작하고 이어서 이름이 나오는 형태
                m_owner = re.search(r"(소유자|공유자)\s+([가-힣a-zA-Z\(\)]+(?:주식회사|㈜|\(주\))?[가-힣a-zA-Z\(\)]*)\s+[\d\-]+", line)
                if m_owner:
                    name = m_owner.group(2).strip()
                    if name and name not in _skip_names:
                        # 이름 다음 줄이 보통 주소임. 블록의 다음 줄을 주소로 취함.
                        addr = ""
                        lines = bl.split("\n")
                        if line_idx + 1 < len(lines):
                            next_line = lines[line_idx + 1].strip()
                            # 다음 줄이 주소일 가능성이 높음 (너무 짧거나 숫자만 있는 줄은 제외)
                            if len(next_line) > 5 and not re.match(r"^[\d\s\-\.]+$", next_line) and "기록사항" not in next_line:
                                addr = next_line
                        owners.append({"name": name, "share": share_str, "address": addr})
                        break
        # ---------- 본문 기타: 명의인 표시 등 ----------
        # 1) 명의인 표시 다음 이름 + 주민번호 형태 (공백 허용)
        if not owners:
            name_m = re.search(r"명\s*의\s*인\s*표\s*시[\s\S]{0,350}?(\S{2,})\s+[\d\-－]\d*\s*[\d\-－*＊·]\s*\d+", bl)
            if name_m:
                name = re.sub(r"\s+", "", name_m.group(1).strip())
                if name and name not in _skip_names:
                    owners.append({"name": name, "share": share_str, "address": ""})
        # 2) 명 의 인 표시 ... 이름 ... (변 경|기록사항|열람) — 본문에서 이름만 있는 경우
        if not owners:
            name_m2 = re.search(r"명\s*의\s*인\s*표\s*시\s*[\s\S]{0,400}?([가-힣]{2,})\s*(?:\n|\s*변\s*경|\s*기록\s*사항|열람)", bl)
            if name_m2:
                name = name_m2.group(1).strip()
                if name and name not in _skip_names:
                    owners.append({"name": name, "share": share_str, "address": ""})
        # 3) 1번등기 명 의 인 표시 다음 줄/같은 블록 한글 이름
        if not owners:
            name_m3 = re.search(r"\d*\s*번\s*등기\s*명\s*의\s*인\s*표\s*시[\s\S]{0,200}?([가-힣]{2,})\s*(?:\n|변\s*경|기록)", bl)
            if name_m3:
                name = name_m3.group(1).strip()
                if name and name not in _skip_names:
                    owners.append({"name": name, "share": share_str, "address": ""})
        # 4) 갑/을 구분 다음 이름 (본문 표 형식)
        if not owners:
            name_m4 = re.search(r"명\s*의\s*인\s*표\s*시[\s\S]{0,120}?(?:갑|을)\s*[\s\S]{0,100}?([가-힣]{2,})\s*(?:\n|[\d\-])", bl)
            if name_m4:
                name = name_m4.group(1).strip()
                if name and name not in _skip_names:
                    owners.append({"name": name, "share": share_str, "address": ""})
        # 5) 소유권 이전 … 명의인 표시 … 이름 (본문 갑구)
        if not owners:
            name_m5 = re.search(r"소유권\s*이\s*전[\s\S]{0,300}?명\s*의\s*인[\s\S]{0,250}?([가-힣]{2,})\s*(?:\n|\(|변|기록)", bl)
            if name_m5:
                name = name_m5.group(1).strip()
                if name and name not in _skip_names:
                    owners.append({"name": name, "share": share_str, "address": ""})
        # 6) 일반적 명의인 … 비공백 2자 이상 + 주민번호 일부 (숫자-숫자)
        if not owners:
            name_m6 = re.search(r"명\s*의\s*인\s*표\s*시[\s\S]{0,300}?([^\s\n]{2,})\s+[\d\-－]\d{6}\s*[\-－]\s*\d", bl)
            if name_m6:
                name = re.sub(r"\s+", "", name_m6.group(1).strip())
                if name and name not in _skip_names and not re.match(r"^\d+$", name):
                    owners.append({"name": name, "share": share_str, "address": ""})
        if not owners:
            owners.append({"name": "단독소유", "share": share_str, "address": ""})
        area_m = re.search(r"(\d+\.?\d*)\s*[㎡m²Ⅲ]", bl)
        owner_land_area = area_m.group(1) if area_m else ""
        for o in owners:
            rows.append({
                "raw_parcel": raw_parcel,
                "location": location,
                "owner_name": o["name"],
                "share": o["share"],
                "address": o.get("address", ""),
                "owner_land_area": owner_land_area,
            })
    return rows


def _parse_block_building_deed(block: str) -> List[Dict[str, Any]]:
    """건축물등기 블록에서 건축물소유자, 주소, 지분 추출."""
    rows: List[Dict[str, Any]] = []
    if not block.strip():
        return rows
    for bl in re.split(r"등기사항\s*전부", block):
        if "[건물]" not in bl and "건물" not in bl[:100]:
            continue
        m = re.search(r"\[?\s*건물\s*\]?[\s\S]{0,200}?(\d+)\s*[-－]\s*(\d+)", bl)
        raw_parcel = f"{m.group(1)}-{m.group(2)}" if m else ""
        if not raw_parcel:
            continue
        share_str = "1/1"
        sm = re.search(r"(\d+)\s*/\s*(\d+)", bl)
        if sm:
            share_str = f"{sm.group(1)}/{sm.group(2)}"
        name_m = re.search(r"명\s*의\s*인\s*표시[\s\S]{0,300}?(\S{2,})\s+[\d-]+\*+", bl)
        name = re.sub(r"\s+", "", name_m.group(1).strip()) if name_m else "단독소유"
        rows.append({
            "raw_parcel": raw_parcel,
            "building_owner_name": name,
            "building_share": share_str,
            "building_address": "",
        })
    return rows


# 요약에서 "등기명의인"/"국(소유자)" 칸에 "단독 소유"(최종지분 의미)가 들어있을 때, 그걸 성명으로 쓰지 않기 위한 제외 목록
_SUMMARY_SKIP_OWNER_NAMES = frozenset(
    {"단독소유", "단독", "소유", "확인불가", "최종지분", "등기", "목적", "명의인"}
)


def _is_summary_name_valid(name: str) -> bool:
    """요약에서 추출한 문자열이 실제 소유자 성명인지 여부. '단독 소유'·최종지분 관련은 성명이 아님."""
    if not name or not name.strip():
        return False
    n = re.sub(r"\s+", "", name.strip())
    if n in _SUMMARY_SKIP_OWNER_NAMES:
        return False
    if "단독" in n and "소유" in n:
        return False
    return True


def _extract_owners_from_summary_by_parcel(text: str) -> Dict[str, List[Dict[str, Any]]]:
    """
    2순위 보조: "주요 등기사항 요약" 섹션에서 지번별 소유자·지분·주소 추출.
    본문(등기사항 전부)에서 소유자를 못 찾은 경우에만 merge 단계에서 사용.
    요약 표의 '등기명의인'/'국(소유자)' 칸에 "단독 소유"(최종지분 의미)가 적힌 경우는 성명으로 쓰지 않음.
    """
    out: Dict[str, List[Dict[str, Any]]] = {}
    if "주요" not in text or "등기사항" not in text or "요약" not in text:
        return out
    blocks = re.split(r"주요\s*등기사항\s*요약\s*\(참고용\)", text)
    for block in blocks[1:]:
        m = re.search(r"\[토지\s*\]\s*([^\n\[]+?)\s+(\d+)\s*[-－]\s*(\d+)\s+대\s*([\d.]+)\s*[㎡m²Ⅲ]?", block, re.DOTALL)
        if not m:
            continue
        raw_parcel = f"{m.group(2)}-{m.group(3)}"
        share_m = re.search(r"(\d+)\s*/\s*(\d+)", block)
        share_str = f"{share_m.group(1)}/{share_m.group(2)}" if share_m and share_m.lastindex >= 2 else "1/1"
        owners: List[Dict[str, Any]] = []
        if re.search(r"단독\s*소유", block):
            # 요약에 실명이 있는지만 사용. '등기명의인'/'국(소유자)' 칸에 "단독 소유"(최종지분 의미)가 있으면 제외
            name_m = re.search(r"등기\s*명\s*의\s*인[\s\S]{0,80}?([가-힣]{2,})\s*(?:\(주민\)|\(국\)|등록|\n)", block)
            if name_m and _is_summary_name_valid(name_m.group(1)):
                owners.append({"owner_name": name_m.group(1).strip(), "share": share_str, "address": ""})
            if not owners:
                name_m2 = re.search(r"국\s*\(소유자\)\s*[\s\S]{0,80}?([가-힣]{2,})\s*(?:\n|단독|\d)", block)
                if name_m2 and _is_summary_name_valid(name_m2.group(1)):
                    owners.append({"owner_name": name_m2.group(1).strip(), "share": share_str, "address": ""})
        elif re.search(r"\(주민\)|\(국\)", block):
            name_m = re.search(r"등기\s*명\s*의\s*인[\s\S]{0,200}?(\S{2,})\s*(?:\(주민\)|\(국\))", block)
            if name_m:
                name = re.sub(r"\s+", "", name_m.group(1).strip())
                if _is_summary_name_valid(name):
                    owners.append({"owner_name": name, "share": share_str, "address": ""})
        else:
            name_m = re.search(r"등기\s*명\s*의\s*인[\s\S]{0,200}?(\S{2,})\s*(?:\(주민\)|\(국\))", block)
            if name_m:
                name = re.sub(r"\s+", "", name_m.group(1).strip())
                if _is_summary_name_valid(name):
                    owners.append({"owner_name": name, "share": share_str, "address": ""})
        if owners:
            out[raw_parcel] = owners
    return out


def _merge_four_blocks_to_rows(
    land_reg: List[Dict[str, Any]],
    building_reg: List[Dict[str, Any]],
    land_deed: List[Dict[str, Any]],
    building_deed: List[Dict[str, Any]],
    summary_owners_by_parcel: Optional[Dict[str, List[Dict[str, Any]]]] = None,
) -> List[Dict[str, Any]]:
    """4개 파서 결과를 지번(raw_parcel) 기준으로 merge하여 1개 행(또는 소유자별 행) 구성."""
    by_parcel: Dict[str, Dict[str, Any]] = {}
    for r in land_reg:
        p = r.get("raw_parcel", "")
        if p and p not in by_parcel:
            by_parcel[p] = {"raw_parcel": p, "location": r.get("location", ""), "jimok": r.get("jimok", ""), "land_area_m2": r.get("land_area_m2", ""), "land_owners": [], "building_dong": "", "permit_yn": "", "building_owners": []}
        if p:
            by_parcel[p]["location"] = by_parcel[p].get("location") or r.get("location", "")
            by_parcel[p]["jimok"] = by_parcel[p].get("jimok") or r.get("jimok", "")
            by_parcel[p]["land_area_m2"] = by_parcel[p].get("land_area_m2") or r.get("land_area_m2", "")
    for r in building_reg:
        p = (r.get("raw_parcel") or "").strip()
        if not p:
            continue
        if p not in by_parcel:
            by_parcel[p] = {"raw_parcel": p, "location": "", "jimok": "", "land_area_m2": "", "land_owners": [], "building_dong": r.get("building_dong", ""), "permit_yn": r.get("permit_yn", ""), "building_owners": []}
        if p:
            by_parcel[p]["building_dong"] = by_parcel[p].get("building_dong") or r.get("building_dong", "")
            by_parcel[p]["permit_yn"] = by_parcel[p].get("permit_yn") or r.get("permit_yn", "")
    # 1순위: 등기사항 전부 본문(land_deed). 2순위: 본문에서 단독소유/미추출 시에만 요약(summary) 사용.
    summary = summary_owners_by_parcel or {}
    for r in land_deed:
        p = r.get("raw_parcel", "")
        if p and p not in by_parcel:
            by_parcel[p] = {"raw_parcel": p, "location": r.get("location", ""), "jimok": "", "land_area_m2": "", "land_owners": [], "building_dong": "", "permit_yn": "", "building_owners": []}
        if p:
            by_parcel[p]["location"] = by_parcel[p].get("location") or r.get("location", "")
            owner_name = r.get("owner_name", "")
            share = r.get("share", "1/1")
            address = r.get("address", "")
            # 2순위: 본문에서 못 찾았을 때만 요약으로 보강 (단독소유 또는 공백인 경우)
            # 요약의 '등기명의인' 칸에 "단독 소유"(최종지분 의미)가 있으면 성명으로 쓰지 않음
            if (owner_name == "단독소유" or not owner_name.strip()) and p in summary and summary[p]:
                so = summary[p][0]
                if so.get("owner_name") and _is_summary_name_valid(so["owner_name"]):
                    owner_name = so["owner_name"]
                    share = so.get("share", share)
                    address = so.get("address", address)
            by_parcel[p]["land_owners"].append({
                "owner_name": owner_name,
                "share": share,
                "address": address,
                "owner_land_area": r.get("owner_land_area", ""),
            })
    for r in building_deed:
        p = r.get("raw_parcel", "")
        if p and p not in by_parcel:
            by_parcel[p] = {"raw_parcel": p, "location": "", "jimok": "", "land_area_m2": "", "land_owners": [], "building_dong": "", "permit_yn": "", "building_owners": []}
        if p:
            by_parcel[p]["building_owners"].append({
                "building_owner_name": r.get("building_owner_name", ""),
                "building_share": r.get("building_share", "1/1"),
                "building_address": r.get("building_address", ""),
            })
    # 소유자별 행으로 펼침 (토지 소유자 기준; Step 4에서 건축물만 소유자 행 추가)
    out: List[Dict[str, Any]] = []
    for p, data in by_parcel.items():
        land_owners = data.get("land_owners") or []
        building_owners = data.get("building_owners") or []
        if not land_owners:
            land_owners = [{"owner_name": "단독소유", "share": "1/1", "address": "", "owner_land_area": data.get("land_area_m2", "")}]
        for o in land_owners:
            out.append({
                "raw_parcel": data["raw_parcel"],
                "building": "",
                "unit": "",
                "owner_name": o.get("owner_name", ""),
                "share": o.get("share", "1/1"),
                "dob": "",
                "address": o.get("address", ""),
                "location": data.get("location", ""),
                "exclusive_area_m2": "",
                "land_area_m2": data.get("land_area_m2", ""),
                "land_ratio": "1분의 1",
                "is_shared": "유" if len(land_owners) >= 2 else "무",
                "jimok": data.get("jimok", ""),
                "owner_land_area": o.get("owner_land_area", ""),
                "building_dong": data.get("building_dong", ""),
                "permit_yn": data.get("permit_yn", ""),
                "building_owners": building_owners,
                "land_owners": land_owners,
            })
    return out


def parse_pdf_four_blocks_to_rows(
    pdf_path: str,
    max_size_mb: Optional[float] = None,
    max_pages: Optional[int] = None,
) -> List[Dict[str, Any]]:
    """
    PDF 내 토지대장/건축물대장/토지등기/건축물등기 4종 블록을 구분해 파싱 후 지번 기준 merge.
    기존 parse_land_deed_pdf_to_rows 는 수정하지 않음.
    """
    _check_pdf_limits(pdf_path, max_size_mb=max_size_mb, max_pages=max_pages)
    text = _extract_text_fitz(pdf_path)
    if not text.strip():
        text = _extract_text(pdf_path)
    blocks = _find_blocks_by_keywords(text)
    land_reg = _parse_block_land_register(blocks.get("토지대장", ""))
    building_reg = _parse_block_building_register(blocks.get("건축물대장", ""))
    # 1순위: 등기사항 전부 본문에서 소유자 추출 (land_deed)
    land_deed = _parse_block_land_deed(blocks.get("토지등기", ""))
    building_deed = _parse_block_building_deed(blocks.get("건축물등기", ""))
    # 2순위: 본문에서 못 찾은 경우에만 요약에서 보조 추출
    summary_owners = _extract_owners_from_summary_by_parcel(text)
    merged = _merge_four_blocks_to_rows(
        land_reg, building_reg, land_deed, building_deed,
        summary_owners_by_parcel=summary_owners if summary_owners else None,
    )
    if merged:
        return merged
    # 4블록 파서가 문서 구조를 전혀 인식하지 못한 경우에는 조용히 실패를 숨기지 않고 에러를 발생시킨다.
    raise ValueError(
        "4블록 파서가 문서 구조를 인식하지 못했습니다. "
        "전자출력본/스캔본 여부와 PDF 텍스트를 확인하세요."
    )


def parse_land_deed(
    pdf_path: str,
    max_size_mb: Optional[float] = None,
    max_pages: Optional[int] = None,
) -> List[Dict[str, Any]]:
    """
    재개발용 토지등기 전용 파서.

    추출 필드:
      - owner_name: 소유자 성명
      - owner_reg: 등록번호 (주민/법인)
      - dob: 생년월일 (등록번호 앞 6자리)
      - address: 주소
      - share: 지분 ("N/D" 또는 "1/1")
      - parcel: 지번
      - area: 면적(㎡)
    """
    _check_pdf_limits(pdf_path, max_size_mb=max_size_mb, max_pages=max_pages)
    text = _extract_text_fitz(pdf_path)
    if not text.strip():
        text = _extract_text(pdf_path)

    # -------- 표제부에서 지번 추출 --------
    parcel = ""
    area = ""

    # [토지] ... 57-1 대 23㎡ 형태에서 지번
    m_title = re.search(
        r"\[토지\][^\n]*?(\d+(?:-\d+)?)", text
    )
    if m_title:
        parcel = m_title.group(1)
    # 표제부가 건물 먼저인 PDF: "[토지]" 또는 "토지의 표시" 포함 구간에서 지번 추출
    if not parcel:
        for block in re.split(r"표\s*제\s*부|표제부", text):
            if "[토지]" in block or "토지의 표시" in block or "토지의표시" in block:
                m = re.search(r"(\d+)\s*[-－]\s*(\d+)", block)
                if m:
                    parcel = f"{m.group(1)}-{m.group(2)}"
                    break
    # 표제부 블록 캐시 (지번 보조 추출용)
    title_block = _extract_title_block(text)

    # 토지 표시 블록이 아예 없을 때: 표제부 블록 첫 번째 지번형(숫자-숫자) 사용 (건물전용 등기에서 소재지번 등)
    if not parcel and title_block:
        m = re.search(r"(\d+)\s*[-－]\s*(\d+)", title_block)
        if m:
            parcel = f"{m.group(1)}-{m.group(2)}"

    # -------- 집합건물(대지권) 토지등기: 면적·지분을 대지권 구간에서 추출 --------
    is_condo_land = "대지권" in text or "대지권비율" in text
    # 집합건물 여부만 판별 (면적 계산은 통합 명부에서 사용하지 않음)

    # 집합건물(대지권) 토지등기인 경우: 토지등기에서는 소유자를 잡지 않고 건물등기 쪽에서만 처리
    if is_condo_land:
        return []

    # -------- 1순위: 본문 갑구 권리자 및 기타사항에서 소유자/주소/지분 --------
    owners: List[Dict[str, Any]] = []

    lines = text.split("\n")
    n = len(lines)
    share_re = re.compile(r"(\d+\.?\d*)\s*분의\s*(\d+\.?\d*)")

    for i, line in enumerate(lines):
        # 소유자/공유자 줄: 이름 + 등록번호
        m_owner = re.search(r"(소유자|공유자)\s+(\S+)\s+([\d\-]+)", line)
        if not m_owner:
            continue
        # 말소된 소유자(갑구 상단에 "말소"/"抹消" 표시) 제외
        upper_start = max(0, i - 3)
        upper_chunk = "\n".join(lines[upper_start : i + 1])
        if re.search(r"(말소|抹消)", upper_chunk):
            continue
        name = m_owner.group(2).strip()
        # 성명에 지분이 잡히는 것 방지: 1/1, 전원지분전부, "지분" 포함 등 건너뜀
        if not name or re.match(r"^\d+\s*/\s*\d+$", name) or name in ("전원지분전부", "지분", "전부") or "지분" in name:
            continue
        owner_reg = m_owner.group(3).strip()

        # 소유자 줄 이후 최대 5줄 안에서 주소 후보 검색
        address = ""
        addr_line_idx = -1
        for j in range(i + 1, min(i + 6, n)):
            cand = lines[j].strip()
            # 1) 글자 수 10자 이상
            if len(cand) < 10:
                continue
            # 2) 숫자로만 이루어진 줄 아님
            if re.match(r"^[\d\-\s]+$", cand):
                continue
            # 3) 시/도 행정구역 키워드 포함
            if not re.search(r"(서울|경기|인천|부산|대구|광주|대전|울산|세종|강원|충북|충남|전북|전남|경북|경남|제주)", cand):
                continue
            address = cand
            addr_line_idx = j
            break

        # 주소 첫 줄이 정해졌다면, 바로 다음 줄을 조건에 따라 이어 붙임
        if addr_line_idx != -1 and addr_line_idx + 1 < n:
            cand2 = lines[addr_line_idx + 1].strip()
            if cand2:
                # 시/도 키워드가 없어야 함
                if not re.search(r"(서울|경기|인천|부산|대구|광주|대전|울산|세종|강원|충북|충남|전북|전남|경북|경남|제주)", cand2):
                    # 숫자로만 이루어진 줄이 아니어야 함
                    if not re.match(r"^[\d\-\s]+$", cand2):
                        # 글자 수 10자 미만이거나 동/호수 패턴 포함
                        if len(cand2) < 10 or re.search(r"(\d+호|\d+동)", cand2):
                            address = f"{address} {cand2}"

        # 지분: 소유자 줄을 중심으로 위/아래 몇 줄 안에서 "지분 N분의M" 또는 "N분의M" 패턴 검색
        share = "1/1"
        share_m = None
        start_j = max(0, i - 5)
        end_j = min(i + 6, n)
        for j in range(start_j, end_j):
            share_m = share_re.search(lines[j])
            if share_m:
                break
        if share_m:
            den = float(share_m.group(1))
            num = float(share_m.group(2))
            if den != 0:
                # "N분의M" → "M/N" 형식
                share = f"{num}/{den}"

        # 생년월일: 등록번호 앞 6자리
        dob = ""
        dob_m = re.search(r"(\d{6})-", owner_reg)
        if dob_m:
            dob = dob_m.group(1)

        owners.append(
            {
                "owner_name": name,
                "owner_reg": owner_reg,
                "dob": dob,
                "address": address,
                "share": share,
                "parcel": parcel,
                "area": "",
            }
        )

    # -------- 공유 등기: "공유자(" 줄 + 다음 줄 "지분 N분의 M" + 그다음 줄 "이름 등록번호" --------
    if not owners:
        i = 0
        while i < n - 2:
            line0 = lines[i].strip()
            line1 = (lines[i + 1] if i + 1 < n else "").strip()
            line2 = (lines[i + 2] if i + 2 < n else "").strip()
            # 예: "공유자(" 또는 "공유자" / "소유자"로 시작하는 줄 + 다음 줄에 "지분 N분의M"
            if (line0.startswith("공유자") or line0.startswith("소유자")) and share_re.search(line1):
                m2 = re.search(r"^(.+?)\s+([\d\-]{6,})", line2)
                if m2:
                    name = m2.group(1).strip()
                    owner_reg = m2.group(2).strip()
                    if name and "지분" not in name and name not in ("전원지분전부", "전부"):
                        share = "1/1"
                        sm = share_re.search(line1)
                        if sm:
                            den = float(sm.group(1))
                            num = float(sm.group(2))
                            if den != 0:
                                # "N분의M" → "M/N"
                                share = f"{num}/{den}"
                        address = ""
                        for j in range(i + 3, min(i + 8, n)):
                            cand = lines[j].strip()
                            if len(cand) >= 10 and re.search(r"(서울|경기|인천|부산|대구|광주|대전|울산|세종|강원|충북|충남|전북|전남|경북|경남|제주)", cand):
                                address = cand
                                break
                        dob = ""
                        dm = re.search(r"(\d{6})-", owner_reg)
                        if dm:
                            dob = dm.group(1)
                        owners.append({
                            "owner_name": name,
                            "owner_reg": owner_reg,
                            "dob": dob,
                            "address": address,
                            "share": share,
                            "parcel": parcel,
                            "area": "",
                        })
                    i += 3
                    continue
            i += 1
        if owners:
            return owners

    # -------- 2순위: 본문에서 소유자를 못 찾았을 때만 요약표에서 보강 --------
    if not owners:
        summary_rows = _parse_owners_from_summary(text)
        for r in summary_rows:
            sum_name = (r.get("name") or "").strip()
            if not sum_name or "지분" in sum_name or sum_name in ("전원지분전부", "전부"):
                continue
            owners.append(
                {
                    "owner_name": sum_name,
                    "owner_reg": "",
                    "dob": r.get("dob", ""),
                    "address": r.get("address", ""),
                    "share": r.get("share", "1/1"),
                    "parcel": parcel,
                    "area": "",
                }
            )

    return owners


def parse_building_deed(
    pdf_path: str,
    max_size_mb: Optional[float] = None,
    max_pages: Optional[int] = None,
) -> List[Dict[str, Any]]:
    """
    재개발용 건축물등기 전용 파서.

    추출 필드:
      - owner_name: 소유자 성명
      - dob: 생년월일
      - address: 주소
      - share: 지분
      - building_dong: 동수
      - permit_yn: 허가유무
      - unit: 호수(예: "제10층 제1001호")
      - parcel: 대지권 필지 목록 (예: ["304", "304-1"])
      - area: 소유면적(㎡) — 대지권 토지면적 합산 × (분자/분모)
    """
    _check_pdf_limits(pdf_path, max_size_mb=max_size_mb, max_pages=max_pages)
    text = _extract_text_fitz(pdf_path)
    if not text.strip():
        text = _extract_text(pdf_path)

    lines = text.split("\n")
    n = len(lines)

    # 동수/허가유무 (표제부·건축물대장 스타일과 유사 패턴)
    building_dong = ""
    permit_yn = ""

    for line in lines:
        if not building_dong:
            m_dong = re.search(r"제\s*(\d+)\s*동", line)
            if m_dong:
                building_dong = f"{m_dong.group(1)}동"
        if not permit_yn:
            if re.search(r"무\s*허\s*가", line):
                permit_yn = "무"
            elif re.search(r"허\s*가|준\s*공", line):
                permit_yn = "유"

    # 호수(unit): "[집합건물] ... 제XX동 제YY층 제ZZZZ호" 패턴에서 호수만 추출 (예: "1001호")
    unit = ""
    # 1) 제XX동 제YY층 제ZZZZ호 전체에서 마지막 "제ZZZZ호"만
    m_unit = re.search(r"제\s*\d+\s*동\s+제\s*\d+\s*층\s+제\s*(\d+)\s*호", text)
    if m_unit:
        unit = f"{m_unit.group(1)}호"

    # 건물등기 지번: 표제부의 "소재지번" 구간에서 "동명 + 본번-부번" 패턴 추출
    parcel_from_building = ""
    m_loc = re.search(r"소재지번[\s\S]{0,80}?(\d+)\s*[-－]\s*(\d+)", text)
    if m_loc:
        parcel_from_building = f"{m_loc.group(1)}-{m_loc.group(2)}"

    # 대지권의 목적인 토지 구간에서 필지 목록 추출 (면적은 통합 명부에서 사용하지 않음)
    parcel_list: List[str] = []
    m_section = re.search(r"대지권의\s*목적[^\n]*토지[\s\S]*?(?=대지권의\s*표시|대지권비율|【|$)", text)
    if m_section:
        section = m_section.group(0)
        # 지번: 3자리 숫자 또는 "3자리-부번" 패턴 모두 수집
        raw_parcels = re.findall(r"(\d{3}(?:\s*[-－]\s*\d+)?)", section)
        seen = set()
        for p in raw_parcels:
            norm = re.sub(r"\s*", "", p).replace("－", "-")
            if not norm:
                continue
            if norm not in seen:
                seen.add(norm)
                parcel_list.append(norm)
        # 면적(㎡)은 계산하지 않음

    # 대지권비율: "N분의 M" → 지분 문자열만 사용 ("M/N")
    complex_share = ""
    m_ratio = re.search(r"(\d+\.?\d*)\s*분의\s*(\d+\.?\d*)", text)
    if m_ratio:
        try:
            denom = float(m_ratio.group(1))
            numer = float(m_ratio.group(2))
            if denom:
                complex_share = f"{numer}/{denom}"
        except ValueError:
            complex_share = ""

    owners: List[Dict[str, Any]] = []
    share_re = re.compile(r"(\d+)\s*분의\s*(\d+)")

    # 1순위: 건물 등기 갑구 본문에서 소유자/주소/지분
    for i, line in enumerate(lines):
        m_owner = re.search(r"(소유자|공유자)\s+(\S+)\s+([\d\-]+)", line)
        if not m_owner:
            continue
        # 말소된 소유자(갑구 상단에 "말소"/"抹消" 표시) 제외
        upper_start = max(0, i - 3)
        upper_chunk = "\n".join(lines[upper_start : i + 1])
        if re.search(r"(말소|抹消)", upper_chunk):
            continue
        name = m_owner.group(2).strip()
        # 성명에 지분이 잡히는 것 방지
        if not name or re.match(r"^\d+\s*/\s*\d+$", name) or name in ("전원지분전부", "지분", "전부") or "지분" in name:
            continue
        regno = m_owner.group(3).strip()

        # 소유자 줄 이후 최대 5줄 안에서 주소 후보 검색
        address = ""
        addr_line_idx = -1
        for j in range(i + 1, min(i + 6, n)):
            cand = lines[j].strip()
            # 1) 글자 수 10자 이상
            if len(cand) < 10:
                continue
            # 2) 숫자로만 이루어진 줄 아님
            if re.match(r"^[\d\-\s]+$", cand):
                continue
            # 3) 시/도 행정구역 키워드 포함
            if not re.search(r"(서울|경기|인천|부산|대구|광주|대전|울산|세종|강원|충북|충남|전북|전남|경북|경남|제주)", cand):
                continue
            address = cand
            addr_line_idx = j
            break

        # 주소 첫 줄이 정해졌다면, 바로 다음 줄을 조건에 따라 이어 붙임
        if addr_line_idx != -1 and addr_line_idx + 1 < n:
            cand2 = lines[addr_line_idx + 1].strip()
            if cand2:
                # 시/도 키워드가 없어야 함
                if not re.search(r"(서울|경기|인천|부산|대구|광주|대전|울산|세종|강원|충북|충남|전북|전남|경북|경남|제주)", cand2):
                    # 숫자로만 이루어진 줄이 아니어야 함
                    if not re.match(r"^[\d\-\s]+$", cand2):
                        # 글자 수 10자 미만이거나 동/호수 패턴 포함
                        if len(cand2) < 10 or re.search(r"(\d+호|\d+동)", cand2):
                            address = f"{address} {cand2}"

        # 지분: 소유자 줄 포함 아래 6줄 안에서 "N분의 M" 패턴
        share = "1/1"
        share_m = None
        for j in range(i, min(i + 6, n)):
            share_m = share_re.search(lines[j])
            if share_m:
                break
        if share_m:
            den = float(share_m.group(1))
            num = float(share_m.group(2))
            if den != 0:
                share = f"{num}/{den}"
        # 집합건물 대지권: 대지권비율에서 찾은 지분이 있으면 우선 사용
        if complex_share:
            share = complex_share

        dob = ""
        dob_m = re.search(r"(\d{6})-", regno)
        if dob_m:
            dob = dob_m.group(1)

        owners.append(
            {
                "owner_name": name,
                "dob": dob,
                "address": address,
                "share": share,
                "building_dong": building_dong,
                "permit_yn": permit_yn,
                "unit": unit,
                "parcel": parcel_from_building or parcel_list,
                "area": "",
            }
        )

    # 2순위: 본문에서 소유자를 못 찾았을 때만 요약표에서 보강
    if not owners:
        summary_rows = _parse_owners_from_summary(text)
        for r in summary_rows:
            owners.append(
                {
                    "owner_name": r.get("name", ""),
                    "dob": r.get("dob", ""),
                    "address": r.get("address", ""),
                    "share": r.get("share", "1/1"),
                    "building_dong": building_dong,
                    "permit_yn": permit_yn,
                    "unit": unit,
                    "parcel": parcel_from_building or parcel_list,
                    "area": "",
                }
            )

    return owners
