# -*- coding: utf-8 -*-
"""
집합건물 등기부등본 PDF → 표준 입력 행(InputRow 형식) 파싱.

- 동·호: 헤더 "[집합건물] ... 제301동 제1층 제102호" 에서 추출
- 소유자·지분: "주요 등기사항 요약" 표 또는 갑구에서 추출
- 지분 "2분의 1" → "1/2" 로 정규화
"""
import os
import re
from typing import List, Tuple, Optional, Dict, Any

try:
    from pypdf import PdfReader
except ImportError:
    PdfReader = None  # type: ignore


class DeedPdfLimitError(ValueError):
    """PDF 한도 초과 시 사용 (파일 크기·쪽 수 등)."""
    pass


def _check_pdf_limits(
    pdf_path: str,
    max_size_mb: Optional[float] = None,
    max_pages: Optional[int] = None,
) -> None:
    """
    대용량 PDF 방지: 파일 크기·쪽 수 한도 초과 시 DeedPdfLimitError 발생.
    max_size_mb, max_pages 중 None이면 해당 검사 생략.
    """
    if max_size_mb is not None and max_size_mb > 0:
        try:
            size_bytes = os.path.getsize(pdf_path)
            size_mb = size_bytes / (1024 * 1024)
            if size_mb > max_size_mb:
                raise DeedPdfLimitError(
                    f"PDF 파일 용량 한도 초과: {size_mb:.1f}MB > {max_size_mb}MB. "
                    "파일을 나누거나 config/rules.yaml 의 limits.pdf_max_size_mb 를 조정하세요."
                )
        except OSError as e:
            raise DeedPdfLimitError(f"PDF 파일 크기 확인 실패: {e}") from e

    if max_pages is not None and max_pages > 0 and PdfReader is not None:
        try:
            reader = PdfReader(pdf_path)
            n = len(reader.pages)
            if n > max_pages:
                raise DeedPdfLimitError(
                    f"PDF 쪽 수 한도 초과: {n}쪽 > {max_pages}쪽. "
                    "파일을 나누거나 config/rules.yaml 의 limits.pdf_max_pages 를 조정하세요."
                )
        except DeedPdfLimitError:
            raise
        except Exception as e:
            raise DeedPdfLimitError(f"PDF 쪽 수 확인 실패: {e}") from e


def _extract_text(pdf_path: str) -> str:
    if PdfReader is None:
        raise ImportError("PDF 파싱을 위해 터미널에서 설치해 주세요: pip install pypdf")
    reader = PdfReader(pdf_path)
    parts = []
    for page in reader.pages:
        t = page.extract_text()
        if t:
            parts.append(t)
    return "\n".join(parts)


def _extract_text_fitz(pdf_path: str) -> str:
    """PyMuPDF(fitz)로 추출 — 한글 인코딩이 나은 경우가 많음."""
    try:
        import fitz
        doc = fitz.open(pdf_path)
        parts = [doc[i].get_text() for i in range(len(doc))]
        doc.close()
        return "\n".join(parts)
    except Exception:
        return ""


def _parse_building_unit(text: str) -> Tuple[Optional[str], Optional[str]]:
    """헤더에서 제301동, 제102호 추출. (building, unit) 또는 (None, None)."""
    # [집합건물] ... 반포미도아파트 제301동 제1층 제102호
    m = re.search(r"제\s*(\d+)\s*동\s*제\s*\d+\s*층\s*제\s*(\d+)\s*호", text)
    if m:
        return f"{m.group(1)}동", f"{m.group(2)}호"
    # 변형: 제301동 제102호 (층 없을 수 있음)
    m = re.search(r"제\s*(\d+)\s*동.*?제\s*(\d+)\s*호", text)
    if m:
        return f"{m.group(1)}동", f"{m.group(2)}호"
    return None, None


def _parse_parcel_extra(text: str) -> dict:
    """
    표제부·대지권에서 권리내역용 부가 정보 추출.
    반환: location, exclusive_area_m2, land_area_m2, land_ratio, (is_shared는 소유자 수로 나중에 설정)
    """
    out = {
        "location": "",
        "exclusive_area_m2": "",
        "land_area_m2": "",
        "land_ratio": "",
    }
    # 소재지: [집합건물] 다음 한 줄
    m = re.search(r"\[집합건물\]\s*(.+?)(?:\n|$)", text)
    if m:
        out["location"] = m.group(1).strip()

    # 전유부분 건물 내역: "전유부분의 건물의 표시" 다음 블록에서 "제1층 제102호" ... "84.96㎡"
    idx_sec = text.find("전유부분")
    if idx_sec >= 0:
        block = text[idx_sec : idx_sec + 800]
        m = re.search(r"제\s*\d+\s*층\s*제\s*\d+\s*호[\s\S]*?(\d+\.?\d*)\s*㎡", block)
        if m:
            out["exclusive_area_m2"] = m.group(1)

    # 대지권의 목적인 토지: "대 75777㎡"
    m = re.search(r"대\s*(\d+\.?\d*)\s*㎡", text)
    if m:
        out["land_area_m2"] = m.group(1)

    # 대지권비율: "소유권대지권 75777분의 58.6"
    m = re.search(r"소유권대지권\s*(\d+)\s*분의\s*(\d+\.?\d*)", text)
    if m:
        out["land_ratio"] = f"{m.group(1)}분의 {m.group(2)}"

    return out


def _normalize_share(share_text: str) -> Optional[str]:
    """'2분의 1' → '1/2', '3분의 2' → '2/3'."""
    m = re.search(r"(\d+)\s*분의\s*(\d+)", share_text)
    if m:
        num, den = int(m.group(2)), int(m.group(1))
        if den != 0:
            return f"{num}/{den}"
    if "전부" in share_text or share_text.strip() == "1":
        return "1/1"
    return None


def _parse_owners_from_summary(text: str) -> List[dict]:
    """
    '주요 등기사항 요약' 섹션의 소유지분현황 표에서
    (이름, 지분, 생년월일, 주소) 정보를 추출한다.

    한 줄 예:
      윤상호 (공유자) 660625-******* 2분의 1 서울 양천구 ... 2
    """
    rows: List[dict] = []
    # "1. 소유지분현황" 이후 블록에서 (공유자) 또는 (주민) + N분의 M 패턴이 있는 줄만 처리
    share_re = re.compile(r"(\d+)\s*분의\s*(\d+)")
    name_re = re.compile(r"^\s*(.+?)\s+\((?:공유자|주민)\)", re.MULTILINE)

    lines = text.split("\n")
    in_section = False
    for line in lines:
        if "소유지분현황" in line or ("등기명의인" in line and "최종지분" in line):
            in_section = True
            continue
        if in_section and ("소유지분을 제외" in line or "기록사항 없음" in line):
            break
        if not in_section:
            continue

        share_m = share_re.search(line)
        if not share_m:
            continue
        den, num = int(share_m.group(1)), int(share_m.group(2))
        if den == 0:
            continue
        share_str = f"{num}/{den}"

        # 같은 줄에서 이름: "(공유자)" 또는 "(주민)" 앞까지
        name_m = re.search(r"^\s*(.+?)\s+\((?:공유자|주민)\)", line)
        if not name_m:
            continue
        name = name_m.group(1).strip()
        if not name or len(name) < 2:
            continue

        # 주민등록번호 앞 6자리(생년월일): "660625-*******"
        dob = ""
        reg_m = re.search(r"(\d{6})-[\d*]+", line)
        if reg_m:
            dob = reg_m.group(1)

        # 주소: "N분의 M" 다음부터 마지막 순위번호 직전까지
        addr = ""
        addr_start = share_m.end()
        tail = line[addr_start:].strip()
        # 끝의 순위번호(숫자 한 덩어리)를 떼어낸다.
        addr = re.sub(r"\s+\d+\s*$", "", tail).strip()

        rows.append(
            {
                "name": name,
                "share": share_str,
                "dob": dob,
                "address": addr,
            }
        )
    return rows


def parse_deed_pdf_to_rows(
    pdf_path: str,
    max_size_mb: Optional[float] = None,
    max_pages: Optional[int] = None,
) -> List[dict]:
    """
    집합건물 등기부등본 PDF 한 건을 파싱하여 표준 입력 행 리스트 반환.

    max_size_mb, max_pages 가 주어지면 해당 한도 초과 시 DeedPdfLimitError.

    반환 각 항목: {
        "raw_parcel": "301동 102호",
        "building": "301동",
        "unit": "102호",
        "owner_name": "윤상호",
        "share": "1/2"
    }
    """
    _check_pdf_limits(pdf_path, max_size_mb=max_size_mb, max_pages=max_pages)
    text = _extract_text(pdf_path)
    building, unit = _parse_building_unit(text)
    if not building or not unit:
        return []

    raw_parcel = f"{building} {unit}"
    extra = _parse_parcel_extra(text)
    owners = _parse_owners_from_summary(text)
    if not owners:
        # 요약 표가 없으면 갑구에서 시도 (간단 패턴: "공유자" + "지분 N분의 M" 같은 줄)
        for line in text.split("\n"):
            if "공유자" not in line and "지분" not in line:
                continue
            share_m = re.search(r"지분\s*(\d+)\s*분의\s*(\d+)", line)
            if share_m:
                den, num = int(share_m.group(1)), int(share_m.group(2))
                if den != 0:
                    share_str = f"{num}/{den}"
                    name_m = re.search(r"^\s*(\d+)\s+소유권.*?(\S+)\s+[\d-]+\*+", line) or re.search(
                        r"(\S{2,})\s+[\d-]+\*+.*?지분", line
                    )
                    if name_m:
                        name = (name_m.group(2) if name_m.lastindex >= 2 else name_m.group(1)).strip()
                        if name and name not in ("소유권이전", "매매"):
                            owners.append(
                                {
                                    "name": name,
                                    "share": share_str,
                                    "dob": "",
                                    "address": "",
                                }
                            )

    is_shared = len(owners) >= 2
    return [
        {
            "raw_parcel": raw_parcel,
            "building": building,
            "unit": unit,
            "owner_name": o["name"],
            "share": o["share"],
            "dob": o.get("dob", ""),
            "address": o.get("address", ""),
            "location": extra.get("location", ""),
            "exclusive_area_m2": extra.get("exclusive_area_m2", ""),
            "land_area_m2": extra.get("land_area_m2", ""),
            "land_ratio": extra.get("land_ratio", ""),
            "is_shared": "유" if is_shared else "무",
        }
        for o in owners
    ]


# 토지대장 표제부 지목 추출용 패턴 (대, 전, 답, 임야 등)
_JIMOK_PATTERN = re.compile(
    r"지\s*목\s*[\s\S]{0,150}?(대|전|답|임야|잡|과수원|목장용지|공장용지|학교용지|주차장|제방|하천|구거|유지|양어장|수도용지|공원|묘지|잡종지)\s*(?:\n|지\s*번|면\s*적|공시|$)",
    re.IGNORECASE,
)


def _extract_jimok_from_block(block: str) -> str:
    """토지대장 표제부 블록에서 지목(대, 전, 답, 임야 등) 추출."""
    m = _JIMOK_PATTERN.search(block)
    return m.group(1).strip() if m else ""


# -----------------------
# 토지 등기부등본 / 토지 등기사항증명서 (재개발 토지/단독)
# 원칙: 데이터는 등기부등본 표제부·갑구에서 추출. 요약은 참고용이므로 표제부·갑구 파싱을 우선하고,
#       실패 시에만 주요 등기사항 요약에서 fallback.
# -----------------------
# def _parse_land_deed_from_title_gapgu(text: str) -> List[dict]:
#     """
#     등기부등본 표제부·갑구(등기사항전부) 블록에서 지번·소재·면적·소유자·지분 추출.
#     한 PDF 내 여러 필지가 있으면 "등기사항전부" 등으로 블록이 나뉘어 있음.
#     """
#     rows: List[dict] = []
#     # 블록 구분: "등기사항전부" 나올 때마다 잘라서 각 블록이 한 건의 표제부·갑구
#     blocks = re.split(r"등기사항\s*전부", text)
#     for block in blocks:
#         if "[토지]" not in block:
#             continue
#         # 표제부: [토지] 소재 지번
#         m = re.search(r"\[토지\s*\]\s*([^\n\[]+?)\s+(\d+)\s*[-－]\s*(\d+)", block, re.DOTALL)
#         if not m:
#             continue
#         location = re.sub(r"\s+", " ", m.group(1).strip())
#         raw_parcel = f"{m.group(2)}-{m.group(3)}"
#         # 면적: 표제부의 "대 23" 또는 "284 ㎡" — 갑구 본문의 "대 35n1" 등 분할 설명 제외
#         land_area_m2 = ""
#         m_area = re.search(r"대\s*(\d+\.?\d*)\s*[㎡m²Ⅲ]?\s*(?:\n|$)", block)
#         if m_area:
#             land_area_m2 = m_area.group(1)
#         if not land_area_m2:
#             m_area2 = re.search(r"대\s*(\d+)\s*(?:mZ|㎡|m²)", block)
#             if m_area2:
#                 land_area_m2 = m_area2.group(1)
#         if not land_area_m2:
#             m_area3 = re.search(r"(\d+\.?\d*)\s*[㎡m²Ⅲ]", block)
#             if m_area3:
#                 land_area_m2 = m_area3.group(1)
#         # 표제부 지목 (대, 전, 답, 임야 등)
#         jimok = _extract_jimok_from_block(block)
#         # 갑구: 지분 — "단독 소유" 뒤 또는 "최종지분" 근처 1/1, N/M 우선
#         share_str = "1/1"
#         if re.search(r"단독\s*소유", block) or "단독 소유" in block:
#             share_str = "1/1"
#         else:
#             share_m = re.search(r"최종\s*지\s*분[\s\S]{0,80}?(\d+)\s*/\s*(\d+)", block)
#             if share_m:
#                 num, den = int(share_m.group(1)), int(share_m.group(2))
#                 if den:
#                     share_str = f"{num}/{den}"
#             else:
#                 share_m2 = re.search(r"(\d+)\s*/\s*(\d+)\s*$", block, re.MULTILINE)
#                 if share_m2:
#                     num, den = int(share_m2.group(1)), int(share_m2.group(2))
#                     if den:
#                         share_str = f"{num}/{den}"
#         owners: List[dict] = []
#         if re.search(r"단독\s*소유", block) or "단독 소유" in block:
#             owners.append({"name": "단독소유", "share": share_str, "dob": "", "address": ""})
#         else:
#             # 갑구에서 명의인 이름 시도 (패턴은 관청 형식에 따라 조정 필요)
#             name_m = re.search(r"명\s*의\s*인\s*표시[\s\S]{0,300}?(\S{2,})\s+[\d-]+\*+", block)
#             if name_m:
#                 name = re.sub(r"\s+", "", name_m.group(1).strip())
#                 if name and name not in ("소유권이전", "매매", "증여", "확인불가"):
#                     owners.append({"name": name, "share": share_str, "dob": "", "address": ""})
#             if not owners:
#                 owners.append({"name": "단독소유", "share": share_str, "dob": "", "address": ""})
#         land_ratio = "1분의 1"
#         is_shared = "유" if len(owners) >= 2 else "무"
#         for o in owners:
#             rows.append({
#                 "raw_parcel": raw_parcel,
#                 "building": "",
#                 "unit": "",
#                 "owner_name": o["name"],
#                 "share": o["share"],
#                 "dob": o.get("dob", ""),
#                 "address": o.get("address", ""),
#                 "location": location,
#                 "exclusive_area_m2": "",
#                 "land_area_m2": land_area_m2,
#                 "land_ratio": land_ratio,
#                 "is_shared": is_shared,
#                 "jimok": jimok,
#             })
#     return rows
# 
# 
# def _parse_land_certificate_blocks(text: str) -> List[dict]:
#     """
#     토지 등기사항증명서 형식: "주요 등기사항 요약" 내 "[토지] ... 대 N㎡" 블록별로
#     소재·지번·면적·소유자·지분 추출. (한 PDF에 여러 필지가 있는 경우)
#     """
#     rows: List[dict] = []
#     # 블록 구분: "주요 등기사항 요약" 다음부터 다음 "주요 등기사항 요약" 또는 "[토지]" 직전까지
#     blocks = re.split(r"주요\s*등기사항\s*요약\s*\(참고용\)", text)
#     for block in blocks[1:]:  # 첫 조각은 헤더
#         # [토지] 서울특별시 성북구 종암동 57-1 대 23㎡  (공백·전각·Ⅲ=㎡)
#         m = re.search(r"\[토지\s*\]\s*([^\n\[]+?)\s+(\d+)\s*[-－]\s*(\d+)\s+대\s*([\d.]+)\s*[㎡m²Ⅲ]?", block, re.DOTALL)
#         if not m:
#             continue
#         location = re.sub(r"\s+", " ", m.group(1).strip())
#         raw_parcel = f"{m.group(2)}-{m.group(3)}"
#         land_area_m2 = m.group(4)
#         jimok = _extract_jimok_from_block(block)
# 
#         # 소유지분: "단독 소유" + "1/1" 또는 "(주민)" 등 + "1/2" 형태
#         owners: List[dict] = []
#         # 1) N/M 형태 지분 라인 찾기
#         share_m = re.search(r"(\d+)\s*/\s*(\d+)", block)
#         if share_m:
#             num, den = int(share_m.group(1)), int(share_m.group(2))
#             if den:
#                 share_str = f"{num}/{den}"
#                 # 같은 블록에서 "단독 소유" 또는 이름 찾기
#                 if re.search(r"단독\s*소유", block) or "단독 소유" in block:
#                     owners.append({"name": "단독소유", "share": share_str, "dob": "", "address": ""})
#                 else:
#                     # (주민) 앞 이름 또는 국(소유자) 다음 이름
#                     name_m = re.search(r"등기\s*명\s*의\s*인[\s\S]{0,200}?(\S{2,})\s*(?:\(주민\)|\(국\))", block)
#                     if name_m:
#                         name = re.sub(r"\s+", "", name_m.group(1).strip())
#                         if name and name not in ("단독소유", "확인불가"):
#                             owners.append({"name": name, "share": share_str, "dob": "", "address": ""})
#                     if not owners:
#                         owners.append({"name": "단독소유", "share": share_str, "dob": "", "address": ""})
# 
#         if not owners:
#             owners.append({"name": "단독소유", "share": "1/1", "dob": "", "address": ""})
# 
#         land_ratio = "1분의 1"
#         is_shared = "유" if len(owners) >= 2 else "무"
#         for o in owners:
#             rows.append({
#                 "raw_parcel": raw_parcel,
#                 "building": "",
#                 "unit": "",
#                 "owner_name": o["name"],
#                 "share": o["share"],
#                 "dob": o.get("dob", ""),
#                 "address": o.get("address", ""),
#                 "location": location,
#                 "exclusive_area_m2": "",
#                 "land_area_m2": land_area_m2,
#                 "land_ratio": land_ratio,
#                 "is_shared": is_shared,
#                 "jimok": jimok,
#             })
#     return rows
# 
# 
# def parse_land_deed_pdf_to_rows(
#     pdf_path: str,
#     max_size_mb: Optional[float] = None,
#     max_pages: Optional[int] = None,
# ) -> List[dict]:
#     """
#     토지 등기부등본 또는 토지 등기사항증명서 PDF를 파싱하여 표준 입력 행 리스트 반환.
#     원칙: 등기부등본 표제부·갑구에서 추출. 표제부·갑구 파싱을 우선하고,
#           실패 시에만 참고용 '주요 등기사항 요약'에서 fallback.
#     """
#     _check_pdf_limits(pdf_path, max_size_mb=max_size_mb, max_pages=max_pages)
#     text = _extract_text_fitz(pdf_path)
#     if not text.strip():
#         text = _extract_text(pdf_path)
# 
#     # 1) 표제부·갑구(등기사항전부) 우선: 법적 근거가 되는 본문에서 추출
#     if "등기사항" in text and "전부" in text and "[토지]" in text:
#         title_gapgu_rows = _parse_land_deed_from_title_gapgu(text)
#         if title_gapgu_rows:
#             return title_gapgu_rows
# 
#     # 2) Fallback: 주요 등기사항 요약(참고용)에서 추출 — 한 PDF에 여러 필지인 경우
#     if "주요 등기사항 요약" in text and "[토지]" in text:
#         cert_rows = _parse_land_certificate_blocks(text)
#         if cert_rows:
#             return cert_rows
# 
#     # 단일 필지 형식
#     location = ""
#     m_loc = re.search(r"소\s*재\s*[:\s]*([^\n]+?)(?:\n|지\s*번|$)", text)
#     if m_loc:
#         location = re.sub(r"\s+", " ", m_loc.group(1)).strip()
#     if not location:
#         m_loc2 = re.search(r"\[토지\s*\]\s*([^\d]+?)\s*\d+\s*[-－]\s*\d+", text)
#         if m_loc2:
#             location = re.sub(r"\s+", " ", m_loc2.group(1).strip())
#     if not location:
#         m_loc3 = re.search(r"표\s*제\s*부\s*[\s\S]{0,200}?소\s*재\s*[:\s]*([^\n]+)", text)
#         if m_loc3:
#             location = re.sub(r"\s+", " ", m_loc3.group(1)).strip()
# 
#     raw_parcel = ""
#     m_ji = re.search(r"지\s*번\s*[:\s]*([^\n]+?)(?:\n|면\s*적|$)", text)
#     if m_ji:
#         raw_parcel = re.sub(r"\s+", " ", m_ji.group(1)).strip().replace(" ", "")
#     if not raw_parcel:
#         m_ji2 = re.search(r"\[토지\s*\]\s*.+?\s+(\d+)\s*[-－]\s*(\d+)\s+대", text)
#         if m_ji2:
#             raw_parcel = f"{m_ji2.group(1)}-{m_ji2.group(2)}"
#     if not raw_parcel:
#         m_ji3 = re.search(r"(\d+)\s*[-－]\s*(\d+)", text)
#         if m_ji3:
#             raw_parcel = f"{m_ji3.group(1)}-{m_ji3.group(2)}"
# 
#     land_area_m2 = ""
#     m_area = re.search(r"대\s*([\d.]+)\s*[㎡m²Ⅲ]*", text)
#     if m_area:
#         land_area_m2 = m_area.group(1)
#     if not land_area_m2:
#         m_area2 = re.search(r"면\s*적\s*[:\s]*(\d+\.?\d*)\s*[㎡m²]?", text)
#         if m_area2:
#             land_area_m2 = m_area2.group(1)
#     if not land_area_m2:
#         m_area3 = re.search(r"(\d+\.?\d*)\s*[㎡m²]", text)
#         if m_area3:
#             land_area_m2 = m_area3.group(1)
# 
#     jimok = _extract_jimok_from_block(text)
# 
#     owners = _parse_owners_from_summary(text)
#     if not owners:
#         for line in text.split("\n"):
#             if "소유권" not in line and "지분" not in line:
#                 continue
#             share_m = re.search(r"지분\s*(\d+)\s*분의\s*(\d+)", line)
#             if not share_m:
#                 if "전부" in line or "1/1" in line:
#                     share_str = "1/1"
#                 else:
#                     continue
#             else:
#                 den, num = int(share_m.group(1)), int(share_m.group(2))
#                 if den == 0:
#                     continue
#                 share_str = f"{num}/{den}"
#             name_m = re.search(r"(\S{2,})\s+[\d-]+\*+", line) or re.search(r"소유권\s*[^\s]*\s*(\S{2,})\s+", line)
#             if name_m:
#                 name = name_m.group(1).strip()
#                 if name and name not in ("소유권이전", "매매", "증여"):
#                     owners.append({"name": name, "share": share_str, "dob": "", "address": ""})
# 
#     if not raw_parcel or not owners:
#         return []
# 
#     land_ratio = "1분의 1"
#     is_shared = len(owners) >= 2
#     return [
#         {
#             "raw_parcel": raw_parcel,
#             "building": "",
#             "unit": "",
#             "owner_name": o["name"],
#             "share": o["share"],
#             "dob": o.get("dob", ""),
#             "address": o.get("address", ""),
#             "location": location,
#             "exclusive_area_m2": "",
#             "land_area_m2": land_area_m2,
#             "land_ratio": land_ratio,
#             "is_shared": "유" if is_shared else "무",
#             "jimok": jimok,
#         }
#         for o in owners
#     ]
# 
# 
# -----------------------
# Step 3: PDF 내 4개 문서 분리 파싱 (신규 추가, 기존 파서 수정 없음)
# 토지대장 / 건축물대장 / 토지등기 / 건축물등기 블록 구분 후 지번 기준 merge
# -----------------------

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
    # 4블록으로 못 찾으면 기존 토지 파서 결과 사용 (호환)
    return parse_land_deed_pdf_to_rows(pdf_path, max_size_mb=max_size_mb, max_pages=max_pages)
