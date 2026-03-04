# -*- coding: utf-8 -*-
"""
집합건물 등기부등본 PDF → 표준 입력 행(InputRow 형식) 파싱.

- 동·호: 헤더 "[집합건물] ... 제301동 제1층 제102호" 에서 추출
- 소유자·지분: "주요 등기사항 요약" 표 또는 갑구에서 추출
- 지분 "2분의 1" → "1/2" 로 정규화
"""
import os
import re
from typing import List, Tuple, Optional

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
