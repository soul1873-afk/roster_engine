from pathlib import Path

from parse_redev_pdf import parse_building_deed
from parse_deed_pdf import _extract_text_fitz, _extract_text


def main():
    base = Path(r"C:\Users\고니\Desktop\roster_engine\data\마천 2구역")

    # 1. 마천금호아파트 집합건물 PDF 하나 선택
    candidates = list(base.rglob("*1162-1996-144865*.pdf"))
    if not candidates:
        candidates = [p for p in base.rglob("*.pdf") if "금호" in p.name]

    if not candidates:
        print("[ERROR] 마천금호아파트 추정 PDF를 찾지 못했습니다.")
        return

    pdf_path = candidates[0]
    print("[TARGET PDF]", pdf_path)

    # 2. parse_building_deed 실행해서 추출된 raw 결과 전체 출력
    rows = parse_building_deed(str(pdf_path))
    print("\n[parse_building_deed rows] (총", len(rows), "행)")
    for idx, row in enumerate(rows, 1):
        print(f"#{idx}", row)

    # 3. PDF 텍스트에서 주요 패턴 위치 찾기
    try:
        text = _extract_text_fitz(str(pdf_path))
    except Exception:
        text = ""
    if not text.strip():
        text = _extract_text(str(pdf_path))

    lines = text.split("\n")

    print("\n[호수 패턴 줄] 예: '제101동 제3층 제311호' 유사 패턴")
    for i, line in enumerate(lines, 1):
        if "제" in line and "호" in line and ("층" in line or "동" in line):
            if any(ch.isdigit() for ch in line):
                print(f"L{i}: {line}")

    print("\n[대지권 필지 줄: 304 / 304-1 포함]")
    for i, line in enumerate(lines, 1):
        if "304-1" in line or "304- 1" in line or " 304 " in line:
            print(f"L{i}: {line}")

    print("\n[대지권비율 패턴 줄: '분의']")
    for i, line in enumerate(lines, 1):
        if "분의" in line:
            print(f"L{i}: {line}")


if __name__ == "__main__":
    main()

