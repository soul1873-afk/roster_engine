# -*- coding: utf-8 -*-
"""
R열(면적) 1060 케이스 원인 확인: 해당하는 첫 PDF의 갑구/표제부 텍스트 출력.
- 엑셀에는 파일명 미저장이므로, parse_land_deed로 1060 나오는 첫 PDF를 찾음.
"""
import re
from pathlib import Path

from parse_deed_pdf import _extract_text_fitz
from parse_redev_pdf import parse_land_deed, _extract_title_block

INPUT_DIR = Path(r"C:\Users\고니\Desktop\roster_engine\data\마천 2구역")
OUT_FILE = Path(r"C:\Users\고니\Desktop\roster_engine\out\debug_r1060_첫번째PDF_텍스트.txt")


def area_with_share(area_str: str, share_str: str):
    try:
        a = float(area_str or 0)
    except (ValueError, TypeError):
        return 0
    if not share_str or share_str.strip() == "1/1":
        return a
    m = re.match(r"(\d+)\s*/\s*(\d+)", share_str.strip())
    if not m:
        return a
    num, den = int(m.group(1)), int(m.group(2))
    if den == 0:
        return a
    return round(a * num / den, 2)


def main():
    # 1. R=1060 나오는 첫 PDF 찾기
    first_1060_path = None
    for path in sorted(INPUT_DIR.glob("*.pdf")):
        try:
            rows = parse_land_deed(str(path))
            for r in rows:
                if area_with_share(r.get("area", ""), r.get("share", "1/1")) == 1060:
                    first_1060_path = path
                    break
            if first_1060_path:
                break
        except Exception:
            continue

    if not first_1060_path:
        OUT_FILE.write_text("R=1060 인 PDF를 찾지 못했습니다.", encoding="utf-8")
        print("R=1060 인 PDF 없음")
        return

    text = _extract_text_fitz(str(first_1060_path))
    lines = text.split("\n")
    n = len(lines)

    # 2. 갑구 소유자 블록: "갑구" 또는 "소유자"/"공유자" 나오는 줄 기준 전후 30줄
    chunks = []
    for i, line in enumerate(lines):
        if "갑구" in line or (("소유자" in line or "공유자" in line) and re.search(r"[\d\-]{6,}", line)):
            start = max(0, i - 30)
            end = min(n, i + 31)
            chunk = "\n".join(f"{j}: {lines[j]}" for j in range(start, end))
            chunks.append(f"--- 갑구/소유자 블록 (라인 {i} 기준 전후 30줄) ---\n{chunk}")
            if len(chunks) >= 2:
                break
    갑구_블록 = "\n\n".join(chunks) if chunks else "(해당 구간 없음)"

    # 3. 표제부 구간
    title_block = _extract_title_block(text)
    표제부 = (title_block or "(표제부 추출 없음)")[:2500]

    out_lines = [
        f"PDF: {first_1060_path.name}",
        "",
        "========== 표제부 구간 ==========",
        표제부,
        "",
        "========== 갑구 소유자 블록 전후 30줄 ==========",
        갑구_블록,
    ]
    result = "\n".join(out_lines)
    OUT_FILE.write_text(result, encoding="utf-8")
    print(result)


if __name__ == "__main__":
    main()
