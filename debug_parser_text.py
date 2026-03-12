# -*- coding: utf-8 -*-
"""
[임시 디버그] 종암9구역-복사.pdf 파서 텍스트 직접 확인.
파서 코드(parse_deed_pdf.py)는 수정하지 않고, 동일 방식으로 텍스트 추출 후 블록/키워드만 검사.
결과는 UTF-8 파일(out/debug_parser_text.txt)에 저장. 콘솔에는 요약만 출력.
"""
import os
import sys

# 프로젝트 루트 기준
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PDF_PATH = os.path.join(BASE_DIR, "data", "새 폴더", "종암9구역-복사.pdf")
if len(sys.argv) > 1:
    PDF_PATH = os.path.abspath(sys.argv[1])

OUT_PATH = os.path.join(BASE_DIR, "out", "debug_parser_text.txt")

if not os.path.isfile(PDF_PATH):
    print("PDF not found:", PDF_PATH)
    sys.exit(1)

# 파서 모듈에서 텍스트 추출·블록 분리만 사용 (코드 수정 없음)
from parse_deed_pdf import _extract_text_fitz, _extract_text, _find_blocks_by_keywords

def main():
    lines = []

    def out(s=""):
        lines.append(s)

    out("=" * 60)
    out("1. 텍스트 추출")
    out("=" * 60)
    text = _extract_text_fitz(PDF_PATH)
    if not text.strip():
        text = _extract_text(PDF_PATH)
    out("총 길이: {} 자".format(len(text)))
    out()

    out("=" * 60)
    out("2. _find_blocks_by_keywords(text) 결과")
    out("=" * 60)
    blocks = _find_blocks_by_keywords(text)

    # 2-1. 토지등기 블록
    land_deed = blocks.get("토지등기", "")
    detected_land_deed = bool(land_deed.strip())
    out("[토지등기 블록] 감지됐는지: {}".format(detected_land_deed))
    if detected_land_deed:
        head = land_deed[:500]
        out("[토지등기 블록] 앞 500자:")
        out("---")
        out(head)
        out("---")
        out()
    else:
        out("[토지등기 블록] 없음 (앞 500자 생략)")
        out()

    # 2-2. 토지등기 블록 안에서 키워드·소유자 전후
    out("=" * 60)
    out("3. 토지등기 블록 안에서 키워드 검사")
    out("=" * 60)
    if land_deed:
        has_rights = "권리자 및 기타사항" in land_deed
        has_myeonguin = "등기 명 의 인" in land_deed or "등기명의인" in land_deed
        out("  - '권리자 및 기타사항' 존재 여부: {}".format(has_rights))
        out("  - '등기 명 의 인' / '등기명의인' 존재 여부: {}".format(has_myeonguin))

        idx = land_deed.find("소유자")
        if idx >= 0:
            start = max(0, idx - 300)
            end = min(len(land_deed), idx + len("소유자") + 300)
            snippet = land_deed[start:end]
            out("  - '소유자' 키워드 전후 300자:")
            out("---")
            out(snippet)
            out("---")
        else:
            out("  - '소유자' 키워드 없음")
    else:
        out("  (토지등기 블록 없음, 검사 생략)")

    # 2-3. 건축물대장 블록
    out()
    out("=" * 60)
    out("4. 건축물대장 블록")
    out("=" * 60)
    building_reg = blocks.get("건축물대장", "")
    detected_building = bool(building_reg.strip())
    out("[건축물대장 블록] 감지됐는지: {}".format(detected_building))
    if detected_building:
        head = building_reg[:300]
        out("[건축물대장 블록] 앞 300자:")
        out("---")
        out(head)
        out("---")
    else:
        out("[건축물대장 블록] 없음 (앞 300자 생략)")
    out()

    out("=" * 60)
    out("디버그 출력 끝")
    out("=" * 60)

    # UTF-8 파일로 저장
    os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
    with open(OUT_PATH, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))

    # 콘솔에는 요약만 (ASCII 안전)
    print("Done. Result written to:", OUT_PATH)
    print("  land_deed detected:", detected_land_deed)
    print("  rights keyword in land_deed:", land_deed and "권리자 및 기타사항" in land_deed)
    print("  myeonguin keyword in land_deed:", land_deed and ("등기 명 의 인" in land_deed or "등기명의인" in land_deed))
    print("  '소유자' in land_deed:", land_deed and "소유자" in land_deed)
    print("  building_reg detected:", detected_building)

if __name__ == "__main__":
    main()
