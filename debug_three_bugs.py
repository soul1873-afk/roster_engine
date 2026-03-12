# -*- coding: utf-8 -*-
"""
세 가지 버그 원인 파악: 각 버그별로 해당하는 PDF 하나씩 골라
원인이 되는 텍스트 구간을 out/ 에 저장.
"""
import re
from pathlib import Path

from parse_deed_pdf import _extract_text_fitz
from parse_redev_pdf import parse_land_deed, _extract_title_block

INPUT_DIR = Path(r"C:\Users\고니\Desktop\roster_engine\data\마천 2구역")
OUT_DIR = Path(r"C:\Users\고니\Desktop\roster_engine\out")
OUT_DIR.mkdir(parents=True, exist_ok=True)


def run():
    pdf_files = sorted(INPUT_DIR.glob("*.pdf"))
    bug1_path = None  # 성명에 "지분" 들어가는 PDF
    bug2_path = None  # parcel 빈 PDF
    bug3_path = None  # area 1060 등 반복되는 전체 면적 PDF (share 적용 안 된 케이스)

    for path in pdf_files:
        try:
            rows = parse_land_deed(str(path))
        except Exception:
            continue
        # Bug1: 본문에 "공유자 지분" / "소유자 지분" 줄이 있으면 그 PDF가 원인 후보
        if bug1_path is None:
            text_preview = _extract_text_fitz(str(path))[:8000]
            if re.search(r"(소유자|공유자)\s+지\s*분\s+[\d\-]", text_preview) or re.search(r"(소유자|공유자)\s+지분\s+", text_preview):
                bug1_path = path
        for r in rows:
            name = (r.get("owner_name") or "").strip()
            parcel = (r.get("parcel") or "").strip()
            area = (r.get("area") or "").strip()
            share = (r.get("share") or "").strip()
            if "지분" in name and bug1_path is None:
                bug1_path = path
            if not parcel and bug2_path is None:
                bug2_path = path
            if (area == "1060" or area == "1060.0") and bug3_path is None:
                bug3_path = path
        if bug1_path and bug2_path and bug3_path:
            break

    # Bug 1: 지분이 성명으로 나오는 PDF 텍스트 (갑구 + 요약 부근)
    if bug1_path:
        text = _extract_text_fitz(str(bug1_path))
        lines = text.split("\n")
        # "소유자", "공유자", "지분" 나오는 구간 찾기
        chunk_parts = []
        for i, line in enumerate(lines):
            if "소유자" in line or "공유자" in line or "지분" in line or "권리자 및 기타사항" in line:
                start = max(0, i - 2)
                end = min(len(lines), i + 8)
                chunk_parts.append(f"--- 라인 {i} 주변 ---\n" + "\n".join(f"{start+j}: {lines[j]}" for j in range(start, end)))
        with (OUT_DIR / "debug_bug1_지분_성명.txt").open("w", encoding="utf-8") as f:
            f.write(f"PDF: {bug1_path.name}\n\n")
            f.write("갑구/권리자 및 기타사항/지분 주변 텍스트:\n\n")
            f.write("\n\n".join(chunk_parts[:15]))  # 처음 15구간만
        print("Bug1 샘플 PDF:", bug1_path.name)
    else:
        print("Bug1: '지분'이 성명인 행을 가진 PDF 없음 (이미 제거됐을 수 있음)")

    # Bug 2: parcel 빈 PDF 텍스트 (표제부)
    if bug2_path:
        text = _extract_text_fitz(str(bug2_path))
        title_block = _extract_title_block(text)
        # [토지] 패턴 찾기
        with (OUT_DIR / "debug_bug2_parcel_누락.txt").open("w", encoding="utf-8") as f:
            f.write(f"PDF: {bug2_path.name}\n\n")
            f.write("표제부 블록(_extract_title_block 결과) 앞 800자:\n\n")
            f.write((title_block or text)[:800])
        print("Bug2 샘플 PDF:", bug2_path.name)
    else:
        print("Bug2: parcel 빈 PDF 없음")

    # Bug 3: 면적 1060 PDF 텍스트 (표제부 면적 + 갑구 지분)
    if bug3_path:
        text = _extract_text_fitz(str(bug3_path))
        lines = text.split("\n")
        # "1060", "분의", "㎡" 나오는 구간
        chunk_parts = []
        for i, line in enumerate(lines):
            if "1060" in line or ("분의" in line and re.search(r"\d+", line)) or "㎡" in line:
                start = max(0, i - 1)
                end = min(len(lines), i + 4)
                chunk_parts.append(f"--- 라인 {i} ---\n" + "\n".join(f"{start+j}: {lines[j]}" for j in range(start, end)))
        with (OUT_DIR / "debug_bug3_면적1060.txt").open("w", encoding="utf-8") as f:
            f.write(f"PDF: {bug3_path.name}\n\n")
            f.write("1060/분의/㎡ 주변 텍스트:\n\n")
            f.write("\n\n".join(chunk_parts[:25]))
        print("Bug3 샘플 PDF:", bug3_path.name)
    else:
        print("Bug3: 면적 1060 PDF 없음")


if __name__ == "__main__":
    run()
