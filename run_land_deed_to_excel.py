# -*- coding: utf-8 -*-
"""
마천 2구역 폴더 내 전체 PDF를 parse_land_deed로 파싱 후
재개발 템플릿에 결과 출력. (1번 작업)
- 실패한 PDF는 건너뛰고 실패 목록만 콘솔 출력
- 다른 코드 수정 없음
"""
import os
import re
from pathlib import Path

from openpyxl import load_workbook
from parse_redev_pdf import parse_land_deed

INPUT_DIR = Path(r"C:\Users\고니\Desktop\roster_engine\data\마천 2구역")
TEMPLATE_PATH = Path(r"C:\Users\고니\Desktop\roster_engine\config\template_redevelopment.xlsx")
OUT_PATH = Path(r"C:\Users\고니\Desktop\roster_engine\out\마천2구역_토지등기_명부.xlsx")
DATA_START_ROW = 8


def parcel_main_sub(parcel: str):
    """parcel '183-3' -> ('183', '3'); '183' -> ('183', '')"""
    if not parcel:
        return ("", "")
    parts = parcel.strip().split("-", 1)
    main = parts[0].strip() if parts else ""
    sub = parts[1].strip() if len(parts) > 1 else ""
    return (main, sub)


def area_with_share(area_str: str, share_str: str):
    """소유면적 = area * (지분). share '1/1' -> 전체, '1/2' -> 절반."""
    try:
        a = float(area_str or 0)
    except (ValueError, TypeError):
        return area_str or ""
    if not share_str or share_str.strip() == "1/1":
        return a
    m = re.match(r"(\d+)\s*/\s*(\d+)", share_str.strip())
    if not m:
        return a
    num, den = int(m.group(1)), int(m.group(2))
    if den == 0:
        return a
    return round(a * num / den, 2)


def is_shared_cell(share_str: str):
    """share가 1/1이면 공백, 그 외 ○"""
    if not share_str or share_str.strip() == "1/1":
        return ""
    return "○"


def main():
    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

    pdf_files = sorted(INPUT_DIR.glob("*.pdf"))
    if not pdf_files:
        print("PDF 파일 없음:", INPUT_DIR)
        return

    all_rows = []
    failed = []

    for path in pdf_files:
        try:
            rows = parse_land_deed(str(path))
            if rows:
                all_rows.extend(rows)
        except Exception as e:
            failed.append((path.name, str(e)))

    wb = load_workbook(TEMPLATE_PATH)
    ws = wb.active

    for idx, row in enumerate(all_rows, start=1):
        r = DATA_START_ROW + idx - 1
        main_no, sub_no = parcel_main_sub(row.get("parcel", ""))
        area_val = area_with_share(row.get("area", ""), row.get("share", "1/1"))
        shared = is_shared_cell(row.get("share", ""))

        ws.cell(row=r, column=2, value=idx)   # B: 연번
        ws.cell(row=r, column=6, value=row.get("owner_name", ""))   # F: 성명
        ws.cell(row=r, column=7, value=row.get("dob", ""))           # G: 생년월일
        ws.cell(row=r, column=9, value=row.get("address", ""))       # I: 주소
        ws.cell(row=r, column=11, value=main_no)                    # K: 지번 본번
        ws.cell(row=r, column=12, value="-")                        # L: 고정
        ws.cell(row=r, column=13, value=sub_no)                      # M: 지번 부번
        ws.cell(row=r, column=18, value=area_val)                   # R: 소유면적
        ws.cell(row=r, column=19, value=shared)                    # S: 공유여부

    wb.save(OUT_PATH)
    print("저장:", OUT_PATH)
    print("총 행 수:", len(all_rows), "| PDF 수(성공):", len(pdf_files) - len(failed))

    if failed:
        print("\n[실패 목록]")
        for name, err in failed:
            print(" -", name, "|", err)


if __name__ == "__main__":
    main()
