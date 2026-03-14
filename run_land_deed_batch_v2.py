# -*- coding: utf-8 -*-
"""
parse_redev_pdf 수정본으로 마천 2구역 전체 배치 재실행 → v2 출력 + 통계.
"""
import re
from pathlib import Path

from openpyxl import load_workbook
from parse_redev_pdf import parse_land_deed

INPUT_DIR = Path(r"C:\Users\고니\Desktop\roster_engine\data\마천 2구역")
TEMPLATE_PATH = Path(r"C:\Users\고니\Desktop\roster_engine\config\template_redevelopment.xlsx")
OUT_PATH = Path(r"C:\Users\고니\Desktop\roster_engine\out\마천2구역_토지등기_명부_v4.xlsx")
DATA_START_ROW = 8


def parcel_main_sub(parcel: str):
    if not parcel:
        return ("", "")
    parts = (parcel or "").strip().split("-", 1)
    main = parts[0].strip() if parts else ""
    sub = parts[1].strip() if len(parts) > 1 else ""
    return (main, sub)


def area_with_share(area_str: str, share_str: str):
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
    if not share_str or share_str.strip() == "1/1":
        return ""
    return "○"


def main():
    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    # 하위 폴더까지 포함해 모든 PDF 검색
    pdf_files = sorted(INPUT_DIR.rglob("*.pdf"))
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

        ws.cell(row=r, column=2, value=idx)
        ws.cell(row=r, column=6, value=row.get("owner_name", ""))
        ws.cell(row=r, column=7, value=row.get("dob", ""))
        ws.cell(row=r, column=9, value=row.get("address", ""))
        ws.cell(row=r, column=11, value=main_no)
        ws.cell(row=r, column=12, value="-")
        ws.cell(row=r, column=13, value=sub_no)
        ws.cell(row=r, column=18, value=area_val)
        ws.cell(row=r, column=19, value=shared)

    wb.save(OUT_PATH)

    # 통계
    count_지분 = sum(1 for row in all_rows if "지분" in (row.get("owner_name") or ""))
    count_k_empty = sum(1 for row in all_rows if not parcel_main_sub(row.get("parcel", ""))[0])
    count_r_1060 = sum(1 for row in all_rows if area_with_share(row.get("area", ""), row.get("share", "1/1")) == 1060)

    lines = [
        "=== 배치 완료 ===",
        "저장: " + str(OUT_PATH),
        "",
        "=== 통계 ===",
        "전체 처리 PDF 수: " + str(len(pdf_files)),
        "파싱 성공: " + str(len(pdf_files) - len(failed)),
        "파싱 실패: " + str(len(failed)),
        'F열(성명)에 "지분" 남아있는 행 수: ' + str(count_지분),
        "K열(본번) 비어있는 행 수: " + str(count_k_empty),
        "R열(면적)이 1060인 행 수: " + str(count_r_1060),
        "",
    ]
    if failed:
        lines.append("실패한 파일명 목록:")
        for name, err in failed:
            lines.append(" - " + name)
    stat_path = OUT_PATH.parent / "마천2구역_토지등기_명부_v2_통계.txt"
    stat_path.write_text("\n".join(lines), encoding="utf-8")
    for line in lines:
        print(line)


if __name__ == "__main__":
    main()
