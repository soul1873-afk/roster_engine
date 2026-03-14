from pathlib import Path

from openpyxl import load_workbook

from parse_redev_pdf import parse_building_deed


INPUT_DIR = Path(r"C:\Users\고니\Desktop\roster_engine\data\마천 2구역")
TEMPLATE_PATH = Path(r"C:\Users\고니\Desktop\roster_engine\config\template_redevelopment.xlsx")
OUT_PATH = Path(r"C:\Users\고니\Desktop\roster_engine\out\마천2구역_집합건물_명부_v2.xlsx")
DATA_START_ROW = 8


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
            rows = parse_building_deed(str(path))
            if rows:
                all_rows.extend(rows)
        except Exception as e:
            failed.append((path.name, str(e)))

    wb = load_workbook(TEMPLATE_PATH)
    ws = wb.active

    for idx, row in enumerate(all_rows, start=1):
        r = DATA_START_ROW + idx - 1
        owner_name = row.get("owner_name", "")
        dob = row.get("dob", "")
        address = row.get("address", "")
        share = (row.get("share") or "").strip() or "1/1"
        parcel = row.get("parcel", "")
        area = row.get("area", "")
        building_dong = row.get("building_dong", "")
        unit = row.get("unit", "")
        permit_yn = row.get("permit_yn", "")

        # 필지: 리스트이면 쉼표로 join
        if isinstance(parcel, (list, tuple)):
            parcel_str = ", ".join(str(p) for p in parcel)
        else:
            parcel_str = str(parcel) if parcel is not None else ""

        # 공유여부: 지분이 1/1이 아니면 ○
        shared_flag = "○" if share.replace(" ", "") != "1/1" else ""

        ws.cell(row=r, column=6, value=owner_name)          # F열
        ws.cell(row=r, column=7, value=dob)                 # G열
        ws.cell(row=r, column=9, value=address)             # I열
        ws.cell(row=r, column=11, value=parcel_str)         # K열
        ws.cell(row=r, column=18, value=area)               # R열
        ws.cell(row=r, column=19, value=shared_flag)        # S열
        ws.cell(row=r, column=20, value=f"{building_dong} {unit}".strip())  # T열
        ws.cell(row=r, column=21, value=permit_yn)          # U열

    wb.save(OUT_PATH)

    total_pdf = len(pdf_files)
    success_pdf = total_pdf - len(failed)
    failed_pdf = len(failed)
    total_rows = len(all_rows)

    print("=== 집합건물 등기 배치 완료 ===")
    print("저장:", OUT_PATH)
    print("전체 PDF 수:", total_pdf)
    print("파싱 성공:", success_pdf)
    print("파싱 실패:", failed_pdf)
    print("소유자 추출된 행 수:", total_rows)

    if failed:
        print("실패한 파일:")
        for name, err in failed:
            print(" -", name, ":", err)

    # 샘플 20행 출력
    print("\n=== 샘플 20행 (성명, 호수, 필지, 면적) ===")
    for row in all_rows[:20]:
        parcel = row.get("parcel", "")
        if isinstance(parcel, (list, tuple)):
            parcel_str = ", ".join(str(p) for p in parcel)
        else:
            parcel_str = str(parcel) if parcel is not None else ""
        print(
            "성명=", row.get("owner_name", ""),
            "호수=", row.get("unit", ""),
            "필지=", parcel_str,
            "면적=", row.get("area", ""),
        )


if __name__ == "__main__":
    main()

