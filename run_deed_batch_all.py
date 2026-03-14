# -*- coding: utf-8 -*-
"""
마천 2구역 전체 PDF 스캔 → 유형 판별(토지/건물/집합건물) → 해당 파서 호출 →
template_redevelopment.xlsx 구조로 하나의 명부 출력.
"""
import re
from pathlib import Path

from openpyxl import load_workbook

from parse_deed_pdf import _extract_text_fitz, _extract_text
from parse_redev_pdf import parse_land_deed, parse_building_deed


INPUT_DIR = Path(r"C:\Users\고니\Desktop\roster_engine\data\마천 2구역")
TEMPLATE_PATH = Path(r"C:\Users\고니\Desktop\roster_engine\config\template_redevelopment.xlsx")
OUT_PATH = Path(r"C:\Users\고니\Desktop\roster_engine\out\마천2구역_통합_등기_명부_v5.xlsx")
DATA_START_ROW = 8


def parcel_main_sub(parcel: str):
    if not parcel:
        return ("", "")
    parts = (parcel or "").strip().split("-", 1)
    main = parts[0].strip() if parts else ""
    sub = parts[1].strip() if len(parts) > 1 else ""
    return (main, sub)


def formatted_share_for_cell(share_str: str) -> str:
    """
    단독소유: '1/1' → 공란
    공유: '분자/분모' 문자열 그대로 사용.
    """
    if not share_str:
        return ""
    s = share_str.strip()
    if s == "1/1":
        return ""
    return s


def detect_pdf_kind(text: str) -> str:
    """
    PDF 텍스트에서 - 토지 - / - 건물 - / - 집합건물 - 유형 판별.
    반환값: "land" | "building" | "condo" | "unknown"
    """
    t = text
    # 집합건물 우선
    if ("- 집합건물 -" in t) or ("[집합건물]" in t):
        return "condo"
    # 토지
    if ("- 토지 -" in t) or ("[토지]" in t):
        return "land"
    # 건물
    if ("- 건물 -" in t) or ("[건물]" in t):
        return "building"
    return "unknown"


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
        kind = "unknown"
        text = ""
        try:
            try:
                text = _extract_text_fitz(str(path))
            except Exception:
                text = ""
            if not text.strip():
                text = _extract_text(str(path))
            kind = detect_pdf_kind(text)
        except Exception as e:
            failed.append((path.name, f"텍스트 추출 실패: {e}"))
            continue

        try:
            if kind == "land":
                rows = parse_land_deed(str(path))
            elif kind in ("building", "condo"):
                rows = parse_building_deed(str(path))
            else:
                failed.append((path.name, "유형 판별 실패"))
                continue
            if not rows:
                continue
            for r in rows:
                r["_kind"] = kind
                all_rows.append(r)
        except Exception as e:
            failed.append((path.name, f"파서 오류({kind}): {e}"))

    wb = load_workbook(TEMPLATE_PATH)
    ws = wb.active

    for idx, row in enumerate(all_rows, start=1):
        r = DATA_START_ROW + idx - 1
        owner_name = row.get("owner_name", "")
        dob = row.get("dob", "")
        address = row.get("address", "")
        share = (row.get("share") or "").strip() or "1/1"
        parcel = row.get("parcel", "")
        kind = row.get("_kind", "")

        # 토지: parcel은 "본번-부번" 문자열, 건물/집합건물: 리스트일 수 있음.
        if isinstance(parcel, (list, tuple)):
            # 대지권 필지 여러 개면 쉼표로 join, 본번/부번은 첫 번째 항목 기준으로만 나눔
            parcel_str = ", ".join(str(p) for p in parcel)
            first = str(parcel[0]) if parcel else ""
        else:
            parcel_str = str(parcel) if parcel is not None else ""
            first = parcel_str

        main_no, sub_no = parcel_main_sub(first)
        ws.cell(row=r, column=2, value=idx)           # B열: 일련번호
        ws.cell(row=r, column=6, value=owner_name)    # F열: 성명
        ws.cell(row=r, column=7, value=dob)           # G열: 생년월일
        ws.cell(row=r, column=9, value=address)       # I열: 주소
        ws.cell(row=r, column=11, value=main_no)      # K열: 본번
        ws.cell(row=r, column=12, value="-")          # L열: "-"
        ws.cell(row=r, column=13, value=sub_no)       # M열: 부번
        # R열(면적)은 사용하지 않음 (공란 유지)
        ws.cell(row=r, column=19, value=formatted_share_for_cell(share))  # S열: 지분(공유만)
        # T열: 건물/집합건물의 경우 동+호수
        t_val = ""
        if kind in ("building", "condo"):
            building_dong = (row.get("building_dong") or "").strip()
            unit = (row.get("unit") or "").strip()
            if building_dong and unit:
                t_val = f"{building_dong} {unit}"
            elif building_dong:
                t_val = building_dong
            elif unit:
                t_val = unit
        ws.cell(row=r, column=20, value=t_val)        # T열

    wb.save(OUT_PATH)

    # 통계
    total_pdf = len(pdf_files)
    success_pdf = total_pdf - len(failed)
    failed_pdf = len(failed)
    count_지분 = sum(1 for row in all_rows if "지분" in (row.get("owner_name") or ""))
    count_k_empty = sum(1 for row in all_rows if not parcel_main_sub(
        (row.get("parcel", "") if not isinstance(row.get("parcel"), (list, tuple)) else (row.get("parcel")[0] if row.get("parcel") else ""))
    )[0])
    lines = [
        "=== 통합 배치 완료 ===",
        "저장: " + str(OUT_PATH),
        "",
        "=== 통계 ===",
        "전체 처리 PDF 수: " + str(total_pdf),
        "파싱 성공: " + str(success_pdf),
        "파싱 실패: " + str(failed_pdf),
        'F열(성명)에 "지분" 남아있는 행 수: ' + str(count_지분),
        "K열(본번) 비어있는 행 수: " + str(count_k_empty),
        "",
    ]
    if failed:
        lines.append("실패한 파일명 목록:")
        for name, err in failed:
            lines.append(" - " + name + " : " + err)
    stat_path = OUT_PATH.parent / "마천2구역_통합_등기_명부_v5_통계.txt"
    stat_path.write_text("\n".join(lines), encoding="utf-8")
    for line in lines:
        print(line)

    # 샘플 20행 출력 (B, F, G, I, K, M, S)
    print("=== 샘플 20행 (B,F,G,I,K,M,S) ===")
    for r in range(DATA_START_ROW, DATA_START_ROW + 20):
        b = ws.cell(row=r, column=2).value
        f = ws.cell(row=r, column=6).value
        g = ws.cell(row=r, column=7).value
        i = ws.cell(row=r, column=9).value
        k = ws.cell(row=r, column=11).value
        m = ws.cell(row=r, column=13).value
        s = ws.cell(row=r, column=19).value
        print(f"행{r}: B={b}, F={f}, G={g}, I={i}, K={k}, M={m}, S={s}")


if __name__ == "__main__":
    main()

