# -*- coding: utf-8 -*-
"""재개발용 엑셀 템플릿 생성. config/template_redevelopment.xlsx (재건축과 동일 열 배치, 제목만 재개발용)."""
import os
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE_DIR, "config", "template_redevelopment.xlsx")


def main():
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "재개발 명부"
    # 7행: 헤더(선택) + 합계 수식
    headers = ["", "연번", "본번", "-", "부번", "성명", "생년월일", "우편번호", "주소", "", "동", "호수", "공부면적", "편입", "소유면적", "공유여부"]
    for col, val in enumerate(headers, start=1):
        c = ws.cell(row=7, column=col, value=val)
        c.alignment = Alignment(horizontal="center", vertical="center")
        if col in (2, 6, 7, 8, 9, 13, 14, 15, 16):
            c.font = Font(bold=True)
    ws["M7"] = "=SUM(M8:M1000)"
    ws["N7"] = "=SUM(N8:N1000)"
    ws["O7"] = "=SUM(O8:O1000)"
    ws["A1"] = "재개발 명부 (데이터는 8행부터 채워집니다)"
    ws["A1"].font = Font(bold=True, size=12)
    wb.save(OUT)
    print("생성됨:", OUT)


if __name__ == "__main__":
    main()
