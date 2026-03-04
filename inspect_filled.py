from openpyxl import load_workbook


def main() -> None:
    wb = load_workbook("out/filled.xlsx", data_only=True)
    ws = wb.active
    print("행,H(우편번호),I(주소),M(공부면적),O(소유면적)")
    for row in range(8, 28):
        h = ws[f"H{row}"].value
        i = ws[f"I{row}"].value
        m = ws[f"M{row}"].value
        o = ws[f"O{row}"].value
        print(row, repr(h), repr(i), repr(m), repr(o))

    # 합계 수식 위치(7행)의 실제 값도 함께 확인
    m_sum = ws["M7"].value
    o_sum = ws["O7"].value
    print("M7(공부면적 합계):", repr(m_sum))
    print("O7(소유면적 합계):", repr(o_sum))


if __name__ == "__main__":
    main()

