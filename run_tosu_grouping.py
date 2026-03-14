# -*- coding: utf-8 -*-
"""
토지등소유자번호 그룹핑: v2.xlsx 읽어 C/D/E만 그룹핑 규칙으로 채운 뒤 v3.xlsx 저장.
- 소유자 집합 + 소유형태(단독/공유) 동일 → 같은 본번
- C=본번/공란, D=공란 또는 "-", E=공란 또는 공유자순번
"""
from pathlib import Path
from openpyxl import load_workbook

INPUT_PATH = Path(r"C:\Users\고니\Desktop\roster_engine\out\마천2구역_통합_등기_명부_v5.xlsx")
OUTPUT_PATH = Path(r"C:\Users\고니\Desktop\roster_engine\out\마천2구역_통합_등기_명부_v5_그룹핑.xlsx")
DATA_START_ROW = 8
# 열 인덱스 (1-based)
COL_B, COL_C, COL_D, COL_E = 2, 3, 4, 5
COL_F, COL_G, COL_I = 6, 7, 9
COL_K, COL_M, COL_S = 11, 13, 19


def cell_val(ws, row, col):
    c = ws.cell(row=row, column=col)
    v = c.value
    return "" if v is None else str(v).strip()


def main():
    wb = load_workbook(INPUT_PATH)
    ws = wb.active
    max_row = ws.max_row or 0
    if max_row < DATA_START_ROW:
        wb.save(OUTPUT_PATH)
        print("데이터 없음")
        return

    # 동일인 판별: F·G·I 모두 일치. G 공란이면 성명(F)+주소(I) 2가지로만 판별.
    def owner_id_for_row(ws, r):
        f = cell_val(ws, r, COL_F)
        g = cell_val(ws, r, COL_G)
        i = cell_val(ws, r, COL_I)
        if not g:
            return (f, i)  # 2-tuple
        return (f, g, i)   # 3-tuple

    # 행별 데이터 수집 (현재 순서대로)
    rows_data = []
    for r in range(DATA_START_ROW, max_row + 1):
        owner = cell_val(ws, r, COL_F)
        oid = owner_id_for_row(ws, r)  # (F, G, I)
        k_main = cell_val(ws, r, COL_K)
        m_sub = cell_val(ws, r, COL_M)
        s_shared = cell_val(ws, r, COL_S)
        # 공유 판별: S열에 값이 있고 "1/1"이 아니면 공유, 그 외는 단독
        is_shared = bool(s_shared) and s_shared.strip() != "1/1"
        parcel_key = (k_main, m_sub)
        rows_data.append({
            "row": r,
            "owner": owner,
            "owner_id": oid,
            "parcel_key": parcel_key,
            "is_shared": is_shared,
        })

    # 공유 필지별 소유자 집합: 같은 (K,M)인 행들의 owner_id 집합 (동일인 = F·G·I 일치, G공란 시 F·I만)
    parcel_owner_set = {}
    for d in rows_data:
        pk = d["parcel_key"]
        if d["is_shared"]:
            if pk not in parcel_owner_set:
                parcel_owner_set[pk] = set()
            parcel_owner_set[pk].add(d["owner_id"])
        else:
            parcel_owner_set[pk] = {d["owner_id"]}

    # 각 행의 소유자 집합(owner_id frozenset) + 형태
    for d in rows_data:
        if d["is_shared"]:
            d["owner_set"] = frozenset(parcel_owner_set.get(d["parcel_key"], {d["owner_id"]}))
        else:
            d["owner_set"] = frozenset([d["owner_id"]])
        d["type"] = "공유" if d["is_shared"] else "단독"

    # 본번 부여: 첫 등장 순서대로 1, 2, 3...
    seen_group = {}
    next_bon = 1
    for d in rows_data:
        key = (d["owner_set"], d["type"])
        if key not in seen_group:
            seen_group[key] = next_bon
            next_bon += 1
        d["bon"] = seen_group[key]

    # 본번별 "첫 필지" 키: 해당 본번에서 처음 등장한 (K,M)
    bon_first_parcel = {}
    bon_owner_seq = {}  # 본번 -> { owner_id -> 순번 }
    for d in rows_data:
        b = d["bon"]
        if b not in bon_first_parcel:
            bon_first_parcel[b] = d["parcel_key"]
        if b not in bon_owner_seq:
            bon_owner_seq[b] = {}
        if d["is_shared"] and d["owner_id"] not in bon_owner_seq[b]:
            bon_owner_seq[b][d["owner_id"]] = len(bon_owner_seq[b]) + 1
        d["first_parcel_key"] = bon_first_parcel[b]
        d["owner_seq"] = bon_owner_seq[b].get(d["owner_id"], 1) if d["is_shared"] else None

    # 첫 필지 내 "첫 행" 여부: 해당 본번·첫 필지에서 행 순서상 첫 번째인지
    bon_first_parcel_row_seen = {}
    for d in rows_data:
        b = d["bon"]
        pk = d["parcel_key"]
        first_pk = bon_first_parcel[b]
        if pk != first_pk:
            d["is_first_parcel"] = False
            d["is_first_row_of_first_parcel"] = False
            continue
        d["is_first_parcel"] = True
        key_row = (b, pk)
        if key_row not in bon_first_parcel_row_seen:
            bon_first_parcel_row_seen[key_row] = True
            d["is_first_row_of_first_parcel"] = True
        else:
            d["is_first_row_of_first_parcel"] = False

    # C/D/E 채우기
    # 단독: 본번 그룹의 "첫 필지" 행에만 C=본번, D/E 공란. (첫 필지 = 해당 본번에서 처음 나온 (K,M))
    # 공유: 첫 필지의 첫 행만 C=본번, D="-", E=순번; 첫 필지 나머지 행 C=공란 D="-" E=순번; 두 번째 필지부터 C/D/E 공란
    bon_first_row_seen = set()  # 단독: 본번별 첫 행 이미 썼는지
    for d in rows_data:
        r = d["row"]
        b = d["bon"]
        if d["type"] == "단독":
            # 단독도 "첫 필지"에만 C 표기 (본번에서 처음 나온 parcel)
            if d["is_first_parcel"] and d["is_first_row_of_first_parcel"]:
                # 단독은 필지당 1행이므로 is_first_parcel 이면 그 행이 첫 필지 유일 행
                if b not in bon_first_row_seen:
                    bon_first_row_seen.add(b)
                    ws.cell(row=r, column=COL_C, value=b)
                    ws.cell(row=r, column=COL_D, value="")
                    ws.cell(row=r, column=COL_E, value="")
                else:
                    ws.cell(row=r, column=COL_C, value="")
                    ws.cell(row=r, column=COL_D, value="")
                    ws.cell(row=r, column=COL_E, value="")
            else:
                ws.cell(row=r, column=COL_C, value="")
                ws.cell(row=r, column=COL_D, value="")
                ws.cell(row=r, column=COL_E, value="")
        else:
            if d["is_first_parcel"] and d["is_first_row_of_first_parcel"]:
                ws.cell(row=r, column=COL_C, value=b)
                ws.cell(row=r, column=COL_D, value="-")
                ws.cell(row=r, column=COL_E, value=d["owner_seq"])
            elif d["is_first_parcel"]:
                ws.cell(row=r, column=COL_C, value="")
                ws.cell(row=r, column=COL_D, value="-")
                ws.cell(row=r, column=COL_E, value=d["owner_seq"])
            else:
                ws.cell(row=r, column=COL_C, value="")
                ws.cell(row=r, column=COL_D, value="")
                ws.cell(row=r, column=COL_E, value="")

    wb.save(OUTPUT_PATH)
    print("저장:", OUTPUT_PATH)

    # 샘플 20행 출력 (B,C,D,E,F,K,M,S) → 콘솔 + UTF-8 파일
    sample_lines = ["=== 샘플 20행 (B~E, F, K, M, S) ==="]
    print("\n" + sample_lines[0])
    for i, d in enumerate(rows_data[:20]):
        r = d["row"]
        b = cell_val(ws, r, COL_B)
        c = ws.cell(row=r, column=COL_C).value
        d_val = ws.cell(row=r, column=COL_D).value
        e_val = ws.cell(row=r, column=COL_E).value
        f = cell_val(ws, r, COL_F)
        k = cell_val(ws, r, COL_K)
        m = cell_val(ws, r, COL_M)
        s = cell_val(ws, r, COL_S)
        line = f"행{r}: B={b} C={c} D={d_val} E={e_val} F={f} K={k} M={m} S={s}"
        sample_lines.append(line)
        print(line)
    OUTPUT_PATH.parent.joinpath("마천2구역_토지등기_명부_v3_샘플20행.txt").write_text("\n".join(sample_lines), encoding="utf-8")


if __name__ == "__main__":
    main()
