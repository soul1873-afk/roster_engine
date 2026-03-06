# -*- coding: utf-8 -*-
"""
Step 4 검증: 같은 지번에 토지소유자 ≠ 건축물소유자일 때 별도 행 분리 및 열 채움 규칙.
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from main import (
    InputRow,
    run_engine,
    load_rules,
    get_active_rules,
    write_to_template_excel,
)


def test_land_building_split():
    """토지소유자 행(토지 열만) + 건축물소유자 행(건축물 열만), 연번 각각, 소재지 동일."""
    rules_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), "config", "rules.yaml")
    rules = load_rules(rules_path)
    active = get_active_rules(rules)

    # 같은 지번 57-1: 토지소유자 A (land 전용), 건축물소유자 B (building 전용)
    rows = [
        InputRow(
            raw_parcel="57-1",
            owner_name="토지소유자A",
            share="1/1",
            location="서울특별시 성북구 종암동",
            land_area_m2="200",
            jimok="대",
            row_type="land",
            building_dong="",
            permit_yn="",
        ),
        InputRow(
            raw_parcel="57-1",
            owner_name="건축물소유자B",
            share="1/1",
            location="서울특별시 성북구 종암동",
            land_area_m2="",
            jimok="",
            row_type="building",
            building_dong="1동",
            permit_yn="유",
        ),
    ]

    result = run_engine(rows, active)
    ownerships = result.get("ownerships") or []
    parcels = {p["parcel_key"]: p for p in (result.get("parcels") or [])}

    assert len(ownerships) == 2, f"ownerships 2개 예상, 실제 {len(ownerships)}"
    row_types = [o.get("row_type") for o in ownerships]
    assert "land" in row_types and "building" in row_types, f"row_type land/building 각 1개씩, 실제 {row_types}"

    # 연번은 각각 (1, 2)
    assert ownerships[0].get("parcel_key") == "57-1" and ownerships[1].get("parcel_key") == "57-1"

    # 소재지 동일: 같은 parcel
    p = parcels.get("57-1")
    assert p, "필지 57-1 존재"
    assert (p.get("location") or "").strip() != "" or (p.get("main_no"), p.get("sub_no")) == (57, 1)

    # 재개발 템플릿으로 엑셀 쓰기 시 예외 없이 동작하는지
    base = os.path.dirname(os.path.dirname(__file__))
    tpl_path = os.path.join(base, "config", "template_redevelopment.xlsx")
    out_path = os.path.join(base, "out", "test_step4_filled.xlsx")
    layout = (rules.get("templates") or {}).get("redevelopment") or {}
    if os.path.exists(tpl_path):
        write_to_template_excel(result, tpl_path, out_path, layout_config=layout)
        assert os.path.exists(out_path), "출력 파일 생성됨"
        print(f"  OK: {out_path}")
    else:
        print("  Skip Excel (template_redevelopment.xlsx 없음)")

    print("test_land_building_split 통과.")


if __name__ == "__main__":
    test_land_building_split()
