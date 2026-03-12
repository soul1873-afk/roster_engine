# 단일 PDF 파일 구조 분석 — 작동 흐름 및 열(컬럼) 매핑

## 1. PDF 내부 구조 (예: 등기사항 전부증명서)

하나의 PDF에는 보통 **4종 블록**이 텍스트로 들어 있습니다. 키워드로 구간을 나눕니다.

| 블록 이름     | 찾는 키워드 예시              | 추출 목적 |
|-------------|------------------------------|------------|
| **토지대장** | `토지 대 장` / `토지대장`     | 지번, 지목, 공부면적(㎡), 소재지 |
| **건축물대장** | `건축물 대 장` / `건축물대장` | 동수(제n동), 허가유무 |
| **토지등기** | `[토지]` + `등기사항 전부`    | 토지 소유자, 지분, 소유면적, 주소 (권리자 및 기타사항 / 명의인 표시) |
| **건축물등기** | `[건물]` + `등기사항 전부`   | 건축물 소유자, 지분, 주소 |

- **토지등기** 블록 안에서 다시 `등기사항 전부`로 잘라서, **필지별**로 `[토지] 본번-부번`, 소유자, 지분, 소유면적을 뽑습니다.
- **지번**은 `57-1`, `125-3` 같은 형태(본번-부번)로 통일해, 4개 블록을 **지번 기준으로 merge**합니다.

---

## 2. 전체 실행 흐름 (단일 PDF 한 건)

```
[PDF 파일]
    ↓
① 텍스트 추출 (PyMuPDF/fitz 우선, 실패 시 pypdf)
    ↓
② _find_blocks_by_keywords(text) → 4종 블록 문자열
    ↓
③ 블록별 파서
   - 토지대장   → _parse_block_land_register   → 지번, location, jimok, land_area_m2
   - 건축물대장 → _parse_block_building_register → 지번, building_dong, permit_yn
   - 토지등기   → _parse_block_land_deed       → 지번별 소유자, share, address, owner_land_area
   - 건축물등기 → _parse_block_building_deed   → 지번별 건축물 소유자, building_share, building_address
    ↓
④ _merge_four_blocks_to_rows(토지대장, 건축물대장, 토지등기, 건축물등기)
   - 지번(raw_parcel) 기준으로 한 행에: location, jimok, land_area_m2, building_dong, permit_yn,
     land_owners[], building_owners[] 합침
   - 소유자별로 행을 펼침 (한 필지에 소유자 2명이면 2행)
    ↓
⑤ _convert_four_blocks_to_input_rows(raw_rows)
   - 토지 소유자 ≠ 건축물 소유자면: 토지 전용 행(row_type=land) + 건축물 전용 행(row_type=building) 분리
   - 같거나 건축물 소유자 없으면: row_type=both 한 행
   - raw → InputRow (raw_parcel, owner_name, share, address, location, land_area_m2, jimok, owner_land_area, building_dong, permit_yn, row_type 등)
    ↓
⑥ run_engine(rows)
   - InputRow → Parcel(지번, 소재지, 면적, 지목 등), Owner(이름, 주소 등), Ownership(필지-소유자-지분, row_type, building_dong, permit_yn)
   - 연번(tosu_main_cell, tosu_dash_cell, tosu_sub_cell) 부여
    ↓
⑦ write_to_template_excel(result, template_path, out_path)
   - result["ownerships"], result["parcels"], result["owners"] 를 사용
   - rules.yaml 의 templates.xxx.columns 에 따라 **어느 열에 어떤 필드**를 쓸지 결정
    ↓
[filled.xlsx / filled_redevelopment.xlsx]
```

---

## 3. 블록별 파서 → 나오는 데이터 (필드)

### 3.1 토지대장 `_parse_block_land_register(block)`

| 출력 필드        | 의미       | 비고 |
|------------------|------------|------|
| raw_parcel       | 지번       | "57-1" 형태 |
| location         | 소재지     | 시·구·동 등 |
| jimok            | 지목       | 대, 전, 답, 임야 등 (패턴 매칭) |
| land_area_m2     | 공부면적(㎡) | 숫자+㎡ 패턴 |

### 3.2 건축물대장 `_parse_block_building_register(block)`

| 출력 필드     | 의미     | 비고 |
|---------------|----------|------|
| raw_parcel    | 지번     | 토지대장과 동일 지번으로 merge |
| building_dong | 동수     | "1동", "2동" 등 |
| permit_yn     | 허가유무 | "유" / "무" |

### 3.3 토지등기 `_parse_block_land_deed(block)`

블록을 `등기사항 전부`로 잘라서, 각 조각에서:

| 출력 필드       | 의미         | 비고 |
|-----------------|--------------|------|
| raw_parcel      | 지번         | [토지] 본번-부번 |
| location        | 소재지       | |
| owner_name      | 소유자 성명  | 1순위: 권리자 및 기타사항(소유자 국, 등 기 목 적, 순위 번 호), 2순위: 명의인 표시, 없으면 "단독소유" |
| share           | 지분         | "1/1", "1/2" 등 |
| address         | 주소         | |
| owner_land_area | 소유면적(㎡) | 해당 등기 블록 내 ㎡ 숫자 |

### 3.4 건축물등기 `_parse_block_building_deed(block)`

| 출력 필드           | 의미           | 비고 |
|---------------------|----------------|------|
| raw_parcel          | 지번           | [건물] 본번-부번 |
| building_owner_name | 건축물 소유자  | |
| building_share      | 지분           | |
| building_address    | 주소           | |

---

## 4. Merge 후 한 행(raw row) 구조

`_merge_four_blocks_to_rows` 이후, **소유자별로 펼친 한 행**은 대략 다음과 같습니다.

- raw_parcel, location, jimok, land_area_m2, building_dong, permit_yn  
- land_owners: [{ owner_name, share, address, owner_land_area }, …]  
- building_owners: [{ building_owner_name, building_share, building_address }, …]  

이걸 `_convert_four_blocks_to_input_rows`에서 **InputRow**로 바꿀 때:

- 토지 소유자만 있는 행: owner_name, share, address, location, land_area_m2, owner_land_area(토지등기에서 온 값), jimok, row_type=land 또는 both
- 건축물만 있는 행: building_owner_name → owner_name, building_dong, permit_yn, row_type=building

---

## 5. 엔진 출력(result) → 엑셀 열 매핑

`write_to_template_excel`은 **rules.yaml 의 templates** 에서 `columns` 를 읽어, **열 문자 → 데이터 필드** 매핑을 합니다.

### 5.1 단일 PDF 실행 시 사용하는 템플릿 (현재 코드)

- **단일 PDF** 한 건 실행 시: `config/template.xlsx` → 출력 `out/filled.xlsx`
- 즉 **재건축(reconstruction)** 템플릿을 사용합니다. (재개발이 아님)

**재건축(template.xlsx) columns (rules.yaml reconstruction):**

| 열 | 필드명            | 데이터 출처 / 의미 |
|----|--------------------|---------------------|
| B  | idx                 | 연번 (1, 2, 3, …) |
| C  | tosu_main_cell      | 본번(연번) 셀 |
| D  | tosu_dash_cell      | "-" |
| E  | tosu_sub_cell       | 부번 (공유 시 1, 2, …) |
| F  | owner_name          | 소유자 성명 (권리자 및 기타사항 등에서 파싱) |
| G  | dob                 | 생년월일 (PDF에서 거의 미추출 → 빈칸) |
| H  | postcode            | 우편번호 (주소로 API 조회, 50행 초과 시 생략) |
| I  | address             | 주소 |
| K  | building_num        | 동 번호 (재건축용, 토지만 있으면 빈칸) |
| L  | unit_num            | 호 번호 (재건축용, 토지만 있으면 빈칸) |
| M  | unit_land_area      | 단위(호) 대지면적 (재건축 대지권비율 계산, 토지 PDF는 필지당 첫 행에 공부면적) |
| N  | ""                  | 빈칸 |
| O  | owner_land_area     | 소유면적 (지분 반영 계산 또는 파서의 owner_land_area) |
| P  | is_shared           | 공유여부 "유" → "○" 등 |

**토지 등기 PDF만 넣었을 때:**  
K(동), L(호)는 비고, M/N/O는 공부·소유면적 등으로 채워지고, F=소유자, I=주소 등은 파서/merge 결과가 그대로 나옵니다.

### 5.2 재개발 템플릿 (폴더 모드에서 redevelopment 선택 시)

`template_redevelopment.xlsx` → `filled_redevelopment.xlsx` 인 경우:

| 열 | 필드명            | 의미 |
|----|--------------------|------|
| B  | idx                 | 연번 |
| C  | tosu_main_cell      | 본번 |
| D  | tosu_dash_cell      | "-" |
| E  | tosu_sub_cell       | 부번 |
| F  | owner_name          | 소유자 |
| G  | dob                 | 생년월일 |
| H  | postcode            | 우편번호 |
| I  | address             | 주소 |
| K  | parcel_main_no      | 지번 본번(숫자) |
| L  | "-"                 | 고정 "-" |
| M  | parcel_sub_no       | 지번 부번 |
| N  | owner_land_area     | 소유면적 |
| O  | jimok               | 지목 |
| P  | unit_land_area      | 공부면적 |
| T  | building_dong       | 동수 |
| U  | permit_yn           | 허가유무 |

단일 PDF를 **재건축 템플릿**으로만 쓰고 있기 때문에, **지번 3칸(K/L/M), 지목(O), 공부면적(P), 동수(T), 허가유무(U)** 같은 재개발 전용 열은 **단일 PDF 실행 시에는 채워지지 않습니다.**  
재개발 형식으로 쓰려면 폴더 모드에서 재개발 템플릿을 선택하거나, 단일 PDF도 재개발 템플릿을 쓰도록 코드를 바꿔야 합니다.

---

## 6. 요약: “어디서 → 어느 열에 무엇이 나가는지”

| 데이터 의미     | PDF 출처              | 파서/merge 필드        | 재건축 열 | 재개발 열 |
|----------------|------------------------|-------------------------|-----------|-----------|
| 연번           | -                      | 엔진 부여 (tosu_main 등) | B, C, D, E | B, C, D, E |
| 소유자         | 토지등기(권리자 및 기타사항 등) | owner_name              | F         | F         |
| 생년월일       | (미추출)               | dob                     | G         | G         |
| 우편번호       | (주소 API)             | postcode                | H         | H         |
| 주소           | 토지등기/건축물등기    | address                 | I         | I         |
| 동/호          | 집합건물 등기          | building, unit           | K, L      | -         |
| 지번 본번/부번 | 토지대장·토지등기      | raw_parcel → main_no, sub_no | - (연번만) | K, L, M   |
| 공부면적       | 토지대장·토지등기      | land_area_m2             | M(첫 행 등) | P         |
| 소유면적       | 토지등기(owner_land_area) / 지분 계산 | owner_land_area         | O         | N         |
| 지목           | 토지대장               | jimok                    | (재건축엔 없음) | O         |
| 공유여부       | 소유자 수              | is_shared                | P         | -         |
| 동수           | 건축물대장             | building_dong            | (재건축엔 없음) | T         |
| 허가유무       | 건축물대장             | permit_yn                | (재건축엔 없음) | U         |

---

## 7. 현재 “오류가 많은 상황”과 맞닿는 부분

1. **단일 PDF는 재건축 템플릿만 사용**  
   → 지번 3칸(K/L/M), 지목(O), 공부면적(P), 동수(T), 허가유무(U)가 재개발 양식에 맞게 나오려면, 단일 PDF도 재개발 템플릿/출력(filled_redevelopment.xlsx)을 쓰도록 하거나, 폴더 모드에서 재개발로 돌려야 함.

2. **소유자**  
   → 토지등기 블록의 **권리자 및 기타사항**에서 1순위로 추출하고, 없으면 명의인 표시, 그래도 없으면 "단독소유", 그다음 요약으로 보강. OCR/형식이 다르면 잘못 나오거나 단독소유로 나올 수 있음.

3. **지분**  
   → "1/2", "2분의 1" 등 문자열 파싱. 형식이 다르면 SHARE_PARSE_FAIL 이슈로 해당 행이 ownership에서 빠질 수 있음.

4. **면적/지목/동수/허가유무**  
   → 해당 블록(토지대장, 건축물대장)이 PDF에 없거나 키워드가 다르면 빈칸으로 나옴.

이 문서는 **단일 PDF의 구조 → 파서 → 엔진 → 어느 열에 어떤 데이터가 출력되는지**를 정리한 것입니다.  
오류를 줄이려면:  
- 사용하려는 명부가 **재건축**인지 **재개발**인지 정한 뒤,  
- 그에 맞는 템플릿(template.xlsx vs template_redevelopment.xlsx)과 열 매핑(rules.yaml)을 쓰고,  
- PDF 블록/키워드가 실제 증명서와 맞는지, 소유자 추출 패턴이 “권리자 및 기타사항”을 제대로 보는지 점검하면 됩니다.
