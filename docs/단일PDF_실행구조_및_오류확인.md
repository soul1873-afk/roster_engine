# 단일 PDF 실행 구조 정리 및 오류 확인 포인트

## 1. 단일 PDF 실행 방식 (선택 사항 반영)

- **기본**: 재건축 템플릿  
  `python main.py "경로/파일.pdf"`  
  → `config/template.xlsx` 사용, 출력 `out/filled.xlsx`

- **재개발 선택**: 두 번째 인자에 `redevelopment`  
  `python main.py "경로/파일.pdf" redevelopment`  
  → `config/template_redevelopment.xlsx` 사용, 출력 `out/filled_redevelopment.xlsx`

---

## 2. 방금 실행한 흐름 (재개발 템플릿으로 단일 PDF)

실행 예:  
`python main.py "data/새 폴더/종암9구역-복사.pdf" redevelopment`

### 2.1 단계별 구조

```
① 인자 해석
   - arg = PDF 경로
   - template_key = "redevelopment" (두 번째 인자로 지정)
   - rules.yaml → templates.redevelopment → template_redevelopment.xlsx, filled_redevelopment.xlsx

② PDF 텍스트 추출
   - PyMuPDF(fitz) 우선 → 실패 시 pypdf
   - 경고 "Advanced encoding /KSC-EUC-..." 는 한글 폰트 관련, 동작에는 영향 없음

③ 4종 블록 분리 (_find_blocks_by_keywords)
   - "토지 대 장" … → 토지대장 블록
   - "건축물 대 장" … → 건축물대장 블록
   - "[토지]" + "등기사항 전부" … → 토지등기 블록
   - "[건물]" + "등기사항 전부" … → 건축물등기 블록

④ 블록별 파싱
   - 토지대장   → 지번, 소재지(location), 지목(jimok), 공부면적(land_area_m2)
   - 건축물대장 → 지번, 동수(building_dong), 허가유무(permit_yn)
   - 토지등기   → 지번별 소유자(owner_name), 지분(share), 주소(address), 소유면적(owner_land_area)
                 ※ 1순위: 권리자 및 기타사항(소유자 국, 등 기 목 적 등), 없으면 명의인 표시, 없으면 "단독소유" 후 요약 보강
   - 건축물등기 → 지번별 건축물 소유자, 지분, 주소

⑤ 지번 기준 merge (_merge_four_blocks_to_rows)
   - 같은 지번(예: 57-1)에 대해 토지대장·건축물대장·토지등기·건축물등기 결과 합침
   - 소유자별로 행 분리 (한 필지에 소유자 2명이면 2행)

⑥ InputRow 변환 (_convert_four_blocks_to_input_rows)
   - 토지 소유자 ≠ 건축물 소유자 → row_type=land 행 + row_type=building 행 각각 생성
   - 같거나 건축물만 없음 → row_type=both 한 행
   - raw_parcel, owner_name, share, address, location, land_area_m2, jimok, owner_land_area, building_dong, permit_yn 등 설정

⑦ 엔진 (run_engine)
   - InputRow → Parcel(지번, 소재지, 면적, 지목 등), Owner(이름, 주소), Ownership(필지-소유자-지분, row_type, building_dong, permit_yn)
   - 지분 파싱 실패 시 해당 행은 ownership에서 제외 → issues 에 SHARE_PARSE_FAIL
   - 연번(tosu_main_cell, tosu_dash_cell, tosu_sub_cell) 부여

⑧ 엑셀 출력 (write_to_template_excel, layout_config=재개발)
   - result["ownerships"], parcels, owners 기준으로
   - rules.yaml redevelopment.columns 에 따라 각 셀에 값 채움
   - 저장: out/filled_redevelopment.xlsx
```

### 2.2 출력 통계 의미 (예: input_rows 174, parcels 154, owners 15, ownerships 159, issues 2)

- **input_rows 174**: PDF에서 나온 원본 행 수(소유자별·필지별 분리 후).
- **parcels 154**: 서로 다른 지번(필지) 수.
- **owners 15**: 서로 다른 소유자(이름 기준) 수.
- **ownerships 159**: 엑셀에 찍힌 “필지–소유자” 행 수 (한 필지에 공유자 2명이면 2줄).
- **issues 2**: 엔진이 기록한 이슈 개수(예: 지분 파싱 실패, 소유자명 없음 등).

---

## 3. 오류 확인이 필요한 구간 (체크리스트)

아래 순서대로 보면 “어디에서” 잘못됐는지 좁히기 쉽습니다.

### 3.1 PDF → 블록 분리

- **증상**: 행이 0건이거나 극히 적음.
- **확인**: 해당 PDF에 다음 키워드가 실제로 있는지.
  - 토지대장: `토지`, `대`, `장`
  - 토지등기: `토지`, `등기사항`, `전부`
  - 건축물대장/건축물등기: `건축물`, `건물`, `등기사항`
- **조치**: PDF가 스캔본이면 OCR 품질, 띄어쓰기/줄바꿈이 파서 패턴과 맞는지 확인. 필요 시 `data/pdf_sample_text.txt`처럼 텍스트 뽑아서 블록 구간이 어떻게 잡히는지 확인.

### 3.2 토지등기 블록 → 소유자(owner_name)

- **증상**: F열에 "단독소유"만 나오거나, 엉뚱한 문구가 이름으로 들어감.
- **확인**:
  - 등기사항 전부 본문에 **권리자 및 기타사항** 구간이 있는지.
  - 그 안에 "소유자 국", "등 기 목 적", "순위 번 호" 다음에 **실제 소유자 이름**이 오는지.
  - 명의인 표시에는 "기록사항 없음"만 있고 이름이 없을 수 있음 → 그럴 때 권리자 및 기타사항에서만 이름을 써야 함.
- **코드 위치**: `parse_deed_pdf.py` → `_parse_block_land_deed` (권리자 패턴 name_r, name_r2, name_r3 → 명의인 표시 패턴 → 단독소유 → merge 시 요약 보강).
- **조치**: PDF 텍스트에서 "권리자 및 기타사항" ~ "소유자" 주변 한 줄을 복사해, 정규식이 그 한 줄을 잡을 수 있는지 확인. OCR 오타(띄어쓰기, 비슷한 글자) 있으면 패턴 완화 또는 전처리 검토.

### 3.3 지분(share) 파싱

- **증상**: issues 에 `SHARE_PARSE_FAIL` 있음. 해당 행은 ownerships에서 빠져 엑셀 행 수가 줄어듦.
- **확인**: 원본 PDF/행에서 지분이 "1/2", "2분의 1", "1/1" 등 지원 형식인지.
- **코드 위치**: `main.py` → `run_engine` 내 `parse_share`, 실패 시 `continue`로 ownership 미생성.
- **조치**: `result["issues"]`(또는 result.json 의 issues)에서 메시지와 context 확인. 지분 표기 형식 추가 또는 정규식 보완.

### 3.4 토지대장 → 지목(jimok), 공부면적(land_area_m2)

- **증상**: O열(지목), P열(공부면적)이 비어 있음.
- **확인**:
  - 토지대장 블록이 실제로 잡혔는지.
  - 지목: 대·전·답·임야 등 키워드가 블록 텍스트에 있는지.
  - 면적: `숫자 + ㎡` 형태가 있는지.
- **코드 위치**: `_parse_block_land_register`, `_extract_jimok_from_block`.
- **조치**: 토지대장만 따로 텍스트 뽑아서 지번·지목·면적 패턴이 매칭되는지 확인.

### 3.5 건축물대장 → 동수(building_dong), 허가유무(permit_yn)

- **증상**: T열(동수), U열(허가유무)이 비어 있음.
- **확인**: 건축물대장 블록 존재 여부, "제 n 동", "허가"/"무허가"/"준공" 등 문구 존재 여부.
- **코드 위치**: `_parse_block_building_register`.
- **조치**: 건축물대장 블록 텍스트에서 지번·동·허가 문구 확인.

### 3.6 Merge 시 지번 불일치

- **증상**: 같은 필지인데 토지등기와 토지대장이 다른 지번으로 인식되거나, 행이 갈라짐.
- **확인**: 토지대장/토지등기/건축물대장에서 추출한 지번 형식이 동일한지(예: `57-1` vs `57 - 1`). 공백·하이픈 정규화 여부.
- **코드 위치**: `_merge_four_blocks_to_rows` (키는 `raw_parcel` 문자열).

### 3.7 엑셀 열 매핑(재개발)

- **증상**: 데이터는 있는데 특정 열만 비어 있음.
- **확인**: `config/rules.yaml` → `templates.redevelopment.columns` 와 `write_to_template_excel` 의 row_data 필드명이 일치하는지.
  - 예: K=parcel_main_no, M=parcel_sub_no, N=owner_land_area, O=jimok, P=unit_land_area, T=building_dong, U=permit_yn.
- **코드 위치**: `main.py` → `write_to_template_excel`, row_data 딕셔너리와 columns_map.

### 3.8 소유면적(owner_land_area) / 공부면적(unit_land_area)

- **증상**: N열(소유면적), P열(공부면적)이 0이거나 비정상.
- **확인**:
  - 토지등기 블록에서 소유면적(owner_land_area)을 ㎡ 패턴으로 추출하는지.
  - merge 후 필지별 land_area_m2(공부면적)가 토지대장/토지등기에서 넘어오는지.
- **코드 위치**: `_parse_block_land_deed` (owner_land_area), `write_to_template_excel` (지분 반영 계산 또는 파서 값 사용).

---

## 4. 빠르게 확인하는 방법

1. **result.json**  
   `out/result.json` 에서 `parcels`, `owners`, `ownerships`, `issues` 를 연다.  
   - issues 에서 code, message, context 로 **어떤 행/필지/소유자**에서 문제인지 확인.
2. **중간 텍스트**  
   PDF에서 추출한 전체 텍스트를 `data/pdf_sample_text.txt` 처럼 저장해 두고,  
   "권리자 및 기타사항", "소유자 국", "토지 대 장", "등기사항 전부" 등이 어떻게 나오는지 검색.
3. **엑셀과 대조**  
   한두 필지만 골라서,  
   - 원본 PDF의 지번·소유자·지목·면적·동수·허가유무와  
   - filled_redevelopment.xlsx 의 해당 행(B~U)을 비교.

이렇게 하면 “블록 분리 → 소유자 추출 → 지분 파싱 → merge → 엔진 → 엑셀 매핑” 중 **어느 단계에서 오류가 나는지** 구체적으로 좁힐 수 있습니다.
