# Roster Engine — 설계·규칙·정의

> 토지등소유자 명부(로스터)를 만드는 엔진. CSV 또는 등기부 PDF를 입력으로 받아, 필지·소유자·지분을 정규화하고 엑셀 양식에 채워 넣는다.  
> IT 쪽에서 구조만 빠르게 파악할 수 있도록 요약했다.

---

## 1. 개요

| 항목 | 설명 |
|------|------|
| **목적** | 토지/집합건물의 **필지(또는 동·호)별 소유자 명부** 생성 |
| **입력** | CSV(`raw_parcel`, `owner_name`, `share` 등) 또는 **등기부등본 PDF** (단일/폴더) |
| **출력** | `result.json`, `parcel_owner_rows.csv`, **템플릿 엑셀 채움** (`filled.xlsx`) |

- **토지**: 지번(본번-부번) 기준  
- **집합건물(재건축)**: 동·호 기준 (예: 301동 102호)  
- 동일 필지·동일 소유자의 지분은 **자동 합산** 후 “한 사람 = 한 줄”로 정규화한다.

---

## 2. 프로젝트 구조

```
roster_engine/
├── main.py              # 엔진 전부: 모델, 규칙 로드, CSV 읽기, 엔진, 엑셀/JSON 출력
├── parse_deed_pdf.py    # 등기부 PDF → InputRow 리스트 (동·호, 소유자·지분, 권리내역)
├── config/
│   ├── rules.yaml       # 규칙·한도·프로필·서비스 설정
│   └── template.xlsx    # 고정 엑셀 양식 (8행부터 데이터 채움)
├── data/
│   └── sample_input.csv # 테스트용 CSV
├── out/
│   ├── result.json      # 엔진 결과 (parcels, owners, ownerships, issues, stats)
│   ├── parcel_owner_rows.csv
│   └── filled.xlsx      # 템플릿에 채운 최종 명부
└── DESIGN.md            # 이 문서
```

- **단일 진입점**: `main.py`. 인자 없으면 `data/sample_input.csv` → `out/` 출력.  
- **PDF 모드**: `python main.py <PDF파일경로>` 또는 `python main.py <PDF폴더경로>`.

---

## 3. 규칙·정의 (config/rules.yaml)

엔진 동작은 `config/rules.yaml` 한 곳에서 제어한다.

### 3.1 전역

- **default_profile**: 사용할 프로필 이름 (예: `parcel_engine_default`).
- **limits** (대용량 PDF 방지):
  - `pdf_max_size_mb`: 단일 PDF 최대 용량(MB).
  - `pdf_max_pages`: 단일 PDF 최대 쪽 수.

### 3.2 프로필 (profiles.parcel_engine_default)

| 섹션 | 키 | 의미 |
|------|----|------|
| **parcel** | sort | 필지 정렬 기준 (예: main_no, sub_no). |
| | display.hide_sub_if_zero | 부번 0이면 "227"만 표시 (227-0 대신). |
| **owner** | corp_keywords | 법인으로 분류할 키워드 (주식회사, (주), ㈜, 재단, 법인, 조합, 유한회사 등). |
| **share** | parse_mode | 지분 파싱 방식 (현재 "fraction_only" → "1/2" 형태만). |
| **numbering** | tosu_format | 토지등소유자 번호 본번 형식 (예: "{seq}"). |
| | dash_symbol | 본번-부번 사이 기호 (예: "-"). |
| | repeat_main_on_sub_rows | 공유 시 2행째부터 본번 반복 여부. |
| | show_dash_only_when_sub_exists | 부번이 있을 때만 "-" 표시. |
| | single_owner_sub_blank | 단독 소유자일 때 부번 칸 빈칸. |
| **output** | mode | 출력 모드 (현재 "parcel_owner_rows"). |

### 3.3 서비스

- **postcode**: 우편번호 조회.
  - `provider: "kakao"`, `kakao_rest_api_key`: 카카오 로컬 API 키 (주소 → 우편번호, H열).

---

## 4. 데이터 모델 (main.py)

### 4.1 입력: InputRow

CSV 한 행 또는 PDF에서 파싱한 “원시 행” 한 건.

| 필드 | 설명 |
|------|------|
| raw_parcel | 지번 문자열 (예: "227-1", "228"). |
| owner_name | 소유자명. |
| share | 지분 (예: "1/2"). |
| building | 재건축 시 동 (예: "301동"). |
| unit | 재건축 시 호수 (예: "102호"). |
| dob | 생년월일 (YYMMDD 등). |
| address | 주소. |
| location, land_area_m2, exclusive_area_m2, land_ratio, is_shared | 권리내역(소재지, 면적, 대지권비율, 공유여부 등). |

- **토지**: `raw_parcel`만 사용. **집합건물**: `building` + `unit` 있으면 필지 키 = `"301동 102호"` 형태.

### 4.2 핵심 도메인

- **Parcel**  
  - 필지(또는 동·호) 한 단위.  
  - `parcel_key`, `main_no`, `sub_no`, `display`, `building`, `unit`, 권리내역 등.

- **Owner**  
  - 소유자 한 명. `owner_key` = `"person:홍길동"` 또는 `"corp:주식회사 가나다"`.  
  - `name_raw`, `name_norm`, `owner_type`(person/corp/unknown), `dob`, `address`.

- **Ownership**  
  - “어느 필지 + 어느 소유자 + 지분” 한 줄.  
  - `parcel_key`, `owner_key`, `share_num`, `share_den`, `tosu_main_cell`, `tosu_dash_cell`, `tosu_sub_cell`(엑셀용).

- **Issue**  
  - 파싱/검증 이슈 (지번 파싱 실패, 지분 파싱 실패, 소유자명 비어 있음 등).  
  - code, severity, message, context.

### 4.3 엔진 결과 (result)

- **parcels**: Parcel 리스트 (정렬됨).  
- **owners**: Owner 리스트.  
- **ownerships**: Ownership 리스트 (필지·원본 순서 기준 정렬, 동일 필지·동일 소유자 지분 합산 완료).  
- **issues**: Issue 리스트.  
- **stats**: input_rows, parcels, owners, ownerships, issues 개수.

---

## 5. 엔진 흐름 (run_engine)

1. **입력 행(InputRow)** 순회.
2. **필지 식별**  
   - building+unit 있음 → 집합건물 필지(동·호).  
   - 없음 → `parse_parcel(raw_parcel)` → 본번/부번, parcel_key.
3. **소유자 식별**  
   - 이름 정규화 → `classify_owner`(person/corp/unknown) → `owner_key`.
4. **지분 파싱**  
   - "1/2" → (1, 2). 실패 시 Issue 추가, 해당 행은 ownership 생성 스킵.
5. **Ownership** 생성 및 **동일 (필지, 소유자) 지분 합산** (한 사람 한 줄).
6. **필지 정렬** 후 seq·tosu_main 부여, **소유자 부번(tosu_sub)** 및 엑셀용 셀 값(tosu_main_cell, tosu_dash_cell, tosu_sub_cell) 부여.
7. **ownerships**를 필지 정렬·원본 순서로 재정렬 후 반환.

---

## 6. 출력

### 6.1 JSON (out/result.json)

- 위의 result 구조 그대로 (parcels, owners, ownerships, issues, stats).

### 6.2 CSV (out/parcel_owner_rows.csv)

- 행 = 소유자 한 줄.  
- 컬럼: parcel_key, owner_key, tosu_main_cell, tosu_dash_cell, tosu_sub_cell, share_num, share_den.

### 6.3 템플릿 엑셀 (out/filled.xlsx)

- **데이터 시작 행**: 8행. 7행은 M7, N7, O7에만 **합계 수식** (SUM).
- **열 배치** (고정):

| 열 | 항목 | 비고 |
|----|------|------|
| B | 연번 | 1, 2, 3, … |
| C | 본번 | 토지등소유자번호 본번 |
| D | "-" | 부번 구분자 |
| E | 부번 | 토지등소유자번호 부번 |
| F | 성명 | |
| G | 생년월일 | |
| H | 우편번호 | 카카오 로컬 API (rules.services.postcode) |
| I | 주소 | |
| **K** | **동** | 숫자만 (예: 301) |
| **L** | **호수** | 숫자만 (예: 102) |
| M | 공부면적 | 숫자, SUM 수식용 |
| N | 편입면적 | 빈칸 (수식만) |
| O | 소유면적 | 숫자, SUM 수식용 |
| P | 공유여부 | "○" 등 |

- J열은 사용하지 않음 (동/호는 K·L만 사용).

---

## 7. PDF 파싱 (parse_deed_pdf.py)

- **대상**: 집합건물 등기부등본 PDF.
- **한도**: `limits.pdf_max_size_mb`, `limits.pdf_max_pages` 초과 시 `DeedPdfLimitError`.
- **추출**:
  - 동·호: 헤더 "[집합건물] ... 제301동 제1층 제102호" 등에서 정규식으로 추출.
  - 소유자·지분: "주요 등기사항 요약" 소유지분현황 표 또는 갑구에서 추출.
  - 지분 "N분의 M" → "M/N" 정규화.
  - 권리내역: 소재지, 전유면적, 대지 면적, 대지권비율, 공유여부 등.
- **출력**: `InputRow` 리스트 → main에서 `run_engine`에 넘겨 동일 파이프라인으로 처리.

---

## 8. 실행 방법

```bash
# 기본 테스트 (data/sample_input.csv → out/)
python main.py

# 단일 PDF
python main.py "C:\path\to\등기부등본.pdf"

# 폴더 내 모든 PDF 한 번에 처리
python main.py "C:\path\to\pdf_folder"
```

- 템플릿이 있으면 `out/filled.xlsx`에 K열=동, L열=호수 포함해 채워 넣는다.  
- 규칙·한도·열 배치 등은 모두 위 내용과 `config/rules.yaml`에 정의되어 있으므로, 이 문서와 `rules.yaml`만 보면 설계와 정의를 파악할 수 있다.
