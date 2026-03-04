# 등기부 명부 엔진 (Roster Engine)

등기부등본 PDF를 파싱해 토지등소유자 명부 엑셀을 만드는 프로그램입니다.

## 빠른 실행

- **GUI**: `python gui_main.py` 또는 `등기부명부엔진.exe` (빌드 후)
- **콘솔**: `python main.py "PDF폴더경로"`
- **빌드**: `build_gui_exe.bat` 실행 → `dist\등기부명부엔진.exe` 생성

## 집에서 이어서 작업하기

```bash
git clone https://github.com/본인아이디/저장소이름.git
cd 저장소이름
pip install -r requirements.txt
# data/등기부등본 pdf/ 폴더는 용량이 커서 포함되지 않습니다. 필요 시 따로 복사하세요.
python gui_main.py
```

## 상세 설계

- [DESIGN.md](DESIGN.md) — 엔진 구조, 규칙, 데이터 모델 요약
- [사용법.txt](사용법.txt) — 실행 방법 안내

## 주의

- `config/rules.yaml`에 카카오 API 키가 들어갈 수 있습니다. **공개 저장소**로 올릴 경우 키를 비우거나 환경 변수로 옮기세요.
