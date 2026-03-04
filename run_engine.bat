@echo off
setlocal
REM 이 배치 파일이 있는 폴더를 기준으로 이동
cd /d "%~dp0"

echo === 등기부 로스터 엔진 실행 ===
echo PDF 폴더: "%~dp0data\등기부등본 pdf"
echo.

python -u main.py "%~dp0data\등기부등본 pdf"

echo.
echo 작업이 완료되었습니다. (out\filled.xlsx, out\result.json 확인)
pause

