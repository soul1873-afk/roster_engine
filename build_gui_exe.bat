@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

echo === 등기부 명부 엔진 — GUI exe 빌드 ===
echo 현재 폴더: %CD%
echo.

REM 아이콘 생성 (Pillow 있으면 app.ico 생성)
if not exist "app.ico" (
    echo 아이콘 생성 시도 중...
    pip install Pillow -q 2>nul
    python make_icon.py 2>nul
    if not exist "app.ico" echo app.ico 없음 — 기본 아이콘으로 빌드합니다.
) else (
    echo app.ico 사용
)

echo pyinstaller 확인 중...
pip install pyinstaller -q
if errorlevel 1 (
    echo [오류] pyinstaller 설치 실패. pip install pyinstaller 를 수동 실행해 보세요.
    pause
    exit /b 1
)

set ICON_OPT=
if exist "app.ico" set ICON_OPT=--icon=app.ico

set VERSION_OPT=
if exist "version_info.txt" set VERSION_OPT=--version-file=version_info.txt

echo.
echo 빌드 중... (1~2분 걸릴 수 있습니다)
echo.
pyinstaller --onefile --name 등기부명부엔진 --windowed --clean %ICON_OPT% %VERSION_OPT% gui_main.py
if errorlevel 1 (
    echo.
    echo [오류] 빌드 실패. 위의 빨간색/오류 메시지를 확인하세요.
    pause
    exit /b 1
)

REM 사용법.txt를 dist에 복사
if exist "사용법.txt" (
    copy /Y "사용법.txt" "dist\사용법.txt" >nul
    echo 사용법.txt 복사됨
)

echo.
echo ========== 빌드 완료 ==========
echo 생성된 파일: %CD%\dist\등기부명부엔진.exe
echo.
echo dist 폴더에 config, out 폴더를 두고 위 exe를 실행하세요.
echo.
start "" "%CD%\dist"
echo dist 폴더를 열었습니다. 등기부명부엔진.exe 를 더블클릭해 실행하세요.
echo.
pause
