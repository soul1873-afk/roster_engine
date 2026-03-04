@echo off
setlocal
REM 이 배치 파일이 있는 폴더를 기준으로 이동
cd /d "%~dp0"

echo === PyInstaller로 실행 파일 빌드 ===
echo (최초 1회는 pyinstaller 설치에 시간이 걸릴 수 있습니다)
echo.

pip install pyinstaller
if errorlevel 1 (
    echo pyinstaller 설치에 실패했습니다.
    pause
    goto :eof
)

pyinstaller --onefile --name roster_engine main.py
if errorlevel 1 (
    echo 빌드 실패.
    pause
    goto :eof
)

echo.
echo 빌드 완료: dist\roster_engine.exe
echo 이 실행 파일을 다른 PC로 복사할 때는 config/, data/, out/ 폴더도 함께 가져가야 합니다.
pause

