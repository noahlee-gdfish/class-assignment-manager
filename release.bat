@echo off
chcp 65001 >nul
setlocal

set "APP_NAME=학급반편성매니저"
set "ENTRY_SCRIPT=반배치.py"
set "DIST_DIR=.\dist\%APP_NAME%"

echo [%APP_NAME%] PyInstaller 빌드 시작...
python -m PyInstaller --noconfirm --onedir --windowed --name "%APP_NAME%" ^
    --exclude-module matplotlib ^
    --exclude-module PIL ^
    --exclude-module scipy ^
    --exclude-module numpy ^
    "%ENTRY_SCRIPT%"

if errorlevel 1 (
    echo [오류] PyInstaller 빌드에 실패했습니다.
    pause
    exit /b 1
)

if not exist "%DIST_DIR%" mkdir "%DIST_DIR%"

echo [%APP_NAME%] 부가 파일 복사 중...
copy /Y ".\학생명단양식.xlsx" "%DIST_DIR%\" >nul
if errorlevel 1 goto :copy_fail

copy /Y ".\조건양식.xlsx" "%DIST_DIR%\" >nul
if errorlevel 1 goto :copy_fail

copy /Y ".\_internal_폴더와_template_파일은_손대지_말것.txt" "%DIST_DIR%\" >nul
if errorlevel 1 goto :copy_fail

copy /Y ".\RELEASE_NOTE.txt" "%DIST_DIR%\" >nul
if errorlevel 1 goto :copy_fail

copy /Y ".\template.hwpx" "%DIST_DIR%\" >nul
if errorlevel 1 goto :copy_fail

echo [완료] 빌드가 정상적으로 끝났습니다: %DIST_DIR%
pause
exit /b 0

:copy_fail
echo [오류] 파일 복사 중 문제가 발생했습니다. 원본 파일 존재 여부를 확인해 주세요.
pause
exit /b 1