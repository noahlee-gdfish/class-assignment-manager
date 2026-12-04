@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

set "APP_NAME=학급반편성매니저"
set "ENTRY_SCRIPT=반배치.py"
set "VERSION_FILE=.\VERSION.txt"
set "DIST_DIR=.\dist\%APP_NAME%"
set "RELEASE_DIR=.\release"

set "RAW_VER="
if exist "%VERSION_FILE%" (
    for /f "usebackq delims=" %%A in ("%VERSION_FILE%") do (
        if not defined RAW_VER set "RAW_VER=%%A"
    )
)

if defined RAW_VER (
    for /f "tokens=1 delims=#" %%C in ("!RAW_VER!") do set "RAW_VER=%%C"
    set "RAW_VER=!RAW_VER:"=!"
    set "RAW_VER=!RAW_VER:'=!"
    set "RAW_VER=!RAW_VER: =!"
    set "RAW_VER=!RAW_VER:	=!"
    set "VER_TAG=!RAW_VER:.=_!"
    if not "!VER_TAG!"=="" if /i not "!VER_TAG:~0,1!"=="v" set "VER_TAG=v!VER_TAG!"
)

if defined VER_TAG (
    set "ZIP_PATH=%RELEASE_DIR%\%APP_NAME%_!VER_TAG!.zip"
) else (
    echo [안내] %VERSION_FILE% 에서 유효한 버전을 찾지 못해 버전명 없이 압축합니다.
    set "ZIP_PATH=%RELEASE_DIR%\%APP_NAME%.zip"
)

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

copy /Y ".\VERSION.txt" "%DIST_DIR%\" >nul
if errorlevel 1 goto :copy_fail

copy /Y ".\RELEASE_NOTE.txt" "%DIST_DIR%\" >nul
if errorlevel 1 goto :copy_fail

copy /Y ".\TEMPLATE.hwpx" "%DIST_DIR%\" >nul
if errorlevel 1 goto :copy_fail

if not exist "%RELEASE_DIR%" mkdir "%RELEASE_DIR%"

echo [%APP_NAME%] ZIP 압축 중 (!ZIP_PATH!)...
if exist "!ZIP_PATH!" del /F /Q "!ZIP_PATH!"

powershell -NoProfile -Command "Compress-Archive -Path '%DIST_DIR%' -DestinationPath '!ZIP_PATH!' -Force"
if errorlevel 1 (
    echo [오류] ZIP 압축 중 문제가 발생했습니다.
    pause
    exit /b 1
)

echo [완료] 빌드 및 압축이 끝났습니다.
echo        빌드 폴더: %DIST_DIR%
echo        배포 압축: !ZIP_PATH!
pause
exit /b 0

:copy_fail
echo [오류] 파일 복사 중 문제가 발생했습니다. 원본 파일 존재 여부를 확인해 주세요.
pause
exit /b 1