@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

set "APP_NAME=학급반편성매니저"
set "ENTRY_SCRIPT=main.py"
set "DIST_DIR=.\dist\%APP_NAME%"
set "RELEASE_DIR=.\release"

set "RAW_VER="
if exist "%ENTRY_SCRIPT%" (
    for /f "usebackq tokens=1,* delims==" %%A in (`findstr /r /c:"^[ ]*VERSION[ ]*=" "%ENTRY_SCRIPT%"`) do (
        set "RAW_VER=%%B"
    )
)

if defined RAW_VER (
    for /f "tokens=1 delims=#" %%C in ("!RAW_VER!") do set "RAW_VER=%%C"
    set "RAW_VER=!RAW_VER:"=!"
    set "RAW_VER=!RAW_VER:'=!"
    set "RAW_VER=!RAW_VER: =!"
)

if defined RAW_VER (
    echo [현재 버전] !RAW_VER!
) else (
    echo [현재 버전] 확인 불가
)

set "NEW_VER="
set /p "NEW_VER=새 버전명을 입력하세요 (그냥 Enter 시 현재 버전 유지): "

if not "!NEW_VER!"=="" (
    set "CLEAN_NEW=!NEW_VER:"=!"
    set "CLEAN_NEW=!CLEAN_NEW:'=!"
    set "CLEAN_NEW=!CLEAN_NEW: =!"
    if not "!CLEAN_NEW!"=="" (
        powershell -NoProfile -Command "$p = '%ENTRY_SCRIPT%'; $v = '!CLEAN_NEW!'; $lines = Get-Content -LiteralPath $p -Encoding UTF8; $updated = $false; $out = foreach ($line in $lines) { if (-not $updated -and $line -match '^[ \t]*VERSION[ \t]*=') { 'VERSION = \"' + $v + '\"'; $updated = $true } else { $line } }; if (-not $updated) { $out = @('VERSION = \"' + $v + '\"') + $out }; [System.IO.File]::WriteAllLines((Resolve-Path $p).Path, $out, [System.Text.UTF8Encoding]::new($false))"
        if errorlevel 1 (
            echo [오류] %ENTRY_SCRIPT% 의 VERSION 업데이트에 실패했습니다.
            pause
            exit /b 1
        )
        set "RAW_VER=!CLEAN_NEW!"
        echo [정보] %ENTRY_SCRIPT% 의 VERSION 이 !RAW_VER! 으로 업데이트되었습니다.
    )
) else (
    echo [정보] %ENTRY_SCRIPT% 의 VERSION 을 변경하지 않고 유지합니다.
)

set "VER_TAG="
if defined RAW_VER (
    set "VER_TAG=!RAW_VER:.=_!"
    if not "!VER_TAG!"=="" if /i not "!VER_TAG:~0,1!"=="v" set "VER_TAG=v!VER_TAG!"
)

if defined VER_TAG (
    set "ZIP_PATH=%RELEASE_DIR%\%APP_NAME%_!VER_TAG!.zip"
) else (
    echo [안내] %ENTRY_SCRIPT% 에서 유효한 VERSION 변수를 찾지 못해 버전명 없이 압축합니다.
    set "ZIP_PATH=%RELEASE_DIR%\%APP_NAME%.zip"
)

echo [%APP_NAME%] PyInstaller 빌드 시작...
python -m PyInstaller --noconfirm --onedir --windowed --name "%APP_NAME%" ^
    --add-data "TEMPLATE.hwpx;." ^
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

copy /Y ".\TEMPLATE.hwpx" "%DIST_DIR%\" >nul
if errorlevel 1 goto :copy_fail

if not exist "%RELEASE_DIR%" mkdir "%RELEASE_DIR%"

echo [%APP_NAME%] 기존 ZIP 파일 정리 중 (%RELEASE_DIR%)...
del /F /Q "%RELEASE_DIR%\*.zip" >nul 2>&1

echo [%APP_NAME%] ZIP 압축 중 (!ZIP_PATH!)...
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