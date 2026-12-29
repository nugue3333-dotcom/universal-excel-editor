@echo off
chcp 65001 >nul
setlocal

echo ============================================================
echo   만능 엑셀 편집기 (Universal Excel Editor) 자동 설치
echo ============================================================
echo.

set "INSTALL_DIR=%LOCALAPPDATA%\UniversalExcelEditor"
set "EXE_PATH=%INSTALL_DIR%\UniversalExcelEditor.exe"
set "DOWNLOAD_URL=https://github.com/nugue3333-dotcom/universal-excel-editor/releases/latest/download/UniversalExcelEditor.exe"

if not exist "%INSTALL_DIR%" mkdir "%INSTALL_DIR%"

echo [1/3] 최신 실행파일(UniversalExcelEditor.exe)을 다운로드하는 중...
echo       다운로드 위치: %EXE_PATH%
echo.

curl.exe -L --fail --progress-bar -o "%EXE_PATH%.tmp" "%DOWNLOAD_URL%"
if errorlevel 1 (
    echo.
    echo [안내] curl 다운로드에 실패하여 PowerShell로 다시 시도합니다...
    powershell -NoProfile -ExecutionPolicy Bypass -Command "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; Invoke-WebRequest -Uri '%DOWNLOAD_URL%' -OutFile '%EXE_PATH%.tmp'"
    if errorlevel 1 (
        echo.
        echo [오류] 다운로드에 실패했습니다. 인터넷 연결을 확인한 뒤 다시 시도하거나 아래 주소에서 직접 다운로드하세요:
        echo        https://github.com/nugue3333-dotcom/universal-excel-editor/releases/latest
        pause
        exit /b 1
    )
)

move /y "%EXE_PATH%.tmp" "%EXE_PATH%" >nul

echo.
echo [2/3] 바탕화면 및 시작 메뉴 바로가기를 생성하는 중...
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$ws = New-Object -ComObject WScript.Shell; " ^
  "$desktop = [Environment]::GetFolderPath('Desktop'); " ^
  "$s1 = $ws.CreateShortcut((Join-Path $desktop '만능 엑셀 편집기.lnk')); " ^
  "$s1.TargetPath = '%EXE_PATH%'; $s1.WorkingDirectory = '%INSTALL_DIR%'; $s1.Save(); " ^
  "$startMenu = Join-Path ([Environment]::GetFolderPath('Programs')) '만능 엑셀 편집기.lnk'; " ^
  "$s2 = $ws.CreateShortcut($startMenu); " ^
  "$s2.TargetPath = '%EXE_PATH%'; $s2.WorkingDirectory = '%INSTALL_DIR%'; $s2.Save();"

echo.
echo [3/3] 설치 완료! 만능 엑셀 편집기를 실행합니다...
start "" "%EXE_PATH%"
exit /b 0
