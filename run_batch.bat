@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  py -3.13 -m venv .venv
  if errorlevel 1 (
    echo Python 3.13을 찾지 못했습니다. Python을 설치하고 PATH 설정을 확인하세요.
    pause
    exit /b 1
  )
)
".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
  echo 라이브러리 설치에 실패했습니다.
  pause
  exit /b 1
)
".venv\Scripts\python.exe" batch.py
echo.
pause
endlocal
