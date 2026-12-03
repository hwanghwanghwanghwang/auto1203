@echo off
setlocal
cd /d "%~dp0"
set "PYTHON_CMD="
where py >nul 2>nul
if not errorlevel 1 set "PYTHON_CMD=py -3.13"
if not defined PYTHON_CMD (
  where python >nul 2>nul
  if not errorlevel 1 set "PYTHON_CMD=python"
)
if not defined PYTHON_CMD if exist "%LocalAppData%\Programs\Python\Python313\python.exe" set "PYTHON_CMD="%LocalAppData%\Programs\Python\Python313\python.exe""
if not exist ".venv\Scripts\python.exe" (
  if not defined PYTHON_CMD (
    echo Python 3.13을 찾지 못했습니다. Python을 설치하고 PATH 설정을 확인하세요.
    pause
    exit /b 1
  )
  %PYTHON_CMD% -m venv .venv
  if errorlevel 1 (
    echo Python 가상환경을 만들지 못했습니다.
    pause
    exit /b 1
  )
)
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
  echo 라이브러리 설치에 실패했습니다.
  pause
  exit /b 1
)
set "STREAMLIT_BROWSER_GATHER_USAGE_STATS=false"
echo.|".venv\Scripts\python.exe" -m streamlit run app.py
if errorlevel 1 pause
endlocal
